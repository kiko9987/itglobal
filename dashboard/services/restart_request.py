# -*- coding: utf-8 -*-
"""서버 재시작 승인 요청 (2026-10-28).

재시작은 관리자 PowerShell 에서 restart_server.ps1 을 돌려야 해서 매번 사장님 손이 갔다
(10-26 하루 4번). 이제는:
  ① Claude 등이 `python scripts/request_restart.py "이유"` 로 요청 → 사장님 DM 에 카드
     [지금 재시작] [취소]
  ② 사장님이 [지금 재시작] → 요청 파일을 'approved' 로
  ③ SYSTEM 권한으로 1분마다 도는 watchdog.ps1 이 approved 를 보고 재시작 → 카드에 결과
Claude 는 요청까지만 하고, 실행은 사장님 승인 + 워치독만 한다.

요청 상태는 워치독(PowerShell)도 읽어야 해서 Redis 가 아니라 파일
C:\\ProgramData\\ITG\\watchdog\\restart_request.json 하나에 둔다(요청은 한 번에 하나, 대기 중이면 덧붙임).

요청 의뢰함 (2026-12-05): 11-15 에 요청 파일을 SYSTEM 폴더로 옮긴 뒤로 Claude 셸(일반 사용자)은 요청 기록을
쓸 수 없어, 카드만 나가고 기록이 없는 반쪽 요청이 생겼다. 이제 Claude 셸은 프로젝트 instance/restart_inbox 에
'의뢰 쪽지'(이유 한 줄)만 남기고, 서버(LocalSystem)가 15초마다 읽어 기록 저장 → 카드 발송을 한다.
쪽지로 할 수 있는 일은 '승인 카드 띄우기(또는 대기 중 카드에 이유 덧붙이기)'뿐이다 — 쪽지의 다른 값은
전혀 읽지 않고, 승인은 승인자의 버튼(decide)으로만, 재시작은 SYSTEM 워치독만 한다.
HTTP 엔드포인트를 쓰지 않은 이유: Caddy 가 바깥 요청을 localhost:5000 으로 넘기므로 '로컬호스트만' 검사가 무의미하다.
"""
import json
import logging
import os
import re
import stat
import subprocess
import threading
import time
import uuid
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
# 재시작 요청 파일은 SYSTEM·관리자만 쓸 수 있는 워치독 폴더에 둔다(2026-11-15 5차 점검 개선) — 프로젝트 logs 에 두면
# 사용자 계정 누구나 'approved' 로 써서 워치독(SYSTEM)이 재시작했다. 서버(LocalSystem)는 쓸 수 있고, 사용자 계정
# 스크립트(request_restart.py)는 못 쓴다(11-10 부터 이 흐름은 안 씀). 폴더는 install_watchdog.ps1 이 만든다.
WATCHDOG_DIR = Path(os.getenv('ITG_WATCHDOG_DIR') or r'C:\ProgramData\ITG\watchdog')
REQUEST_PATH = WATCHDOG_DIR / 'restart_request.json'
_LOG_DIR = PROJECT_ROOT / 'dashboard' / 'logs'
_SRC_DIR = PROJECT_ROOT / 'dashboard' / 'src'
_BUILD_MANIFEST = PROJECT_ROOT / 'dashboard' / 'static' / 'dist' / '.vite' / 'manifest.json'

PENDING_TTL_SEC = 30 * 60      # 답이 없는 요청은 30분 뒤 만료
# 의뢰함 — 사용자 계정이 쓰는 폴더. 서버는 정해진 이름의 작은 파일에서 '이유'만 읽는다.
INBOX_DIR = Path(os.getenv('ITG_RESTART_INBOX') or (PROJECT_ROOT / 'instance' / 'restart_inbox'))
_TICKET_RE = re.compile(r'^restart-ticket-([0-9a-f]{16,32})\.json$')
TICKET_MAX_BYTES = 4096
TICKET_TTL_SEC = 10 * 60       # 서버가 꺼져 있던 동안 쌓인 옛 쪽지는 버린다(늦게 뜬 카드가 헷갈리지 않게)
TICKETS_PER_RUN = 5
REASON_MAX_LEN = 300
REASONS_MAX = 20
ACTIVE_STATUSES = ('pending', 'approved', 'running')
APPROVE_ACTION = 'server_restart_approve'
CANCEL_ACTION = 'server_restart_cancel'


def approver_id() -> str:
    """승인할 수 있는 사람 = SLACK_ADMIN_CHANNEL(사장님 슬랙 사용자 ID)."""
    return os.getenv('SLACK_ADMIN_CHANNEL', '').strip()


# ─────────────────────────────────────────────────────────────
# 요청 파일
# ─────────────────────────────────────────────────────────────
def load_request(path: Path = None) -> Optional[dict]:
    path = path or REQUEST_PATH
    if not path.exists():
        return None
    try:
        # 워치독(PowerShell 5.1)은 BOM 붙은 UTF-8 로 쓴다
        return json.loads(path.read_text(encoding='utf-8-sig'))
    except (ValueError, OSError):
        return None


# 기록 파일을 읽고-고치고-쓰는 곳(쪽지 처리 스케줄러 스레드, 버튼 처리 스레드)이 서로 덮어쓰지 않게 (12-05 점검)
_LOCK = threading.RLock()


def _write_json_atomic(data, path: Path, tries: int = 4) -> None:
    """임시 파일(이름 겹치지 않게) → 바꿔치기. 남(워치독·상태 조회)이 잠깐 열고 있으면 몇 번 다시 시도."""
    tmp = path.with_name(f'{path.stem}.{uuid.uuid4().hex[:8]}.tmp')
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
    try:
        for i in range(tries):
            try:
                os.replace(tmp, path)
                return
            except PermissionError:
                if i == tries - 1:
                    raise
                time.sleep(0.2 * (i + 1))
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass


def save_request(req: dict, path: Path = None) -> None:
    path = path or REQUEST_PATH
    # 폴더를 여기서 만들지 않는다 — 만들면 권한 설정 없이 생겨 사용자 계정도 쓸 수 있다(설치 스크립트가 만든다)
    if not path.parent.exists():
        raise FileNotFoundError(f'워치독 폴더가 없어요({path.parent}) — 관리자 PowerShell 에서 install_watchdog.ps1 실행 필요')
    _write_json_atomic(req, path)


def active_request(path: Path = None, now: float = None) -> Optional[dict]:
    """대기·승인·실행 중인 요청. 만료된 대기 요청은 None."""
    req = load_request(path)
    if not req or req.get('status') not in ACTIVE_STATUSES:
        return None
    now = now or time.time()
    if req['status'] == 'pending' and now - req.get('created_at', 0) > PENDING_TTL_SEC:
        return None
    return req


# ─────────────────────────────────────────────────────────────
# 반영 대기 내용 (마지막 기동 이후 커밋, 화면 빌드 필요 여부)
# ─────────────────────────────────────────────────────────────
_SERVING_RE = re.compile(r'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\.\d+ .*Serving on')


def last_server_start() -> Optional[str]:
    """서버 로그의 마지막 'Serving on' 시각(YYYY-MM-DD HH:MM:SS). 회전된 로그까지 본다."""
    latest = None
    for log in sorted(_LOG_DIR.glob('itglobal_dashboard.log*')):
        try:
            with open(log, encoding='utf-8', errors='replace') as f:
                for line in f:
                    m = _SERVING_RE.match(line)
                    if m and (latest is None or m.group(1) > latest):
                        latest = m.group(1)
        except OSError:
            continue
    return latest


def commits_since(since: Optional[str]) -> list:
    """마지막 기동 이후 main 커밋 '짧은해시 제목' 목록(최신이 위)."""
    if not since:
        return []
    try:
        out = subprocess.run(
            ['git', '-C', str(PROJECT_ROOT), 'log', f'--since={since}', '--format=%h %s'],
            capture_output=True, timeout=15,
        ).stdout.decode('utf-8', 'replace')
    except (OSError, subprocess.SubprocessError):
        return []
    return [line.strip() for line in out.splitlines() if line.strip()]


def frontend_build_needed() -> bool:
    """화면 소스(dashboard/src)가 마지막 빌드보다 새로우면 True — 재시작만으론 반영 안 됨."""
    if not _SRC_DIR.exists():
        return False
    try:
        built = _BUILD_MANIFEST.stat().st_mtime
    except OSError:
        return True
    newest = max((p.stat().st_mtime for p in _SRC_DIR.rglob('*') if p.is_file()), default=0)
    return newest > built


# ─────────────────────────────────────────────────────────────
# 카드
# ─────────────────────────────────────────────────────────────
def _summary_lines(req: dict) -> list:
    lines = [f"• {r}" for r in req.get('reasons', [])]
    commits = req.get('commits') or []
    if commits:
        lines.append(f"\n반영 대기 커밋 {len(commits)}개 (마지막 기동 {req.get('server_started') or '알 수 없음'} 이후)")
        lines += [f"  `{c.split(' ', 1)[0]}` {c.split(' ', 1)[1] if ' ' in c else ''}" for c in commits[:10]]
        if len(commits) > 10:
            lines.append(f"  … 외 {len(commits) - 10}개")
    if req.get('build_needed'):
        lines.append('\n:warning: 화면 소스가 마지막 빌드보다 새로워요. 재시작만으로는 화면 변경이 반영되지 않아요(빌드 먼저).')
    return lines


def build_blocks(req: dict) -> list:
    status = req.get('status')
    head = {
        'pending': ':arrows_counterclockwise: *서버 재시작 요청*',
        'approved': ':hourglass_flowing_sand: *재시작 승인됨* — 1분 안에 재시작해요',
        'running': ':hourglass_flowing_sand: *재시작 중…*',
        'done': ':white_check_mark: *재시작 완료*',
        'failed': ':x: *재시작 실패*',
        'cancelled': ':no_entry_sign: *재시작 취소됨*',
        'expired': ':zzz: *재시작 요청 만료*',
        'request_failed': ':x: *재시작 요청 실패* — 요청 기록을 저장하지 못해 이 카드로는 재시작할 수 없어요. 다시 요청해 주세요.',
    }.get(status, '*서버 재시작 요청*')
    blocks = [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': head + '\n' + '\n'.join(_summary_lines(req))}}]
    if req.get('result'):
        blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': req['result']}]})
    if status == 'pending':
        blocks.append({'type': 'actions', 'elements': [
            {'type': 'button', 'action_id': APPROVE_ACTION, 'value': req['id'], 'style': 'primary',
             'text': {'type': 'plain_text', 'text': '지금 재시작'}},
            {'type': 'button', 'action_id': CANCEL_ACTION, 'value': req['id'],
             'text': {'type': 'plain_text', 'text': '취소'}},
        ]})
    return blocks


def _card_text(req: dict) -> str:
    return f"서버 재시작 요청 ({req.get('status')})"


def update_card(client, req: dict) -> None:
    if req.get('channel') and req.get('ts'):
        client.chat_update(channel=req['channel'], ts=req['ts'],
                           text=_card_text(req), blocks=build_blocks(req))


# ─────────────────────────────────────────────────────────────
# 요청 · 승인 · 취소
# ─────────────────────────────────────────────────────────────
def _add_ticket(req: dict, ticket: Optional[str]) -> None:
    """어느 의뢰 쪽지가 이 요청에 들어갔는지(기록용)."""
    if ticket:
        req['tickets'] = (req.get('tickets') or [])[-(REASONS_MAX - 1):] + [ticket]


def _has_card(req: dict) -> bool:
    return bool(req.get('channel') and req.get('ts'))


def request_restart(reason: str, client, path: Path = None, now: float = None,
                    ticket: Optional[str] = None) -> dict:
    """재시작 요청. 대기 중인 요청이 있으면 이유를 덧붙이고 같은 카드를 갱신한다.

    서버(요청 기록을 쓸 수 있는 프로세스)에서만 부른다. 순서가 중요하다(2026-12-05 반쪽 요청 사고):
    기록을 먼저 저장하고, 카드를 보낸 뒤 카드 위치를 다시 저장한다. 뒤 저장이 실패하면 카드를
    '요청 실패'로 고쳐 써서 눌러도 아무 일 없는 버튼이 남지 않게 한다. 카드 위치가 없는 대기 기록은
    다음 요청 때 닫고 새 카드를 보낸다.
    """
    with _LOCK:
        now = now or time.time()
        started = last_server_start()
        req = active_request(path, now)
        if req and req['status'] == 'pending' and not _has_card(req):
            req['status'] = 'request_failed'
            req['result'] = '카드 위치가 없는 요청이라 닫고 새로 요청했어요.'
            save_request(req, path)
            logger.warning(f"[RESTART] 카드 없는 대기 기록 {req.get('id')} 을 닫고 새로 요청")
            req = None
        if req and req['status'] == 'pending':
            if reason and reason not in req['reasons'] and len(req['reasons']) < REASONS_MAX:
                req['reasons'].append(reason)
            req['commits'] = commits_since(started)
            req['build_needed'] = frontend_build_needed()
            _add_ticket(req, ticket)
            save_request(req, path)            # 실패하면 카드는 그대로(옛 내용) — 반쪽 없음
            try:
                update_card(client, req)
            except Exception as exc:           # 기록·버튼은 그대로 쓸 수 있다 — 카드 글만 옛 내용
                logger.error(f"[RESTART] 요청 {req['id']} 에 이유는 덧붙였지만 카드 글 갱신 실패: {exc}", exc_info=True)
            return req
        if req:
            raise RuntimeError(f"이미 {req['status']} 상태인 재시작이 있어요 — 끝난 뒤 다시 요청하세요.")

        channel = approver_id()
        if not channel:
            raise RuntimeError('SLACK_ADMIN_CHANNEL 미설정 — 승인받을 사람이 없어요.')
        req = {
            'id': uuid.uuid4().hex[:12], 'status': 'pending', 'created_at': now,
            'reasons': [reason] if reason else [], 'server_started': started,
            'commits': commits_since(started), 'build_needed': frontend_build_needed(),
        }
        _add_ticket(req, ticket)
        # ① 기록 먼저 — 여기서 실패하면 카드를 보내지 않는다
        save_request(req, path)
        # ② 카드
        try:
            resp = client.chat_postMessage(channel=channel, text=_card_text(req), blocks=build_blocks(req))
        except Exception:
            req['status'] = 'request_failed'
            req['result'] = '승인 카드를 보내지 못했어요.'
            try:
                save_request(req, path)
            except Exception as exc:
                logger.error(f'[RESTART] 카드 발송 실패 뒤 기록 정리도 실패: {exc}', exc_info=True)
            raise
        req['channel'] = resp['channel']
        req['ts'] = resp['ts']
        # ③ 카드 위치 저장 — 실패하면 카드를 '요청 실패'로 고쳐 쓴다(디스크의 카드 없는 대기 기록은 다음 요청 때 닫힘)
        try:
            save_request(req, path)
        except Exception:
            failed = dict(req, status='request_failed')
            try:
                update_card(client, failed)
            except Exception as exc:
                logger.error(f'[RESTART] 기록 저장 실패 뒤 카드 정리도 실패(버튼이 남았을 수 있음): {exc}', exc_info=True)
            raise
        return req


ORPHAN_NOTICE = '이 카드는 요청 기록이 없어 재시작할 수 없어요. 필요하면 다시 요청해 주세요.'


def _close_orphan_card(client, card) -> bool:
    """기록과 맞지 않는 카드(기록이 없거나 옛 카드)를 버튼 없는 안내로 바꾼다."""
    channel, ts = card or ('', '')
    if not channel or not ts:
        return False
    text = (':no_entry_sign: *쓸 수 없는 재시작 요청*\n'
            '요청 기록이 없는 카드라 재시작할 수 없어요. 필요하면 다시 요청해 주세요.')
    try:
        client.chat_update(channel=channel, ts=ts, text='쓸 수 없는 재시작 요청',
                           blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}])
        return True
    except Exception as exc:
        logger.error(f'[RESTART] 기록 없는 카드 닫기 실패: {exc}', exc_info=True)
        return False


def decide(request_id: str, user_id: str, approve: bool, client, path: Path = None,
           now: float = None, card: tuple = None) -> str:
    """버튼 처리. 돌려주는 값은 누른 사람에게 보여 줄 안내(빈 문자열이면 정상 처리).
    card=(channel, ts) 는 누른 카드 — 기록과 맞지 않으면 그 카드를 닫는다."""
    if not user_id or user_id != approver_id():
        return '재시작 승인은 승인 담당자만 할 수 있어요.'
    with _LOCK:
        now = now or time.time()
        p = Path(path or REQUEST_PATH)
        req = load_request(p)
        if req is None and p.exists():
            # 워치독이 막 고쳐 쓰는 순간 등 — 정상 카드를 '기록 없음'으로 닫지 않는다
            return '요청 기록을 잠깐 읽지 못했어요. 잠시 뒤 다시 눌러 주세요.'
        if not req or req.get('id') != request_id:
            if card and not (req and (req.get('channel'), req.get('ts')) == tuple(card)):
                _close_orphan_card(client, card)
                return ORPHAN_NOTICE
            return '이미 처리됐거나 바뀐 요청이에요.'
        if req.get('status') != 'pending':
            return f"이미 '{req.get('status')}' 상태인 요청이에요."
        if now - req.get('created_at', 0) > PENDING_TTL_SEC:
            req['status'] = 'expired'
            save_request(req, p)
            update_card(client, req)
            return '30분이 지나 만료된 요청이에요. 필요하면 다시 요청해 주세요.'
        req['status'] = 'approved' if approve else 'cancelled'
        req['decided_at'] = now
        req['decided_by'] = user_id
        if approve:
            req['approved_at'] = now   # 워치독은 승인 후 10분이 지나면 실행하지 않는다
        save_request(req, p)
        update_card(client, req)
        return ''


# ─────────────────────────────────────────────────────────────
# 의뢰함 — 사용자 계정(Claude 셸)은 쪽지만, 서버가 받아 요청을 만든다 (2026-12-05)
#   서버(SYSTEM)는 의뢰함의 파일을 지우지도 고치지도 않는다 — 사용자가 쓸 수 있는 폴더에서 SYSTEM 이 경로로
#   지우면 링크 바꿔치기로 아무 파일이나 지울 수 있다(12-05 점검). 처리한 쪽지는 SYSTEM 폴더의 장부
#   (restart_inbox_seen.json, Users 읽기 가능)에 결과와 함께 적고, 쪽지 정리는 남긴 쪽(스크립트)이 한다.
# ─────────────────────────────────────────────────────────────
SEEN_NAME = 'restart_inbox_seen.json'
SEEN_KEEP_SEC = 24 * 3600


def seen_path_for(path: Path = None) -> Path:
    return Path(path or REQUEST_PATH).with_name(SEEN_NAME)


def load_seen(path: Path = None) -> dict:
    """처리한 쪽지 장부 {쪽지 번호: {at, ok, request?, status?, message?}}."""
    p = seen_path_for(path)
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding='utf-8-sig'))
        return data if isinstance(data, dict) else {}
    except (ValueError, OSError):
        return {}


def _save_seen(seen: dict, path: Path, now: float) -> None:
    for k in [k for k, v in seen.items() if now - (v or {}).get('at', 0) > SEEN_KEEP_SEC]:
        seen.pop(k, None)
    p = seen_path_for(path)
    if not p.parent.exists():
        raise FileNotFoundError(f'워치독 폴더가 없어요({p.parent})')
    _write_json_atomic(seen, p)


def submit_ticket(reason: str, inbox_dir: Path = None) -> str:
    """의뢰 쪽지를 남긴다(사용자 계정에서 부름). 돌려주는 값 = 쪽지 번호."""
    inbox_dir = Path(inbox_dir or INBOX_DIR)
    inbox_dir.mkdir(parents=True, exist_ok=True)
    tid = uuid.uuid4().hex
    tmp = inbox_dir / f'.restart-ticket-{tid}.tmp'          # 이름 규칙에 안 맞아 서버가 덜 쓴 파일을 읽지 않음
    tmp.write_text(json.dumps({'reason': reason}, ensure_ascii=False), encoding='utf-8')
    os.replace(tmp, inbox_dir / f'restart-ticket-{tid}.json')
    return tid


def ticket_path(tid: str, inbox_dir: Path = None) -> Path:
    return Path(inbox_dir or INBOX_DIR) / f'restart-ticket-{tid}.json'


def _is_reparse(st) -> bool:
    return bool(getattr(st, 'st_file_attributes', 0) & getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400))


_CTRL_RE = re.compile(r'[\x00-\x1f\x7f]+')


def clean_reason(raw) -> str:
    """쪽지의 이유 — 글자만, 한 줄, 300자, 슬랙 특수 표기(<!channel> 등) 무력화."""
    if not isinstance(raw, str):
        return ''
    text = ' '.join(_CTRL_RE.sub(' ', raw).split())[:REASON_MAX_LEN]
    return text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def _read_ticket(entry: Path, lst) -> str:
    """쪽지에서 '이유'만 읽는다. 읽을 수 없으면 ValueError(사유). 파일은 건드리지 않는다.
    열고 나서 연 것이 목록에서 본 그 일반 파일인지(파이프·바꿔치기 아님) 다시 확인한다."""
    fd = os.open(entry, os.O_RDONLY | getattr(os, 'O_BINARY', 0))
    try:
        fst = os.fstat(fd)
        if not stat.S_ISREG(fst.st_mode) or fst.st_size > TICKET_MAX_BYTES or \
                (lst.st_ino and fst.st_ino and fst.st_ino != lst.st_ino):
            raise ValueError('일반 쪽지 파일이 아니에요')
        raw = os.read(fd, TICKET_MAX_BYTES + 1)
    finally:
        os.close(fd)
    data = json.loads(raw.decode('utf-8-sig'))
    reason = clean_reason(data.get('reason') if isinstance(data, dict) else None)
    if not reason:
        raise ValueError('이유가 없어요')
    return reason


def process_inbox(client_factory, inbox_dir: Path = None, path: Path = None, now: float = None) -> list:
    """서버 스케줄러(15초)에서 — 의뢰 쪽지를 읽어 재시작 요청(기록+카드)을 만든다.
    쪽지 하나는 한 번만 처리한다(장부에 먼저 적고 처리). 장부를 못 쓰면 아무것도 처리하지 않는다.
    client_factory 는 처리할 쪽지가 있을 때만 부른다. 돌려주는 값 = [(쪽지 번호, 요청 id 또는 None)]."""
    inbox_dir = Path(inbox_dir or INBOX_DIR)
    try:
        dst = os.lstat(inbox_dir)
    except FileNotFoundError:
        return []
    if not stat.S_ISDIR(dst.st_mode) or _is_reparse(dst):
        logger.error(f'[RESTART] 의뢰함이 일반 폴더가 아니에요(링크·연결 지점?) — 읽지 않음: {inbox_dir}')
        return []
    now = now or time.time()
    seen = load_seen(path)
    entries = []
    for entry in inbox_dir.iterdir():
        m = _TICKET_RE.match(entry.name)
        if not m or m.group(1) in seen:
            continue
        try:
            lst = os.lstat(entry)
        except OSError:
            continue
        # 링크·폴더·큰 파일·옛 쪽지는 조용히 넘긴다(지우지 않음, 남긴 쪽이 정리) — 15초마다 같은 로그가 쌓이지 않게
        if not stat.S_ISREG(lst.st_mode) or _is_reparse(lst) or lst.st_size > TICKET_MAX_BYTES \
                or now - lst.st_mtime > TICKET_TTL_SEC:
            continue
        entries.append((lst.st_mtime, entry.name, entry, m.group(1), lst))
    entries.sort()
    results = []
    client = None
    for _mtime, _name, entry, tid, lst in entries[:TICKETS_PER_RUN]:
        seen[tid] = {'at': now, 'ok': False, 'message': '처리 중'}
        try:
            _save_seen(seen, path, now)          # 먼저 적어 두어야 다시 처리되지 않는다
        except Exception as exc:
            logger.error(f'[RESTART] 처리한 쪽지 장부를 쓰지 못해 의뢰를 처리하지 않았어요: {exc}', exc_info=True)
            return results
        try:
            reason = _read_ticket(entry, lst)
        except (OSError, ValueError) as exc:
            logger.warning(f'[RESTART] 의뢰 쪽지 {tid[:8]} 를 읽지 못함: {exc}')
            seen[tid] = {'at': now, 'ok': False, 'message': f'쪽지를 읽지 못했어요: {exc}'[:200]}
            req_id = None
        else:
            try:
                client = client or client_factory()
                req = request_restart(reason, client, path=path, now=now, ticket=tid)
                logger.info(f"[RESTART] 의뢰 {tid[:8]} → 요청 {req['id']} ({req['status']}): {reason}")
                seen[tid] = {'at': now, 'ok': True, 'request': req['id'], 'status': req['status']}
                req_id = req['id']
            except Exception as exc:
                logger.error(f'[RESTART] 의뢰 {tid[:8]} 로 재시작 요청을 만들지 못했어요: {exc}', exc_info=True)
                seen[tid] = {'at': now, 'ok': False, 'message': str(exc)[:200]}
                req_id = None
        try:
            _save_seen(seen, path, now)
        except Exception as exc:
            logger.error(f'[RESTART] 쪽지 {tid[:8]} 결과를 장부에 적지 못함: {exc}', exc_info=True)
        results.append((tid, req_id))
    return results
