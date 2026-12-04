# -*- coding: utf-8 -*-
"""카톡 업무 단톡방 → 슬랙 (봇 폰 알림 읽기 앱이 보낸 글을 방별 슬랙 채널에 올린다).

설계: docs/designs/kakao-slack-bridge-design-2026-12-03.md (1단계 = 받기 + 살아 있음 신호).

- 방 이름 → 채널은 ROOM_CHANNELS(봇 폰 '폴드'에 보이는 이름 기준. 단체방 이름은 폰마다 따로 바꿀 수 있다).
- 짝이 없는 방(이름이 바뀐 방·1:1 대화)은 버리지 않고 Redis 에 14일 보관 + 관리자 알림.
- 중복 막기는 '올리기 성공' 뒤에만 확정한다 — 실패하면 폰이 다시 보내도 중복으로 버려지지 않게.
- 슬랙 올리기 실패는 PostError 로 올려 라우트가 503 → 폰 앱이 쌓아 두었다가 다시 보낸다.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import time
import unicodedata
from datetime import datetime, timedelta, timezone
from typing import Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

KST = timezone(timedelta(hours=9))

# 봇 폰에 보이는 카톡 방 이름 → 슬랙 채널 (2026-12-03 부장님)
ROOM_CHANNELS = {
    'LG엘림+아이티글로벌': 'C0CP8E77JEQ',          # 1_엘림_공조
    'SAMSUNG삼한+아이티글로벌 신규': 'C0CPZ4BQMK2',  # 2_삼한_공조
    '알만+아이티글로벌': 'C0CPZ5QESHE',             # 3_알만_에이엠
    '카카오톡-슬랙 연동 테스트': 'C0CPE3AJG82',      # 시험용 방(내부 직원만, 12-04 새로 — 옛 '슬랙 연동 개발 테스트'는 뺌)
}

DEDUP_TTL = 60 * 60 * 24 * 3          # 폰이 하루 넘게 쌓아 두었다 보내도 중복을 막게 3일
CLAIM_TTL = 120                       # 올리는 중 표시 — 그 사이 같은 글이 또 오면 '처리 중'
UNMATCHED_TTL = 60 * 60 * 24 * 14
HEARTBEAT_STALE_SEC = 15 * 60
MAX_IMAGE_BYTES = 4 * 1024 * 1024     # 운영 MAX_CONTENT_LENGTH 8MB 안쪽(base64 1.33배 + 다른 칸). 폰이 1600px로 줄여 보냄
LATE_NOTE_SEC = 3 * 60                # 받은 지 3분 넘게 늦게 올라가면 원래 받은 시각을 붙인다

K_DEDUP = 'kakao:dedup:'
K_UNMATCHED = 'kakao:unmatched'       # list(JSON) — 짝 없는 방 글 보관
K_HEARTBEAT = 'kakao:heartbeat'       # hash — 마지막 살아 있음 신호
K_LAST_MSG = 'kakao:last_msg'         # hash — 방별 마지막으로 올린 시각(epoch)
K_CELL_ALERTED = 'kakao:hb_cell_alerted'
K_UPLOAD_FAIL = 'kakao:upload_fail:'   # 사진·파일 슬랙 올리기 일시 실패 수(1시간)
K_PROBE = 'kakao:probe'                 # list(JSON) — 사진·파일 알림 속 모양(3단계 조사용)

# 알림 글자 — 카톡이 사진·파일은 이런 글자만 알림으로 준다(3단계 전까지는 슬랙으로 못 옮김)
_MEDIA_ONLY_RE = re.compile(r'^(사진(\s*\d+\s*장)?을 보냈습니다\.?|동영상을 보냈습니다\.?|파일:.*|'
                            r'사진\s*\d+\s*장|사진|동영상|이모티콘을 보냈습니다\.?)$')


class PostError(Exception):
    """슬랙에 못 올림 — 폰이 다시 보내야 한다(503)."""


# ── 도움 함수 ─────────────────────────────────────────────────────────────

def norm_room(name) -> str:
    """방 이름 비교용 — 유니코드 NFC, 앞뒤 공백 제거, 연속 공백 하나로."""
    s = unicodedata.normalize('NFC', str(name or ''))
    return ' '.join(s.split())


_ROOMS_NORM = {norm_room(k): v for k, v in ROOM_CHANNELS.items()}


def channel_for(room) -> Optional[str]:
    return _ROOMS_NORM.get(norm_room(room))


def message_key(room, sender, text, sent_at_ms, has_image=False) -> str:
    raw = '\x1f'.join([norm_room(room), str(sender or '').strip(), str(text or ''),
                       str(int(sent_at_ms or 0)), '1' if has_image else '0'])
    return hashlib.sha1(raw.encode('utf-8', 'replace')).hexdigest()


def _esc(text) -> str:
    from dashboard.services.lead_helpers import slack_esc
    return slack_esc(text)


# ── 카톡 '@주영민 매니저' → 슬랙 멘션(12-04 부장님) ──────────────────────────
# 거래처가 카톡에서 우리 직원을 부르면 슬랙에서도 그 사람에게 알림이 가게.
# 이름이 같은 직원이 둘 이상이면 누군지 모르므로 바꾸지 않는다.
# 실명 말고 이름만('@광일')·이니셜('@KiKO'·'@jw', 회사 메일 앞부분)으로 불러도 잇는다 — 카톡 이름이
# '광일 / KiKO'처럼 실명과 달라 안 잡히던 것(12-04 부장님). 이름만·이니셜이 두 사람에게 겹치면 그건 뺀다.
_TITLE_RE = r'(?:\s?(?:매니저|팀장|부장|과장|차장|대리|실장|이사|대표|주임|사원|기사)님?|님)?'
_STAFF_CACHE = {'at': 0.0, 'ids': {}}
_STAFF_TTL = 300


def _staff_slack_ids() -> dict:
    """{직원 이름: 슬랙 ID} — 재직·휴직 중이고 슬랙이 이어진 사람, 같은 이름이 하나뿐인 경우만. 5분 캐시."""
    now = time.time()
    if now - _STAFF_CACHE['at'] < _STAFF_TTL:
        return _STAFF_CACHE['ids']
    ids = {}
    try:
        from dashboard.services import hr
        seen = {}
        with hr._conn() as conn:
            rows = conn.execute("SELECT name, slack_id, work_email, login_email FROM hr_people "
                                "WHERE status != '퇴사'").fetchall()
        ids = staff_aliases(rows)
    except Exception as exc:
        logger.warning(f'[KAKAO] 직원 이름 목록을 못 읽어 @멘션을 그대로 둠: {exc}')
        return _STAFF_CACHE['ids']          # 예전 목록이라도 쓴다(첫 실패면 빈 목록)
    _STAFF_CACHE.update(at=now, ids=ids)
    return ids


def staff_aliases(rows) -> dict:
    """[(이름, 슬랙ID, 회사메일, 로그인메일)] → {부르는 말: 슬랙ID}. 실명 > 이름만 > 이니셜 순으로 먼저 잡고,
    같은 말이 두 사람에게 겹치면 뺀다(실명끼리 겹치면 그 실명도 뺀다). 이니셜은 소문자로 둔다."""
    full, extra = {}, {}
    for row in rows:
        name, sid = (row[0] or '').strip(), (row[1] or '').strip()
        if not name:
            continue
        full.setdefault(name, []).append(sid)
        if not sid:
            continue
        if len(name) == 3 and re.fullmatch(r'[가-힣]{3}', name):
            extra.setdefault(name[1:], set()).add(sid)            # 고광일 → 광일
        for mail in row[2:4]:
            local = str(mail or '').strip().lower().split('@')[0]
            if '@' in str(mail or '') and re.fullmatch(r'[a-z]{2,6}', local):
                extra.setdefault(local, set()).add(sid)           # kiko@… → kiko
    ids = {n: s[0] for n, s in full.items() if len(s) == 1 and s[0] and len(n) >= 2}
    for alias, sids in extra.items():
        if len(sids) == 1 and alias not in full:
            ids[alias] = next(iter(sids))
    return ids


def mention_staff(text: str, ids: Optional[dict] = None) -> str:
    """'@주영민 매니저' → '<@U…>'. 직함(매니저·팀장 …)은 슬랙 이름과 겹치니 뺀다. 모르는 이름은 그대로."""
    ids = _staff_slack_ids() if ids is None else ids
    if not ids or '@' not in (text or ''):
        return text
    low = {k.lower(): v for k, v in ids.items()}
    names = sorted(low, key=len, reverse=True)
    # 메일 주소(a@b.com)의 @는 빼고, 이니셜 뒤에 영문이 더 붙으면(@kikoo) 다른 말이다.
    # '@광일 / KiKO'처럼 카톡 이름 뒤에 붙은 '/ 영문 별명'은 같이 지운다.
    pat = re.compile(r'(?<![\w.])@(' + '|'.join(re.escape(n) for n in names) + r')(?![A-Za-z0-9])'
                     r'(?:\s*/\s*[A-Za-z][A-Za-z0-9._-]*)?' + _TITLE_RE, re.IGNORECASE)
    return pat.sub(lambda m: f'<@{low[m.group(1).lower()]}>', text)


def _kst_hm(epoch: float) -> str:
    return datetime.fromtimestamp(epoch, KST).strftime('%m-%d %H:%M')


QUOTE_MAX_LINES = 40               # 원문은 다 보이게 — 12-04 부장님(엘림 발주 글 7~8줄)
QUOTE_MAX_CHARS = 2000
KAKAO_QUOTE_CUT = 95               # 카톡은 답장 칸에 원래 글을 약 100자까지만 담는다(12-04 실측 99자)

K_RECENT = 'kakao:recent:'         # list(JSON) — 방별 최근 글 전체(답장 원문을 다 잇는 데만 씀)
RECENT_KEEP = 300
RECENT_TTL = 3 * 86400


def remember_recent(r, room, sender, text) -> None:
    """슬랙·카톡으로 오간 글 전체를 방별로 잠깐(3일·300건) 둔다 — 답장 칸에서 잘린 원래 글을 다 잇는 데만 쓴다."""
    t = str(text or '').strip()
    room = norm_room(room)
    if not room or not t:
        return
    try:
        k = K_RECENT + room
        r.lpush(k, json.dumps({'s': str(sender or ''), 't': t[:4000]}, ensure_ascii=False))
        r.ltrim(k, 0, RECENT_KEEP - 1)
        r.expire(k, RECENT_TTL)
    except Exception as exc:
        logger.warning(f'[KAKAO] 최근 글 기억 실패(답장 원문이 잘려 보일 수 있음): {exc}')


def _squash(s: str) -> str:
    return re.sub(r'\s+', '', s or '')


def complete_reply(r, room, reply_to):
    """답장 칸의 원래 글이 카톡에서 잘렸으면(약 100자) 최근 글에서 앞부분이 같은 글을 찾아 전체로 바꾼다.
    못 찾으면 그대로 두고 cut=True 를 붙인다(인용 끝에 '…')."""
    if not isinstance(reply_to, dict):
        return reply_to
    q = str(reply_to.get('text') or '').strip().rstrip('…').strip()
    if len(q) < KAKAO_QUOTE_CUT:
        return reply_to
    nick = str(reply_to.get('nick') or '').strip()
    key = _squash(q)
    try:
        items = r.lrange(K_RECENT + norm_room(room), 0, RECENT_KEEP - 1) or []
    except Exception as exc:
        logger.warning(f'[KAKAO] 최근 글 읽기 실패 — 답장 원문은 카톡에서 온 만큼만: {exc}')
        items = []
    for raw in items:
        try:
            it = json.loads(raw)
        except (TypeError, ValueError):
            continue
        t, s = str(it.get('t') or ''), str(it.get('s') or '')
        if s and nick and s != nick:      # 우리가 카톡으로 보낸 글은 보낸 사람 칸이 비어 있다(봇 이름으로 보임)
            continue
        if len(t) > len(q) and _squash(t).startswith(key):
            return dict(reply_to, text=t)
    return dict(reply_to, cut=True)


def quote_lines(reply_to, media: Optional[dict] = None) -> list:
    """카톡 답장의 원래 글 → 슬랙 줄. '↪ 누구에게 답장' + 원래 글은 회색 칸(온라인 리드처럼, 12-04 부장님).
    media = 원래 글이 사진·파일이고 그 글을 채널에서 찾았으면 {'link', 'label'} — 회색 칸 대신 '사진 · 14:03' 링크 한 줄."""
    if not isinstance(reply_to, dict):
        return []
    q = str(reply_to.get('text') or '').strip()
    if not q:
        return []
    nick = str(reply_to.get('nick') or '').strip()
    who = mention_staff('@' + nick) if nick else ''
    if who.startswith('@'):
        who = _esc(nick)              # 우리 직원이 아니면 이름 그대로
    if media and media.get('link'):
        head = f'↪ {who}에게 답장' if who else '↪ 답장'
        line = f"{head}  <{media['link']}|{_esc(media.get('label') or q)}>"
        if media.get('file_link'):
            line += f"  ·  <{media['file_link']}|{media.get('file_label') or '원본 보기'}>"
        return [line]
    cut = bool(reply_to.get('cut')) or len(q) > QUOTE_MAX_CHARS
    q = q[:QUOTE_MAX_CHARS]
    rows = [x.rstrip() for x in q.splitlines()]
    rows = [x for i, x in enumerate(rows) if x.strip() or (i and rows[i - 1].strip())]   # 빈 줄은 하나만
    while rows and not rows[-1].strip():
        rows.pop()
    if len(rows) > QUOTE_MAX_LINES:
        rows, cut = rows[:QUOTE_MAX_LINES], True
    if cut:
        rows[-1] += ' …'
    body = _esc('\n'.join(rows)).replace('```', "'" * 3)
    return [f'↪ {who}에게 답장' if who else '↪ 답장', '```', body, '```']


K_LOOKUP_FAIL = 'kakao:reply_lookup_fail'   # 답장 원래 글 찾기(봇 폰 방 읽기) 연속 실패 수


def _track_reply_lookup(r, payload, room, sender) -> None:
    """앱 1.0: 봇 폰이 방을 못 읽고(failed) 넘기거나 45초가 지나(timeout) 원래 글 없이 보낸 글이 이어지면 경고.
    방 화면에서 복구한 글(알림이 안 뜬 글)도 기록에 남긴다."""
    hint = payload.get('hint') if isinstance(payload.get('hint'), dict) else {}
    if hint.get('recovered'):
        logger.warning(f'[KAKAO] 알림 없이 방 화면에서 복구한 글 (방={room!r}, 보낸 사람={sender!r})')
    look = payload.get('reply_lookup')
    if look not in ('ok', 'failed', 'timeout'):
        return
    try:
        if look == 'ok':
            r.delete(K_LOOKUP_FAIL)
            return
        n = int(r.incr(K_LOOKUP_FAIL))
        r.expire(K_LOOKUP_FAIL, 86400)
        if n in (5, 20) or n % 50 == 0:
            logger.error(f'[KAKAO] 답장 원래 글 찾기 {n}번 연속 실패({look}) — 봇 폰 접근성 꺼짐·화면 잠금·카톡 화면 변경 확인 '
                         f'(마지막 방={room!r})')
    except Exception as exc:
        logger.warning(f'[KAKAO] 답장 찾기 실패 수 기록 실패: {exc}')


# 카톡 알림 글자 그대로일 때만(사람이 친 '사진 2장 보내드려요'·'파일: 확인했습니다'는 아님) — 폰 RoomReader.isMedia 와 같은 기준
_NEEDS_FILE_RE = re.compile(r'^(사진( ?\d+ ?장)?을 보냈습니다\.?|파일: ?\S.*\.[A-Za-z0-9]{1,8})$')


def format_text(sender, text, sent_at_ms, now: float, has_image=False, reply_to=None, media_note='',
                part='', quote_media: Optional[dict] = None, low_res=False) -> str:
    """슬랙에 올릴 글 — 보낸 사람 굵게, 늦게 올라가면 원래 받은 시각, 답장이면 원래 글 인용.
    has_image = 사진·파일이 함께 올라감(그러면 '사진 3장을 보냈습니다' 같은 알림 글자는 뺀다)."""
    head = f'*{_esc(sender or "(이름 없음)")}*'
    if sent_at_ms and now - sent_at_ms / 1000 > LATE_NOTE_SEC:
        head += f'  _카톡 {_kst_hm(sent_at_ms / 1000)}_'
    if part:
        head += f'  _사진·파일 {_esc(part)}_'
    body = str(text or '').strip()
    lines = [head] + quote_lines(reply_to, quote_media)
    if body and not (has_image and _MEDIA_ONLY_RE.match(body)):
        lines.append(mention_staff(_esc(body)))
    if not has_image and (_NEEDS_FILE_RE.match(body) if body else bool(media_note)):
        why = '봇 폰이 사진·파일을 꺼내지 못했습니다' + (f'({media_note})' if media_note else '')
        lines.append(f'_⚠️ {_esc(why)} — 카톡 방에서 확인해 주세요._')
    elif has_image and media_note:
        lines.append(f'_⚠️ {_esc(media_note)} — 나머지는 카톡 방에서 확인해 주세요._')
    if has_image and low_res:
        lines.append('_⚠️ 원본을 꺼내지 못해 흐린 사진으로 올렸습니다 — 글자가 안 보이면 카톡 방에서 확인해 주세요._')
    return '\n'.join(lines)


def _slack_client():
    token = os.getenv('SLACK_KAKAO_BOT_TOKEN', '').strip()
    if not token:
        raise PostError('SLACK_KAKAO_BOT_TOKEN 미설정')
    from slack_sdk import WebClient
    return WebClient(token=token, timeout=20)


def _clean(value) -> str:
    """짝 없는 서로게이트 같은 깨진 글자를 '?'로 — 인코딩 오류로 글이 버려지지 않게."""
    return str(value or '').encode('utf-8', 'replace').decode('utf-8')


def _decode_image(b64):
    """(사진 bytes | None, 문제 설명 | None). 사진이 깨져도 글은 살리도록 예외를 던지지 않는다."""
    if not b64:
        return None, None
    try:
        data = base64.b64decode(b64, validate=True)
    except Exception:
        return None, '사진 데이터가 깨짐'
    if len(data) > MAX_IMAGE_BYTES:
        return None, f'사진이 너무 큼({len(data) // 1024}KB)'
    return (data or None), (None if data else '사진 데이터가 비어 있음')


MAX_FILES_BYTES = 6 * 1024 * 1024     # 한 번에 받는 사진·파일 합계(운영 본문 8MB 안쪽, base64 1.33배)
MAX_FILES = 10                        # 슬랙 한 글에 붙일 수 있는 파일 수


def _decode_files(items):
    """폰이 카톡 [공유]로 꺼낸 사진 묶음·파일(앱 1.7) → (슬랙 file_uploads 목록, 문제 설명 | None).
    깨진 것만 빼고 나머지는 살린다."""
    if not items:
        return [], None
    if not isinstance(items, list):
        return [], '파일 목록 모양이 이상함'
    out, bad, total = [], [], 0
    for i, f in enumerate(items[:MAX_FILES]):
        name = (_clean(f.get('name')).strip() if isinstance(f, dict) else '') or f'kakao_{i + 1}'
        try:
            data = base64.b64decode((f or {}).get('b64') or '', validate=True)
        except Exception:
            data = b''
        if not data:
            bad.append(name)
            continue
        total += len(data)
        if total > MAX_FILES_BYTES:
            bad.append(f'{name}(크기 초과)')
            continue
        out.append({'content': data, 'filename': name[:120], 'title': name[:120]})
    if len(items) > MAX_FILES:
        bad.append(f'{len(items) - MAX_FILES}개 더')
    return out, (f'빠진 파일 있음: {", ".join(bad)}'[:200] if bad else None)


# 다시 보내도 성공할 수 없는 슬랙 오류 — 폰이 끝없이 다시 보내며 뒤 글까지 막지 않게 보관하고 200
_PERMANENT_SLACK_ERRORS = {
    'not_in_channel', 'channel_not_found', 'is_archived', 'missing_scope', 'invalid_auth',
    'account_inactive', 'token_revoked', 'no_permission', 'restricted_action', 'not_authed',
}


def _slack_error_code(exc) -> str:
    resp = getattr(exc, 'response', None)
    try:
        return str((resp or {}).get('error') or '')
    except Exception:
        return ''


# ── 받기 ─────────────────────────────────────────────────────────────────

def ingest_message(r, payload: dict, *, now: Optional[float] = None, client=None,
                   notify=None) -> dict:
    """폰이 보낸 카톡 글 한 건 처리. 반환 status: posted|duplicate|in_progress|kept.

    kept = 슬랙에 못 올리지만 다시 보내도 소용없는 글(짝 없는 방·1:1·빈 글·슬랙 영구 오류) → Redis 보관 + 알림.
    r: redis(decode_responses=True). client: 슬랙 WebClient(시험용 주입). notify(key, text): 관리자 알림.
    다시 보내면 될 수 있는 실패(슬랙 일시 오류·Redis)는 PostError/그 밖의 예외 → 라우트가 503.
    """
    now = time.time() if now is None else now
    room = norm_room(_clean(payload.get('room')))
    sender = _clean(payload.get('sender')).strip()
    text = _clean(payload.get('text'))
    is_group = bool(payload.get('is_group', True))
    try:
        sent_at_ms = int(payload.get('sent_at') or 0)
    except (TypeError, ValueError):
        sent_at_ms = 0
    image, image_problem = _decode_image(payload.get('image_b64'))
    files, files_problem = _decode_files(payload.get('files'))
    part = _clean(payload.get('part')).strip()[:10]
    media_note = '; '.join(x for x in (_clean(payload.get('media_note')).strip()[:200], files_problem) if x)
    has_media = bool(payload.get('image_b64')) or bool(payload.get('files'))
    rec = {'room': room, 'sender': sender, 'text': text, 'sent_at': sent_at_ms, 'is_group': is_group,
           'had_image': has_media, 'hint': payload.get('hint')}
    _track_reply_lookup(r, payload, room, sender)
    # 3단계 조사(앱 0.7): 사진·파일 알림의 속 모양을 30건까지 7일 보관 — 원본 사진을 어디서 꺼낼지 정하려고
    if isinstance(rec['hint'], dict) and rec['hint'].get('probe'):
        try:
            r.lpush(K_PROBE, json.dumps(dict(rec, at=int(now)), ensure_ascii=False)[:20000])
            r.ltrim(K_PROBE, 0, 29)
            r.expire(K_PROBE, 7 * 86400)
        except Exception as exc:
            logger.warning(f'[KAKAO] 사진 알림 조사 기록 실패: {exc}')

    def keep(reason, alert_key, alert_text, level='error'):
        _keep(r, dict(rec, reason=reason), now)
        getattr(logger, level)(f'[KAKAO] 슬랙에 못 올려 보관 — {reason} (방={room!r}, 보낸 사람={sender!r})')
        if notify and alert_text:
            notify(alert_key, alert_text)
        return {'status': 'kept', 'reason': reason}

    if not room and not sender:
        return keep('방·보낸 사람 없음', 'kakao_no_room',
                    ':warning: 카톡 봇 폰이 방 이름도 보낸 사람도 없는 글을 보냈습니다 — 카톡 업데이트로 알림 모양이 '
                    '바뀌었을 수 있습니다. 글은 서버에 보관했습니다.')
    # 나눠 보낸 뒤 조각이 파일 없이 까닭(media_note)만 와도 빈 글이 아니다 — 슬랙에 '카톡 방에서 확인'이 떠야 함
    if not text.strip() and not image and not image_problem and not files and not media_note:
        return keep('빈 글', 'kakao_empty', None, level='warning')

    # 사진이 많아 여러 번에 나눠 오면(part '2/3') 나눈 조각마다 따로 중복을 막는다
    dkey = K_DEDUP + message_key(room, sender, text + ('\x1e' + part if part else ''), sent_at_ms, has_media)
    if r.get(dkey) == 'done':
        return {'status': 'duplicate'}
    if not r.set(dkey, 'claim', nx=True, ex=CLAIM_TTL):
        return {'status': 'in_progress'}

    try:
        channel = channel_for(room) if is_group else None
        if not channel:
            label = room or sender
            where = f"'{label}' 방" if is_group else f"'{sender}' 1:1 대화"
            res = keep('연결된 채널 없음', f'kakao_unmatched_{label}',
                       f':warning: 카톡 {where}에서 글이 왔는데 연결된 슬랙 채널이 없습니다. '
                       f'방 이름이 바뀌었거나 새 방이면 알려 주세요 — 글은 서버에 14일 보관합니다.\n'
                       f'> {_esc(sender)}: {_esc(text[:200])}', level='warning')   # DM 으로 알리니 에러 알림은 겹치지 않게
            r.set(dkey, 'done', ex=DEDUP_TTL)
            return res

        res = _post(r, channel, sender, text, sent_at_ms, now, image, image_problem, payload, client, rec, notify,
                    files=files, part=part, media_note=media_note)
        if res['status'] == 'kept':
            r.set(dkey, 'done', ex=DEDUP_TTL)
            return res
    except BaseException:
        # 실패면 중복 표시를 지워 폰이 다시 보낼 때 받게 한다
        try:
            if r.get(dkey) == 'claim':
                r.delete(dkey)
        except Exception:
            pass
        raise

    # 올리기는 끝났다 — 여기서 Redis 가 실패해도 503 을 주면 같은 글이 두 번 올라가므로 기록만
    try:
        r.set(dkey, 'done', ex=DEDUP_TTL)
        r.hset(K_LAST_MSG, room, int(now))
    except Exception as exc:
        logger.error(f'[KAKAO] 슬랙엔 올렸지만 중복 표시 저장 실패(같은 글이 다시 올 수 있음): {exc}')
    if not _MEDIA_ONLY_RE.match(text.strip()):
        remember_recent(r, room, sender, text)
    return {'status': 'posted', 'channel': channel}


SHARE_WAIT_S = 10


def _wait_shared(c, resp, channel, timeout=SHARE_WAIT_S, sleep=time.sleep) -> bool:
    """올린 파일 글이 채널에 실제로 보일 때까지 기다린다(최대 10초).
    슬랙은 파일을 받은 뒤 채널 글을 따로 늦게 만들어서, 곧바로 올린 다음 글이 사진보다 위에 끼었다(12-04 실측).
    폰은 응답을 받은 뒤에 다음 글을 보내므로 여기서 기다리면 카톡 순서대로 쌓인다. 확인을 못 하면 그냥 넘어간다."""
    return bool(_shared_ts(c, resp, channel, timeout=timeout, sleep=sleep))


def _shared_ts(c, resp, channel, timeout=SHARE_WAIT_S, sleep=time.sleep) -> str:
    """_wait_shared 와 같이 기다리고, 채널에 생긴 파일 글의 ts 를 돌려준다(못 찾으면 '')."""
    try:
        files = (resp.get('files') if hasattr(resp, 'get') else None) or []
        if not files and hasattr(resp, 'get') and resp.get('file'):
            files = [resp.get('file')]
        fid = (files[-1] or {}).get('id') if files else None
    except Exception:
        fid = None
    if not fid:
        return ''
    deadline = time.time() + timeout
    while True:
        try:
            info = c.files_info(file=fid)
            f = info.get('file') or {}
            shares = f.get('shares') or {}
            for k in ('public', 'private'):
                got = (shares.get(k) or {}).get(channel)
                if got is not None:
                    try:
                        return str(got[0].get('ts') or '') or 'shared'
                    except Exception:
                        return 'shared'
        except Exception as exc:
            logger.info(f'[KAKAO] 올린 파일 글 확인 못 함(순서만 어긋날 수 있음): {_slack_error_code(exc) or exc}')
            return ''
        if time.time() >= deadline:
            logger.info(f'[KAKAO] 올린 파일 글이 {timeout}초 안에 안 보임 — 다음 글로 넘어감')
            return ''
        sleep(0.7)


# ── 사진·파일에 단 답장 → 원래 사진 작은 미리보기 + 링크 (12-04 부장님) ──────────────
# 카톡 답장 칸에는 원래 사진이 '사진'이라는 글자로만 온다(어느 사진인지 알 정보가 없다).
# → 그 사람이 이 채널에 마지막으로 올린 사진 글을 원래 글로 보고, 슬랙이 만든 160px 그림을
#   따로 올려(채널에는 안 보임) 답장 글 왼쪽 아래에 작게 붙인다. 파일은 이름으로 찾는다(그림 없이 링크만).
K_MEDIA = 'kakao:media:'                # list(JSON) — 채널·보낸 사람별 최근 사진·파일 글
MEDIA_KEEP = 30
K_THUMB = 'kakao:thumb:'                # 원래 파일 ID → 미리보기 그림 파일 ID(한 번만 올리게)
_QUOTE_PHOTO_RE = re.compile(r'^(사진|동영상)(\s*\d+\s*장)?$')
_IMAGE_EXT_RE = re.compile(r'\.(jpe?g|png|gif|webp|heic|heif|bmp)$', re.IGNORECASE)


def _uploaded_files(resp, uploads) -> list:
    """files_upload_v2 응답의 파일 ID에 우리가 올린 파일 이름을 짝지운다(응답엔 이름이 없을 수 있다)."""
    try:
        got = (resp.get('files') if hasattr(resp, 'get') else None) or []
        if not got and hasattr(resp, 'get') and resp.get('file'):
            got = [resp.get('file')]
    except Exception:
        got = []
    out = []
    for i, f in enumerate(got):
        fid = (f or {}).get('id')
        if not fid:
            continue
        name = (uploads[i].get('filename') if i < len(uploads) else '') or (f or {}).get('name') or ''
        out.append({'id': fid, 'name': str(name)})
    return out


def remember_media(r, channel, ts, sender, sent_at, files) -> None:
    """올린 사진·파일 글을 보낸 사람별로 7일·30건 남긴다 — 나중에 그 사진에 단 답장이 오면 찾게."""
    if not ts or ts == 'shared' or not files or not sender:
        return
    try:
        k = f'{K_MEDIA}{channel}:{sender}'
        r.lpush(k, json.dumps({'ts': ts, 'sent_at': sent_at, 'files': files}, ensure_ascii=False))
        r.ltrim(k, 0, MEDIA_KEEP - 1)
        r.expire(k, POSTED_TTL)
    except Exception as exc:
        logger.warning(f'[KAKAO] 사진·파일 글 기록 실패(이 사진에 단 답장엔 미리보기가 안 붙음): {exc}')


def _file_name_matches(name: str, quote: str) -> bool:
    """카톡 답장 칸의 파일 이름은 길면 가운데가 '…'로 잘린다('롯데…인용).pdf')."""
    q = re.sub(r'^파일:\s*', '', quote.strip())
    if not name or not q:
        return False
    if '…' in q:
        head, tail = q.split('…', 1)
        return bool(head or tail) and name.startswith(head) and name.endswith(tail)
    return name == q


def find_media(r, channel, nick, quote) -> Optional[dict]:
    """답장 원래 글(사진·파일)을 이 채널에 올라간 그 사람의 글에서 찾는다. {'ts','sent_at','file','photo'} 또는 None.
    사진은 어느 것인지 모르므로 가장 최근 사진 글, 파일은 이름이 같은 가장 최근 글."""
    q = str(quote or '').strip()
    nick = str(nick or '').strip()
    if not q or not nick:
        return None
    photo = bool(_QUOTE_PHOTO_RE.match(q))
    if not photo and not re.search(r'\.[A-Za-z0-9]{1,8}$', q):
        return None                       # 보통 글에 단 답장
    try:
        items = r.lrange(f'{K_MEDIA}{channel}:{nick}', 0, MEDIA_KEEP - 1) or []
    except Exception as exc:
        logger.warning(f'[KAKAO] 사진·파일 글 기록 읽기 실패 — 답장 미리보기 없이: {exc}')
        return None
    for raw in items:
        try:
            it = json.loads(raw)
        except (TypeError, ValueError):
            continue
        for f in it.get('files') or []:
            name = str(f.get('name') or '')
            if (photo and _IMAGE_EXT_RE.search(name)) or (not photo and _file_name_matches(name, q)):
                return {'ts': it.get('ts'), 'sent_at': it.get('sent_at'), 'file': f, 'photo': photo}
    return None


def _download_slack(url: str) -> bytes:
    import requests
    resp = requests.get(url, headers={'Authorization': 'Bearer ' + os.getenv('SLACK_KAKAO_BOT_TOKEN', '').strip()},
                        timeout=15)
    resp.raise_for_status()
    if not str(resp.headers.get('content-type') or '').startswith('image/'):
        raise ValueError(f'그림이 아님({resp.headers.get("content-type")})')
    return resp.content


def _thumb_file(r, c, fid: str) -> str:
    """원래 사진의 슬랙 160px 그림을 받아 채널 없이 올린 파일 ID. 실패하면 ''."""
    try:
        cached = r.get(K_THUMB + fid)
        if cached:
            return cached
    except Exception:
        cached = None
    try:
        info = (c.files_info(file=fid).get('file') or {})
        url = info.get('thumb_160') or info.get('thumb_80') or info.get('thumb_64')
        if not url:
            return ''
        up = c.files_upload_v2(content=_download_slack(url), filename='미리보기.jpg', title='답장 미리보기')
        got = (up.get('files') or [up.get('file')]) if hasattr(up, 'get') else []
        tid = str((got[0] or {}).get('id') or '') if got else ''
        if tid:
            try:
                r.set(K_THUMB + fid, tid, ex=POSTED_TTL)
            except Exception:
                pass
        return tid
    except Exception as exc:
        logger.warning(f'[KAKAO] 답장 미리보기 그림 만들기 실패 — 링크만 붙임: {_slack_error_code(exc) or exc}')
        return ''


def media_preview(r, c, channel, reply_to, want_thumb=True) -> Optional[dict]:
    """사진·파일에 단 답장이면 {'link','label','thumb'}. 못 찾거나 실패하면 None(지금처럼 '사진' 글자 인용)."""
    if not isinstance(reply_to, dict):
        return None
    m = find_media(r, channel, reply_to.get('nick'), reply_to.get('text'))
    if not m or not m.get('ts'):
        return None
    try:
        link = (c.chat_getPermalink(channel=channel, message_ts=m['ts']) or {}).get('permalink')
    except Exception as exc:
        logger.warning(f'[KAKAO] 답장 원래 사진 링크 못 만듦: {_slack_error_code(exc) or exc}')
        return None
    if not link:
        return None
    try:
        at = int(m.get('sent_at') or 0) / 1000 or float(m['ts'])
    except (TypeError, ValueError):
        at = 0
    when = datetime.fromtimestamp(at, KST).strftime('%H:%M') if at else ''
    what = '사진' if m['photo'] else str(m['file'].get('name') or '파일')
    label = f'{what} · {when}' if when else what
    thumb = _thumb_file(r, c, m['file']['id']) if (want_thumb and m['photo']) else ''
    # 작은 그림을 누르면 미리보기 그림(160px)만 열린다 — 원본 파일로 바로 가는 링크를 따로 단다(12-04 부장님)
    try:
        file_link = str((c.files_info(file=m['file']['id']).get('file') or {}).get('permalink') or '')
    except Exception as exc:
        logger.info(f'[KAKAO] 답장 원래 사진 원본 링크 못 만듦 — 글 링크만: {_slack_error_code(exc) or exc}')
        file_link = ''
    return {'link': link, 'label': label, 'thumb': thumb, 'file_link': file_link,
            'file_label': '원본 크게 보기' if m['photo'] else '파일 열기'}


def preview_blocks(msg: str, thumb: str) -> Optional[list]:
    """'굵은 이름 / ↪ 답장 링크' 아래 왼쪽에 작은 그림, 그 아래 본문. 본문이 너무 길면 None(글만)."""
    lines = msg.split('\n')
    if len(lines) < 2 or not thumb:
        return None
    rest = '\n'.join(lines[2:]).strip()
    if len(rest) > 2900 or len(lines[0]) + len(lines[1]) > 2900:
        return None
    blocks = [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': lines[0] + '\n' + lines[1]}},
              {'type': 'image', 'slack_file': {'id': thumb}, 'alt_text': '답장한 원래 사진'}]
    if rest:
        blocks.append({'type': 'section', 'text': {'type': 'mrkdwn', 'text': rest}})
    return blocks


# ── 슬랙 이모지 → 카톡 공감 (12-04 부장님) ─────────────────────────────────
K_POSTED = 'kakao:posted:'            # string(JSON) — 카톡에서 와 슬랙에 올린 글(채널:ts) → 카톡 방·보낸 사람·글
POSTED_TTL = 7 * 86400


def remember_posted(r, channel, ts, rec: dict, text, media: bool) -> None:
    """올린 글의 카톡 쪽 정보를 남긴다 — 직원이 슬랙에서 이모지를 달면 카톡의 그 말풍선을 찾게. 실패해도 올리기는 그대로."""
    if not ts or ts == 'shared':
        return
    try:
        r.set(f'{K_POSTED}{channel}:{ts}', json.dumps(
            {'room': rec.get('room'), 'sender': rec.get('sender'), 'text': str(text or '')[:3000],
             'sent_at': rec.get('sent_at'), 'media': bool(media)}, ensure_ascii=False), ex=POSTED_TTL)
    except Exception as exc:
        logger.warning(f'[KAKAO] 올린 글 기록 실패(이 글엔 카톡 공감을 못 남김): {exc}')


def posted_message(r, channel, ts) -> Optional[dict]:
    raw = r.get(f'{K_POSTED}{channel}:{ts}')
    if not raw:
        return None
    try:
        return json.loads(raw)
    except Exception:
        return None


def _post(r, channel, sender, text, sent_at_ms, now, image, image_problem, payload, client, rec, notify,
          files=None, part='', media_note='') -> dict:
    """슬랙에 올리기. 사진 실패면 글만이라도 올리고, 영구 오류는 보관(kept), 일시 오류는 PostError."""
    c = client or _slack_client()
    uploads = list(files or [])
    if image:
        mime = str(payload.get('image_mime') or '')
        ext = next((e for e in ('png', 'gif', 'webp') if mime.endswith(e)), 'jpg')
        uploads.insert(0, {'content': image, 'filename': f'kakao_{int(now)}.{ext}', 'title': '카톡 사진'})
    # 사진·파일이 있거나(또는 깨졌거나) 하면 '사진 3장을 보냈습니다' 같은 알림 글자는 빼고 보낸 사람만
    reply_to = complete_reply(r, rec['room'], payload.get('reply_to'))
    try:
        qmedia = media_preview(r, c, channel, reply_to, want_thumb=not uploads)
    except Exception as exc:              # 미리보기는 덤 — 어떤 실패도 글 올리기를 막지 않는다
        logger.warning(f'[KAKAO] 답장 미리보기 실패 — 글자 인용으로: {exc}')
        qmedia = None
    low_res = bool(payload.get('low_res')) and bool(image)
    msg = format_text(sender, text, sent_at_ms, now, bool(uploads) or bool(image_problem), reply_to=reply_to,
                      media_note=media_note, part=part, quote_media=qmedia, low_res=low_res)
    try:
        if uploads:
            try:
                resp = c.files_upload_v2(channel=channel, initial_comment=msg, file_uploads=uploads)
                sts = _shared_ts(c, resp, channel)
                remember_posted(r, channel, sts, rec, text, True)
                remember_media(r, channel, sts, rec.get('sender'), rec.get('sent_at'), _uploaded_files(resp, uploads))
                return {'status': 'posted'}
            except Exception as exc:
                code = _slack_error_code(exc)
                if code in _PERMANENT_SLACK_ERRORS and code not in ('missing_scope',):
                    raise
                # 일시 오류(시간 초과·혼잡)면 폰이 다시 보내게 — 꺼낸 사진·파일은 다시 보내면 살릴 수 있다(2번까지)
                if files and code not in ('missing_scope',):
                    fk = (K_UPLOAD_FAIL + hashlib.sha1('\x1f'.join(
                        [rec['room'], rec['sender'], str(rec['sent_at']), part]).encode('utf-8', 'replace')).hexdigest())
                    try:
                        n = int(r.incr(fk))
                        r.expire(fk, 3600)
                    except Exception:
                        n = 99
                    if n < 3:
                        logger.warning(f'[KAKAO] 사진·파일 올리기 실패 {n}번째 — 폰이 다시 보냄: {code or exc}')
                        raise PostError(f'사진·파일 올리기 실패: {code or exc}') from exc
                logger.error(f'[KAKAO] 사진·파일 올리기 실패 — 글만 올림: {code or exc}')
                image_problem = '사진·파일을 슬랙에 올리지 못함'
                msg = format_text(sender, text, sent_at_ms, now, True, reply_to=reply_to, part=part,
                                  quote_media=qmedia)
        if image_problem:
            msg += f'\n_⚠️ {image_problem} — 카톡 방에서 사진을 확인해 주세요._'
        # 12-04 실시간 방식으로 바꿔 [답장] 버튼은 붙이지 않는다(채널에 바로 쓰면 카톡으로 감)
        blocks = preview_blocks(msg, (qmedia or {}).get('thumb')) if not uploads else None
        resp = None
        if blocks:
            for wait in (0, 2):           # 막 올린 그림은 슬랙이 처리하느라 잠깐 못 쓸 수 있다
                try:
                    time.sleep(wait)
                    resp = c.chat_postMessage(channel=channel, text=msg, blocks=blocks, unfurl_links=False,
                                              unfurl_media=False)
                    break
                except Exception as exc:
                    logger.warning(f'[KAKAO] 미리보기 붙인 답장 올리기 실패 — '
                                   f'{"다시" if not wait else "글만"}: {_slack_error_code(exc) or exc}')
        if resp is None:
            resp = c.chat_postMessage(channel=channel, text=msg, unfurl_links=False, unfurl_media=False)
        try:
            ts = resp.get('ts') if hasattr(resp, 'get') else None
        except Exception:
            ts = None
        # 글만 올라간 사진·파일 글(꺼내기 실패 안내)은 말풍선이 글이 아니라 공감 대상에서 뺀다
        remember_posted(r, channel, ts, rec, text, bool(image_problem) or bool(_NEEDS_FILE_RE.match(str(text or '').strip())))
        return {'status': 'posted'}
    except PostError:
        raise
    except Exception as exc:
        code = _slack_error_code(exc)
        if code in _PERMANENT_SLACK_ERRORS:
            _keep(r, dict(rec, reason=f'슬랙 오류 {code}'), now)
            logger.error(f'[KAKAO] 슬랙 영구 오류 {code} — 보관만 (채널={channel})')
            if notify:
                notify(f'kakao_slack_{code}',
                       f':rotating_light: 카톡 글을 슬랙 채널 <#{channel}>에 올리지 못했습니다(`{code}`). '
                       '봇이 채널에 초대돼 있는지·토큰이 살아 있는지 확인해 주세요. 글은 서버에 보관했습니다.')
            return {'status': 'kept', 'reason': f'slack:{code}'}
        raise PostError(f'슬랙 올리기 실패: {code or exc}') from exc


def reply_blocks(msg: str, sender, text):
    """카톡에서 온 글 + 오른쪽 [답장] 버튼(2단계). 글이 길어 칸에 안 들어가면 버튼 없이 글만(None)."""
    if len(msg) > 2900:
        return None
    value = json.dumps({'s': str(sender or '')[:80], 't': str(text or '')[:300]}, ensure_ascii=False)
    return [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': msg},
             'accessory': {'type': 'button', 'action_id': 'kakao_reply', 'value': value[:1900],
                           'text': {'type': 'plain_text', 'text': '답장'}}}]


def _keep(r, rec: dict, now: float) -> None:
    """슬랙에 못 올린 글 보관(14일, 최대 1000건). 다 차 가면 ERROR 로 알린다."""
    rec = dict(rec, received=int(now))
    r.lpush(K_UNMATCHED, json.dumps(rec, ensure_ascii=False, default=str))
    n = r.llen(K_UNMATCHED)
    if n >= 900:
        logger.error(f'[KAKAO] 보관 글이 {n}건 — 1000건 넘으면 오래된 것부터 지워집니다')
    r.ltrim(K_UNMATCHED, 0, 999)
    r.expire(K_UNMATCHED, UNMATCHED_TTL)


# ── 살아 있음 신호 ────────────────────────────────────────────────────────

_HB_FIELDS = ('battery', 'charging', 'network', 'listener', 'clicker', 'queue', 'app_version', 'oldest_queued')


def record_heartbeat(r, payload: dict, device: str, *, now: Optional[float] = None) -> None:
    now = time.time() if now is None else now
    data = {'ts': int(now), 'device': device}
    for f in _HB_FIELDS:
        if f in payload and payload.get(f) is not None:
            data[f] = str(payload.get(f))
    r.delete(K_HEARTBEAT)            # 빠진 칸에 예전 값이 남지 않게 통째로 바꾼다
    r.hset(K_HEARTBEAT, mapping=data)


def heartbeat_alerts(r, *, now: Optional[float] = None) -> list:
    """운영 감시(5분마다)가 부를 점검 — [(알림키, 글)] 목록. 신호를 한 번도 안 받았으면(앱 설치 전) 조용히."""
    now = time.time() if now is None else now
    hb = r.hgetall(K_HEARTBEAT) or {}
    if not hb.get('ts'):
        # 토큰이 설정돼 있으면 폰이 신호를 보내야 정상 — 한 번도 못 받았으면(토큰 틀림·Redis 비워짐·폰 꺼짐) 알린다
        if os.getenv('KAKAO_BRIDGE_TOKENS', '').strip():
            return [('kakao_hb_never',
                     ':warning: 카톡 봇 폰 신호를 아직 한 번도 받지 못했습니다 — 앱이 켜져 있는지, '
                     '앱의 비밀값이 서버와 같은지 확인해 주세요.')]
        return []
    out = []
    try:
        age = now - int(hb['ts'])
    except (TypeError, ValueError):
        age = 0
    if age > HEARTBEAT_STALE_SEC:
        out.append(('kakao_hb_stale',
                    f':rotating_light: 카톡 봇 폰 신호가 {int(age // 60)}분째 없습니다 — '
                    '폰이 꺼졌거나 앱이 멈췄는지 확인해 주세요. 그동안 거래처 카톡이 슬랙에 안 올라옵니다.'))
        return out          # 오래된 신호의 나머지 값은 믿을 수 없다
    if hb.get('listener') == 'false':
        out.append(('kakao_hb_listener',
                    ':warning: 카톡 봇 폰의 알림 읽기 권한이 꺼졌습니다 — 설정 → 알림 → 기기 및 앱 알림에서 다시 켜 주세요.'))
    # 보내기(접근성) 권한 — 0.4 부터 신호에 실림. 칸이 없는 옛 앱은 건너뜀
    if hb.get('clicker') == 'false':
        out.append(('kakao_hb_clicker',
                    ':warning: 카톡 봇 폰의 보내기 권한(접근성)이 꺼져 있어 슬랙에서 카톡으로 보낼 수 없습니다 — '
                    "'카톡 연결' 앱의 [보내기 권한(접근성) 설정 열기]에서 다시 켜 주세요."))
    # 데이터 전환은 바뀔 때 한 번만(30분마다 되풀이하면 소음) — 와이파이로 돌아오면 표시를 지운다
    if hb.get('network') == 'cellular':
        if r.set(K_CELL_ALERTED, '1', nx=True, ex=6 * 3600):   # 6시간 넘게 데이터면 한 번 더
            out.append(('kakao_hb_cellular',
                        ':information_source: 카톡 봇 폰이 와이파이 대신 데이터로 동작 중입니다 — 사무실 와이파이를 확인해 주세요.'))
    elif hb.get('network') == 'wifi':
        r.delete(K_CELL_ALERTED)
    try:
        batt = int(float(hb.get('battery') or 100))
    except ValueError:
        batt = 100
    if batt <= 20 and hb.get('charging') == 'false':
        out.append(('kakao_hb_battery',
                    f':battery: 카톡 봇 폰 배터리가 {batt}%이고 충전 중이 아닙니다 — 충전기를 확인해 주세요.'))
    try:
        oldest = int(float(hb.get('oldest_queued') or 0))
    except ValueError:
        oldest = 0
    if oldest and now - oldest / 1000 > 10 * 60:
        out.append(('kakao_hb_queue',
                    f':warning: 카톡 봇 폰에 서버로 못 보낸 글이 {hb.get("queue", "?")}건 쌓여 있습니다'
                    f'({int((now - oldest / 1000) // 60)}분째) — 서버 또는 슬랙 연결을 확인해 주세요.'))
    return out
