# -*- coding: utf-8 -*-
"""서버 재시작 승인 요청 — 승인자 슬랙 DM 에 [지금 재시작] [취소] 카드를 띄워 달라고 서버에 의뢰한다.

사용:  .venv/Scripts/python.exe scripts/request_restart.py "문서 변환 봇 조각 파일 반영"
       (대기 중인 요청이 있으면 서버가 이유만 덧붙이고 같은 카드를 갱신)
       .venv/Scripts/python.exe scripts/request_restart.py --status   # 현재 요청 상태

2026-12-05 부터: 요청 기록은 SYSTEM·관리자만 쓸 수 있는 워치독 폴더에 있어 이 스크립트(일반 사용자)는
기록을 직접 쓰지 않는다. 배포 폴더 instance/restart_inbox 에 '의뢰 쪽지'(이유 한 줄)만 남기고, 서버가
15초 안에 읽어 기록 저장 + 카드 발송을 한다. 이 스크립트는 슬랙에 직접 보내지 않는다.
승인되면 SYSTEM 워치독(watchdog.ps1)이 1분 안에 재시작하고 카드에 결과를 적는다.
create_app() 은 부르지 않는다(스케줄러 이중 기동 방지).
"""
import json
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

WAIT_SEC = 60


def deploy_root() -> Path:
    """배포 폴더(서버가 도는 본 저장소). worktree 에서 돌려도 쪽지는 서버가 보는 곳에 둬야 한다."""
    try:
        out = subprocess.run(['git', '-C', str(ROOT), 'rev-parse', '--path-format=absolute', '--git-common-dir'],
                             capture_output=True, timeout=10).stdout.decode('utf-8', 'replace').strip()
        if out:
            return Path(out).parent
    except (OSError, subprocess.SubprocessError):
        pass
    if '.claude' in ROOT.parts and 'worktrees' in ROOT.parts:
        raise SystemExit('배포 폴더를 찾지 못했어요(git 실행 실패) — 배포 폴더에서 다시 실행해 주세요.')
    return ROOT


def _load_env(root: Path):
    env_path = root / '.env'
    if not env_path.exists():
        return
    for line in env_path.read_text(encoding='utf-8').splitlines():
        line = line.strip()
        if not line or line.startswith('#') or '=' not in line:
            continue
        key, _, val = line.partition('=')
        val = val.split(' #')[0].strip().strip('"').strip("'")
        os.environ.setdefault(key.strip(), val)


def _describe(req: dict) -> str:
    return (f"요청 {req.get('id')} ({req.get('status')}) — 커밋 {len(req.get('commits') or [])}개, "
            f"빌드 필요 {'예' if req.get('build_needed') else '아니오'}")


def main(argv, wait_sec: float = WAIT_SEC, poll_sec: float = 2.0):
    root = deploy_root()
    _load_env(root)
    from dashboard.services import restart_request as rr

    if argv[:1] == ['--status']:
        print(json.dumps(rr.load_request(), ensure_ascii=False, indent=1))
        return 0
    reason = ' '.join(argv).strip()
    if not reason:
        print('사용: request_restart.py "재시작 이유"')
        return 2

    active = rr.active_request()
    if active and active.get('status') in ('approved', 'running'):
        print(f"이미 {active['status']} 상태인 재시작이 있어요 — 끝난 뒤 다시 요청하세요.")
        return 1

    inbox = Path(os.getenv('ITG_RESTART_INBOX') or (root / 'instance' / 'restart_inbox'))
    tid = rr.submit_ticket(reason, inbox)
    print(f'의뢰 쪽지를 남겼어요({tid[:8]}). 서버가 받아 카드를 보내는지 기다려요…')

    entry = None
    deadline = time.time() + wait_sec
    while time.time() < deadline:
        entry = rr.load_seen().get(tid)
        if entry and entry.get('message') != '처리 중':
            break
        time.sleep(poll_sec)
    try:
        rr.ticket_path(tid, inbox).unlink()        # 쪽지 정리는 남긴 쪽이 한다(서버는 지우지 않음)
    except OSError:
        pass
    if not entry or entry.get('message') == '처리 중':
        entry = rr.load_seen().get(tid) or entry      # 지우기 직전에 서버가 집어 갔을 수 있다

    if entry and entry.get('ok'):
        req = rr.load_request() or {}
        print(_describe(req) if req.get('id') == entry.get('request')
              else f"요청 {entry.get('request')} ({entry.get('status')})")
        return 0
    if entry and entry.get('message') != '처리 중':
        print(f"서버가 요청을 만들지 못했어요: {entry.get('message')}")
        return 1
    if entry:
        print("서버가 아직 처리 중이에요 — 잠시 뒤 '--status' 로 확인해 주세요.")
        return 1
    print('서버가 쪽지를 읽지 않아 의뢰를 거둬들였어요(서버가 꺼져 있거나 재시작 중일 수 있어요). '
          '늦게 카드가 뜨지는 않아요. 서버가 켜진 뒤 다시 요청해 주세요.')
    return 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
