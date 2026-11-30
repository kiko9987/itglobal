"""재시작 중 받아 둔 슬랙 버튼 누름 이어서 처리(11-30 부장님 — '사진 이어받기처럼').

tools/slack_standby.py(대기 수신기)가 본 서버가 꺼져 있는 동안 받은 '메시지 안 버튼 누름'을
instance/slack_standby/inbox 에 파일로 남긴다. 본 서버가 켜지면 스케줄러가 15초마다 이 함수를 부른다.

  - 전자결재 [승인]·[최종 승인] (10분 이내) → 누른 그대로 처리(apply_action, 누른 사람이 본 수정 회차 확인).
    그 사이 고쳐졌거나 이미 처리된 결재면 처리하지 않고 이유를 알린다.
  - 그 밖의 버튼 → 처리하지 않고 "한 번 더 눌러 주세요"만(창을 여는 버튼은 슬랙이 3초만 기다려 다시 열 수 없고,
    다른 봇 버튼은 늦게 처리하면 그 사이 바뀐 상태를 덮을 수 있다).
  - 알림은 누른 사람에게만 보이는 글(response_url, 30분 유효)로 보낸다.
처리한 파일은 done/ 으로 옮기고 7일 뒤 지운다. 같은 파일을 두 번 처리하지 않게 먼저 work/ 로 옮긴 뒤 처리한다.
"""
import json
import logging
import os
import time
from pathlib import Path
from typing import Optional
from urllib.parse import parse_qs

logger = logging.getLogger(__name__)
_LOG = '[슬랙 대기 수신]'

ROOT = Path(__file__).resolve().parents[2]
BASE = ROOT / 'instance' / 'slack_standby'
REPLAY_MAX_AGE = 10 * 60        # 승인 이어서 처리 — 10분 넘은 누름은 하지 않음
NOTICE_MAX_AGE = 25 * 60        # response_url 은 30분 유효
KEEP_DONE_DAYS = 7
EAP_PATH = '/slack/eapproval-events'
EAP_REPLAY = {'eap_approve': 'approve', 'eap_final': 'final'}

MSG_RETRY = '⏳ 방금 서버가 다시 켜지는 중이라 누르신 버튼을 처리하지 못했어요. 한 번 더 눌러 주세요.'


def _dirs(base: Path):
    return base / 'inbox', base / 'work', base / 'done'


def _respond(url: str, text: str) -> bool:
    if not url:
        return False
    try:
        import requests
        r = requests.post(url, json={'response_type': 'ephemeral', 'replace_original': False, 'text': text},
                          timeout=10)
        if r.status_code != 200:
            logger.warning(f'{_LOG} 안내 보내기 실패 {r.status_code}: {r.text[:120]}')
            return False
        return True
    except Exception as exc:
        logger.warning(f'{_LOG} 안내 보내기 실패: {exc}')
        return False


def _payload(rec: dict) -> dict:
    form = parse_qs(rec.get('body') or '')
    return json.loads((form.get('payload') or ['{}'])[0] or '{}')


def _eap_replay(action: str, value: str, uid: str) -> str:
    """승인 이어서 처리 — 누른 사람에게 보여 줄 글."""
    from dashboard.services import e_approval as ea
    from dashboard.blueprints.slack_eapproval import apply_action
    aid, rev = ea.parse_button_value(value)
    word = '최종 승인' if action == 'final' else '승인'
    msg = apply_action(action, aid, uid, expected_rev=rev)
    if msg:
        return f'🔒 서버가 다시 켜지는 동안 누르신 #{aid} {word}은 처리하지 못했어요 — {msg}'
    return f'✅ 서버가 다시 켜지는 동안 누르신 #{aid} {word}을 이어서 처리했어요.'


def handle_record(rec: dict, now: Optional[float] = None) -> str:
    """파일 하나 처리. 무엇을 했는지 짧은 말(로그용)."""
    now = now or time.time()
    age = now - float(rec.get('received_at') or 0)
    p = _payload(rec)
    uid = (p.get('user') or {}).get('id', '')
    url = p.get('response_url', '')
    acts = [a for a in (p.get('actions') or []) if not a.get('url')]   # 링크 버튼은 이미 열렸다
    if not acts:
        return 'link'
    a = acts[0]
    aid_ = a.get('action_id', '')
    if rec.get('path') == EAP_PATH and aid_ in EAP_REPLAY and age <= REPLAY_MAX_AGE:
        try:
            text = _eap_replay(EAP_REPLAY[aid_], a.get('value', ''), uid)
        except Exception as exc:
            logger.error(f'{_LOG} 승인 이어서 처리 실패 ({a.get("value")}): {exc}', exc_info=True,
                         extra={'force_alert': True})
            text = MSG_RETRY
        _respond(url, text)
        return f'replay {aid_} {a.get("value")} user={uid}: {text}'
    if age <= NOTICE_MAX_AGE:
        _respond(url, MSG_RETRY)
        return f'notice {aid_} user={uid}'
    return f'too old {aid_} user={uid}'


def replay_inbox(base: Path = None, now: Optional[float] = None) -> int:
    """inbox 에 쌓인 누름을 처리. 처리한 개수."""
    inbox, work, done = _dirs(base or BASE)
    if not inbox.exists():
        return 0
    work.mkdir(parents=True, exist_ok=True)
    done.mkdir(parents=True, exist_ok=True)
    n = 0
    for f in sorted(inbox.glob('*.json')):
        claimed = work / f.name
        try:
            os.replace(f, claimed)          # 먼저 옮긴 쪽만 처리 — 두 번 처리 막기
        except OSError:
            continue
        try:
            rec = json.loads(claimed.read_text(encoding='utf-8'))
            what = handle_record(rec, now)
            logger.info(f'{_LOG} {claimed.name} {rec.get("path")} → {what}')
        except Exception as exc:
            logger.error(f'{_LOG} {claimed.name} 처리 실패: {exc}', exc_info=True, extra={'force_alert': True})
        try:
            os.replace(claimed, done / claimed.name)
        except OSError:
            pass
        n += 1
    cutoff = (now or time.time()) - KEEP_DONE_DAYS * 86400
    for f in done.glob('*.json'):
        try:
            if f.stat().st_mtime < cutoff:
                f.unlink()
        except OSError:
            pass
    return n
