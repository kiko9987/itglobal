# -*- coding: utf-8 -*-
"""카카오톡 채팅 알림 봇 — 슬랙 → 카톡 보내기 버튼·창 (2단계, 2026-12-04).

입구: 채널 고정 카드 [카톡 보내기] · 카톡에서 온 글마다 [답장].
창에서 글·파일을 받아 보낼 줄에 넣고 채널에 상태 카드를 올린다. 실제 보내기는 봇 폰(services/kakao_send.py).
보내기는 인사카드에 연결된 직원 계정만 — 거래처 방에 이름이 붙어 나가므로.
"""
import json

from dashboard.services import kakao_send as ks
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
_LOG = '[SLACK/카톡]'


def _redis():
    from dashboard.utils.redis_client import get_redis_client
    return get_redis_client().redis


def _plain(t: str) -> dict:
    return {'type': 'plain_text', 'text': t, 'emoji': True}


def send_view(meta: dict) -> dict:
    blocks = [{'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': f"받는 카톡 방: *{ks._esc(meta['room'])}*"}]}]
    rt = meta.get('reply_to') or {}
    if rt.get('sender'):
        blocks.append({'type': 'section', 'text': {
            'type': 'mrkdwn', 'text': f"↩ *{ks._esc(rt['sender'])}*님 글에 답장\n{ks._quote(rt.get('text') or '', 200)}"}})
    blocks += [
        {'type': 'input', 'block_id': 'text', 'optional': True, 'label': _plain('보낼 글'),
         'hint': _plain("카톡에는 '[내 이름] 글' 모양으로 갑니다."),
         'element': {'type': 'plain_text_input', 'action_id': 'text', 'multiline': True,
                     'max_length': ks.MAX_TEXT}},
        {'type': 'input', 'block_id': 'files', 'optional': True, 'label': _plain('파일 (사진·PDF 등 10개까지)'),
         'element': {'type': 'file_input', 'action_id': 'files', 'max_files': ks.MAX_FILES}},
    ]
    return {'type': 'modal', 'callback_id': ks.V_SEND, 'title': _plain('카톡 보내기'),
            'submit': _plain('보내기'), 'close': _plain('닫기'),
            'private_metadata': json.dumps(meta, ensure_ascii=False)[:3000], 'blocks': blocks}


def _staff_name(client, user_id: str):
    """인사카드에 연결된 직원 이름만. 연결 안 된 계정은 '' (보내기 막음), 조회 자체가 실패하면 None."""
    try:
        from dashboard.services import hr as _hr
        card = _hr.find_by_slack(user_id)
    except Exception as exc:
        logger.error(f'{_LOG} 인사카드 찾기 실패 ({user_id}): {exc}')
        return None
    if card and (card.get('name') or '').strip():
        return card['name'].strip()
    return ''


_NOT_STAFF = '인사카드에 슬랙 계정이 연결된 직원만 카톡으로 보낼 수 있습니다. 관리자에게 연결을 요청해 주세요.'
_LOOKUP_FAIL = '직원 확인 중 오류가 났습니다. 잠시 뒤 다시 해 주세요.'


def _ephemeral(client, channel: str, user: str, text: str) -> None:
    try:
        client.chat_postEphemeral(channel=channel, user=user, text=text)
    except Exception as exc:
        logger.warning(f'{_LOG} 안내 메시지 실패: {exc}')


def _open(client, body: dict, reply_to=None) -> None:
    channel = (body.get('channel') or {}).get('id') or ''
    user = (body.get('user') or {}).get('id') or ''
    room = ks.room_for_channel(channel)
    if not room:
        _ephemeral(client, channel, user, '이 채널은 카톡 방과 이어져 있지 않습니다.')
        return
    if not ks.send_enabled(channel):
        _ephemeral(client, channel, user, '이 채널은 아직 카톡 보내기를 켜지 않았습니다(시험 중). 카톡 방에서 직접 보내 주세요.')
        return
    meta = {'channel': channel, 'room': room, 'reply_to': reply_to}
    client.views_open(trigger_id=body['trigger_id'], view=send_view(meta))


def _queue_job(client, channel, room, user, name, text, files, reply_to) -> None:
    import time
    job = None
    try:
        r = _redis()
        job = ks.new_job(channel=channel, room=room, user_id=user, name=name, text=text, files=files,
                         reply_to=reply_to, now=time.time())
        job['card_ts'] = ks.post_card(job, client)
        ks.enqueue(r, job)
        logger.info(f"{_LOG} 보낼 줄에 넣음 — {name} → {room!r} (작업={job['id']}, 파일 {len(job['files'])}개)")
    except Exception as exc:
        logger.error(f'{_LOG} 보낼 줄에 넣기 실패: {exc}', exc_info=True)
        if job and job.get('card_ts'):
            job.update(status=ks.ST_FAILED, error='접수하지 못함(서버 저장소 오류)')
            ks.update_card(job, client)
        _ephemeral(client, channel, user, ':warning: 카톡 보내기를 접수하지 못했습니다. 잠시 뒤 다시 해 주세요.')


def register_kakao_handlers(app) -> None:

    @app.action(ks.A_COMPOSE)
    def handle_compose(ack, body, client):
        ack()
        try:
            _open(client, body)
        except Exception as exc:
            logger.error(f'{_LOG} 보내기 창 열기 실패: {exc}', exc_info=True)

    @app.action(ks.A_REPLY)
    def handle_reply(ack, body, client):
        ack()
        try:
            act = (body.get('actions') or [{}])[0]
            try:
                rt = json.loads(act.get('value') or '{}')
            except Exception:
                rt = {}
            rt = {'sender': str(rt.get('s') or '')[:80], 'text': str(rt.get('t') or '')[:300]}
            _open(client, body, reply_to=rt)
        except Exception as exc:
            logger.error(f'{_LOG} 답장 창 열기 실패: {exc}', exc_info=True)

    @app.view(ks.V_SEND)
    def handle_send(ack, body, client, view):
        user = (body.get('user') or {}).get('id') or ''
        try:
            meta = json.loads(view.get('private_metadata') or '{}')
        except Exception:
            meta = {}
        vals = (view.get('state') or {}).get('values') or {}
        text = ((vals.get('text') or {}).get('text') or {}).get('value') or ''
        files = ((vals.get('files') or {}).get('files') or {}).get('files') or []
        problem = ks.validate(text, files)
        if problem:
            ack(response_action='errors', errors={'text': problem})
            return
        channel = meta.get('channel') or ''
        room = ks.room_for_channel(channel)
        if not room or room != meta.get('room') or not ks.send_enabled(channel):
            ack(response_action='errors', errors={'text': '이 채널과 이어진 카톡 방이 바뀌었습니다. 창을 닫고 다시 열어 주세요.'})
            return
        name = _staff_name(client, user)
        if not name:
            ack(response_action='errors', errors={'text': _LOOKUP_FAIL if name is None else _NOT_STAFF})
            return
        # 같은 창이 두 번 제출돼도(응답이 늦어 다시 누름) 한 번만 — 창 id 로 자리 잡기
        try:
            first = _redis().set(ks.K_VIEW + str(view.get('id') or ''), '1', nx=True, ex=600)
        except Exception as exc:
            logger.error(f'{_LOG} 창 중복 확인 실패: {exc}')
            ack(response_action='errors', errors={'text': '서버 저장소 오류로 접수하지 못했습니다. 잠시 뒤 다시 해 주세요.'})
            return
        ack()
        if not first:
            logger.warning(f'{_LOG} 같은 창이 또 제출됨 — 무시 ({user})')
            return
        # 카드 올리기·줄 넣기는 응답(3초) 밖에서 — 늦으면 슬랙이 창을 닫지 않아 다시 누르게 된다
        import threading
        threading.Thread(target=_queue_job, daemon=True,
                         args=(client, channel, room, user, name, text, files, meta.get('reply_to'))).start()

    @app.action(ks.A_RESEND)
    def handle_resend(ack, body, client):
        ack()
        channel = (body.get('channel') or {}).get('id') or ''
        user = (body.get('user') or {}).get('id') or ''
        try:
            nm = _staff_name(client, user)
            if not nm:
                _ephemeral(client, channel, user, _LOOKUP_FAIL if nm is None else _NOT_STAFF)
                return
            import time
            job_id = ((body.get('actions') or [{}])[0]).get('value') or ''
            r = _redis()
            problem = ks.resend(r, job_id, time.time())
            if problem:
                _ephemeral(client, channel, user, problem)
                return
            job = ks.load_job(r, job_id)
            if job:
                ks.update_card(job, client)
        except Exception as exc:
            logger.error(f'{_LOG} 다시 보내기 실패: {exc}', exc_info=True)
            _ephemeral(client, channel, user, ':warning: 다시 보내기를 접수하지 못했습니다.')
