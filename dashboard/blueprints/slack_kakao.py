# -*- coding: utf-8 -*-
"""카카오톡 채팅 알림 봇 — 슬랙 → 카톡 보내기 (2단계, 2026-12-04).

실시간 방식(12-04 부장님 결정): 카톡 방과 이어진 채널에 **바로 쓴 글**(사진·파일 포함)은 그대로 카톡 방으로 간다.
스레드 댓글·봇 글·고친 글은 가지 않는다. 상태는 그 글의 이모지(⏳ → ✅ / ⚠️ / ❔)로, 실패면 스레드에 [다시 보내기].
처음 만든 버튼·창 방식([카톡 보내기]·[답장])의 처리는 이미 올라간 버튼이 눌려도 되게 남겨 둔다.
실제 보내기는 봇 폰(services/kakao_send.py). 보내기는 인사카드에 연결된 직원 계정만 — 거래처 방에 이름이 붙어 나가므로.
"""
import html
import json
import re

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
    """카톡에 붙일 직원 이름 '주영민 매니저'(인사카드 이름 + 직책, 직책 없으면 직급) — 12-04 부장님.
    인사카드에 연결 안 된 계정은 '' (보내기 막음), 조회 자체가 실패하면 None."""
    try:
        from dashboard.services import hr as _hr
        card = _hr.find_by_slack(user_id)
    except Exception as exc:
        logger.error(f'{_LOG} 인사카드 찾기 실패 ({user_id}): {exc}')
        return None
    if card and (card.get('name') or '').strip():
        return ks.staff_label(card)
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


_LINK_RE = re.compile(r'<([^<>|]+)(?:\|([^<>]*))?>')


def slack_to_plain(text: str, client=None) -> str:
    """슬랙 글 → 카톡에 보낼 보통 글. <주소|글자>·<@사람>·<#채널|이름>·&amp; 같은 슬랙 표기를 푼다."""
    def sub(m):
        target, label = m.group(1), m.group(2)
        if target.startswith('@'):
            name = ''
            if client is not None:
                try:
                    prof = (client.users_info(user=target[1:]).get('user') or {}).get('profile') or {}
                    name = prof.get('display_name') or prof.get('real_name') or ''
                except Exception:
                    name = ''
            return '@' + (name or label or '')
        if target.startswith('#'):
            return '#' + (label or '')
        if target.startswith('!'):
            return '@' + (label or target[1:].split('^')[0])
        if target.startswith('mailto:'):
            return label or target[7:]
        if label and label != target:
            return f'{label} ({target})'
        return target
    return html.unescape(_LINK_RE.sub(sub, text or ''))


# 카톡으로 보내지 않는 글 종류 — 봇 글·입장·고친 글·지운 글 등. 보통 글(None)과 파일 올림(file_share)만 보낸다.
_SEND_SUBTYPES = (None, 'file_share')


def handle_channel_message(event: dict, client) -> None:
    """채널에 바로 쓴 글 → 카톡 보낼 줄. 조건에 안 맞으면 조용히 넘긴다(채널의 다른 글)."""
    channel = event.get('channel') or ''
    if event.get('subtype') not in _SEND_SUBTYPES or event.get('bot_id'):
        return
    if event.get('thread_ts') and event.get('thread_ts') != event.get('ts'):
        return                                   # 스레드 댓글 — 내부용, 카톡으로 안 감
    room = ks.room_for_channel(channel)
    if not room or not ks.send_enabled(channel):
        return
    user = event.get('user') or ''
    ts = event.get('ts') or ''
    text = slack_to_plain(event.get('text') or '', client)
    files = [f for f in (event.get('files') or []) if f.get('mode') != 'tombstone']
    r = _redis()
    # 같은 글로 두 번 만들지 않게(슬랙 재전송·서버 두 개) — 글 ts 로 자리 잡기
    if not r.set(f'{ks.K_VIEW}msg:{channel}:{ts}', '1', nx=True, ex=86400):
        return
    name = _staff_name(client, user)
    job = ks.new_job(channel=channel, room=room, user_id=user, name=name or '', text=text, files=files,
                     reply_to=None, now=__import__('time').time(), msg_ts=ts)
    problem = None if name else (_LOOKUP_FAIL if name is None else _NOT_STAFF)
    problem = problem or ks.validate(text, files)
    if problem:
        job.update(status=ks.ST_FAILED, error=problem)
        ks.save_job(r, job)
        ks.update_card(job, client, r)
        logger.warning(f'{_LOG} 채널 글을 카톡으로 보내지 않음 — {problem} ({user}, {channel})')
        return
    ks.enqueue(r, job)
    ks.update_card(job, client, r)
    logger.info(f"{_LOG} 채널 글 → 보낼 줄 — {name} → {room!r} (작업={job['id']}, 파일 {len(job['files'])}개)")


def handle_reaction(event: dict, client) -> None:
    """카톡에서 와 올라간 글에 직원이 이모지를 달면 → 봇 폰이 카톡의 그 말풍선에 공감을 남긴다(12-04 부장님).
    한 방향만(카톡 공감은 알림이 오지 않아 슬랙으로 못 옮김). 글 하나에 한 번만 — 같은 공감을 또 누르면 카톡에선 취소된다.
    이모지를 빼도 카톡 공감은 그대로 둔다."""
    item = event.get('item') or {}
    if item.get('type') != 'message':
        return
    channel, ts = item.get('channel') or '', item.get('ts') or ''
    room = ks.room_for_channel(channel)
    if not room or not ks.send_enabled(channel):
        return
    rt = ks.reaction_target(event.get('reaction'))
    label = rt['label'] if rt else None
    if not label:
        return                                   # 카톡에 없는 이모지 — 옮기지 않음
    from dashboard.services import kakao_bridge as kb
    r = _redis()
    target = kb.posted_message(r, channel, ts)
    if not target or target.get('room') != room:
        return                                   # 카톡에서 온 글이 아님(직원 글·봇 안내 등)
    user = event.get('user') or ''
    if target.get('media') or not (target.get('text') or '').strip():
        _ephemeral(client, channel, user, '사진·파일 글에는 아직 카톡 공감을 남길 수 없습니다. 글에만 남길 수 있습니다.')
        return
    if not r.set(f'{ks.K_REACTED}{channel}:{ts}', label, nx=True, ex=ks.JOB_TTL):
        return                                   # 이미 남김 — 두 번 누르면 카톡에서 취소되므로
    import time
    job = ks.new_react_job(channel=channel, room=room, user_id=user, label=label, target=target, now=time.time(),
                               msg_ts=ts, names=rt['names'], fallback=rt['fallback'])
    ks.enqueue(r, job)
    logger.info(f"{_LOG} 카톡 공감 줄에 넣음 — {label} → {room!r} (작업={job['id']})")


def register_kakao_handlers(app) -> None:

    @app.event('reaction_added')
    def handle_reaction_added(event, client):
        try:
            handle_reaction(event, client)
        except Exception as exc:
            logger.error(f'{_LOG} 이모지 → 카톡 공감 처리 실패: {exc}', exc_info=True)

    @app.event('reaction_removed')
    def handle_reaction_removed(event):
        return                                   # 카톡 공감은 빼지 않는다(받기만 해서 슬랙 경고가 안 뜨게)

    @app.event('message')
    def handle_message(event, client):
        try:
            handle_channel_message(event, client)
        except Exception as exc:
            logger.error(f'{_LOG} 채널 글 처리 실패 — 카톡으로 안 갔을 수 있음: {exc}', exc_info=True)
            try:   # 글쓴이가 알 수 있게 ⚠️ 라도
                client.reactions_add(channel=event.get('channel'), timestamp=event.get('ts'), name=ks.RX_FAIL)
            except Exception:
                pass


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
                ks.update_card(job, client, r)
        except Exception as exc:
            logger.error(f'{_LOG} 다시 보내기 실패: {exc}', exc_info=True)
            _ephemeral(client, channel, user, ':warning: 다시 보내기를 접수하지 못했습니다.')
