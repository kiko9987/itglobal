# -*- coding: utf-8 -*-
"""슬랙 → 카톡 업무 단톡방 보내기 (2단계, 2026-12-04).

설계: docs/designs/kakao-slack-bridge-design-2026-12-03.md 5장.

흐름: 슬랙 [카톡 보내기]/[답장] 창 → 보낼 줄(Redis) + 채널에 상태 카드 → 봇 폰이 15초마다 가져감
      → 폰이 카톡 '공유하기'로 넘기고 방을 눌러 보냄 → 결과를 알려 오면 상태 카드를 바꾼다.

거래처에 같은 글이 두 번 가지 않게:
- 폰은 한 번에 한 건만 가져간다. 가져간 뒤 결과가 없으면(앱이 멈춤 등) 저절로 다시 보내지 않고
  '갔는지 모름'으로 두어 사람이 카톡 방을 보고 [다시 보내기]를 누르게 한다.
- 폰이 '보내기 버튼을 누르기 전'에 실패했다고 알려 온 경우만 저절로 다시 시도한다(3번까지).
- 글·파일을 여러 번에 나눠 보내므로(글 → 사진 묶음 → 파일 하나씩) 끝난 단계는 기록해 두고 다시 보낼 때 건너뛴다.
"""

from __future__ import annotations

import json
import os
import time
import uuid
from datetime import datetime
from typing import Optional

from dashboard.services.kakao_bridge import KST, ROOM_CHANNELS, _esc, _slack_error_code, remember_recent
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

K_JOB = 'kakao:job:'                  # string(JSON) — 보낼 작업 하나
K_QUEUE = 'kakao:send_queue'          # list — 기다리는 작업 id (왼쪽부터 꺼냄)
K_ACTIVE = 'kakao:send_active'        # string — 폰이 지금 처리 중인 작업 id
K_PIN = 'kakao:pin:'                  # string — 채널별 고정 카드 ts
K_OPEN = 'kakao:send_open'           # set — 끝나지 않은 작업 id (빠진 작업 찾기)
K_RESEND_LOCK = 'kakao:resend_lock:'
K_VIEW = 'kakao:view:'                # 창 제출 한 번만(같은 창 두 번 제출 막기)

JOB_TTL = 60 * 60 * 24 * 14
LEASE_SEC = 5 * 60                    # 폰이 가져간 뒤 이 안에 결과가 없으면 '갔는지 모름'
MAX_AUTO_TRIES = 3
QUEUE_STALE_SEC = 10 * 60             # 이만큼 기다린 작업이 있으면 관리자 알림
MAX_FILES = 10
MAX_FILE_BYTES = 30 * 1024 * 1024
MAX_TEXT = 3000

A_COMPOSE = 'kakao_compose'
A_REPLY = 'kakao_reply'
A_RESEND = 'kakao_resend'
V_SEND = 'kakao_send'

ST_QUEUED, ST_SENDING, ST_SENT, ST_FAILED, ST_UNKNOWN = 'queued', 'sending', 'sent', 'failed', 'unknown'


def room_for_channel(channel: str) -> Optional[str]:
    for room, ch in ROOM_CHANNELS.items():
        if ch == channel:
            return room
    return None


def send_enabled(channel: str) -> bool:
    """보내기를 켠 채널인지 — .env KAKAO_SEND_CHANNELS(쉼표로 채널 ID, '*' = 연결된 채널 전부).
    시험방에서 확인한 뒤 거래처 채널을 하나씩 켜려고(12-04). 비어 있으면 아무 채널도 안 켬."""
    raw = os.getenv('KAKAO_SEND_CHANNELS', '').strip()
    if raw == '*':
        return True
    return channel in {c.strip() for c in raw.split(',') if c.strip()}


def staff_label(card: dict) -> str:
    """카톡 머리에 붙일 이름 — '주영민 매니저'. 직책(job_title)이 있으면 직책, 없으면 직급(job_rank).
    대표이사는 이름만(박용구 → '박용구', 12-04 부장님). 박정우는 직책 '실장'이 있어 '박정우 실장'."""
    name = (card.get('name') or '').strip()
    title = (card.get('job_title') or card.get('job_rank') or '').strip()
    if '대표' in title:
        title = ''
    return f'{name} {title}' if name and title else name


def kakao_text(name: str, text: str, files: Optional[list] = None) -> str:
    """카톡으로 갈 글. 글 없이 사진·파일만 올려도 누가 보냈는지 보이게 '[이름] 사진' 한 줄을 붙인다(12-04 부장님).
    폰은 글을 사진·파일보다 먼저 보내므로 이 줄이 사진 바로 앞에 온다."""
    body = (text or '').strip()
    if body:
        return f'[{name}] {body}'
    if not files:
        return ''
    n_img = sum(1 for f in files if str(f.get('mimetype') or f.get('mime') or '').startswith('image/'))
    n_etc = len(files) - n_img
    parts = []
    if n_img:
        parts.append('사진' if n_img == 1 else f'사진 {n_img}장')
    if n_etc:
        parts.append('파일' if n_etc == 1 else f'파일 {n_etc}개')
    return f'[{name}] ' + ', '.join(parts)


def _hm(epoch: float) -> str:
    return datetime.fromtimestamp(epoch, KST).strftime('%H:%M')


# ── 작업 저장 ────────────────────────────────────────────────────────────

def load_job(r, job_id: str) -> Optional[dict]:
    raw = r.get(K_JOB + str(job_id or ''))
    if not raw:
        return None
    try:
        return json.loads(raw)
    except Exception as exc:
        logger.error(f'[KAKAO/보내기] 작업 기록이 깨져 건너뜀 (작업={job_id}): {exc}')
        return None


def save_job(r, job: dict) -> None:
    r.set(K_JOB + job['id'], json.dumps(job, ensure_ascii=False), ex=JOB_TTL)
    # 끝나지 않은 작업 목록 — 줄·처리 중 어디에도 없는 작업(Redis 순단 등)을 감시가 찾게
    if job.get('status') in (ST_QUEUED, ST_SENDING):
        r.sadd(K_OPEN, job['id'])
    else:
        r.srem(K_OPEN, job['id'])


def new_job(*, channel: str, room: str, user_id: str, name: str, text: str, files: list,
            reply_to: Optional[dict], now: float, msg_ts: Optional[str] = None) -> dict:
    return {
        'id': uuid.uuid4().hex[:16],
        'channel': channel, 'room': room, 'user_id': user_id, 'name': name,
        'text': (text or '').strip(), 'kakao_text': kakao_text(name, text, files),
        'files': [{'id': f.get('id'), 'name': f.get('name') or f.get('title') or 'file',
                   'mime': f.get('mimetype') or 'application/octet-stream',
                   'size': int(f.get('size') or 0), 'url': f.get('url_private_download') or f.get('url_private')}
                  for f in (files or [])],
        'reply_to': reply_to or None,
        'status': ST_QUEUED, 'created': int(now), 'queued_at': int(now), 'tries': 0,
        'done_steps': [], 'card_ts': None, 'error': '', 'screens': None, 'attempt': '',
        'msg_ts': msg_ts,                # 채널에 바로 쓴 글(12-04 실시간 방식) — 상태는 그 글의 이모지로
        'note_ts': None,                 # 실패 안내 스레드 댓글
    }


# 슬랙 이모지 → 카톡 공감(12-04 부장님).
# 카톡 말풍선을 길게 누르면 빠른 줄 8개(폴드 실측 이름: 손하트·엄지척·하트·따봉·확인·웃음·놀라움·슬픔)와
# '리액션 메뉴'(더 많은 공감, 칸 이름은 확인 안 함)가 뜬다. 부장님 결정: 따로 조사하지 않고 아는 정보로만 맞춘다 →
#   names = 찾아볼 칸 이름(빠른 줄 → 리액션 메뉴 순), fallback = 못 찾으면 대신 누를 빠른 줄 공감('' = 아무것도 안 누름).
# 빠른 줄 이름은 폰 앱(KakaoClicker.reactionNames)이 label 로 안다.
_QUICK = {   # label: 슬랙 이모지 이름들 — 빠른 줄에 있어 확실한 것
    '하트': ('heart', 'hearts', 'heavy_heart_exclamation_mark_ornament', 'sparkling_heart', 'heartpulse', 'heartbeat',
            'revolving_hearts', 'gift_heart', 'red_heart'),
    '좋아요': ('+1', 'thumbsup'),
    '체크': ('white_check_mark', 'heavy_check_mark', 'ballot_box_with_check', 'check'),
    '웃음': ('laughing', 'satisfied', 'smile', 'grinning', 'smiley', 'grin'),
    '놀람': ('open_mouth', 'astonished', 'hushed', 'scream', 'exploding_head', 'flushed'),
    '슬픔': ('cry', 'sob', 'disappointed', 'pensive', 'slightly_frowning_face', 'white_frowning_face', 'worried'),
    '손하트': ('heart_hands',),
}
# 리액션 메뉴 칸 이름 — 12-04 시험 중 봇 폰 기록(폴드): 사랑·엄지척·체크·웃음·놀라움·슬픔 / 반했어·꺄·글썽·웃픔·축하해·고민 /
# 당혹·뽀뽀쪽·눈빛·군침·슬픔·삐질 / 선글라스·웩·분노·천사·데블·엄지내림 / 알겠어요·박수·기도·손바닥·근육·손하트.
# 색 하트·O·X 칸은 기록에 안 나옴(아래쪽이라 안 그려짐) → 짐작 이름, 못 찾으면 대신.
_MENU = {    # 슬랙 이모지 이름: (리액션 메뉴에서 찾아볼 이름들, 못 찾으면 대신할 빠른 줄 label)
    '-1': (('엄지내림',), ''),
    'thumbsdown': (('엄지내림',), ''),
    'eyes': (('눈빛',), ''),
    'ok_hand': (('알겠어요',), '좋아요'),
    'clap': (('박수',), '좋아요'),
    'pray': (('기도',), '좋아요'),
    'raised_hands': (('박수',), '좋아요'),
    'muscle': (('근육',), '좋아요'),
    'raised_hand': (('손바닥',), ''),
    'hand': (('손바닥',), ''),
    'wave': (('손바닥',), ''),
    'raised_back_of_hand': (('손바닥',), ''),
    'heart_eyes': (('반했어',), '하트'),
    'kissing_heart': (('뽀뽀쪽',), '하트'),
    'kissing_closed_eyes': (('뽀뽀쪽',), '하트'),
    'two_hearts': (('하트 두 개', '두 하트'), '하트'),
    'orange_heart': (('주황 하트', '주황색 하트'), '하트'),
    'yellow_heart': (('노란 하트', '노란색 하트'), '하트'),
    'green_heart': (('초록 하트', '초록색 하트'), '하트'),
    'blue_heart': (('파란 하트', '파란색 하트'), '하트'),
    'purple_heart': (('보라 하트', '보라색 하트'), '하트'),
    'broken_heart': (('깨진 하트', '상처'), ''),
    'joy': (('웃픔',), '웃음'),
    'rolling_on_the_floor_laughing': (('웃픔',), '웃음'),
    'sweat_smile': (('삐질',), '웃음'),
    'sweat': (('삐질',), ''),
    'yum': (('군침',), '웃음'),
    'drooling_face': (('군침',), ''),
    'pleading_face': (('글썽',), '슬픔'),
    'cold_sweat': (('당혹',), '놀람'),
    'confounded': (('당혹',), '놀람'),
    'partying_face': (('축하해',), ''),
    'tada': (('축하해',), ''),
    'thinking_face': (('고민',), ''),
    'sunglasses': (('선글라스',), ''),
    'nauseated_face': (('웩',), ''),
    'face_vomiting': (('웩',), ''),
    'rage': (('분노',), ''),
    'angry': (('분노',), ''),
    'innocent': (('천사',), ''),
    'smiling_imp': (('데블',), ''),
    'imp': (('데블',), ''),
    'xd': (('꺄',), '웃음'),
    'o': (('동그라미', '정답'), '체크'),
    'heavy_large_circle': (('동그라미', '정답'), '체크'),
    'x': (('엑스', '틀림'), ''),
    'negative_squared_cross_mark': (('엑스', '틀림'), ''),
}


def reaction_target(name: str) -> Optional[dict]:
    """슬랙 이모지 → {'label', 'names', 'fallback'}. 카톡에 맞출 게 없으면 None."""
    base = str(name or '').split('::')[0]          # 피부색 표시('+1::skin-tone-2') 떼기
    for label, names in _QUICK.items():
        if base in names:
            return {'label': label, 'names': [], 'fallback': ''}
    if base in _MENU:
        names, fb = _MENU[base]
        return {'label': names[0], 'names': list(names), 'fallback': fb}
    return None


def reaction_label(name: str) -> Optional[str]:
    t = reaction_target(name)
    return t['label'] if t else None


K_REACTED = 'kakao:reacted:'          # 슬랙 글 하나에 카톡 공감은 한 번만(같은 공감을 또 누르면 카톡에선 취소된다)


def new_react_job(*, channel: str, room: str, user_id: str, label: str, target: dict, now: float,
                  msg_ts: str = '', names=None, fallback: str = '') -> dict:
    job = new_job(channel=channel, room=room, user_id=user_id, name='', text='', files=[], reply_to=None, now=now)
    job.update(kind='react', react_ts=msg_ts,
               react={'label': label, 'names': list(names or []), 'fallback': fallback or '',
                      'sender': target.get('sender') or '',
                      'text': target.get('text') or '', 'sent_at': target.get('sent_at') or 0})
    return job


REACT_MIN_APP = (2, 10)  # 2.10 = 리액션 메뉴·대신 누르기·남은 메뉴 닫기(옛 앱은 모르는 이름을 따봉으로 누르거나 메뉴를 남긴다)


def _phone_can_react(r) -> bool:
    """봇 폰 앱이 공감을 아는 버전(2.10+)인지 — 옛 앱은 공감 작업을 '글 없는 보내기'로 알고 성공이라 답한다(12-04 실측)."""
    try:
        from dashboard.services.kakao_bridge import K_HEARTBEAT
        v = str(r.hget(K_HEARTBEAT, 'app_version') or '')
        return tuple(int(x) for x in v.split('.')[:2]) >= REACT_MIN_APP
    except Exception:
        return False


def _release_react(r, job: dict) -> None:
    """공감을 누르기 전에 실패한 작업 — 이모지를 다시 달면 다시 해 보게 '이미 남김' 표시를 푼다."""
    if job.get('kind') == 'react' and job.get('react_ts'):
        try:
            r.delete(f"{K_REACTED}{job['channel']}:{job['react_ts']}")
        except Exception:
            pass


def enqueue(r, job: dict, *, front: bool = False) -> None:
    save_job(r, job)
    (r.lpush if front else r.rpush)(K_QUEUE, job['id'])


def validate(text: str, files: list) -> Optional[str]:
    """창 제출 검사 — 문제가 있으면 사람이 읽을 문구."""
    if not (text or '').strip() and not files:
        return '보낼 글을 쓰거나 파일을 올려 주세요.'
    if len((text or '').strip()) > MAX_TEXT:
        return f'글이 너무 깁니다({MAX_TEXT}자까지).'
    if len(files or []) > MAX_FILES:
        return f'파일은 {MAX_FILES}개까지 보낼 수 있습니다.'
    big = [f.get('name') for f in files or [] if int(f.get('size') or 0) > MAX_FILE_BYTES]
    if big:
        return f'30MB 넘는 파일은 보낼 수 없습니다: {", ".join(map(str, big))[:150]}'
    return None


# ── 폰 쪽 ────────────────────────────────────────────────────────────────

def phone_view(job: dict) -> dict:
    """폰에 넘기는 모양 — 슬랙 주소·토큰 같은 건 빼고. attempt = 이번 시도 표(결과에 그대로 돌려받음)."""
    if job.get('kind') == 'react':
        return {'id': job['id'], 'room': job['room'], 'kind': 'react', 'attempt': job.get('attempt') or '',
                'react': job.get('react') or {}, 'text': '', 'files': [], 'done_steps': []}
    return {'id': job['id'], 'room': job['room'], 'text': job['kakao_text'], 'attempt': job.get('attempt') or '',
            'files': [{'idx': i, 'name': f['name'], 'mime': f['mime'], 'size': f['size']}
                      for i, f in enumerate(job['files'])],
            'done_steps': list(job.get('done_steps') or [])}


def progress(r, job_id: str, attempt: str, now: float) -> bool:
    """폰이 일하는 중이라는 신호 — 기한을 늘린다. 이 시도가 아직 유효하면 True(아니면 폰은 멈춘다)."""
    job = load_job(r, job_id)
    if not job or job.get('status') != ST_SENDING or job.get('attempt') != attempt:
        return False
    job['taken_at'] = int(now)
    save_job(r, job)
    return True


def expire_stale(r, now: float, client=None) -> Optional[dict]:
    """폰이 가져간 뒤 LEASE_SEC 동안 소식(진행 신호·결과)이 없는 작업 → '갔는지 모름'. 바뀐 작업을 돌려준다.
    덧붙여 줄·처리 중 어디에도 없는 작업(Redis 순단으로 빠진 것)을 되살리거나 '갔는지 모름'으로."""
    active = r.get(K_ACTIVE)
    changed = None
    if active:
        job = load_job(r, active)
        if not job or job.get('status') != ST_SENDING:
            r.delete(K_ACTIVE)
        elif now - float(job.get('taken_at') or 0) >= LEASE_SEC:
            changed = _mark_unknown(r, job, '폰이 5분 넘게 소식이 없음', client)
    try:
        queued_ids = set(r.lrange(K_QUEUE, 0, -1) or [])
        active = r.get(K_ACTIVE)
        for jid in list(r.smembers(K_OPEN) or []):
            if jid in queued_ids or jid == active:
                continue
            job = load_job(r, jid)
            if not job:
                r.srem(K_OPEN, jid)
                continue
            if job.get('status') == ST_QUEUED and now - float(job.get('queued_at') or now) > 60:
                logger.error(f'[KAKAO/보내기] 줄에서 빠진 작업을 다시 넣음 (작업={jid})')
                r.rpush(K_QUEUE, jid)
            elif job.get('status') == ST_SENDING and now - float(job.get('taken_at') or now) > 60:
                _mark_unknown(r, job, '처리 중 기록이 사라짐', client)
    except Exception as exc:
        logger.error(f'[KAKAO/보내기] 빠진 작업 찾기 실패: {exc}')
    return changed


def _mark_unknown(r, job: dict, why: str, client=None) -> dict:
    job.update(status=ST_UNKNOWN, error=why, finished=int(time.time()))
    save_job(r, job)
    if r.get(K_ACTIVE) == job['id']:
        r.delete(K_ACTIVE)
    logger.error(f"[KAKAO/보내기] 갔는지 모름 — {why} (작업={job['id']}, 방={job['room']!r})")
    update_card(job, client, r)
    return job


def take_next(r, now: float, client=None) -> Optional[dict]:
    """폰이 다음 작업을 가져간다. 앞 작업이 아직 '처리 중'이면 폰이 그걸 잃어버린 것(앱 재시작 등) —
    다시 넘기면 두 번 갈 수 있으므로 '갔는지 모름'으로 돌리고 다음 작업으로."""
    active = r.get(K_ACTIVE)
    if active:
        job = load_job(r, active)
        if job and job.get('status') == ST_SENDING:
            _mark_unknown(r, job, '폰이 앞 작업 결과 없이 다음 작업을 찾음(앱이 다시 켜졌을 수 있음)', client)
        else:
            r.delete(K_ACTIVE)
    while True:
        job_id = r.lpop(K_QUEUE)
        if not job_id:
            return None
        job = load_job(r, job_id)
        if not job or job.get('status') != ST_QUEUED:
            continue                     # 지워졌거나 이미 처리된 것 — 건너뜀
        if not ROOM_CHANNELS.get(job['room']) == job['channel'] or not send_enabled(job['channel']):
            job.update(status=ST_FAILED, error='연결표에 없는 방이거나 보내기가 꺼진 채널')   # 엉뚱한 방으로 가지 않게
            save_job(r, job)
            logger.error(f"[KAKAO/보내기] 연결표에 없는 방이라 보내지 않음 (작업={job_id}, 방={job['room']!r})")
            update_card(job, client, r)
            continue
        if job.get('kind') == 'react' and not _phone_can_react(r):
            job.update(status=ST_FAILED, error='봇 폰 카톡 연결 앱이 2.10보다 낮아 공감을 남길 수 없음')
            save_job(r, job)
            _release_react(r, job)
            logger.warning(f"[KAKAO/보내기] 옛 앱이라 공감 작업을 넘기지 않음 (작업={job_id})")
            update_card(job, client, r)
            continue
        job.update(status=ST_SENDING, taken_at=int(now), tries=int(job.get('tries') or 0) + 1,
                   attempt=uuid.uuid4().hex[:12])
        r.set(K_ACTIVE, job['id'], ex=JOB_TTL)
        save_job(r, job)
        update_card(job, client, r)
        return job


def finish(r, job_id: str, result: dict, now: float, client=None) -> Optional[dict]:
    """폰이 알려 온 결과. result: attempt, ok, pressed_send(보내기 버튼을 눌렀는지), done_steps, error, screens.

    attempt 가 지금 시도와 다르면 옛 시도의 결과 — 무시. 같은 시도인데 이미 '갔는지 모름'(기한 넘김)이거나
    사람이 [다시 보내기]를 눌러 줄에 다시 들어간 상태에서 '보냄'이 늦게 오면 '전송'으로 올린다
    (다시 보내기 줄에 있던 것은 take_next 가 상태를 보고 건너뛴다 — 두 번 가지 않게)."""
    job = load_job(r, job_id)
    if not job:
        return None
    attempt = str(result.get('attempt') or '')
    if not attempt or attempt != job.get('attempt'):
        logger.warning(f"[KAKAO/보내기] 옛 시도의 결과 — 무시 (작업={job_id}, 상태={job.get('status')})")
        return job
    if job.get('status') != ST_SENDING:
        if result.get('ok') and job.get('status') in (ST_UNKNOWN, ST_QUEUED):
            job.update(status=ST_SENT, error='', finished=int(now))
            save_job(r, job)
            if job.get('kind') != 'react':
                remember_recent(r, job['room'], '', job.get('kakao_text'))
            logger.warning(f"[KAKAO/보내기] 늦게 온 '보냄' — 전송으로 고침 (작업={job_id})")
            update_card(job, client, r)
        else:
            logger.warning(f"[KAKAO/보내기] 이미 끝난 작업의 결과가 또 옴 — 무시 (작업={job_id}, 상태={job.get('status')})")
        return job
    steps = [s for s in (result.get('done_steps') or []) if isinstance(s, str)]
    job['done_steps'] = sorted(set(job.get('done_steps') or []) | set(steps))
    job['screens'] = (result.get('screens') or None)
    if isinstance(job['screens'], str):
        job['screens'] = job['screens'][:20000]
    err = str(result.get('error') or '')[:300]
    if result.get('ok'):
        job.update(status=ST_SENT, error='', finished=int(now))
        save_job(r, job)
        if job.get('kind') != 'react':
            remember_recent(r, job['room'], '', job.get('kakao_text'))   # 카톡에서 이 글에 답장하면 원문을 다 잇게
        logger.info(f"[KAKAO/보내기] 카톡 전송 (작업={job_id}, 방={job['room']!r})")
    elif result.get('pressed_send'):
        job.update(status=ST_UNKNOWN, error=err or '보내기를 누른 뒤 확인하지 못함', finished=int(now))
        save_job(r, job)
        logger.error(f"[KAKAO/보내기] 갔는지 모름 — {job['error']} (작업={job_id})")
    elif int(job.get('tries') or 0) < MAX_AUTO_TRIES:
        job.update(status=ST_QUEUED, error=err, queued_at=int(now))
        enqueue(r, job, front=True)
        logger.warning(f"[KAKAO/보내기] 보내기 전 실패 — 다시 시도 {job['tries']}/{MAX_AUTO_TRIES}: {err} (작업={job_id})")
    else:
        job.update(status=ST_FAILED, error=err or '알 수 없는 오류', finished=int(now))
        save_job(r, job)
        _release_react(r, job)
        logger.error(f"[KAKAO/보내기] 전송 실패 — {job['error']} (작업={job_id}, 방={job['room']!r})")
    if r.get(K_ACTIVE) == job_id:
        r.delete(K_ACTIVE)               # 상태를 저장한 뒤에 지운다 — 중간에 끊겨도 감시가 찾게
    update_card(job, client, r)
    return job


def resend(r, job_id: str, now: float) -> Optional[str]:
    """[다시 보내기] — 실패·갔는지 모름일 때만. 문제가 있으면 문구, 아니면 None."""
    # 두 사람이(또는 두 번) 거의 같이 눌러도 한 번만
    if not r.set(K_RESEND_LOCK + str(job_id), '1', nx=True, ex=10):
        return '이미 다시 보내는 중입니다.'
    job = load_job(r, job_id)
    if not job:
        return '보낼 작업을 찾지 못했습니다(14일이 지났을 수 있습니다).'
    if r.get(K_ACTIVE) == job_id:
        return '봇 폰이 아직 이 글을 처리하고 있습니다. 잠시 뒤 카드를 다시 봐 주세요.'
    if job.get('status') not in (ST_FAILED, ST_UNKNOWN):
        return None if job.get('status') in (ST_QUEUED, ST_SENDING) else '이미 카톡으로 간 글입니다.'
    if job.get('status') == ST_UNKNOWN:
        job['done_steps'] = []           # 어디까지 갔는지 모르니 사람이 확인하고 누른 것 — 처음부터
    job.update(status=ST_QUEUED, tries=0, error='', queued_at=int(now))
    enqueue(r, job)
    return None


def watch_alerts(r, now: float) -> list:
    """5분 감시용 — (알림 키, 문구). 오래 기다리는 작업."""
    out = []
    first = r.lindex(K_QUEUE, 0)
    job = load_job(r, first) if first else None
    if job and now - float(job.get('queued_at') or now) > QUEUE_STALE_SEC:
        mins = int((now - float(job['queued_at'])) // 60)
        out.append(('kakao_send_stale',
                    f":warning: 슬랙에서 카톡으로 보낼 글이 {mins}분째 기다리고 있습니다 "
                    f"(방 '{job['room']}', {r.llen(K_QUEUE)}건). 봇 폰 '카톡 연결' 앱을 확인해 주세요."))
    return out


# ── 슬랙 카드 ────────────────────────────────────────────────────────────

def kakao_client():
    tok = os.getenv('SLACK_KAKAO_BOT_TOKEN', '').strip()
    if not tok:
        return None
    from slack_sdk import WebClient
    return WebClient(token=tok, timeout=20)


def _quote(text: str, n: int = 300) -> str:
    t = (text or '').strip()
    if not t:
        return ''
    if len(t) > n:
        t = t[:n] + '…'
    return '\n'.join('> ' + _esc(line) for line in t.split('\n'))


def card_blocks(job: dict) -> tuple:
    """상태 카드 (text, blocks)."""
    who = f"*{_esc(job.get('name') or '')}*"
    st = job.get('status')
    if st == ST_SENT:
        head = f"✅ {who} → 카톡 전송 {_hm(job.get('finished') or time.time())}"
    elif st == ST_FAILED:
        head = f"⚠️ {who} → 카톡 전송 실패: {_esc(job.get('error') or '')}"
    elif st == ST_UNKNOWN:
        head = (f"❓ {who} → 카톡으로 갔는지 확인하지 못했습니다 ({_esc(job.get('error') or '')}). "
                "카톡 방을 먼저 보고, 안 갔으면 [다시 보내기]를 눌러 주세요.")
    elif st == ST_SENDING:
        head = f"📤 {who} → 카톡 보내는 중…"
    else:
        head = f"🕓 {who} → 카톡 보낼 차례를 기다리는 중"
    lines = [head]
    rt = job.get('reply_to') or {}
    if rt.get('sender'):
        lines.append(f"↩ {_esc(rt['sender'])}님 글에 답장")
    if job.get('text'):
        lines.append(_quote(job['text']))
    if job.get('files'):
        names = ', '.join(_esc(f['name']) for f in job['files'][:5])
        more = f" 외 {len(job['files']) - 5}개" if len(job['files']) > 5 else ''
        lines.append(f"📎 {names}{more}")
    text = '\n'.join(lines)
    blocks = [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text[:2900]}}]
    if st in (ST_FAILED, ST_UNKNOWN):
        blocks.append({'type': 'actions', 'elements': [{
            'type': 'button', 'action_id': A_RESEND, 'value': job['id'],
            'text': {'type': 'plain_text', 'text': '다시 보내기'}}]})
    return text, blocks


def post_card(job: dict, client) -> Optional[str]:
    text, blocks = card_blocks(job)
    resp = client.chat_postMessage(channel=job['channel'], text=text, blocks=blocks,
                                   unfurl_links=False, unfurl_media=False)
    return resp.get('ts')


RX_WAIT, RX_SENT, RX_FAIL, RX_UNKNOWN = 'hourglass_flowing_sand', 'white_check_mark', 'warning', 'grey_question'


def update_card(job: dict, client=None, r=None) -> None:
    """상태 보이기 — 실패해도 보내기 흐름은 멈추지 않는다(로그만).
    채널에 바로 쓴 글이면 그 글에 이모지(⏳ → ✅ / ⚠️ / ❔)와 실패 때 스레드 안내 + [다시 보내기],
    예전 창 방식이면 상태 카드를 고친다."""
    try:
        c = client or kakao_client()
        if c is None:
            return
        if job.get('kind') == 'react':
            _react_notice(job, c, r)
            return
        if job.get('msg_ts'):
            _update_reactions(job, c, r)
            return
        if not job.get('card_ts'):
            return
        text, blocks = card_blocks(job)
        c.chat_update(channel=job['channel'], ts=job['card_ts'], text=text, blocks=blocks)
    except Exception as exc:
        logger.error(f"[KAKAO/보내기] 상태 표시 실패 (작업={job.get('id')}): {_slack_error_code(exc) or exc}")


def _react_notice(job: dict, c, r=None) -> None:
    """카톡 공감은 잘 되면 조용히, 못 남겼으면 이모지를 단 사람에게만 한 번 알린다."""
    st = job.get('status')
    if st not in (ST_FAILED, ST_UNKNOWN) or job.get('noticed'):
        return
    who = (job.get('react') or {}).get('sender') or ''
    if st == ST_UNKNOWN:
        msg = (f"❔ {who}님 글에 남긴 카톡 공감이 들어갔는지 확인하지 못했습니다({_esc(job.get('error') or '')}). "
               "카톡 방에서 확인해 주세요.")
    else:
        msg = f"⚠️ {who}님 글에 카톡 공감을 남기지 못했습니다: {_esc(job.get('error') or '')}"
    c.chat_postEphemeral(channel=job['channel'], user=job['user_id'], text=msg)
    job['noticed'] = True
    if r is not None:
        save_job(r, job)


def _react(c, job, add=None, remove=()):
    for name in remove:
        try:
            c.reactions_remove(channel=job['channel'], timestamp=job['msg_ts'], name=name)
        except Exception as exc:
            if _slack_error_code(exc) not in ('no_reaction', 'message_not_found'):
                logger.warning(f"[KAKAO/보내기] 이모지 빼기 실패 {name}: {_slack_error_code(exc) or exc}")
    if add:
        try:
            c.reactions_add(channel=job['channel'], timestamp=job['msg_ts'], name=add)
        except Exception as exc:
            if _slack_error_code(exc) != 'already_reacted':
                raise


def _note_text(job: dict) -> tuple:
    st = job.get('status')
    if st == ST_SENT:
        return '✅ 다시 보내서 카톡으로 갔습니다.', None
    if st in (ST_QUEUED, ST_SENDING):
        return '⏳ 카톡으로 다시 보내는 중…', None
    if st == ST_UNKNOWN:
        head = (f"❔ 카톡으로 갔는지 확인하지 못했습니다 ({_esc(job.get('error') or '')}). "
                "카톡 방을 먼저 보고, 안 갔으면 [다시 보내기]를 눌러 주세요.")
    else:
        head = f"⚠️ 카톡으로 보내지 못했습니다: {_esc(job.get('error') or '')}"
    blocks = [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': head}},
              {'type': 'actions', 'elements': [{'type': 'button', 'action_id': A_RESEND, 'value': job['id'],
                                                'text': {'type': 'plain_text', 'text': '다시 보내기'}}]}]
    return head, blocks


def _update_reactions(job: dict, c, r=None) -> None:
    st = job.get('status')
    if st in (ST_QUEUED, ST_SENDING):
        _react(c, job, add=RX_WAIT, remove=(RX_FAIL, RX_UNKNOWN))
    elif st == ST_SENT:
        _react(c, job, add=RX_SENT, remove=(RX_WAIT, RX_FAIL, RX_UNKNOWN))
    elif st == ST_UNKNOWN:
        _react(c, job, add=RX_UNKNOWN, remove=(RX_WAIT,))
    else:
        _react(c, job, add=RX_FAIL, remove=(RX_WAIT,))
    # 실패 안내 스레드 — 실패·모름이면 올리고(또는 고치고), 그 뒤 다시 보내 성공하면 고쳐 둔다
    if st in (ST_FAILED, ST_UNKNOWN) or job.get('note_ts'):
        text, blocks = _note_text(job)
        if job.get('note_ts'):
            c.chat_update(channel=job['channel'], ts=job['note_ts'], text=text, blocks=blocks or [])
        else:
            job['note_ts'] = c.chat_postMessage(channel=job['channel'], thread_ts=job['msg_ts'], text=text,
                                                blocks=blocks).get('ts')
            if r is not None:
                save_job(r, job)


# ── 채널 고정 카드 ───────────────────────────────────────────────────────

PIN_VERSION = '2'                      # 12-04 실시간 방식 — 버튼 없이 안내만


def pin_card_blocks(room: str) -> tuple:
    text = (f"이 채널은 카톡 *{_esc(room)}* 방과 이어져 있습니다.\n"
            "채널에 쓴 글과 사진·파일은 카톡 방으로 그대로 갑니다(앞에 내 이름이 붙음). "
            "스레드 댓글은 카톡으로 가지 않습니다.\n"
            "⏳ 보내는 중 · ✅ 카톡 전송 · ⚠️ 실패(스레드에서 [다시 보내기])")
    return text, [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}]


def ensure_pin_cards(r, client) -> None:
    """연결된 채널마다 [카톡 보내기] 고정 카드가 없으면 올리고 고정한다(한 번만)."""
    for room, channel in ROOM_CHANNELS.items():
        if not send_enabled(channel):
            continue
        try:
            text, blocks = pin_card_blocks(room)
            # 예전 판(버튼 카드)이 이미 있으면 글만 바꾼다
            old = r.get(K_PIN + channel)
            if old and old not in ('claim', 'posted') and r.get(K_PIN + channel + ':v') != PIN_VERSION:
                client.chat_update(channel=channel, ts=old, text=text, blocks=blocks)
                r.set(K_PIN + channel + ':v', PIN_VERSION)
                logger.info(f'[KAKAO/보내기] 고정 카드 글 바꿈 — {room} → {channel}')
                continue
            # 웹·스케줄러가 같이 켜져도 한 번만 — 먼저 자리를 잡은 쪽만 올린다
            if not r.set(K_PIN + channel, 'claim', nx=True, ex=600):
                continue
            try:
                ts = client.chat_postMessage(channel=channel, text=text, blocks=blocks).get('ts')
            except Exception:
                r.delete(K_PIN + channel)
                raise
            r.set(K_PIN + channel, ts or 'posted')
            r.set(K_PIN + channel + ':v', PIN_VERSION)
            try:
                client.pins_add(channel=channel, timestamp=ts)
            except Exception as exc:
                logger.warning(f'[KAKAO/보내기] 고정 실패({channel}): {_slack_error_code(exc) or exc}')
            logger.info(f'[KAKAO/보내기] 고정 카드 올림 — {room} → {channel}')
        except Exception as exc:
            logger.error(f'[KAKAO/보내기] 고정 카드 올리기 실패({channel}): {_slack_error_code(exc) or exc}')


# ── 파일 내려받기 (폰 → 서버 → 슬랙) ────────────────────────────────────

def fetch_file(job: dict, idx: int):
    """슬랙에 올라간 파일을 카톡 봇 토큰으로 내려받는다 → (bytes, name, mime)."""
    f = job['files'][idx]
    tok = os.getenv('SLACK_KAKAO_BOT_TOKEN', '').strip()
    if not f.get('url') or not tok:
        raise RuntimeError('파일 주소나 토큰이 없음')
    import requests
    resp = requests.get(f['url'], headers={'Authorization': f'Bearer {tok}'}, timeout=60, allow_redirects=True)
    resp.raise_for_status()
    ctype = resp.headers.get('Content-Type', '')
    if 'text/html' in ctype:
        raise RuntimeError('슬랙이 파일 대신 로그인 화면을 줌(files:read 권한 확인)')
    data = resp.content
    if len(data) > MAX_FILE_BYTES:
        raise RuntimeError('파일이 너무 큼')
    return data, f['name'], f['mime']
