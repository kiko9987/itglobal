# -*- coding: utf-8 -*-
"""카톡 봇 폰(폴드) → 서버 수신 주소.

POST /kakao/inbound    카톡 글 한 건 {token, room, sender, text, sent_at, is_group, image_b64?, image_mime?}
POST /kakao/heartbeat  살아 있음 신호 {token, battery, charging, network, listener, queue, oldest_queued, app_version}
POST /kakao/outbox/next    슬랙 → 카톡 보낼 작업 하나 가져가기 {token} → {job: {...} | null}
POST /kakao/outbox/file    작업에 붙은 파일 내려받기 {token, job, idx} → 파일 그대로
POST /kakao/outbox/progress  일하는 중 신호 {token, job, attempt} → {go: true|false} (false 면 폰은 멈춤)
POST /kakao/outbox/result  보낸 결과 {token, job, attempt, ok, pressed_send, done_steps, error, screens}

인증은 은행 문자 인입(/sms/inbound)과 같다 — 기기별 비밀값 KAKAO_BRIDGE_TOKENS='fold:비밀값', 값은 본문·머리말로만.
security_middleware 가 /kakao/ 를 CSRF·익명 횟수 제한에서 뺀다(기기 토큰으로 자체 인증).

응답 약속(폰 앱이 지울지 다시 보낼지 정하는 기준):
  200 = 처리 끝(올림·중복·보관) → 폰에서 지움. 슬랙에 못 올리는 글도 서버에 보관한 뒤에만 200.
  그 밖(401 토큰·413 너무 큼·415 JSON 아님·503 서버·슬랙 일시 문제) → 폰에 남겨 두고 나중에 다시.
  폰은 413 이면 사진을 빼고 글만 다시 보낸다. 지우는 응답은 200 하나뿐이라 글이 조용히 사라지지 않는다.
"""

import os

from flask import Blueprint, Response, jsonify, request

from dashboard.services import kakao_bridge as kb
from dashboard.services import kakao_send as ks
from dashboard.utils.logging_config import get_logger
from dashboard.utils.redis_client import get_redis_client

logger = get_logger(__name__)

kakao_bp = Blueprint('kakao_inbound', __name__, url_prefix='/kakao')


def _load_device_tokens() -> dict:
    """KAKAO_BRIDGE_TOKENS='fold:비밀값' → {비밀값: 기기}. 값은 로그에 남기지 않는다."""
    tokens = {}
    for pair in os.getenv('KAKAO_BRIDGE_TOKENS', '').split(','):
        pair = pair.strip()
        if ':' not in pair:
            continue
        device, secret = pair.split(':', 1)
        if secret.strip():
            tokens[secret.strip()] = device.strip() or 'unknown'
    return tokens


def _auth():
    """(device, data, error_response)."""
    tokens = _load_device_tokens()
    if not tokens:
        logger.error('[KAKAO] KAKAO_BRIDGE_TOKENS 미설정 — 수신 꺼짐')
        return None, None, (jsonify({'error': 'not configured'}), 503)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        logger.error(f'[KAKAO] JSON 아닌 본문 — 폰 앱 확인 필요 (content_type={request.content_type!r}, '
                     f'length={request.content_length}, ip={request.remote_addr})')
        return None, None, (jsonify({'error': 'json body required'}), 415)
    token = str(data.get('token') or request.headers.get('X-Kakao-Token') or '').strip()
    device = tokens.get(token)
    if not device:
        logger.error(f'[KAKAO] 토큰 불일치 — 거부, 폰에 글이 쌓입니다 (ip={request.remote_addr})')
        return None, None, (jsonify({'error': 'unauthorized'}), 401)
    return device, data, None


def _redis():
    return get_redis_client().redis


def _notify(key: str, text: str) -> None:
    try:
        from dashboard.services.sync_scheduler import _notify_admin
        _notify_admin(key, text)
    except Exception as exc:
        logger.warning(f'[KAKAO] 관리자 알림 실패: {exc}')


@kakao_bp.errorhandler(413)
def _too_large(exc):
    logger.error(f'[KAKAO] 본문이 너무 큼(413) — 폰이 사진을 빼고 다시 보냄 (length={request.content_length})')
    return jsonify({'error': 'too large'}), 413


@kakao_bp.route('/inbound', methods=['POST'])
def kakao_inbound():
    device, data, err = _auth()
    if err:
        return err
    try:
        res = kb.ingest_message(_redis(), data, notify=_notify)
    except kb.PostError as exc:
        logger.error(f'[KAKAO] 슬랙 올리기 실패 — 폰이 다시 보냄 (device={device}): {exc}')
        return jsonify({'status': 'retry'}), 503
    except Exception as exc:
        logger.error(f'[KAKAO] 처리 실패 — 폰이 다시 보냄 (device={device}): {exc}', exc_info=True)
        return jsonify({'status': 'retry'}), 503
    if res.get('status') == 'in_progress':
        return jsonify(res), 503
    logger.info(f'[KAKAO] {res.get("status")} device={device}')
    return jsonify(res), 200


@kakao_bp.route('/heartbeat', methods=['POST'])
def kakao_heartbeat():
    device, data, err = _auth()
    if err:
        return err
    try:
        kb.record_heartbeat(_redis(), data, device)
    except Exception as exc:
        logger.error(f'[KAKAO] 살아 있음 신호 저장 실패: {exc}')
        return jsonify({'status': 'retry'}), 503
    return jsonify({'status': 'ok'}), 200


# ── 슬랙 → 카톡 보내기 (2단계, 2026-12-04) ─────────────────────────────

@kakao_bp.route('/outbox/next', methods=['POST'])
def kakao_outbox_next():
    device, data, err = _auth()
    if err:
        return err
    try:
        import time
        job = ks.take_next(_redis(), time.time())
    except Exception as exc:
        logger.error(f'[KAKAO/보내기] 작업 꺼내기 실패 (device={device}): {exc}', exc_info=True)
        return jsonify({'status': 'retry'}), 503
    if job:
        logger.info(f"[KAKAO/보내기] 폰이 가져감 (작업={job['id']}, 방={job['room']!r}, 시도 {job['tries']})")
    return jsonify({'job': ks.phone_view(job) if job else None}), 200


@kakao_bp.route('/outbox/file', methods=['POST'])
def kakao_outbox_file():
    device, data, err = _auth()
    if err:
        return err
    job = ks.load_job(_redis(), str(data.get('job') or ''))
    try:
        idx = int(data.get('idx'))
    except (TypeError, ValueError):
        idx = -1
    if not job or job.get('status') != ks.ST_SENDING or not (0 <= idx < len(job['files'])):
        return jsonify({'error': 'no such file'}), 404
    try:
        blob, name, mime = ks.fetch_file(job, idx)
    except Exception as exc:
        logger.error(f"[KAKAO/보내기] 파일 내려받기 실패 (작업={job['id']}, {idx}번): {exc}")
        return jsonify({'error': 'fetch failed'}), 502
    return Response(blob, mimetype=mime or 'application/octet-stream')


@kakao_bp.route('/outbox/progress', methods=['POST'])
def kakao_outbox_progress():
    device, data, err = _auth()
    if err:
        return err
    try:
        import time
        go = ks.progress(_redis(), str(data.get('job') or ''), str(data.get('attempt') or ''), time.time())
    except Exception as exc:
        logger.error(f'[KAKAO/보내기] 진행 신호 저장 실패 (device={device}): {exc}')
        return jsonify({'status': 'retry'}), 503
    if not go:
        logger.warning(f"[KAKAO/보내기] 끝난 시도의 진행 신호 — 폰에 멈추라고 함 (작업={str(data.get('job'))[:20]!r})")
    return jsonify({'go': go}), 200


@kakao_bp.route('/outbox/result', methods=['POST'])
def kakao_outbox_result():
    device, data, err = _auth()
    if err:
        return err
    try:
        import time
        job = ks.finish(_redis(), str(data.get('job') or ''), data, time.time())
    except Exception as exc:
        logger.error(f'[KAKAO/보내기] 결과 저장 실패 — 폰이 다시 알림 (device={device}): {exc}', exc_info=True)
        return jsonify({'status': 'retry'}), 503
    if not job:
        logger.warning(f"[KAKAO/보내기] 모르는 작업의 결과 (작업={str(data.get('job'))[:20]!r})")
    return jsonify({'status': job.get('status') if job else 'unknown_job'}), 200


@kakao_bp.route('/probe/screen', methods=['POST'])
def kakao_probe_screen():
    """3단계 조사(앱 0.9): 봇 폰이 카톡방을 열어 읽은 화면 글자 — 묶음 사진·파일·답장 말풍선 모양을 보려고.
    최근 10건만 7일 보관. 조사가 끝나면 지운다."""
    device, data, err = _auth()
    if err:
        return err
    try:
        import json
        import time
        r = _redis()
        rec = {'at': int(time.time()), 'device': device, 'room': str(data.get('room') or '')[:100],
               'why': str(data.get('why') or '')[:200], 'screen': str(data.get('screen') or '')[:60000],
               'media_fail': str(data.get('media_fail') or '')[:500]}
        if rec['media_fail']:   # 앱 1.7: 사진 묶음·파일을 [공유]로 꺼내지 못함 — 슬랙 글엔 '카톡 방에서 확인' 안내가 붙는다
            logger.warning(f"[KAKAO] 사진·파일 꺼내기 실패 (방={rec['room']!r}): {rec['media_fail']}")
        r.lpush('kakao:screens', json.dumps(rec, ensure_ascii=False))
        r.ltrim('kakao:screens', 0, 9)
        r.expire('kakao:screens', 7 * 86400)
    except Exception as exc:
        logger.error(f'[KAKAO] 방 화면 조사 기록 실패 (device={device}): {exc}')
        return jsonify({'status': 'retry'}), 503
    logger.info(f"[KAKAO] 방 화면 조사 기록 — {rec['room']!r} ({len(rec['screen'])}자)")
    return jsonify({'status': 'ok'}), 200
