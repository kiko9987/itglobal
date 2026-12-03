# -*- coding: utf-8 -*-
"""카톡 봇 폰(폴드) → 서버 수신 주소.

POST /kakao/inbound    카톡 글 한 건 {token, room, sender, text, sent_at, is_group, image_b64?, image_mime?}
POST /kakao/heartbeat  살아 있음 신호 {token, battery, charging, network, listener, queue, oldest_queued, app_version}

인증은 은행 문자 인입(/sms/inbound)과 같다 — 기기별 비밀값 KAKAO_BRIDGE_TOKENS='fold:비밀값', 값은 본문·머리말로만.
security_middleware 가 /kakao/ 를 CSRF·익명 횟수 제한에서 뺀다(기기 토큰으로 자체 인증).

응답 약속(폰 앱이 지울지 다시 보낼지 정하는 기준):
  200 = 처리 끝(올림·중복·보관) → 폰에서 지움. 슬랙에 못 올리는 글도 서버에 보관한 뒤에만 200.
  그 밖(401 토큰·413 너무 큼·415 JSON 아님·503 서버·슬랙 일시 문제) → 폰에 남겨 두고 나중에 다시.
  폰은 413 이면 사진을 빼고 글만 다시 보낸다. 지우는 응답은 200 하나뿐이라 글이 조용히 사라지지 않는다.
"""

import os

from flask import Blueprint, jsonify, request

from dashboard.services import kakao_bridge as kb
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
