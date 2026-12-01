"""
구글 Ads 리드 양식 애셋 웹훅 → 리드 자동 등록 (2026-12-01)

구글 검색 캠페인에 붙인 리드 양식(이름·전화번호·시)을 고객이 내면 구글이 이 주소로 JSON 을 POST 한다.
예전엔 웹훅 칸을 비워 둬 구글 Ads 화면에서 손으로 내려받아야 했다(최근 30일분만 남음 → 놓칠 수 있음).

엔드포인트: POST /webhooks/google-leadform

구글 문서(developers.google.com/google-ads/webhook/docs/implementation, 2026-12-01 확인):
- 본문 JSON: lead_id · user_column_data[{column_id, column_name, string_value}] · form_id · campaign_id ·
  google_key · is_test · gcl_id · lead_submit_time(ISO-8601, 예 '2024-09-26T12:30:00Z') 등. 모르는 칸은 무시.
- column_id: FULL_NAME · FIRST_NAME · LAST_NAME · PHONE_NUMBER(E.164, '+8210…') · CITY · EMAIL …
- google_key 는 본문에 옴 — 구글 Ads 화면에 넣은 '웹훅 키'와 같은지 확인해 다르면 거절.
- 응답: 200 = 성공(본문 {}), 4XX = 다시 안 보냄, 5XX = 다시 보냄. 같은 리드가 두 번 올 수 있음 → lead_id 로 한 번만.
- is_test=true 는 테스트 리드('테스트 데이터 보내기').

등록 규칙은 다른 인입(홈페이지 메일·당근)과 같은 길: lead_sync._append_leads_to_main(번호 원자 발번 +
연락처·분 중복 가드) → pending_slack_notify 선등록 → _send_slack_notifications(카드).
같은 lead_id 는 Redis SET NX 로 선점(조회 후 저장 사이 창을 없앰 — project_duplicate_create_claim).

키: .env GOOGLE_LEADFORM_WEBHOOK_KEY (값은 코드·로그에 남기지 않음).
"""

import hmac
import os
import re
import uuid
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

from flask import Blueprint, jsonify, request

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

google_leadform_bp = Blueprint('google_leadform', __name__, url_prefix='/webhooks')

# 리드 시트 '플랫폼' — 당근 리드폼이 '당근'인 것과 같은 뜻(광고 플랫폼 안의 양식으로 들어온 문의).
#   구글 광고를 보고 홈페이지 폼을 낸 문의는 그대로 '홈페이지' + [유입:구글/…] 이라 구분된다.
GOOGLE_LEADFORM_PLATFORM = '구글'
# 문의 내용 첫 줄 유입 마커 — 카드 '광고 소재' 줄·채널 리포트가 이 값으로 구글 리드 양식을 알아본다
GOOGLE_LEADFORM_INFLOW = '구글/리드폼'
# 리드 양식엔 문의 글 칸이 없음 — 빈 칸 대신 무엇을 받았는지 적어 둠
NO_INQUIRY_TEXT = '구글 광고 리드 양식 문의 (이름·연락처·지역만 받음)'

_KEY_ENV = 'GOOGLE_LEADFORM_WEBHOOK_KEY'
_CLAIM_PREFIX = 'google_leadform:'
_CLAIM_PENDING = '__pending__'
# 처리 중 선점은 짧게 — 등록 도중 서버가 꺼지면 이 시간이 지난 뒤 구글의 재전송이 다시 등록한다
_CLAIM_PENDING_TTL = 180
_CLAIM_DONE_TTL = 60 * 60 * 24 * 90      # 끝난 lead_id 는 90일 기억
_KST = timezone(timedelta(hours=9))

# 이름·연락처·주소·메일로 따로 쓰는 칸. 그 밖의 칸(나중에 질문을 더하면)은 문의 내용에 '질문 : 답'으로 남김
_USED_COLUMNS = {
    'FULL_NAME', 'FIRST_NAME', 'LAST_NAME',
    'PHONE_NUMBER', 'PHONE_NUMBER_VERIFIED', 'WORK_PHONE',
    'EMAIL', 'WORK_EMAIL',
    'CITY', 'STREET_ADDRESS', 'REGION', 'POSTAL_CODE', 'COUNTRY',
}


# ─────────────────────────────────────────────────────────────
# 페이로드 → 리드
# ─────────────────────────────────────────────────────────────
def _columns(payload: Dict[str, Any]) -> Tuple[Dict[str, str], List[Tuple[str, str]]]:
    """user_column_data → ({column_id: 값}, [(column_name 또는 id, 값) — 따로 쓰지 않는 칸])."""
    by_id: Dict[str, str] = {}
    extra: List[Tuple[str, str]] = []
    for col in payload.get('user_column_data') or []:
        if not isinstance(col, dict):
            continue
        cid = str(col.get('column_id') or '').strip().upper()
        val = str(col.get('string_value') or '').strip()
        if not val:
            continue
        if cid and cid not in by_id:
            by_id[cid] = val
        if cid not in _USED_COLUMNS:
            extra.append((str(col.get('column_name') or '').strip() or cid or '항목', val))
    return by_id, extra


def _has_hangul(s: str) -> bool:
    return bool(re.search(r'[가-힣]', s or ''))


def _name(cols: Dict[str, str]) -> str:
    full = cols.get('FULL_NAME', '')
    if full:
        return full
    first, last = cols.get('FIRST_NAME', ''), cols.get('LAST_NAME', '')
    if _has_hangul(first + last):
        return f'{last}{first}'.strip()      # 한국 이름은 성+이름 붙여 씀
    return ' '.join(p for p in (first, last) if p)


def _submit_dt(raw: Any) -> datetime:
    """lead_submit_time(ISO-8601, UTC 'Z' 등) → 한국 시각(naive). 없거나 못 읽으면 지금."""
    s = str(raw or '').strip()
    if s:
        try:
            dt = datetime.fromisoformat(s.replace('Z', '+00:00'))
            if dt.tzinfo is not None:
                dt = dt.astimezone(_KST).replace(tzinfo=None)
            return dt
        except ValueError:
            logger.warning(f'[GoogleLeadForm] lead_submit_time 해석 실패 — 받은 시각으로 등록: {s[:40]!r}')
    return datetime.now(_KST).replace(tzinfo=None)


def build_lead(payload: Dict[str, Any]) -> Dict[str, Any]:
    """구글 리드 양식 페이로드 → 메인 시트 lead dict (+ 카드용 _meta_*)."""
    from dashboard.services.lead_helpers import normalize_phone

    cols, extra = _columns(payload)
    phone_raw = (cols.get('PHONE_NUMBER') or cols.get('PHONE_NUMBER_VERIFIED')
                 or cols.get('WORK_PHONE') or '')
    # +82 국제 표기·앞자리 0 탈락 복원은 공용 정규화가 함. 못 알아보는 값은 버리지 않고 원문 그대로
    phone = normalize_phone(phone_raw) or phone_raw
    email = cols.get('EMAIL') or cols.get('WORK_EMAIL') or ''
    # 주소는 '시'만 받음 → 방문 주소엔 받은 그대로 두고 카드에 [주소 확인 필요] 표시(level 'raw')
    address = cols.get('STREET_ADDRESS') or cols.get('CITY') or cols.get('REGION') or ''

    dt = _submit_dt(payload.get('lead_submit_time'))
    body_lines = [f'{k} : {v}' for k, v in extra] or [NO_INQUIRY_TEXT]
    inquiry = f'[유입:{GOOGLE_LEADFORM_INFLOW}]\n' + '\n'.join(body_lines)
    if len(inquiry) > 1500:
        inquiry = inquiry[:1500] + '...'

    return {
        '리드 No': '',
        '상담 시간': dt.strftime('%Y.%m.%d. %H:%M'),
        '플랫폼': GOOGLE_LEADFORM_PLATFORM,
        '상태': '상담 대기',
        '방문 예정일': '-',
        '고객 연락처': phone,
        '이메일': email or '-',
        '고객명': _name(cols),
        '방문 주소': address or '-',
        '문의 내용': inquiry,
        '상담 내용': '',
        '키워드': '-',
        '온라인 상담자': '',
        '영업 담당자': '',
        '마지막 연락일': '',
        'gclid': str(payload.get('gcl_id') or '').strip(),   # Q열 — 오프라인 전환 업로드가 이 값을 씀
        '_meta_place': '-',
        '_meta_device': '-',
        '_meta_inquiry': inquiry,
        '_meta_consult_dt': dt,
        '_meta_address_level': 'raw' if address else '',
        '_meta_address_raw': address,
    }


def _attach_previous_leads(lead: Dict[str, Any]) -> None:
    """같은 번호로 앞서 들어온 리드가 있으면 카드에 '재문의' 이력이 나오게 (홈페이지·당근과 같음). 실패해도 등록은 계속."""
    digits = re.sub(r'\D', '', str(lead.get('고객 연락처') or ''))
    if len(digits) < 10:
        return
    try:
        from dashboard.services.lead_service import load_leads_data
        from dashboard.services.lead_sync import _get_existing_phone_lookup
        prev = _get_existing_phone_lookup(load_leads_data()).get(digits)
        if prev:
            lead['_meta_previous_leads'] = prev
    except Exception as exc:
        logger.warning(f'[GoogleLeadForm] 재문의 이력 조회 실패 (등록은 계속): {exc}')


def register_lead(lead: Dict[str, Any]) -> str:
    """시트 등록 → 카드 발송 큐 선등록 → 카드. 반환: 리드 번호('' = 시트에 같은 연락처·분 리드가 이미 있어 막힘).

    시트 등록 실패는 예외로 올림(호출부가 500 → 구글이 다시 보냄). 카드 실패는 pending 큐가 다시 보냄.
    """
    from dashboard.services.lead_sync import (
        _append_leads_to_main, _send_slack_notifications, _serialize_pending_payload,
    )

    from dashboard.utils.error_slack_alerter import ALWAYS_ALERT

    lead_nos = _append_leads_to_main([lead])
    ln = lead_nos[0] if lead_nos else ''
    if not ln:
        _requeue_card_if_missing(lead)
        return ''

    queued = False
    rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        rc.set(f'pending_slack_notify:{ln}',
               _serialize_pending_payload(GOOGLE_LEADFORM_PLATFORM, lead), ex=60 * 60 * 24 * 7)
        queued = True
    except Exception as exc:
        logger.error(f'[GoogleLeadForm] {ln} 카드 재발송 큐 등록 실패 (카드는 지금 보냄): {exc}')

    try:
        sent = _send_slack_notifications([lead], [ln], source=GOOGLE_LEADFORM_PLATFORM) or set()
    except Exception as exc:
        logger.error(f'[GoogleLeadForm] 슬랙 카드 발송 실패 ({ln}) → pending 큐가 다시 보냄: {exc}')
        sent = set()
    if ln not in sent and not queued:
        # 재발송 큐도 없음 — 고아 복구는 상담 시간 15~60분 안 리드만 봐서, 늦게 재전송된 리드는 카드가 영영 안 나감
        logger.error(f'[GoogleLeadForm] {ln} 시트엔 등록됐지만 카드 미발송·재발송 큐 없음 — 슬랙에 직접 알려야 함 '
                     f'({lead.get("상담 시간", "")})', extra=ALWAYS_ALERT)
    if ln in sent and rc is not None:
        try:
            rc.delete(f'pending_slack_notify:{ln}')
        except Exception as exc:
            logger.warning(f'[GoogleLeadForm] {ln} 재발송 큐 지우기 실패 — 카드가 한 번 더 나갈 수 있음: {exc}')
    return ln


def _requeue_card_if_missing(lead: Dict[str, Any]) -> str:
    """시트 중복 가드에 막힌 경우 = 같은 연락처·분 리드가 이미 있음. 앞 시도가 시트엔 쓰고 응답 직전에 실패했을 수
    있으므로(500 → 구글 재전송), 그 리드에 카드도 재발송 큐도 없으면 큐에 넣어 카드가 나가게 한다. 반환: 찾은 리드 번호."""
    try:
        from dashboard.services.lead_service import load_leads_data
        from dashboard.services.lead_sync import _lead_phone_minute_key, _serialize_pending_payload
        from dashboard.utils.redis_client import get_redis_client
        key = _lead_phone_minute_key(lead)
        df = load_leads_data()
        if key is None or df is None or df.empty:
            return ''
        ln = ''
        for _, row in df.iterrows():
            if _lead_phone_minute_key({'고객 연락처': row.get('고객 연락처', ''),
                                       '상담 시간': row.get('상담 시간', '')}) == key:
                ln = str(row.get('리드 No', '') or '').strip()
        if not ln:
            return ''
        rc = get_redis_client().redis
        if not rc.get(f'lead_card_msg:{ln}') and not rc.get(f'pending_slack_notify:{ln}'):
            lead['리드 No'] = ln
            rc.set(f'pending_slack_notify:{ln}',
                   _serialize_pending_payload(GOOGLE_LEADFORM_PLATFORM, lead), ex=60 * 60 * 24 * 7)
            logger.warning(f'[GoogleLeadForm] {ln} 시트엔 있는데 카드 흔적이 없어 재발송 큐에 넣음')
        return ln
    except Exception as exc:
        logger.error(f'[GoogleLeadForm] 이미 있는 리드의 카드 확인 실패 — 카드 누락 여부 확인 필요: {exc}')
        return ''


# ─────────────────────────────────────────────────────────────
# lead_id 선점 (SET NX)
# ─────────────────────────────────────────────────────────────
def _redis():
    try:
        from dashboard.utils.redis_client import get_redis_client
        return get_redis_client().redis
    except Exception as exc:
        logger.warning(f'[GoogleLeadForm] Redis 연결 실패 — lead_id 선점 없이 시트 중복 가드로만 진행: {exc}')
        return None


def _decode(v) -> str:
    return v.decode('utf-8') if isinstance(v, bytes) else str(v or '')


def _key_matches(payload: Dict[str, Any], need: str) -> bool:
    """본문 google_key 를 꺼내(본문에서 지움 — 에러 보고에 실리지 않게) .env 값과 비교. 비ASCII 도 안전하게 바이트로."""
    given = payload.pop('google_key', None)
    return hmac.compare_digest(str(given or '').encode('utf-8'), need.encode('utf-8'))


def _looks_like_lead(payload: Dict[str, Any]) -> bool:
    return bool(payload.get('lead_id')) and isinstance(payload.get('user_column_data'), list)


def _is_true(v) -> bool:
    return v is True or str(v).strip().lower() == 'true'


# ─────────────────────────────────────────────────────────────
# 엔드포인트
# ─────────────────────────────────────────────────────────────
@google_leadform_bp.route('/google-leadform', methods=['POST'])
def google_leadform():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        logger.warning(f'[GoogleLeadForm] JSON 아님 — 거절 (ip={request.remote_addr})')
        return jsonify({'message': 'JSON body required'}), 400

    from dashboard.utils.error_slack_alerter import ALWAYS_ALERT
    if not os.getenv(_KEY_ENV, '').strip():
        # 키를 안 넣은 채 주소만 구글에 넣은 경우 — 5XX 면 구글이 다시 보내므로 .env 를 넣고 재시작하면 받힘
        payload.pop('google_key', None)
        logger.error(f'[GoogleLeadForm] {_KEY_ENV} 미설정 — 리드 양식 웹훅을 받지 못함 '
                     f'(lead_id 있음={bool(payload.get("lead_id"))}, ip={request.remote_addr})')
        return jsonify({'message': 'webhook key not configured'}), 503
    had_key = bool(payload.get('google_key'))
    if not _key_matches(payload, os.getenv(_KEY_ENV, '').strip()):
        if _looks_like_lead(payload):
            # 구글 화면에서 키를 다시 만들었거나 .env 오타·재시작 전 — 4XX 면 구글이 다시 안 보내 리드가 사라짐.
            #   5XX 로 답해 키를 맞춘 뒤 재전송으로 받게 하고, 관리자에게 알림
            logger.error(f'[GoogleLeadForm] 웹훅 키 불일치 — 리드를 못 받음, 구글 화면 키와 .env {_KEY_ENV} 확인 '
                         f'(google_key 있음={had_key}, ip={request.remote_addr})', extra=ALWAYS_ALERT)
            return jsonify({'message': 'invalid google_key'}), 503
        logger.warning(f'[GoogleLeadForm] 웹훅 키 불일치 — 거절 (google_key 있음={had_key}, ip={request.remote_addr})')
        return jsonify({'message': 'invalid google_key'}), 403

    lead_id = str(payload.get('lead_id') or '').strip()
    form_id = payload.get('form_id')
    campaign_id = payload.get('campaign_id')

    if _is_true(payload.get('is_test')):
        # '테스트 데이터 보내기' — 리드로 등록하지 않고 받은 칸만 남김(고객 정보가 아니라 구글이 만든 값)
        cols, _ = _columns(payload)
        logger.info(f'[GoogleLeadForm] 테스트 리드 수신 — 등록 안 함 (lead_id={lead_id or "-"}, form_id={form_id}, '
                    f'campaign_id={campaign_id}, 칸={sorted(cols)}, gcl_id 있음={bool(payload.get("gcl_id"))})')
        return jsonify({}), 200

    if not lead_id:
        logger.warning(f'[GoogleLeadForm] lead_id 없음 — 거절 (form_id={form_id}, campaign_id={campaign_id})')
        return jsonify({'message': 'lead_id required'}), 400

    claim_key = f'{_CLAIM_PREFIX}{lead_id}'
    my_claim = f'{_CLAIM_PENDING}:{uuid.uuid4().hex[:12]}'   # 내 선점인지 확인용 — 늦게 끝난 요청이 남의 선점을 지우지 않게
    rc = _redis()
    if rc is not None:
        try:
            if not rc.set(claim_key, my_claim, nx=True, ex=_CLAIM_PENDING_TTL):
                cur = _decode(rc.get(claim_key))
                if cur.startswith(_CLAIM_PENDING):
                    # 같은 lead_id 를 다른 요청이 처리 중 — 5XX 로 답해 구글이 나중에 다시 보내게 한다
                    #   (앞 요청이 실패·중단되면 선점이 풀린 뒤 그 재전송이 등록함)
                    logger.info(f'[GoogleLeadForm] 같은 lead_id 처리 중 — 나중에 다시 받음 (lead_id={lead_id})')
                    return jsonify({'message': 'in progress'}), 503
                logger.info(f'[GoogleLeadForm] 이미 받은 lead_id — 건너뜀 (lead_id={lead_id}, 결과={cur or "-"})')
                return jsonify({}), 200
        except Exception as exc:
            logger.warning(f'[GoogleLeadForm] lead_id 선점 실패 — 시트 중복 가드로만 진행: {exc}')
            rc = None

    try:
        lead = build_lead(payload)
        _attach_previous_leads(lead)
        lead_no = register_lead(lead)
    except Exception as exc:
        if rc is not None:
            try:
                if _decode(rc.get(claim_key)) == my_claim:
                    rc.delete(claim_key)     # 풀어야 구글의 재전송이 다시 등록할 수 있음
            except Exception as exc2:
                logger.warning(f'[GoogleLeadForm] 선점 풀기 실패 — {_CLAIM_PENDING_TTL}초 뒤 저절로 풀림: {exc2}')
        # lead_id 를 앞에 — 알림기는 문구 앞 60자로 같은 알림을 묶음(다른 리드 실패가 1시간 묻히지 않게)
        logger.error(f'[GoogleLeadForm] lead_id={lead_id} 리드 등록 실패 — 구글이 다시 보냄, 계속되면 구글 Ads 화면에서 '
                     f'내려받기 (campaign_id={campaign_id}): {exc}', exc_info=True, extra=ALWAYS_ALERT)
        return jsonify({'message': 'temporary failure'}), 500

    if rc is not None:
        try:
            rc.set(claim_key, lead_no or 'sheet-duplicate', ex=_CLAIM_DONE_TTL)
        except Exception as exc:
            logger.warning(f'[GoogleLeadForm] lead_id 완료 기록 실패 ({lead_no}): {exc}')
    if lead_no:
        logger.info(f'[GoogleLeadForm] 리드 등록 완료 {lead_no} (lead_id={lead_id}, campaign_id={campaign_id}, '
                    f'gclid 있음={bool(lead.get("gclid"))})')
    else:
        logger.info(f'[GoogleLeadForm] 시트에 같은 연락처·시각 리드가 있어 새로 만들지 않음 (lead_id={lead_id})')
    return jsonify({}), 200
