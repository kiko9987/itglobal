"""
공사 확정 슬랙 알림 모듈 (별도 봇 "공사 현황 알림 봇" 사용).

- POST /api/projects/auto 에서 호출
- 환경변수: SLACK_PROJECT_BOT_TOKEN, SLACK_PROJECT_CHANNEL
- 별도 토큰이므로 기존 SLACK_BOT_TOKEN과 무관 (인입 알림과 분리)
"""

import json
import os
import re
import urllib.request
from typing import Optional

from dashboard.services.lead_helpers import slack_esc
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
from dashboard.services.project_state import spec_cancelled as _spec_cancelled

# 공사확정 카드 매핑(project_card_msg / project_thread) TTL.
#   구 180일 → 3년. 오래된(옛 확정) 프로젝트도 활성으로 재편집·계산서 처리되는 경우가 흔한데
#   180일 만료 시 시트 직접수정 리컨사일러(project_reconcile) 사각지대가 됨. 넉넉히 연장.
_CARD_MAP_TTL = 60 * 60 * 24 * 365 * 3


def _money_kr(value) -> str:
    """₩1,000 / 1000 / 1000.0 / '1,000' 모두 받아 '1,000원' 형태로 정규화. 빈값은 '-'."""
    if value is None or value == '' or value == '-':
        return '-'
    # 숫자 타입은 문자 추출을 거치면 float의 '.0' 뒷자리가 붙어 10배로 잘못 계산됨.
    # (2026-07-08 공사 확정 카드 금액이 10배로 표시된 사고 fix)
    if isinstance(value, bool):  # bool도 int 서브클래스라 우선 걸러냄
        return '-'
    if isinstance(value, (int, float)):
        try:
            return f"{int(value):,}원"
        except (ValueError, OverflowError):
            return '-'
    s = str(value).strip()
    # ₩ 와 콤마 제거 후 숫자만 추출
    digits = ''.join(ch for ch in s if ch.isdigit() or ch == '-')
    if not digits or digits == '-':
        return s if s else '-'
    try:
        num = int(digits)
    except ValueError:
        return s
    return f"{num:,}원"


def _val(data: dict, key: str) -> str:
    """data[key]를 표시용 문자열로. 빈값은 '-'."""
    v = data.get(key)
    if v is None:
        return '-'
    s = str(v).strip()
    return s if s else '-'


def _date_val(data: dict, key: str) -> str:
    """날짜 필드 표시용. pandas Timestamp / datetime / 'YYYY-MM-DD HH:MM:SS' 모두 'YYYY-MM-DD'로 절삭."""
    v = data.get(key)
    if v is None:
        return '-'
    # pandas NaT 처리
    try:
        import pandas as _pd
        if _pd.isna(v):
            return '-'
    except Exception:
        pass
    # datetime/Timestamp면 strftime
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    s = str(v).strip()
    if not s or s == 'NaT':
        return '-'
    # 문자열에 시간 붙어있으면 앞 10자만
    if len(s) >= 10 and s[4] == '-' and s[7] == '-':
        return s[:10]
    return s


def _format_inflow(value: str) -> str:
    """유입 구분 표기 — 공용 헬퍼 위임 (온라인/거래처/기타 3카테고리 통일)."""
    from dashboard.services.lead_helpers import format_inflow_display
    return format_inflow_display(value)


def _build_message(
    data: dict, code: str, license_attached: bool = False,
    thread_permalink: Optional[str] = None,
) -> str:
    """공사 확정 알림 메시지 본문 생성.

    license_attached: 사업자등록증 첨부 여부(스레드에 첨부돼 Drive 폴더에 저장됐는지).
    thread_permalink: 미첨부일 때 라인 옆에 '(첨부하기)' 링크 삽입용.
    """
    code_safe = code or '-'

    # 부가세 처리 — TRUE/'TRUE'/True 모두 별도 표기
    vat_raw = data.get('부가세')
    vat_is_separate = (
        vat_raw is True
        or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or vat_raw == 1
    )
    amount_str = _money_kr(data.get('총액 1'))
    if amount_str == '-':
        amount_line = amount_str
    elif vat_is_separate:
        amount_line = f"{amount_str} (VAT 별도)"
    else:
        # 2026-07-08 부가세 미체크도 명시 표시 (매니저 판단 명확화)
        amount_line = f"{amount_str} (VAT 없음)"

    # 폴더 경로 (AL열) — 값이 있으면 표시, 형태에 따라 링크 처리
    folder_raw = str(data.get('견적서 및 계약서 폴더 경로', '') or '').strip()
    if folder_raw and folder_raw != '-':
        import re as _re
        # 폴더 ID 패턴(20자+ 영숫자·언더스코어·하이픈)이면 itgfolder:// 클릭 링크
        if _re.match(r'^[a-zA-Z0-9_-]{20,}$', folder_raw):
            folder_display = f'<itgfolder://{folder_raw}|탐색기에서 열기>'
        else:
            # 로컬 경로 등은 raw text (매니저가 복사해서 붙여넣기) — 표기만 이스케이프
            folder_display = slack_esc(folder_raw)
        folder_line = f"📁 폴더 경로 : {folder_display}"
    else:
        folder_line = None

    # 거래처명 = 일을 맡긴 곳(거래처 유입이면 업체, 그 밖은 짧은 사업자명), 사업자명 = 등록증 상호(계산서
    #   기준). 2026-10-22 열 추가. 아직 온라인·전화 같은 묶음이면 줄 생략 — 유입 구분과 같은 말(10-28)
    from dashboard.services.partner_names import card_partner
    _partner = card_partner(data.get('거래처명'))
    # 나눠 내는 공사는 사업자명 = 부담자 두 사람(시트 칸은 한 상호라 그대로, 2026-10-28 G4155)
    from dashboard.services.payer_split import biz_display
    _biz = biz_display(data) or '-'

    # 이모지는 raw Unicode 사용 — 취소 시 카드가 ``` 코드블록으로 감싸져도 정상 렌더됨
    # (:bell: 같은 shortcode는 코드블록 안에서 텍스트로 남음).
    # 시트 값은 고객 글(홈페이지·채널톡 이름·주소)이나 등록증 OCR 상호에서 올 수 있다 — 슬랙 표기(& < >)는
    #   모두 이스케이프해 '<!channel>'·위장 링크가 카드에서 동작하지 않게(2026-11-14 보안 점검 3차)
    def _sv(key):
        return slack_esc(_val(data, key))
    lines = [
        f"🔔 *[공사 확정 알림]*  `{slack_esc(code_safe)}`",
        "--------------------------------------------",
        f"📥 유입 구분 : {slack_esc(_format_inflow(_val(data, '유입 구분')))}",
        *([f"🤝 거래처명 : {slack_esc(_partner)}"] if _partner else []),
        f"🏢 사업자명 : {slack_esc(_biz)}",
        f"📍 현장 주소 : {_sv('현장 주소')}",
        f"👤 발주처 담당자 : {_sv('발주처 담당자')}",
        f"📞 발주처 연락처 : {_sv('발주처 연락처')}",
        f"✉️ 발주처 이메일 : {_sv('발주처 이메일')}",
        f"📋 공사 내용 : {_sv('공사 내용')}",
        f"🛠️ 도급 구분 : {_sv('도급 구분')}",
        f"👷 시공자 : {_sv('시공자')}",
        f"💲 공사 금액 : {slack_esc(amount_line)}",
        f"📅 공사 시작 : {slack_esc(_date_val(data, '공사 시작'))}",
        f"📅 공사 종료 : {slack_esc(_date_val(data, '공사 종료'))}",
    ]
    if folder_line:
        lines.append(folder_line)
    lines.append("--------------------------------------------")
    # 2026-07-09 사업자등록증 배지는 카드 구분선 바깥 하단에 별도 라인으로 표시.
    # 스레드에 파일 첨부 → Drive 저장 성공 시 chat.update로 True.
    # 첨부됨: (확인하기) 스레드 링크 — 파일 즉시 열람 (2026-07-16 UX 요청)
    # 미첨부: (첨부하기) 스레드 링크
    if license_attached:
        license_line = "📎 사업자등록증 : ✅ 첨부됨"
        if thread_permalink:
            license_line += f"  <{thread_permalink}|(확인하기)>"
    else:
        license_line = "📎 사업자등록증 : ⬜ 미첨부"
        if thread_permalink:
            license_line += f"  <{thread_permalink}|(첨부하기)>"
    lines.append(license_line)
    # 2026-07-09 리드 알림 스타일로 통일 — 상단 여백은 리드와 동일한 U+2800 라인.
    return "⠀\n" + '\n'.join(lines)


def _eapproval_buttons(code: str) -> list:
    """「📋 결재 요청」 — 전자결재 봇이 설정돼 있을 때만 (2026-10-30, 11-01 고르기로)."""
    try:
        from dashboard.blueprints.slack_eapproval import is_configured
        if not is_configured():
            return []
    except Exception:
        return []
    # 11-01 「📋 결재 요청」 고르기 — 고객 쪽 서류(계약서·보증보험·카드결제)만. 선택지 value = '양식|공사코드'.
    #   자금집행(돈 나가는 요청)은 #전자_결재 메뉴·[/]·계산서 글에서(사용자 결정 11-01).
    #   예전 카드의 [💸 자금집행 요청] 버튼(A_NEW_FROM_PROJECT)은 그대로 동작한다.
    from dashboard.services import e_approval as ea
    opts = [{**o, 'value': f"{o['value']}|{code}"} for o in ea.forms.project_card_options()]
    return [{'type': 'static_select', 'action_id': ea.A_PROJECT_FORM_PICK, 'options': opts,
             'placeholder': {'type': 'plain_text', 'text': '📋 결재 요청', 'emoji': True}}]


def _build_invoice_button_value(data: dict, code: str) -> str:
    """[계산서 요청] 버튼 value — 모달 pre-fill용 프로젝트 정보 JSON."""
    # 총액 1은 숫자만 — float('9600000.0') → 소수점 이하 절삭 후 digits 추출
    # (str(9600000.0)="9600000.0" 에서 '.'만 빼면 "96000000" 이 되는 10x 버그 방지)
    amount_raw = data.get('총액 1', '')
    try:
        amount_digits = str(int(float(str(amount_raw).replace(',', '').strip() or '0')))
        if amount_digits == '0':
            amount_digits = ''
    except (ValueError, TypeError):
        amount_digits = ''
    vat_raw = data.get('부가세')
    vat_sep = (
        vat_raw is True
        or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or vat_raw == 1
    )
    payload = {
        'code': code or '',
        'biz': _val(data, '사업자명'),
        'addr': _val(data, '현장 주소'),
        'amt': amount_digits or '',
        'vat': 'sep' if vat_sep else 'incl',
        'email': _val(data, '발주처 이메일'),
    }
    # dash 처리 — '-'는 빈값으로
    for k in ('biz', 'addr', 'email'):
        if payload[k] == '-':
            payload[k] = ''
    return json.dumps(payload, ensure_ascii=False)


def _thread_permalink(channel: str, ts: str) -> str:
    """이 메시지 스레드로 곧장 열리는 슬랙 웹 URL. `?thread_ts&cid`가 있어야 스레드 pane이 열림.
    workspace 도메인은 SLACK_WORKSPACE_DOMAIN 환경변수 (없으면 fallback)."""
    workspace = os.getenv('SLACK_WORKSPACE_DOMAIN', 'w1679118856-ybv966043').strip()
    ts_no_dot = (ts or '').replace('.', '')
    return f'https://{workspace}.slack.com/archives/{channel}/p{ts_no_dot}?thread_ts={ts}&cid={channel}'


def _build_blocks(
    data: dict, code: str, license_attached: bool = False,
    thread_permalink: Optional[str] = None,
) -> list:
    """공사 확정 알림 blocks — section(본문) + actions(3버튼) + 하단 여백 context.

    버튼: [계산서 요청] [내용 수정] [공사 취소]. 매니저가 밖에서 슬랙만으로 수정/취소 가능.
    thread_permalink 지정 시 사업자등록증 미첨부일 때만 스레드 진입 링크 삽입.
    """
    text = _build_message(
        data, code,
        license_attached=license_attached,
        thread_permalink=thread_permalink,
    )
    btn_value = _build_invoice_button_value(data, code)
    blocks: list = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
    ]
    # 2026-07-09 사업자등록증 라인과 액션 버튼 사이 여백 한 줄.
    blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]})
    blocks.append({
            'type': 'actions',
            'elements': [
                {
                    'type': 'button',
                    'text': {'type': 'plain_text', 'text': '🧾 세금계산서 요청', 'emoji': True},
                    'action_id': 'invoice_request_open',
                    'value': btn_value,
                },
                {
                    'type': 'button',
                    'text': {'type': 'plain_text', 'text': '✏️ 공사 정보 수정', 'emoji': True},
                    'action_id': 'project_edit_open',
                    'value': code,
                },
                *_eapproval_buttons(code),
                {
                    'type': 'button',
                    'text': {'type': 'plain_text', 'text': '❌ 공사 취소', 'emoji': True},
                    'action_id': 'project_cancel_confirm',
                    'value': code,
                    'confirm': {
                        'title': {'type': 'plain_text', 'text': '공사 취소 확인'},
                        'text': {
                            'type': 'plain_text',
                            'text': f'{code} 공사를 취소하시겠습니까?\n'
                                    f'관리 사이트의 [공사 취소] 버튼과 동일하게 처리됩니다.',
                        },
                        'confirm': {'type': 'plain_text', 'text': '공사 취소'},
                        'deny': {'type': 'plain_text', 'text': '아니오'},
                    },
                },
            ],
        })
    # 2026-07-09 리드 알림 스타일과 통일 — 카드 아래 여백.
    blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]})
    return blocks


def send_project_created_notification(data: dict, code: str) -> bool:
    """공사 확정 알림을 #공사_확정 채널에 발송 (section + [계산서 요청] 버튼).

    Args:
        data: 프로젝트 dict (시트 한국어 헤더 키 — 거래처/사업자명/현장 주소 등)
        code: 프로젝트 코드 (예: 'G3764-MJ')

    Returns:
        True 성공, False 실패 (호출자는 무시해도 무방 — 시트 등록은 이미 완료).
    """
    token = os.getenv('SLACK_PROJECT_BOT_TOKEN', '').strip()
    channel = os.getenv('SLACK_PROJECT_CHANNEL', '').strip()
    if not token:
        logger.debug('[PROJECT/SLACK] SLACK_PROJECT_BOT_TOKEN 미설정 — 알림 스킵')
        return False
    if not channel:
        logger.debug('[PROJECT/SLACK] SLACK_PROJECT_CHANNEL 미설정 — 알림 스킵')
        return False

    # fallback text (알림 미리보기용) — 리드 방식으로 짧은 요약만. blocks 안 텍스트는 별도.
    biz = slack_esc(_val(data, '사업자명'))
    text = f"[공사 확정] {code} {biz}".strip()
    blocks = _build_blocks(data, code)
    payload = {
        'channel': channel,
        'text': text,
        'blocks': blocks,
        'unfurl_links': False,
    }

    try:
        # 2026-07-10 safe_slack_post_url 로 이관 — 429·5xx·네트워크 오류 자동 재시도.
        #   기존엔 단일 urlopen 이라 슬랙 일시 장애 시 카드 유실 위험이 있었음.
        from dashboard.blueprints.slack_helpers import safe_slack_post_url
        resp = safe_slack_post_url(
            'https://slack.com/api/chat.postMessage', payload, token,
        )
        if resp.get('ok'):
            ts = resp.get('ts', '')
            logger.info(f"[PROJECT/SLACK] 공사 확정 알림 발송 완료: {code} (ts={ts})")
            # 편집 시 스레드 답글용 채널|ts 매핑 저장 (180일)
            if ts:
                try:
                    from dashboard.utils.redis_client import get_redis_client
                    rc = get_redis_client().redis
                    rc.set(
                        f'project_card_msg:{code}',
                        f'{channel}|{ts}',
                        ex=_CARD_MAP_TTL,
                    )
                    # 2026-07-08 역방향 매핑 (사업자등록증 첨부 등 스레드 이벤트 처리용).
                    # 스레드 답글이 들어오면 channel|ts로 프로젝트 코드를 즉시 조회.
                    rc.set(
                        f'project_thread:{channel}|{ts}',
                        code,
                        ex=_CARD_MAP_TTL,
                    )
                except Exception as _exc:
                    logger.debug(f'[PROJECT/SLACK] card 매핑 저장 실패 ({code}): {_exc}')
                # 사업자등록증 첨부 유도 링크는 ts를 알아야 만들 수 있어 chat.update으로 삽입.
                try:
                    permalink = _thread_permalink(channel, ts)
                    upd_blocks = _build_blocks(data, code, thread_permalink=permalink)
                    upd_payload = {
                        'channel': channel, 'ts': ts,
                        'text': text, 'blocks': upd_blocks,
                    }
                    upd_req = urllib.request.Request(
                        'https://slack.com/api/chat.update',
                        data=json.dumps(upd_payload, ensure_ascii=False).encode('utf-8'),
                        headers={
                            'Content-Type': 'application/json; charset=utf-8',
                            'Authorization': f'Bearer {token}',
                        },
                    )
                    with urllib.request.urlopen(upd_req, timeout=5) as _r2:
                        _ = json.loads(_r2.read())
                except Exception as _exc:
                    logger.debug(f'[PROJECT/SLACK] 첨부 링크 삽입 실패 ({code}): {_exc}')
            return True
        # 카드가 없으면 그 공사는 계산서 요청 버튼·리컨사일러 대상에서 빠짐 → 알림 (2026-10-29, 예전 WARNING)
        logger.error(f"[PROJECT/SLACK] 공사 확정 카드 발송 실패 — 카드 없음 ({code}): {resp.get('error')}",
                     extra={'force_alert': True})
        return False
    except Exception as exc:
        logger.error(f"[PROJECT/SLACK] 공사 확정 카드 발송 실패 — 카드 없음 ({code}): {exc}",
                     extra={'force_alert': True})
        return False


# ─────────────────────────────────────────────────────────────
# 편집 시 스레드 답글 (공사 확정 카드 밑 댓글로 변경 내역 전송)
# ─────────────────────────────────────────────────────────────
# 알림 대상 필드 (audit-worthy) — 잡음 필드는 제외
_NOTIFY_FIELDS = {
    '사업자', '유입 구분', '거래처명', '사업자명', '현장 주소',
    '공사 구분', '기계 분류', '브랜드',
    '공사 시작', '공사 종료', '공사 내용', '도급 구분', '시공자',
    '발주처 담당자', '발주처 연락처', '발주처 이메일',
    '담당자', '프로젝트 코드',
    '총액 1', '부가세',
    '계약금', '중도금', '잔금', '수금 날짜', '계산서',
    '수금 관련 특이사항',
    '공사 확정', 'Lead No',
    # 2026-07-08: 매니저는 공사 확정 후 폴더를 별도로 만들고 ID만 나중에 채우는 경우가
    # 흔함. 이 필드가 여기 없으면 폴더만 편집 시 카드가 stale 상태로 남아 매니저가
    # '탐색기에서 열기' 링크를 못 봄. 답글 히스토리 + 원본 카드 재렌더링 모두 트리거.
    '견적서 및 계약서 폴더 경로',
}


def _fmt_money(v) -> str:
    try:
        n = int(float(str(v).replace(',', '').strip() or '0'))
        return f'{n:,}'
    except (ValueError, TypeError):
        return str(v) if v is not None else '-'


def _fmt_vat(v) -> str:
    """부가세 값 → 사람 읽는 라벨."""
    if v is True or (isinstance(v, str) and v.strip().upper() in ('TRUE', 'Y', 'YES', '1')) or v == 1:
        return 'VAT 별도'
    return 'VAT 체크 안됨'


def _fmt_date(v) -> str:
    """날짜값 → 'YYYY-MM-DD'.

    지원 입력:
      - datetime/date object → strftime
      - ISO 문자열 ('2026-07-13...') → 앞 10자
      - Google Sheets serial number (46217) → 1899-12-30 + N일
      - None/빈문자열/공백/'-'/'NaT' → '-'
    """
    if v is None:
        return '-'
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    s = str(v).strip()
    if not s or s in ('-', 'NaT'):
        return '-'
    # Google Sheets serial number (2026-07-15 관측 G3857-SH 케이스)
    try:
        _serial = int(float(s))
        if 1 <= _serial <= 100000:
            from datetime import datetime as _dt, timedelta as _td
            return (_dt(1899, 12, 30) + _td(days=_serial)).strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        pass
    if len(s) >= 10 and s[4] == '-' and s[7] == '-':
        return s[:10]
    return s


def _fmt_field(field: str, value) -> str:
    """필드별 표시 포맷."""
    if field in ('총액 1', '계약금', '중도금', '잔금'):
        return _fmt_money(value)
    if field == '부가세':
        return _fmt_vat(value)
    if field in ('공사 시작', '공사 종료', '수금 날짜', '공사 확정'):
        return _fmt_date(value)
    if value is None or str(value).strip() == '':
        return '-'
    return str(value).strip()


_INVOICE_WATCH_FIELDS = {'총액 1', '부가세', '사업자명'}


def notify_invoice_card_amount_change(code: str, field_changes: list) -> bool:
    """프로젝트 편집 시 계산서 카드 스레드에 금액/부가세/사업자명 변경 알림.

    2026-07-16 추가: 매니저가 계산서 요청 카드 발송 이후 프로젝트 편집으로
    금액을 수정하는 경우 계산서 발행 담당자가 알아채지 못하는 문제 방지.

    Redis 스캔으로 code 매치 카드 찾음 (invoice_card:{channel}:{ts} → {code, amt, ...}).
    없으면 조용히 skip.
    """
    if not code or not field_changes:
        return False
    changes = [c for c in field_changes if c.get('field_name') in _INVOICE_WATCH_FIELDS]
    if not changes:
        return False

    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return False

    token = (
        os.getenv('SLACK_INVOICE_BOT_TOKEN', '').strip()
        or os.getenv('SLACK_BOT_TOKEN', '').strip()
    )
    if not token:
        return False

    def _money(v):
        try:
            n = int(float(str(v).replace(',', '').strip() or '0'))
            return f'{n:,}원'
        except Exception:
            return str(v) if v else '-'

    def _fmt(field, v):
        if field == '총액 1':
            return _money(v)
        if field == '부가세':
            s = str(v).strip().upper()
            if s in ('TRUE', 'Y', 'YES', '1') or v is True:
                return 'VAT 별도'
            return 'VAT 포함'
        return str(v) if v else '-'

    lines = [f':memo: *공사 금액 수정 알림* — `{code}`']
    for c in changes:
        label = c['field_name']
        old = _fmt(label, c.get('old_value'))
        new = _fmt(label, c.get('new_value'))
        if old == new:
            continue
        lines.append(f'• {label} : `{slack_esc(old)}` → *`{slack_esc(new)}`*')
    if len(lines) == 1:
        return False  # 실제 변경 없음
    lines.append('')
    lines.append('_시트 최신 값 기준. 계산서 발행 전 확인 부탁드립니다._')
    text = '\n'.join(lines)

    posted = 0
    for k in rc.scan_iter(match='invoice_card:*'):
        try:
            v = rc.get(k)
            if not v:
                continue
            meta = json.loads(v.decode() if isinstance(v, bytes) else v)
            if (meta.get('code') or '').strip() != code:
                continue
            ks = k.decode() if isinstance(k, bytes) else k
            _, channel, ts = ks.split(':', 2)
            payload = {'channel': channel, 'thread_ts': ts, 'text': text}
            req = urllib.request.Request(
                'https://slack.com/api/chat.postMessage',
                data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
                headers={
                    'Content-Type': 'application/json; charset=utf-8',
                    'Authorization': f'Bearer {token}',
                },
            )
            with urllib.request.urlopen(req, timeout=5) as r:
                r.read()
            posted += 1
            logger.info(f'[INVOICE/EDIT] 스레드 알림 발송: {code} (channel={channel} ts={ts})')
        except Exception as exc:
            logger.warning(f'[INVOICE/EDIT] 알림 발송 실패 ({code}, key={k}): {exc}')
    return posted > 0


_AMOUNT_ALERT_FIELDS = ('총액 1', '부가세')  # 영업사원 슬랙 금액 게이트와 동일 범위


def _dm_site_lines(data) -> list:
    """경영지원 DM 의 현장 줄 — 거래처명(분류값이면 생략) + 사업자명(나눠 내는 공사는 두 사람)."""
    if not data:
        return []
    from dashboard.services.partner_names import card_partner
    from dashboard.services.payer_split import biz_display
    partner = card_partner(_val(data, '거래처명'))
    biz = (str(biz_display(data) or _val(data, '사업자명') or '')).strip()
    return (([f'거래처명 : {slack_esc(partner)}'] if partner else [])
            + ([f'사업자명 : {slack_esc(biz)}'] if biz and biz != '-' else []))


def _project_card_permalink(code: str) -> str:
    """공사 확정 카드 permalink (없으면 '')."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        mapping = get_redis_client().redis.get(f'project_card_msg:{code}')
        if mapping:
            m = mapping if isinstance(mapping, str) else mapping.decode()
            ch, ts = m.split('|', 1)
            return _thread_permalink(ch, ts) or ''
    except Exception:
        pass
    return ''


_INFO_ALERT_FIELDS = ('현장 주소', '유입 구분')  # 이카운트에 같이 넣는 값 (2026-11-09 SB 요청)


def _info_val(v) -> str:
    """비교·표시용 — 공백 정리, 빈값·'-' 는 '-'."""
    s = ' '.join(str(v if v is not None else '').split())
    return s if s and s != '-' else '-'


def notify_info_edit_to_settlement(code: str, field_changes: list,
                                   editor_email: str = '',
                                   editor_label: str = '',
                                   latest_data: dict = None) -> bool:
    """공사 현장 주소·유입 구분이 바뀌면 경영지원(SB)에게 알림 DM — 승인 없이 알림만 (2026-11-09).

    SB 가 이카운트에 두 값을 같이 넣고 있어 원본이 바뀌면 ERP 도 고쳐야 함. 금액(요청→승인)과 달리
    이미 반영된 변경을 알리기만 한다. 금액 알림과 다르게 KiKO 편집도 보냄(ERP 는 SB 가 고치므로).
    빈 칸을 처음 채운 것도 보냄(이카운트에 빈 값으로 들어갔을 수 있음). SB 본인 편집·시스템 자동기록은 뺌.
    경로: PM 직접 편집(projects.py PUT) · 시트 직접수정(리컨사일러) — 슬랙 수정 창엔 두 칸이 없음.
    """
    changes = [
        c for c in (field_changes or [])
        if c.get('field_name') in _INFO_ALERT_FIELDS
        and _info_val(c.get('old_value')) != _info_val(c.get('new_value'))
    ]
    if not changes:
        return False
    if editor_label and editor_label.startswith('시스템 자동기록'):
        return False
    from dashboard.services.settlement_checkers import info_notice_ids
    _to = info_notice_ids(editor_email)
    if not _to:
        return False
    from dashboard.services.slack_notify_bot import notify_bot_token
    token = notify_bot_token()  # DM 은 공용 알림 봇(없으면 메인봇) — im:write 필요
    if not token:
        return False

    lines = [f':information_source: *[공사 정보 변경 알림]*  `{code}`']
    lines.extend(_dm_site_lines(latest_data))
    if editor_label:
        lines.append(f'변경 경로 : {slack_esc(editor_label)}')
    elif editor_email:
        lines.append(f'변경자 : {editor_email.split("@")[0].upper()} (PM 직접 편집)')
    for c in changes:
        f = c['field_name']
        lines.append(f'- {f}: {slack_esc(_info_val(c.get("old_value")))} → {slack_esc(_info_val(c.get("new_value")))}')
    lines.append('')
    lines.append('_이미 반영된 변경입니다(승인 필요 없음). 이카운트에도 반영해주세요._')
    permalink = _project_card_permalink(code)
    if permalink:
        lines.append('')  # 카드 링크는 한 줄 띄움 (2026-11-09 사용자 요청)
        lines.append(f'<{permalink}|공사 확정 카드 보기>')
    text = '\n'.join(lines)

    try:
        from slack_sdk import WebClient
        dm = WebClient(token=token)
        sent = 0
        for uid in _to:
            im = dm.conversations_open(users=uid)
            dm_ch = ((im.get('channel') or {}) or {}).get('id')
            if not dm_ch:
                logger.warning(f'[PROJECT/SLACK/정보DM] IM 개설 실패 ({code}, {uid})')
                continue
            dm.chat_postMessage(channel=dm_ch, text=text, unfurl_links=False)
            sent += 1
        if sent:
            logger.info(f'[PROJECT/SLACK/정보DM] 경영지원 알림 발송: {code} '
                        f'({", ".join(c["field_name"] for c in changes)})')
        return bool(sent)
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/정보DM] 경영지원 DM 실패 ({code}): {exc}')
        return False


def notify_amount_edit_to_settlement(code: str, field_changes: list,
                                     editor_email: str = '',
                                     editor_label: str = '',
                                     latest_data: dict = None) -> bool:
    """공사 금액(총액 1·부가세)이 경영지원을 거치지 않고 변경되면 경영지원(settlement_checkers)에게 별도 DM.

    2026-09-14 신설. 금액 변경이 샛별 승인(#영업_관리 요청 ✅)을 우회하는 두 경로 모두 커버:
      ① PM 직접 편집 — `update_project` 호출부가 `editor_email`(세션 이메일) 전달.
         경영지원 담당(SB·KiKO) 편집이면 경영지원을 거친 변경이라 skip.
      ② 시트 직접수정 — 리컨사일러(project_reconcile)가 `editor_label='시트 직접수정'` 전달
         (편집자 식별 불가라 skip 없음; 총액1·부가세는 시트에서 드물게 바뀌어 노이즈 적음).
    이미 반영된 변경이므로 ✅승인이 아니라 FYI 알림.
    """
    changes = [
        c for c in (field_changes or [])
        if c.get('field_name') in _AMOUNT_ALERT_FIELDS
        and _fmt_field(c['field_name'], c.get('old_value'))
        != _fmt_field(c['field_name'], c.get('new_value'))
    ]
    if not changes:
        return False
    # 시스템 자동기록(OCR 등)은 사람의 무단 변경이 아니므로 제외
    if editor_label and editor_label.startswith('시스템 자동기록'):
        return False

    from dashboard.services.settlement_checkers import checkers, is_office_editor
    # 경영지원 담당(SB·KiKO)이 고친 건 경영지원을 거친 변경 → 알림 없음 (11-02 G4242: SB 가 요청을 반영했는데 나머지 승인자에게 감)
    if is_office_editor(editor_email):
        return False
    # JW·YG 는 고친 본인 DM 만 건너뜀 — 나머지 승인자는 알아야 함
    #   (10-29 JW·YG 도 승인자가 되면서 '누구든 승인자면 전부 skip' 이면 영업이 자기 공사 금액을 바꿔도 아무도 모름)
    _me = (editor_email or '').strip().lower()
    _to = [cid for cid, em in checkers() if not (_me and em == _me)]
    if not _to:
        return False

    from dashboard.services.slack_notify_bot import notify_bot_token
    token = notify_bot_token()  # DM 은 공용 알림 봇(없으면 메인봇) — im:write 필요
    if not token:
        return False

    permalink = _project_card_permalink(code)

    lines = [f':rotating_light: *[공사 금액 변경 알림]*  `{code}`']
    lines.extend(_dm_site_lines(latest_data))   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
    if editor_label:
        lines.append(f'변경 경로 : {slack_esc(editor_label)}')
    elif editor_email:
        lines.append(f'변경자 : {editor_email.split("@")[0].upper()} (PM 직접 편집)')
    for c in changes:
        f = c['field_name']
        lines.append(
            f'- {f}: {slack_esc(_fmt_field(f, c.get("old_value")))} '
            f'→ {slack_esc(_fmt_field(f, c.get("new_value")))}'
        )
    lines.append('')
    lines.append('_경영지원을 거치지 않은 공사 금액 변경입니다. 회계·수금 반영을 확인해 주세요._')
    # 이카운트 차액 전표 — 이 DM 은 알림만이라 주말에 오면 묻혔다(11-15 일 G4281 7,777,777→840,000 누락, 11-26).
    #   이카운트 업로드 화면은 넣기 전까지 목록에 남으니 거기로 안내
    _gw = ((os.getenv('GW_PUBLIC_URL') or '').strip() or 'https://pm.itg-aircon.com').rstrip('/')
    lines.append(f'이카운트에도 차액 전표가 필요해요 → <{_gw}/finance/ecount|이카운트 업로드>에서 넣고 [넣음 표시]')
    if permalink:
        lines.append(f'<{permalink}|공사 확정 카드 보기>')
    text = '\n'.join(lines)

    try:
        from slack_sdk import WebClient
        dm = WebClient(token=token)
        sent = 0
        for checker_id in _to:
            im = dm.conversations_open(users=checker_id)
            dm_ch = ((im.get('channel') or {}) or {}).get('id')
            if not dm_ch:
                logger.warning(f'[PROJECT/SLACK/금액DM] IM 개설 실패 ({code}, {checker_id})')
                continue
            dm.chat_postMessage(channel=dm_ch, text=text, unfurl_links=False)
            sent += 1
        if not sent:
            return False
        logger.info(f'[PROJECT/SLACK/금액DM] 경영지원 알림 발송: {code} ({len(changes)}필드)')
        return True
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/금액DM] 경영지원 DM 실패 ({code}): {exc}')
        return False


def notify_total2_payer_change(code: str, old_total2: int, new_total2: int, plan: dict,
                               editor_email: str = '', latest_data: dict = None) -> bool:
    """나눠 내는 공사 부담자 설정으로 총액 2 가 바뀌면 경영지원(정산 승인자)에게 DM (2026-10-21).

    '현금 · 부가세 없음' 부담자 몫엔 부가세를 붙이지 않아 총액 2 가 시스템으로 바뀐다(매니저도 설정 가능 →
    사용자 결정: 누구나 + 경영지원 알림). notify_amount_edit_to_settlement 와 같은 DM 경로·제외 규칙.
    """
    if not old_total2 or int(old_total2) == int(new_total2):
        return False
    from dashboard.services.settlement_checkers import checkers, is_office_editor
    if is_office_editor(editor_email):   # 경영지원 담당(SB·KiKO)이 설정한 건 알림 없음
        return False
    _me = (editor_email or '').strip().lower()
    _to = [cid for cid, em in checkers() if not (_me and em == _me)]   # 편집한 승인자 본인만 빼고
    if not _to:
        return False
    token = os.getenv('SLACK_BOT_TOKEN', '').strip()
    if not token:
        return False

    free = [p for p in (plan or {}).values() if p and p.get('vat_free')]
    lines = [f':rotating_light: *[공사 금액 변경 알림]*  `{code}`']
    addr = _val(latest_data, '현장 주소') if latest_data else ''
    lines.extend(_dm_site_lines(latest_data))   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
    if addr:
        lines.append(f'현장 주소 : {slack_esc(addr)}')
    who = editor_email.split('@')[0].upper() if editor_email else '-'
    lines.append(f'변경 경로 : PM 부담자 설정 ({who})')
    lines.append(f'- 총액2: {int(old_total2):,}원 → {int(new_total2):,}원')   # PM 화면 표기와 같게 붙여 씀
    if free:
        for p in free:
            lines.append(f"- 사유: {slack_esc(p.get('role', ''))} {slack_esc(p.get('name', ''))} {int(p.get('amount') or 0):,}원을 "
                         "'현금 · 부가세 없음'으로 설정해 그 몫엔 부가세를 붙이지 않음")
    else:
        lines.append("- 사유: '현금 · 부가세 없음' 부담자를 빼서 총액2를 원래 계산으로 되돌림")
    lines.append('')
    # 10-21 G4148: '반영을 확인해 주세요'만 있으니 경영지원이 총액 1 을 직접 줄여 부가세가 두 번 빠짐 → 손댈 것 없음을 분명히
    lines.append('_총액2·미수금은 시스템이 이미 바꿨습니다. 총액1은 그대로 두세요(부가세 없는 몫도 총액1에 그대로 포함). '
                 '회계 쪽 반영만 확인해 주세요._')
    text = '\n'.join(lines)
    try:
        from slack_sdk import WebClient
        dm = WebClient(token=token)
        sent = 0
        for checker_id in _to:
            im = dm.conversations_open(users=checker_id)
            dm_ch = ((im.get('channel') or {}) or {}).get('id')
            if not dm_ch:
                logger.warning(f'[PROJECT/SLACK/총액2DM] IM 개설 실패 ({code}, {checker_id})')
                continue
            dm.chat_postMessage(channel=dm_ch, text=text, unfurl_links=False)
            sent += 1
        if not sent:
            return False
        logger.info(f'[PROJECT/SLACK/총액2DM] 경영지원 알림 발송: {code} {int(old_total2):,}→{int(new_total2):,}')
        return True
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/총액2DM] 경영지원 DM 실패 ({code}): {exc}')
        return False


def _with_cached_partner(code: str, data: dict) -> dict:
    """카드에 그릴 data 의 거래처명이 아직 묶음(온라인·전화…)이고 캐시엔 이름이 있으면 캐시 이름으로.

    사람이 고친 이름을 옛 캐시로 덮지 않도록 묶음 → 이름 방향만 바꾼다."""
    try:
        from dashboard.services.partner_names import is_partner_name
        if is_partner_name(data.get('거래처명')):
            return data
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in get_project_records() or []
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
        cached = str((rec or {}).get('거래처명') or '').strip()
        return dict(data, 거래처명=cached) if is_partner_name(cached) else data
    except Exception:
        return data


def notify_project_field_changes(code: str, field_changes: list, latest_data: dict = None,
                                 editor: str = '') -> bool:
    """편집된 필드들을 공사 확정 카드 스레드에 답글로 전송 + 원본 카드 최신 데이터로 재렌더링.

    Args:
        code: 프로젝트 코드 (변경 후 코드)
        field_changes: [{'field_name', 'old_value', 'new_value'}, ...]
        latest_data: 편집 후 시트 dict (있으면 원본 카드 blocks 갱신)

    스레드 답글 = 편집 히스토리 로그, 원본 카드 = 항상 최신 스냅샷.
    _NOTIFY_FIELDS에 포함된 필드만 답글에 표시. Redis에 카드 매핑 없으면 skip.
    """
    if not code or not field_changes:
        return False

    # field_changes 항목 구조: {'field_name', 'old_value', 'new_value'}
    # 대상 필드 필터
    relevant = [c for c in field_changes if c.get('field_name') in _NOTIFY_FIELDS]

    # 실제로 값이 다른 것만 (동일값 저장은 노이즈)
    def _neq(c):
        o = _fmt_field(c['field_name'], c.get('old_value'))
        n = _fmt_field(c['field_name'], c.get('new_value'))
        return o != n
    relevant = [c for c in relevant if _neq(c)]
    if not relevant:
        return False

    # 사업자명·폴더가 바뀌면 등록증 판정(거래처 탭·재사용·자기 폴더)이 뒤집힐 수 있다 → 판정 캐시 비움.
    #   '없음' 판정은 1시간 캐시라, 사업자명을 '-'에서 채워도 그동안 계산서 요청이 막혔다
    #   (2026-10-22 G4058 — 시트에 사업자명을 넣었는데 이전 '없음' 판정이 남아 있었음).
    if any(c.get('field_name') in ('사업자명', '견적서 및 계약서 폴더 경로') for c in relevant):
        try:
            from dashboard.services.business_license_handler import invalidate_license_state
            invalidate_license_state(code)
        except Exception as exc:
            logger.debug(f'[PROJECT/SLACK/편집] 등록증 판정 캐시 비우기 실패 ({code}): {exc}')

    # 사업자명이 채워지거나 바뀌면 같은 곳 공사 묶기(거래처명 소급) — 온라인 고객은 등록 때 사업자명이
    #   비어 있다가 등록증 OCR·편집으로 채워진다(2026-10-22). 소급 쪽 알림은 거래처명만 바꿔 여기로 안 돌아옴.
    #   시트를 몇 번 읽으므로 따로 돌려 이 답글을 늦추지 않음.
    _biz_change = next((c for c in relevant if c.get('field_name') == '사업자명'), None)
    if _biz_change:
        def _bind_place(_biz=str(_biz_change.get('new_value') or ''),
                        _old=str(_biz_change.get('old_value') or '')):
            try:
                from dashboard.services.partner_names import apply_place_on_biz_change
                apply_place_on_biz_change(code, _biz, old_biz=_old)
            except Exception as exc:
                logger.warning(f'[PROJECT/SLACK/편집] 같은 곳 거래처명 묶기 실패 ({code}): {exc}')
        import threading as _th
        _th.Thread(target=_bind_place, daemon=True).start()

    # Redis에서 채널|ts 조회 (코드가 변경됐으면 old_code로도 시도)
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return False

    mapping = rc.get(f'project_card_msg:{code}')
    if not mapping:
        # 코드 재발번된 경우 old_code로 조회
        code_change = next((c for c in field_changes if c.get('field_name') == '프로젝트 코드'), None)
        if code_change and code_change.get('old_value'):
            old_code = str(code_change['old_value']).strip()
            mapping = rc.get(f'project_card_msg:{old_code}')
            if mapping:
                # 새 코드로 재매핑 (정방향)
                try:
                    rc.set(f'project_card_msg:{code}', mapping, ex=_CARD_MAP_TTL)
                    rc.delete(f'project_card_msg:{old_code}')
                except Exception:
                    pass
                # 2026-07-10 fix — 역방향 매핑 (project_thread:{channel}|{ts}) 값 갱신.
                #   기존엔 정방향(project_card_msg)만 재매핑하고 역방향은 old_code 그대로 남아
                #   사업자등록증 첨부·스레드 답글 등 이벤트 처리 시 project_code 조회 결과가
                #   old_code 반환 → 잘못된 프로젝트로 라우팅 위험이 있었음.
                try:
                    mapping_str = mapping if isinstance(mapping, str) else mapping.decode()
                    rc.set(f'project_thread:{mapping_str}', code, ex=_CARD_MAP_TTL)
                except Exception as _rev_exc:
                    logger.debug(f'[PROJECT/SLACK] 역방향 매핑 갱신 실패 ({old_code}→{code}): {_rev_exc}')
    if not mapping:
        logger.debug(f'[PROJECT/SLACK/편집] card 매핑 없음, skip ({code})')
        return False

    try:
        channel, ts = mapping.split('|', 1) if isinstance(mapping, str) else mapping.decode().split('|', 1)
    except Exception:
        return False

    # 본문 조립
    _who = f'  ({slack_esc(str(editor).strip())})' if str(editor or '').strip() else ''
    lines = [f'[{code} 데이터 수정 알림]{_who}']
    for c in relevant:
        f = c['field_name']
        old_disp = slack_esc(_fmt_field(f, c.get('old_value')))
        new_disp = slack_esc(_fmt_field(f, c.get('new_value')))
        lines.append(f'- {f}: {old_disp} → {new_disp}')
    text = '\n'.join(lines)

    token = os.getenv('SLACK_PROJECT_BOT_TOKEN', '').strip()
    if not token:
        return False

    try:
        payload = {
            'channel': channel,
            'thread_ts': ts,
            'text': text,
            'unfurl_links': False,
        }
        # 2026-07-10 safe_slack_post_url 로 이관 (재시도 자동화).
        from dashboard.blueprints.slack_helpers import safe_slack_post_url
        resp = safe_slack_post_url(
            'https://slack.com/api/chat.postMessage', payload, token,
        )
        if resp.get('ok'):
            logger.info(f'[PROJECT/SLACK/편집] 변경 알림 답글 완료: {code} ({len(relevant)}개 필드)')
            reply_ok = True
            # 알린 변경을 리컨사일러 스냅샷에도 반영 → 같은 변경 '(시트 직접수정)' 중복 댓글 방지
            #   (PM·슬랙 편집 공통. PM 15분 마커가 서버 재시작 등으로 만료돼도 안전, 2026-10-06)
            try:
                from dashboard.services.project_reconcile import sync_snapshot_fields
                sync_snapshot_fields(code, {c['field_name']: c.get('new_value') for c in relevant})
            except Exception as _snap_exc:
                logger.debug(f'[PROJECT/SLACK/편집] 스냅샷 동기화 실패 ({code}): {_snap_exc}')
        else:
            logger.warning(f'[PROJECT/SLACK/편집] 답글 실패 ({code}): {resp.get("error")}')
            reply_ok = False
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/편집] 답글 예외 ({code}): {exc}')
        reply_ok = False

    # 견적서 폴더 경로가 (유효값으로) 등록·변경됐으면, 폴더 미등록으로 실패했던
    # 사업자등록증 첨부를 자동 재저장 (2026-08-28). folder_hint로 방금 등록된 값을 넘겨
    # write-behind 시트 반영 지연을 우회.
    try:
        _folder_change = next(
            (c for c in relevant
             if c.get('field_name') == '견적서 및 계약서 폴더 경로'
             and str(c.get('new_value') or '').strip()),
            None,
        )
        if _folder_change:
            from dashboard.services.business_license_handler import retry_pending_license
            retry_pending_license(code, folder_hint=str(_folder_change.get('new_value') or ''))
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/편집] 사업자등록증 자동 재시도 예외 ({code}): {exc}')

    # 원본 카드도 최신 데이터로 재렌더링 (스레드 답글과 독립적으로 시도)
    #   취소된 공사는 skip — 원본 카드는 '공사 취소' 회색 카드(+되돌리기 버튼)라 일반 카드로 다시 그리면
    #   취소 표시·버튼이 사라짐. 관리자 사후 정정(2026-10-16 취소 건 편집 허용)은 스레드 댓글로만 남김.
    _cancelled = bool(_spec_cancelled(str((latest_data or {}).get('수금 관련 특이사항') or '')))
    if _cancelled:
        logger.info(f'[PROJECT/SLACK/편집] 취소된 공사 — 원본 카드 재렌더 생략, 댓글만 ({code})')
    if latest_data is not None and not _cancelled:
        if _biz_change:
            # 사업자명이 바뀌면 거래처명이 따로(_bind_place) 따라 바뀜 — 그쪽이 먼저 끝났으면 캐시의 새 이름으로
            #   그림. 늦게 끝나면 그쪽이 카드를 다시 그림(promote_previous). 2026-10-28 R4227 등 6장 옛 이름
            latest_data = _with_cached_partner(code, latest_data)
        try:
            # 사업자등록증 상태 유지 — 편집으로 카드가 재렌더링되면서 배지가 뒤집히면 안 됨.
            try:
                from dashboard.services.business_license_handler import verify_license_exists
                license_attached = verify_license_exists(code)
            except Exception:
                license_attached = False
            permalink = _thread_permalink(channel, ts)
            new_blocks = _build_blocks(
                latest_data, code,
                license_attached=license_attached,
                thread_permalink=permalink,
            )
            biz = slack_esc(_val(latest_data, '사업자명'))
            new_text = f"[공사 확정] {code} {biz}".strip()
            payload = {
                'channel': channel,
                'ts': ts,
                'text': new_text,
                'blocks': new_blocks,
            }
            req = urllib.request.Request(
                'https://slack.com/api/chat.update',
                data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
                headers={
                    'Content-Type': 'application/json; charset=utf-8',
                    'Authorization': f'Bearer {token}',
                },
            )
            with urllib.request.urlopen(req, timeout=5) as r:
                up_resp = json.loads(r.read())
            if up_resp.get('ok'):
                logger.info(f'[PROJECT/SLACK/편집] 원본 카드 갱신 완료: {code}')
            else:
                logger.warning(f'[PROJECT/SLACK/편집] 원본 카드 갱신 실패 ({code}): {up_resp.get("error")}')
        except Exception as exc:
            logger.warning(f'[PROJECT/SLACK/편집] 원본 카드 갱신 예외 ({code}): {exc}')

    return reply_ok


def refresh_project_card_license(
    code: str,
    latest_data: Optional[dict] = None,
    fallback_channel: str = '',
    fallback_message_ts: str = '',
) -> bool:
    """사업자등록증 첨부 상태 변경 시 원본 공사 확정 카드를 chat.update로 갱신.

    스레드에 사업자등록증 파일이 첨부돼 Drive 저장이 성공한 직후 호출.
    latest_data가 없으면 시트에서 최신 프로젝트 데이터를 재조회한다(있으면 그대로 사용).

    2026-07-13: 오래된 카드는 project_card_msg Redis 매핑이 없어 skip 되던 문제 →
    fallback_channel/fallback_message_ts (스레드 첨부 handler 가 알고 있는 값) 를
    받아 매핑 실패 시 재구성.
    """
    if not code:
        return False

    token = os.getenv('SLACK_PROJECT_BOT_TOKEN', '').strip()
    if not token:
        return False

    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return False

    channel, ts = '', ''
    mapping = rc.get(f'project_card_msg:{code}')
    if mapping:
        try:
            channel, ts = (
                mapping.split('|', 1) if isinstance(mapping, str) else mapping.decode().split('|', 1)
            )
        except Exception:
            channel, ts = '', ''
    # Redis 매핑 없음 → handler 가 넘긴 (channel, thread_ts) 사용
    if (not channel or not ts) and fallback_channel and fallback_message_ts:
        channel, ts = fallback_channel, fallback_message_ts
        # 다음 첨부는 Redis hit 되도록 매핑 저장 (30일 TTL)
        try:
            rc.setex(f'project_card_msg:{code}', _CARD_MAP_TTL, f'{channel}|{ts}')
        except Exception:
            pass
    if not channel or not ts:
        logger.debug(f'[PROJECT/SLACK/사업자] card 매핑·fallback 모두 없음, skip ({code})')
        return False

    if latest_data is None:
        try:
            from dashboard.services.project_service import get_project_records
            records = get_project_records() or []
            latest_data = next(
                (r for r in records if (r.get('프로젝트 코드') or '').strip() == code),
                None,
            )
        except Exception:
            latest_data = None
    if not latest_data:
        logger.debug(f'[PROJECT/SLACK/사업자] 프로젝트 데이터 조회 실패, skip ({code})')
        return False
    # 취소된 공사는 원본 카드가 '공사 취소' 회색 카드(+되돌리기 버튼) — 일반 카드로 그리면 취소 표시가 사라짐
    #   (notify_project_field_changes 와 같은 기준. 2026-10-28 거래처명 자동 변경 후 카드 갱신에도 씀)
    if _spec_cancelled(str(latest_data.get('수금 관련 특이사항') or '')):
        logger.info(f'[PROJECT/SLACK/사업자] 취소된 공사 — 원본 카드 갱신 생략 ({code})')
        return False
    latest_data = _with_cached_partner(code, latest_data)

    try:
        from dashboard.services.business_license_handler import verify_license_exists
        license_attached = verify_license_exists(code)
    except Exception:
        license_attached = False

    try:
        permalink = _thread_permalink(channel, ts)
        new_blocks = _build_blocks(
            latest_data, code,
            license_attached=license_attached,
            thread_permalink=permalink,
        )
        biz = slack_esc(_val(latest_data, '사업자명'))
        new_text = f"[공사 확정] {code} {biz}".strip()
        payload = {
            'channel': channel,
            'ts': ts,
            'text': new_text,
            'blocks': new_blocks,
        }
        req = urllib.request.Request(
            'https://slack.com/api/chat.update',
            data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
            headers={
                'Content-Type': 'application/json; charset=utf-8',
                'Authorization': f'Bearer {token}',
            },
        )
        with urllib.request.urlopen(req, timeout=5) as r:
            resp = json.loads(r.read())
        if resp.get('ok'):
            logger.info(
                f'[PROJECT/SLACK/사업자] 원본 카드 갱신 완료: {code} '
                f'(license_attached={license_attached})'
            )
            return True
        logger.warning(
            f'[PROJECT/SLACK/사업자] 원본 카드 갱신 실패 ({code}): {resp.get("error")}'
        )
        return False
    except Exception as exc:
        logger.warning(f'[PROJECT/SLACK/사업자] 원본 카드 갱신 예외 ({code}): {exc}')
        return False
