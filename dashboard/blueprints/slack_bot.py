"""
Slack 봇 블루프린트 (ITG 관리 봇)
- /slack/events : 슬랙이 우리 서버를 호출하는 단일 진입점
- 슬래시 명령, 인터랙티브 컴포넌트, 이벤트(file_shared, message 등) 모두 처리

환경변수:
  SLACK_BOT_TOKEN      - xoxb-... (Bot User OAuth Token)
  SLACK_SIGNING_SECRET - 슬랙이 우리 서버 호출 시 서명 검증용
  SLACK_BOT_ENABLED    - 'true' 일 때만 활성화 (기본 false 안전)
"""

import os
import re
import secrets
import sys
import time
import textwrap
import threading
import logging
import json
import urllib.request
from datetime import date, datetime
from typing import Optional
from flask import Blueprint, request, jsonify

from dashboard.utils.logging_config import get_logger
from dashboard.blueprints.slack_helpers import (
    _format_date_for_sheet,
    _format_visit_date_range,
    _split_visit_date_range,
    _v,
    _v_multi,
    _to_initial,
    _slack_user_to_initial,
    _slack_user_to_korean_name,
    SALES_INITIALS,
    slack_truncate,
)

logger = get_logger(__name__)

slack_bp = Blueprint('slack_bot', __name__, url_prefix='/slack')


# ─────────────────────────────────────────────────────────────
# 활성화 여부 + slack_bolt App 초기화
# ─────────────────────────────────────────────────────────────
_BOT_ENABLED = os.getenv('SLACK_BOT_ENABLED', 'false').lower() == 'true'
_BOT_TOKEN = os.getenv('SLACK_BOT_TOKEN', '')
_SIGNING_SECRET = os.getenv('SLACK_SIGNING_SECRET', '')

# 공사 현황 알림 봇 (별도 토큰/secret) — /공사확정 슬래시 + 모달 처리
_PROJECT_BOT_TOKEN = os.getenv('SLACK_PROJECT_BOT_TOKEN', '')
_PROJECT_SIGNING_SECRET = os.getenv('SLACK_PROJECT_SIGNING_SECRET', '')

# 방문 일정 알림 봇 (별도 토큰/secret) — #방문_일정 카드 + 날짜 수정/취소 액션
_VISIT_BOT_TOKEN = os.getenv('SLACK_VISIT_BOT_TOKEN', '')
_VISIT_SIGNING_SECRET = os.getenv('SLACK_VISIT_SIGNING_SECRET', '')

# A/S 사후 관리 봇 (별도 토큰/secret) — /as 슬래시 + 3단계 모달 흐름
_AS_BOT_TOKEN = os.getenv('SLACK_AS_BOT_TOKEN', '')
_AS_SIGNING_SECRET = os.getenv('SLACK_AS_SIGNING_SECRET', '')

# 세금계산서 관리 알림 봇 (별도 토큰/secret) — #영업_관리 카드 발송 + 스레드 첨부 자동 완료
_INVOICE_BOT_TOKEN = os.getenv('SLACK_INVOICE_BOT_TOKEN', '')
_INVOICE_SIGNING_SECRET = os.getenv('SLACK_INVOICE_SIGNING_SECRET', '')

# 수금 관리 알림 봇 (별도 토큰/secret) — 입금 카드 발송(payment_sync)은 WebClient,
# 여기선 [🗑 삭제] 버튼 인터랙션만 처리 (정정·취소 회색 카드 정리)
_PAYMENT_BOT_TOKEN = os.getenv('SLACK_PAYMENT_BOT_TOKEN', '')
_PAYMENT_SIGNING_SECRET = os.getenv('SLACK_PAYMENT_SIGNING_SECRET', '')

# 문서변환봇 (별도 토큰/secret, 2026-10-22) — HWP·PDF 를 글로 바꿔 답글.
# 알림 봇들과 역할을 섞지 않으려 분리(온라인 문의 봇이 공고 내용을 답하면 헷갈림).
_DOCVIEW_BOT_TOKEN = os.getenv('SLACK_DOCVIEW_BOT_TOKEN', '')
_DOCVIEW_SIGNING_SECRET = os.getenv('SLACK_DOCVIEW_SIGNING_SECRET', '')

# 전자결재 봇 (별도 토큰/secret, 2026-10-30) — 결재 카드·승인 버튼은 전부 이 봇 하나가 맡는다.
_EAPPROVAL_BOT_TOKEN = os.getenv('SLACK_EAPPROVAL_BOT_TOKEN', '')
_EAPPROVAL_SIGNING_SECRET = os.getenv('SLACK_EAPPROVAL_SIGNING_SECRET', '')
# 휴가 봇 (별도 토큰/secret, 2026-11-05) — 휴가 신청·JW→YG 승인 DM·#휴가_일정 알림 (blueprints/slack_leave.py)
_LEAVE_BOT_TOKEN = os.getenv('SLACK_LEAVE_BOT_TOKEN', '')
_LEAVE_SIGNING_SECRET = os.getenv('SLACK_LEAVE_SIGNING_SECRET', '')
# 카카오톡 채팅 알림 봇 (별도 토큰/secret, 2026-12-04) — 카톡 업무 단톡방 보내기 창·버튼 (blueprints/slack_kakao.py)
_KAKAO_BOT_TOKEN = os.getenv('SLACK_KAKAO_BOT_TOKEN', '')
_KAKAO_SIGNING_SECRET = os.getenv('SLACK_KAKAO_SIGNING_SECRET', '')

_slack_app = None
_slack_handler = None
_project_slack_app = None
_project_slack_handler = None
_visit_slack_app = None
_visit_slack_handler = None
_as_slack_app = None
_as_slack_handler = None
_invoice_slack_app = None
_invoice_slack_handler = None
_payment_slack_app = None
_payment_slack_handler = None
_docview_slack_app = None
_docview_slack_handler = None
_eapproval_slack_app = None
_eapproval_slack_handler = None
_leave_slack_app = None
_leave_slack_handler = None
_kakao_slack_app = None
_kakao_slack_handler = None

def _init_slack_app():
    """slack_bolt App 지연 초기화 (환경변수 누락 시 안전하게 비활성화)"""
    global _slack_app, _slack_handler

    if not _BOT_ENABLED:
        logger.info("[SLACK] SLACK_BOT_ENABLED=false — 봇 비활성화")
        return False

    if not _BOT_TOKEN or _BOT_TOKEN.startswith('여기에') or 'your' in _BOT_TOKEN.lower():
        logger.warning("[SLACK] SLACK_BOT_TOKEN 미설정 — 봇 비활성화")
        return False

    if not _SIGNING_SECRET or _SIGNING_SECRET.startswith('여기에') or 'your' in _SIGNING_SECRET.lower():
        logger.warning("[SLACK] SLACK_SIGNING_SECRET 미설정 — 봇 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        # Bolt 자체 디버그 로그 활성화 (메시지 라우팅 추적)
        import logging
        logging.getLogger("slack_bolt").setLevel(logging.DEBUG)
        logging.getLogger("slack_bolt.App").setLevel(logging.DEBUG)

        _slack_app = App(
            token=_BOT_TOKEN,
            signing_secret=_SIGNING_SECRET,
            # process_before_response=True : Flask 환경에서 필요
            process_before_response=True,
        )
        _slack_handler = SlackRequestHandler(_slack_app)

        # 핸들러 등록
        install_staff_gate(_slack_app, '메인봇', '이 기능')   # 5차 점검 #3 — 상담·리드 카드
        _register_handlers(_slack_app)
        try:   # 워크플로 단계 「전화 문의 등록 열기」 → 우리 창 (2026-12-03, blueprints/slack_lead_entry.py)
            from dashboard.blueprints.slack_lead_entry import register_lead_entry_handlers, recover_on_boot
            register_lead_entry_handlers(_slack_app, kinds=('phone',))
            recover_on_boot()   # 재시작으로 끊긴 등록이 있으면 등록자에게 내용 DM
        except Exception as _le_exc:
            logger.error(f"[SLACK] 리드 등록 단계(전화) 등록 실패: {_le_exc}", exc_info=True)

        # 토큰 유효성 health check — 시작 시 즉시 인지 (2026-07-10)
        _verify_bot_token(_slack_app.client, '메인 봇')

        logger.info("[SLACK] 봇 초기화 완료 ✅")
        return True

    except Exception as exc:
        logger.error(f"[SLACK] 봇 초기화 실패: {exc}", exc_info=True)
        return False


def _verify_bot_token(client, bot_label: str) -> bool:
    """auth_test 호출로 봇 토큰 유효성 즉시 확인 (2026-07-10).

    - 성공: team/user/user_id 로그 출력, True 반환
    - 실패 (invalid_auth, account_inactive, token_revoked 등): 명확한 경고
    - 네트워크 오류: warning 로그 후 True 반환 (부팅 자체는 계속)
    """
    try:
        res = client.auth_test()
        if res.get('ok'):
            logger.info(
                f'[SLACK/HEALTH] {bot_label} 토큰 유효 ✓ '
                f'team={res.get("team", "?")} bot={res.get("user", "?")} '
                f'user_id={res.get("user_id", "?")}'
            )
            return True
        err = res.get('error', 'unknown')
        logger.error(f'[SLACK/HEALTH] {bot_label} auth_test 실패: error={err}')
        return False
    except Exception as exc:
        # 네트워크 등 일시 오류는 warning 만 (부팅 계속)
        err_code = ''
        try:
            if hasattr(exc, 'response') and hasattr(exc.response, 'get'):
                err_code = exc.response.get('error', '')
        except Exception:
            pass
        if err_code in ('invalid_auth', 'account_inactive', 'token_revoked'):
            logger.error(
                f'[SLACK/HEALTH] {bot_label} 토큰 검증 실패 — 즉시 조치 필요: {err_code}'
            )
        else:
            logger.warning(f'[SLACK/HEALTH] {bot_label} auth_test 예외 (계속 진행): {exc}')
        return False


def _init_project_slack_app():
    """공사 현황 알림 봇 — 별도 Bolt App 인스턴스. /공사확정 슬래시 + 모달 처리."""
    global _project_slack_app, _project_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _PROJECT_BOT_TOKEN:
        logger.warning("[SLACK/공사봇] SLACK_PROJECT_BOT_TOKEN 미설정 — 비활성화")
        return False
    if not _PROJECT_SIGNING_SECRET:
        logger.warning("[SLACK/공사봇] SLACK_PROJECT_SIGNING_SECRET 미설정 — 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _project_slack_app = App(
            token=_PROJECT_BOT_TOKEN,
            signing_secret=_PROJECT_SIGNING_SECRET,
            process_before_response=True,
        )
        _project_slack_handler = SlackRequestHandler(_project_slack_app)

        install_staff_gate(_project_slack_app, '공사봇', '이 기능')   # 5차 점검 #3·#4 — /공사확정·공사 카드
        _register_project_handlers(_project_slack_app)
        _verify_bot_token(_project_slack_app.client, '공사봇')
        logger.info("[SLACK/공사봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/공사봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_visit_slack_app():
    """방문 일정 알림 봇 — 별도 Bolt App 인스턴스. #방문_일정 카드 발송 + 액션 처리."""
    global _visit_slack_app, _visit_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _VISIT_BOT_TOKEN:
        logger.warning("[SLACK/방문봇] SLACK_VISIT_BOT_TOKEN 미설정 — 비활성화")
        return False
    if not _VISIT_SIGNING_SECRET:
        logger.warning("[SLACK/방문봇] SLACK_VISIT_SIGNING_SECRET 미설정 — 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _visit_slack_app = App(
            token=_VISIT_BOT_TOKEN,
            signing_secret=_VISIT_SIGNING_SECRET,
            process_before_response=True,
        )
        _visit_slack_handler = SlackRequestHandler(_visit_slack_app)

        _register_visit_handlers(_visit_slack_app)
        try:   # 워크플로 단계 「방문 요청 등록 열기」 → 우리 창 (2026-12-03, blueprints/slack_lead_entry.py)
            from dashboard.blueprints.slack_lead_entry import register_lead_entry_handlers
            register_lead_entry_handlers(_visit_slack_app, kinds=('visit',))
        except Exception as _le_exc:
            logger.error(f"[SLACK/방문봇] 리드 등록 단계(방문) 등록 실패: {_le_exc}", exc_info=True)
        _verify_bot_token(_visit_slack_app.client, '방문봇')
        logger.info("[SLACK/방문봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/방문봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_docview_slack_app():
    """문서변환봇 — 별도 Bolt App 인스턴스. 채널 HWP 자동 변환 + DM 파일 변환."""
    global _docview_slack_app, _docview_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _DOCVIEW_BOT_TOKEN:
        logger.warning("[SLACK/문서변환봇] SLACK_DOCVIEW_BOT_TOKEN 미설정 — 비활성화")
        return False
    if not _DOCVIEW_SIGNING_SECRET:
        logger.warning("[SLACK/문서변환봇] SLACK_DOCVIEW_SIGNING_SECRET 미설정 — 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _docview_slack_app = App(
            token=_DOCVIEW_BOT_TOKEN,
            signing_secret=_DOCVIEW_SIGNING_SECRET,
            process_before_response=True,
        )
        _docview_slack_handler = SlackRequestHandler(_docview_slack_app)

        _register_docview_handlers(_docview_slack_app)
        _verify_bot_token(_docview_slack_app.client, '문서변환봇')
        logger.info("[SLACK/문서변환봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/문서변환봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_eapproval_slack_app():
    """전자결재 봇 — 별도 Bolt App. 결재 카드·승인/반려/이체 완료·새 요청 모달 (blueprints/slack_eapproval.py)."""
    global _eapproval_slack_app, _eapproval_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _EAPPROVAL_BOT_TOKEN or not _EAPPROVAL_SIGNING_SECRET:
        logger.info("[SLACK/전자결재] SLACK_EAPPROVAL_BOT_TOKEN/SIGNING_SECRET 미설정 — 비활성화")
        return False
    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler
        from dashboard.blueprints.slack_eapproval import register_eapproval_handlers

        _eapproval_slack_app = App(
            token=_EAPPROVAL_BOT_TOKEN,
            signing_secret=_EAPPROVAL_SIGNING_SECRET,
            process_before_response=True,
        )
        _eapproval_slack_handler = SlackRequestHandler(_eapproval_slack_app)
        install_staff_gate(_eapproval_slack_app, '전자결재', '전자결재')   # 5차 점검 #1 — 거래처 계좌·계산서 글
        register_eapproval_handlers(_eapproval_slack_app)
        _verify_bot_token(_eapproval_slack_app.client, '전자결재봇')
        logger.info("[SLACK/전자결재] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/전자결재] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_leave_slack_app():
    """휴가 봇 — 별도 Bolt App. 휴가 신청 창·승인 DM·홈 탭·워크플로 단계 (blueprints/slack_leave.py)."""
    global _leave_slack_app, _leave_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _LEAVE_BOT_TOKEN or not _LEAVE_SIGNING_SECRET:
        logger.info("[SLACK/휴가] SLACK_LEAVE_BOT_TOKEN/SIGNING_SECRET 미설정 — 비활성화")
        return False
    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler
        from dashboard.blueprints.slack_leave import register_leave_handlers

        _leave_slack_app = App(
            token=_LEAVE_BOT_TOKEN,
            signing_secret=_LEAVE_SIGNING_SECRET,
            process_before_response=True,
        )
        _leave_slack_handler = SlackRequestHandler(_leave_slack_app)
        register_leave_handlers(_leave_slack_app)
        from dashboard.blueprints.slack_attendance import register_attendance_handlers
        register_attendance_handlers(_leave_slack_app)   # 시공팀 현장 출퇴근 보고·승인 (2026-11-06)
        _verify_bot_token(_leave_slack_app.client, '휴가봇')
        logger.info("[SLACK/휴가] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/휴가] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_kakao_slack_app():
    """카카오톡 채팅 알림 봇 — 별도 Bolt App. 슬랙 → 카톡 보내기 창·[다시 보내기] (blueprints/slack_kakao.py)."""
    global _kakao_slack_app, _kakao_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _KAKAO_BOT_TOKEN or not _KAKAO_SIGNING_SECRET:
        logger.info("[SLACK/카톡] SLACK_KAKAO_BOT_TOKEN/SIGNING_SECRET 미설정 — 비활성화")
        return False
    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler
        from dashboard.blueprints.slack_kakao import register_kakao_handlers

        _kakao_slack_app = App(
            token=_KAKAO_BOT_TOKEN,
            signing_secret=_KAKAO_SIGNING_SECRET,
            process_before_response=True,
        )
        _kakao_slack_handler = SlackRequestHandler(_kakao_slack_app)
        register_kakao_handlers(_kakao_slack_app)
        _verify_bot_token(_kakao_slack_app.client, '카톡봇')
        logger.info("[SLACK/카톡] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/카톡] 초기화 실패: {exc}", exc_info=True)
        return False


def _register_docview_handlers(app):
    """문서변환봇 이벤트 — 초대된 채널의 HWP·HWPX 자동 변환, DM 은 모든 형식."""

    @app.event("file_shared")  # no-op — message.file_share 로 처리
    def _noop_file_shared_docview(ack):
        ack()

    @app.event("message")
    def handle_docview_message(event, say, client):
        if event.get("bot_id") or event.get("subtype") == "bot_message":
            return
        from dashboard.services.doc_viewer import start_doc_view, DM_GUIDE
        mode = start_doc_view(event, client, _DOCVIEW_BOT_TOKEN)
        # DM 에 글만 보낸 경우 사용 안내 (수정·삭제 등 subtype 이벤트엔 답하지 않음)
        if event.get("channel_type") == "im" and not mode and not event.get("subtype"):
            say(DM_GUIDE)


def _init_as_slack_app():
    """A/S 사후 관리 봇 — 별도 Bolt App 인스턴스. /as 슬래시 + 3단계 흐름."""
    global _as_slack_app, _as_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _AS_BOT_TOKEN:
        logger.warning("[SLACK/AS봇] SLACK_AS_BOT_TOKEN 미설정 — 비활성화")
        return False
    if not _AS_SIGNING_SECRET:
        logger.warning("[SLACK/AS봇] SLACK_AS_SIGNING_SECRET 미설정 — 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _as_slack_app = App(
            token=_AS_BOT_TOKEN,
            signing_secret=_AS_SIGNING_SECRET,
            process_before_response=True,
        )
        _as_slack_handler = SlackRequestHandler(_as_slack_app)

        install_staff_gate(_as_slack_app, 'AS봇', '이 기능')
        _register_as_handlers(_as_slack_app)
        _verify_bot_token(_as_slack_app.client, 'A/S봇')
        logger.info("[SLACK/AS봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/AS봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_invoice_slack_app():
    """세금계산서 관리 알림 봇 — 별도 Bolt App. #영업_관리 카드 발송 + 스레드 첨부 자동 완료."""
    global _invoice_slack_app, _invoice_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _INVOICE_BOT_TOKEN:
        logger.warning("[SLACK/계산서봇] SLACK_INVOICE_BOT_TOKEN 미설정 — 비활성화")
        return False
    if not _INVOICE_SIGNING_SECRET:
        logger.warning("[SLACK/계산서봇] SLACK_INVOICE_SIGNING_SECRET 미설정 — 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _invoice_slack_app = App(
            token=_INVOICE_BOT_TOKEN,
            signing_secret=_INVOICE_SIGNING_SECRET,
            process_before_response=True,
        )
        _invoice_slack_handler = SlackRequestHandler(_invoice_slack_app)

        install_staff_gate(_invoice_slack_app, '계산서봇', '이 기능')   # 5차 점검 #3 — 계산서 요청·발행 완료
        _register_invoice_handlers(_invoice_slack_app)
        _verify_bot_token(_invoice_slack_app.client, '계산서봇')
        logger.info("[SLACK/계산서봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/계산서봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _init_payment_slack_app():
    """수금 관리 알림 봇 — 입금 카드 [🗑 삭제] 버튼 인터랙션 처리용 Bolt App.

    카드 발송은 payment_sync 가 WebClient 로 함. 여기선 정정·취소 회색 카드의
    [🗑 삭제] 버튼(경영지원 한정)만 처리. Interactivity Request URL = /slack/payment-events.
    """
    global _payment_slack_app, _payment_slack_handler

    if not _BOT_ENABLED:
        return False
    if not _PAYMENT_BOT_TOKEN:
        logger.warning("[SLACK/수금봇] SLACK_PAYMENT_BOT_TOKEN 미설정 — 인터랙션 비활성화")
        return False
    if not _PAYMENT_SIGNING_SECRET:
        logger.warning("[SLACK/수금봇] SLACK_PAYMENT_SIGNING_SECRET 미설정 — 인터랙션 비활성화")
        return False

    try:
        from slack_bolt import App
        from slack_bolt.adapter.flask import SlackRequestHandler

        _payment_slack_app = App(
            token=_PAYMENT_BOT_TOKEN,
            signing_secret=_PAYMENT_SIGNING_SECRET,
            process_before_response=True,
        )
        _payment_slack_handler = SlackRequestHandler(_payment_slack_app)

        install_staff_gate(_payment_slack_app, '수금봇', '이 기능')
        _register_payment_handlers(_payment_slack_app)
        _verify_bot_token(_payment_slack_app.client, '수금봇')
        logger.info("[SLACK/수금봇] 초기화 완료 ✅")
        return True
    except Exception as exc:
        logger.error(f"[SLACK/수금봇] 초기화 실패: {exc}", exc_info=True)
        return False


def _register_payment_handlers(app):
    """수금봇 핸들러 — 정정·취소 회색 카드 [🗑 삭제] 버튼 (경영지원 한정)."""

    @app.action("payment_card_delete")
    def handle_payment_card_delete(ack, body, client):
        ack()
        user = (body.get('user') or {}).get('id', '')
        channel = (body.get('channel') or {}).get('id', '')
        ts = (body.get('message') or {}).get('ts', '')
        # 정산 카드 삭제는 경영지원(황샛별)만 — 정산 핀 ✅·금액 게이트와 동일 사상.
        if user not in _SETTLEMENT_CHECKER_IDS:
            try:
                client.chat_postEphemeral(
                    channel=channel, user=user,
                    text=':lock: 정산 카드 삭제는 경영지원만 가능해요.',
                )
            except Exception:
                pass
            return
        if not channel or not ts:
            return

        def _bg():
            try:
                client.chat_delete(channel=channel, ts=ts)
                logger.info(f'[SLACK/수금봇] 정정 카드 삭제: ts={ts} by {user}')
            except Exception as exc:
                logger.warning(f'[SLACK/수금봇] chat_delete 실패 (ts={ts}): {exc}')
            # 삭제된 카드는 grace 통합 대상에서 제외 — 유령 ts 무효화(삭제 성공/실패 무관)
            try:
                from dashboard.services.payment_sync import _drop_grace_group_by_ts
                _drop_grace_group_by_ts(ts)
            except Exception:
                pass
        threading.Thread(target=_bg, daemon=True).start()

    # ─── 은행 입금 SMS 인입 → 프로젝트·수금단계 지정 (2026-08-12) ───
    # /sms/inbound webhook 이 #수금_입력 채널에 [지정] 버튼 카드 게시 →
    # 매니저가 모달에서 프로젝트(자동완성)+단계 선택 → 시트 U/V/W 셀 메모 기록 →
    # 기존 payment_sync 폴러가 감지해 #수금_관리 정식 카드 게시.
    @app.action("payment_intake_open")
    def handle_payment_intake_open(ack, body, client):
        ack()
        def _bg():
            try:
                intake_id = body["actions"][0]["value"]
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                _open_payment_intake_modal(client, body, intake_id, channel, message_ts)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/수금봇] payment_intake_open 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.options("payment_intake_project")
    def handle_payment_intake_options(ack, body):
        """external_select — 타이핑=검색 / 빈 클릭=내 담당 수금미완료 프로젝트 최신순."""
        try:
            query = (body.get("value") or "").strip()
            mgr = None
            if not query:
                mgr = _resolve_intake_manager_name((body.get("user") or {}).get("id", ""))
            ack(options=_build_payment_intake_options(query, limit=30, manager_name=mgr))
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] payment_intake options 실패: {exc}", exc_info=True)
            try:
                ack(options=[])
            except Exception:
                pass

    @app.action("payment_intake_project")
    def handle_payment_intake_select(ack, body, client):
        """프로젝트 선택 → 상세(상호·주소·담당자·공사내용) 삽입 재렌더 (반복거래처 확인용)."""
        ack()
        def _bg():
            try:
                view = body.get("view") or {}
                action = (body.get("actions") or [{}])[0]
                sel = action.get("selected_option") or {}
                code = (sel.get("value") or "").strip()
                if not code:
                    return
                meta = json.loads(view.get("private_metadata") or "{}")
                state = (view.get("state") or {}).get("values", {})
                stage_value = (_v(state, "stage") or "").strip()
                inst_value = (_v(state, "installment") or "").strip()
                gross_value = (_v(state, "card_gross") or "").strip()
                d = _load_intake(meta.get("intake_id", ""))
                from dashboard.services.as_service import get_project_details
                details = get_project_details(code) or {}
                new_view = _build_payment_intake_view(
                    meta.get("intake_id", ""), meta.get("channel", ""),
                    meta.get("message_ts", ""), d.get("text") or "",
                    selected_project=sel, project_details=details, stage_value=stage_value,
                    installment_value=inst_value, card_gross_value=gross_value or None)
                client.views_update(view_id=view.get("id"), hash=view.get("hash"), view=new_view)
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] payment_intake 프로젝트 선택 상세 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_payment_intake")
    def handle_submit_payment_intake(ack, body, view, client):
        # 매니저는 프로젝트·수금단계만 '지정' → 시트 기록은 경영지원(황샛별) 확인 후.
        try:
            state = view["state"]["values"]
            sel = (state.get("project", {})
                        .get("payment_intake_project", {})
                        .get("selected_option"))
            project_code = _cur_code((sel or {}).get("value", "")) if sel else ""
            stage = (_v(state, "stage") or "").strip()
            installment = (_v(state, "installment") or "").strip()
            errors = {}
            if not project_code:
                errors["project"] = "프로젝트를 검색해서 선택해주세요."
            if stage not in ("계약금", "중도금", "잔금"):
                errors["stage"] = "수금 단계를 선택해주세요."
            if not errors:
                # 나눠 내는 공사 — 사람 칸 + 차수 필수 (2026-10-20). 프로젝트 캐시 조회(짧음).
                _sp = _intake_split_payers(project_code)
                if _sp:
                    from dashboard.services.payer_split import INSTALLMENTS
                    if "installment" not in state:
                        errors["stage"] = ("나눠 내는 공사예요 — 프로젝트를 다시 골라 '누가 낸 돈'과 "
                                           "'차수'를 지정해 주세요.")
                    elif stage not in _sp:
                        errors["stage"] = "누가 낸 돈인지 골라 주세요(부담자가 있는 칸만 기록돼요)."
                    elif installment not in INSTALLMENTS:
                        errors["installment"] = "차수를 골라 주세요."
                else:
                    installment = ""
            card_gross = None
            if not errors:
                # 카드 정산 입금 — 중간 결제면 실결제(수수료 빼기 전)를 꼭 받는다 (2026-11-25 G4160-JW)
                _dg = _load_intake(json.loads(view.get("private_metadata") or "{}").get("intake_id", ""))
                card_gross, _gerr = _card_gross_check(
                    project_code, stage, int((_dg.get("preview") or {}).get("amount") or 0),
                    _v(state, "card_gross"), _dg.get("text") or "")
                if _gerr:
                    errors["card_gross" if "card_gross" in state else "stage"] = _gerr
            if errors:
                ack(response_action="errors", errors=errors)
                return
            # 중복 가드 — 같은 프로젝트·단계에 같은 금액+날짜가 이미 있으면 경고(재제출=override).
            # 이미 기록된 입금을 실수로 또 지정·확인해 중복되는 사고 방지 (2026-08).
            # ⚠️ 이 블록은 ack() 前이라 Slack 3s ack 예산에 직접 걸린다. 시트 2왕복
            # (find_row+get_note)이 2~3.7s라 그대로 두면 제출이 간헐 실패(2026-08-19 사고).
            # → ①재제출(경고 본 뒤)은 시트 재조회 없이 즉시 통과 ②첫 조회는 하드 타임아웃
            #    (_intake_precheck_bounded)으로 상한을 둬 ack 마감을 넘기지 않게 한다(초과=무경고 통과).
            # 이상 징후(계좌·사업자 불일치·과입금, 2026-10-02 SB 건의)도 같은 '경고 → [지정] 재클릭
            # = 확인' 흐름. 재제출은 지정 후 _bg 가 카드 ⚠️ 줄 + 경영지원 DM 으로 넘긴다.
            meta0 = json.loads(view.get("private_metadata") or "{}")
            iid0 = meta0.get("intake_id", "")
            if _intake_dup_warned(iid0, project_code, stage):
                ack()  # 이미 경고를 본 재제출 = override, 시트 재조회 생략(즉시 ack)
            else:
                _d0 = _load_intake(iid0)
                pv0 = (_d0.get("preview") or {})
                amt0 = int(pv0.get("amount") or 0)
                date0 = (pv0.get("date_md") or "").strip()
                dup, warns0 = _intake_precheck_bounded(
                    project_code, stage, amt0, date0, pv0, _d0.get("text") or "", timeout=2.0)
                errs = {}
                if dup:
                    errs["stage"] = (
                        f"⚠️ 이미 같은 {stage} {amt0:,}원({date0 or '날짜미상'} · "
                        f"{dup.get('partner', '') or '거래처미상'})이 기록돼 있어요 — 중복 의심. "
                        f"진짜 추가 입금이면 [지정]을 한 번 더 눌러주세요.")
                for w in warns0:
                    errs.setdefault(w["field"], w["modal"])
                if errs:
                    _intake_set_dup_warned(iid0, project_code, stage)
                    ack(response_action="errors", errors=errs)
                    return
                ack()
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] submit_payment_intake 검증 실패: {exc}", exc_info=True)
            try:
                ack()
            except Exception:
                pass
            return

        def _bg():
            try:
                meta = json.loads(view.get("private_metadata") or "{}")
                user_id = (body.get("user") or {}).get("id", "")
                intake_id = meta.get("intake_id", "")
                channel = meta.get("channel", "")
                message_ts = meta.get("message_ts", "")
                d = _load_intake(intake_id)
                # 이미 확인·기록돼 레코드가 삭제된 인입(또는 TTL 만료)에 뒤늦은 모달 제출이
                # 오면, 아래 _update_intake 가 text/preview 없는 빈 레코드를 재생성해 카드를
                # '확인 대기·자동인식 실패' 로 되돌리고 시트엔 이미 기록된 입금을 다시 지정
                # 상태로 만든다 (2026-08-20 G4025-SD 농협 사고: 확인 완료 후 지정 모달 늦게
                # 제출된 레이스). 유효 인입은 항상 text 를 가지므로 없으면 처리 완료 → 무시.
                if not d.get("text"):
                    _intake_ephemeral(client, channel, user_id,
                                      ":information_source: 이미 확인·기록된 입금이에요 — 지정을 반영하지 않았어요.")
                    return
                preview = d.get("preview") or {}
                amount = int(preview.get("amount") or 0)
                memo = d.get("text") or ""
                # 이상 징후 재계산(ack 예산 없음) — 카드 ⚠️ 줄·경영지원 DM 근거. 모달에서 경고를
                # 봤으면 warned 마커가 있음(=매니저 확인), 없으면 조회 지연으로 경고 미표시.
                acked = _intake_dup_warned(intake_id, project_code, stage)
                _wfull = _intake_warnings(project_code, amount, preview, memo, stage=stage)
                warn_lines = [_warn_line(w, acked) for w in _wfull]
                # 지정 내용만 저장 (아직 시트 기록 X — 샛별 확인 대기)
                # project_option(선택 옵션 전체) 보관 → [재지정] 시 모달 미리 채움
                _update_intake(intake_id, designation={
                    "project_code": project_code, "project_option": sel, "stage": stage,
                    "amount": amount, "memo": memo, "by": user_id, "warns": warn_lines,
                    # 확인 기록 때 시트 메모에 남길 이력 줄 (지정 시점 미수금 기준으로 고정)
                    "warn_notes": [n for n in (_warn_note(w, acked) for w in _wfull) if n],
                    # 나눠 내는 공사의 차수(없으면 '') — 확인 기록 때 '◇ 차수 …' 줄
                    "installment": installment,
                    # 카드 실결제(수수료 빼기 전, 없으면 0) — 확인 기록 때 칸 값으로
                    "card_gross": card_gross or 0,
                })
                _who = _intake_payer_title(project_code, stage)
                if channel and message_ts:
                    client.chat_update(
                        channel=channel, ts=message_ts,
                        text=f"확인 대기: {project_code} · {_who or stage}",
                        blocks=_build_intake_pending_blocks(
                            intake_id, project_code, stage, amount, memo, user_id, warns=warn_lines,
                            who=_who, installment=installment, card_gross=card_gross or 0),
                    )
                if _wfull:
                    _notify_intake_warns(client, intake_id, channel, message_ts,
                                         [(project_code, stage, amount, _wfull)], user_id, acked,
                                         deposit=preview)
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] submit_payment_intake 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("payment_intake_redesignate")
    def handle_payment_intake_redesignate(ack, body, client):
        """[✏️ 재지정] — 프로젝트/단계 다시 지정 (모달 재오픈). 아무 매니저 가능."""
        ack()
        def _bg():
            try:
                intake_id = body["actions"][0]["value"]
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                _open_payment_intake_modal(client, body, intake_id, channel, message_ts)
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] payment_intake_redesignate 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("payment_intake_confirm")
    def handle_payment_intake_confirm(ack, body, client):
        """[✅ 확인 후 기록] — 경영지원(황샛별)만. 이때 비로소 시트에 값+메모 기록."""
        ack()
        user = (body.get("user") or {}).get("id", "")
        channel = (body.get("channel") or {}).get("id", "")
        ts = (body.get("message") or {}).get("ts", "")
        intake_id = (body.get("actions") or [{}])[0].get("value", "")
        # 시트 기록 확인은 경영지원(황샛별)만 — 정산 ✅·금액 게이트와 동일 사상.
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user,
                              ":lock: 시트 기록 확인은 경영지원만 가능해요.")
            return

        def _bg():
            try:
                d = _load_intake(intake_id)
                des = d.get("designation") or {}
                # ── 분할 지정 처리 (통합 입금 → 여러 프로젝트) ──
                if des.get("splits"):
                    _splits = des["splits"]
                    _total = int(des.get("total") or 0)
                    _preview = d.get("preview") or {}
                    _recorded = []
                    _failed = []  # 이번에 커밋 못 한 분할 (부분 실패 시 카드 완료처리 보류)
                    _rc2 = None
                    try:
                        from dashboard.utils.redis_client import get_redis_client
                        _rc2 = get_redis_client().redis
                    except Exception:
                        _rc2 = None
                    # 즉시 '처리 중'으로 (버튼 제거 = 재클릭 원천 차단). ack() 이후라 3초 규칙 무관.
                    if channel and ts:
                        try:
                            client.chat_update(
                                channel=channel, ts=ts,
                                text=f"⏳ 통합입금 분할 {len(_splits)}건 확인 처리 중…",
                                blocks=_build_intake_processing_blocks(
                                    f"통합입금 분할 {len(_splits)}건 · {_total:,}원", d.get("text", "")))
                        except Exception:
                            pass
                    _recs_now = None
                    try:
                        from dashboard.services.project_service import get_project_records
                        _recs_now = get_project_records() or []
                    except Exception:
                        _recs_now = None
                    for _s in _splits:
                        _pc = (_s.get("project_code") or "").strip()
                        _stg = (_s.get("stage") or "").strip()
                        _amt = int(_s.get("amount") or 0)
                        if not _pc or _stg not in ("계약금", "중도금", "잔금") or _amt <= 0:
                            _failed.append(_s)
                            continue
                        # 지정 뒤 공사 금액이 바뀌었으면 금액 경고를 지금 값으로 (2026-11-23 R4272-YM)
                        if _recs_now is not None:
                            _s["warns"], _s["warn_notes"] = _refresh_amount_warns(
                                _pc, _stg, _amt, _preview, d.get("text", ""),
                                _s.get("warns"), _s.get("warn_notes"),
                                extra_paid=sum(int(x.get("amount") or 0) for x in _splits
                                               if x is not _s and (x.get("project_code") or "").strip() == _pc),
                                records=_recs_now)
                        # 나눠 내는 공사 — 사람 칸·차수 결정(옛 지정은 입금자명으로 자동 맞춤, 2026-10-20)
                        _res = _resolve_intake_payer(_pc, _stg, _amt, _preview.get("partner") or "",
                                                     _s.get("installment") or "")
                        if _res.get("error"):
                            _failed.append(_s)
                            _intake_ephemeral(client, channel, user, f":warning: {_pc} — {_res['error']}")
                            continue
                        if _res.get("who"):
                            if _res.get("moved"):
                                _s.setdefault("warns", []).append(
                                    f"부담자 칸으로 기록 — 지정 {_stg} → {_res['stage']} 칸({_res['who']})")
                            _stg = _res["stage"]
                            _s.update(stage=_stg, who=_res["who"], installment=_res.get("installment", ""))
                        # 분할별 멱등 — 단일 경로와 동일(완료마커는 커밋 성공 후에만).
                        _sst = _intake_acquire(_rc2, intake_id, _pc, _stg)
                        if _sst == 'done':
                            _recorded.append(_s)  # 이미 기록됨 = 완료로 집계
                            continue
                        if _sst == 'busy':
                            _failed.append(_s)  # 다른 확인 처리 중 → 보류
                            continue
                        _smemo = _build_split_memo(_preview, _amt, _total)
                        _sok, _o, _n, _serr = _commit_intake_to_sheet(
                            _pc, _stg, _amt, _smemo, user,
                            note_extra=_compose_warn_notes(_s.get("warn_notes"), des.get("by", ""), user),
                            acct_text=d.get("text", ""), installment=_s.get("installment") or "",
                            card_gross=int(_s.get("card_gross") or 0))
                        if not _sok:
                            _intake_release(_rc2, intake_id, _pc, _stg)  # 재시도 허용
                            _failed.append(_s)
                            _intake_ephemeral(client, channel, user,
                                              f":warning: {_pc} {_stg} 기록 실패: {_serr}")
                        else:
                            _intake_mark_done(_rc2, intake_id, _pc, _stg)  # 성공 후에만 마커
                            _recorded.append(_s)
                            _ledger_designate(intake_id, _pc, _stg, _amt)
                            _notify_fund_move_bg(des.get("by", ""), _pc, _s.get("warn_notes"))
                    # 전건 성공했을 때만 카드 '분할 기록됨' 완료 처리. 부분 실패 시 카드를
                    # 대기(버튼 유지) 상태로 남겨 [확인 후 기록] 재클릭으로 재시도할 수 있게 한다.
                    if channel and ts and not _failed:
                        client.chat_update(
                            channel=channel, ts=ts,
                            text=f"✅ 분할 {len(_recorded)}건 기록 완료",
                            blocks=_build_intake_split_done_blocks(
                                _splits, _total, des.get("by", ""), user, d.get("text", "")))
                        try:
                            _react_card_handled(client, channel, ts)
                        except Exception:
                            pass
                        try:
                            client.pins_remove(channel=channel, timestamp=ts)
                        except Exception:
                            pass
                    elif _failed:
                        # 처리 중 카드를 대기(버튼) 카드로 복원 → 재클릭으로 재시도 가능
                        if channel and ts:
                            try:
                                client.chat_update(
                                    channel=channel, ts=ts,
                                    text="🕓 통합입금 분할 확인 대기",
                                    blocks=_build_intake_split_pending_blocks(
                                        intake_id, _splits, _total, des.get("by", ""), d.get("text", "")))
                            except Exception:
                                pass
                        _intake_ephemeral(
                            client, channel, user,
                            f":warning: 분할 {len(_recorded)}/{len(_splits)}건 기록됨 — "
                            f"미기록 {len(_failed)}건은 [확인 후 기록]을 다시 눌러 재시도해주세요.")
                    # 부분 실패 시 인입 레코드를 지우지 않는다(재시도로 다시 로드해야 하므로).
                    if not _failed:
                        try:
                            from dashboard.utils.redis_client import get_redis_client
                            get_redis_client().redis.delete(f"sms_intake:{intake_id}")
                            from dashboard.utils import durable_kv as _dkv
                            _dkv.delete(f"sms_intake:{intake_id}")
                        except Exception:
                            pass
                    return
                # ── 단일 지정 처리 ──
                project_code = (des.get("project_code") or "").strip()
                stage = (des.get("stage") or "").strip()
                amount = int(des.get("amount") or 0)
                memo = des.get("memo") or (d.get("text") or "")
                if not project_code or stage not in ("계약금", "중도금", "잔금"):
                    _intake_ephemeral(client, channel, user,
                                      ":warning: 지정 정보가 없어요. [✏️ 재지정] 후 다시 확인해주세요.")
                    return
                if amount <= 0:
                    _intake_ephemeral(client, channel, user,
                                      ":warning: 금액이 자동 인식되지 않았어요. 스레드에서 확인 후 수동 처리해주세요.")
                    return
                # 지정 뒤 공사 금액이 바뀌었으면 금액 경고를 지금 값으로 (2026-11-23 R4272-YM)
                _des_warns, _des_notes = _refresh_amount_warns(
                    project_code, stage, amount, d.get("preview") or {}, memo,
                    des.get("warns"), des.get("warn_notes"))
                # 나눠 내는 공사 — 기록할 사람 칸·차수 결정 (2026-10-20). 새 지정(사람+차수)은 그대로,
                #   옛 지정('수금 단계'를 들어온 순서로 고른 것)은 입금자명으로 사람을 찾아 그 칸에 기록하고
                #   지정 단계는 차수로 남긴다. 사람을 모르면 기록하지 않고 재지정 요청(카드는 대기 그대로).
                _res = _resolve_intake_payer(project_code, stage, amount,
                                             (d.get("preview") or {}).get("partner") or "",
                                             des.get("installment") or "")
                if _res.get("error"):
                    _intake_ephemeral(client, channel, user, f":warning: {project_code} — {_res['error']}")
                    return
                _who, _inst = _res.get("who", ""), _res.get("installment", "")
                _warns_done = list(_des_warns)
                if _who and _res.get("moved"):
                    _warns_done.append(f"부담자 칸으로 기록 — 지정 {stage} → {_res['stage']} 칸({_who})")
                    logger.info(f"[SLACK/수금봇] 부담자 칸 자동 맞춤: {project_code} 지정 {stage} → "
                                f"{_res['stage']} ({_who}, 차수 {_inst or '-'})")
                stage = _res.get("stage") or stage
                # 멱등 가드 — 같은 인입·지정의 확인이 두 번 전달되면(슬랙 재시도·더블클릭)
                # _commit_intake_to_sheet 가 금액을 매번 더해 값·노트가 2배가 된다
                # (2026-08-19 R3833-TH 16,335,000→32,670,000·노트 2블록 사고).
                # 완료마커는 커밋 성공 후에만 — _intake_acquire/mark_done/release 참조.
                rc = None
                try:
                    from dashboard.utils.redis_client import get_redis_client
                    rc = get_redis_client().redis
                except Exception:
                    rc = None
                _st = _intake_acquire(rc, intake_id, project_code, stage)
                if _st == 'done':
                    _intake_ephemeral(client, channel, user,
                                      ":information_source: 이미 기록된 입금이에요 (중복 확인 무시).")
                    return
                if _st == 'busy':
                    _intake_ephemeral(client, channel, user,
                                      ":hourglass_flowing_sand: 다른 확인이 처리 중이에요. 잠시 후 다시 시도해주세요.")
                    return
                # 락 획득 성공 → 즉시 카드를 '처리 중'으로 (버튼 제거 = 재클릭 원천 차단).
                # ack() 이후 백그라운드라 3초 규칙 무관.
                if channel and ts:
                    try:
                        client.chat_update(
                            channel=channel, ts=ts,
                            text=f"⏳ {project_code} · {stage} 확인 처리 중…",
                            blocks=_build_intake_processing_blocks(
                                f"`{project_code}` · {stage} · {amount:,}원", memo))
                    except Exception:
                        pass
                _gross = int(des.get("card_gross") or 0)
                ok, old_num, new_num, err = _commit_intake_to_sheet(
                    project_code, stage, amount, memo, user,
                    note_extra=_compose_warn_notes(_des_notes, des.get("by", ""), user),
                    installment=_inst, card_gross=_gross)
                if not ok:
                    _intake_release(rc, intake_id, project_code, stage)  # 재시도 허용
                    # 처리 중 카드를 대기(버튼) 카드로 복원 → 재클릭으로 재시도 가능
                    if channel and ts:
                        try:
                            client.chat_update(
                                channel=channel, ts=ts,
                                text=f"🕓 {project_code} · {stage} 확인 대기",
                                blocks=_build_intake_pending_blocks(
                                    intake_id, project_code, des.get("stage") or stage, amount, memo,
                                    des.get("by", ""), warns=des.get("warns"),
                                    who=_intake_payer_title(project_code, des.get("stage") or stage),
                                    installment=des.get("installment") or "", card_gross=_gross))
                        except Exception:
                            pass
                    _intake_ephemeral(client, channel, user, f":warning: 기록 실패: {err}")
                    return
                _intake_mark_done(rc, intake_id, project_code, stage)  # 성공 후에만 마커
                _ledger_designate(intake_id, project_code, stage)
                _notify_fund_move_bg(des.get("by", ""), project_code, _des_notes)
                if channel and ts:
                    client.chat_update(
                        channel=channel, ts=ts,
                        text=f"✅ {project_code} · {_who or stage} {amount:,}원 확인 완료",
                        blocks=_build_intake_done_blocks(
                            project_code, stage, amount, memo, des.get("by", ""), user,
                            warns=_warns_done, payer_who=_who, installment=_inst, card_gross=_gross),
                    )
                    # 온라인 리드처럼 카드에 ✅ 리액션 = '처리 완료' 신호 (채널 스캔 가시성)
                    try:
                        _react_card_handled(client, channel, ts)
                    except Exception:
                        pass
                    # 미처리 박제 해제 — 기록 완료됐으므로 고정 풀기 (고정 목록=미처리 유지)
                    try:
                        client.pins_remove(channel=channel, timestamp=ts)
                    except Exception:
                        pass
                try:
                    from dashboard.utils.redis_client import get_redis_client
                    get_redis_client().redis.delete(f"sms_intake:{intake_id}")
                    from dashboard.utils import durable_kv as _dkv
                    _dkv.delete(f"sms_intake:{intake_id}")
                except Exception:
                    pass
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] payment_intake_confirm 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ── 분할 지정 (통합 입금 → 여러 프로젝트) ──────────────────────────────
    @app.action("payment_intake_split_open")
    def handle_payment_intake_split_open(ack, body, client):
        """[➗ 분할 지정] / [✏️ 재지정](분할) — 분할 모달 오픈 (기본 2행, 이전 분할 미리채움)."""
        ack()
        def _bg():
            try:
                intake_id = body["actions"][0]["value"]
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                user_id = (body.get("user") or {}).get("id", "")
                # expired_trigger_id 방지 (2026-09-22): _load_intake(Redis) 전에
                #   placeholder 먼저 열어 view_id 확보 → 이후 views_update. (수금 지정 모달 동일 사상)
                try:
                    _ph = client.views_open(trigger_id=body["trigger_id"], view={
                        "type": "modal",
                        "callback_id": "submit_payment_intake_split",
                        "title": {"type": "plain_text", "text": "분할 지정"},
                        "close": {"type": "plain_text", "text": "취소"},
                        "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                                    "text": ":hourglass_flowing_sand: 모달 준비 중..."}}],
                    })
                    _view_id = _ph["view"]["id"]
                except Exception as exc:
                    _notify_modal_open_failed(client, body)
                    logger.error(f"[SLACK/수금봇] 분할 모달 open 실패(placeholder): {exc}", exc_info=True)
                    return
                d = _load_intake(intake_id)
                if not d.get("text"):
                    # 이미 확인·기록된 입금 → placeholder 를 안내 메시지로 교체 (ephemeral 대체)
                    client.views_update(view_id=_view_id, view={
                        "type": "modal",
                        "title": {"type": "plain_text", "text": "분할 지정"},
                        "close": {"type": "plain_text", "text": "닫기"},
                        "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                                    "text": ":information_source: 이미 확인·기록된 입금이에요."}}],
                    })
                    return
                total = int((d.get("preview") or {}).get("amount") or 0)
                memo = d.get("text") or ""
                prefilled = (d.get("designation") or {}).get("splits") or []
                rows = max(2, len(prefilled))
                view = _build_split_modal_view(intake_id, channel, message_ts, total, memo, rows, prefilled)
                client.views_update(view_id=_view_id, view=view)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/수금봇] split_open 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("payment_intake_split_add")
    def handle_payment_intake_split_add(ack, body, client):
        """[➕ 분할 행 추가] — views.update 로 행 1개 추가 (입력값 보존)."""
        ack()
        def _bg():
            try:
                view = body["view"]
                meta = json.loads(view.get("private_metadata") or "{}")
                rows = int(meta.get("rows") or 2)
                new_rows = min(rows + 1, MAX_SPLIT_ROWS)
                prefilled = _split_state_to_rows(view["state"]["values"], rows)
                new_view = _build_split_modal_view(
                    meta.get("intake_id", ""), meta.get("channel", ""), meta.get("message_ts", ""),
                    int(meta.get("total") or 0), meta.get("memo", ""), new_rows, prefilled)
                client.views_update(view_id=view["id"], view=new_view)
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] split_add 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    def _handle_split_project_options(ack, body):
        """분할 행 프로젝트 external_select — 단일 지정과 동일 옵션 소스."""
        try:
            query = (body.get("value") or "").strip()
            mgr = None
            if not query:
                mgr = _resolve_intake_manager_name((body.get("user") or {}).get("id", ""))
            ack(options=_build_payment_intake_options(query, limit=30, manager_name=mgr))
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] split options 실패: {exc}", exc_info=True)
            try:
                ack(options=[])
            except Exception:
                pass
    def _handle_split_project_select(ack, body, client):
        """분할 행 프로젝트 선택 → 다시 그림(입력값 보존). 나눠 내는 공사 행은 사람·차수 칸으로 (2026-10-20)."""
        ack()

        def _bg():
            try:
                view = body["view"]
                meta = json.loads(view.get("private_metadata") or "{}")
                rows = int(meta.get("rows") or 2)
                prefilled = _split_state_to_rows(view["state"]["values"], rows)
                new_view = _build_split_modal_view(
                    meta.get("intake_id", ""), meta.get("channel", ""), meta.get("message_ts", ""),
                    int(meta.get("total") or 0), meta.get("memo", ""), rows, prefilled)
                client.views_update(view_id=view["id"], hash=view.get("hash"), view=new_view)
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] split 프로젝트 선택 재렌더 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # 행별 action_id (split_project_0 ~ N) 각각 등록 (regex 미지원 대비 명시 등록)
    for _si in range(MAX_SPLIT_ROWS):
        app.options(f"split_project_{_si}")(_handle_split_project_options)
        app.action(f"split_project_{_si}")(_handle_split_project_select)

    @app.view("submit_payment_intake_split")
    def handle_submit_payment_intake_split(ack, body, view, client):
        """분할 지정 제출 — 각 행 검증 + 금액 합 == 통합액 검증 (pre-ack, IO 없음)."""
        try:
            meta = json.loads(view.get("private_metadata") or "{}")
            total = int(meta.get("total") or 0)
            rows = int(meta.get("rows") or 2)
            parsed = _split_state_to_rows(view["state"]["values"], rows)
            errors = {}
            splits = []
            split_idx = []   # splits[k] 의 모달 행 번호 (행별 경고 표시용)
            from dashboard.services.payer_split import INSTALLMENTS as _INSTS
            _sp_cache = {}
            for r in parsed:
                i = r["idx"]
                if not (r["project_code"] or r["stage"] or r["amount"] > 0):
                    continue  # 빈 행 skip
                if not r["project_code"]:
                    errors[f"split_row_{i}_project"] = "프로젝트를 선택하세요."
                if r["stage"] not in ("계약금", "중도금", "잔금"):
                    errors[f"split_row_{i}_stage"] = "단계를 선택하세요."
                if r["amount"] <= 0:
                    errors[f"split_row_{i}_amount"] = "금액을 숫자로 입력하세요."
                # 나눠 내는 공사 행 — 사람 칸 + 차수 필수 (2026-10-20)
                _inst = ""
                if r["project_code"]:
                    if r["project_code"] not in _sp_cache:
                        _sp_cache[r["project_code"]] = _intake_split_payers(r["project_code"])
                    _sp = _sp_cache[r["project_code"]]
                    if _sp:
                        if not r.get("has_inst"):
                            errors[f"split_row_{i}_project"] = ("나눠 내는 공사예요 — 프로젝트를 다시 골라 "
                                                                "'누가 낸 돈'과 '차수'를 지정해 주세요.")
                        elif r["stage"] in ("계약금", "중도금", "잔금") and r["stage"] not in _sp:
                            errors[f"split_row_{i}_stage"] = "누가 낸 돈인지 골라 주세요."
                        elif r.get("installment") not in _INSTS:
                            errors[f"split_row_{i}_inst"] = "차수를 골라 주세요."
                        else:
                            _inst = r["installment"]
                if r["project_code"] and r["stage"] in ("계약금", "중도금", "잔금") and r["amount"] > 0:
                    # 카드 정산 입금 — 중간 결제 행은 실결제(수수료 빼기 전) 필수 (2026-11-25, 단일 지정과 같은 기준)
                    _gross, _gerr = _card_gross_check(r["project_code"], r["stage"], r["amount"],
                                                      r.get("card_gross") or "", meta.get("memo", ""))
                    if _gerr:
                        errors[f"split_row_{i}_gross" if r.get("has_gross") else f"split_row_{i}_amount"] = _gerr
                    splits.append({"project_code": r["project_code"], "project_option": r["project_option"],
                                   "stage": r["stage"], "amount": r["amount"], "installment": _inst,
                                   "card_gross": _gross or 0})
                    split_idx.append(i)
            if errors:
                ack(response_action="errors", errors=errors)
                return
            if len(splits) < 2:
                ack(response_action="errors",
                    errors={"split_row_0_amount": "분할은 2건 이상 입력하세요."})
                return
            _ssum = sum(s["amount"] for s in splits)
            if _ssum != total:
                ack(response_action="errors", errors={"split_row_0_amount":
                    f"분할 합계 {_ssum:,}원 ≠ 통합 {total:,}원 — 합을 맞춰주세요."})
                return
            # 같은 프로젝트+단계 중복 방지
            _keys = [(s["project_code"], s["stage"]) for s in splits]
            if len(set(_keys)) != len(_keys):
                ack(response_action="errors", errors={"split_row_0_project":
                    "같은 프로젝트·단계가 중복됐어요."})
                return
            # 이상 징후(계좌·사업자 불일치·과입금) — 행별 경고, 같은 분할로 [지정] 재클릭 = 확인
            # (단일 지정과 동일 흐름, 2026-10-02 SB 건의). 캐시 조회라 하드 타임아웃 내에서만.
            _iid_s = meta.get("intake_id", "")
            _sig_s = '|'.join(f"{s['project_code']}:{s['stage']}:{s['amount']}" for s in splits)
            if not _intake_dup_warned(_iid_s, 'split', _sig_s):
                _d_s = _load_intake(_iid_s)
                _rw = _split_warnings_bounded(splits, _d_s.get("preview") or {},
                                              _d_s.get("text") or meta.get("memo", ""), timeout=2.0)
                _werr = {}
                for _i, _ws in zip(split_idx, _rw):
                    for w in _ws:
                        _f = (f"split_row_{_i}_project" if w["field"] == "project"
                              else f"split_row_{_i}_amount")
                        _werr.setdefault(_f, w["modal"])
                if _werr:
                    _intake_set_dup_warned(_iid_s, 'split', _sig_s)
                    ack(response_action="errors", errors=_werr)
                    return
            ack()
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] submit_split 검증 실패: {exc}", exc_info=True)
            try:
                ack()
            except Exception:
                pass
            return

        def _bg():
            try:
                user_id = (body.get("user") or {}).get("id", "")
                intake_id = meta.get("intake_id", "")
                channel = meta.get("channel", "")
                message_ts = meta.get("message_ts", "")
                # 행별 이상 징후 재계산 → 분할에 warns 로 저장(카드·완료카드·DM)
                _d = _load_intake(intake_id)
                _memo_w = _d.get("text") or meta.get("memo", "")
                _sig = '|'.join(f"{s['project_code']}:{s['stage']}:{s['amount']}" for s in splits)
                _acked = _intake_dup_warned(intake_id, 'split', _sig)
                _wfull_rows = _split_warnings_bounded(splits, _d.get("preview") or {}, _memo_w, timeout=10.0)
                for _s, _ws in zip(splits, _wfull_rows):
                    _s["warns"] = [_warn_line(w, _acked) for w in _ws]
                    _s["warn_notes"] = [n for n in (_warn_note(w, _acked) for w in _ws) if n]
                    _s["who"] = _intake_payer_title(_s["project_code"], _s["stage"])   # 카드 표기(나눠 내는 공사)
                _update_intake(intake_id, designation={
                    "splits": splits, "total": total, "by": user_id})
                if channel and message_ts:
                    client.chat_update(
                        channel=channel, ts=message_ts,
                        text=f"확인 대기: 분할 {len(splits)}건",
                        blocks=_build_intake_split_pending_blocks(
                            intake_id, splits, total, user_id, meta.get("memo", "")))
                _notify_intake_warns(
                    client, intake_id, channel, message_ts,
                    [(s["project_code"], s["stage"], s["amount"], _ws) for s, _ws in zip(splits, _wfull_rows)],
                    user_id, _acked, deposit=_d.get("preview") or {})
            except Exception as exc:
                logger.error(f"[SLACK/수금봇] submit_split 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ── 법인 간 이체 (자금 이동 요청 짝 처리, 2026-10-04) ───────────────────────────
    #   이체로 들어온 입금 카드의 [🔁 법인 간 이체로 처리](일치 후보) / [🔁 법인 간 이체](직접 고르기).
    #   원 입금 메모에 매출이동 줄 자동 기록 + 이 카드는 기록 없이 닫음. 경영지원만.
    def _transfer_ctx(body):
        user = (body.get("user") or {}).get("id", "")
        channel = ((body.get("channel") or {}).get("id", "")
                   or (body.get("container") or {}).get("channel_id", ""))
        ts = ((body.get("message") or {}).get("ts", "")
              or (body.get("container") or {}).get("message_ts", ""))
        return user, channel, ts

    @app.action(re.compile(r"^payment_intake_transfer_\d+$"))
    def handle_payment_intake_transfer(ack, body, client):
        ack()
        user, channel, ts = _transfer_ctx(body)
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user, "🔒 법인 간 이체 처리는 경영지원만 할 수 있어요.")
            return
        try:
            v = json.loads(((body.get("actions") or [{}])[0]).get("value") or "{}")
        except Exception:
            v = {}
        threading.Thread(target=_do_intake_transfer, daemon=True, args=(
            client, user, channel, ts, v.get("iid", ""), v.get("code", ""), v.get("stage", ""))).start()

    @app.action(re.compile(r"^fund_move_no_move_\d+$"))
    def handle_fund_move_no_move(ack, body, client):
        """카드 스레드 댓글에 뜬 [이동 없이 처리] — 자금 이동 요청을 이체 없이 닫음 (2026-10-26 G3982)."""
        ack()
        user, channel, _ts = _transfer_ctx(body)
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user, "🔒 자금 이동 요청 정리는 경영지원만 할 수 있어요.")
            return
        try:
            v = json.loads(((body.get("actions") or [{}])[0]).get("value") or "{}")
        except Exception:
            v = {}
        threading.Thread(target=_do_fund_move_no_move, daemon=True,
                         args=(client, user, channel, v, body.get("response_url") or "")).start()

    # ─── 입금 반환(환불) 후보 카드 — 경영지원 확인 후 기록 / 반환 아님 (2026-10-08) ───
    @app.action("payment_refund_record")
    def handle_payment_refund_record(ack, body, client):
        ack()
        user, channel, ts = _transfer_ctx(body)
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user, "🔒 반환 기록은 경영지원만 할 수 있어요.")
            return
        oid = ((body.get("actions") or [{}])[0]).get("value") or ""
        threading.Thread(target=_do_refund_record, daemon=True,
                         args=(client, user, channel, ts, oid)).start()

    @app.action("payment_refund_dismiss")
    def handle_payment_refund_dismiss(ack, body, client):
        ack()
        user, channel, ts = _transfer_ctx(body)
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user, "🔒 반환 후보 정리는 경영지원만 할 수 있어요.")
            return
        oid = ((body.get("actions") or [{}])[0]).get("value") or ""
        threading.Thread(target=_do_refund_dismiss, daemon=True,
                         args=(client, user, channel, ts, oid)).start()

    @app.action("payment_intake_transfer_pick")
    def handle_payment_intake_transfer_pick(ack, body, client):
        ack()
        user, channel, ts = _transfer_ctx(body)
        if user not in _SETTLEMENT_CHECKER_IDS:
            _intake_ephemeral(client, channel, user, "🔒 법인 간 이체 처리는 경영지원만 할 수 있어요.")
            return
        iid = ((body.get("actions") or [{}])[0]).get("value") or ""
        # placeholder-first — 대기 요청 스캔(시트 메모 전체, ~2초)이 trigger_id 3초를 넘길 수 있음
        try:
            resp = client.views_open(trigger_id=body.get("trigger_id"), view={
                "type": "modal", "callback_id": "submit_payment_intake_transfer",
                "title": {"type": "plain_text", "text": "법인 간 이체"},
                "close": {"type": "plain_text", "text": "취소"},
                "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                           "text": ":hourglass_flowing_sand: 자금 이동 요청 불러오는 중..."}}]})
            view_id = ((resp or {}).get("view") or {}).get("id", "")
        except Exception as exc:
            _notify_modal_open_failed(client, body)
            logger.warning(f"[FUND_MOVE] 직접 고르기 모달 오픈 실패: {exc}")
            return

        def _bg():
            try:
                client.views_update(view_id=view_id, view=_build_transfer_pick_view(iid, channel, ts))
            except Exception as exc:
                logger.warning(f"[FUND_MOVE] 직접 고르기 모달 갱신 실패: {exc}")
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_payment_intake_transfer")
    def handle_submit_payment_intake_transfer(ack, body, view, client):
        meta = json.loads(view.get("private_metadata") or "{}")
        sel = (((view.get("state") or {}).get("values") or {}).get("req", {})
               .get("transfer_req", {}).get("selected_option"))
        if not sel:
            ack(response_action="errors", errors={"req": "옮긴 입금을 선택하세요."})
            return
        ack()
        v = json.loads(sel.get("value") or "{}")
        user = (body.get("user") or {}).get("id", "")
        threading.Thread(target=_do_intake_transfer, daemon=True, args=(
            client, user, meta.get("channel", ""), meta.get("ts", ""), meta.get("iid", ""),
            v.get("code", ""), v.get("stage", ""))).start()

    @app.event("message")
    def handle_payment_channel_message(event, client):
        """#입금_입력 채널에 사람이 붙여넣은 은행 입금 문자 → 🔗 인입 카드 (농협 등 수동 건).

        폰 포워딩(/sms/inbound)과 동일한 ingest_deposit 코어를 태운다. 여러 건을
        빈 줄로 붙여넣어도 블록별로 분리해 건별 카드 생성. 봇 자신/수정/삭제/스레드
        답글은 무시(무한루프·노이즈 방지). 사업자통장 아닌 건은 코어에서 걸러짐.
        """
        try:
            intake_channel = os.getenv('SLACK_PAYMENT_INTAKE_CHANNEL', '').strip()
            if not intake_channel or event.get('channel') != intake_channel:
                return
            # 봇 메시지(자신의 카드 포함)·수정/삭제/파일 등 subtype 무시
            if event.get('bot_id') or event.get('subtype'):
                return
            # 스레드 답글 — 매니저가 옛 습관으로 원본 문자/카드에 댓글 달면, 댓글은 시트·카드에
            # 반영 안 되므로 본인에게만 보이는 ephemeral 로 카드 지정을 안내(채널 클러터 없음).
            # 도배 방지: 스레드·유저당 1시간 1회. 2026-08-20 사용자 요청(원본 삭제 부담 경감).
            if event.get('thread_ts') and event.get('thread_ts') != event.get('ts'):
                # 경영지원 댓글 — 그 카드에 자금 이동 요청이 남아 있으면 [이동 없이 처리] 버튼 (2026-10-26)
                if _prompt_fund_move_on_reply(client, intake_channel, event):
                    return
                try:
                    _ru = event.get('user', '')
                    _rk = f"intake_nudge:{event.get('thread_ts')}:{_ru}"
                    from dashboard.utils.redis_client import get_redis_client
                    if _ru and get_redis_client().redis.set(_rk, '1', nx=True, ex=3600):
                        client.chat_postEphemeral(
                            channel=intake_channel, user=_ru,
                            thread_ts=event.get('thread_ts'), text=_INTAKE_REPLY_NUDGE,
                        )
                except Exception:
                    pass
                return
            # 슬랙 이벤트 본문은 & < > 를 &amp; &lt; &gt; 로 보낸다 → 원문으로 복원 후 인입
            # (2026-10-07 '(MW>SB)' 가 '(MW&gt;SB)' 로 들어와 전달 체인 인식 실패. 상호 '&' 도 동일)
            from html import unescape as _unescape
            text = _unescape((event.get('text') or '').strip())
            attachments = event.get('attachments') or []
            from dashboard.services.sms_intake import looks_like_payment, looks_like_cash
            user = event.get('user', '')
            ts = event.get('ts', '')
            # 현금 수령자 미기재 시 올린 사람 이니셜로 채움 (YG/JW/SB = 곧 수령자)
            poster_initial = _resolve_manager_initial(user) or ''

            # 인입 세그먼트 수집: (텍스트, 수령자 이니셜)
            #  · 본문 붙여넣기 → 올린 사람 이니셜 (현금 수령자 미기재 시 fallback)
            #  · forward(공유 첨부) → 원 작성자(author_id) 이니셜. 매니저가 영업채널 글을
            #    입금채널로 릴레이(전달)해도 collector 가 원 작성자로 정확히 잡힘. 포워더 코멘트
            #    (event.text)는 잡담일 뿐이라 payment/cash 형태일 때만 별도 세그먼트로 처리.
            segments = []  # list[(str, str)]
            if text and (looks_like_payment(text) or looks_like_cash(text)):
                segments.append((text, poster_initial))
            for a in attachments:
                atext = _unescape((a.get('text') or '').strip())
                if not atext or not (looks_like_payment(atext) or looks_like_cash(atext)):
                    continue
                aid = (a.get('author_id') or '').strip()
                a_recv = (_resolve_manager_initial(aid) if aid else '') or poster_initial
                segments.append((atext, a_recv))
            if not segments:
                return  # 입금 문자(은행)·현금 수령·forward 아니면 조용히 무시 (잡담)

            def _bg():
                try:
                    from dashboard.blueprints.sms_inbound import ingest_deposit
                    made = dup = failed = 0
                    for seg_text, seg_recv in segments:
                        # 여러 건 붙여넣기 대비 — 빈 줄로 블록 분리, 건별 처리
                        blocks = [b.strip() for b in re.split(r'\n\s*\n', seg_text) if b.strip()]
                        if not blocks:
                            blocks = [seg_text]
                        for blk in blocks:
                            if not looks_like_payment(blk) and not looks_like_cash(blk):
                                continue
                            res = ingest_deposit(blk, source=f'channel:{user}',
                                                 cash_receiver=seg_recv)
                            st = res.get('status')
                            if st == 'ok':
                                made += 1
                            elif st == 'duplicate':
                                dup += 1
                            elif st == 'card_failed':
                                failed += 1
                    # 카드 생성/중복이면 원문에 ✅, 카드를 못 만든 건이 있으면 ⚠️ — 다시 붙여넣으면 됨
                    #   (예전엔 실패해도 다른 건이 있으면 ✅ 라 놓쳤음, 2026-10-29) (reactions:write 없으면 무시)
                    if ts and (made or dup or failed):
                        try:
                            client.reactions_add(channel=intake_channel, timestamp=ts,
                                                 name='warning' if failed else 'white_check_mark')
                        except Exception:
                            pass
                    logger.info(f"[SLACK/수금봇] 채널 인입: made={made} dup={dup} "
                                f"segs={len(segments)} by {user}")
                except Exception as exc:
                    logger.error(f"[SLACK/수금봇] 채널 메시지 인입 실패: {exc}", exc_info=True)
            threading.Thread(target=_bg, daemon=True).start()
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] handle_payment_channel_message 실패: {exc}", exc_info=True)

    logger.info(
        "[SLACK/수금봇] 핸들러 등록 완료: payment_card_delete, payment_intake_open, "
        "payment_intake_project, submit_payment_intake, payment_intake_confirm, "
        "payment_intake_redesignate, payment_intake_split_open/add, "
        "submit_payment_intake_split, split_project_0~N, message(채널 붙여넣기 인입), "
        "payment_refund_record/dismiss(반환 후보)"
    )


# ─────────────────────────────────────────────
# 수금 SMS 인입 — 모달/자동완성/시트 기록 헬퍼 (2026-08-12)
# ─────────────────────────────────────────────

def _resolve_intake_manager_name(uid: str):
    """Slack user_id → 담당자(한글 이름). Redis 1시간 캐시.

    매핑 우선순위: ①PM 사용자 DB(email→name, 전 담당자 자동) ②SALES_EMAILS
    ③Slack display_name. → SALES_EMAILS 수동 관리 없이 전 영업 커버.
    users_info 는 메인봇(users:read 보유)으로 호출.
    """
    if not uid:
        return None
    rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        cached = rc.get(f'slack_name:{uid}')
        if cached is not None:
            return cached or None
    except Exception:
        pass
    name = ''
    try:
        cli = _slack_app.client if _slack_app else None
        if cli:
            resp = cli.users_info(user=uid)
            prof = ((resp.get('user') or {}).get('profile') or {}) if resp.get('ok') else {}
            email = (prof.get('email') or '').strip().lower()
            if email:
                # ① PM 사용자 DB — 전 담당자 email→name (자동, SALES_EMAILS 관리 불필요)
                try:
                    from dashboard.utils.user_database import UserDatabase
                    for u in (UserDatabase().get_all_users() or []):
                        if (u.get('email') or '').strip().lower() == email:
                            name = (u.get('name') or '').strip()
                            break
                except Exception:
                    pass
                # ② SALES_EMAILS fallback
                if not name:
                    try:
                        se = json.loads(os.getenv('SALES_EMAILS', '{}'))
                        for n, e in se.items():
                            if str(e).strip().lower() == email:
                                name = n
                                break
                    except Exception:
                        pass
            # ③ display_name/real_name fallback
            if not name:
                name = (prof.get('display_name') or prof.get('real_name') or '').strip()
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 담당자 이름 조회 실패 ({uid}): {exc}")
    if rc is not None:
        try:
            rc.set(f'slack_name:{uid}', name, ex=3600)
        except Exception:
            pass
    return name or None


def _intake_option_label(code: str, biz: str, addr: str) -> str:
    """수금 지정 모달 프로젝트 항목 라벨 'G4144-JW | 상호 | 주소' — 목록·미리 채움 공용.
    사업자명이 길어도 주소(동일 상호 구분 핵심)가 안 잘리게 상호는 축약, Slack 라벨 75자 제한."""
    biz_short = (biz[:13] + '…') if len(biz) > 14 else (biz or '-')
    label = f"{code} | {biz_short}"
    if addr:  # 남는 공간에 주소 채움
        remain = 74 - len(label) - 3
        if remain >= 5:
            label += " | " + addr[:remain]
    return label[:75]


def _build_payment_intake_options(query: str, limit: int = 30, manager_name: str = None) -> list:
    """수금 인입 모달 프로젝트 자동완성.

    - 타이핑(검색): 코드/사업자명/주소 매칭. 미수금 우선 + 최근순.
    - 빈 검색(드롭다운 클릭, manager_name 전달 시): 그 담당자의 수금 미완료(미수금>0)
      프로젝트만 최신순 → 본인 담당 건 빠른 선택. (manager_name 없으면 빈 목록)
    반복 거래처(같은 상호 수십 건) 구분 위해 라벨에 현장 주소 표시(상호 축약).
    """
    try:
        from dashboard.services.project_service import get_project_records
        recs = get_project_records(stale_ok=True) or []   # 슬랙 3초 제한 — 시트 로드를 기다리지 않는다(11-17)
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 프로젝트 레코드 로드 실패: {exc}")
        return []
    q = (query or "").strip().lower()

    def _codenum(code):
        m = re.search(r'\d+', code)
        return int(m.group()) if m else 0

    def _owes(r):
        try:
            return 1 if abs(float(r.get('미수금') or 0)) >= 1 else 0
        except (TypeError, ValueError):
            return 0

    from dashboard.services.payer_split import stage_payers
    from dashboard.services.partner_names import is_partner_name

    matched = []
    for r in recs:
        code = str(r.get('프로젝트 코드') or '').strip()
        if not code:
            continue
        biz = str(r.get('사업자명') or '').strip()
        addr = str(r.get('현장 주소') or '').strip()
        if q:
            # 나눠 내는 공사는 부담자 이름으로도 찾기 (임대인 '이현주' 입력 → 그 호실들)
            payer_names = ' '.join(p['name'] for p in stage_payers(r).values())
            # 인테리어가 입금하면 입금자=거래처명 → 거래처명으로도 찾기 (온라인·전화 등 분류값은 무시, 2026-10-22)
            partner = str(r.get('거래처명') or '').strip()
            partner = partner if is_partner_name(partner) else ''
            if q not in f"{code} {biz} {addr} {payer_names} {partner}".lower():
                continue
        else:
            # 빈 검색(드롭다운 클릭) — 내 담당 & 수금 미완료(미수금>0)만
            if not manager_name:
                continue
            if str(r.get('담당자') or '').strip() != manager_name:
                continue
            if not _owes(r):
                continue
        matched.append((_owes(r), _codenum(code), code, _intake_option_label(code, biz, addr)))

    # 미수금 있는 것 우선 → 그다음 최근(코드 큰) 순
    matched.sort(key=lambda t: (t[0], t[1]), reverse=True)
    return [
        {"text": {"type": "plain_text", "text": label}, "value": code}
        for _owe, _num, code, label in matched[:limit]
    ]


def _open_payment_intake_modal(client, body, intake_id, channel, message_ts):
    """[지정] 버튼 → 프로젝트(자동완성)+수금단계만 지정하는 모달.

    금액·메모는 문자에서 자동 인식(읽기전용 표시)하고, 실제 시트 기록은 경영지원
    (황샛별)이 '확인 후 기록' 을 눌렀을 때만 반영된다. 여기선 '지정'만 한다.
    """
    trigger_id = body["trigger_id"]

    # ── expired_trigger_id 방지 (2026-09-22): trigger_id 는 3초 만료. 무거운
    #   Redis(_load_intake)·시트([재지정] get_project_details) 조회 전에 placeholder
    #   모달을 먼저 열어(view_id 확보) 이후 full view 로 views_update 한다. view_id 는
    #   만료가 없어 Redis 순단·시트 지연에도 모달이 항상 뜬다. (상담 모달 40612b7 동일 사상)
    metadata = json.dumps({
        "intake_id": intake_id, "channel": channel, "message_ts": message_ts,
    })
    try:
        _ph_resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal",
            "callback_id": "submit_payment_intake",
            "title": {"type": "plain_text", "text": "수금 지정"},
            "close": {"type": "plain_text", "text": "취소"},
            "private_metadata": metadata,
            "blocks": [{
                "type": "section",
                "text": {"type": "mrkdwn",
                         "text": ":hourglass_flowing_sand: 모달 준비 중..."},
            }],
        })
        _view_id = _ph_resp["view"]["id"]
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.error(f"[SLACK/수금봇] 수금 지정 모달 open 실패(placeholder): {exc}", exc_info=True)
        return

    d = _load_intake(intake_id)
    text = d.get("text") or ""
    if not text:
        # 확인·기록이 끝나 원문을 지운 입금(또는 보관 만료) — 갱신 전 화면의 옛 버튼을 누른 경우.
        # 빈 원문으로 창을 그리면 슬랙이 '글자 0자'로 거부해 에러 알림만 남았음 (2026-10-30 11:19).
        # 제출 쪽도 원문 없으면 무시하므로, 이체 버튼처럼 안내 창만 띄운다.
        logger.info(f"[SLACK/수금봇] 수금 지정: 원문 없음(이미 처리) intake={intake_id}")
        client.views_update(view_id=_view_id, view={
            "type": "modal",
            "title": {"type": "plain_text", "text": "수금 지정"},
            "close": {"type": "plain_text", "text": "닫기"},
            "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                        "text": ":information_source: 이미 처리된 입금이에요."}}],
        })
        return
    # [재지정] — 이전 지정값(프로젝트+단계) 미리 채움. 최초 [지정]은 designation 없음 → 빈 모달.
    des = d.get("designation") or {}
    selected_project = des.get("project_option")
    stage_value = des.get("stage") or None
    project_details = None
    if selected_project and des.get("project_code"):
        try:
            from dashboard.services.as_service import get_project_details
            project_details = get_project_details(des["project_code"]) or None
        except Exception:
            project_details = None
    # 최초 [지정] — 나눠 내는 공사 입금이면 입금자명('301호임대인'·부담자 이름)으로 프로젝트·낸 사람을 미리 채움
    #   (2026-10-21 사용자 요청). 확실할 때만(guess_intake_target), 아니면 지금처럼 빈 창.
    guessed = False
    if not selected_project:
        selected_project, stage_value, project_details, guessed = _guess_intake_prefill(text, stage_value)
    view = _build_payment_intake_view(
        intake_id, channel, message_ts, text,
        selected_project=selected_project, project_details=project_details,
        stage_value=stage_value, installment_value=des.get("installment") or None, guessed=guessed,
        card_gross_value=(f"{int(des['card_gross']):,}" if des.get("card_gross") else None))
    client.views_update(view_id=_view_id, view=view)


def _guess_intake_prefill(text, stage_value=None):
    """입금 문자 → (프로젝트 옵션, 칸, 상세, 미리 채웠나). 못 정하면 (None, stage_value, None, False)."""
    try:
        from dashboard.services.sms_intake import parse_preview
        from dashboard.services.payer_split import guess_intake_target
        from dashboard.services.project_service import get_project_records
        pv = parse_preview(text or '') or {}
        recs = get_project_records() or []
        g = guess_intake_target(pv.get('partner') or '', pv.get('amount') or 0, recs)
        if not g:
            return None, stage_value, None, False
        code, stage = g
        r = next((x for x in recs if str(x.get('프로젝트 코드') or '').strip() == code), None) or {}
        from dashboard.services.as_service import get_project_details
        details = get_project_details(code) or None
        if not details:
            return None, stage_value, None, False
        opt = {"text": {"type": "plain_text", "text": _intake_option_label(
            code, str(r.get('사업자명') or '').strip(), str(r.get('현장 주소') or '').strip())}, "value": code}
        logger.info(f"[SLACK/수금봇] 수금 지정 미리 채움: {pv.get('partner')!r} {pv.get('amount')} → {code} {stage}")
        return opt, stage, details, True
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 수금 지정 미리 채움 실패(빈 창으로): {exc}")
        return None, stage_value, None, False


def _build_payment_intake_view(intake_id, channel, message_ts, text,
                               selected_project=None, project_details=None, stage_value=None,
                               installment_value=None, guessed=False, card_gross_value=None):
    """수금 지정 모달 view 빌더.

    프로젝트 선택 시(dispatch_action) 상세(project_details)를 삽입하고, 이미 고른
    단계(stage_value)를 보존해 재렌더한다. (A/S 요청 모달과 동일 사상 — 반복거래처
    상세 확인용)
    나눠 내는 공사(2026-10-20): 'stage' 칸 = '누가 낸 돈'(사람 칸만, 입금자명으로 미리 선택),
    'installment' 칸 = 차수(계약금·중도금·잔금·일시불, 필수).
    """
    from dashboard.services.sms_intake import active_display
    # 원문이 비면 슬랙이 창 전체를 거부함 — 창을 연 사이 다른 사람이 처리해 원문이 지워진 경우 (2026-10-30)
    shown = active_display(text) or ":information_source: 입금 문자 원문이 없어요 — 이미 처리된 입금일 수 있어요."
    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": shown}},
        {"type": "divider"},
    ]
    project_el = {
        "type": "external_select",
        "action_id": "payment_intake_project",
        "min_query_length": 0,  # 빈 클릭 시 내 담당 수금미완료 목록 요청
        "placeholder": {"type": "plain_text", "text": "클릭=내 담당 미수금 / 입력=코드·상호·주소 검색"},
    }
    if selected_project:
        project_el["initial_option"] = selected_project
    blocks.append({
        "type": "input", "block_id": "project", "dispatch_action": True,
        "label": {"type": "plain_text", "text": "프로젝트"},
        "element": project_el,
    })
    if guessed:
        blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": (
            ":mag: 입금자명으로 프로젝트와 낸 사람을 미리 골랐어요. 다르면 바꿔 주세요.")}]})
    if project_details:
        dd = project_details
        info = (
            f"*📥 유입 구분 :* {dd.get('inflow', '-') or '-'}\n"
            f"*🏢 사업자명 :* {dd.get('biz_display') or dd.get('biz', '-') or '-'}\n"
            f"*📍 현장 주소 :* {dd.get('address', '-') or '-'}\n"
            f"*👤 발주처 담당자 :* {dd.get('client_manager', '-') or '-'}\n"
            f"*📞 발주처 연락처 :* {dd.get('client_phone', '-') or '-'}\n"
            f"*✉️ 발주처 이메일 :* {dd.get('client_email', '-') or '-'}\n"
            f"*📋 공사 내용 :* {dd.get('work_content', '-') or '-'}\n"
            f"*🛠️ 도급 구분 :* {dd.get('contract_type', '-') or '-'}\n"
            f"*👷 시공자 :* {dd.get('contractor', '-') or '-'}\n"
            f"*💲 공사 금액 :* {dd.get('amount', '-') or '-'}\n"
            f"*👔 담당자(영업) :* {dd.get('manager', '-') or '-'}\n"
            f"*📅 공사 시작 :* {dd.get('work_start', '-') or '-'}\n"
            f"*📅 공사 종료 :* {dd.get('work_end', '-') or '-'}"
        )
        info = _slack_esc_txt(info)   # 시트·리드 값 표시만 이스케이프(5차 점검 #6) — 라벨엔 & < > 없음
        blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]})
        blocks.append({"type": "section", "text": {"type": "mrkdwn", "text": info}})
        blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]})
        blocks.append({"type": "divider"})
    # 나눠 내는 공사(부담자 칸 있음, 2026-10-19 오남프라자): 단계 옵션에 부담자 이름을 붙이고,
    #   입금자명·금액으로 칸이 확실하면 미리 골라 둔다(값은 그대로 계약금/중도금/잔금).
    payers = {}
    if project_details and selected_project:
        try:
            from dashboard.services.payer_split import stage_payers
            from dashboard.services.project_service import get_project_records
            _code = str((selected_project or {}).get('value') or '').strip()
            _rec = next((r for r in (get_project_records() or [])
                         if str(r.get('프로젝트 코드') or '').strip() == _code), None)
            payers = stage_payers(_rec) if _rec else {}
        except Exception as exc:
            logger.warning(f"[SLACK/수금봇] 부담자 조회 실패(무시): {exc}")
            payers = {}

    if payers:
        # 나눠 내는 공사 — 칸 = 사람. 사람 칸만 고를 수 있게(부담자 없는 칸 선택 원천 차단)
        from dashboard.services.payer_split import ASSIGN_ORDER, INSTALLMENTS, payer_title
        stage_options = []
        for t in [s for s in ASSIGN_ORDER if s in payers]:
            p = payers[t]
            rem = int(p['remaining'])
            tail = '완납' if rem <= 0 else f"남은 돈 {rem:,}원"
            stage_options.append({"text": {"type": "plain_text", "text": f"{payer_title(p)} · {tail}"[:75]},
                                  "value": t})
        if stage_value not in payers:
            try:
                from dashboard.services.payer_split import match_deposit_stage
                from dashboard.services.sms_intake import parse_preview
                _pv = parse_preview(text or '') or {}
                stage_value = match_deposit_stage(payers, _pv.get('partner') or '', _pv.get('amount') or 0) or None
            except Exception:
                stage_value = None
        stage_label_text = "누가 낸 돈인가요"
    else:
        stage_options = [{"text": {"type": "plain_text", "text": t}, "value": t}
                         for t in ("계약금", "중도금", "잔금")]
        stage_label_text = "수금 단계"
    stage_el = {
        "type": "static_select",
        "action_id": "value",
        "placeholder": {"type": "plain_text", "text": "선택"},
        "options": stage_options,
    }
    _init = next((o for o in stage_options if o["value"] == stage_value), None)
    if _init:
        stage_el["initial_option"] = _init
    blocks.append({
        "type": "input", "block_id": "stage",
        "label": {"type": "plain_text", "text": stage_label_text},
        "element": stage_el,
    })
    if payers:
        inst_options = [{"text": {"type": "plain_text", "text": t}, "value": t} for t in INSTALLMENTS]
        inst_el = {"type": "static_select", "action_id": "value",
                   "placeholder": {"type": "plain_text", "text": "몇 번째 돈인지"},
                   "options": inst_options}
        _ii = next((o for o in inst_options if o["value"] == installment_value), None)
        if _ii:
            inst_el["initial_option"] = _ii
        blocks.append({"type": "input", "block_id": "installment",
                       "label": {"type": "plain_text", "text": "차수"}, "element": inst_el})
        from dashboard.services.payer_split import payer_line
        blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": (
            ":busts_in_silhouette: 나눠 내는 공사예요. 낸 사람의 칸에 쌓이고, 차수는 입금 메모에 남아요.\n"
            + "\n".join(f"{s} 칸 = {payer_line(payers[s])}" for s in ASSIGN_ORDER if s in payers))}]})
    # 카드 정산 입금 — 실결제(수수료 빼기 전) 칸 (2026-11-25 G4160-JW). 남은 돈을 다 내는 결제면 비워도
    #   기록 때 자동으로 맞추고, 중간 결제면 [지정] 때 꼭 적게 한다(_card_gross_check).
    if _is_card_settlement_memo(text):
        gross_el = {"type": "plain_text_input", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "예: 2,060,000"}}
        _gross_note = ''
        if not card_gross_value and selected_project:
            # 전자결재 카드결제 요청 금액으로 미리 채움 (2026-11-25)
            from dashboard.services.sms_intake import parse_preview as _pp
            _pre, _gross_note = _cardpay_gross_hint(
                str((selected_project or {}).get('value') or '').strip(),
                int((_pp(text or '') or {}).get('amount') or 0))
            if _pre:
                card_gross_value = f"{_pre:,}"
        if card_gross_value:
            gross_el["initial_value"] = str(card_gross_value)
        blocks.append({
            "type": "input", "block_id": "card_gross", "optional": True,
            "label": {"type": "plain_text", "text": "💳 카드 실결제 금액"},
            "element": gross_el,
            "hint": {"type": "plain_text", "text": (
                "고객 카드로 결제한 금액(수수료 빼기 전)이에요. 이번 결제로 남은 돈을 다 받았으면 비워도 "
                "자동으로 맞춰요.")},
        })
        if _gross_note:
            blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": f":credit_card: {_gross_note}"}]})
    blocks.append({"type": "context", "elements": [
        {"type": "mrkdwn", "text": ":lock: 실제 시트 기록은 경영지원 확인 후 반영돼요."}
    ]})
    return {
        "type": "modal",
        "callback_id": "submit_payment_intake",
        "private_metadata": json.dumps({
            "intake_id": intake_id, "channel": channel, "message_ts": message_ts,
        }),
        "title": {"type": "plain_text", "text": "수금 지정"},
        "submit": {"type": "plain_text", "text": "지정"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": blocks,
    }


# ── 통합 입금 분할 지정 (한 입금 → 여러 프로젝트, 2026-08-25) ──────────────
MAX_SPLIT_ROWS = 10   # 6 → 10 (2026-10-28 유닛블랙랩스 31,130,000원 = 7개 프로젝트). 행당 블록 4~5개라 슬랙 100블록 안


def _parse_won(s) -> int:
    """'10,000,000원' / '10000000' → 10000000. 숫자만 추출."""
    try:
        return int(re.sub(r'[^\d]', '', str(s or '')))
    except Exception:
        return 0


def _split_state_to_rows(state: dict, rows: int) -> list:
    """모달 state → [{idx, project_code, project_option, stage, amount, installment, has_inst,
    card_gross, has_gross}] (행별).
    installment/has_inst: 나눠 내는 공사 행의 차수 칸(split_row_{i}_inst)이 있었나·고른 값.
    card_gross/has_gross: 카드 정산 입금의 행별 실결제 칸(split_row_{i}_gross) — 적은 글자 그대로."""
    out = []
    for i in range(rows):
        po = ((state.get(f"split_row_{i}_project") or {})
              .get(f"split_project_{i}") or {}).get("selected_option")
        so = ((state.get(f"split_row_{i}_stage") or {})
              .get(f"split_stage_{i}") or {}).get("selected_option")
        av = ((state.get(f"split_row_{i}_amount") or {})
              .get(f"split_amount_{i}") or {}).get("value")
        io = ((state.get(f"split_row_{i}_inst") or {})
              .get(f"split_inst_{i}") or {}).get("selected_option")
        gv = ((state.get(f"split_row_{i}_gross") or {})
              .get(f"split_gross_{i}") or {}).get("value")
        out.append({
            "card_gross": (gv or "").strip(),
            "has_gross": f"split_row_{i}_gross" in state,
            "idx": i,
            "project_code": _cur_code((po or {}).get("value", "")) if po else "",
            "project_option": po,
            "stage": (so or {}).get("value", "").strip() if so else "",
            "amount": _parse_won(av),
            "installment": (io or {}).get("value", "").strip() if io else "",
            "has_inst": f"split_row_{i}_inst" in state,
        })
    return out


def _build_split_modal_view(intake_id, channel, message_ts, total, memo, rows, prefilled=None):
    """분할 지정 모달 — 통합액 표시 + N개 (프로젝트+단계+금액) 행 + [행 추가].

    프로젝트를 고르면(dispatch_action) 다시 그려, 나눠 내는 공사 행은 '누가 낸 돈'(사람 칸만, 입금자명으로
    미리 선택) + '차수' 칸으로 바뀐다(2026-10-20).
    """
    from dashboard.services.sms_intake import active_display, parse_preview
    from dashboard.services.payer_split import (ASSIGN_ORDER, INSTALLMENTS, payer_title,
                                                match_deposit_stage)
    prefilled = prefilled or []
    _partner = ((parse_preview(memo or '') or {}).get('partner') or '')
    _is_card = _is_card_settlement_memo(memo)   # 카드 정산 입금 — 행마다 실결제 칸 (2026-11-25)

    def _pf(i):
        return prefilled[i] if i < len(prefilled) else {}
    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": active_display(memo)}},
        {"type": "section", "text": {"type": "mrkdwn",
            "text": f"*통합 입금 {total:,}원* - 프로젝트별로 금액 지정"}},
        {"type": "divider"},
    ]
    for i in range(rows):
        pf = _pf(i)
        proj_el = {"type": "external_select", "action_id": f"split_project_{i}",
                   "min_query_length": 0,
                   "placeholder": {"type": "plain_text", "text": f"{i+1}번 프로젝트 검색"}}
        if pf.get("project_option"):
            proj_el["initial_option"] = pf["project_option"]
        blocks.append({"type": "input", "block_id": f"split_row_{i}_project", "optional": True,
                       "dispatch_action": True,
                       "label": {"type": "plain_text", "text": f"프로젝트 {i+1}"}, "element": proj_el})
        _payers = _intake_split_payers(pf.get("project_code")) if pf.get("project_code") else {}
        if _payers:
            _opts = []
            for t in [s for s in ASSIGN_ORDER if s in _payers]:
                p = _payers[t]
                rem = int(p['remaining'])
                tail = '완납' if rem <= 0 else f"남은 돈 {rem:,}원"
                _opts.append({"text": {"type": "plain_text", "text": f"{payer_title(p)} · {tail}"[:75]},
                              "value": t})
            _sv = pf.get("stage") if pf.get("stage") in _payers else (
                match_deposit_stage(_payers, _partner, pf.get("amount") or 0) or None)
            stage_el = {"type": "static_select", "action_id": f"split_stage_{i}",
                        "placeholder": {"type": "plain_text", "text": "누가 낸 돈"}, "options": _opts}
            _init = next((o for o in _opts if o["value"] == _sv), None)
            if _init:
                stage_el["initial_option"] = _init
            blocks.append({"type": "input", "block_id": f"split_row_{i}_stage", "optional": True,
                           "label": {"type": "plain_text", "text": f"누가 낸 돈 {i+1}"}, "element": stage_el})
            _iopts = [{"text": {"type": "plain_text", "text": t}, "value": t} for t in INSTALLMENTS]
            inst_el = {"type": "static_select", "action_id": f"split_inst_{i}",
                       "placeholder": {"type": "plain_text", "text": "몇 번째 돈인지"}, "options": _iopts}
            _ii = next((o for o in _iopts if o["value"] == pf.get("installment")), None)
            if _ii:
                inst_el["initial_option"] = _ii
            blocks.append({"type": "input", "block_id": f"split_row_{i}_inst", "optional": True,
                           "label": {"type": "plain_text", "text": f"차수 {i+1}"}, "element": inst_el})
        else:
            stage_el = {"type": "static_select", "action_id": f"split_stage_{i}",
                        "placeholder": {"type": "plain_text", "text": "단계"},
                        "options": [{"text": {"type": "plain_text", "text": t}, "value": t}
                                    for t in ("계약금", "중도금", "잔금")]}
            if pf.get("stage") in ("계약금", "중도금", "잔금"):
                stage_el["initial_option"] = {"text": {"type": "plain_text", "text": pf["stage"]},
                                              "value": pf["stage"]}
            blocks.append({"type": "input", "block_id": f"split_row_{i}_stage", "optional": True,
                           "label": {"type": "plain_text", "text": f"수금 단계 {i+1}"}, "element": stage_el})
        amt_el = {"type": "plain_text_input", "action_id": f"split_amount_{i}",
                  "placeholder": {"type": "plain_text", "text": "금액 (숫자만, 예: 10000000)"}}
        if pf.get("amount"):
            amt_el["initial_value"] = str(pf["amount"])
        blocks.append({"type": "input", "block_id": f"split_row_{i}_amount", "optional": True,
                       "label": {"type": "plain_text", "text": f"금액 {i+1}"}, "element": amt_el})
        if _is_card:
            gross_el = {"type": "plain_text_input", "action_id": f"split_gross_{i}",
                        "placeholder": {"type": "plain_text", "text": "수수료 빼기 전 금액"}}
            _g = pf.get("card_gross")
            _gnote = ''
            if not _g and pf.get("project_code") and pf.get("amount"):
                _g, _gnote = _cardpay_gross_hint(pf["project_code"], int(pf["amount"]))   # 카드결제 요청 금액
            if _g:
                gross_el["initial_value"] = f"{_g:,}" if isinstance(_g, int) else str(_g)
            blocks.append({"type": "input", "block_id": f"split_row_{i}_gross", "optional": True,
                           "label": {"type": "plain_text", "text": f"💳 카드 실결제 {i+1}"}, "element": gross_el})
            if _gnote:
                blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": f":credit_card: {_gnote}"}]})
        blocks.append({"type": "divider"})
    if rows < MAX_SPLIT_ROWS:
        blocks.append({"type": "actions", "elements": [
            {"type": "button", "text": {"type": "plain_text", "text": "➕ 분할 행 추가"},
             "action_id": "payment_intake_split_add"}]})
    if _is_card:
        blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": (
            ":credit_card: 카드 결제 입금이에요. '금액'에는 통장에 들어온 돈을, '카드 실결제'에는 고객 카드로 "
            "결제한 금액(수수료 빼기 전)을 적어 주세요. 그 결제로 남은 돈을 다 받은 행은 비워도 자동으로 맞춰요.")}]})
    blocks.append({"type": "context", "elements": [{"type": "mrkdwn",
        "text": ":lock: 시트 기록은 경영지원 확인 후. 분할 금액 합이 통합액과 같아야 지정돼요."}]})
    return {"type": "modal", "callback_id": "submit_payment_intake_split",
            "private_metadata": json.dumps({"intake_id": intake_id, "channel": channel,
                                            "message_ts": message_ts, "rows": rows,
                                            "total": total, "memo": memo}),
            "title": {"type": "plain_text", "text": "수금 분할 지정"},
            "submit": {"type": "plain_text", "text": "지정"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": blocks}


def _build_split_memo(preview: dict, amount: int, total: int) -> str:
    """분할 1건 시트 노트 — 파서 호환('입금 X원'+거래처+은행+날짜) + 통합 분할 표기.
    '입금' 키워드 중복 방지 위해 통합 표기는 '통합 X원 분할'(입금 없음)로.
    2026-09-10: 은행(preview['bank']) 을 거래처 다음 줄에 포함 — 안 넣으면 카드에서
    은행 공란 + 코드가 기본값 G 로 떨어져 하나(R)/농협(N) 분할이 오표기됨(G3957-JW 계기).
    거래처 다음·통합표기 앞에 두면 _parse_memo_block 이 은행은 _BANK_RE 로, 거래처는
    앞 줄로 정확히 재추출(실측 검증). date_md 는 항상 당해년도 붙여 저장."""
    from datetime import datetime
    date_md = (preview or {}).get('date_md') or ''
    partner = (preview or {}).get('partner') or ''
    bank = (preview or {}).get('bank') or ''
    lines = []
    if date_md and '/' in date_md:
        mm, dd = (date_md.split('/') + ['', ''])[:2]
        try:
            from dashboard.services.sms_intake import year_for_md   # 미래 날짜면 작년 (2026-10-29)
            lines.append(f'{year_for_md(int(mm), int(dd))}/{int(mm):02d}/{int(dd):02d}')
        except Exception:
            pass
    lines.append(f'입금 {amount:,}원')
    if partner:
        lines.append(partner)
    if bank:
        lines.append(bank)   # 거래처 다음·통합표기 앞 (은행/코드 재추출용)
    lines.append(f'· 통합 {total:,}원 분할')
    return '\n'.join(lines)


def _build_intake_split_pending_blocks(intake_id, splits, total, by_user, memo=""):
    """분할 확인 대기 카드 — 원본 입금 문자 유지 + 분할 목록 + [확인 후 기록]/[재지정]."""
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    init = _resolve_manager_initial(by_user)
    _codes = '  '.join(f"`{s['project_code']}`" for s in splits)
    lines = ["⠀", ">🕓 *확인 대기 — 경영지원 확인 후 기록*",
             f">분할  {_codes}  ·  총 {total:,}원  ·  지정 {init}", f">{INTAKE_SEP}",
             *quoted_body(memo), f">{INTAKE_SEP}"]
    for s in splits:
        _sd = _stage_display(s['stage'], s.get('who', ''), s.get('installment', ''))
        lines.append(f">• {s['project_code']} · {_sd} · {int(s['amount']):,}원")
        if _card_gross_line(s.get('card_gross'), s['amount']):
            lines.append(f">     {_card_gross_line(s.get('card_gross'), s['amount'])}")
        lines += [f">     :warning: *{w}*" for w in (s.get('warns') or [])]
    lines.append(f">{INTAKE_SEP}")
    return [
        {"type": "section", "text": {"type": "mrkdwn", "text": "\n".join(lines)}},
        {"type": "actions", "elements": [
            {"type": "button", "style": "primary",
             "text": {"type": "plain_text", "text": "✅ 확인 후 기록"},
             "action_id": "payment_intake_confirm", "value": intake_id},
            {"type": "button", "text": {"type": "plain_text", "text": "✏️ 재지정"},
             "action_id": "payment_intake_split_open", "value": intake_id},
        ]},
    ]


def _build_intake_split_done_blocks(splits, total, by_user, checker, memo=""):
    """분할 확인 완료 카드 — 원본 입금 문자 유지 + 분할 목록. 버튼 없음."""
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    by_i = _resolve_manager_initial(by_user)
    ck = _resolve_manager_initial(checker)
    _codes = '  '.join(f"`{s['project_code']}`" for s in splits)
    lines = ["⠀", f">✅ *확인 완료 — 분할 기록됨* {_codes}",
             f">금액 : {total:,}원",
             f">처리 : 지정 {by_i} · 확인 {ck}", f">{INTAKE_SEP}",
             *quoted_body(memo), f">{INTAKE_SEP}"]
    for s in splits:
        _sd = _stage_display(s['stage'], s.get('who', ''), s.get('installment', ''))
        lines.append(f">• {s['project_code']} · {_sd} · {int(s['amount']):,}원")
        if _card_gross_line(s.get('card_gross'), s['amount']):
            lines.append(f">     {_card_gross_line(s.get('card_gross'), s['amount'])}")
        lines += [f">     :warning: {w}" for w in (s.get('warns') or [])]
    lines.append(f">{INTAKE_SEP}")
    return [{"type": "section", "text": {"type": "mrkdwn", "text": "\n".join(lines)}}]


_INTAKE_REPLY_NUDGE = (":warning: 여기 댓글은 기록에 반영되지 않아요. "
                       "입금 문자 카드의 *[🔗 프로젝트 지정]* 버튼으로 지정해주세요.")


def _move_desc(r) -> str:
    from dashboard.services import fund_transfer as ft
    return (f"`{r['code']}` {r['stage']} {int(r['amount']):,}원 — "
            f"{r.get('bank') or ''}({ft.ENTITY.get(r['from'], r['from'])})로 입금 / 프로젝트 {ft.ENTITY.get(r['to'], r['to'])}")


def _build_fund_move_prompt(reqs, reason, thread_ts):
    """경영지원에게만 보이는 [이동 없이 처리] 버튼 — 댓글 문구와 상관없이 (2026-10-26 G3982)."""
    lines = [":information_source: 이 카드에 자금 이동 요청이 남아 있어요."] + [f"• {_move_desc(r)}" for r in reqs]
    lines.append("이체 없이 마무리된 건이면 눌러 주세요. 법인 간 이체를 했다면 이체 입금 문자 카드에서 처리돼요.")
    btns = []
    for i, r in enumerate(reqs[:5]):
        v = {'code': r['code'], 'stage': r['stage'], 'amount': int(r['amount']), 'from': r['from'],
             'thread_ts': thread_ts, 'reason': re.sub(r'\s+', ' ', reason or '')[:60]}
        label = "이동 없이 처리" if len(reqs) == 1 else f"이동 없이 처리: {r['code']} {r['stage']}"
        btns.append({"type": "button", "action_id": f"fund_move_no_move_{i}", "value": json.dumps(v, ensure_ascii=False),
                     "text": {"type": "plain_text", "text": label[:75]}})
    return [{"type": "section", "text": {"type": "mrkdwn", "text": "\n".join(lines)}},
            {"type": "actions", "elements": btns}]


def _prompt_fund_move_on_reply(client, channel, event) -> bool:
    """#입금_관리 카드 스레드에 경영지원이 댓글을 달면(문구 무관) 그 카드 프로젝트에 대기 중인 자금 이동 요청이
    있을 때 본인에게만 [이동 없이 처리] 버튼을 띄운다. 요청이 없으면 기존 '댓글은 기록에 안 남아요' 안내.
    (2026-10-26 G3982: SB가 '자금 이동없이 그룹으로 전액발행' 댓글을 달았지만 기록에 안 남아 정산 알림에 계속
    '자금 이동 대기'로 나왔음 — 사람마다 문구가 달라 글자 인식 대신 버튼으로.) 경영지원 댓글이면 True."""
    user = event.get('user', '')
    if user not in _SETTLEMENT_CHECKER_IDS:
        return False
    from html import unescape as _unescape
    from dashboard.services import fund_transfer as ft
    text = _unescape((event.get('text') or '').strip())
    thread_ts = event.get('thread_ts')

    def _bg():
        try:
            parent = (client.conversations_replies(channel=channel, ts=thread_ts, limit=1).get('messages') or [{}])[0]
            blob = (parent.get('text') or '') + json.dumps(parent.get('blocks') or [], ensure_ascii=False)
            codes = set(re.findall(r'[GRP]\d{4}-[A-Z]{1,3}', blob))
            reqs = [r for r in ft.pending_requests(force=True) if r['code'] in codes] if codes else []
            if reqs:
                client.chat_postEphemeral(channel=channel, user=user, thread_ts=thread_ts,
                                          text="자금 이동 요청이 남아 있어요",
                                          blocks=_build_fund_move_prompt(reqs, text, thread_ts))
                return
            from dashboard.utils.redis_client import get_redis_client
            if get_redis_client().redis.set(f"intake_nudge:{thread_ts}:{user}", '1', nx=True, ex=3600):
                client.chat_postEphemeral(channel=channel, user=user, thread_ts=thread_ts, text=_INTAKE_REPLY_NUDGE)
        except Exception as exc:
            logger.warning(f"[SLACK/수금봇] 카드 댓글 자금 이동 확인 실패 (thread={thread_ts}): {exc}")
    threading.Thread(target=_bg, daemon=True).start()
    return True


def _do_fund_move_no_move(client, user, channel, v, response_url=''):
    """[이동 없이 처리] — 그 요청이 아직 대기면 메모에 '이동 없음' 기록, 스레드에 남기고 버튼 안내를 바꿈."""
    from dashboard.services import fund_transfer as ft
    v = dict(v or {}, code=_cur_code((v or {}).get('code')))
    try:
        r = next((x for x in ft.pending_requests(force=True)
                  if x['code'] == v.get('code') and x['stage'] == v.get('stage')
                  and int(x['amount']) == int(v.get('amount') or 0) and x['from'] == v.get('from')), None)
        if not r:
            msg = f":information_source: `{v.get('code')}` {v.get('stage')} 자금 이동 요청은 이미 처리됐어요."
        else:
            checker = _resolve_manager_initial(user) or '-'
            with _INTAKE_SHEET_LOCK:
                ft.apply_no_move(r, v.get('reason') or '이체 없이 처리', checker)
            msg = f":white_check_mark: 이동 없이 처리로 기록했어요 — {_move_desc(r)} (확인 {checker})"
            if v.get('thread_ts'):
                client.chat_postMessage(channel=channel, thread_ts=v['thread_ts'], unfurl_links=False,
                                        unfurl_media=False, text=f"{msg}. 정산 알림의 '자금 이동 대기'에서 빠져요.")
        if response_url:
            import requests as _rq
            _rq.post(response_url, json={'replace_original': True, 'text': msg}, timeout=10)
    except Exception as exc:
        logger.error(f"[SLACK/수금봇] 이동 없이 처리 실패 ({v}): {exc}", exc_info=True)
        _intake_ephemeral(client, channel, user, f":x: 기록하지 못했어요: {exc}")


def _build_transfer_pick_view(intake_id, channel, ts):
    """[🔁 법인 간 이체] 직접 고르기 모달 — 이 입금 계좌 사업자로 가는 대기 자금 이동 요청 목록."""
    from dashboard.services import fund_transfer as ft
    d = _load_intake(intake_id)
    to = ft.deposit_entity(d.get("text", ""), d.get("preview") or {})
    reqs = [r for r in ft.pending_requests(force=True) if r.get("to") == to][:100]
    base = {"type": "modal", "callback_id": "submit_payment_intake_transfer",
            "title": {"type": "plain_text", "text": "법인 간 이체"},
            "close": {"type": "plain_text", "text": "취소"},
            "private_metadata": json.dumps({"iid": intake_id, "channel": channel, "ts": ts})}
    if not d.get("text"):
        return {**base, "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                "text": ":information_source: 이미 처리된 입금이에요."}}]}
    if not reqs:
        return {**base, "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                "text": f":information_source: {ft.ENTITY.get(to, to)} 계좌로 옮길 대기 중인 자금 이동 요청이 없어요."}}]}
    amt = abs(int((d.get("preview") or {}).get("amount") or 0))
    opts = [{"text": {"type": "plain_text", "text": (
                f"{r['code']} {r['stage']} · {int(r['amount']):,}원 · {r.get('partner', '')} "
                f"({r.get('bank', '')}→{ft.ENTITY.get(r['to'], r['to'])}, {r.get('date', '')})")[:75]},
             "value": json.dumps({"code": r["code"], "stage": r["stage"]}, ensure_ascii=False)}
            for r in reqs]
    return {**base, "submit": {"type": "plain_text", "text": "이체로 처리"}, "blocks": [
        {"type": "section", "text": {"type": "mrkdwn", "text": (
            f"이 입금(*{amt:,}원*)이 어느 입금을 옮긴 것인지 고르세요.\n"
            f"원 입금 메모에 매출이동 줄이 기록되고, 이 카드는 시트 기록 없이 닫혀요.")}},
        {"type": "input", "block_id": "req", "label": {"type": "plain_text", "text": "자금 이동 요청"},
         "element": {"type": "static_select", "action_id": "transfer_req", "options": opts,
                     "placeholder": {"type": "plain_text", "text": "옮긴 입금 선택"}}},
    ]}


def _build_intake_transfer_done_blocks(req, amount, memo, checker):
    """법인 간 이체 처리 완료 카드 — 원문 유지, 버튼 없음."""
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    from dashboard.services import fund_transfer as ft
    to_bank = ''
    try:
        from dashboard.services.itg_accounts import match_account
        a = match_account(memo or '')
        to_bank = a.bank if a else ''
    except Exception:
        pass
    ck = _resolve_manager_initial(checker)
    lines = ["⠀", f">🔁 *법인 간 이체 처리됨*  `{req['code']}` · {req['stage']}",
             (f">{req.get('bank', '')} ({ft.ENTITY.get(req['from'], req['from'])}) → "
              f"{to_bank} ({ft.ENTITY.get(req['to'], req['to'])}) · {int(amount):,}원 · 처리 {ck}"),
             f">원 입금 메모에 매출이동 기록 — 시트 금액 변동 없음",
             f">{INTAKE_SEP}", *quoted_body(memo), f">{INTAKE_SEP}"]
    return [{"type": "section", "text": {"type": "mrkdwn", "text": '\n'.join(lines)}}]


def _do_intake_transfer(client, user, channel, ts, intake_id, code, stage):
    """법인 간 이체 처리 — 원 입금 메모에 매출이동 줄 + 이 입금 카드는 기록 없이 닫기 (멱등·락)."""
    from dashboard.services import fund_transfer as ft
    code = _cur_code(code)
    rc = None
    lock = f"intake_transfer_lock:{intake_id}"
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(lock, user or '1', nx=True, ex=120):
            _intake_ephemeral(client, channel, user, ":hourglass_flowing_sand: 이미 처리 중이에요.")
            return
    except Exception:
        rc = None
    try:
        d = _load_intake(intake_id)
        if not d.get("text"):
            _intake_ephemeral(client, channel, user, ":information_source: 이미 처리된 입금이에요.")
            return
        pv = d.get("preview") or {}
        amt = abs(int(pv.get("amount") or 0))
        cands = [r for r in ft.pending_requests(force=True)
                 if r.get("code") == code and r.get("stage") == stage]
        if not cands:
            _intake_ephemeral(client, channel, user,
                              f":warning: {code} {stage} 대기 중인 자금 이동 요청을 찾지 못했어요 "
                              f"(이미 처리됐거나 메모가 바뀌었어요).")
            return
        req = next((r for r in cands if int(r.get("amount") or 0) == amt), cands[0])
        with _INTAKE_SHEET_LOCK:
            ft.apply_transfer(req, d.get("text", ""), pv, _resolve_manager_initial(user))
        if channel and ts:
            client.chat_update(channel=channel, ts=ts,
                               text=f"🔁 법인 간 이체 처리됨: {code} · {stage}",
                               blocks=_build_intake_transfer_done_blocks(req, amt, d.get("text", ""), user))
            try:
                _react_card_handled(client, channel, ts)
            except Exception:
                pass
            try:
                client.pins_remove(channel=channel, timestamp=ts)
            except Exception:
                pass
        if rc is not None:
            try:
                rc.delete(f"sms_intake:{intake_id}")   # 처리 완료 — 지정·확인 대상 아님
                from dashboard.utils import durable_kv as _dkv
                _dkv.delete(f"sms_intake:{intake_id}")
            except Exception:
                pass
        diff = ('' if int(req.get('amount') or 0) == amt else
                f" (요청 금액 {int(req['amount']):,}원 ≠ 이체 입금 {amt:,}원 — 메모 확인 필요)")
        _intake_ephemeral(client, channel, user,
                          f":white_check_mark: {code} {stage} 메모에 법인 간 이체(매출이동) 기록 완료{diff}")
    except Exception as exc:
        logger.error(f"[FUND_MOVE] 법인 간 이체 처리 실패 ({intake_id} → {code}/{stage}): {exc}", exc_info=True)
        _intake_ephemeral(client, channel, user, f":warning: 법인 간 이체 처리 실패: {exc}")
    finally:
        if rc is not None:
            try:
                rc.delete(lock)
            except Exception:
                pass


def _do_refund_record(client, user, channel, ts, oid):
    """반환 후보 [↩️ 반환으로 기록] — 재검증 → 폴러 잠금 → 메모(출금 블록)·값(순액)·계산서 기록 →
    폴러 baseline 동기화 + '💰 {단계} 반환' 카드 → 후보 카드 완료·원 입금 확인 카드에 반환 표시."""
    from dashboard.services import refund_match as rm
    from dashboard.services import payment_sync as ps
    from dashboard.utils.redis_client import get_redis_client
    rc = get_redis_client().redis
    lock = f"refund_match:lock:{oid}"
    if not rc.set(lock, user or '1', nx=True, ex=180):
        _intake_ephemeral(client, channel, user, ":hourglass_flowing_sand: 이미 처리 중이에요.")
        return
    got_mutex = False
    done = None
    processing = False          # '⏳ 반환 기록 중' 카드로 바꿨는지 — 실패 시 finally 에서 되돌림
    o = c0 = None
    try:
        if rc.exists(rm._DONE + oid):
            _intake_ephemeral(client, channel, user, ":information_source: 이미 반환 기록된 건이에요.")
            return
        data = rm.load_candidate(oid)
        if not data:
            _intake_ephemeral(client, channel, user, ":warning: 반환 후보 정보가 만료됐어요. 시트에 직접 기록해주세요.")
            return
        o, c0 = data['outflow'], data['cand']
        c0['code'] = _cur_code(c0.get('code'))
        # 누른 즉시 '⏳ 반환 기록 중' — 끝날 때까지(수 초) 카드가 그대로라 느려 보이던 것 + 재클릭 차단
        #   (2026-10-15 R4101). 실패하면 finally 에서 원래 후보 카드로 되돌림.
        if channel and ts:
            try:
                client.chat_update(channel=channel, ts=ts,
                                   text=f"⏳ 반환 기록 중: {c0['code']} · {c0['stage']}",
                                   blocks=rm.build_processing_blocks(o, c0))
                processing = True
            except Exception:
                pass
        # 제안 이후 시트가 바뀌었을 수 있어 최신 시트로 조건 ①~⑤ 재확인
        #   ('받은 돈 돌려줌' 후보는 ⑤ 대신 ①~④ + 더 받은 돈 없음, 2026-10-15)
        #   후보 행만 다시 읽음(전체 시트 조회 생략) — 행이 밀렸으면 전체 조회로.
        _inc = c0.get('kind') == 'reroute'
        _rows = rm.load_row(c0['code'], int(c0.get('row') or 0)) or rm.load_rows()
        fresh = [x for x in rm.find_candidates(o, _rows, include_reroute=_inc)
                 if x['code'] == c0['code'] and x['stage'] == c0['stage']]
        if not fresh:
            _intake_ephemeral(client, channel, user,
                              f":warning: `{c0['code']}` 조건이 바뀌어 기록하지 않았어요 "
                              f"(받은 돈·총액이 출금액과 맞지 않거나 이미 반환 기록됨). 시트를 확인해주세요.")
            return
        c = fresh[0]
        if c.get('transfer_like'):
            # 고친 판정 전에 떠 있던 후보 카드 — 이체 출금을 반환으로 기록하면 미수금이 부푼다 (2026-11-16 G4166-YM)
            logger.info(f"[REFUND_MATCH] 법인 간 이체 출금이라 반환 기록 안 함 ({oid}: "
                        f"{c['code']} {c['stage']} — {c['transfer_like']})")
            _intake_ephemeral(client, channel, user,
                              f":warning: `{c['code']}` {c['stage']}에 자금 이동 요청이 걸린 입금"
                              f"({c['transfer_like']})이 있고, 이 출금과 계좌·금액·이름이 같아요. "
                              f"고객에게 돌려준 돈이 아니라 법인 간 이체로 보여 기록하지 않았어요.\n"
                              f"• 이체라면: 받은 쪽 입금 카드에서 [🔁 법인 간 이체로 처리]를 누르고, "
                              f"이 카드는 [반환 아님]으로 닫아 주세요.\n"
                              f"• 정말 고객에게 돌려준 돈이라면: 시트에 직접 기록해 주세요.")
            return
        got_mutex = ps.acquire_sync_mutex(45)
        if not got_mutex:
            _intake_ephemeral(client, channel, user, ":hourglass_flowing_sand: 입금 동기화 중이라 잠시 후 다시 눌러주세요.")
            return
        ok, old, new, err = _commit_intake_to_sheet(
            c['code'], c['stage'], -int(c['amount']), o.get('text', ''), user, refund=True)
        if not ok:
            _intake_ephemeral(client, channel, user, f":warning: 반환 기록 실패: {err}")
            return
        rc.set(rm._DONE + oid, user, ex=rm._KEY_TTL)
        rc.set(rm._HANDLED + oid, 'recorded', ex=rm._KEY_TTL)
        try:
            ps.refund_followup(c['code'], c['stage'], row=c.get('row'))
        except Exception as exc:
            logger.warning(f"[REFUND_MATCH] baseline·반환 카드 후속 실패 ({c['code']}): {exc}")
        done = (o, c, old, new)
    except Exception as exc:
        logger.error(f"[REFUND_MATCH] 반환 기록 실패 ({oid}): {exc}", exc_info=True)
        _intake_ephemeral(client, channel, user, f":warning: 반환 기록 실패: {exc}")
    finally:
        if got_mutex:
            ps.release_sync_mutex()
        rc.delete(lock)
        # 기록 못 함 → '기록 중' 카드를 원래 후보 카드(버튼 포함)로 되돌려 다시 누를 수 있게
        if processing and not done and channel and ts:
            try:
                client.chat_update(channel=channel, ts=ts,
                                   text=f"↩️ 반환 후보: {c0['code']} {c0['stage']} {c0['amount']:,}원",
                                   blocks=rm.build_candidate_blocks(oid, o, c0))
            except Exception:
                pass
    if not done:
        return
    o, c, old, new = done
    checker = _resolve_manager_initial(user) or '-'   # 예전 'SB' 고정 — 다른 경영지원이 눌러도 SB로 남았음
    if channel and ts:
        try:
            client.chat_update(channel=channel, ts=ts,
                               text=f"✅ 반환 기록 완료: {c['code']} · {c['stage']} {c['amount']:,}원",
                               blocks=rm.build_done_blocks(o, c, old, new, checker))
            client.pins_remove(channel=channel, timestamp=ts)
        except Exception:
            pass
    _annotate_refunded_intake_card(client, channel, c, o, checker)
    note = ''
    if new == 0 and _bill_norm_token(c.get('stage_invoice', '')) == '발행':
        note = f"\n:warning: {c['stage']} 계산서가 *발행*돼 있어 그대로 두었어요 — 취소·수정발행이 필요한지 확인해주세요."
    _intake_ephemeral(client, channel, user,
                      f":white_check_mark: `{c['code']}` {c['stage']} 반환 기록 완료 "
                      f"({old:,}원 → {new:,}원) · #수금_관리에 반환 카드 발송{note}")


def _do_refund_dismiss(client, user, channel, ts, oid):
    """반환 후보 [반환 아님] — 시트 기록 없이 카드만 정리, 같은 출금 재제안 안 함."""
    from dashboard.services import refund_match as rm
    from dashboard.utils.redis_client import get_redis_client
    rc = get_redis_client().redis
    data = rm.load_candidate(oid) or {}
    rc.set(rm._HANDLED + oid, f'dismissed:{user}', ex=rm._KEY_TTL)
    checker = _resolve_manager_initial(user) or '-'   # 예전 'SB' 고정 — 다른 경영지원이 눌러도 SB로 남았음
    if channel and ts and data:
        try:
            client.chat_update(channel=channel, ts=ts,
                               text=f"반환 아님 처리: {data['cand']['code']} {data['cand']['stage']}",
                               blocks=rm.build_dismissed_blocks(data['outflow'], data['cand'], checker))
            client.pins_remove(channel=channel, timestamp=ts)
        except Exception:
            pass
    logger.info(f"[REFUND_MATCH] 반환 아님 처리 ({oid}) by {checker}")


def _annotate_refunded_intake_card(client, channel, c, outflow, checker):
    """원 입금의 '확인 완료' 인입 카드에 반환 표시 한 줄 (찾으면, 최근 1,000건 내)."""
    head = f":white_check_mark: {c['code']} · {c['stage']}"
    try:
        cur = None
        for _ in range(5):
            r = client.conversations_history(channel=channel, limit=200, cursor=cur)
            for m in r.get('messages', []):
                if not (m.get('text') or '').startswith(head) or '반환 기록' in json.dumps(m.get('blocks', []), ensure_ascii=False):
                    continue
                blocks = m.get('blocks', [])
                for b in blocks:
                    b.pop('block_id', None)
                from datetime import datetime as _dt
                when = _dt.fromtimestamp(int(outflow.get('ts') or 0)).strftime('%m/%d')
                blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text":
                               f"↩️ {when} 출금 {c['amount']:,}원 *반환 기록* (확인 {checker})"}]})
                client.chat_update(channel=channel, ts=m['ts'], text=m.get('text', ''), blocks=blocks)
                return True
            cur = (r.get('response_metadata') or {}).get('next_cursor')
            if not cur:
                break
    except Exception as exc:
        logger.warning(f"[REFUND_MATCH] 원 입금 카드 반환 표시 실패 ({c['code']}): {exc}")
    return False


def _intake_ephemeral(client, channel, user_id, text):
    if not channel or not user_id:
        return
    try:
        client.chat_postEphemeral(channel=channel, user=user_id, text=text)
    except Exception:
        pass


def _cur_code(code) -> str:
    """버튼 값·모달 메타·Redis 값에서 꺼낸 공사 코드 → 지금 코드.

    PM 에서 담당자·사업자를 바꾸면 코드가 바뀌는데(번호는 그대로) 이미 올라간 카드 버튼·열린 창·
    입금 지정 기록은 옛 코드를 들고 있어 '공사를 찾지 못했습니다'·조용한 무시가 났다 (2026-10-28).
    코드 변경 때 남긴 연결(project_code_alias)을 따라감. '-'·빈 값은 그대로."""
    code = (code or '').strip()
    if not code or code == '-':
        return code
    from dashboard.services.project_rekey import resolve_project_code
    return resolve_project_code(code)


def _intake_fix_codes(d: dict) -> dict:
    """입금 지정 기록(designation·splits)의 옛 코드를 지금 코드로 — 확인·재지정·분할 창 미리 채움 공용."""
    des = (d or {}).get("designation") or {}

    def _fix(x):
        old = (x.get("project_code") or "").strip()
        new = _cur_code(old)
        if not old or new == old:
            return
        x["project_code"] = new
        opt = x.get("project_option")
        if isinstance(opt, dict):
            if opt.get("value") == old:
                opt["value"] = new
            t = opt.get("text")
            if isinstance(t, dict) and isinstance(t.get("text"), str):
                t["text"] = t["text"].replace(old, new)

    if isinstance(des, dict):
        _fix(des)
        for sp in des.get("splits") or []:
            if isinstance(sp, dict):
                _fix(sp)
    return d


def _load_intake(intake_id):
    """Redis 인입 레코드 로드 (text/preview/designation). 지정된 공사 코드는 지금 코드로."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        raw = get_redis_client().redis.get(f"sms_intake:{intake_id}")
        return _intake_fix_codes(json.loads(raw)) if raw else {}
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 인입 로드 실패: {exc}")
        return {}


def _update_intake(intake_id, **fields):
    """Redis 인입 레코드 부분 갱신 (TTL = 인입 원문 보관기간 유지)."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        from dashboard.services.sms_intake import INTAKE_TTL
        rc = get_redis_client().redis
        raw = rc.get(f"sms_intake:{intake_id}")
        d = json.loads(raw) if raw else {}
        d.update(fields)
        rc.set(f"sms_intake:{intake_id}", json.dumps(d), ex=INTAKE_TTL)
        from dashboard.utils import durable_kv as _dkv   # 지정 내용도 DB 사본에(11-16)
        _dkv.put(f"sms_intake:{intake_id}", json.dumps(d), INTAKE_TTL)
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 인입 갱신 실패: {exc}")


def _cached_project_row(mgr, sid, sn, project_code):
    """project_code→행 매핑 Redis 캐시(1h). A:A 전열 스캔(0.8~2.1s)이 중복체크 pre-ack
    지연의 큰 축이라 캐시해 get_note(~1.5s)만 남긴다. 행은 대개 하단 append라 안정적이고,
    스테일해도 결과는 '경고' 뿐이라 무해(최악=오경고→재제출). 2026-08-19 제출 실패 fix."""
    key = f"intake_row_cache:{project_code}"
    r = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        r = get_redis_client().redis
        cached = r.get(key)
        if cached:
            return int(cached.decode() if isinstance(cached, bytes) else cached)
    except Exception:
        r = None
    row = mgr.find_row_by_project_code(sid, project_code, f"{sn}!A:A")
    if row and r is not None:
        try:
            r.set(key, str(row), ex=3600)
        except Exception:
            pass
    return row


def _intake_duplicate_check(project_code, stage, amount, date_md):
    """같은 프로젝트·단계 셀에 같은 금액+날짜가 이미 있으면 그 payment 반환 (중복 의심).

    #입금_관리 확인을 실수로 또 눌러 값·이력이 중복 기록되는 사고 방지 (2026-08 R3983/R3967).
    금액+날짜 일치 기준 (거래처는 표기 편차 있어 제외 — 경고에만 표시). 실패 시 None(무경고).
    """
    if not amount:
        return None
    try:
        from dashboard.constants import payment_field_column
        from dashboard.services.lead_service import get_sheets_manager
        from dashboard.services.payment_sync import _parse_notes
        col = payment_field_column(stage)
        if not col:
            return None
        sid = os.getenv('GOOGLE_SHEET_ID', '').strip()
        sn = os.getenv('GOOGLE_SHEET_NAME', '').strip()
        mgr = get_sheets_manager()
        row = _cached_project_row(mgr, sid, sn, project_code)
        if not row:
            return None
        note = mgr.get_cell_note(sid, sn, f"{col}{row}") or ""
        notes = ['', '', '']
        notes[{'계약금': 0, '중도금': 1, '잔금': 2}[stage]] = note
        for p in _parse_notes(notes):
            if (p.get('stage') == stage
                    and int(p.get('amount') or 0) == int(amount)
                    and (p.get('date_md') or '').strip() == (date_md or '').strip()):
                return p
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 중복 체크 실패(무시): {exc}")
    return None


def _intake_dup_warned(intake_id, project, stage):
    """중복 경고 1회 표시 여부 (재제출=override 판정용). key=intake·프로젝트·단계."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        return bool(get_redis_client().redis.get(
            f"intake_dup_warn:{intake_id}:{project}:{stage}"))
    except Exception:
        return False


def _intake_set_dup_warned(intake_id, project, stage):
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.set(
            f"intake_dup_warn:{intake_id}:{project}:{stage}", "1", ex=600)
    except Exception:
        pass


_ENTITY_LABEL = {'G': '글로벌', 'R': '글로벌그룹', 'P': '플렌트'}


def _payer_split_rec(rec) -> bool:
    """나눠 내는 공사(○○ 부담자 칸 있음)인지 — 실패해도 False (경고·자동채움 보조 판단용)."""
    try:
        from dashboard.services.payer_split import is_split
        return is_split(rec or {})
    except Exception:
        return False


def _intake_split_payers(project_code) -> dict:
    """프로젝트 캐시(그 행만)로 나눠 내는 공사 부담자 {단계: payer} — 아니면·실패 {}.

    모달 제출(ack 3초 예산)에서도 부르므로 get_project_records(4,200행 변환 0.3초) 대신 캐시 DataFrame 한 행.
    """
    try:
        import pandas as pd
        from dashboard.services.payer_split import stage_payers
        from dashboard.services.project_service import load_data
        df = load_data()
        if not isinstance(df, pd.DataFrame) or df.empty or '프로젝트 코드' not in df.columns:
            return {}
        sub = df[df['프로젝트 코드'].astype(str).str.strip() == str(project_code or '').strip()]
        if sub.empty:
            return {}
        row = sub.iloc[0]
        return stage_payers(row.where(pd.notna(row), None).to_dict())
    except Exception as exc:
        logger.debug(f"[SLACK/수금봇] 부담자 조회 실패({project_code}): {exc}")
        return {}


def _resolve_intake_payer(project_code, stage, amount, partner, installment='') -> dict:
    """확인 기록 직전 — 나눠 내는 공사면 기록할 사람 칸·차수 결정(payer_split.resolve_deposit_column).
    일반 공사는 지정 그대로. Returns {'stage','installment','moved','error','who'}."""
    from dashboard.services.payer_split import resolve_deposit_column, payer_title
    payers = _intake_split_payers(project_code)
    if not payers:
        return {'stage': stage, 'installment': '', 'moved': False, 'error': '', 'who': ''}
    r = resolve_deposit_column(payers, stage, partner, amount, installment)
    r['who'] = payer_title(payers[r['stage']]) if r.get('stage') in payers else ''
    return r


def _intake_payer_title(project_code, stage) -> str:
    """카드 표기용 사람 이름('임차인 김지민') — 나눠 내는 공사 아니면 ''."""
    from dashboard.services.payer_split import payer_title
    p = _intake_split_payers(project_code).get(stage)
    return payer_title(p) if p else ''


def _stage_display(stage, who='', installment='') -> str:
    """카드의 단계 표기 — 나눠 내는 공사면 '임차인 김지민(잔금 칸) · 차수 중도금', 아니면 단계 그대로."""
    if not who:
        return stage
    s = f"{who}({stage} 칸)"
    return f"{s} · 차수 {installment}" if installment else s


def _intake_warnings(project_code, amount, preview, memo, records=None, stage=None, extra_paid=0):
    """입금 지정 사전 점검 — 매니저 확인 + 경영지원(샛별) 알림 대상 이상 징후 (2026-10-02 SB 건의).

    경영지원이 짚어주지 않으면 매니저는 잘못된 입금을 모르는 문제 → 지정 시점에 알린다.
    ① 계좌·사업자 불일치: 입금 계좌의 사업자(itg_accounts: G 글로벌 / R 글로벌그룹)와 프로젝트
       코드 앞글자(G/R/P)가 다름 = 고객에게 통장을 잘못 안내한 경우. 계좌 미확인(마스킹·미등록)이면
       판정 안 함 — 은행명만으론 기업=G/R(하도급지킴이) 구분 불가. N통장(농협)·현금은 계산서 없는
       입금으로 일부러 받는 경우가 많아 제외(사용자 결정).
    ② 과입금: 입금액 > 현재 미수금. 총액 2 > 0 일 때만(금액 미입력 프로젝트 오탐 방지). 미수금은
       프로젝트 캐시(get_project_records) — 확인 대기 중인 다른 입금은 미반영이라 누락은 있어도
       오경고는 드묾.
    ③ 잔금 후 미수금(2026-10-15 R4101-JSH): 잔금(=마지막 돈)으로 지정했는데 입금 후에도 미수금이
       남음 — 할인 등으로 총액을 고쳐야 하거나 단계를 중도금으로 골라야 할 수 있음. 평소 잔금
       입금 뒤 미수금이 남는 공사는 거의 없음(10/15 기준 2건). 분납 잔금은 [지정] 재클릭으로 통과.
       extra_paid: 같은 입금(분할)에서 같은 프로젝트 다른 단계로 넣는 금액(남는 금액 계산에 포함).
    Returns: [{'kind', 'field'(모달 오류 칸: project|stage), 'modal'(모달 문구), 'line'(카드·DM 줄)}]
    """
    warns = []
    code = (project_code or '').strip()
    prefix = code[:1]
    acct, acct_label = '', ''
    try:
        from dashboard.services.itg_accounts import match_account
        _a = match_account(memo or '')
        if _a:
            acct, acct_label = _a.code, _a.label
    except Exception:
        pass
    if not acct:
        acct = ((preview or {}).get('acct_code') or '').strip()
        acct_label = f"{_ENTITY_LABEL.get(acct, acct)} 계좌"
    if acct in ('G', 'R') and prefix in _ENTITY_LABEL and prefix != acct:
        ent = f"{_ENTITY_LABEL[prefix]}({prefix})"
        warns.append({
            'kind': 'account', 'field': 'project',
            # [지정] 재클릭 = 경영지원에 자금 이동(법인 간 이체) 요청 (2026-10-02 사용자 문구)
            'modal': (f"⚠️ 입금 계좌와 프로젝트의 사업자 코드가 달라요 (입금: {acct_label} / 프로젝트: {ent}). "
                      f"자금 이동을 요청하려면 [지정]을 한 번 더 눌러주세요."),
            'line': f"계좌·사업자 불일치 — 입금: {acct_label} / 프로젝트: {ent}",
            # 시트 메모 이력 — '⚠' 시작 줄은 수금 파서가 통째로 건너뜀(payment_sync)
            'note': f"⚠️ 계좌·사업자 불일치: {acct_label} 입금 / 프로젝트 {ent}",
            'acct_label': acct_label, 'ent_code': prefix,   # 경영지원 DM 상세용
        })
    amount = int(amount or 0)
    if amount > 0 and code:
        try:
            if records is None:
                from dashboard.services.project_service import get_project_records
                records = get_project_records() or []
            rec = next((r for r in records
                        if str(r.get('프로젝트 코드') or '').strip() == code), None)
            if rec:
                total2 = _bill_to_num(rec.get('총액 2'))
                unpaid = _bill_to_num(rec.get('미수금'))
                if total2 > 0 and amount > unpaid + 1:
                    # 얼마 더 들어왔는지 + 계산 근거(총액·이미 받은 돈·미수금)를 함께 — 입금액이 총액과
                    #   같으면 '미수금 2,515,000원'이 어디서 나왔는지 안 보여 헷갈렸다 (2026-10-16 R4104-SD).
                    _excess = amount - int(unpaid)
                    _basis = (f"총액 {int(total2):,} · 이미 받은 돈 {int(total2 - unpaid):,} · "
                              f"미수금 {int(unpaid):,}")
                    warns.append({
                        'kind': 'overpay', 'field': 'stage',
                        'modal': (f"⚠️ 미수금보다 {_excess:,}원 더 들어온 입금이에요 ({_basis} · "
                                  f"이번 입금 {amount:,}). 맞으면 [지정]을 한 번 더 눌러주세요(경영지원에 알림)."),
                        # '>' 는 슬랙 인용 기호라 쓰지 않음(카드 줄이 '>' 인용 구조)
                        'line': f"과입금 의심 — 미수금보다 {_excess:,}원 더 들어옴 ({_basis})",
                        'note': (f"⚠️ 과입금: 당시 미수금 {int(unpaid):,}원 / "
                                 f"초과 {_excess:,}원"),
                        'unpaid': int(unpaid), 'excess': _excess, 'basis': _basis,   # 경영지원 DM 상세용
                    })
                elif total2 > 0 and stage == '잔금' and not _payer_split_rec(rec):
                    # 나눠 내는 공사는 잔금 칸 = 임차인 등 '부담자 칸'이라 다른 부담자 몫이 남는 게 정상
                    #   → 이 경고 생략 (2026-10-19 오남프라자).
                    left = int(unpaid) - amount - int(extra_paid or 0)
                    # 카드 정산 순입금이 4% 이내로 모자라면 기록 때 수수료 보정(_card_settlement_target)이
                    #   실결제로 채워 미수금 0 → 경고하지 않음 (2026-11-05 R4181-JSH 수수료 52,571원 오경고)
                    _card_fee = (_is_card_settlement_memo(memo)
                                 and left <= round((int(unpaid) - int(extra_paid or 0)) * 0.04))
                    if left > 1 and not _card_fee:
                        warns.append({
                            'kind': 'short_final', 'field': 'stage',
                            'modal': (f"⚠️ 잔금으로 지정하면 입금 후에도 미수금 {left:,}원이 남아요. "
                                      f"더 받을 돈이면 '중도금'으로, 금액이 줄었거나 나눠 받는 잔금이면 "
                                      f"[지정]을 한 번 더 눌러주세요(경영지원에 알림)."),
                            'line': f"잔금 후 미수금 남음 — 입금 후에도 {left:,}원 남음",
                            'note': (f"⚠️ 잔금 후 미수금: {left:,}원 남음 "
                                     f"(당시 미수금 {int(unpaid):,}원)"),
                            'unpaid': int(unpaid), 'left': left,   # 경영지원 DM 상세용
                        })
                # 나눠 내는 공사 — 사람(칸) 기준 점검 (2026-10-20). 공사 전체 미수금만 보면 한 사람이 자기
                #   몫보다 더 내도(다른 사람이 아직 덜 냄) 경고가 안 뜬다.
                from dashboard.services.payer_split import stage_payers, name_matches, payer_title
                _payers = stage_payers(rec)
                _p = _payers.get(stage) if stage else None
                if _p:
                    # extra_paid(같은 분할의 같은 공사 다른 행)는 다른 칸 몫 — 같은 칸 중복은 분할 검증이 막음
                    _left = int(_p['remaining'])
                    if amount > _left + 1:
                        _ex = amount - _left
                        _who = payer_title(_p)
                        warns.append({
                            'kind': 'payer_over', 'field': 'stage',
                            'modal': (f"⚠️ {_who}의 남은 돈({_left:,}원)보다 {_ex:,}원 더 들어온 입금이에요 "
                                      f"(부담 {_p['amount']:,} · 받은 돈 {_p['received']:,}). "
                                      f"맞으면 [지정]을 한 번 더 눌러주세요(경영지원에 알림)."),
                            'line': f"부담자 과입금 의심 — {_who} 남은 돈보다 {_ex:,}원 더 들어옴",
                            'note': f"⚠️ 부담자 과입금: {_who} 당시 남은 돈 {_left:,}원 / 초과 {_ex:,}원",
                        })
                    from dashboard.services.lead_helpers import slack_esc
                    _partner = str((preview or {}).get('partner') or '')
                    _named = [p for p in _payers.values() if name_matches(_partner, p)]
                    if len(_named) == 1 and _named[0]['stage'] != stage:
                        _o = _named[0]
                        warns.append({
                            'kind': 'payer_mismatch', 'field': 'stage',
                            'modal': (f"⚠️ 입금자({_partner})는 {payer_title(_o)}({_o['stage']} 칸)으로 보여요. "
                                      f"{payer_title(_p)}의 돈이 맞으면 [지정]을 한 번 더 눌러주세요."),
                            # line 은 카드·DM mrkdwn — 문자 속 이름이라 이스케이프(2026-11-13 보안 점검 2차)
                            'line': f"부담자 확인 — 입금자 {slack_esc(_partner)} / 지정 {payer_title(_p)}",
                            'note': f"⚠️ 부담자 확인: 입금자 {_partner} · 지정 {payer_title(_p)}",
                        })
        except Exception as exc:
            logger.warning(f"[SLACK/수금봇] 과입금 점검 실패(무시): {exc}")
    return warns


def _intake_precheck_bounded(project_code, stage, amount, date_md, preview, memo, timeout=2.0):
    """중복 체크(시트)와 이상 징후 점검(캐시)을 병렬로, 하드 타임아웃 안에서만 (Slack 3s ack 예산).
    초과분은 무경고 통과 — 확인(경영지원)이 최종 게이트이고, 이상 징후는 지정 후 _bg 에서 다시
    계산해 카드·DM 에 반영하므로 놓치지 않는다. Returns (dup_payment|None, warns)."""
    box = {}

    def _dup():
        try:
            box['dup'] = _intake_duplicate_check(project_code, stage, amount, date_md)
        except Exception:
            box['dup'] = None

    def _warn():
        try:
            box['warns'] = _intake_warnings(project_code, amount, preview, memo, stage=stage)
        except Exception:
            box['warns'] = []

    threads = [threading.Thread(target=f, daemon=True) for f in (_dup, _warn)]
    for t in threads:
        t.start()
    deadline = time.time() + timeout
    for t in threads:
        t.join(max(0.0, deadline - time.time()))
    return box.get('dup'), box.get('warns') or []


def _warn_line(w, acked):
    """카드·DM 줄. 매니저가 모달 경고를 보고 [지정]을 다시 눌렀으면(acked) 계좌 불일치 =
    '자금 이동 요청'(모달 문구와 일치). 경고 미표시(조회 지연)면 중립 문구 유지."""
    if acked and w.get('kind') == 'account':
        return w['line'].replace('계좌·사업자 불일치', '자금 이동 요청', 1)
    return w['line']


def _warn_note(w, acked):
    """시트 메모 이력 줄(지정 시점 기준). 매니저 확인 여부까지 남긴다 — '잘못 들어왔다'는
    히스토리는 메모에 다 남긴다(2026-10-02 사용자 요청)."""
    note = w.get('note') or ''
    if not note:
        return ''
    if not acked:
        return f"{note} — 지정 시 경고 미표시"
    return f"{note} — 자금 이동 요청" if w.get('kind') == 'account' else note


def _notify_fund_move_bg(by_user, code, notes):
    """자금 이동 요청이 시트에 기록되면 지정한 매니저에게 [📝 결재 올리기] DM (2026-11-16).
    경고 줄('자금 이동 요청')은 매니저가 잘 안 봐서, 결재 창을 바로 열 수 있게 전자결재 봇이 보낸다."""
    if not by_user or not code or not any('자금 이동 요청' in (n or '') for n in (notes or [])):
        return

    def _run():
        try:
            from dashboard.blueprints.slack_eapproval import notify_fund_move
            notify_fund_move(by_user, code)
        except Exception as exc:
            logger.error(f"[SLACK/수금봇] 법인 간 이체 결재 안내 실패 ({code}): {exc}", exc_info=True)
    threading.Thread(target=_run, daemon=True).start()


# 금액에 따라 달라지는 경고 — (kind, 카드 줄 머리, 메모 줄 머리). 지정과 확인 사이에 공사 금액이 바뀌면
#   (예: 부가세 별도→없음) 지정 때 계산한 경고가 틀린 채 카드·시트 메모에 남았다(2026-11-23 R4272-YM
#   '입금 후에도 280,000원 남음' — 확인 때는 이미 미수금 0). 확인 때 이것만 다시 계산한다.
_AMOUNT_WARN_KINDS = (
    ('overpay', '과입금 의심', '⚠️ 과입금:'),
    ('short_final', '잔금 후 미수금 남음', '⚠️ 잔금 후 미수금:'),
    ('payer_over', '부담자 과입금 의심', '⚠️ 부담자 과입금:'),
)


def _amount_warn_kind(text, idx):
    t = (text or '').strip()
    return next((k[0] for k in _AMOUNT_WARN_KINDS if t.startswith(k[idx])), None)


def _refresh_amount_warns(project_code, stage, amount, preview, memo, warns, warn_notes,
                          extra_paid=0, records=None):
    """확인 시점 공사 금액으로 금액 경고만 다시 계산 → (warns, warn_notes).

    지정 때 있던 금액 경고만 대상: 지금도 맞으면 지금 숫자로 바꾸고, 더 이상 아니면 뺀다. 지정 때 없던
    경고는 새로 붙이지 않는다(매니저가 못 본 경고라 이력에 남길 근거가 없음). 계좌 불일치 등 다른 경고는
    그대로. 공사를 못 찾으면 손대지 않는다."""
    warns, warn_notes = list(warns or []), list(warn_notes or [])
    old_kinds = ({_amount_warn_kind(x, 1) for x in warns} | {_amount_warn_kind(x, 2) for x in warn_notes}) - {None}
    if not old_kinds:
        return warns, warn_notes
    try:
        if records is None:
            from dashboard.services.project_service import get_project_records
            records = get_project_records() or []
        code = (project_code or '').strip()
        if not any(str(r.get('프로젝트 코드') or '').strip() == code for r in records):
            return warns, warn_notes
        fresh = {w['kind']: w for w in _intake_warnings(code, amount, preview, memo, records=records,
                                                         stage=stage, extra_paid=extra_paid)
                 if w.get('kind') in old_kinds}
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 확인 시 금액 경고 재계산 실패(지정 때 경고 유지): {exc}")
        return warns, warn_notes

    def _swap(items, idx, field):
        out = []
        for x in items:
            k = _amount_warn_kind(x, idx)
            if not k:
                out.append(x)
            elif k in fresh:
                new = fresh[k].get(field) or ''
                # 메모 줄 꼬리(' — 지정 시 경고 미표시' 등)는 지정 때 그대로 유지
                tail = x.split(' — ', 1)[1] if (field == 'note' and ' — ' in x) else ''
                out.append(f"{new} — {tail}" if tail else new)
        return out

    new_warns, new_notes = _swap(warns, 1, 'line'), _swap(warn_notes, 2, 'note')
    if new_warns != warns or new_notes != warn_notes:
        logger.info(f"[SLACK/수금봇] 확인 시 금액 경고 재계산: {project_code} {stage} "
                    f"{old_kinds} → {set(fresh)}")
    return new_warns, new_notes


def _compose_warn_notes(notes, by_user, checker):
    """확인 기록 때 메모에 붙일 줄 — 지정자·확인자 이니셜 부착."""
    notes = [n for n in (notes or []) if n]
    if not notes:
        return []
    by_i = _resolve_manager_initial(by_user) if by_user else '-'
    ck = _resolve_manager_initial(checker) if checker else '-'
    return [f"{n} (지정 {by_i} · 확인 {ck})" for n in notes]


def _split_warnings_bounded(splits, preview, memo, timeout=2.0):
    """분할 행별 _intake_warnings (프로젝트 캐시 1회 로드 공유), 하드 타임아웃. 초과=무경고.
    Returns: splits 와 같은 길이의 [[warn, ...], ...]."""
    box = {}

    def _run():
        try:
            from dashboard.services.project_service import get_project_records
            recs = get_project_records() or []
            box['v'] = [_intake_warnings(
                s['project_code'], s['amount'], preview, memo, records=recs, stage=s.get('stage'),
                extra_paid=sum(int(x['amount']) for x in splits
                               if x is not s and x['project_code'] == s['project_code']))
                for s in splits]
        except Exception:
            box['v'] = None

    th = threading.Thread(target=_run, daemon=True)
    th.start()
    th.join(timeout)
    return box.get('v') or [[] for _ in splits]


_TARGET_ACCT = {'G': '글로벌 계좌 (기업은행)', 'R': '글로벌그룹 계좌 (하나은행)', 'P': '플렌트 계좌'}
_WARN_DM_SEP = '-' * 44


def _build_intake_warn_dm(items, by_user, acked, deposit=None, link=''):
    """경영지원 DM 본문 — DM 만 보고 처리할 수 있게 '무엇을 해 달라는지 + 근거'를 담는다.

    items: [(project_code, stage, amount, [warn dict(_intake_warnings 항목), ...]), ...]
    acked: 매니저가 모달 경고를 보고 [지정]을 다시 눌렀는지. deposit: 입금 문자 인식값
    {'partner', 'date_md'}.
    """
    from dashboard.services.lead_helpers import slack_esc
    who = _resolve_manager_initial(by_user) if by_user else '-'
    kinds = {w.get('kind') for it in items for w in it[3]}
    titles = []
    if 'account' in kinds:
        titles.append('자금 이동 요청' if acked else '계좌·사업자 불일치 확인')
    if 'overpay' in kinds:
        titles.append('과입금 확인')
    if 'short_final' in kinds:
        titles.append('잔금 후 미수금 확인')
    asks = []
    if 'account' in kinds:
        asks.append('법인 간 이체로 자금을 옮겨 주세요' if acked else '입금 계좌가 맞는지 확인해 주세요')
    if 'overpay' in kinds:
        asks.append('고객 확인 후 반환 여부를 판단해 주세요')
    if 'short_final' in kinds:
        asks.append('총액을 고쳐야 하는지(할인 등), 남은 돈을 더 받는지 확인해 주세요')
    lead = (f"{who} 님이 경고를 확인하고 입금을 지정했어요." if acked
            else f"{who} 님이 입금을 지정했지만, 시트 조회 지연으로 지정 화면에 경고가 표시되지 않았어요.")
    dep = deposit or {}
    # 입금자 이름은 문자에서 읽은 글 — DM mrkdwn 에 넣기 전 이스케이프 (2026-11-13 보안 점검 2차)
    dep_bits = ' · '.join(b for b in (slack_esc((dep.get('partner') or '').strip()), (dep.get('date_md') or '').strip()) if b)
    codes = '  '.join(f"`{it[0]}`" for it in items)
    lines = ["⠀", f":warning: *{' · '.join(titles)}*  {codes}",
             f"{lead} {' / '.join(asks)}.", _WARN_DM_SEP]
    for code, stage, amount, ws in items:
        ent = _ENTITY_LABEL.get(code[:1], '')
        lines.append(f"프로젝트 : {code}{f' ({ent})' if ent else ''} · {stage}")
        lines.append(f"입금 : {int(amount or 0):,}원" + (f" · {dep_bits}" if dep_bits else ''))
        for w in ws:
            if w.get('kind') == 'account':
                lines.append(f"입금된 계좌 : {w.get('acct_label', '')}")
                lines.append(f"옮길 곳 : {_TARGET_ACCT.get(w.get('ent_code', ''), '프로젝트 사업자 계좌')}")
            elif w.get('kind') == 'overpay':
                _up = int(w.get('unpaid') or 0)
                _ex = int(w.get('excess') or (int(amount or 0) - _up))
                lines.append(f"미수금보다 {_ex:,}원 더 들어옴"
                             + (f" ({w['basis']})" if w.get('basis') else f" (현재 미수금 {_up:,}원)"))
            elif w.get('kind') == 'short_final':
                lines.append(f"입금 후 미수금 : {int(w.get('left') or 0):,}원 "
                             f"(현재 미수금 {int(w.get('unpaid') or 0):,}원)")
        lines.append(_WARN_DM_SEP)
    if link:
        lines.append(f"<{link}|#입금_관리 카드 바로가기>")
    lines.append("⠀")
    return '\n'.join(lines)


def _notify_intake_warns(client, intake_id, channel, message_ts, items, by_user, acked, deposit=None):
    """이상 징후 있는 입금 지정 → 경영지원(샛별) DM. 같은 인입·같은 내용은 1회(Redis nx 7일).

    items: [(project_code, stage, amount, [warn dict, ...]), ...] — 단일 지정은 1개, 분할은 행별.
    acked: 매니저가 모달 경고를 보고 [지정]을 다시 눌렀는지(아니면 조회 지연으로 경고 미표시).
    """
    items = [it for it in items if it[3]]
    if not items:
        return
    try:
        import hashlib
        from dashboard.utils.redis_client import get_redis_client
        sig = hashlib.md5(json.dumps(items, ensure_ascii=False).encode()).hexdigest()[:12]
        if not get_redis_client().redis.set(f"intake_warn_dm:{intake_id}:{sig}", "1",
                                            nx=True, ex=60 * 60 * 24 * 7):
            return
    except Exception:
        pass
    link = ''
    try:
        if channel and message_ts:
            link = (client.chat_getPermalink(channel=channel, message_ts=message_ts) or {}).get('permalink', '')
    except Exception:
        pass
    text = _build_intake_warn_dm(items, by_user, acked, deposit=deposit, link=link)
    try:
        dm = _dm_client()
        if dm:
            for _cid in _SETTLEMENT_CHECKER_IDS:
                dm.chat_postMessage(channel=_cid, text=text)
            logger.info(f"[SLACK/수금봇] 이상 징후 지정 → 경영지원 DM ({intake_id}: "
                        f"{[(c, s) for c, s, _, _ in items]})")
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 이상 징후 DM 실패: {exc}")


# 인입 확인 동시 처리(다중 _bg 스레드)가 같은 U/V/W 셀에 겹칠 때 값·노트
# read-modify-write 를 원자화 — 락 없으면 두 스레드가 같은 old 값을 읽고 각자
# 덮어써 한 건 유실됨 (2026-08-18 G4006-MW 66,364원 유실 사고). 커밋 드물어 전역 직렬화 무해.
_INTAKE_SHEET_LOCK = threading.Lock()


# ── 인입 확인 멱등 (orphan claim 방지) ────────────────────────────────────
# 규칙: 완료마커(intake_commit:*)는 시트 커밋이 '성공한 뒤'에만 세운다. 커밋 前엔
# 짧은 TTL 락(intake_lock:*)만 잡아 동시·재전달(슬랙 재시도·더블클릭)을 막는다.
# 커밋이 중간에 끊겨도(시트 timeout·서버 재시작) 락이 스스로 만료돼 재시도가 열린다.
# (기존엔 커밋 前 영구TTL 마커를 세워, 커밋 유실 시 재기록이 영구 차단됐다
#  — 2026-08-26 G3742-JW 프레임플러스 미기록 사고.)
_INTAKE_LOCK_TTL = 120      # 커밋 진행중 락 (초). 커밋이 이보다 오래 걸리면 안 됨(시트 timeout 60s).
_INTAKE_DONE_TTL = 86400    # 완료마커 (초). 하루 내 재전달만 막으면 충분.


def _intake_key_pair(intake_id, project_code, stage):
    return (f"intake_commit:{intake_id}:{project_code}:{stage}",
            f"intake_lock:{intake_id}:{project_code}:{stage}")


def _intake_acquire(rc, intake_id, project_code, stage, lock_ttl=_INTAKE_LOCK_TTL):
    """멱등 획득. 반환: 'done'(이미 기록됨) · 'busy'(다른 확인 처리중) · 'go'(진행).

    rc=None(레디스 불가) 또는 예외 시 'go' — 기존 동작 유지(차단 안 함).
    """
    if rc is None:
        return 'go'
    done_key, lock_key = _intake_key_pair(intake_id, project_code, stage)
    try:
        if rc.get(done_key):
            return 'done'
        if not rc.set(lock_key, "1", nx=True, ex=lock_ttl):
            return 'busy'
        return 'go'
    except Exception:
        return 'go'


def _intake_mark_done(rc, intake_id, project_code, stage, done_ttl=_INTAKE_DONE_TTL):
    """커밋 성공 후: 완료마커를 세우고 진행 락을 해제한다."""
    if rc is None:
        return
    done_key, lock_key = _intake_key_pair(intake_id, project_code, stage)
    try:
        rc.set(done_key, "1", ex=done_ttl)
        rc.delete(lock_key)
    except Exception:
        pass


def _intake_release(rc, intake_id, project_code, stage):
    """커밋 실패 후: 완료마커는 세우지 않고 락만 해제한다 → 즉시 재시도 허용."""
    if rc is None:
        return
    _, lock_key = _intake_key_pair(intake_id, project_code, stage)
    try:
        rc.delete(lock_key)
    except Exception:
        pass


def _row_snapshot(manager, sheet_id, sheet_name, row):
    """행 값 한 번 읽기 {레터: 값} — 매니저가 지원 안 하거나 실패하면 None(칸별 조회로 폴백).

    수금 인입·반환 기록이 같은 행 칸 10여 개를 칸마다 읽어 6~8초 걸리던 것 줄이기 (2026-10-15)."""
    fn = getattr(manager, 'get_row_map', None)
    if not callable(fn):
        return None
    try:
        snap = fn(sheet_id, sheet_name, row)
    except Exception:
        return None
    return snap if isinstance(snap, dict) else None


def _split_rec_from_row(get_val, f2l) -> dict:
    """행 값 조회 함수(레터 → 값)로 나눠 내는 공사 판단용 레코드 — 단계 금액·계산서 칸·부담자 칸·총액 2."""
    from dashboard.services.payer_split import PAYER_FIELD, STAGES
    rec = {}
    fields = ['총액 2'] + [f for s in STAGES for f in (s, f'{s} 계산서', PAYER_FIELD[s])]
    for fld in fields:
        col = f2l.get(fld)
        if col:
            rec[fld] = get_val(col)
    return rec


def _split_y_summary_for(rec, invoice_memo) -> str:
    """나눠 내는 공사 계산서 요약(Y) — 사람별 상태(payer_split.split_y_summary). billStatus.js 미러."""
    from dashboard.services.payer_split import payer_bill_states, split_y_summary
    return split_y_summary(payer_bill_states(rec, _active_invoice_lines(invoice_memo or '')))


def _is_card_settlement_memo(memo_text) -> bool:
    """입금 문자 입금자가 카드 정산(ITG 가맹점 승인번호 확정 또는 카드사+승인번호 패턴)인지.

    승인번호형 정규식(_CARD_PARTNER_RE)은 상호 오탐 위험이 있어 쓰지 않는다.
    수수료 보정(_card_settlement_target)과 잔금 후 미수금 경고(_intake_warnings)가 같은 기준을 쓴다.
    """
    try:
        from dashboard.services.payment_sync import _is_itg_card_deposit, _CARD_BRAND_RE
        from dashboard.services.sms_intake import parse_preview
        partner = ((parse_preview(memo_text or '') or {}).get('partner') or '').strip()
        return bool(_is_itg_card_deposit(partner) or _CARD_BRAND_RE.search(partner))
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 카드 정산 판별 실패(무시): {exc}")
        return False


def _card_settlement_target(manager, sheet_id, sheet_name, row, col, old_num, deposit, memo_text,
                            snap=None, payer_amount=None):
    """카드 결제 자동 수수료 보정 — 이 단계 셀에 기록할 '목표값'을 돌려준다(아니면 None).

    카드 결제는 통장에 '순입금'(카드사 수수료 뗀 금액)만 들어오는데, 프로젝트 지정 시
    그 순입금을 그대로 기록하면 실결제(고객 카드 청구액=계약잔액)와의 차이만큼 미수금이
    남고 수수료도 계산 안 된다(2026-09-01 G3954-TH). 그래서 **순입금이 계약잔액보다
    카드수수료 수준(≤4%)만큼 작으면**, 이 단계값을 순입금 대신 '계약잔액(=실결제)'으로
    잡아 미수금 0 + 카드에 수수료 자동 표시(순입금 원문은 노트에 유지).

    카드 판별은 **메모 입금자(승인번호 패턴)** 기준 — Y열에 의존하지 않아 매니저가
    Y='카드결제'로 안 바꾸고 지정해도 동작한다. 4% 게이트가 일반 부분입금 오탐을 막는다.
    payer_amount: 나눠 내는 공사면 이 칸 부담자의 부담액 — 계약 잔액 대신 '그 사람 남은 돈' 기준
      (다른 사람이 아직 덜 냈으면 공사 잔액이 커서 보정이 영영 안 걸리던 문제, 2026-10-20).
    """
    try:
        if not _is_card_settlement_memo(memo_text):
            return None

        def _num(c):
            v = (snap.get(c, '') if snap is not None
                 else manager.get_cell_value(sheet_id, sheet_name, f'{c}{row}'))
            try:
                return int(float(v)) if str(v).strip() not in ('', 'None') else 0
            except (ValueError, TypeError):
                return 0
        if payer_amount:
            outstanding = int(payer_amount) - old_num      # 이 사람이 아직 낼 돈
        else:
            from dashboard.utils.google_sheets import main_field_to_letter
            _f2l = main_field_to_letter()                  # 열 글자는 헤더 지도에서 (2026-10-22)
            total_t = _num(_f2l['총액 2'])
            if total_t <= 0:
                return None
            paid_others = sum(_num(_f2l[s]) for s in ('계약금', '중도금', '잔금') if _f2l[s] != col)
            outstanding = total_t - paid_others - old_num   # 이 결제가 커버할 계약 잔액
        if outstanding <= 0:
            return None
        gap = outstanding - int(deposit)
        if 0 < gap <= round(outstanding * 0.04):        # 순입금이 계약잔액보다 ≤4% 작다 = 수수료 흡수
            return old_num + outstanding                 # 단계값 = 실결제(계약잔액) → 미수금 0
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 카드 수수료 보정 판단 실패(무시): {exc}")
    return None


CARD_GROSS_MAX_RATIO = 1.06   # 실결제 ≤ 순입금 × 1.06 (카드 수수료는 3% 안팎 — 오타로 0을 더 붙이는 것 방지)


def _card_gross_check(project_code, stage, deposit, gross_raw, memo_text):
    """수금 지정 창의 '카드 실결제 금액' 확인 (2026-11-25 G4160-JW).

    카드 정산 입금은 통장에 수수료 뗀 순입금만 들어온다. 남은 돈을 다 내는 결제면 기록 때
    _card_settlement_target 이 실결제로 맞추지만, 나눠 내는 공사 차수·계약금 같은 중간 결제는
    맞출 기준이 없어 순입금이 그대로 칸에 들어가 미수금이 수수료만큼 남았다. 그래서 그런 결제는
    지정할 때 실결제를 꼭 받는다. Returns (gross 또는 None, 오류 문구 또는 None).
    """
    digits = re.sub(r'[^\d]', '', gross_raw or '')
    if digits:
        gross = int(digits)
        if gross < deposit:
            return None, f"실결제는 통장에 들어온 {deposit:,}원보다 작을 수 없어요(수수료를 빼기 전 금액)."
        if gross > deposit * CARD_GROSS_MAX_RATIO:
            return None, (f"통장 입금 {deposit:,}원보다 {gross - deposit:,}원 많아요. "
                          "카드 수수료보다 큰 차이라 금액을 다시 확인해 주세요.")
        return gross, None
    if not deposit or not _is_card_settlement_memo(memo_text):
        return None, None
    try:
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == project_code), None)
        if not rec:
            return None, None

        def _n(v):
            try:
                return int(float(str(v).replace(',', '') or 0))
            except (TypeError, ValueError):
                return 0
        from dashboard.services.payer_split import stage_payers
        payer = stage_payers(rec).get(stage)
        if payer:
            outstanding = int(payer.get('remaining') or 0)            # 이 사람이 아직 낼 돈
        else:
            outstanding = _n(rec.get('총액 2')) - sum(_n(rec.get(s)) for s in ('계약금', '중도금', '잔금'))
        gap = outstanding - int(deposit)
        if 0 < gap <= round(outstanding * 0.04):
            return None, None                                          # 기록 때 자동으로 실결제로 맞춤
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 카드 실결제 확인 실패(무시): {exc}")
        return None, None
    return None, ("카드 결제 입금이에요. 이번 결제로 남은 돈이 다 끝나지 않아 수수료를 자동으로 맞출 수 없어요. "
                  "카드로 결제한 금액(수수료 빼기 전)을 적어 주세요.")


def _cardpay_gross_hint(project_code, deposit):
    """전자결재 '카드결제 요청'(결제 요청 금액 = 원 매출 + 수수료)에서 이 카드 입금의 실결제 후보 (2026-11-25).

    매니저가 실결제를 따로 찾아 적지 않게 수금 지정 창의 '카드 실결제' 칸을 미리 채운다. 순입금 이상·
    ×1.06 이하인 요청만 후보. 금액이 하나로 정해지면 (그 금액, 안내), 여럿이면 (None, 후보 안내), 없으면 (None, '').
    """
    if not project_code or not deposit:
        return None, ''
    try:
        from dashboard.services import e_approval as ea
        from dashboard.services.e_approval_forms import FORM_CARDPAY
        reqs = [r for r in ea.find_by_project(FORM_CARDPAY, project_code)
                if deposit <= int(r.get('amount') or 0) <= deposit * CARD_GROSS_MAX_RATIO]
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 카드결제 요청 조회 실패(무시): {exc}")
        return None, ''
    if not reqs:
        return None, ''
    names = ', '.join(f"#{r['id']} {int(r['amount']):,}원" for r in reqs[:4])
    amounts = {int(r['amount']) for r in reqs}
    if len(amounts) == 1:
        return amounts.pop(), f"전자결재 카드결제 요청({names}) 금액으로 미리 채웠어요. 다르면 고쳐 주세요."
    return None, f"전자결재 카드결제 요청: {names} — 이 입금에 맞는 금액을 적어 주세요."


def _collection_settlement_target(memo_text, deposit, old_num):
    """추심(신용정보) 순입금이면 단계값 목표 = old_num + 실추심(gross). 아니면 None.

    입금자가 '{업체}/...'(예 '고려/디자인TOV') 면 미수금을 **실추심(gross)** 만큼 줄인다
    (Ⓐ 회계, 2026-09-03 대표 결정) — 채무자가 낸 돈 기준. 수수료는 노트/카드 표시.
    카드 결제와 배타적(추심 입금자엔 숫자 승인번호 없음).
    """
    try:
        from dashboard.services.payment_sync import _collection_gross_fee
        from dashboard.services.sms_intake import parse_preview
        partner = ((parse_preview(memo_text or '') or {}).get('partner') or '').strip()
        r = _collection_gross_fee(partner, int(deposit))
        if r:
            return old_num + r[0]   # 단계값 = 실추심(gross) → 미수금 실추심만큼 감소
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 추심 수수료 보정 판단 실패(무시): {exc}")
    return None


def _ledger_designate(intake_id, project_code, stage, amount=None):
    """입출금 장부(11-26)의 그 입금 줄에 공사 코드·적요 — 실패해도 확인 흐름은 그대로."""
    try:
        from dashboard.services import bank_ledger
        bank_ledger.designate(intake_id, project_code, stage, amount)
    except Exception as exc:
        logger.error(f"[SLACK/수금봇] 입출금 장부 지정 반영 실패: {exc}", exc_info=True)


def _commit_intake_to_sheet(project_code, stage, amount, memo_text, slack_user_id, note_extra=None,
                            refund=False, acct_text=None, installment='', card_gross=0):
    """프로젝트 행 조회 → U/V/W 셀에 금액 값(기존값+합산)과 메모(append) 기록.

    카드 발송 트리거 조건이 '해당 stage 셀 값 > 0' 이므로 값과 노트를 둘 다 쓴다
    (SB 수동 흐름과 동일). 카드 갱신은 호출자(확인 핸들러)가 담당.
    note_extra: 이 입금 블록 바로 아래 붙일 이력 줄('⚠' 시작 — 계좌 불일치·과입금, 수금 파서 무시).
    installment: 나눠 내는 공사의 차수(계약금·중도금·잔금·일시불) — 입금 블록 안 '◇ 차수 …' 줄(파서 무시).
      stage 는 이미 사람 칸(resolve_deposit_column 결과). 계산서 칸·Y·카드 수수료 보정도 사람 기준(2026-10-20).
    acct_text: 입금 계좌 판정용 원문 — 분할 노트엔 계좌번호가 없어 원 입금 문자를 넘긴다.
    card_gross: 지정 때 받은 카드 실결제(수수료 빼기 전). 있으면 자동 보정 대신 이 값으로 칸을 채우고
      노트에 실결제·수수료 두 줄(2026-11-25 G4160-JW — 중간 카드 결제는 자동 보정 기준이 없음).
    refund=True: 반환(출금) 기록 — amount 는 음수, memo_text 는 출금 문자. 같은 단계 메모에 출금
      블록 append + 값 = 순액(과입금 반환 규칙). 카드·추심 보정·계산서 자동채움 생략, 전액 반환
      (순액 0)이면 그 단계 계산서 '-' (발행된 계산서는 건드리지 않음). (2026-10-08 R4163-TH)
    Returns: (ok: bool, old_num: int, new_num: int, err: str)
    """
    from dashboard.services.lead_service import get_sheets_manager
    from dashboard.utils.google_sheets import main_field_to_letter

    col = main_field_to_letter().get(stage) if stage in ('계약금', '중도금', '잔금') else None
    if not col:
        return False, 0, 0, f"알 수 없는 단계 {stage}"
    sheet_id = os.getenv('GOOGLE_SHEET_ID', '').strip()
    sheet_name = os.getenv('GOOGLE_SHEET_NAME', '').strip()
    if not sheet_id or not sheet_name:
        return False, 0, 0, "시트 설정 오류(GOOGLE_SHEET_ID/NAME)"

    manager = get_sheets_manager()
    row = manager.find_row_by_project_code(sheet_id, project_code, f"{sheet_name}!A:A")
    if not row:
        return False, 0, 0, f"{project_code} 행을 시트에서 못 찾음"

    cell = f"{col}{row}"
    # 같은 셀 read-modify-write 를 락으로 원자화 — 동시 확인 시 값·노트 유실 방지
    with _INTAKE_SHEET_LOCK:
        # ⚠️ 쓰기 순서 = 노트 먼저, 값 나중. payment_sync 폴러 발송 트리거가 '값 > 0'
        #    이라, 값을 노트보다 먼저 쓰면 커밋 내부 값·노트 쓰기 사이 수 초 갭(시트 API
        #    지연)에 폴러가 끼어 '값 있고 노트 없는' 상태를 읽고 baseline만 올린 뒤 카드를
        #    영영 안 보내는 레이스가 난다 (2026-08-19 R3916-TH 잔금 카드 유실).
        #    노트를 먼저 확정하면 값이 보이는 순간엔 노트가 이미 있어 폴러가 정상 발송한다.
        # 값 선독 — 카드 자동보정 판단 + 노트 주석에 필요 (기록 순서는 노트→값 유지)
        #   행을 한 번에 읽어 아래 계산서 칸 판단까지 재사용 (칸별 조회 6~8초 → 1회, 2026-10-15).
        #   우리가 쓰는 칸(금액·계산서 칸)은 쓴 뒤 스냅샷에도 반영. 덮어쓰기 직전 재확인만 실시간 조회.
        _snap = _row_snapshot(manager, sheet_id, sheet_name, row)

        def _rv(letter):
            if _snap is not None:
                return _snap.get(letter, '')
            return manager.get_cell_value(sheet_id, sheet_name, f"{letter}{row}")

        old_val_raw = _rv(col)
        try:
            old_num = int(float(old_val_raw)) if str(old_val_raw).strip() not in ('', 'None') else 0
        except (ValueError, TypeError):
            old_num = 0
        # 나눠 내는 공사(칸 = 사람) 판단 — 부담자 칸(AL·AM·AN)은 같은 행 스냅샷에 있음
        _payers = {}
        try:
            from dashboard.services.payer_split import stage_payers as _stage_payers
            _f2l0 = manager.get_field_to_letter()
            _payers = _stage_payers(_split_rec_from_row(_rv, _f2l0))
        except Exception as _pexc:
            logger.warning(f"[SLACK/수금봇] 부담자 판단 실패(일반 공사로 처리): {_pexc}")
        _my_payer = _payers.get(stage)
        # 정산 자동 수수료 보정 — 순입금 대신 실결제(카드)·실추심(추심) 기록. 배타적.
        if card_gross and not refund and int(card_gross) > int(amount):
            _card_target = old_num + int(card_gross)      # 사람이 적은 실결제가 자동 판단보다 정확
        else:
            _card_target = (None if refund else _card_settlement_target(
                manager, sheet_id, sheet_name, row, col, old_num, int(amount), memo_text, snap=_snap,
                payer_amount=(_my_payer or {}).get('amount')))
        _coll_target = (_collection_settlement_target(memo_text, int(amount), old_num)
                        if (_card_target is None and not refund) else None)

        # 1) 메모(노트) 먼저 — 기존 있으면 append (분납 대비).
        #    시트 노트엔 '[Web발신]' 머리말 제외 (카드엔 유지 — SB 수동 노트 관행 일치)
        from dashboard.services.sms_intake import strip_web_header
        from dashboard.services.payment_sync import _ensure_note_year
        memo_sheet = strip_web_header(memo_text)
        # 근본책(2026-09-10): 저장 시점에 연도를 박아둠 — 날짜에 연도 없으면 당해년도 붙임.
        #   이후 카드 표시 때 연도 추측 불필요(다년 분납도 각 건 기록 당시 연도로 확정).
        #   이미 연도 있으면(은행 SMS 풀날짜)·분할 노트면 no-op.
        memo_sheet = _ensure_note_year(memo_sheet)
        # 셀 값(실결제/실추심)과 노트(순입금)의 차이를 노트에 명시 — 시트에서 봐도 자명하게.
        # '입금' 키워드 없는 주석 줄이라 금액 파서(순입금)엔 영향 없음.
        if _card_target is not None:
            _real = _card_target - old_num           # 실결제(고객 카드 청구=계약잔액)
            memo_sheet = f"{memo_sheet.rstrip()}\n카드 실결제 {_real:,}원\n수수료 {_real - int(amount):,}원"
        elif _coll_target is not None:
            _real = _coll_target - old_num           # 실추심(채무자가 낸 총액)
            memo_sheet = f"{memo_sheet.rstrip()}\n실추심 {_real:,}원\n수수료 {_real - int(amount):,}원"
        # 나눠 내는 공사의 차수 — 이 입금 블록 안 '◇ 차수 중도금' (파서·특이사항 제외 기호)
        if installment and not refund:
            from dashboard.services.payer_split import installment_line as _inst_line
            _il = _inst_line(installment)
            if _il:
                memo_sheet = memo_sheet.rstrip() + "\n" + _il
        # 이상징후 이력(계좌·사업자 불일치·과입금) — 이 입금 블록 바로 아래. '⚠' 줄은 파서 제외.
        if note_extra:
            memo_sheet = memo_sheet.rstrip() + "\n" + "\n".join(note_extra)
        # 메모를 못 읽으면 쓰지 않는다 — 빈 메모로 보고 새 블록만 쓰면 이전 입금·반환·자금 이동 줄이 사라짐.
        #   메모 쓰기가 실패해도 값을 쓰지 않는다 — 값만 있고 누가 낸 돈인지 없는 칸이 되고, 카드는 '확인 완료'로
        #   닫혀 원문이 사라졌다. 둘 다 실패로 돌려 카드를 대기로 되돌림(재클릭 재시도). (2026-11-16 점검 위험 2·9)
        from dashboard.utils.google_sheets import NoteReadError, read_note_for_append
        try:
            old_note = read_note_for_append(manager, sheet_id, sheet_name, cell).rstrip()
        except NoteReadError as exc:
            logger.error(f"[SLACK/수금봇] 셀 메모를 읽지 못해 기록 중단: {project_code} {stage} {cell} — {exc}")
            return False, old_num, old_num, "시트 메모를 읽지 못해 아무것도 기록하지 않았어요. 잠시 뒤 다시 눌러 주세요."
        new_note = f"{old_note}\n\n{memo_sheet.strip()}" if old_note else memo_sheet.strip()
        if not manager.update_cell_note(sheet_id, sheet_name, cell, new_note):
            # 응답만 실패하고 실제로는 써졌을 수 있다 — 다시 읽어 이번 블록이 있으면 이어서 진행
            try:
                _back = read_note_for_append(manager, sheet_id, sheet_name, cell)
            except NoteReadError:
                _back = ''
            if memo_sheet.strip() not in _back:
                logger.error(f"[SLACK/수금봇] 셀 메모 기록 실패 — 값도 기록 안 함: {project_code} {stage} {cell}")
                return False, old_num, old_num, "시트 메모 기록에 실패해 금액도 기록하지 않았어요. 잠시 뒤 다시 눌러 주세요."
            logger.warning(f"[SLACK/수금봇] 셀 메모 쓰기 응답은 실패였지만 기록 확인됨: {cell}")

        # 2) 금액 값 나중 — 기존 값에 합산 (트리거 조건: 값 > 0). 노트 확정 뒤 마지막에 기록.
        new_num = old_num + int(amount)
        _tgt = _card_target if _card_target is not None else _coll_target
        if _tgt is not None and _tgt != new_num:
            _kind = '카드 실결제' if _card_target is not None else '추심 실추심'
            logger.info(f"[SLACK/수금봇] 정산 자동보정({_kind}): {project_code} {stage} "
                        f"순입금 {amount:,} → {_tgt - old_num:,}원 기록")
            new_num = _tgt
        if not manager.update_cell_value(sheet_id, sheet_name, cell, new_num):
            return False, old_num, new_num, "금액 기록 실패"
        if _snap is not None:
            _snap[col] = new_num

        # 3) Y(계산서) 요약 재계산 — 입금이 계산서 상태에 반영되게(예: 계약금 입금→'계약금 - 미발행').
        #    3열 토큰 + U/V/W 금액으로 _bill_y_summary. update_cell_value=values.update라 Y 노트 보존.
        try:
            f2l = manager.get_field_to_letter()
            _scol = {s: f2l.get(f'{s} 계산서') for s in _BILL_STAGES}
            _acol = {s: f2l.get(s) for s in _BILL_STAGES}
            _ycol = f2l.get('계산서')
            if _ycol and all(_scol.values()) and all(_acol.values()):
                # 3a) 이번 입금 단계 계산서 칸이 비어 있으면 결제방법대로 자동 채움 (빈칸 방지).
                #     계좌→미발행(계산서 필요, 나중에 발행 시 _mark_invoice가 '발행'으로 갱신),
                #     카드→카드, 현금·농협 N통장→N입금(계산서 불필요). 이미 값 있으면 안 건드림.
                #     N통장은 계좌번호로 판정 — 시트 실적 농협 통장 입금 계산서 칸 97% 'N입금'
                #     (2026-10-15). '농협' 글자로 보면 하나·기업 입금의 입금자명('수원원예농협')에 걸림.
                #     단, '-'가 통합발행 covered(같은 행에 실제 '발행' 존재)면 덮지 않는다.
                #     (통합 선발행 후 입금이 들어와도 covered '-'를 '미발행'으로 되돌리지 않게 — 발행완료 보호)
                _cur_stage_cell = str(_rv(_scol[stage]) or '').strip()
                _row_has_issued = any(
                    _bill_norm_token(_rv(_scol[s]) or '') == '발행' for s in _BILL_STAGES)
                if refund:
                    # 전액 반환(순액 0) → 그 단계 계산서 '-' (과입금 반환 규칙). 발행된 계산서는 유지
                    #   — 취소·수정발행은 사람이 판단 (호출부가 안내).
                    if new_num == 0 and _bill_norm_token(_cur_stage_cell) != '발행' and _cur_stage_cell != '-':
                        manager.update_cell_value(sheet_id, sheet_name, f"{_scol[stage]}{row}", '-')
                        if _snap is not None:
                            _snap[_scol[stage]] = '-'
                        logger.info(f"[SLACK/수금봇] 반환으로 계산서 3열 정리: {project_code} {stage} "
                                    f"{_cur_stage_cell!r}→'-'")
                # 나눠 내는 공사는 칸마다 다른 사람 → 다른 칸의 '발행'은 이 사람 계산서가 아님.
                #   '-'를 통합 발행 포함(covered)으로 보지 않고 항상 결제 방식대로 채운다(2026-10-20
                #   G4146 중도금 7,371,100원 입금인데 칸이 '-'로 남아 미발행이 숨은 사고).
                elif _cur_stage_cell == '' or (_cur_stage_cell == '-' and (_payers or not _row_has_issued)):
                    _is_card = False
                    try:
                        from dashboard.services.payment_sync import _is_itg_card_deposit, _CARD_BRAND_RE
                        from dashboard.services.sms_intake import parse_preview
                        _ptn = ((parse_preview(memo_text or '') or {}).get('partner') or '').strip()
                        _is_card = _is_itg_card_deposit(_ptn) or bool(_CARD_BRAND_RE.search(_ptn))
                    except Exception:
                        pass
                    _is_n_acct = False
                    try:
                        from dashboard.services.itg_accounts import match_account
                        _ac = match_account(memo_text or '') or match_account(acct_text or '')
                        _is_n_acct = bool(_ac and _ac.code == 'N')
                    except Exception:
                        pass
                    _fill = ('카드' if _is_card else
                             'N입금' if ('현금' in (memo_text or '') or _is_n_acct) else '미발행')
                    # 나눠 내는 공사: 그 칸 부담자의 결제 방식이 현금(계산서 없음)·카드면 그대로 따름
                    #   — 계산서 없이 현금으로 내는 부담자가 기업·하나 통장으로 보내도 '미발행' 경고가 안 뜨게
                    #   (2026-10-19 오남프라자 301호 등).
                    try:
                        _pcol = f2l.get(f'{stage} 부담자')
                        if _pcol and not _is_card:
                            from dashboard.services.payer_split import parse_payer_cell
                            _payer = parse_payer_cell(_rv(_pcol))
                            if _payer and _payer['method'] == '현금':
                                _fill = 'N입금'
                            elif _payer and _payer['method'] == '카드':
                                _fill = '카드'
                    except Exception:
                        pass
                    # 쓰기 직전 재확인 — 위 판정~여기(수 초) 사이 PM 저장이 이 칸을 채웠으면 덮지 않는다
                    #   (2026-09-30 G4139-MJ: SB가 PM에서 지정한 'N입금'을 옛 판정 '미발행'으로 덮음).
                    _recheck = str(manager.get_cell_value(sheet_id, sheet_name, f"{_scol[stage]}{row}") or '').strip()
                    if _recheck == _cur_stage_cell:
                        manager.update_cell_value(sheet_id, sheet_name, f"{_scol[stage]}{row}", _fill)
                        if _snap is not None:
                            _snap[_scol[stage]] = _fill
                        logger.info(f"[SLACK/수금봇] 계산서 3열 자동채움: {project_code} {stage}={_fill}")
                    else:
                        if _snap is not None:
                            _snap[_scol[stage]] = _recheck
                        logger.info(f"[SLACK/수금봇] 계산서 3열 자동채움 생략(방금 변경됨): "
                                    f"{project_code} {stage} {_cur_stage_cell!r}→{_recheck!r}")
                _tok = {s: (_rv(_scol[s]) or '') for s in _BILL_STAGES}
                _amt = {s: (new_num if s == stage else _bill_to_num(_rv(_acol[s])))
                        for s in _BILL_STAGES}
                # 수금완료 판정: 미수금≈0(총액2>0·입금>0) 또는 수금확인 체크
                _t2c = f2l.get('총액 2'); _ckc = f2l.get('수금 확인')
                _t2 = _bill_to_num(_rv(_t2c)) if _t2c else 0
                _paid = sum(_amt.values())
                _coll = ((_t2 > 0 and _paid > 0 and abs(_t2 - _paid) < 1)
                         or _bill_is_collected(_rv(_ckc) if _ckc else ''))
                if _payers:
                    # 나눠 내는 공사 — 사람별 계산서 상태로 요약(앵커·covered·전체완료 규칙 없음)
                    _srec = _split_rec_from_row(_rv, f2l)
                    _srec.update({s: _amt[s] for s in _BILL_STAGES})
                    _srec.update({f'{s} 계산서': _tok[s] for s in _BILL_STAGES})
                    _ymemo = manager.get_cell_note(sheet_id, sheet_name, f"{_ycol}{row}") or ''
                    _new_y = _split_y_summary_for(_srec, _ymemo)
                else:
                    _new_y = _bill_y_summary(_tok, _amt, _coll)
                _old_y = (_rv(_ycol) or '').strip()
                if _new_y != _old_y:
                    manager.update_cell_value(sheet_id, sheet_name, f"{_ycol}{row}", _new_y)
                    logger.info(f"[SLACK/수금봇] Y 재계산: {project_code} {_old_y!r} → {_new_y!r}")
                    # 리컨사일러 오탐 방지: 입금이 유발한 계산서 앵커 이동(예: '계약금 - 미발행'
                    #   → '잔금 - 미발행')은 실제 발행 이벤트가 아니고 그 입금은 이미 #수금_관리가
                    #   담당한다. 공사확정 카드 스냅샷의 계산서 필드를 이 값으로 맞춰 리컨사일러가
                    #   이를 '시트 직접수정'으로 오표기·중복 발송하지 않게 한다. (진짜 발행완료 변화는
                    #   이후 PM/계산서 자동기록이 정상 발송.) 스냅샷 있을 때만 — 없으면 리컨사일러
                    #   첫 감지가 조용히 베이스라인하므로 손댈 필요 없음.
                    try:
                        from dashboard.utils.redis_client import get_redis_client as _grc_snap
                        _rc_snap = _grc_snap().redis
                        _snap_key = f'card_field_snap:{project_code}'
                        if _rc_snap.exists(_snap_key):
                            _rc_snap.hset(_snap_key, '계산서', _new_y)
                    except Exception:
                        pass
        except Exception as _yexc:
            logger.warning(f"[SLACK/수금봇] Y 재계산 실패(무시, 값·노트는 기록됨): {_yexc}")

    try:
        from dashboard.utils.cache_invalidation import smart_invalidate
        smart_invalidate(f"cell_notes_{sheet_id}")
    except Exception:
        pass

    try:
        from dashboard.utils.user_database import get_audit_repository
        get_audit_repository().log_action(
            user_email=f"slack:{slack_user_id}",
            action='SMS_INTAKE_REFUND' if refund else 'SMS_INTAKE_PAYMENT',
            details=(f"{'반환(출금) 기록' if refund else '수금 SMS 인입 확인기록'} → {project_code} {stage} "
                     f"{amount:+,}원 (값 {old_num:,}→{new_num:,})"),
            project_code=project_code,
            field_name=f"{stage}_수금",
            old_value=f"{old_num:,}",
            new_value=f"{new_num:,} ({amount:+,})",
            ip_address=None,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/수금봇] 감사 로그 실패: {exc}")

    logger.info(f"[SLACK/수금봇] {'반환 기록' if refund else '수금 인입 기록'}: {project_code} {stage} "
                f"{amount:+,}원 값 {old_num:,}→{new_num:,} ({cell}) by {slack_user_id}")
    return True, old_num, new_num, ""


def _resolve_manager_initial(uid: str) -> str:
    """Slack user_id → 영문 이니셜 (이메일 prefix 대문자, 예: sb@ → 'SB'). Redis 1h 캐시.

    지정/확인 표기를 멘션(한글 표시이름) 대신 영문 이니셜로 — 시스템 다른 곳과 통일 + 핑 없음.
    이메일 실패 시 한글 이름 fallback, 그것도 없으면 원 uid.
    """
    if not uid:
        return ''
    rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        cached = rc.get(f'slack_initial:{uid}')
        if cached is not None:
            return cached
    except Exception:
        pass
    initial = ''
    try:
        cli = _slack_app.client if _slack_app else None
        if cli:
            resp = cli.users_info(user=uid)
            email = (((resp.get('user') or {}).get('profile') or {}).get('email') or '').strip().lower()
            if '@' in email:
                initial = email.split('@', 1)[0].upper()
    except Exception:
        pass
    if not initial:
        initial = _resolve_intake_manager_name(uid) or uid
    try:
        if rc is not None:
            rc.set(f'slack_initial:{uid}', initial, ex=3600)
    except Exception:
        pass
    return initial


def _card_gross_line(card_gross, amount) -> str:
    """지정 때 받은 카드 실결제 → 카드에 보일 한 줄 (없으면 '')."""
    if not card_gross or not amount:
        return ''
    return f"💳 카드 실결제 {int(card_gross):,}원 · 수수료 {int(card_gross) - int(amount):,}원 (칸에는 실결제로 기록)"


def _build_intake_pending_blocks(intake_id, project_code, stage, amount, memo, by_user, warns=None,
                                 who='', installment='', card_gross=0):
    """지정 완료 → 경영지원 확인 대기 카드. 활성 카드와 동일 구조(한 섹션·전부 '>' 인용·구분선).
    warns: 이상 징후 줄(_intake_warnings 'line') — 계좌·사업자 불일치·과입금.
    who/installment: 나눠 내는 공사의 사람·차수(_stage_display).
    card_gross: 지정 때 받은 카드 실결제(수수료 빼기 전)."""
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    amt = f"{amount:,}원" if amount else '—'
    _by = _resolve_manager_initial(by_user)
    lines = [
        "⠀",
        ">🕓 *확인 대기 — 경영지원 확인 후 기록*",
        f">*{project_code}*  ·  *{_stage_display(stage, who, installment)}*  ·  *{amt}*   ·   지정 {_by}",
    ]
    if _card_gross_line(card_gross, amount):
        lines.append(f">{_card_gross_line(card_gross, amount)}")
    if not amount:
        lines.append(">:warning: 금액 자동인식 실패 — 확인 전 스레드로 금액 확인 필요")
    lines += [f">:warning: *{w}*" for w in (warns or [])]
    lines += [f">{INTAKE_SEP}", *quoted_body(memo), f">{INTAKE_SEP}"]
    return [
        {"type": "section", "text": {"type": "mrkdwn", "text": '\n'.join(lines)}},
        {"type": "actions", "elements": [
            {"type": "button", "text": {"type": "plain_text", "text": "✅ 확인 후 기록"},
             "style": "primary", "action_id": "payment_intake_confirm", "value": intake_id},
            {"type": "button", "text": {"type": "plain_text", "text": "✏️ 재지정"},
             "action_id": "payment_intake_redesignate", "value": intake_id},
        ]},
    ]


def _build_intake_done_blocks(project_code, stage, amount, memo_text, by_user, confirmed_by, warns=None,
                              payer_who='', installment='', card_gross=0):
    """확인 완료 카드 — 활성·대기와 동일 구조(한 섹션·전부 '>' 인용·구분선), 버튼 없음.
    warns: 지정 때 이상 징후 — 완료 후에도 이력으로 남김.
    payer_who/installment: 나눠 내는 공사의 사람·차수(_stage_display).
    card_gross: 지정 때 받은 카드 실결제(수수료 빼기 전)."""
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    _conf = _resolve_manager_initial(confirmed_by)
    who = (f"지정 {_resolve_manager_initial(by_user)} · 확인 {_conf}" if by_user
           else f"확인 {_conf}")
    lines = [
        "⠀",
        f">✅ *확인 완료 - {_stage_display(stage, payer_who, installment)}*  `{project_code}`",
        f">금액 : {amount:,}원",
        *([f">{_card_gross_line(card_gross, amount)}"] if _card_gross_line(card_gross, amount) else []),
        f">처리 : {who}",
        *[f">:warning: {w}" for w in (warns or [])],
        f">{INTAKE_SEP}",
        *quoted_body(memo_text),
        f">{INTAKE_SEP}",
    ]
    return [
        {"type": "section", "text": {"type": "mrkdwn", "text": '\n'.join(lines)}},
    ]


def _build_intake_processing_blocks(headline: str, memo_text: str = "") -> list:
    """확인 처리 중(시트 커밋 진행) 카드 — 버튼 없이 '⏳ 확인 처리 중…'만.

    확인 클릭 직후 즉시 이 상태로 바꿔 버튼을 없애면(재클릭 원천 차단) '다른 확인
    처리 중' ephemeral이 거의 안 뜬다. 커밋 성공→완료 카드, 실패→대기 카드로 복원.
    """
    from dashboard.services.sms_intake import INTAKE_SEP, quoted_body
    lines = ["⠀", f">⏳ *확인 처리 중…*  {headline}"]
    if memo_text:
        lines += [f">{INTAKE_SEP}", *quoted_body(memo_text), f">{INTAKE_SEP}"]
    return [{"type": "section", "text": {"type": "mrkdwn", "text": '\n'.join(lines)}}]


# Redis 장애 때 같은 프로세스 안에서라도 중복 실행을 막는 메모리 표시.
# (2026-10-13 3.5h 장애: Redis 락·완료 표시가 전부 실패해 사진 배치마다 방문 완료가 다시 돌고
#  카드 헤더가 2~4겹으로 쌓임.) Redis 정상일 땐 쓰지 않는 보조 수단.
_LOCAL_FLAGS: dict = {}
_LOCAL_FLAGS_LOCK = threading.Lock()


def _local_flag_nx(key: str, ttl: int) -> bool:
    """메모리 표시 set-if-absent — 처음이면 True, 이미 있으면 False."""
    now = time.time()
    with _LOCAL_FLAGS_LOCK:
        exp = _LOCAL_FLAGS.get(key)
        if exp and exp > now:
            return False
        if len(_LOCAL_FLAGS) > 5000:
            for k in [k for k, v in _LOCAL_FLAGS.items() if v <= now]:
                _LOCAL_FLAGS.pop(k, None)
        _LOCAL_FLAGS[key] = now + ttl
        return True


def _local_flag_get(key: str) -> bool:
    with _LOCAL_FLAGS_LOCK:
        exp = _LOCAL_FLAGS.get(key)
        return bool(exp and exp > time.time())


def _try_acquire_action_lock(lead_no: str, action: str, ttl: int = 5) -> bool:
    """동시/더블 클릭 방지 락 — 첫 클릭만 통과. 락 못 잡으면 False.
    Redis 다운 시 메모리 락으로 대신 (기능은 끊지 않음)."""
    if not lead_no:
        return True
    key = f'visit_action_lock:{lead_no}:{action}'
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        return bool(rc.set(key, '1', nx=True, ex=ttl))
    except Exception:
        return _local_flag_nx(key, ttl)


def _register_visit_handlers(app):
    """방문 일정 알림 봇 핸들러 — [✏️ 방문일 수정] / [✅ 방문 완료] / [🗑️ 방문 취소]"""

    # file_shared 이벤트 no-op (2026-07-22): Slack 이 파일 업로드 시 message.file_share
    # 이벤트와 별개로 file_shared 도 발송. 우리는 message.file_share 로만 처리 →
    # file_shared 는 Unhandled request 로그 노이즈. 명시적으로 ack 처리.
    @app.event("file_shared")
    def _noop_file_shared_visit(ack):
        ack()

    @app.action("visit_modify_date")
    def handle_visit_modify_date(ack, body, client):
        ack()
        # background로 분리 — ack 즉시 응답 + 3초 안에 views_open 호출
        def _bg():
            try:
                lead_no = body["actions"][0].get("value") or ''
                # 동시 클릭 방지 락 (5초)
                if not _try_acquire_action_lock(lead_no, 'modify_date'):
                    logger.info(f'[SLACK/방문봇] visit_modify_date 중복 클릭 skip ({lead_no})')
                    return
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                trigger_id = body["trigger_id"]
                # 카드에서 현재 방문일 파싱 — 단일(2026-07-08) 또는 범위(2026-07-01~03/07-03/2027-01-02)
                cur_start, cur_end = '', ''
                try:
                    msg_text = body["message"].get("text", "")
                    m = re.search(
                        r'방문일\s*:\s*(\d{4}-\d{2}-\d{2}(?:~(?:\d{2}|\d{2}-\d{2}|\d{4}-\d{2}-\d{2}))?)',
                        msg_text,
                    )
                    if m:
                        cur_start, cur_end = _split_visit_date_range(m.group(1))
                except Exception:
                    pass
                metadata = json.dumps({
                    "lead_no": lead_no, "channel": channel, "message_ts": message_ts,
                }, ensure_ascii=False)
                dp_start = {"type": "datepicker", "action_id": "value"}
                if cur_start:
                    dp_start["initial_date"] = cur_start
                dp_end = {"type": "datepicker", "action_id": "value"}
                if cur_end:
                    dp_end["initial_date"] = cur_end
                client.views_open(trigger_id=trigger_id, view={
                    "type": "modal",
                    "callback_id": "submit_visit_modify",
                    "title": {"type": "plain_text", "text": "방문일 수정"},
                    "submit": {"type": "plain_text", "text": "수정"},
                    "close": {"type": "plain_text", "text": "취소"},
                    "private_metadata": metadata,
                    "blocks": [
                        {"type": "section", "text": {"type": "mrkdwn",
                            "text": f"*{lead_no}* 의 방문 예정일을 변경해요."}},
                        {
                            "type": "input", "block_id": "visit_date",
                            "label": {"type": "plain_text", "text": "새 방문 예정일 (시작)"},
                            "element": dp_start,
                        },
                        {
                            "type": "input", "block_id": "visit_date_end", "optional": True,
                            "label": {"type": "plain_text", "text": "방문 예정일 (종료)"},
                            "hint": {"type": "plain_text",
                                     "text": "방문 일자가 범위 일 때만 입력. (예: 7/1~7/3)"},
                            "element": dp_end,
                        },
                    ],
                })
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] visit_modify_date 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_visit_modify")
    def handle_submit_visit_modify(ack, body, client, view):
        ack()
        def _bg():
            try:
                _process_visit_date_modify(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] submit_visit_modify 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ── [✏️ 정보 수정] 신규 (2026-07-15) ─────────────────────
    # 확장 모달 — 방문 유형·이름·연락처·주소·상담내용까지 편집 가능.
    # 유형 변경 시 자동 ETC↔정규 리드 전환 (커밋 3~4에서 추가).
    @app.action("visit_edit_info")
    def handle_visit_edit_info(ack, body, client):
        ack()
        def _bg():
            try:
                lead_no = body["actions"][0].get("value") or ''
                if not _try_acquire_action_lock(lead_no, 'edit_info'):
                    logger.info(f'[SLACK/방문봇] visit_edit_info 중복 클릭 skip ({lead_no})')
                    return
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                trigger_id = body["trigger_id"]
                _open_visit_edit_modal(
                    client, lead_no=lead_no, channel=channel,
                    message_ts=message_ts, trigger_id=trigger_id,
                )
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] visit_edit_info 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_visit_edit")
    def handle_submit_visit_edit(ack, body, client, view):
        # 필수 검증 (거래처/소개는 연락처 필수, 기타는 선택)
        state = view.get('state', {}).get('values', {})
        _new_platform = _v(state, 'platform') or ''
        _new_phone = (_v(state, 'phone') or '').strip()
        if _new_platform in ('거래처', '소개') and not _new_phone:
            ack(response_action='errors', errors={
                'phone': '거래처/소개는 연락처가 필수예요.',
            })
            return

        # 유형 변경 감지 → 확인 view 로 update
        metadata = json.loads(view.get('private_metadata') or '{}')
        _original_platform = metadata.get('original_platform', '')
        if _new_platform and _new_platform != _original_platform:
            try:
                confirm_view = _build_visit_edit_confirm_view(metadata, state)
                ack(response_action='update', view=confirm_view)
                return
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] confirm view build 실패: {exc}",
                             exc_info=True)
                # fallback — 그냥 진행
        ack()
        def _bg():
            try:
                _process_visit_edit(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] submit_visit_edit 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_visit_edit_confirm")
    def handle_submit_visit_edit_confirm(ack, body, client, view):
        ack()
        def _bg():
            try:
                _process_visit_edit_confirmed(client, body, view)
            except Exception as exc:
                logger.error(
                    f"[SLACK/방문봇] submit_visit_edit_confirm 실패: {exc}",
                    exc_info=True,
                )
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("visit_cancel")
    def handle_visit_cancel(ack, body, client):
        ack()
        # 취소 사유 입력 모달 오픈 (즉시). 모달 submit 시 실제 처리 (2026-07-19).
        try:
            lead_no = body["actions"][0].get("value") or ''
            channel = body["channel"]["id"]
            message_ts = body["message"]["ts"]
            trigger_id = body["trigger_id"]
            _open_visit_cancel_reason_modal(
                client, lead_no, channel, message_ts, trigger_id,
            )
        except Exception as exc:
            _notify_modal_open_failed(client, body)
            logger.error(f"[SLACK/방문봇] visit_cancel 모달 open 실패: {exc}",
                         exc_info=True)

    @app.view("submit_visit_cancel_reason")
    def handle_submit_visit_cancel_reason(ack, body, client, view):
        ack()
        def _bg():
            try:
                _process_visit_cancel_confirmed(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] submit_visit_cancel_reason 실패: {exc}",
                             exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # 2026-11-22 실제 운전자 묻기(services/vehicle_driver) — 그날 저녁 DM 의 이름·[나눠서 운전] 버튼
    @app.action(re.compile(r"^vdrv_(one|split|am|pm)$"))
    def handle_vehicle_driver(ack, body, client):
        ack()
        def _bg():
            try:
                from dashboard.services.vehicle_driver import handle_action
                act = (body.get('actions') or [{}])[0]
                msg = handle_action(act.get('action_id') or '', act.get('value') or '',
                                    (body.get('user') or {}).get('id') or '',
                                    (body.get('channel') or {}).get('id') or (body.get('container') or {}).get('channel_id') or '',
                                    (body.get('container') or {}).get('message_ts') or (body.get('message') or {}).get('ts') or '')
                if msg:
                    ch = (body.get('channel') or {}).get('id') or ''
                    uid = (body.get('user') or {}).get('id') or ''
                    if ch and uid:
                        client.chat_postEphemeral(channel=ch, user=uid, text=msg)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] 운전자 답 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("visit_complete")
    def handle_visit_complete(ack, body, client):
        ack()
        def _bg():
            try:
                lead_no = body["actions"][0].get("value") or ''
                # 5초 락 (동일 프로세스 내 초근접 중복 방어)
                if not _try_acquire_action_lock(lead_no, 'complete'):
                    logger.info(f'[SLACK/방문봇] visit_complete 중복 클릭 skip ({lead_no})')
                    return
                # 이미 완료 처리된 lead 재클릭 방어 (2026-07-21) — 락 TTL 지난 후
                # 재클릭 시 List 워크플로우가 이미 삭제된 항목 재삭제 시도 → 오류.
                # visit_auto_completed flag (30일 TTL) 로 확인. Redis 다운 시엔 통과.
                try:
                    from dashboard.utils.redis_client import get_redis_client
                    _done = get_redis_client().redis.get(f'visit_auto_completed:{lead_no}')
                except Exception:
                    _done = _local_flag_get(f'visit_auto_completed:{lead_no}')
                if _done:
                    logger.info(
                        f'[SLACK/방문봇] visit_complete 이미 완료됨 - 재실행 skip ({lead_no})'
                    )
                    return
                _process_visit_complete(client, body)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] visit_complete 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("visit_uncancel")
    def handle_visit_uncancel(ack, body, client):
        ack()
        def _bg():
            try:
                lead_no = body["actions"][0].get("value") or ''
                if not _try_acquire_action_lock(lead_no, 'uncancel'):
                    logger.info(f'[SLACK/방문봇] visit_uncancel 중복 클릭 skip ({lead_no})')
                    return
                _process_visit_uncancel(client, body)
            except Exception as exc:
                logger.error(f"[SLACK/방문봇] visit_uncancel 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # 방문 카드 thread 메시지 — 사진 첨부(드라이브 업로드) + 상호명 답글(폴더명 갱신)
    @app.event("message")
    def handle_visit_message(event, client):
        thread_ts = event.get("thread_ts")
        subtype = event.get("subtype")
        bot_id = event.get("bot_id")
        text_preview = (event.get("text") or '')[:30]
        logger.info(
            f"[SLACK/방문봇] message event: thread_ts={thread_ts} "
            f"subtype={subtype} bot_id={bot_id} text={text_preview!r}"
        )
        if not thread_ts:
            return
        if bot_id:  # 봇 메시지는 무시 (echo 방지)
            return

        # 1) 사진/파일 첨부 → 드라이브 업로드
        if subtype == "file_share" and event.get("files"):
            threading.Thread(
                target=_process_visit_thread_files,
                args=(client, event), daemon=True,
            ).start()
            return

        # 2) 상호 / 상호명 prefix 답글 → 폴더명 갱신
        text = (event.get("text") or '').strip()
        if text.startswith('상호 ') or text.startswith('상호명 '):
            logger.info(f"[SLACK/방문봇] 상호명 답글 감지 → shop_name 갱신 트리거")
            threading.Thread(
                target=_process_visit_shop_name_update,
                args=(client, event), daemon=True,
            ).start()

    # 방문 일정 조정 캔버스 (JW 전용) 파서 (2026-07-15)
    # 권한 = 박정우(JW)·박용구(YG)·고광일(KiKO) 만 실행 (2026-07-19)
    from dashboard.services.visit_assignment_sync import PLANNER_EMAILS as _PLANNERS
    _VISIT_CMD_ALLOWED_EMAILS = set(_PLANNERS)

    def _check_visit_cmd_permission(command) -> Optional[str]:
        """권한 없으면 안내 문구 반환, 있으면 None."""
        user_id = command.get('user_id', '')
        try:
            info = _visit_slack_app.client.users_info(user=user_id)
            email = (info.get('user') or {}).get('profile', {}).get('email', '')
        except Exception as exc:
            logger.warning(f"[일정cmd] 권한 조회 실패 ({user_id}): {exc}")
            email = ''
        if email not in _VISIT_CMD_ALLOWED_EMAILS:
            return (':lock: 이 명령은 박정우·박용구·고광일만 실행할 수 있어요.')
        return None

    @app.command("/일정확정")
    def handle_visit_assignment_commit(ack, command, respond):
        ack()
        deny = _check_visit_cmd_permission(command)
        if deny:
            respond({'response_type': 'ephemeral', 'text': deny})
            return
        def _bg():
            try:
                from dashboard.services.visit_assignment_sync import commit
                # 2026-11-22 그룹웨어에서 이미 확정한 날이면 캔버스로 덮어쓰지 않는다(바꾸는 동안 두 곳 병행)
                try:
                    from dashboard.services import visit_plan
                    _gw_day = visit_plan.confirmed_upcoming_day()
                except Exception as _pexc:
                    logger.warning(f"[일정확정] 그룹웨어 확정 확인 실패(그대로 진행): {_pexc}")
                    _gw_day = None
                if _gw_day:
                    respond({'response_type': 'ephemeral',
                             'text': f":lock: {_gw_day['label']} 방문 일정은 그룹웨어에서 이미 확정했어요"
                                     f"({_gw_day['by']}). 고칠 것은 그룹웨어 영업 > 방문 배정에서 해 주세요."})
                    return
                result = commit()
                resp = _format_assignment_result(result, committed=True)
                # 2026-10-27 일정확정 직후 누락 점검 — 카드↔캔버스1, 캔버스1↔캔버스2(대상일),
                #   캔버스2 매칭 실패 줄. 확인할 게 있으면 실행자 화면 + 사장님 DM.
                if result.get('ok'):
                    try:
                        from dashboard.services.visit_canvas_audit import (
                            audit_after_commit, format_commit_audit, send_admin_dm,
                        )
                        _audit_txt = format_commit_audit(audit_after_commit(result))
                        if _audit_txt:
                            resp['text'] = f"{resp.get('text', '')}\n\n{_audit_txt}"
                            _runner = command.get('user_id', '')
                            if _runner != os.getenv('SLACK_ADMIN_CHANNEL', '').strip():
                                send_admin_dm(
                                    f":clipboard: *일정확정 확인 필요* (실행: <@{_runner}>)\n{_audit_txt}")
                    except Exception as _aexc:
                        logger.warning(f"[일정확정] 누락 점검 실패(발송은 정상): {_aexc}", exc_info=True)
                    # 2026-11-20 다음 날 차량 배정 요청 — 배정 담당자(SJ)에게 DM(이미 확정·요청했으면 안 보냄)
                    # 2026-11-21 그날 온라인 당번 저장 — 차량 배정 명단에서 빼려고(사무실에 남는 문의 당번)
                    try:
                        from dashboard.services.vehicle_assign import record_online_duty
                        record_online_duty((result.get('dm') or {}).get('target_date'),
                                           result.get('online_duty') or [], result.get('online_duty_shifts') or {})
                    except Exception as _oexc:
                        logger.warning(f"[일정확정] 온라인 당번 저장 실패(차량 배정): {_oexc}", exc_info=True)
                    try:
                        from dashboard.services.vehicle_assign import request_assignment
                        request_assignment((result.get('dm') or {}).get('target_date'))
                    except Exception as _vexc:
                        logger.warning(f"[일정확정] 차량 배정 요청 DM 실패: {_vexc}", exc_info=True)
                respond(resp)
            except Exception as exc:
                logger.error(f"[일정확정] 예외: {exc}", exc_info=True)
                respond({'response_type': 'ephemeral',
                         'text': f':x: 일정 확정 실패: {exc}'})
        threading.Thread(target=_bg, daemon=True).start()


def _format_assignment_result(result: dict, committed: bool) -> dict:
    """visit_assignment_sync 결과 → 슬랙 ephemeral 응답 포맷."""
    if not result.get('ok'):
        return {'response_type': 'ephemeral',
                'text': f':x: 실패: {result.get("reason", "unknown")}'}
    if committed:
        lines = [
            f":white_check_mark: *일정 확정 완료* — 시트 {result.get('updated_count', 0)}건",
        ]
        li_ok = result.get('list_updated', 0)
        li_fail = result.get('list_failed', 0)
        if li_ok or li_fail:
            lines.append(f":clipboard: Slack List 담당자 {li_ok}건 update"
                         + (f" (실패 {li_fail})" if li_fail else ""))
        dm = result.get('dm') or {}
        if dm.get('target_date'):
            lines.append(
                f":envelope: {dm['target_date']} 방문 담당자 DM {dm.get('visit_mgr_sent', 0)}명"
                + (f" (실패 {dm.get('visit_mgr_failed', 0)})"
                   if dm.get('visit_mgr_failed') else "")
                + (f" · 온라인 당번 {dm['online_duty_sent']}명"
                   if dm.get('online_duty_sent') else "")
                + (f" · 배정 해제 알림 {dm['deassign_sent']}명"
                   if dm.get('deassign_sent') else "")
            )
        if result.get('online_duty'):
            lines.append(f"_온라인 당번:_ {'·'.join(result['online_duty'])}")
        if result.get('off_duty'):
            lines.append(f"_휴무:_ {'·'.join(result['off_duty'])}")
        for _u in (result.get('unreadable') or [])[:8]:
            lines.append(f":warning: 이니셜 판독 불가 `{'·'.join(_u.get('tokens') or [])}` → 섹션({_u.get('section') or '-'}) "
                         f"담당자로 배정됨: {_u.get('raw', '')[:80]}")
        _dups = result.get('duplicates') or []
        if _dups:
            lines.append(f":rotating_light: *중복 배정 {len(_dups)}건 — 같은 건이 2곳에 걸림 (캔버스 확인)*")
            for d in _dups[:8]:
                _k = '전화' if d.get('kind') == 'phone' else '주소'
                lines.append(f"  · [{_k}] {d.get('key')} → {' / '.join(d.get('assignees', []))}")
        if result.get('updated'):
            lines.append('_시트 업데이트 리드:_ ' + ', '.join(result['updated'][:20]))
        if result.get('failed_count'):
            lines.append(f":warning: 시트 실패 {result['failed_count']}건")
            for ln, err in result.get('failed', [])[:5]:
                lines.append(f'  - {ln}: {err[:80]}')
        lines.append('_방문 캔버스 rebuild 백그라운드 진행 중_')
        if (result.get('dm') or {}).get('visit_mgr_sent'):
            lines.append(
                ':warning: _재실행 시 담당자에게 중복 DM 발송돼요. '
                '캔버스 수정 후에만 다시 실행하세요._'
            )
        return {'response_type': 'ephemeral', 'text': '\n'.join(lines)}

    rows = result.get('rows', [])
    matched = [r for r in rows if r['matched']]
    unmatched = [r for r in rows if not r['matched']]
    changed = [r for r in matched if r['changed']]
    unchanged = [r for r in matched if not r['changed']]
    header = f":clipboard: *일정 확인 (dry-run)* — 총 {len(rows)}건 파싱"
    if result.get('target_date'):
        header += f" · DM 대상 {result['target_date']}"
    lines = [
        header,
        f"   ✓ 시트 매칭 {len(matched)}건 (변경 {len(changed)}, 유지 {len(unchanged)})",
        f"   ✗ 매칭 실패 {len(unmatched)}건",
    ]
    if result.get('online_duty'):
        lines.append(f"   :headphones: 온라인 당번 : {'·'.join(result['online_duty'])}")
    if result.get('off_duty'):
        lines.append(f"   :palm_tree: 휴무 : {'·'.join(result['off_duty'])}")
    _unr = result.get('unreadable') or []
    if _unr:
        lines.append(f"   :warning: *이니셜 판독 불가 {len(_unr)}줄 — 섹션 담당자로 대신 배정됨 (커밋 전 캔버스 확인)*")
        for _u in _unr[:8]:
            lines.append(f"      · `{'·'.join(_u.get('tokens') or [])}` ({_u.get('section') or '-'}) {_u.get('raw', '')[:80]}")
    _dups = result.get('duplicates') or []
    if _dups:
        lines.append(f"   :rotating_light: *중복 배정 {len(_dups)}건 — 같은 건이 2곳에 걸림 (커밋 전 캔버스 정리)*")
        for d in _dups[:8]:
            _k = '전화' if d.get('kind') == 'phone' else '주소'
            lines.append(f"      · [{_k}] {d.get('key')} → {' / '.join(d.get('assignees', []))}")
    lines.append('')
    if changed:
        lines.append('*변경 대상:*')
        for r in changed[:20]:
            lines.append(
                f"  `{r['lead_no']}` {r['phone']} : {r['current']} → *{r['assign_names']}*"
            )
        if len(changed) > 20:
            lines.append(f'  ... 외 {len(changed) - 20}건')
        lines.append('')
    if unmatched:
        lines.append('*매칭 실패:*')
        for r in unmatched[:10]:
            lines.append(f"  {r['phone']} — 이 연락처 시트에 없음")
        if len(unmatched) > 10:
            lines.append(f'  ... 외 {len(unmatched) - 10}건')
    lines.append('')
    lines.append('확정하려면 `/일정확정` 실행.')
    return {'response_type': 'ephemeral', 'text': '\n'.join(lines)}


def _register_project_handlers(app):
    """공사 현황 알림 봇 핸들러 — /공사확정 + submit_project"""
    # 공사확정 카드 [💸 자금집행 요청] (2026-10-30) — 모달·제출은 전자결재 모듈 공용 코드
    try:
        from dashboard.blueprints.slack_eapproval import register_project_bot_handlers
        register_project_bot_handlers(app)
    except Exception as exc:
        logger.error(f"[SLACK/전자결재] 공사봇 핸들러 등록 실패: {exc}", exc_info=True)

    @app.event("file_shared")  # no-op — message.file_share 로 실질 처리 (2026-07-22)
    def _noop_file_shared_project(ack):
        ack()

    @app.command("/공사확정")
    def handle_project_command(ack, command, client):
        ack()
        trigger_id = command.get("trigger_id", "")
        channel = command.get("channel_id", "")
        user_id = command.get("user_id", "")
        if not trigger_id:
            return
        try:
            _open_project_modal(client, trigger_id, channel, user_id)
        except Exception as exc:
            _notify_modal_open_failed(client, command)
            logger.error(f"[SLACK/공사확정] 모달 열기 실패: {exc}", exc_info=True)

    @app.view("submit_project")
    def handle_submit_project(ack, body, client, view):
        # 날짜 순서 검증 (2026-07-10): 공사 종료가 공사 시작보다 앞이면 반려
        state = view.get("state", {}).get("values", {})
        start_date = _v(state, "start_date") or ''
        end_date = _v(state, "end_date") or ''
        if start_date and end_date and end_date < start_date:
            ack(response_action="errors", errors={
                "end_date": f"공사 종료일({end_date})은 시작일({start_date})보다 이후여야 해요.",
            })
            return
        _amt_err = _project_amount_input_error(_v(state, "amount"))
        if _amt_err:
            ack(response_action="errors", errors={"amount": _amt_err})
            return
        # 거래처 유입은 일을 맡긴 업체(거래처명)가 있어야 함 — 고객이 돈을 내도 거래처는 인테리어 (2026-10-22)
        if (_v(state, "source") or '') == '거래처' and not (_v(state, "partner_name") or '').strip():
            ack(response_action="errors", errors={
                "partner_name": "거래처 유입은 거래처명이 필요해요. 일을 맡긴 업체를 고르세요.",
            })
            return
        ack()
        _run_bg_with_notify(
            client, body, '공사 확정',
            lambda: _process_project_submission(client, body, view),
        )

    @app.options("value")
    def handle_external_options(ack, body):
        """external_select 옵션 응답. block_id로 분기.

        현재는 company_name(사업자명) 한 곳만 사용.
        """
        block_id = body.get("block_id", "")
        query = (body.get("value") or "").strip()
        logger.info(
            f"[SLACK/공사확정/options] 요청 수신: block_id={block_id!r}, query={query!r}"
        )
        if block_id == "company_name":
            try:
                options = _search_company_names(query.lower())
                logger.info(f"[SLACK/공사확정/options] {len(options)}개 반환")
                ack(options=options)
            except Exception as exc:
                logger.warning(f"[SLACK/공사확정] 사업자명 검색 실패: {exc}", exc_info=True)
                ack(options=[])
        elif block_id == "partner_name":
            try:
                ack(options=_search_partner_names(query))
            except Exception as exc:
                logger.warning(f"[SLACK/공사확정] 거래처명 검색 실패: {exc}", exc_info=True)
                ack(options=[])
        else:
            ack(options=[])

    # ─────────────────────────────────────────────────────────
    # 계산서 발행 요청 흐름 (공사 확정 카드 → 모달 → #영업_관리 카드 → 발행 완료)
    # ─────────────────────────────────────────────────────────
    @app.action("invoice_request_open")
    def handle_invoice_request_open(ack, body, client):
        ack()
        def _bg():
            try:
                _open_invoice_modal(client, body)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/계산서] 모달 열기 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("invoice_doc_pick")
    def handle_invoice_doc_pick(ack, body, client):
        """계산서 요청 창 「발행 종류」 세금계산서 ↔ 현금영수증 → 그 종류 칸으로 다시 그림 (2026-11-05)."""
        ack()

        def _bg():
            try:
                view = body.get("view") or {}
                meta = json.loads(view.get("private_metadata") or "{}")
                doc = (((body.get("actions") or [{}])[0].get("selected_option")) or {}).get("value") or 'tax'
                if doc == (meta.get("doc") or 'tax'):
                    return
                _build_and_update_invoice_modal(client, view.get("id"), _cur_code(meta.get("code", "-")) or '-',
                                                '', '', '', '', doc=doc)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] 발행 종류 재렌더 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("invoice_payer_pick")
    def handle_invoice_payer_pick(ack, body, client):
        """나눠 내는 공사 계산서 창 — '누구 계산서인가요' 선택 → 그 사람 기준으로 다시 채움 (2026-10-20)."""
        ack()

        def _bg():
            try:
                view = body.get("view") or {}
                meta = json.loads(view.get("private_metadata") or "{}")
                picked = (((body.get("actions") or [{}])[0].get("selected_option")) or {}).get("value") or ''
                p = (meta.get("p") or ['', '', '', '']) + ['', '', '', '']
                _build_and_update_invoice_modal(client, view.get("id"), _cur_code(meta.get("code", "-")) or '-',
                                                p[0], p[1], p[2], p[3], payer_stage=picked)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] 부담자 선택 재렌더 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_invoice")
    def handle_submit_invoice(ack, body, client, view):
        # UX 개선 (2026-07-16 사고): 검증 (Drive API + 시트 조회) 이 3초 넘어가
        # modal 이 안 닫히는 문제 → ack() 즉시 호출 + 검증·발송을 BG 스레드로.
        # 검증 실패 시 매니저에게 chat.postEphemeral (DM fallback) 로 반려 안내.
        # 금액 사전 점검(2026-10-15)만 ack 전 — 캐시 조회라 빠르고, 하드 타임아웃(1.5초) 초과 시
        #   무경고 통과. 같은 금액·VAT 로 다시 누르면 통과(확인).
        # 현금영수증: 발급 번호(휴대폰·사업자번호) 확인 (2026-11-05)
        try:
            _doc = json.loads(view.get("private_metadata") or "{}").get("doc") or 'tax'
        except Exception:
            _doc = 'tax'
        if _doc == 'cash':
            _crno = str((_invoice_view_values(view).get('crno') or {}).get('value') or '')
            if not _cash_receipt_kind(_crno):
                ack(response_action="errors", errors={_invoice_block_id(view, "crno"):
                    "휴대폰 번호(010…) 또는 사업자번호 10자리를 넣어 주세요."})
                return
        _warn = _invoice_submit_amount_check(view)
        if _warn:
            ack(response_action="errors",
                errors={_invoice_block_id(view, "amt"): f"{_warn} 맞으면 [요청 발송]을 한 번 더 눌러주세요."})
            return
        ack()
        def _bg():
            try:
                _process_invoice_submit_bg(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] submit 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("invoice_complete")
    def handle_invoice_complete(ack, body, client):
        ack()
        def _bg():
            try:
                _process_invoice_complete(client, body)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] complete 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ─────────────────────────────────────────────────────────
    # 사업자등록증 스레드 첨부 → Google Drive 저장 (2026-07-08)
    # ─────────────────────────────────────────────────────────
    # 공사 확정 카드 스레드에 매니저가 파일(이미지/PDF)을 첨부하면 봇이 감지해
    # 프로젝트 폴더의 '사업자등록증/' 하위 폴더로 자동 저장.
    # 첫 파일은 '사업자등록증.{ext}', 재첨부 시 기존 것을 '사업자등록증_{N}.{ext}'로 밀고
    # 새 파일을 다시 '사업자등록증.{ext}' 로 저장 (최신본이 항상 canonical name).
    # 계산서 요청 시 이 canonical 파일 존재 여부로 검증.
    @app.event("message")
    def handle_thread_message(event, client):
        # 모든 message 이벤트가 들어옴 — subtype 필터 + 진단 로그
        subtype = event.get("subtype") or ""
        has_files = bool(event.get("files"))
        thread_ts = event.get("thread_ts")
        channel = event.get('channel')
        ts = event.get('ts')
        # 업로더 추적용 (2026-08-26): file_share=event.user, message_changed=message.user,
        # message_deleted=previous_message.user. 오업로드→삭제 시 누가 올렸는지 로그로 남김.
        _uploader = (event.get('user')
                     or (event.get('message') or {}).get('user')
                     or (event.get('previous_message') or {}).get('user')
                     or '?')
        logger.info(
            f"[LICENSE/EVT] message 수신: subtype={subtype!r}, "
            f"has_files={has_files}, thread_ts={thread_ts!r}, "
            f"channel={channel}, user={_uploader}"
        )

        # 스레드 파일 첨부만 처리 + 봇 자신 메시지 skip (bot_message subtype 등).
        # 계산서 스레드 첨부·삭제 감지는 계산서봇(_register_invoice_handlers)이 담당.
        if not thread_ts or not has_files:
            return
        if subtype == 'bot_message' or event.get('bot_id'):
            return
        if _slack_staff_denied(event.get('user', ''), '이 기능'):   # 2026-11-15 5차 점검
            logger.info(f"[LICENSE/EVT] 사무실 직원 아님 → 처리 안 함 ({_uploader})")
            return

        # 2026-07-10 UX 개선 — 파일 첨부 즉시 시각 피드백.
        #   기존엔 Drive 저장·검증까지 3-10초 걸리는 동안 매니저 관점에선 봇이 아무
        #   반응 없어 보이던 UX 사고. 즉시 :hourglass_flowing_sand: reaction 붙여
        #   "봇이 인지·처리 중" 인지 → 완료 시 ✅ or ❌ 로 교체.
        _sand = 'hourglass_flowing_sand'
        if channel and ts:
            try:
                client.reactions_add(channel=channel, timestamp=ts, name=_sand)
            except Exception:
                pass  # 이미 붙어있거나 권한 이슈 — 무시

        def _safe_react(name: str) -> None:
            """hourglass 제거 후 최종 상태 reaction 부착. 실패는 무시."""
            if not (channel and ts):
                return
            try:
                client.reactions_remove(channel=channel, timestamp=ts, name=_sand)
            except Exception:
                pass
            try:
                client.reactions_add(channel=channel, timestamp=ts, name=name)
            except Exception:
                pass

        def _bg():
            try:
                from dashboard.services.business_license_handler import handle_thread_file_share as _h
                result = _h(event, _PROJECT_BOT_TOKEN)
                if not result:
                    logger.info("[LICENSE] 프로젝트 카드 스레드 아님 → skip")
                    # 프로젝트 스레드 아니면 reaction 정리만 (오해 방지)
                    if channel and ts:
                        try:
                            client.reactions_remove(channel=channel, timestamp=ts, name=_sand)
                        except Exception:
                            pass
                    return
                saved = result.get('saved') or []
                skipped = result.get('skipped') or []       # 실제 오류만 (비-등록증은 제외)
                ambiguous = bool(result.get('ambiguous'))   # 정산문서/카드 아닌데 등록증 인식 실패

                # 저장·오류·애매 아무것도 없으면(= 명백한 비-등록증 문서만) 조용히 종료.
                #   공사확정 스레드엔 정산문서(세금계산서·품의서 등)가 자주 올라오므로 소음 방지.
                if not saved and not skipped and not ambiguous:
                    logger.info(f"[LICENSE] 비-등록증 첨부만 — 조용히 skip ({result.get('code')})")
                    if channel and ts:
                        try:
                            client.reactions_remove(channel=channel, timestamp=ts, name=_sand)
                        except Exception:
                            pass
                    return

                # reaction 최종 상태 반영
                if saved and not skipped:
                    _safe_react('white_check_mark')  # 전건 성공
                elif saved and skipped:
                    _safe_react('warning')  # 부분 성공
                elif ambiguous:
                    _safe_react('grey_question')  # 등록증 인식 실패(애매)
                else:
                    _safe_react('x')  # 오류

                lines = []
                if saved:
                    lines.append(f":white_check_mark: 사업자등록증 저장 완료 — `{result['code']}`")
                    for fn in saved:
                        lines.append(f"  • {_slack_esc_txt(fn)}")
                # OCR 결과 (2026-07-13): 법인명·상호 자동 추출 + 사업자명 자동 반영.
                #   saved      : 사업자명 비어있어서 자동 저장
                #   match      : 기존값 == OCR (안내 생략)
                #   mismatch   : 기존값 ≠ OCR (덮어쓰지 않음, 매니저 확인 유도)
                #   error / '' : 실패 or OCR 매치 못함
                # 표시용 — 등록증 OCR 상호는 고객이 낸 그림 글자라 슬랙 표기 이스케이프(11-14 보안 점검 3차)
                _biz = _slack_esc_txt((result.get('business_name') or '').strip())
                _biz_status = result.get('biz_update_status') or ''
                _biz_existing = _slack_esc_txt((result.get('biz_update_existing') or '').strip())
                _payer_label = _slack_esc_txt((result.get('payer_label') or '').strip())
                if _biz and _biz_status == 'saved':
                    lines.append(
                        f":memo: OCR 자동 등록 — 사업자명: *{_biz}* (시트에 저장됨)"
                    )
                # 나눠 내는 공사: 부담자마다 등록증이 따로라 사업자명과 달라도 정상 → 어느 부담자
                #   등록증인지 안내 (2026-10-22 G4159 임대인 등록증에 '시트값과 달라요' 오안내).
                if _payer_label:
                    lines.append(
                        f":memo: 나눠 내는 공사 — *{_payer_label}* 부담자의 등록증으로 확인했어요. "
                        f"이 부담자의 계산서를 요청하면 자동으로 붙어요."
                    )
                elif _biz and _biz_status == 'split':
                    # 나눠 내는 공사인데 부담자 칸 어느 사람과도 상호가 안 맞음 (2026-10-28)
                    lines.append(
                        f":memo: 나눠 내는 공사예요. 등록증 상호 *{_biz}*가 부담자 칸에 없어요. "
                        f"이 등록증 주인이 부담자라면 PM [부담자 설정]에서 상호를 고쳐 주세요."
                    )
                elif _biz and _biz_status == 'mismatch':
                    # 2026-10-22 거래처명 열 추가 — 사업자명=계산서 받는 곳의 등록증 상호, 일을 맡긴
                    #   인테리어는 거래처명. 예전 안내('거래처 공사면 사업자명은 거래처 그대로')는 반대였음.
                    lines.append(
                        f":memo: 등록증 상호와 시트 사업자명이 달라요. 어느 쪽이 맞는지 확인해 주세요.\n"
                        f"  • 시트 사업자명: *{_biz_existing}*\n"
                        f"  • 등록증 상호: *{_biz}*\n"
                        f"  ※ 사업자명에는 계산서를 받는 곳의 등록증 상호를 써요. 이 등록증이 맞다면 "
                        f"PM에서 사업자명을 등록증 상호로 고쳐 주세요. 일을 맡긴 인테리어 업체는 거래처명에 그대로 둬요."
                    )
                elif _biz and _biz_status == 'error':
                    lines.append(
                        f":memo: OCR 결과 — 사업자명 추정: *{_biz}*  "
                        f"_(자동 저장 실패 — 관리 페이지에서 확인 후 수동 입력하세요)_"
                    )
                # match / '' 인 경우 조용히 skip
                # 등록증으로 자동 인식 못 함(애매) — 저장된 게 없을 때만 가볍게 안내.
                #   명백한 정산문서·카드는 handler 에서 조용히 걸러져 여기 안 옴.
                if ambiguous and not saved:
                    lines.append(
                        ":grey_question: 첨부를 *사업자등록증/고유번호증으로 자동 인식하지 못했어요*. "
                        "등록증이 맞다면 또렷한 사진/PDF로 다시 올려주세요. "
                        "_(정산문서·카드 등이면 무시하셔도 돼요.)_"
                    )
                if skipped:
                    lines.append(":warning: 저장 안 됨:")
                    for s in skipped:
                        lines.append(f"  • {_slack_esc_txt(s)}")
                if lines:
                    try:
                        client.chat_postMessage(
                            channel=result['channel'],
                            thread_ts=result['thread_ts'],
                            text='\n'.join(lines),
                        )
                    except Exception as exc:
                        logger.warning(f"[LICENSE] 답글 발송 실패: {exc}")
            except Exception as exc:
                logger.error(f"[LICENSE] 파일 처리 예외: {exc}", exc_info=True)
                _safe_react('x')  # 예외 시 실패 표시
        threading.Thread(target=_bg, daemon=True).start()

    # ─────────────────────────────────────────────────────────
    # 공사 확정 카드 [✏️ 내용 수정] / [❌ 공사 취소] / [↩️ 취소 되돌리기]
    # ─────────────────────────────────────────────────────────
    @app.action("project_edit_open")
    def handle_project_edit_open(ack, body, client):
        ack()
        def _bg():
            try:
                _open_project_edit_modal(client, body)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/공사수정] 모달 열기 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_project_edit")
    def handle_submit_project_edit(ack, body, client, view):
        # 필수 사유 검증 — 빈값이면 modal errors로 응답
        values = view.get("state", {}).get("values", {})
        reason = ''
        try:
            reason = (values.get("reason", {}).get("value", {}) or {}).get("value", '') or ''
        except Exception:
            reason = ''
        if not reason.strip():
            ack(response_action="errors", errors={"reason": "수정 사유를 반드시 입력해야 해요."})
            return
        # 날짜 순서 검증 (2026-07-10)
        start_date = _v(values, "start_date") or ''
        end_date = _v(values, "end_date") or ''
        if start_date and end_date and end_date < start_date:
            ack(response_action="errors", errors={
                "end_date": f"공사 종료일({end_date})은 시작일({start_date})보다 이후여야 해요.",
            })
            return
        _amt_err = _project_amount_input_error(_v(values, "amount"))
        if _amt_err:
            ack(response_action="errors", errors={"amount": _amt_err})
            return
        ack()
        _run_bg_with_notify(
            client, body, '공사 정보 수정',
            lambda: _process_project_edit_submission(client, body, view),
        )

    @app.action("project_cancel_confirm")
    def handle_project_cancel(ack, body, client):
        # 2026-09-16: 즉시취소 폐지 → 사유 입력 모달 오픈(경영지원 ✅ 게이트).
        #   trigger_id 는 ~3초 유효 → ack 직후 동기 open (방문취소 패턴 동일).
        ack()
        try:
            _open_project_cancel_reason_modal(client, body)
        except Exception as exc:
            _notify_modal_open_failed(client, body)
            logger.error(f"[SLACK/공사취소] 취소 사유 모달 open 실패: {exc}", exc_info=True)

    @app.view("submit_project_cancel_reason")
    def handle_submit_project_cancel_reason(ack, body, client, view):
        # 사유 필수 검증 — 빈값이면 modal errors
        values = view.get("state", {}).get("values", {})
        try:
            reason = ((values.get("reason", {}).get("value", {}) or {}).get("value", '') or '')
        except Exception:
            reason = ''
        if not reason.strip():
            ack(response_action="errors", errors={"reason": "취소 사유를 반드시 입력해야 해요."})
            return
        ack()
        def _bg():
            try:
                _process_project_cancel_request(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/공사취소] 취소 요청 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("project_uncancel")
    def handle_project_uncancel(ack, body, client):
        # 2026-11-03: 바로 되돌리던 것 → 재개 사유 입력 창(필수). 경량 창이라 ack 직후 바로 open.
        ack()
        try:
            _open_project_uncancel_reason_modal(client, body)
        except Exception as exc:
            _notify_modal_open_failed(client, body)
            logger.error(f"[SLACK/공사재개] 재개 사유 모달 open 실패: {exc}", exc_info=True)

    @app.view("submit_project_uncancel_reason")
    def handle_submit_project_uncancel_reason(ack, body, client, view):
        values = view.get("state", {}).get("values", {})
        try:
            reason = ((values.get("reason", {}).get("value", {}) or {}).get("value", '') or '')
        except Exception:
            reason = ''
        if not reason.strip():
            ack(response_action="errors", errors={"reason": "재개 사유를 꼭 입력해 주세요."})
            return
        ack()
        _run_bg_with_notify(
            client, body, '공사 취소 되돌리기',
            lambda: _process_project_uncancel(client, body, view, reason.strip()),
        )

    logger.info(
        "[SLACK/공사봇] 핸들러 등록 완료: /공사확정, submit_project, "
        "options(company_name), invoice_request_open, submit_invoice, invoice_complete, "
        "message.file_share(사업자등록증), "
        "project_edit_open, submit_project_edit, project_cancel_confirm, project_uncancel, "
        "submit_project_uncancel_reason"
    )


# ─────────────────────────────────────────────────────────────
# 슬랙 이벤트 핸들러
# ─────────────────────────────────────────────────────────────
_STAFF_CACHE: dict = {}      # user_id → (사무실 직원인가, 시각) — 버튼·목록마다 DB 를 다시 읽지 않게
_STAFF_CACHE_SEC = 60


def _slack_staff_denied(user_id: str, what: str = '이 명령') -> Optional[str]:
    """수금·고객 정보를 보여 주는 슬랙 기능을 쓸 수 있는 사람인지 (2026-11-13 보안 점검 2차 #7, 11-15 5차 #1·#3·#4).

    PM 은 현장·미화 직원(인사카드 access=field)에게 공사·수금 화면을 막는데, 슬랙은 누구나 쓸 수 있어
    미수금 목록·고객 연락처·공사 금액·거래처 계좌가 보였다. 재직 중 사무실 직원(access=staff, 인사카드에 슬랙 ID
    연결)과 경영지원 승인자만 허용 — 퇴사(인사카드 '퇴사')·연결 안 된 계정도 막힌다. 조회 실패면 막음(캐시 안 함).
    쓸 수 있으면 None, 아니면 안내 문구."""
    last = what[-1:] or '령'
    subj = what + ('은' if '가' <= last <= '힣' and (ord(last) - 0xAC00) % 28 else '는')
    if not user_id:
        return f':lock: {subj} 사무실 직원만 쓸 수 있어요.'
    now = time.time()
    hit = _STAFF_CACHE.get(user_id)
    ok = hit[0] if hit and now - hit[1] < _STAFF_CACHE_SEC else None
    if ok is None:
        try:
            if user_id in _settlement_checker_ids():
                ok = True
            else:
                from dashboard.services import hr as _hr
                p = _hr.find_by_slack(user_id)
                ok = bool(p and p.get('access') == _hr.ACCESS_STAFF)
        except Exception as exc:
            logger.warning(f"[SLACK/권한] 직원 확인 실패 ({user_id}): {exc}")
            return ':warning: 직원 확인에 실패했어요. 잠시 후 다시 시도해 주세요.'
        _STAFF_CACHE[user_id] = (ok, now)
    if ok:
        return None
    logger.info(f"[SLACK/권한] 사무실 직원 아님 → 거절 ({user_id}, {what})")
    return (f':lock: {subj} 사무실 직원만 쓸 수 있어요. 사무실 직원인데 이 안내가 보이면 '
            '인사카드에 슬랙 계정을 연결해 달라고 경영지원에 요청해 주세요.')


_GATED_REQUEST_TYPES = ('block_actions', 'view_submission', 'block_suggestion', 'shortcut', 'message_action')


def _locked_modal(text: str) -> dict:
    return {'type': 'modal', 'title': {'type': 'plain_text', 'text': '사무실 직원 전용'},
            'close': {'type': 'plain_text', 'text': '닫기'},
            'blocks': [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}]}


def install_staff_gate(app, bot_label: str, what: str) -> None:
    """이 봇의 버튼·창·목록·바로가기·슬래시 명령을 사무실 직원만 쓰게 하는 앱 전체 문지기 (2026-11-15 5차 점검).

    핸들러마다 확인을 넣으면 새 버튼을 만들 때 빠뜨린다(5차 #1·#3·#4 가 그렇게 생김) → 앱 입구에서 한 번.
    메시지·파일 이벤트는 여기서 막지 않는다(핸들러가 직접 확인). 창 닫힘(view_closed)도 통과."""

    @app.middleware
    def _staff_gate(body, next, ack, client):
        if not isinstance(body, dict):
            return next()
        rtype = body.get('type')
        is_cmd = bool(body.get('command'))
        if rtype not in _GATED_REQUEST_TYPES and not is_cmd:
            return next()
        uid = body.get('user_id', '') if is_cmd else (body.get('user') or {}).get('id', '')
        msg = _slack_staff_denied(uid, what)
        if not msg:
            return next()
        logger.info(f"[SLACK/{bot_label}] 사무실 직원 아님 → {rtype or body.get('command')} 막음 ({uid})")
        if rtype == 'block_suggestion':
            return ack(options=[])
        if rtype == 'view_submission':
            return ack(response_action='update', view=_locked_modal(msg))
        if is_cmd:
            return ack(text=msg)
        resp = ack()
        trigger = body.get('trigger_id', '')

        def _tell():
            try:
                if rtype in ('shortcut', 'message_action') and trigger:
                    client.views_open(trigger_id=trigger, view=_locked_modal(msg))
                    return
                ch = (body.get('channel') or {}).get('id', '')
                if ch:
                    client.chat_postEphemeral(channel=ch, user=uid, text=msg)
                else:
                    dm = client.conversations_open(users=uid)['channel']['id']
                    client.chat_postMessage(channel=dm, text=msg)
            except Exception as exc:
                logger.warning(f"[SLACK/{bot_label}] 막음 안내 실패 ({uid}): {exc}")
        threading.Thread(target=_tell, daemon=True).start()
        return resp


def _register_handlers(app):
    """슬래시 명령, 인터랙티브, 이벤트 핸들러 등록"""

    @app.event("file_shared")  # no-op (2026-07-22)
    def _noop_file_shared_main(ack):
        ack()

    @app.action("ecount_sales_done")
    def handle_ecount_sales_done(ack, body, client):
        """경영지원 DM 이카운트 매출전표 목록 [넣음] — 손으로 넣은 전표를 장부에 적는다 (2026-10-30).
        DM 은 메인봇이 보내므로 버튼도 메인봇이 받는다."""
        ack()
        def _bg():
            try:
                _process_ecount_sales_done(client, body)
            except Exception as exc:
                logger.error(f"[ECOUNT] [넣음] 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ①-1 서버 재시작 승인 카드 [지금 재시작] [취소] (2026-10-28) — 승인만 기록하고,
    #   실제 재시작은 SYSTEM 워치독(watchdog.ps1)이 1분 안에 한다(이 프로세스는 자기 자신을 못 죽임).
    def _handle_restart_decision(body, client, approve: bool):
        from dashboard.services.restart_request import decide
        user_id = (body.get('user') or {}).get('id', '')
        request_id = ((body.get('actions') or [{}])[0]).get('value', '')
        container = body.get('container') or {}
        card = (container.get('channel_id') or (body.get('channel') or {}).get('id', ''),
                container.get('message_ts') or (body.get('message') or {}).get('ts', ''))
        try:
            notice = decide(request_id, user_id, approve, client, card=card)
        except Exception as exc:
            logger.error(f"[RESTART] 승인 처리 실패: {exc}", exc_info=True)
            notice = '처리 중 오류가 났어요. 로그를 확인해 주세요.'
        logger.info(f"[RESTART] {'승인' if approve else '취소'} 버튼 user={user_id} req={request_id} → {notice or 'OK'}")
        if notice:
            try:
                client.chat_postEphemeral(channel=(body.get('channel') or {}).get('id', ''),
                                          user=user_id, text=notice)
            except Exception as exc:
                logger.warning(f"[RESTART] 버튼 안내 표시 실패: {exc}")

    @app.action("server_restart_approve")
    def handle_server_restart_approve(ack, body, client):
        ack()
        threading.Thread(target=_handle_restart_decision, args=(body, client, True), daemon=True).start()

    @app.action("server_restart_cancel")
    def handle_server_restart_cancel(ack, body, client):
        ack()
        threading.Thread(target=_handle_restart_decision, args=(body, client, False), daemon=True).start()

    # ② 봇 멘션 이벤트 (예: @ITG관리봇 안녕)
    @app.event("app_mention")
    def handle_mention(event, say):
        user = event.get("user", "")
        text = event.get("text", "")
        say(f"<@{user}> 부르셨나요? `/상태`, `/전화`, `/청소` 명령을 사용해보세요.")

    # ③ DM + 채널톡 thread 답글 통합 처리
    @app.event("message")
    def handle_message(event, say, client):
        # 디버그 — 들어온 이벤트 무조건 로깅
        logger.info(
            f"[SLACK/msg] type={event.get('type')} subtype={event.get('subtype')} "
            f"channel_type={event.get('channel_type')} thread_ts={event.get('thread_ts')} "
            f"bot_id={event.get('bot_id')} user={event.get('user')} "
            f"text={(event.get('text') or '')[:40]!r}"
        )

        # 봇 자신의 메시지는 무시
        if event.get("bot_id") or event.get("subtype") == "bot_message":
            logger.debug("[SLACK/msg] bot/bot_message → skip")
            return

        channel_type = event.get("channel_type")

        # ③-1. DM: 메인봇 DM 은 알림(계산서 완료·수금 실수 등)을 보내는 곳이라 글엔 답하지 않는다.
        #   파일을 보낸 경우만 문서변환봇으로 안내 (2026-10-22 문서 변환 분리).
        if channel_type == "im":
            if event.get("files"):
                say(":page_facing_up: 문서 내용 보기는 *문서 변환 봇*이 맡고 있어요. "
                    "문서 변환 봇에게 파일을 보내 주세요.")
            return

        # ③-2. 채널 thread 답글 — 채널톡 thread면 채널톡으로 forward
        if channel_type in ("channel", "group"):
            thread_ts = event.get("thread_ts")
            if not thread_ts:
                return  # thread가 아닌 일반 채널 메시지는 무시
            # 사무실 직원 글만 — 리드 상태 바꾸기·고객 채널톡 전달 (2026-11-15 5차 점검 #3)
            if _slack_staff_denied(event.get("user", ""), '이 기능'):
                logger.info(f"[SLACK/msg] 사무실 직원 아님 → 스레드 글 처리 안 함 ({event.get('user')})")
                return

            # ③-2-a. lead 카드 스레드 자동 감지 (부재중/드랍) — 2026-07-26
            # 매니저가 짧은 텍스트만 남겨도 시트·카드 자동 갱신. 매칭 X 시 forward 로 계속.
            try:
                if _try_auto_thread_status(client, event):
                    return
            except Exception as exc:
                logger.warning(f"[SLACK/자동감지] 예외 (무시): {exc}")

            try:
                from dashboard.services.channeltalk_threads import get_chat_id
                from dashboard.services.channeltalk_api import (
                    send_manager_message,
                    assign_user_chat,
                )
                logger.info(f"[ChannelTalk→] thread 답글 수신 (thread_ts={thread_ts})")

                chat_id = get_chat_id(thread_ts)
                if not chat_id:
                    logger.info(f"[ChannelTalk→] 채널톡 매핑 없음 — 무시 (thread_ts={thread_ts})")
                    return

                text = (event.get("text") or "").strip()
                if not text:
                    return

                manager_id = os.getenv("CHANNELTALK_OPERATOR_ID", "").strip()
                if not manager_id:
                    logger.warning("[ChannelTalk→] CHANNELTALK_OPERATOR_ID 미설정 — 전송 불가")
                    return

                # 채널톡은 봇 명의로 메시지 발신 — 배정 없이도 동작 확인됨
                # echo loop 방지: 이 메시지가 webhook으로 되돌아올 때 skip하도록 캐시
                from dashboard.blueprints.channeltalk import mark_our_sent
                mark_our_sent(chat_id, text)
                resp = send_manager_message(chat_id, manager_id, text)
                logger.info(f"[ChannelTalk→] 메시지 발신: text={text[:40]!r}, resp_ok={resp is not None}")
                # 이메일 자동 치환 재시도로 성공한 케이스 안내 (2026-07-10 CT2)
                if resp and resp.get('_email_auto_escaped'):
                    try:
                        user_id = event.get('user', '')
                        if user_id:
                            client.chat_postEphemeral(
                                channel=event["channel"],
                                user=user_id,
                                thread_ts=thread_ts,
                                text=(
                                    ':information_source: *이메일 주소가 감지되어 전각 골뱅이(＠) 로 자동 치환해 전송했어요.*\n'
                                    '_채널톡이 이메일 형식을 자동 차단하는 경우가 있어 우회한 거예요._\n'
                                    '_고객 화면에는 정상적인 이메일로 보이니 안심하세요._'
                                ),
                            )
                    except Exception:
                        pass

                # 직원 응답했으니 미배정 알림 큐에서 제거
                from dashboard.services.channeltalk_threads import remove_pending
                remove_pending(chat_id)
                if resp:
                    # 1) 답글에 ✅ — 본인 전송 성공 표시
                    try:
                        client.reactions_add(
                            channel=event["channel"],
                            timestamp=event["ts"],
                            name="white_check_mark",
                        )
                    except Exception:
                        pass
                    # 2) 원본 카드(thread_ts)에 ✅ — 다른 영업도 "처리됨" 한눈에 확인
                    try:
                        client.reactions_add(
                            channel=event["channel"],
                            timestamp=thread_ts,
                            name="white_check_mark",
                        )
                    except Exception:
                        pass
                    logger.info(f"[ChannelTalk→] 슬랙→채널톡 전송 완료 (chat_id={chat_id})")
                else:
                    try:
                        client.reactions_add(
                            channel=event["channel"],
                            timestamp=event["ts"],
                            name="x",
                        )
                    except Exception:
                        pass
                    logger.warning(f"[ChannelTalk→] 슬랙→채널톡 전송 실패 (chat_id={chat_id})")
                    # 매니저에게 명시적 ephemeral 안내 (2026-07-10 CT1)
                    # 리액션 X 만으로는 놓칠 수 있음. 답변 안 갔음을 확실히 인지시킴.
                    try:
                        user_id = event.get('user', '')
                        if user_id:
                            client.chat_postEphemeral(
                                channel=event["channel"],
                                user=user_id,
                                thread_ts=thread_ts,
                                text=(
                                    ':warning: *답변이 고객에게 전송되지 않았어요.*\n'
                                    '채널톡 API 오류로 실패했어요. 잠시 후 답글에 같은 내용을 다시 입력해 주세요.\n'
                                    '_반복 실패 시 관리자에게 문의하세요._'
                                ),
                            )
                    except Exception as ephemeral_exc:
                        logger.debug(f'[ChannelTalk→] ephemeral 실패 (무시): {ephemeral_exc}')
            except Exception as exc:
                logger.error(f"[ChannelTalk→] thread 답글 처리 예외: {exc}", exc_info=True)

    # ④ 인입 알림 메시지의 [방문 요청] 버튼
    # ⓑ [📋 상담하기] 통합 버튼 — 인입 카드 모든 처리 흐름의 단일 진입점
    # 2026-07-10 UX 개선 — modal 열기 handler 를 백그라운드 스레드로 이관.
    #   기존엔 ack() 후 handler 안에서 직접 _open_xxx_modal (views_open) 호출 →
    #   Slack API 지연 + Waitress 큐 대기가 겹치면 3초 초과 → 슬랙에 세모 느낌표.
    #   process_before_response=True 모드에서 Bolt 는 handler 반환 시점에 200 응답 →
    #   백그라운드 스레드로 넘기면 handler 즉시 반환 → 세모 원천 차단.
    #   trigger_id 는 3초 유효하지만 스레드는 즉시 시작하므로 실측상 여유 있음.
    @app.action("button_consult")
    def handle_button_consult(ack, body, client):
        ack()
        def _bg():
            try:
                _open_consult_modal(client, body, from_slash=False)
            except Exception as exc:
                logger.error(f"[SLACK] button_consult 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # 채널톡 카드 [🔗 기존 lead 연결] — 같은 사람이 다른 채널로도 인입했을 때
    @app.action("link_existing_lead")
    def handle_link_existing_lead(ack, body, client):
        ack()
        def _bg():
            try:
                chat_id = body["actions"][0]["value"]
                channel = body["channel"]["id"]
                message_ts = body["message"]["ts"]
                _open_link_lead_modal(client, body, chat_id, channel, message_ts)
            except Exception as exc:
                logger.error(f"[SLACK] link_existing_lead 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.options("link_lead_search")
    def handle_link_lead_options(ack, body):
        """external_select 검색 — 매니저가 입력한 query로 시트 lead 매칭."""
        try:
            query = (body.get("value") or "").strip()
            block_id = (body.get("block_id") or "")
            logger.info(
                f"[SLACK/options] action=link_lead_search block_id={block_id!r} query={query!r}"
            )
            options = _search_leads_for_options(query, limit=30)
            logger.info(f"[SLACK/options] 반환 {len(options)}건")
            ack(options=options)
        except Exception as exc:
            logger.error(f"[SLACK] link lead options 실패: {exc}", exc_info=True)
            try:
                ack(options=[])
            except Exception:
                pass

    @app.view("submit_link_lead")
    def handle_submit_link_lead(ack, body, view, client):
        # 2026-07-11 UX 개선 — 링크 처리(시트 write + slack post 여러 개)가 3초 초과 →
        #   Slack UI 에 "연결하는 데 문제가 발생했습니다" 표시. 실제 처리는 성공했지만
        #   매니저 눈에는 실패로 보임. 검증만 handler 안에서 하고 실제 통합 처리는
        #   background thread 로 이관 + ack() 즉시.
        try:
            metadata = json.loads(view["private_metadata"])
            chat_id = metadata.get("chat_id", "")
            channel = metadata.get("channel", "")
            message_ts = metadata.get("message_ts", "")
            user_id = (body.get("user") or {}).get("id", "")
            state = view["state"]["values"]
            # external_select 결과 — selected_option.value = lead_no
            sel = state.get("target_lead_no", {}).get("link_lead_search", {}).get("selected_option")
            target_lead_no = (sel or {}).get("value", "").strip().upper() if sel else ""
            if not re.match(r"^L-\d{5}$", target_lead_no):
                ack(response_action="errors", errors={
                    "target_lead_no": "검색해서 lead를 선택해주세요"
                })
                return
            ack()
        except Exception as exc:
            logger.error(f"[SLACK] submit_link_lead 검증 실패: {exc}", exc_info=True)
            try:
                ack()
            except Exception:
                pass
            return

        def _bg():
            try:
                target_lead = _find_lead_by_no(target_lead_no)
                if not target_lead:
                    if channel and user_id:
                        try:
                            client.chat_postEphemeral(
                                channel=channel, user=user_id,
                                text=f":warning: `{target_lead_no}` 시트에 없는 lead예요. 다시 시도해주세요.",
                            )
                        except Exception:
                            pass
                    return
                _link_chat_to_existing_lead(
                    client, chat_id, target_lead_no, channel, message_ts,
                    slack_user_id=user_id,
                )
            except Exception as exc:
                logger.error(f"[SLACK] submit_link_lead 백그라운드 실패: {exc}", exc_info=True)
                if channel and user_id:
                    try:
                        client.chat_postEphemeral(
                            channel=channel, user=user_id,
                            text=f":warning: 링크 처리 중 오류: {exc}",
                        )
                    except Exception:
                        pass
        threading.Thread(target=_bg, daemon=True).start()

    # ⓓ /방문 슬래시 명령 — 거래처/기타 방문 직접 등록
    # 2026-07-12 /방문 슬래시 명령어 제거 — 사용 안 함.
    #   상담 모달은 리드 카드 [상담하기] 버튼으로만 진입.

    # ⓒ 통합 상담 모달 제출
    @app.view("submit_consult")
    def handle_submit_consult(ack, body, client, view):
        # 방문 예약일 때만 필수 필드 검증 (유선 상담·문의 드랍 등은 옵션 유지)
        state = view["state"]["values"]
        status = _v(state, "status")
        if status == '방문 예약':
            errors = {}
            visit_date = (_v(state, "visit_date") or '').strip()
            name = (_v(state, "name") or '').strip()
            contact = (_v(state, "contact") or '').strip()
            visit_address = (_v(state, "visit_address") or '').strip()

            def _is_empty(v):
                return not v or v == '-'

            if _is_empty(visit_date):
                errors["visit_date"] = "방문 예약 시 방문 예정일을 선택해주세요."
            if _is_empty(name):
                errors["name"] = "방문 예약 시 이름/상호를 입력해주세요."
            if _is_empty(contact):
                errors["contact"] = "방문 예약 시 연락처를 입력해주세요."
            if _is_empty(visit_address):
                errors["visit_address"] = "방문 예약 시 방문 주소를 입력해주세요."

            if errors:
                ack(response_action="errors", errors=errors)
                return
        # 재상담 신원 덮어쓰기 방어 (2026-07-31 L-03367) — 다른 고객의 완료 카드에
        # 잘못 [재상담] 눌러 기존 리드 고객명/연락처를 덮어쓰는 것 방지. 신원이
        # 바뀌면 경고 배너를 얹어 값 보존 재렌더 → 매니저가 확인 후 재제출해야 진행.
        # (같은 고객 재상담은 pre-fill 그대로라 안 걸림 → 정상 흐름 무마찰)
        try:
            _meta = json.loads(view.get("private_metadata") or "{}")
            if _meta.get("lead_no"):
                _old = _find_lead_by_no(_meta["lead_no"]) or {}
                _block = _consult_block_reason(_old, _meta["lead_no"], status)
                if _block:
                    ack(response_action="errors", errors={"status": _block})
                    return
            if _meta.get("lead_no") and not _meta.get("_identity_confirmed"):
                _idc = _consult_identity_changed(
                    _old, _v(state, "name"), _v(state, "contact"))
                if _old and _idc.get("changed"):
                    ack(response_action="update",
                        view=_build_consult_identity_confirm_view(_meta, state, _idc))
                    return
        except Exception as _gexc:
            logger.warning(f"[SLACK/상담] 신원 확인 게이트 skip (fallback 진행): {_gexc}")
        ack()
        def _bg():
            try:
                _process_consult_submission(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK] submit_consult 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("value")
    def handle_status_change_dispatch(ack, body, client):
        """상담 모달의 처리 유형 변경 시 모달 재렌더링 (라벨/필수 동기화).

        action_id='value' 로 여러 필드가 공유하므로 block_id='status' 인 경우만 처리.
        """
        ack()
        try:
            actions = body.get("actions") or []
            if not actions or actions[0].get("block_id") != "status":
                return
            view = body.get("view") or {}
            state = view.get("state", {}).get("values", {})

            # 현재 상태에서 prefilled 재구성 (사용자가 입력한 값 보존)
            def _cur(bid):
                return (_v(state, bid) or '').strip() if bid in state else ''

            new_status = _cur("status") or '유선 상담'
            prefilled = {
                'visit_type': _cur("visit_type") or '온라인',
                'status': new_status,
                'visit_date': _cur("visit_date"),
                'visit_date_end': _cur("visit_date_end"),
                'name': _cur("name"),
                'contact': _cur("contact"),
                'email': _cur("email"),
                'visit_address': _cur("visit_address"),
                'consultation': _cur("consultation"),
            }
            metadata = view.get("private_metadata", "") or ""
            # info_blocks (인입 정보 section + divider) 유지 — Slack 이 재렌더 후
            # section 에 block_id 자동 부여하는 경우 있어서 block_id 여부로 필터 안 함
            info_blocks = [b for b in view.get("blocks", [])
                          if b.get("type") in ("section", "divider")]

            new_view = _build_consult_view(info_blocks, metadata, prefilled)
            client.views_update(view_id=view["id"], view=new_view)
        except Exception as exc:
            logger.warning(f"[SLACK/상담] 처리 유형 변경 재렌더 실패: {exc}")

    @app.action("button_visit")
    def handle_button_visit(ack, body, client):
        ack()
        def _bg():
            try:
                _open_inquiry_modal(client, body, action='visit')
            except Exception as exc:
                logger.error(f"[SLACK] button_visit 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ⑦ 인입 알림 메시지의 [가격 문의] 버튼
    @app.action("button_price")
    def handle_button_price(ack, body, client):
        ack()
        def _bg():
            try:
                _open_inquiry_modal(client, body, action='price')
            except Exception as exc:
                logger.error(f"[SLACK] button_price 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    # ⑧ 방문 요청 모달 제출
    @app.view("submit_visit")
    def handle_submit_visit(ack, body, client, view):
        ack()
        try:
            _process_visit_submission(client, body, view)
        except Exception as exc:
            logger.error(f"[SLACK] submit_visit 실패: {exc}", exc_info=True)

    # ⑨ 가격 문의 모달 제출
    @app.view("submit_price")
    def handle_submit_price(ack, body, client, view):
        ack()
        try:
            _process_price_submission(client, body, view)
        except Exception as exc:
            logger.error(f"[SLACK] submit_price 실패: {exc}", exc_info=True)

    # 2026-07-12 전화 문의 등록 기능 전체 제거 — 사용 안 함.
    #   전화 문의는 별도 슬랙 워크플로 앱 '전화문의 등록하기' 로 이관.
    #   제거: /전화 슬래시 · button_phone 버튼 · phone_inquiry_shortcut App Shortcut
    #        · submit_phone view · _open_phone_modal · _post_phone_setup_message
    #        · _process_phone_submission 헬퍼

    # #방문_일정 카드의 [✏️ 방문일 수정] / [🗑️ 방문 취소] 액션은
    # 방문 일정 알림 봇(_visit_slack_app)이 처리 — _register_visit_handlers 참조

    # /공사확정 + submit_project는 별도 공사 봇이 처리 (_init_project_slack_app)
    # /as + 사후 관리 흐름은 별도 A/S 봇이 처리 (_init_as_slack_app)

    logger.info(
        "[SLACK] 메인 봇 핸들러 등록 완료: app_mention, message(DM), "
        "button_visit, button_price, submit_visit, submit_price"
    )


# 정산 처리 완료 = 체크 리액션 → 자동 고정 해제 (2026-07-28)
# 사용자 요구: ✅(white_check_mark)만, 경영지원이 눌렀을 때만.
_SETTLE_DONE_REACTIONS = {'white_check_mark'}  # ✅ 만
# 정산 승인자 Slack ID 들 — 황샛별 + KiKO·JW·YG(2026-10-29~). 명단은 settlement_checkers 한곳.
from dashboard.services.settlement_checkers import checker_ids as _settlement_checker_ids
_SETTLEMENT_CHECKER_IDS = _settlement_checker_ids()


def _settle_check_unpins(msg: Optional[dict], user: str) -> bool:
    """체커의 ✅가 이 정산 글의 고정을 풀어도 되는지.

    매입 계산서 회신 요청('11/06 G 79,200원 강원포장 회신 바랍니다.')은 매니저가 ✅로 "내 거래처"라고
    답한다. 체커인 매니저(JW 등)의 ✅까지 처리 완료로 보면 경영지원 처리 전에 고정이 풀림
    (2026-11-06 강원포장, JW ✅ 40초 뒤 해제). 회신 요청 글은 올린 사람(경영지원)의 ✅만 완료.
    글을 못 읽었으면(None) 예전처럼 푼다.
    """
    if not msg:
        return True
    from dashboard.services.pin_remind import is_invoice_request, is_deposit, _msg_full_text
    text = _msg_full_text(msg)
    if is_invoice_request(text) and not is_deposit(text):
        return bool(user) and user == msg.get('user')
    return True

# ── 공사 금액/부가세 수정 요청 (경영지원 ✅ 반영) ────────────────────────────
# 금액·부가세는 즉시 반영 대신 #영업_관리 요청 카드 발송 → 황샛별 ✅ 시 시스템이 반영.
# (PM 어드민의 '금액 변경은 어드민만' 사상. 오직 황샛별 ✅ 에서만 금액 확정.)
_AMOUNT_EDIT_FIELDS = ('총액 1', '부가세')


def _norm_edit_val(v) -> str:
    """공사 수정 diff 비교용 정규화 — '-'·빈문자·공백을 모두 빈값으로 취급.

    시트에 '-' 로 저장된 필드(도급 구분·시공자 등)가 모달 빈칸('') 제출과
    거짓 diff 나서 불필요한 '공사 내용 수정 알림' 카드 + '-'→'' 덮어쓰기를
    유발하던 것 방지 (2026-08-07 R3906-TH). 실제 값 변경/삭제는 그대로 감지.
    """
    s = str(v).strip() if v is not None else ''
    return '' if s == '-' else s


# ── 공사 수정 창: 연 때 값 기억 (2026-11-16 상태 머신 점검 A7) ──
#   예전엔 제출 때 '지금 캐시'와 비교해 다른 칸을 모두 썼다 → 창을 열어 둔 사이 다른 사람이 바꾼 칸이
#   창의 옛 값으로 되돌아감. 이제 창을 연 때 값(지문)을 private_metadata 에 넣어 두고
#   ① 직원이 실제로 바꾼 칸만 쓰고 ② 그 칸을 그 사이 다른 사람도 바꿨으면 저장하지 않는다.
_EDIT_FORM_FIELDS = ('거래처명', '공사 내용', '도급 구분', '시공자', '총액 1', '부가세', '공사 시작', '공사 종료')


def _edit_fp(s) -> str:
    import hashlib
    return hashlib.sha1(str(s if s is not None else '').encode('utf-8')).hexdigest()[:12]


def _edit_form_snapshot(project: dict) -> dict:
    """공사 수정 창에 미리 채우는 값과 같은 모양으로 정규화한 칸별 값 (창 열 때·제출 때 같은 규칙)."""
    def _val(field):
        v = (project or {}).get(field, '')
        return '' if v in (None, '-', 'None') else str(v).strip()

    from dashboard.services.partner_names import card_partner as _cp
    partner = _cp(_val('거래처명'))
    partner = '' if partner == '-' else partner[:75]
    ct = [t.strip() for t in re.split(r'[,/]', _val('도급 구분')) if t.strip()]
    cr = [n.strip() for n in re.split(r'[,/]', _val('시공자')) if n.strip()]
    amt = ''
    raw_amt = (project or {}).get('총액 1', '')
    if raw_amt not in (None, '', '-'):
        try:
            amt = str(int(float(str(raw_amt).replace(',', '').strip())))
        except (ValueError, TypeError):
            amt = str(raw_amt).strip()
    vat_raw = (project or {}).get('부가세')
    vat = (vat_raw is True or vat_raw == 1
           or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1')))
    start, end = _val('공사 시작'), _val('공사 종료')
    return {
        '거래처명': partner,
        '공사 내용': _norm_edit_val(_val('공사 내용')),
        '도급 구분': ', '.join(t for t in ct if t in _CONTRACT_TYPE_OPTIONS),
        '시공자': ', '.join(cr),
        '총액 1': amt,
        '부가세': 'Y' if vat else 'N',
        '공사 시작': start[:10] if len(start) >= 10 else '',
        '공사 종료': end[:10] if len(end) >= 10 else '',
    }


def _edit_form_base(project: dict) -> dict:
    return {f: _edit_fp(v) for f, v in _edit_form_snapshot(project).items()}


def _edit_form_changes(base: dict, submitted: dict, current: dict):
    """(직원이 바꾼 칸, 그 사이 남도 바꿔 부딪힌 칸). submitted 값 None = '비워 두면 안 바꿈' 칸이 빈칸."""
    changed, conflicts = set(), []
    cur = _edit_form_snapshot(current)
    for f in _EDIT_FORM_FIELDS:
        sub = submitted.get(f)
        if sub is None or f not in base or _edit_fp(sub) == base[f]:
            continue
        changed.add(f)
        if _edit_fp(cur[f]) != base[f] and sub != cur[f]:
            conflicts.append(f)
    return changed, conflicts


def _amt_int(v) -> int:
    """금액 문자열/숫자를 정수로 정규화 (콤마·공백·빈값 방어). 반영 여부 비교용."""
    try:
        return int(float(str(v).replace(',', '').strip() or 0))
    except (ValueError, TypeError):
        return 0


def _amount_request_applied(proj, before: dict, updates: dict):
    """금액 요청이 실제로 시트/캐시에 반영됐는지 판정.

    요청 필드(총액 1·부가세) 중 하나라도 요청 전(before) 값과 달라졌으면 반영됨(True).
    proj(레코드) 없으면 None(확인 불가 → 호출부는 차단하지 않음). 전부 그대로면 False.
    실제 반영값이 요청값과 달라도(경영지원 재량 조정) '변경됨'이면 반영으로 인정.
    """
    if proj is None:
        return None
    before = before or {}
    updates = updates or {}
    if '총액 1' in updates and _amt_int(proj.get('총액 1')) != _amt_int(before.get('총액 1')):
        return True
    if '부가세' in updates and _vat_is_sep(proj.get('부가세')) != _vat_is_sep(before.get('부가세')):
        return True
    return False


def _slack_esc_txt(v) -> str:
    """슬랙 mrkdwn 에 넣을 시트·리드·OCR 값 — & < > 이스케이프(lead_helpers.slack_esc, 11-14 보안 점검 3차)."""
    from dashboard.services.lead_helpers import slack_esc
    return slack_esc(v)


def _site_head_lines(project: dict) -> list:
    """#영업_관리 카드·경영지원 DM 머리 — 공사 확정 카드와 같게 거래처명(온라인·전화 같은 분류값이면 생략) +
    사업자명(나눠 내는 공사는 두 사람). 예전엔 사업자명만 있어 등록증 전 고객은 '사업자명 : -'로 현장을 못 찾았음
    (2026-10-28 점검)."""
    from dashboard.services.partner_names import card_partner
    from dashboard.services.payer_split import biz_display
    project = project or {}
    partner = card_partner(project.get('거래처명'))
    biz = (str(biz_display(project) or project.get('사업자명') or '-')).strip() or '-'
    return (([f'🤝 거래처명 : {_slack_esc_txt(partner)}'] if partner else [])
            + [f'🏢 사업자명 : {_slack_esc_txt(biz)}'])


def _site_head_text(project: dict) -> str:
    return '\n'.join(_site_head_lines(project))


def _vat_is_sep(v) -> bool:
    """부가세 값(bool/str/int) → VAT 별도 여부."""
    return v is True or (isinstance(v, str) and v.strip().upper() in ('TRUE', 'Y', 'YES', '1')) or v == 1


def _apply_consult_to_original_block(clean_text: str, visit_address: str,
                                     addr_failed: bool, contact: str) -> str:
    """상담 완료 카드의 회색 원본(코드블록 평문)에 상담 중 받은 주소·연락처 반영.

    당근/홈페이지는 인입 블록에 주소가 있어 원본/변환으로 갱신, 카카오톡/채널톡은 주소 줄이
    없어 '문의 내용' 앞에 새 줄 삽입(2026-09-20). 원본/변환 주소가 이미 있으면 삽입 안 함
    (2026-09-21 L-04065 중복 3줄). 연락처 줄은 값만 교체(2026-09-14 L-04001).
    재문의 칸(이전 문의의 방문 주소·문의 내용)은 건드리지 않게 이번 문의 본문('문의시간' 줄)
    부터만 찾는다 — 재문의 칸 '방문 주소 : -' 가 먼저 걸려 이번 주소로 덮이던 버그
    (2026-10-08 L-04199). 볼드·하이라이트 금지, 라인 접두('>'/'&gt;') 보존.
    """
    body_pos = 0
    m_rep = re.search(r'재문의 감지', clean_text)
    if m_rep:
        m_body = re.compile(r'(?m)^(?:&gt;|>)?\s*문의시간\s*:').search(clean_text, m_rep.end())
        if m_body:
            body_pos = m_body.start()
    if visit_address and visit_address != '-':
        conv = re.sub(r'\s+', ' ', visit_address).strip()
        badge = '  ⚠️ [주소 확인 필요]' if addr_failed else ''
        m_addr = re.compile(r'(?m)^(&gt;|>)?\s*방문 주소\s*:\s*(.+)$').search(clean_text, body_pos)
        if m_addr:
            pfx = m_addr.group(1) or ''
            orig = re.sub(r'\s*(?:⚠️|:warning:)?\s*\[[^\]]+\]\s*$', '', m_addr.group(2)).strip()
            if orig and re.sub(r'\s+', '', orig) != re.sub(r'\s+', '', conv):
                line = f'{pfx}원본 주소 : {orig}\n{pfx}변환 주소 : {conv}{badge}'
            else:
                line = f'{pfx}방문 주소 : {conv}{badge}'
            clean_text = clean_text[:m_addr.start()] + line + clean_text[m_addr.end():]
        elif not re.compile(r'(?m)^(?:&gt;|>)?\s*(?:원본|변환) 주소\s*:').search(clean_text, body_pos):
            m_iq = re.compile(r'(?m)^((?:&gt;|>)?)\s*문의 내용\s*:').search(clean_text, body_pos)
            if m_iq:
                pfx = m_iq.group(1) or ''
                clean_text = (clean_text[:m_iq.start()] + f'{pfx}방문 주소 : {conv}{badge}\n'
                              + clean_text[m_iq.start():])
    if contact:
        m_ph = re.compile(r'(?m)^(&gt;|>)?\s*(?:고객 )?연락처\s*:\s*.+$').search(clean_text, body_pos)
        if m_ph:
            clean_text = (clean_text[:m_ph.start()] + f'{m_ph.group(1) or ""}연락처 : {contact}'
                          + clean_text[m_ph.end():])
    return clean_text


def _vat_off_paid_warning(project: dict, amount_updates: dict) -> str:
    """'VAT 별도 → 없음' 요청인데 이미 입금된 프로젝트면 경고 줄, 아니면 ''.

    2026-10-07 경영지원 요청: 계산서 발행 예정이던 건을 고객이 입금 후 현금거래로
    바꾸는 경우 — 반영 전에 받은 금액·발행된 계산서를 확인하도록 요청 카드에 표시.
    """
    if '부가세' not in (amount_updates or {}):
        return ''
    if not _vat_is_sep(project.get('부가세')) or _vat_is_sep(amount_updates.get('부가세')):
        return ''
    paid = []
    for stage in ('계약금', '중도금', '잔금'):
        amt = _amt_int(project.get(stage))
        if amt > 0:
            inv = str(project.get(f'{stage} 계산서') or '').strip()
            paid.append(f"{stage} {amt:,}원" + (f"(계산서 {inv})" if inv and inv != '-' else ''))
    if not paid:
        return ''
    return (f"⚠️ *이미 입금된 프로젝트* — {' · '.join(paid)}\n"
            f"      받은 금액과 세금계산서 발행 여부를 확인한 뒤 반영해주세요.")


def _invoice_client():
    """세금계산서 관리 알림 봇 WebClient. 미가용 시 None."""
    global _invoice_slack_app
    if _invoice_slack_app is None:
        try:
            _init_invoice_slack_app()
        except Exception:
            pass
    return _invoice_slack_app.client if _invoice_slack_app is not None else None


def _project_client():
    """공사 현황 알림 봇 WebClient (공사 정보 수정 카드 발송/수정용). 미가용 시 None.

    금액 수정 요청 카드는 '공사' 건이므로 공사봇 명의로 발송·갱신.
    ✅(reaction_added) 이벤트는 계산서봇이 수신하지만, 카드 chat_update 는
    카드를 올린 공사봇 클라이언트로 해야 함(같은 봇만 자기 메시지 수정 가능).
    """
    global _project_slack_app
    if _project_slack_app is None:
        try:
            _init_project_slack_app()
        except Exception:
            pass
    return _project_slack_app.client if _project_slack_app is not None else None


def _dm_client():
    """개인 DM 발송용 WebClient — im:write 있는 메인봇 토큰 사용.

    계산서봇·공사봇은 im:write 가 없어 conversations.open(DM 개설) 불가.
    12-04: 공용 알림 봇(SLACK_NOTIFY_BOT_TOKEN, im:write)으로 보낸다 — 토큰이 없으면 메인봇.
    """
    from slack_sdk import WebClient
    from dashboard.services.slack_notify_bot import notify_bot_token
    tok = notify_bot_token()   # 12-04: 공용 알림 봇(없으면 메인봇) — 메인봇은 온라인 문의 전용
    return WebClient(token=tok) if tok else None


def _maybe_auto_pin_settlement(client, channel: str, msg: dict) -> None:
    """정산 요청 메시지(입금내역·세금계산서)면 자동 고정(pin).

    #영업_관리 top-level 메시지 대상. 계좌번호(452/255/352) or 세금계산서 양식
    (MM/DD G/R 금액원 거래처) 매칭 시 pin. 처리는 담당자가 고정 해제로.
    """
    from dashboard.services.pin_remind import is_settlement_message, _msg_full_text
    text = _msg_full_text(msg)
    if not is_settlement_message(text):
        return
    ts = msg.get('ts')
    if not ts:
        return
    # 메시지당 1회만 자동 고정 — 담당자가 처리 후 해제한 걸 편집·언펄(message_changed)로
    # 재고정하지 않도록 Redis nx 가드 (90일).
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(f'settlement_pin_seen:{channel}:{ts}', '1', nx=True, ex=60 * 60 * 24 * 90):
            return
    except Exception:
        pass
    try:
        client.pins_add(channel=channel, timestamp=ts)
        logger.info(f'[SLACK/정산핀] 자동 고정: ts={ts} | {text[:40]!r}')
    except Exception as exc:
        if 'already_pinned' in str(exc):
            return
        logger.warning(f'[SLACK/정산핀] pins.add 실패 (ts={ts}): {exc}')
    _maybe_post_pinv_prompt(client, channel, ts, text)


def _pinv_enabled() -> bool:
    """매입 계산서 [📍 현장 지정] 켜짐 여부 — 계산서봇 앱에 Options Load URL 설정 후 켠다."""
    return os.getenv('PURCHASE_INVOICE_ASSIGN_ENABLED', 'false').strip().lower() == 'true'


def _maybe_post_pinv_prompt(client, channel: str, ts: str, text: str) -> None:
    """#영업_관리 매입 계산서 확인 요청 글이면 스레드에 [📍 현장 지정] 버튼 (2026-10-30).

    호출부(_maybe_auto_pin_settlement)가 글당 1회 Redis nx 가드를 이미 통과한 뒤라 중복 없음.
    입금 문자(계좌번호)는 대상 아님.
    """
    if not _pinv_enabled():
        return
    if channel != os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip():
        return
    from dashboard.services.pin_remind import is_invoice_request, is_deposit
    if not is_invoice_request(text) or is_deposit(text):
        return
    from dashboard.services import purchase_invoice_assign as pinv
    parsed = pinv.parse_invoice_post(text)
    if not parsed:
        return
    try:
        r = client.chat_postMessage(
            channel=channel, thread_ts=ts,
            text='어느 프로젝트 건인지 지정해 주세요.',
            blocks=pinv.prompt_blocks(channel, ts, parsed))
        logger.info(f'[SLACK/현장지정] 버튼 게시: ts={ts} | {pinv.post_summary(parsed)}')
        try:   # 자금집행 창에서 이 계산서를 골라 지정하면 이 버튼 메시지도 정리하려고 위치를 기억
            from dashboard.utils.redis_client import get_redis_client
            get_redis_client().redis.set(_pinv_prompt_key(channel, ts), r['ts'], ex=180 * 86400)
        except Exception as exc:
            logger.debug(f'[SLACK/현장지정] 버튼 위치 기억 실패(무시): {exc}')
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 버튼 게시 실패 (ts={ts}): {exc}')


def _pinv_deny(body: dict, view: Optional[dict] = None) -> str:
    """[📍 현장 지정]·[✏️ 다시 지정] 막을 이유(문구), 괜찮으면 ''.

    11-14 보안 점검 4차: 기능을 꺼도(PURCHASE_INVOICE_ASSIGN_ENABLED=false) 자금집행 창에서 계산서를 고르면 글 스레드에
    [✏️ 다시 지정]이 붙고, 누구나 눌러 결재와 다른 현장으로 장부를 덮거나 반려된 글로 새 결재를 올릴 수 있었다."""
    if not _pinv_enabled():
        return '계산서 글의 프로젝트 지정은 지금 쓰지 않아요. 프로젝트가 틀렸으면 자금집행 결재의 [✏️ 수정하기]나 경영지원에 말씀해 주세요.'
    uid = (body.get('user') or {}).get('id', '')
    from dashboard.services import e_approval as ea
    allowed = set(ea.approver_ids()) | set(ea.final_approver_ids()) | set(ea.executor_ids()) | set(_SETTLEMENT_CHECKER_IDS)
    if uid in allowed:
        return ''
    try:
        from dashboard.services import purchase_invoice_assign as pinv
        if view is not None:
            meta = json.loads(view.get('private_metadata') or '{}')
        else:
            meta = json.loads(((body.get('actions') or [{}])[0]).get('value') or '{}')
        cur = pinv.get_assignment(meta.get('ch', ''), meta.get('ts', ''))
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 지정 기록 확인 실패: {exc}')
        return '지정 기록을 확인하지 못했어요. 잠시 뒤 다시 눌러 주세요.'
    if not cur:   # 처음 지정은 매니저 누구나(켜져 있을 때)
        return ''
    if cur.get('assigned_by') == uid:
        return ''
    return '다시 지정은 처음 지정한 사람이나 경영지원만 할 수 있어요.'


def _pinv_project_rec(code: str):
    """프로젝트 코드 → 공사현황 레코드(없으면 None). 프로젝트0·공통비는 None.

    모달을 그릴 때마다 부르므로 get_project_records(4,300행 전체 변환 0.27초, 캐시가 비면 10초)
    대신 캐시 DataFrame 한 행 + 직전 자료 허용 — _intake_split_payers 와 같은 수법(2026-11-17 실측
    268ms → 52ms). 쓰는 쪽(project_display·_intake_option_label)은 주소·상호 같은 글자 칸만 본다.
    """
    from dashboard.services import purchase_invoice_assign as pinv
    if not code or code in pinv.SPECIAL_LABELS:
        return None
    try:
        import pandas as pd
        from dashboard.services.project_service import load_data
        df = load_data(stale_ok=True)
        if not isinstance(df, pd.DataFrame) or df.empty or '프로젝트 코드' not in df.columns:
            return None
        sub = df[df['프로젝트 코드'].astype(str).str.strip() == str(code).strip()]
        if sub.empty:
            return None
        row = sub.iloc[0]
        return row.where(pd.notna(row), None).to_dict()
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 프로젝트 조회 실패 ({code}): {exc}')
    return None


def _open_pinv_modal(client, body) -> None:
    """[📍 현장 지정]/[✏️ 다시 지정] → placeholder 모달 먼저(3초 trigger 만료 방지) → 내용 채움."""
    from dashboard.services import purchase_invoice_assign as pinv
    v = json.loads(body['actions'][0]['value'])
    meta = {'ch': v['ch'], 'ts': v['ts'], 'click_ts': body['message']['ts'], **{
        k: v.get(k) for k in ('d', 'g', 'a', 'p', 'c') if k != 'c' or v.get('c')}}
    resp = client.views_open(trigger_id=body['trigger_id'], view={
        'type': 'modal', 'callback_id': pinv.CALLBACK_SUBMIT,
        'title': {'type': 'plain_text', 'text': '프로젝트 지정'},
        'close': {'type': 'plain_text', 'text': '취소'},
        'private_metadata': json.dumps(meta),
        'blocks': [{'type': 'section', 'text': {
            'type': 'mrkdwn', 'text': ':hourglass_flowing_sand: 불러오는 중...'}}],
    })
    view_id = resp['view']['id']
    client.views_update(view_id=view_id, view=_pinv_modal_for(meta, transfer=False))


def _pinv_project_option(code: str):
    from dashboard.services import purchase_invoice_assign as pinv
    if not code:
        return None
    if code in pinv.SPECIAL_LABELS:
        label = pinv.SPECIAL_LABELS[code][:75]
    else:
        rec = _pinv_project_rec(code) or {}
        label = _intake_option_label(code, str(rec.get('사업자명') or ''), str(rec.get('현장 주소') or ''))
    return {'text': {'type': 'plain_text', 'text': label}, 'value': code}


def _pinv_modal_for(meta: dict, transfer: bool) -> dict:
    """현장 지정 모달 전체 — 기존 지정·이미 올린 자금집행·먼저 올린 같은 건 후보를 반영.

    meta 를 고친다(먼저 올린 자금집행 후보가 있으면 link_aid)."""
    from dashboard.services import purchase_invoice_assign as pinv
    from dashboard.services import e_approval as ea
    parsed = pinv.parsed_from_value(meta)
    current = approval = candidate = payee = None
    branches: list = []
    try:
        current = pinv.get_assignment(meta['ch'], meta['ts'])
        approval = ea.find_by_origin(meta['ch'], meta['ts'])
        if approval and approval['status'] in (ea.REJECTED, ea.CANCELLED):
            approval = None  # 반려·취소됐으면 다시 올릴 수 있게
        if not approval:
            candidate = ea.find_unlinked_match(parsed['grn'], parsed['amount'], parsed['partner'],
                                               parsed.get('code') or '')
        if transfer:
            branches = ea.known_accounts(parsed['partner'])
            saved = ea.lookup_payee(parsed['partner'])
            if branches:
                # 지점마다 계좌가 다른 거래처 — 지난번 계좌(다른 지점일 수 있음)는 채우지 않고, 고른 지점 계좌만(11-18)
                br = meta.get('br')
                hit = next((r for r in branches if r['account'] == br), None) if br else None
                payee = ({'payee_name': (saved or {}).get('payee_name') or parsed['partner'],
                          'bank': hit.get('bank') or '', 'account': hit['account']} if hit else None)
            else:
                payee = saved
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 기존 기록 조회 실패: {exc}')
    meta.pop('link_aid', None)
    base = current
    if candidate:
        meta['link_aid'] = candidate['id']
        if not current:  # 먼저 올린 자금집행의 현장·분류로 미리 채움
            base = {'project_code': candidate['project_code'], 'cost_category': candidate['cost_category'],
                    'memo': ''}
    code = (base or {}).get('project_code', '')
    if not code and parsed.get('code') and _pinv_project_rec(parsed['code']):
        code = parsed['code']   # 계산서 글에 적힌 공사 코드로 미리 고름(11-09 #6)
    init_opt = _pinv_project_option(code)
    return pinv.modal_view(parsed, meta, base, init_opt, transfer=transfer, payee=payee,
                           approval=approval, candidate=candidate, branches=branches)


def _pinv_code_mismatch_once(view, code: str) -> str:
    """계산서 글에 적힌 공사 코드와 다른 현장을 고르면 처음 한 번만 막고 알린다(11-09 #6 G4160→G4155).
    같은 창에서 [지정]을 다시 누르면 통과 — 글의 코드가 틀린 경우도 있어서."""
    from dashboard.services import purchase_invoice_assign as pinv
    try:
        meta = json.loads(view.get('private_metadata') or '{}')
        want = pinv.parsed_from_value(meta).get('code') or ''
        if not (want and code) or want == code.upper():
            return ''
        from dashboard.utils.redis_client import get_redis_client
        r = get_redis_client().redis
        key = f"pinv_code_warn:{view.get('id', '')}:{code}"
        if r.get(key):
            return ''
        r.set(key, '1', ex=3600)
        return f'계산서 글에는 {want}로 적혀 있어요. 이 프로젝트가 맞으면 [지정]을 한 번 더 눌러 주세요.'
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 코드 대조 실패(무시): {exc}')
        return ''


def _pinv_grn_mismatch_once(view, code: str) -> str:
    """계산서가 발행된 법인(G/R)과 고른 현장의 법인이 다르면 처음 한 번만 막고 알린다 (2026-11-17 KiKO).

    계산서 글은 '이거 어느 현장 건이냐'고 묻는 글이라 현장은 지정할 때 비로소 정해진다. 그래서 계산서를
    잘못된 법인 앞으로 받은 것도 이 순간에야 드러난다(수정세금계산서를 받아야 하는 건). 한 법인이 사서
    다른 법인 공사에 쓰는 경우도 있어 막지 않고 한 번만 묻는다. 창에서 G/R 은 고칠 수 없으므로
    자금집행 창의 grn_mismatch 와 문구가 다르다."""
    from dashboard.services import purchase_invoice_assign as pinv
    from dashboard.services import e_approval as ea
    try:
        meta = json.loads(view.get('private_metadata') or '{}')
        inv = (pinv.parsed_from_value(meta).get('grn') or '').strip()[:1].upper()
        want = ea.grn_from_code(code)       # 프로젝트0·공통비는 '' — 묻지 않는다
        if not want or inv not in ('G', 'R') or want == inv:
            return ''
        from dashboard.utils.redis_client import get_redis_client
        r = get_redis_client().redis
        key = f"pinv_grn_warn:{view.get('id', '')}:{code}"
        if r.get(key):
            return ''
        r.set(key, '1', ex=3600)
        return (f'이 계산서는 {inv}({ea.GRN_BIZ[inv]}) 앞으로 발행됐는데 {code}는 '
                f'{ea.GRN_BIZ[want]} 현장이에요. 계산서를 잘못 받은 게 아닌지 확인해 주세요. '
                '맞으면 [지정]을 한 번 더 눌러 주세요.')
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 사업자 대조 실패(무시): {exc}')
        return ''


_PINV_EXPAND_NOTE = ('💸 이체 칸이 열렸어요. 아래 계좌·내용을 확인하고 [지정]을 한 번 더 눌러 주세요. '
                     '(「이체 필요」를 체크하면 칸이 열리기까지 1~2초 걸려요)')


def _pinv_expand_if_loading(view) -> Optional[dict]:
    """「이체 필요」를 체크했는데 이체 칸이 아직 없는 창으로 제출했으면 펼친 창(입력값 유지 + 안내)을, 아니면 None.

    체크하면 서버가 창을 다시 그려 이체 칸을 펼치는데 1~2초 걸린다. 그 사이 [지정]을 누르면 지정만 되고
    자금집행은 조용히 안 올라갔다(11-26 KiKO — 매니저들이 자주 그랬고 나중에 다시 지정했다)."""
    from dashboard.services import purchase_invoice_assign as pinv
    vals = (view.get('state') or {}).get('values') or {}
    if not pinv.transfer_requested(vals) or 'payee_name' in vals:
        return None
    try:
        meta = json.loads(view.get('private_metadata') or '{}')
        meta['tc'] = 'yes'
        meta.pop('tc_need', None)
        new = _pinv_modal_for(meta, transfer=True)
        _carry_state(new, vals)
        new['blocks'].insert(0, {'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': _PINV_EXPAND_NOTE}]})
        return new
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 제출 때 이체 칸 펼치기 실패: {exc}')
        return None


def _pinv_need_choice(view) -> Optional[dict]:
    """「이체 필요 / 이체 안 함」을 안 고르고 [지정]을 눌렀으면 같은 창(입력값 유지 + 고르라는 안내), 아니면 None.
    12-02 부장님: 체크 상자 하나라 빠뜨리고 지정만 해, 경영지원이 이체를 기다리다 묻는 일이 계속 생겼다."""
    from dashboard.services import purchase_invoice_assign as pinv
    vals = (view.get('state') or {}).get('values') or {}
    if not pinv.view_has_transfer_choice(view) or pinv.transfer_choice(vals):
        return None
    try:
        meta = json.loads(view.get('private_metadata') or '{}')
        meta['tc_need'] = 1
        meta.pop('tc', None)
        new = _pinv_modal_for(meta, transfer=False)
        _carry_state(new, vals)
        return new
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 이체 고르기 안내 창 실패: {exc}')
        return None


def _carry_state(view: dict, vals: dict) -> None:
    """새로 그린 창에 지금까지 고르고 적은 값을 초기값으로 옮긴다(고르기·글 칸)."""
    for b in view.get('blocks') or []:
        el = b.get('element') or {}
        st = (vals.get(b.get('block_id')) or {}).get(el.get('action_id')) or {}
        if st.get('selected_option'):
            el['initial_option'] = st['selected_option']
        elif st.get('value'):
            el['initial_value'] = st['value']


def _validate_pinv_submit(view) -> dict:
    """제출 직후 동기 검사 — 「이체 필요」면 이체 칸·전자결재 봇 설정 확인. {block_id: 문구}"""
    from dashboard.services import purchase_invoice_assign as pinv
    from dashboard.services import e_approval as ea
    vals = view['state']['values']
    _code = (((vals.get('project') or {}).get(pinv.ACTION_PROJECT) or {}).get('selected_option') or {}).get('value') or ''
    _cost = (((vals.get('cost') or {}).get('cost') or {}).get('selected_option') or {}).get('value') or ''
    _ce = pinv.cost_project_error(_cost, _code)
    if _ce:   # 공통비 분류는 공통비 현장에만(11-06)
        return {'cost': _ce}
    _warn = _pinv_code_mismatch_once(view, _code) or _pinv_grn_mismatch_once(view, _code)
    if _warn:
        return {'project': _warn}
    if not pinv.transfer_requested(vals) or 'payee_name' not in vals:
        return {}
    # 「이체 필요」면 '내용'은 필수 — 최종 승인(JW·YG)이 왜 나가는 돈인지 보고 판단한다(11-09 KiKO).
    #   자금집행 창과 달리 이 창의 메모는 선택 칸이라 내용이 빈 결재가 올라갈 수 있었다(2026-11-17)
    if not (((vals.get('memo') or {}).get('memo') or {}).get('value') or '').strip():
        return {'memo': '이체 결재에는 무엇을 왜 쓴 돈인지 적어 주세요. (예: 실외기 반입 크레인)'}

    def _t(bid):
        return ea.field_value(vals, bid)   # 은행은 고르기 칸(11-05)
    errs = ea.validate_transfer(_t('payee_name'), _t('bank'), _t('account'))
    if not errs:
        from dashboard.blueprints.slack_eapproval import is_configured
        if not is_configured():
            errs['account'] = '전자결재 봇이 아직 설정되지 않았어요. 관리자에게 알려 주세요.'
    if not errs:
        # 창을 연 뒤 다른 사람이 같은 계산서·같은 건으로 결재를 올렸으면 막는다(11-06 검수 — 두 번 이체 방지)
        try:
            meta = json.loads(view.get('private_metadata') or '{}')
            parsed = pinv.parsed_from_value(meta)
            ap = ea.find_by_origin(meta.get('ch', ''), meta.get('ts', ''))
            if not (ap and ap['status'] not in (ea.REJECTED, ea.CANCELLED)):
                ap = ea.find_unlinked_match(parsed.get('grn') or '', int(parsed.get('amount') or 0),
                                            parsed.get('partner') or '', parsed.get('code') or '')
            if ap:
                errs['account'] = (f"{ea.title(ap)}({ea.initial(ap.get('requester_name'))})이 이미 올라와 있어요. "
                                   '「이체 필요」 체크를 풀고 지정만 해 주세요.')
        except Exception as exc:
            logger.warning(f'[SLACK/현장지정] 중복 결재 확인 실패: {exc}')
    return errs


def _process_pinv_submit(client, body, view) -> None:
    """현장 지정 제출 → 장부 저장 → 스레드 답글(처음)·수정(다시 지정) → 버튼 정리 → 고정 해제."""
    from dashboard.services import purchase_invoice_assign as pinv
    meta = json.loads(view.get('private_metadata') or '{}')
    ch, ts, click_ts = meta['ch'], meta['ts'], meta.get('click_ts')
    vals = view['state']['values']
    code = ((vals['project'][pinv.ACTION_PROJECT].get('selected_option') or {}).get('value') or '').strip()
    cost = ((vals['cost']['cost'].get('selected_option') or {}).get('value') or '').strip()
    memo = (vals['memo']['memo'].get('value') or '').strip()
    uid = (body.get('user') or {}).get('id', '')
    name = _resolve_intake_manager_name(uid) or uid
    parsed = pinv.parsed_from_value(meta)

    row = pinv.save_assignment(ch, ts, parsed, code, cost, memo, uid, name)
    line = pinv.project_display(code, _pinv_project_rec(code))

    # 자금집행 — ①먼저 올린 같은 건이 있으면 이 계산서를 연결 ②「이체 필요」면 새 결재
    from dashboard.services import e_approval as ea
    extra = ''
    if meta.get('link_aid'):
        ea.link_origin(int(meta['link_aid']), ch, ts)
        linked = ea.get(int(meta['link_aid']))
        if linked:
            extra = f"💸 {ea.title(linked)} ({ea.initial(linked.get('requester_name'))})에 연결 — {ea.STATUS_LABELS[linked['status']][1]}"
            # 계산서를 골라 올린 결재와 같게 — 사진을 카드 스레드에 붙이고 작성자도 카드에 남긴다.
            #   연결만 하고 사진을 안 붙여, 증빙은 '전자계산서'인데 댓글이 빈 카드가 됐다 (2026-11-17 #45)
            from dashboard.blueprints.slack_eapproval import post_invoice_files
            threading.Thread(target=post_invoice_files, args=(linked,), daemon=True).start()
    elif pinv.transfer_requested(vals) and 'payee_name' in vals:
        def _t(bid):
            return ea.field_value(vals, bid)   # 은행은 고르기 칸(11-05)
        ev = ((vals.get('evidence') or {}).get('evidence') or {}).get('selected_option') or {}
        urg = ((vals.get('urgency') or {}).get('urgency') or {}).get('selected_option') or {}
        from dashboard.blueprints.slack_eapproval import start_from_invoice
        try:
            ap = start_from_invoice(uid, name, ch, ts, parsed, code, cost, memo, ev.get('value') or '전자계산서',
                                    _t('payee_name'), _t('bank'), _t('account'), urg.get('value') or '일반')
            extra = f"💸 {ea.title(ap)} 결재 올림 — {ea.STATUS_LABELS[ap['status']][1]}"
        except Exception as exc:
            logger.error(f'[SLACK/현장지정] 자금집행 결재 시작 실패: {exc}', exc_info=True,
                         extra={'force_alert': True})
            extra = ('⚠️ 현장은 지정됐지만 자금집행 결재는 올라가지 않았어요. '
                     '[✏️ 다시 지정]에서 「이체 필요」를 다시 체크해 주세요.')

    elif pinv.transfer_choice(vals) == 'no':   # 경영지원이 이체를 기다리지 않게 — 안 한다고 고른 것을 남긴다(12-02)
        extra = pinv.NO_TRANSFER_LINE

    if parsed.get('code') and code and parsed['code'] != code.upper():   # 경영지원이 보고 알 수 있게(11-09)
        extra = (extra + '\n' if extra else '') + f"⚠️ 계산서 글에는 {parsed['code']}로 적혀 있었어요 — 다른 현장으로 지정"
    _post_pinv_result(client, ch, ts, click_ts, parsed, row, line, code, cost, name, extra)


def finish_pinv_assignment(client, ch: str, ts: str, click_ts, parsed: dict, code: str, cost: str,
                           memo: str, uid: str, name: str, extra: str = '') -> None:
    """현장 지정 저장 + 계산서 글 스레드 답글·버튼 정리·고정 해제 (11-01: 자금집행 창에서 계산서를 고른 경우 공용).

    client 는 계산서봇(#영업_관리에 있는 봇)."""
    from dashboard.services import purchase_invoice_assign as pinv
    row = pinv.save_assignment(ch, ts, parsed, code, cost, memo, uid, name)
    line = pinv.project_display(code, _pinv_project_rec(code))
    _post_pinv_result(client, ch, ts, click_ts, parsed, row, line, code, cost, name, extra)


def _pinv_prompt_key(ch: str, ts: str) -> str:
    return f'pinv_prompt:{ch}:{ts}'


def _post_pinv_result(client, ch, ts, click_ts, parsed, row, line, code, cost, name, extra) -> None:
    from dashboard.services import purchase_invoice_assign as pinv
    if not click_ts:   # 버튼이 아니라 자금집행 창에서 왔으면 — 올려 둔 버튼 메시지 위치를 Redis 에서
        try:
            from dashboard.utils.redis_client import get_redis_client
            v = get_redis_client().redis.get(_pinv_prompt_key(ch, ts))
            click_ts = (v.decode() if isinstance(v, bytes) else v) or None
        except Exception:
            click_ts = None
    blocks = pinv.result_blocks(row, line, ch, ts, extra, with_button=_pinv_enabled())
    text = pinv.result_text(row, line, extra)
    if row.get('reply_ts'):
        client.chat_update(channel=ch, ts=row['reply_ts'], text=text, blocks=blocks)
    else:
        r = client.chat_postMessage(channel=ch, thread_ts=ts, text=text, blocks=blocks)
        pinv.set_reply_ts(row['id'], r['ts'])
        if click_ts:
            try:
                client.chat_update(channel=ch, ts=click_ts, text='프로젝트 지정 완료',
                                   blocks=pinv.prompt_done_blocks())
            except Exception as exc:
                logger.warning(f'[SLACK/현장지정] 버튼 메시지 정리 실패: {exc}')
    try:
        client.pins_remove(channel=ch, timestamp=ts)
    except Exception as exc:
        if 'no_pin' not in str(exc):
            logger.warning(f'[SLACK/현장지정] 고정 해제 실패 (ts={ts}): {exc}')
    try:
        from dashboard.utils.user_database import get_audit_repository
        get_audit_repository().log_action(
            user_email=f'slack:{name}', action='PURCHASE_INVOICE_ASSIGN',
            details=f'매입 계산서 현장 지정: {pinv.post_summary(parsed)} → {code} · {pinv.cost_label(cost)}',
            project_code=code if code not in pinv.SPECIAL_LABELS else None,
            field_name='매입계산서', old_value=None, new_value=f'{code}|{cost}', ip_address=None)
    except Exception as exc:
        logger.warning(f'[SLACK/현장지정] 감사 로그 실패: {exc}')
    logger.info(f'[SLACK/현장지정] {pinv.post_summary(parsed)} → {code} · {cost} ({name})')


def _register_invoice_handlers(app):
    """계산서 봇 핸들러."""

    @app.event("file_shared")  # no-op (2026-07-22)
    def _noop_file_shared_invoice(ack):
        ack()


    """세금계산서 관리 알림 봇 핸들러.

    - message event: #영업_관리 채널 스레드 첨부 감지 → 카드 자동 완료 update
    - invoice_complete action (backward compat): 이전 발송된 카드의 [✅ 발행 완료]
    """

    @app.event("message")
    def handle_invoice_thread_message(event, client):
        subtype = event.get("subtype") or ""
        has_files = bool(event.get("files"))
        thread_ts = event.get("thread_ts")
        channel = event.get('channel')

        # 파일 삭제 이벤트 (subtype=message_deleted) — 스레드에 안내 메시지
        if subtype == 'message_deleted':
            prev = event.get('previous_message', {}) or {}
            prev_thread_ts = prev.get('thread_ts', '')
            if prev_thread_ts and (prev.get('files') or []):
                try:
                    from dashboard.utils.redis_client import get_redis_client
                    rc = get_redis_client().redis
                    if rc.get(f'invoice_card:{channel}:{prev_thread_ts}'):
                        client.chat_postMessage(
                            channel=channel, thread_ts=prev_thread_ts,
                            text=(':warning: 세금계산서 첨부 파일이 삭제됐어요. '
                                  '확인이 필요하면 재첨부 부탁드려요.'),
                        )
                        logger.info(f"[SLACK/계산서] 파일 삭제 알림 발송: thread={prev_thread_ts}")
                except Exception as del_exc:
                    logger.warning(f"[SLACK/계산서] 삭제 알림 처리 실패: {del_exc}")
            return

        # 정산 요청 자동 고정 (2026-07-28) — #영업_관리 top-level 입금/세금계산서 메시지.
        # 첨부·언펄 편차 대응: 원본(빈 subtype/file_share) + message_changed 둘 다 검사.
        # 봇 메시지·스레드 답글 제외. pins.add 는 already_pinned 처리 (중복 무해).
        if channel and not event.get('bot_id'):
            _pin_msg = None
            if subtype in ('', 'file_share', None) and not thread_ts:
                _pin_msg = event
            elif subtype == 'message_changed':
                _cand = event.get('message') or {}
                _cts = _cand.get('thread_ts')
                if not (_cts and _cts != _cand.get('ts')):  # 스레드 답글 edit 제외
                    _pin_msg = _cand
            if _pin_msg and not _pin_msg.get('bot_id'):
                _pm, _pch = dict(_pin_msg), channel

                def _bg_pin():
                    try:
                        _maybe_auto_pin_settlement(client, _pch, _pm)
                    except Exception as exc:
                        logger.debug(f'[SLACK/정산핀] 자동 고정 실패 (무시): {exc}')
                threading.Thread(target=_bg_pin, daemon=True).start()

        # 스레드 파일 첨부만 처리 + 봇 자신 메시지 skip
        if not thread_ts or not has_files:
            return
        if subtype == 'bot_message' or event.get('bot_id'):
            return

        # Redis 에서 계산서 카드 metadata 조회
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            meta_raw = rc.get(f'invoice_card:{channel}:{thread_ts}')
            if not meta_raw:
                return  # 계산서 스레드 아님
            meta = json.loads(
                meta_raw.decode() if isinstance(meta_raw, bytes) else meta_raw
            )
        except Exception as exc:
            logger.warning(f"[SLACK/계산서] 스레드 metadata 조회 실패: {exc}")
            return
        # 사무실 직원이 올린 파일만 '발행 완료'·시트 '발행' 기록 (2026-11-15 5차 점검 #3)
        if _slack_staff_denied(event.get('user', ''), '이 기능'):
            logger.info(f"[SLACK/계산서] 사무실 직원 아님 → 스레드 파일 처리 안 함 ({event.get('user')})")
            return

        def _bg():
            try:
                _process_invoice_thread_upload(client, channel, thread_ts, event, meta)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] 자동 완료 예외: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.event("reaction_added")
    def handle_invoice_reaction_added(event, client):
        """#영업_관리 정산 메시지에 체크(✅) 리액션 → 자동 고정 해제 (2026-07-28).

        경영지원이 처리 완료 시 핀 수동 해제 대신 체크만 하면 목록에서 빠짐.
        """
        reaction = event.get('reaction', '')
        user = event.get('user', '')
        item = event.get('item', {}) or {}
        channel = item.get('channel', '')
        ts = item.get('ts', '')
        inv_ch = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
        # 진단 로그 (DEBUG) — 이벤트 도착·필터 사유 확인용. 평소 미출력.
        logger.debug(
            f'[SLACK/정산핀] reaction_added 수신: reaction={reaction} user={user} '
            f'ch={channel} inv_ch={inv_ch} type={item.get("type")}'
        )
        if reaction not in _SETTLE_DONE_REACTIONS:
            return
        if item.get('type') != 'message':
            return
        if not ts or not channel or channel != inv_ch:
            logger.debug(f'[SLACK/정산핀] skip — 채널 불일치 (ch={channel} != inv_ch={inv_ch})')
            return
        # 경영지원(황샛별)이 누른 체크만 인정 — 아무나 ✅ 눌러 해제되면 안 됨.
        if user not in _SETTLEMENT_CHECKER_IDS:
            logger.debug(f'[SLACK/정산핀] skip — 체커 아님 (user={user} != checker={_SETTLEMENT_CHECKER_IDS})')
            return

        def _bg():
            try:
                # 1) 공사 금액 수정 요청 카드면 → perform_edit 반영 + 요청자 DM (핀 로직 skip)
                if _maybe_apply_amount_request(client, channel, ts, user):
                    return
                # 1-2) 공사 취소 매출0 반영 요청 카드면 → 총액0 반영 + 요청자 DM (2026-09-16)
                if _maybe_apply_cancel_money_request(client, channel, ts, user):
                    return
                # 2) 정산 핀 자동 해제 — 매입 계산서 회신 요청은 올린 사람의 ✅만 (2026-11-06)
                _msg = None
                try:
                    _h = client.conversations_history(channel=channel, latest=ts, inclusive=True, limit=1)
                    _m = (_h.get('messages') or [None])[0]
                    _msg = _m if _m and _m.get('ts') == ts else None
                except Exception as _hexc:
                    logger.debug(f'[SLACK/정산핀] 글 조회 실패 — 예전처럼 해제 (ts={ts}): {_hexc}')
                if not _settle_check_unpins(_msg, user):
                    logger.info(f'[SLACK/정산핀] 회신 요청 글에 올린 사람 아닌 ✅ — 고정 유지: ts={ts} user={user}')
                    return
                client.pins_remove(channel=channel, timestamp=ts)
                logger.info(f'[SLACK/정산핀] 체크 리액션 → 자동 고정 해제: ts={ts}')
            except Exception as exc:
                if 'no_pin' in str(exc):
                    return  # 고정 안 돼있던 메시지 — 무해
                logger.warning(f'[SLACK/정산핀] pins.remove 실패 (ts={ts}): {exc}')
        threading.Thread(target=_bg, daemon=True).start()

    # ── 매입 계산서 현장 지정 (전자결재 1단계, 2026-10-30) ─────────────────
    @app.action("pinv_assign_open")
    def handle_pinv_assign_open(ack, body, client):
        """[📍 현장 지정] / [✏️ 다시 지정] — 켜져 있을 때만, 처음 지정한 사람·경영지원·승인자만(11-14 보안 점검 4차)."""
        ack()
        deny = _pinv_deny(body)
        if deny:
            try:
                ch = ((body.get('channel') or {}).get('id')) or ''
                client.chat_postEphemeral(channel=ch, user=(body.get('user') or {}).get('id', ''),
                                          thread_ts=(body.get('message') or {}).get('thread_ts'), text=deny)
            except Exception as exc:
                logger.warning(f'[SLACK/현장지정] 안내 실패: {exc}')
            return

        def _bg():
            try:
                _open_pinv_modal(client, body)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f'[SLACK/현장지정] 모달 열기 실패: {exc}', exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.options("pinv_project")
    def handle_pinv_project_options(ack, body):
        """external_select — 타이핑=검색 / 빈 클릭=내 담당 현장 + 프로젝트0·공통비."""
        try:
            from dashboard.services import purchase_invoice_assign as pinv
            from dashboard.services.project_service import get_project_records
            query = (body.get('value') or '').strip()
            mgr = None if query else _resolve_intake_manager_name((body.get('user') or {}).get('id', ''))
            # stale_ok — 슬랙은 3초만 기다린다. 시트 로드(8~15초)를 기다리면 목록이 빈칸이 된다
            ack(options=pinv.build_project_options(
                get_project_records(stale_ok=True) or [], query, manager_name=mgr,
                label_fn=_intake_option_label))
        except Exception as exc:
            logger.error(f'[SLACK/현장지정] 프로젝트 목록 실패: {exc}', exc_info=True)
            try:
                ack(options=[])
            except Exception:
                pass

    @app.action("pinv_project")
    def handle_pinv_project_select(ack):
        ack()  # 선택만으로는 할 일 없음 (제출 때 읽음)

    @app.action("pinv_transfer_toggle")
    def handle_pinv_transfer_toggle(ack, body, client):
        """「이체 필요」 체크 → 증빙·이체 칸 펼침/접기 (입력한 값은 block_id 가 같아 유지된다)."""
        ack()
        try:
            from dashboard.services import purchase_invoice_assign as pinv
            view = body['view']
            meta = json.loads(view.get('private_metadata') or '{}')
            choice = pinv.transfer_choice(view['state']['values'])
            on = choice == 'yes'
            meta['tc'] = choice
            meta.pop('tc_need', None)   # 골랐으면 '골라 주세요' 안내는 거둔다
            # hash 를 넘기지 않는다 — 체크를 누르면 슬랙이 창 상태를 먼저 바꿔 body 의 hash 가 이미 옛 값이고,
            #   그러면 hash_conflict 로 거부돼 체크만 되고 이체 칸이 안 펼쳐졌다 (2026-11-17 KiKO).
            #   이 창을 다시 그리는 건 서버뿐이라 마지막 요청이 이기면 된다.
            client.views_update(view_id=view['id'], view=_pinv_modal_for(meta, transfer=on))
        except Exception as exc:
            logger.warning(f'[SLACK/현장지정] 이체 칸 펼치기 실패: {exc}')

    @app.action("pinv_branch")
    def handle_pinv_branch_pick(ack, body, client):
        """「지점 계좌」 고르기 → 그 지점 계좌로 예금주·은행·계좌 칸을 다시 채움(11-18 하이엠솔루텍)."""
        ack()
        try:
            from dashboard.services import e_approval as ea
            view = body['view']
            meta = json.loads(view.get('private_metadata') or '{}')
            br = ea.branch_from_value(((body.get('actions') or [{}])[0].get('selected_option') or {}).get('value') or '')
            meta['br'] = br[1] if br else None
            meta['bpv'] = int(meta.get('bpv') or 0) + 1   # 이체 칸 block_id 를 바꿔 새 값이 보이게
            client.views_update(view_id=view['id'], hash=view.get('hash'),
                                view=_pinv_modal_for(meta, transfer=True))
        except Exception as exc:
            logger.warning(f'[SLACK/현장지정] 지점 계좌 채우기 실패: {exc}')

    @app.view("submit_pinv_assign")
    def handle_pinv_assign_submit(ack, body, view, client):
        deny = _pinv_deny(body, view)
        if deny:
            ack(response_action='errors', errors={'project': deny[:150]})
            return
        need = _pinv_need_choice(view)
        if need:       # 「이체 필요 / 이체 안 함」을 안 골랐다 — 창을 닫지 않고 고르라고 알린다(12-02)
            ack(response_action='update', view=need)
            return
        expanded = _pinv_expand_if_loading(view)
        if expanded:   # 「이체 필요」를 체크했는데 계좌 칸이 펼쳐지기 전에 [지정]을 눌렀다 — 창을 닫지 않고 펼친다
            ack(response_action='update', view=expanded)
            return
        errs = _validate_pinv_submit(view)
        if errs:
            ack(response_action='errors', errors=errs)
            return
        ack()

        def _bg():
            try:
                _process_pinv_submit(client, body, view)
            except Exception as exc:
                logger.error(f'[SLACK/현장지정] 제출 처리 실패: {exc}', exc_info=True,
                             extra={'force_alert': True})
                try:
                    uid = (body.get('user') or {}).get('id', '')
                    meta = json.loads(view.get('private_metadata') or '{}')
                    if uid and meta.get('ch'):
                        client.chat_postEphemeral(
                            channel=meta['ch'], user=uid, thread_ts=meta.get('ts'),
                            text=':warning: 프로젝트 지정이 저장되지 않았어요. 잠시 뒤 다시 눌러 주세요.')
                except Exception:
                    pass
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("invoice_complete")
    def handle_invoice_complete_action(ack, body, client):
        """Backward compat — 이전 발송된 카드의 [✅ 발행 완료] 버튼 처리."""
        ack()
        def _bg():
            try:
                _process_invoice_complete(client, body)
            except Exception as exc:
                logger.error(f"[SLACK/계산서] complete 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()


def _register_as_handlers(app):
    """A/S 사후 관리 봇 핸들러 — /as + 3단계 모달 흐름."""

    @app.event("file_shared")  # no-op (2026-07-22)
    def _noop_file_shared_as(ack):
        ack()

    @app.command("/as")
    def handle_as_command(ack, command, client, respond):
        ack()
        trigger_id = command.get("trigger_id", "")
        user_id = command.get("user_id", "")
        if not trigger_id:
            return
        _deny = _slack_staff_denied(user_id)  # 고객 연락처·공사 금액이 보이는 창 (2026-11-13 보안 점검 2차)
        if _deny:
            respond(text=_deny)
            return
        try:
            _open_as_request_modal(client, trigger_id, user_id, command.get("channel_id", ""))
        except Exception as exc:
            _notify_modal_open_failed(client, command)
            logger.error(f"[SLACK/AS] 요청 모달 열기 실패: {exc}", exc_info=True)

    @app.view("submit_as_request")
    def handle_submit_as_request(ack, body, client, view):
        ack()
        def _bg():
            try:
                _process_as_request_submission(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/AS] submit_as_request 실패: {exc}", exc_info=True)
                _as_tell_requester(client, body, ':x: A/S 요청 접수 중 오류가 발생했어요. 잠시 후 다시 시도해 주세요.')
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("as_accept_open")
    def handle_as_accept_open(ack, body, client):
        ack()
        def _bg():
            try:
                _open_as_accept_modal(client, body)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/AS] 접수 모달 열기 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("as_accept_type")
    def handle_as_accept_type(ack, body, client):
        # 방문자 유형 select 변경 → 이름칸 잠금/자동채움 반영해 모달 재렌더
        ack()
        def _bg():
            try:
                _handle_as_accept_type_change(client, body)
            except Exception as exc:
                logger.error(f"[SLACK/AS] 접수 유형 변경 처리 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_as_accept")
    def handle_submit_as_accept(ack, body, client, view):
        # 방문 유형이 내부/외주면 담당자 이름 필수 검증
        values = view.get("state", {}).get("values", {})
        visitor_type = ''
        try:
            opt = values.get("visitor_type", {}).get("as_accept_type", {}).get("selected_option", {})
            visitor_type = (opt or {}).get("value", '') or ''
        except Exception:
            pass
        if not visitor_type:
            ack(response_action="errors", errors={
                "visitor_name": "먼저 방문 예정자 유형을 선택해주세요.",
            })
            return
        visitor_name = ''
        try:
            visitor_name = (values.get("visitor_name", {}).get("value", {}) or {}).get("value", '') or ''
        except Exception:
            pass
        if visitor_type in ('내부', '외주') and not visitor_name.strip():
            ack(response_action="errors", errors={
                "visitor_name": "내부/외주 방문 시 방문 예정자 이름을 입력해야 해요.",
            })
            return
        ack()
        def _bg():
            try:
                _process_as_accept_submission(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/AS] submit_as_accept 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("as_complete_open")
    def handle_as_complete_open(ack, body, client):
        ack()
        def _bg():
            try:
                _open_as_complete_modal(client, body)
            except Exception as exc:
                _notify_modal_open_failed(client, body)
                logger.error(f"[SLACK/AS] 완료 모달 열기 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.action("as_cancel_open")
    def handle_as_cancel_open(ack, body, client):
        ack()
        try:
            _open_as_cancel_modal(client, body)   # 창은 3초 안에 — 시트 조회 없이 바로
        except Exception as exc:
            _notify_modal_open_failed(client, body)
            logger.error(f"[SLACK/AS] 요청 취소 창 열기 실패: {exc}", exc_info=True)

    @app.view("submit_as_cancel")
    def handle_submit_as_cancel(ack, body, client, view):
        reason = (((view.get("state") or {}).get("values") or {}).get("reason", {}).get("value", {}) or {}).get("value", '')
        if not (reason or '').strip():
            ack(response_action="errors", errors={"reason": "취소 사유를 적어 주세요."})
            return
        ack()
        def _bg():
            try:
                _process_as_cancel_submission(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/AS] submit_as_cancel 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.view("submit_as_complete")
    def handle_submit_as_complete(ack, body, client, view):
        ack()
        def _bg():
            try:
                _process_as_complete_submission(client, body, view)
            except Exception as exc:
                logger.error(f"[SLACK/AS] submit_as_complete 실패: {exc}", exc_info=True)
        threading.Thread(target=_bg, daemon=True).start()

    @app.options("value")
    def handle_as_bot_options(ack, body):
        """external_select 옵션 응답 (A/S 봇). block_id=as_project_code."""
        block_id = body.get("block_id", "")
        query = (body.get("value") or "").strip()
        if block_id == "as_project_code":
            if _slack_staff_denied((body.get("user") or {}).get("id", "")):
                ack(options=[])
                return
            try:
                from dashboard.services.as_service import search_confirmed_projects
                matched = search_confirmed_projects(query, limit=100)
                options = []
                for p in matched:
                    code = p["code"]
                    # 거래처명이 이름이면 그것 먼저(일을 맡긴 곳으로 찾는 경우가 많음), 아니면 사업자명
                    biz = (p.get('partner') or p.get('biz') or '').strip() or '사업자 비어 있음'
                    addr = (p.get('address') or '').strip()
                    # 사업자명 축약 → 주소(반복거래처 구분 핵심)가 안 잘리게 (수금 인입과 동일)
                    biz_short = (biz[:13] + '…') if len(biz) > 14 else biz
                    label = f'{code} | {biz_short}'
                    if addr:
                        remain = 74 - len(label) - 3
                        if remain >= 5:
                            label += ' | ' + addr[:remain]
                    options.append({
                        "text": {"type": "plain_text", "text": label[:75]},
                        "value": code[:75],
                    })
                ack(options=options)
            except Exception as exc:
                logger.warning(f"[SLACK/AS/options] 실패: {exc}", exc_info=True)
                ack(options=[])
        else:
            ack(options=[])

    @app.action("value")
    def handle_as_block_action(ack, body, client):
        """모달 내 external_select 선택 → pre-fill / 코드없음 체크박스 → 모드 스왑."""
        ack()
        if not body.get("view"):
            return
        action = (body.get("actions") or [{}])[0]
        bid = action.get("block_id")
        if bid == "as_project_code":
            if _slack_staff_denied((body.get("user") or {}).get("id", "")):
                return
            def _bg():
                try:
                    _update_as_modal_with_project(client, body, action)
                except Exception as exc:
                    logger.error(f"[SLACK/AS] 모달 갱신 실패: {exc}", exc_info=True)
            threading.Thread(target=_bg, daemon=True).start()
        elif bid == "as_manual_toggle":
            def _bg2():
                try:
                    _toggle_as_manual_mode(client, body, action)
                except Exception as exc:
                    logger.error(f"[SLACK/AS] 수동모드 토글 실패: {exc}", exc_info=True)
            threading.Thread(target=_bg2, daemon=True).start()

    logger.info(
        "[SLACK/AS봇] 핸들러 등록 완료: /as, submit_as_request, "
        "as_accept_open, as_accept_type, submit_as_accept, as_complete_open, submit_as_complete, "
        "as_cancel_open, submit_as_cancel, "
        "options(as_project_code)"
    )


# ─────────────────────────────────────────────────────────────
# /청소 — 채널 메시지 일괄 청소 헬퍼
# ─────────────────────────────────────────────────────────────
_BOT_INFO = {"user_id": "", "bot_id": ""}
_BOT_INFO_LOCK = threading.Lock()


def _get_bot_info(client) -> dict:
    """auth.test로 봇의 user_id/bot_id 조회. 한 번만 호출 후 캐시."""
    with _BOT_INFO_LOCK:
        if _BOT_INFO["user_id"]:
            return _BOT_INFO
        try:
            res = client.auth_test()
            _BOT_INFO["user_id"] = res.get("user_id", "")
            _BOT_INFO["bot_id"] = res.get("bot_id", "")
            logger.info(f"[SWEEP] 봇 ID 캐시: user_id={_BOT_INFO['user_id']}, bot_id={_BOT_INFO['bot_id']}")
        except Exception as exc:
            logger.warning(f"[SWEEP] auth.test 실패: {exc}")
    return _BOT_INFO


# ─────────────────────────────────────────────────────────────
# A/S 사후 관리 헬퍼 (2026-07-09)
# ─────────────────────────────────────────────────────────────
def _as_status_emoji(status: str) -> str:
    if status == '접수 완료':
        return '📥'
    if status == '처리 완료':
        return '✅'
    return '🔔'


def _build_as_card_text(data: dict, view_state: str = 'requested', proj: Optional[dict] = None) -> str:
    """A/S 카드 본문 텍스트. view_state: requested / accepted / completed.

    공사 확정 카드와 동등한 정보량으로 렌더 — 유입 구분·발주처 담당자/연락처/이메일·
    도급 구분·시공자·공사 금액·공사 시작 추가.

    proj: 프로젝트 상세 (호출자가 미리 조회 후 전달 가능 — 중복 API 호출 방지).
    """
    # 프로젝트 상세 조회 (호출자가 전달 안 했으면 여기서 조회)
    code = str(data.get('프로젝트 코드', '') or '').strip()
    if proj is None and code and code != '-':
        try:
            from dashboard.services.as_service import get_project_details
            proj = get_project_details(code) or {}
        except Exception:
            proj = None

    def _pick(key_data: str, key_proj: str, default: str = '-') -> str:
        v = data.get(key_data)
        if v not in (None, '', '-'):
            return str(v)
        if proj:
            v2 = proj.get(key_proj)
            if v2 not in (None, '', '-'):
                return str(v2)
        return default

    as_no = data.get('No', '')
    lines = []
    if view_state == 'requested':
        lines.append(f"🔔 *[A/S 요청]*  `{as_no}`")
    elif view_state == 'accepted':
        lines.append(f"📥 *[A/S 접수 완료]*  `{as_no}`")
    elif view_state == 'cancelled':
        lines.append(f"⚪ *[A/S 요청 취소]*  `{as_no}`")
    else:
        lines.append(f"✅ *[A/S 조치 완료]*  `{as_no}`")
    lines.append("--------------------------------------------")

    # 코드 없는 수동 등록 A/S (코드 이전 공사) → 프로젝트 파생 필드 생략, 간소 렌더
    if not (code and code != '-'):
        lines.append("🏷️ 구분 : 코드 이전 공사 (수동 등록)")
        lines.append(f"📍 현장 주소 : {_pick('현장주소', 'address')}")
        _mwork = _pick('공사내용', 'work_content')
        if _mwork and _mwork != '-':
            lines.append(f"📋 공사 내용 : {_mwork}")
        lines.append("--------------------------------------------")
        lines.append(f"📝 A/S 요청 내용 : {data.get('요청 내용', '-') or '-'}")
        lines.append(f"👤 요청자 : {data.get('요청자', '-') or '-'}")
        if view_state in ('accepted', 'completed'):
            lines.append("--------------------------------------------")
            lines.append(f"👷 방문 예정자 : {data.get('방문 예정자', '-') or '-'}")
            lines.append(f"📅 방문 예정일 : {data.get('방문 예정일', '-') or '-'}")
            lines.append(f"✅ 접수자 : {data.get('접수자', '-') or '-'}  {data.get('접수 일자', '')}")
        _memo_log = str(data.get('조치 내용', '') or '').strip()
        if _memo_log and view_state in ('accepted', 'completed', 'cancelled'):
            lines.append("--------------------------------------------")
            lines.append("📝 메모/이력 :")
            lines.append(_memo_log)
        lines.append("--------------------------------------------")
        return "⠀\n" + _slack_esc_txt("\n".join(lines))

    inflow = (proj or {}).get('inflow', '-') if proj else '-'
    biz = ((proj or {}).get('biz_display') or (proj or {}).get('biz', '-')) if proj else '-'   # 나눠 내는 공사=두 사람

    lines.append(f"🔗 프로젝트 코드 : `{code or '-'}`")
    lines.append(f"📥 유입 구분 : {inflow or '-'}")
    from dashboard.services.partner_names import card_partner
    _partner = card_partner((proj or {}).get('partner', '-'))
    if _partner:                           # 온라인·전화 등 분류값은 생략 — 업체 이름으로 읽힘(2026-10-28)
        lines.append(f"🤝 거래처명 : {_partner}")
    lines.append(f"🏢 사업자명 : {biz or '-'}")
    lines.append(f"📍 현장 주소 : {_pick('현장주소', 'address')}")
    lines.append(f"👤 발주처 담당자 : {(proj or {}).get('client_manager', '-') or '-'}")
    lines.append(f"📞 발주처 연락처 : {(proj or {}).get('client_phone', '-') or '-'}")
    lines.append(f"✉️ 발주처 이메일 : {(proj or {}).get('client_email', '-') or '-'}")
    lines.append(f"📋 공사 내용 : {_pick('공사내용', 'work_content')}")
    lines.append(f"🛠️ 도급 구분 : {(proj or {}).get('contract_type', '-') or '-'}")
    lines.append(f"👷 시공자 : {(proj or {}).get('contractor', '-') or '-'}")
    lines.append(f"💲 공사 금액 : {(proj or {}).get('amount', '-') or '-'}")
    lines.append(f"📅 공사 시작 : {(proj or {}).get('work_start', '-') or '-'}")
    lines.append(f"📅 공사 종료 : {_pick('공사 종료일', 'work_end')}")
    lines.append("--------------------------------------------")
    lines.append(f"📝 A/S 요청 내용 : {data.get('요청 내용', '-') or '-'}")
    lines.append(f"👤 요청자 : {data.get('요청자', '-') or '-'}")
    if view_state in ('accepted', 'completed'):
        lines.append("--------------------------------------------")
        lines.append(f"👷 방문 예정자 : {data.get('방문 예정자', '-') or '-'}")
        lines.append(f"📅 방문 예정일 : {data.get('방문 예정일', '-') or '-'}")
        lines.append(f"✅ 접수자 : {data.get('접수자', '-') or '-'}  {data.get('접수 일자', '')}")
    _memo_log = str(data.get('조치 내용', '') or '').strip()
    if _memo_log and view_state in ('accepted', 'completed', 'cancelled'):
        lines.append("--------------------------------------------")
        lines.append("📝 메모/이력 :")
        lines.append(_memo_log)
    lines.append("--------------------------------------------")
    # 본문엔 코드가 만든 링크·멘션이 없다 — 시트·리드 값(주소·요청 내용·메모)을 한 번에 이스케이프(11-14)
    return "⠀\n" + _slack_esc_txt("\n".join(lines))


def _build_as_blocks(data: dict, view_state: str = 'requested') -> list:
    # 프로젝트 상세 한 번만 조회 (card text + button value 양쪽에서 재사용)
    proj = None
    code = str(data.get('프로젝트 코드', '') or '').strip()
    if code and code != '-':
        try:
            from dashboard.services.as_service import get_project_details
            proj = get_project_details(code) or {}
        except Exception:
            proj = None
    text = _build_as_card_text(data, view_state=view_state, proj=proj)
    # section 하단 구분선(-----)과 버튼 사이 여백 제거 (2026-07-09 UX).
    blocks: list = [
        {"type": "section", "text": {"type": "mrkdwn", "text": text}},
    ]
    as_no = data.get('No', '')
    # button value 에 시공자 이름 함께 저장 — 모달 오픈 시 시트 API 재조회 skip
    # → trigger_id 3초 만료 방지 (2026-07-13 사용자 관측: 모달 늦게 열림).
    contractor = (proj.get('contractor', '') or '').strip() if proj else ''
    contract_type = (proj.get('contract_type', '') or '').strip() if proj else ''
    accept_value = json.dumps(
        {'as_no': as_no, 'contractor': contractor, 'contract_type': contract_type},
        ensure_ascii=False,
    )
    if view_state == 'requested':
        blocks.append({
            "type": "actions",
            "elements": [{
                "type": "button",
                "text": {"type": "plain_text", "text": "🛠️ A/S 접수하기", "emoji": True},
                "style": "primary",
                "action_id": "as_accept_open",
                "value": accept_value,
            }, dict(_AS_CANCEL_BTN, value=as_no)],
        })
    elif view_state == 'accepted':
        blocks.append({
            "type": "actions",
            "elements": [{
                "type": "button",
                "text": {"type": "plain_text", "text": "🎯 조치 완료하기", "emoji": True},
                "style": "primary",
                "action_id": "as_complete_open",
                "value": as_no,
            }, dict(_AS_CANCEL_BTN, value=as_no)],
        })
    # completed·cancelled: no buttons
    blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]})
    return blocks


_AS_CANCEL_BTN = {"type": "button", "text": {"type": "plain_text", "text": "✖️ 요청 취소", "emoji": True},
                  "action_id": "as_cancel_open"}   # 잘못 올린 요청을 닫는 길(11-16) — value 는 as_no

def as_refresh_card(as_no: str, send_dm: bool = False, dm_override: Optional[dict] = None,
                    override: Optional[dict] = None) -> tuple:
    """A/S 시트 상태 기준으로 슬랙 카드를 post(신규)/update(기존) + (요청 시)담당자 DM.
    PM 대시보드와 슬랙 핸들러 공용 (2026-08-29). Returns (channel, ts) or ('', '').

    send_dm=True(요청): 담당자 DM 발송(_send_as_manager_dm 내부 30일 dedup으로 중복 방지).
    accept/complete: send_dm=False 로 기존 카드만 갱신.
    """
    from dashboard.services.as_service import (
        get_as_data, get_project_details, STATUS_ACCEPTED, STATUS_COMPLETED, STATUS_CANCELLED,
    )
    data = get_as_data(as_no)
    if not data:
        logger.warning(f'[SLACK/AS] as_refresh_card: 데이터 없음 ({as_no})')
        return ('', '')
    if override:
        data = {**data, **override}  # write-behind 지연 우회 — PM 접수/완료가 방금 쓴 값 즉시 반영
    status = str(data.get('진행 상태', '') or '').strip()
    view_state = ('completed' if status == STATUS_COMPLETED
                  else 'cancelled' if status == STATUS_CANCELLED
                  else 'accepted' if status == STATUS_ACCEPTED else 'requested')
    blocks = _build_as_blocks(data, view_state=view_state)
    code = str(data.get('프로젝트 코드', '') or '').strip()
    text = f"[A/S] {as_no} {code or '(코드 없음)'}"

    channel = os.getenv('SLACK_AS_CHANNEL', '').strip()
    if not channel:
        logger.warning('[SLACK/AS] SLACK_AS_CHANNEL 미설정 — 카드 skip')
        return ('', '')
    if _as_slack_app is not None:
        client = _as_slack_app.client
    else:
        from slack_sdk import WebClient
        client = WebClient(token=os.getenv('SLACK_AS_BOT_TOKEN', '').strip())

    # 기존 카드 ts 조회
    rc = None
    ch, ts = channel, ''
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        stored = rc.get(f'as_card_msg:{as_no}')
        stored = stored.decode() if isinstance(stored, bytes) else stored
        if stored and '|' in stored:
            ch, ts = stored.split('|', 1)
    except Exception as exc:
        logger.warning(f'[SLACK/AS] card 매핑 조회 실패 ({as_no}): {exc}')

    if ts:
        try:
            client.chat_update(channel=ch, ts=ts, text=text, blocks=blocks)
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 카드 update 실패 ({as_no}, ts={ts}): {exc}')
    else:
        try:
            client.conversations_join(channel=channel)
        except Exception:
            pass
        try:
            resp = client.chat_postMessage(channel=channel, text=text, blocks=blocks, unfurl_links=False)
            if resp.get('ok'):
                ts = resp.get('ts', ''); ch = channel
                if rc and ts:
                    try:
                        rc.set(f'as_card_msg:{as_no}', f'{channel}|{ts}', ex=60 * 60 * 24 * 365)
                    except Exception:
                        pass
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 카드 post 실패 ({as_no}): {exc}')

    if send_dm and ts:
        try:
            proj = get_project_details(code) if code and code != '-' else None
            card_data = {
                'No': as_no, '프로젝트 코드': code,
                '현장주소': data.get('현장주소', ''), '공사내용': data.get('공사내용', ''),
                '공사 종료일': data.get('공사 종료일', ''),
                '요청 내용': data.get('요청 내용', ''), '요청자': data.get('요청자', ''),
            }
            _send_as_manager_dm(client, as_no, code, card_data, proj=proj,
                                card_channel=ch, card_ts=ts, override=dm_override)
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 담당자 DM 예외 ({as_no}): {exc}')
    return (ch, ts)


# A/S 담당자 드롭다운 제외 대상 — 영업 아닌 사람. email localpart 소문자 + 이름은 staff_directory 비영업 명단.
#   정산 승인 명단(settlement_checkers)은 안 씀 — 10-29 JW·YG 도 승인자가 돼 거기 따르면 영업이 목록에서 빠짐.
_AS_MANAGER_EXCLUDE = {'kiko'}


def _active_manager_options() -> list:
    """A/S 수동 등록용 담당자(영업) static_select 옵션 — 활성 영업 인원만.

    users.db 에서 퇴사자(resigned*)·테스트(@example.com)·KiKO·비영업(staff_directory) 제외.
    value=email. 2026-07-27 코드 이전 공사 A/S 등록 시 담당자 직접 지정용.
    """
    opts: list = []
    try:
        from dashboard.utils.user_database import UserDatabase
        from dashboard.services.staff_directory import non_sales_owners
        _non_sales = set(non_sales_owners())
        db = UserDatabase()
        rows = []
        for u in db.get_all_users():
            email = (u.get('email') or '').strip()
            name = (u.get('name') or '').strip()
            if not email or not name:
                continue
            local = email.split('@')[0].strip()
            if local.lower().startswith('resigned') or email.lower().endswith('@example.com'):
                continue
            if local.lower() in _AS_MANAGER_EXCLUDE or name in _non_sales:
                continue
            ini = local.upper()
            if ini == 'KIKO':
                ini = 'KiKO'
            rows.append((name, ini, email))
        rows.sort(key=lambda r: r[0])
        for name, ini, email in rows:
            label = f'{name} ({ini})'
            opts.append({
                "text": {"type": "plain_text", "text": label[:75]},
                "value": email[:75],
            })
    except Exception as exc:
        logger.warning(f'[SLACK/AS] 담당자 옵션 로드 실패: {exc}')
    return opts


def _as_request_view_blocks(
    initial_project_option: Optional[dict] = None,
    project_details: Optional[dict] = None,
    initial_request_content: str = '',
    manual_mode: bool = False,
) -> list:
    """요청 모달 blocks — 프로젝트 선택 전/후 + 코드 없는 수동 입력 모드 공용.

    manual_mode=True (코드 이전 공사) → 코드 external_select 대신 현장 주소·공사 내용·
    담당자(영업) 직접 입력. 최상단 체크박스로 두 모드 전환 (views.update, 2026-07-27).
    """
    # 코드 없음 토글 (actions 블록 — 즉시 block_actions 발동, dispatch_action 불필요)
    _toggle_opt = {
        "text": {"type": "plain_text", "text": "프로젝트 코드 없음 (코드 이전 공사)"},
        "value": "manual",
    }
    toggle_checkbox = {
        "type": "checkboxes", "action_id": "value", "options": [_toggle_opt],
    }
    if manual_mode:
        toggle_checkbox["initial_options"] = [_toggle_opt]
    blocks: list = [{
        "type": "actions", "block_id": "as_manual_toggle",
        "elements": [toggle_checkbox],
    }]

    if manual_mode:
        # 코드 없는 공사 — 현장 정보·담당자 직접 입력
        addr_el = {
            "type": "plain_text_input", "action_id": "value",
            "placeholder": {"type": "plain_text",
                            "text": "예: 반포자이 아파트, 서울 서초구 신반포로 …"},
        }
        blocks.append({
            "type": "input", "block_id": "as_manual_address",
            "label": {"type": "plain_text", "text": "현장명 / 현장 주소"},
            "element": addr_el,
        })
        work_el = {
            "type": "plain_text_input", "action_id": "value", "multiline": True,
            "placeholder": {"type": "plain_text", "text": "예: 천장형 4way 3대 설치 (2023년)"},
        }
        blocks.append({
            "type": "input", "block_id": "as_manual_work", "optional": True,
            "label": {"type": "plain_text", "text": "공사 내용 (선택)"},
            "element": work_el,
        })
        mgr_options = _active_manager_options()
        if mgr_options:
            mgr_el = {
                "type": "static_select", "action_id": "value",
                "placeholder": {"type": "plain_text", "text": "담당자 선택 (영업)"},
                "options": mgr_options,
            }
        else:
            # users.db 로드 실패 fallback — 이름 직접 입력
            mgr_el = {
                "type": "plain_text_input", "action_id": "value",
                "placeholder": {"type": "plain_text", "text": "담당자 이름 (예: 고광일)"},
            }
        blocks.append({
            "type": "input", "block_id": "as_manual_manager",
            "label": {"type": "plain_text", "text": "담당자 (영업) — 알림 DM 대상"},
            "element": mgr_el,
        })
    else:
        # 기존 — 확정 프로젝트 코드 검색·선택
        project_element = {
            "type": "external_select", "action_id": "value",
            "min_query_length": 1,
            "placeholder": {"type": "plain_text", "text": "예: G3745 / R3845 (1글자부터 검색)"},
        }
        if initial_project_option:
            project_element["initial_option"] = initial_project_option
        blocks.append({
            "type": "input", "block_id": "as_project_code",
            "label": {"type": "plain_text", "text": "프로젝트 코드 (검색해서 선택)"},
            "element": project_element,
            "dispatch_action": True,  # 선택 즉시 block_actions 발동해 상세 pre-fill
        })
        if project_details:
            from dashboard.services.partner_names import card_partner
            _partner = card_partner(project_details.get('partner', '-'))
            info = (
                f"*📥 유입 구분 :* {project_details.get('inflow','-') or '-'}\n"
                + (f"*🤝 거래처명 :* {_partner}\n" if _partner else '') +
                f"*🏢 사업자명 :* {project_details.get('biz_display') or project_details.get('biz','-') or '-'}\n"
                f"*📍 현장 주소 :* {project_details.get('address','-') or '-'}\n"
                f"*👤 발주처 담당자 :* {project_details.get('client_manager','-') or '-'}\n"
                f"*📞 발주처 연락처 :* {project_details.get('client_phone','-') or '-'}\n"
                f"*✉️ 발주처 이메일 :* {project_details.get('client_email','-') or '-'}\n"
                f"*📋 공사 내용 :* {project_details.get('work_content','-') or '-'}\n"
                f"*🛠️ 도급 구분 :* {project_details.get('contract_type','-') or '-'}\n"
                f"*👷 시공자 :* {project_details.get('contractor','-') or '-'}\n"
                f"*💲 공사 금액 :* {project_details.get('amount','-') or '-'}\n"
                f"*📅 공사 시작 :* {project_details.get('work_start','-') or '-'}\n"
                f"*📅 공사 종료 :* {project_details.get('work_end','-') or '-'}"
            )
            info = _slack_esc_txt(info)   # 시트·리드 값 표시만 이스케이프(5차 점검 #6) — 라벨엔 & < > 없음
            # 상단 여백 (⠀ context) + 정보 섹션 + 하단 여백 divider
            blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]})
            blocks.append({"type": "section", "text": {"type": "mrkdwn", "text": info}})
            blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]})
            blocks.append({"type": "divider"})

    # 공통 — A/S 요청 내용
    request_element = {
        "type": "plain_text_input", "action_id": "value", "multiline": True,
        "placeholder": {"type": "plain_text", "text": "예: 실외기 소음 발생, 점검 필요"},
    }
    if initial_request_content:
        request_element["initial_value"] = initial_request_content
    blocks.append({
        "type": "input", "block_id": "request_content",
        "label": {"type": "plain_text", "text": "A/S 요청 내용"},
        "element": request_element,
    })
    return blocks


def _open_as_request_modal(client, trigger_id: str, user_id: str, channel_id: str = '') -> None:
    """`/as` 슬래시 → 요청 모달. channel_id = 명령을 친 채널(접수 결과 안내용, 2026-10-28)."""
    metadata = json.dumps({"user_id": user_id, "channel_id": channel_id}, ensure_ascii=False)
    view = {
        "type": "modal",
        "callback_id": "submit_as_request",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 요청"},
        "submit": {"type": "plain_text", "text": "제출"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": _as_request_view_blocks(),
    }
    client.views_open(trigger_id=trigger_id, view=view)


def _update_as_modal_with_project(client, body, action) -> None:
    """external_select 선택 → 프로젝트 상세 pre-fill 후 views.update."""
    from dashboard.services.as_service import get_project_details

    selected_option = action.get("selected_option") or {}
    selected_code = selected_option.get("value", '').strip()
    if not selected_code:
        return

    view = body["view"]
    view_id = view.get("id", '')
    view_hash = view.get("hash", '')
    metadata = view.get("private_metadata", '') or json.dumps({}, ensure_ascii=False)

    # 기존 A/S 요청 내용 보존
    current_content = ''
    try:
        current_content = (
            (view.get("state", {}) or {}).get("values", {})
            .get("request_content", {}).get("value", {})
            .get("value", '') or ''
        )
    except Exception:
        current_content = ''

    details = get_project_details(selected_code) or {}
    new_view = {
        "type": "modal",
        "callback_id": "submit_as_request",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 요청"},
        "submit": {"type": "plain_text", "text": "제출"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": _as_request_view_blocks(
            initial_project_option=selected_option,
            project_details=details,
            initial_request_content=current_content,
        ),
    }
    try:
        client.views_update(view_id=view_id, hash=view_hash, view=new_view)
    except Exception as exc:
        logger.warning(f"[SLACK/AS] views_update 실패: {exc}")


def _toggle_as_manual_mode(client, body, action) -> None:
    """'프로젝트 코드 없음' 체크박스 토글 → 수동/일반 모드 스왑 후 views.update."""
    checked = bool(action.get("selected_options"))
    view = body["view"]
    view_id = view.get("id", '')
    view_hash = view.get("hash", '')
    metadata = view.get("private_metadata", '') or json.dumps({}, ensure_ascii=False)
    # 이미 입력한 A/S 요청 내용 보존
    current_content = ''
    try:
        current_content = (
            (view.get("state", {}) or {}).get("values", {})
            .get("request_content", {}).get("value", {})
            .get("value", '') or ''
        )
    except Exception:
        current_content = ''
    new_view = {
        "type": "modal",
        "callback_id": "submit_as_request",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 요청"},
        "submit": {"type": "plain_text", "text": "제출"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": _as_request_view_blocks(
            manual_mode=checked,
            initial_request_content=current_content,
        ),
    }
    try:
        client.views_update(view_id=view_id, hash=view_hash, view=new_view)
    except Exception as exc:
        logger.warning(f"[SLACK/AS] 수동모드 토글 views_update 실패: {exc}")


def _send_as_manager_dm(client, as_no: str, project_code: str, card_data: dict,
                        proj: Optional[dict] = None,
                        card_channel: str = '', card_ts: str = '',
                        override: Optional[dict] = None) -> bool:
    """A/S 요청 등록 시 프로젝트 담당자(영업)에게 알림 DM.

    버튼 없는 안내 전용 — "담당하신 현장에 A/S 접수" + 채널 카드 permalink.
    접수는 다른 사람이 할 수 있으므로 담당자에겐 인지만 시킴 (2026-07-27 사용자 요구).

    override={'name','email'} 전달 시 코드 기반 조회 대신 그 담당자로 발송
    (코드 없는 수동 등록 A/S — 담당자 직접 지정).

    Returns: 발송 성공 여부. 담당자 미식별·이미 발송 시 False.
    """
    from dashboard.services.as_service import resolve_project_manager

    if override and (override.get('email') or '').strip():
        mgr_name = (override.get('name') or '').strip()
        email = (override.get('email') or '').strip()
    else:
        mgr_name, email = resolve_project_manager(project_code, proj=proj)
    if not email:
        logger.info(f'[SLACK/AS] 담당자 미식별 ({project_code or "수동"}) — DM skip')
        return False

    # 재발송 방지 (view_submission 재전송 대응)
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(f'as_manager_dm:{as_no}', email, nx=True, ex=60 * 60 * 24 * 30):
            logger.info(f'[SLACK/AS] 담당자 DM 이미 발송 ({as_no}) — skip')
            return False
    except Exception:
        pass

    # 채널 카드 permalink (있으면 상세 보기 링크)
    permalink = ''
    if card_channel and card_ts:
        try:
            _pl = client.chat_getPermalink(channel=card_channel, message_ts=card_ts)
            permalink = (_pl or {}).get('permalink', '') or ''
        except Exception as exc:
            logger.debug(f'[SLACK/AS] permalink 조회 실패 ({as_no}): {exc}')

    # 표시용 — 시트·리드 값은 슬랙 표기 이스케이프(11-14 보안 점검 3차)
    biz = _slack_esc_txt((proj or {}).get('biz_display') or (proj or {}).get('biz', '-') or '-')   # 나눠 내는 공사=두 사람
    address = _slack_esc_txt(card_data.get('현장주소') or (proj or {}).get('address', '-') or '-')
    work = _slack_esc_txt(card_data.get('공사내용') or (proj or {}).get('work_content', '-') or '-')
    req_content = _slack_esc_txt(card_data.get('요청 내용', '-') or '-')
    requester = _slack_esc_txt(card_data.get('요청자', '-') or '-')

    lines = [
        '⠀',
        f'🔔 *담당하신 현장에 A/S 요청이 접수됐어요*  `{as_no}`',
        '--------------------------------------------',
    ]
    if project_code:
        lines.append(f'🔗 프로젝트 코드 : `{project_code}`')
    else:
        lines.append('🏷️ 코드 이전 공사 (수동 등록)')
    from dashboard.services.partner_names import is_partner_name
    _partner = (proj or {}).get('partner', '-') or '-'
    if is_partner_name(_partner):          # 온라인·전화 등 분류값은 DM 에선 생략
        lines.append(f'🤝 거래처명 : {_slack_esc_txt(_partner)}')
    if biz and biz != '-':
        lines.append(f'🏢 사업자명 : {biz}')
    lines.append(f'📍 현장 주소 : {address}')
    if work and work != '-':
        lines.append(f'📋 공사 내용 : {work}')
    lines.append('--------------------------------------------')
    lines.append(f'📝 A/S 요청 내용 : {req_content}')
    lines.append(f'👤 요청자 : {requester}')
    lines.append('--------------------------------------------')
    if permalink:
        lines.append(f'🔗 <{permalink}|사후 관리 채널에서 상세 보기>')
    lines.append('_접수는 사후 관리 채널에서 진행돼요._')
    lines.append('⠀')
    dm_text = '\n'.join(lines)

    try:
        u = client.users_lookupByEmail(email=email)
        uid = u['user']['id']
        r = client.chat_postMessage(
            channel=uid, text=dm_text,
            unfurl_links=False, unfurl_media=False,
        )
        if r.get('ok'):
            logger.info(f'[SLACK/AS] 담당자 DM 발송 완료: {as_no} → {mgr_name}({email})')
            return True
        logger.warning(f'[SLACK/AS] 담당자 DM 응답 not ok ({as_no}): {r.get("error")}')
    except Exception as exc:
        logger.warning(f'[SLACK/AS] 담당자 DM 발송 예외 ({as_no}, {email}): {exc}')
    return False


def _as_tell_requester(client, body, text: str) -> None:
    """/as 요청자에게 접수 결과 안내 — 명령 친 채널에 본인만 보이게, 안 되면 DM (2026-10-28 점검: 성공·실패 모두
    아무 말이 없어 다른 채널에서 친 사람은 결과를 알 길이 없었음)."""
    user = (body.get('user') or {}).get('id', '')
    if not user:
        return
    try:
        md = json.loads(((body.get('view') or {}).get('private_metadata')) or '{}')
    except Exception:
        md = {}
    ch = (md or {}).get('channel_id', '') if isinstance(md, dict) else ''
    if ch:
        try:
            client.chat_postEphemeral(channel=ch, user=user, text=text)
            return
        except Exception:
            pass
    try:
        client.chat_postMessage(channel=user, text=text)
    except Exception as exc:
        logger.debug(f'[SLACK/AS] 요청자 안내 실패 (무시): {exc}')


def _as_tell_actor(client, body, channel: str, text: str) -> None:
    """A/S 접수·완료를 누른 사람에게만 안내 — 카드 채널에 본인만, 안 되면 DM (2026-10-28 5차)."""
    user = (body.get('user') or {}).get('id', '')
    if not user:
        return
    if channel:
        try:
            client.chat_postEphemeral(channel=channel, user=user, text=text)
            return
        except Exception:
            pass
    try:
        client.chat_postMessage(channel=user, text=text)
    except Exception as exc:
        logger.debug(f'[SLACK/AS] 안내 실패 (무시): {exc}')


def _process_as_request_submission(client, body, view) -> None:
    """요청 제출 → (일반) 프로젝트 조회 또는 (수동) 직접 입력 → 시트 append → 카드 발송.

    수동 모드 = '프로젝트 코드 없음' 체크 (코드 이전 공사). as_manual_address 블록 존재로 판별.
    """
    from dashboard.services.as_service import get_project_details, create_as_row

    values = view["state"]["values"]
    user_id = body.get("user", {}).get("id", "")
    requester_initial = _slack_user_to_initial(client, user_id) or '-'

    def _pt(block_id: str) -> str:
        try:
            return ((values.get(block_id, {}).get("value", {}) or {}).get("value", '') or '').strip()
        except Exception:
            return ''

    request_content = _pt("request_content")
    is_manual = "as_manual_address" in values

    if is_manual:
        # 코드 없는 공사 — 현장 정보·담당자 직접 입력
        address = _pt("as_manual_address")
        work_content = _pt("as_manual_work")
        if not address:
            logger.warning('[SLACK/AS] 수동 등록 현장 주소 누락')
            _as_tell_requester(client, body, ':x: 현장 주소가 비어 있어 A/S 요청을 접수하지 않았어요. 다시 /as 로 요청해 주세요.')
            return
        # 담당자: static_select(value=email) 또는 fallback plain_text(이름)
        mgr_name, mgr_email = '', ''
        mgr_state = values.get("as_manual_manager", {}).get("value", {}) or {}
        opt = mgr_state.get("selected_option")
        if opt:
            mgr_email = (opt.get("value") or '').strip()
            mgr_name = re.sub(
                r'\s*\([^)]*\)\s*$', '',
                (opt.get("text", {}) or {}).get("text", '') or '',
            ).strip()
        else:
            mgr_name = (mgr_state.get("value") or '').strip()
            if mgr_name:
                from dashboard.services.as_service import _email_from_manager_name
                mgr_email = _email_from_manager_name(mgr_name)
        project_code = ''
        details: dict = {}
        as_no, row_num = create_as_row(
            project_code='', address=address, work_content=work_content,
            work_end='', request_content=request_content, requester=requester_initial,
        )
        dm_override = {'name': mgr_name, 'email': mgr_email}
    else:
        # 기존 — 확정 프로젝트 코드 선택
        project_code = ''
        try:
            opt = values.get("as_project_code", {}).get("value", {}).get("selected_option", {})
            project_code = (opt or {}).get("value", "") or ''
        except Exception:
            pass
        project_code = project_code.strip()
        if project_code:
            # 같은 공사에 진행 중 A/S 가 있으면 새로 만들지 않음 — PM 과 같은 규칙 (2026-10-28 5차: 슬랙만 안 막아
            #   '요청됨' 이 둘 생기고 옛 건은 PM 에 안 보였음)
            try:
                from dashboard.blueprints.as_mgmt import _find_open_as
                _open = _find_open_as(project_code)
            except Exception:
                _open = None
            if _open:
                _as_tell_requester(client, body, (
                    f":information_source: `{project_code}` 에 이미 진행 중인 A/S *{_open.get('No')}* "
                    f"({_open.get('진행 상태')})가 있어 새로 만들지 않았어요. 그 카드에서 이어서 처리해 주세요."))
                return
        if not project_code:
            logger.warning('[SLACK/AS] 프로젝트 코드 누락')
            _as_tell_requester(client, body, ':x: 공사를 고르지 않아 A/S 요청을 접수하지 않았어요. 다시 /as 로 요청해 주세요.')
            return
        details = get_project_details(project_code) or {}
        address = details.get('address', '')
        work_content = details.get('work_content', '')
        as_no, row_num = create_as_row(
            project_code=project_code,
            address=address,
            work_content=work_content,
            work_end=details.get('work_end', ''),
            request_content=request_content,
            requester=requester_initial,
        )
        dm_override = None

    if not row_num:
        # 시트에 못 씀(또는 번호를 못 정함) — 카드·DM 없이 중단 (2026-10-28 5차: 예전엔 슬랙에만 있는 A/S 가 생겼음)
        _as_tell_requester(client, body, ':x: A/S 요청을 시트에 저장하지 못했어요. 잠시 후 다시 /as 로 요청해 주세요.')
        return

    channel = os.getenv('SLACK_AS_CHANNEL', '').strip()
    if not channel:
        logger.warning('[SLACK/AS] SLACK_AS_CHANNEL 미설정 — 카드 발송 skip')
        _as_tell_requester(client, body, f':warning: A/S 요청 {as_no} 은 등록했지만 A/S 채널 설정이 없어 카드를 올리지 못했어요. 관리자에게 알려 주세요.')
        return

    card_data = {
        'No': as_no,
        '프로젝트 코드': project_code,
        '현장주소': address,
        '공사내용': work_content,
        '공사 종료일': '' if is_manual else details.get('work_end', ''),
        '요청 내용': request_content,
        '요청자': requester_initial,
    }
    text = f"[A/S 요청] {as_no} {project_code or '(코드 없음)'}"
    blocks = _build_as_blocks(card_data, view_state='requested')

    try:
        client.conversations_join(channel=channel)
    except Exception:
        pass
    resp = client.chat_postMessage(channel=channel, text=text, blocks=blocks, unfurl_links=False)
    if resp.get('ok'):
        ts = resp.get('ts', '')
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            rc.set(f'as_card_msg:{as_no}', f'{channel}|{ts}', ex=60 * 60 * 24 * 365)
        except Exception as exc:
            logger.warning(f'[SLACK/AS] card 매핑 저장 실패: {exc}')
        logger.info(f'[SLACK/AS] 요청 카드 발송 완료: {as_no} ts={ts} (manual={is_manual})')
        _link = ''
        try:
            _link = (client.chat_getPermalink(channel=channel, message_ts=ts) or {}).get('permalink', '')
        except Exception:
            pass
        _as_tell_requester(client, body, (
            f':white_check_mark: A/S 요청 *{as_no}* 접수됐어요 ({project_code or "코드 없는 공사"}).'
            + (f' <{_link}|카드 보기>' if _link else '')))
        # 담당자(영업)에게 알림 DM — "담당 현장에 A/S 접수" (버튼 없는 안내)
        try:
            _send_as_manager_dm(client, as_no, project_code, card_data,
                                proj=(details or None), card_channel=channel, card_ts=ts,
                                override=dm_override)
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 담당자 DM 예외 (무시): {exc}')


def _as_accept_view(as_no, channel, message_ts, contractor='', contract_type='',
                    selected_type='', name_val='', date_start='', date_end='', memo=''):
    """A/S 접수 모달 뷰 빌더 (열기 + 유형 변경 시 views_update 공용).

    - 방문자 유형을 actions 블록 static_select 로 두어 선택 시 block_actions 발생 → 동적 갱신.
    - 서비스 기사: 이름칸 대신 읽기전용 표시(잠금). 외주: 시공자 자동 채움(수정 가능).
      내부: 자유 입력. 내부 공사(contract_type=='내부')는 외주 옵션 제외.
    - 날짜/메모/이름은 재렌더 시 기존 입력을 initial_* 로 보존.
    """
    contractor = '' if str(contractor).strip() == '-' else str(contractor).strip()
    metadata = json.dumps({
        "as_no": as_no, "channel": channel, "message_ts": message_ts,
        "contractor": contractor, "contract_type": contract_type,
    }, ensure_ascii=False)

    opts = [
        {"text": {"type": "plain_text", "text": "서비스 기사"}, "value": "서비스 기사"},
        {"text": {"type": "plain_text", "text": "내부 (아이티)"}, "value": "내부"},
    ]
    if str(contract_type).strip() != '내부':  # 내부 공사는 외주 A/S 불가
        opts.append({"text": {"type": "plain_text", "text": "외주 (시공자)"}, "value": "외주"})
    type_elem = {
        "type": "static_select", "action_id": "as_accept_type",
        "placeholder": {"type": "plain_text", "text": "선택"},
        "options": opts,
    }
    sel_opt = next((o for o in opts if o["value"] == selected_type), None)
    if sel_opt:
        type_elem["initial_option"] = sel_opt

    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": "*방문 예정자 유형* :"}},
        {"type": "actions", "block_id": "visitor_type", "elements": [type_elem]},
    ]
    # 이름 블록 — 유형별
    if selected_type == '서비스 기사':
        blocks.append({
            "type": "section", "block_id": "visitor_name_ro",
            "text": {"type": "mrkdwn", "text": "*방문 예정자 이름* : `서비스 기사` _(자동)_"},
        })
    elif selected_type in ('내부', '외주'):
        prefill = contractor if selected_type == '외주' else name_val
        el = {"type": "plain_text_input", "action_id": "value",
              "placeholder": {"type": "plain_text", "text": "예: 김철수"}}
        if prefill:
            el["initial_value"] = prefill
        blocks.append({
            "type": "input", "block_id": "visitor_name", "optional": True,
            "label": {"type": "plain_text", "text": "방문 예정자 이름"},
            "element": el,
        })
    else:  # 유형 미선택
        blocks.append({
            "type": "input", "block_id": "visitor_name", "optional": True,
            "label": {"type": "plain_text", "text": "방문 예정자 이름"},
            "hint": {"type": "plain_text", "text": "방문 예정자 유형을 먼저 선택하세요."},
            "element": {"type": "plain_text_input", "action_id": "value",
                        "placeholder": {"type": "plain_text", "text": "유형 선택 후 입력"}},
        })

    ds = {"type": "datepicker", "action_id": "value"}
    if date_start:
        ds["initial_date"] = date_start
    blocks.append({
        "type": "input", "block_id": "visit_date_start",
        "label": {"type": "plain_text", "text": "방문 예정일 (시작)"},
        "element": ds,
    })
    de = {"type": "datepicker", "action_id": "value"}
    if date_end:
        de["initial_date"] = date_end
    blocks.append({
        "type": "input", "block_id": "visit_date_end", "optional": True,
        "label": {"type": "plain_text", "text": "방문 예정일 (종료)"},
        "hint": {"type": "plain_text", "text": "여러 날 방문 (예: 7/1~7/3) 일 때만 입력. 단일이면 비워두세요."},
        "element": de,
    })
    me = {"type": "plain_text_input", "action_id": "value", "multiline": True,
          "placeholder": {"type": "plain_text", "text": "예: 접수번호 SVC-1234, 오전 방문 예정"}}
    if memo:
        me["initial_value"] = memo
    blocks.append({
        "type": "input", "block_id": "memo", "optional": True,
        "label": {"type": "plain_text", "text": "접수 메모 (선택)"},
        "hint": {"type": "plain_text", "text": "접수번호·특이사항 등. 메모/이력에 시간·이니셜과 함께 기록돼요."},
        "element": me,
    })

    return {
        "type": "modal", "callback_id": "submit_as_accept",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 접수"},
        "submit": {"type": "plain_text", "text": "접수 확정"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": blocks,
    }


def _open_as_accept_modal(client, body) -> None:
    """[🛠️ A/S 접수하기] 클릭 → 접수 모달 (유형 선택 시 이름칸 동적 잠금/자동채움)."""
    trigger_id = body["trigger_id"]
    raw_val = (body["actions"][0].get("value") or '').strip()
    as_no, contractor, contract_type = '', '', ''
    try:
        payload = json.loads(raw_val) if raw_val.startswith('{') else {}
        as_no = (payload.get('as_no', '') or '').strip()
        contractor = (payload.get('contractor', '') or '').strip()
        contract_type = (payload.get('contract_type', '') or '').strip()
    except Exception:
        pass
    if not as_no:
        as_no = raw_val  # 구 카드 fallback
    channel = body.get("channel", {}).get("id", "")
    message_ts = body.get("message", {}).get("ts", "")

    # placeholder(입력 없음) 즉시 오픈 → trigger_id 3초 안전. 구 카드(값 없음)는 아래
    #   시트 fallback(get_as_data + get_project_details, 여러 시트 호출)이 무거워 views.open
    #   앞에서 하면 만료(expired_trigger_id). input 은 update 시 처음 생겨 pre-fill 정상 적용.
    try:
        _resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal", "callback_id": "submit_as_accept",
            "title": {"type": "plain_text", "text": "A/S 접수"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                       "text": ":hourglass_flowing_sand: A/S 정보 불러오는 중..."}}],
        })
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.warning(f'[SLACK/AS] 접수 placeholder 오픈 실패 ({as_no}): {exc}')
        return
    view_id = ((_resp or {}).get('view') or {}).get('id', '')
    if not view_id:
        return

    # 구 카드(값 없음) → 시트 fallback 조회 (contractor / contract_type)
    if not contractor or not contract_type:
        try:
            from dashboard.services.as_service import get_as_data, get_project_details
            as_data = get_as_data(as_no) or {}
            code = (as_data.get('프로젝트 코드', '') or '').strip()
            if code and code != '-':
                proj = get_project_details(code) or {}
                contractor = contractor or (proj.get('contractor', '') or '').strip()
                contract_type = contract_type or (proj.get('contract_type', '') or '').strip()
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 프로젝트 정보 조회 실패 (무시): {exc}')

    view = _as_accept_view(as_no, channel, message_ts, contractor, contract_type)
    try:
        client.views_update(view_id=view_id, view=view)
    except Exception as exc:
        logger.error(f'[SLACK/AS] 접수 모달 렌더 실패 ({as_no}): {exc}', exc_info=True)


def _handle_as_accept_type_change(client, body) -> None:
    """방문자 유형 변경 → 이름칸 잠금/자동채움 반영해 모달 재렌더 (기존 입력 보존)."""
    view = body.get("view", {}) or {}
    meta = json.loads(view.get("private_metadata") or "{}")
    vals = (view.get("state", {}) or {}).get("values", {}) or {}

    sel = (vals.get("visitor_type", {}).get("as_accept_type", {}) or {}).get("selected_option") or {}
    selected_type = (sel or {}).get("value", '') or ''
    name_val = (vals.get("visitor_name", {}).get("value", {}) or {}).get("value", '') or ''
    date_start = (vals.get("visit_date_start", {}).get("value", {}) or {}).get("selected_date", '') or ''
    date_end = (vals.get("visit_date_end", {}).get("value", {}) or {}).get("selected_date", '') or ''
    memo = (vals.get("memo", {}).get("value", {}) or {}).get("value", '') or ''

    new_view = _as_accept_view(
        meta.get("as_no", ''), meta.get("channel", ''), meta.get("message_ts", ''),
        meta.get("contractor", ''), meta.get("contract_type", ''),
        selected_type=selected_type, name_val=name_val,
        date_start=date_start, date_end=date_end, memo=memo,
    )
    client.views_update(view_id=view.get("id"), hash=view.get("hash"), view=new_view)


def _process_as_accept_submission(client, body, view) -> None:
    """접수 제출 → 시트 갱신 → 카드 chat.update (State 2)."""
    from dashboard.services.as_service import (
        get_as_data, append_as_log, transition as _as_transition, STATUSES as _AS_STATUSES,
        COL_ACCEPTER, COL_ACCEPT_DATE, COL_VISITOR, COL_VISIT_DATE,
        STATUS_REQUESTED, STATUS_ACCEPTED,
    )
    from dashboard.blueprints.slack_helpers import _format_visit_date_range

    metadata = json.loads(view.get("private_metadata") or "{}")
    as_no = metadata.get("as_no", '')
    channel = metadata.get("channel", '')
    message_ts = metadata.get("message_ts", '')
    if not as_no:
        return

    # 상태 가드 — 요청됨 에서만 접수 (동시편집/중복 방지). 이미 처리됐으면 카드 정정 + 안내.
    _cur = get_as_data(as_no)
    if _cur is None:   # 못 읽으면 통과시키지 않음 (2026-10-28 5차)
        _as_tell_actor(client, body, channel, f':x: `{as_no}` 정보를 읽지 못해 접수하지 않았어요. 잠시 후 다시 눌러 주세요.')
        return
    cur_status = str(_cur.get('진행 상태', '')).strip() or STATUS_REQUESTED   # 빈 칸 = 요청됨(11-16)
    if cur_status != STATUS_REQUESTED:
        try:
            as_refresh_card(as_no)
            uid = body.get("user", {}).get("id", "")
            if channel and uid:
                client.chat_postEphemeral(
                    channel=channel, user=uid,
                    text=f'이미 처리된 A/S예요 (현재: {cur_status}). 카드를 새로고침했어요.')
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 접수 상태 가드 알림 실패 ({as_no}): {exc}')
        return

    values = view["state"]["values"]
    visitor_type = ''
    try:
        opt = values.get("visitor_type", {}).get("as_accept_type", {}).get("selected_option", {})
        visitor_type = (opt or {}).get("value", '') or ''
    except Exception:
        pass
    visitor_name = ''
    try:
        visitor_name = (values.get("visitor_name", {}).get("value", {}) or {}).get("value", '') or ''
    except Exception:
        pass
    visitor_name = visitor_name.strip()
    # 서비스 기사 → '서비스 기사' 그대로. 내부/외주 → 입력한 담당자 이름을 그대로 사용.
    if visitor_type == '서비스 기사':
        visitor = '서비스 기사'
    else:
        visitor = visitor_name or visitor_type or '-'
    date_start = (values.get("visit_date_start", {}).get("value", {}) or {}).get("selected_date", '') or ''
    date_end = (values.get("visit_date_end", {}).get("value", {}) or {}).get("selected_date", '') or ''
    visit_date = _format_visit_date_range(date_start, date_end)
    memo = ''
    try:
        memo = (values.get("memo", {}).get("value", {}) or {}).get("value", '') or ''
    except Exception:
        pass
    memo = memo.strip()

    user_id = body.get("user", {}).get("id", "")
    accepter = _slack_user_to_initial(client, user_id) or '-'
    accept_dt = datetime.now().strftime('%Y.%m.%d. %H:%M')

    # 상태 바꾸기는 한 곳에서(잠금 + 방금 바꾼 상태까지 확인) — 슬랙·PM 이 거의 동시에 접수해도 한 번만(11-16)
    ok, why = _as_transition(as_no, STATUS_REQUESTED, STATUS_ACCEPTED, {
        COL_ACCEPTER: accepter,
        COL_ACCEPT_DATE: accept_dt,
        COL_VISITOR: visitor,
        COL_VISIT_DATE: visit_date,
    })
    if not ok:
        logger.warning(f'[SLACK/AS] 접수 안 함 ({as_no}): {why}')
        if why in _AS_STATUSES:
            try:
                as_refresh_card(as_no)
            except Exception:
                pass
            _as_tell_actor(client, body, channel, f'이미 처리된 A/S예요 (현재: {why}). 카드를 새로고침했어요.')
        else:
            _as_tell_actor(client, body, channel, f':x: `{as_no}` 접수하지 않았어요 — {why} 카드는 그대로 두었어요.')
        return

    # 카드 chat.update — 시트 재조회로 완전한 데이터 사용
    # 2026-07-20 AS-0006 관측: Google Sheets eventual consistency 로 재조회 시 방금
    # 저장한 J/K/L 값이 아직 반영 안 되어 카드에 '-' 로 표시되는 이슈. 방금 update
    # 한 값을 직접 덮어써서 지연 우회.
    # 접수 메모(선택) — M열(메모/이력)에 누적. 카드엔 방금 값 직접 반영(지연 우회).
    new_log = append_as_log(as_no, memo, accepter) if memo else None
    data = get_as_data(as_no) or {}
    data['접수자'] = accepter
    data['접수 일자'] = accept_dt
    data['방문 예정자'] = visitor
    data['방문 예정일'] = visit_date
    data['진행 상태'] = STATUS_ACCEPTED
    if new_log is not None:
        data['조치 내용'] = new_log
    text = f"[A/S 접수 완료] {as_no}"
    blocks = _build_as_blocks(data, view_state='accepted')
    try:
        client.chat_update(channel=channel, ts=message_ts, text=text, blocks=blocks)
        logger.info(f'[SLACK/AS] 접수 완료: {as_no} by {accepter}')
    except Exception as exc:
        logger.error(f'[SLACK/AS] chat.update 실패 ({as_no}): {exc}', exc_info=True)


def _open_as_complete_modal(client, body) -> None:
    """[🎯 조치 완료] 클릭 → 조치 완료 모달 (조치 내용)."""
    trigger_id = body["trigger_id"]
    as_no = (body["actions"][0].get("value") or '').strip()
    channel = body.get("channel", {}).get("id", "")
    message_ts = body.get("message", {}).get("ts", "")

    metadata = json.dumps({
        "as_no": as_no, "channel": channel, "message_ts": message_ts,
    }, ensure_ascii=False)

    view = {
        "type": "modal",
        "callback_id": "submit_as_complete",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 조치 완료"},
        "submit": {"type": "plain_text", "text": "조치 완료"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": [
            {
                "type": "input", "block_id": "resolution",
                "label": {"type": "plain_text", "text": "조치 내용"},
                "element": {
                    "type": "plain_text_input", "action_id": "value", "multiline": True,
                    "placeholder": {"type": "plain_text", "text": "예: 실외기 팬 교체, 소음 해소 확인"},
                },
            },
        ],
    }
    client.views_open(trigger_id=trigger_id, view=view)


def _open_as_cancel_modal(client, body) -> None:
    """[✖️ 요청 취소] → 사유 창. 잘못 올린 A/S 를 가짜 조치 내용 없이 닫는다(2026-11-16)."""
    as_no = (body["actions"][0].get("value") or '').strip()
    metadata = json.dumps({"as_no": as_no, "channel": body.get("channel", {}).get("id", ""),
                           "message_ts": body.get("message", {}).get("ts", "")}, ensure_ascii=False)
    client.views_open(trigger_id=body["trigger_id"], view={
        "type": "modal", "callback_id": "submit_as_cancel", "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "A/S 요청 취소"},
        "submit": {"type": "plain_text", "text": "요청 취소"},
        "close": {"type": "plain_text", "text": "닫기"},
        "blocks": [
            {"type": "section", "text": {"type": "mrkdwn",
                                         "text": f"`{as_no}` 요청을 취소해요. 같은 공사에 새 A/S 를 올릴 수 있게 돼요."}},
            {"type": "input", "block_id": "reason", "label": {"type": "plain_text", "text": "취소 사유"},
             "element": {"type": "plain_text_input", "action_id": "value",
                         "placeholder": {"type": "plain_text", "text": "예: 잘못 등록함 · 고객이 자체 해결"}}},
        ],
    })


def _process_as_cancel_submission(client, body, view) -> None:
    """요청 취소 제출 → 상태 '요청 취소' + 메모/이력에 사유 → 카드 회색(버튼 없음)."""
    from dashboard.services.as_service import (
        append_as_log, transition as _as_transition, STATUSES as _AS_STATUSES,
        OPEN_STATUSES as _AS_OPEN, STATUS_CANCELLED,
    )
    metadata = json.loads(view.get("private_metadata") or "{}")
    as_no = metadata.get("as_no", '')
    channel = metadata.get("channel", '')
    if not as_no:
        return
    reason = ((view["state"]["values"].get("reason", {}).get("value", {}) or {}).get("value", '') or '').strip()
    user_id = body.get("user", {}).get("id", "")
    who = _slack_user_to_initial(client, user_id) or '-'
    ok, why = _as_transition(as_no, _AS_OPEN, STATUS_CANCELLED)
    if not ok:
        logger.warning(f'[SLACK/AS] 요청 취소 안 함 ({as_no}): {why}')
        if why in _AS_STATUSES:
            try:
                as_refresh_card(as_no)
            except Exception:
                pass
            _as_tell_actor(client, body, channel, f'취소할 수 없는 상태예요 (현재: {why}). 카드를 새로고침했어요.')
        else:
            _as_tell_actor(client, body, channel, f':x: `{as_no}` 요청 취소하지 않았어요 — {why}')
        return
    new_log = append_as_log(as_no, f'요청 취소 — {reason}', who)
    override = {'진행 상태': STATUS_CANCELLED}
    if new_log is not None:
        override['조치 내용'] = new_log
    try:
        as_refresh_card(as_no, override=override)
    except Exception as exc:
        logger.warning(f'[SLACK/AS] 요청 취소 카드 갱신 실패 ({as_no}): {exc}')
    logger.info(f'[SLACK/AS] 요청 취소: {as_no} by {who} — {reason}')


def _process_as_complete_submission(client, body, view) -> None:
    """조치 완료 제출 → 시트 갱신 → 카드 chat.update (State 3)."""
    from dashboard.services.as_service import (
        get_as_data, append_as_log, transition as _as_transition, STATUSES as _AS_STATUSES,
        STATUS_REQUESTED, STATUS_ACCEPTED, STATUS_COMPLETED,
    )

    metadata = json.loads(view.get("private_metadata") or "{}")
    as_no = metadata.get("as_no", '')
    channel = metadata.get("channel", '')
    message_ts = metadata.get("message_ts", '')
    if not as_no:
        return

    values = view["state"]["values"]
    resolution = (values.get("resolution", {}).get("value", {}) or {}).get("value", '') or ''
    resolution = resolution.strip()
    if not resolution:
        logger.warning(f'[SLACK/AS] 조치 내용 누락 ({as_no})')
        return

    # 상태 가드 — 접수 완료 에서만 조치완료 (동시편집/중복 방지). 이미 처리됐으면 카드 정정 + 안내.
    _cur = get_as_data(as_no)
    if _cur is None:
        _as_tell_actor(client, body, channel, f':x: `{as_no}` 정보를 읽지 못해 조치완료하지 않았어요. 잠시 후 다시 눌러 주세요.')
        return
    cur_status = str(_cur.get('진행 상태', '')).strip() or STATUS_REQUESTED   # 빈 칸 = 요청됨 → 접수부터(11-16)
    if cur_status != STATUS_ACCEPTED:
        try:
            as_refresh_card(as_no)
            uid = body.get("user", {}).get("id", "")
            if channel and uid:
                client.chat_postEphemeral(
                    channel=channel, user=uid,
                    text=f'조치완료할 수 없는 상태예요 (현재: {cur_status}). 카드를 새로고침했어요.')
        except Exception as exc:
            logger.warning(f'[SLACK/AS] 완료 상태 가드 알림 실패 ({as_no}): {exc}')
        return

    user_id = body.get("user", {}).get("id", "")
    completer = _slack_user_to_initial(client, user_id) or '-'
    ok, why = _as_transition(as_no, STATUS_ACCEPTED, STATUS_COMPLETED)
    if not ok:
        logger.warning(f'[SLACK/AS] 조치완료 안 함 ({as_no}): {why}')
        if why in _AS_STATUSES:
            try:
                as_refresh_card(as_no)
            except Exception:
                pass
            _as_tell_actor(client, body, channel, f'조치완료할 수 없는 상태예요 (현재: {why}). 카드를 새로고침했어요.')
        else:
            _as_tell_actor(client, body, channel, f':x: `{as_no}` 조치완료하지 않았어요 — {why} 카드는 그대로 두었어요.')
        return
    # 조치 내용도 M열(메모/이력)에 누적 (덮어쓰지 않음). 카드엔 방금 값 직접 반영(지연 우회).
    new_log = append_as_log(as_no, resolution, completer)

    data = get_as_data(as_no) or {}
    if new_log is not None:
        data['조치 내용'] = new_log
    data['진행 상태'] = STATUS_COMPLETED
    text = f"[A/S 조치 완료] {as_no}"
    blocks = _build_as_blocks(data, view_state='completed')
    try:
        client.chat_update(channel=channel, ts=message_ts, text=text, blocks=blocks)
        logger.info(f'[SLACK/AS] 조치 완료: {as_no}')
    except Exception as exc:
        logger.error(f'[SLACK/AS] chat.update 실패 ({as_no}): {exc}', exc_info=True)



# ─────────────────────────────────────────────────────────────
# /공사확정 — 슬랙 모달로 공사 확정 등록 (모바일 친화)
# ─────────────────────────────────────────────────────────────
_PROJECT_COMPANY_OPTIONS = ["글로벌", "글로벌그룹", "플랜트"]
# 화면 표기 '플랜트' → 시트·코드 규칙 값 '플렌트' (company_prefix_map·시트 B열·PM 이 '플렌트'). 안 바꾸면
#   코드 접두사를 못 찾아 등록이 매번 실패했음 (2026-10-28 점검).
_PROJECT_COMPANY_SHEET_VALUE = {"플랜트": "플렌트"}
# 유입 구분 = 실제 플랫폼 (시트 D열 드롭다운과 같은 값). '온라인'은 플랫폼을 알 수 없는 옛 공사 전용이라
# 새 등록에선 뺌 — PM도 글로벌그룹에서 '온라인'을 못 고름 (2026-10-23)
_PROJECT_SOURCE_OPTIONS = ["거래처", "홈페이지", "전화", "당근", "카카오톡", "채널톡", "큐플레이스", "숨고",
                           "메일", "소개", "중고판매", "기타"]


def _search_company_names(query: str) -> list:
    """시트의 사업자명 unique 목록에서 query 부분 매칭. 슬랙 옵션 형식으로 반환.

    Slack 제약:
    - 최대 100 options per response
    - option text/value 최대 75자
    - min_query_length=1 — 빈 query는 빈 결과
    """
    if not query:
        return []
    from dashboard.services.project_service import load_data
    df = load_data()
    if df is None or df.empty or '사업자명' not in df.columns:
        return []
    # 시트의 사업자명 unique (캐시돼 있어 빠름)
    names = df['사업자명'].dropna().astype(str).str.strip().unique().tolist()
    # 나눠 내는 공사의 '최영희 / 기종원' 모음은 상호가 아니라 뺌 (2026-10-28)
    from dashboard.services.payer_split import is_split_biz_value
    names = [n for n in names if n and n != '-' and not is_split_biz_value(n)]
    # 부분 매칭 (대소문자 무관)
    q = query.lower()
    matched = [n for n in names if q in n.lower()]
    matched = sorted(set(matched))[:100]  # 슬랙 100개 제한
    return [
        {"text": {"type": "plain_text", "text": n[:75]}, "value": n[:75]}
        for n in matched
    ]


def _search_partner_names(query: str) -> list:
    """/공사확정 거래처명 검색 — 시트 거래처명 중 실제 이름(온라인·전화 등 분류값 제외) 부분 매칭.

    목록에 똑같은 이름이 없으면 입력한 그대로를 '새 거래처'로 둔다(외부 선택은 자유 입력이 없어서). 비슷한
    이름이 있으면 맨 아래 — 맨 위면 '메이드'까지 치고 습관대로 눌러 잘린 거래처가 생김(2026-10-28).
    """
    q = (query or '').strip()
    if not q:
        return []
    from dashboard.services.partner_names import is_partner_name, known_partner_names, short_name
    from dashboard.services.project_service import get_project_records
    names = known_partner_names(get_project_records() or [])
    ql = q.lower().replace(' ', '')
    matched = [n for n in names if ql in n.lower().replace(' ', '')][:99]
    options = [{"text": {"type": "plain_text", "text": n[:75]}, "value": n[:75]} for n in matched]
    new = short_name(q)[:75]
    if is_partner_name(new) and new not in matched:
        options.append({"text": {"type": "plain_text", "text": f"새 거래처로 추가: {new}"[:75]}, "value": new})
    return options[:100]


def _open_project_modal(client, trigger_id: str, channel: str, user_id: str):
    """공사 확정 등록 모달 — 핵심 11개 필드."""
    def _select_options(values):
        return [
            {"text": {"type": "plain_text", "text": v}, "value": v}
            for v in values
        ]

    metadata = json.dumps({"channel": channel, "user_id": user_id})
    view = {
        "type": "modal",
        "callback_id": "submit_project",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "공사 확정 등록"},
        "submit": {"type": "plain_text", "text": "등록"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": [
            {
                "type": "input", "block_id": "company",
                "label": {"type": "plain_text", "text": "내부 사업자 (우리 회사)"},
                "element": {
                    "type": "static_select", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "선택"},
                    "options": _select_options(_PROJECT_COMPANY_OPTIONS),
                },
            },
            {
                "type": "input", "block_id": "source",
                "label": {"type": "plain_text", "text": "유입 구분"},
                "element": {
                    "type": "static_select", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "선택"},
                    "options": _select_options(_PROJECT_SOURCE_OPTIONS),
                },
            },
            {
                "type": "input", "block_id": "partner_name",
                "optional": True,
                "label": {"type": "plain_text", "text": "거래처명 (일을 맡긴 업체)"},
                "hint": {
                    "type": "plain_text",
                    "text": "유입 구분이 거래처면 꼭 고르세요. 그 밖은 비워 두면 자동으로 채워요.",
                },
                "element": {
                    "type": "external_select",
                    "action_id": "value",
                    "min_query_length": 1,
                    "placeholder": {"type": "plain_text", "text": "예: 메이드바이 (목록에 없으면 이름 입력)"},
                },
            },
            {
                "type": "input", "block_id": "company_name",
                "optional": True,
                "label": {"type": "plain_text", "text": "사업자명 (사업자등록증 상호)"},
                "element": {
                    "type": "external_select",
                    "action_id": "value",
                    "min_query_length": 1,
                    "placeholder": {
                        "type": "plain_text",
                        "text": "예: 삼성 / 한국 / 김밥 (등록증 받기 전이면 비워 두세요)",
                    },
                },
            },
            {
                "type": "input", "block_id": "address",
                "label": {"type": "plain_text", "text": "현장 주소"},
                "element": {
                    "type": "plain_text_input", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "예: 서울 강남구 테헤란로 152"},
                },
            },
            {
                "type": "input", "block_id": "customer", "optional": True,
                "label": {"type": "plain_text", "text": "발주처 담당자"},
                "element": {"type": "plain_text_input", "action_id": "value"},
            },
            {
                "type": "input", "block_id": "contact", "optional": True,
                "label": {"type": "plain_text", "text": "발주처 연락처"},
                "element": {
                    "type": "plain_text_input", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "예: 010-1234-5678"},
                },
            },
            {
                "type": "input", "block_id": "start_date",
                "label": {"type": "plain_text", "text": "공사 시작"},
                "element": {"type": "datepicker", "action_id": "value"},
            },
            {
                "type": "input", "block_id": "end_date",
                "label": {"type": "plain_text", "text": "공사 종료"},
                "element": {"type": "datepicker", "action_id": "value"},
            },
            {
                "type": "input", "block_id": "content",
                "label": {"type": "plain_text", "text": "공사 내용"},
                "element": {
                    "type": "plain_text_input", "action_id": "value", "multiline": True,
                    "placeholder": {"type": "plain_text", "text": "예: LG 천장형 4way 2대 설치"},
                },
            },
            {
                "type": "input", "block_id": "amount",
                "label": {"type": "plain_text", "text": "공사 금액 (VAT 별도, 숫자만)"},
                "element": {
                    "type": "plain_text_input", "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "예: 4600000"},
                },
            },
            {
                "type": "input", "block_id": "vat", "optional": True,
                "label": {"type": "plain_text", "text": "부가세"},
                "element": {
                    "type": "checkboxes", "action_id": "value",
                    "options": [
                        {"text": {"type": "plain_text", "text": "VAT 별도 (10% 추가)"},
                         "value": "true"},
                    ],
                },
            },
        ],
    }
    client.views_open(trigger_id=trigger_id, view=view)


_PROJECT_AMOUNT_MAX = 1_000_000_000   # 지금까지 최대 공사 2억(11-05 기준 4,251건) — 10억 넘으면 입력 실수
_AMOUNT_COMMA_RE = re.compile(r'^\d{1,3}(,\d{3})+$')


def _project_amount_input_error(raw) -> str:
    """공사 금액 칸 입력 검사 — 문제 있으면 모달 오류 문구, 없으면 ''.

    예전엔 숫자만 뽑아 읽어, 미리 채워진 기존 금액 뒤에 새 금액을 이어 쓴 '4,000,0003,700,000'이
    40조 원 요청으로 나갔다 (2026-11-05 G4258-MW). 쉼표 자리가 틀리거나 숫자·쉼표·'원' 외 글자가
    섞였거나(예: '370만' → 370원으로 읽힘) 10억 원을 넘으면 막는다. 빈 칸은 각 창의 기존 처리대로.
    """
    s = re.sub(r'\s+', '', str(raw or ''))
    if s.endswith('원'):
        s = s[:-1]
    if not s:
        return ''
    if not (s.isdigit() or _AMOUNT_COMMA_RE.match(s)):
        return '금액 형식이 맞지 않아요. 기존 금액을 지우고 새 금액만 숫자로 입력해 주세요. (예: 3,700,000)'
    if int(s.replace(',', '')) > _PROJECT_AMOUNT_MAX:
        return '10억 원이 넘는 금액이에요. 기존 금액 뒤에 이어 쓰지 않았는지 확인해 주세요.'
    return ''


def _process_project_submission(client, body, view):
    """공사 확정 모달 제출 → 시트 등록 + Calendar + #공사_확정 알림."""
    metadata = json.loads(view.get("private_metadata") or "{}")
    channel = metadata.get("channel", "")
    user_id = metadata.get("user_id") or body["user"]["id"]
    state = view["state"]["values"]

    # 모달 입력
    company = _v(state, "company")
    company = _PROJECT_COMPANY_SHEET_VALUE.get(company, company)
    source = _v(state, "source")
    partner_name = (_v(state, "partner_name") or '').strip()        # 비면 자동 (_prepare_project_defaults)
    company_name = (_v(state, "company_name") or '').strip() or '-'  # 선택 입력
    address = (_v(state, "address") or '').strip()
    customer = (_v(state, "customer") or '').strip()
    contact = (_v(state, "contact") or '').strip()
    start_date = _v(state, "start_date")
    end_date = _v(state, "end_date")
    content = (_v(state, "content") or '').strip()
    amount_raw = (_v(state, "amount") or '').strip()
    vat_separate = bool(_v_multi(state, "vat"))

    # 영업 담당자: 슬랙 사용자 → 한국 이름
    # 공사 봇 토큰엔 users:read.email 스코프가 없을 수 있어 메인 봇 client로 매핑
    manager_name = ''
    if _slack_app:
        try:
            manager_name = _slack_user_to_korean_name(_slack_app.client, user_id)
        except Exception as exc:
            logger.warning(f"[SLACK/공사확정] 메인 봇으로 사용자 매핑 실패: {exc}")
    if not manager_name:
        # 폴백: 공사 봇 client로 시도
        manager_name = _slack_user_to_korean_name(client, user_id) or '미지정'

    # 금액 정규화 (콤마/원 제거)
    amount_digits = ''.join(ch for ch in amount_raw if ch.isdigit())

    data = {
        '사업자': company,
        '담당자': manager_name,
        '유입 구분': source,
        '거래처명': partner_name,
        '사업자명': company_name,
        '현장 주소': address,
        '발주처 담당자': customer,
        '발주처 연락처': contact,
        '공사 시작': start_date,
        '공사 종료': end_date,
        '공사 내용': content,
        '총액 1': amount_digits or '0',
        '부가세': vat_separate,
    }

    try:
        code = _slack_create_project(data)
        from dashboard.services.partner_names import display_name
        _title = display_name(data)
        msg = (
            f":white_check_mark: *{_title if _title != '-' else '공사'}* 등록 완료 — "
            f"`{code}`\n_담당자: {manager_name} · 시작: {start_date} · "
            f"금액: {int(amount_digits or 0):,}원_"
        )
        client.chat_postEphemeral(
            channel=channel or user_id, user=user_id, text=msg,
        )
    except Exception as exc:
        logger.error(f"[SLACK/공사확정] 등록 실패: {exc}", exc_info=True)
        client.chat_postEphemeral(
            channel=channel or user_id, user=user_id,
            text=(":x: 공사 등록에 실패했어요. 잠시 후 다시 시도하거나 관리자에게 알려 주세요." f" (사유: {_reason_ko(str(exc))})"),
        )


def _slack_create_project(data: dict) -> str:
    """슬랙 진입점 — 시트 등록 + 후처리. 성공 시 프로젝트 코드 반환.

    Flask request context 없이 동작 (직접 service 함수 호출).
    """
    from dashboard.services.project_service import (
        get_sheets_manager, load_data, _auto_project_code,
        invalidate_project_cache,
    )
    from dashboard.blueprints.projects import (
        _prepare_project_defaults, _build_row_values, _build_project_response_data,
        _promote_partner_after_create,
    )
    from dashboard.services.calendar_service import create_project_calendar_event
    from dashboard.services.project_slack_notifier import send_project_created_notification

    sheet_id = os.getenv('GOOGLE_SHEET_ID', '').strip()
    if not sheet_id:
        raise Exception('GOOGLE_SHEET_ID 미설정')

    df = load_data()
    next_row = (len(df) + 2) if df is not None and not df.empty else 2

    company = str(data.get('사업자', '')).strip()
    owner = str(data.get('담당자', '')).strip()
    code = _auto_project_code(df, company, owner)
    if not code:
        raise Exception(f'프로젝트 코드 생성 실패 (사업자={company}, 담당자={owner})')
    data['프로젝트 코드'] = code

    manager = get_sheets_manager()
    partner_promote = _prepare_project_defaults(data, next_row, manager)
    values = _build_row_values(data, manager, next_row)
    result = manager.append_row(sheet_id, values)
    if not result:
        raise Exception('시트 등록 실패')

    # 후처리 (실패해도 등록은 성공으로 간주)
    try:
        invalidate_project_cache(code)
    except Exception as exc:
        logger.warning(f"[SLACK/공사확정] 캐시 무효화 실패: {exc}")

    project_data = {}
    try:
        project_data = _build_project_response_data(code, data)
        create_project_calendar_event(project_data)
    except Exception as exc:
        logger.warning(f"[SLACK/공사확정] Calendar 등록 실패: {exc}")
    # 일정공유 자동 일정 — 관리 사이트 등록과 같게(11-30 점검 — 이 길은 자동 일정을 부르지 않았음)
    try:
        from dashboard.services import auto_calendar
        _rec = dict(project_data or data)
        _rec['프로젝트 코드'] = code
        auto_calendar.ensure_bg(_rec, 'slack:공사확정')
    except Exception as exc:
        logger.error(f"[SLACK/공사확정] 자동 일정 시작 실패 ({code}): {type(exc).__name__}: {exc}", extra={'force_alert': True})

    try:
        send_project_created_notification(data, code)
    except Exception as exc:
        logger.warning(f"[SLACK/공사확정] #공사_확정 알림 실패: {exc}")

    _promote_partner_after_create(code, partner_promote, data.get('담당자', ''))
    return code


# ─────────────────────────────────────────────────────────────
# Flask endpoint — 슬랙이 호출하는 단일 진입점
# ─────────────────────────────────────────────────────────────
_MODAL_FAIL_NOTIFIED: dict = {}   # trigger_id → 시각 (같은 클릭에 안내 두 번 방지)


_REASON_KO = {
    'row_not_found': '시트에서 이 공사를 찾지 못했어요',
    'already_active': '취소된 공사가 아니에요(이미 진행 중)',
    'already_cancelled': '이미 취소된 공사예요',
    'no_changes': '바뀐 내용이 없어요',
    'not_found': '공사를 찾지 못했어요',
}


def _reason_ko(reason) -> str:
    """처리 결과 사유 코드·예외 문구 → 직원이 읽을 한국어 (2026-10-28 점검 — row_not_found 같은 코드가 그대로
    나갔음). 한글이 섞인 문장은 그대로, 모르는 영어 코드는 '처리 중 오류'로."""
    s = str(reason or '').strip()
    if s in _REASON_KO:
        return _REASON_KO[s]
    if re.search(r'[가-힣]', s):
        return s[:120]
    return '처리 중 오류가 발생했어요'


def _modal_closed_by_user(exc) -> bool:
    """views.update 가 not_found = 채우려던 창이 이미 닫힘(또는 다시 눌러 새 창으로 바뀜). 오류 알림 denylist 와 같은 기준."""
    s = str(exc or '')
    return 'views.update' in s and "'error': 'not_found'" in s


def _notify_modal_open_failed(client, body) -> None:
    """버튼·명령을 눌렀는데 창이 안 열렸을 때 누른 사람에게만 '다시 눌러 주세요' (2026-10-28 점검 —
    예전엔 로그만 남고 화면엔 아무 일도 없어 매니저가 눌린 줄도 몰랐음. 재시작 직후·응답 지연으로 trigger_id
    3초가 지나는 경우 등). body = 버튼 body 또는 슬래시 command.

    호출부는 모두 except 블록 안이라 지금 처리 중인 예외를 본다 — '불러오는 중' 창을 누른 사람이 직접 닫아
    내용 채우기(views.update)가 not_found 면 안내하지 않는다(2026-11-03 재시작 직후 공사 수정 2건).
    """
    if _modal_closed_by_user(sys.exc_info()[1]):
        return
    try:
        body = body or {}
        user = (body.get('user') or {}).get('id', '') if isinstance(body.get('user'), dict) else ''
        user = user or body.get('user_id', '')
        channel = ((body.get('channel') or {}).get('id', '') if isinstance(body.get('channel'), dict) else '') \
            or (body.get('container') or {}).get('channel_id', '') or body.get('channel_id', '')
        tid = body.get('trigger_id') or ''
        if not user:
            return
        now = time.time()
        if tid:
            if tid in _MODAL_FAIL_NOTIFIED:
                return
            _MODAL_FAIL_NOTIFIED[tid] = now
            for k in [k for k, t in _MODAL_FAIL_NOTIFIED.items() if now - t > 600]:
                _MODAL_FAIL_NOTIFIED.pop(k, None)
        text = ':warning: 창을 여는 데 실패했어요. 잠시 후 버튼(또는 명령)을 한 번 더 눌러 주세요.'
        if channel:
            try:
                client.chat_postEphemeral(channel=channel, user=user, text=text)
                return
            except Exception:
                pass
        client.chat_postMessage(channel=user, text=text)
    except Exception as exc:
        logger.debug(f'[SLACK] 창 열기 실패 안내 실패 (무시): {exc}')


def _run_bg_with_notify(client, body, action_label: str, work_fn) -> None:
    """배경 스레드 실행 유틸. 실패 시 매니저에게 ephemeral 안내 (2026-07-10).

    각 handler 안의 `def _bg(): try: ... except: logger.error(...)` 패턴 대체.
    매니저 관점: 취소·편집 등 명시적 액션 후 응답 없으면 성공/실패 판단 어려움 → 실패 시
    확실한 안내로 재시도 유도.

    Args:
        client: slack client
        body: slack action body (user.id, channel.id 있음)
        action_label: '공사 확정', '공사 취소' 등 사용자에게 노출할 액션 이름
        work_fn: 실제 작업 함수 (인자 없음)
    """
    def _run():
        try:
            work_fn()
        except Exception as exc:
            import uuid as _uuid_e
            error_id = str(_uuid_e.uuid4())[:8]
            logger.error(
                f'[SLACK/BG] {action_label} 실패 (error_id={error_id}): {exc}',
                exc_info=True,
            )
            # 매니저에게 안내 — 버튼은 body.channel, 모달 제출은 private_metadata 의 channel, 둘 다 없으면 DM
            #   (예전엔 모달 제출에 channel 이 없어 공사 정보 수정 실패 안내가 한 번도 안 나갔음, 2026-10-28)
            try:
                user_id = (body.get('user') or {}).get('id', '')
                channel = (body.get('channel') or {}).get('id', '') or \
                          (body.get('container') or {}).get('channel_id', '')
                if not channel:
                    try:
                        _md = json.loads(((body.get('view') or {}).get('private_metadata')) or '{}')
                        channel = (_md.get('channel') or _md.get('channel_id') or '') if isinstance(_md, dict) else ''
                    except Exception:
                        channel = ''
                text = (
                    f':x: *{action_label}* 처리 중 오류가 발생했어요.\n'
                    f'잠시 후 다시 시도해 주세요.\n'
                    f'오류 ID: `{error_id}` (관리자 문의 시 전달)'
                )
                if user_id and channel:
                    try:
                        client.chat_postEphemeral(channel=channel, user=user_id, text=text)
                        channel = 'sent'
                    except Exception:
                        channel = ''
                if user_id and channel != 'sent':
                    client.chat_postMessage(channel=user_id, text=text)
            except Exception as notify_exc:
                logger.debug(f'[SLACK/BG] 매니저 알림 실패 (무시): {notify_exc}')
    threading.Thread(target=_run, daemon=True).start()


def _slack_signature_ok() -> bool:
    """요청이 우리 슬랙 앱 중 하나의 서명 비밀값으로 서명됐는지 (시간 5분 이내). Bolt 와 같은 방식."""
    try:
        from slack_sdk.signature import SignatureVerifier
    except Exception:
        return False
    body = request.get_data(cache=True, as_text=True)
    ts = request.headers.get('X-Slack-Request-Timestamp', '')
    sig = request.headers.get('X-Slack-Signature', '')
    if not ts or not sig:
        return False
    for secret in (_SIGNING_SECRET, _PROJECT_SIGNING_SECRET, _VISIT_SIGNING_SECRET, _AS_SIGNING_SECRET,
                   _INVOICE_SIGNING_SECRET, _PAYMENT_SIGNING_SECRET, _DOCVIEW_SIGNING_SECRET,
                   _EAPPROVAL_SIGNING_SECRET, _LEAVE_SIGNING_SECRET, _KAKAO_SIGNING_SECRET):
        if secret and SignatureVerifier(secret).is_valid(body=body, timestamp=ts, signature=sig):
            return True
    return False


def _is_slack_retry_duplicate() -> bool:
    """같은 Slack 이벤트(event_id)가 다시 들어왔는지 — 이미 처리한 것이면 True(건너뜀).

    Slack Events API 는 3초 안에 200 을 못 받으면 같은 event_id 로 최대 3회 재전송.
    Headers: X-Slack-Retry-Num(1, 2, 3) · X-Slack-Retry-Reason('http_timeout' 등)

    2026-10-20: 예전엔 재전송이 왔을 때부터 event_id 를 기록해, 원본 + 1차 재전송이 둘 다 처리됐다
      (R4187-MJ 사업자등록증 저장·안내 2번 + Drive 파일 2개 — 공사봇이 재시작 후 첫 요청에서
      초기화하느라 응답이 3초를 넘김). → 원본 요청부터 기록(NX)하고, 이미 본 event_id 면 건너뜀.
    """
    retry_num = request.headers.get('X-Slack-Retry-Num', '')
    retry_reason = request.headers.get('X-Slack-Retry-Reason', '')
    try:
        body = request.get_json(silent=True) or {}
    except Exception:
        body = {}
    event_id = (body.get('event_id') or '') if isinstance(body, dict) else ''
    # slash command / interactive payload 는 event_id 없음 — 처리
    if not event_id:
        if retry_num:
            # slash command 재시도 케이스는 상황상 매우 드묾. 로그만 남기고 계속 진행
            logger.info(f'[SLACK/RETRY] event_id 없는 재시도 (reason={retry_reason}) — 계속 진행')
        return False
    # 서명이 맞는 요청만 '처리함' 표시를 남긴다 (2026-11-13 보안 점검) — 예전엔 서명 확인(Bolt) 전에
    #   본문의 event_id 로 표시를 남겨, 서명 없는 가짜 요청이 진짜 이벤트를 '이미 처리'로 만들어 버릴 수 있었음.
    #   서명이 틀리면 표시 없이 넘기고 Bolt 가 401 로 거절한다.
    if not _slack_signature_ok():
        return False
    try:
        from dashboard.utils.redis_client import get_redis_client as _grc
        rc = _grc().redis
        dedup_key = f"slack_event_seen:{body.get('api_app_id') or ''}:{event_id}"
        # NX + 1시간 TTL — 처음 보는 event 면 마킹하고 처리 진행
        first_seen = rc.set(dedup_key, retry_num or '0', nx=True, ex=3600)
        if not first_seen:
            logger.warning(
                f'[SLACK/RETRY] 중복 event 무시: event_id={event_id[:12]}… '
                f'retry={retry_num or "-"} reason={retry_reason or "-"}'
            )
            return True
    except Exception as exc:
        logger.warning(f'[SLACK/RETRY] Redis dedup 실패 (계속 진행): {exc}')
    return False


@slack_bp.route("/events", methods=["POST"])
def slack_events():
    """슬랙 → 우리 서버 webhook (메인 봇: 모든 이벤트/명령/인터랙션 통합 endpoint)"""
    if _slack_handler is None:
        if not _init_slack_app():
            return jsonify({"error": "Slack bot not configured"}), 503

    # Slack retry idempotency (2026-07-10)
    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _slack_handler.handle(request)


@slack_bp.route("/project-events", methods=["POST"])
def slack_project_events():
    """슬랙 → 공사 현황 알림 봇 전용 endpoint (/공사확정 슬래시 + 모달)"""
    if _project_slack_handler is None:
        if not _init_project_slack_app():
            return jsonify({"error": "Project Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _project_slack_handler.handle(request)


@slack_bp.route("/as-events", methods=["POST"])
def slack_as_events():
    """슬랙 → A/S 사후 관리 봇 전용 endpoint (/as 슬래시 + 3단계 모달)"""
    if _as_slack_handler is None:
        if not _init_as_slack_app():
            return jsonify({"error": "AS Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _as_slack_handler.handle(request)


@slack_bp.route("/visit-events", methods=["POST"])
def slack_visit_events():
    """슬랙 → 방문 일정 알림 봇 전용 endpoint (날짜 수정/취소 액션)"""
    if _visit_slack_handler is None:
        if not _init_visit_slack_app():
            return jsonify({"error": "Visit Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _visit_slack_handler.handle(request)


@slack_bp.route("/invoice-events", methods=["POST"])
def slack_invoice_events():
    """슬랙 → 세금계산서 관리 알림 봇 전용 endpoint (스레드 첨부 자동 완료)"""
    if _invoice_slack_handler is None:
        if not _init_invoice_slack_app():
            return jsonify({"error": "Invoice Slack bot not configured"}), 503

    # 진단 로그 (DEBUG) — 필요 시 이 앱 도착 이벤트 타입 확인용. 평소 미출력.
    try:
        _b = request.get_json(silent=True) or {}
        _ev = (_b.get('event') or {})
        logger.debug(
            f"[SLACK/계산서봇] 이벤트 수신: outer={_b.get('type')} "
            f"event={_ev.get('type')} reaction={_ev.get('reaction')} user={_ev.get('user')}"
        )
    except Exception:
        pass

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _invoice_slack_handler.handle(request)


@slack_bp.route("/payment-events", methods=["POST"])
def slack_payment_events():
    """슬랙 → 수금 관리 알림 봇 전용 endpoint (정정 카드 [🗑 삭제] 버튼 인터랙션)"""
    if _payment_slack_handler is None:
        if not _init_payment_slack_app():
            return jsonify({"error": "Payment Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _payment_slack_handler.handle(request)


@slack_bp.route("/docview-events", methods=["POST"])
def slack_docview_events():
    """슬랙 → 문서변환봇 전용 endpoint (채널 HWP 자동 변환 + DM 파일 변환)"""
    # 앱 생성 시 슬랙이 이 주소를 검증(url_verification)하는데, 그 시점엔 아직 토큰·
    # 서명키를 .env 에 넣기 전이라 Bolt 를 띄울 수 없다. challenge 는 받은 값을 그대로
    # 돌려줄 뿐이라 서명 확인 없이 응답해도 위험이 없다.
    if _docview_slack_handler is None:
        body = request.get_json(silent=True) or {}
        if isinstance(body, dict) and body.get('type') == 'url_verification':
            return jsonify({"challenge": str(body.get('challenge', ''))}), 200
        if not _init_docview_slack_app():
            return jsonify({"error": "Docview Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _docview_slack_handler.handle(request)


@slack_bp.route("/eapproval-events", methods=["POST"])
def slack_eapproval_events():
    """슬랙 → 전자결재 봇 전용 endpoint (결재 버튼·모달·/자금집행·목록 불러오기)"""
    # 앱 생성 때 슬랙이 주소를 검증(url_verification)하는 시점엔 아직 토큰이 없다 — docview 와 같은 처리.
    if _eapproval_slack_handler is None:
        body = request.get_json(silent=True) or {}
        if isinstance(body, dict) and body.get('type') == 'url_verification':
            return jsonify({"challenge": str(body.get('challenge', ''))}), 200
        if not _init_eapproval_slack_app():
            return jsonify({"error": "E-approval Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _eapproval_slack_handler.handle(request)


@slack_bp.route("/leave-events", methods=["POST"])
def slack_leave_events():
    """슬랙 → 휴가 봇 전용 endpoint (신청 창·승인 버튼·홈 탭·워크플로 단계)"""
    if _leave_slack_handler is None:
        body = request.get_json(silent=True) or {}
        if isinstance(body, dict) and body.get('type') == 'url_verification':
            return jsonify({"challenge": str(body.get('challenge', ''))}), 200
        if not _init_leave_slack_app():
            return jsonify({"error": "Leave Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _leave_slack_handler.handle(request)


@slack_bp.route("/kakao-events", methods=["POST"])
def slack_kakao_events():
    """슬랙 → 카카오톡 채팅 알림 봇 전용 endpoint ([카톡 보내기]·[답장] 창, [다시 보내기])"""
    if _kakao_slack_handler is None:
        body = request.get_json(silent=True) or {}
        if isinstance(body, dict) and body.get('type') == 'url_verification':
            return jsonify({"challenge": str(body.get('challenge', ''))}), 200
        if not _init_kakao_slack_app():
            return jsonify({"error": "Kakao Slack bot not configured"}), 503

    if _is_slack_retry_duplicate():
        return jsonify({"ok": True, "dedup": True}), 200

    return _kakao_slack_handler.handle(request)


@slack_bp.route("/list-assignee", methods=["POST"])
def slack_list_assignee():
    """슬랙 List [담당자] 컬럼 변경 → 리드 시트 '영업 담당자' 반영.

    Slack Workflow Builder의 웹훅 액션이 이 URL을 호출.
    페이로드(JSON):
      {
        "lead_no": "L-03116",
        "assignee": "고광일"        # 한국 이름 또는 슬랙 user_id
      }

    보안 (2026-11-13 보안 점검): SLACK_LIST_WEBHOOK_SECRET 이 반드시 있어야 하고,
    호출 쪽이 X-Auth 헤더로 같은 값을 보내야 한다. 비밀값이 없으면 503 으로 막는다.
    예전에는 비밀값이 없으면 검사 없이 받아서, 주소만 알면 누구나 모든 리드의
    영업 담당자를 바꾸거나 지울 수 있었다 (/slack/ 는 세션·CSRF·속도 제한도 없음).
    다시 '선택 검증'으로 되돌리지 말 것.
    """
    try:
        expected = os.getenv('SLACK_LIST_WEBHOOK_SECRET', '').strip()
        if not expected:
            logger.warning("[SLACK/LIST] list-assignee: SLACK_LIST_WEBHOOK_SECRET 미설정 — 호출 거부")
            return jsonify({"ok": False, "error": "not configured"}), 503
        if not secrets.compare_digest(request.headers.get('X-Auth', '').encode('utf-8'),
                                      expected.encode('utf-8')):
            logger.warning("[SLACK/LIST] list-assignee: 인증 헤더 불일치")
            return jsonify({"ok": False, "error": "unauthorized"}), 401

        data = request.get_json(silent=True) or {}
        lead_no = str(data.get('lead_no') or '').strip()
        assignee_raw = str(data.get('assignee') or '').strip()
        logger.info(f"[SLACK/LIST] 담당자 배정 수신: lead={lead_no}, assignee={assignee_raw!r}")

        if not lead_no:
            return jsonify({"ok": False, "error": "lead_no 누락"}), 400
        # 비밀값이 없어 주소만 알면 누구나 부를 수 있다 — 리드 번호 형식·재직 직원 이름만 받는다 (2026-10-30 점검)
        if not re.match(r'^(L-\d{4,6}|ETC-[0-9a-fA-F]{4,})$', lead_no):
            logger.warning(f"[SLACK/LIST] list-assignee: 리드 번호 형식 아님 {lead_no!r}")
            return jsonify({"ok": False, "error": "lead_no 형식 오류"}), 400

        # 슬랙 user_id(U01234...) 형식이면 한국 이름으로 변환
        assignee_name = assignee_raw
        if assignee_raw.startswith('U') and len(assignee_raw) <= 15 and \
                assignee_raw[1:].replace('0', '').isalnum():
            try:
                if _slack_app is None:
                    _init_slack_app()
                if _slack_app is not None:
                    resolved = _slack_user_to_korean_name(_slack_app.client, assignee_raw)
                    if resolved:
                        assignee_name = resolved
            except Exception as exc:
                logger.warning(f"[SLACK/LIST] user_id → 이름 변환 실패: {exc}")

        # 반영 — 빈값/'미정'이면 '-' 로 초기화
        if not assignee_name or assignee_name in ('미정', '-'):
            new_value = '-'
        else:
            new_value = assignee_name
            try:
                from dashboard.utils.user_database import get_user_database
                _staff = {(u.get('name') or '').strip() for u in (get_user_database().get_all_users() or [])
                          if not u.get('is_resigned') and u.get('is_active', True)}
            except Exception as exc:
                logger.warning(f"[SLACK/LIST] list-assignee: 직원 명단 조회 실패 — 거부 ({exc})")
                _staff = set()
            # 명단을 못 읽으면 아무 이름이나 시트에 써지지 않게 막는다 (2026-11-13)
            if not _staff:
                return jsonify({"ok": False, "error": "직원 명단 확인 불가"}), 503
            if new_value not in _staff:
                logger.warning(f"[SLACK/LIST] list-assignee: 재직 직원 이름 아님 {new_value!r} ({lead_no})")
                return jsonify({"ok": False, "error": "담당자 이름 확인 필요"}), 400

        try:
            # 정규 리드(L-XXXXX) 는 시트, ETC-xxx 는 Redis 로 자동 분기
            _update_lead_dispatch(lead_no, {'영업 담당자': new_value})
            logger.info(f"[SLACK/LIST] 담당자 반영: {lead_no} → {new_value!r}")
            return jsonify({"ok": True, "lead_no": lead_no, "assignee": new_value})
        except Exception as exc:
            logger.error(f"[SLACK/LIST] 담당자 반영 실패 ({lead_no}): {exc}", exc_info=True)
            return jsonify({"ok": False, "error": str(exc)}), 500

    except Exception as exc:
        logger.error(f"[SLACK/LIST] list-assignee 처리 오류: {exc}", exc_info=True)
        return jsonify({"ok": False, "error": str(exc)}), 500


# 2026-11-13: 관리용 수동 주소 5개(/slack/normalize-visit-dates·migrate-etc-to-sheet·migrate-visit-buttons·
#   sync-karrot·sync-homepage)와 그 전용 함수 삭제 — 10-14 이후 호출 0건, 일회성 이관은 끝났고 동기화는
#   스케줄러가 한다. 쓰지 않는 관리용 주소는 공격 면만 늘려서 지움(보안 점검 후속). 필요하면 git 이력에서.


_wf_trigger_last = 0.0


@slack_bp.route("/workflow-phone-trigger", methods=["GET", "POST"])
def slack_workflow_phone_trigger():
    """슬랙 워크플로 form → 시트 추가 직후 즉시 호출 — 봇 보정 흐름을 즉시 실행.

    워크플로 빌더 "웹 요청 보내기" step에서 이 URL 호출:
    https://pm.itg-aircon.com/slack/workflow-phone-trigger
    body는 비워도 됨 (전체 시트 보정 폴링이라 행 정보 불필요).
    인증이 없어(워크플로 웹 요청) 반복 호출되면 스레드가 쌓이므로 3초 안의 재호출은 건너뜀 — 10초 주기
    폴링이 어차피 돌고, 동기화 자체도 Redis 락으로 겹치지 않는다 (2026-10-30 점검).
    """
    global _wf_trigger_last
    now = time.time()
    if now - _wf_trigger_last < 3:
        return jsonify({"ok": True, "skipped": "recent"}), 200
    _wf_trigger_last = now
    logger.info("[SLACK] 워크플로 즉시 트리거 수신")

    def _bg():
        try:
            from dashboard.services.lead_sync import sync_workflow_phone_leads
            sync_workflow_phone_leads()
        except Exception as exc:
            logger.error(f"[SLACK] 워크플로 즉시 트리거 실패: {exc}", exc_info=True)
    threading.Thread(target=_bg, daemon=True).start()
    return jsonify({"ok": True}), 200


@slack_bp.route("/health", methods=["GET"])
def slack_health():
    """봇 상태 체크 (브라우저로 열어서 확인용)"""
    return jsonify({
        "enabled": _BOT_ENABLED,
        "token_set": bool(_BOT_TOKEN and not _BOT_TOKEN.startswith('여기에') and 'your' not in _BOT_TOKEN.lower()),
        "signing_secret_set": bool(_SIGNING_SECRET and not _SIGNING_SECRET.startswith('여기에') and 'your' not in _SIGNING_SECRET.lower()),
        "app_initialized": _slack_app is not None,
    })


# ─────────────────────────────────────────────────────────────
# 인입 알림 — [방문 요청] / [가격 문의] 모달 + 제출 처리
# ─────────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────
# 기타 방문 pseudo-lead (2026-07-15 시나리오 D)
# ─────────────────────────────────────────────────────────────
# "기타" 방문(사후관리/A/S/수금 등)도 시트에 정상 등록. 리드 No 만 L- 대신
# ETC-xxxxxx (랜덤 hex) — L 번호 소모 방지.
# 시트가 유일 진실 → Redis metadata 저장 없음, 모든 조회·update 는 시트로.
_ETC_LEAD_PREFIX = 'ETC-'


def _is_etc_lead(lead_no: str) -> bool:
    """lead_no 형식 판별 — 대시보드 필터·카드 표시 등에서 사용."""
    return bool(lead_no) and str(lead_no).startswith(_ETC_LEAD_PREFIX)


def _etc_new_lead_no() -> str:
    """랜덤 hex ID. 16^6 = 16M 공간이라 실질 충돌 없음.

    시나리오 D 에서 Redis 중복 체크 제거 — 시트가 유일 진실이지만 시트
    조회는 sync loop 안에서만 하고 여기서는 랜덤만 반환. 충돌 확률
    극히 낮으므로 실무 안전.
    """
    return f"{_ETC_LEAD_PREFIX}{secrets.token_hex(3)}"


def _update_lead_dispatch(lead_no: str, updates: dict) -> None:
    """정규 리드·ETC- 모두 시트 update (시나리오 D).

    update_lead 는 실패해도 예외 없이 {'success': False} 만 돌려줘서, 호출부의 except(실패 안내·중단)가
    한 번도 안 탔다 — 시트는 안 바뀌었는데 카드만 바뀔 수 있었음. 실패면 예외로 올린다 (2026-10-28)."""
    from dashboard.services.lead_service import update_lead
    res = update_lead(lead_no, updates)
    if isinstance(res, dict) and res.get('success') is False:
        raise RuntimeError(res.get('message') or '리드 시트 저장 실패')


class LeadReadError(RuntimeError):
    """리드 시트를 읽지 못함 — '그 리드가 없음'과 다르다 (_find_lead_by_no(strict=True))."""


def _find_lead_by_no(lead_no: str, strict: bool = False):
    """리드 No 로 메인 시트 행 dict 반환. 정규·ETC- 모두 시트에서 조회.

    캐시 조회가 실패하거나 DataFrame 이 아닌 값을 주면 시트에서 직접 한 번 더 읽는다.
    (2026-10-13 Redis 3.5h 장애: fallback 캐시가 bytes 를 돌려줘 조회가 전부 None →
    호출부가 빈 값으로 상담 내용을 덮어쓰고 사진 폴더가 한 곳으로 섞임)
    strict=True: 시트를 못 읽으면 LeadReadError, 읽었는데 그 리드가 없으면 None (2026-11-16).
    기본은 예전처럼 둘 다 None.
    """
    from dashboard.services.lead_service import load_leads_data
    target = lead_no.strip()
    last_exc = None
    for force in (False, True):
        try:
            df = load_leads_data(force_refresh=force)
            if df is not None and not hasattr(df, 'empty'):
                raise TypeError(f'리드 데이터 형식 이상: {type(df).__name__}')
            if df is None or df.empty:
                last_exc = RuntimeError('리드 데이터가 비어 있음')
                continue
            matches = df[df['리드 No'].astype(str).str.strip() == target]
            if matches.empty:
                return None
            return matches.iloc[0].to_dict()
        except Exception as exc:
            last_exc = exc
            logger.error(f"[SLACK] 리드 조회 실패 ({lead_no}, 시트 직접={force}): {exc}")
    if strict and last_exc is not None:
        raise LeadReadError(f'{lead_no} 리드 조회 실패: {last_exc}') from last_exc
    return None


# 재상담 이력 append/parse (2026-07-20) — 시트 K열은 여러 회차를 누적 저장.
# 형식: "[MM.DD HH:MM 이니셜 · status] 내용\n─────────\n[…] 내용"
_CONSULT_DIVIDER = '─────────'
_CONSULT_ENTRY_RE = re.compile(
    r'^\[\s*(?P<time>\d{2}\.\d{2}\s+\d{2}:\d{2})\s+'
    r'(?P<ini>\S+)\s*·\s*(?P<status>[^\]]+)\]\s*(?P<content>.*)$',
    re.DOTALL,
)


def _format_consultation_entry(consultation: str, initial: str, status: str) -> str:
    """새 상담 내용을 [시간 이니셜 · status] 헤더 붙여 저장 형식으로."""
    ts = datetime.now().strftime('%m.%d %H:%M')
    ini = (initial or '-').strip() or '-'
    st = (status or '-').strip() or '-'
    body = (consultation or '').strip()
    return f'[{ts} {ini} · {st}] {body}'


def _append_consultation(old: str, new_entry: str) -> str:
    """옛 상담 내용에 새 entry 를 divider 로 이어붙임. 옛 값 없으면 새 값만."""
    old = (old or '').strip()
    if old in ('', '-'):
        return new_entry
    return f'{old}\n{_CONSULT_DIVIDER}\n{new_entry}'


def _replace_last_consult_content(old_text: str, new_content: str) -> str:
    """옛 K열 상담 내용의 마지막 회차 content 만 new_content 로 교체.

    2026-07-24 도입 — [정보 수정] 저장 시 이전 회차 이력 유지 + 최신 회차만 편집.
    옛 형식 (헤더 없음) 이거나 회차 파싱 실패 시 new_content 로 통째 교체.

    예:
      old = '[07.20 · 유선] 첫 회차 ─── [07.24 · 방문 예약] 최신 회차'
      new_content = '최신 회차 수정본'
      → '[07.20 · 유선] 첫 회차 ─── [07.24 · 방문 예약] 최신 회차 수정본'
    """
    if not old_text:
        return new_content or ''
    entries = _parse_consultation_entries(old_text)
    if not entries:
        return new_content or ''
    def _rebuild_entry(e, body):
        if e.get('time') and e.get('ini') and e.get('status'):
            return f"[{e['time']} {e['ini']} · {e['status']}] {body}"
        return body
    # 끝에 붙은 '방문 완료' 마커(내용 없는 회차)는 보존하고, 편집값은 그 앞 마지막 상담
    #   회차에 반영 (2026-10-20 L-04289: 완료 후 [정보 수정] 시 마커가 본문으로 덮이던 갭)
    tail = []
    while (len(entries) > 1 and '방문 완료' in str(entries[-1].get('status') or '')
           and not str(entries[-1].get('content') or '').strip()):
        tail.insert(0, entries.pop())
    tail_str = ''.join(f" ─── [{t['time']} {t['ini']} · {t['status']}]" for t in tail)
    last = entries[-1]
    last_str = _rebuild_entry(last, (new_content or '').strip())
    prev_strs = [_rebuild_entry(e, e['content']) for e in entries[:-1]]
    if prev_strs:
        divider = f'\n{_CONSULT_DIVIDER}\n'
        return divider.join(prev_strs + [last_str]) + tail_str
    return last_str + tail_str


def _parse_consultation_entries(text: str) -> list:
    """저장된 상담 내용 → 회차별 dict 리스트.

    각 회차: {'time':..., 'ini':..., 'status':..., 'content':...}
    옛 형식(헤더 없음) 은 ini/status 빈 값으로 content 만 채워 반환.
    """
    entries = []
    if not text:
        return entries
    # 두 divider 형태 대응: 표준 '\n─────────\n'(9칸 라인) + 방문완료 등이 붙이는
    #   인라인 ' ─── '(3칸). ─ 3개 이상 연속을 구분자로 분할.
    #   (2026-07-30 L-03371 등: 인라인 divider 미분할 → 뒤 회차 헤더가 content 에 남던 이슈)
    for chunk in re.split(r'\s*─{3,}\s*', text):
        chunk = chunk.strip()
        if not chunk:
            continue
        m = _CONSULT_ENTRY_RE.match(chunk)
        if m:
            entries.append({
                'time': m.group('time').strip(),
                'ini': m.group('ini').strip(),
                'status': m.group('status').strip(),
                'content': m.group('content').strip(),
            })
        else:
            entries.append({'time': '', 'ini': '', 'status': '', 'content': chunk})
    return entries


def _split_lead_content(content_text: str) -> dict:
    """
    상담 내용에 합쳐진 '장소: ... / 기기: ... / 문의: ...' 를 분리.
    실패 시 raw 텍스트만 반환.
    """
    place, device, inquiry = '', '', ''
    # 유입 마커 [유입:네이버/…]·[유입:당근/리드폼/<소재ID>] 는 시트 집계용 — 모달 표기에선 뗌 (2026-10-06)
    from dashboard.services.lead_helpers import split_inflow_marker
    marker, content_text = split_inflow_marker(content_text or '')
    content_text = content_text.strip()
    if not content_text:
        # 마커만 있던 경우 '-' (호출부 `or 문의 내용` fallback 이 마커 원문을 다시 띄우지 않게)
        return {'place': place, 'device': device, 'inquiry': '-' if marker else content_text}
    for part in content_text.split(' / '):
        if part.startswith('장소: '):
            place = part[4:].strip()
        elif part.startswith('기기: '):
            device = part[4:].strip()
        elif part.startswith('문의: '):
            inquiry = part[4:].strip()
    if not inquiry:
        inquiry = content_text
    return {'place': place, 'device': device, 'inquiry': inquiry}


def _open_inquiry_modal(client, body, action: str):
    """
    [방문 요청] 또는 [가격 문의] 버튼 클릭 → 모달 팝업

    슬랙 trigger_id는 3초 만료 → 시트 로드(3000+행)가 그 안에 안 끝남.
    해결: 즉시 placeholder 모달 → 데이터 로드 → views_update로 실제 모달로 교체.

    action: 'visit' or 'price'
    """
    lead_no = body["actions"][0]["value"]
    trigger_id = body["trigger_id"]
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]

    callback_id = "submit_visit" if action == 'visit' else "submit_price"
    title = "방문 요청" if action == 'visit' else "가격 문의"

    metadata = json.dumps({
        "lead_no": lead_no,
        "channel": channel,
        "message_ts": message_ts,
    }, ensure_ascii=False)

    # 1단계: 즉시 placeholder 모달 띄움 (trigger_id 3초 만료 회피)
    placeholder_view = {
        "type": "modal",
        "callback_id": callback_id,
        "title": {"type": "plain_text", "text": title},
        "close": {"type": "plain_text", "text": "취소"},
        "private_metadata": metadata,
        "blocks": [
            {"type": "section", "text": {"type": "mrkdwn",
                                          "text": f":hourglass_flowing_sand: `{lead_no}` 리드 정보 로딩 중...\n잠시만 기다려주세요."}},
        ],
    }
    try:
        resp = client.views_open(trigger_id=trigger_id, view=placeholder_view)
        view_id = resp["view"]["id"]
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.error(f"[SLACK] placeholder views_open 실패 ({lead_no}): {exc}", exc_info=True)
        return

    # 2단계: 시트 로드 + 실제 모달로 update
    lead = _find_lead_by_no(lead_no)
    if not lead:
        try:
            client.views_update(view_id=view_id, view={
                "type": "modal",
                "callback_id": callback_id,
                "title": {"type": "plain_text", "text": title},
                "close": {"type": "plain_text", "text": "닫기"},
                "blocks": [
                    {"type": "section", "text": {"type": "mrkdwn",
                                                  "text": f":x: `{lead_no}` 리드를 메인 시트에서 찾을 수 없어요.\n시트가 갱신되었는지 확인하세요."}},
                ],
            })
        except Exception as exc:
            logger.error(f"[SLACK] 에러 모달 update 실패: {exc}", exc_info=True)
        return

    # 상담 내용에서 장소/기기/문의 분리 (옛 Apps Script 형식 지원)
    parts = _split_lead_content(str(lead.get('문의 내용', '') or lead.get('상담 내용', '')))
    name = str(lead.get('고객명') or '').strip()
    phone = str(lead.get('고객 연락처') or '').strip()
    email = str(lead.get('이메일') or '').strip()
    # 장소: split 결과만 있음 (시트 컬럼 없음). 값 없으면 UI 에서 생략.
    # 끝의 대괄호 안내(예: "아파트 / 주거공간 [천장형만 가능]")는 표기에서 제거.
    place = re.sub(r'\s*\[[^\]]*\]\s*$', '', parts['place'].strip()).strip()
    # 기기: 시트 '키워드' 컬럼 우선 (실제 저장 값), fallback split 결과.
    #   _meta_device 는 인메모리 전용이라 시트 재조회 시 사라짐 → 키워드 컬럼이 안전.
    device = str(lead.get('키워드') or '').strip() or parts['device'].strip()
    inquiry = parts['inquiry'] or str(lead.get('문의 내용') or lead.get('상담 내용') or '').strip() or '-'
    # 이전 상담 이력 (재상담 시 참고용) — 값 있을 때만 표시
    prev_consultation = str(lead.get('상담 내용') or '').strip()
    address = str(lead.get('방문 주소') or '').strip()
    consult_time = str(lead.get('상담 시간') or '').strip() or '-'

    # 모달 상단 정보 — 값 있는 필드만 표시 (당근 리드처럼 이메일·장소·기기 등이
    # 없는 케이스에서 '-' 로 노출되는 시각적 노이즈 제거, 2026-07-20).
    def _dash(v): return v if v and v != '-' else ''
    # 위쪽 안내 칸은 mrkdwn — 고객이 쓴 이름·문의는 슬랙 표기 이스케이프(11-14 보안 점검 3차).
    #   아래 입력 칸 미리 채우기는 원래 값 그대로.
    _e = _slack_esc_txt
    _info_lines = [f"*접수번호:* `{_e(lead_no)}`", f"*문의시간 :* {_e(consult_time)}"]
    if _dash(name):    _info_lines.append(f"*이름 / 상호 :* {_e(name)}")
    if _dash(phone):   _info_lines.append(f"*연락처 :* {_e(phone)}")
    if _dash(email):   _info_lines.append(f"*이메일 :* {_e(email)}")
    if _dash(place):   _info_lines.append(f"*설치 희망 장소 :* {_e(place)}")
    if _dash(device):  _info_lines.append(f"*설치 희망 기기 :* {_e(device)}")
    info_blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": "\n".join(_info_lines)}},
        # 문의 내용은 3000자 제한 대응 — 넘치면 자동 truncate + 안내
        {"type": "section", "text": {"type": "mrkdwn",
                                      "text": slack_truncate(f"*문의 내용 :*\n{_e(inquiry)}")}},
    ]
    # 이전 상담 내용 (재상담 시 참고) — 값 있을 때만 별도 섹션
    if prev_consultation and prev_consultation != '-':
        info_blocks.append({
            "type": "section", "text": {"type": "mrkdwn",
                "text": slack_truncate(f"*상담 내용 :*\n{_e(prev_consultation)}")},
        })
    info_blocks.append({"type": "divider"})

    # 입력 블록 — action에 따라 다름 (callback_id, title은 1단계에서 정의됨)
    today_iso = date.today().isoformat()
    if action == 'visit':
        input_blocks = [
            {
                "type": "input",
                "block_id": "visit_date",
                "label": {"type": "plain_text", "text": "방문일"},
                "element": {
                    "type": "datepicker",
                    "action_id": "value",
                    "initial_date": today_iso,
                },
            },
            {
                "type": "input",
                "block_id": "visit_address",
                "label": {"type": "plain_text", "text": "방문 주소"},
                "element": {
                    "type": "plain_text_input",
                    "action_id": "value",
                    "initial_value": address[:150] if address else "",
                },
            },
            {
                "type": "input",
                "block_id": "consultation",
                "label": {"type": "plain_text", "text": "상담 내용 / 특이사항"},
                "element": {
                    "type": "plain_text_input",
                    "action_id": "value",
                    "multiline": True,
                    "placeholder": {"type": "plain_text",
                                    "text": "상담 내용, 특이사항을 자유롭게 입력하세요"},
                },
                "optional": True,
            },
        ]
    else:  # price
        input_blocks = [
            {
                "type": "input",
                "block_id": "estimate",
                "label": {"type": "plain_text", "text": "가견적 요청 (O/X)"},
                "element": {
                    "type": "static_select",
                    "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "선택하세요"},
                    "options": [
                        {"text": {"type": "plain_text", "text": "O (요청 보냄)"},
                         "value": "yes"},
                        {"text": {"type": "plain_text", "text": "X (요청 안 보냄)"},
                         "value": "no"},
                    ],
                },
            },
            {
                "type": "input",
                "block_id": "consultation",
                "label": {"type": "plain_text", "text": "상담 내용"},
                "element": {
                    "type": "plain_text_input",
                    "action_id": "value",
                    "multiline": True,
                    "placeholder": {"type": "plain_text",
                                    "text": "고객과 나눈 상담 내용을 입력하세요"},
                },
            },
        ]

    full_view = {
        "type": "modal",
        "callback_id": callback_id,
        "title": {"type": "plain_text", "text": title},
        "submit": {"type": "plain_text", "text": "등록"},
        "close": {"type": "plain_text", "text": "취소"},
        "private_metadata": metadata,
        "blocks": info_blocks + input_blocks,
    }
    # 3단계: placeholder를 실제 모달로 교체
    try:
        client.views_update(view_id=view_id, view=full_view)
    except Exception as exc:
        logger.error(f"[SLACK] 모달 views_update 실패 ({lead_no}): {exc}", exc_info=True)


# ─────────────────────────────────────────────────────────────
# 통합 상담 모달 — 인입 카드 [📋 상담하기] / /방문 슬래시 공통 진입점
# 두 차원으로 분류: 방문 유형(어디서 받음) + 처리 유형(결과)
# ─────────────────────────────────────────────────────────────
_CONSULT_VISIT_TYPE_OPTIONS = [
    # 방문 유형 (시트 플랫폼 컬럼) — label 깔끔하게
    ('온라인', '온라인'),
    ('거래처', '거래처'),
    ('기타', '기타'),
]
_CONSULT_STATUS_OPTIONS = [
    # 처리 유형 (시트 상태 컬럼) — 순서: 유선 상담 → 방문 예약 → 견적 제출 → 문의 드랍 → 부재중
    # label/value 모두 "방문 예약"으로 통일 (시트 상태값과 일치)
    ('유선 상담', '유선 상담'),
    ('방문 예약', '방문 예약'),
    ('견적 제출', '견적 제출'),
    ('문의 드랍', '문의 드랍'),
    ('부재중', '부재중'),
]


# ─────────────────────────────────────────────────────────────
# 스레드 텍스트 자동 감지 → 부재중/드랍 자동 처리 (2026-07-26)
#
# 매니저가 lead 카드 스레드에 짧은 텍스트만 남기고 [상담하기] 모달 안 눌러도
# 시트·카드 자동 갱신. 자연어 오탐 방지 위해 정확 매치·짧은 텍스트만 인식.
# ─────────────────────────────────────────────────────────────
_AUTO_STATUS_ABSENT_RE = re.compile(
    r'^(부재중|부재|전화\s*안\s*받음|안\s*받음|노쇼|no\s*show)\s*[.!?~,]*\s*$',
    re.IGNORECASE,
)
_AUTO_STATUS_DROP_RE = re.compile(
    r'^(문의\s*)?드랍(\s*처리)?\s*[.!?~,]*\s*$',
    re.IGNORECASE,
)


def _detect_auto_thread_status(text: str) -> Optional[str]:
    """스레드 reply 텍스트 → 자동 처리 상태 매핑. None 이면 자동 처리 대상 아님.

    자연어 오탐 방지 — 20자 이하 단일 라인 텍스트만 인식.
    """
    if not text:
        return None
    stripped = text.strip()
    if len(stripped) > 20 or '\n' in stripped:
        return None
    if _AUTO_STATUS_ABSENT_RE.match(stripped):
        return '부재중'
    if _AUTO_STATUS_DROP_RE.match(stripped):
        return '문의 드랍'
    return None


def _extract_lead_no_from_root(root_msg: dict) -> str:
    """Root 메시지 (lead 카드) 에서 lead_no 추출. `L-XXXXX` 또는 `ETC-xxxxxx` 패턴."""
    text_pool = [root_msg.get('text') or '']
    for blk in root_msg.get('blocks') or []:
        _bt = blk.get('type')
        if _bt == 'section':
            _t = (blk.get('text') or {}).get('text', '')
            if _t:
                text_pool.append(_t)
        elif _bt == 'context':
            for el in blk.get('elements') or []:
                if isinstance(el, dict):
                    _t = el.get('text', '')
                    if _t:
                        text_pool.append(_t)
    joined = '\n'.join(text_pool)
    m = re.search(r'\b(L-\d{4,6}|ETC-[a-f0-9]{4,10})\b', joined)
    return m.group(1) if m else ''


def _is_absent_badge_block(b: dict) -> bool:
    """카드 blocks 중 부재중 배지 블록인지 판정 (모달·자동감지 공통, 2026-08-06).

    배지 양식: section text 에 '*부재중*' + '처리 시간' (구 context 양식도 감지).
    새 배지 prepend 전 기존 부재중 배지를 **전부 제거**해 스택(배지 여러 개 쌓임)을
    방지·자가치유하는 데 사용. (모달 경로가 '마지막 시도' 로 오판정해 매번 삽입 →
    배지 중복되던 L-03527 사고.)
    """
    if not isinstance(b, dict):
        return False
    if b.get('type') == 'section':
        t = ((b.get('text') or {}).get('text') or '')
        return '*부재중*' in t and '처리 시간' in t
    if b.get('type') == 'context':
        return any(
            '부재중' in ((el.get('text') or '') if isinstance(el, dict) else '')
            for el in (b.get('elements') or [])
        )
    return False


def _apply_auto_absent_badge(client, channel: str, thread_ts: str, root: dict,
                              lead_no: str, initial: str, hdr_time: str):
    """부재중 배지 삽입 — 원본 body 유지 + 상단 section 배지 (task #32 정책).

    이미 배지 있으면 갱신 (재시도 케이스 → 회차·시각만 업데이트).
    """
    from dashboard.utils.redis_client import get_redis_client
    rc = get_redis_client().redis
    _count = int(rc.incr(f'consult_missed_count:{lead_no}') or 1)
    rc.expire(f'consult_missed_count:{lead_no}', 60 * 60 * 24 * 90)

    badge_text = '\n'.join([
        '⠀',
        f':arrows_counterclockwise: *부재중* (총 *{_count}회*)',
        f'처리자 : {initial}',
        f'처리 시간 : {hdr_time}',
        '상담 내용 : 부재중',
    ])
    badge_block = {'type': 'section', 'text': {'type': 'mrkdwn', 'text': badge_text}}
    # 기존 부재중 배지 전부 제거 후 최신 1개 prepend (스택 방지·자가치유)
    existing = [b for b in (root.get('blocks') or []) if not _is_absent_badge_block(b)]
    existing.insert(0, badge_block)
    client.chat_update(
        channel=channel, ts=thread_ts,
        text=root.get('text', '') or '',
        blocks=existing,
    )


def _apply_auto_dropped_card(client, channel: str, thread_ts: str, root: dict,
                              lead_no: str, initial: str, hdr_time: str,
                              reason_text: str):
    """문의 드랍 회색 완료 카드 — 원본 code block + 회색 헤더 + [재상담] 버튼."""
    original_text = ''
    for blk in root.get('blocks') or []:
        if blk.get('type') == 'section':
            original_text = (blk.get('text') or {}).get('text', '')
            break
    if '```' in original_text and '상담 완료' in original_text:
        return  # 이미 회색 처리됨

    cleaned = [ln.lstrip('>').lstrip().replace('*', '') for ln in original_text.split('\n')]
    clean_text = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', '\n'.join(cleaned))
    try:
        from dashboard.blueprints.slack_helpers import _normalize_shortcodes_to_unicode
        clean_text = _normalize_shortcodes_to_unicode(clean_text)
    except Exception:
        pass

    header_lines = [
        '⠀',
        f':white_check_mark: *상담 완료 - 문의 드랍*  `{lead_no}`',
        f'처리자 : {initial}',
        f'처리 시간 : {hdr_time}',
        f'상담 내용 : {reason_text}',
    ]
    new_text = '\n'.join(header_lines) + f'\n\n```\n{clean_text}\n```'
    new_blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': new_text}},
        {'type': 'actions', 'elements': [{
            'type': 'button',
            'text': {'type': 'plain_text', 'text': '✏️ 재상담', 'emoji': True},
            'value': lead_no,
            'action_id': 'button_consult',
        }]},
    ]
    client.chat_update(
        channel=channel, ts=thread_ts, text=new_text, blocks=new_blocks,
    )


def _react_card_handled(client, channel: str, ts: str) -> bool:
    """리드 카드 본체에 ✅(white_check_mark) 리액션 = '리드 처리 완료' 신호.

    모달 완료·기존 lead 연결·자동 스레드 감지(부재중/드랍) 등 모든 처리 경로가
    이 헬퍼로 카드 root 에 ✅ 를 달아 "카드 ✅ = 리드 처리 완료" 신호를 통일
    (2026-08-04). 기존은 자동감지만 카드가 아닌 매니저 답글에 ✅ 를 달아
    채널 스캔 시 처리 여부가 안 보였음.

    already_reacted(재처리) 등 실패는 debug 로그만 — 카드 회색화로 이미 표시되므로
    치명적 아님. 조용한 except:pass 대신 로그로 원인 추적 가능하게.

    Returns: 성공 True / 실패·skip False.
    """
    if not (channel and ts):
        return False
    try:
        client.reactions_add(channel=channel, timestamp=ts, name='white_check_mark')
        return True
    except Exception as exc:
        logger.debug(f'[SLACK] 카드 ✅ 리액션 skip ({channel}/{ts}): {exc}')
        return False


def _try_auto_thread_status(client, event: dict) -> bool:
    """스레드 텍스트 자동 감지 → lead 상태 처리.

    Returns:
      True — 자동 처리 대상 스레드 (성공/이미 완료된 skip 모두 포함).
             호출자는 이후 채널톡 forward 등을 건너뛰어야 함.
      False — 자동 처리 대상 아님 (텍스트 unmatch, lead 카드 아님, 채널 mismatch).
             호출자는 기존 flow 계속 진행.
    """
    text = (event.get('text') or '').strip()
    new_status = _detect_auto_thread_status(text)
    if not new_status:
        return False

    channel = event.get('channel', '')
    thread_ts = event.get('thread_ts', '')
    user_id = event.get('user', '')
    event_ts = event.get('ts', '')
    if not (channel and thread_ts and user_id and event_ts):
        return False

    # 채널 필터 — 온라인_문의 채널 only (오탐 예방)
    try:
        lead_channel_setting = os.getenv('SLACK_LEAD_CHANNEL', '').strip()
        if not lead_channel_setting:
            return False
        from dashboard.services.lead_sync import _resolve_channel_id
        if channel != _resolve_channel_id(client, lead_channel_setting):
            return False
    except Exception:
        return False

    # Redis dedup — 동일 이벤트 재처리 방지 (bolt 재전송 대응)
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(f'auto_thread_status:{event_ts}', '1', nx=True, ex=600):
            return True
    except Exception:
        pass

    # Root fetch → lead_no 추출
    try:
        rp = client.conversations_replies(
            channel=channel, ts=thread_ts, limit=1, inclusive=True,
        )
    except Exception as exc:
        logger.warning(f'[SLACK/자동감지] replies fetch 실패: {exc}')
        return False
    root = ((rp.get('messages') or [{}])[0]) if rp else {}
    lead_no = _extract_lead_no_from_root(root)
    if not lead_no:
        return False  # lead 카드 아님 — 기존 flow 계속

    try:
        from dashboard.services.lead_service import get_lead_by_no, update_lead
        lead = get_lead_by_no(lead_no)
    except Exception as exc:
        logger.warning(f'[SLACK/자동감지] lead 조회 실패 ({lead_no}): {exc}')
        return True  # lead_no 는 감지됐으니 forward 는 방지
    if not lead:
        return True
    cur_status = str(lead.get('상태') or '').strip()
    # 재처리 허용: 부재중 재시도만. 이미 완료된 lead 는 안내 후 skip.
    _allow_retry = {'상담 대기', '부재중'} if new_status == '부재중' else {'상담 대기'}
    if cur_status not in _allow_retry:
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id, thread_ts=thread_ts,
                text=(
                    f':information_source: `{lead_no}` 은(는) 이미 `{cur_status}` 상태예요.\n'
                    '재상담이 필요하면 [✏️ 재상담] 버튼을 눌러주세요.'
                ),
            )
        except Exception:
            pass
        logger.info(f'[SLACK/자동감지] {lead_no} 이미 {cur_status} → skip')
        return True

    initial = _slack_user_to_initial(client, user_id) or '-'
    manager_name = _slack_user_to_korean_name(client, user_id) or ''
    try:
        _dt = datetime.fromtimestamp(float(event_ts))
    except Exception:
        _dt = datetime.now()
    hdr_time = _dt.strftime('%m.%d %H:%M')

    old_k = str(lead.get('상담 내용') or '').strip()
    if new_status == '부재중':
        marker = f'[{hdr_time} {initial} · 부재중] 부재중'
    else:
        marker = f'[{hdr_time} {initial} · 문의 드랍] {text}'
    new_k = f'{old_k} ─── {marker}' if old_k and old_k != '-' else marker

    try:
        _update = {'상태': new_status, '상담 내용': new_k}
        if manager_name:
            _update['온라인 상담자'] = manager_name
        _update_lead_dispatch(lead_no, _update)   # 실패면 예외 — 시트는 그대로인데 카드만 회색·✅ 되던 것 (2026-10-29)
    except Exception as exc:
        logger.error(f'[SLACK/자동감지] 시트 update 실패 — 카드 안 바꿈 ({lead_no}): {exc}', exc_info=True,
                     extra={'force_alert': True})
        return True

    try:
        if new_status == '부재중':
            _apply_auto_absent_badge(client, channel, thread_ts, root, lead_no, initial, hdr_time)
        else:
            _apply_auto_dropped_card(client, channel, thread_ts, root, lead_no, initial, hdr_time, text)
    except Exception as exc:
        logger.warning(f'[SLACK/자동감지] 카드 회색화 실패 ({lead_no}): {exc}')

    # 매니저 답글에 ✅ — "봇이 인지·처리함" 피드백 (채널톡 forward 답글 ✅와 동일 의미)
    try:
        client.reactions_add(
            channel=channel, timestamp=event_ts, name='white_check_mark',
        )
    except Exception:
        pass
    # 카드 본체에도 ✅ — "리드 처리 완료" 채널 스캔 신호 (모달·연결 경로와 통일)
    _react_card_handled(client, channel, thread_ts)

    logger.info(
        f'[SLACK/자동감지] {lead_no} → {new_status} '
        f'(매니저 {initial}, text={text[:20]!r})'
    )
    return True


def _search_leads_for_options(query: str, limit: int = 20) -> list:
    """external_select용 lead 검색 — 이름/연락처/lead_no/주소 매칭.
    각 옵션 라벨: "L-XXXXX | 이름 | 연락처 | 플랫폼" — 매니저가 식별 가능하게.
    """
    try:
        from dashboard.services.lead_service import get_lead_records
    except Exception:
        return []
    leads = get_lead_records() or []
    q = query.strip().lower()
    q_digits = re.sub(r'\D', '', q)
    # 채팅 lead 제외 — 같은 채팅방 재인입 시 스레드 유지되므로 다른 lead 연결 불필요
    _CHAT_PLATFORMS = {'카카오톡', '채널톡'}

    # 빈 검색 — 최근 lead N건 반환 (lead_no 내림차순)
    if not q:
        recent = []
        for lead in leads:
            lead_no = str(lead.get('리드 No') or '').strip()
            if not lead_no.startswith('L-'):
                continue
            platform = str(lead.get('플랫폼') or '').strip() or '-'
            if platform in _CHAT_PLATFORMS:
                continue  # 채팅 lead 제외
            name = str(lead.get('고객명') or '').strip()
            phone = str(lead.get('고객 연락처') or '').strip()
            label = f"{lead_no} | {name or '-'} | {phone or '-'} | {platform}"
            if len(label) > 75:
                label = label[:72] + '...'
            try:
                sort_key = int(lead_no.split('-')[1])
            except Exception:
                sort_key = 0
            recent.append((sort_key, lead_no, label))
        recent.sort(reverse=True)  # 최신순 (큰 lead_no 먼저)
        return [
            {"text": {"type": "plain_text", "text": label}, "value": lead_no}
            for _, lead_no, label in recent[:limit]
        ]

    matched = []
    for lead in leads:
        lead_no = str(lead.get('리드 No') or '').strip()
        if not lead_no:
            continue
        platform = str(lead.get('플랫폼') or '').strip() or '-'
        if platform in _CHAT_PLATFORMS:
            continue  # 채팅 lead 제외
        name = str(lead.get('고객명') or '').strip()
        phone = str(lead.get('고객 연락처') or '').strip()
        address = str(lead.get('방문 주소') or '').strip()
        phone_digits = re.sub(r'\D', '', phone)
        # 매칭 점수 — 정확 일치 우선
        score = 0
        if q and q.upper() in lead_no.upper():
            score = 100  # lead_no 정확 매칭
        elif q and q in name.lower():
            score = 90
        elif q_digits and q_digits in phone_digits:
            score = 80
        elif q and q in address.lower():
            score = 50
        if score > 0:
            label = f"{lead_no} | {name or '-'} | {phone or '-'} | {platform}"
            if len(label) > 75:
                label = label[:72] + '...'
            try:
                sort_key = int(lead_no.split('-')[1])
            except Exception:
                sort_key = 0
            matched.append((score, sort_key, lead_no, label))
    # 점수 내림차순 + lead_no 내림차순 (최신순)
    matched.sort(key=lambda x: (-x[0], -x[1]))
    return [
        {"text": {"type": "plain_text", "text": label}, "value": lead_no}
        for _, _, lead_no, label in matched[:limit]
    ]


def _open_link_lead_modal(client, body, chat_id: str, channel: str, message_ts: str):
    """채널톡 카드의 [🔗 기존 lead 연결] 모달 — 같은 사람이 다른 채널로도 인입한 경우.
    매니저가 lead_no를 입력하면 채팅 정보를 기존 lead에 통합 (피드백 컬럼에 메모 추가).
    """
    trigger_id = body["trigger_id"]
    # Redis pending lead에서 채팅 정보 가져와 모달에 표시
    chat_info_text = ''
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        pending_raw = rc.get(f'channeltalk_pending_lead:{chat_id}')
        if pending_raw:
            pending = json.loads(
                pending_raw.decode('utf-8') if isinstance(pending_raw, bytes) else pending_raw
            )
            chat_info_text = (
                f"*카톡 채팅 정보*\n"
                f"• 닉네임: `{pending.get('user_name', '-')}`\n"
                f"• 첫 메시지: {pending.get('first_message', '-')[:80]}"
            )
    except Exception:
        pass

    metadata = json.dumps({
        "chat_id": chat_id, "channel": channel, "message_ts": message_ts,
    }, ensure_ascii=False)

    blocks = []
    if chat_info_text:
        blocks.append({"type": "section", "text": {"type": "mrkdwn", "text": chat_info_text}})
        blocks.append({"type": "divider"})
    blocks.append({
        "type": "input",
        "block_id": "target_lead_no",
        "label": {"type": "plain_text", "text": "통합할 기존 Lead 선택"},
        "element": {
            "type": "external_select",
            "action_id": "link_lead_search",
            "placeholder": {"type": "plain_text", "text": "클릭하면 최근 lead 표시 / 검색도 가능"},
            "min_query_length": 0,
        },
        "hint": {"type": "plain_text",
                 "text": "기본: 최근 30건 / 검색: 이름·연락처·Lead No 입력"},
    })

    view = {
        "type": "modal",
        "callback_id": "submit_link_lead",
        "title": {"type": "plain_text", "text": "기존 Lead에 연결"},
        "submit": {"type": "plain_text", "text": "연결"},
        "close": {"type": "plain_text", "text": "취소"},
        "private_metadata": metadata,
        "blocks": blocks,
    }
    try:
        client.views_open(trigger_id=trigger_id, view=view)
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.error(f"[SLACK/link] 모달 열기 실패: {exc}", exc_info=True)


def _grey_out_merged_chat_card(client, channel: str, message_ts: str,
                               chat_lead_no: str, target_lead_no: str,
                               initial: str = '-') -> bool:
    """기존 lead 통합 시 채팅 카드를 회색 '문의 드랍 (통합)' 처리.

    원본 문의 정보는 code block 으로 보존, `채팅 열기` 링크는 clickable 유지,
    [상담하기]·[기존 lead 연결] 버튼은 제거 (재처리 방지). 2026-07-27.
    """
    try:
        _rp = client.conversations_replies(
            channel=channel, ts=message_ts, limit=1, inclusive=True,
        )
        _root = ((_rp.get('messages') or [{}])[0]) if _rp else {}
        _blocks = _root.get('blocks') or []
        # 첫 section 원본 텍스트 추출
        orig_text = ''
        for b in _blocks:
            if b.get('type') == 'section':
                orig_text = (b.get('text') or {}).get('text', '')
                break
        if not orig_text:
            orig_text = _root.get('text', '') or ''

        # 이미 회색 처리됐으면 skip (재통합 재시도 방어)
        if '상담 완료 - 문의 드랍' in orig_text and '통합' in orig_text:
            return False

        # `채팅 열기` 링크 라인 분리 (clickable 유지), 나머지는 code block 으로
        chat_link_line = ''
        body_lines = []
        for ln in orig_text.split('\n'):
            if '채팅 열기' in ln and '<http' in ln:
                chat_link_line = ln.strip()
                continue
            body_lines.append(ln)
        # code block 용 정리 — blockquote/마크업/여백 제거
        cleaned = [l.lstrip('>').lstrip().replace('*', '') for l in body_lines]
        clean_text = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', '\n'.join(cleaned))

        _now = datetime.now().strftime('%m.%d %H:%M')
        header = '\n'.join([
            '⠀',
            f':white_check_mark: *상담 완료 - 문의 드랍*  `{chat_lead_no}`',
            f'처리자 : {initial}',
            f'처리 시간 : {_now}',
            f'상담 내용 : → `{target_lead_no}` 로 통합',
            '--------------------------------------------',
        ])
        new_text = header + f'\n```\n{clean_text}\n```'
        if chat_link_line:
            new_text += f'\n{chat_link_line}'
        new_text += '\n⠀'

        client.chat_update(
            channel=channel, ts=message_ts,
            text=f'상담 완료 - 문의 드랍 {chat_lead_no} → {target_lead_no} 통합',
            blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': new_text}}],
        )
        logger.info(f'[SLACK/link] 채팅 카드 회색 통합 처리: {chat_lead_no} → {target_lead_no}')
        return True
    except Exception as exc:
        logger.warning(f'[SLACK/link] 채팅 카드 회색 처리 실패 ({chat_lead_no}): {exc}')
        return False


def _link_chat_to_existing_lead(client, chat_id: str, target_lead_no: str,
                                 channel: str, message_ts: str,
                                 slack_user_id: str = '') -> None:
    """채널톡 채팅을 기존 lead에 통합.
    - 채팅 lead(chat_lead_no) 시트 업데이트:
      · 상태='문의 드랍'
      · 상담 내용에 `→ {target_lead_no} 로 통합` 마킹
      · 키워드/온라인 상담자는 target lead 값 복사 (통계 일관성)
    - target lead 상담 내용은 건드리지 않음
      (매니저가 이후 상담 결과 입력 시 덮어써지므로 마킹은 의미 없음)
    - Redis pending lead 삭제 (있는 경우)
    - `linked_chat:{chat_id}` 마커 저장 (30일) — 재시도 방어
    - 슬랙 thread 안내 + 원본 카드 ✅ reaction
    """
    try:
        from dashboard.utils.redis_client import get_redis_client
        from dashboard.services.lead_service import update_lead, get_lead_by_no
        from dashboard.blueprints.channeltalk import _get_chat_lead_no
        from datetime import datetime
        rc = get_redis_client().redis
        linked_key = f'linked_chat:{chat_id}'

        # === 재시도 방어 ===
        existing_linked = rc.get(linked_key)
        if isinstance(existing_linked, bytes):
            existing_linked = existing_linked.decode('utf-8')
        if existing_linked:
            existing_linked = str(existing_linked).strip()
            if existing_linked == target_lead_no:
                msg = f":information_source: 이 채팅은 이미 `{target_lead_no}` 로 통합돼있어요. 재처리는 스킵해요."
            else:
                msg = (
                    f":warning: 이 채팅은 이미 `{existing_linked}` 로 통합돼있어요. "
                    f"다른 lead로 재통합하려면 관리자 문의 필요."
                )
            if channel and slack_user_id:
                try:
                    client.chat_postEphemeral(channel=channel, user=slack_user_id, text=msg)
                except Exception:
                    pass
            logger.info(f"[SLACK/link] 재시도 skip — chat_id={chat_id} 이미 {existing_linked} 로 통합됨")
            return

        # === target lead 정보 조회 ===
        target_lead = get_lead_by_no(target_lead_no) or {}

        # === chat lead 정보 조회 (chat_id → chat_lead_no) ===
        chat_lead_no = _get_chat_lead_no(chat_id)
        chat_lead = {}
        if chat_lead_no and chat_lead_no != target_lead_no:
            try:
                chat_lead = _find_lead_by_no(chat_lead_no, strict=True)
            except LeadReadError as exc:
                # 못 읽은 채 쓰면 채팅 리드의 상담 이력(K열)이 '→ 통합' 한 줄로 덮어써진다. 카드·마커도 그대로 두고
                #   멈춰 다시 누를 수 있게 (2026-11-16 상태 머신 점검)
                logger.error(f"[SLACK/link] 채팅 리드 {chat_lead_no} 조회 실패 — 상담 이력 보존을 위해 통합 중단: {exc}")
                if channel and slack_user_id:
                    try:
                        client.chat_postEphemeral(
                            channel=channel, user=slack_user_id,
                            text=(f":warning: 채팅 리드 `{chat_lead_no}` 를 시트에서 읽지 못해 통합하지 않았어요. "
                                  f"잠시 뒤 [🔗 기존 lead 연결]을 다시 눌러 주세요."))
                    except Exception:
                        pass
                return
            if chat_lead is None:
                # 시트를 읽었는데 그 리드가 없음 — 지킬 이력이 없으니 마킹만 건너뛰고 통합은 진행(예전 동작과 같음)
                logger.warning(f"[SLACK/link] 채팅 리드 {chat_lead_no} 가 시트에 없음 — 통합 마킹 생략")

        # === pending 데이터 삭제 (있으면) — 재감지 방지 ===
        pending_key = f'channeltalk_pending_lead:{chat_id}'

        # === 채팅 lead 자체 시트 업데이트 ===
        # 상태='문의 드랍', 상담 내용에 통합 마킹, 키워드/온라인 상담자 target 값 복사
        if chat_lead_no and chat_lead_no != target_lead_no and chat_lead:
            try:
                chat_old_feedback = (chat_lead.get('상담 내용') or chat_lead.get('피드백') or '').strip()
                chat_new_feedback = (
                    (chat_old_feedback + '\n\n' if chat_old_feedback else '')
                    + f'→ {target_lead_no} 로 통합'
                )
                chat_update: dict = {
                    '상태': '문의 드랍',
                    '상담 내용': chat_new_feedback,
                }
                # 키워드/온라인 상담자는 target lead 값 있을 때만 복사 (공백 덮어쓰기 방지)
                target_kw = (target_lead.get('키워드') or '').strip()
                target_op = (target_lead.get('온라인 상담자') or '').strip()
                if target_kw and target_kw != '-':
                    chat_update['키워드'] = target_kw
                if target_op:
                    chat_update['온라인 상담자'] = target_op
                _res = update_lead(chat_lead_no, chat_update)
                if isinstance(_res, dict) and not _res.get('success', True):
                    raise RuntimeError(_res.get('message') or '시트 저장 실패')
                logger.info(
                    f"[SLACK/link] 채팅 lead 통합 마킹: {chat_lead_no} → {target_lead_no} "
                    f"(키워드/상담자 복사={bool(target_kw)}/{bool(target_op)})"
                )
            except Exception as exc:
                # 시트에 못 썼는데 카드만 회색·통합 마커가 남으면 다시 할 길이 없다 — 멈추고 안내 (2026-11-16)
                logger.error(f"[SLACK/link] 채팅 lead 통합 마킹 실패 — 통합 중단: {exc}")
                if channel and slack_user_id:
                    try:
                        client.chat_postEphemeral(
                            channel=channel, user=slack_user_id,
                            text=(f":warning: 채팅 리드 `{chat_lead_no}` 시트 저장에 실패해 통합하지 않았어요. "
                                  f"잠시 뒤 [🔗 기존 lead 연결]을 다시 눌러 주세요."))
                    except Exception:
                        pass
                return

        # === Redis pending 삭제 (있으면) ===
        rc.delete(pending_key)

        # === linked_chat 마커 저장 (30일) — 재시도 방어 ===
        try:
            rc.set(linked_key, target_lead_no, ex=60 * 60 * 24 * 30)
        except Exception as exc:
            logger.debug(f"[SLACK/link] linked_chat 마커 저장 실패: {exc}")

        # === 채팅 카드 회색 '문의 드랍 (통합)' 처리 (2026-07-27) ===
        # 기존엔 카드 본문 변화 없이 thread 안내만 → 활성 카드로 오인. 회색 처리 +
        # 버튼 제거로 재처리 방지. 채팅 열기 링크는 유지.
        if channel and message_ts and chat_lead_no:
            try:
                _linker_ini = _slack_user_to_initial(client, slack_user_id) or '-'
            except Exception:
                _linker_ini = '-'
            _grey_out_merged_chat_card(
                client, channel, message_ts, chat_lead_no, target_lead_no,
                initial=_linker_ini,
            )

        # === 슬랙 thread 안내 ===
        if channel and message_ts:
            try:
                thread_msg = f":link: 기존 lead `{target_lead_no}` 에 통합 완료."
                if chat_lead_no:
                    thread_msg += f" 채팅 리드 `{chat_lead_no}` 는 '문의 드랍' 처리."
                client.chat_postMessage(
                    channel=channel, thread_ts=message_ts,
                    text=thread_msg,
                )
            except Exception:
                pass

        # === 원본(target) lead 카드에 ✅ reaction (리드 처리 완료, 공통 헬퍼) ===
        try:
            card_info = rc.get(f'lead_card_msg:{target_lead_no}')
            if card_info:
                card_info_s = card_info.decode('utf-8') if isinstance(card_info, bytes) else card_info
                if '|' in card_info_s:
                    target_channel, target_ts = card_info_s.split('|', 1)
                    _react_card_handled(client, target_channel, target_ts)
        except Exception as exc:
            logger.warning(f"[SLACK/link] 원본 카드 reaction 실패: {exc}")

        logger.info(
            f"[SLACK/link] chat_id={chat_id} → {target_lead_no} 통합 완료 "
            f"(chat_lead={chat_lead_no or '없음'})"
        )
    except Exception as exc:
        logger.error(f"[SLACK/link] 통합 처리 실패: {exc}", exc_info=True)


def _open_consult_modal(client, body, from_slash: bool = False):
    """통합 상담 모달 — 인입 카드 [📋 상담하기] 또는 /방문 슬래시에서 호출.

    인입 카드: lead_no 자동 채움 + 카테고리=방문 예약 prefill
    슬래시: lead_no 없음, 카테고리 자유 선택 (거래처/기타 방문 등록용)
    """
    trigger_id = body["trigger_id"]
    user_id = body["user"]["id"]
    lead_no = ''
    chat_id = ''  # 채널톡 카드 button value가 chat_id인 경우
    channel = ''
    message_ts = ''
    original_text = ''  # 모달 제출 후 카드 chat.update 시 옛 본문 보존용

    if from_slash:
        channel = body.get("channel_id", "")
    else:
        btn_value = body["actions"][0]["value"]
        # value가 L-XXXXX 양식이면 lead_no, 아니면 chat_id (채널톡 B 옵션 카드)
        if re.match(r"^L-\d{5}$", btn_value):
            lead_no = btn_value
        elif btn_value and btn_value != '-':
            chat_id = btn_value
        channel = body["channel"]["id"]
        message_ts = body["message"]["ts"]
        # 옛 카드 본문 — 모달 제출 후 회색 박스 변환에 사용
        # message.text는 짧은 fallback이라 실제 카드는 blocks에서 추출
        msg = body.get("message", {})
        block_texts = []
        for b in msg.get("blocks", []):
            if b.get("type") == "section":
                t = (b.get("text") or {}).get("text", "")
                if t:
                    block_texts.append(t)
        original_text = '\n'.join(block_texts) if block_texts else (msg.get("text", "") or '')
        # 재상담 accumulate 방어 (2026-07-21 L-03307 3차 상담 사고):
        # 이미 chat.update 된 카드는 blocks[section] = "헤더 + ```원본```" 형태.
        # 이걸 그대로 다음 회색 처리에 넘기면 ```원본``` 안에 (이전헤더+더이전원본)
        # 이 계속 accumulate. 코드 블록 있으면 그 안만 진짜 원본으로 추출.
        if original_text:
            _m_code = re.search(r'```\s*\n(.*?)\n\s*```', original_text, re.DOTALL)
            if _m_code:
                original_text = _m_code.group(1).strip()

    metadata = json.dumps({
        "lead_no": lead_no,
        "chat_id": chat_id,
        "channel": channel,
        "message_ts": message_ts,
        "original_text": original_text,
    }, ensure_ascii=False)

    # ── expired_trigger_id 방지 (2026-09-20): trigger_id 는 3초 만료. 무거운
    #   시트/리드 조회 전에 placeholder 모달을 먼저 열고(view_id 확보), 이후
    #   full_view 로 views_update. view_id 는 만료가 없어 Redis 순단·시트 지연에도
    #   모달이 항상 뜬다. (구: 조회 다 끝난 뒤 open → 순단 시 3초 초과로 만료 실패)
    try:
        _ph_resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal",
            "callback_id": "submit_consult",
            "title": {"type": "plain_text", "text": "상담 처리"},
            "close": {"type": "plain_text", "text": "취소"},
            "private_metadata": metadata,
            "blocks": [{
                "type": "section",
                "text": {"type": "mrkdwn",
                         "text": ":hourglass_flowing_sand: 모달 준비 중..."},
            }],
        })
        _view_id = _ph_resp["view"]["id"]
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.error(f"[SLACK/상담] 모달 open 실패(placeholder): {exc}", exc_info=True)
        return

    # lead_no 있으면 시트 조회 (인입 케이스 prefill) — 캐시 우선
    lead = _find_lead_by_no(lead_no) if lead_no else None

    # 자동 매칭 — lead_no 못 찾으면 슬랙 카드 메시지에서 이메일/연락처 파싱 후 매칭
    # (매니저가 시트 정리 시 lead_no 변경한 경우 — 슬랙 카드의 옛 lead_no가 stale)
    matched_lead_no = ''
    if lead_no and lead is None:
        try:
            card_text = (body.get("message") or {}).get("text", "") or ''
            # 이메일 / 연락처 추출
            email_m = re.search(r'[\w.+-]+@[\w-]+\.[\w.-]+', card_text)
            phone_m = re.search(r'\b(0\d{1,2}[- ]?\d{3,4}[- ]?\d{4})\b', card_text)
            email = email_m.group(0).strip().lower() if email_m else ''
            phone_digits = re.sub(r'\D', '', phone_m.group(1)) if phone_m else ''
            # 시트에서 매칭 — 캐시 사용 (mobile 대응 위해 force_refresh 제거)
            from dashboard.services.lead_service import load_leads_data
            df = load_leads_data()
            if df is not None and not df.empty:
                if email:
                    em_norm = df['이메일'].astype(str).str.strip().str.lower()
                    matches = df[em_norm == email]
                    if not matches.empty:
                        matched_lead_no = str(matches.iloc[0].get('리드 No') or '').strip()
                if not matched_lead_no and phone_digits:
                    ph_norm = df['고객 연락처'].astype(str).str.replace(r'\D', '', regex=True)
                    matches = df[ph_norm == phone_digits]
                    if not matches.empty:
                        matched_lead_no = str(matches.iloc[0].get('리드 No') or '').strip()
            if matched_lead_no:
                logger.info(
                    f"[SLACK/상담] {lead_no} 시트 없음 → "
                    f"이메일/연락처로 자동 매칭: {matched_lead_no}"
                )
                old_lead_no = lead_no
                lead = _find_lead_by_no(matched_lead_no)
                lead_no = matched_lead_no  # 모달 metadata도 업데이트
                # metadata 재구성 (original_text 유지)
                metadata = json.dumps({
                    "lead_no": lead_no, "chat_id": chat_id,
                    "channel": channel, "message_ts": message_ts,
                    "original_text": original_text,
                }, ensure_ascii=False)
        except Exception as exc:
            logger.warning(f"[SLACK/상담] 자동 매칭 실패: {exc}")
            old_lead_no = ''
    else:
        old_lead_no = ''

    info_blocks = _build_consult_info_blocks(lead, lead_no)
    # 자동 매칭 됐으면 상단에 안내 추가
    if old_lead_no and matched_lead_no:
        info_blocks.insert(0, {
            "type": "section",
            "text": {"type": "mrkdwn",
                     "text": f":arrows_counterclockwise: *자동 매칭됨* — `{old_lead_no}` "
                             f"시트에 없어 이메일/연락처로 `{matched_lead_no}` 매칭"},
        })

    # 채널톡 카드 케이스 — chat_id 있으면 Redis pending lead 정보로 prefill
    channeltalk_info = None
    if chat_id:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            pending_raw = rc.get(f'channeltalk_pending_lead:{chat_id}')
            if pending_raw:
                channeltalk_info = json.loads(
                    pending_raw.decode('utf-8') if isinstance(pending_raw, bytes) else pending_raw
                )
        except Exception as exc:
            logger.warning(f"[SLACK/상담] 채널톡 정보 조회 실패: {exc}")

    # 초기 prefill — 인입은 온라인, 슬래시는 거래처.
    # 재제출(시트에 상태/방문 예정일 이미 있음) → 시트 값으로 prefill
    # 첫 상담(시트 빈 상태) → 처리 유형은 '유선 상담' 기본, 방문 예정일은 빈값
    default_visit_type = '온라인' if (lead_no or chat_id) else '거래처'
    sheet_status = (str(lead.get('상태') or '').strip() if lead else '')
    sheet_visit_date_raw = (str(lead.get('방문 예정일') or '').strip() if lead else '')
    # 시트 escape prefix(') 제거 + ISO 양식만 허용 (datepicker initial_date 검증)
    if sheet_visit_date_raw.startswith("'"):
        sheet_visit_date_raw = sheet_visit_date_raw[1:]
    sheet_visit_date = sheet_visit_date_raw if re.fullmatch(r'\d{4}-\d{2}-\d{2}', sheet_visit_date_raw) else ''
    # 지난 방문일은 비움 — 방문을 마친 리드를 다시 예약할 때 옛 날짜가 그대로 들어가지 않게 (2026-11-06)
    if sheet_visit_date and sheet_visit_date < date.today().isoformat():
        sheet_visit_date = ''
    prefilled = {
        'visit_type': default_visit_type,
        'status': sheet_status if sheet_status else '유선 상담',
        'visit_date': sheet_visit_date,
        'name': (
            (str(lead.get('고객명') or '').strip() if lead else '')
            or (channeltalk_info.get('user_name', '') if channeltalk_info else '')
        ),
        'contact': (str(lead.get('고객 연락처') or '').strip() if lead else ''),
        'email': (str(lead.get('이메일') or '').strip() if lead else ''),
        'visit_address': (str(lead.get('방문 주소') or '').strip() if lead else ''),
        # 옛 상담 내용은 카드에 이미 표시 — 모달은 통화 후 추가 메모만 받음 (피드백 컬럼에 저장)
        'consultation': '',
    }
    full_view = _build_consult_view(info_blocks, metadata, prefilled)
    # 재상담 여부 판단 — 시트 상태가 이미 처리된 값 (유선 상담/방문 예약/견적 제출/
    # 문의 드랍/부재중) 이면 재상담. '인입' 이거나 빈 값은 첫 상담. (2026-07-20)
    _processed_statuses = {'유선 상담', '방문 예약', '방문 완료', '견적 제출', '문의 드랍', '부재중', '방문 취소'}
    _modal_title = '재상담 처리' if sheet_status in _processed_statuses else '상담 처리'
    # full_view 의 title 을 재상담 여부에 맞게 덮어씀
    full_view['title'] = {'type': 'plain_text', 'text': _modal_title}
    # placeholder 는 함수 시작에서 이미 열었다(_view_id). 완성된 full_view 로 갱신.
    #   views_update 는 view_id 기반이라 trigger_id 3초 만료와 무관.
    try:
        client.views_update(view_id=_view_id, view=full_view)
    except Exception as exc:
        logger.error(f"[SLACK/상담] 모달 갱신 실패: {exc}", exc_info=True)


def _build_consult_info_blocks(lead: dict | None, lead_no: str) -> list:
    """상담 모달 상단 인입 정보 블록 — lead 있으면 카드형 정보, 없고 lead_no만 있으면 경고.

    2026-07-20: 값 없는 필드(이메일 등) 는 UI 노이즈 제거 위해 생략. 재상담 케이스
    대응으로 이전 상담 내용(K열) 값 있으면 별도 섹션 추가.
    """
    if lead:
        parts = _split_lead_content(str(lead.get('문의 내용', '') or lead.get('상담 내용', '')))
        name = str(lead.get('고객명') or '').strip()
        phone = str(lead.get('고객 연락처') or '').strip()
        email = str(lead.get('이메일') or '').strip()
        consult_time = str(lead.get('상담 시간') or '').strip() or '-'
        inquiry = parts.get('inquiry') or str(lead.get('문의 내용') or lead.get('상담 내용') or '').strip() or '-'
        prev_consultation = str(lead.get('상담 내용') or '').strip()
        # 설치 희망 기기: 시트 '키워드' L열 우선 (재조회에도 유지), fallback split 결과
        device = str(lead.get('키워드') or '').strip() or parts.get('device', '').strip()

        def _dash(v): return v if v and v != '-' else ''
        _e = _slack_esc_txt   # 안내 칸은 mrkdwn — 고객 글 이스케이프(11-14 보안 점검 3차)
        info_lines = [f"*접수번호:* `{_e(lead_no)}`", f"*문의시간:* {_e(consult_time)}"]
        if _dash(name):   info_lines.append(f"*이름 / 상호:* {_e(name)}")
        if _dash(phone):  info_lines.append(f"*연락처:* {_e(phone)}")
        if _dash(email):  info_lines.append(f"*이메일:* {_e(email)}")
        if _dash(device): info_lines.append(f"*설치 희망 기기:* {_e(device)}")
        info_lines.append(f"*문의 내용:* {_e(inquiry[:300])}")

        blocks = [
            {"type": "section", "text": {"type": "mrkdwn", "text": "\n".join(info_lines)}},
        ]
        # 재상담 시 이전 상담 내용 참고용 — 값 있을 때만 별도 섹션
        if _dash(prev_consultation) and prev_consultation != inquiry:
            blocks.append({
                "type": "section", "text": {"type": "mrkdwn",
                    "text": slack_truncate(f"*상담 내용:*\n{_e(prev_consultation)}")},
            })
        blocks.append({"type": "divider"})
        return blocks
    if lead_no:
        return [
            {"type": "section", "text": {"type": "mrkdwn",
                                          "text": f":warning: `{_slack_esc_txt(lead_no)}` 리드를 시트에서 찾지 못했어요."}},
            {"type": "divider"},
        ]
    return []


def _build_consult_view(info_blocks: list, metadata: str, prefilled: dict) -> dict:
    """상담 모달 view 빌더 — prefilled에 따라 입력 블록 구성.

    처리 유형이 '방문 예약'일 때만 visit_date 블록을 포함 (활성화).
    """
    visit_type = prefilled.get('visit_type') or '온라인'
    status = prefilled.get('status') or '유선 상담'
    is_visit = (status == '방문 예약')

    initial_visit_type = next(
        ({"text": {"type": "plain_text", "text": label}, "value": v}
         for v, label in _CONSULT_VISIT_TYPE_OPTIONS if v == visit_type),
        None,
    )
    visit_type_element = {
        "type": "static_select", "action_id": "value",
        "placeholder": {"type": "plain_text", "text": "방문 유형 선택"},
        "options": [
            {"text": {"type": "plain_text", "text": label}, "value": v}
            for v, label in _CONSULT_VISIT_TYPE_OPTIONS
        ],
    }
    if initial_visit_type:
        visit_type_element["initial_option"] = initial_visit_type

    initial_status = next(
        ({"text": {"type": "plain_text", "text": label}, "value": v}
         for v, label in _CONSULT_STATUS_OPTIONS if v == status),
        None,
    )
    status_element = {
        "type": "static_select", "action_id": "value",
        "placeholder": {"type": "plain_text", "text": "상담 유형 선택"},
        "options": [
            {"text": {"type": "plain_text", "text": label}, "value": v}
            for v, label in _CONSULT_STATUS_OPTIONS
        ],
    }
    if initial_status:
        status_element["initial_option"] = initial_status

    def _text_input(block_id, label, optional=True, multiline=False, placeholder=None):
        # 방문 예약 시 name/contact/visit_address 도 필수 처리.
        # 옵션 표시는 슬랙이 optional=True 시 라벨 옆에 회색 '(옵션)' 자동 추가 →
        # 라벨 문자열에 별도 표기하지 않음 (중복 방지).
        force_required = is_visit and block_id in ('name', 'contact', 'visit_address')
        effective_optional = optional and not force_required
        label_text = label
        elem = {"type": "plain_text_input", "action_id": "value"}
        if multiline:
            elem["multiline"] = True
        if placeholder:
            elem["placeholder"] = {"type": "plain_text", "text": placeholder}
        val = (prefilled.get(block_id) or '').strip()
        if val and val != '-':
            elem["initial_value"] = val[:300]
        return {
            "type": "input", "block_id": block_id, "optional": effective_optional,
            "label": {"type": "plain_text", "text": label_text},
            "element": elem,
        }

    # 2026-07-12 datepicker placeholder 명시 — 로케일 렌더링 안정화
    vd_element = {
        "type": "datepicker",
        "action_id": "value",
        "placeholder": {"type": "plain_text", "text": "날짜 선택"},
    }
    vd_initial = (prefilled.get('visit_date') or '').strip()
    if vd_initial:
        vd_element["initial_date"] = vd_initial

    # 인입 카드(lead_no 또는 chat_id 있음) 진입은 자동 분류 → 방문 유형 필드 숨김
    # /방문 슬래시 진입(둘 다 없음)에서만 방문 유형 dropdown 표시
    try:
        _meta = json.loads(metadata) if metadata else {}
    except Exception:
        _meta = {}
    is_lead_card = bool(_meta.get('lead_no') or _meta.get('chat_id'))

    # 처리 유형 변경 시 모달 자체를 다시 그려서 필수/옵션 라벨을 동기화
    status_input_block = {
        "type": "input", "block_id": "status",
        "dispatch_action": True,
        "label": {"type": "plain_text", "text": "상담 유형"},
        "element": status_element,
    }

    # visit_date — 방문 예약일 때만 표시 (상담 유형 바꾸면 dispatch_action 으로 재렌더링)
    vd_block = {
        "type": "input", "block_id": "visit_date",
        "label": {"type": "plain_text", "text": "방문 예정일 (시작)"},
        "element": vd_element,
    }

    input_blocks = []
    if not is_lead_card:
        input_blocks.append({
            "type": "input", "block_id": "visit_type",
            "label": {"type": "plain_text", "text": "방문 유형"},
            "element": visit_type_element,
        })
    input_blocks.append(status_input_block)
    if is_visit:
        input_blocks.extend([
            vd_block,
            {
                "type": "input", "block_id": "visit_date_end", "optional": True,
                "label": {"type": "plain_text", "text": "방문 예정일 (종료)"},
                "hint": {"type": "plain_text",
                         "text": "방문 일자가 범위 일 때만 입력. (예: 7/1~7/3)"},
                "element": {
                    "type": "datepicker",
                    "action_id": "value",
                    "placeholder": {"type": "plain_text", "text": "날짜 선택"},
                },
            },
            # 본인 방문 필수 (2026-07-17) — JW 가 담당자 배정 시 참고
            {
                "type": "input", "block_id": "assign_self",
                "label": {"type": "plain_text", "text": "본인 방문 필수"},
                "hint": {"type": "plain_text",
                         "text": "등록자 본인이 꼭 가야 하는 현장이면 '예'. JW 담당자 배정 참고용."},
                "element": {
                    "type": "radio_buttons",
                    "action_id": "value",
                    "initial_option": {
                        "text": {"type": "plain_text", "text": "아니오"},
                        "value": "no",
                    },
                    "options": [
                        {"text": {"type": "plain_text", "text": "아니오"}, "value": "no"},
                        {"text": {"type": "plain_text", "text": "예 (본인 방문)"}, "value": "yes"},
                    ],
                },
            },
        ])

    input_blocks.extend([
        _text_input("name", "이름 / 상호"),
        _text_input("contact", "연락처", placeholder="010-1234-5678"),
        _text_input("email", "이메일", placeholder="example@domain.com"),
        _text_input("visit_address", "방문 주소", multiline=True),
        _text_input("consultation", "상담 내역",
                    optional=False, multiline=True,
                    placeholder="통화 후 추가 정보, 방문 시 참고할 사항 등을 남겨주세요."),
    ])

    return {
        "type": "modal",
        "callback_id": "submit_consult",
        "title": {"type": "plain_text", "text": "상담 처리"},
        "submit": {"type": "plain_text", "text": "등록"},
        "close": {"type": "plain_text", "text": "취소"},
        "private_metadata": metadata,
        "blocks": info_blocks + input_blocks,
    }


def _consult_identity_changed(old_lead: dict, new_name: str, new_contact: str) -> dict:
    """재상담이 기존 리드의 신원(고객명/연락처)을 다른 값으로 바꾸는지 판정.

    2026-07-31 L-03367: 매니저가 다른 고객의 완료 카드에서 [재상담] 을 눌러 전혀
    다른 고객 정보를 입력 → 기존 리드 고객명·주소가 조용히 덮어써져 원 리드가
    소실됐다. 같은 고객 재상담이면 고객명·연락처가 (pre-fill 그대로라) 동일해 무해.
    둘 중 하나가 다른 값으로 바뀌면 '다른 카드에 잘못 누른' 신호로 본다.
    공백·하이픈만 다른 경우는 동일 취급, 옛 값이 비면 비교 불가 → 변경 아님.

    Returns: {'changed': bool, 'name': (old,new)|None, 'contact': (old,new)|None}
    """
    def _n(s):
        return re.sub(r'\s+', '', str(s or '')).strip()

    def _np(s):
        return re.sub(r'\D', '', str(s or ''))

    old_name, old_contact = _n(old_lead.get('고객명')), _np(old_lead.get('고객 연락처'))
    nn, nc = _n(new_name), _np(new_contact)
    name_diff = bool(nn and old_name and nn != old_name)
    contact_diff = bool(nc and old_contact and nc != old_contact)
    return {
        'changed': name_diff or contact_diff,
        'name': (str(old_lead.get('고객명') or ''), str(new_name or '')) if name_diff else None,
        'contact': (str(old_lead.get('고객 연락처') or ''), str(new_contact or '')) if contact_diff else None,
    }


def _consult_block_reason(lead: dict, lead_no: str, new_status: str, today: Optional[date] = None) -> str:
    """재상담 제출을 막아야 하는 이유 (없으면 '').

    2026-11-06: 방문을 마친 리드도 리드 채널 카드 [재상담]으로 다시 방문 예약을 잡게 하면서
      ① 공사 확정 리드 — 상태가 다른 값으로 덮이면 공사·리드 연결이 흐트러짐 → 새 문의로.
      ② 아직 방문 전인 리드에 '방문 예약' — 방문 카드가 한 장 더 생김 → 방문 카드 [정보 수정]으로.
    방문일이 지났거나 완료 표시가 있으면 다시 예약할 수 있다.
    """
    lead = lead or {}
    st = str(lead.get('상태') or '').strip()
    if st == '공사 확정':
        return '공사가 확정된 리드라 재상담으로 바꿀 수 없어요. 추가 방문은 새 문의로 등록해 주세요.'
    if new_status == '방문 예약' and st in ('방문 예약', '방문 대기'):
        from dashboard.services.visit_assignment_sync import _parse_visit_date_end
        end = _parse_visit_date_end(lead.get('방문 예정일'))
        if end and end >= (today or date.today()) \
                and not _visit_is_completed(lead_no, str(lead.get('상담 내용') or '')):
            return (f'아직 방문 전인 일정({end.month}/{end.day})이 있어요. '
                    '#방문_일정 카드의 [✏️ 정보 수정]에서 날짜를 바꿔 주세요.')
    return ''


def _build_consult_identity_confirm_view(metadata: dict, state: dict, idc: dict) -> dict:
    """재상담 신원 변경 확인 view — 상담 모달을 값 보존 재렌더 + 경고 배너 prepend.

    resubmit 시 metadata['_identity_confirmed']=True 라 게이트를 통과한다
    (callback_id 는 그대로 submit_consult → 별도 view 핸들러 불필요).
    """
    def _cur(bid):
        return (_v(state, bid) or '').strip()

    prefilled = {
        'visit_type': _cur("visit_type") or '온라인',
        'status': _cur("status") or '유선 상담',
        'visit_date': _cur("visit_date"),
        'visit_date_end': _cur("visit_date_end"),
        'name': _cur("name"),
        'contact': _cur("contact"),
        'email': _cur("email"),
        'visit_address': _cur("visit_address"),
        'consultation': _cur("consultation"),
    }
    new_meta = dict(metadata)
    new_meta['_identity_confirmed'] = True
    lead_no = metadata.get('lead_no', '')
    diff_lines = []
    if idc.get('name'):
        diff_lines.append(f"• 고객명: `{idc['name'][0] or '-'}` → `{idc['name'][1] or '-'}`")
    if idc.get('contact'):
        diff_lines.append(f"• 연락처: `{idc['contact'][0] or '-'}` → `{idc['contact'][1] or '-'}`")
    warn = (
        f":warning: *이 재상담이 기존 리드 `{lead_no}` 의 고객 정보를 덮어써요.*\n"
        + "\n".join(diff_lines) + "\n\n"
        ":point_right: *같은 고객* 이면 그대로 아래 [등록] 을 다시 눌러 진행하세요.\n"
        ":point_right: *다른 고객* 이면 이 창을 닫고 [전화 문의 등록하기] 로 새로 "
        "등록하세요. (그대로 진행하면 기존 리드 정보가 사라져요)"
    )
    info_blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": warn}},
        {"type": "divider"},
    ]
    return _build_consult_view(
        info_blocks, json.dumps(new_meta, ensure_ascii=False), prefilled)


def _backup_consult_overwrite(lead_no: str, old_lead: dict, idc: dict, user_id: str) -> None:
    """재상담이 신원을 덮어쓰기 직전 이전 행 스냅샷을 Redis 90일 보관 + WARNING.

    확인 게이트를 통과해 진행하더라도(오확인 포함) 원 리드를 복구할 수 있게 한다.
    key: consult_overwrite_backup:{lead_no}
    """
    _fields = ('리드 No', '고객명', '고객 연락처', '이메일', '방문 주소', '방문 예정일',
               '상태', '상담 내용', '플랫폼', '상담 시간', '온라인 상담자', '영업 담당자')
    snap = {k: str(old_lead.get(k, '') or '') for k in _fields}
    snap['_overwritten_by'] = user_id
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.set(
            f'consult_overwrite_backup:{lead_no}',
            json.dumps(snap, ensure_ascii=False), ex=60 * 60 * 24 * 90,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/상담] 백업 저장 실패 ({lead_no}): {exc}")
    logger.warning(
        f"[SLACK/상담] ⚠ 재상담 신원 덮어쓰기 ({lead_no}) by {user_id}: "
        f"name={idc.get('name')} contact={idc.get('contact')} "
        f"— 이전 스냅샷 백업(consult_overwrite_backup:{lead_no}, 90일)"
    )


def _process_consult_submission(client, body, view):
    """통합 상담 모달 제출 → 처리 유형별 분기 (방문/견적/유선/문의 드랍/거래처/기타)"""
    metadata = json.loads(view.get("private_metadata") or "{}")
    lead_no = metadata.get("lead_no", "")
    chat_id = metadata.get("chat_id", "")  # 채널톡 카드 케이스
    channel = metadata.get("channel", "")
    message_ts = metadata.get("message_ts", "")
    user_id = body["user"]["id"]

    # 스팸 의심으로 카드만 먼저 뜬 채팅은 버튼 값이 chat_id 로 남는다 — 그 사이 매니저 응답으로 리드가 이미
    #   등록됐으면 그 리드로 처리(예전엔 조용히 무시되거나 리드가 하나 더 생겼다, 11-16 A6)
    if chat_id and not lead_no:
        try:
            from dashboard.blueprints.channeltalk import _get_chat_lead_no
            _known = _get_chat_lead_no(chat_id)
        except Exception:
            _known = ''
        if _known:
            logger.info(f"[SLACK/상담] 채널톡 chat_id={chat_id} 는 이미 {_known} 로 등록됨 — 그 리드로 처리")
            lead_no, chat_id = _known, ''

    # 채널톡 chat_id 있으면 Redis 락 + pending lead 정리 (중복 등록 방지)
    if chat_id:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            # SETNX 락 — 60초 TTL (모달 제출이 끝날 시간 충분)
            lock_key = f'channeltalk_lead_lock:{chat_id}'
            if not rc.set(lock_key, '1', nx=True, ex=60):
                logger.info(
                    f"[SLACK/상담] 채널톡 chat_id={chat_id} 이미 처리 중 — 중복 제출 무시"
                )
                if channel and user_id:
                    try:
                        client.chat_postEphemeral(
                            channel=channel, user=user_id,
                            text=":hourglass_flowing_sand: 이 채팅을 등록하는 중이라 이번 제출은 반영하지 않았어요. "
                                 "잠시 뒤 카드를 확인하고 다시 해 주세요.")
                    except Exception:
                        pass
                return
            # pending lead 데이터 삭제 (이 모달 제출이 정상 lead 등록 흐름)
            rc.delete(f'channeltalk_pending_lead:{chat_id}')
        except Exception as exc:
            logger.warning(f"[SLACK/상담] chat_id Redis 정리 실패: {exc}")

    # 인입 lead 락 — 동시 매니저 제출 시 데이터 손실 방지
    if lead_no:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            lock_key = f'consult_submit_lock:{lead_no}'
            # 락 값에 처리자 user_id 저장 → 중복 제출 거부 시 "누가" 처리 중/완료인지 안내.
            if not rc.set(lock_key, user_id, nx=True, ex=30):
                logger.info(
                    f"[SLACK/상담] {lead_no} 다른 매니저 처리 중 — 중복 제출 무시"
                )
                # 제출한 본인에게만 ephemeral 안내 (카드 공개 댓글 X — 노이즈·오해 방지).
                # 이미 처리 완료 상태면 "완료" 문구, 아직 진행 중이면 "처리 중" 문구.
                if channel and user_id:
                    try:
                        # 락 값(처리자 user_id) → 이니셜. 만료돼 없으면 "다른 매니저" 폴백.
                        _holder = rc.get(lock_key)
                        _holder = _holder.decode() if isinstance(_holder, bytes) else _holder
                        _who = (_slack_user_to_initial(client, _holder) or '') if _holder else ''
                        _who_txt = f"*{_who}* 님이" if _who else "다른 매니저가"
                        _cur = _find_lead_by_no(lead_no) or {}
                        _st = str(_cur.get('상태') or '').strip()
                        _done_sts = {'유선 상담', '방문 예약', '방문 완료',
                                     '견적 제출', '문의 드랍', '부재중', '방문 취소'}
                        if _st in _done_sts:
                            _msg = (f":information_source: `{lead_no}` 는 이미 {_who_txt} "
                                    f"처리 완료했어요 (상태: {_st}). 이번 제출은 무시됐어요.\n"
                                    f"내용을 추가·수정하려면 카드의 [✏️ 재상담] 을 이용해 주세요.")
                        else:
                            _msg = (f":hourglass_flowing_sand: {_who_txt} `{lead_no}` 를 "
                                    f"처리 중이라 이번 제출은 무시됐어요. 잠시 후 카드 상태를 확인해 주세요.")
                        _kw = {'channel': channel, 'user': user_id, 'text': _msg}
                        if message_ts:
                            _kw['thread_ts'] = message_ts
                        client.chat_postEphemeral(**_kw)
                    except Exception:
                        pass
                return
        except Exception as exc:
            logger.warning(f"[SLACK/상담] 락 획득 실패: {exc}")

    state = view["state"]["values"]
    visit_type = _v(state, "visit_type") or '온라인'  # 온라인 / 거래처 / 기타
    status = _v(state, "status")  # 방문 예약 / 견적 제출 / 유선 상담 / 문의 드랍
    visit_date_raw = (_v(state, "visit_date") or '').strip()
    visit_date_end_raw = (_v(state, "visit_date_end") or '').strip()
    # 범위 표시 양식 적용 (같은 달: "MM-DD~DD" / 다른 달: "MM-DD~MM-DD")
    visit_date_display = _format_visit_date_range(visit_date_raw, visit_date_end_raw)
    visit_date_for_sheet = _format_date_for_sheet(visit_date_display) if visit_date_display else ''
    # 슬랙 카드 발송용 raw 표시 — 범위 양식 또는 단일
    visit_date_raw = visit_date_display
    name = (_v(state, "name") or '').strip()
    contact = (_v(state, "contact") or '').strip()
    email = (_v(state, "email") or '').strip()
    visit_address = (_v(state, "visit_address") or '').strip()
    consultation = (_v(state, "consultation") or '').strip()

    # 방문 모달 주소 정규화 + 미검증 배지 (2026-07-30 / 2026-08-01) — verified 만 정정,
    # 미verified(도로명·번지 오타)면 raw 유지 + '확인 필요' addr_note → 방문 카드 배지.
    _visit_addr_note = None
    if visit_address:
        _addr_full = visit_address
        visit_address, consultation, _addr_memo = _split_visit_address_memo(visit_address, consultation)
        visit_address, _visit_addr_note = _normalize_visit_address_if_verified(visit_address)
        # 메모를 뗐으면 카드 원본 줄엔 입력 전체를 보여 줌 (시트 동기화 경로와 같게)
        if _addr_memo:
            if _visit_addr_note:
                _visit_addr_note['original'] = _addr_full
            else:
                _visit_addr_note = {'kind': 'note_only', 'original': _addr_full,
                                    'normalized': visit_address}

    # 본인 방문 필수 라디오 (2026-07-17) — JW 담당자 배정 참고용
    _assign_state = (state.get('assign_self', {}).get('value', {}) or {}).get('selected_option') or {}
    assign_self_yes = (_assign_state.get('value') == 'yes')

    is_visit = (status == '방문 예약')
    is_estimate = (status == '견적 제출')

    # 방문 예약 + 본인 방문 필수 → 상담 내용 앞에 태그 프리픽스
    # (시트 저장 → 방문 카드/캔버스/List 자동 반영, 매니저는 이니셜로 자신임을 확인)
    if is_visit and assign_self_yes:
        _register_initial = _slack_user_to_initial(client, user_id) or '-'
        _tag = f':man-raising-hand: 본인 방문 필수({_register_initial})'
        if consultation:
            consultation = f'{_tag} — {consultation}'
        else:
            consultation = _tag

    # 두 차원 매핑 (시트 컬럼)
    category = visit_type   # 플랫폼 컬럼 = 방문 유형
    sheet_status = status   # 상태 컬럼 = 처리 유형

    # 재상담 이력 append 대비 (2026-07-20) — 시트에 저장되는 최종 상담 내용 (누적).
    # lead_no 케이스에서 옛 값 조회 후 append. 신규 lead 케이스는 그대로.
    # 카드 회색 헤더도 이 값을 파싱해 회차별 (n차) 렌더.
    full_consultation = consultation

    # ─────────────────────────────────────────────
    # 1) 인입 리드 케이스 — 기존 lead 시트 업데이트
    # ─────────────────────────────────────────────
    if lead_no:
        _saved = False
        _prev_status = str((_find_lead_by_no(lead_no) or {}).get('상태') or '').strip()
        try:
            from dashboard.services.lead_service import update_lead
            update_data = {'상태': sheet_status}
            if is_visit and visit_date_for_sheet:
                update_data['방문 예정일'] = visit_date_for_sheet
            # 본인 방문 여부 (O열) — 방문 예약 한정. 거래처 워크플로우 저장값과
            # 동일 형식으로 통일 → JW 담당자 배정·필터링 시 소스 관계없이 동작 (2026-07-21).
            if is_visit:
                update_data['본인 방문 여부'] = (
                    '본인 방문 필수' if assign_self_yes else '아무나 방문 가능'
                )
            if name:
                update_data['고객명'] = name
            if contact:
                from dashboard.services.lead_helpers import normalize_phone
                update_data['고객 연락처'] = normalize_phone(contact) or contact
            if email:
                update_data['이메일'] = email
            if visit_address:
                update_data['방문 주소'] = visit_address  # 상단에서 이미 정규화됨
            if consultation:
                # 재상담 이력 append (2026-07-20) — 옛 K열 값에 [시간 이니셜 · status]
                # 헤더 붙인 새 entry 를 divider 로 이어붙임. 카드 렌더는 이 값 파싱.
                _cur_lead = _find_lead_by_no(lead_no)
                if _cur_lead is None:
                    # 옛 상담 내용을 못 읽은 채 쓰면 이력이 새 회차 하나로 덮어써진다 (2026-10-13 L-04209)
                    raise RuntimeError('리드 조회 실패 — 기존 상담 이력 보존을 위해 시트 저장 중단')
                _old_consult = str(_cur_lead.get('상담 내용') or '').strip()
                _initial_now = _slack_user_to_initial(client, user_id) or '-'
                _new_entry = _format_consultation_entry(
                    consultation, _initial_now, sheet_status,
                )
                full_consultation = _append_consultation(_old_consult, _new_entry)
                update_data['상담 내용'] = full_consultation
            # 상담하기 누른 매니저 → L열(온라인 상담자) — 드롭다운 값과 매칭되는 한국 이름
            counselor = _slack_user_to_korean_name(client, user_id)
            if counselor:
                update_data['온라인 상담자'] = counselor
            # 재상담 신원 덮어쓰기 백업 (2026-07-31 L-03367) — 게이트를 통과해
            # 진행하더라도(오확인 포함) 원 리드를 복구할 수 있게 이전 스냅샷 보관.
            try:
                _old_for_backup = _find_lead_by_no(lead_no) or {}
                _idc_bk = _consult_identity_changed(_old_for_backup, name, contact)
                if _idc_bk.get('changed'):
                    _backup_consult_overwrite(lead_no, _old_for_backup, _idc_bk, user_id)
            except Exception as _bkexc:
                logger.warning(f"[SLACK/상담] 덮어쓰기 백업 실패 ({lead_no}): {_bkexc}")
            _res = update_lead(lead_no, update_data)
            if isinstance(_res, dict) and _res.get('success') is False:   # 실패를 예외 없이 돌려줌 (2026-10-28)
                raise RuntimeError(_res.get('message') or '리드 시트 저장 실패')
            _saved = True
        except Exception as exc:
            logger.error(f"[SLACK/상담] 시트 업데이트 실패 — 카드·방문 카드·List 그대로 ({lead_no}): {exc}",
                         exc_info=True)
            # 시트에 못 썼으면 카드·방문 카드·List 도 바꾸지 않고 멈춘다 — 스레드 자동 감지와 같은 정책.
            #   예전엔 카드만 '상담 완료'로 바뀌고 시트는 그대로라 캔버스·리마인드와 어긋났다(11-16 A2)
            try:
                from dashboard.utils.redis_client import get_redis_client
                get_redis_client().redis.delete(f'consult_submit_lock:{lead_no}')   # 바로 다시 누를 수 있게
            except Exception:
                pass
            try:
                if channel and user_id:
                    client.chat_postEphemeral(
                        channel=channel, user=user_id,
                        text=(f":warning: `{lead_no}` 상담 내용을 시트에 저장하지 못해 카드는 그대로 두었어요. "
                              "잠시 후 다시 제출해 주세요."))
            except Exception:
                pass
            return
        if _saved and _prev_status == '방문 예약' and not is_visit:
            try:
                _close_visit_card_for_status_change(
                    client, lead_no, sheet_status, _slack_user_to_initial(client, user_id) or '-')
            except Exception as _cexc:
                logger.warning(f"[SLACK/상담] 방문 카드 정리 실패 ({lead_no}): {_cexc}")

        # 슬랙 List webhook — 방문 예약 한정 (유선 상담/견적/드랍은 list 미등록)
        if is_visit:
            lead = _find_lead_by_no(lead_no) or {}
            _post_to_slack_list(
                client, lead,
                modal_fields={
                    'visit_date': visit_date_raw,
                    'visit_address': visit_address,
                    'consultation': consultation,
                    'estimate': '',
                },
                channel=channel, message_ts=message_ts,
                action='visit',
            )

    # ─────────────────────────────────────────────
    # 2) 신규 리드 케이스 (거래처/기타, 슬래시 진입) — 시트에 새 lead 등록
    # ─────────────────────────────────────────────
    elif category in ('거래처', '기타'):
        # 거래처 / 기타 — 신규 lead 아님 (기존 매니저 추가 공사 또는 현장 용건)
        # → 시트 등록 X, lead_no 발번 X
        # 방문 예약이면 슬랙 List만 등록 (다음날 일정 정리용)
        from dashboard.services.lead_helpers import normalize_phone
        contact = normalize_phone(contact) or contact or '-'
        if is_visit:
            synthetic_lead = {
                '리드 No': '',
                '상담 시간': datetime.now().strftime('%Y.%m.%d. %H:%M'),
                '플랫폼': category,
                '고객명': name or '-',
                '고객 연락처': contact,
                '이메일': email or '-',
                '방문 주소': visit_address or '-',
                '상담 내용': consultation or '-',
                '키워드': '-',
            }
            try:
                _post_to_slack_list(
                    client, synthetic_lead,
                    modal_fields={
                        'visit_date': visit_date_raw,
                        'visit_address': visit_address,
                        'consultation': consultation,
                        'estimate': '',
                    },
                    channel=channel, message_ts=message_ts, action='visit',
                )
            except Exception as exc:
                logger.error(f"[SLACK/상담] 거래처/기타 List 등록 실패: {exc}", exc_info=True)

    else:
        # 슬래시 진입의 예외 케이스 (visit_type='온라인'인데 lead_no 없음 등) — 옛 신규 lead 등록 흐름
        try:
            from dashboard.services.lead_sync import _append_leads_to_main
            from dashboard.services.lead_helpers import normalize_phone
            counselor = _slack_user_to_korean_name(client, user_id) or '-'
            now = datetime.now()
            new_lead = {
                '리드 No': '',
                '상담 시간': now.strftime('%Y.%m.%d. %H:%M'),
                '플랫폼': category,
                '상태': sheet_status,
                '방문 예정일': visit_date_for_sheet or '-',
                '고객 연락처': normalize_phone(contact) or contact or '-',
                '이메일': email or '-',
                '고객명': name or '-',
                '방문 주소': visit_address or '-',
                '문의 내용': '',                 # 슬래시 신규 등록 — 인입 원본 없음
                '상담 내용': consultation or '-', # 매니저 입력 (옛 피드백 자리)
                '키워드': '-',
                '온라인 상담자': counselor,
                '영업 담당자': '',
                '마지막 연락일': '',
                '_meta_consult_dt': now,
            }
            lead_nos = _append_leads_to_main([new_lead])
            lead_no = lead_nos[0] if lead_nos else ''
        except Exception as exc:
            logger.error(f"[SLACK/상담] 신규 lead 등록 실패: {exc}", exc_info=True)

    # ─────────────────────────────────────────────
    # 3a) #방문_일정 채널에 방문 케이스 메시지 발송 (방문 예약 시만)
    # ─────────────────────────────────────────────
    visit_notice_channel, visit_notice_ts = '', ''
    if is_visit:
        # 인입 lead의 플랫폼 (홈페이지/당근/카카오톡/전화) — 헤더에 부가 표시
        lead_platform = ''
        if lead_no:
            existing_lead = _find_lead_by_no(lead_no) or {}
            lead_platform = str(existing_lead.get('플랫폼', '')).strip()
        visit_notice_channel, visit_notice_ts = _post_visit_notice(
            client, lead_no=lead_no, category=category, user_id=user_id,
            visit_date=visit_date_raw, name=name, contact=contact,
            visit_address=visit_address, consultation=consultation,
            platform=lead_platform, addr_note=_visit_addr_note,
        )

    # ─────────────────────────────────────────────
    # 3b) 원본 카드 thread reply + ✅ reaction (인입 카드 케이스만)
    #     — 헤더만 다르고 본문은 #방문_일정 채널 양식과 동일 (혼동 방지)
    # ─────────────────────────────────────────────
    if message_ts:
        SEP = '--------------------------------------------'
        ini = _slack_user_to_initial(client, user_id) or '-'
        # 모든 라인을 `>` blockquote로 통일 — 복사 시 줄바꿈 보존
        reply_lines = [
            f">:white_check_mark: *상담 완료 - {status}* — `{lead_no}`",
            f">{SEP}",
            f">등록자 : {ini}",
        ]
        if is_visit and visit_date_raw:
            reply_lines.append(f">방문일 : {visit_date_raw}")
        if name:
            reply_lines.append(f">이름 / 상호 : {name}")
        if contact:
            reply_lines.append(f">연락처 : {contact}")
        if visit_address:
            reply_lines.append(f">방문 주소 : {visit_address}")
        if consultation:
            reply_lines.append(f">상담 내용 :")
            for raw in consultation[:500].split('\n'):
                wrapped = textwrap.fill(
                    raw, width=60, break_long_words=True, break_on_hyphens=False,
                ) or raw
                for ln in wrapped.split('\n'):
                    reply_lines.append(f">{ln}")
        reply_lines.append(f">{SEP}")
        reply_text = '\n'.join(reply_lines)
        # 같은 lead 재제출 시 옛 reply가 있으면 그 메시지를 chat.update로 갱신
        old_reply_ts = ''
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            reply_key = f"consult_reply:{lead_no}"
            cached = rc.get(reply_key)
            if cached:
                old_reply_ts = (
                    cached.decode() if isinstance(cached, bytes) else cached
                )
        except Exception as exc:
            logger.debug(f"[SLACK/상담] reply 캐시 조회 실패: {exc}")

        # 순서 — chat.update(회색 박스) → reaction → thread reply
        # 옛 공사현황 봇과 같은 순서 — slack UI가 reply count 표시 안 되는 케이스 회피
        # 1) 원본 카드 본문 회색 박스 변환 (부재중은 배지만 표시 + 원본 유지, 2026-07-17)
        original_text = metadata.get("original_text", "") if isinstance(metadata, dict) else ''
        _initial_for_card = _slack_user_to_initial(client, user_id) or '-'
        _now_for_card = datetime.now().strftime('%m.%d %H:%M')

        if original_text and status == '부재중':
            # 부재중 — 원본 카드 body 유지 (재시도 시 문의 내용·주소 참고 필수) +
            # 상단에 section 크기 배지. 재클릭 시 배지만 갈아끼우기 (시각·회차·사유 갱신).
            # (2026-07-23) context → section 승격, 사유 라인 포함.
            try:
                from dashboard.utils.redis_client import get_redis_client
                _rc = get_redis_client().redis
                _count_key = f'consult_missed_count:{lead_no}'
                _count = int(_rc.incr(_count_key) or 1)
                _rc.expire(_count_key, 60 * 60 * 24 * 90)
            except Exception:
                _count = 1

            # 부재중 사유 — 회차별(1차/2차) 표기 (2026-08-06 사용자 요청). K열 재상담
            # 이력에서 각 회차 content. 2회 이상이면 회차별, 1회면 단일 라인.
            # ⚠️ **부재중 회차만** 세고 표시한다 — 매니저가 완료↔부재중을 오갈 때 유선상담 등
            #   다른 상태 회차가 '부재중 N차'로 섞이고 '총 N회'와도 어긋나 보이던 문제 방지
            #   (2026-09-02 L-03874: 유선상담+부재중이 '총 1회 / 1·2차'로 어긋남).
            _entries = _parse_consultation_entries(full_consultation) if full_consultation else []
            _missed = [e for e in _entries if (e.get('status') or '').strip() == '부재중']
            _display_count = max(_count, len(_missed)) if _missed else _count
            _badge_lines = [
                '⠀',  # 봇 헤더와 배지 사이 여백 (다른 완료 카드와 동일)
                # 부재중은 원본 body 그대로 노출 (lead_no 이미 원본에 있음) → 배지에 lead_no 중복 X
                f':arrows_counterclockwise: *부재중* (총 *{_display_count}회*)',
                f'처리자 : {_initial_for_card}',
                f'처리 시간 : {_now_for_card}',
            ]
            if len(_missed) >= 2:
                for _i, _e in enumerate(_missed):
                    _c = (_e.get('content') or '').strip() or '-'
                    _badge_lines.append(f'상담 내용 ({_i + 1}차) : {_c[:200]}')
            else:
                _reason = ''
                if _missed:
                    _reason = (_missed[-1].get('content') or '').strip()
                elif _entries:
                    _reason = (_entries[-1].get('content') or '').strip()
                elif consultation:
                    _reason = consultation.strip()
                if _reason:
                    _badge_lines.append(f'상담 내용 : {_reason[:200]}')
            _badge_text = '\n'.join(_badge_lines)
            try:
                # 기존 카드 blocks fetch → 부재중 배지 전부 제거 후 최신 1개만 prepend.
                # (교체 판정을 '마지막 시도'로 하던 버그로 매번 삽입돼 배지가 쌓이던 것
                #  해소 + 이미 쌓인 카드 자가치유. L-03527 사고, 2026-08-06.)
                _rp = client.conversations_replies(channel=channel, ts=message_ts, limit=1, inclusive=True)
                _root = ((_rp.get('messages') or [{}])[0]) if _rp else {}
                _existing_blocks = [
                    b for b in (_root.get('blocks') or [])
                    if not _is_absent_badge_block(b)
                ]
                _badge_block = {
                    'type': 'section',
                    'text': {'type': 'mrkdwn', 'text': _badge_text},
                }
                _existing_blocks.insert(0, _badge_block)
                client.chat_update(
                    channel=channel, ts=message_ts,
                    text=_root.get('text', '') or '',
                    blocks=_existing_blocks,
                )
            except Exception as exc:
                logger.warning(f"[SLACK/상담] 부재중 배지 갱신 실패 ({lead_no}): {exc}")

        elif original_text:
            try:
                cancel_time = _now_for_card
                initial = _initial_for_card
                cleaned_lines = [ln.lstrip('>').lstrip() for ln in original_text.split('\n')]
                cleaned_lines = [ln.replace('*', '') for ln in cleaned_lines]
                clean_text = '\n'.join(cleaned_lines)
                clean_text = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', clean_text)
                # shortcode → unicode (:bell: → 🔔 등) — 코드 블록 안 이모지 렌더 (2026-07-22)
                try:
                    from dashboard.blueprints.slack_helpers import _normalize_shortcodes_to_unicode
                    clean_text = _normalize_shortcodes_to_unicode(clean_text)
                except Exception:
                    pass
                _hdr_lno = f"  `{lead_no}`" if lead_no else ""
                header_lines = [
                    "⠀",
                    f":white_check_mark: *상담 완료 - {status}*{_hdr_lno}",
                    f"처리자 : {initial}",
                    f"처리 시간 : {cancel_time}",
                ]
                # 재상담 이력 회차별 렌더 (2026-07-20) — full_consultation 은 위쪽에서
                # append 된 최종 값. 재상담(2회차 이상) 만 (n차) 라벨. 첫 상담(1개 회차)
                # 은 라벨 없이 그냥 '상담 내용 :' 으로 표시 (노이즈 방지).
                _entries = _parse_consultation_entries(full_consultation) if full_consultation else []
                if _entries and len(_entries) >= 2:
                    total = len(_entries)
                    for i, e in enumerate(_entries):
                        idx = i + 1
                        _c = e.get('content', '').strip() or '-'
                        _ini_tag = e.get('ini', '').strip()
                        # 마지막(최신) 회차는 이니셜 생략 (헤더 처리자와 동일)
                        if idx == total or not _ini_tag:
                            header_lines.append(f"상담 내용 ({idx}차) : {_c}")
                        else:
                            header_lines.append(f"상담 내용 ({idx}차) : {_c} ({_ini_tag})")
                elif _entries:
                    # 첫 상담 — 회차 라벨 없이 그냥 표시
                    header_lines.append(f"상담 내용 : {_entries[0].get('content','').strip() or '-'}")
                elif consultation:
                    header_lines.append(f"상담 내용 : {consultation}")
                # 방문 주소를 회색 원본(코드블록) 안에 반영 (2026-09-20 사용자 요청:
                #   헤더 아닌 원본 블록에). 당근/홈페이지는 인입 블록에 이미 주소가 있어
                #   원본/변환으로 갱신하고, 카카오톡/채널톡은 인입에 주소가 없어 상담 중
                #   받은 주소를 '문의 내용' 앞에 새 줄로 삽입. 방문예약·유선/견적/드랍 모두 적용.
                #   ※ clean_text 는 ``` 코드블록(평문) — 볼드·하이라이트 금지. 라인 접두 보존.
                # 연락처도 동일 — 상담 중 받은 연락처를 원본 블록의 '연락처' 라인에 반영
                #   (카카오톡 등 최초 접수 시 '-' → 유선상담으로 받은 실제 번호, 2026-09-14 L-04001).
                _new_ph = ''
                if contact:
                    from dashboard.services.lead_helpers import normalize_phone as _np_c
                    _new_ph = _np_c(contact) or contact
                clean_text = _apply_consult_to_original_block(
                    clean_text, visit_address,
                    bool(_visit_addr_note and _visit_addr_note.get('kind') == 'failed'),
                    _new_ph)
                new_text = '\n'.join(header_lines) + f"\n\n```\n{clean_text}\n```"
                new_blocks = [
                    {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
                ]
                # 재상담 버튼 — 회색 카드에서도 재편집 진입점 유지 (2026-07-17 사용자 요청).
                # 2026-07-20: button_consult (통합 상담 모달) 로 스위칭 — 상담 유형
                # 드롭다운(유선/방문/견적/드랍/부재중) + 이전 상담 이력 미리보기 포함.
                # 2026-11-06: 방문 예약도 붙임 — 방문을 마치면 방문 카드 버튼이 사라져, 한참 뒤
                #   다시 방문해 달라는 고객을 잡을 곳이 없었음. 방문 전 중복 예약은
                #   _consult_block_reason 이 막고 방문 카드 [정보 수정]으로 안내.
                if lead_no:
                    new_blocks.append({
                        'type': 'actions',
                        'elements': [{
                            'type': 'button',
                            'text': {'type': 'plain_text', 'text': '✏️ 재상담', 'emoji': True},
                            'value': lead_no,
                            'action_id': 'button_consult',
                        }],
                    })
                client.chat_update(
                    channel=channel, ts=message_ts, text=new_text, blocks=new_blocks,
                )
            except Exception as exc:
                logger.warning(f"[SLACK/상담] 카드 회색 처리 실패 ({lead_no}): {exc}")

        # 2) 원본 카드 ✅ reaction — "리드 처리 완료" (공통 헬퍼)
        _react_card_handled(client, channel, message_ts)

        # 3) thread reply 발송 (slack UI가 reply count 표시 갱신하도록 마지막에)
        # 2026-07-23 정책 개편: 방문 예약만 방문_일정 카드 permalink 링크 reply.
        # 유선 상담/견적/드랍/부재중은 원본 카드 회색 처리로 상태 확인·검색 가능하므로
        # thread reply skip (같은 lead 가 검색 결과에 중복 노출되는 노이즈 제거).
        if is_visit and visit_notice_channel and visit_notice_ts:
            try:
                perm = client.chat_getPermalink(
                    channel=visit_notice_channel, message_ts=visit_notice_ts,
                )
                permalink = (perm or {}).get('permalink', '')
            except Exception as exc:
                logger.debug(f"[SLACK/상담] 방문 카드 permalink 조회 실패 ({lead_no}): {exc}")
                permalink = ''
            ini = _slack_user_to_initial(client, user_id) or '-'
            if permalink:
                reply_text = (
                    f":white_check_mark: *방문 예약 등록* — `{lead_no}` by `{ini}`\n"
                    f":round_pushpin: <{permalink}|#방문_일정 카드에서 상세 보기>"
                )
            else:
                reply_text = (
                    f":white_check_mark: *방문 예약 등록* — `{lead_no}` by `{ini}`\n"
                    f"_(#방문_일정 채널에 카드 발송됨)_"
                )

            reply_sent = False
            if old_reply_ts:
                # 방문 카드 unfurl 재생성 위해 delete + repost.
                try:
                    client.chat_delete(channel=channel, ts=old_reply_ts)
                except Exception as exc:
                    logger.warning(
                        f"[SLACK/상담] 옛 reply 삭제 실패 — 새 reply 발송: {exc}"
                    )
            if not reply_sent:
                try:
                    resp = client.chat_postMessage(
                        channel=channel, thread_ts=message_ts, text=reply_text,
                    )
                    if resp and resp.get('ok') and resp.get('ts'):
                        try:
                            rc.set(reply_key, resp['ts'], ex=60 * 60 * 24 * 90)
                        except Exception:
                            pass
                except Exception as exc:
                    logger.error(f"[SLACK/상담] thread reply 실패: {exc}", exc_info=True)
        else:
            # 방문 예약이 아니면 thread reply skip. 옛 reply 가 남아있으면 정리.
            if old_reply_ts:
                try:
                    client.chat_delete(channel=channel, ts=old_reply_ts)
                    try:
                        rc.delete(reply_key)
                    except Exception:
                        pass
                except Exception as exc:
                    logger.debug(
                        f"[SLACK/상담] 옛 reply 정리 실패 ({lead_no}): {exc}"
                    )
    else:
        # 슬래시 진입 케이스 — ephemeral 확인 메시지
        try:
            client.chat_postEphemeral(
                channel=channel or user_id, user=user_id,
                text=f":white_check_mark: *{status}* 등록 완료 — `{lead_no}` (카테고리: {category})",
            )
        except Exception:
            pass


def _post_visit_notice(client, lead_no: str, category: str, user_id: str,
                       visit_date: str, name: str, contact: str,
                       visit_address: str, consultation: str,
                       user_name: str = '', platform: str = '',
                       addr_note: Optional[dict] = None) -> tuple:
    """#방문_일정 채널에 방문 케이스 알림 발송 (통합 모달 + 전화 모달 + 워크플로 공용).

    헤더 양식:
      - platform 있으면: ":bell: 새 방문 일정 — {category}({platform}) `lead_no`"
      - 없으면:          ":bell: 새 방문 일정 — {category}  `lead_no`"
    본문 첫 줄에 "등록자 : 이니셜" 표시.

    발송 봇: 별도 방문 일정 알림 봇(_visit_slack_app) 우선. 미설정 시 메인 봇 fallback.
    """
    visit_channel = os.getenv('SLACK_VISIT_CHANNEL', '').strip()
    if not visit_channel:
        return ('', '')

    # 카드가 다시 진행 중으로 뜨는 시점 = 새 방문 — 이전 방문 완료 표시 해제
    _clear_visit_completion(lead_no)

    # 방문 일정 봇 client 우선 사용 (액션 매칭을 위해 카드도 visit bot 명의로)
    if _visit_slack_handler is None:
        _init_visit_slack_app()
    if _visit_slack_app is not None:
        client = _visit_slack_app.client

    # 등록자 이니셜
    initial = _slack_user_to_initial(client, user_id) if user_id else _to_initial(user_name)

    # 카테고리(플랫폼) 표시
    # 소개 건은 '거래처 (소개)' 로 표시 (2026-07-15 사용자 요청 — 소개 = 거래처 하위)
    if category == '소개' or platform == '소개':
        category_display = '거래처 (소개)'
    elif platform and platform != category:
        category_display = f"{category} ({platform})"
    else:
        category_display = category

    # 본인 방문 필수 배지 (2026-07-17) — 리드 시트 O열 값 감지
    _self_visit_by = ''
    if lead_no:
        _lead_ctx = _find_lead_by_no(lead_no) or {}
        _o = str(_lead_ctx.get('본인 방문 여부') or '').strip()
        if '본인 방문 필수' in _o:
            # 카드 신청자 이름 = 온라인 상담자 (M열, 워크플로 시작자 기록)
            _requester = str(_lead_ctx.get('온라인 상담자') or '').strip().lstrip('@')
            _self_visit_by = _requester if _requester and _requester != '-' else '본인'

    # 재상담 append 형식이면 최신 회차 content 만 카드에 표시 (헤더 제거).
    # K열이 '[MM.DD HH:MM 이니셜 · status] 내용 ─── [...]' 로 누적되므로 헤더 노출 방지.
    _entries = _parse_consultation_entries(consultation) if consultation else []
    if _entries:
        consultation = _entries[-1].get('content', '') or consultation

    body_text, blocks = _build_visit_notice_blocks(
        lead_no=lead_no, category_display=category_display, initial=initial,
        visit_date=visit_date, name=name, contact=contact,
        visit_address=visit_address, consultation=consultation,
        self_visit_by=_self_visit_by, addr_note=addr_note,
    )
    # 재제출이면 기존 방문 카드 메시지를 chat.update — 중복 발송 방지
    redis_key = f"visit_notice_msg:{lead_no}" if lead_no else ''
    existing_ts = ''
    if redis_key:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            stored = rc.get(redis_key)
            if stored:
                stored = stored.decode('utf-8') if isinstance(stored, bytes) else stored
                if '|' in stored:
                    stored_channel, existing_ts = stored.split('|', 1)
                    if stored_channel != visit_channel:
                        existing_ts = ''
        except Exception as exc:
            logger.warning(f"[SLACK/방문] 기존 메시지 ts 조회 실패 ({lead_no}): {exc}")

    # 옛 카드가 이미 끝난 방문(완료·취소·종료 — [방문 완료] 버튼 없음)이면 새 카드로 (2026-11-16 점검 A14).
    #   예전엔 180일 안 재방문도 채널 위쪽 옛 카드를 고쳐 되살려 새 일정이 눈에 안 띄고 사진도 옛 스레드에 쌓였다.
    #   옛 카드는 지난 방문 기록으로 그대로 둔다. 진행 중 카드(일정 수정·재제출)는 예전처럼 그 카드를 고친다.
    if existing_ts:
        try:
            _rep_old = client.conversations_replies(channel=visit_channel, ts=existing_ts, limit=1, inclusive=True)
            _old = (_rep_old.get('messages') or [None])[0]
            if _old and not _blocks_have_action(_old.get('blocks'), 'visit_complete'):
                logger.info(f"[SLACK/방문] {lead_no} 옛 방문 카드는 끝난 방문 — 새 카드로 발송 (옛 ts={existing_ts})")
                existing_ts = ''
        except Exception as exc:
            logger.debug(f"[SLACK/방문] {lead_no} 옛 카드 확인 실패 — 예전처럼 고침: {exc}")

    if existing_ts:
        try:
            client.chat_update(
                channel=visit_channel, ts=existing_ts,
                text=body_text, blocks=blocks,
            )
            return (visit_channel, existing_ts)
        except Exception as exc:
            # 2026-07-17: message_not_found = 매니저가 슬랙에서 카드 message 자체를 삭제.
            # 이 경우 fallback 신규 발송은 오히려 노이즈 (매니저가 지운 걸 다시 발송하는 꼴).
            # Redis 매핑만 정리하고 return.
            _err_str = str(exc)
            if 'message_not_found' in _err_str:
                logger.info(
                    f"[SLACK/방문] 옛 카드 삭제 감지 ({lead_no}, ts={existing_ts}) → "
                    f"재발송 skip (매니저 의도 존중)"
                )
                try:
                    if redis_key:
                        rc.delete(redis_key)
                except Exception:
                    pass
                return ('', '')
            logger.warning(f"[SLACK/방문] chat.update 실패 ({lead_no}, ts={existing_ts}): {exc} — 신규 발송 fallback")

    try:
        resp = client.chat_postMessage(
            channel=visit_channel, text=body_text,
            blocks=blocks, unfurl_links=False,
        )
        ts = resp.get('ts', '') if resp else ''
        if redis_key and ts:
            try:
                from dashboard.utils.redis_client import get_redis_client
                rc = get_redis_client().redis
                rc.set(redis_key, f"{visit_channel}|{ts}", ex=60 * 60 * 24 * 180)  # 180일
            except Exception as exc:
                logger.warning(f"[SLACK/방문] ts 저장 실패 ({lead_no}): {exc}")
        # 주소 정규화 배지 있으면 등록자에게 ephemeral 발송 (신규 카드 한정).
        # chat.update 케이스는 이미 이전에 발송했으므로 중복 방지 위해 skip.
        if addr_note:
            _post_addr_note_ephemeral(
                client, visit_channel=visit_channel, lead_no=lead_no,
                user_id=user_id, user_name=user_name, addr_note=addr_note,
            )
        return (visit_channel, ts)
    except Exception as exc:
        logger.warning(f"[SLACK/방문] #방문_일정 발송 실패: {exc}")
        return ('', '')


def _post_addr_note_ephemeral(client, visit_channel: str, lead_no: str,
                               user_id: str, user_name: str,
                               addr_note: dict) -> None:
    """방문 카드 발송 직후 등록자에게 주소 정규화 결과 ephemeral 발송.

    거래처/기타/소개 워크플로 lead 전용 — 매니저가 raw 주소 붙여넣었을 때
    자동 정정된 결과 or 검증 실패 사실을 본인에게만 알려서 확인·재입력 유도.

    user_id 없으면 user_name → users.db email → users_lookupByEmail 로 조회.
    lookup 실패 or 채널·kind 미유효 시 조용히 skip.
    """
    if not addr_note or not isinstance(addr_note, dict):
        return
    if not visit_channel:
        return
    _kind = addr_note.get('kind', '')
    if _kind not in ('normalized', 'failed', 'note_only', 'estimated'):
        return
    # 리드 등록 창에서 이 주소를 이미 물었으면(후보 고름·'적은 대로') 확인 메시지는 건너뛴다(12-03).
    #   시/구가 바뀌는 정정은 오방문 위험이라 그대로 보내고, 옮긴 특이사항 안내는 남긴다.
    if (_kind in ('normalized', 'failed', 'estimated')
            and not (_kind == 'normalized' and addr_note.get('region_warn'))):
        try:
            from dashboard.services.lead_entry import take_addr_asked
            if take_addr_asked(addr_note.get('original') or ''):
                logger.info(f'[SLACK/방문] {lead_no} 주소 확인 메시지 건너뜀 — 등록 창에서 이미 물음')
                if not (addr_note.get('moved_notes') or '').strip():
                    return
                _kind = 'note_only'
        except Exception as exc:
            logger.warning(f'[SLACK/방문] 주소 물음 표시 확인 실패 — 메시지 보냄 ({lead_no}): {exc}')

    # 등록자 slack user_id 확보
    target_uid = (user_id or '').strip()
    if not target_uid and user_name:
        try:
            from dashboard.utils.user_database import UserDatabase
            db = UserDatabase()
            email = ''
            for u in db.get_all_users():
                if (u.get('name') or '').strip() == user_name.strip():
                    email = (u.get('email') or '').strip()
                    break
            if email:
                u_resp = client.users_lookupByEmail(email=email)
                target_uid = ((u_resp.get('user') or {}) if u_resp else {}).get('id', '')
        except Exception as exc:
            logger.warning(
                f'[SLACK/방문] ephemeral 대상 lookup 실패 '
                f'({lead_no}, name={user_name}): {exc}'
            )
            return
    if not target_uid:
        return

    _orig = (addr_note.get('original') or '').strip()
    _norm = (addr_note.get('normalized') or '').strip()
    _moved = (addr_note.get('moved_notes') or '').strip()
    if _kind == 'normalized':
        _region_warn = bool(addr_note.get('region_warn'))
        _head = (
            f":rotating_light: 방금 등록한 `{lead_no}` 방문 주소가 "
            f"카카오 API 로 정정되며 *시/구가 바뀌었어요*. 오방문 위험이 있어 "
            f"확인 부탁드려요.\n\n"
            if _region_warn else
            f":mag: 방금 등록한 `{lead_no}` 방문 주소가 "
            f"카카오 API 로 자동 정정됐어요.\n\n"
        )
        text = (
            f"{_head}"
            f"  원본: {_orig}\n"
            f"  정정: {_norm}\n\n"
            "정정된 주소가 맞는지 위 카드에서 확인 부탁드려요.\n"
            "잘못 매핑됐다면 [✏️ 정보 수정] 으로 다시 입력해주세요."
        )
        # 주소에 특이사항이 함께 있어 상담으로 옮긴 경우 안내 + 습관 유도
        #   (2026-08-06: 정정+노트 동시 케이스도 note_only 와 동일 안내, 사용자 요청)
        if _moved:
            text += (
                f"\n\n:memo: 주소에 함께 있던 특이사항은 상담 내용으로 옮겼어요.\n"
                f"  옮긴 내용: {_moved}\n"
                "*다음부터는 방문 주소 필드에는 주소만* 넣어주세요 — "
                "특이사항은 상담 내용 필드에 넣어주시면 정확해요."
            )
    elif _kind == 'failed':
        text = (
            f":warning: 방금 등록한 `{lead_no}` 방문 주소를 "
            f"카카오 API 가 인식하지 못했어요.\n"
            "위 카드에서 [✏️ 정보 수정] 으로 정확한 주소를 다시 입력해주세요.\n\n"
            f"  입력값: {_orig}"
        )
    elif _kind == 'estimated':
        text = (
            f":mag: 방금 등록한 `{lead_no}` 방문 주소(지번)를 "
            f"카카오 API 로 도로명 주소로 변환했어요 (*[추정]* — 근처 상호 기반).\n\n"
            f"  원본: {_orig}\n"
            f"  변환: {_norm}\n\n"
            "변환된 도로명이 맞는지 위 카드에서 확인 부탁드려요.\n"
            "다르면 [✏️ 정보 수정] 으로 다시 입력해주세요."
        )
    else:  # note_only
        text = (
            f":memo: 방금 등록한 `{lead_no}` 방문 주소에 특이사항이 함께 있어 "
            f"자동으로 상담 내용으로 옮겼어요.\n\n"
            f"  옮긴 내용: {_moved}\n\n"
            "*다음부터는 방문 주소 필드에는 주소만*, "
            "특이사항(방문 전 연락 요망 등) 은 상담 내용 필드에 넣어주세요.\n"
            "카카오 주소 정규화가 어긋날 수 있어 원문에 넣어주시는 게 정확해요."
        )

    # 정규화·실패 알림 발송 시 특이사항 이동도 있으면 뒷부분에 안내 append
    if _kind in ('normalized', 'failed', 'estimated') and _moved:
        text += (
            f"\n\n:memo: 참고 — 방문 주소에 함께 있던 특이사항 "
            f"`{_moved}` 은 상담 내용으로 옮겨두었어요.\n"
            "*다음부터는 특이사항은 상담 내용 필드에 넣어주세요.*"
        )
    try:
        client.chat_postEphemeral(
            channel=visit_channel, user=target_uid, text=text,
        )
    except Exception as exc:
        logger.warning(
            f'[SLACK/방문] 주소 정정 ephemeral 발송 실패 ({lead_no}): {exc}'
        )


_WORD_JOINER = '⁠'  # Slack mrkdwn word-boundary 우회용 (폭 0, 복사·검색 무시)


def _wrap_diff_chunk(chunk: str, prev_ch: str, next_ch: str, marker: str) -> str:
    """diff 청크에 mrkdwn marker(*, `) 감싸기.

    - 청크 안쪽 leading/trailing 공백은 마크 밖으로 (`*text *` 형태 회피 — Slack이 리터럴로 렌더).
    - 한글/영문/숫자가 marker 에 딱 붙으면 Slack이 리터럴로 렌더하므로 Word Joiner 삽입.
    - 순수 공백 청크는 raw 반환.
    """
    lead = ''
    while chunk and chunk[0] in ' \t':
        lead += chunk[0]
        chunk = chunk[1:]
    trail = ''
    while chunk and chunk[-1] in ' \t':
        trail = chunk[-1] + trail
        chunk = chunk[:-1]
    if not chunk:
        return lead + trail
    left = _WORD_JOINER if prev_ch and prev_ch.isalnum() else ''
    right = _WORD_JOINER if next_ch and next_ch.isalnum() else ''
    return f'{lead}{left}{marker}{chunk}{marker}{right}{trail}'


def _highlight_addr_diff(original: str, converted: str) -> tuple:
    """원본↔변환 diff 청크를 길이별 스타일로 감싼 (orig, conv) 튜플 반환.

    - 모든 diff 청크(1자 포함)                 : 볼드(*chunk*)

    2026-08-06 통일: 기존엔 1자 차이(벨↔밸)만 홑따옴표('chunk'), 2자↑만 볼드로
    분기했으나 표기 통일성 위해 1자도 볼드로 일원화 (사용자 요청). 청크가
    한글/영문/숫자 사이에 낀 경우 Word Joiner 로 mrkdwn word boundary 확보.

    주의: blockquote(>) 컨텍스트 전용. 회색 코드블록(```) 안에선 mrkdwn 리터럴이라 사용 X.
    """
    if not original or not converted or original == converted:
        return original, converted
    from difflib import SequenceMatcher
    sm = SequenceMatcher(None, original, converted, autojunk=False)
    opcodes = sm.get_opcodes()
    # 공백/문장부호만 있는 diff 청크는 equal 로 취급 (하이라이트 스킵).
    # insert('' vs ' ') / delete(' ' vs '') 도 순수 공백이면 skip (2026-07-23 ETC-678632)
    def _is_noise(chunk: str) -> bool:
        # 빈 문자열도 noise (insert/delete 짝의 반대편 처리)
        return not re.search(r'[가-힣A-Za-z0-9]', chunk)
    meaningful_chunks = [(t, i1, i2, j1, j2) for t, i1, i2, j1, j2 in opcodes
                        if t != 'equal' and not (_is_noise(original[i1:i2]) and _is_noise(converted[j1:j2]))]
    # 청크가 너무 많으면 (오탈자 여러 곳 + 공백 정정) 하이라이트 자체가 노이즈 →
    # 두 줄 대조만으로도 원본↔변환 쉽게 대조 가능하므로 하이라이트 스킵.
    if len(meaningful_chunks) > 4:
        return original, converted

    orig_parts = []
    conv_parts = []
    for tag, i1, i2, j1, j2 in opcodes:
        o = original[i1:i2]
        n = converted[j1:j2]
        if tag == 'equal' or (_is_noise(o) and _is_noise(n)):
            orig_parts.append(o)
            conv_parts.append(n)
            continue
        marker = '*'
        if o:
            prev_ch = original[i1 - 1] if i1 > 0 else ''
            next_ch = original[i2] if i2 < len(original) else ''
            orig_parts.append(_wrap_diff_chunk(o, prev_ch, next_ch, marker))
        if n:
            prev_ch = converted[j1 - 1] if j1 > 0 else ''
            next_ch = converted[j2] if j2 < len(converted) else ''
            conv_parts.append(_wrap_diff_chunk(n, prev_ch, next_ch, marker))
    return ''.join(orig_parts), ''.join(conv_parts)


# 방문 예약 + 본인 방문 필수로 등록하면 상담 내용 앞에 붙여 저장하는 꼬리표
#   ':man-raising-hand: 본인 방문 필수(YG) — 내용' (옛 글은 ':raising_hand:', 시트에선 유니코드 🙋‍♂️/🙋 일 수 있음)
_SELF_VISIT_PREFIX_RE = re.compile(
    r'^\s*(?::man-raising-hand:|:raising_hand:|\U0001F64B️?(?:‍♂️?)?)'
    r'[ \t]*본인 방문 필수[ \t]*(?:\((?P<ini>[^()\n]*)\))?'
    r'[ \t]*(?:(?:—|–|-(?=\s))[ \t]*)?'
)


def _strip_self_visit_prefix_for_card(consultation: str, initial: str) -> str:
    """카드 표시용 — 상담 내용 맨 앞 '🙋‍♂️ 본인 방문 필수(이니셜) — ' 꼬리표를 뗀다 (2026-12-03 부장님).

    등록자 줄에 '(🙋‍♂️ 본인 방문 필수)' 가 이미 붙는 카드에서만 부른다(중복 표시 제거).
    시트·캔버스·List 에 저장되는 글은 그대로 — 이 함수는 카드 글에만 쓴다.
    꼬리표의 이니셜이 카드 등록자와 다르면(누가 가야 하는지가 꼬리표에만 있음) 떼지 않는다.
    꼴이 안 맞으면 원문 그대로 돌려준다."""
    text = consultation or ''
    m = _SELF_VISIT_PREFIX_RE.match(text)
    if not m:
        return text
    ini = (m.group('ini') or '').strip()
    if ini and ini not in ('-', '본인') and ini.casefold() != (initial or '').strip().casefold():
        return text
    return text[m.end():].lstrip()


def _build_visit_notice_blocks(lead_no: str, category_display: str, initial: str,
                                visit_date: str, name: str, contact: str,
                                visit_address: str, consultation: str,
                                self_visit_by: str = '',
                                addr_note: Optional[dict] = None) -> tuple:
    """방문 일정 카드 양식 빌더 — (text, blocks) 반환.

    [✏️ 방문일 수정] + [🗑️ 방문 취소] 액션 버튼 포함. 카드 발송/복원 양쪽에서 재사용.

    self_visit_by (2026-07-17): 값 있으면 헤더 아래 '🙋 본인 방문 필수 (name)' 배지.
    addr_note (2026-07-20): 거래처/기타/소개 워크플로 lead 의 주소 정규화 배지.
      {'kind': 'normalized', 'original': ..., 'normalized': ...} → 자동 정정 표시
      {'kind': 'failed',     'original': ..., 'normalized': ''}  → 확인 실패 안내
      사업자등록증 배지와 동일 패턴 — 본문 구분선 바깥 하단 컨텍스트 라인.
    """
    SEP = '--------------------------------------------'
    # lead_no 없으면 (거래처/기타) 헤더에 표시 안 함
    header_suffix = f"  `{lead_no}`" if lead_no else ''
    # 등록자 라인 — 본인 방문 필수 시 인라인 배지 (2026-07-17)
    _register_line = f">등록자 : {initial or '-'}"
    if self_visit_by:
        _register_line += ' (:man-raising-hand: *본인 방문 필수*)'
    # 방문 주소 렌더 — 온라인 lead 카드와 동일 스타일로 통일 (2026-07-22)
    # addr_note 로 정규화 결과 판별:
    #   normalized + 원본 != 변환 → 원본/변환 두 줄
    #   failed → 방문 주소 + [주소 확인 필요] 배지
    #   그 외 (배지 없음) → 방문 주소 한 줄
    from dashboard.services.lead_helpers import is_blank_address, ADDRESS_MISSING_LABEL
    _addr_lines = []
    if is_blank_address(visit_address):
        # 주소 미입력이면 배지/원본·변환 비교 없이 단일 안내 (2026-07-27)
        _addr_lines.append(f">방문 주소 : {ADDRESS_MISSING_LABEL}")
    elif addr_note and isinstance(addr_note, dict):
        _kind = addr_note.get('kind', '')
        _orig = (addr_note.get('original') or '').strip()
        # 원본/변환 비교는 공백 정규화 후 값으로 (2026-08-14 L-03696): raw 문자열은
        #   같은데 공백 등 미세차만 있어도 '원본 != 변환' 으로 판정돼, 실제 변환이 없는데도
        #   원본/변환 두 줄이 떠 '자동 변환된 것' 처럼 오해되던 이슈. 정규화 후 동일하면
        #   아래 분기 모두 skip → 하단 단일 '방문 주소' 한 줄로 렌더.
        # 개행 → 공백 정규화 (2026-07-24 L-03361): 원본/변환 안 개행이 남으면
        # blockquote 다음 줄이 인용 밖으로 삐져나와 잘못 렌더됨.
        _orig_norm = re.sub(r'\s+', ' ', _orig).strip()
        _conv_norm = re.sub(r'\s+', ' ', (visit_address or '').strip())
        if (_kind in ('normalized', 'note_only')
                and _orig_norm and _orig_norm != _conv_norm):
            # note_only 포함 (2026-08-04): 정규화 없이 노트만 이동돼도 원본(노트 포함)/변환
            # 두 줄로 히스토리 보존 (원본 최대 유지 요청). 정규화 케이스와 동일 렌더.
            _orig_hl, _conv_hl = _highlight_addr_diff(_orig_norm, _conv_norm)
            _addr_lines.append(f">*원본 주소* : {_orig_hl}")
            _addr_lines.append(f">*변환 주소* : {_conv_hl}")
            # 시/구 변경 경고 (2026-08-06 L-03659): 여러 도시 공유 도로명 오매칭 방어
            if addr_note.get('region_warn'):
                _addr_lines.append(
                    ">:rotating_light: *[시/구가 바뀜 — 오방문 주의, 주소 확인 요망]*"
                )
        elif (_kind == 'estimated'
                and _orig_norm and _orig_norm != _conv_norm):
            # 지번→keyword 도로명 구제 (L-03673): 원본(지번)/변환(도로명) 2줄 +
            #   변환줄 [추정] 배지. 근처 상호 기반이라 verified 아님 → 매니저 재확인.
            _orig_hl, _conv_hl = _highlight_addr_diff(_orig_norm, _conv_norm)
            _addr_lines.append(f">*원본 주소* : {_orig_hl}")
            _addr_lines.append(f">*변환 주소* : {_conv_hl}  :warning: *[추정]*")
        elif _kind == 'failed':
            _va_norm = re.sub(r'\s+', ' ', visit_address or '-').strip()
            _addr_lines.append(
                f">방문 주소 : {_va_norm}  :warning: *[주소 확인 필요]*"
            )
    if not _addr_lines:
        _va_norm = re.sub(r'\s+', ' ', visit_address or '-').strip()
        _addr_lines.append(f">방문 주소 : {_va_norm}")
    lines = [
        "⠀",
        f">:bell: *새 방문 일정* — {category_display}{header_suffix}",
        f">{SEP}",
        _register_line,
        f">방문일 : {visit_date or '-'}",
        f">이름 / 상호 : {name or '-'}",
        f">연락처 : {contact or '-'}",
        *_addr_lines,
    ]
    if consultation:
        # 재상담 이력 있으면 최신 회차 content 만 표시 (2026-07-22 L-03295 사고)
        # K열 append 형식 `[MM.DD HH:MM 이니셜 · 상태] content ─── [...]` 그대로 렌더되던 이슈.
        try:
            _entries = _parse_consultation_entries(consultation)
            if _entries:
                consultation = (_entries[-1].get('content') or '').strip() or consultation
        except Exception:
            pass
        # 등록자 줄에 본인 방문 필수가 붙으면 상담 내용 앞 같은 꼬리표는 표시에서만 뗌 (2026-12-03 부장님)
        if self_visit_by:
            consultation = _strip_self_visit_prefix_for_card(consultation, initial)
    if consultation:
        lines.append(f">상담 내용 :")
        for raw in consultation[:500].split('\n'):
            wrapped = textwrap.fill(
                raw, width=60, break_long_words=True, break_on_hyphens=False,
            ) or raw
            for ln in wrapped.split('\n'):
                lines.append(f">{ln}")
    lines.append(f">{SEP}")
    # 하단 주소 정규화 배지 제거 (2026-07-22): 본문 상단 "원본/변환" 두 줄로 통합
    # → 하단 :mag: 이모지가 오히려 시선 끌어 본문 놓치는 이슈 해소.
    body_text = '\n'.join(lines)
    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": body_text}},
        {
            "type": "actions",
            "elements": [
                {
                    "type": "button",
                    "text": {"type": "plain_text", "text": "✏️ 정보 수정", "emoji": True},
                    "value": lead_no,
                    "action_id": "visit_edit_info",
                },
                {
                    "type": "button",
                    "text": {"type": "plain_text", "text": "✅ 방문 완료", "emoji": True},
                    "style": "primary",
                    "value": lead_no,
                    "action_id": "visit_complete",
                    "confirm": {
                        "title": {"type": "plain_text", "text": "방문 완료 처리"},
                        "text": {"type": "plain_text",
                                 "text": "이 방문을 완료 처리하시겠어요?\n(슬랙 리스트에서 삭제돼요)"},
                        "confirm": {"type": "plain_text", "text": "완료 확정"},
                        "deny": {"type": "plain_text", "text": "취소"},
                    },
                },
                {
                    "type": "button",
                    "text": {"type": "plain_text", "text": "🗑️ 방문 취소", "emoji": True},
                    "style": "danger",
                    "value": lead_no,
                    "action_id": "visit_cancel",
                    # 2026-07-19: confirm 팝업 대신 사유 입력 모달로 대체.
                    # 하루~일주일 미루기는 [정보 수정] 으로, 한 달 이상·완전 취소는 이 버튼.
                },
            ],
        },
        {"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]},
    ]
    return body_text, blocks


def _trigger_visit_list_webhook(env_key: str, lead_no: str, channel: str,
                                  message_ts: str, new_visit_date: str = '') -> None:
    """슬랙 워크플로우 webhook 호출 — list 행 삭제/업데이트.

    env_key: SLACK_VISIT_CANCEL_WEBHOOK_URL 또는 SLACK_VISIT_MODIFY_WEBHOOK_URL
    new_visit_date: 날짜 수정 시 새 날짜 (ISO YYYY-MM-DD). 빈값이면 payload 미포함.
    """
    url = os.getenv(env_key, '').strip()
    if not url:
        logger.debug(f"[SLACK/방문 list] {env_key} 미설정 — 호출 스킵")
        return

    lead = _find_lead_by_no(lead_no) or {}

    # 날짜 유실 방어 (2026-07-30): MODIFY/RESTORE 워크플로는 new_visit_date 로 List
    #   방문 예정일 셀을 세팅한다. 호출자가 빈 값으로 부르면 그 셀이 지워지는 사고
    #   (소급 스크립트가 new_visit_date 없이 MODIFY 호출 → 날짜 4건 유실). 안 넘겼으면
    #   시트의 현재 방문 예정일로 채워 유실 방지. CANCEL/COMPLETE 는 행 삭제라 무영향.
    if not new_visit_date:
        _cur_vd = str(lead.get('방문 예정일', '') or '').strip().lstrip("'")
        if _cur_vd:
            new_visit_date = _cur_vd

    # 메시지 permalink
    message_link = ''
    if channel and message_ts:
        try:
            link_client = (_visit_slack_app.client if _visit_slack_app
                           else _slack_app.client)
            resp = link_client.chat_getPermalink(
                channel=channel, message_ts=message_ts,
            )
            if resp and resp.get('ok'):
                message_link = resp.get('permalink', '')
        except Exception:
            pass

    def _strip_escape(s: str) -> str:
        s = (s or '').strip()
        return s[1:] if s.startswith("'") else s

    # visit_type — 리스트 드롭다운(온라인/거래처/기타) 매핑
    # 플랫폼(홈페이지/카카오톡/당근/…) 값 그대로 보내면 드롭다운 매칭 실패 → 빈값(`-`) 저장됨
    _lead_platform = str(lead.get('플랫폼', '') or '').strip()
    if _lead_platform in ('거래처', '소개'):
        _visit_type_category = '거래처'
    elif _lead_platform == '기타':
        _visit_type_category = '기타'
    else:
        _visit_type_category = '온라인'
    # 방문 예정일 분리 — start/end ISO 변수도 함께 전달
    _vd_raw = str(lead.get('방문 예정일', '') or '').strip()
    _vd_start, _vd_end = _split_visit_date_range(_vd_raw)
    payload = {
        'lead_no': lead_no or '-',
        'platform': _lead_platform or '-',
        'visit_type': _visit_type_category,
        'email': str(lead.get('이메일', '') or '').strip(),
        'details': '',
        'contact': str(lead.get('고객 연락처', '') or '').strip(),
        'message_link': message_link,
        'payload': lead_no,
        # 2026-07-30 L-03421: K열 재상담 헤더(`[MM.DD HH:MM 이니셜 · 상태]`)가 List
        #   상담 컬럼에 그대로 노출되던 이슈. _post_to_slack_list(8507)는 이미 stripper
        #   경유하나 이 방문 수정/취소/완료 경로는 raw 전송 → 최신 회차 content 만 전달.
        'consultation': _extract_latest_consult_content(str(lead.get('상담 내용', '') or '').strip()),
        'estimate_request': '',
        'visit_date': _strip_escape(str(lead.get('방문 예정일', '') or '')),
        'visit_date_start': _vd_start or '-',
        'visit_date_end': _vd_end or '-',
        'device': str(lead.get('키워드', '') or '').strip(),
        'visit_address': str(lead.get('방문 주소', '') or '').strip(),
        'name': str(lead.get('고객명', '') or '').strip(),
        'inquiry_time': str(lead.get('상담 시간', '') or '').strip(),
        'location': '',
    }
    if new_visit_date:
        payload['new_visit_date'] = new_visit_date

    # 행을 연락처로 찾는 워크플로 — 호출 전 연락처 맞춤, 행이 없으면 호출 생략(오류 DM 방지)
    if env_key in _VLIST_MATCH_WEBHOOKS and _vlist_sync_row_contact(lead_no, payload['contact']) is False:
        logger.info(f"[SLACK/방문 list] {lead_no} List 에 행 없음 — {env_key} 생략 (이미 정리됨·중복 호출)")
        url = ''

    if url:
        try:
            data = json.dumps(payload, ensure_ascii=False).encode('utf-8')
            req = urllib.request.Request(
                url, data=data,
                headers={'Content-Type': 'application/json; charset=utf-8'},
            )
            with urllib.request.urlopen(req, timeout=5) as r:
                r.read()
            logger.info(f"[SLACK/방문 list] {env_key} 호출 완료 ({lead_no})")
        except Exception as exc:
            logger.warning(f"[SLACK/방문 list] {env_key} 호출 실패 ({lead_no}): {exc}")

    # 방문 캔버스 rebuild — 정보 수정 (MODIFY) / 완료 (COMPLETE) / 취소 (CANCEL)
    # 어느 경로든 시트 상태·방문일이 바뀔 수 있어 캔버스 반영 필요 (2026-07-16).
    try:
        from dashboard.services.visit_canvas_sync import rebuild_canvas_async
        rebuild_canvas_async()
    except Exception as _vc_exc:
        logger.debug(f"[SLACK/방문 list] 캔버스 rebuild trigger 실패: {_vc_exc}")


def _process_visit_date_modify(client, body, view) -> None:
    """[📅 방문일 수정] 모달 제출 처리 — 시트 update + 메시지 chat.update.

    시작일 + (선택) 종료일 지원 — 범위 양식 (2026-07-01~03 등) 자동 조립.
    """
    metadata = json.loads(view.get("private_metadata") or "{}")
    lead_no = metadata.get("lead_no", "")
    channel = metadata.get("channel", "")
    message_ts = metadata.get("message_ts", "")
    state = view["state"]["values"]
    new_start = _v(state, "visit_date") or ''
    new_end = _v(state, "visit_date_end") or ''
    if not lead_no or not new_start:
        return
    # 범위 양식으로 조립 — end 없거나 start와 같으면 단일
    new_date_display = _format_visit_date_range(new_start, new_end)

    # 방문일 변경 감지용 — old 값 캡처 (2026-07-19)
    old_lead = _find_lead_by_no(lead_no) or {}
    old_visit_date = str(old_lead.get('방문 예정일') or '').strip().lstrip("'")

    # 1) 시트 update — escape prefix로 시리얼 변환 차단.
    # ETC- 는 Redis metadata 만 갱신 (시트에 없음).
    try:
        sheet_value = new_date_display  # E열 셀 서식 '@ 텍스트' 라 escape 불필요
        _update_lead_dispatch(lead_no, {'방문 예정일': sheet_value})
    except Exception as exc:
        logger.error(f"[SLACK/방문수정] 시트 update 실패 ({lead_no}): {exc}", exc_info=True)
        return

    # 1-2) 슬랙 List 동기화 워크플로우 — 날짜 셀 갱신 (범위/단일 통합)
    _trigger_visit_list_webhook(
        'SLACK_VISIT_MODIFY_WEBHOOK_URL', lead_no, channel, message_ts,
        new_visit_date=new_date_display,
    )

    # 2) 메시지 chat.update — 시트 lead 정보로 카드 재구성
    # conversations.history는 visit bot에 권한 없으므로 사용 X
    try:
        lead = _find_lead_by_no(lead_no) or {}
        platform = str(lead.get('플랫폼', '')).strip()
        # 거래처/기타는 그 자체 표시, 그 외(전화/홈페이지/당근/카카오톡 등)는 '온라인 (플랫폼)'
        if platform in ('거래처', '기타'):
            category = platform
            category_display = category
        else:
            category = '온라인'
            category_display = f"{category} ({platform})" if platform else category

        user_id = body["user"]["id"]
        initial = _slack_user_to_initial(client, user_id) or '-'
        body_text, blocks = _build_visit_notice_blocks(
            lead_no=lead_no, category_display=category_display, initial=initial,
            visit_date=new_date_display,
            name=str(lead.get('고객명', '') or '').strip(),
            contact=str(lead.get('고객 연락처', '') or '').strip(),
            visit_address=str(lead.get('방문 주소', '') or '').strip(),
            consultation=str(lead.get('상담 내용', '') or '').strip(),
        )
        client.chat_update(
            channel=channel, ts=message_ts, text=body_text, blocks=blocks,
        )
    except Exception as exc:
        logger.error(f"[SLACK/방문수정] 메시지 update 실패 ({lead_no}): {exc}",
                     exc_info=True)

    # 방문일 변경 → dm_sent flag 있는 lead 만 담당자에게 알림 (2026-07-19)
    if old_visit_date and new_date_display and old_visit_date != new_date_display:
        try:
            from dashboard.services.visit_assignment_sync import send_visit_change_notification
            threading.Thread(
                target=send_visit_change_notification,
                args=(lead_no, old_visit_date, new_date_display, ''),
                daemon=True,
            ).start()
        except Exception as exc:
            logger.warning(f"[SLACK/방문수정] 변경 알림 예약 실패 ({lead_no}): {exc}")


# ─────────────────────────────────────────────────────────────
# [✏️ 정보 수정] 확장 모달 (2026-07-15) — 유형/일정/이름/연락처/주소/상담
# ─────────────────────────────────────────────────────────────
# ETC- pseudo-lead 는 Redis metadata, 정규 리드는 시트 셀 update.
# 유형 변경 시 ETC↔정규 전환은 별도 커밋(3~4)에서 추가. 이 커밋은
# "유형 동일" case 만 처리 (필드만 update).
_VISIT_PLATFORM_OPTIONS = ['거래처', '소개', '기타']
# 온라인 리드 플랫폼 — 편집 modal 에서 유형 dropdown 을 렌더링하지 않음
# (platform 은 원본 유입 소스로 고정. 매니저가 임의로 바꾸면 안 됨)
_ONLINE_LEAD_PLATFORMS = ('당근', '홈페이지', '카카오톡', '전화')


def _open_visit_edit_modal(client, lead_no: str, channel: str,
                            message_ts: str, trigger_id: str) -> None:
    """정보 수정 모달 open — 기존 값 pre-fill.

    온라인 리드(당근/홈페이지/카카오톡/전화) 는 유형 dropdown 을 숨긴다.
    - 원본 platform 은 metadata 에 그대로 저장 → submit 시 유지
    - dropdown 은 거래처/소개/기타 슬래시 진입 case 에서만 표시
    """
    # placeholder(입력 없음) 즉시 오픈 → trigger_id 3초 안전. _find_lead_by_no →
    #   load_leads_data(전체 리드 시트 로드)가 캐시 미스 시 무거워 views.open 앞에서 하면
    #   만료(expired_trigger_id). input 은 update 시 처음 생겨 pre-fill(initial_value) 정상 적용.
    try:
        _resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal", "callback_id": "submit_visit_edit",
            "title": {"type": "plain_text", "text": "정보 수정"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                       "text": ":hourglass_flowing_sand: 리드 정보 불러오는 중..."}}],
        })
    except Exception as exc:
        logger.warning(f'[SLACK/방문봇] 정보수정 placeholder 오픈 실패 ({lead_no}): {exc}')
        return
    view_id = ((_resp or {}).get('view') or {}).get('id', '')
    if not view_id:
        return

    lead = _find_lead_by_no(lead_no)
    if lead is None:
        # 빈 칸으로 열리면 저장 시 기존 정보가 지워진다 → 저장 버튼 없는 안내로 교체
        try:
            client.views_update(view_id=view_id, view={
                "type": "modal", "callback_id": "submit_visit_edit",
                "title": {"type": "plain_text", "text": "정보 수정"},
                "close": {"type": "plain_text", "text": "닫기"},
                "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                           "text": (f":warning: `{lead_no}` 리드 정보를 불러오지 못했어요.\n"
                                    "잠시 뒤 [정보 수정]을 다시 눌러 주세요.")}}],
            })
        except Exception as exc:
            logger.warning(f'[SLACK/방문봇] 정보수정 조회실패 안내 실패 ({lead_no}): {exc}')
        return
    raw_platform = str(lead.get('플랫폼', '') or '').strip()
    is_online_lead = raw_platform in _ONLINE_LEAD_PLATFORMS
    # 온라인 리드는 dropdown 렌더 skip → cur_platform 은 metadata 저장용 원본
    # 거래처/소개/기타가 아니면서 온라인 리드도 아닌 예외 case 만 '거래처' fallback
    if is_online_lead:
        cur_platform = raw_platform
    elif raw_platform in _VISIT_PLATFORM_OPTIONS:
        cur_platform = raw_platform
    else:
        cur_platform = '거래처'

    # 방문 예정일 시작/종료 분리
    cur_visit_date = str(lead.get('방문 예정일', '') or '').strip()
    if cur_visit_date.startswith("'"):
        cur_visit_date = cur_visit_date[1:]
    cur_start, cur_end = _split_visit_date_range(cur_visit_date)

    cur_name = str(lead.get('고객명', '') or '').strip()
    cur_phone = str(lead.get('고객 연락처', '') or '').strip()
    cur_address = str(lead.get('방문 주소', '') or '').strip()
    cur_consultation = (
        str(lead.get('상담 내용', '') or '').strip() or
        str(lead.get('문의 내용', '') or '').strip()
    )
    if cur_consultation == '-':
        cur_consultation = ''
    # 2026-07-24: 재상담 헤더 (`[MM.DD HH:MM 이니셜 · 상태]`) 포함된 값이 모달
    # initial_value 로 노출되면 매니저 UX 나쁨. 최신 회차 content 만 pre-fill.
    # 매니저가 편집 후 저장 시 헤더는 유실되지만 방문 카드 회색 처리에 이력 남음.
    if cur_consultation:
        cur_consultation = _extract_latest_consult_content(cur_consultation) or cur_consultation
        # 문의 내용 fallback 의 유입 마커(시트 집계용)는 편집 모달에 노출 안 함 (2026-10-06)
        from dashboard.services.lead_helpers import split_inflow_marker
        cur_consultation = split_inflow_marker(cur_consultation)[1].strip()

    cur_self_visit = '본인 방문 필수' in str(lead.get('본인 방문 여부', '') or '')
    _sv_cur = '본인 방문 필수' if cur_self_visit else '아무나 방문 가능'

    metadata = json.dumps({
        'lead_no': lead_no,
        'channel': channel,
        'message_ts': message_ts,
        'original_platform': cur_platform,  # 유형 변경 감지용
    }, ensure_ascii=False)

    # 유형 셀렉트
    platform_opts = [
        {"text": {"type": "plain_text", "text": p}, "value": p}
        for p in _VISIT_PLATFORM_OPTIONS
    ]
    platform_initial = {
        "text": {"type": "plain_text", "text": cur_platform},
        "value": cur_platform,
    }

    # 날짜 초기값
    dp_start = {"type": "datepicker", "action_id": "value"}
    if cur_start:
        dp_start["initial_date"] = cur_start
    dp_end = {"type": "datepicker", "action_id": "value"}
    if cur_end:
        dp_end["initial_date"] = cur_end

    blocks = [
        {"type": "section", "text": {"type": "mrkdwn",
            "text": f"*{lead_no}* 정보 수정"}},
    ]
    # 온라인 리드는 유형 dropdown 숨김 — 원본 platform 표시만
    if is_online_lead:
        blocks.append({
            "type": "context",
            "elements": [{
                "type": "mrkdwn",
                "text": f"방문 유형 : `{cur_platform}` (온라인 리드 — 변경 불가)",
            }],
        })
    else:
        blocks.append({
            "type": "input", "block_id": "platform",
            "label": {"type": "plain_text", "text": "방문 유형"},
            "element": {
                "type": "static_select",
                "action_id": "value",
                "options": platform_opts,
                "initial_option": platform_initial,
            },
        })
    blocks.extend([
        {
            "type": "input", "block_id": "visit_date",
            "label": {"type": "plain_text", "text": "방문 예정일 (시작)"},
            "element": dp_start,
        },
        {
            "type": "input", "block_id": "visit_date_end", "optional": True,
            "label": {"type": "plain_text", "text": "방문 예정일 (종료)"},
            "hint": {"type": "plain_text",
                     "text": "범위 방문일 때만 (예: 7/1~7/3)"},
            "element": dp_end,
        },
        # 본인 방문 여부 — 거래처/기타 등록 워크플로 모달과 같은 선택지·위치 (2026-10-14 L-04243:
        #   등록 때 '본인 방문 필수'로 고른 걸 바꿀 방법이 없었음)
        {
            "type": "input", "block_id": "self_visit",
            "label": {"type": "plain_text", "text": "본인 방문 여부"},
            "element": {
                "type": "static_select", "action_id": "value",
                "options": [{"text": {"type": "plain_text", "text": t}, "value": t}
                            for t in ('아무나 방문 가능', '본인 방문 필수')],
                "initial_option": {"text": {"type": "plain_text", "text": _sv_cur}, "value": _sv_cur},
            },
        },
        {
            "type": "input", "block_id": "name",
            "label": {"type": "plain_text", "text": "이름 / 상호"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                "initial_value": cur_name,
            },
        },
        {
            "type": "input", "block_id": "phone", "optional": True,
            "label": {"type": "plain_text", "text": "연락처"},
            "hint": {"type": "plain_text",
                     "text": "거래처/소개는 필수, 기타는 선택"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                "initial_value": cur_phone,
            },
        },
        {
            "type": "input", "block_id": "address",
            "label": {"type": "plain_text", "text": "방문 주소"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                "initial_value": cur_address,
            },
        },
        {
            "type": "input", "block_id": "consultation", "optional": True,
            "label": {"type": "plain_text", "text": "상담 내용"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                "multiline": True,
                "initial_value": cur_consultation,
            },
        },
    ])
    try:
        client.views_update(view_id=view_id, view={
            "type": "modal",
            "callback_id": "submit_visit_edit",
            "title": {"type": "plain_text", "text": "정보 수정"},
            "submit": {"type": "plain_text", "text": "저장"},
            "close": {"type": "plain_text", "text": "취소"},
            "private_metadata": metadata,
            "blocks": blocks,
        })
    except Exception as exc:
        logger.error(f'[SLACK/방문봇] 정보수정 모달 렌더 실패 ({lead_no}): {exc}', exc_info=True)


def _build_visit_edit_confirm_view(metadata: dict, state: dict) -> dict:
    """유형 변경 감지 시 확인 modal (submit → view update 로 교체)."""
    lead_no = metadata.get('lead_no', '')
    original_platform = metadata.get('original_platform', '')
    new_platform = _v(state, 'platform') or ''

    # 편집 값 metadata 에 stash (확인 후 재사용)
    new_meta = dict(metadata)
    new_meta['pending_edit'] = {
        'platform': new_platform,
        'visit_start': _v(state, 'visit_date') or '',
        'visit_end': _v(state, 'visit_date_end') or '',
        'name': (_v(state, 'name') or '').strip(),
        'phone': (_v(state, 'phone') or '').strip(),
        'address': (_v(state, 'address') or '').strip(),
        'consultation': (_v(state, 'consultation') or '').strip(),
    }

    body_text = f":warning: *{lead_no}* 방문 유형을 변경해요.\n\n"
    body_text += f"• 기존: `{original_platform}`\n"
    body_text += f"• 변경: `{new_platform}`\n\n"

    if original_platform == '기타' and new_platform in ('거래처', '소개'):
        body_text += (
            "임시 번호(`ETC-...`) → 정식 리드 번호(`L-XXXXX`) 로 *승격* 돼요.\n"
            "온라인 리드 시트에 등록되고 대시보드에서 조회 가능."
        )
    elif original_platform in ('거래처', '소개') and new_platform == '기타':
        body_text += (
            "정식 리드 번호(`L-...`) → 임시 번호(`ETC-XXXXX`) 로 *강등* 돼요.\n"
            "시트에서 삭제되고 대시보드 조회 대상에서 빠져요."
        )
    else:
        body_text += "방문 유형만 update 돼요 (리드 번호 형식 불변)."

    return {
        "type": "modal",
        "callback_id": "submit_visit_edit_confirm",
        "title": {"type": "plain_text", "text": "변경 확인"},
        "submit": {"type": "plain_text", "text": "변경 확정"},
        "close": {"type": "plain_text", "text": "취소"},
        "private_metadata": json.dumps(new_meta, ensure_ascii=False),
        "blocks": [
            {"type": "section", "text": {"type": "mrkdwn", "text": body_text}},
        ],
    }


def _process_visit_edit_confirmed(client, body, view) -> None:
    """유형 변경 확인 후 실제 전환 처리. Redis 락으로 동시 실행 방지."""
    metadata = json.loads(view.get('private_metadata') or '{}')
    lead_no = metadata.get('lead_no', '')
    channel = metadata.get('channel', '')
    original_platform = metadata.get('original_platform', '')
    pending = metadata.get('pending_edit', {})
    new_platform = pending.get('platform', '')
    user_id = body.get('user', {}).get('id', '')

    edit_rc = _acquire_edit_lock(lead_no, ttl=30, wait=20)  # 진행 중 완료·수정 끝날 때까지 대기
    if edit_rc is None:
        _notify_edit_failure(
            client, channel, user_id, lead_no,
            '다른 편집이 진행 중이에요. 30초 후 다시 시도해 주세요.',
        )
        logger.warning(
            f"[VISIT/EDIT] 락 충돌 skip: {lead_no} (editor={user_id})"
        )
        return
    try:
        logger.info(
            f"[VISIT/EDIT] 유형 변경 확정: {lead_no} "
            f"{original_platform}→{new_platform} (editor={user_id})"
        )

        if _is_etc_lead(lead_no) and new_platform in ('거래처', '소개'):
            _convert_etc_to_regular(client, body, lead_no, channel, metadata, pending)
            return

        if not _is_etc_lead(lead_no) and new_platform == '기타':
            _convert_regular_to_etc(client, body, lead_no, channel, metadata, pending)
            return

        logger.warning(
            f"[VISIT/EDIT] 미지원 전환 조합: {lead_no} "
            f"({original_platform}→{new_platform})"
        )
    finally:
        _release_edit_lock(edit_rc, lead_no)


def _convert_etc_to_regular(client, body, lead_no, channel, metadata, pending) -> None:
    """ETC-xxx → L-XXXXX 승격 (시나리오 D).

    시트 A열 (리드 No) + C열 (플랫폼) + 편집 필드만 update. 새 행 add 없음.
    """
    message_ts = metadata.get('message_ts', '')
    user_id = body.get('user', {}).get('id', '')
    new_platform = pending.get('platform', '')
    new_visit_start = pending.get('visit_start', '')
    new_visit_end = pending.get('visit_end', '')
    new_name = pending.get('name', '')
    new_phone = pending.get('phone', '')
    new_address = pending.get('address', '')
    new_consultation = pending.get('consultation', '')

    new_visit_display = _format_visit_date_range(new_visit_start, new_visit_end)
    sheet_visit_value = new_visit_display  # E열 텍스트 서식이라 escape 불필요

    # 시트 update — A열(리드 No) + C(플랫폼) + 편집 필드 + max L- 발번
    try:
        from dashboard.services.lead_service import (
            load_leads_data, _get_sheet_config, get_sheets_manager,
            invalidate_leads_cache,
        )
        import pandas as _pd
        df = load_leads_data(force_refresh=True)
        if df is None or df.empty:
            raise RuntimeError('시트 데이터 로드 실패')
        matches = df[df['리드 No'].astype(str).str.strip() == lead_no]
        if matches.empty:
            raise RuntimeError(f'lead_no {lead_no} 시트에서 못 찾음')
        sheet_row = int(matches.index[0]) + 2

        # 새 L- 발번 — 워터마크(lead_no_seq) 경유로 결번 재사용 방지 (온라인 sync 와 동일).
        # 시트 max 만 보면 삭제된 번호(결번)를 재사용 → 시간역전/중복 위험. max(워터마크, 시트)+1.
        existing_nos = df['리드 No'].astype(str).str.extract(r'L-(\d+)')[0]
        existing_nos = _pd.to_numeric(existing_nos, errors='coerce').dropna()
        _sheet_max_l = int(existing_nos.max()) if len(existing_nos) > 0 else 0
        from dashboard.services.lead_sync import _allocate_lead_numbers
        new_lead_no = f"L-{_allocate_lead_numbers(_sheet_max_l, 1)[0]:05d}"

        cfg = _get_sheet_config()
        manager = get_sheets_manager()
        updates = [
            (f"A{sheet_row}", new_lead_no),        # 리드 No
            (f"C{sheet_row}", new_platform),       # 플랫폼: 기타 → 거래처/소개
            (f"E{sheet_row}", sheet_visit_value),  # 방문 예정일
            (f"F{sheet_row}", new_phone or '-'),   # 연락처
            (f"H{sheet_row}", new_name or '-'),    # 고객명
            (f"I{sheet_row}", new_address or '-'), # 방문 주소
            (f"K{sheet_row}", new_consultation),   # 상담 내용
        ]
        from dashboard.services.lead_helpers import sheet_safe_text
        batch = {
            'valueInputOption': 'USER_ENTERED',
            'data': [
                {'range': f"'{cfg['sheet_name']}'!{r}", 'values': [[sheet_safe_text(v)]]}  # 수식 방지 (2026-11-13)
                for r, v in updates
            ],
        }
        manager.service.spreadsheets().values().batchUpdate(
            spreadsheetId=cfg['sheet_id'], body=batch,
        ).execute()
        invalidate_leads_cache()
        logger.info(
            f"[VISIT/EDIT/PROMOTE] 시트 update: {lead_no} → {new_lead_no} "
            f"(row {sheet_row})"
        )
    except Exception as exc:
        logger.error(
            f"[VISIT/EDIT/PROMOTE] 시트 update 실패 ({lead_no}): {exc}",
            exc_info=True,
        )
        _notify_edit_failure(client, channel, user_id, lead_no,
                             f'시트 update 실패: {exc}')
        return

    # 카드 chat_update (헤더 lead_no 갱신)
    try:
        initial = _slack_user_to_initial(client, user_id) or '-'
        body_text, blocks = _build_visit_notice_blocks(
            lead_no=new_lead_no, category_display=new_platform, initial=initial,
            visit_date=new_visit_display,
            name=new_name, contact=new_phone,
            visit_address=new_address, consultation=new_consultation,
        )
        client.chat_update(
            channel=channel, ts=message_ts, text=body_text, blocks=blocks,
        )
    except Exception as exc:
        logger.error(
            f"[VISIT/EDIT/PROMOTE] 카드 update 실패 ({lead_no}→{new_lead_no}): {exc}",
            exc_info=True,
        )

    # List·Redis in-place 마이그레이션 (2026-08-06: webhook delete+add 불안정 대체)
    if not _migrate_visit_list_row(
        lead_no, new_lead_no, address=new_address,
        visit_date=new_visit_display, consultation=new_consultation,
        platform=new_platform,
    ):
        try:  # 옛 행 못 찾음 → 신규 add fallback
            _post_to_slack_list(
                client, {
                    '리드 No': new_lead_no,
                    '고객명': new_name, '고객 연락처': new_phone,
                    '상담 시간': datetime.now().strftime('%Y.%m.%d. %H:%M'),
                    '방문 주소': new_address, '문의 내용': '-',
                    '플랫폼': new_platform,
                },
                modal_fields={
                    'visit_date': new_visit_display, 'visit_address': new_address,
                    'consultation': new_consultation, 'estimate': '',
                },
                channel=channel, message_ts=message_ts, action='visit',
            )
        except Exception as exc:
            logger.warning(f"[VISIT/EDIT/PROMOTE] List add fallback 실패: {exc}")
    _migrate_lead_redis_keys(lead_no, new_lead_no)

    # 감사 로그 답글
    try:
        editor_initial = _slack_user_to_initial(client, user_id) or '-'
        client.chat_postMessage(
            channel=channel, thread_ts=message_ts,
            text=(
                f":arrows_counterclockwise: *리드 번호 승격*: "
                f"`{lead_no}` → `{new_lead_no}` "
                f"(기타 → {new_platform}, 편집자: {editor_initial})"
            ),
            unfurl_links=False,
        )
    except Exception:
        pass

    logger.info(
        f"[VISIT/EDIT/PROMOTE] 완료: {lead_no} → {new_lead_no} "
        f"(기타 → {new_platform}, editor={user_id})"
    )


def _notify_edit_failure(client, channel, user_id, lead_no, reason) -> None:
    """편집 실패 시 매니저에게 ephemeral 알림."""
    if not (user_id and channel):
        return
    try:
        client.chat_postEphemeral(
            channel=channel, user=user_id,
            text=(
                f":x: `{lead_no}` 정보 수정 실패: {reason}\n"
                f"관리자에게 문의하거나 잠시 후 다시 시도해 주세요."
            ),
        )
    except Exception:
        pass


def _acquire_edit_lock(lead_no: str, ttl: int = 30, wait: float = 0):
    """같은 리드 카드 변경을 한 줄로 세우는 락. 성공 시 Redis client 반환, 실패 시 None.
    같은 카드에 두 매니저가 동시에 저장 시도할 때 순차 처리 강제.

    2026-10-20 L-04289: [방문 완료] 버튼·사진 자동완료도 같은 락을 쓴다 — [정보 수정]과
      겹치면 늦게 끝난 쪽이 카드를 덮어써 완료 카드가 '진행 중'으로 되살아났음.
      wait>0 이면 락이 풀릴 때까지 최대 wait 초 기다림(0.5초 간격).
    """
    import time as _time
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        deadline = _time.monotonic() + max(0.0, float(wait or 0))
        while True:
            if rc.set(f'visit_edit_lock:{lead_no}', '1', nx=True, ex=ttl):
                return rc
            if _time.monotonic() >= deadline:
                return None
            _time.sleep(0.5)
    except Exception as exc:
        logger.warning(f'[VISIT/EDIT] 락 획득 실패 — lock 없이 진행: {exc}')
        return None


def _visit_is_completed(lead_no: str, consult_text: str = '') -> bool:
    """방문 완료 여부 — Redis 완료 표시(visit_auto_completed) 또는 시트 K열 '방문 완료' 마커."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        if get_redis_client().redis.get(f'visit_auto_completed:{lead_no}'):
            return True
    except Exception:
        if _local_flag_get(f'visit_auto_completed:{lead_no}'):
            return True
    from dashboard.services.lead_helpers import consult_visit_done
    return consult_visit_done(consult_text)


def _close_visit_card_for_status_change(client, lead_no: str, new_status: str, initial: str = '-') -> bool:
    """'방문 예약'이던 리드가 재상담·전화 병합으로 다른 상태가 되면 방문 카드를 닫고 List 행을 지운다.

    예전엔 캔버스1 에서만 빠지고 #방문_일정 카드(버튼 그대로)와 List 행이 남아 '방문 가야 하나?' 혼란이
    생겼다(2026-11-16 상태 머신 점검 A4·A5). 카드가 이미 완료·취소 카드(진행 버튼 없음)면 건드리지 않는다.
    닫았으면 True."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        stored = get_redis_client().redis.get(f'visit_notice_msg:{lead_no}')
        stored = stored.decode('utf-8') if isinstance(stored, bytes) else (stored or '')
    except Exception as exc:
        logger.warning(f'[SLACK/방문정리] {lead_no} 방문 카드 위치 조회 실패: {exc}')
        return False
    if '|' not in stored:
        return False
    ch, ts = stored.split('|', 1)
    vclient = _visit_slack_app.client if _visit_slack_app else client
    original_text, active = '', False
    try:
        rep = vclient.conversations_replies(channel=ch, ts=ts, limit=1, inclusive=True)
        root = (rep.get('messages') or [{}])[0]
        for blk in root.get('blocks', []) or []:
            if blk.get('type') == 'section' and not original_text:
                original_text = (blk.get('text') or {}).get('text', '') or ''
            if blk.get('type') == 'actions' and any(
                    (e.get('action_id') or '') == 'visit_complete' for e in blk.get('elements', []) or []):
                active = True
    except Exception as exc:
        logger.warning(f'[SLACK/방문정리] {lead_no} 방문 카드 읽기 실패 — 그대로 둠: {exc}')
        return False
    if not active:
        return False
    _trigger_visit_list_webhook('SLACK_VISIT_CANCEL_WEBHOOK_URL', lead_no, ch, ts)
    body = '\n'.join(ln.lstrip('>').lstrip().replace('*', '') for ln in original_text.split('\n'))
    body = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', body)
    text = (f"⚪ *방문 일정 종료 — 상담 결과 '{new_status}'*  `{lead_no}`\n"
            f"처리 : {initial} · {datetime.now().strftime('%Y.%m.%d. %H:%M')}\n"
            f"다시 방문하게 되면 리드 카드의 [✏️ 재상담]에서 방문 예약으로 올려 주세요."
            + (f"\n\n```\n{body}\n```" if body else ''))
    try:
        vclient.chat_update(channel=ch, ts=ts, text=text,
                            blocks=[{"type": "section", "text": {"type": "mrkdwn", "text": text}}])
    except Exception as exc:
        logger.warning(f'[SLACK/방문정리] {lead_no} 방문 카드 닫기 실패: {exc}')
        return False
    logger.info(f"[SLACK/방문정리] {lead_no} 방문 예약 → '{new_status}' — 방문 카드 닫고 List 행 삭제")
    return True


def _clear_visit_completion(lead_no: str) -> None:
    """새 방문이 등록·병합되면 이전 방문의 완료 표시를 지움.

    완료 표시가 남으면 새 방문이 캔버스1에서 빠지고 사진 자동완료·[방문 완료] 버튼이 모두
    '이미 완료'로 skip (2026-10-27 L-04129: 10-01 완료 건에 10-23 전화 워크플로로 10-26 방문 병합).
    """
    if not lead_no:
        return
    # 취소 표시도 — 남으면 같은 날 다시 예약한 방문을 또 취소할 때 '이미 취소됨'으로 조용히 무시됐다(11-16 A7)
    keys = (f'visit_auto_completed:{lead_no}', f'visit_completed:{lead_no}', f'visit_cancelled:{lead_no}')
    try:
        from dashboard.utils.redis_client import get_redis_client
        if get_redis_client().redis.delete(*keys):
            logger.info(f'[SLACK/방문] {lead_no} 새 방문 등록 — 이전 방문 완료 표시 해제')
    except Exception as exc:
        logger.warning(f'[SLACK/방문] {lead_no} 완료 표시 해제 실패: {exc}')
    with _LOCAL_FLAGS_LOCK:
        for k in keys:
            _LOCAL_FLAGS.pop(k, None)


def _release_edit_lock(rc, lead_no: str) -> None:
    if rc is None:
        return
    try:
        rc.delete(f'visit_edit_lock:{lead_no}')
    except Exception:
        pass


def _convert_regular_to_etc(client, body, lead_no, channel, metadata, pending) -> None:
    """L-XXXXX → ETC-xxx 강등 (시나리오 D).

    시트 A열 (리드 No) + C열 (플랫폼=기타) + 편집 필드만 update. 행 삭제 없음.
    """
    message_ts = metadata.get('message_ts', '')
    user_id = body.get('user', {}).get('id', '')
    new_visit_start = pending.get('visit_start', '')
    new_visit_end = pending.get('visit_end', '')
    new_name = pending.get('name', '')
    new_phone = pending.get('phone', '')
    new_address = pending.get('address', '')
    new_consultation = pending.get('consultation', '')

    new_visit_display = _format_visit_date_range(new_visit_start, new_visit_end)
    sheet_visit_value = new_visit_display  # E열 텍스트 서식이라 escape 불필요

    new_etc_lead_no = _etc_new_lead_no()

    # 시트 update — A열(리드 No=ETC-xxx) + C(플랫폼=기타) + 편집 필드
    try:
        from dashboard.services.lead_service import (
            load_leads_data, _get_sheet_config, get_sheets_manager,
            invalidate_leads_cache,
        )
        df = load_leads_data(force_refresh=True)
        if df is None or df.empty:
            raise RuntimeError('시트 데이터 로드 실패')
        matches = df[df['리드 No'].astype(str).str.strip() == lead_no]
        if matches.empty:
            raise RuntimeError(f'lead_no {lead_no} 시트에서 못 찾음')
        sheet_row = int(matches.index[0]) + 2
        old_lead = matches.iloc[0].to_dict()  # List add fallback 의 이메일·키워드

        cfg = _get_sheet_config()
        manager = get_sheets_manager()
        updates = [
            (f"A{sheet_row}", new_etc_lead_no),    # 리드 No: L- → ETC-xxx
            (f"C{sheet_row}", '기타'),              # 플랫폼: 정규 → 기타
            (f"E{sheet_row}", sheet_visit_value),  # 방문 예정일
            (f"F{sheet_row}", new_phone or '-'),   # 연락처
            (f"H{sheet_row}", new_name or '-'),    # 고객명
            (f"I{sheet_row}", new_address or '-'), # 방문 주소
            (f"K{sheet_row}", new_consultation),   # 상담 내용
        ]
        from dashboard.services.lead_helpers import sheet_safe_text
        batch = {
            'valueInputOption': 'USER_ENTERED',
            'data': [
                {'range': f"'{cfg['sheet_name']}'!{r}", 'values': [[sheet_safe_text(v)]]}  # 수식 방지 (2026-11-13)
                for r, v in updates
            ],
        }
        manager.service.spreadsheets().values().batchUpdate(
            spreadsheetId=cfg['sheet_id'], body=batch,
        ).execute()
        invalidate_leads_cache()
        logger.info(
            f"[VISIT/EDIT/DEMOTE] 시트 update: {lead_no} → {new_etc_lead_no} "
            f"(row {sheet_row})"
        )
    except Exception as exc:
        logger.error(
            f"[VISIT/EDIT/DEMOTE] 시트 update 실패 ({lead_no}): {exc}",
            exc_info=True,
        )
        _notify_edit_failure(client, channel, user_id, lead_no,
                             f'시트 update 실패: {exc}')
        return

    # 3) 카드 chat_update (헤더 lead_no → ETC-xxx)
    try:
        initial = _slack_user_to_initial(client, user_id) or '-'
        body_text, blocks = _build_visit_notice_blocks(
            lead_no=new_etc_lead_no, category_display='기타', initial=initial,
            visit_date=new_visit_display,
            name=new_name, contact=new_phone,
            visit_address=new_address, consultation=new_consultation,
        )
        client.chat_update(
            channel=channel, ts=message_ts, text=body_text, blocks=blocks,
        )
    except Exception as exc:
        logger.error(
            f"[VISIT/EDIT/DEMOTE] 카드 update 실패 ({lead_no}→{new_etc_lead_no}): {exc}",
            exc_info=True,
        )

    # 4) List·Redis in-place 마이그레이션 (2026-08-06 L-03491→ETC 사고: webhook
    #    delete+add 불안정 + 방문유형·플랫폼·Redis 키 미이관). 직접 API 로 한 행 갱신.
    if not _migrate_visit_list_row(
        lead_no, new_etc_lead_no, address=new_address,
        visit_date=new_visit_display, consultation=new_consultation,
        platform='기타',
    ):
        try:  # 옛 행 못 찾음 → 신규 add fallback
            _post_to_slack_list(
                client, {
                    '리드 No': new_etc_lead_no, '고객명': new_name,
                    '고객 연락처': new_phone,
                    '이메일': str(old_lead.get('이메일', '') or '').strip(),
                    '상담 시간': datetime.now().strftime('%Y.%m.%d. %H:%M'),
                    '방문 주소': new_address, '문의 내용': new_consultation,
                    '키워드': str(old_lead.get('키워드', '') or '').strip(),
                    '플랫폼': '기타',
                },
                modal_fields={
                    'visit_date': new_visit_display, 'visit_address': new_address,
                    'consultation': new_consultation, 'estimate': '',
                },
                channel=channel, message_ts=message_ts, action='visit',
            )
        except Exception as exc:
            logger.warning(f"[VISIT/EDIT/DEMOTE] List add fallback 실패: {exc}")
    _migrate_lead_redis_keys(lead_no, new_etc_lead_no)

    # 5) 감사 로그 답글
    try:
        editor_initial = _slack_user_to_initial(client, user_id) or '-'
        client.chat_postMessage(
            channel=channel, thread_ts=message_ts,
            text=(
                f":arrows_counterclockwise: *리드 번호 강등*: "
                f"`{lead_no}` → `{new_etc_lead_no}` "
                f"(정규 → 기타, 편집자: {editor_initial})"
            ),
            unfurl_links=False,
        )
    except Exception:
        pass

    logger.info(
        f"[VISIT/EDIT/DEMOTE] 완료: {lead_no} → {new_etc_lead_no} "
        f"(정규 → 기타, editor={user_id})"
    )


def _process_visit_edit(client, body, view) -> None:
    """정보 수정 모달 submit 처리 — 유형 동일 case 필드만 update.
    유형 변경 case 는 handler 에서 confirm view 로 라우팅됨.
    Redis 락으로 동시 편집 방지.
    """
    metadata = json.loads(view.get('private_metadata') or '{}')
    lead_no = metadata.get('lead_no', '')
    channel = metadata.get('channel', '')
    message_ts = metadata.get('message_ts', '')
    original_platform = metadata.get('original_platform', '')
    user_id = body.get('user', {}).get('id', '')

    edit_rc = _acquire_edit_lock(lead_no, ttl=30, wait=20)  # 진행 중 완료·수정 끝날 때까지 대기
    if edit_rc is None:
        _notify_edit_failure(
            client, channel, user_id, lead_no,
            '다른 편집이 진행 중이에요. 30초 후 다시 시도해 주세요.',
        )
        logger.warning(f"[VISIT/EDIT] 락 충돌 skip: {lead_no} (editor={user_id})")
        return
    try:
        state = view['state']['values']
        new_platform = _v(state, 'platform') or original_platform
        new_visit_start = _v(state, 'visit_date') or ''
        new_visit_end = _v(state, 'visit_date_end') or ''
        new_name = (_v(state, 'name') or '').strip()
        new_phone = (_v(state, 'phone') or '').strip()
        new_address = (_v(state, 'address') or '').strip()
        new_consultation = (_v(state, 'consultation') or '').strip()
        new_self_visit = _self_visit_checked(state)

        logger.info(
            f"[VISIT/EDIT] {lead_no} 필드 update: 이름={new_name!r}, "
            f"주소={new_address[:30]!r}, 본인방문={new_self_visit} (editor={user_id})"
        )
        _process_visit_edit_same_platform(
            client, body, lead_no, channel, message_ts,
            new_visit_start, new_visit_end, new_name, new_phone,
            new_address, new_consultation, self_visit=new_self_visit,
        )
    finally:
        _release_edit_lock(edit_rc, lead_no)


def _self_visit_checked(state) -> Optional[bool]:
    """정보 수정 모달의 '본인 방문 여부' 선택값 → 본인 방문 필수 여부. 칸이 없는 옛 모달이면 None(안 바꿈)."""
    blk = (state or {}).get('self_visit')
    if blk is None:
        return None
    item = blk.get('value') or {}
    if 'selected_options' in item:  # 잠깐 배포됐던 체크 칸 모달 제출 호환
        return bool(item.get('selected_options'))
    sel = (item.get('selected_option') or {}).get('value')
    return None if sel is None else sel == '본인 방문 필수'


def _self_visit_updates(lead: dict, on: bool) -> dict:
    """본인 방문 필수를 켜고 끌 때 시트 O(본인 방문 여부)·N(영업 담당자) 값.

    거래처 워크플로 규칙(lead_sync: O='본인 방문 필수'면 등록자 M → N 자동 복사)과 대칭:
    - 켜기: 영업 담당자가 비어 있으면 등록자(온라인 상담자)를 넣음
    - 끄기: 거래처·소개·기타에서 영업 담당자가 등록자와 같으면(=자동으로 들어간 값) '-' 로 비워
      JW 배정 대상이 되게. 온라인 리드는 상담자와 방문자가 같아도 실제 배정일 수 있어 건드리지 않음.
    """
    def _c(v):
        s = str(v or '').strip().lstrip('@').strip()
        return '' if s in ('', '-') else s
    sales, online = _c(lead.get('영업 담당자')), _c(lead.get('온라인 상담자'))
    partner = str(lead.get('플랫폼', '') or '').strip() in ('거래처', '소개', '기타')
    upd = {'본인 방문 여부': '본인 방문 필수' if on else '아무나 방문 가능'}
    if on and not sales and online:
        upd['영업 담당자'] = online
    if not on and partner and sales and sales == online:
        upd['영업 담당자'] = '-'
    return upd


def _process_visit_edit_same_platform(client, body, lead_no, channel, message_ts,
                                       new_visit_start, new_visit_end, new_name,
                                       new_phone, new_address, new_consultation,
                                       self_visit: Optional[bool] = None) -> None:
    """유형 동일 case 실제 처리 (락 안에서 호출됨).
    self_visit: 본인 방문 필수 체크 값(None = 칸 없음, 그대로 둠)."""
    # 유형 동일 — 필드만 update
    # 방문 예정일 범위 조립
    new_visit_display = _format_visit_date_range(new_visit_start, new_visit_end)

    # E열 셀 서식 '@ 텍스트' 라 escape 불필요
    sheet_visit_value = new_visit_display

    # 방문일 변경 감지용 — old 값 캡처 (2026-07-19)
    old_lead = _find_lead_by_no(lead_no)
    if not old_lead:
        # 못 읽은 채 쓰면 상담 이력(K열)이 편집한 마지막 회차 하나로 덮어써진다 (2026-11-16)
        logger.error(f"[SLACK/방문수정] {lead_no} 리드 조회 실패 — 상담 이력 보존을 위해 저장 중단")
        _notify_edit_failure(client, channel, (body.get('user') or {}).get('id', ''), lead_no,
                             '리드를 시트에서 읽지 못해 아무것도 저장하지 않았어요')
        return
    old_visit_date = str(old_lead.get('방문 예정일') or '').strip().lstrip("'")

    # 2026-07-24: 상담 내용은 이전 회차 이력 유지 + 마지막 회차만 편집값으로 교체.
    # (매니저는 pre-fill 로 최신 회차 content 만 봤으므로 편집값도 최신 회차)
    _old_k = str(old_lead.get('상담 내용', '') or '').strip()
    new_consultation_merged = _replace_last_consult_content(_old_k, new_consultation)
    # 이미 방문 완료된 리드면 카드를 '진행 중'으로 되살리지 않음 (2026-10-20 L-04289:
    #   사진 자동완료와 [정보 수정]이 겹쳐 회색 완료 카드가 활성 카드로 덮였음)
    _already_done = _visit_is_completed(lead_no, _old_k)

    # 방문 주소 정규화 편입 (2026-08-13 L-03655): [정보 수정] 편집 경로가 정규화를
    #   통째 건너뛰어(raw 저장) 카카오 verify·시/도 축약·건물명 부착이 하나도 안 됐음
    #   ('경기도 남양주시 …' 그대로). L-03399(수동 편집은 원본/변환 배지 안 붙임)는
    #   '배지 미표시' 의도였는데 '정규화 미실행' 부작용이 됨. → 정규화는 실행하되,
    #   성공(시/구 동일)은 배지 없이 단일 라인 유지(L-03399 존중), 미검증(failed)·
    #   시/구 변경(region_warn)은 오방문 방어 배지 유지.
    _edit_addr_note = None
    if new_address:
        try:
            new_address, new_consultation, _memo = _split_visit_address_memo(
                new_address, new_consultation)
            if _memo:
                new_consultation_merged = _replace_last_consult_content(_old_k, new_consultation)
            _norm_addr, _addr_note = _normalize_visit_address_if_verified(new_address)
            new_address = _norm_addr
            if _addr_note and (_addr_note.get('kind') == 'failed'
                               or _addr_note.get('region_warn')):
                _edit_addr_note = _addr_note
        except Exception as _exc:
            logger.warning(f"[SLACK/방문수정] 주소 정규화 실패 (raw 유지) ({lead_no}): {_exc}")

    updates = {
        '방문 예정일': sheet_visit_value,
        '고객명': new_name,
        '고객 연락처': new_phone,
        '방문 주소': new_address,
        '상담 내용': new_consultation_merged,
    }
    old_self_visit = '본인 방문 필수' in str(old_lead.get('본인 방문 여부', '') or '')
    if self_visit is not None and old_lead and self_visit != old_self_visit:
        updates.update(_self_visit_updates(old_lead, self_visit))
        logger.info(f"[SLACK/방문수정] {lead_no} 본인 방문 필수 {'켬' if self_visit else '끔'}: {updates}")
    final_self_visit = old_self_visit if self_visit is None else self_visit
    try:
        _update_lead_dispatch(lead_no, updates)
    except Exception as exc:
        logger.error(f"[SLACK/방문수정] update 실패 ({lead_no}): {exc}",
                     exc_info=True)
        _notify_edit_failure(client, channel, (body.get('user') or {}).get('id', ''), lead_no,
                             '시트에 저장하지 못해 카드도 바꾸지 않았어요')
        return

    # List update webhook
    try:
        _trigger_visit_list_webhook(
            'SLACK_VISIT_MODIFY_WEBHOOK_URL', lead_no, channel, message_ts,
            new_visit_date=new_visit_display,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/방문수정] List update 실패 ({lead_no}): {exc}")

    # 카드 chat_update — 새 값으로 재구성
    # 2026-07-27: 수동 [정보 수정] 은 매니저가 직접 입력한 값이므로 '원본/변환' 두 줄
    #   (자동 변환 뉘앙스) 대신 최종 주소 한 줄만 표시. addr_note 안 만듦.
    #   (L-03399 계기 — H타워 수동 입력이 '변환 주소' 로 표기돼 자동 변환 오해)
    try:
        lead = _find_lead_by_no(lead_no) or {}
        platform = str(lead.get('플랫폼', '')).strip()
        if platform in ('거래처', '기타', '소개'):
            category_display = platform
        else:
            # '온라인 (플랫폼)' 공백 유지 — 생성 경로(8523)·타 재구성(5762)과 통일
            #   (2026-09-28 L-04114: 여기만 공백 빠져 [정보 수정] 재렌더 시 '온라인(당근)' 붙던 갭)
            category_display = f"온라인 ({platform})" if platform else '온라인'
        # 등록자는 **원 등록자**(영업 담당자 > 온라인 상담자, 시트) 유지 — [정보 수정]
        #   편집자로 덮어쓰지 않음(생성 경로와 일관). 기존엔 body['user'](편집자)를 등록자
        #   자리에 넣어, A 등록건을 B가 수정하면 카드 등록자가 A→B로 뒤바뀌던 버그.
        from dashboard.services.lead_helpers import registrant_name
        _orig_reg = registrant_name(lead)          # 영업 담당자 '-'(미배정)는 건너뜀
        initial = _to_initial(_orig_reg) if _orig_reg else '-'

        body_text, blocks = _build_visit_notice_blocks(
            lead_no=lead_no, category_display=category_display, initial=initial,
            visit_date=new_visit_display,
            name=new_name, contact=new_phone,
            visit_address=new_address, consultation=new_consultation,
            addr_note=_edit_addr_note,  # 성공=None(단일 라인), 미검증·시/구변경만 배지
            # 예전엔 안 넘겨 [정보 수정] 저장마다 🙋 본인 방문 배지가 사라졌음 (2026-10-14)
            self_visit_by='본인' if final_self_visit else '',
        )
        if _already_done:
            logger.info(f"[SLACK/방문수정] {lead_no} 이미 방문 완료 — 완료 카드 유지(진행 중으로 되살리지 않음)")
        else:
            client.chat_update(
                channel=channel, ts=message_ts, text=body_text, blocks=blocks,
            )
    except Exception as exc:
        logger.error(f"[SLACK/방문수정] 카드 update 실패 ({lead_no}): {exc}",
                     exc_info=True)

    # 방문일 변경 → dm_sent flag 있는 lead 만 담당자에게 알림 (2026-07-19)
    if old_visit_date and new_visit_display and old_visit_date != new_visit_display:
        try:
            from dashboard.services.visit_assignment_sync import send_visit_change_notification
            threading.Thread(
                target=send_visit_change_notification,
                args=(lead_no, old_visit_date, new_visit_display, new_consultation),
                daemon=True,
            ).start()
        except Exception as exc:
            logger.warning(f"[SLACK/방문수정] 변경 알림 예약 실패 ({lead_no}): {exc}")


def _mark_visit_complete_on_sheet(lead_no: str, initial: str, dt_str: str) -> None:
    """시트 K열 (상담 내용) 에 `[MM.DD HH:MM 이니셜 · 방문 완료]` 마커 append.

    2026-07-24 이중 필터 도입 — Redis flag (`visit_auto_completed:*`) 대량 손실 사고 대비.
    캔버스 sync 가 이 마커로도 완료 판정 → Redis 만 의존하지 않음.

    - ETC 리드도 시트에 존재(고객 리드 관리 탭) → 함께 마커·상태 기록.
      (2026-09-03: 기존 'ETC 시트에 없어서 skip' 은 오래된 가정이라 제거 — 실측 209건 존재)
    - 이미 마커 있으면 중복 append 방지
    - dt_str 형식: 'MM.DD HH:MM' (호출자에서 이미 datetime.now().strftime)
    """
    try:
        lead = _find_lead_by_no(lead_no)
        if not lead:
            # 못 읽은 채 쓰면 기존 상담 내용이 마커 한 줄로 덮어써진다 (2026-10-13 12건)
            logger.error(f'[SLACK/방문완료] {lead_no} 리드 조회 실패 — 시트 마커 기록 보류')
            return
        cur = str(lead.get('상담 내용', '') or '').strip()
        cur_status = str(lead.get('상태', '') or '').strip()
        marker = f'[{dt_str} {initial} · 방문 완료]'
        from dashboard.services.lead_helpers import consult_visit_done
        if consult_visit_done(cur):
            return  # 이미 마커 있음 (마지막 방문 예약 회차 뒤에)
        # 재상담 형식과 통일 — 기존 값 뒤에 ─── 구분자 + 마커 append
        if cur and cur != '-':
            new_content = f'{cur} ─── {marker}'
        else:
            new_content = marker
        updates = {'상담 내용': new_content}
        # 상태도 '방문 완료'로 기록 (2026-09-03) — PM 필터가 날짜 추측 대신 상태값으로
        #   방문완료를 정확히 잡게. 이미 '공사 확정'(프로젝트 등록됨)·'방문 취소'면 되돌리지 않음.
        if cur_status not in ('공사 확정', '방문 취소'):
            updates['상태'] = '방문 완료'
        # 방문 예정일 기간("09-23~28") → 실제 방문일로 좁힘 (2026-09-30, L-04083 계기).
        #   완료 처리일이 예정 기간 안일 때만. 단일 날짜·기간 밖 완료는 그대로 둠 — 완료일은
        #   '버튼 누른 날/사진 올린 날'이라 늦게 누르면 실제 방문일보다 뒤로 찍히기 때문.
        #   계획했던 기간은 상담 이력 '방문 예약' 회차에 남음. 완료 건은 캔버스·List 에서 빠지므로 부작용 없음.
        _today = datetime.now().strftime('%Y-%m-%d')
        _vs, _ve = _split_visit_date_range(str(lead.get('방문 예정일', '') or ''))
        if _vs and _ve and _vs <= _today <= _ve:
            updates['방문 예정일'] = _format_date_for_sheet(_today)
        # 예정일보다 먼저 완료 = 앞당겨 다녀온 것 → 완료일이 실제 방문일 (2026-11-11 KiKO,
        #   L-04286 예정 10-20·완료 10-19). 다녀오기 전엔 완료를 못 누르고 사진 자동완료도 예정일
        #   전엔 막혀 있어(참고 도면 오작동 방지) 안전. 예정보다 늦은 완료는 '늦게 간 것'과
        #   '버튼만 늦게 누른 것'을 구분할 근거가 없어 그대로 둠. 날짜 변경 알림은 안 보냄.
        elif re.fullmatch(r'\d{4}-\d{2}-\d{2}', _vs or '') and _today < _vs:
            updates['방문 예정일'] = _format_date_for_sheet(_today)
        _update_lead_dispatch(lead_no, updates)
        logger.info(
            f'[SLACK/방문완료] 시트 마커 append + 상태={updates.get("상태", cur_status)}'
            f'{" + 방문일 " + _today if "방문 예정일" in updates else ""}: {lead_no} → {marker}')
    except Exception as exc:
        # 카드는 이미 회색·List 행 삭제 — 시트만 '방문 예약'으로 남으므로 알림 (2026-10-29, 예전 WARNING)
        logger.error(f'[SLACK/방문완료] 시트 마커·상태 기록 실패 — 카드는 완료, 시트 확인 필요 ({lead_no}): {exc}',
                     extra={'force_alert': True})


def _process_visit_complete(client, body) -> None:
    """[✅ 방문 완료] 클릭 — 같은 리드의 [정보 수정]·사진 자동완료와 락을 공유해 순서대로 처리.

    2026-10-20 L-04289: 완료와 [정보 수정]이 겹치면 늦게 끝난 쪽이 카드를 덮어썼음.
    락 대기 초과(드묾)·Redis 장애 시엔 완료가 유실되지 않게 락 없이 진행.
    """
    lead_no = ((body.get("actions") or [{}])[0] or {}).get("value") or ''
    _lk = _acquire_edit_lock(lead_no, ttl=60, wait=30) if lead_no else None
    if lead_no and _lk is None:
        logger.warning(f"[SLACK/방문완료] {lead_no} 락 대기 초과 — 락 없이 진행")
    try:
        _process_visit_complete_locked(client, body)
    finally:
        _release_edit_lock(_lk, lead_no)


def _process_visit_complete_locked(client, body) -> None:
    """[✅ 방문 완료] 클릭 처리 — 슬랙 리스트 삭제 + 카드 회색 박스 변환.

    시트 상태는 변경하지 않음. 나중에 프로젝트 등록 시 자동으로 '공사 확정'으로 이동.
    상담 완료 카드와 동일한 패턴 (chat.update로 헤더 갱신 + 원본 코드 블록화).
    """
    lead_no = body["actions"][0].get("value") or ''
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]
    if not lead_no:
        return

    # 멱등성 가드 — 이미 완료 처리된 리드면 webhook 재발송 skip.
    #   완료는 시트 상태를 안 바꿔(취소와 달리) 상태로 판별 불가 → Redis 마커 사용.
    #   5초 action lock 은 빠른 더블클릭만 막아, 재클릭/stale 시 이미 삭제된 List 항목에
    #   webhook 이 또 나가 워크플로 'Select a list item' record_not_found 유발 가능. (2026-09-01)
    _vc_rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        _vc_rc = get_redis_client().redis
        if _vc_rc.get(f'visit_completed:{lead_no}'):
            logger.info(f'[SLACK/방문완료] 이미 완료됨 — webhook 재발송 skip ({lead_no})')
            return
        # 락 대기 중 사진 자동완료가 먼저 끝났으면 중복 완료 skip (2026-10-20)
        if _vc_rc.get(f'visit_auto_completed:{lead_no}'):
            logger.info(f'[SLACK/방문완료] 이미 완료됨(사진 자동완료 등) — skip ({lead_no})')
            return
    except Exception:
        _vc_rc = None

    # 1) 슬랙 리스트에서 행 삭제 (webhook)
    _trigger_visit_list_webhook(
        'SLACK_VISIT_COMPLETE_WEBHOOK_URL', lead_no, channel, message_ts,
    )
    # 완료 마커 기록 (24h) — 이후 중복 완료 재발송 차단
    try:
        if _vc_rc:
            _vc_rc.set(f'visit_completed:{lead_no}', '1', ex=86400)
    except Exception:
        pass

    # 2) 원본 카드 회색 박스 변환 (상담 완료와 동일 양식)
    try:
        initial = _slack_user_to_initial(client, user_id) or '-'
        complete_time = datetime.now().strftime('%m.%d %H:%M')

        # 원본 message 의 section text 추출 — 락 대기 중 [정보 수정]이 카드를 바꿨을 수
        #   있어 클릭 시점 사본(body) 대신 현재 카드를 다시 읽음 (2026-10-20, 실패 시 사본)
        _cur_msg = body["message"]
        try:
            _rep = client.conversations_replies(
                channel=channel, ts=message_ts, limit=1, inclusive=True,
            )
            _cur_msg = (_rep.get('messages') or [None])[0] or _cur_msg
        except Exception as _exc:
            logger.debug(f"[SLACK/방문완료] 현재 카드 재조회 실패 — 클릭 시점 사본 사용 ({lead_no}): {_exc}")
        original_text = ''
        for blk in _cur_msg.get("blocks", []) or []:
            if blk.get("type") == "section":
                bt = blk.get("text", {}).get("text", "")
                if bt:
                    original_text = bt
                    break
        if not original_text:
            original_text = _cur_msg.get("text", "")

        # `>` blockquote 마커·마크다운 강조·앞뒤 공백 제거
        cleaned_lines = [ln.lstrip('>').lstrip() for ln in original_text.split('\n')]
        cleaned_lines = [ln.replace('*', '') for ln in cleaned_lines]
        clean_text = '\n'.join(cleaned_lines)
        clean_text = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', clean_text)

        header_lines = [
            "⠀",
            f":white_check_mark: *방문 완료*  `{lead_no}`",
            f"처리자 : {initial}",
            f"완료 시간 : {complete_time}",
        ]
        new_text = '\n'.join(header_lines) + f"\n\n```\n{clean_text}\n```"
        new_blocks = [
            {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
        ]
        client.chat_update(
            channel=channel, ts=message_ts, text=new_text, blocks=new_blocks,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/방문완료] chat.update 실패 ({lead_no}): {exc}")

    # 3) 방문 완료 flag set + dm_sent flag 삭제 + 캔버스 rebuild trigger (2026-07-16).
    #    자동 완료 (사진 첨부) 와 flag 명 통일. 캔버스 필터가 이 flag 로 제외.
    #    dm_sent 는 완료 후 변경 알림 오작동 방지 (2026-07-19).
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        rc.setex(f'visit_auto_completed:{lead_no}', 60 * 60 * 24 * 30, '1')  # 30일
        rc.delete(f'dm_sent:{lead_no}')
    except Exception as exc:
        logger.warning(f"[SLACK/방문완료] flag set 실패 ({lead_no}): {exc}")
        _local_flag_nx(f'visit_auto_completed:{lead_no}', 60 * 60 * 24 * 30)

    # 3-2) 시트 K열 (상담 내용) 에 방문 완료 마커 append (2026-07-24 이중 필터)
    #      Redis flag 손실 사고 (07-24 대량 삭제) 대비. 시트가 source of truth.
    #      캔버스 sync 가 K열 마커도 확인 → flag/시트 둘 중 하나만 있어도 필터 성공.
    #      ETC 리드는 시트에 없어서 skip.
    _mark_visit_complete_on_sheet(lead_no, initial=initial, dt_str=complete_time)

    try:
        from dashboard.services.visit_canvas_sync import rebuild_canvas_async
        rebuild_canvas_async()
    except Exception as exc:
        logger.debug(f"[SLACK/방문완료] 캔버스 rebuild trigger 실패 ({lead_no}): {exc}")

    # 4) 폴더 사전 생성 (2026-07-24 투 트랙): 외부 LTE 환경에서 사진 대량 첨부 실패 시
    #    사무실 복귀 후 첨부해도 이 폴더 안에 저장되도록 완료 버튼 시점에 미리 생성.
    #    ETC 리드는 helper 안에서 skip. 이미 폴더 있으면 (사진 먼저 첨부된 경우 등) skip.
    try:
        _folder = _ensure_visit_folder(
            client, lead_no,
            channel=channel, thread_ts=message_ts,
            uploader_id=user_id,
        )
        if _folder and _folder.get('created_now'):
            # 신규 생성 시 스레드에 폴더 위치 안내 — 사진 저장 답글과 같은 형식(탐색기 경로 + 폴더 ID).
            #   (2026-10-13 통일: 예전엔 드라이브 웹 링크라 같은 스레드에서 두 답글 형식이 달랐음)
            _name = _folder.get('folder_name', '')
            _reply_text = _visit_folder_created_text(_name, _folder.get('lead_folder_id', ''))
            try:
                _resp = client.chat_postMessage(
                    channel=channel, thread_ts=message_ts,
                    text=_reply_text, unfurl_links=False,
                )
                # 이 안내를 스레드의 '사진 저장 답글' 자리로 등록(0장) → 나중에 사진을 올리면 새 답글 대신
                # 이 답글이 '사진 N장을 드라이브에 저장했습니다'로 바뀜. 봇 답글은 스레드당 하나 (2026-10-14).
                _register_photo_reply_anchor(channel, message_ts, (_resp or {}).get('ts') if _resp else '')
            except Exception as exc:
                logger.warning(f"[SLACK/방문완료] 폴더 안내 reply 실패 ({lead_no}): {exc}")
    except Exception as exc:
        logger.warning(f"[SLACK/방문완료] 폴더 사전 생성 실패 ({lead_no}): {exc}")

    logger.info(f"[SLACK/방문완료] 처리 완료: {lead_no} by {user_id}")


def _open_visit_cancel_reason_modal(client, lead_no: str, channel: str,
                                     message_ts: str, trigger_id: str) -> None:
    """방문 취소 사유 입력 모달 (2026-07-19)."""
    metadata = json.dumps({
        "lead_no": lead_no,
        "channel": channel,
        "message_ts": message_ts,
    })
    view = {
        "type": "modal",
        "callback_id": "submit_visit_cancel_reason",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": f"방문 취소"},
        "submit": {"type": "plain_text", "text": "취소 확정"},
        "close": {"type": "plain_text", "text": "닫기"},
        "blocks": [
            {
                "type": "section",
                "text": {
                    "type": "mrkdwn",
                    "text": (
                        f":warning: *{lead_no}* 방문을 취소해요.\n"
                        "_(일주일 이내 미루기는 [정보 수정] 사용)_"
                    ),
                },
            },
            {
                "type": "input",
                "block_id": "reason",
                "label": {"type": "plain_text", "text": "취소 사유"},
                "hint": {
                    "type": "plain_text",
                    "text": "예: 타업체 공사 진행\n예: 다음달로 방문 연기 요청",
                },
                "element": {
                    "type": "plain_text_input",
                    # action_id 는 반드시 "value" — _v(state, block_id) 헬퍼가
                    # state[block_id]["value"] 를 찾도록 통일된 규약 (2026-07-21 정정).
                    "action_id": "value",
                    "multiline": True,
                    "min_length": 2,
                    "max_length": 500,
                },
            },
        ],
    }
    client.views_open(trigger_id=trigger_id, view=view)


def _process_visit_cancel_confirmed(client, body, view) -> None:
    """방문 취소 사유 모달 제출 → 시트 update + 상담 내용 append + 카드 update + v21 알림.

    2026-07-19 신설. 상태 = '방문 취소' (기존 '공사 취소' 대신).
    """
    metadata = json.loads(view.get("private_metadata") or "{}")
    lead_no = metadata.get("lead_no", "")
    channel = metadata.get("channel", "")
    message_ts = metadata.get("message_ts", "")
    user_id = body["user"]["id"]
    if not lead_no:
        return
    if not _try_acquire_action_lock(lead_no, 'cancel'):
        logger.info(f'[SLACK/방문봇] visit_cancel 중복 처리 skip ({lead_no})')
        return

    # 멱등성 가드 — 원자적 Redis 마커(SETNX)로 2차 취소를 함수 최상단에서 차단.
    #   아래 webhook(List 행 삭제, step 2)·카드 rebuild(step 3) **이전**에 세워,
    #   이미 처리된 취소의 재제출이 ① 이미 삭제된 List 항목에 webhook 재발사 →
    #   워크플로 'Select a list item' record_not_found, ② 회색 카드를 다시 코드블록
    #   으로 감싸 취소 헤더 2겹·코드블록 중첩된 기형 카드가 되는 것을 막는다.
    #   구 가드(2420d38)는 _find_lead_by_no 의 '상태'=='방문 취소' 로 판별했으나 이
    #   상태는 write-behind(Redis 큐→Sheets 지연)라, 1차 갱신이 시트에 전파되기 전
    #   수초 간격 2차 제출이 stale 상태를 읽어 통과했다(2026-09-01 10:55 L-03768).
    #   시트 상태 무관·원자적 SETNX 로 대체. 되돌리기(uncancel)에서 마커 삭제.
    #   방문 완료 마커(3b053f9 visit_completed:)와 대칭. (2026-09-06)
    _vc_rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        _vc_rc = get_redis_client().redis
        if not _vc_rc.set(f'visit_cancelled:{lead_no}', '1', nx=True, ex=86400):
            logger.info(f'[SLACK/방문취소] 이미 취소됨 — 재처리/webhook 재발송 skip ({lead_no})')
            return
    except Exception:
        _vc_rc = None  # Redis 다운 시 보수적 진행 (기능 끊지 않음)

    state = view["state"]["values"]
    reason = (_v(state, "reason") or '').strip()
    if not reason:
        reason = '(사유 미입력)'

    # old 상담 내용 캡처 → append
    old_lead = _find_lead_by_no(lead_no)
    if not old_lead:
        # 못 읽은 채 쓰면 상담 이력(K열)이 취소 한 줄로 덮어써진다(재상담·방문 완료는 10-13 에 막음, 2026-11-16).
        #   List·카드·DM 도 건드리지 않고 멈춰 카드 버튼을 그대로 둔다 — 마커를 풀어 다시 누를 수 있게.
        logger.error(f"[SLACK/방문취소] {lead_no} 리드 조회 실패 — 상담 이력 보존을 위해 취소 처리 중단")
        if _vc_rc is not None:
            try:
                _vc_rc.delete(f'visit_cancelled:{lead_no}')
            except Exception:
                pass
        if channel and user_id:
            try:
                client.chat_postEphemeral(
                    channel=channel, user=user_id,
                    text=(f":warning: `{lead_no}` 리드를 시트에서 읽지 못해 방문 취소를 처리하지 않았어요. "
                          f"잠시 뒤 [🗑️ 방문 취소]를 다시 눌러 주세요."))
            except Exception:
                pass
        return
    old_note = str(old_lead.get('상담 내용') or '').strip()
    initial = _slack_user_to_initial(client, user_id) or '-'
    cancel_date = datetime.now().strftime('%Y-%m-%d')
    appended_note = (
        f"{old_note}\n─────────\n"
        f"[방문 취소 {cancel_date} {initial}]\n{reason}"
    ).strip()

    # 1) 시트 상태='방문 취소' + 상담 내용 append (ETC- 는 Redis metadata 만 갱신)
    #    '공사 확정' 리드는 상태를 그대로 둔다 — 방문 일정만 취소한 것. 예전엔 공사 확정을 덮어써 리드-공사
    #    연결·계약 통계가 틀어지고, 되돌리기는 '방문 예약'으로 돌려 원래 상태가 사라졌다(11-16 A1)
    _old_status = str(old_lead.get('상태') or '').strip()
    _upd = {'상담 내용': appended_note}
    if _old_status != '공사 확정':
        _upd['상태'] = '방문 취소'
    try:
        _update_lead_dispatch(lead_no, _upd)
    except Exception as exc:
        # 시트에 못 썼는데 List·카드만 취소되면 캔버스1 에 취소된 방문이 남는다 — 멈추고 다시 누르게(11-16)
        logger.error(f"[SLACK/방문취소] 시트 update 실패 — 취소 처리 중단 ({lead_no}): {exc}",
                     exc_info=True)
        if _vc_rc is not None:
            try:
                _vc_rc.delete(f'visit_cancelled:{lead_no}')
            except Exception:
                pass
        if channel and user_id:
            try:
                client.chat_postEphemeral(
                    channel=channel, user=user_id,
                    text=(f":warning: `{lead_no}` 시트에 저장하지 못해 방문 취소를 처리하지 않았어요. "
                          f"잠시 뒤 [🗑️ 방문 취소]를 다시 눌러 주세요."))
            except Exception:
                pass
        return

    # 2) 슬랙 List 동기화 — 행 삭제
    _trigger_visit_list_webhook(
        'SLACK_VISIT_CANCEL_WEBHOOK_URL', lead_no, channel, message_ts,
    )

    # 3) 카드 회색 박스 chat.update — 취소 사유도 헤더 표시
    try:
        cancel_time = datetime.now().strftime('%Y.%m.%d. %H:%M')
        # 원본 카드 텍스트 조회 — 완료 카드와 동일한 회색 박스 스타일 위해
        # (2026-07-21: 이전엔 축약 정보만 담아 완료 카드와 비대칭이었음).
        original_text = ''
        try:
            rep = client.conversations_replies(
                channel=channel, ts=message_ts, limit=1, inclusive=True,
            )
            root = (rep.get('messages') or [{}])[0]
            for blk in root.get('blocks', []) or []:
                if blk.get('type') == 'section':
                    bt = (blk.get('text') or {}).get('text', '')
                    if bt:
                        original_text = bt
                        break
            if not original_text:
                original_text = root.get('text', '') or ''
        except Exception as _exc_repl:
            logger.debug(
                f"[SLACK/방문취소] 원본 카드 조회 실패, 재구성 fallback ({lead_no}): {_exc_repl}"
            )
        # 원본 없으면 시트 lead 로 축약 재구성 (fallback)
        if not original_text:
            lead = _find_lead_by_no(lead_no) or {}
            _visit_date = str(lead.get('방문 예정일', '')).strip().lstrip("'") or '-'
            _name = str(lead.get('고객명', '') or '').strip() or '-'
            _contact = str(lead.get('고객 연락처', '') or '').strip() or '-'
            from dashboard.services.lead_helpers import is_blank_address, ADDRESS_MISSING_LABEL
            _addr = str(lead.get('방문 주소', '') or '').strip()
            _addr = ADDRESS_MISSING_LABEL if is_blank_address(_addr) else _addr
            original_text = (
                f":bell: 방문 일정 취소 — `{lead_no}`\n"
                f"방문일 : {_visit_date}\n"
                f"이름 / 상호 : {_name}\n"
                f"연락처 : {_contact}\n"
                f"방문 주소 : {_addr}"
            )
        # `>` blockquote 마커·마크다운 강조·앞뒤 공백 정리 (완료 flow 와 동일)
        cleaned_lines = [ln.lstrip('>').lstrip() for ln in original_text.split('\n')]
        cleaned_lines = [ln.replace('*', '') for ln in cleaned_lines]
        clean_body = '\n'.join(cleaned_lines)
        clean_body = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', clean_body)
        # shortcode → unicode 변환 (코드 블록 안에서 :bell: 이 이모지로 렌더)
        try:
            from dashboard.blueprints.slack_helpers import _normalize_shortcodes_to_unicode
            clean_body = _normalize_shortcodes_to_unicode(clean_body)
        except Exception:
            pass
        new_text = (
            f"🚫 *방문 취소*  `{lead_no}`\n"
            f"취소자 : {initial}\n"
            f"취소 시간 : {cancel_time}\n"
            f"취소 사유 : {reason}\n"
            f"\n"
            f"```\n{clean_body}\n```"
        )
        new_blocks = [
            {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
            {
                "type": "actions",
                "elements": [
                    {
                        "type": "button",
                        "text": {"type": "plain_text",
                                 "text": "↩️ 취소 되돌리기", "emoji": True},
                        "style": "primary",
                        "value": lead_no,
                        "action_id": "visit_uncancel",
                        "confirm": {
                            "title": {"type": "plain_text",
                                      "text": "취소 되돌리기"},
                            "text": {"type": "plain_text",
                                     "text": "이 방문 취소를 되돌리시겠어요?"},
                            "confirm": {"type": "plain_text",
                                        "text": "되돌리기"},
                            "deny": {"type": "plain_text", "text": "닫기"},
                        },
                    },
                ],
            },
        ]
        client.chat_update(
            channel=channel, ts=message_ts, text=new_text, blocks=new_blocks,
        )
    except Exception as exc:
        logger.error(f"[SLACK/방문취소] 카드 update 실패 ({lead_no}): {exc}",
                     exc_info=True)

    # 4) 동행 매니저에게 v21 취소 알림 (취소자 제외)
    try:
        from dashboard.services.visit_assignment_sync import send_visit_cancel_notification
        threading.Thread(
            target=send_visit_cancel_notification,
            args=(lead_no, initial, reason),
            daemon=True,
        ).start()
    except Exception as exc:
        logger.warning(f"[SLACK/방문취소] 알림 예약 실패 ({lead_no}): {exc}")

    # 5) dm_sent flag 삭제 (변경 알림 오작동 방지)
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.delete(f'dm_sent:{lead_no}')
    except Exception:
        pass


def _process_visit_cancel(client, body) -> None:
    """(deprecated 2026-07-19) — 사유 입력 없이 즉시 취소하던 옛 flow.
    호환용으로 남김. 신규 clicks 는 _process_visit_cancel_confirmed 로 라우팅.
    """
    lead_no = body["actions"][0].get("value") or ''
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]
    if not lead_no:
        return

    # 1) 시트 상태='방문 취소' (2026-07-19 값 변경)
    try:
        _update_lead_dispatch(lead_no, {'상태': '방문 취소'})
    except Exception as exc:
        logger.error(f"[SLACK/방문취소] 시트 update 실패 ({lead_no}): {exc}",
                     exc_info=True)

    # 1-2) 슬랙 List 동기화 워크플로우 — 행 삭제
    _trigger_visit_list_webhook(
        'SLACK_VISIT_CANCEL_WEBHOOK_URL', lead_no, channel, message_ts,
    )

    # 2) 메시지 chat.update — 취소 양식
    try:
        initial = _slack_user_to_initial(client, user_id) or '-'
        cancel_time = datetime.now().strftime('%Y.%m.%d. %H:%M')

        # 원본 메시지의 blocks에서 section text 추출 (text 필드는 줄바꿈 깨질 위험)
        original_text = ''
        for blk in body["message"].get("blocks", []):
            if blk.get("type") == "section":
                bt = blk.get("text", {}).get("text", "")
                if bt:
                    original_text = bt
                    break
        if not original_text:
            original_text = body["message"].get("text", "")

        # 원본의 `>` blockquote 마커 제거 후 코드 블록으로 감싸기 — 흑백 회색 박스 표시
        cleaned_lines = [ln.lstrip('>').lstrip() for ln in original_text.split('\n')]
        # 마크다운 강조(*) 제거 — 코드 블록 안에서는 raw로 보이는 게 깔끔
        cleaned_lines = [ln.replace('*', '') for ln in cleaned_lines]
        clean_text = '\n'.join(cleaned_lines).strip()
        # Slack 저장 정규화로 :bell: 등 shortcode가 남아 코드블록 안에서 텍스트로 보이는 것 방지.
        from dashboard.blueprints.slack_helpers import _normalize_shortcodes_to_unicode
        clean_text = _normalize_shortcodes_to_unicode(clean_text)

        new_text = (
            f"🚫 *방문 취소*  `{lead_no}`\n"
            f"취소자 : {initial}\n"
            f"취소 시간 : {cancel_time}\n"
            f"\n"
            f"```\n{clean_text}\n```"
        )
        new_blocks = [
            {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
            {
                "type": "actions",
                "elements": [
                    {
                        "type": "button",
                        "text": {"type": "plain_text", "text": "↩️ 취소 되돌리기", "emoji": True},
                        "style": "primary",
                        "value": lead_no,
                        "action_id": "visit_uncancel",
                        "confirm": {
                            "title": {"type": "plain_text", "text": "취소 되돌리기"},
                            "text": {"type": "plain_text",
                                     "text": "이 방문 취소를 되돌리시겠어요?"},
                            "confirm": {"type": "plain_text", "text": "되돌리기"},
                            "deny": {"type": "plain_text", "text": "닫기"},
                        },
                    },
                ],
            },
        ]
        client.chat_update(
            channel=channel, ts=message_ts, text=new_text, blocks=new_blocks,
        )
    except Exception as exc:
        logger.error(f"[SLACK/방문취소] 메시지 update 실패 ({lead_no}): {exc}",
                     exc_info=True)

    # dm_sent flag 삭제 — 취소 후 변경 알림 오작동 방지 (2026-07-19)
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.delete(f'dm_sent:{lead_no}')
    except Exception:
        pass


def _visit_folder_initial(lead: dict) -> str:
    """방문 폴더 이니셜 = 담당자(영업 담당자 / 거래처류는 온라인 상담자) 기준.
    업로더는 방문자와 무관(방문 전 참고자료를 관리자·온라인 당번 등 누구나 올릴 수 있음)하므로
    쓰지 않는다. 담당자 못 찾으면 '' 반환 → 호출부에서 '미정' 처리."""
    def _c(v):
        s = str(v or '').strip()
        return '' if s in ('', '-', '미정') else s
    plat = str(lead.get('플랫폼', '')).strip()
    is_partner = plat in ('거래처', '기타', '소개')
    src = _c(lead.get('온라인 상담자')) if is_partner else _c(lead.get('영업 담당자'))
    if not src and not is_partner:
        src = _c(lead.get('온라인 상담자'))
    return _to_initial(src) if src else ''


def _visit_folder_location_lines(folder_name: str, folder_id: str) -> str:
    """방문 폴더 위치 안내 줄 — 탐색기 경로(구글 드라이브 데스크톱 동기화 경로) + 폴더 ID.
    사진 저장 답글·폴더 생성 답글 공용 (두 답글 형식 통일, 2026-10-13)."""
    win_base = os.getenv('GOOGLE_DRIVE_WINDOWS_BASE_PATH', '').strip()
    path = f"\n💻 *탐색기 경로* :\n```{win_base}\\{folder_name}```" if win_base else ''
    return f"{path}\n:id: *폴더 ID* (새 프로젝트 등록용) :\n```{folder_id}```"


def _visit_folder_created_text(folder_name: str, folder_id: str) -> str:
    """[방문 완료] 버튼으로 폴더를 미리 만들었을 때 스레드 안내 문구."""
    return (
        f":file_folder: 방문 폴더를 만들었어요.\n"
        f"📁 {folder_name}"
        f"{_visit_folder_location_lines(folder_name, folder_id)}\n"
        f">사무실에 돌아와 이 스레드에 사진을 올리면 위 폴더의 `현장사진`에 저장돼요.\n"
        f">폴더 이름은 드라이브에서 바꿔도 돼요. 폴더 ID로 연결돼 있어요."
    )


def _register_photo_reply_anchor(channel: str, thread_ts: str, reply_ts: str) -> bool:
    """폴더 안내 답글을 스레드의 '사진 저장 답글'로 등록(0장). 이미 사진 답글이 있으면 안 건드림.
    사진 처리(_process_visit_thread_files)는 이 키의 ts 답글을 고쳐 쓰므로 봇 답글이 스레드당 하나가 된다."""
    if not (channel and thread_ts and reply_ts):
        return False
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        key = f'visit_photo_reply:{channel}:{thread_ts}'
        if rc.exists(key):
            return False
        rc.hset(key, mapping={'ts': reply_ts, 'count': '0'})
        rc.expire(key, 60 * 60 * 24 * 30)
        return True
    except Exception as exc:
        logger.warning(f"[SLACK/방문완료] 폴더 안내 답글 등록 실패 ({thread_ts}): {exc}")
        return False


def _online_fallback_initial(lead: dict) -> str:
    """영업 담당자가 없어 온라인 상담자 이니셜로 만든 폴더의 그 이니셜 — 지금 영업 담당자가 따로 배정돼 있을 때만.
    거래처류는 원래 온라인 상담자 기준이라 해당 없음. 두 사람이 같으면 '' (바꿀 것 없음)."""
    def _c(v):
        s = str(v or '').strip()
        return '' if s in ('', '-', '미정') else s
    if str(lead.get('플랫폼', '')).strip() in ('거래처', '기타', '소개'):
        return ''
    sales, online = _c(lead.get('영업 담당자')), _c(lead.get('온라인 상담자'))
    if not (sales and online):
        return ''
    online_ini = _to_initial(online)
    return online_ini if online_ini != _to_initial(sales) else ''


def _maybe_fix_folder_initial(folder_id: str, current_name: str, lead: dict) -> str:
    """폴더명이 '(미정)'/'(미상)' 인데 담당자가 나중에 배정됐으면 담당자 이니셜로 1회 자동 교정.
    정상 이니셜은 절대 안 건드림(미정/미상 패턴일 때만). 성공 시 새 이름, 아니면 원래 이름 반환.
    (2026-08-27: 방문 전 참고자료 업로드로 담당자 미상 상태에서 폴더가 만들어지는 케이스 자동 보정)
    2026-11-02: 영업 담당자 없이 온라인 상담자 이니셜로 만든 폴더도 영업 담당자 배정 후 교정
      (L-04421: 메일 리드 사진을 KiKO 가 먼저 올려 '(KiKO)' 로 굳음). 맨 앞 괄호가 온라인 상담자 이니셜과
      정확히 같을 때만 — 손으로 바꾼 다른 이니셜은 그대로."""
    if not current_name:
        return current_name
    new_ini = _visit_folder_initial(lead)
    if not new_ini:
        return current_name  # 아직 담당자 없음 → 미정 유지
    if re.search(r'\((?:미정|미상)\)', current_name):
        new_name = re.sub(r'\((?:미정|미상)\)', f'({new_ini})', current_name, count=1)
    else:
        stale = _online_fallback_initial(lead)
        m = re.match(r'^([^()]*)\(([^()]*)\)', current_name)
        if not (stale and m and m.group(2) == stale):
            return current_name
        new_name = f'{m.group(1)}({new_ini})' + current_name[m.end():]
    if new_name == current_name:
        return current_name
    try:
        from dashboard.utils.google_drive import rename_folder
        if rename_folder(folder_id, new_name):
            logger.info(f"[SLACK/방문 폴더] 담당자 확정 자동 교정: {current_name!r} → {new_name!r}")
            return new_name
    except Exception as exc:
        logger.warning(f"[SLACK/방문 폴더] 폴더명 자동 교정 실패 ({folder_id}): {exc}")
    return current_name


def _ensure_visit_folder(
    client, lead_no: str,
    channel: str = '', thread_ts: str = '',
    uploader_id: str = '', root_text: str = '',
    caption: str = '',
) -> Optional[dict]:
    """방문 lead 폴더 확보 (조회 or 생성) — 완료 버튼 & 사진 첨부 공용.

    우선순위 (2026-07-24 투 트랙 도입):
      1. Redis `visit_folder:{lead_no}` → folder_id 사용 (이름 재계산 X)
      2. 시트 P열 폴더 ID → folder_id 사용 (Redis 재저장)
      3. 둘 다 없음 → 이름 계산 (기존 규칙) + find_or_create_folder + Redis + P열 write

    folder_id 로 접근하므로 매니저가 Drive 에서 폴더명 수정해도 그대로 사용.
    folder_id 유효성 (삭제·이동) 은 get_folder_name 으로 검증 → 실패 시 신규 생성 fallback.

    ETC- 리드는 폴더 skip (기타 방문은 후속 관리 안 함).

    Returns:
        {
            'lead_folder_id': str,
            'lead_folder_link': str,     # webViewLink (created_now=True 일 때만 신뢰)
            'folder_name': str,          # Drive 실제 이름 or 재계산 이름
            'prefix': str, 'initial': str, 'address': str, 'date': str,
            'created_now': bool,         # 이번 호출로 만들어졌는지
            'source': str,               # 'redis' / 'sheet' / 'new'
        }
        or None (ETC 리드 or 설정 미비)
    """
    if _is_etc_lead(lead_no):
        return None

    parent_id = os.getenv('GOOGLE_DRIVE_VISIT_FOLDER_ID', '').strip()
    if not parent_id:
        logger.warning("[SLACK/방문 폴더] GOOGLE_DRIVE_VISIT_FOLDER_ID 미설정")
        return None

    from dashboard.utils.google_drive import find_or_create_folder, get_folder_name
    from dashboard.utils.redis_client import get_redis_client as _get_rc

    lead = _find_lead_by_no(lead_no) or {}

    # 1) Redis 매핑 → 유효성 검증 후 사용
    rc = None
    try:
        rc = _get_rc().redis
        cached_id = rc.get(f'visit_folder:{lead_no}')
        if isinstance(cached_id, bytes):
            cached_id = cached_id.decode()
        if cached_id:
            name = get_folder_name(cached_id)
            if name:
                name = _maybe_fix_folder_initial(cached_id, name, lead)  # 담당자 확정 시 (미정)→담당자 자동 교정
                return {
                    'lead_folder_id': cached_id,
                    'lead_folder_link': f'https://drive.google.com/drive/folders/{cached_id}',
                    'folder_name': name,
                    'prefix': '', 'initial': '', 'address': '', 'date': '',
                    'created_now': False,
                    'source': 'redis',
                }
            logger.info(
                f'[SLACK/방문 폴더] {lead_no} Redis folder_id 접근 실패 → 시트/신규 fallback'
            )
    except Exception as exc:
        logger.warning(f'[SLACK/방문 폴더] Redis 조회 실패 ({lead_no}): {exc}')

    # 2) 시트 P열 → 유효성 검증 후 사용 + Redis 재저장
    sheet_folder_id = str(lead.get('폴더 ID', '') or '').strip()
    if sheet_folder_id:
        name = get_folder_name(sheet_folder_id)
        if name:
            name = _maybe_fix_folder_initial(sheet_folder_id, name, lead)  # 담당자 확정 시 (미정)→담당자 자동 교정
            try:
                if rc is not None:
                    rc.set(
                        f'visit_folder:{lead_no}', sheet_folder_id,
                        ex=60 * 60 * 24 * 180,
                    )
            except Exception:
                pass
            return {
                'lead_folder_id': sheet_folder_id,
                'lead_folder_link': f'https://drive.google.com/drive/folders/{sheet_folder_id}',
                'folder_name': name,
                'prefix': '', 'initial': '', 'address': '', 'date': '',
                'created_now': False,
                'source': 'sheet',
            }
        logger.info(
            f'[SLACK/방문 폴더] {lead_no} 시트 P열 folder_id 접근 실패 → 신규 생성'
        )

    # 3) 신규 생성 — 이름 계산 (기존 로직 재사용)
    if not lead:
        # 리드 조회 실패 상태에서 만들면 '(미정) 주소 미상 날짜' 같은 이름이 되고,
        # find_or_create_folder 가 같은 이름을 재사용해 그날 여러 현장 사진이 한 폴더로 섞인다
        # (2026-10-13 Redis 장애 중 9건). 기존 폴더 ID 도 모르는 상태라 만들지 않는다.
        logger.error(f'[SLACK/방문 폴더] {lead_no} 리드 조회 실패 — 폴더 생성 보류')
        return None

    def _clean(v):
        s = str(v or '').strip()
        return '' if s in ('', '-', '미정') else s

    lead_platform = str(lead.get('플랫폼', '')).strip()
    _is_partner = lead_platform in ('거래처', '기타', '소개')
    if _is_partner:
        source_name = _clean(lead.get('온라인 상담자'))
    else:
        source_name = _clean(lead.get('영업 담당자'))
    initial = _to_initial(source_name) if source_name else ''

    # 2026-08-27: 업로더는 방문자와 무관(방문 전 참고자료를 관리자·온라인 당번 등 누구나 올릴 수
    # 있음)하므로 이니셜 근거로 쓰지 않는다. 담당자(영업/온라인상담자) 기준만 사용.
    if not initial and not _is_partner:
        m_source = _clean(lead.get('온라인 상담자'))
        if m_source:
            initial = _to_initial(m_source)

    # 담당자(영업/온라인상담자) 없으면 '미정'. 등록자는 방문 담당자가 아니므로 이니셜로 쓰지 않는다.
    #   (등록자 폴백 제거: 전화 리드 등 담당자 미배정 시 (미정)으로 두면, 담당자 배정 후 폴더
    #    재사용(사진/방문완료) 시 _maybe_fix_folder_initial 이 자동 교정. 폴백을 쓰면 (미정)이 안 돼
    #    교정 대상에서 빠져 등록자 이니셜로 굳어버림.)
    initial = initial or '미정'

    visit_address = str(lead.get('방문 주소', '') or '').strip()
    if not visit_address or visit_address == '-':
        visit_address = '주소 미상'

    today_str = datetime.now().strftime('%y.%m.%d')
    _DEFAULT_PLATFORMS = {'홈페이지', '전화', '카카오톡', '채널톡'}
    prefix = f"{lead_platform} " if (lead_platform and lead_platform not in _DEFAULT_PLATFORMS) else ''

    folder_name = f"{prefix}({initial}) {visit_address} {today_str}"
    folder_name = re.sub(r'[\\/:*?"<>|]', '', folder_name).strip()

    lead_folder = find_or_create_folder(folder_name, parent_id)
    if not lead_folder:
        logger.error(f"[SLACK/방문 폴더] lead 폴더 생성/조회 실패: {folder_name}")
        return None

    # Redis + P열 write
    try:
        if rc is not None:
            rc.set(f'visit_folder:{lead_no}', lead_folder['id'], ex=60 * 60 * 24 * 180)
    except Exception as exc:
        logger.warning(f'[SLACK/방문 폴더] Redis 저장 실패 ({lead_no}): {exc}')
    try:
        _update_lead_dispatch(lead_no, {'폴더 ID': lead_folder['id']})
        logger.info(
            f"[SLACK/방문 폴더] 신규 생성: {lead_no} → {folder_name} "
            f"({lead_folder['id']})"
        )
    except Exception as exc:
        logger.warning(f'[SLACK/방문 폴더] P열 저장 실패 ({lead_no}): {exc}')

    return {
        'lead_folder_id': lead_folder['id'],
        'lead_folder_link': lead_folder.get('webViewLink', ''),
        'folder_name': folder_name,
        'prefix': prefix, 'initial': initial,
        'address': visit_address, 'date': today_str,
        'created_now': True,
        'source': 'new',
    }


_PHOTO_RETRY_DELAYS = (90, 300)   # 드라이브 요청 한도는 보통 1~2분이면 풀린다


def _retry_visit_photos_later(client, event, lead_no) -> int:
    """'현장사진' 폴더를 못 만들어 사진을 하나도 못 올렸을 때 같은 첨부를 자동으로 다시 저장.
    (2026-10-27 L-04377: 드라이브 요청 한도로 폴더 만들기가 막혔는데 답글도 재시도도 없어 사진이 빠짐.)
    첫 실패면 스레드에 안내, 정해진 횟수를 넘기면 다시 올려 달라고 안내. Returns 이번이 몇 번째 실패인지."""
    channel, thread_ts = event.get('channel', ''), event.get('thread_ts', '')
    n = 1
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        key = f"photo_folder_retry:{channel}:{event.get('ts') or thread_ts}"
        n = int(rc.incr(key))
        rc.expire(key, 3600)
    except Exception:
        pass
    if n <= len(_PHOTO_RETRY_DELAYS):
        if n == 1:
            try:
                client.chat_postMessage(
                    channel=channel, thread_ts=thread_ts,
                    text=(":hourglass_flowing_sand: 구글 드라이브가 잠시 요청을 막아 사진 저장이 늦어지고 있어요. "
                          "몇 분 안에 자동으로 다시 저장해요."))
            except Exception:
                pass
        t = threading.Timer(_PHOTO_RETRY_DELAYS[n - 1], _process_visit_thread_files, args=(client, event))
        t.daemon = True
        t.start()
        logger.warning(f"[SLACK/방문 사진] {lead_no} 현장사진 폴더 실패 {n}회 — {_PHOTO_RETRY_DELAYS[n - 1]}s 뒤 다시 저장")
    else:
        try:
            client.chat_postMessage(
                channel=channel, thread_ts=thread_ts,
                text=(":warning: 사진을 드라이브에 저장하지 못했어요. "
                      "같은 사진을 이 스레드에 다시 올려 주세요."))
        except Exception:
            pass
        logger.error(f"[SLACK/방문 사진] {lead_no} 현장사진 폴더 {n}회 실패 — 재업로드 안내")
    return n


def _process_visit_thread_files(client, event) -> None:
    """#방문_일정 카드 thread에 첨부된 파일을 구글 드라이브로 업로드.

    폴더명: "{lead_no}_{고객명}_{방문일}" — parent는 GOOGLE_DRIVE_VISIT_FOLDER_ID
    1. thread root 메시지에서 lead_no 추출
    2. lead 정보로 폴더명 생성 (있으면 재사용)
    3. 슬랙 file URL에서 다운로드 → 드라이브 업로드
    4. thread에 답글: "사진 N장 드라이브에 저장 + 폴더 링크"
    """
    channel = event.get("channel", "")
    thread_ts = event.get("thread_ts", "")
    files = event.get("files") or []
    if not channel or not thread_ts or not files:
        return

    # 1) thread root에서 lead_no 추출
    try:
        resp = client.conversations_replies(
            channel=channel, ts=thread_ts, limit=1, inclusive=True,
        )
        msgs = resp.get("messages") or []
        if not msgs:
            return
        root_text = msgs[0].get("text", "")
        for blk in msgs[0].get("blocks", []):
            if blk.get("type") == "section" and \
                    blk.get("text", {}).get("type") == "mrkdwn":
                root_text = blk["text"].get("text", "") + "\n" + root_text
                break
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] thread root 조회 실패: {exc}")
        return

    # L-XXXXX (정상 리드) 또는 ETC-xxxxxx (기타 방문 pseudo lead)
    m = re.search(r'L-\d{5}|ETC-[a-f0-9]{6}', root_text)
    if not m:
        logger.info("[SLACK/방문 사진] thread root에 lead_no 없음 — 스킵")
        return
    lead_no = m.group(0)

    # 기타 방문 (ETC-xxx) 은 사후관리/A/S 임시 방문 — 폴더 생성/Drive 저장 skip.
    # 안내 답글도 없음 (사진마다 답글 뜨는 게 노이즈, 카드 헤더의 ETC- 로
    # 매니저는 이미 기타 방문임을 인식).
    if _is_etc_lead(lead_no):
        logger.info(f"[SLACK/방문 사진] {lead_no} 기타 방문 — 폴더 저장 skip (조용히)")
        return

    # Race condition 방어 (2026-07-10)
    # 두 매니저가 동시에 같은 lead thread 에 사진 첨부 시 각 daemon 스레드가 동시에
    # find_or_create_folder 를 호출 → Google Drive eventual consistency 로 폴더 중복 생성.
    # TTL 은 파일 개수에 비례 (2026-07-14) — 대형 현장 50~60장 이슈 대응.
    # 파일당 다운로드 20초 timeout + Drive upload = 최악 ~10초/장, 여유롭게 4초/장.
    from dashboard.utils.redis_client import get_redis_client as _get_rc
    _lock_key = f'visit_photo_lock:{lead_no}'
    _lock_ttl = min(600, 30 + len(files) * 4)  # 1장=34s, 60장=270s, 상한 10분
    # 락 대기 (spin-wait) — 처리 중이면 skip 대신 대기했다가 획득. 매니저가 사진
    # 배치를 연속으로 올리는 UX 지원 (2026-07-15). 최대 5분 대기.
    _rc_lock = None
    _got_lock = False
    try:
        _rc_lock = _get_rc().redis
        _wait_start = time.time()
        _max_wait = 300  # 5분
        while True:
            _got_lock = _rc_lock.set(_lock_key, '1', nx=True, ex=_lock_ttl)
            if _got_lock:
                break
            if time.time() - _wait_start > _max_wait:
                logger.warning(
                    f'[SLACK/방문 사진] {lead_no} 락 대기 {_max_wait}s 초과 — skip'
                )
                return
            time.sleep(2)
        _wait_elapsed = time.time() - _wait_start
        if _wait_elapsed > 1:
            logger.info(
                f'[SLACK/방문 사진] {lead_no} 락 대기 {_wait_elapsed:.0f}s 후 획득'
            )
    except Exception as exc:
        logger.warning(f'[SLACK/방문 사진] 락 획득 실패 — 계속 진행: {exc}')
        _rc_lock = None

    # 2) lead 폴더 확보 — helper 로 위임 (Redis→P열→신규 순위, 이름 무관 folder_id 재사용)
    uploader_id = (event.get('user') or '').strip() if isinstance(event, dict) else ''
    caption = (event.get('text') or '').strip()
    location = ''
    if caption and '\n' not in caption and len(caption) <= 30:
        location = re.sub(r'[\\/:*?"<>|]', '', caption).strip()

    _folder_info = _ensure_visit_folder(
        client, lead_no,
        channel=channel, thread_ts=thread_ts,
        uploader_id=uploader_id, root_text=root_text,
        caption=caption,
    )
    if not _folder_info:
        logger.error(f"[SLACK/방문 사진] {lead_no} lead 폴더 확보 실패 — skip")
        if not _is_etc_lead(lead_no):
            try:  # 조용히 넘어가면 사진이 저장 안 된 줄 모름
                client.chat_postMessage(
                    channel=channel, thread_ts=thread_ts,
                    text=(":warning: 리드 정보를 불러오지 못해 사진을 드라이브에 저장하지 못했어요. "
                          "잠시 뒤 같은 사진을 이 스레드에 다시 올려 주세요."),
                )
            except Exception:
                pass
        return

    from dashboard.utils.google_drive import find_or_create_folder, upload_file, list_folder_filenames
    lead_folder = {
        'id': _folder_info['lead_folder_id'],
        'webViewLink': _folder_info['lead_folder_link'],
    }
    folder_name = _folder_info['folder_name']
    # helper 는 신규 생성 시에만 prefix/initial/address/date 채움. 사후 첨부는 빈값.
    prefix = _folder_info.get('prefix', '')
    initial = _folder_info.get('initial', '')
    visit_address = _folder_info.get('address', '')
    today_str = _folder_info.get('date', '')

    # 3) lead 폴더 안에 '현장사진' 서브폴더 (사진 첨부 시점에만 생성)
    photo_folder = find_or_create_folder('현장사진', lead_folder['id'])
    if not photo_folder:
        logger.error(f"[SLACK/방문 사진] '현장사진' 서브폴더 생성/조회 실패")
        if _rc_lock is not None and _got_lock:        # 다시 시도가 락을 기다리지 않게
            try:
                _rc_lock.delete(_lock_key)
            except Exception:
                pass
        _retry_visit_photos_later(client, event, lead_no)
        return

    # caption(위치) 있으면 현장사진/{위치}/ 서브폴더 생성, 없으면 현장사진/ 직접
    if location:
        location_folder = find_or_create_folder(location, photo_folder['id'])
        if location_folder:
            folder_id = location_folder['id']
        else:
            folder_id = photo_folder['id']
    else:
        folder_id = photo_folder['id']
    folder_link = lead_folder.get('webViewLink', '')

    bot_token = os.getenv('SLACK_VISIT_BOT_TOKEN', '').strip()
    if not bot_token:
        bot_token = os.getenv('SLACK_BOT_TOKEN', '').strip()

    # 방문 사진 최대 100MB (동영상까지 고려). 대용량 파일 다운로드는 메모리·타임아웃 위험.
    _MAX_PHOTO_BYTES = 100 * 1024 * 1024

    # 진행 답글 (2026-07-14) — 대형 현장 50~60장 시 몇 분간 침묵 → 매니저 재업로드 사고 방지.
    # 4장 이상만 켜서 소량 배치 노이즈 억제. 완료 시 이 메시지를 최종 요약으로 update.
    _total = len(files)
    _progress_ts = None
    _progress_owned = False  # 이번 배치가 새로 post 한 답글인지 (재사용이면 False)
    # 스레드당 답글 하나만 유지 — 이미 답글(이전 배치의 진행/최종)이 있으면 재사용해
    # in-place update. 배치마다 새 답글을 올렸다 지우면 팔로워에게 '누가 보냈는지 모를
    # 빈 스레드 알림'(삭제된 유령 메시지)이 쌓임. 재사용하면 지울 일이 없어 유령 0. (2026-08-12)
    _cumul_key_e = f'visit_photo_reply:{channel}:{thread_ts}'
    try:
        from dashboard.utils.redis_client import get_redis_client as _get_rc_e
        _ex_ts = _get_rc_e().redis.hget(_cumul_key_e, 'ts')
        _ex_ts = _ex_ts.decode() if isinstance(_ex_ts, bytes) else (_ex_ts or '')
    except Exception:
        _ex_ts = ''
    if _ex_ts:
        # 기존 답글 재사용 — 새 답글 post 안 함 (삭제 불필요 → 유령 알림 방지)
        _progress_ts = _ex_ts
        if _total >= 4:
            try:
                client.chat_update(
                    channel=channel, ts=_progress_ts,
                    text=f":hourglass_flowing_sand: 사진 저장 중... (0/{_total})")
            except Exception as exc:
                logger.warning(f"[SLACK/방문 사진] 진행 답글 재사용 실패: {exc}")
                _progress_ts = None
    if not _progress_ts and _total >= 4:
        try:
            _progress_resp = client.chat_postMessage(
                channel=channel, thread_ts=thread_ts,
                text=f":hourglass_flowing_sand: 사진 저장 중... (0/{_total})",
                unfurl_links=False,
            )
            _progress_ts = _progress_resp.get('ts')
            _progress_owned = bool(_progress_ts)
            # 새 답글 ts 즉시 기록 → 동시/후속 배치가 이 답글을 재사용(새 답글 X)
            if _progress_ts:
                try:
                    from dashboard.utils.redis_client import get_redis_client as _get_rc_s
                    _rc_s = _get_rc_s().redis
                    _rc_s.hset(_cumul_key_e, 'ts', _progress_ts)
                    _rc_s.expire(_cumul_key_e, 60 * 60 * 24 * 7)
                except Exception:
                    pass
        except Exception as exc:
            logger.warning(f"[SLACK/방문 사진] 진행 답글 post 실패: {exc}")

    # 배치 상태 Redis 기록 — 업로드 hang·재시작으로 루프가 끊겨도 남은 파일을 복구할 수
    # 있게 {folder_id, 파일목록(name·url·mime)} 저장. 정상 완료 시 삭제. (2026-08-12)
    # (기존 복구는 conversations.history 에서 '저장 중' 스레드 답글을 찾았으나 history 는
    #  스레드 답글을 안 돌려줘 한 번도 작동 못 함 → Redis 기반으로 대체.)
    _batch_key = f"photo_batch:{channel}:{event.get('ts') or thread_ts}"
    try:
        from dashboard.utils.redis_client import get_redis_client as _get_rc_b
        _get_rc_b().redis.set(_batch_key, json.dumps({
            'channel': channel, 'thread_ts': thread_ts, 'folder_id': folder_id,
            'reply_ts': _progress_ts or '',
            'files': [{'name': f.get('name') or f.get('title') or '',
                       'url': f.get('url_private_download') or f.get('url_private') or '',
                       'mime': f.get('mimetype') or 'image/jpeg'} for f in files],
            'created': time.time(),
            # 재시작이 루프 뒤 단계(최종 답글·방문 완료)까지 끊어도 복구가 마무리하도록 (2026-10-22)
            'lead_no': lead_no, 'user': uploader_id,
            'lead_folder_id': lead_folder['id'], 'photo_folder_id': photo_folder['id'],
            'folder_name': folder_name, 'location': location,
        }), ex=2 * 86400)
    except Exception as _bexc:
        logger.warning(f"[SLACK/방문 사진] 배치 상태 기록 실패: {_bexc}")

    def _batch_update(**fields):
        """배치 기록 갱신 — replied(최종 답글 끝남)·done(루프 뒤 단계까지 끝남)."""
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_u
            _rcu = _get_rc_u().redis
            _raw = _rcu.get(_batch_key)
            if _raw:
                _d = json.loads(_raw.decode() if isinstance(_raw, bytes) else _raw)
                _d.update(fields)
                _rcu.set(_batch_key, json.dumps(_d), ex=2 * 86400)
        except Exception:
            pass

    def _batch_finished():
        """루프 뒤 단계(답글·방문 완료)까지 끝남 → 실패 0 이면 배치 삭제, 실패가 있으면 done 표시
        (복구는 빠진 파일만 다시 올림). 그 전에 재시작이 끊으면 키가 남아 복구가 마무리한다."""
        if failed:
            _batch_update(done=True)
            return
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_d
            _get_rc_d().redis.delete(_batch_key)
        except Exception:
            pass

    # 멱등 dedup — 이미 폴더에 있는 파일명은 재업로드 skip (중복 file_shared 이벤트·
    # 재처리·재시작 복구 시 중복 방지, 2026-07-30)
    _existing_names = list_folder_filenames(folder_id)
    uploaded = 0
    skipped_oversize = 0
    failed = 0
    dup_skipped = 0
    for _idx, f in enumerate(files, 1):
        download_url = f.get('url_private_download') or f.get('url_private')
        if not download_url:
            failed += 1
            continue
        filename = f.get('name') or f.get('title') or f'photo_{f.get("id","unknown")}.jpg'
        mimetype = f.get('mimetype') or 'application/octet-stream'

        # 이미 폴더에 있으면 재업로드 skip (멱등) — 저장된 것으로 카운트
        if filename in _existing_names:
            uploaded += 1
            dup_skipped += 1
            if _progress_ts and (_idx % 5 == 0 or _idx == _total):
                try:
                    client.chat_update(
                        channel=channel, ts=_progress_ts,
                        text=f":hourglass_flowing_sand: 사진 저장 중... ({_idx}/{_total})")
                except Exception:
                    pass
            continue

        # 사전 크기 차단: Slack file object 의 size 필드 (bytes)
        size_hint = f.get('size') or 0
        if size_hint and size_hint > _MAX_PHOTO_BYTES:
            logger.warning(
                f"[SLACK/방문 사진] 파일 크기 초과 skip: "
                f"{filename} = {size_hint / 1024 / 1024:.1f}MB > 100MB"
            )
            skipped_oversize += 1
        else:
            try:
                req = urllib.request.Request(
                    download_url,
                    headers={'Authorization': f'Bearer {bot_token}'},
                )
                with urllib.request.urlopen(req, timeout=20) as r:
                    # Content-Length 이차 차단
                    try:
                        length = int(r.headers.get('Content-Length', '0'))
                    except (TypeError, ValueError):
                        length = 0
                    _too_big = False
                    if length and length > _MAX_PHOTO_BYTES:
                        logger.warning(
                            f"[SLACK/방문 사진] Content-Length 초과 skip: "
                            f"{filename} = {length / 1024 / 1024:.1f}MB"
                        )
                        skipped_oversize += 1
                        _too_big = True
                        content = None
                    else:
                        # 스트림 상한
                        content = r.read(_MAX_PHOTO_BYTES + 1)
                        if len(content) > _MAX_PHOTO_BYTES:
                            logger.warning(
                                f"[SLACK/방문 사진] 스트림 크기 초과 skip: "
                                f"{filename} > 100MB"
                            )
                            skipped_oversize += 1
                            _too_big = True
                if not _too_big and content is not None:
                    if upload_file(folder_id, filename, content, mimetype=mimetype):
                        uploaded += 1
                    else:
                        failed += 1
            except Exception as exc:
                failed += 1
                logger.error(
                    f"[SLACK/방문 사진] 다운로드/업로드 실패 ({filename}): {exc}",
                    exc_info=True,
                )

        # 진행 업데이트 — 5장마다 or 마지막 파일
        if _progress_ts and (_idx % 5 == 0 or _idx == _total):
            try:
                client.chat_update(
                    channel=channel, ts=_progress_ts,
                    text=(
                        f":hourglass_flowing_sand: 사진 저장 중... ({_idx}/{_total})"
                    ),
                )
            except Exception:
                pass  # 진행 표시 실패는 무시

    # 배치 기록은 루프 뒤 단계(최종 답글·방문 완료)까지 끝난 뒤 정리(_batch_finished) — 루프 직후
    #   지우면 그 사이 재시작 때 답글이 '저장 중'으로 남고 방문 완료도 빠졌다 (2026-10-22 L-04307).

    if uploaded == 0:
        # 최종 실패 안내 — 진행 답글이 있으면 그걸로 update, 없으면 새 답글.
        _reason_bits = []
        if failed:
            _reason_bits.append(f"실패 {failed}장")
        if skipped_oversize:
            _reason_bits.append(f"크기 초과 스킵 {skipped_oversize}장")
        _reason = ' / '.join(_reason_bits) or '알 수 없는 원인'
        _err_text = (
            f":x: 사진 저장 실패 — 모두 처리되지 않았어요 ({_reason}).\n"
            f"잠시 후 다시 시도해 주세요."
        )
        try:
            # 재사용한 답글(이전 배치의 성공 메시지)은 에러로 덮어쓰지 않음 — 새 답글로 안내
            if _progress_ts and _progress_owned:
                client.chat_update(channel=channel, ts=_progress_ts, text=_err_text)
            else:
                client.chat_postMessage(
                    channel=channel, thread_ts=thread_ts, text=_err_text,
                    unfurl_links=False,
                )
        except Exception as exc:
            logger.warning(f"[SLACK/방문 사진] 실패 답글 전송 실패: {exc}")
        if failed == 0:   # 크기 초과뿐 — 다시 올릴 게 없음. 실패가 있으면 키를 남겨 복구가 재시도·마무리
            _batch_finished()
        return

    # 4) thread → folder 매핑 저장 (상호명 답글로 폴더명 갱신용, TTL 30일)
    # visit_folder:{lead_no} 역인덱스 + P열 write 는 _ensure_visit_folder 안에서 이미 완료.
    # 여기서는 thread 컨텍스트 (photo_folder_id 포함) 만 저장.
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        key = f"visit_thread:{channel}:{thread_ts}"
        rc.hset(key, mapping={
            'lead_folder_id': lead_folder['id'],
            'photo_folder_id': photo_folder['id'],
            'prefix': prefix,
            'initial': initial,
            'address': visit_address,
            'date': today_str,
            'shop_name': '',
        })
        rc.expire(key, 60 * 60 * 24 * 30)
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] Redis 매핑 저장 실패: {exc}")

    # 5) thread 답글 (debounce)
    # 매니저가 배치 여러 번 올릴 때 마지막 배치 이후 15초 조용하면 그때 발송.
    # 그 사이 새 배치 도착 시 tick 갱신 → 이번 답글 skip → 마지막 배치가 발송.
    # 사진 upload 완료가 봇 event 도착보다 느려서 답글이 사진들 사이에 끼는
    # UX 방지 (2026-07-15).
    _DEBOUNCE_SEC = 15
    try:
        from dashboard.utils.redis_client import get_redis_client as _get_rc_deb
        _rc_deb = _get_rc_deb().redis
        _debounce_key = f'photo_reply_debounce:{lead_no}'
        _my_tick = f"{time.time():.6f}"
        _rc_deb.set(_debounce_key, _my_tick, ex=60)
        time.sleep(_DEBOUNCE_SEC)
        _current = _rc_deb.get(_debounce_key)
        _current_str = _current.decode() if isinstance(_current, bytes) else (_current or '')
        if _current_str != _my_tick:
            logger.info(
                f"[SLACK/방문 사진] {lead_no} 다른 배치가 이후 도착 — 이번 답글 skip"
            )
            # 진행 답글은 삭제하지 않음 — 스레드당 답글 하나를 재사용하므로 마지막
            # 배치가 이 답글을 최종 요약으로 update 함. (삭제 시 유령 알림 발생, 2026-08-12)
            # 자동 완료 처리도 skip (마지막 배치가 담당)
            _batch_update(replied=True)
            _batch_finished()
            try:
                if _rc_lock:
                    _rc_lock.delete(_lock_key)
            except Exception:
                pass
            return
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] debounce 실패, 즉시 답글 진행: {exc}")

    try:
        # 부분 실패 표기 (일부 성공, 일부 실패/스킵)
        _partial_bits = []
        if failed:
            _partial_bits.append(f":x: 실패 {failed}장")
        if skipped_oversize:
            _partial_bits.append(f":warning: 스킵 {skipped_oversize}장 (100MB 초과)")
        _partial_line = ('\n' + ' · '.join(_partial_bits)) if _partial_bits else ''

        # 누적 카운트 — 같은 스레드 이전 배치 답글이 있으면 그 답글 update
        # (매니저가 10장씩 나눠 여러 배치 올려도 답글은 하나만 유지, 카운트 누적)
        _cumul_key = f'visit_photo_reply:{channel}:{thread_ts}'
        _prev_ts = ''
        _cumul_uploaded = uploaded
        try:
            from dashboard.utils.redis_client import get_redis_client
            _rc_reply = get_redis_client().redis
            _prev_raw = _rc_reply.hgetall(_cumul_key) or {}
            _prev = {
                (k.decode() if isinstance(k, bytes) else k):
                (v.decode() if isinstance(v, bytes) else v)
                for k, v in _prev_raw.items()
            }
            _prev_ts = _prev.get('ts', '')
            if _prev_ts:
                try:
                    _cumul_uploaded = int(_prev.get('count', '0')) + uploaded
                except ValueError:
                    _cumul_uploaded = uploaded
        except Exception as exc:
            logger.warning(f"[SLACK/방문 사진] 누적 카운트 조회 실패: {exc}")
            _rc_reply = None

        reply_text = _visit_photo_reply_text(
            _cumul_uploaded, folder_name, lead_folder['id'], location, _partial_line)

        # 우선순위: 이전 배치 답글 > 이번 진행 답글 > 새 답글
        _final_reply_ts = ''
        _sent = False
        if _prev_ts:
            try:
                client.chat_update(channel=channel, ts=_prev_ts, text=reply_text)
                _final_reply_ts = _prev_ts
                _sent = True
                # 진행 답글이 있으면 삭제 (누적 답글로 통합)
                if _progress_ts and _progress_ts != _prev_ts:
                    try:
                        client.chat_delete(channel=channel, ts=_progress_ts)
                    except Exception:
                        pass
            except Exception as exc:
                logger.warning(
                    f"[SLACK/방문 사진] 이전 답글 update 실패, 새 답글로 fallback: {exc}"
                )
        if not _sent and _progress_ts:
            try:
                client.chat_update(channel=channel, ts=_progress_ts, text=reply_text)
                _final_reply_ts = _progress_ts
                _sent = True
            except Exception as exc:
                logger.warning(
                    f"[SLACK/방문 사진] 진행 답글 update 실패, 새 답글로 fallback: {exc}"
                )
        if not _sent:
            try:
                resp = client.chat_postMessage(
                    channel=channel, thread_ts=thread_ts, text=reply_text,
                    unfurl_links=False,
                )
                if resp and resp.get('ts'):
                    _final_reply_ts = resp['ts']
            except Exception as exc:
                logger.warning(
                    f"[SLACK/방문 사진] 새 답글 발송 실패: {exc}"
                )

        # 누적 상태 Redis 저장 (다음 배치에서 이 답글 update)
        if _final_reply_ts and _rc_reply is not None:
            try:
                _rc_reply.hset(_cumul_key, mapping={
                    'ts': _final_reply_ts,
                    'count': str(_cumul_uploaded),
                })
                _rc_reply.expire(_cumul_key, 60 * 60 * 24 * 30)
            except Exception as exc:
                logger.warning(f"[SLACK/방문 사진] 누적 카운트 저장 실패: {exc}")
        if _final_reply_ts:
            _batch_update(replied=True)   # 복구가 마무리할 때 장수를 두 번 더하지 않게
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] thread 답글 실패: {exc}")

    # 6) 자동 방문 완료 처리 — 현장 사진 첨부 = 방문 다녀옴 = 완료 (매니저 UX).
    # Redis flag 로 중복 방지 (여러 배치 첨부 시 첫 배치에만 완료 트리거).
    # 현장 사진(JPG/HEIC)이 없는 배치(PNG 캡처·PDF·DWG 등 도면·참고자료)는 드라이브
    #   저장·폴더 생성만 하고 완료하지 않음 (2026-10-20 L-04289 당일 평면도 캡처 오완료).
    if not _has_site_photo(files):
        logger.info(f"[SLACK/자동완료] {lead_no} 현장 사진 없음(참고자료만) — 폴더 저장만, 완료 skip")
    else:
        try:
            _auto_complete_visit_from_photo(
                client, channel=channel, thread_ts=thread_ts, lead_no=lead_no,
                event_user_id=event.get('user', ''),
            )
        except Exception as exc:
            logger.warning(f"[SLACK/방문 사진] 자동 방문 완료 처리 실패 ({lead_no}): {exc}")
    _batch_finished()

    # 7) 락 해제 — 이후 첨부는 즉시 처리 가능하도록 (자연 만료 60초 대신 즉시)
    try:
        if _rc_lock:
            _rc_lock.delete(_lock_key)
    except Exception:
        pass


def _visit_photo_reply_text(count, folder_name, lead_folder_id, location='', partial_line='') -> str:
    """방문 사진 저장 최종 답글 — 저장 루프·재시작 복구(_finish_photo_batch) 공용."""
    location_suffix = f" → 현장사진/{location}" if location else ''
    return (
        f":file_folder: 사진 {count}장을 드라이브에 저장했어요{location_suffix}.\n"
        f"📁 {folder_name}"
        f"{partial_line}"
        f"{_visit_folder_location_lines(folder_name, lead_folder_id)}\n"
        f">*상호명 추가* : 답글에 \"상호 OOO\" 입력\n"
        f">*위치 분류* : 사진 첨부시 댓글에 \"1층\" 등 함께 입력\n"
        f">*추가 사진* : 슬랙 UI 상 10장씩 나눠 올려야 하며, 같은 폴더에 이어서 저장돼요"
    )


_SITE_PHOTO_FILETYPES = {'jpg', 'jpeg', 'heic', 'heif'}
_SITE_PHOTO_MIMETYPES = {'image/jpeg', 'image/heic', 'image/heif'}


def _has_site_photo(files) -> bool:
    """첨부 배치에 현장 사진(휴대폰 카메라·카톡 저장 = JPG/HEIC)이 하나라도 있으면 True.

    PNG(PC 화면 캡처 붙여넣기 'image.png')·PDF·DWG 등은 도면·참고자료 → 자동완료 대상 아님.
    날짜 게이트(_visit_not_yet_reached)는 방문 당일 올린 도면을 못 막아 보완
    (2026-10-20 L-04289: 방문일 당일 평면도 캡처 첨부로 오완료). 최근 35일 표본 155건 —
    현장사진 첫 업로드는 전부 jpg, png 11건은 모두 등록 직후 단일 image.png 캡처, pdf·dwg 도면.
    """
    for f in files or []:
        ft = str(f.get('filetype') or '').strip().lower()
        mt = str(f.get('mimetype') or '').strip().lower()
        ext = os.path.splitext(str(f.get('name') or ''))[1].lstrip('.').lower()
        if (ft in _SITE_PHOTO_FILETYPES or mt in _SITE_PHOTO_MIMETYPES
                or ext in _SITE_PHOTO_FILETYPES):
            return True
    return False


def _visit_not_yet_reached(visit_date) -> bool:
    """방문 예정일(범위면 시작일)이 오늘보다 미래면 True = '아직 안 다녀옴'.

    사진 첨부 자동완료 게이트용 (2026-08-05, L-03575 도면 오완료 사고). 방문 전
    첨부는 참고자료(도면 등)라 완료로 보면 안 됨. 파싱 실패·빈값이면 False —
    기존 동작(자동완료 허용) 유지해 현장 사진 UX 안 깨뜨림.
    """
    try:
        from dashboard.services.visit_assignment_sync import _parse_visit_date_start
        from datetime import date as _date
        start = _parse_visit_date_start(str(visit_date or '').strip())
        return bool(start and start > _date.today())
    except Exception:
        return False


def _blocks_have_action(blocks, action_id: str) -> bool:
    """카드 blocks 의 actions 줄에 그 버튼이 있는지."""
    for blk in blocks or []:
        if blk.get('type') == 'actions' and any(
                (e.get('action_id') or '') == action_id for e in blk.get('elements', []) or []):
            return True
    return False


def _visit_flag(key: str) -> bool:
    """방문 표시 키(Redis, 장애면 메모리 표시) 존재 여부. 못 읽으면 False."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        if get_redis_client().redis.get(key):
            return True
    except Exception:
        pass
    try:
        return bool(_local_flag_get(key))
    except Exception:
        return False


def _auto_complete_visit_from_photo(client, channel, thread_ts, lead_no,
                                      event_user_id) -> None:
    """사진 자동완료 — 같은 리드의 [정보 수정]·[방문 완료] 버튼과 락을 공유해 순서대로 처리.

    2026-10-20 L-04289: 자동완료와 [정보 수정]이 3초 차로 겹쳐 회색 카드가 활성으로 덮였음.
    락을 잡은 뒤 완료 표시를 다시 확인하므로(본체 첫 단계) 중복 완료도 막힘.
    """
    _lk = _acquire_edit_lock(lead_no, ttl=60, wait=30) if lead_no else None
    if lead_no and _lk is None:
        logger.warning(f"[SLACK/자동완료] {lead_no} 락 대기 초과 — 락 없이 진행")
    try:
        _auto_complete_visit_from_photo_locked(
            client, channel, thread_ts, lead_no, event_user_id,
        )
    finally:
        _release_edit_lock(_lk, lead_no)


def _auto_complete_visit_from_photo_locked(client, channel, thread_ts, lead_no,
                                             event_user_id) -> None:
    """사진 첨부 → 폴더 생성 완료 후 카드를 자동으로 [방문 완료] 처리.

    - Redis flag `visit_auto_completed:{lead_no}` (TTL 30일) 로 중복 방지
      (첫 배치 완료 시만 완료 처리, 이후 배치는 사진만 저장)
    - List 삭제 웹훅 호출 (SLACK_VISIT_COMPLETE_WEBHOOK_URL)
    - 원본 카드 회색 처리 (chat.update)
    """
    # 중복 방지 flag
    flag_key = f'visit_auto_completed:{lead_no}'
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if rc.get(flag_key):
            logger.debug(f"[SLACK/자동완료] {lead_no} 이미 완료 처리됨 — skip")
            return
    except Exception as exc:
        rc = None
        logger.warning(f"[SLACK/자동완료] flag 조회 실패 — 메모리 표시로 대신: {exc}")

    # 방문일 미래면 = 아직 안 다녀옴 = 첨부 사진은 참고자료(도면 등) → 자동완료 skip.
    #   사진은 이미 드라이브에 저장됨(완료만 막음). flag 도 set 안 함 → 실제 방문일에
    #   현장사진 첨부하면 그때 정상 자동완료. (L-03575 사고: 08-06 방문 건에 도면 참고
    #   첨부가 08-05 자동완료를 유발. 거래처 방문요청은 등록 시 도면 첨부가 흔함.)
    _lead_for_date = _find_lead_by_no(lead_no)
    if _lead_for_date is None:
        # 방문일을 모르면 참고자료(도면) 첨부와 실제 방문을 구분 못 함 → 완료 처리하지 않음
        # (2026-10-13 L-04230: 다음 날 방문 건이 도면 첨부로 완료 처리됨)
        logger.warning(f"[SLACK/자동완료] {lead_no} 리드 조회 실패 — 자동완료 보류")
        return
    if _visit_not_yet_reached(_lead_for_date.get('방문 예정일')):
        logger.info(
            f"[SLACK/자동완료] {lead_no} 방문일({_lead_for_date.get('방문 예정일')!r}) "
            f"미래 — 참고사진으로 보고 자동완료 skip (사진은 저장됨)"
        )
        return
    # 진행 중인 방문 카드일 때만 (2026-11-16 점검 A9) — 예전엔 취소된 카드 스레드에 사진을 올려도
    #   카드가 '방문 완료'로 바뀌고 [되돌리기]가 사라졌다(시트는 방문 취소 그대로). 공사 확정 뒤 방문은
    #   카드가 살아 있으면 예전처럼 완료(시트 상태는 아래 보호 규칙이 지킴).
    if str(_lead_for_date.get('상태') or '').strip() == '방문 취소' or _visit_flag(f'visit_cancelled:{lead_no}'):
        logger.info(f"[SLACK/자동완료] {lead_no} 취소된 방문 — 자동완료 안 함 (사진은 저장됨)")
        return
    try:
        _rep0 = client.conversations_replies(channel=channel, ts=thread_ts, limit=1, inclusive=True)
        _root0 = (_rep0.get('messages') or [None])[0]
        if _root0 and not _blocks_have_action(_root0.get('blocks'), 'visit_complete'):
            logger.info(f"[SLACK/자동완료] {lead_no} 카드에 [방문 완료] 버튼이 없음(완료·취소·종료) — 자동완료 안 함")
            return
    except Exception as exc:
        logger.warning(f"[SLACK/자동완료] {lead_no} 카드 확인 실패 — 상태 검사만으로 진행: {exc}")
    # Redis 장애 중이면 메모리 표시로 중복 방지 (처음 한 번만 통과, 바로 표시)
    if rc is None and not _local_flag_nx(flag_key, 60 * 60 * 24 * 30):
        logger.debug(f"[SLACK/자동완료] {lead_no} 이미 완료 처리됨(메모리) — skip")
        return

    # 1) List 삭제 웹훅
    try:
        _trigger_visit_list_webhook(
            'SLACK_VISIT_COMPLETE_WEBHOOK_URL', lead_no, channel, thread_ts,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/자동완료] List 웹훅 실패 ({lead_no}): {exc}")

    # 2) 원본 카드 회색 처리 — conversations.replies 로 root 메시지 blocks 재조회
    #    처리자·시각은 카드 실패와 무관하게 아래 시트 마커에도 쓰므로 먼저 계산.
    initial = _slack_user_to_initial(client, event_user_id) or '-'
    complete_time = datetime.now().strftime('%m.%d %H:%M')
    try:
        rep = client.conversations_replies(
            channel=channel, ts=thread_ts, limit=1, inclusive=True,
        )
        root = (rep.get('messages') or [{}])[0]
        original_text = ''
        for blk in root.get('blocks', []) or []:
            if blk.get('type') == 'section':
                bt = (blk.get('text') or {}).get('text', '')
                if bt:
                    original_text = bt
                    break
        if not original_text:
            original_text = root.get('text', '')

        cleaned_lines = [ln.lstrip('>').lstrip() for ln in original_text.split('\n')]
        cleaned_lines = [ln.replace('*', '') for ln in cleaned_lines]
        clean_text = '\n'.join(cleaned_lines)
        clean_text = re.sub(r'^[\s⠀]+|[\s⠀]+$', '', clean_text)

        header_lines = [
            "⠀",
            f":white_check_mark: *방문 완료 (사진 첨부 자동)*  `{lead_no}`",
            f"처리자 : {initial}",
            f"완료 시간 : {complete_time}",
        ]
        new_text = '\n'.join(header_lines) + f"\n\n```\n{clean_text}\n```"
        new_blocks = [
            {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
        ]
        if ':white_check_mark: *방문 완료' in original_text[:200]:
            # 이미 완료 카드(버튼·이전 배치) — 다시 감싸면 완료 헤더가 겹겹이 쌓임 (2026-10-13)
            logger.info(f"[SLACK/자동완료] {lead_no} 이미 완료 카드 — 카드 갱신 생략")
        else:
            client.chat_update(
                channel=channel, ts=thread_ts, text=new_text, blocks=new_blocks,
            )
            logger.info(f"[SLACK/자동완료] {lead_no} 카드 완료 처리 (처리자={initial})")
    except Exception as exc:
        logger.warning(f"[SLACK/자동완료] 카드 update 실패 ({lead_no}): {exc}")

    # 3) flag set (TTL 30일) + dm_sent flag 삭제 (2026-07-19)
    if rc is not None:
        try:
            rc.set(flag_key, '1', ex=60 * 60 * 24 * 30)
            rc.delete(f'dm_sent:{lead_no}')
        except Exception:
            pass

    # 3-2) 시트 K열 (상담 내용) 에 방문 완료 마커 append (2026-07-24 이중 필터)
    _mark_visit_complete_on_sheet(lead_no, initial=initial, dt_str=complete_time)


def _insert_shop_name(cur_name: str, shop_name: str) -> str:
    """현재 폴더명에 상호명을 날짜(YY.MM.DD) 앞에 삽입. 날짜 없으면 뒤에 붙임.
    이미 상호명이 있으면 그대로 반환(중복 방지). (2026-08-28: 재사용 폴더 '() 상호' 깨짐 fix)"""
    cur = (cur_name or '').strip()
    shop = (shop_name or '').strip()
    if not shop:
        return cur
    if not cur:
        return shop
    if shop in cur:
        return cur  # 이미 반영됨
    m = re.search(r'\s(\d{2}\.\d{2}\.\d{2})\s*$', cur)
    if m:
        head = cur[:m.start()].rstrip()
        return f"{head} {shop} {m.group(1)}"
    return f"{cur} {shop}"


def _process_visit_shop_name_update(client, event) -> None:
    """thread 답글의 `상호 XXX` / `상호명 XXX` 패턴 감지 → 드라이브 폴더명 갱신."""
    channel = event.get("channel", "")
    thread_ts = event.get("thread_ts", "")
    text = (event.get("text") or '').strip()
    if not channel or not thread_ts or not text:
        return

    m = re.match(r'^상호명?\s+(.+)$', text)
    if not m:
        return
    shop_name = m.group(1).strip()
    if not shop_name:
        return
    # 파일명 사용 불가 문자 정리
    shop_name = re.sub(r'[\\/:*?"<>|]', '', shop_name).strip()
    if not shop_name:
        return

    # Redis에서 thread 매핑 조회
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        key = f"visit_thread:{channel}:{thread_ts}"
        info = rc.hgetall(key)
        logger.info(
            f"[SLACK/방문 사진] 상호명 갱신 시도 key={key} found={bool(info)} shop={shop_name!r}"
        )
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] Redis 매핑 조회 실패: {exc}")
        return
    if not info:
        # 사진 업로드 없이 상호명만 답글 — 무시
        logger.info(f"[SLACK/방문 사진] Redis 매핑 없음 — 사진 업로드 먼저 필요")
        return
    # Redis bytes → str (decode_responses=True 면 이미 str)
    info = {(k.decode() if isinstance(k, bytes) else k):
            (v.decode() if isinstance(v, bytes) else v) for k, v in info.items()}

    lead_folder_id = info.get('lead_folder_id', '')
    if not lead_folder_id:
        return

    # 폴더명 갱신: 저장된 부분값(prefix/initial/address/date)은 신규 생성 배치에만 채워지고
    # 재사용(사후 첨부)이면 빈값이라 예전엔 '() 상호'처럼 깨졌다(2026-08-28). → 항상 현재
    # 실제 폴더명을 읽어 상호명을 날짜 앞에 삽입(수동 리네임·이니셜 자동교정도 보존).
    from dashboard.utils.google_drive import rename_folder, get_folder_name
    cur_name = (get_folder_name(lead_folder_id) or '').strip()
    if not cur_name:
        # 폴더명 조회 실패 → 저장된 부분값 폴백 (기존 방식)
        cur_name = (
            f"{info.get('prefix','')}({info.get('initial','')}) "
            f"{info.get('address','')} {info.get('date','')}"
        ).strip()
    new_folder_name = re.sub(
        r'[\\/:*?"<>|]', '', _insert_shop_name(cur_name, shop_name)
    ).strip()
    if not new_folder_name or new_folder_name == cur_name:
        logger.info(f"[SLACK/방문 사진] 상호명 이미 반영/변경 없음 — skip: {cur_name!r}")
        return  # 중복 상호 입력 등 — 오해 댓글 방지 위해 아무 것도 안 함
    if not rename_folder(lead_folder_id, new_folder_name):
        return

    # Redis 갱신
    try:
        rc.hset(key, 'shop_name', shop_name)
    except Exception:
        pass

    # thread 답글
    try:
        client.chat_postMessage(
            channel=channel, thread_ts=thread_ts,
            text=(
                f":pencil2: 폴더명에 상호명이 추가됐어요.\n"
                f":file_folder: {new_folder_name}"
            ),
            unfurl_links=False,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/방문 사진] 상호명 답글 실패: {exc}")


def _process_visit_uncancel(client, body) -> None:
    """[↩️ 취소 되돌리기] 클릭 처리 — 시트 상태 복원 + 카드 원본 양식 복원 + list 복구 webhook."""
    lead_no = body["actions"][0].get("value") or ''
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]
    if not lead_no:
        return

    def _tell(msg):
        try:
            client.chat_postEphemeral(channel=channel, user=user_id, text=msg)
        except Exception:
            pass

    # 지금 상태를 먼저 읽는다 — '공사 확정'이면 그대로(취소 때도 안 바꿈), 못 읽으면 멈춤(11-16 A1)
    try:
        _cur = _find_lead_by_no(lead_no, strict=True)
    except LeadReadError:
        logger.error(f"[SLACK/방문복원] {lead_no} 리드 조회 실패 — 되돌리기 중단")
        _tell(f":warning: `{lead_no}` 리드를 시트에서 읽지 못해 되돌리지 않았어요. 잠시 뒤 다시 눌러 주세요.")
        return
    _cur_status = str((_cur or {}).get('상태') or '').strip()

    # 1) 시트 상태 → '방문 예약' 복원 (ETC- 는 Redis metadata 만 갱신)
    if _cur_status != '공사 확정':
        try:
            _update_lead_dispatch(lead_no, {'상태': '방문 예약'})
        except Exception as exc:
            logger.error(f"[SLACK/방문복원] 시트 update 실패 — 되돌리기 중단 ({lead_no}): {exc}",
                         exc_info=True)
            _tell(f":warning: `{lead_no}` 시트에 저장하지 못해 되돌리지 않았어요. 잠시 뒤 다시 눌러 주세요.")
            return

    # 0) 취소 멱등성 마커 해제 — 되돌린 뒤 재취소가 정상 통과하도록
    #    (_process_visit_cancel_confirmed 의 visit_cancelled: SETNX 마커와 대칭)
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.delete(f'visit_cancelled:{lead_no}')
    except Exception:
        pass

    # 2) list 복구 webhook 호출
    _trigger_visit_list_webhook(
        'SLACK_VISIT_RESTORE_WEBHOOK_URL', lead_no, channel, message_ts,
    )

    # 3) 메시지 chat.update — 시트 lead 정보로 원본 양식 재구성
    try:
        lead = _find_lead_by_no(lead_no) or {}
        platform = str(lead.get('플랫폼', '')).strip()
        # 카테고리는 인입 lead면 "온라인" (lead_no가 정상 카카오톡/홈페이지/당근/전화이면)
        if platform in ('전화', '거래처', '기타'):
            category = platform
            category_display = category
        else:
            category = '온라인'
            category_display = f"{category} ({platform})" if platform else category

        initial = _slack_user_to_initial(client, user_id) or '-'
        visit_date_raw = str(lead.get('방문 예정일', '') or '').strip()
        if visit_date_raw.startswith("'"):
            visit_date_raw = visit_date_raw[1:]
        body_text, blocks = _build_visit_notice_blocks(
            lead_no=lead_no, category_display=category_display, initial=initial,
            visit_date=visit_date_raw,
            name=str(lead.get('고객명', '') or '').strip(),
            contact=str(lead.get('고객 연락처', '') or '').strip(),
            visit_address=str(lead.get('방문 주소', '') or '').strip(),
            consultation=str(lead.get('상담 내용', '') or '').strip(),
        )
        client.chat_update(
            channel=channel, ts=message_ts, text=body_text, blocks=blocks,
        )
    except Exception as exc:
        logger.error(f"[SLACK/방문복원] 메시지 복원 실패 ({lead_no}): {exc}",
                     exc_info=True)


# (헬퍼 함수 정의: slack_helpers.py로 이동 — _format_date_for_sheet/_v/_v_multi/
#  _to_initial/_slack_user_to_korean_name/_slack_user_to_initial/SALES_INITIALS)


# ─────────────────────────────────────────────────────────────
# 전화 문의 — 슬랙 모달 입력으로 시트 등록 + 조건부 슬랙 알림
# ─────────────────────────────────────────────────────────────
_PHONE_DEVICE_OPTIONS = [
    "천장형", "스탠드", "매립덕트", "벽걸이", "FCU", "전열교환기", "세척",
    "가정용",  # 드랍 사유 추적용 — 가정용은 취급 X
]
_PHONE_STATUS_OPTIONS = [
    ("유선 상담", "유선 상담 (시트 등록)"),
    ("문의 드랍", "문의 드랍 (시트 등록)"),
    ("방문 예약", "방문 예약 (시트 등록 + 슬랙 알림)"),
    ("견적 제출", "견적 제출 (시트 등록 + 슬랙 알림)"),
]



def _extract_latest_consult_content(text: str) -> str:
    """K열 (상담 내용) 값에서 최신 회차 content 만 추출.

    저장 형식: `[MM.DD HH:MM 이니셜 · 상태] content ─── [다음 헤더] content ...`
    → 마지막 회차 content 만 반환. 헤더·이전 회차 다 버림.
    파싱 실패 시 원문 그대로 반환.

    2026-07-24 L-03343 관측: 슬랙 List `상담 내용` 컬럼에 헤더 그대로 노출되던 이슈 대응.
    방문 카드·캔버스 렌더는 이미 최신 회차만 표시 (task #19), List sync 도 통일.
    """
    if not text:
        return ''
    text = str(text).strip()
    if not text:
        return ''
    try:
        entries = _parse_consultation_entries(text)
        # 최신 회차부터 역순으로 내용 있는 회차를 찾음. 방문 완료·부재중 등
        #   빈 content 마커 회차는 건너뜀 (2026-07-30 L-03371: 최신이 빈 방문완료라
        #   entries[-1].content 가 '' → 원문 전체 반환하며 헤더 노출되던 이슈).
        for e in reversed(entries):
            content = (e.get('content') or '').strip()
            if content:
                return content
    except Exception:
        pass
    return text


def _post_to_slack_list(client, lead: dict, modal_fields: dict, channel: str,
                        message_ts: str, action: str) -> bool:
    """슬랙 List 워크플로우 webhook 호출 — 모달 제출 시 자동 등록.

    Args:
        lead: 시트 행 dict (고객명/연락처/이메일/방문주소/상담시간 등)
        modal_fields: 모달 입력 dict (visit_date, visit_address, consultation, estimate)
        channel: 슬랙 채널 ID
        message_ts: 원본 메시지 ts (영구 링크용)
        action: 'visit' or 'price'
    """
    add_url = os.getenv("SLACK_LIST_WEBHOOK_URL", "").strip()
    update_url = os.getenv("SLACK_LIST_UPDATE_WEBHOOK_URL", "").strip()
    if not add_url:
        logger.debug("[SLACK/LIST] SLACK_LIST_WEBHOOK_URL 미설정 - 등록 스킵")
        return False

    # 같은 lead 첫 호출 / 재호출 판정 — Redis dedup
    # 첫 호출 → add 워크플로우 (list에 행 추가)
    # 재호출 → update 워크플로우 (같은 lead 행 갱신, contact 매칭)
    lead_no = str(lead.get('리드 No', '') or '').strip()
    is_first = True
    if lead_no:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            dedup_key = f"slack_list_posted:{lead_no}"
            # setnx — 처음만 True, 재호출은 False
            is_first = bool(rc.set(dedup_key, '1', ex=60 * 60 * 24 * 90, nx=True))
        except Exception as exc:
            logger.warning(f"[SLACK/LIST] dedup 체크 실패 ({lead_no}): {exc}")

    # 재호출이라도 List 에 행이 없으면 추가로 (2026-11-16 점검 A14) — 완료·취소 때 행은 지워지는데 표시는
    #   90일 남아, 재방문을 update 웹훅으로 보내 List 에 새 방문이 안 생길 수 있었다. 행이 있으면 연락처도 맞춰 둠.
    #   방문 List(SLACK_VISIT_LIST_ID)로 확인하므로 방문 등록만 — 견적(price)은 예전대로.
    if not is_first and lead_no and action == 'visit':
        try:
            if _vlist_sync_row_contact(lead_no, str(lead.get('고객 연락처') or '').strip()) is False:
                logger.info(f"[SLACK/LIST] {lead_no} 재호출이지만 List 에 행이 없어 새로 추가")
                is_first = True
        except Exception as exc:
            logger.warning(f"[SLACK/LIST] {lead_no} 행 확인 실패 — 예전처럼 update: {exc}")

    if is_first:
        webhook_url = add_url
        op = 'add'
    else:
        if not update_url:
            logger.info(
                f"[SLACK/LIST] 재제출이지만 SLACK_LIST_UPDATE_WEBHOOK_URL 미설정 — skip ({lead_no})"
            )
            return False
        webhook_url = update_url
        op = 'update'

    # 메시지 영구 링크 (channel/ts 둘 다 있을 때만 — 워크플로 form 흐름은 빈 상태)
    message_link = ''
    if channel and message_ts:
        try:
            permalink = client.chat_getPermalink(
                channel=channel, message_ts=message_ts,
            )
            message_link = permalink.get("permalink", "")
        except Exception:
            pass

    # 상담 내용 파싱 (장소/기기/문의)
    # 2026-07-30: 문의 내용 비고 상담 내용(K열)에 재상담 헤더가 있으면 details 노출 +
    #   장소/기기 파싱이 헤더 prefix 때문에 깨짐 → 헤더 제거(최신 회차) 후 파싱.
    parts = _split_lead_content(
        _extract_latest_consult_content(str(lead.get('문의 내용', '') or lead.get('상담 내용', ''))))

    # visit_type — Slack List 방문 유형 컬럼용 3 카테고리 (온라인/거래처/기타)
    # 거래처·소개 → 거래처, 기타 → 기타, 나머지(전화·홈페이지·카카오톡·당근·채널톡·숨고·큐플레이스·메일 등) → 온라인
    lead_platform = str(lead.get('플랫폼') or '').strip()
    if lead_platform in ('거래처', '소개'):
        visit_type_category = '거래처'
    elif lead_platform == '기타':
        visit_type_category = '기타'
    else:
        visit_type_category = '온라인'
    # 방문 예정일 — 범위 양식이면 (시작, 종료) ISO로 분리 + 합쳐진 표시 양식도 함께 전달
    visit_date_raw = str(lead.get('방문 예정일') or '').strip()
    vd_start_iso, vd_end_iso = _split_visit_date_range(visit_date_raw)
    payload = {
        "lead_no": lead_no or '-',
        "platform": lead_platform or '-',
        "visit_type": visit_type_category,
        "name": str(lead.get('고객명') or '').strip() or '-',
        "contact": str(lead.get('고객 연락처') or '').strip() or '-',
        "email": str(lead.get('이메일') or '').strip() or '-',
        "inquiry_time": str(lead.get('상담 시간') or '').strip() or '-',
        "location": parts.get('place') or '-',
        "device": parts.get('device') or str(lead.get('키워드') or '').strip() or '-',
        # 2026-07-24 L-03374 fix: 시트값 우선 (정규화 후 최종본). modal_fields 는
        #   매니저 raw 입력 (예: '성현로 135번안길') 이라 방문 카드·캔버스와 불일치 발생.
        #   시트는 address_resolver 로 정규화된 값 (`성현로135번안길`) → 이걸 truth 로.
        "visit_address": str(lead.get('방문 주소') or '').strip() or modal_fields.get('visit_address') or '-',
        # 2026-07-24: K열 헤더 (`[MM.DD HH:MM 이니셜 · 상태]`) 포함된 값이 넘어오는 케이스
        #   (재편집 promote·update 경로) → 최신 회차 content 만 파싱해 payload 전달.
        #   방문 카드·캔버스는 이미 최신 회차만 표시 (task #19). List sync 도 통일.
        # 2026-08-04: modal_fields 누락 시 시트 lead 로 backfill — 부분 modal_fields 로
        #   호출(소급 정정 등)하면 빈 값이 '-' 로 기존 List 컬럼(상담 내용·방문 요청일)을
        #   덮어써 지우는 사고 방지 (L-03530 계기, eb2b462 와 동일 사상). 정상 모달 flow 는
        #   modal_fields 에 값이 다 있어 no-op.
        "consultation": _extract_latest_consult_content(
            modal_fields.get('consultation') or str(lead.get('상담 내용') or ''),
        ) or '-',
        "details": parts.get('inquiry') or str(lead.get('문의 내용') or lead.get('상담 내용') or '').strip() or '-',
        "visit_date": modal_fields.get('visit_date') or visit_date_raw or '-',
        "visit_date_start": vd_start_iso or '-',  # 분리 변수 — Slack List datepicker 컬럼용
        "visit_date_end": vd_end_iso or '-',      # 종료일 (단일이면 '-')
        "estimate_request": modal_fields.get('estimate') or '-',
        "message_link": message_link or '-',
        "payload": f"lead_no={lead.get('리드 No')} action={action}",
    }

    try:
        req = urllib.request.Request(
            webhook_url,
            data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
            headers={'Content-Type': 'application/json; charset=utf-8'},
            method='POST',
        )
        with urllib.request.urlopen(req, timeout=5) as r:
            r.read()
        logger.info(
            f"[SLACK/LIST] webhook {op} 완료 (lead={lead.get('리드 No')} action={action})"
        )
        # 방문 캔버스 자동 sync (2026-07-15) — 시트 상태 변경 → 캔버스 rebuild
        try:
            from dashboard.services.visit_canvas_sync import rebuild_canvas_async
            rebuild_canvas_async()
        except Exception as _vc_exc:
            logger.debug(f"[SLACK/LIST] 방문 캔버스 rebuild trigger 실패: {_vc_exc}")
        return True
    except Exception as exc:
        logger.warning(f"[SLACK/LIST] webhook 호출 실패: {exc}")
        return False


# --- 리드 번호 강등/승격 시 List·Redis in-place 마이그레이션 (2026-08-06) ---
# webhook delete+add 방식은 불안정 (L-03491→ETC-429d99 사고: 옛 행 잔존 + 방문유형·
#   플랫폼 미변경 + Redis 키 미이관). 직접 API 로 한 행을 in-place 갱신.
_VLIST_COL = {
    'lead': 'Col087VA2RG3G', 'addr': 'Col0BDHF203UL', 'date': 'Col088QNV75NU',
    'consult': 'Col08C6LTR681', 'vtype': 'Col0BCYB7SPHV', 'platform': 'Col089R4CR59P',
}
_VLIST_VTYPE_OPT = {'기타': 'OptEAZ7ROVZ', '거래처': 'OptVWBRAB5M', '온라인': 'Opt8SJW8M1Y'}
_VLIST_PLATFORM_OPT = {
    '-': 'Opt4L327EU3', '전화': 'OptVGEOC5ZE', '당근': 'Opt7424AJFY',
    '홈페이지': 'OptEWNT3KYR', '카카오톡': 'OptRKJ0FD6O', '채널톡': 'OptA1YP2AZZ',
    '숨고': 'OptRF68T6X1', '큐플레이스': 'OptYHURABE1', '메일': 'Opt378Z95JK',
    '거래처': 'OptIDNGR1EJ', '소개': 'OptFUV84AJ9', '기타': 'OptKF07W16X',
}


def _vlist_rt(text: str) -> list:
    """List rich_text 셀 값."""
    return [{'type': 'rich_text', 'elements': [
        {'type': 'rich_text_section',
         'elements': [{'type': 'text', 'text': text}]}]}]


def _migrate_visit_list_row(old_no: str, new_no: str, address: str = '',
                            visit_date: str = '', consultation: str = '',
                            platform: str = '') -> bool:
    """강등/승격 시 List 행을 직접 API 로 in-place 마이그레이션.

    old_no(또는 이미 바뀐 new_no) 행을 찾아 lead_no + 방문유형(select) + 플랫폼(select)
    + 주소/날짜/상담 을 한 번에 갱신. 행 못 찾으면 False (호출부가 신규 add fallback).
    """
    import urllib.request as _u
    token = (os.getenv('SLACK_VISIT_BOT_TOKEN', '').strip()
             or os.getenv('SLACK_BOT_TOKEN', '').strip())
    lid = os.getenv('SLACK_VISIT_LIST_ID', '').strip()
    if not token or not lid:
        return False
    try:
        from slack_sdk import WebClient
        c = WebClient(token=token)
        resp = c.api_call('slackLists.items.list', http_verb='GET',
                          params={'list_id': lid})
        items = resp.data.get('items', []) if hasattr(resp, 'data') else resp.get('items', [])
        row_id = None
        for it in items:
            for f in it.get('fields', []):
                if f.get('column_id') == _VLIST_COL['lead'] and \
                        f.get('text') in (old_no, new_no):
                    row_id = it['id']
                    break
            if row_id:
                break
        if not row_id:
            return False
        vtype = ('거래처' if platform in ('거래처', '소개')
                 else '기타' if platform == '기타' else '온라인')
        cells = [
            {'row_id': row_id, 'column_id': _VLIST_COL['lead'], 'rich_text': _vlist_rt(new_no)},
            {'row_id': row_id, 'column_id': _VLIST_COL['vtype'], 'select': [_VLIST_VTYPE_OPT[vtype]]},
        ]
        if platform in _VLIST_PLATFORM_OPT:
            cells.append({'row_id': row_id, 'column_id': _VLIST_COL['platform'],
                          'select': [_VLIST_PLATFORM_OPT[platform]]})
        if address:
            cells.append({'row_id': row_id, 'column_id': _VLIST_COL['addr'], 'rich_text': _vlist_rt(address)})
        if visit_date:
            cells.append({'row_id': row_id, 'column_id': _VLIST_COL['date'], 'rich_text': _vlist_rt(visit_date)})
        if consultation:
            cells.append({'row_id': row_id, 'column_id': _VLIST_COL['consult'],
                          'rich_text': _vlist_rt(_extract_latest_consult_content(consultation))})
        body = {'list_id': lid, 'cells': cells}
        req = _u.Request('https://slack.com/api/slackLists.items.update',
                         data=json.dumps(body).encode('utf-8'),
                         headers={'Content-Type': 'application/json; charset=utf-8',
                                  'Authorization': f'Bearer {token}'}, method='POST')
        with _u.urlopen(req, timeout=8) as r:
            ok = json.loads(r.read()).get('ok')
        logger.info(f"[VISIT/MIGRATE] List row {old_no}→{new_no} 갱신 ok={ok}")
        return bool(ok)
    except Exception as exc:
        logger.warning(f"[VISIT/MIGRATE] List 마이그레이션 실패 ({old_no}→{new_no}): {exc}")
        return False


_VLIST_CONTACT_COL = 'Col08CH6CBUNL'   # 연락처(phone) — 수정·완료·취소 워크플로가 이 값으로 행을 찾음
_VLIST_MATCH_WEBHOOKS = ('SLACK_VISIT_MODIFY_WEBHOOK_URL', 'SLACK_VISIT_COMPLETE_WEBHOOK_URL',
                         'SLACK_VISIT_CANCEL_WEBHOOK_URL')


def _vlist_sync_row_contact(lead_no: str, contact: str) -> Optional[bool]:
    """수정·완료·취소 워크플로는 List 행을 '연락처'로 찾는다. 재상담 등으로 연락처가 바뀌면 행을 못 찾아
    '목록에서 일치하는 기록이 없음' 오류가 나고 행이 그대로 남는다(2026-10-14 L-04225 취소).
    워크플로 호출 전에 리드 번호로 행을 찾아 연락처 칸을 현재 값으로 맞춘다.

    Returns: True=행 있음(필요하면 연락처 갱신), False=행 없음(이미 정리됨·중복 호출), None=확인 불가.
    """
    import urllib.request as _u
    token = (os.getenv('SLACK_VISIT_BOT_TOKEN', '').strip()
             or os.getenv('SLACK_BOT_TOKEN', '').strip())
    lid = os.getenv('SLACK_VISIT_LIST_ID', '').strip()
    if not token or not lid or not lead_no:
        return None
    try:
        from slack_sdk import WebClient
        c = WebClient(token=token)
        row, cursor = None, None
        while row is None:
            params = {'list_id': lid, 'limit': 200}
            if cursor:
                params['cursor'] = cursor
            data = c.api_call('slackLists.items.list', http_verb='GET', params=params).data
            for it in data.get('items', []):
                if any(f.get('column_id') == _VLIST_COL['lead'] and f.get('text') == lead_no
                       for f in it.get('fields', [])):
                    row = it
                    break
            cursor = (data.get('response_metadata') or {}).get('next_cursor')
            if not cursor:
                break
        if row is None:
            return False
        cur = next((f for f in row.get('fields', []) if f.get('column_id') == _VLIST_CONTACT_COL), {})
        cur_phone = ((cur.get('phone') or [cur.get('value') or ''])[0]) if cur else ''
        if contact and re.sub(r'\D', '', cur_phone) != re.sub(r'\D', '', contact):
            body = {'list_id': lid, 'cells': [{'row_id': row['id'], 'column_id': _VLIST_CONTACT_COL,
                                               'phone': [contact]}]}
            req = _u.Request('https://slack.com/api/slackLists.items.update',
                             data=json.dumps(body).encode('utf-8'),
                             headers={'Content-Type': 'application/json; charset=utf-8',
                                      'Authorization': f'Bearer {token}'}, method='POST')
            with _u.urlopen(req, timeout=8) as r:
                ok = json.loads(r.read()).get('ok')
            logger.info(f"[SLACK/방문 list] {lead_no} List 연락처 맞춤 {cur_phone} → {contact} ok={ok}")
        return True
    except Exception as exc:
        logger.warning(f"[SLACK/방문 list] {lead_no} List 행 확인 실패 — 워크플로 그대로 호출: {exc}")
        return None


def _migrate_lead_redis_keys(old_no: str, new_no: str) -> None:
    """강등/승격 시 lead_no 로 키잉된 Redis 추적 키 이관 (카드ts·List dedup·완료·폴더 등)."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return
    for prefix, ttl in [
        ('visit_notice_msg', 60 * 60 * 24 * 180),
        ('slack_list_posted', 60 * 60 * 24 * 90),
        ('visit_auto_completed', None), ('visit_folder', None),
        ('consult_reply', None), ('lead_card_msg', None),
    ]:
        try:
            v = rc.get(f'{prefix}:{old_no}')
            if v is None:
                continue
            v = v.decode() if isinstance(v, bytes) else v
            _ttl = ttl
            if _ttl is None:
                _t = rc.ttl(f'{prefix}:{old_no}')
                _ttl = _t if (_t and _t > 0) else None
            rc.set(f'{prefix}:{new_no}', v, ex=_ttl)
            rc.delete(f'{prefix}:{old_no}')
        except Exception:
            pass
    logger.info(f"[VISIT/MIGRATE] Redis 키 이관 {old_no}→{new_no}")


_REGION_SIDO_RE = re.compile(
    r'\s*(서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|'
    r'전북|전남|경북|경남|제주)'
)
_REGION_GU_RE = re.compile(r'([가-힣]{2,}(?:구|군))(?:\s|$)')


def _addr_region_sig(addr: str) -> tuple:
    """주소에서 (시/도, 첫 구/군) 시그니처 추출 — 지역 교차확인용."""
    a = addr or ''
    m1 = _REGION_SIDO_RE.match(a)
    m2 = _REGION_GU_RE.search(a)
    return (m1.group(1) if m1 else '', m2.group(1) if m2 else '')


def _region_changed(raw: str, norm: str) -> bool:
    """입력(raw)과 정규화(norm)의 시/도·구가 '명시적으로' 다른지 (오매칭 감지, L-03659).

    '경인로 789'처럼 여러 도시 공유 도로명에서 카카오가 매니저가 명시한 시/구를
    다른 시/구로 바꾸는 위험한 오매칭 → 시/구 바뀌면 True → 카드 ⚠️ 플래그.
    한쪽이 시/구 정보 없으면(비교 불가) False(오탐 방지).
    """
    rs, rg = _addr_region_sig(raw)
    ns, ng = _addr_region_sig(norm)
    if rg and ng and rg != ng:      # 구/군 양쪽 존재 + 다름 (부평구↔영등포구)
        return True
    if rs and ns and rs != ns:      # 시/도 양쪽 존재 + 다름 (인천↔서울)
        return True
    return False


def _split_visit_address_memo(raw_addr: str, consultation: str) -> tuple:
    """방문 모달 주소칸에 붙은 메모를 떼어 상담 내용 뒤로 옮김 (2026-11-10).

    시트 동기화 경로(lead_sync)는 '(현재 철거중)'·'오전 9시 방문' 같은 메모를 split_address_notes
    로 떼어 상담 내용에 붙이는데, 모달(상담하기·방문 요청·정보 수정)은 그 단계가 없어 메모가
    변환 주소에 그대로 남았음. 메모 신호가 있을 때만 분리(보수적), 상담 내용에 이미 있으면 생략.

    Returns: (주소, 상담 내용, 떼어낸 메모)
    """
    addr = (raw_addr or '').strip()
    consult = consultation or ''
    if not addr:
        return raw_addr, consultation, ''
    try:
        from dashboard.services.address_resolver import split_address_notes
        _clean, _memo = split_address_notes(addr)
    except Exception as exc:
        logger.warning(f"[SLACK/방문주소] 메모 분리 실패 (원문 유지): {exc}")
        return raw_addr, consultation, ''
    if not _memo or not _clean:
        return raw_addr, consultation, ''
    if _memo not in consult:
        consult = f'{consult.strip()} / {_memo}' if consult.strip() else _memo
    logger.info(f"[SLACK/방문주소] 주소 메모 → 상담 내용: '{addr}' → '{_clean}' + '{_memo}'")
    return _clean, consult, _memo


def _keep_typed_tail(raw: str, norm: str) -> str:
    """매니저가 모달에 직접 적은 번지 뒤 내용이 변환 결과에 하나도 없으면 그대로 다시 붙임.

    2026-11-13 L-04558: [정보 수정]에 '율마로 339-43 메가커피 김포마송가현점'을 넣었는데 건물
    신호가 없어 '율마로 339-43'만 저장됨("입력한 정보대로 수정이 안 됨"). 직접 입력은 지우지 않는다.
    낱말이 하나라도 결과에 있으면(카카오·POI 정식명으로 바뀐 경우) 겹칠 수 있어 건드리지 않음.
    """
    try:
        from dashboard.services.address_resolver import (
            _extract_building_tail, _flatten_paren_tail)
        tail = _flatten_paren_tail(_extract_building_tail(raw, require_signal=False)).strip()
    except Exception:
        return norm
    if not tail:
        return norm
    norm_ns = re.sub(r'\s', '', norm or '').lower()
    words = [w for w in tail.split() if len(w) >= 2]
    if not words or any(w.lower() in norm_ns for w in words):
        return norm
    logger.info(f"[SLACK/방문주소] 입력한 번지 뒤 내용 유지: '{norm}' + '{tail}'")
    return f'{norm} {tail}'


def _normalize_visit_address_if_verified(raw_addr: str) -> tuple:
    """방문 모달 입력 주소를 카카오 verified 면 정규화값, 아니면 raw 유지 + 미검증 배지.

    Returns: (주소, addr_note)
      - verified & 정정됨: (정규화, {'kind':'normalized',...}) — 방문 카드 원본/변환 2줄 + ephemeral
      - verified & 원본동일: (raw, None)                       — 배지 없음
      - 미verified:        (raw, {'kind':'failed',...})       — '주소 확인 필요' 배지

    2026-07-30: 당근/온라인 intake·전화 sync(lead_sync)는 이미 resolve_address 로
    정규화하는데 방문 모달(상담하기·방문요청 submit)만 raw 저장돼 규격 불일치였음
    (특히 채널톡·카톡은 모달에서 주소 첫 입력). verified 확신 있을 때만 정정.
    2026-08-01: 미verified(도로명·번지가 카카오 미확인 = 오타 가능) 시 addr_note 반환
      → 방문 카드에 '확인 필요' 배지. 호수 오타는 건물서 소통되지만 **도로명·번지를
      고객이 부른 것과 다르게 받아적으면 엉뚱한 건물 방문 = 돌이킬 수 없음** → 최소
      방어. (당근/홈페이지 intake·전화 sync 경로와 동일 사상 — 매니저 모달만 무방비였음)
    """
    raw = (raw_addr or '').strip()
    if not raw:
        return raw, None
    try:
        from dashboard.services import address_resolver as _ar
        from dashboard.services import lead_helpers as _lh
        _rx = _lh.extract_korean_address(raw)
        _norm, _lv = _ar.resolve_address(
            raw, _rx[0] if _rx else None, _rx[1] if _rx else '',
        )
        if _lv == 'verified' and _norm:
            _norm = _keep_typed_tail(raw, _norm)
            if _norm != raw:
                # verified & 정정됨 → 원본/변환 2줄 + 등록자 ephemeral (2026-08-01):
                #   워크플로(전화/거래처) 경로와 동일하게 매니저가 "내 입력 → 카카오
                #   정정" 을 카드에서 확인해 오정규화를 잡도록 통일. (모달만 무표시였음)
                logger.info(f"[SLACK/방문주소] 모달 주소 정규화: '{raw}' → '{_norm}'")
                _note = {'kind': 'normalized', 'original': raw, 'normalized': _norm}
                # 시/구 교차확인 (2026-08-06 L-03659): 입력에 명시한 시/구와 변환
                #   결과의 시/구가 다르면 = 여러 도시 공유 도로명 오매칭 위험 →
                #   ⚠️ 플래그(silent override 금지, 오방문 방어). 매니저가 카드에서 확인.
                if _region_changed(raw, _norm):
                    _note['region_warn'] = True
                    logger.warning(
                        f"[SLACK/방문주소] ⚠️ 시/구 변경 감지 — 오매칭 의심: "
                        f"'{raw}' → '{_norm}'"
                    )
                return _norm, _note
            # verified & 원본 동일 → 배지 없음 (조용히 통과)
            return _norm, None
        if _lv == 'jibun_poi' and _norm and _norm != raw:
            # 순수 지번 → keyword 도로명 구제 (L-03673) — 방문 카드도 온라인처럼
            #   도로명 채택 + [추정] 배지(근처 상호 기반, 매니저 재확인 유도).
            logger.info(f"[SLACK/방문주소] 지번 도로명 구제([추정]): '{raw}' → '{_norm}'")
            return _norm, {'kind': 'estimated', 'original': raw, 'normalized': _norm}
        # 미verified — 도로명+번지가 카카오에 확인 안 됨 → raw 유지 + 확인 필요 배지
        logger.info(
            f"[SLACK/방문주소] 모달 주소 미검증(도로·번지 확인 실패) — raw + 배지: '{raw}'"
        )
        return raw, {'kind': 'failed', 'original': raw, 'normalized': ''}
    except Exception as exc:
        logger.warning(f"[SLACK/방문주소] 모달 정규화 실패 (raw 유지): {exc}")
    return raw, None


def _process_visit_submission(client, body, view):
    """방문 요청 모달 제출 → 메인 시트 업데이트 + 원본 메시지에 답글 + 슬랙 List 등록"""
    metadata = json.loads(view["private_metadata"])
    lead_no = metadata["lead_no"]
    channel = metadata["channel"]
    message_ts = metadata["message_ts"]
    user_id = body["user"]["id"]

    state = view["state"]["values"]
    visit_date_raw = (_v(state, "visit_date") or '').strip()  # ISO "2026-06-25" (슬랙 표시용)
    visit_date_for_sheet = _format_date_for_sheet(visit_date_raw) if visit_date_raw else ''
    visit_address = _v(state, "visit_address")
    # 방문 모달 주소 정규화 + 미검증 배지 (2026-07-30 / 2026-08-01) — verified 만 정정,
    #   미verified(도로·번지 오타)면 raw 유지 + 답글에 '확인 필요' 경고.
    _visit_addr_note = None
    consultation = _v(state, "consultation")
    if visit_address:
        visit_address, consultation, _ = _split_visit_address_memo(visit_address, consultation)
        visit_address, _visit_addr_note = _normalize_visit_address_if_verified(visit_address)

    # 메인 시트 업데이트
    try:
        from dashboard.services.lead_service import update_lead
        update_data = {
            '상태': '방문 예약',
            '방문 예정일': visit_date_for_sheet,  # 시트 escape prefix
        }
        if visit_address:
            update_data['방문 주소'] = visit_address
        if consultation:
            update_data['상담 내용'] = consultation
        update_lead(lead_no, update_data)
    except Exception as exc:
        logger.error(f"[SLACK] 시트 업데이트 실패 ({lead_no}): {exc}", exc_info=True)

    # 슬랙 List webhook 등록 (raw 날짜 — 슬랙 List에 깔끔 표시)
    lead = _find_lead_by_no(lead_no) or {}
    _post_to_slack_list(
        client, lead,
        modal_fields={
            'visit_date': visit_date_raw,
            'visit_address': visit_address,
            'consultation': consultation,
        },
        channel=channel, message_ts=message_ts, action='visit',
    )

    # 원본 메시지에 답글 (raw 날짜 — 슬랙 표시 깔끔)
    _addr_warn = (
        ">:warning: *주소 확인 필요* — 도로명·번지가 확인되지 않았어요. 재확인 요망\n"
        if _visit_addr_note else ""
    )
    reply_text = (
        f":white_check_mark: *방문 요청 등록* — `{lead_no}` by <@{user_id}>\n"
        f">*방문일* : {visit_date_raw or '-'}\n"
        f">*방문 주소* : {visit_address or '-'}\n"
        + _addr_warn
        + f">*내용 / 특이사항* : {consultation or '-'}"
    )
    try:
        client.chat_postMessage(
            channel=channel, thread_ts=message_ts,
            text=reply_text,
        )
    except Exception as exc:
        logger.error(f"[SLACK] 방문 요청 답글 실패 ({lead_no}): {exc}", exc_info=True)

    # 원본 인입 카드에 체크 reaction 추가 — 처리 완료 표시 (다른 사람이 한눈에 확인)
    try:
        client.reactions_add(
            channel=channel, timestamp=message_ts, name="white_check_mark",
        )
    except Exception as exc:
        # 이미 reaction 있거나(already_reacted) 권한 문제면 무시
        logger.debug(f"[SLACK] 방문 요청 reaction 추가 스킵 ({lead_no}): {exc}")


def _process_price_submission(client, body, view):
    """가격 문의 모달 제출 → 메인 시트 업데이트 + 원본 메시지에 답글"""
    metadata = json.loads(view["private_metadata"])
    lead_no = metadata["lead_no"]
    channel = metadata["channel"]
    message_ts = metadata["message_ts"]
    user_id = body["user"]["id"]

    state = view["state"]["values"]
    estimate = _v(state, "estimate")  # 'yes' or 'no'
    consultation = _v(state, "consultation")

    estimate_label = '요청 보냄' if estimate == 'yes' else '요청 안 보냄'
    new_status = '견적 제출' if estimate == 'yes' else '유선 상담'

    # 메인 시트 업데이트
    try:
        from dashboard.services.lead_service import update_lead
        update_data = {
            '상태': new_status,
        }
        if consultation:
            update_data['상담 내용'] = consultation
        update_lead(lead_no, update_data)
    except Exception as exc:
        logger.error(f"[SLACK] 시트 업데이트 실패 ({lead_no}): {exc}", exc_info=True)

    # 슬랙 List webhook 등록
    lead = _find_lead_by_no(lead_no) or {}
    _post_to_slack_list(
        client, lead,
        modal_fields={
            'consultation': consultation,
            'estimate': estimate_label,
        },
        channel=channel, message_ts=message_ts, action='price',
    )

    # 원본 메시지에 답글
    reply_text = (
        f":moneybag: *가격 문의 처리* — `{lead_no}` by <@{user_id}>\n"
        f">*가견적 요청* : {estimate_label}\n"
        f">*상담 내용* : {consultation or '-'}"
    )
    try:
        client.chat_postMessage(
            channel=channel, thread_ts=message_ts,
            text=reply_text,
        )
    except Exception as exc:
        logger.error(f"[SLACK] 가격 문의 답글 실패 ({lead_no}): {exc}", exc_info=True)

    # 원본 인입 카드에 체크 reaction 추가 — 처리 완료 표시
    try:
        client.reactions_add(
            channel=channel, timestamp=message_ts, name="white_check_mark",
        )
    except Exception as exc:
        logger.debug(f"[SLACK] 가격 문의 reaction 추가 스킵 ({lead_no}): {exc}")


# ─────────────────────────────────────────────────────────────
# 계산서 발행 요청 흐름 (공사 확정 카드 [💰 계산서 요청] 클릭 → 모달 → #영업_관리)
# ─────────────────────────────────────────────────────────────
def _money_kr(digits: str) -> str:
    """숫자 문자열 → '5,200,000원'. 빈 값은 '-'."""
    d = ''.join(ch for ch in (digits or '') if ch.isdigit())
    if not d:
        return '-'
    return f"{int(d):,}원"


# ─────────────────────────────────────────────────────────────
# 공사 확정 카드 편집 / 취소 헬퍼 (2026-07-09)
# ─────────────────────────────────────────────────────────────
_CONTRACT_TYPE_OPTIONS = ['외주', '내부', '일당', '기타']


def _load_active_constructors_flat() -> list:
    """활성 시공자 목록 (카테고리 flat, 이름만). 모달 multi_static_select 옵션 용."""
    try:
        from dashboard.utils.user_database import get_constructor_repository
        grouped = get_constructor_repository().get_grouped(active_only=True)
        names = []
        for cat_items in grouped.values():
            for c in cat_items:
                nm = (c.get('name') or '').strip()
                if nm and nm not in names:
                    names.append(nm)
        return names
    except Exception as exc:
        logger.warning(f'[SLACK/공사수정] 시공자 목록 로드 실패: {exc}')
        return []


def _multiselect_options(values: list) -> list:
    return [{'text': {'type': 'plain_text', 'text': v}, 'value': v} for v in values]


def _open_project_edit_modal(client, body) -> None:
    """[✏️ 내용 수정] 클릭 → 편집 가능 필드 7개 pre-fill 모달."""
    from dashboard.services.project_service import get_project_records

    trigger_id = body["trigger_id"]
    code = _cur_code(body["actions"][0].get("value"))
    channel = body.get("channel", {}).get("id", "") or body.get("container", {}).get("channel_id", "")
    message_ts = body.get("message", {}).get("ts", "") or body.get("container", {}).get("message_ts", "")

    if not code:
        return
    metadata = json.dumps({'code': code, 'channel': channel, 'message_ts': message_ts}, ensure_ascii=False)

    # placeholder(입력 없음) 즉시 오픈 → trigger_id 3초 안전. get_project_records(전체 로드)·
    #   시공자 로드가 무거워 views.open 앞에서 하면 만료(expired_trigger_id) → 로딩 먼저 뒤 update.
    #   input 은 placeholder→전체 전환 시 처음 생겨 pre-fill(initial_value) 정상 적용.
    try:
        _resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal", "callback_id": "submit_project_edit",
            "private_metadata": metadata,
            "title": {"type": "plain_text", "text": "공사 내용 수정"},
            "close": {"type": "plain_text", "text": "닫기"},
            "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                       "text": ":hourglass_flowing_sand: 프로젝트 정보 불러오는 중..."}}],
        })
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.warning(f'[SLACK/공사수정] placeholder 오픈 실패: {exc}')
        return
    view_id = ((_resp or {}).get('view') or {}).get('id', '')
    if not view_id:
        return

    records = get_project_records() or []
    project = next((r for r in records if (r.get('프로젝트 코드') or '').strip() == code), None)
    if not project:
        try:
            client.views_update(view_id=view_id, view={
                "type": "modal", "callback_id": "submit_project_edit",
                "title": {"type": "plain_text", "text": "공사 내용 수정"},
                "close": {"type": "plain_text", "text": "닫기"},
                "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                    "text": f":warning: `{code}` 프로젝트를 찾을 수 없어요. (시트에서 삭제/이동됐을 수 있음)"}}],
            })
        except Exception:
            pass
        return

    # 취소된 공사는 슬랙에서 고치지 않음 — 카드 취소 기능 전에 취소된 옛 카드는 버튼이 살아 있다 (2026-11-16 A7)
    from dashboard.services.project_state import spec_cancelled
    if spec_cancelled(project.get('수금 관련 특이사항')):
        try:
            client.views_update(view_id=view_id, view={
                "type": "modal", "callback_id": "submit_project_edit",
                "title": {"type": "plain_text", "text": "공사 내용 수정"},
                "close": {"type": "plain_text", "text": "닫기"},
                "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                    "text": (f":no_entry: `{code}`는 취소된 공사라 여기서 고칠 수 없어요.\n"
                             "다시 진행하는 공사라면 카드의 [↩️ 취소 되돌리기]를 먼저 눌러 주세요.")}}],
            })
        except Exception:
            pass
        return
    metadata = json.dumps({'code': code, 'channel': channel, 'message_ts': message_ts,
                           'base': _edit_form_base(project)}, ensure_ascii=False)

    # pre-fill 값 준비
    def _val(field):
        v = project.get(field, '')
        return '' if v in (None, '-', 'None') else str(v).strip()

    content = _val('공사 내용')
    contractor_raw = _val('시공자')
    contract_type_raw = _val('도급 구분')
    amount_raw = project.get('총액 1', '')
    amt_str = ''
    if amount_raw not in (None, '', '-'):
        try:
            amt_str = f"{int(float(str(amount_raw).replace(',', '').strip())):,}"
        except (ValueError, TypeError):
            amt_str = str(amount_raw)
    vat_raw = project.get('부가세')
    vat_sep = (
        vat_raw is True
        or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or vat_raw == 1
    )
    start_raw = _val('공사 시작')
    end_raw = _val('공사 종료')
    start_date = start_raw[:10] if len(start_raw) >= 10 else ''
    end_date = end_raw[:10] if len(end_raw) >= 10 else ''

    # multi-select initial (값이 옵션에 있는 것만)
    contract_type_current = [t.strip() for t in re.split(r'[,/]', contract_type_raw) if t.strip()]
    contract_type_initial = _multiselect_options([t for t in contract_type_current if t in _CONTRACT_TYPE_OPTIONS])

    constructor_names = _load_active_constructors_flat()
    # 기존 값 중 리스트에 없으면 추가 (비활성 시공자 유지)
    contractor_current = [n.strip() for n in re.split(r'[,/]', contractor_raw) if n.strip()]
    for n in contractor_current:
        if n not in constructor_names:
            constructor_names.append(n)
    contractor_initial = _multiselect_options([n for n in contractor_current if n in constructor_names])

    vat_option = {'text': {'type': 'plain_text', 'text': 'VAT 별도'},
                  'description': {'type': 'plain_text', 'text': '체크 해제 시 VAT 없음'},
                  'value': 'sep'}
    # 분류값('온라인'·'전화')·'-'는 미리 채우지 않음 — 업체 이름처럼 보여 그대로 저장되던 것 (2026-10-28 4차).
    #   비워 두고 제출하면 거래처명은 안 바뀜(아래 제출 처리: 값이 있을 때만 반영).
    from dashboard.services.partner_names import card_partner as _card_partner
    partner = _card_partner(_val('거래처명'))
    partner = '' if partner == '-' else partner[:75]

    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": f"프로젝트 `{code}` 수정"}},
        {
            # 거래처명 = 일을 맡긴 업체 (사업자명=등록증 상호는 계산서 기준이라 여기서 안 고침). 2026-10-22
            "type": "input", "block_id": "partner_name", "optional": True,
            "label": {"type": "plain_text", "text": "거래처명 (일을 맡긴 업체)"},
            "element": {
                "type": "external_select", "action_id": "value", "min_query_length": 1,
                "placeholder": {"type": "plain_text", "text": "예: 메이드바이 (목록에 없으면 이름 입력)"},
                **({"initial_option": {"text": {"type": "plain_text", "text": partner}, "value": partner}}
                   if partner else {}),
            },
        },
        {
            "type": "input", "block_id": "content", "optional": True,
            "label": {"type": "plain_text", "text": "공사 내용"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                **({"initial_value": content} if content else {}),
            },
        },
        {
            "type": "input", "block_id": "contract_type", "optional": True,
            "label": {"type": "plain_text", "text": "도급 구분 (최대 2개)"},
            "element": {
                "type": "multi_static_select", "action_id": "value",
                "max_selected_items": 2,
                "options": _multiselect_options(_CONTRACT_TYPE_OPTIONS),
                **({"initial_options": contract_type_initial} if contract_type_initial else {}),
            },
        },
        {
            "type": "input", "block_id": "contractor", "optional": True,
            "label": {"type": "plain_text", "text": "시공자"},
            "element": {
                "type": "multi_static_select", "action_id": "value",
                "options": _multiselect_options(constructor_names),
                **({"initial_options": contractor_initial} if contractor_initial else {}),
            },
        },
        {
            "type": "input", "block_id": "amount", "optional": True,
            "label": {"type": "plain_text", "text": "공사 금액"},
            "element": {
                "type": "plain_text_input", "action_id": "value",
                "placeholder": {"type": "plain_text", "text": "예: 15,000,000 (콤마·공백 무시됨)"},
                **({"initial_value": amt_str} if amt_str else {}),
            },
        },
        {
            "type": "input", "block_id": "vat", "optional": True,
            "label": {"type": "plain_text", "text": "부가세"},
            "element": {
                "type": "checkboxes", "action_id": "value",
                "options": [vat_option],
                **({"initial_options": [vat_option]} if vat_sep else {}),
            },
        },
        {
            "type": "context",
            "elements": [{
                "type": "mrkdwn",
                "text": ("ℹ️ 금액 · VAT는 *이 칸에 입력*하면 경영지원 확인 후 반영(요청) — "
                         "사유란에만 적으면 반영 안 돼요. 그 외 항목은 즉시 반영"),
            }],
        },
        {
            "type": "input", "block_id": "start_date", "optional": True,
            "label": {"type": "plain_text", "text": "공사 시작"},
            "element": {
                "type": "datepicker", "action_id": "value",
                **({"initial_date": start_date} if start_date else {}),
            },
        },
        {
            "type": "input", "block_id": "end_date", "optional": True,
            "label": {"type": "plain_text", "text": "공사 종료"},
            "element": {
                "type": "datepicker", "action_id": "value",
                **({"initial_date": end_date} if end_date else {}),
            },
        },
        {
            "type": "input", "block_id": "reason",
            "label": {"type": "plain_text", "text": "수정 사유 (필수)"},
            "element": {
                "type": "plain_text_input", "action_id": "value", "multiline": True,
                "placeholder": {"type": "plain_text",
                                "text": "예: 공사 내용 변경으로 공사 금액 상향 or 하향"},
            },
        },
    ]

    view = {
        "type": "modal",
        "callback_id": "submit_project_edit",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "공사 내용 수정"},
        "submit": {"type": "plain_text", "text": "저장"},
        "close": {"type": "plain_text", "text": "닫기"},
        "blocks": blocks,
    }
    client.views_update(view_id=view_id, view=view)


def _process_project_edit_submission(client, body, view) -> None:
    """편집 모달 제출 → project_slack_actions.perform_edit 호출."""
    from dashboard.services.project_slack_actions import perform_edit

    metadata = json.loads(view.get("private_metadata") or "{}")
    code = _cur_code(metadata.get("code", ""))
    if not code:
        return

    channel = metadata.get("channel", "")
    user_id = body.get("user", {}).get("id", "")

    values = view["state"]["values"]

    def _text(bid):
        return (values.get(bid, {}).get('value', {}) or {}).get('value', '') or ''

    def _multi(bid):
        opts = (values.get(bid, {}).get('value', {}) or {}).get('selected_options', []) or []
        return [o.get('value', '') for o in opts if o.get('value')]

    def _date(bid):
        return (values.get(bid, {}).get('value', {}) or {}).get('selected_date', '') or ''

    def _checked(bid):
        opts = (values.get(bid, {}).get('value', {}) or {}).get('selected_options', []) or []
        return bool(opts)

    partner = ((values.get('partner_name', {}).get('value', {}) or {}).get('selected_option') or {}).get('value', '')
    content = _text('content').strip()
    contract_types = _multi('contract_type')
    contractors = _multi('contractor')
    amount_raw = _text('amount').strip()
    vat_sep = _checked('vat')
    start_date = _date('start_date')
    end_date = _date('end_date')
    reason = _text('reason').strip()

    # 편집할 필드만 dict 구성 — 원본 값과 다를 때만 (관리 사이트도 diff 기반)
    from dashboard.services.project_service import get_project_records
    records = get_project_records() or []
    project = next((r for r in records if (r.get('프로젝트 코드') or '').strip() == code), None)
    if not project:
        return

    updates = {}
    if partner.strip() and partner.strip() != str(project.get('거래처명') or '').strip():
        updates['거래처명'] = partner.strip()
    if content and _norm_edit_val(content) != _norm_edit_val(project.get('공사 내용')):
        updates['공사 내용'] = content
    new_contract = ', '.join(contract_types)
    if _norm_edit_val(new_contract) != _norm_edit_val(project.get('도급 구분')):
        updates['도급 구분'] = new_contract
    new_contractor = ', '.join(contractors)
    if _norm_edit_val(new_contractor) != _norm_edit_val(project.get('시공자')):
        updates['시공자'] = new_contractor
    if amount_raw:
        digits = ''.join(ch for ch in amount_raw if ch.isdigit())
        if digits:
            new_amt = int(digits)
            try:
                cur_amt = int(float(str(project.get('총액 1', 0) or 0).replace(',', '').strip() or 0))
            except (ValueError, TypeError):
                cur_amt = 0
            if new_amt != cur_amt:
                updates['총액 1'] = new_amt
    # VAT는 체크박스 → bool. 원본과 다르면 반영.
    cur_vat_raw = project.get('부가세')
    cur_vat = (
        cur_vat_raw is True
        or (isinstance(cur_vat_raw, str) and cur_vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or cur_vat_raw == 1
    )
    if vat_sep != cur_vat:
        updates['부가세'] = vat_sep
    if start_date and start_date != (project.get('공사 시작') or '')[:10]:
        updates['공사 시작'] = start_date
    if end_date and end_date != (project.get('공사 종료') or '')[:10]:
        updates['공사 종료'] = end_date

    def _tell(text):
        try:
            client.chat_postEphemeral(channel=channel, user=user_id, text=text)
        except Exception:
            pass

    # 창을 연 사이 취소됐으면 저장 안 함 (2026-11-16 A7)
    from dashboard.services.project_state import spec_cancelled
    if spec_cancelled(project.get('수금 관련 특이사항')):
        _tell(f':no_entry: `{code}`는 그 사이 취소된 공사라 저장하지 않았어요.')
        return

    # 창을 연 때 값과 비교 — 직원이 바꾼 칸만 쓰고, 그 칸을 남도 바꿨으면 멈춤.
    #   'base' 없는 창(배포 전에 열린 창)은 예전처럼 지금 값과 비교.
    base = metadata.get('base')
    if isinstance(base, dict) and base:
        _digits = ''.join(ch for ch in amount_raw if ch.isdigit())
        submitted = {
            '거래처명': partner.strip() or None,
            '공사 내용': _norm_edit_val(content) or None,
            '도급 구분': new_contract,
            '시공자': new_contractor,
            '총액 1': str(int(_digits)) if _digits else None,
            '부가세': 'Y' if vat_sep else 'N',
            '공사 시작': start_date or None,
            '공사 종료': end_date or None,
        }
        changed, conflicts = _edit_form_changes(base, submitted, project)
        if conflicts:
            logger.info(f'[SLACK/공사수정] 창 연 뒤 다른 수정과 부딪혀 저장 안 함 ({code}): {conflicts}')
            _tell(f":warning: `{code}` 창을 연 뒤 다른 사람이 *{'·'.join(conflicts)}*을(를) 바꿔서 "
                  "아무것도 저장하지 않았어요.\n카드의 [✏️ 내용 수정]을 다시 눌러 지금 내용을 보고 고쳐 주세요.")
            return
        _kept = {k: v for k, v in updates.items() if k in changed}
        if len(_kept) != len(updates):
            logger.info(f'[SLACK/공사수정] 직원이 안 바꾼 칸은 쓰지 않음 ({code}): '
                        f'{sorted(set(updates) - set(_kept))}')
        updates = _kept

    if not updates:
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id,
                text=':information_source: 바뀐 내용이 없어 저장하지 않았어요.',
            )
        except Exception:
            pass
        return

    initial = _slack_user_to_initial(client, user_id) or '-'

    # 금액·부가세는 경영지원 ✅ 반영 요청 / 나머지는 즉시 반영 (한 모달 분기 제출)
    amount_updates = {k: v for k, v in updates.items() if k in _AMOUNT_EDIT_FIELDS}
    direct_updates = {k: v for k, v in updates.items() if k not in _AMOUNT_EDIT_FIELDS}

    applied_fields: list = []
    direct_failed_reason = ''
    # 1) 즉시 반영 (금액·부가세 외)
    if direct_updates:
        result = perform_edit(code, direct_updates, reason, initial)
        if result.get('ok'):
            applied_fields = list(direct_updates.keys())
            # 원본 공사 확정 카드도 최신 내용으로 재렌더 (2026-08-06). 기존엔 시트·PM 만
            # 반영되고 카드는 옛 내용으로 stale. latest_data 에 수정값 merge 로 넘겨
            # write-behind(시트 반영 지연) 레이스 회피.
            try:
                from dashboard.services.project_slack_notifier import refresh_project_card_license
                refresh_project_card_license(code, latest_data={**project, **direct_updates})
            except Exception as exc:
                logger.warning(f'[SLACK/공사수정] 공사 확정 카드 재렌더 실패 ({code}): {exc}')
            try:
                _post_project_edit_notice_card(client, code, project, direct_updates, reason, initial)
            except Exception as exc:
                logger.warning(f'[SLACK/공사수정] 영업_관리 알림 실패 ({code}): {exc}')
            # 공사 → 일정공유 자동 일정 — 여기서 날짜를 처음 넣거나 바꿔도 일정이 없으면 만들거나 이어받는다(11-30 점검:
            #   PM 화면에서만 만들어졌음). 확인 창이 없어서 옮기기·지우기는 하지 않음(decision None) — '확인할 공사'가 묻는다
            try:
                from dashboard.services import auto_calendar
                if auto_calendar.enabled():
                    auto_calendar.after_save_bg(dict(project), {**project, **direct_updates}, f'slack:{initial}', None)
            except Exception as exc:
                logger.error(f'[자동 일정] 슬랙 공사 수정 뒤 처리 실패 ({code}): {type(exc).__name__}: {exc}',
                             extra={'force_alert': True})
        else:
            direct_failed_reason = result.get('reason', 'unknown')

    # 2) 금액·부가세 → 경영지원 반영 요청 카드 (계산서봇 발송, ✅ 시 반영)
    request_sent = False
    dup_pending = None  # 동일 프로젝트에 같은 미반영 요청이 이미 있으면 중복 카드 skip (2026-09-09)
    if amount_updates:
        _existing = _find_pending_amount_request(code)
        if _existing and _same_amount_updates(_existing.get('updates', {}), amount_updates):
            dup_pending = _existing
            logger.info(
                f'[SLACK/공사금액] 중복 요청 skip — 동일 미반영 요청 존재 ({code}, '
                f'기존 {_existing.get("requested_at")} by {_existing.get("requester_initial")})'
            )
        else:
            try:
                req_ts = _post_amount_edit_request_card(project, amount_updates, reason, user_id, initial)
                request_sent = bool(req_ts)
            except Exception as exc:
                logger.error(f'[SLACK/공사금액] 요청 카드 발송 예외 ({code}): {exc}', exc_info=True)

    # 3) 요청자 안내
    _notify_project_edit_result(
        client, channel, user_id, code,
        applied_fields, direct_failed_reason, amount_updates, request_sent,
        dup_pending=dup_pending,
    )


def _fmt_edit_field_change(field: str, old_value, new_value, current_vat_after: bool) -> str:
    """수정 알림 카드 한 줄 렌더링. 부가세/총액은 사람이 읽기 쉬운 포맷으로."""
    def _money(v):
        try:
            d = int(float(str(v).replace(',', '').strip() or 0))
            return f'{d:,}원' if d else '-'
        except (ValueError, TypeError):
            return str(v) if v not in (None, '') else '-'

    def _vat_label(v):
        if v is True or (isinstance(v, str) and v.strip().upper() in ('TRUE', 'Y', 'YES', '1')) or v == 1:
            return 'VAT 별도'
        return 'VAT 없음'

    def _txt(v):   # 거래처명·공사 내용 등 시트 값 — 슬랙 표기 이스케이프(5차 점검 #6)
        s = str(v).strip() if v is not None else ''
        return _slack_esc_txt(s) if s else '-'

    if field == '총액 1':
        old_disp = _money(old_value)
        new_disp = _money(new_value)
        vat_suffix = f' ({_vat_label(current_vat_after)})' if new_disp != '-' else ''
        return f'  • 공사 금액 : {old_disp} → {new_disp}{vat_suffix}'
    if field == '부가세':
        return f'  • 부가세 : {_vat_label(old_value)} → {_vat_label(new_value)}'
    return f'  • {field} : {_txt(old_value)} → {_txt(new_value)}'


def _post_project_edit_notice_card(
    client, code: str, before_project: dict, updates: dict, reason: str, initial: str,
) -> None:
    """수정 완료 후 #영업_관리 채널에 알림 카드 발송."""
    channel_id = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if not channel_id:
        logger.debug('[SLACK/공사수정] SLACK_INVOICE_CHANNEL_ID 미설정 — 알림 skip')
        return

    biz = (before_project.get('사업자명') or '-').strip() or '-'
    addr = (before_project.get('현장 주소') or '-').strip() or '-'
    now_str = datetime.now().strftime('%m.%d %H:%M')

    # 부가세 반영된 최종 상태 (총액 라벨용)
    vat_after_raw = updates.get('부가세', before_project.get('부가세'))
    vat_after = (
        vat_after_raw is True
        or (isinstance(vat_after_raw, str) and vat_after_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or vat_after_raw == 1
    )

    change_lines = []
    # 표시 순서 고정 (모달 순서와 동일)
    field_order = ['거래처명', '공사 내용', '도급 구분', '시공자', '총액 1', '부가세', '공사 시작', '공사 종료']
    for f in field_order:
        if f not in updates:
            continue
        change_lines.append(_fmt_edit_field_change(f, before_project.get(f, ''), updates[f], vat_after))

    lines = [
        f'🔔 *[공사 내용 수정 알림]*  `{code}`',
        '--------------------------------------------',
        *_site_head_lines(before_project),   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
        f'📍 현장 주소 : {_slack_esc_txt(addr)}',  # 표시만 이스케이프(5차 점검 #6) — 현장 주소는 리드 원문일 수 있음
        f'📝 수정 사유 : {reason.strip()}',
        '📋 변경 내역',
        *change_lines,
        f'👤 수정자 : {initial}  {now_str}',
        '--------------------------------------------',
    ]
    text = '⠀\n' + '\n'.join(lines)
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]},
    ]

    try:
        client.conversations_join(channel=channel_id)
    except Exception:
        pass
    resp = client.chat_postMessage(
        channel=channel_id, text=text, blocks=blocks, unfurl_links=False,
    )
    if resp.get('ok'):
        logger.info(
            f'[SLACK/공사수정] 영업_관리 알림 발송 완료: {code} ts={resp.get("ts")}'
        )
    else:
        logger.warning(f'[SLACK/공사수정] 영업_관리 알림 실패: {resp}')


def _notify_project_edit_result(
    client, channel: str, user_id: str, code: str,
    applied_fields: list, direct_failed_reason: str,
    amount_updates: dict, request_sent: bool,
    dup_pending: dict = None,
) -> None:
    """공사 정보 수정 제출 결과를 요청자에게 ephemeral 로 안내."""
    _label = {'총액 1': '공사 금액', '부가세': '부가세'}
    parts: list = []
    if applied_fields:
        names = ', '.join(_label.get(f, f) for f in applied_fields)
        parts.append(f':white_check_mark: `{code}` 수정 완료 — {names}')
    if direct_failed_reason:
        parts.append(f':x: `{code}` 일부 항목 수정 실패: {_reason_ko(direct_failed_reason)}')
    if amount_updates:
        amt_names = ', '.join(_label.get(f, f) for f in amount_updates)
        if dup_pending:
            _when = dup_pending.get('requested_at', '')
            _who = dup_pending.get('requester_initial', '')
            parts.append(
                f':information_source: *{amt_names}* 은(는) 이미 동일한 *미반영 요청*이 대기 중이에요 '
                f'(요청 {_who} {_when}). 중복 요청은 보내지 않았으니 경영지원 반영을 기다려 주세요.'
            )
        elif request_sent:
            parts.append(
                f':hourglass_flowing_sand: *{amt_names}* 은(는) 경영지원에 *수정 요청*으로 전달됐어요. '
                f'경영지원이 직접 반영 후 DM 으로 알려드려요.'
            )
        else:
            parts.append(
                f':warning: *{amt_names}* 수정 요청 전달에 실패했어요. 경영지원에 직접 문의해주세요.'
            )
    if not parts:
        parts.append(':information_source: 바뀐 내용이 없어 저장하지 않았어요.')
    try:
        client.chat_postEphemeral(channel=channel, user=user_id, text='\n'.join(parts))
    except Exception:
        pass


def _same_amount_updates(a: dict, b: dict) -> bool:
    """두 금액수정 updates 가 실질 동일한지 (필드·값 정규화 비교). 중복 요청 판정용.
    금액은 정수화(_amt_int), 부가세는 별도/포함 bool(_vat_is_sep)로 정규화해 비교.
    """
    def _norm(d):
        return {k: (_vat_is_sep(v) if k == '부가세' else _amt_int(v))
                for k, v in (d or {}).items()}
    return _norm(a) == _norm(b)


_PENDING_REQ_TTL = 60 * 60 * 24 * 400   # 금액 수정·매출 0원 반영 요청 대기(반영되면 지움, 11-16 60일→400일)


def _find_pending_amount_request(code: str):
    """같은 프로젝트의 '미반영' 금액수정 요청 pending 을 찾는다 (중복 방지용, 2026-09-09).

    pending 키(project_amount_req:{ch}:{ts})는 반영 완료(✅) 시 삭제되므로 '존재=미반영'.
    반영 지연 중 요청자가 같은 수정을 재요청하면 카드가 중복 생성되던 문제(G4072-YM 2건) 방지.
    Returns payload dict(+_ts) or None.
    """
    code = (code or '').strip()
    if not code:
        return None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return None
    try:
        for k in rc.scan_iter(match='project_amount_req:*', count=500):
            ks = k.decode() if isinstance(k, (bytes, bytearray)) else k
            if ks.endswith(':proc'):  # 처리락 키는 제외
                continue
            raw = rc.get(k)
            if not raw:
                continue
            try:
                data = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
            except Exception:
                continue
            if (data.get('code') or '').strip() == code:
                data = dict(data)
                data['_ts'] = ks.rsplit(':', 1)[-1]
                return data
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] pending 조회 실패 ({code}): {exc}')
    return None


def _post_amount_edit_request_card(
    project: dict, amount_updates: dict, reason: str,
    requester_id: str, requester_initial: str,
):
    """공사 금액/부가세 수정 요청 카드 → #영업_관리 (공사봇 발송).

    금액은 경영지원(황샛별)이 PM 에서 **직접 반영** 후 ✅ 하면 카드 완료 + 요청자 DM.
    (시스템은 시트를 쓰지 않음.) 공사 건이라 '공사 현황 알림 봇' 명의. ✅ 이벤트는
    계산서봇이 받지만 카드 갱신은 공사봇 클라이언트로. Returns ts / None. Redis pending.
    """
    proj = _project_client()
    if proj is None:
        logger.warning('[SLACK/공사금액] 공사봇 미가용 — 금액 수정 요청 카드 발송 불가')
        return None
    channel_id = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if not channel_id:
        logger.warning('[SLACK/공사금액] SLACK_INVOICE_CHANNEL_ID 미설정')
        return None

    code = (project.get('프로젝트 코드') or '').strip()
    biz = (project.get('사업자명') or '-').strip() or '-'
    addr = (project.get('현장 주소') or '-').strip() or '-'
    now_str = datetime.now().strftime('%m.%d %H:%M')
    vat_after = _vat_is_sep(amount_updates.get('부가세', project.get('부가세')))

    change_lines = [
        _fmt_edit_field_change(f, project.get(f, ''), amount_updates[f], vat_after)
        for f in _AMOUNT_EDIT_FIELDS if f in amount_updates
    ]
    lines = [
        f'🔔 *[공사 금액 수정 요청]*  `{code}`',
        '--------------------------------------------',
        *_site_head_lines(project),   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
        f'📍 현장 주소 : {_slack_esc_txt(addr)}',  # 표시만 이스케이프(5차 점검 #6) — 현장 주소는 리드 원문일 수 있음
        f'📝 수정 사유 : {reason.strip()}',
        '📋 요청 내역',
        *change_lines,
        *([w] if (w := _vat_off_paid_warning(project, amount_updates)) else []),
        f'👤 요청자 : {requester_initial}  {now_str}',
        '--------------------------------------------',
    ]
    text = '⠀\n' + '\n'.join(lines)
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn',
            'text': '경영지원이 *직접 반영*한 뒤 ✅ 하면 요청자에게 완료 DM 이 전송돼요.'}]},
    ]
    try:
        proj.conversations_join(channel=channel_id)
    except Exception:
        pass
    resp = proj.chat_postMessage(channel=channel_id, text=text, blocks=blocks, unfurl_links=False)
    if not resp.get('ok'):
        logger.warning(f'[SLACK/공사금액] 요청 카드 발송 실패 ({code}): {resp}')
        return None
    ts = resp.get('ts')
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        payload = {
            'code': code,
            'updates': amount_updates,
            'reason': reason.strip(),
            'requester_id': requester_id,
            'requester_initial': requester_initial,
            'before': {f: project.get(f, '') for f in _AMOUNT_EDIT_FIELDS},
            'biz': biz, 'addr': addr, 'requested_at': now_str,
            'card_text': text,
        }
        # 400일 + DB 사본 — 60일이면 오래 걸린 요청이 대기 목록에서 조용히 빠졌다(11-16). 반영(✅) 때 지운다
        _req = json.dumps(payload, ensure_ascii=False, default=str)
        rc.set(f'project_amount_req:{channel_id}:{ts}', _req, ex=_PENDING_REQ_TTL)
        from dashboard.utils import durable_kv as _dkv
        _dkv.put(f'project_amount_req:{channel_id}:{ts}', _req, _PENDING_REQ_TTL)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] pending 저장 실패 ({code}): {exc}')
    # 이카운트 올리기 '수정 사유' 칸용 — 요청 카드는 반영 때 지워져서 사유만 따로 남김(11-26)
    from dashboard.services.ecount_sales import remember_reason
    remember_reason(code, reason)
    logger.info(f'[SLACK/공사금액] 수정 요청 카드 발송: {code} ts={ts}')
    return ts


def _maybe_apply_amount_request(client, channel: str, ts: str, checker_user_id: str) -> bool:
    """✅(황샛별) on 금액 수정 요청 카드 → 카드 '반영 완료' 갱신 + 요청자 완료 DM.

    금액·부가세는 **경영지원(황샛별)이 PM 에서 직접 수정**하므로 시스템은 시트를 쓰지 않음.
    ✅ 는 '직접 반영했다'는 완료 신호 → 카드 갱신 + 요청자 통보만. 요청 카드 아니면 False.
    """
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return False
    key = f'project_amount_req:{channel}:{ts}'
    raw = rc.get(key)
    if not raw:
        return False
    # 중복 처리 방지 (동시/재전송) — 먼저 잡은 이벤트만
    if not rc.set(f'{key}:proc', '1', nx=True, ex=120):
        return True
    try:
        data = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
    except Exception:
        rc.delete(f'{key}:proc')
        return True

    code = _cur_code(data.get('code', ''))
    requester_id = data.get('requester_id', '')
    requester_ini = data.get('requester_initial', '-')
    checker_ini = _slack_user_to_initial(client, checker_user_id) or '-'
    updates = data.get('updates', {}) or {}
    before = data.get('before', {}) or {}

    # ── PM 미반영 상태에서 ✅ 감지 (2026-08-07) ──
    # 금액은 시스템이 안 쓰고 경영지원이 PM 에서 직접 반영하는 구조라, PM 반영 없이
    # ✅ 만 누르면 요청자에게 '완료' DM 이 잘못 나가고 카드도 완료로 바뀜. 실제 시트에
    # 요청 필드가 하나도 안 바뀌었으면 완료 처리하지 않고 경고 + pending 유지(재클릭 허용).
    from dashboard.services.project_service import get_project_records
    from dashboard.services.project_slack_notifier import refresh_project_card_license

    def _find_proj(force):
        try:
            recs = get_project_records(force_refresh=force) or []
            return next((r for r in recs if (r.get('프로젝트 코드') or '').strip() == code), None)
        except Exception as exc:
            logger.warning(f'[SLACK/공사금액] 프로젝트 조회 실패 ({code}, force={force}): {exc}')
            return None

    # 시트(권위) 우선 → 미반영이면 캐시(PM 편집 시 즉시 갱신) 재확인 → write-behind 지연 오탐 방지
    proj_sheet = _find_proj(True)
    applied = _amount_request_applied(proj_sheet, before, updates)
    render_proj = proj_sheet
    if applied is False:
        proj_cache = _find_proj(False)
        if _amount_request_applied(proj_cache, before, updates) is True:
            applied = True
            render_proj = proj_cache

    if applied is False:
        # 시트·캐시 모두 반영 없음 → PM 미반영 의심. 완료 처리 skip, pending 유지.
        logger.warning(
            f'[SLACK/공사금액] ⚠️ PM 미반영 상태 ✅ 감지 ({code}) by {checker_ini} — 완료 처리 skip'
        )
        _warn_amount_not_applied(client, channel, ts, code, checker_user_id, before, updates, render_proj)
        rc.delete(f'{key}:proc')  # 락만 해제 → PM 반영 후 ✅ 재클릭(뗐다 다시) 시 재처리 가능
        return True

    # ── 정상 완료 처리 (반영 확인됨 또는 조회 불가로 검증 skip) ──
    rc.delete(key)  # pending 소비
    from dashboard.utils import durable_kv as _dkv
    _dkv.delete(key)
    logger.info(f'[SLACK/공사금액] ✅ 완료 처리 {code} by {checker_ini} (요청 {requester_ini}) — 경영지원 직접 반영')
    _mark_amount_request_done(channel, ts, data, checker_ini)
    _dm_amount_request_done(requester_id, code, data, checker_ini)
    _notify_payer_share_after_amount_edit(channel, ts, code, render_proj, requester_id, checker_user_id)
    # 원본 공사 확정 카드도 최신 금액으로 재렌더 (2026-08-06). 이미 조회한 레코드 재사용.
    try:
        if render_proj:
            refresh_project_card_license(code, latest_data=render_proj)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 공사 확정 카드 재렌더 실패 ({code}): {exc}')
    return True


def _notify_payer_share_after_amount_edit(channel: str, ts: str, code: str, proj,
                                         requester_id: str, checker_user_id: str) -> None:
    """금액 수정 반영(✅) 후 — 나눠 내는 공사인데 사람별 부담액 합계가 새 공사 금액과 안 맞으면
    요청 카드 스레드(요청자·반영자 멘션)와 요청자 DM 으로 '부담자 설정도 고쳐 달라' 안내 (2026-10-26).
    부담액은 공사 금액을 따라 자동으로 안 바뀌어 308호(-30만)·309호(부가세 없앰)가 어긋난 채 남았다."""
    if not proj:
        return
    try:
        from dashboard.services.payer_split import split_share_notice, SHARE_NOTICE_ACTION
        msg = split_share_notice(proj)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 부담액 합계 점검 실패 — 부담자 안내를 못 보냄 ({code}): {exc}')
        return
    if not msg:
        return
    body = (f"⚠️ *부담자 금액도 고쳐 주세요*  `{code}`\n"
            f"나눠 내는 공사인데, 바뀐 공사 금액과 사람별 부담액 합계가 맞지 않아요.\n"
            f"• {msg}\n{SHARE_NOTICE_ACTION}")
    mentions = ' '.join(f'<@{u}>' for u in dict.fromkeys([requester_id, checker_user_id]) if u)
    proj_cli = _project_client()
    if proj_cli is not None:
        try:
            proj_cli.chat_postMessage(channel=channel, thread_ts=ts,
                                      text=(f'{mentions}\n' if mentions else '') + body)
        except Exception as exc:
            logger.warning(f'[SLACK/공사금액] 부담액 안내 댓글 실패 ({code}): {exc}')
    dm = _dm_client()
    if dm is not None and requester_id:
        try:
            im = dm.conversations_open(users=requester_id)
            dm_ch = ((im.get('channel') or {}) or {}).get('id')
            if dm_ch:
                dm.chat_postMessage(channel=dm_ch, text=body)
        except Exception as exc:
            logger.warning(f'[SLACK/공사금액] 부담액 안내 DM 실패 ({code}): {exc}')
    logger.info(f'[SLACK/공사금액] 나눠 내는 공사 부담액 불일치 안내 ({code}): {msg}')


def _warn_amount_not_applied(
    client, channel: str, ts: str, code: str, checker_user_id: str,
    before: dict, updates: dict, proj,
) -> None:
    """✅ 눌렀지만 시트·캐시에 금액 반영이 없을 때 경고 (완료 처리 안 함).

    요청 카드 thread 에 경고(공사봇) + 누른 사람에게 ephemeral. 카드는 '요청'
    상태 유지 → PM 반영 후 ✅ 를 뗐다 다시 눌러야 완료됨. 2026-08-07.
    """
    vat_after = _vat_is_sep(updates.get('부가세', before.get('부가세')))
    req_lines = [
        _fmt_edit_field_change(f, before.get(f, ''), updates[f], vat_after)
        for f in _AMOUNT_EDIT_FIELDS if f in updates
    ]
    cur_amt = _amt_int(proj.get('총액 1')) if proj else None
    cur_line = f'\n• 현재 시트 금액 : {cur_amt:,}원' if cur_amt is not None else ''
    warn = (
        f'⚠️ *`{code}` 변경 요청한 금액이 아직 시트에 반영되지 않았어요.*\n'
        f'PM 사이트나 구글 시트에 요청 금액을 반영한 뒤 ✅ 를 눌러주세요.\n'
        + ('\n'.join(req_lines) + '\n' if req_lines else '')
        + cur_line.lstrip('\n')
        + '\n\n_반영 후, 체크(✅)를 한 번 뗐다가 다시 눌러주세요._'
    )
    # 요청 카드 thread 경고 (카드를 올린 공사봇으로)
    try:
        proj_client = _project_client()
        if proj_client:
            proj_client.chat_postMessage(channel=channel, thread_ts=ts, text=warn)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 미반영 경고 thread 실패 ({code}): {exc}')
    # 누른 사람에게 ephemeral (즉시 인지)
    try:
        client.chat_postEphemeral(channel=channel, user=checker_user_id, text=warn)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 미반영 경고 ephemeral 실패 ({code}): {exc}')


def _mark_amount_request_done(channel: str, ts: str, data: dict, checker_ini: str) -> None:
    """반영 완료 후 요청 카드 갱신 (헤더 → 완료, 반영자·시각 추가).

    카드는 공사봇이 올렸으므로 공사봇 클라이언트로 chat_update (같은 봇만 수정 가능).
    """
    proj = _project_client()
    if proj is None:
        logger.warning('[SLACK/공사금액] 공사봇 미가용 — 카드 갱신 skip')
        return
    now_str = datetime.now().strftime('%m.%d %H:%M')
    orig = data.get('card_text', '') or ''
    new_text = orig.replace('🔔 *[공사 금액 수정 요청]*', '✅ *[공사 금액 수정 완료]*')
    new_text += f'\n☑️ 반영 : {checker_ini}  {now_str}'
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': new_text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn',
            'text': f'✅ {checker_ini} 확인·반영 완료 · 요청자에게 DM 전송됨'}]},
    ]
    try:
        proj.chat_update(channel=channel, ts=ts, text=new_text, blocks=blocks)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 카드 갱신 실패 (ts={ts}): {exc}')


def _dm_amount_request_done(requester_id: str, code: str, data: dict, checker_ini: str) -> None:
    """요청자에게 금액 반영 완료 DM (im:write 있는 메인봇으로 발송)."""
    if not requester_id:
        return
    updates = data.get('updates', {}) or {}
    before = data.get('before', {}) or {}
    vat_after = _vat_is_sep(updates.get('부가세', before.get('부가세')))
    lines = [f':white_check_mark: *공사 금액 수정 요청 반영 완료*  `{code}`']
    lines.append('_(요청 내역)_')
    for f in _AMOUNT_EDIT_FIELDS:
        if f in updates:
            lines.append(_fmt_edit_field_change(f, before.get(f, ''), updates[f], vat_after))
    lines.append(f'\n경영지원({checker_ini})이 직접 반영 처리했어요.')
    text = '\n'.join(lines)
    # DM 은 im:write 있는 메인봇으로 (계산서봇은 DM 개설 불가)
    dm = _dm_client()
    if dm is None:
        logger.warning('[SLACK/공사금액] 메인봇 토큰 미설정 — 완료 DM skip')
        return
    try:
        im = dm.conversations_open(users=requester_id)
        dm_ch = ((im.get('channel') or {}) or {}).get('id')
        if dm_ch:
            dm.chat_postMessage(channel=dm_ch, text=text)
    except Exception as exc:
        logger.warning(f'[SLACK/공사금액] 완료 DM 실패 (requester={requester_id}): {exc}')


def apply_project_cancel_to_slack(code: str, project: dict, initial: str,
                                  *, channel: str = None, ts: str = None,
                                  send_dm: bool = True, reason: str = '') -> None:
    """공사 취소 슬랙 반영 (슬랙 버튼·PM 사이트·리컨사일러 공용).

    ① 공사확정 원본 카드를 방문 취소 UI 스타일로 회색 업데이트(+[↩️ 취소 되돌리기])
    ② 원본 카드 스레드에 취소 댓글
    ③ 경영지원(샛별)에게 DM — send_dm=True(기본, 버튼/PM=영업이 취소 → 경영지원에 통보).
       리컨사일러 경로(샛별이 시트 직접 정리=본인이 인지)는 send_dm=False 로 skip.

    channel/ts 미지정 시 project_card_msg:{code} 로 카드 조회(PM 경로).
    """
    code = (code or '').strip()
    project = project or {}
    initial = initial or '-'
    pclient = _project_client()

    # 리컨사일러 중복·오표기 방지 — 취소는 PM 편집이므로 마커. 슬랙 버튼·PM 공통.
    #   (없으면 10분 폴러가 특이사항·공사확정 변화를 '시트 직접수정'으로 또 댓글·취소 재실행)
    #   2시간: 15분이면 서버 재시작으로 폴러 주기가 밀릴 때 만료돼 취소가 두 번 처리될 수 있음
    #   (2026-10-06 R4029-JK 일반 편집 중복 사례). 취소는 드물고 중복 영향이 커서 넉넉히.
    try:
        from dashboard.utils.redis_client import get_redis_client as _grc_pm
        _grc_pm().redis.setex(f'project_pm_edit:{code}', 7200, '취소')
    except Exception:
        pass

    # 연결 리드 '공사 확정' → '공사 취소' (다른 진행 공사가 없을 때만, 백그라운드). 세 경로 공용 (2026-11-16)
    try:
        from dashboard.services.lead_project_link import sync_lead_status_async
        sync_lead_status_async(code, project, cancelled=True)
    except Exception as exc:
        logger.warning(f'[PROJECT_CANCEL] {code} 리드 상태 맞추기 시작 실패: {exc}')

    # 카드 위치 확보 (슬랙 버튼은 인자로, PM 은 매핑으로)
    if not (channel and ts):
        try:
            from dashboard.utils.redis_client import get_redis_client
            _m = get_redis_client().redis.get(f'project_card_msg:{code}')
            _m = _m.decode() if isinstance(_m, bytes) else _m
            if _m and '|' in _m:
                channel, ts = _m.split('|', 1)
        except Exception as exc:
            logger.warning(f'[SLACK/공사취소] 카드 매핑 조회 실패 ({code}): {exc}')

    cancel_time = datetime.now().strftime('%Y.%m.%d. %H:%M')

    # ① 원본 카드 회색 업데이트 + ② 취소 댓글
    if pclient and channel and ts:
        try:
            from dashboard.services.project_slack_notifier import _build_message
            from dashboard.services.business_license_handler import verify_license_exists
            try:
                license_attached = verify_license_exists(code)
            except Exception:
                license_attached = False
            original_text = _build_message(project, code, license_attached=license_attached)
            clean_text = '\n'.join(ln.replace('*', '') for ln in original_text.split('\n')).strip()
            _reason_line = f"취소 사유 : {reason.strip()}\n" if (reason or '').strip() else ''
            new_text = (
                f"🚫 *공사 취소*  `{code}`\n"   # 사유는 아래 줄 — 예전 '고객 요청으로'는 사유와 상관없이 고정(10-28 4차)
                f"취소자 : {initial}\n"
                f"{_reason_line}"
                f"취소 시간 : {cancel_time}\n"
                f"\n```\n{clean_text}\n```"
            )
            new_blocks = [
                {"type": "section", "text": {"type": "mrkdwn", "text": new_text}},
                {"type": "actions", "elements": [{
                    "type": "button",
                    "text": {"type": "plain_text", "text": "↩️ 취소 되돌리기", "emoji": True},
                    # 확인 창 대신 재개 사유 입력 창이 뜬다 (2026-11-03)
                    "style": "primary", "value": code, "action_id": "project_uncancel",
                }]},
                {"type": "context", "elements": [{"type": "mrkdwn", "text": "⠀"}]},
            ]
            pclient.chat_update(channel=channel, ts=ts, text=new_text, blocks=new_blocks)
        except Exception as exc:
            logger.error(f"[SLACK/공사취소] 카드 갱신 실패 ({code}): {exc}", exc_info=True)
        try:
            _cmt = f"🚫 공사 취소 처리됨 — 취소자 {initial} · {cancel_time}"
            if (reason or '').strip():
                _cmt += f"\n📝 사유 : {reason.strip()}"
            pclient.chat_postMessage(
                channel=channel, thread_ts=ts,
                text=_cmt,
                unfurl_links=False, unfurl_media=False)
        except Exception as exc:
            logger.warning(f"[SLACK/공사취소] 취소 댓글 실패 ({code}): {exc}")
    else:
        logger.warning(f'[SLACK/공사취소] 카드 없음 — 카드 갱신·댓글 skip ({code})')

    # ③ 경영지원(샛별) DM — 리컨사일러(샛별 본인 시트정리)면 send_dm=False 로 생략.
    if send_dm:
        try:
            dm = _dm_client()
            if dm:
                biz = (project.get('사업자명') or '-').strip() or '-'
                addr = (project.get('현장 주소') or '-').strip() or '-'
                amt_raw = project.get('총액 1', '')
                try:
                    _a = int(float(str(amt_raw).replace(',', '').strip() or 0))
                    amt_disp = f'{_a:,}원' if _a else '-'
                except (ValueError, TypeError):
                    amt_disp = '-'
                for _cid in _SETTLEMENT_CHECKER_IDS:
                    dm.chat_postMessage(
                        channel=_cid,
                        text=(f"🚫 *[공사 취소]*  `{code}`\n"
                              f"{_site_head_text(project)}\n📍 {_slack_esc_txt(addr)}\n💲 {amt_disp}\n"
                              f"👤 취소자 : {initial} · {cancel_time}"),
                        unfurl_links=False, unfurl_media=False)
        except Exception as exc:
            logger.warning(f"[SLACK/공사취소] 샛별 DM 실패 ({code}): {exc}")


def _process_project_cancel(client, body) -> None:
    """[❌ 공사 취소] 확인 → perform_cancel → 카드 회색 업데이트 + 취소 댓글.

    취소자 표기는 이니셜(방문 취소·기타 알림과 통일). 감사 로그용 by_user 는
    슬랙 표시명 fallback 이니셜 사용. 슬랙 반영은 apply_project_cancel_to_slack 공용.
    """
    from dashboard.services.project_slack_actions import perform_cancel

    code = _cur_code(body["actions"][0].get("value"))
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]
    if not code:
        return

    initial = _slack_user_to_initial(client, user_id) or '-'
    result = perform_cancel(code, initial)

    if not result.get('ok'):
        reason = result.get('reason', 'unknown')
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id,
                text=f':x: `{code}` 취소 실패: {_reason_ko(reason)}',
            )
        except Exception:
            pass
        return

    # 슬랙 반영 (카드 회색 + 취소 댓글) — PM 취소와 공용.
    apply_project_cancel_to_slack(
        code, result.get('project') or {}, initial,
        channel=channel, ts=message_ts)


def _open_project_cancel_reason_modal(client, body) -> None:
    """[❌ 공사 취소] → 취소 사유 입력 모달 (2026-09-16). submit 시 #영업_관리 승인 요청."""
    code = _cur_code(body["actions"][0].get("value"))
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    trigger_id = body["trigger_id"]
    if not code:
        return
    metadata = json.dumps({"code": code, "channel": channel, "message_ts": message_ts})
    view = {
        "type": "modal",
        "callback_id": "submit_project_cancel_reason",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "공사 취소"},
        "submit": {"type": "plain_text", "text": "공사 취소"},
        "close": {"type": "plain_text", "text": "닫기"},
        "blocks": [
            # 2026-10-28: 예전 문구('취소 요청 · 경영지원 확인 후 반영')와 달리 제출 즉시 취소된다 — 기다리는 건 매출 0원뿐
            {"type": "section", "text": {"type": "mrkdwn", "text": (
                f":warning: 제출하면 *{code}* 공사가 바로 취소돼요.\n"
                "_매출 0원 처리만 경영지원 확인(:white_check_mark:) 뒤에 반영돼요._")}},
            {"type": "input", "block_id": "reason",
             "label": {"type": "plain_text", "text": "취소 사유 (필수)"},
             "hint": {"type": "plain_text", "text": "예: 고객 변심 / 타업체 진행 / 계약 해지"},
             "element": {"type": "plain_text_input", "action_id": "value",
                         "multiline": True, "min_length": 2, "max_length": 500}},
        ],
    }
    client.views_open(trigger_id=trigger_id, view=view)


def _project_cancel_amount_disp(project: dict) -> str:
    """취소 요청 카드용 금액 표시 (부가세 반영). _post_project_cancel_notice_card 와 동일 규칙."""
    amt_raw = project.get('총액 1', '')
    try:
        amt_int = int(float(str(amt_raw).replace(',', '').strip() or 0))
        amt_disp = f'{amt_int:,}원' if amt_int else '-'
    except (ValueError, TypeError):
        amt_disp = '-'
    if amt_disp != '-':
        vat_raw = project.get('부가세')
        vat_sep = (vat_raw is True
                   or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
                   or vat_raw == 1)
        amt_disp = f"{amt_disp} ({'VAT 별도' if vat_sep else 'VAT 없음'})"
    return amt_disp


def _project_cancel_received(project: dict) -> tuple:
    """취소 공사에 이미 받은 돈 (합계, '계약금 870,000원 · 잔금 …' 표시). 없으면 (0, '').
    취소 알림에 받은 돈이 안 보여 담당자가 반환할 돈을 놓쳤다(2026-11-30 R4322-TH 계약금)."""
    parts, total = [], 0
    for stage in ('계약금', '중도금', '잔금'):
        try:
            v = int(float(str(project.get(stage, '') or 0).replace(',', '').replace('₩', '').strip() or 0))
        except (ValueError, TypeError):
            v = 0
        if v > 0:
            parts.append(f'{stage} {v:,}원')
            total += v
    return total, ' · '.join(parts)


def _send_cancel_money_request_card(project: dict, reason: str,
                                    requester_initial: str, requester_id: str):
    """공사 취소 '매출 0원 반영 요청' 카드 → #영업_관리(공사봇) + Redis pending. PM·슬랙 공용.
    황샛별 :white_check_mark: 시 _maybe_apply_cancel_money_request 가 총액 1=0 반영. Returns ts / None."""
    proj_client = _project_client()
    channel_id = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if proj_client is None or not channel_id:
        logger.warning('[SLACK/취소매출0] 공사봇/채널 미가용 — 요청 카드 발송 불가')
        return None
    code = (project.get('프로젝트 코드') or '').strip()
    biz = (project.get('사업자명') or '-').strip() or '-'
    addr = (project.get('현장 주소') or '-').strip() or '-'
    amt_disp = _project_cancel_amount_disp(project)
    _recv_total, recv_disp = _project_cancel_received(project)
    now_str = datetime.now().strftime('%m.%d %H:%M')
    lines = [
        f'💰 *[공사 취소 — 매출 0원 반영 요청]*  `{code}`',
        '--------------------------------------------',
        *_site_head_lines(project),   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
        f'📍 현장 주소 : {_slack_esc_txt(addr)}',  # 표시만 이스케이프(5차 점검 #6) — 현장 주소는 리드 원문일 수 있음
        f'💵 취소 전 금액 : {amt_disp}  →  0원',
        *([f'💳 이미 받은 돈 : {recv_disp}'] if recv_disp else []),
        f'📝 취소 사유 : {reason}',
        f'👤 요청자 : {requester_initial}  {now_str}',
        '--------------------------------------------',
    ]
    text = '⠀\n' + '\n'.join(lines)
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn',
            'text': '취소는 이미 반영됨. 경영지원이 :white_check_mark: 하면 매출(총액)이 0원으로 처리돼요.'}]},
    ]
    try:
        proj_client.conversations_join(channel=channel_id)
    except Exception:
        pass
    resp = proj_client.chat_postMessage(channel=channel_id, text=text, blocks=blocks, unfurl_links=False)
    if not resp.get('ok'):
        logger.warning(f'[SLACK/취소매출0] 요청 카드 발송 실패 ({code}): {resp}')
        return None
    ts = resp.get('ts')
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        payload = {
            'code': code, 'reason': reason,
            'requester_id': requester_id, 'requester_initial': requester_initial,
            'biz': biz, 'addr': addr, 'amt_disp': amt_disp, 'requested_at': now_str,
            'card_text': text,
        }
        _req = json.dumps(payload, ensure_ascii=False, default=str)
        rc.set(f'project_cancel_money_req:{channel_id}:{ts}', _req, ex=_PENDING_REQ_TTL)
        from dashboard.utils import durable_kv as _dkv   # 400일 + DB 사본(11-16)
        _dkv.put(f'project_cancel_money_req:{channel_id}:{ts}', _req, _PENDING_REQ_TTL)
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] pending 저장 실패 ({code}): {exc}')
    logger.info(f'[SLACK/취소매출0] 매출0 반영 요청 카드 발송: {code} ts={ts}')
    return ts


def _process_project_cancel_request(client, body, view) -> None:
    """취소 사유 모달 제출 → **취소 상태 즉시 반영**(카드 회색+사유) + #영업_관리 '매출 0원 반영 요청'
    카드(샛별 ✅ 대기). 매출0 은 샛별 ✅ 후 _maybe_apply_cancel_money_request 에서 (2026-09-16)."""
    metadata = json.loads(view.get("private_metadata") or "{}")
    code = _cur_code(metadata.get("code"))
    orig_channel = metadata.get("channel", "")
    orig_ts = metadata.get("message_ts", "")
    user_id = body["user"]["id"]
    if not code:
        return
    values = view.get("state", {}).get("values", {})
    reason = ((values.get("reason", {}).get("value", {}) or {}).get("value", '') or '').strip()
    requester_ini = _slack_user_to_initial(client, user_id) or '-'

    # 취소 상태 즉시 반영
    from dashboard.services.project_slack_actions import perform_cancel
    result = perform_cancel(code, requester_ini, reason)
    if not result.get('ok'):
        rsn = result.get('reason', 'unknown')
        msg = (f':information_source: `{code}` 는 이미 취소된 건이에요.'
               if rsn == 'already_cancelled' else f':x: `{code}` 취소 실패: {_reason_ko(rsn)}')
        try:
            client.chat_postEphemeral(channel=orig_channel, user=user_id, text=msg)
        except Exception:
            pass
        return

    before_project = result.get('project') or {}
    # 원본 공사확정 카드 회색 + 사유 댓글 (버튼이 눌린 원본 카드 = orig_channel/ts)
    try:
        apply_project_cancel_to_slack(code, before_project, requester_ini,
                                      channel=orig_channel, ts=orig_ts,
                                      send_dm=False, reason=reason)
    except Exception as exc:
        logger.warning(f'[SLACK/공사취소] 원본 카드 반영 실패 ({code}): {exc}')
    # 매출 0원 반영 요청 (샛별 ✅ 대기)
    _send_cancel_money_request_card(before_project, reason, requester_ini, user_id)
    try:
        client.chat_postEphemeral(channel=orig_channel, user=user_id,
            text=f':white_check_mark: `{code}` 취소 반영됨. 매출 0원 처리는 경영지원 확인 후 완료돼요.')
    except Exception:
        pass
    logger.info(f'[SLACK/공사취소] 취소 즉시 반영 + 매출0 요청: {code} by {requester_ini}')


def _maybe_apply_cancel_money_request(client, channel: str, ts: str, checker_user_id: str) -> bool:
    """✅(황샛별) on '매출 0원 반영 요청' 카드 → 총액 1=0 반영(apply_cancel_zero_total) + 카드 완료 갱신
    + 요청자 DM. 재개된 건이면 skip. 해당 카드 아니면 False. (2026-09-16)"""
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return False
    key = f'project_cancel_money_req:{channel}:{ts}'
    raw = rc.get(key)
    if not raw:
        return False
    if not rc.set(f'{key}:proc', '1', nx=True, ex=120):
        return True
    try:
        data = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
    except Exception:
        rc.delete(f'{key}:proc')
        return True

    code = _cur_code(data.get('code', ''))
    requester_id = data.get('requester_id', '')
    requester_ini = data.get('requester_initial', '-')
    checker_ini = _slack_user_to_initial(client, checker_user_id) or '-'

    from dashboard.services.project_slack_actions import apply_cancel_zero_total
    result = apply_cancel_zero_total(code, checker_ini)
    if not result.get('ok'):
        rsn = result.get('reason', '')
        if rsn == 'not_cancelled':
            rc.delete(key)  # 재개됨 → 매출0 불필요, pending 소비
            from dashboard.utils import durable_kv as _dkv
            _dkv.delete(key)
            try:
                client.chat_postMessage(channel=channel, thread_ts=ts,
                    text=f':information_source: `{code}` 는 취소가 해제(재개)되어 매출 0원 처리를 건너뛰어요.')
            except Exception:
                pass
            return True
        logger.warning(f'[SLACK/취소매출0] ✅ 반영 실패 ({code}): {rsn}')
        rc.delete(f'{key}:proc')  # 재클릭 재시도 허용
        try:
            client.chat_postMessage(channel=channel, thread_ts=ts,
                text=f':x: `{code}` 매출 0원 반영 실패: {rsn}. 다시 시도해주세요.')
        except Exception:
            pass
        return True

    rc.delete(key)  # pending 소비
    from dashboard.utils import durable_kv as _dkv
    _dkv.delete(key)
    _mark_project_cancel_money_done(channel, ts, data, checker_ini)
    _dm_project_cancel_done(requester_id, code, data, checker_ini, project=result.get('project'))
    logger.info(f'[SLACK/취소매출0] ✅ 매출 0원 반영 완료 {code} by {checker_ini} (요청 {requester_ini})')
    return True


def _mark_project_cancel_money_done(channel: str, ts: str, data: dict, checker_ini: str) -> None:
    """매출 0원 반영 요청 카드 → '✅ 매출 0원 반영 완료'로 갱신 (공사봇)."""
    proj = _project_client()
    if proj is None:
        return
    orig = data.get('card_text', '') or ''
    now_str = datetime.now().strftime('%m.%d %H:%M')
    new_text = orig.replace('💰 *[공사 취소 — 매출 0원 반영 요청]*',
                            '✅ *[공사 취소 — 매출 0원 반영 완료]*')
    new_text += f'\n:white_check_mark: 반영 : {checker_ini}  {now_str} · 총액 0원 처리'
    try:
        proj.chat_update(channel=channel, ts=ts, text=new_text,
                         blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': new_text}}])
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] 요청 카드 완료 갱신 실패 (ts={ts}): {exc}')


def _dm_project_cancel_done(requester_id: str, code: str, data: dict, checker_ini: str,
                            project: Optional[dict] = None) -> None:
    """요청자에게 매출 0원 반영 완료 DM (im:write 있는 메인봇).
    project = ✅ 때 읽은 공사 행 — 이미 받은 돈이 있으면 반환 안내 줄을 붙인다(2026-11-30 R4322-TH)."""
    if not requester_id:
        return
    lines = [
        f':white_check_mark: *공사 취소 — 매출 0원 반영 완료*  `{code}`',
        f'취소 사유 : {data.get("reason", "-")}',
        f'\n경영지원({checker_ini})이 확인했어요. 매출(총액)이 0원으로 처리됐어요.',
    ]
    _recv_total, recv_disp = _project_cancel_received(project or {})
    if recv_disp:
        lines += [
            f'\n:credit_card: *이미 받은 돈 : {recv_disp}*',
            '고객에게 돌려줘야 하면 자금집행 결재로 반환을 요청해 주세요.',
        ]
    text = '\n'.join(lines)
    dm = _dm_client()
    if dm is None:
        return
    try:
        im = dm.conversations_open(users=requester_id)
        dm_ch = ((im.get('channel') or {}) or {}).get('id')
        if dm_ch:
            dm.chat_postMessage(channel=dm_ch, text=text)
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] 완료 DM 실패 (requester={requester_id}): {exc}')


def _post_project_cancel_notice_card(
    client, code: str, before_project: dict, initial: str,
) -> None:
    """취소 완료 후 #영업_관리 채널에 알림 카드 발송."""
    channel_id = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if not channel_id:
        logger.debug('[SLACK/공사취소] SLACK_INVOICE_CHANNEL_ID 미설정 — 알림 skip')
        return

    biz = (before_project.get('사업자명') or '-').strip() or '-'
    addr = (before_project.get('현장 주소') or '-').strip() or '-'

    # 금액 표시 (부가세 반영)
    amt_raw = before_project.get('총액 1', '')
    try:
        amt_int = int(float(str(amt_raw).replace(',', '').strip() or 0))
        amt_disp = f'{amt_int:,}원' if amt_int else '-'
    except (ValueError, TypeError):
        amt_disp = '-'
    vat_raw = before_project.get('부가세')
    vat_sep = (
        vat_raw is True
        or (isinstance(vat_raw, str) and vat_raw.strip().upper() in ('TRUE', 'Y', 'YES', '1'))
        or vat_raw == 1
    )
    if amt_disp != '-':
        amt_disp = f"{amt_disp} ({'VAT 별도' if vat_sep else 'VAT 없음'})"

    confirmed_raw = str(before_project.get('공사 확정', '') or '').strip()
    confirmed_disp = confirmed_raw[:10] if confirmed_raw else '-'

    now_str = datetime.now().strftime('%m.%d %H:%M')
    lines = [
        f'🔔 *[공사 취소 알림]*  `{code}`',
        '--------------------------------------------',
        *_site_head_lines(before_project),   # 거래처명 + 사업자명 (공사 카드와 같게, 2026-10-28)
        f'📍 현장 주소 : {_slack_esc_txt(addr)}',  # 표시만 이스케이프(5차 점검 #6) — 현장 주소는 리드 원문일 수 있음
        f'💲 공사 금액 : {amt_disp}',
        f'📅 공사 확정일 : {confirmed_disp}',
        f'👤 취소자 : {initial}  {now_str}',
        '--------------------------------------------',
    ]
    text = '⠀\n' + '\n'.join(lines)
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]},
    ]

    try:
        client.conversations_join(channel=channel_id)
    except Exception:
        pass
    resp = client.chat_postMessage(
        channel=channel_id, text=text, blocks=blocks, unfurl_links=False,
    )
    if resp.get('ok'):
        logger.info(
            f'[SLACK/공사취소] 영업_관리 알림 발송 완료: {code} ts={resp.get("ts")}'
        )
    else:
        logger.warning(f'[SLACK/공사취소] 영업_관리 알림 실패: {resp}')


def apply_project_uncancel_to_slack(code: str, project: dict = None, initial: str = '-',
                                    *, channel: str = None, ts: str = None,
                                    notify: bool = True, reason: str = '',
                                    before_total=None) -> None:
    """공사 취소 되돌리기 슬랙 반영 (슬랙 버튼·PM 사이트·리컨사일러 공용).

    ① 공사확정 원본 카드를 원상 복원(최신 데이터로 _build_blocks 재렌더)
    ② 원본 카드 스레드에 되돌림 댓글(+재개 사유)
    ③ #영업_관리 '공사 재개' 카드 — notify=True(기본). 리컨사일러 경로(경영지원이 시트 직접 정리)는 False.
       2026-11-03: 경영지원 4명 개인 DM(온라인 문의 봇, 정보가 비어 나감) → 취소 요청 카드처럼 채널 카드로.
    ④ 아직 ✅ 전인 '매출 0원 반영 요청' 카드는 '재개로 요청 철회' 표시 (경로 무관).
    before_total = 재개 전 총액 1 (금액 줄 '0원 → 원래 금액'용).
    channel/ts 미지정 시 project_card_msg:{code} 로 카드 조회(PM 경로).
    """
    code = (code or '').strip()
    initial = initial or '-'
    pclient = _project_client()

    # 리컨사일러 중복·오표기 방지 — 재개도 PM 편집이므로 마커(2시간, 취소와 같은 이유). 슬랙 버튼·PM 공통.
    try:
        from dashboard.utils.redis_client import get_redis_client as _grc_pm
        _grc_pm().redis.setex(f'project_pm_edit:{code}', 7200, '재개')
    except Exception:
        pass

    # 연결 리드 '공사 취소' → '공사 확정' (백그라운드). 세 경로 공용 (2026-11-16)
    try:
        from dashboard.services.lead_project_link import sync_lead_status_async
        sync_lead_status_async(code, project, cancelled=False)
    except Exception as exc:
        logger.warning(f'[PROJECT_UNCANCEL] {code} 리드 상태 맞추기 시작 실패: {exc}')

    if not (channel and ts):
        try:
            from dashboard.utils.redis_client import get_redis_client
            _m = get_redis_client().redis.get(f'project_card_msg:{code}')
            _m = _m.decode() if isinstance(_m, bytes) else _m
            if _m and '|' in _m:
                channel, ts = _m.split('|', 1)
        except Exception as exc:
            logger.warning(f'[SLACK/공사재개] 카드 매핑 조회 실패 ({code}): {exc}')

    now = datetime.now().strftime('%Y.%m.%d. %H:%M')

    if pclient and channel and ts:
        try:
            from dashboard.services.project_slack_notifier import _build_blocks, _thread_permalink
            from dashboard.services.business_license_handler import verify_license_exists
            from dashboard.services.project_service import get_project_records
            # 캐시 + 넘겨받은 재개 뒤 값. 예전엔 시트를 강제로 다시 읽었는데, 재개 쓰기가 아직 큐에 있어
            #   총액 0·확정일 빈칸 같은 취소 때 값으로 카드가 그려지고 캐시까지 되돌아갔다 (2026-11-16 점검 A6).
            #   PM·슬랙 재개는 캐시를 이미 고쳐 두고, 리컨사일러는 시트에서 읽은 행을 넘긴다.
            records = get_project_records() or []
            latest = next((r for r in records
                           if (r.get('프로젝트 코드') or '').strip() == code), None) or {}
            if project:
                latest = {**latest, **project}
            try:
                license_attached = verify_license_exists(code)
            except Exception:
                license_attached = False
            permalink = _thread_permalink(channel, ts)
            new_blocks = _build_blocks(latest, code, license_attached=license_attached,
                                       thread_permalink=permalink)
            biz = latest.get('사업자명') or ''
            fallback = f"[공사 확정] {code} {biz}".strip()
            pclient.chat_update(channel=channel, ts=ts, text=fallback, blocks=new_blocks)
        except Exception as exc:
            logger.error(f"[SLACK/공사재개] 카드 복원 실패 ({code}): {exc}", exc_info=True)
        try:
            _cmt = f"↩️ 공사 취소 되돌림 — {initial} · {now}"
            if (reason or '').strip():
                _cmt += f"\n📝 사유 : {reason.strip()}"
            pclient.chat_postMessage(
                channel=channel, thread_ts=ts, text=_cmt,
                unfurl_links=False, unfurl_media=False)
        except Exception as exc:
            logger.warning(f"[SLACK/공사재개] 되돌림 댓글 실패 ({code}): {exc}")
    else:
        logger.warning(f'[SLACK/공사재개] 카드 없음 — 복원·댓글 skip ({code})')

    if notify:
        try:
            _send_project_resume_card(code, project or {}, initial, reason, before_total)
        except Exception as exc:
            logger.warning(f"[SLACK/공사재개] #영업_관리 재개 카드 실패 ({code}): {exc}")
    try:
        _withdraw_cancel_money_requests(code, initial)
    except Exception as exc:
        logger.warning(f"[SLACK/공사재개] 매출 0원 요청 철회 표시 실패 ({code}): {exc}")


def _resume_amount_line(project: dict, before_total) -> str:
    """재개 카드 금액 줄. 매출 0원 반영 뒤 재개면 '0원 → 원래 금액', ✅ 전에 재개면 금액 그대로."""
    from dashboard.services.payer_split import _num
    after = _num(project.get('총액 1'))
    disp = _project_cancel_amount_disp(project)
    if before_total is not None and _num(before_total) != after:
        return f'💵 금액 : {_num(before_total):,}원  →  {disp} · 취소 전 금액으로 복원'
    return f'💵 금액 : {disp} · 매출 0원 반영 전이라 그대로'


def _send_project_resume_card(code: str, project: dict, initial: str, reason: str, before_total) -> None:
    """#영업_관리 '공사 재개' 카드 (공사봇) — 취소 '매출 0원 반영 요청' 카드와 같은 채널·모양. 확인용(✅ 불필요)."""
    proj_client = _project_client()
    channel_id = os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if proj_client is None or not channel_id:
        logger.warning('[SLACK/공사재개] 공사봇/채널 미가용 — 재개 카드 발송 불가')
        return
    addr = (project.get('현장 주소') or '-').strip() or '-'
    lines = [
        f'↩️ *[공사 재개]*  `{code}`',
        '--------------------------------------------',
        *_site_head_lines(project),
        f'📍 현장 주소 : {_slack_esc_txt(addr)}',  # 표시만 이스케이프(5차 점검 #6) — 현장 주소는 리드 원문일 수 있음
        _resume_amount_line(project, before_total),
        f'📝 재개 사유 : {(reason or "").strip() or "-"}',
        f'👤 재개 : {initial}  {datetime.now().strftime("%m.%d %H:%M")}',
        '--------------------------------------------',
    ]
    text = '⠀\n' + '\n'.join(lines)
    blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn',
            'text': '공사 취소가 풀렸어요. 금액은 PM·시트에 이미 반영돼 있어 확인만 해 주세요.'}]},
    ]
    try:
        proj_client.conversations_join(channel=channel_id)
    except Exception:
        pass
    resp = proj_client.chat_postMessage(channel=channel_id, text=text, blocks=blocks, unfurl_links=False)
    if resp.get('ok'):
        logger.info(f'[SLACK/공사재개] #영업_관리 재개 카드 발송: {code} ts={resp.get("ts")}')
    else:
        logger.warning(f'[SLACK/공사재개] #영업_관리 재개 카드 실패 ({code}): {resp}')


def _withdraw_cancel_money_requests(code: str, initial: str) -> None:
    """재개된 공사의 ✅ 전 '매출 0원 반영 요청' 카드 → '재개로 요청 철회' + pending 삭제.
    안 하면 요청 카드가 계속 요청 상태로 남는다(✅ 를 눌러야 '건너뜀' 안내가 나왔음)."""
    from dashboard.utils.redis_client import get_redis_client
    rc = get_redis_client().redis
    proj = _project_client()
    for k in list(rc.scan_iter(match='project_cancel_money_req:*', count=500)):
        ks = k.decode() if isinstance(k, (bytes, bytearray)) else k
        if ks.endswith(':proc'):
            continue
        raw = rc.get(k)
        try:
            data = json.loads(raw.decode() if isinstance(raw, bytes) else raw) if raw else {}
        except Exception:
            continue
        if _cur_code(data.get('code', '')) != code:
            continue
        _, ch, ts = ks.split(':', 2)
        new_text = (data.get('card_text') or '').replace(
            '💰 *[공사 취소 — 매출 0원 반영 요청]*', '↩️ *[공사 취소 — 재개되어 요청 철회]*')
        new_text += f'\n:leftwards_arrow_with_hook: 재개 : {initial}  {datetime.now().strftime("%m.%d %H:%M")} · 매출 0원 처리 안 함'
        if proj is not None and new_text.strip():
            try:
                proj.chat_update(channel=ch, ts=ts, text=new_text,
                                 blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': new_text}}])
            except Exception as exc:
                logger.warning(f'[SLACK/공사재개] 요청 카드 철회 표시 실패 (ts={ts}): {exc}')
        rc.delete(k)
        from dashboard.utils import durable_kv as _dkv
        _dkv.delete(ks)
        logger.info(f'[SLACK/공사재개] 매출 0원 요청 철회: {code} ts={ts}')


def _open_project_uncancel_reason_modal(client, body) -> None:
    """[↩️ 취소 되돌리기] → 재개 사유 입력 창 (2026-11-03 경영지원 요청). 제출 시 _process_project_uncancel."""
    code = _cur_code(body["actions"][0].get("value"))
    if not code:
        return
    metadata = json.dumps({"code": code, "channel": body["channel"]["id"],
                           "message_ts": body["message"]["ts"]})
    view = {
        "type": "modal",
        "callback_id": "submit_project_uncancel_reason",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "공사 재개"},
        "submit": {"type": "plain_text", "text": "공사 재개"},
        "close": {"type": "plain_text", "text": "닫기"},
        "blocks": [
            {"type": "section", "text": {"type": "mrkdwn", "text": (
                f"제출하면 *{code}* 공사 취소가 풀리고 금액이 취소 전으로 돌아가요.\n"
                "경영지원에는 #영업_관리 카드로 알려요.")}},
            {"type": "input", "block_id": "reason",
             "label": {"type": "plain_text", "text": "재개 사유 (필수)"},
             "hint": {"type": "plain_text", "text": "예: 고객이 다시 진행 요청 / 잘못 취소함"},
             "element": {"type": "plain_text_input", "action_id": "value",
                         "multiline": True, "min_length": 2, "max_length": 500}},
        ],
    }
    client.views_open(trigger_id=body["trigger_id"], view=view)


def _process_project_uncancel(client, body, view, reason: str) -> None:
    """재개 사유 창 제출 → perform_uncancel → 카드 원복 + 되돌림 댓글 + #영업_관리 재개 카드 (공용)."""
    from dashboard.services.project_slack_actions import perform_uncancel

    metadata = json.loads(view.get("private_metadata") or "{}")
    code = _cur_code(metadata.get("code"))
    channel = metadata.get("channel", "")
    message_ts = metadata.get("message_ts", "")
    user_id = body["user"]["id"]
    if not code:
        return

    display_name = _slack_user_to_korean_name(client, user_id) or user_id
    result = perform_uncancel(code, display_name, reason=reason)

    if not result.get('ok'):
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id,
                text=f':x: `{code}` 취소 되돌리기 실패: {_reason_ko(result.get("reason", ""))}',
            )
        except Exception:
            pass
        return

    initial = _slack_user_to_initial(client, user_id) or '-'
    apply_project_uncancel_to_slack(
        code, result.get('project') or {}, initial,
        channel=channel, ts=message_ts, reason=reason, before_total=result.get('before_total'))


def _is_license_required(code: str) -> bool:
    """사업자등록증 첨부 검증 필수 여부.

    2026-09-02: **모든 유입에 등록증 필수**로 통일 (거래처 blanket 예외 폐지).
    사유(사용자): 인테리어 업체(거래처) 경유라도 고객과 직접 금전 거래가 많아 프로젝트마다
    각자 등록증이 필요. 반복 거래처의 재첨부 낭비는 '사업자명 매칭 시 기존 등록증 자동
    복사 재사용'(business_license_handler.get_license_state/ensure_license, 2026-09-02 도입)으로
    해소 — 매칭되면 재사용(있음), 매칭 없으면(새/미지정 사업자) 없음 → 차단(업로드 필요).
    (2026-07-21 '거래처 skip' 임시 조치를 여기서 종료. 검증 필요 여부는 유입과 무관하게 True.)
    """
    return True


def _partner_status_warn(biz: str) -> str:
    """상호명으로 거래처 탭 폐업/휴업 조회 → 경고 문구 (없으면 ''). 카드·모달 공용."""
    if not biz or biz == '-':
        return ''
    try:
        from dashboard.services.partner_status_sync import lookup_partner_status_by_name
        st = lookup_partner_status_by_name(biz)
    except Exception:
        return ''
    if not st:
        return ''
    f0 = st['flagged'][0]
    stt = f0.get('status') or f"{st['label']}자"
    bno = f0.get('bno') or '-'
    if st.get('ambiguous'):
        return (f"⚠️ *국세청 조회 — 동일 상호 중 {st['label']} 이력 있음* "
                f"(`{bno}` {stt}). 발행 전 사업자번호 확인 필요.")
    # '거래처'라 쓰면 거래처명(일을 맡긴 인테리어)이 폐업한 걸로 읽힘 — 조회 기준은 사업자명(2026-10-28)
    return (f"⚠️ *국세청 조회 — {st['label']} 사업자* (`{bno}` {stt}). "
            f"발행 전 사업자번호·최신 등록증 확인 필요.")


# ─────────────────────────────────────────────────────────────
# 계산서 단계(계약금/중도금/잔금) — 요청에 단계를 심고, 첨부 완료 시 시트에 '발행' 자동기록.
#   입금 SMS 흐름(문자→슬랙→단계 지정→시트 U/V/W)과 대칭. 2026-09-07 루프 닫기.
# ─────────────────────────────────────────────────────────────
_BILL_STAGES = ('계약금', '중도금', '잔금')


def _bill_to_num(v):
    try:
        return float(str(v if v is not None else '').replace(',', '').strip() or 0)
    except (ValueError, TypeError):
        return 0.0


def _bill_norm_token(t):
    """단계 계산서 셀 값 정규화 (billStatus.js normalizeToken 파이썬 미러)."""
    s = str(t if t is not None else '').strip()
    if s in ('', '-'):
        return ''
    if s == '카드결제':
        return '카드'
    if s == '일반':
        return '발행'
    if s in ('혼합', '확인필요'):
        return '기타'  # 레거시 혼합·확인필요 → 기타
    return s  # 발행 / N입금 / 카드 / 미발행 / 기타


def _bill_is_collected(v):
    """수금 확인 체크 여부 (수금완료 확정 신호)."""
    return v is True or v in ('TRUE', 'true', 1, '1')


def _bill_y_summary(stage_vals, amt, collected=False):
    """단계별 값 → Y "{마지막 진행단계} - {상태}" (billStatus.js computeYSummary 미러).

    stage_vals: {단계: 계산서토큰}, amt: {단계: 입금금액}, collected: 수금완료 여부.
    앵커=마지막 진행단계. 상태: 미발행/발행완료/N입금/카드결제/기타.
    **수금완료 + 마지막 진행단계 발행 = 전체발행 완료 간주** → 앞 단계 미발행 무시(계약금 미발행 알림 X).
    마지막 단계가 아직 미발행이면 전체발행 아님 → 미발행 우선 노출(단계별 대응).
    """
    raw = {s: str(stage_vals.get(s) if stage_vals.get(s) is not None else '').strip() for s in _BILL_STAGES}
    vals = {s: _bill_norm_token(stage_vals.get(s)) for s in _BILL_STAGES}  # '-'→'' (빈칸)
    # covered('-') = 통합발행 한 장에 포함되어 발행된 단계 — **마지막 '발행' 단계보다 앞의 '-'만**.
    #   뒤쪽 '-'는 빈 행(미발행). billStatus.js computeYSummary 와 같은 규칙 (2026-09-16 R4112 수정이
    #   JS 에만 들어가 있던 것을 2026-10-28 맞춤 — 예전엔 행에 '발행'이 하나라도 있으면 모든 '-'를 covered로
    #   봐서 잔금 계산서를 안 끊은 공사가 '잔금 - 발행완료'로 써지고 발행 누락 목록에서 빠질 수 있었음).
    last_idx = -1
    for i, s in enumerate(_BILL_STAGES):
        if vals[s] == '발행' or raw[s] in ('발행', '일반'):
            last_idx = i
    cov = {s: (raw[s] == '-' and i < last_idx) for i, s in enumerate(_BILL_STAGES)}
    # active = 입금됐거나(amt>0) 계산서 토큰 있는 단계 (입금 전 계산서 선발행 포함)
    active = [s for s in _BILL_STAGES if _bill_to_num(amt.get(s)) > 0 or vals[s]]
    if not active:
        return '미발행'  # 입금·계산서 둘 다 없음 → 미발행 통일
    anchor = active[-1]
    anchor_invoiced = vals[anchor] == '발행' or cov[anchor]
    # 수금완료 + 마지막 진행단계 발행 = 전체발행 완료 → 앞 미발행 무시 (부분발행 오클로즈 방지 게이트)
    if collected and anchor_invoiced:
        return f'{anchor} - 발행완료'
    # 미발행(입금됐는데 계산서 없음) 우선 노출 — 마지막 미발행 단계 앵커 (알람). covered 제외.
    uninv = [s for s in active if _bill_to_num(amt.get(s)) > 0 and vals[s] in ('', '미발행') and not cov[s]]
    if uninv:
        return f'{uninv[-1]} - 미발행'
    # 그 외: 마지막 진행단계(앵커)의 실제 상태 그대로 (covered 앵커 = 발행완료)
    m = vals[anchor]
    status = '발행완료' if (m == '발행' or cov[anchor]) else '카드결제' if m == '카드' else 'N입금' if m == 'N입금' else '기타'
    return f'{anchor} - {status}'


_PAYER_BLOCK_SFX = {'계약금': '__c', '중도금': '__m', '잔금': '__f'}


def _invoice_view_values(view) -> dict:
    """계산서 모달 state → {블록 이름: 액션 값}. 나눠 내는 공사 창은 사람을 바꿔 고를 때 입력칸을 새로 만들려고
    블록 이름에 '__c/__m/__f' 를 붙이므로(슬랙 input 은 같은 이름이면 값이 안 바뀜) 원래 이름으로 돌려 준다."""
    raw = (view.get('state') or {}).get('values') or {}
    out = {}
    for bid, acts in raw.items():
        if isinstance(acts, dict) and acts:
            out[bid.split('__')[0]] = acts.get('value') or next(iter(acts.values()))
    return out


def _invoice_block_id(view, base: str) -> str:
    """모달 오류 표시용 실제 블록 이름(접미사 포함) — 없으면 base."""
    for b in (view.get('blocks') or []):
        bid = b.get('block_id') or ''
        if bid == base or bid.startswith(base + '__'):
            return bid
    return base


def _invoice_dedup_key(code, stages='', doc='tax') -> str:
    """계산서 요청 90초 중복 방지 키 — 나눠 내는 공사는 사람(칸)마다 따로(임대인·임차인 연달아 요청 허용).
    현금영수증은 세금계산서와 따로(2026-11-05)."""
    st = str(stages or '').split(',')[-1].strip()
    tail = ':cash' if doc == 'cash' else ''
    if st and _intake_split_payers(code):
        return f'invoice_request_dedup:{code}:{st}{tail}'
    return f'invoice_request_dedup:{code}{tail}'


def _build_invoice_stage_block(code, doc='tax'):
    """계산서 발행 단계 단일 선택 드롭다운. 기본값 없음 — 요청자가 직접 선택(placeholder).
    doc='cash' 면 이름·설명을 현금영수증으로(11-05)."""
    opts = [{"text": {"type": "plain_text", "text": s}, "value": s} for s in _BILL_STAGES]
    name = '현금영수증' if doc == 'cash' else '계산서'
    return {
        "type": "input", "block_id": "stages",
        "label": {"type": "plain_text", "text": f"{name} 발행 단계"},
        "hint": {"type": "plain_text",
                 "text": f"이 {name}이 귀속될 단계. 요청 금액이 총액과 같으면 나머지 단계는 자동 '-' 처리돼요."},
        "element": {
            "type": "static_select", "action_id": "value",
            "placeholder": {"type": "plain_text", "text": "단계 선택"},
            "options": opts,
        },
    }


def _mark_invoice_issued_in_sheet(code, stages_csv, invoice_amt='', vat_val='sep', biz='',
                                  card_key='', replace=None, doc='tax', gross_hint=0):
    """계산서 첨부 완료 → 선택 단계 '계산서' 열='발행' 기록 + Y요약 재계산.

    입금 SMS 흐름의 _commit_intake_to_sheet 대칭. update_cell_value(values.update)라
    셀 노트(Y열 메모 포함) 보존. 단계 정보 없으면(구요청) skip.

    vat_val: 요청 VAT('sep'=공급가 입력 / 'incl'=합계 입력). 선발행(입금0) 발행 시
      발행액 gross 환산에 사용 → 계산서_메모(Y 노트)에 기록(2026-09-29, 금액미상 방지).

    **전체발행 판정**: 요청 금액(invoice_amt)이 총액1(공급가) 또는 총액2(합계)와 같으면
      = 한 장으로 전체 발행 → 선택 단계='발행', 나머지 미발행/blank 단계(금액>0)는
      '-'(전체발행에 포함, covered). VAT 별도면 모달이 공급가(총액1)로 프리필되므로 총액2만
      비교하면 안 맞음 → 두 기준 다 허용.
    금액이 다르면(부분 발행) 선택 단계만 '발행'. 선택 안 한 단계의 현금(N입금)·카드·이미발행은
    절대 안 건드림. 선택 단계가 'N입금'이면 '발행'으로 — 요청자가 그 단계를 골라 실제로 끊은
    계산서라 확실함(농협 N통장 입금 자동 'N입금' 도입과 짝, 2026-10-15 G2918-YG 같은 예외).
    (계약금 선입금+잔금 한장 전체 발행 시 계약금 ⚠️ 자동 해소 + 발행액 100%.)
    """
    code = str(code or '').strip()
    if not code or code == '-':
        return
    sel = [s for s in _BILL_STAGES
           if s in {x.strip() for x in str(stages_csv or '').split(',')}]
    if not sel:
        logger.info(f"[SLACK/계산서] 단계 정보 없음 → 시트 자동기록 skip ({code})")
        return
    selected = sel[-1]  # 단일 선택(발행 귀속 단계)
    # 시트 직접수정 리컨사일러가 이 계산서 자동기록을 '시스템'으로 라벨링하도록 마커(15분).
    #   (마커 없으면 리컨사일러가 '시트 직접수정'=사람으로 오표기)
    try:
        from dashboard.utils.redis_client import get_redis_client as _grc_sys
        _grc_sys().redis.setex(f'project_sys_edit:{code}', 900, '시스템 자동기록')
    except Exception:
        pass
    inv_amt = _bill_to_num(invoice_amt)
    try:
        from dashboard.services.lead_service import get_sheets_manager
        sheet_id = os.getenv('GOOGLE_SHEET_ID', '').strip()
        sheet_name = os.getenv('GOOGLE_SHEET_NAME', '').strip()
        # 카드는 이미 '발행 완료' — 못 적으면 조용히 끝나지 않게 알림 + 호출부가 스레드에 안내(12-05)
        if not sheet_id or not sheet_name:
            logger.error(f'[SLACK/계산서] 시트 설정 없음 — 카드는 완료, 계산서 칸 기록 못 함 ({code})',
                         extra={'force_alert': True})
            return 'no_config'
        manager = get_sheets_manager()
        row = manager.find_row_by_project_code(sheet_id, code, f"{sheet_name}!A:A")
        if not row:
            logger.error(f"[SLACK/계산서] 시트에서 공사 행을 못 찾음 — 카드는 완료, 계산서 칸 기록 못 함 ({code})",
                         extra={'force_alert': True})
            return 'no_row'
        f2l = manager.get_field_to_letter()
        cols = {s: f2l.get(f'{s} 계산서') for s in _BILL_STAGES}
        # 현재 3단계 값·금액(U/V/W) + 수금확인 + 총액2 선독
        cur, amt = {}, {}
        for s in _BILL_STAGES:
            c = cols[s]
            cur[s] = (str(manager.get_cell_value(sheet_id, sheet_name, f"{c}{row}") or '').strip()
                      if c else '')
            ac = f2l.get(s)
            amt[s] = _bill_to_num(manager.get_cell_value(sheet_id, sheet_name, f"{ac}{row}")) if ac else 0
        col_collect = f2l.get('수금 확인')
        collected = _bill_is_collected(
            manager.get_cell_value(sheet_id, sheet_name, f"{col_collect}{row}")
            if col_collect else '')
        col_total1 = f2l.get('총액 1')   # 공급가 (모달 기본 프리필값)
        col_total2 = f2l.get('총액 2')   # 부가세 포함 합계
        total1 = _bill_to_num(
            manager.get_cell_value(sheet_id, sheet_name, f"{col_total1}{row}")) if col_total1 else 0
        total2 = _bill_to_num(
            manager.get_cell_value(sheet_id, sheet_name, f"{col_total2}{row}")) if col_total2 else 0
        # 나눠 내는 공사(칸 = 사람)인지 — 부담자 칸(AL·AM·AN)
        _payers = {}
        _snapm = _row_snapshot(manager, sheet_id, sheet_name, row)

        def _getv(c):   # 행 스냅샷이 없으면 칸별 조회
            if _snapm is not None:
                return _snapm.get(c, '')
            return manager.get_cell_value(sheet_id, sheet_name, f"{c}{row}")
        try:
            from dashboard.services.payer_split import stage_payers as _stage_payers
            _payers = _stage_payers(_split_rec_from_row(_getv, f2l))
        except Exception as _pexc:
            logger.warning(f"[SLACK/계산서] 부담자 판단 실패(일반 공사로 처리) ({code}): {_pexc}")
        # 전체발행 = 요청 금액이 총액1(공급가) 또는 총액2(합계)와 일치.
        #   VAT 별도면 모달이 총액1(공급가)로 프리필 → 총액2와 안 맞음. 두 기준 다 허용해
        #   요청자가 공급가로 넣든 합계로 넣든 전체발행 인식(부가세 별도 케이스 버그 fix).
        #   나눠 내는 공사는 칸마다 다른 사람 → 한 사람 계산서로 다른 사람 칸을 '-'로 덮지 않는다(2026-10-20).
        full = (not _payers) and inv_amt > 0 and (
            (total1 > 0 and round(inv_amt) == round(total1))
            or (total2 > 0 and round(inv_amt) == round(total2)))
        wrote = []
        for s in _BILL_STAGES:
            if not cols[s]:
                continue
            tok = _bill_norm_token(cur[s])
            if s == selected:
                if tok in ('발행', '카드'):   # 이미 처리 — 유지 (N입금은 실제 발행이므로 '발행'으로)
                    continue
                if manager.update_cell_value(sheet_id, sheet_name, f"{cols[s]}{row}", '발행'):
                    cur[s] = '발행'
                    wrote.append(s)
            elif full and amt[s] > 0 and cur[s] != '-' and tok in ('', '미발행'):
                # 통합발행(전체 한 장) → 나머지 금액 있는 미발행/blank 단계를 '-'(계산서 안 끊음, 통합에 포함).
                #   개별발행(발행/발행/발행)과 구분됨: 통합=('-'/'-'/발행). 현금/카드/발행은 유지.
                if manager.update_cell_value(sheet_id, sheet_name, f"{cols[s]}{row}", '-'):
                    cur[s] = '-'
                    wrote.append(f'{s}(-)')
        col_y = f2l.get('계산서')
        if not wrote:
            # 이미 '발행'인 단계에 또 발행(수정발행·사업자 분할 두 번째 장 등) — 계산서 칸은 그대로지만
            #   메모 한 줄(이력)은 아래에서 남긴다 (2026-10-01, 예전엔 여기서 return 해 이력 유실).
            logger.info(f"[SLACK/계산서] 자동기록 — 계산서 칸 변경 없음, 메모 이력만 ({code} {selected} full={full})")
        else:
            # Y(계산서) 요약 재계산 후 기록 (values.update → 셀 노트 보존)
            #   수금완료(미수금≈0 or 수금확인) + 마지막단계 발행이면 전체발행 완료로 앞 미발행 무시
            _paid_sum = sum(_bill_to_num(amt.get(s)) for s in _BILL_STAGES)
            _coll = collected or (total2 > 0 and _paid_sum > 0 and abs(total2 - _paid_sum) < 1)
            if col_y and not _payers:   # 나눠 내는 공사는 메모 줄 기록 뒤 사람별로 계산(아래)
                manager.update_cell_value(sheet_id, sheet_name, f"{col_y}{row}",
                                          _bill_y_summary(cur, amt, _coll))
        # 발행일·장 금액을 계산서_메모(Y 노트)에 기록 — PM 계산서 툴팁 출처 (2026-09-30 SB 요청).
        #   날짜 선두 = SB 수기 메모 관례('2026-08-14 41,600,000원 … 발행'). 발행일은 시트에 달리
        #   남는 곳이 없어(3열은 '발행' 표시만) 여기 안 쓰면 유실된다.
        #   · 한 줄 = 계산서 한 장의 **사실**만: 'YYYY-MM-DD {단계} 발행 {합계}원 ({공급가}원 VAT 별도) · 사업자명'
        #     (2026-10-19 근본 정리). 예전엔 입금 0 단계면 '선발행' + 앞 단계 입금을 뺀 몫을 적어, 같은 계산서라도
        #     발행 시점의 입금 상태에 따라 숫자의 뜻이 달랐다(G4145 1,826,440 vs G4154 13,488,200).
        #     선발행·입금 대기 금액은 적지 않고 읽을 때 계산(_project_issued_invoice / billStatus.billAmountLines).
        #   · 공급가 괄호 = 홈택스에 넣은 공급가(2026-10-15 SB 요청). 부가세 없는 공사(총액1=총액2)는 생략.
        #   · 끝 ' · 사업자명' (2026-10-01): 고객 요청 사업자 분할·수정발행 이력 추적. 같은 날 같은 금액이라도
        #     사업자가 다르면 별도 줄. 읽는 쪽은 취소 안 된 줄 전부 = 현재 계산서.
        if col_y:
            try:
                _today = f"{datetime.now():%Y-%m-%d}"
                # 못 읽으면 예외 → 아래 except 가 관리자 알림. 빈 메모로 보고 쓰면 발행 이력이 사라짐 (2026-11-16)
                from dashboard.utils.google_sheets import read_note_for_append as _rnfa
                _note = _rnfa(manager, sheet_id, sheet_name, f"{col_y}{row}")
                _core = f"{selected} 발행"
                if inv_amt > 0:
                    # '현금 · 부가세 없음' 몫이 있는 나눠 내는 공사는 총액 2 가 그만큼 덜 커서 총액2/총액1 비율이
                    #   10%보다 작다 → 계산서 한 장은 부가세 10% 그대로 (2026-10-26 G4148: 공급가 10,042,000원을
                    #   10,670,611원으로 적어 두 번째 입금 때 '잔금 - 미발행' 오판. 요청 모달 점검은 10-21 에 같은 수정).
                    _vf_mix = False
                    try:
                        from dashboard.services.project_service import get_project_records as _gpr_vf
                        from dashboard.services.payer_split import vat_free_amount as _vfa_m
                        _prec = next((r for r in (_gpr_vf() or [])
                                      if str(r.get('프로젝트 코드') or '').strip() == code), None)
                        _vf_mix = bool(_prec) and _vfa_m(_prec) > 0
                    except Exception:
                        _vf_mix = False
                    _gh = _bill_to_num(gross_hint)
                    if vat_val == 'incl':
                        inv_gross = inv_amt
                    elif _gh > inv_amt:
                        # 요청 카드에 적은 합계(공급가액 + 끝자리 맞춘 세액, 12-04) — 카드와 메모가 같은 금액
                        inv_gross = _gh
                    elif _vf_mix:
                        inv_gross = round(inv_amt * 1.1)
                    elif total1 > 0 and total2 > 0:
                        inv_gross = round(inv_amt * total2 / total1)
                    else:
                        inv_gross = round(inv_amt * 1.1)
                    _core = f"{selected} 발행 {int(round(inv_gross)):,}원"
                    _sup = 0
                    if _vf_mix:
                        _sup = int(round(inv_amt)) if vat_val != 'incl' else int(round(inv_gross / 1.1))
                    elif total1 > 0 and total2 > total1:
                        _sup = int(round(inv_amt)) if vat_val != 'incl' else int(round(inv_gross * total1 / total2))
                    elif not total1 and vat_val != 'incl':
                        _sup = int(round(inv_amt))
                    if _sup > 0:
                        _core = f"{_core} ({_sup:,}원 VAT 별도)"
                    # 현금영수증(2026-11-05) — 계산서와 똑같이 '발행'으로 기록하고 표시는 금액 괄호 안에만.
                    #   괄호는 VAT·공급가로 시작해야 _INV_LINE_RE·billStatus.js INV_LINE 이 금액 줄로 읽는다
                    #   ('(현금영수증)'처럼 따로 두면 줄을 못 읽어 발행액 합산이 빠짐).
                    if doc == 'cash':
                        _core = (_core[:-1] + ' · 현금영수증)') if _core.endswith(')') \
                            else f"{_core} (VAT 포함 · 현금영수증)"
                _biz = str(biz or '').strip()
                if _biz and _biz != '-':
                    _core = f"{_core} · {_biz}"
                # 카드 한 장 = 메모 한 줄: 같은 요청 카드 스레드에 파일을 또 올려 재처리돼도 다시 안 씀
                #   (카드 완료 처리 자체엔 1회 보장이 없음). 수정발행·사업자 분할은 새 카드라 각각 기록.
                _card_new = True
                if card_key:
                    try:
                        from dashboard.utils.redis_client import get_redis_client as _grc_memo
                        _card_new = bool(_grc_memo().redis.set(
                            f'invoice_memo_card:{card_key}', '1', nx=True, ex=60 * 60 * 24 * 400))
                    except Exception:
                        _card_new = True   # Redis 불가 → 아래 줄 중복 검사로만
                # 날짜 도입 전(날짜 없는) 같은 기록이 이미 있으면 재기록 안 함
                #   (부가세 별도 병기 괄호는 비교에서 뺌 — 병기 도입 전 줄과도 같은 기록으로 봄)
                #   ('선발행'은 옛 표기 — '발행'과 같은 기록으로 봄, 2026-10-19)
                _core_cmp = _VAT_NOTE_PAREN_RE.sub('', _core.split(' · ')[0]).strip()
                _old_dateless = any(_VAT_NOTE_PAREN_RE.sub('', ln).replace('선발행', '발행').strip() == _core_cmp
                                    for ln in _note.split('\n'))
                # 중복 = 날짜·단계·금액·사업자까지 같은 줄만 (같은 날 사업자 분할 두 장은 둘 다 남김)
                _line = f"{_today} {_core}"
                # 수정발행: 대체한 기존 계산서를 '취소' 줄로 먼저 (홈택스 수정세금계산서 대칭, 2026-10-01).
                #   읽는 쪽(_active_invoice_lines / activeInvoiceLines)이 같은 단계·금액·사업자 장을 지움.
                _cancel = []
                for _r in (replace or []):
                    try:
                        _ra = int(round(_bill_to_num(_r.get('amt'))))
                        if _r.get('stage') not in _BILL_STAGES or _ra <= 0:
                            continue
                        _rb = str(_r.get('biz') or '').strip()
                        _cl = (f"{_today} {_r['stage']} 취소 -{_ra:,}원"
                               + (f" · {_rb}" if _rb else '') + " (수정발행)")
                        if _cl not in _note:
                            _cancel.append(_cl)
                    except Exception:
                        continue
                _add = list(_cancel)
                if not _old_dateless and _line not in _note:
                    _add.append(_line)
                if _card_new and _add:
                    _new_note = '\n'.join([_note.strip()] + _add) if _note.strip() else '\n'.join(_add)
                    try:
                        # False(쓰기 실패) 도 예외와 같게 — 예전엔 False 를 지나쳐 '기록함' 표시만 남았음 (2026-11-16)
                        if not manager.update_cell_note(sheet_id, sheet_name, f"{col_y}{row}", _new_note):
                            raise RuntimeError(f"{col_y}{row} 메모 쓰기 실패")
                    except Exception:
                        # 못 썼으면 '이 카드는 기록함' 표시를 풀어 둠 — 남아 있으면 다시 첨부해도 400일간 안 써져
                        #   Y칸은 '발행'인데 금액 줄이 없는 채로 남았음 (2026-10-29 점검)
                        if card_key:
                            try:
                                _grc_memo().redis.delete(f'invoice_memo_card:{card_key}')
                            except Exception:
                                pass
                        raise
                    logger.info(f"[SLACK/계산서] 발행일 메모 기록 ({code}): {' | '.join(_add)}")
            except Exception as _me:
                logger.error(f"[SLACK/계산서] 발행일 메모 기록 실패 — 계산서 메모(Y) 확인 필요 ({code}): {_me}",
                             extra={'force_alert': True})
        # 나눠 내는 공사 — 방금 적은 장 금액 줄까지 반영해 사람별 계산서 상태로 요약(Y). 같은 사람 2차 발행처럼
        #   칸 값('발행')이 그대로여도 상태(일부 발행 → 발행완료)가 바뀔 수 있어 항상 다시 계산 (2026-10-20).
        if col_y and _payers:
            try:
                _memo_now = manager.get_cell_note(sheet_id, sheet_name, f"{col_y}{row}") or ''
                _srec = _split_rec_from_row(_getv, f2l)
                _srec.update({s: amt[s] for s in _BILL_STAGES})
                _srec.update({f'{s} 계산서': cur[s] for s in _BILL_STAGES})
                _ny = _split_y_summary_for(_srec, _memo_now)
                _oy = str(manager.get_cell_value(sheet_id, sheet_name, f"{col_y}{row}") or '').strip()
                if _ny != _oy:
                    manager.update_cell_value(sheet_id, sheet_name, f"{col_y}{row}", _ny)
                    logger.info(f"[SLACK/계산서] Y 재계산(나눠 내는 공사): {code} {_oy!r} → {_ny!r}")
            except Exception as _ye:
                logger.warning(f"[SLACK/계산서] Y 재계산 실패(나눠 내는 공사) ({code}): {_ye}")
        # 프로젝트 데이터 캐시 무효화 (Z/AA/AB·Y 변경 반영)
        try:
            from dashboard.utils.smart_cache_manager import (
                smart_invalidate, smart_set_invalidation_marker)
            smart_set_invalidation_marker('current_sheet_data')
            smart_invalidate('current_sheet_data')
        except Exception as ce:
            logger.warning(f"[SLACK/계산서] 캐시 무효화 실패 ({code}): {ce}")
        try:
            from dashboard.utils.user_database import get_audit_repository
            get_audit_repository().log_action(
                user_email='slack:invoice_bot', action='INVOICE_ISSUED_AUTO',
                details=f"계산서 첨부 완료 → {code} {'·'.join(wrote)} 발행 자동기록",
                project_code=code, field_name='계산서',
                old_value='미발행', new_value='발행', ip_address=None)
        except Exception as ae:
            logger.warning(f"[SLACK/계산서] 감사 로그 실패 ({code}): {ae}")
        logger.info(f"[SLACK/계산서] 시트 자동기록 완료: {code} {wrote} = 발행")
    except Exception as exc:
        logger.error(f"[SLACK/계산서] 시트 자동기록 실패 — 카드는 완료, 시트 계산서 칸 확인 필요 ({code}): {exc}",
                     exc_info=True, extra={'force_alert': True})


_INV_LINE_RE = re.compile(
    r'^\s*(?:(\d{4})[-./](\d{1,2})[-./](\d{1,2})\s+)?(계약금|중도금|잔금)\s*(선발행|발행|취소)'
    r'\s*(?:(-?[\d,]+)\s*원)?\s*(?:\((?:계산서\s*전체\s*)?(?:[\d,]+\s*원\s*)?(?:VAT|부가세|공급가)[^)]*\)\s*)?'
    r'(?:·\s*(.+))?$')
# 선발행 줄의 '(X원 VAT 별도)'·'(계산서 전체 X원 VAT 별도)' 공급가 병기 (2026-10-15~16) — 읽을 때
#   건너뛰고, 중복 비교에선 뺌. '(X원 부가세 별도)'·'(공급가 X원)' 형식도 같이 인정.
_VAT_NOTE_PAREN_RE = re.compile(r'\s*\((?:계산서\s*전체\s*)?(?:[\d,]+\s*원\s*)?(?:VAT|부가세|공급가)[^)]*\)')


def _norm_biz_name(s) -> str:
    """사업자명 비교용 정규화 — billStatus.js normBizName 미러 (법인 표기·공백·구두점 무시)."""
    s = str(s or '').lower()
    s = re.sub(r'주식회사|유한회사|재단법인|사단법인|\((?:주|유|재|사)\)|[㈜㈔]', '', s)
    return re.sub(r'[\s.,·()]', '', s)


def _same_biz_name(a, b) -> bool:
    """같은 회사인지 — billStatus.js sameBizName 미러 (포함 관계·한 글자 차이까지 같음)."""
    x, y = _norm_biz_name(a), _norm_biz_name(b)
    if not x or not y:
        return True
    if x == y or x in y or y in x:
        return True
    if abs(len(x) - len(y)) > 1 or min(len(x), len(y)) < 4:
        return False
    i = j = diff = 0
    while i < len(x) and j < len(y):
        if x[i] == y[j]:
            i += 1; j += 1; continue
        diff += 1
        if diff > 1:
            return False
        if len(x) > len(y):
            i += 1
        elif len(y) > len(x):
            j += 1
        else:
            i += 1; j += 1
    return diff + (len(x) - i) + (len(y) - j) <= 1


def _invoice_line_biz(raw) -> str:
    """메모 줄 '· 사업자명' 꼬리의 설명 괄호('(수정발행)', '(수정발행: …)', '(…: …)') 제거."""
    return re.sub(r'\s*\((?:수정발행[^()]*|[^()]*:[^()]*)\)\s*$', '', str(raw or '')).strip()


def _active_invoice_lines(memo: str) -> list:
    """계산서_메모의 '현재 유효한 계산서' 줄들 — billStatus.js activeInvoiceLines 미러 (2026-10-01).

    한 줄 = 한 장: 'YYYY-MM-DD {단계} 발행|선발행 X원 · 사업자명'. 수정발행은 홈택스 수정세금계산서처럼
    'YYYY-MM-DD {단계} 취소 -X원 · 사업자명 (수정발행)' 줄로 원래 장을 지움(같은 단계·금액·사업자 중
    앞쪽 첫 장). 날짜와 무관하게 취소 안 된 줄 전부 = 현재 계산서 → 날을 달리한 분할 발행도 합산.
    Returns: [{'date','stage','kind','amt','biz'}] 메모 순서.
    """
    items = []
    for ln in str(memo or '').split('\n'):
        m = _INV_LINE_RE.match(ln)
        if not m:
            continue
        date = (f'{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}' if m.group(1) else '')
        amt = abs(_bill_to_num(m.group(6))) if m.group(6) else 0
        biz = _invoice_line_biz(m.group(7))
        if m.group(5) == '취소':
            for it in items:
                if (not it['cancelled'] and it['stage'] == m.group(4) and amt > 0
                        and abs(it['amt'] - amt) <= 1 and (not biz or _same_biz_name(it['biz'], biz))):
                    it['cancelled'] = True
                    break
            continue
        pm = _PAREN_AMT_RE.search(ln)
        items.append({'date': date, 'stage': m.group(4), 'kind': m.group(5), 'amt': amt,
                      'biz': biz, 'cancelled': False,
                      # 괄호 공급가: 'total' = '(계산서 전체 X원 VAT 별도)'(옛 통합발행 몫 줄), 'plain' = '(X원 VAT 별도)'
                      'paren': ('total' if pm.group(1) else 'plain') if pm else '',
                      'paren_amt': _bill_to_num(pm.group(2)) if pm else 0})
    return [{k: v for k, v in it.items() if k != 'cancelled'} for it in items if not it['cancelled']]


# 줄의 공급가 괄호 금액 — '(8,302,000원 VAT 별도)' / '(계산서 전체 8,302,000원 VAT 별도)'
_PAREN_AMT_RE = re.compile(r'\((계산서\s*전체\s*)?([\d,]+)\s*원\s*(?:VAT|부가세)')
_STAGE_LINE_RE = re.compile(r'^\s*(?:\d{4}[-./]\d{1,2}[-./]\d{1,2}\s+)?(계약금|중도금|잔금)\s*(?:선?발행|취소)')


def _memo_single_amount(memo: str) -> float:
    """단계 표시 줄을 뺀 메모에 'X원'이 정확히 하나면 그 금액(SB 수기 메모), 아니면 0 — billStatus.js 미러."""
    rest = '\n'.join(ln for ln in str(memo or '').split('\n') if not _STAGE_LINE_RE.match(ln))
    found = re.findall(r'[\d,]+\s*원', rest)
    return _bill_to_num(found[0].replace('원', '')) if len(found) == 1 else 0


def _covered_chain(stage, stage_amt, raw_tok) -> list:
    """이 단계 계산서(통합발행 한 장)에 포함된 앞 단계 — 바로 앞부터 연속된 '-'(입금 0 단계는 건너뜀)."""
    out = []
    for j in range(_BILL_STAGES.index(stage) - 1, -1, -1):
        s = _BILL_STAGES[j]
        if raw_tok.get(s) == '-':
            out.append(s)
            continue
        if not stage_amt.get(s):
            continue
        break
    return out


def _line_sheet_gross(it, stage_amt, raw_tok, total1, total2, multi=False) -> float:
    """계산서 메모 한 줄 → 그 계산서 한 장의 합계(VAT 포함) — billStatus.js lineSheetGross 미러.

    2026-10-19 근본 정리: 줄 금액 = 그 장 합계(사실). 옛 '선발행' 줄만 보정 —
    '(X원 VAT 별도)' 있는 줄은 이미 장 합계, '(계산서 전체 X원 VAT 별도)'는 X × 총액2/총액1,
    괄호 없는 줄은 앞 단계 입금(통합발행 포함분)을 뺀 몫이었으므로 그만큼 더함(더해 총액2를 넘으면 원래 전액).
    multi=True(같은 단계에 장이 여러 개 — 사업자 분할)면 몫 보정 안 함(G3991: 1,705,000 × 2장).
    """
    amt = it['amt']
    if it.get('kind') != '선발행' or it.get('paren') == 'plain' or (multi and it.get('paren') != 'total'):
        return amt
    if it.get('paren') == 'total' and it.get('paren_amt'):
        ratio = (total2 / total1) if (total1 > 0 and total2 > total1) else 1.0
        return round(it['paren_amt'] * ratio)
    cov = sum(stage_amt.get(s, 0) for s in _covered_chain(it['stage'], stage_amt, raw_tok))
    if total2 > 0 and amt + cov > total2 + 1:
        return amt
    return amt + cov


def _invoice_amount_warning(code, amt_digits, vat_val, has_replace=False, stage=None) -> str:
    """계산서 요청 금액 사전 점검 — 의심되면 경고 문구, 아니면 '' (2026-10-15).

    계기: G4146-JW 6,887,100원·G4157-JW 10,016,600원 — 부가세 포함 금액을 'VAT 별도'로 요청해
    부가세가 두 번 붙음(경영지원이 취소·수정발행). 화면에서 확인 후 다시 제출하면 통과.
    ① 부가세 포함 의심(VAT 별도일 때): 천 원 단위로 안 떨어지는 금액인데 ÷1.1 하면 천 원 단위
       공급가가 됨. 과거 'VAT 별도' 요청 251건(7/24~10/15) 중 이 두 건만 해당.
    ② 총액 초과(수정발행 아닐 때): 이미 발행(_project_issued_invoice) + 이번 발행액(부가세 포함)이
       총액2를 1,000원 넘게 초과. 같은 기간 4건(R3862-YG 등).
    '입금액과 같은 금액' 규칙은 공급가=입금액 우연 일치가 많아(14건 대부분 정상) 넣지 않음.
    """
    try:
        amt = int(amt_digits or 0)
    except (TypeError, ValueError):
        return ''
    if amt <= 0:
        return ''
    sep = (vat_val or 'sep') == 'sep'
    if sep and amt % 1000 and (amt * 10) % 11 == 0 and (amt * 10 // 11) % 1000 == 0:
        supply = amt * 10 // 11
        return (f"⚠️ {amt:,}원은 부가세 포함 금액으로 보여요(공급가 {supply:,}원 + 부가세). "
                f"'VAT 별도'로 보내면 {round(amt * 1.1):,}원으로 발행돼요. 공급가로 고치거나 VAT를 확인하세요.")
    if has_replace or not code or code == '-':
        return ''
    try:
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
    except Exception:
        rec = None
    if not rec:
        return ''
    total1, total2 = _bill_to_num(rec.get('총액 1')), _bill_to_num(rec.get('총액 2'))
    if total2 <= 0:
        return ''
    # ③ 공급가를 'VAT 포함'으로(2026-11-09 SB 요청): 창에 미리 채워진 공급가(공사 금액·남은 공급가)를 그대로 두고
    #   VAT 만 '포함'으로 바꾸면 부가세만큼 덜 발행됨(G3955-MS 250,000원). 부가세 있는 공사만.
    if not sep and total1 > 0 and total2 > total1 + 1:
        _supplies = {int(round(total1))}
        try:
            _left = (_project_issued_invoice(code, stage=stage) if stage else _project_issued_invoice(code)) or {}
            if _left.get('remaining_supply'):
                _supplies.add(int(_left['remaining_supply']))
        except Exception:
            pass
        if amt in _supplies:
            return (f"⚠️ {amt:,}원은 공급가(부가세 제외)로 보여요. 'VAT 포함'으로 보내면 "
                    f"공급가 {round(amt / 1.1):,}원 + 부가세로 나뉘어 부가세만큼 덜 발행돼요. "
                    f"공급가라면 'VAT 별도'로 바꾸세요.")
    # 공급가 → 발행액. 총액 비율로 환산하되, '현금 · 부가세 없음' 몫이 있는 나눠 내는 공사는 총액 2 가 줄어
    #   비율이 틀어지므로 부가세 10% 그대로(2026-10-21 G4148)
    try:
        from dashboard.services.payer_split import vat_free_amount as _vfa
        _has_vf = _vfa(rec) > 0
    except Exception:
        _has_vf = False
    ratio = 1.1 if (_has_vf or total1 <= 0) else total2 / total1
    gross = round(amt * ratio) if sep else amt
    # 나눠 내는 공사 — 그 사람(칸) 부담액 기준 초과도 본다 (2026-10-20)
    try:
        from dashboard.services.payer_split import stage_payers as _sp, payer_title as _pt
        _p = _sp(rec).get(stage) if stage else None
    except Exception:
        _p = None
    if _p:
        _iss_p = round((_project_issued_invoice(code, stage=stage) or {}).get('issued_gross') or 0)
        if _iss_p + gross > int(_p['amount']) + 1000:
            head = (f"이미 발행 {_iss_p:,}원 + 이번 {gross:,}원(부가세 포함) = {_iss_p + gross:,}원으로"
                    if _iss_p > 0 else f"이번 {gross:,}원(부가세 포함)이")
            return (f"⚠️ {head} {_pt(_p)}의 부담액 {int(_p['amount']):,}원을 넘어요. "
                    f"금액·VAT·발행 단계(누구 계산서인지)를 확인하세요.")
    issued = round((_project_issued_invoice(code) or {}).get('issued_gross') or 0)
    if issued + gross > total2 + 1000:
        head = (f"이미 발행 {issued:,}원 + 이번 {gross:,}원(부가세 포함) = {issued + gross:,}원으로"
                if issued > 0 else f"이번 {gross:,}원(부가세 포함)이")
        return f"⚠️ {head} 총액 {round(total2):,}원을 넘어요. 금액과 VAT를 확인하세요."
    return ''


def _project_issued_invoice(code, stage=None):
    """이미 발행된 세금계산서 요약 (계산서 요청 모달 잔여 프리필·경고용, 2026-09-28).

    - 2026-10-19: 계산서_메모의 장 금액 줄(한 줄 = 한 장 합계)이 있으면 그 합이 발행액. 그 장이 있는 단계와
      그 장에 포함된 앞 단계('-')는 입금액으로 다시 세지 않음. 옛 '선발행' 몫 줄은 _line_sheet_gross 로 보정.
    - 장 금액 줄이 없는 옛 발행 = '발행' 토큰 단계(통합발행 '-'는 lastIssuedIndex 이전만)의 입금액(VAT 포함).
      입금 0 이면 메모의 금액 하나(SB 수기), 없으면 uncertain.
    - gross→공급가 환산 = 총액1/총액2 비율(없으면 부가세 True 면 /1.1, 아니면 1).
    - 나눠 내는 공사(2026-10-20): 칸 = 사람이라 '-' 포함(covered) 규칙·옛 선발행 보정을 쓰지 않는다. 사람별
      발행액은 'payers' 에({단계: {issued, amount, to_issue}}), stage 를 주면 그 사람 기준 요약(총액 = 부담액).

    Returns dict 또는 None(조회 실패/발행 이력 없음).
    """
    try:
        from dashboard.services.project_service import get_project_records
        recs = get_project_records()
    except Exception as exc:
        logger.debug(f'[SLACK/계산서] 이미발행 조회 실패 ({code}): {exc}')
        return None
    rec = next((r for r in recs if str(r.get('프로젝트 코드') or '').strip() == code), None)
    if not rec:
        return None

    total1 = _bill_to_num(rec.get('총액 1'))
    total2 = _bill_to_num(rec.get('총액 2'))
    vat_sep = rec.get('부가세') in (True, 'TRUE', 'true', 1, '1')
    memo = str(rec.get('계산서_메모') or '')
    stage_amt = {s: _bill_to_num(rec.get(s)) for s in _BILL_STAGES}
    raw_tok = {s: str(rec.get(f'{s} 계산서') or '').strip() for s in _BILL_STAGES}
    norm_tok = {s: _bill_norm_token(rec.get(f'{s} 계산서')) for s in _BILL_STAGES}

    last_idx = max((i for i, s in enumerate(_BILL_STAGES) if norm_tok[s] == '발행'), default=-1)
    # 현재 유효한 계산서 장(금액 기록된 줄) — 2026-10-19: 줄 금액 = 그 장 합계. 옛 선발행 줄은 보정.
    active = [it for it in _active_invoice_lines(memo) if it['amt'] > 0]
    _per_stage = {s: sum(1 for x in active if x['stage'] == s) for s in _BILL_STAGES}
    try:
        from dashboard.services.payer_split import stage_payers as _stage_payers
        _payers = _stage_payers(rec)
    except Exception:
        _payers = {}
    for it in active:
        it['gross'] = (int(it['amt']) if _payers else
                       int(round(_line_sheet_gross(it, stage_amt, raw_tok, total1, total2,
                                                   multi=_per_stage[it['stage']] > 1))))
    if _payers:
        return _split_issued_summary(rec, _payers, active, norm_tok, total1, total2, vat_sep, stage)
    if last_idx < 0 and not active:
        return None  # 발행 이력 없음
    # 수금 완료(billStatus.isFullyCollected 미러) — 입금 0 발행이어도 선발행 아님(옛 데이터 모양)
    _paid = sum(stage_amt.values())
    _collected = (str(rec.get('수금 확인') or '').strip().upper() in ('TRUE', '1')
                  or (total2 > 0 and _paid > 0 and abs(_bill_to_num(rec.get('미수금'))) < 1))

    # ① 장 금액이 적힌 줄 = 발행액 그대로. 그 줄이 있는 단계와 그 장에 포함된 앞 단계('-')는 ②에서 빼고
    # ② 줄 금액이 없는 옛 발행(9월 이전 기록·발행일만 적힌 줄)은 입금액으로(입금 0이면 메모의 금액 하나, 없으면 미상)
    issued_gross = float(sum(it['gross'] for it in active))
    lines = [(it['stage'], it['gross'], (not _collected) and stage_amt[it['stage']] == 0) for it in active]
    line_cov = set()
    for it in active:
        line_cov.add(it['stage'])
        line_cov.update(_covered_chain(it['stage'], stage_amt, raw_tok))
    uncertain = False
    for i, s in enumerate(_BILL_STAGES):
        counted = norm_tok[s] == '발행' or (raw_tok[s] == '-' and stage_amt[s] > 0 and i < last_idx)
        if not counted or s in line_cov:
            continue
        amt = stage_amt[s]
        if amt > 0:
            issued_gross += amt
            lines.append((s, amt, False))
        else:
            m_amt = _memo_single_amount(memo)
            if m_amt > 0:
                issued_gross = m_amt if (total2 > 0 and issued_gross + m_amt > total2 + 1) else issued_gross + m_amt
                lines.append((s, m_amt, not _collected))
            else:
                uncertain = True
                lines.append((s, 0, not _collected))

    if issued_gross <= 0 and not uncertain:
        return None

    ratio = (total1 / total2) if (total1 > 0 and total2 > 0) else (1.0 / 1.1 if vat_sep else 1.0)
    issued_supply = round(issued_gross * ratio)
    remaining_supply = max(0, round(total1 - issued_supply))
    active_sum = sum(it['gross'] for it in active)
    return {
        'total_supply': int(round(total1)),
        'issued_gross': int(round(issued_gross)),
        'issued_supply': int(issued_supply),
        'remaining_supply': int(remaining_supply),
        'lines': lines,
        'uncertain': uncertain,
        'active': active,
        # 발행 장 합계가 총액2 초과 = 수정발행(대체) 표시 누락 의심 → 경고 (조용히 틀린 값 대신)
        'over_issued': int(round(active_sum)) if total2 > 0 and active_sum > total2 + 1 else 0,
        'total2': int(round(total2)),
    }


def _split_issued_summary(rec, payers, active, norm_tok, total1, total2, vat_sep, stage=None):
    """나눠 내는 공사의 이미 발행 요약 — 사람(칸)별. _project_issued_invoice 와 같은 키 + 'payers'.

    사람별 발행액 = 그 칸으로 적힌 장 줄 합. 줄 없이 칸만 '발행'(옛·수기) = 부담액 전액 발행으로 본다
    (payer_split.payer_bill_state 와 같은 규칙). stage 를 주면 총액·잔여·초과를 그 사람 기준으로.
    공급가 환산은 부가세 10% 고정(총액 비율 아님) — '현금 · 부가세 없음' 몫이 있으면 총액 2 가 줄어 비율이
    틀어진다(2026-10-21 G4148). 그 사람 몫의 공급가는 payer_supply(부가세 없음이면 받을 돈 그대로).
    """
    from dashboard.services.payer_split import payer_supply
    ratio = 1.0 / 1.1 if vat_sep else 1.0
    _vr = 1.1 if vat_sep else 1.0
    per = {}
    lines = []
    for s, p in payers.items():
        mine = [it for it in active if it.get('stage') == s]
        if mine:
            iss = sum(int(it['gross']) for it in mine)
            lines += [(s, int(it['gross']), int(p['received']) < int(it['gross'])) for it in mine]
        elif norm_tok.get(s) == '발행':
            iss = int(p['amount'])
            lines.append((s, iss, False))
        else:
            iss = 0
        per[s] = {'issued': iss, 'amount': int(p['amount']), 'to_issue': max(0, int(p['amount']) - iss),
                  'received': int(p['received'])}
    active_sum = sum(int(it['gross']) for it in active)
    if stage in per:
        tgt = per[stage]
        issued_gross, scope_total2 = tgt['issued'], tgt['amount']
        over = issued_gross if issued_gross > scope_total2 + 1 else 0
    else:
        issued_gross, scope_total2 = sum(v['issued'] for v in per.values()), total2
        over = int(round(active_sum)) if total2 > 0 and active_sum > total2 + 1 else 0
    if issued_gross <= 0 and stage not in per:
        return None
    issued_supply = round(issued_gross * ratio)
    scope_supply = (payer_supply(payers[stage], _vr) if stage in per
                    else sum(payer_supply(p, _vr) for p in payers.values()))
    return {
        'total_supply': int(scope_supply),
        'issued_gross': int(round(issued_gross)),
        'issued_supply': int(issued_supply),
        'remaining_supply': int(max(0, scope_supply - issued_supply)),
        'lines': lines,
        'uncertain': False,
        'active': active,
        'over_issued': int(over),
        'total2': int(round(scope_total2)),
        'payers': per,
        'stage': stage if stage in per else None,
    }


def _fmt_issued_warn(summary, doc='tax') -> str:
    """_project_issued_invoice 결과 → 모달 안내 문구 (슬랙 mrkdwn, PM 은 평문 변환해 공용).

    2026-10-01 사용자 확정 문구: 요청자에겐 합계만(단계 분해·'선발행' 같은 수금 용어 X) —
    개별 계산서는 아래 '기존 발행 계산서' 목록에 나옴. 전액 발행이면 '추가로 발행할 금액 없음'.
    볼드(*) 미사용: 슬랙 mrkdwn 은 '원*을'처럼 * 양옆이 한글이면 리터럴 * 로 표시됨.
    doc='cash'(11-05): 현금영수증은 합계로 채우니 '남은 금액(VAT 포함)' = 총액 2 − 발행 합계, 수정발행 목록 없음.
    """
    total2 = summary.get('total2') or 0
    has_vat = summary['issued_gross'] != summary['issued_supply']
    vat = '(VAT 포함)' if has_vat else ''
    cash = doc == 'cash'
    if summary['issued_supply'] > 0 and not summary['uncertain']:
        left_gross = max(0, total2 - int(summary.get('issued_gross') or 0))
        if summary['remaining_supply'] <= 0 or (cash and left_gross <= 0):
            txt = (f":white_check_mark: 총액 {total2:,}원{vat} 전액 발행됨 — 추가로 발행할 금액이 없어요.")
            if summary.get('active') and not cash:
                txt += "\n수정발행이 필요할 때만 아래 기존 발행 계산서를 선택하세요."
        elif cash:
            txt = (f":clipboard: 발행됨 {summary['issued_gross']:,}원 / 총액 {total2:,}원 (VAT 포함)\n"
                   f"→ 남은 금액 {left_gross:,}원(VAT 포함)이 현금영수증 발행 금액에 입력됐어요. 확인 후 조정하세요.")
        else:
            left = '남은 공급가액' if has_vat else '남은 금액'
            txt = (f":clipboard: 발행됨 {summary['issued_gross']:,}원 / 총액 {total2:,}원"
                   + (f" {vat}" if vat else '') + "\n"
                   f"→ {left} {summary['remaining_supply']:,}원이 발행 금액에 입력됐어요. 확인 후 조정하세요.")
    else:
        # 발행 금액 일부/전부 미상(메모에 금액 없음 등) → 부정확한 잔여 프리필 안 함, 직접 확인 유도
        txt = ":warning: 이미 발행한 계산서가 있지만 금액을 모두 확인하지 못했어요. 발행 금액을 직접 확인하세요."
    if summary.get('over_issued'):
        txt += (f"\n:warning: 발행 계산서 합계 {summary['over_issued']:,}원이 총액 {summary['total2']:,}원을 "
                f"넘어요 — 이전 수정발행의 대체 표시가 빠졌는지 확인하세요.")
    return txt


def _invoice_active_option_text(it) -> str:
    """수정발행 대체 선택 체크박스 라벨 — '09-02 잔금 1,705,000원 · 사업자' (슬랙 75자 제한)."""
    d = (it.get('date') or '')[5:] or '날짜없음'
    t = f"{d} {it['stage']} {int(round(it['amt'])):,}원" + (f" · {it['biz']}" if it.get('biz') else '')
    return t if len(t) <= 75 else t[:74] + '…'


_INVOICE_DOC_OPTS = [('tax', '세금계산서'), ('cash', '현금영수증')]


def _invoice_doc_block(doc: str) -> dict:
    """계산서 요청 창 맨 위 「발행 종류」 — 고르면 창을 그 종류 칸으로 다시 그림(2026-11-05).
    계산서를 받기 어려운 고객이 현금영수증으로 바꿔 달라는 경우가 있어서."""
    opts = [{"text": {"type": "plain_text", "text": t}, "value": v} for v, t in _INVOICE_DOC_OPTS]
    return {"type": "input", "block_id": "doc", "dispatch_action": True,
            "label": {"type": "plain_text", "text": "발행 종류"},
            "element": {"type": "static_select", "action_id": "invoice_doc_pick", "options": opts,
                        "initial_option": next(o for o in opts if o["value"] == (doc or 'tax'))}}


def _cash_receipt_kind(no: str) -> str:
    """현금영수증 발급 번호 → '소득공제용'(휴대폰) / '지출증빙용'(사업자번호 10자리) / ''(모름)."""
    d = re.sub(r'\D', '', str(no or ''))
    if d.startswith('01') and len(d) in (10, 11):
        return '소득공제용'
    # 사업자번호 — 0 으로 시작하지 않고(02… 일반전화 거름) 검증 숫자가 맞아야(오타 거름, 11-05 점검)
    if len(d) == 10 and d[0] != '0':
        w = (1, 3, 7, 1, 3, 7, 1, 3, 5)
        s = sum(int(d[i]) * w[i] for i in range(9)) + (int(d[8]) * 5) // 10
        if (10 - s % 10) % 10 == int(d[9]):
            return '지출증빙용'
    return ''


def _build_invoice_modal_view(code, biz, addr, amt, email, metadata, partner_warn='', issued_warn='',
                              total_amt=None, active_invoices=None, payer_opts=None, payer_stage=None,
                              total_label='공사 금액 (시트 원본)', doc='tax') -> dict:
    """세금계산서 요청 모달 view dict. open / 백그라운드 update 공용 (2026-07-28).

    partner_warn: 폐업/휴업 경고 문구. 있으면 헤더 바로 아래 section 으로 표시.
    issued_warn: 이미 발행된 계산서 안내. 있으면 '계산서 발행 금액' 입력 바로 위에 표시.
    amt: '계산서 발행 금액' 입력 기본값(잔여 프리필 등). total_amt: '공사 금액(시트 원본)'
         section 표시용 원본 총액(없으면 amt 사용). 잔여 프리필 시 둘을 분리해야 원본 총액이
         잔여로 잘못 보이지 않음.
    active_invoices: 현재 유효한 기존 계산서(_active_invoice_lines, 금액 있는 것). 있으면
         '수정발행 — 대체할 기존 계산서' 체크박스(선택 사항) 표시. 옵션 value = 목록 인덱스
         (목록 스냅샷은 private_metadata 'active').
    payer_opts: 나눠 내는 공사(2026-10-20) — '누구 계산서인가요' 선택지(사람 칸만). 맨 위에 두고 고르면 다시 그려
         그 사람 사업자·이메일·발행할 금액으로 입력칸을 새로 만든다(블록 이름에 칸 접미사). 고르기 전엔 입력칸·[요청 발송] 없음.
    """
    addr = addr or '-'
    amt = amt or '-'
    if total_amt is None:
        total_amt = amt
    split = payer_opts is not None
    cash = (doc == 'cash') and not split    # 나눠 내는 공사 창은 세금계산서만
    sfx = _PAYER_BLOCK_SFX.get(payer_stage or '', '') if split else ''
    if cash:
        sfx = '__x'   # 종류를 바꿔 다시 그릴 때 입력칸을 새로 만들어 금액(합계)·칸 값이 바뀌게

    def _text_input(block_id, label, value, multiline=False, optional=False, placeholder=''):
        block_id = f"{block_id}{sfx}"
        el = {"type": "plain_text_input", "action_id": "value"}
        if value:
            el["initial_value"] = value
        if placeholder:
            el["placeholder"] = {"type": "plain_text", "text": placeholder}
        if multiline:
            el["multiline"] = True
        blk = {
            "type": "input", "block_id": block_id,
            "label": {"type": "plain_text", "text": label}, "element": el,
        }
        if optional:
            blk["optional"] = True
        return blk

    doc_name = '현금영수증' if cash else '세금계산서'
    blocks = [
        {"type": "section", "text": {"type": "mrkdwn",
            "text": f"프로젝트 `{code}` {doc_name} 발행 요청"}},
    ]
    if not split:
        blocks.append(_invoice_doc_block('cash' if cash else 'tax'))
    if partner_warn:
        # 헤더 바로 아래 폐업/휴업 경고 (요청 전 인지)
        blocks.append({"type": "section", "text": {"type": "mrkdwn", "text": partner_warn}})
    if split:
        _st_el = {"type": "static_select", "action_id": "invoice_payer_pick",
                  "placeholder": {"type": "plain_text", "text": "누구 계산서인지 선택"}, "options": payer_opts}
        _init = next((o for o in payer_opts if o["value"] == payer_stage), None)
        if _init:
            _st_el["initial_option"] = _init
        blocks.append({"type": "input", "block_id": "stages", "dispatch_action": True,
                       "label": {"type": "plain_text", "text": "누구 계산서인가요"}, "element": _st_el})
        if not payer_stage:
            blocks.append({"type": "context", "elements": [{"type": "mrkdwn", "text": (
                ":busts_in_silhouette: 나눠 내는 공사예요. 누구 계산서인지 고르면 그 사람의 사업자명·이메일·"
                "발행할 금액이 채워져요.")}]})
            return {
                "type": "modal", "callback_id": "submit_invoice",
                "private_metadata": metadata,
                "title": {"type": "plain_text", "text": "세금계산서 발행 요청"},
                "close": {"type": "plain_text", "text": "취소"},
                "blocks": blocks,
            }
    blocks += [
        _text_input("biz", "이름 또는 상호" if cash else "사업자명", biz),
        _text_input("addr", "현장 주소", addr),
        {"type": "section", "text": {"type": "mrkdwn",
            "text": f"*{total_label}*\n{total_amt} 원"}},
    ]
    if issued_warn:
        # 이미 발행된 계산서 안내 — 발행 금액 입력 바로 위 (요청 전 인지)
        blocks.append({"type": "section", "text": {"type": "mrkdwn", "text": issued_warn}})
    if cash:
        # 현금영수증 — 금액은 합계(VAT 포함) 그대로, 이메일 대신 발급 번호. 수정발행(대체) 칸은 없음
        blocks += [
            _text_input("amt", "현금영수증 발행 금액 (VAT 포함)", amt),
            _build_invoice_stage_block(code, doc='cash'),
            {**_text_input("crno", "발급 번호", "", placeholder="예: 010-1234-5678 또는 123-45-67890"),
             "hint": {"type": "plain_text",
                      "text": "휴대폰 번호면 소득공제용, 사업자번호 10자리면 지출증빙용으로 발행해요."}},
            _text_input("memo", "추가 요청사항", "", multiline=True, optional=True),
        ]
        return {
            "type": "modal", "callback_id": "submit_invoice",
            "private_metadata": metadata,
            "title": {"type": "plain_text", "text": "현금영수증 발행 요청"},
            "submit": {"type": "plain_text", "text": "요청 발송"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": blocks,
        }
    if active_invoices:
        # 수정발행 = 기존 계산서를 대체 (2026-10-01). 체크한 장은 첨부 완료 시 메모에 '취소' 줄로
        #   남아 현재 계산서에서 빠짐. 비워두면 추가 발행(분할 포함)으로 합산.
        blocks.append({
            "type": "input", "block_id": f"replace{sfx}", "optional": True,
            "label": {"type": "plain_text", "text": "기존 발행 계산서 (수정발행 시 선택)"},
            "hint": {"type": "plain_text", "text": "🔁 기존 계산서 수정발행이 필요한 경우에만 체크"},
            "element": {
                "type": "checkboxes", "action_id": "value",
                "options": [{"text": {"type": "plain_text", "text": _invoice_active_option_text(it)},
                             "value": str(i)} for i, it in enumerate(active_invoices[:10])],
            },
        })
    blocks += [
        _text_input("amt", "계산서 발행 금액", amt),
        {
            "type": "input", "block_id": f"vat{sfx}",
            "label": {"type": "plain_text", "text": "VAT (부가가치세)"},
            "element": {
                "type": "radio_buttons", "action_id": "value",
                "initial_option": {"text": {"type": "plain_text", "text": "VAT 별도"}, "value": "sep"},
                "options": [
                    {"text": {"type": "plain_text", "text": "VAT 별도"}, "value": "sep"},
                    {
                        # 경고를 옵션 라벨에 인라인으로 (슬랙 모달은 텍스트 색상 미지원 → ⚠️ 이모지)
                        "text": {
                            "type": "plain_text",
                            "text": "VAT 포함 (고객이 부가세 포함 금액으로 낸·낼 돈 그대로 발행할 때)",
                            "emoji": True,
                        },
                        "value": "incl",
                    },
                ],
            },
        },
        *([] if split else [_build_invoice_stage_block(code)]),
        _text_input("email", "발행 이메일", email),
        _text_input(
            "memo", "추가 요청사항", "",
            multiline=True, optional=True,
            placeholder='예) 청구 or 영수 발행\n예) 항목이나 비고란에 특정 내용 기재',
        ),
    ]
    return {
        "type": "modal", "callback_id": "submit_invoice",
        "private_metadata": metadata,
        "title": {"type": "plain_text", "text": "세금계산서 발행 요청"},
        "submit": {"type": "plain_text", "text": "요청 발송"},
        "close": {"type": "plain_text", "text": "취소"},
        "blocks": blocks,
    }


def _build_split_invoice_modal(client, view_id, code, payers, biz, addr, total_amt, p_meta,
                               payer_stage=None) -> None:
    """나눠 내는 공사의 계산서 요청 창 — 먼저 '누구 계산서인가요', 고르면 그 사람 기준으로 채움 (2026-10-20).

    사업자명·이메일 = 부담자 칸(거래처 탭 정식 상호·이메일 우선, invoice_mgmt._payer_invoice_prefill),
    발행 금액 = 그 사람 부담액 − 이미 발행(공급가), 수정발행 후보 = 그 사람 칸 계산서만.
    """
    from dashboard.services.payer_split import ASSIGN_ORDER, payer_title
    try:
        _all = _project_issued_invoice(code) or {}
    except Exception:
        _all = {}
    _per = _all.get('payers') or {}
    opts = []
    for s in [x for x in ASSIGN_ORDER if x in payers]:
        p = payers[s]
        iss = int((_per.get(s) or {}).get('issued') or 0)
        tail = f" · 발행 {iss:,}" if iss else ''
        # 계산서 안 받는 사람(현금·카드)은 고를 때 알아보게 (2026-10-21, PM 창과 같게)
        meth = ' · 현금·부가세 없음' if p.get('vat_free') else (f" · {p['method']}" if p.get('method') in ('현금', '카드') else '')
        opts.append({"text": {"type": "plain_text", "text": f"{payer_title(p)} · 부담 {int(p['amount']):,}{meth}{tail}"[:75]},
                     "value": s})
    if payer_stage not in payers:
        metadata = json.dumps({"code": code, "p": p_meta}, ensure_ascii=False)
        view = _build_invoice_modal_view(code, biz, addr, '', '', metadata, total_amt=total_amt,
                                         payer_opts=opts, payer_stage=None)
        client.views_update(view_id=view_id, view=view)
        return
    p = payers[payer_stage]
    try:
        from dashboard.blueprints.invoice_mgmt import _payer_invoice_prefill
        pre = (_payer_invoice_prefill(code) or {}).get(payer_stage) or {}
    except Exception:
        pre = {}
    p_biz = pre.get('name') or p['name']
    p_email = pre.get('email') or p.get('email') or ''
    amt_input = ''
    issued_warn = ''
    active = []
    try:
        _iss = _project_issued_invoice(code, stage=payer_stage) or {}
        amt_input = f"{int(_iss.get('remaining_supply') or 0):,}" if _iss else ''
        if int(_iss.get('issued_gross') or 0) > 0:
            issued_warn = _fmt_issued_warn(_iss)
        # 채운 공급가액의 세액·합계 — 끝자리를 그 사람 받을 돈에 맞춘 값(12-04). 금액을 고치면 카드에서 다시 계산
        # 부가세 있는 공사만(받을 돈 > 공급가 몫) — 부가세 없는 공사엔 세액 줄을 붙이지 않는다
        _proj_vat = int(_iss.get('total2') or 0) > int(_iss.get('total_supply') or 0) if _iss else False
        if _iss and _proj_vat and int(_iss.get('remaining_supply') or 0) > 0 and not p.get('vat_free'):
            from dashboard.services.payer_split import invoice_tax_parts as _itp
            _left = max(0, int(_iss.get('total2') or 0) - int(_iss.get('issued_gross') or 0))
            _tp = _itp(int(_iss['remaining_supply']), 'sep', _left)
            _tl = f":receipt: {_invoice_tax_line(_tp).strip()}"
            issued_warn = f"{issued_warn}\n{_tl}" if issued_warn else _tl
        active = [it for it in (_iss.get('active') or []) if it.get('stage') == payer_stage][:10]
    except Exception as _exc:
        logger.warning(f'[SLACK/계산서] 부담자 이미발행 계산 실패 — 이미 발행 안내·세액 줄 없이 ({code} {payer_stage}): {_exc}')
    # 현금·카드로 내기로 한 사람이면 확인 안내(PM 계산서 창과 같은 문구, 2026-10-21)
    _cash = {'현금': ':dollar: 이 사람은 계산서 없이 현금으로 내기로 돼 있어요. 맞는지 확인하세요.',
             '카드': ':credit_card: 이 사람은 카드로 내기로 돼 있어요. 맞는지 확인하세요.'}.get(p.get('method'))
    if _cash:
        issued_warn = _cash + (f"\n{issued_warn}" if issued_warn else '')
    metadata = json.dumps({"code": code, "p": p_meta, "active": [
        [it['date'], it['stage'], int(round(it['amt'])), (it['biz'] or '')[:60]] for it in active]},
        ensure_ascii=False)
    view = _build_invoice_modal_view(
        code, p_biz, addr, amt_input, p_email, metadata,
        partner_warn=_partner_status_warn(p_biz), issued_warn=issued_warn,
        total_amt=f"{int(p['amount']):,}", active_invoices=active,
        payer_opts=opts, payer_stage=payer_stage,
        total_label=f"{payer_title(p)} 부담액 ({'부가세 없음' if p.get('vat_free') else '부가세 포함'})")
    client.views_update(view_id=view_id, view=view)
    logger.info(f'[SLACK/계산서] 나눠 내는 공사 모달 ({code} {payer_stage}): 발행금액프리필={amt_input}')


def _build_and_update_invoice_modal(client, view_id, code, p_biz, p_addr, p_amt, p_email,
                                    payer_stage=None, doc='tax') -> None:
    """placeholder 모달 → 프로젝트 최신값 + 이미발행 잔여로 채워 views_update (2026-09-28).

    placeholder-first 로 전환한 이유: 슬랙 input 은 open 시점에 값이 차 있으면 이후
    views.update 로 값이 안 바뀜(빈 input 만 새 initial_value 적용). '발행 금액'을 잔여로
    프리필하려면 input 이 '처음 생성될 때' 잔여여야 함 → placeholder(입력 없음) 뒤 전체 뷰로
    갱신하면 그때 input 이 처음 생겨 잔여가 확실히 적용됨. (구 open-payload→refresh 방식은
    payload 값이 고정돼 잔여가 무시되던 버그, R4124-JW.)

    p_*: [계산서 요청] 버튼 payload 스냅샷(공사확정 발송 시점). 시트 최신값이 있으면 우선.
    """
    import re
    from dashboard.services.as_service import get_project_details

    d = get_project_details(code) or {}
    biz = (d.get('biz') or '').strip() or p_biz
    addr = (d.get('address') or '').strip() or p_addr

    # 총액(원본, 시트 최신 amount_raw 우선) — 콤마 포맷
    _fresh_amt = (d.get('amount_raw') or '').strip()
    if _fresh_amt.isdigit():
        total_amt = f'{int(_fresh_amt):,}'
    else:
        _pd = re.sub(r'\D', '', str(p_amt or ''))
        total_amt = f'{int(_pd):,}' if _pd else (str(p_amt or '').strip() or '-')

    # 나눠 내는 공사 — 사람별 계산서 창 (2026-10-20)
    _payers = _intake_split_payers(code)
    if _payers:
        try:
            _build_split_invoice_modal(client, view_id, code, _payers, biz, addr, total_amt,
                                       [p_biz, p_addr, p_amt, p_email], payer_stage=payer_stage)
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] 나눠 내는 공사 모달 실패 ({code}): {exc}')
        return

    # 이메일 — 최신 사업자명 기준 거래처 탭 이메일(계산서용) 우선, 없으면 payload
    email = p_email
    if biz and biz != '-':
        try:
            from dashboard.services.partner_status_sync import get_cached_partner_email
            _ce = get_cached_partner_email(biz)
            if _ce:
                email = _ce
        except Exception:
            pass

    # 이미 발행된 계산서 → 발행 금액 입력을 '잔여(공급가)'로 프리필 (전액 재요청 방지)
    amt_input = total_amt
    issued_warn = ''
    active = []
    try:
        _iss = _project_issued_invoice(code)
        if _iss and (_iss.get('issued_supply', 0) > 0 or _iss.get('uncertain')):
            issued_warn = _fmt_issued_warn(_iss, doc=doc)
            # 금액 전부 확인된 경우만 잔여 프리필. 미상 있으면 부정확한 잔여 대신 총액 유지(경고만).
            if _iss.get('issued_supply', 0) > 0 and not _iss.get('uncertain'):
                amt_input = f"{_iss['remaining_supply']:,}"
        active = ((_iss or {}).get('active') or [])[:10]
    except Exception as _exc:
        logger.debug(f'[SLACK/계산서] 이미발행 계산 실패 ({code}): {_exc}')
    if doc == 'cash':
        # 현금영수증은 합계(VAT 포함)로 발행 — 총액 2 에서 이미 발행한 합계를 뺀 금액
        try:
            _iss_c = _project_issued_invoice(code) or {}
            _t2 = _iss_c.get('total2') or _project_total2(code)
            if _t2 and _iss_c.get('uncertain'):
                amt_input = f"{int(_t2):,}"   # 발행액을 다 확인 못 하면 잔여 대신 총액 2(경고 문구가 확인 요청), 11-05 점검
            elif _t2:
                amt_input = f"{max(0, int(_t2) - int(_iss_c.get('issued_gross') or 0)):,}"
            else:
                amt_input = ''   # 총액 2 를 못 구하면 세금계산서용 공급가가 VAT 포함 칸에 남지 않게 비운다
        except Exception as _exc:
            logger.debug(f'[SLACK/계산서] 현금영수증 금액 계산 실패 ({code}): {_exc}')

    partner_warn = _partner_status_warn(biz)
    # 수정발행 대체 후보 스냅샷 — 제출 시 체크박스 인덱스로 복원 (사업자명 60자 컷: metadata 3000자 제한)
    metadata = json.dumps({"code": code, "doc": doc, "active": [
        [it['date'], it['stage'], int(round(it['amt'])), (it['biz'] or '')[:60]] for it in active]},
        ensure_ascii=False)
    view = _build_invoice_modal_view(code, biz, addr, amt_input, email, metadata,
                                     partner_warn=partner_warn, issued_warn=issued_warn,
                                     total_amt=total_amt, active_invoices=active, doc=doc)
    try:
        client.views_update(view_id=view_id, view=view)
        logger.info(
            f'[SLACK/계산서] 모달 빌드 완료 ({code}): 총액={total_amt} 발행금액프리필={amt_input}'
            + (' | ⚠️폐업' if partner_warn else '') + (' | 📋이미발행' if issued_warn else '')
        )
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 모달 views_update 실패 ({code}): {exc}')


def _project_total2(code) -> int:
    """공사현황 총액 2(VAT 포함) — 현금영수증 금액 미리 채우기용. 없으면 0."""
    try:
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
        return int(round(_bill_to_num((rec or {}).get('총액 2')))) if rec else 0
    except Exception:
        return 0


def _open_invoice_modal(client, body) -> None:
    """[💰 계산서 요청] 클릭 → placeholder 즉시 오픈 후 BG 로 전체 뷰 채움.

    2026-07-24: trigger_id 3초 제약 대응(무거운 조회를 open 전에 하지 않음).
    2026-09-28 placeholder-first 전환: '발행 금액' 잔여 프리필이 슬랙 input 값 보존 특성상
      input 이 처음 생성되는 시점(placeholder→전체 뷰 update)에 세팅돼야 반영됨. 그래서
      open 은 placeholder(입력 없음)만 즉시 띄우고, 시트 최신값·이미발행 잔여 조회 후
      _build_and_update_invoice_modal 로 전체 뷰를 views.update. 사업자등록증 검증·이메일
      필수 판정은 submit 시(_check_license)로 위임(기존 유지).
    """
    trigger_id = body["trigger_id"]
    action = body["actions"][0]
    try:
        payload = json.loads(action.get("value") or "{}")
    except Exception:
        payload = {}

    code = _cur_code(payload.get('code', '')) or '-'
    p_biz = payload.get('biz', '') or ''
    p_addr = payload.get('addr', '') or ''
    p_amt = payload.get('amt', '') or ''
    p_email = payload.get('email', '') or ''
    metadata = json.dumps({"code": code}, ensure_ascii=False)

    # placeholder(입력 없음) 즉시 오픈 → trigger_id 3초 안전. 이후 BG 에서 전체 뷰로
    #   views.update (input 이 그때 처음 생겨 잔여 프리필이 확실히 적용됨).
    try:
        resp = client.views_open(trigger_id=trigger_id, view={
            "type": "modal", "callback_id": "submit_invoice",
            "private_metadata": metadata,
            "title": {"type": "plain_text", "text": "세금계산서 발행 요청"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": [{"type": "section", "text": {"type": "mrkdwn",
                       "text": ":hourglass_flowing_sand: 프로젝트 정보 불러오는 중..."}}],
        })
    except Exception as exc:
        _notify_modal_open_failed(client, body)
        logger.warning(f'[SLACK/계산서] 모달 placeholder 오픈 실패: {exc}')
        return
    view_id = ((resp or {}).get('view') or {}).get('id', '')
    if not view_id:
        return

    def _bg_build():
        try:
            _build_and_update_invoice_modal(client, view_id, code, p_biz, p_addr, p_amt, p_email)
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] 모달 전체 뷰 빌드 실패 ({code}): {exc}')
    threading.Thread(target=_bg_build, daemon=True).start()


def _notify_invoice_submit_error(client, channel_id: str, user_id: str,
                                   code: str, error_lines: list) -> None:
    """계산서 요청 검증 실패 안내 (chat.postEphemeral → DM fallback)."""
    if not user_id or not error_lines:
        return
    header = f":x: *[세금계산서 요청 반려]*  `{code or '-'}`"
    body = header + '\n' + '\n'.join(error_lines) + '\n\n_(수정 후 카드에서 다시 요청해주세요.)_'
    # 1) 채널 ephemeral (매니저가 그 채널을 보고 있으면 즉시 표시)
    if channel_id:
        try:
            client.chat_postEphemeral(channel=channel_id, user=user_id, text=body)
            return
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] ephemeral 반려 안내 실패 ({code}): {exc}')
    # 2) DM fallback
    try:
        im = client.conversations_open(users=user_id)
        dm_ch = ((im.get('channel') or {}) or {}).get('id')
        if dm_ch:
            client.chat_postMessage(channel=dm_ch, text=body)
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] DM 반려 안내 실패 ({code}): {exc}')


def _process_invoice_submit_bg(client, body, view) -> None:
    """계산서 요청 submit 전체 처리 (검증 + 카드 발송) — BG 스레드용.

    modal 이 이미 ack() 로 닫힌 상태에서 실행되므로, 검증 실패도 modal 오류 대신
    ephemeral/DM 안내로 처리. view.id 기반 idempotency lock 으로 중복 방어.
    """
    try:
        metadata = json.loads(view.get("private_metadata") or "{}")
        code = _cur_code(metadata.get("code", ""))
    except Exception:
        metadata, code = {}, ''
    doc = metadata.get('doc') or 'tax'

    user_id = body.get('user', {}).get('id', '')
    # 2026-07-24: 세금계산서 요청은 #계산서_관리 채널로 분리. 공사수정·취소는 #영업_관리 유지.
    channel_id = os.getenv('SLACK_INVOICE_REQUEST_CHANNEL_ID', '').strip() \
        or os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()

    # 중복 submit lock — 첫 submit 만 통과. 실패 시 매니저가 다시 요청 카드에서
    # 열어 새 view_id 로 재제출 가능하므로 lock 유지해도 무방.
    _view_id = (view.get('id') or '').strip()
    if _view_id:
        try:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            if not rc.set(f'invoice_submit_lock:{_view_id}', '1', nx=True, ex=300):
                logger.info(f'[SLACK/계산서] 중복 submit skip (view_id={_view_id} code={code})')
                return
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] idempotency lock 실패 (계속 진행): {exc}')

    # 프로젝트 코드 기준 중복 방어 (2026-08-12) — 위 view_id lock 은 '서버오류 → 다시
    # 작성(새 모달) → 재제출' 을 못 막음(view_id 가 달라짐). 같은 코드로 최근 90초 내
    # 카드가 이미 나갔으면 재발송 skip + 안내 (계산서 중복 발행 사고 방지, R3970-MW 사례).
    if code and code != '-':
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_id
            _vst = (((_invoice_view_values(view).get('stages') or {}).get('selected_option')) or {}).get('value') or ''
            if _get_rc_id().redis.get(_invoice_dedup_key(code, _vst, doc)):
                logger.info(
                    f'[SLACK/계산서] 코드 중복 재제출 skip (code={code}) — 90초 내 이미 발송')
                try:
                    client.chat_postEphemeral(
                        channel=channel_id, user=user_id,
                        text=(f':information_source: `{code}` 계산서 요청은 방금 접수됐어요 '
                              f'— 중복 방지로 이번 재제출은 건너뛰어요. (카드는 이미 발송됨)'))
                except Exception:
                    pass
                return
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] 코드 dedup 조회 실패 (계속 진행): {exc}')

    # 검증 (병렬)
    error_lines = []
    if code and code != '-':
        from concurrent.futures import ThreadPoolExecutor

        def _check_license() -> bool:
            # 2026-09-02: 모든 유입 필수. 단 **재사용 인식** — 자기 폴더 없어도 같은 사업자명의
            #   기존 등록증이 있으면 통과(계산서 발송 시 ensure_license 가 복사 첨부). 매칭 없으면 차단.
            try:
                from dashboard.services.business_license_handler import get_license_state
                return bool(get_license_state(code).get('exists'))
            except Exception as exc:
                logger.warning(f'[SLACK/계산서] 사업자등록증 검증 실패 (통과): {exc}')
                return True  # Drive 지연 시 통과 (관리자 후속 처리)

        def _check_vat_filled() -> bool:
            try:
                from dashboard.services.project_service import get_project_records
                records = get_project_records() or []
                for r in records:
                    if (r.get('프로젝트 코드') or '').strip() == code:
                        vat_raw = r.get('부가세')
                        if vat_raw in (None, '', ' '):
                            return False
                        if isinstance(vat_raw, str) and not vat_raw.strip():
                            return False
                        return True
                return True  # 프로젝트 못 찾으면 통과
            except Exception as exc:
                logger.warning(f'[SLACK/계산서] 부가세 필드 검증 실패 (통과): {exc}')
                return True

        with ThreadPoolExecutor(max_workers=2) as ex:
            # 현금영수증은 사업자등록증이 필요 없다(개인 고객이 대부분, 2026-11-05)
            fut_lic = ex.submit(_check_license) if doc != 'cash' else None
            fut_vat = ex.submit(_check_vat_filled)
            lic_ok = fut_lic.result() if fut_lic else True
            vat_ok = fut_vat.result()

        if not lic_ok:
            error_lines.append(
                "• :page_facing_up: *사업자등록증 미첨부* — 공사 확정 카드 스레드에 "
                "사업자등록증(이미지·PDF)을 먼저 첨부해주세요."
            )
        if not vat_ok:
            error_lines.append(
                "• :heavy_dollar_sign: *부가세 미지정* — 관리 사이트에서 프로젝트를 "
                "편집해 부가세(별도/없음)를 지정해주세요."
            )

    if error_lines:
        _notify_invoice_submit_error(client, channel_id, user_id, code, error_lines)
        # 반려 시 lock 해제 — 매니저가 재제출 시 같은 view.id 로 오지 않지만 안전 차원
        if _view_id:
            try:
                from dashboard.utils.redis_client import get_redis_client
                get_redis_client().redis.delete(f'invoice_submit_lock:{_view_id}')
            except Exception:
                pass
        return

    _process_invoice_submission(client, body, view)


def _invoice_submit_amount_check(view, timeout=1.5) -> str:
    """계산서 모달 제출 직전 금액 점검 — 경고 문구(첫 제출) 또는 ''(통과).

    같은 view·금액·VAT 로 경고를 이미 보여줬으면 통과(재제출=확인). 하드 타임아웃 초과·오류는
    무경고 통과 — 모달 3초 ack 예산 보호.
    """
    try:
        meta = json.loads(view.get("private_metadata") or "{}")
        values = _invoice_view_values(view)
        amt = ''.join(ch for ch in str((values.get('amt') or {}).get('value') or '') if ch.isdigit())
        vat = ((values.get('vat') or {}).get('selected_option') or {}).get('value') or 'sep'
        if meta.get('doc') == 'cash':
            vat = 'incl'   # 현금영수증 금액은 합계(VAT 포함)
        has_rep = bool((values.get('replace') or {}).get('selected_options') or [])
        stage = ((values.get('stages') or {}).get('selected_option') or {}).get('value') or None
        code = _cur_code(meta.get("code", "-")) or '-'
    except Exception:
        return ''
    if not amt:
        return ''
    key = f"invoice_amt_warned:{view.get('id', '')}:{amt}:{vat}"
    try:
        from dashboard.utils.redis_client import get_redis_client
        _r = get_redis_client().redis
        if _r.get(key):
            return ''
    except Exception:
        return ''   # 재제출(확인)을 기억 못 하면 경고가 매번 떠 막히므로 점검 생략
    box = {}

    def _run():
        try:
            box['w'] = _invoice_amount_warning(code, amt, vat, has_replace=has_rep, stage=stage)
        except Exception:
            box['w'] = ''
    th = threading.Thread(target=_run, daemon=True)
    th.start()
    th.join(timeout)
    warn = box.get('w') or ''
    if warn:
        try:
            _r.set(key, '1', ex=900)
        except Exception:
            return ''
        logger.info(f"[SLACK/계산서] 금액 점검 경고 ({code} {amt} {vat}): {warn}")
    return warn


def _process_invoice_submission(client, body, view) -> None:
    """슬랙 모달 제출 → 파싱 후 post_invoice_request() 로 위임.

    (2026-07-24) 세금계산서 요청 카드는 #계산서_관리 로 분리 발송.
    (2026-09-01) 카드 발송·첨부 로직을 post_invoice_request() 코어로 분리 —
    PM 대시보드(invoice_mgmt 블루프린트)에서도 동일 코어 재사용. 이 함수는 슬랙 view
    파싱만 담당. dedup 은 _process_invoice_submit_bg 진입부에서 이미 확인했으므로 여기선 skip.
    """
    metadata = json.loads(view.get("private_metadata") or "{}")
    code = _cur_code(metadata.get("code", "-")) or '-'

    # 나눠 내는 공사 창은 블록 이름에 칸 접미사('__c' 등)가 붙고 단계 선택 액션 이름이 달라 공용 해석기로 읽는다
    values = _invoice_view_values(view)

    def _get(block_id):
        return (values.get(block_id) or {}).get('value', '') or ''

    biz = _get('biz').strip() or '-'
    addr = _get('addr').strip() or '-'
    amt_raw = _get('amt').strip()
    amt_digits = ''.join(ch for ch in amt_raw if ch.isdigit())
    email = _get('email').strip() or '-'
    memo = _get('memo').strip()

    # VAT radio_buttons state — 2026-07-16 라디오 필드 재도입 (매니저 오클릭 방지)
    _vat_state = (values.get('vat') or {}).get('selected_option') or {}
    vat_val = _vat_state.get('value', 'sep') or 'sep'
    doc = metadata.get('doc') or 'tax'
    crno = ''
    if doc == 'cash':   # 현금영수증 — 합계 금액·발급 번호, 이메일 없음 (2026-11-05)
        vat_val = 'incl'
        email = '-'
        crno = _get('crno').strip()

    # 계산서 발행 단계 단일 선택(누적) — 첨부 완료 시 시트 '발행' 자동기록용 (2026-09-07)
    _stage_state = (values.get('stages') or {}).get('selected_option') or {}
    stages = _stage_state.get('value', '') or ''

    # 수정발행 — 대체할 기존 계산서(체크박스 인덱스 → 모달 열 때 스냅샷) (2026-10-01)
    replace = []
    _active_snap = metadata.get('active') or []
    for _o in ((values.get('replace') or {}).get('selected_options') or []):
        try:
            _d, _s, _a, _b = _active_snap[int(_o.get('value'))]
            replace.append({'date': _d, 'stage': _s, 'amt': int(_a), 'biz': _b})
        except Exception:
            continue

    user_id = body.get("user", {}).get("id", "")
    initial = _slack_user_to_initial(client, user_id) or '-'

    post_invoice_request(
        code=code, biz=biz, addr=addr, amt_digits=amt_digits, vat_val=vat_val,
        email=email, memo=memo, requester_initial=initial, stages=stages,
        dedup_check=False, fallback_client=client, replace=replace, doc=doc, crno=crno,
    )


def _post_partner_info_reply(client, channel, ts, code, biz, req_email='', info=None) -> None:
    """등록증 파일이 없는 계산서 요청(거래처 탭에만 정보) — 등록증 대신 **거래처 탭 정보**를
    스레드 댓글로 첨부 (2026-09-02, 담당자가 한 채널에서 홈택스 발행하도록 배려).

    이메일: 요청 입력값 우선(모달이 거래처 탭 이메일 프리필), 없으면 거래처 탭 이메일.
    info: 이미 찾은 거래처 정보(부담자 사업자번호로 찾은 경우) — 없으면 사업자명으로 찾음.
    """
    if not info:
        try:
            from dashboard.services.partner_status_sync import get_partner_info
            info = get_partner_info(biz) or {}
        except Exception:
            info = {}

    def _v(x):
        x = (str(x or '')).strip()
        return x if x else '-'

    email = (req_email or '').strip()
    if not email or email == '-':
        email = (info.get('email') or '').strip()
    lines = [
        f'📋 *저장된 사업자등록증이 없어 거래처 탭 정보로 대신해요.*  `{code}`',
        f'• 등록번호 : {_v(info.get("bno"))}',
        f'• 상호명 : {_v(info.get("name") or biz)}',
        f'• 대표자명 : {_v(info.get("ceo"))}',
        f'• 사업장소재지 : {_v(info.get("addr"))}',
        f'• 업태 : {_v(info.get("biz_type"))}',
        f'• 종목 : {_v(info.get("biz_item"))}',
        f'• 이메일 : {_v(email)}',
    ]
    try:
        client.chat_postMessage(
            channel=channel, thread_ts=ts, text='\n'.join(lines),
            unfurl_links=False, unfurl_media=False,
        )
        logger.info(f'[SLACK/계산서] 거래처 탭 정보 댓글(등록증 대체): {code}')
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 거래처 정보 댓글 실패 ({code}): {exc}')


def _payer_partner_info(biz, payer=None):
    """부담자의 거래처 탭 정보 — 요청 사업자명으로, 없으면 부담자 칸 사업자번호로 (2026-10-23 G4158:
    칸에는 '민선홍(서울아산가정의학)', 거래처 탭에는 '서울아산가정의학과의원'으로 적혀 이름으로는 못 찾음)."""
    try:
        from dashboard.services.partner_status_sync import get_partner_info, get_partner_info_by_bno
        return get_partner_info(biz) or (get_partner_info_by_bno((payer or {}).get('biz_no') or '') if payer else None)
    except Exception:
        return None


def _split_payer_license(code, biz):
    """나눠 내는 공사의 계산서 요청 → 그 부담자 사업자등록증 고르기 (2026-10-19 오남프라자).

    프로젝트 등록증(canonical)은 한 사람 것뿐이라, 다른 부담자 계산서에 그대로 붙이면 엉뚱한
    등록증이 간다(303·506호는 경영지원이 '_1' 파일로 따로 붙였음).
    다른 부담자 등록증은 find_payer_license 가 공사 폴더 전체(백업 _N 포함)·상호 색인에서
    OCR 상호로 찾는다 (2026-10-22 G4159 — 임차인·임대인 순으로 올려 임차인 것이 _1 로 밀림).
    Returns None → 기존 동작(프로젝트 등록증) / ('use', lic) → 이 파일 첨부 /
            ('skip', 부담자) → 첨부 안 함(그 부담자 등록증을 못 찾음 — 엉뚱한 첨부 방지).
            부담자 dict 는 거래처 탭을 사업자번호로 찾는 데 쓴다.
    """
    try:
        from dashboard.services.payer_split import stage_payers, payer_for_biz
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
        payers = stage_payers(rec) if rec else {}
        if not payers:
            return None
        p = payer_for_biz(payers, biz)
        if not p:
            return None            # 부담자와 무관한 사업자명 → 기존 동작
        from dashboard.services import business_license_handler as blh
        one = {'_': p}
        own = blh._own_canonical(code)
        if own:
            fb = blh._file_biz(own[0])
            if fb and payer_for_biz(one, fb):
                return None        # 프로젝트 등록증이 이 부담자 것
            pb = blh._project_norm_biz(code)
            if not fb and pb and payer_for_biz(one, pb):
                return None        # OCR 미상이지만 프로젝트 사업자명이 이 부담자
        lic = blh.find_payer_license(code, p)
        if lic:
            ext = lic['file_name'].rsplit('.', 1)[-1]
            # 다른 호실·백업 파일명 대신 이 공사·부담자 이름으로 (스레드에서 헷갈리지 않게)
            return ('use', dict(lic, file_name=f"{code} {blh.LICENSE_BASENAME}_{p['name']}.{ext}"))
        return ('skip', p)
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] 부담자 등록증 선택 실패(기존 동작) ({code}): {exc}")
        return None


def _invoice_request_tax_parts(code, stage, amt_digits, vat_val, with_close=False, replace=None):
    """요청 카드용 (공급가액, 세액, 합계) — 그 사람(나눠 내는 공사면 그 칸)·그 공사의 아직 안 끊은 받을 돈에
    끝자리를 맞춘다(payer_split.invoice_tax_parts). 부가세 없는 공사·'현금 · 부가세 없음' 사람은 None(세액 없음).
    공사를 못 찾으면 None — 부가세 여부를 모르니 세액을 붙이지 않는다(카드는 그대로 나감 — 표시용).
    with_close=True 면 (parts, closes) — closes = 합계가 아직 안 끊은 받을 돈과 딱 맞음(발행 메모에 그 합계를 써도 됨).
    replace: 이번 요청이 대체(수정발행)할 장 — 그 금액은 아직 안 끊은 돈으로 되돌려 센다(나눠 내는 공사는 그 칸 장만)."""
    from dashboard.services.payer_split import invoice_tax_parts, stage_payers
    none = (None, False) if with_close else None
    rec, left = None, 0
    try:
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 세액 계산용 공사 조회 실패 ({code}) — 세액 줄 없이 보냄: {exc}')
        return none
    if rec is None:
        logger.warning(f'[SLACK/계산서] 세액 계산용 공사를 못 찾음 ({code}) — 세액 줄 없이 보냄')
        return none
    if _bill_to_num(rec.get('총액 2')) <= _bill_to_num(rec.get('총액 1')) and vat_val != 'incl':
        return none    # 부가세 없는 공사 — 세액 없음
    payer = stage_payers(rec).get(stage) if stage else None
    if payer and payer.get('vat_free'):
        return none
    try:
        iss = _project_issued_invoice(code, stage=stage) if payer else _project_issued_invoice(code)
        if iss and not iss.get('uncertain'):
            left = int(iss.get('total2') or 0) - int(iss.get('issued_gross') or 0)
        elif not iss:
            left = int(payer['amount']) if payer else int(_bill_to_num(rec.get('총액 2')))
        if iss and not iss.get('uncertain'):
            left += sum(int(_bill_to_num(r.get('amt'))) for r in (replace or [])
                        if isinstance(r, dict) and (not payer or r.get('stage') == stage))
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 세액 계산용 발행 요약 실패 ({code}) — 끝자리 보정 없이: {exc}')
    parts = invoice_tax_parts(amt_digits, vat_val, max(0, left))
    if parts[0] <= 0:
        return none
    return (parts, left > 0 and parts[2] == left) if with_close else parts


def _process_invoice_thread_upload(client, channel, thread_ts, event, meta) -> None:
    """계산서 요청 카드 스레드에 사무실 직원이 파일을 올렸을 때 — 등록증 저장 / 부담자 몫 대조 /
    카드 완료 → 시트 '발행' 기록 → 계산서 읽기. handle_invoice_thread_message 의 백그라운드 본문(시험용으로 분리)."""
    # 사업자등록증만 올라왔으면 발행 완료로 바꾸지 않고 등록증으로 저장 (2026-10-22 G4159)
    #   현금영수증 카드는 건너뛴다 — 등록증을 받는 흐름이 아니고 영수증 사진을 OCR 로 볼 이유도 없다(11-05 점검)
    if meta.get('doc') != 'cash' and _save_license_from_invoice_thread(client, channel, thread_ts, event, meta):
        return
    # 나눠 내는 공사: 카드의 단계·금액이 그 칸 부담자 몫과 어긋나면(나누기 전 옛 카드 등) 카드 완료·
    #   시트 기록·계산서 읽기(부담자 칸 채움·자금 이동 정리)를 모두 멈추고 스레드에 안내 (2026-12-05 R4227-JK).
    #   대조 자체가 실패하면 기존대로 기록 — 일시 오류로 진짜 발행 기록이 빠지는 쪽이 더 나쁨.
    #   계산서 파일(이미지·PDF)이 없는 첨부, 이미 기록한 카드에 또 올린 파일은 대조하지 않음
    #   (방금 기록한 이 카드 장이 '이미 발행'에 잡혀 맞는 카드가 어긋남으로 보이는 것 방지 — 기존 흐름이 처리).
    _mis = None
    try:
        if _invoice_upload_has_doc(event) and not _invoice_card_recorded(f'{channel}:{thread_ts}'):
            _mis = _invoice_payer_mismatch(meta)
    except Exception as _mexc:
        _mis = None
        logger.error(f"[SLACK/계산서] 부담자 몫 대조 실패 — 기존대로 기록, 부담자 칸 확인 필요 ({meta.get('code')}): "
                     f"{_mexc}", exc_info=True, extra={'force_alert': True})
    if _mis:
        _notify_invoice_payer_mismatch(client, channel, thread_ts, meta, _mis)
        return
    done = _auto_complete_invoice_card(client, channel, thread_ts, event, meta)
    # 첨부 완료 → 시트 해당 단계 계산서='발행' 자동기록 (⚠️ 미발행 자동 해소)
    # 요청 금액(meta['amt'])==총액2면 나머지 단계 '-'(전체발행 covered) 처리
    if done:
        _miss = _mark_invoice_issued_in_sheet(
            meta.get('code'), meta.get('stages'), meta.get('amt'),
            vat_val=meta.get('vat', 'sep'), biz=meta.get('biz', ''),
            card_key=f'{channel}:{thread_ts}', replace=meta.get('replace') or [],
            doc=meta.get('doc') or 'tax', gross_hint=meta.get('gross') or 0)
        if _miss in ('no_row', 'no_config'):
            _notify_invoice_sheet_miss(client, channel, thread_ts, meta, _miss)
        # 발행한 계산서 읽기 — 같은 법인 발행이면 자금 이동 요청 정리, 공급받는자는 거래처 탭에
        #   (현금영수증은 세금계산서 OCR 대상이 아님)
        if meta.get('doc') != 'cash':
            _learn_if_checker_upload(client, event, meta)


def _notify_invoice_sheet_miss(client, channel, thread_ts, meta, why) -> bool:
    """카드는 '발행 완료'인데 시트 계산서 칸에 못 적었을 때 그 스레드에 한 줄(카드마다 한 번, 12-05).
    why: 'no_row'(시트에서 공사 행 못 찾음) / 'no_config'(시트 설정 없음). 관리자 알림은 기록 함수가 이미 보냄."""
    code = str(meta.get('code') or '').strip()
    if why == 'no_row':
        text = (f"카드는 발행 완료로 바꿨지만 시트에서 이 공사({code})를 찾지 못해 계산서 칸에 기록하지 못했어요. "
                "프로젝트 코드를 확인해 주세요.")
    else:
        text = "카드는 발행 완료로 바꿨지만 시트 설정을 찾지 못해 계산서 칸에 기록하지 못했어요. 관리자에게 알렸어요."
    key = f'invoice_sheet_miss:{channel}:{thread_ts}'
    rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(key, '1', nx=True, ex=60 * 60 * 24 * 30):
            return False
    except Exception as exc:
        rc = None
        logger.warning(f"[SLACK/계산서] 시트 미기록 안내 중복 확인 실패 — 그대로 남김 ({code}): {exc}")
    try:
        client.chat_postMessage(channel=channel, thread_ts=thread_ts, text=text)
        return True
    except Exception as exc:
        logger.error(f"[SLACK/계산서] 시트 미기록 안내 댓글 실패 ({code} {thread_ts}): {exc}",
                     extra={'force_alert': True})
        if rc is not None:
            try:
                rc.delete(key)
            except Exception:
                pass
        return False


def _invoice_upload_has_doc(event) -> bool:
    """첨부에 계산서 파일(이미지·PDF)이 있나 — _auto_complete_invoice_card 와 같은 기준."""
    return any((f.get('mimetype') or '').startswith('image/') or f.get('mimetype') == 'application/pdf'
               for f in (event.get('files') or []))


def _invoice_card_recorded(card_key) -> bool:
    """이 요청 카드의 발행 메모 줄을 이미 적었나(_mark_invoice_issued_in_sheet 의 invoice_memo_card 표시).
    Redis 를 못 읽으면 False — 대조를 한다(어긋난 카드를 기록하는 것보다 안내가 남는 쪽)."""
    try:
        from dashboard.utils.redis_client import get_redis_client
        return bool(get_redis_client().redis.exists(f'invoice_memo_card:{card_key}'))
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 카드 기록 여부 확인 실패 — 부담자 몫 대조는 함 ({card_key}): {exc}')
        return False


def _invoice_payer_mismatch(meta):
    """계산서 스레드 첨부로 자동 기록하기 전 — 요청 카드가 그 칸 부담자 몫과 맞는지 대조 (2026-12-05 R4227-JK).

    나누기 전 전체 금액으로 만든 옛 카드에 파일이 붙으면 그 금액·사업자명이 부담자 칸에 '발행'으로 적혀
    다른 사람 몫까지 발행된 것처럼 보이고 미발행 알림이 사라졌다.
    대조 대상 아님 → None: 현금영수증, 수정발행(replace), 단계·금액 없는 옛 카드, 공사를 못 찾음, 부담자 없는 공사.
    맞음 → None. 어긋남 → {'code','stage','payer'(없으면 None),'req'(요청 합계),'fit'(payer_invoice_fit)}.
    예외는 호출부가 받는다(기존대로 기록 + WARNING)."""
    from dashboard.services.payer_split import (
        invoice_tax_parts, payer_invoice_fit, stage_payers, vat_flag)
    if (meta.get('doc') or 'tax') == 'cash' or meta.get('replace'):
        return None
    code = str(meta.get('code') or '').strip()
    if not code or code == '-':
        return None
    picked = {x.strip() for x in str(meta.get('stages') or '').split(',')}
    sel = [s for s in _BILL_STAGES if s in picked]
    amt = int(_bill_to_num(meta.get('amt')))
    if not sel or amt <= 0:
        return None
    stage = sel[-1]   # _mark_invoice_issued_in_sheet 와 같은 귀속 단계
    from dashboard.services.project_service import get_project_records
    recs = get_project_records() or []
    if not recs:
        # 공사 목록 자체를 못 불러옴(빈 캐시) — 나눠 내는 공사인지 모른 채 기존대로 기록되니 알림까지
        logger.error(f'[SLACK/계산서] 부담자 몫 대조 — 공사 목록이 비어 대조 없이 기록, 부담자 칸 확인 필요 ({code})',
                     extra={'force_alert': True})
        return None
    rec = next((r for r in recs if str(r.get('프로젝트 코드') or '').strip() == code), None)
    if rec is None:
        logger.info(f'[SLACK/계산서] 부담자 몫 대조 — 공사를 못 찾음, 대조 없이 진행 ({code})')
        return None
    payers = stage_payers(rec)
    if not payers:
        return None
    payer = payers.get(stage)
    vat = meta.get('vat') or 'sep'
    hint = int(_bill_to_num(meta.get('gross')))
    issued = 0
    issued_unknown = False
    if payer:
        # 나눠 내는 공사의 발행 요약은 늘 dict — None·uncertain 은 '못 읽음'(0원 발행과 다름, 12-05)
        iss = _project_issued_invoice(code, stage=stage)
        if iss and not iss.get('uncertain'):
            issued = int(iss.get('issued_gross') or 0)
        else:
            issued_unknown = True
    left = max(0, int(payer['amount']) - issued) if payer else 0
    # 요청 합계(VAT 포함) — 카드에 적은 합계가 있으면 그것, 없으면 요청 때와 같은 규칙으로
    if vat == 'incl':
        req = amt
    elif hint > amt:
        req = hint
    elif not vat_flag(rec) or (payer and payer.get('vat_free')):
        req = amt
    else:
        req = invoice_tax_parts(amt, 'sep', left)[2]
    if not payer:
        return {'code': code, 'stage': stage, 'payer': None, 'req': req, 'fit': None}
    fit = payer_invoice_fit(payer, req, issued)
    if fit['ok']:
        if issued_unknown:
            # 몫 전액 이하라 기록은 하되(일시 오류로 진짜 발행이 빠지지 않게), 남은 몫과는 못 견줬음을 알림
            logger.error(f"[SLACK/계산서] 이미 발행한 금액을 못 읽어 부담자 몫 대조를 다 하지 못함 — 몫 이하라 기록, "
                         f"{stage} 칸 발행 내역 확인 필요 ({code} 요청 {req:,} / 몫 {fit['amount']:,})",
                         extra={'force_alert': True})
        return None
    return {'code': code, 'stage': stage, 'payer': payer, 'req': req, 'fit': fit}


def _invoice_payer_mismatch_text(mis) -> str:
    """부담자 몫과 다른 요청 카드에 파일이 붙었을 때 스레드 안내 문구(합니다체, 사람 이름은 그냥 글자)."""
    stage, req, payer, fit = mis['stage'], int(mis['req']), mis.get('payer'), mis.get('fit')
    if payer:
        why = (f"요청 금액(합계) {req:,}원이 {stage} 칸 부담자({payer.get('name') or '-'}) "
               f"몫 {fit['amount']:,}원과 맞지 않아요.")
        if fit['issued'] > 0:
            why += f" 이미 {fit['issued']:,}원을 발행해 남은 몫은 {fit['left']:,}원이에요."
    else:
        why = f"나눠 내는 공사인데 {stage} 칸에는 부담자가 없어요(요청 금액(합계) {req:,}원)."
    return ("시트에 자동으로 기록하지 않았어요. " + why + "\n"
            "요청 카드도 완료로 바꾸지 않았어요. 부담자를 골라 계산서 요청을 다시 보내고, "
            "새 카드에 파일을 올려 주세요. 금액이 맞다면 부담자 설정을 먼저 확인해 주세요.")


def _notify_invoice_payer_mismatch(client, channel, thread_ts, meta, mis) -> bool:
    """어긋난 요청 카드 스레드에 안내 댓글 한 번(재첨부·재시도에도 한 번 — Redis 30일 표시).
    Returns 댓글을 실제로 남겼는지."""
    code, stage = mis['code'], mis['stage']
    fit = mis.get('fit') or {}
    logger.warning(f"[SLACK/계산서] 부담자 몫과 다른 요청 카드에 첨부 — 카드 완료·시트 기록 안 함 "
                   f"({code} {stage} 요청 {int(mis['req']):,} / 몫 {int(fit.get('amount') or 0):,} "
                   f"/ 이미 발행 {int(fit.get('issued') or 0):,})")
    key = f'invoice_payer_mismatch:{channel}:{thread_ts}'
    rc = None
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        if not rc.set(key, '1', nx=True, ex=60 * 60 * 24 * 30):
            logger.info(f"[SLACK/계산서] 부담자 몫 안내 이미 남김 — 다시 안 씀 ({code} {thread_ts})")
            return False
    except Exception as exc:
        # 중복 막기를 못 해도 안내는 남김 — 겹친 댓글이 조용히 빠진 안내보다 낫다
        rc = None
        logger.warning(f"[SLACK/계산서] 부담자 몫 안내 중복 확인 실패 — 그대로 남김 ({code}): {exc}")
    try:
        client.chat_postMessage(channel=channel, thread_ts=thread_ts, text=_invoice_payer_mismatch_text(mis))
        return True
    except Exception as exc:
        logger.error(f"[SLACK/계산서] 부담자 몫 안내 댓글 실패 — 카드 완료·시트 기록 안 된 채 안내 없음, "
                     f"스레드 확인 필요 ({code} {stage} {thread_ts}): {exc}", extra={'force_alert': True})
        if rc is not None:
            try:
                rc.delete(key)   # 다음 첨부 때 다시 남길 수 있게
            except Exception:
                pass
        return False


def _invoice_tax_line(parts) -> str:
    """'      ↳ 공급가액 9,090,909원 · 세액 909,091원 · 합계 10,000,000원' (10% 절사와 다르면 홈택스 안내 덧붙임)."""
    supply, tax, total = parts
    line = f"      ↳ 공급가액 {supply:,}원 · 세액 {tax:,}원 · 합계 {total:,}원"
    if tax != supply // 10:
        line += f" (홈택스 세액 칸을 {tax:,}원으로 맞춰 주세요)"
    return line


def _vat_incl_to_supply(amt_digits, vat_val):
    """'VAT 포함' 금액이 1.1로 딱 나누어떨어지면 (합계, 공급가), 아니면 None (2026-11-09)."""
    if (vat_val or 'sep') != 'incl':
        return None
    try:
        gross = int(''.join(ch for ch in str(amt_digits or '') if ch.isdigit()) or 0)
    except (TypeError, ValueError):
        return None
    if gross <= 0 or (gross * 10) % 11:
        return None
    return gross, gross * 10 // 11


def post_invoice_request(code, biz, addr, amt_digits, vat_val, email, memo,
                         requester_initial='-', *, stages='', dedup_check=True,
                         fallback_client=None, replace=None, doc='tax', crno='') -> dict:
    """세금계산서 발행 요청 카드를 #계산서_관리 채널에 발송 (슬랙·PM 공용 코어, 2026-09-01).

    슬랙 모달(_process_invoice_submission)·PM 엔드포인트(invoice_mgmt) 양쪽에서 호출.
    파싱된 값을 받아: 폐업경고 → 카드 발송 → dedup 마킹 → permalink/Redis metadata →
    첨부 안내 라인 → 사업자등록증 canonical 스레드 자동첨부(3회 retry).

    dedup_check=True 면 진입 시 invoice_request_dedup:{code} 확인 → 90초 내 중복이면 미발송.
    fallback_client: invoice_bot 초기화 실패 시 카드 발송에 쓸 대체 슬랙 client (슬랙 경로용).
    stages: 계산서 발행 단계 CSV(예 '계약금,잔금'). 첨부 완료 시 시트 해당 단계
            계산서 열을 '발행'으로 자동기록하는 데 사용(2026-09-07 루프 닫기).
    replace: 수정발행으로 대체할 기존 계산서 [{date, stage, amt, biz}] (2026-10-01). 카드에
            '🔁 수정발행' 줄로 표시(경영지원이 홈택스 수정세금계산서 처리) + 첨부 완료 시
            계산서_메모에 '취소' 줄 기록.
    Returns: {'ok': bool, 'reason': str, 'ts'?, 'channel'?, 'thread_url'?}
    """
    cash = doc == 'cash'   # 현금영수증(2026-11-05) — 카드 문구·발급 번호, 등록증 첨부 없음, 시트는 '발행' 그대로
    if cash:
        replace, vat_val, email = [], 'incl', '-'
    replace = [r for r in (replace or [])
               if isinstance(r, dict) and r.get('stage') in _BILL_STAGES and _bill_to_num(r.get('amt')) > 0]
    # 단계 정규화 — 계약금/중도금/잔금만 허용, 순서 고정
    stages_list = [s for s in ('계약금', '중도금', '잔금')
                   if s in {x.strip() for x in str(stages or '').split(',')}]
    stages_csv = ','.join(stages_list)
    channel_id = os.getenv('SLACK_INVOICE_REQUEST_CHANNEL_ID', '').strip() \
        or os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip()
    if not channel_id:
        logger.warning('[SLACK/계산서] SLACK_INVOICE_REQUEST_CHANNEL_ID 미설정 — 발송 skip')
        return {'ok': False, 'reason': 'no_channel'}

    code = (code or '-').strip() or '-'
    biz = (biz or '-').strip() or '-'
    addr = (addr or '-').strip() or '-'
    email = (email or '-').strip() or '-'
    memo = (memo or '').strip()
    vat_val = vat_val or 'sep'
    amt_digits = ''.join(ch for ch in str(amt_digits or '') if ch.isdigit())
    # 'VAT 포함'인데 1.1로 딱 나누어떨어지면 공급가 + 'VAT 별도'로 바꿔 올림 (2026-11-09 SB 요청 — 포함 요청
    #   22건 중 7건이 이 경우). 포함 옵션은 공급가가 원 단위로 안 떨어질 때(고객이 부가세 포함 둥근 금액으로
    #   낸 돈)만 필요. 경영지원은 늘 보던 모양으로 받고, 원래 입력은 카드에 한 줄 남김.
    vat_converted = _vat_incl_to_supply(amt_digits, vat_val) if not cash else None
    if vat_converted:
        amt_digits, vat_val = str(vat_converted[1]), 'sep'

    # 코드 중복 방어 (진입 게이트) — PM/슬랙 교차 재요청도 90초 내 skip.
    if dedup_check and code and code != '-':
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_id
            if _get_rc_id().redis.get(_invoice_dedup_key(code, stages, doc)):
                logger.info(f'[SLACK/계산서] 코드 중복 요청 skip (code={code}) — 90초 내 이미 발송')
                return {'ok': False, 'reason': 'dedup'}
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] 코드 dedup 조회 실패 (계속 진행): {exc}')

    # 국세청 조회 기반 폐업/휴업 경고 (거래처 탭 상호 매칭, 2026-07-28).
    # 폐업 번호로 세금계산서 발행하는 사고 방지 — 카드에 경고 라인 삽입 (모달과 공용 helper).
    partner_warn = _partner_status_warn(biz)

    vat_label = 'VAT 별도' if vat_val == 'sep' else 'VAT 포함'
    amt_display = _money_kr(amt_digits)
    if amt_display != '-':
        amt_display = f"{amt_display} ({vat_label})"
    # 공급가액·세액·합계 (2026-12-04 부장님 결정) — 발행 담당이 홈택스 세액 칸을 이 값으로 맞춰 발행하게.
    #   공급가액 + 세액 = 그 사람(공사)의 받을 돈이 되도록 끝자리를 맞춘다(payer_split.invoice_tax_parts).
    tax_parts, tax_closes = None, False
    if not cash and amt_digits:
        try:
            tax_parts, tax_closes = _invoice_request_tax_parts(
                code, stages_list[-1] if stages_list else '', amt_digits, vat_val, with_close=True,
                replace=replace)
        except Exception as _tp_exc:   # 표시용 계산 — 실패해도 요청 카드는 나가야 함
            logger.warning(f'[SLACK/계산서] 세액 줄 계산 실패 ({code}) — 세액 줄 없이 보냄: {_tp_exc}')
            tax_parts, tax_closes = None, False

    now_str = datetime.now().strftime('%m.%d %H:%M')
    initial = requester_initial or '-'
    # 표시용 — 사업자명·주소·이메일·요청사항은 리드·OCR·PM 입력에서 온다. 슬랙 표기 이스케이프(11-14 보안 점검 3차)
    _e = _slack_esc_txt
    biz_d, addr_d, email_d, memo_d = _e(biz), _e(addr), _e(email), _e(memo)

    # 카드 본문
    doc_name = '현금영수증' if cash else '세금계산서'
    lines = [
        f"🔔 *[{doc_name} 발행 요청]*  `{code}`",
    ]
    if partner_warn and not cash:
        lines.append(partner_warn)
    if cash:
        _kind = _cash_receipt_kind(crno)
        lines += [
            "--------------------------------------------",
            f"🧾 이름·상호 : {biz_d}",
            f"📍 현장 주소 : {addr_d}",
            f"💲 금액 : {amt_display}",
            f"🔢 발급 번호 : {_e(crno or '-')}" + (f" ({_kind})" if _kind else ''),
        ]
    else:
        lines += [
            "--------------------------------------------",
            f"🏢 사업자명 : {biz_d}",
            f"📍 현장 주소 : {addr_d}",
            f"💲 금액 : {amt_display}",
            *([f"      ↳ 원 요청 금액: {vat_converted[0]:,}원(VAT 포함) → VAT 별도로 전환"]
              if vat_converted else []),
            *([_invoice_tax_line(tax_parts)] if tax_parts else []),
            f"✉️ 이메일 : {email_d}",
        ]
    if stages_csv:
        lines.append(f"📑 발행 단계 : {stages_list[-1]}")
    for _r in replace:
        lines.append(f"🔁 수정발행 : 기존 계산서 대체 — {_e(_invoice_active_option_text(_r))}")
    if memo:
        lines.append(f"📝 요청사항 : {memo_d}")
    lines.append(f"👤 요청자 : {initial}  {now_str}")
    lines.append("--------------------------------------------")
    text = '⠀\n' + '\n'.join(lines)

    # 카드 발송 — 발행 완료 버튼은 제거 (2026-07-13 UX 개선).
    # 매니저가 스레드에 이미지/PDF 첨부하면 handle_thread_message 가 자동으로
    # 카드 헤더·첨부 상태를 완료 표시로 update. 버튼이 매니저에게 "이미 완료?" 오해를 줌.
    _hint = ("💡 발행한 현금영수증을 이 스레드에 올리면 완료로 바뀌어요" if cash else
             "💡 수정발행 필요 시 [세금계산서 요청] 재클릭 · 이메일만 변경 시 스레드 댓글로 새 이메일 남기기")
    blocks = [
        {"type": "section", "text": {"type": "mrkdwn", "text": text}},
        {"type": "context", "elements": [{"type": "mrkdwn", "text": _hint}]},
    ]

    # 카드 발송은 세금계산서 관리 알림 봇 (invoice_bot) 으로. 없으면 fallback_client.
    if _invoice_slack_app is None:
        _init_invoice_slack_app()
    invoice_client = _invoice_slack_app.client if _invoice_slack_app else fallback_client
    if invoice_client is None:
        logger.warning('[SLACK/계산서] invoice_slack_app·fallback 모두 없음 — 발송 skip')
        return {'ok': False, 'reason': 'no_slack_app'}

    # 봇이 채널에 없으면 자동 가입 시도 (public 채널만 성공, private면 사용자가 초대 필요)
    try:
        invoice_client.conversations_join(channel=channel_id)
    except Exception:
        pass

    resp = invoice_client.chat_postMessage(
        channel=channel_id, text=text, blocks=blocks, unfurl_links=False,
    )
    if not resp.get('ok'):
        logger.warning(f"[SLACK/계산서] 요청 카드 발송 실패: {resp}")
        return {'ok': False, 'reason': 'post_failed'}

    ts = resp.get('ts', '')
    logger.info(
        f"[SLACK/계산서] 요청 카드 발송 완료: {code} ts={ts} → {channel_id}"
    )

    # 코드 중복 방어 마킹 — 발송 성공 시에만 기록. 이후 90초 내 같은 코드 재요청은
    # 위 dedup 게이트에서 skip (서버오류→다시작성 재제출 대응). 검증 실패건은 여기
    # 도달 안 하므로 마킹 안 됨 → 정상 재시도 허용. (2026-08-12)
    if code and code != '-':
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_ds
            _get_rc_ds().redis.set(_invoice_dedup_key(code, stages, doc), ts or '1', ex=90)
        except Exception:
            pass

    # 카드 하단에 '📎 계산서 첨부 (스레드 열기)' 링크 추가 + Redis 에 metadata 저장.
    # 매니저가 스레드에 파일 첨부 시 계산서봇 handler 가 이 metadata 로
    # 카드 자동 완료 update (2026-07-13 자동 완료 전환).
    thread_url = ''
    try:
        perm_resp = invoice_client.chat_getPermalink(channel=channel_id, message_ts=ts)
        if perm_resp.get('ok'):
            base_url = perm_resp.get('permalink', '') or ''
            if base_url:
                sep = '&' if '?' in base_url else '?'
                thread_url = f"{base_url}{sep}thread_ts={ts}&cid={channel_id}"
    except Exception as perm_exc:
        logger.warning(f"[SLACK/계산서] permalink 조회 실패 (링크 생략): {perm_exc}")

    # Redis 저장 (730일) — 스레드 첨부 감지 시 auto-complete 처리용. 30일이던 때는 선발행·등록증 대기로
    #   한 달 넘게 걸린 건의 첨부가 '계산서 스레드 아님'으로 조용히 무시됨(완료·시트 발행 기록 X) —
    #   invoice_thread(730일)와 맞춤 (2026-10-29)
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        _meta = json.dumps({
            'code': code, 'biz': biz, 'amt': amt_digits, 'vat': vat_val,
            'email': email, 'thread_url': thread_url, 'orig_text': text,
            'stages': stages_csv, 'replace': replace, 'doc': doc, 'crno': crno,
            # 이 장의 합계(공급가액+세액) — 발행 뒤 계산서_메모 장 금액을 카드와 같게 적는다(12-04)
            # 발행 메모 합계 — 받을 돈과 딱 맞을 때만(아니면 예전처럼 총액 비율 환산)
            'gross': int(tax_parts[2]) if tax_parts and tax_closes else 0,
        }, ensure_ascii=False)
        from dashboard.utils import durable_kv as _dkv   # DB 사본 — Redis 가 비면 되채움(11-16)
        _dkv.put(f'invoice_card:{channel_id}:{ts}', _meta, 86400 * 730)
        rc.setex(f'invoice_card:{channel_id}:{ts}', 86400 * 730, _meta)
    except Exception as red_exc:
        logger.warning(f"[SLACK/계산서] Redis metadata 저장 실패: {red_exc}")

    # 프로젝트 코드 → 단계별 슬랙 스레드 링크 저장 (PM 수금관리 모드 세금계산서 아이콘 '바로가기'용).
    #   한 프로젝트가 여러 번 발행하면 단계별로 각 카드 링크 보존. TTL 2년(발행 이력 조회).
    if code and code != '-' and thread_url:
        try:
            from dashboard.utils.redis_client import get_redis_client as _get_rc_link
            _rc = _get_rc_link().redis
            _key = f'invoice_thread:{code}'
            _stages = [s.strip() for s in str(stages_csv or '').split(',') if s.strip()] or ['잔금']
            for _st in _stages:
                _rc.hset(_key, _st, thread_url)
            _rc.expire(_key, 86400 * 730)
        except Exception as _lk_exc:
            logger.warning(f"[SLACK/계산서] 코드별 스레드 링크 저장 실패: {_lk_exc}")

    # 카드 update — 첨부 안내 라인 추가
    if thread_url:
        info_block = blocks[0]
        padding_block = blocks[-1]
        attach_link_block = {
            "type": "section",
            "text": {
                "type": "mrkdwn",
                "text": f'📎 {doc_name} : ⬜ 미첨부 <{thread_url}|(첨부하기)>',
            },
        }
        new_blocks = [info_block, attach_link_block, padding_block]
        try:
            invoice_client.chat_update(
                channel=channel_id, ts=ts, text=text, blocks=new_blocks,
            )
        except Exception as upd_exc:
            logger.warning(f"[SLACK/계산서] 첨부 링크 추가 실패 (무시): {upd_exc}")

    # 카드 스레드에 프로젝트 사업자등록증 canonical 파일 자동 첨부.
    # (2026-07-16 UX 개선 — 매니저가 공사확정 채널 왔다갔다 안 하도록 스레드에서 즉시 열람 가능.)
    # (2026-07-24 retry 3회 + 실패 시 안내 reply — SSL 일시 실패로 누락되지 않도록.)
    def _attach_license_to_thread():
        from dashboard.services.business_license_handler import fetch_license_canonical, ensure_license
        backoffs = [0, 2, 5]  # 즉시 → 2초 → 5초 (총 3회)
        last_exc = None
        for attempt, delay in enumerate(backoffs, start=1):
            if delay:
                time.sleep(delay)
            try:
                # 나눠 내는 공사: 요청 사업자(부담자)의 등록증을 따로 고름 — 프로젝트 등록증이 다른
                #   부담자 것이면 붙이지 않는다 (2026-10-19 오남프라자).
                _sp = _split_payer_license(code, biz)
                if _sp and _sp[0] == 'skip':
                    _info = _payer_partner_info(biz, _sp[1])
                    if _info:
                        _post_partner_info_reply(invoice_client, channel_id, ts, code, biz, email, info=_info)
                    else:
                        invoice_client.chat_postMessage(
                            channel=channel_id, thread_ts=ts, unfurl_links=False, unfurl_media=False,
                            text=(f":warning: 나눠 내는 공사라 `{biz}` 부담자의 사업자등록증을 찾지 "
                                  f"못했어요 (`{code}`). 등록증을 이 스레드에 올려 주시면 저장해 두고 "
                                  f"다음 계산서부터 자동으로 붙여요."))
                    logger.info(f"[SLACK/계산서] 부담자 등록증 없음 → 프로젝트 등록증 첨부 생략 ({code}, {biz})")
                    return
                if _sp and _sp[0] == 'use':
                    lic = _sp[1]
                    invoice_client.files_upload_v2(
                        channel=channel_id, thread_ts=ts, file=lic['content'], filename=lic['file_name'],
                        initial_comment=f":page_facing_up: 사업자등록증 — `{code}` · {_slack_esc_txt(biz)}",
                    )
                    logger.info(f"[SLACK/계산서] 부담자 등록증 첨부: {code} {biz} ({lic['file_name']})")
                    return
                # 자기 폴더에 등록증 없으면 같은 사업자명의 기존 등록증을 이 프로젝트로 복사(재사용).
                # (반복 거래처: 각 공사가 물리적으로 등록증 보유 → 이후 fetch_canonical 이 찾음.)
                ensure_license(code)
                lic = fetch_license_canonical(code)
                if not lic:
                    # 등록증 파일이 없음 = 게이트를 '거래처 탭 발행가능(partner)'으로 통과한 건.
                    # 등록증 대신 거래처 탭 정보를 댓글로 첨부 (담당자 홈택스 발행용). 재시도 무의미.
                    logger.info(f"[SLACK/계산서] 등록증 파일 없음 → 거래처 탭 정보 댓글로 대체 ({code})")
                    _post_partner_info_reply(invoice_client, channel_id, ts, code, biz, email)
                    # PM에서 나중에 등록증을 올리면 이 스레드에 재첨부하도록 대기 표시.
                    #   (attach_license_to_pending_invoice_threads 가 업로드 후 순회)
                    try:
                        from dashboard.utils.redis_client import get_redis_client as _grc_pend
                        _rp = _grc_pend().redis
                        _pk = f'invoice_lic_pending:{code}'
                        _rp.sadd(_pk, f'{channel_id}|{ts}')
                        _rp.expire(_pk, 86400 * 730)   # 2년
                    except Exception:
                        pass
                    return
                invoice_client.files_upload_v2(
                    channel=channel_id,
                    thread_ts=ts,
                    file=lic['content'],
                    filename=lic['file_name'],
                    initial_comment=f":page_facing_up: 사업자등록증 — `{code}`",
                )
                logger.info(f"[SLACK/계산서] 사업자등록증 스레드 첨부 완료 (attempt={attempt}): {code} ({lic['file_name']})")
                return
            except Exception as exc:
                last_exc = exc
                logger.warning(f"[SLACK/계산서] 사업자등록증 첨부 시도 {attempt}/3 실패 ({code}): {exc}")

        # 3회 모두 실패 — 스레드에 매니저 안내 reply (수동 첨부 유도)
        logger.error(f"[SLACK/계산서] 사업자등록증 스레드 첨부 최종 실패 ({code}): {last_exc}")
        try:
            invoice_client.chat_postMessage(
                channel=channel_id,
                thread_ts=ts,
                text=(
                    f":warning: 사업자등록증 자동 첨부 실패 (`{code}`) — "
                    f"이 스레드에 파일을 수동으로 첨부해주세요."
                ),
                unfurl_links=False, unfurl_media=False,
            )
        except Exception as notify_exc:
            logger.warning(f"[SLACK/계산서] 실패 안내 reply 발송 실패 ({code}): {notify_exc}")

    if not cash:   # 현금영수증은 등록증·부담자 사업자 정보가 필요 없다
        threading.Thread(target=_attach_license_to_thread, daemon=True).start()
        threading.Thread(target=_fill_payer_from_invoice, args=(code, stages, biz, email), daemon=True).start()
    return {'ok': True, 'reason': 'posted', 'ts': ts, 'channel': channel_id, 'thread_url': thread_url}


def _fill_payer_from_invoice(code, stages, biz, email, bno='', buyer_name='', buyer_ceo=''):
    """나눠 내는 공사 계산서 요청 → 그 칸 부담자의 비어 있는 이메일·사업자번호를 채운다 (2026-10-19).

    한 단계만 요청했고, 요청 사업자가 그 칸 부담자와 같을 때만. 이미 적힌 값은 바꾸지 않는다
    (수정발행 등으로 다른 사업자에 발행하는 경우를 덮지 않게). 사업자번호는 bno(발행된 계산서에서
    읽은 번호, 2026-10-23) → 없으면 거래처 탭에서 찾는다.
    이름: 발행된 계산서 공급받는자(buyer_name)와 번호가 같으면(또는 칸에 번호가 없으면) 부담자 이름을
    '발행 상호(대표자)'로 맞춘다 (2026-10-28 — '기종원(위너스골프)'처럼 적힌 칸을 실제 발행 상호로 통일).
    대표자는 거래처 탭 > 지금 이름의 사람 부분 > 계산서 OCR 순(OCR 이 '기중현'을 '기현'으로 읽은 적 있음).
    저장은 [부담자 설정]과 같은 save_payers — 칸 메모 ◆줄·시트 사업자명도 같이 맞춰짐.
    """
    try:
        st = [s.strip() for s in str(stages or '').split(',') if s.strip()]
        if len(st) != 1:
            return
        from dashboard.services.payer_split import (
            stage_payers, payer_for_biz, format_payer_cell, official_payer_name, save_payers, _EMAIL_RE)
        from dashboard.services.project_service import get_project_records
        rec = next((r for r in (get_project_records() or [])
                    if str(r.get('프로젝트 코드') or '').strip() == code), None)
        payers = stage_payers(rec) if rec else {}
        p = payers.get(st[0])
        if not p or payer_for_biz({st[0]: p}, biz) is None:
            return
        upd = dict(p)
        em = str(email or '').strip()
        if not p.get('email') and em and em != '-' and _EMAIL_RE.match(em):
            upd['email'] = em
        if not p.get('biz_no'):
            if bno:
                upd['biz_no'] = bno
            else:
                try:
                    from dashboard.services.partner_status_sync import get_partner_info
                    upd['biz_no'] = str((get_partner_info(biz) or {}).get('bno') or '')
                except Exception:
                    pass
        _digits = lambda v: re.sub(r'\D', '', str(v or ''))
        if buyer_name and bno and (not p.get('biz_no') or _digits(p['biz_no']) == _digits(bno)):
            ceo = ''
            try:
                from dashboard.services.partner_status_sync import get_partner_info
                ceo = str((get_partner_info(buyer_name) or {}).get('ceo') or '')
            except Exception:
                pass
            nm = official_payer_name(buyer_name, ceo, p['name'])
            if not ceo and nm == buyer_name and buyer_ceo:
                nm = official_payer_name(buyer_name, buyer_ceo, p['name'])
            upd['name'] = nm
        if format_payer_cell(upd) == format_payer_cell(p):
            return
        plan = {s: (upd if s == st[0] else dict(v)) for s, v in payers.items()}
        changed = save_payers(code, plan)
        logger.info(f"[SLACK/계산서] 부담자 정보 보완: {code} {st[0]} → {format_payer_cell(upd)}")
        try:
            from dashboard.services.project_service import update_project_in_cache
            update_project_in_cache(code, changed)
            if '사업자명' in changed:   # 사업자명은 부담자 이름 모음 — 리컨사일러 '시트 직접수정' 댓글 없이
                from dashboard.utils.redis_client import get_redis_client
                get_redis_client().redis.setex(f'project_pm_edit:{code}', 900, '1')
        except Exception:
            pass
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] 부담자 정보 보완 실패(무시) ({code}): {exc}")


def _close_fund_moves_by_invoice(client, channel, thread_ts, meta, inv) -> int:
    """발행한 세금계산서의 공급자 법인 = 돈이 들어온 법인이면 그 단계 자금 이동 요청을 '이동 없이 처리'로
    (2026-10-26 G3982: 하나(글로벌그룹)로 받은 잔금을 글로벌그룹 이름으로 발행 — 옮길 필요가 없었는데 정산
    알림에 '자금 이동 대기'로 계속 나왔음). 닫았으면 계산서 스레드에 한 줄 남김. Returns 닫은 수."""
    from dashboard.services import fund_transfer as ft
    from dashboard.services.itg_accounts import entity_for_bno
    sup = entity_for_bno((inv or {}).get('supplier_bno'))
    code = str(meta.get('code') or '').strip()
    if not sup or not code or code == '-':
        return 0
    ft.record_invoice_issuer(code, meta.get('stages'), sup)    # 입금이 나중에 와도 정산 알림 전에 대조
    with _INTAKE_SHEET_LOCK:
        done = ft.close_by_invoice(code, meta.get('stages'), sup)
    if done and channel and thread_ts:
        items = ', '.join(f"`{r['code']}` {r['stage']} {int(r['amount']):,}원" for r in done)
        try:
            client.chat_postMessage(
                channel=channel, thread_ts=thread_ts, unfurl_links=False, unfurl_media=False,
                text=(f":white_check_mark: {items}은 {ft.ENTITY[sup]} 계좌로 들어온 돈이고 계산서도 "
                      f"{ft.ENTITY[sup]} 이름으로 나가 자금 이동이 필요 없어요. 정산 알림의 '자금 이동 대기'에서 뺐어요."))
        except Exception as exc:
            logger.warning(f"[SLACK/계산서] 자금 이동 정리 안내 실패(기록은 됨) ({code}): {exc}")
    return len(done)


def _learn_if_checker_upload(client, event: dict, meta: dict) -> int:
    """계산서 스레드 첨부 읽기는 올린 사람이 경영지원(정산 승인자)일 때만 — [이동 없이 처리] 버튼과 같은 권한.

    다른 사람이 올린 사진(다른 공사 계산서·만든 사진)으로 자금 이동 요청이 닫히고 거래처 탭·부담자 칸이
    채워지던 문제(2026-11-13 보안 점검 2차 #9). 건너뛰면 요청은 그대로 남아 리마인드·버튼으로 경영지원이 정리.
    카드 발행 완료·시트 '발행' 기록은 이 함수와 무관하게 그대로 진행된다."""
    if event.get('user') in _SETTLEMENT_CHECKER_IDS:
        return _learn_from_issued_invoice(client, event, meta)
    logger.info(f"[SLACK/계산서] 경영지원 아닌 업로드 → 계산서 읽기(자금 이동 정리·거래처 학습) 건너뜀 "
                f"({meta.get('code')}, {event.get('user')})")
    return 0


def _learn_from_issued_invoice(client, event: dict, meta: dict) -> int:
    """발행 완료로 처리된 계산서 스레드 첨부(세금계산서) 읽기 —
    ① 공급자 법인 = 돈이 들어온 법인이면 그 단계 자금 이동 요청 정리(_close_fund_moves_by_invoice, 10-26 G3982)
    ② 공급받는자 → 거래처 탭, 나눠 내는 공사면 그 부담자 칸 사업자번호도 (2026-10-23 G4158 — 홈택스엔 있는데
       거래처 탭(예전 내보내기)엔 없던 서울아산가정의학과의원 때문에 '부담자 등록증을 찾지 못했습니다' 경고).
    홈택스 계산서 양식이 아니거나 못 읽으면 건너뛴다. 실패해도 발행 완료 처리에는 영향 없음.
    Returns 거래처 탭에 반영(추가·채움·이미 같음)한 수."""
    files = [f for f in (event.get('files') or [])
             if (f.get('mimetype') or '').startswith('image/') or f.get('mimetype') == 'application/pdf']
    if not files:
        return 0
    from dashboard.services.business_license_handler import _download_slack_file
    from dashboard.services.invoice_ocr import read_invoice, buyer_ok
    from dashboard.services.partner_status_sync import upsert_partner_from_invoice
    token = (_INVOICE_BOT_TOKEN or getattr(client, 'token', '') or '').strip()
    code = str(meta.get('code') or '').strip()
    n = 0
    for f in files:
        url = f.get('url_private_download') or f.get('url_private')
        if not url:
            continue
        try:
            inv = read_invoice(_download_slack_file(url, token))
            if not inv:
                continue
            try:
                _close_fund_moves_by_invoice(client, event.get('channel'), event.get('thread_ts'), meta, inv)
            except Exception as exc:
                logger.warning(f"[SLACK/계산서] 자금 이동 요청 정리 실패(무시) ({code}): {exc}")
            if not buyer_ok(inv):
                continue
            buyer = inv
            res = upsert_partner_from_invoice(buyer)
        except Exception as exc:
            logger.warning(f"[SLACK/계산서] 세금계산서 공급받는자 읽기 실패(무시) ({code}): {exc}")
            continue
        logger.info(f"[SLACK/계산서] 세금계산서 공급받는자 → 거래처 탭 {res}: {code} {buyer['bno']} {buyer['name']}")
        if res != 'skip':
            n += 1
        if code and code != '-':
            _fill_payer_from_invoice(code, meta.get('stages'), meta.get('biz', ''), buyer.get('email') or '',
                                     bno=buyer['bno'], buyer_name=buyer.get('name') or '',
                                     buyer_ceo=buyer.get('ceo') or '')
    return n


def attach_license_to_pending_invoice_threads(code: str) -> int:
    """PM 등록증 업로드 후, 등록증이 없어 거래처 정보로 대체됐던 계산서 스레드(들)에
    이제 실제 사업자등록증을 재첨부.

    계산서 요청 시점에 등록증 파일이 없으면 _attach_license_to_thread 가 거래처 정보
    댓글로 대체하고 invoice_lic_pending:{code} 세트에 'channel|ts' 를 남긴다. PM에서
    뒤늦게 등록증을 올리면 이 함수가 그 세트를 순회해 실제 등록증을 스레드에 첨부하고
    성공한 항목은 세트에서 제거(멱등). 등록증이 원래 있던 스레드엔 대기표시가 없어
    중복 첨부되지 않는다. Returns: 재첨부한 스레드 수.
    """
    code = (code or '').strip()
    if not code or code == '-':
        return 0
    try:
        from dashboard.utils.redis_client import get_redis_client as _grc
        rc = _grc().redis
    except Exception:
        return 0
    key = f'invoice_lic_pending:{code}'
    try:
        members = rc.smembers(key) or []
    except Exception:
        return 0
    if not members:
        return 0
    from dashboard.services.business_license_handler import (
        ensure_license, fetch_license_canonical,
    )
    try:
        ensure_license(code)
        lic = fetch_license_canonical(code)
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] 대기 스레드 재첨부용 등록증 조회 실패 ({code}): {exc}')
        return 0
    if not lic:
        return 0  # 업로드 직후인데도 파일 없음 — 다음 기회로(세트 유지)
    client = _invoice_client()
    if client is None:
        logger.warning(f'[SLACK/계산서] 계산서봇 client 없음 — 대기 스레드 재첨부 skip ({code})')
        return 0
    attached = 0
    for m in members:
        entry = m.decode() if isinstance(m, bytes) else m
        if '|' not in entry:
            try: rc.srem(key, m)
            except Exception: pass
            continue
        ch, ts = entry.split('|', 1)
        try:
            client.files_upload_v2(
                channel=ch, thread_ts=ts, file=lic['content'],
                filename=lic['file_name'],
                initial_comment=f":page_facing_up: 사업자등록증 — `{code}` (뒤늦게 첨부)",
            )
            try: rc.srem(key, m)
            except Exception: pass
            attached += 1
            logger.info(f'[SLACK/계산서] 대기 계산서 스레드 등록증 재첨부: {code} → {ch}/{ts}')
        except Exception as exc:
            logger.warning(f'[SLACK/계산서] 대기 스레드 재첨부 실패 ({code} {ch}/{ts}): {exc}')
    return attached


def _save_license_from_invoice_thread(client, channel: str, thread_ts: str, event: dict, meta: dict) -> bool:
    """계산서 스레드에 올라온 파일이 전부 사업자등록증이면 → 등록증으로 저장하고 True.

    스레드 첨부는 '발행한 계산서'로 보고 카드를 발행 완료로 바꾸는데, '부담자 등록증을 못
    찾았습니다 — 이 스레드에 올려 주세요' 안내대로 등록증을 올리면 발행 안 된 계산서가 발행
    완료로 기록될 뻔했다 (2026-10-22 G4159). 공사확정 스레드와 같은 판별(제목 '사업자등록증/
    고유번호증')에 계산서 글자(공급가액 등)가 없을 때만 등록증으로 본다. 계산서가 하나라도
    섞였거나 다운로드·판별이 실패하면 False → 기존 동작(발행 완료).
    프로젝트 대표 등록증은 바꾸지 않는다(keep_canonical — 다른 부담자·사업자 것일 수 있음).
    """
    files = [f for f in (event.get('files') or [])
             if (f.get('mimetype') or '').startswith('image/') or f.get('mimetype') == 'application/pdf']
    if not files:
        return False
    try:
        from dashboard.services.business_license_handler import (
            _download_slack_file, _reason_message, save_business_license, split_payer_label)
        from dashboard.services.business_license_ocr import analyze_business_license
    except Exception:
        return False
    token = (_INVOICE_BOT_TOKEN or getattr(client, 'token', '') or '').strip()
    found = []
    for f in files:
        url = f.get('url_private_download') or f.get('url_private')
        if not url:
            return False
        try:
            content = _download_slack_file(url, token)
            an = analyze_business_license(content)
        except Exception as exc:
            logger.warning(f"[SLACK/계산서] 첨부 파일 등록증 판별 실패 → 기존 동작: {exc}")
            return False
        if not an.get('is_license') or an.get('invoice_like'):
            return False
        found.append((f, content, an))

    code = str(meta.get('code') or '').strip()
    lines = []
    for f, content, an in found:
        ocr = (an.get('name') or '').strip()
        res = {'ok': False, 'reason': 'no_project_folder'}
        if code and code != '-':
            try:
                res = save_business_license(code, content, f.get('name') or 'license',
                                            f.get('mimetype') or '', ocr_biz=ocr, keep_canonical=True)
            except Exception as exc:
                logger.warning(f"[SLACK/계산서] 계산서 스레드 등록증 저장 실패 ({code}): {exc}")
                res = {'ok': False, 'reason': ''}
        shown = f" (상호: {ocr})" if ocr else ''
        if res.get('ok') and res.get('dedup'):
            lines.append(f":page_facing_up: 사업자등록증으로 확인했어요{shown}. "
                         f"`{code}` 등록증 폴더에 이미 있는 파일이에요.")
        elif res.get('ok'):
            lines.append(f":page_facing_up: 사업자등록증으로 확인해 `{code}` 등록증 폴더에 저장했어요{shown}.")
        else:
            lines.append(f":page_facing_up: 사업자등록증으로 확인했어요{shown}.")
            lines.append(_reason_message(res['reason']) if res.get('reason') else
                         ':warning: 저장 중 오류가 나서 등록증 폴더에 저장하지 못했어요. '
                         '공사 확정 카드 스레드에 다시 올려 주세요.')
        label = split_payer_label(code, ocr) if (res.get('ok') and ocr) else ''
        if label:
            lines.append(f"*{label}* 부담자의 계산서를 요청하면 다음부터 자동으로 붙어요.")
        logger.info(f"[SLACK/계산서] 계산서 스레드 첨부 = 사업자등록증 → 발행 완료 처리 안 함 "
                    f"({code}, {ocr or '상호 미상'}, {res.get('reason')})")
    lines.append("_계산서 발행 완료는 발행한 계산서를 이 스레드에 올리면 표시돼요._")
    # 등록증 없어 거래처 정보로 대신했던 스레드면, 이제 등록증이 올라왔으니 대기 표시 정리
    try:
        from dashboard.utils.redis_client import get_redis_client
        get_redis_client().redis.srem(f'invoice_lic_pending:{code}', f'{channel}|{thread_ts}')
    except Exception:
        pass
    try:
        client.chat_postMessage(channel=channel, thread_ts=thread_ts, text='\n'.join(lines),
                                unfurl_links=False, unfurl_media=False)
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] 등록증 저장 안내 발송 실패 ({code}): {exc}")
    return True


def _auto_complete_invoice_card(
    client, channel: str, message_ts: str, event: dict, meta: dict,
) -> bool:
    """스레드에 이미지/PDF 첨부 감지 → 카드 자동 완료 update.

    반환: 실제 update 됐는지 여부.
    """
    # 이미지/PDF 필터
    valid_files = []
    for f in (event.get('files') or []):
        mt = f.get('mimetype', '') or ''
        if mt.startswith('image/') or mt == 'application/pdf':
            valid_files.append(f)
    if not valid_files:
        return False

    user_id = event.get('user', '') or ''
    initial = _slack_user_to_initial(client, user_id) or '-'
    now_str = datetime.now().strftime('%m.%d %H:%M')

    orig_text = meta.get('orig_text', '') or ''
    thread_url = meta.get('thread_url', '') or ''

    # 헤더 : 🔔 요청 → ✅ 완료 (현금영수증 카드도, 2026-11-05)
    doc_name = '현금영수증' if meta.get('doc') == 'cash' else '세금계산서'
    updated_text = orig_text.replace(
        f'🔔 *[{doc_name} 발행 요청]*',
        f'✅ *[{doc_name} 발행 완료]*',
        1,
    )
    # 완료 처리 라인 추가 (마지막 구분선 앞)
    _SEP = '--------------------------------------------'
    completed_line = f'✅ 처리자 : {initial}  {now_str}'
    parts = updated_text.rsplit(_SEP, 1)
    if len(parts) == 2:
        updated_text = parts[0].rstrip() + '\n' + completed_line + '\n' + _SEP + parts[1]
    else:
        updated_text += '\n' + completed_line

    # 첨부 상태 : ⬜ 미첨부 → ✅ 첨부됨 / (첨부하기) → (확인하기)
    if thread_url:
        attach_text = f'📎 {doc_name} : ✅ 첨부됨 <{thread_url}|(확인하기)>'
    else:
        attach_text = f'📎 {doc_name} : ✅ 첨부됨'
    attach_block = {'type': 'section', 'text': {'type': 'mrkdwn', 'text': attach_text}}

    new_blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': updated_text}},
        attach_block,
    ]

    # 2026-07-16: 첨부된 이미지 첫 파일을 카드에 image block 으로 embed (매니저 UX 요청).
    # PDF 는 image block 미지원 (skip). 이미지만 대상. files.sharedPublicURL 호출로
    # 파일을 public 화 → url_private + ?pub_secret=... 로 image_url 조합.
    _preview_file = next((f for f in valid_files if (f.get('mimetype') or '').startswith('image/')), None)
    if _preview_file:
        try:
            _fid = _preview_file.get('id')
            _perm_pub = _preview_file.get('permalink_public') or ''
            if not _perm_pub:
                # 아직 공개 안 됨 → sharedPublicURL 호출 (files:write scope 필요)
                _shared = client.files_sharedPublicURL(file=_fid)
                _file_info = (_shared.get('file') or {}) if _shared else {}
                _perm_pub = _file_info.get('permalink_public') or ''
                _url_private = _file_info.get('url_private') or _preview_file.get('url_private') or ''
            else:
                _url_private = _preview_file.get('url_private') or ''
            if _perm_pub and _url_private:
                _pub_secret = _perm_pub.rsplit('-', 1)[-1]
                _image_url = f'{_url_private}?pub_secret={_pub_secret}'
                new_blocks.append({
                    'type': 'image',
                    'image_url': _image_url,
                    'alt_text': f'{doc_name} 미리보기',
                })
        except Exception as _prev_exc:
            logger.warning(f"[SLACK/계산서] 미리보기 image block 추가 실패 (계속 진행): {_prev_exc}")

    new_blocks.append(
        {'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]},
    )

    try:
        client.chat_update(
            channel=channel, ts=message_ts,
            text=(f"✅ {doc_name} 발행 완료 · {meta.get('code','')} · "
                  f"{meta.get('biz','')}"),
            blocks=new_blocks,
        )
        logger.info(
            f"[SLACK/계산서] 자동 완료 update: {meta.get('code','')} by {initial}"
        )
        return True
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] 자동 완료 update 실패: {exc}")
        return False


def _process_ecount_sales_done(client, body) -> None:
    """[넣음] → 장부에 적고 그 줄을 '넣음' 표시로. 정산 승인자만, 같은 전표는 한 번만 (2026-10-30)."""
    from dashboard.services import ecount_sales as ecs
    user_id = (body.get('user') or {}).get('id', '')
    channel = (body.get('channel') or {}).get('id', '')
    msg = body.get('message') or {}
    if user_id not in _SETTLEMENT_CHECKER_IDS:
        client.chat_postEphemeral(channel=channel, user=user_id,
                                  text='이카운트 매출전표 기록은 경영지원 승인자만 할 수 있어요.')
        return
    action = (body.get('actions') or [{}])[0]
    try:
        v = json.loads(action.get('value') or '{}')
    except ValueError:
        return
    who = _slack_user_to_initial(client, user_id) or user_id
    added = ecs.record_entry(v['c'], v['s'], v['v'], v.get('kd', ''), v['k'], by=f'slack:{who}')
    if not added:
        client.chat_postEphemeral(channel=channel, user=user_id,
                                  text=f"{v['c']} 은 이미 장부에 적혀 있어요.")
    else:
        logger.info(f"[ECOUNT] [넣음] {v['c']} {v.get('kd')} 공급가 {v['s']:,} 부가세 {v['v']:,} by {who}")
    try:
        client.chat_update(channel=channel, ts=msg.get('ts'), text=msg.get('text') or '이카운트 매출전표',
                           blocks=ecs.mark_done_blocks(msg.get('blocks') or [], v['k'], who, datetime.now()))
    except Exception as exc:
        logger.warning(f"[ECOUNT] 목록 갱신 실패 (장부는 기록됨): {exc}")


def _process_invoice_complete(client, body) -> None:
    """[✅ 발행 완료] 클릭 처리 — 스레드 파일 첨부 검증 + 카드 회색화 + 확인 메시지."""
    channel = body["channel"]["id"]
    message_ts = body["message"]["ts"]
    user_id = body["user"]["id"]

    try:
        payload = json.loads(body["actions"][0].get("value") or "{}")
    except Exception:
        payload = {}
    code = payload.get('code', '-') or '-'
    amt_digits = payload.get('amt', '') or ''
    biz = payload.get('biz', '-') or '-'
    vat_val = payload.get('vat', 'sep') or 'sep'
    vat_label = 'VAT 별도' if vat_val == 'sep' else 'VAT 포함'
    orig_payload_text = payload.get('orig', '') or ''

    # 0) 이미 완료 처리된 카드 재클릭 방지 (2026-07-13 관측 R-TEST-KiKO 중복 표시).
    #    감지: message.text 가 완료 카드 fallback text 로 시작하거나 (신규 구조),
    #    blocks 첫 블록이 context (구 header_context 구조) 이면 skip.
    _msg = body.get('message', {}) or {}
    _msg_text = _msg.get('text', '') or ''
    _blocks = _msg.get('blocks') or []
    _already_done = (
        _msg_text.startswith('✅ 세금계산서 발행 완료')
        or (bool(_blocks) and _blocks[0].get('type') == 'context')
    )
    if _already_done:
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id,
                text=':information_source: 이미 발행 완료 처리된 카드예요.',
            )
        except Exception:
            pass
        logger.info(f"[SLACK/계산서] 중복 클릭 skip ({code}) by {user_id}")
        return

    # 1) 스레드에 첨부 파일 있는지 검증 + 파일 정보 수집 (2026-07-10)
    has_file = False
    attached_files = []  # [{id, name, permalink, mimetype}]
    try:
        replies = client.conversations_replies(
            channel=channel, ts=message_ts, limit=200,
        )
        for m in replies.get('messages', [])[1:]:  # root 제외
            for f in (m.get('files') or []):
                if not f.get('id'):
                    continue
                has_file = True
                attached_files.append({
                    'id': f.get('id') or '',
                    'name': f.get('name') or f.get('title') or '첨부파일',
                    'permalink': f.get('permalink') or '',
                    'mimetype': f.get('mimetype') or '',
                })
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] replies 조회 실패: {exc}")

    if not has_file:
        # 첨부 없음 — ephemeral로 안내 후 skip
        try:
            client.chat_postEphemeral(
                channel=channel, user=user_id,
                text=(
                    ':warning: 세금계산서 이미지/PDF를 먼저 이 스레드에 첨부한 뒤 '
                    '[✅ 발행 완료] 버튼을 눌러주세요.'
                ),
            )
        except Exception:
            pass
        logger.info(f"[SLACK/계산서] 첨부 없음 → 완료 skip ({code}) by {user_id}")
        return

    amt_display = _money_kr(amt_digits)
    biz_display = _slack_esc_txt(biz) if biz and biz != '-' else '(사업자명 미기재)'   # 표시용(11-14)
    initial_for_msg = _slack_user_to_initial(client, user_id) or '-'

    # 원본 요청 카드 텍스트 → context block 으로 감싸 회색 톤 + 폰트 축소.
    # payload.orig 를 우선 사용 (submission 시점 저장) — body.message.blocks 에서
    # 뽑으면 재클릭 시 이미 완료 카드 body_text 가 잡혀 중복 표시됨.
    original_text = orig_payload_text
    if not original_text:
        for b in (body.get('message', {}).get('blocks') or []):
            if b.get('type') == 'section':
                original_text = (b.get('text', {}) or {}).get('text', '') or ''
                break
    if not original_text:
        # fallback — payload 만 가지고 최소 정보 구성
        original_text = (
            f':bell: *[세금계산서 발행 요청]*  `{code}`\n'
            f':office: 사업자명 : {biz_display}\n'
            f':heavy_dollar_sign: 금액 : {amt_display} ({vat_label})'
        )

    # 스레드 permalink — 첨부는 프리뷰 대신 스레드 이동 링크로 (2026-07-13)
    thread_url = ''
    try:
        perm = client.chat_getPermalink(channel=channel, message_ts=message_ts)
        if perm.get('ok'):
            _base = perm.get('permalink', '') or ''
            if _base:
                _sep = '&' if '?' in _base else '?'
                thread_url = f'{_base}{_sep}thread_ts={message_ts}&cid={channel}'
    except Exception as exc:
        logger.warning(f'[SLACK/계산서] permalink 조회 실패 (링크 생략): {exc}')

    if thread_url:
        files_text = (
            f':paperclip: *첨부 파일* : '
            f'{len(attached_files)}개  <{thread_url}|(확인 하기)>'
        )
    else:
        files_text = f':paperclip: *첨부 파일* : {len(attached_files)}개'

    body_text = (
        f':white_check_mark: *세금계산서 발행 완료*  `{code}`\n'
        f'━━━━━━━━━━━━━━━━━━━━\n'
        f':office: *사업자명* : {biz_display}\n'
        f':moneybag: *발행 금액* : *{amt_display}*  ({vat_label})\n'
        f':bust_in_silhouette: *처리자* : {initial_for_msg}\n'
        f'{files_text}'
    )

    # 원본 요청 카드 — 코드 블록 (```...```) 으로 감싸 monospace 회색 박스로
    # 표시 (방문 취소 카드와 동일 스타일, slack_bot.py:4133 참조).
    # mrkdwn 강조(*) 제거 + shortcode → 유니코드 정규화 (코드블록 안에서는 raw 로 보이므로).
    from dashboard.blueprints.slack_helpers import _normalize_shortcodes_to_unicode
    _cleaned = [ln.replace('*', '') for ln in original_text.split('\n')]
    _cleaned = [_normalize_shortcodes_to_unicode(ln) for ln in _cleaned]
    _clean_original = '\n'.join(_cleaned).strip()
    combined_text = (
        f'{body_text}\n\n'
        f'```\n{_clean_original}\n```'
    )

    completed_blocks = [
        {'type': 'section', 'text': {'type': 'mrkdwn', 'text': combined_text}},
        {'type': 'context', 'elements': [{'type': 'mrkdwn',
            'text': '💡 수정발행 필요 시 [세금계산서 요청] 재클릭 · 이메일만 변경 시 스레드 댓글로 새 이메일 남기기'}]},
    ]

    try:
        client.chat_update(
            channel=channel, ts=message_ts,
            text=f"✅ 세금계산서 발행 완료 · {code} · {amt_display} ({vat_label}) · {biz_display}",
            blocks=completed_blocks,
        )
    except Exception as exc:
        logger.warning(f"[SLACK/계산서] chat.update 실패 ({code}): {exc}")

    logger.info(f"[SLACK/계산서] 발행 완료: {code} by {user_id}")


def _recover_stuck_visit_photo_uploads():
    """서버 시작 시, 재시작 등으로 중단된 '사진 저장 중' 배치를 자동 복구 (2026-07-30).

    #방문_일정 최근 히스토리에서 '사진 저장 중… (N/M)' 로 멈춘 봇 메시지를 찾아,
    같은 스레드의 배치 파일 메시지를 멱등(dedup) 재업로드 → 누락분만 올리고 메시지 완료 갱신.
    배치 처리 스레드가 restart 로 죽으면 in-flight 파일이 유실되던 취약점 대응.
    """
    import time as _t
    import urllib.request as _ur
    channel = os.getenv('SLACK_VISIT_CHANNEL', '').strip()
    token = (os.getenv('SLACK_VISIT_BOT_TOKEN', '').strip()
             or os.getenv('SLACK_BOT_TOKEN', '').strip())
    if not channel or not token:
        return
    try:
        from slack_sdk import WebClient
        from dashboard.utils.google_drive import (
            list_folder_filenames, upload_file, find_or_create_folder)
        from dashboard.utils.redis_client import get_redis_client
        client = WebClient(token=token)
        rc = get_redis_client().redis
    except Exception as exc:
        logger.warning(f'[SLACK/방문사진복구] 초기화 실패: {exc}')
        return

    now = _t.time()
    cutoff = now - 2 * 86400          # 최근 2일만
    min_age = now - 180              # 3분 이내(진행 중일 수 있음)는 제외
    stuck = []
    cur = None
    try:
        for _ in range(6):
            resp = client.conversations_history(
                channel=channel, limit=200, **({'cursor': cur} if cur else {}))
            msgs = resp.get('messages', [])
            if not msgs:
                break
            stop = False
            for m in msgs:
                ts = float(m.get('ts', 0) or 0)
                if ts < cutoff:
                    stop = True
                    break
                if ('사진 저장 중' in (m.get('text', '') or '')
                        and m.get('thread_ts') and ts < min_age):
                    stuck.append(m)
            cur = resp.get('response_metadata', {}).get('next_cursor')
            if stop or not cur:
                break
    except Exception as exc:
        logger.warning(f'[SLACK/방문사진복구] history 조회 실패: {exc}')
        return

    if not stuck:
        logger.info('[SLACK/방문사진복구] 중단된 배치 없음')
        return
    logger.info(f'[SLACK/방문사진복구] 중단 의심 {len(stuck)}건 점검')

    for sm in stuck:
        thread_ts, stuck_ts = sm.get('thread_ts'), sm.get('ts')
        try:
            reps = client.conversations_replies(
                channel=channel, ts=thread_ts, limit=100).get('messages', [])
        except Exception:
            continue
        # 배치 = stuck_ts 직전, files 있는 메시지 중 가장 최근
        batch = None
        for rm in reps:
            if rm.get('files') and float(rm['ts']) < float(stuck_ts):
                if batch is None or float(rm['ts']) > float(batch['ts']):
                    batch = rm
        if not batch:
            continue
        files = batch.get('files') or []
        _raw = rc.hgetall(f'visit_thread:{channel}:{thread_ts}') or {}
        info = {(k.decode() if isinstance(k, bytes) else k):
                (v.decode() if isinstance(v, bytes) else v) for k, v in _raw.items()}
        photo_fid = info.get('photo_folder_id', '')
        if not photo_fid:
            logger.warning(f'[SLACK/방문사진복구] {thread_ts} 폴더 매핑 없음 — skip(수동)')
            continue
        target = photo_fid
        caption = (batch.get('text') or '').strip()
        if caption and '\n' not in caption and len(caption) <= 30:
            loc = re.sub(r'[\\/:*?"<>|]', '', caption).strip()
            if loc:
                lf = find_or_create_folder(loc, photo_fid)
                if lf:
                    target = lf['id']
        existing = list_folder_filenames(target)
        recovered = []
        for f in files:
            name = f.get('name') or f.get('title')
            if not name or name in existing:
                continue
            url = f.get('url_private_download') or f.get('url_private')
            if not url:
                continue
            try:
                req = _ur.Request(url, headers={'Authorization': f'Bearer {token}'})
                content = _ur.urlopen(req, timeout=30).read()
                if upload_file(target, name, content, mimetype=f.get('mimetype', 'image/jpeg')):
                    recovered.append(name)
            except Exception as exc:
                logger.warning(f'[SLACK/방문사진복구] 업로드 실패 ({name}): {exc}')
        try:
            _sfx = (f' (서버 재시작으로 중단됐던 {len(recovered)}장 복구)'
                    if recovered else '')
            client.chat_update(
                channel=channel, ts=stuck_ts,
                text=f':white_check_mark: 사진 {len(files)}장을 드라이브에 저장했어요.{_sfx}')
        except Exception:
            pass
        if recovered:
            logger.info(f'[SLACK/방문사진복구] {thread_ts} {len(recovered)}장 복구: {recovered}')


def _clear_stale_failure_note(batch, rc, token):
    """복구 스케줄러가 '모든 파일이 이미 폴더에 있음'을 확인한 경우(응답 read timeout 등으로
    실제론 저장됐는데 실패로 잘못 카운트된 케이스), 카드에 남은 stale ':x: 실패 N장' 표기를
    정리한다. rich 카드 텍스트(경로·폴더ID·안내)는 보존하고 실패 조각만 제거 + 확인 안내 추가.
    (2026-08-27: '실패 1장'인데 실제론 저장돼 있어 매니저가 오해하던 문제)"""
    channel = batch.get('channel'); thread_ts = batch.get('thread_ts')
    if not (channel and thread_ts and token):
        return
    # 최종 카드 ts = 누적 답글 키 우선(멀티 배치 시 배치 reply_ts와 다를 수 있음), 없으면 배치 reply_ts
    reply_ts = ''
    try:
        h = rc.hgetall(f'visit_photo_reply:{channel}:{thread_ts}') or {}
        v = h.get(b'ts') if b'ts' in h else h.get('ts')
        reply_ts = v.decode() if isinstance(v, bytes) else (v or '')
    except Exception:
        pass
    reply_ts = reply_ts or batch.get('reply_ts') or ''
    if not reply_ts:
        return
    try:
        from slack_sdk import WebClient
        client = WebClient(token=token)
        msgs = client.conversations_replies(
            channel=channel, ts=thread_ts, limit=200).get('messages', [])
        target = next((m for m in msgs if m.get('ts') == reply_ts), None)
        if not target:
            return
        text = target.get('text') or ''
        m = re.search(r':x: 실패 (\d+)장', text)
        if not m:
            return  # 정리할 실패 표기 없음
        n = m.group(1)
        nt = text
        nt = re.sub(r' · :x: 실패 \d+장', '', nt)     # 스킵 표기 뒤에 붙은 경우
        nt = re.sub(r':x: 실패 \d+장 · ', '', nt)     # 스킵 표기 앞에 붙은 경우
        nt = re.sub(r'\n:x: 실패 \d+장', '', nt)      # 단독 줄
        nt = re.sub(r':x: 실패 \d+장', '', nt)        # 그 외
        if nt == text:
            return
        nt = nt.rstrip() + f'\n:white_check_mark: 실패 표시됐던 {n}장, 자동 확인 결과 정상 저장 확인됨'
        client.chat_update(channel=channel, ts=reply_ts, text=nt)
        logger.info(
            f'[SLACK/방문사진복구] stale 실패 표기 정리 ({channel}/{reply_ts}, 실패표시 {n}장→정상)')
    except Exception as exc:
        logger.warning(f'[SLACK/방문사진복구] 실패 표기 정리 실패: {exc}')


def _finish_photo_batch(b: dict, rc, token: str, recovered: int = 0) -> None:
    """재시작으로 끊긴 방문 사진 배치 마무리 — 저장 루프 뒤 단계를 대신 한다 (2026-10-22).

    L-04307: 사진 저장 중 재시작 → 복구가 남은 사진은 올렸지만 답글이 '저장 중 (5/10)'으로
    남고 방문 완료도 안 됐다. ① 최종 답글(누적 장수, 이미 답했으면 생략) ② 스레드→폴더 매핑
    (없을 때만) ③ 현장 사진이면 자동 방문 완료(_auto_complete_visit_from_photo — 중복·방문일 확인 포함).
    """
    channel, thread_ts = b.get('channel'), b.get('thread_ts')
    if not (channel and thread_ts and token):
        return
    from slack_sdk import WebClient
    client = WebClient(token=token)
    lead_no = b.get('lead_no') or ''
    if not lead_no:  # 옛 배치(필드 추가 전) — 카드에서 리드 번호를 읽음
        try:
            root = (client.conversations_replies(channel=channel, ts=thread_ts, limit=1,
                                                 inclusive=True).get('messages') or [{}])[0]
            txt = root.get('text', '') + ' ' + ' '.join(
                (blk.get('text') or {}).get('text', '') for blk in (root.get('blocks') or []))
            m = re.search(r'L-\d{5}', txt)
            lead_no = m.group(0) if m else ''
        except Exception:
            pass
    bfiles = b.get('files') or []

    if not b.get('replied'):
        ckey = f'visit_photo_reply:{channel}:{thread_ts}'
        try:
            prev = {(k.decode() if isinstance(k, bytes) else k): (v.decode() if isinstance(v, bytes) else v)
                    for k, v in (rc.hgetall(ckey) or {}).items()}
        except Exception:
            prev = {}
        try:
            count = int(prev.get('count') or 0) + len(bfiles)
        except ValueError:
            count = len(bfiles)
        if b.get('folder_name') and b.get('lead_folder_id'):
            text = _visit_photo_reply_text(count, b['folder_name'], b['lead_folder_id'], b.get('location') or '')
        else:
            text = f':file_folder: 사진 {count}장을 드라이브에 저장했어요.'
        if recovered:
            first, _, rest = text.partition('\n')
            text = f'{first}\n_(서버 재시작으로 끊겼던 {recovered}장은 자동으로 이어서 저장했어요)_' + (f'\n{rest}' if rest else '')
        ts = prev.get('ts') or b.get('reply_ts') or ''
        try:
            if ts:
                client.chat_update(channel=channel, ts=ts, text=text)
            else:
                ts = (client.chat_postMessage(channel=channel, thread_ts=thread_ts, text=text,
                                              unfurl_links=False) or {}).get('ts') or ''
            if ts:
                rc.hset(ckey, mapping={'ts': ts, 'count': str(count)})
                rc.expire(ckey, 60 * 60 * 24 * 30)
        except Exception as exc:
            logger.warning(f'[SLACK/방문사진복구] 최종 답글 갱신 실패 ({lead_no}): {exc}')

    if b.get('lead_folder_id') and b.get('photo_folder_id'):
        try:
            vkey = f'visit_thread:{channel}:{thread_ts}'
            if not rc.exists(vkey):  # 저장 루프가 이미 남겼으면 그대로(상호명 등 보존)
                rc.hset(vkey, mapping={
                    'lead_folder_id': b['lead_folder_id'], 'photo_folder_id': b['photo_folder_id'],
                    'prefix': '', 'initial': '', 'address': '', 'date': '', 'shop_name': ''})
                rc.expire(vkey, 60 * 60 * 24 * 30)
        except Exception:
            pass

    if lead_no and _has_site_photo([{'name': f.get('name'), 'mimetype': f.get('mime')} for f in bfiles]):
        try:
            _auto_complete_visit_from_photo(client, channel=channel, thread_ts=thread_ts,
                                            lead_no=lead_no, event_user_id=b.get('user') or '')
        except Exception as exc:
            logger.warning(f'[SLACK/방문사진복구] 자동 방문 완료 실패 ({lead_no}): {exc}')
    logger.info(f'[SLACK/방문사진복구] {lead_no or thread_ts} 끊긴 배치 마무리 (사진 {len(bfiles)}장, 이어서 저장 {recovered}장)')


_PROC_STARTED_AT = time.time()   # 이 프로세스 시작 시각 — 그 전 배치는 진행 중일 수 없음


def _recover_photo_batches():
    """Redis 배치 상태(photo_batch:*) 기반으로 중단된 방문 사진 업로드 복구 (2026-08-12).

    _process_visit_thread_files 가 루프 직전 photo_batch:{ch}:{ts} 에
    {folder_id, files[{name,url,mime}], reply_ts, created} 기록 → 정상 완료 시 삭제.
    hang·재시작으로 루프가 끊기면 키가 남음 → 폴더에 없는 파일만 멱등 재업로드.
    (구 _recover_stuck_visit_photo_uploads 는 conversations.history 로 스레드 답글을
     찾아 한 번도 작동 못 했음 — 이 함수가 대체.)
    """
    import urllib.request as _ur
    token = (os.getenv('SLACK_VISIT_BOT_TOKEN', '').strip()
             or os.getenv('SLACK_BOT_TOKEN', '').strip())
    try:
        from dashboard.utils.google_drive import list_folder_filenames, upload_file
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception as exc:
        logger.warning(f'[SLACK/방문사진복구] 초기화 실패: {exc}')
        return
    try:
        keys = [k.decode() if isinstance(k, bytes) else k
                for k in rc.scan_iter('photo_batch:*', count=200)]
    except Exception as exc:
        logger.warning(f'[SLACK/방문사진복구] scan 실패: {exc}')
        return
    if not keys:
        logger.info('[SLACK/방문사진복구] 대기 배치 없음')
        return
    now = time.time()
    checked = rec_total = 0
    client = None
    for k in keys:
        raw = rc.get(k)
        if not raw:
            continue
        try:
            b = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
        except Exception:
            rc.delete(k)
            continue
        # 3분 이내 배치는 진행 중일 수 있어 skip — 단 이 프로세스 시작 전 배치는 재시작으로 끊긴
        #   것이라 바로 복구 (2026-10-22 L-04320: 재시작 직전 배치를 시작 복구가 3분 규칙으로 넘겨
        #   5분 뒤에야 복구 → 그사이 '저장 중 (0/9)'로 멈춘 줄 알고 매니저가 사진을 다시 올림).
        _created = float(b.get('created', 0) or 0)
        if _created >= _PROC_STARTED_AT and (
                now - _created < 180
                # 저장 루프가 아직 그 리드 사진 락을 잡고 있으면(큰 배치는 3분 넘게 걸림) 진행 중
                or (b.get('lead_no') and rc.exists(f"visit_photo_lock:{b['lead_no']}"))):
            continue
        fid = b.get('folder_id')
        bfiles = b.get('files') or []
        if not fid or not bfiles:
            rc.delete(k)
            continue
        checked += 1
        try:
            # strict — 조회 실패를 '빈 폴더'로 보면 이미 올라간 사진까지 다시 올려 겹친다
            existing = list_folder_filenames(fid, strict=True)
        except Exception as exc:
            logger.warning(f'[SLACK/방문사진복구] 폴더 조회 실패 — 다음 주기에 다시 ({fid}): {exc}')
            continue
        missing = [f for f in bfiles if f.get('name') and f['name'] not in existing]
        if not missing:
            if b.get('done'):
                # 저장 루프가 답글·완료까지 마쳤는데 실패로 셌던 오탐 → 카드 실패 표기 정리
                _clear_stale_failure_note(b, rc, token)
            else:
                # 루프 뒤 단계(최종 답글·방문 완료)가 재시작으로 끊긴 배치 → 마무리 (2026-10-22 L-04307)
                _finish_photo_batch(b, rc, token, recovered=int(b.get('recovered') or 0))
            rc.delete(k)
            continue
        rec = []
        for f in missing:
            name, url = f.get('name'), f.get('url')
            if not name or not url:
                continue
            try:
                req = _ur.Request(url, headers={'Authorization': f'Bearer {token}'})
                content = _ur.urlopen(req, timeout=30).read()
                if upload_file(fid, name, content, mimetype=f.get('mime', 'image/jpeg')):
                    rec.append(name)
            except Exception as exc:
                logger.warning(f'[SLACK/방문사진복구] 업로드 실패 ({name}): {exc}')
        rec_total += len(rec)
        if rec:
            logger.info(f'[SLACK/방문사진복구] {b.get("thread_ts")} {len(rec)}장 복구: {rec}')
        # 재확인 후 다 채워졌으면 키 삭제 + (reply_ts 있으면) 스레드 답글 최종 갱신
        try:
            _now_names = list_folder_filenames(fid, strict=True)
            still = [f for f in bfiles if f.get('name') and f['name'] not in _now_names]
        except Exception:
            still = missing   # 확인 못 함 — 키를 남겨 다음 주기가 확인·마무리
        if still and rec:     # 다음 주기가 마무리할 때 '이어서 저장한 장수'를 알 수 있게
            try:
                b['recovered'] = int(b.get('recovered') or 0) + len(rec)
                rc.set(k, json.dumps(b), ex=2 * 86400)
            except Exception:
                pass
        if not still:
            rc.delete(k)
            if not b.get('done'):
                _finish_photo_batch(b, rc, token, recovered=int(b.get('recovered') or 0) + len(rec))
                continue
            reply_ts = b.get('reply_ts')
            if reply_ts and rec and token:
                try:
                    if client is None:
                        from slack_sdk import WebClient
                        client = WebClient(token=token)
                    client.chat_update(
                        channel=b.get('channel'), ts=reply_ts,
                        text=(f':white_check_mark: 사진 {len(bfiles)}장을 드라이브에 '
                              f'저장했어요. (중단됐던 {len(rec)}장 자동 복구)'))
                except Exception:
                    pass
    logger.info(f'[SLACK/방문사진복구] 점검 {checked}배치 · 복구 {rec_total}장')


# 앱 시작 시 한 번 초기화 시도
_init_slack_app()
_init_visit_slack_app()
_init_invoice_slack_app()
_init_payment_slack_app()
_init_docview_slack_app()
_init_eapproval_slack_app()
_init_leave_slack_app()
if _init_kakao_slack_app():
    # 카톡 방과 이어진 채널마다 [카톡 보내기] 고정 카드 — 없을 때 한 번만 (2026-12-04)
    try:
        import threading as _kk_thr

        def _kakao_pin_cards():
            try:
                from dashboard.services.kakao_send import ensure_pin_cards
                from dashboard.utils.redis_client import get_redis_client as _kk_grc
                ensure_pin_cards(_kk_grc().redis, _kakao_slack_app.client)
            except Exception as _kk_exc:
                logger.error(f"[SLACK/카톡] 고정 카드 확인 실패: {_kk_exc}")

        _kk_t = _kk_thr.Timer(20, _kakao_pin_cards)
        _kk_t.daemon = True
        _kk_t.start()
    except Exception as _kk_exc:
        logger.error(f"[SLACK/카톡] 고정 카드 예약 실패: {_kk_exc}")
# 공사봇·A/S봇도 부팅 때 — 첫 요청 때 초기화하면 재시작 직후 첫 버튼(공사 취소 등)의 trigger_id(3초)가
# 초기화 중에 만료돼 창이 안 열림 (2026-10-28 13:19 expired_trigger_id)
_init_project_slack_app()
_init_as_slack_app()

# 재시작으로 중단된 방문 사진 업로드 배치 자동 복구 (백그라운드 — 앱 init 여유 후, 2026-07-30)
try:
    import threading as _recov_thr

    def _delayed_visit_photo_recovery():
        import time as _rt
        _rt.sleep(25)
        try:
            _recover_photo_batches()
        except Exception as _exc:
            logger.warning(f'[SLACK/방문사진복구] 실행 예외: {_exc}')

    _recov_thr.Thread(target=_delayed_visit_photo_recovery, daemon=True).start()
except Exception:
    pass
