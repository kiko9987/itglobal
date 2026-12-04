"""공사 담당자에게 알리기 API (2026-12-04) — /projects 아코디언 [담당자에게 알리기] 버튼.

관리자(admin·super_admin)만. 화면에서 버튼을 숨기는 것과 별개로 여기서도 같은 권한을 본다.
경로는 '/api/' 로 시작해야 상태 변경 POST 가 보안 미들웨어를 지난다(invoice_mgmt 와 같은 이유).

  GET  /api/project-nudge/<code>       창을 열 때 — 공사 상태·사유별 근거·미리 고를 사유·담당자·보낸 기록
  GET  /api/project-nudge/<code>/last  아코디언 '마지막 알림' 한 줄
  POST /api/project-nudge/<code>       보내기 {reasons: [...], memo} — 고른 사유를 한 통으로(12-05).
                                       옛 화면의 {reason, memo} 도 받는다(재시작 전후 화면·서버가 엇갈리는 동안).
"""
from functools import wraps

from flask import Blueprint, request, session

from ..auth import login_required
from ..api.responses import APIResponse, APIErrorCode
from ..utils.logging_config import get_logger

logger = get_logger(__name__)

project_nudge_bp = Blueprint('project_nudge', __name__, url_prefix='/api/project-nudge')

ADMIN_LEVELS = ('admin', 'super_admin')


def _admin_only(f):
    """관리자만 — admin_required 는 JSON 이 아닌 요청(GET)을 목록 화면으로 돌려보내 화면이 이유를 알 수 없어서 403 으로 답한다."""
    @wraps(f)
    @login_required
    def wrapped(*args, **kwargs):
        level = (session.get('user') or {}).get('permission_level', '')
        if level not in ADMIN_LEVELS:
            return APIResponse.error(message='관리자만 쓸 수 있는 기능입니다.',
                                     error_code=APIErrorCode.FORBIDDEN, status_code=403)
        return f(*args, **kwargs)
    return wrapped


def _fail(exc):
    return APIResponse.error(message=exc.message, error_code=exc.code, status_code=exc.status,
                             details=exc.data or None)


@project_nudge_bp.route('/<code>', methods=['GET'])
@_admin_only
def api_status(code):
    from ..services import project_nudge as pn
    try:
        return APIResponse.success(data=pn.status(code))
    except pn.NudgeError as exc:
        return _fail(exc)
    except Exception as exc:
        logger.error(f'[알리기] 상태 조회 실패 ({code}): {exc}', exc_info=True)
        return APIResponse.error(message='공사 상태를 불러오지 못했습니다. 잠시 뒤 다시 열어 주세요.',
                                 error_code=APIErrorCode.INTERNAL_ERROR, status_code=500)


@project_nudge_bp.route('/<code>/last', methods=['GET'])
@_admin_only
def api_last(code):
    from ..services import project_nudge as pn
    try:
        return APIResponse.success(data={'last': pn.last_summary((code or '').strip())})
    except Exception as exc:
        logger.error(f'[알리기] 마지막 알림 조회 실패 ({code}): {exc}', exc_info=True)
        return APIResponse.error(message='마지막 알림을 불러오지 못했습니다.',
                                 error_code=APIErrorCode.INTERNAL_ERROR, status_code=500)


@project_nudge_bp.route('/<code>', methods=['POST'])
@_admin_only
def api_send(code):
    from ..services import project_nudge as pn
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        data = {}
    user = session.get('user') or {}
    reasons = data.get('reasons')
    if reasons is None:
        reasons = str(data.get('reason') or '')     # 옛 화면
    try:
        res = pn.send(code, reasons, data.get('memo') or '',
                      by_name=(user.get('name') or '').strip(), by_email=(user.get('email') or '').strip())
    except pn.NudgeError as exc:
        if exc.code == 'SLACK_UNKNOWN':      # 갔을 수도 있는 시도 — 감사 로그에도 남긴다
            _audit(user, code, f"담당자에게 알리기: {_labels(reasons)} — 갔는지 확인 안 됨")
        return _fail(exc)
    except Exception as exc:
        # send() 는 보내기 전 오류를 NOT_SENT 로 바꿔 주므로 여기는 보낸 뒤 단계의 예상 못 한 오류다
        logger.error(f'[알리기] 보내기 실패 ({code}): {exc}', exc_info=True, extra={'force_alert': True})
        return APIResponse.error(message='보내는 중에 오류가 났습니다. 갔는지 알 수 없으니 창을 다시 열어 기록을 확인해 주세요.',
                                 error_code=APIErrorCode.INTERNAL_ERROR, status_code=500)
    _audit(user, code, f"담당자에게 알리기: {res['sent']['label']} → {res['to_name']}")
    return APIResponse.success(data=res)


def _labels(reasons) -> str:
    from ..services import project_nudge as pn
    try:
        return ' · '.join(pn.REASONS[r] for r in pn.normalize_reasons(reasons))
    except Exception:
        return str(reasons)


def _audit(user, code, details):
    """감사 로그 — log_action 은 실패해도 예외 없이 False 만 돌려주므로 반환값을 본다."""
    try:
        from ..utils.user_database import get_audit_repository
        ok = get_audit_repository().log_action(user.get('email') or '', 'project_nudge_send',
                                               details=details, project_code=(code or '').strip())
    except Exception as exc:
        ok = False
        logger.error(f'[알리기] 감사 로그 오류 ({code}): {exc}')
    if ok is False:
        logger.error(f'[알리기] 감사 로그를 남기지 못함 ({code}): {details}')
