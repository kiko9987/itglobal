"""그룹웨어 「매입 확인」 (2026-11-30) — 이카운트 매입을 공사별로 모아 이상한 것만 담당 매니저에게 묻고, 원가 칸에 넣는다.
규칙은 services/purchase_check.py, 설계 docs/designs/purchase-check-design-2026-11-30.md.

금액(원가)이 보이는 화면이라 매니저는 내 공사만 서버에서 걸러 준다. 경영지원·대표(hr_admins)·관리자는 전체.
현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
상태 바꾸는 API 는 /api/ 로 시작해야 보안 미들웨어를 통과한다.
"""
import threading

from flask import Blueprint, jsonify, render_template, request, session

from dashboard.blueprints.hr import gw_page
from dashboard.services import purchase_check
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_purchases_bp = Blueprint('gw_purchases', __name__)


def _user() -> dict:
    return session.get('user') or {}


def _name() -> str:
    u = _user()
    return (u.get('name') or u.get('email') or '').strip()


def _is_admin() -> bool:
    return _user().get('permission_level') in ('admin', 'super_admin')


def _see_all() -> bool:
    if _is_admin():
        return True
    try:
        from dashboard.services.hr import is_hr_admin
        return is_hr_admin(_user().get('email') or '')
    except Exception as e:
        logger.warning(f'[매입 확인] 경영지원 확인 실패 — 내 공사만: {e}')
        return False


def _me() -> str:
    try:
        from dashboard.services.gw_schedule import my_initial
        return my_initial(_user().get('name') or '')
    except Exception as e:
        logger.warning(f'[매입 확인] 내 이니셜 찾기 실패: {e}')
        return ''


@gw_purchases_bp.route('/purchases')
@gw_page
def page_purchases():
    return render_template('gw/purchases.html', ctab_on='purchases')


@gw_purchases_bp.route('/api/purchases', methods=['GET'])
@gw_page
def api_list():
    me, all_ = _me(), _see_all()
    try:
        data = purchase_check.view(me, all_, _is_admin() or all_)
    except Exception as e:
        logger.error(f'[매입 확인] 목록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'}), 500
    return jsonify({'success': True, **data, 'me': me, 'see_all': all_, 'admin': _is_admin() or all_,
                    'running': purchase_check.running()})


@gw_purchases_bp.route('/api/purchases/mark', methods=['POST'])
@gw_page
def api_mark():
    b = request.get_json(silent=True) or {}
    code = str(b.get('code') or '').strip().upper()
    choice = str(b.get('choice') or '')
    me, all_ = _me(), _see_all()
    role = 'owner' if all_ else purchase_check.can_answer(code, me)
    if not role:
        return jsonify({'success': False, 'message': '내 공사만 답할 수 있어요.'}), 403
    if role == 'watch' and choice != 'link':      # 비슷한 공사 담당은 '내 공사 것'으로 잇기만(12-01)
        return jsonify({'success': False, 'message': '코드 담당만 답할 수 있어요. 내 공사 것이면 잇기만 해 주세요.'}), 403
    if b.get('missing'):                          # '제품 매입이 안 보여요' 답 — 다른 질문 답과 따로 저장(12-01)
        if role != 'owner':
            return jsonify({'success': False, 'message': '내 공사만 답할 수 있어요.'}), 403
        lines = b.get('lines')
        try:
            purchase_check.mark_missing(code, choice, _name(), memo=str(b.get('memo') or ''),
                                        line_ids=[str(x) for x in lines][:20] if isinstance(lines, list) else None)
        except ValueError as e:
            return jsonify({'success': False, 'message': str(e)}), 400
        except Exception as e:
            logger.error(f'[매입 확인] 제품 매입 답 저장 실패: {e}', exc_info=True)
            return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
        return jsonify({'success': True})
    known = None
    if choice == 'link':
        try:
            from dashboard.services.project_service import get_project_records
            known = {str(r.get('프로젝트 코드') or '').strip() for r in get_project_records() or []}
        except Exception as e:      # 확인을 건너뛰고 잇지 않는다(fail-closed)
            logger.warning(f'[매입 확인] 공사 코드 확인 실패: {e}')
            return jsonify({'success': False, 'message': '지금 공사 코드를 확인하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
        if len(known) < purchase_check.MIN_SHEET_ROWS:
            return jsonify({'success': False, 'message': '지금 공사 코드를 확인하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
    try:
        purchase_check.mark(code, str(b.get('fp') or ''), choice, _name(), memo=str(b.get('memo') or ''),
                            link_code=str(b.get('link_code') or ''), known_codes=known)
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[매입 확인] 답 저장 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True})


@gw_purchases_bp.route('/api/purchases/unmark', methods=['POST'])
@gw_page
def api_unmark():
    b = request.get_json(silent=True) or {}
    code = str(b.get('code') or '').strip().upper()
    if not code or len(code) > 30:
        return jsonify({'success': False, 'message': '잘못된 요청이에요.'}), 400
    if not _see_all() and purchase_check.can_answer(code, _me()) != 'owner':     # 비슷한 공사 담당은 되돌리지 않음(12-01 점검)
        return jsonify({'success': False, 'message': '코드 담당만 되돌릴 수 있어요. 코드 담당에게 알려 주세요.'}), 403
    try:
        if b.get('missing'):
            purchase_check.unmark_missing(code)
        else:
            purchase_check.unmark(code)
    except ValueError as e:          # 경영지원에 이미 보낸 것
        return jsonify({'success': False, 'message': str(e)}), 409
    except Exception as e:
        logger.error(f'[매입 확인] 되돌리기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '되돌리지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True})


@gw_purchases_bp.route('/api/purchases/vendor', methods=['POST'])
@gw_page
def api_vendor():
    """경영지원·관리자 — 처음 보는 거래처의 원가 칸 정하기(다음 밤부터 그 칸으로 넣음)."""
    if not _see_all():
        return jsonify({'success': False, 'message': '경영지원만 정할 수 있어요.'}), 403
    b = request.get_json(silent=True) or {}
    try:
        purchase_check.set_vendor_field(str(b.get('partner') or ''), str(b.get('field') or ''), _name())
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[매입 확인] 거래처 칸 저장 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True})


@gw_purchases_bp.route('/api/purchases/writes', methods=['GET'])
@gw_page
def api_writes():
    """원가에 넣은 기록(최근 한 달) — 내 공사만, 경영지원·관리자는 전체."""
    me, all_ = _me(), _see_all()
    try:
        rows = [w for w in purchase_check.recent_writes() if all_ or purchase_check.owner_of(w['code']) == me]
    except Exception as e:
        logger.error(f'[매입 확인] 넣은 기록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'}), 500
    return jsonify({'success': True, 'rows': rows})


@gw_purchases_bp.route('/api/purchases/run', methods=['POST'])
@gw_page
def api_run():
    """관리자 — 밤을 기다리지 않고 지금 다시 맞춰 보기(마지막 이카운트 읽기로). 뒤에서 돈다."""
    if not _is_admin():
        return jsonify({'success': False, 'message': '관리자만 할 수 있어요.'}), 403
    if purchase_check.running():
        return jsonify({'success': False, 'message': '이미 맞춰 보는 중이에요. 잠시 뒤 새로 고쳐 주세요.'}), 409

    def _go():
        try:
            purchase_check.run()
        except Exception as e:
            logger.error(f'[매입 확인] 다시 맞추기 실패: {e}', exc_info=True, extra={'force_alert': True})
    threading.Thread(target=_go, daemon=True).start()
    return jsonify({'success': True, 'message': '다시 맞춰 보고 있어요. 1분쯤 뒤 새로 고쳐 주세요.'})
