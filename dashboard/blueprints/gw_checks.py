"""그룹웨어 「확인할 공사」 (2026-11-29) — 시트가 견적·캘린더와 다른 공사를 전 직원이 보고 고친다.
규칙은 services/project_checks.py. 고치기는 화면이 프로젝트 수정 API(PUT /api/projects/<코드>)로 바로 보낸다.

현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
상태 바꾸는 API 는 /api/ 로 시작해야 보안 미들웨어를 통과한다.
"""
import threading

from flask import Blueprint, jsonify, render_template, request, session

from dashboard.blueprints.hr import gw_page
from dashboard.services import project_checks
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_checks_bp = Blueprint('gw_checks', __name__)


def _user() -> dict:
    return session.get('user') or {}


def _name() -> str:
    u = _user()
    return (u.get('name') or u.get('email') or '').strip()


def _is_admin() -> bool:
    return _user().get('permission_level') in ('admin', 'super_admin')


@gw_checks_bp.route('/checks')
@gw_page
def page_checks():
    return render_template('gw/checks.html', ctab_on='checks')


@gw_checks_bp.route('/api/checks', methods=['GET'])
@gw_page
def api_list():
    try:
        data = project_checks.open_items()
    except project_checks.ChecksUnavailable as e:
        logger.error(f'[확인할 공사] 목록 — 시트를 제대로 못 읽음: {e}')
        return jsonify({'success': False, 'message': '공사 현황을 불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'}), 503
    except Exception as e:
        logger.error(f'[확인할 공사] 목록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'}), 500
    me = ''
    try:
        from dashboard.services.gw_schedule import my_initial
        me = my_initial(_user().get('name') or '')
    except Exception as e:
        logger.warning(f'[확인할 공사] 내 이니셜 찾기 실패: {e}')
    can_edit = _user().get('permission_level') in ('editor', 'admin', 'super_admin')
    return jsonify({'success': True, **data, 'me': me, 'can_edit': can_edit, 'admin': _is_admin(),
                    'last_error': project_checks.last_error(), 'running': project_checks.running()})


@gw_checks_bp.route('/api/checks/mark', methods=['POST'])
@gw_page
def api_mark():
    b = request.get_json(silent=True) or {}
    link = str(b.get('link_code') or '').strip().upper()
    if b.get('choice') == 'link' and link:
        try:
            from dashboard.services.project_service import get_project_records
            known = {str(r.get('프로젝트 코드') or '').strip() for r in get_project_records() or []}
        except Exception as e:      # 예전엔 확인을 건너뛰고 그냥 이었음(fail-open) → 막고 안내(11-29)
            logger.warning(f'[확인할 공사] 공사 코드 확인 실패: {e}')
            return jsonify({'success': False, 'message': '지금 공사 코드를 확인하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
        if len(known) < project_checks.MIN_SHEET_ROWS:
            return jsonify({'success': False, 'message': '지금 공사 코드를 확인하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
        if link not in known:
            return jsonify({'success': False, 'message': f'{link} 공사를 찾지 못했어요. 코드를 다시 확인해 주세요.'}), 400
    try:
        project_checks.mark(str(b.get('key') or ''), str(b.get('fp') or ''), str(b.get('choice') or ''),
                            _name(), link_code=link)
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[확인할 공사] 답 저장 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True})


@gw_checks_bp.route('/api/checks/unmark', methods=['POST'])
@gw_page
def api_unmark():
    b = request.get_json(silent=True) or {}
    key = str(b.get('key') or '')
    if not key or len(key) > 200:
        return jsonify({'success': False, 'message': '잘못된 요청이에요.'}), 400
    try:
        project_checks.unmark(key)
    except Exception as e:
        logger.error(f'[확인할 공사] 되돌리기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '되돌리지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True})


@gw_checks_bp.route('/api/checks/run', methods=['POST'])
@gw_page
def api_run():
    """관리자 — 밤을 기다리지 않고 지금 다시 맞춰 보기(견적은 바뀐 폴더만 다시 읽음). 뒤에서 돈다."""
    if not _is_admin():
        return jsonify({'success': False, 'message': '관리자만 할 수 있어요.'}), 403
    if project_checks.running():
        return jsonify({'success': False, 'message': '이미 맞춰 보는 중이에요. 몇 분 뒤 새로 고쳐 주세요.'}), 409

    def _go():
        try:
            project_checks.run()
        except Exception as e:
            logger.error(f'[확인할 공사] 다시 맞추기 실패: {e}', exc_info=True, extra={'force_alert': True})
    threading.Thread(target=_go, daemon=True).start()
    return jsonify({'success': True, 'message': '다시 맞춰 보고 있어요. 몇 분 뒤 새로 고쳐 주세요.'})
