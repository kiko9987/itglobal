"""그룹웨어 「일정」 화면(2026-11-29). 규칙은 services/gw_schedule.py.
사무실 직원만 — 현장·미화 세션은 groupware 문지기가 이 경로를 열어 두지 않는다(제목에 고객 현장명이 들어 있음).
"""
from datetime import date

from flask import Blueprint, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import _is_admin, _is_field, _me, _my_person, gw_page
from dashboard.services import gw_schedule as sc
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_schedule_bp = Blueprint('gw_schedule', __name__)


def _my_name() -> str:
    p = _my_person() or {}
    return (p.get('name') or (session.get('user') or {}).get('name') or '').strip()


def _my_emails() -> list:
    """내 메일들 — 회사 메일(구글 계정) 먼저, 그다음 로그인 메일. 새 일정은 이 순서로 첫 회사 계정에 만든다."""
    p = _my_person() or {}
    out = []
    for e in (p.get('work_email'), p.get('login_email'), _me()):
        e = (e or '').strip().lower()
        if e and e not in out:
            out.append(e)
    return out


def _day(v, default: date) -> date:
    if not v:
        return default
    try:
        return date.fromisoformat(str(v)[:10])
    except ValueError:
        raise ValueError('날짜는 YYYY-MM-DD 로 적어 주세요.')


@gw_schedule_bp.route('/schedule')
@gw_page
def page_schedule():
    if _is_field():
        return redirect('/leave')
    return render_template('gw/schedule.html', schedule_on=sc.enabled())


@gw_schedule_bp.route('/api/schedule', methods=['GET'])
@gw_page
def api_schedule():
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    today = date.today()
    try:
        start = _day(request.args.get('start'), today.replace(day=1))
        end = _day(request.args.get('end'), start)
        data = sc.range_view(start, end, _my_name(), force=request.args.get('force') == '1',
                             my_emails=_my_emails(), admin=_is_admin())
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[일정] 화면 자료 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.'}), 500
    return jsonify({'success': True, **data})


@gw_schedule_bp.route('/api/home/schedule', methods=['GET'])
@gw_page
def api_home_schedule():
    """홈 '오늘 현장 일정' 칸."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 칸이에요.'}), 403
    try:
        return jsonify({'success': True, **sc.today_view(_my_name())})
    except Exception as e:
        logger.error(f'[일정] 홈 칸 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '오늘 일정을 불러오지 못했어요.'}), 500


# ── 만들기·고치기·지우기(11-29 부장님 '내 일정 + 관리자') — 권한 판단은 services 에서 구글 원본으로 ──
def _write(action: str, event_id: str = ''):
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    body = request.get_json(silent=True) or {}
    who = dict(actor=_me(), my_emails=_my_emails(), me=sc.my_initial(_my_name()), admin=_is_admin(),
               ip=request.remote_addr or '')
    try:
        if action == 'create':
            ev = sc.create_event(body, **who)
        elif action == 'edit':
            ev = sc.update_event(event_id, body, str(body.get('expect') or ''), **who)
        else:
            ev = sc.delete_event(event_id, str(body.get('expect') or ''), **who)
    except sc.ScheduleError as e:
        return jsonify({'success': False, 'message': str(e)}), e.status
    except Exception as e:
        logger.error(f'[일정] {action} 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True, 'event': ev})


@gw_schedule_bp.route('/api/schedule/events', methods=['POST'])
@gw_page
def api_schedule_create():
    return _write('create')


@gw_schedule_bp.route('/api/schedule/events/<event_id>/edit', methods=['POST'])
@gw_page
def api_schedule_edit(event_id):
    return _write('edit', event_id)


@gw_schedule_bp.route('/api/schedule/events/<event_id>/delete', methods=['POST'])
@gw_page
def api_schedule_delete(event_id):
    return _write('delete', event_id)
