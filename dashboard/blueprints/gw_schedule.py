"""그룹웨어 「일정」 화면(2026-11-29). 규칙은 services/gw_schedule.py.
사무실 직원만 — 현장·미화 세션은 groupware 문지기가 이 경로를 열어 두지 않는다(제목에 고객 현장명이 들어 있음).
"""
from datetime import date

from flask import Blueprint, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import _is_field, _my_person, gw_page
from dashboard.services import gw_schedule as sc
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_schedule_bp = Blueprint('gw_schedule', __name__)


def _my_name() -> str:
    p = _my_person() or {}
    return (p.get('name') or (session.get('user') or {}).get('name') or '').strip()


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
        data = sc.range_view(start, end, _my_name(), force=request.args.get('force') == '1')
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
