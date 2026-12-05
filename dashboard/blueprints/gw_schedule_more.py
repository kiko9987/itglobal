"""그룹웨어 일정 > 방문 일정·입찰 일정(11-30 부장님 — 일정을 공사·방문·입찰 셋으로).
셋은 따로 보는 캘린더(12-05 부장님 '셋 다 별도의 캘린더로'). 공사 일정은 /schedule(gw_schedule.py).
방문 일정(12-05 1단계) — 보기만(services/gw_visit_schedule.py). 보는 사람은 영업 > 방문 배정과 같게(시공·미화 빼고).
입찰 일정(12-05 2단계) — 보기만(services/gw_bid_schedule.py). 보는 사람은 입찰 공고 화면(/bids)과 같게
(사무실 직원 누구나 — 현장 세션은 groupware 문지기가 막음, _FIELD_PAGES·_FIELD_API 에 없음).
"""
from datetime import date

from flask import Blueprint, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import _is_admin, _is_field, _me, _my_person, gw_page
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_schedule_more_bp = Blueprint('gw_schedule_more', __name__)

def _can_view_visits():
    """방문 일정 보기 — 영업 > 방문 배정과 같은 사람(현장 세션·시공·미화 부서 빼고, 관리자는 늘).
    True/False, 확인 자체가 실패하면 None(권한이 없는 것처럼 보이지 않게 '잠시 뒤 다시'로)."""
    if _is_field():
        return False
    try:
        from dashboard.services import visit_plan as vp
        return bool(_is_admin() or vp.can_view(_me()))
    except Exception as e:
        logger.error(f'[방문 일정] 보기 권한 확인 실패: {type(e).__name__}: {e}', exc_info=True)
        return None


_RETRY = '방문 일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.'


@gw_schedule_more_bp.route('/schedule/visits')
@gw_page
def page_visit_schedule():
    if _is_field():
        return redirect('/leave')
    ok = _can_view_visits()
    if ok is False:
        return redirect('/schedule')
    return render_template('gw/visit_schedule.html')   # None(확인 실패)이면 화면은 열고 자료 API 가 503 으로 알림


@gw_schedule_more_bp.route('/api/schedule/visits', methods=['GET'])
@gw_page
def api_visit_schedule():
    ok = _can_view_visits()
    if ok is None:
        return jsonify({'success': False, 'message': _RETRY}), 503
    if not ok:
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    from dashboard.blueprints.gw_schedule import _day
    from dashboard.blueprints.gw_vehicles import _lead_rows
    from dashboard.services import gw_visit_schedule as vs
    today = date.today()
    try:
        start = _day(request.args.get('start'), today.replace(day=1))
        end = _day(request.args.get('end'), start)
    except ValueError:
        return jsonify({'success': False, 'message': '날짜를 읽지 못했어요.'}), 400
    if abs((end - start).days) > vs.MAX_DAYS:
        return jsonify({'success': False, 'message': f'한 번에 {vs.MAX_DAYS}일까지만 볼 수 있어요.'}), 400
    try:
        name = ((_my_person() or {}).get('name') or (session.get('user') or {}).get('name') or '').strip()
        data = vs.range_view(start, end, _lead_rows(), name, today)
    except vs.LeadsUnavailable:
        logger.error('[방문 일정] 리드 시트를 읽지 못해 방문 일정을 못 보여 줌')
        return jsonify({'success': False, 'message': '리드 시트를 읽지 못해 방문을 보여 드릴 수 없어요. 잠시 뒤 다시 열어 주세요.'}), 503
    except Exception as e:
        logger.error(f'[방문 일정] 화면 자료 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _RETRY}), 500
    return jsonify({'success': True, **data})


@gw_schedule_more_bp.route('/api/schedule/visits/arrivals', methods=['GET'])
@gw_page
def api_visit_arrivals():
    """코스 창을 열 때 그 코스만 — 차량 운행 기록으로 맞춘 방문지별 도착 'HH:MM'(좌표·경로는 보내지 않음, 12-05 부장님)."""
    ok = _can_view_visits()
    if ok is None:
        return jsonify({'success': False, 'message': _RETRY}), 503
    if not ok:
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    from dashboard.blueprints.gw_vehicles import _lead_rows
    from dashboard.services import gw_visit_schedule as vs
    lead = (request.args.get('lead') or '').strip()
    try:
        day = date.fromisoformat((request.args.get('day') or '')[:10])
    except ValueError:
        day = None
    if not day or not lead:
        return jsonify({'success': False, 'message': '날짜와 방문지를 읽지 못했어요.'}), 400
    try:
        data = vs.arrivals(day, lead, _lead_rows())
    except vs.LeadsUnavailable:
        logger.error('[방문 일정] 도착 시각 — 리드 시트를 읽지 못함')
        return jsonify({'success': False, 'message': '리드 시트를 읽지 못해 도착 시각을 맞추지 못했어요.'}), 503
    except vs.CourseNotFound:
        return jsonify({'success': False, 'message': '이 코스를 찾지 못했어요. 달력을 새로 고친 뒤 다시 열어 주세요.'}), 404
    except Exception as e:
        logger.error(f'[방문 일정] 도착 시각 실패 {day} {lead}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '도착 시각을 불러오지 못했어요.'}), 500
    return jsonify({'success': True, **data})


@gw_schedule_more_bp.route('/schedule/bids')
@gw_page
def page_bid_schedule():
    if _is_field():
        return redirect('/leave')
    return render_template('gw/bid_schedule.html')


@gw_schedule_more_bp.route('/api/schedule/bids', methods=['GET'])
@gw_page
def api_bid_schedule():
    """표시(검토 중·참여)한 공고를 마감일에. off = 입찰 공고 화면에서 끈 제외 규칙(그 화면과 같은 뜻 — 같은 함수로 읽음)."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    from dashboard.blueprints.gw_bids import _hide_arg
    from dashboard.blueprints.gw_schedule import _day
    from dashboard.services import gw_bid_schedule as bs
    today = date.today()
    try:
        start = _day(request.args.get('start'), today.replace(day=1))
        end = _day(request.args.get('end'), start)
    except ValueError:
        return jsonify({'success': False, 'message': '날짜를 읽지 못했어요.'}), 400
    if abs((end - start).days) > bs.MAX_DAYS:
        return jsonify({'success': False, 'message': f'한 번에 {bs.MAX_DAYS}일까지만 볼 수 있어요.'}), 400
    try:
        data = bs.range_view(start, end, _hide_arg())
    except Exception as e:
        logger.error(f'[입찰 일정] 화면 자료 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '입찰 일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.'}), 500
    return jsonify({'success': True, **data})


@gw_schedule_more_bp.route('/schedule/<kind>')
@gw_page
def schedule_other(kind):
    """없는 일정 메뉴 주소 — 공사 일정으로."""
    return redirect('/leave' if _is_field() else '/schedule')
