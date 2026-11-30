"""그룹웨어 일정 > 방문 일정·입찰 일정(11-30 부장님 — 일정을 공사·방문·입찰 셋으로).
아직 개발 중 — 서버가 처음부터 '개발 중' 안내만 바로 보낸다(예전 개발 중 화면은 화면을 열고 자료를 부르다
막힌 뒤에야 안내가 떠서 매니저들이 한참 기다렸음). 공사 일정은 /schedule(gw_schedule.py).
"""
from flask import Blueprint, redirect, render_template

from dashboard.blueprints.hr import _is_field, gw_page

gw_schedule_more_bp = Blueprint('gw_schedule_more', __name__)

_DEV = {
    'visits': '방문 일정',
    'bids': '입찰 일정',
}


@gw_schedule_more_bp.route('/schedule/<kind>')
@gw_page
def schedule_dev(kind):
    name = _DEV.get(kind)
    if not name:
        return redirect('/schedule')
    if _is_field():
        return redirect('/leave')
    return render_template('gw/dev_preview.html', dev_title=f'{name}은 아직 개발 중이에요',
                           dev_text='다 만들면 이 메뉴에서 바로 열어 드릴게요. 지금은 공사 일정을 써 주세요.',
                           dev_back=('/schedule', '공사 일정으로'), dev_page_title=name)
