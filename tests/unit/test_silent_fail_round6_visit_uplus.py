"""11-29 조용한 실패 점검 3차 — 방문 일정 [일정만 먼저 보내기]·U+ 위치 API.

① 일정만 먼저 보낼 때 당번 DM·재배정 안내 실패도 결과에(fail_text), 못 받은 사람이 있으면 '보냄'이어도 다시 보낼 수 있게
② U+ 차량 상태는 받았는데 위치 API 만 실패하면 실시간 위치 화면에 loc_error, 연속 실패면 ERROR(force_alert)
이름·번호·좌표는 모두 가짜."""
import logging
from datetime import datetime

import pytest

import dashboard.services.visit_assignment_sync as vas
from dashboard.services import hr
from dashboard.services import uplus_api as up
from dashboard.services import vehicle_assign as va
from dashboard.services import visit_plan as vp
from test_visit_plan import LEADS, db  # noqa: F401  (db = 픽스처)
from test_visit_plan_dm_hold import DAY, PLAN, _confirm, _env


@pytest.fixture(autouse=True)
def _before_auto_send(monkeypatch):
    monkeypatch.setattr(vp, '_past_auto_send', lambda day, now=None: False)


def _failing_send(monkeypatch, fails):
    """vas.send_plan_dms 가짜 — fails 목록을 앞에서 하나씩 꺼내 그 회차의 실패 수로."""
    calls = []

    def fake(parsed, target_date, car_by_mgr=None):
        f = fails.pop(0) if fails else {}
        calls.append(f)
        return {'visit_mgr_sent': 3 - f.get('mgr', 0), 'visit_mgr_failed': f.get('mgr', 0),
                'online_duty_sent': 1 - f.get('duty', 0), 'online_duty_failed': f.get('duty', 0),
                'deassign_sent': 0, 'deassign_failed': f.get('deassign', 0), 'mgr_done': []}
    monkeypatch.setattr(vas, 'send_plan_dms', fake)
    return calls


def test_send_now_reports_duty_and_deassign_failures_and_allows_retry(db, monkeypatch, caplog):
    _env(monkeypatch)
    calls = _failing_send(monkeypatch, [{'duty': 1, 'deassign': 1}, {}])
    _confirm()
    assert vp.can_send_now(DAY)
    res = vp.send_plan_dms(DAY, by='p@example.com', with_cars=False, only_held=True)
    assert res['duty_failed'] == 1 and res['deassign_failed'] == 1
    assert res['fail_text'] == '당번 1명 · 재배정 안내 1명'
    assert vp.dm_mode(DAY) == vp.DM_PLAIN
    # '보냄'이어도 못 받은 사람이 있으면 다시 보낼 수 있다 — 화면 줄(confirmed_info·load)에 실패 문구
    assert vp.can_send_now(DAY)
    assert vp.confirmed_info(DAY)['dm_failed'] == '당번 1명 · 재배정 안내 1명'
    assert vp.load(DAY, LEADS, 'p@example.com')['dm_failed'] == '당번 1명 · 재배정 안내 1명'
    errs = [r for r in caplog.records if r.levelno >= logging.ERROR and '못 보낸 사람' in r.getMessage()]
    assert errs and getattr(errs[-1], 'force_alert', False) is True and '재배정 안내 1명' in errs[-1].getMessage()
    # 다시 보내서 다 받으면 기록이 지워지고 더는 못 누름
    res2 = vp.send_plan_dms(DAY, by='p@example.com', with_cars=False)
    assert res2['fail_text'] == '' and not vp.can_send_now(DAY) and vp.confirmed_info(DAY)['dm_failed'] == ''
    assert len(calls) == 2


def test_send_now_route_retries_after_partial_failure(db, monkeypatch):
    import dashboard.auth as auth
    from flask import Flask
    from dashboard.blueprints import gw_vehicles as bp
    from dashboard.services import groupware as gw
    _env(monkeypatch)
    calls = _failing_send(monkeypatch, [{'duty': 1}, {}])
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    monkeypatch.setattr(gw, 'can_use', lambda e: True)
    monkeypatch.setattr(hr, 'find_by_email', lambda e: {'name': '사무', 'department': '영업', 'status': '재직'})
    _confirm()
    app = Flask(__name__)
    app.secret_key = 'x'
    app.register_blueprint(bp.gw_vehicles_bp)
    with app.test_client() as cl:
        with cl.session_transaction() as s:
            s['user'] = {'email': 'p@example.com', 'permission_level': 'admin'}
        j = cl.post('/api/vehicles/plan/send-now', json={'day': DAY}).get_json()
        assert j['success'] and j['fail_text'] == '당번 1명'
        assert cl.get(f'/api/vehicles/assign?day={DAY}').get_json()['plan']['dm_failed'] == '당번 1명'
        j2 = cl.post('/api/vehicles/plan/send-now', json={'day': DAY}).get_json()      # 다시 보내기
        assert j2['success'] and j2['fail_text'] == '' and len(calls) == 2
        assert cl.post('/api/vehicles/plan/send-now', json={'day': DAY}).status_code == 409    # 다 받으면 막힘


def test_auto_send_names_duty_failure(db, monkeypatch):
    """16:30 자동 발송 — 당번만 못 받아도 '보냈어요'가 아니라 못 보냈다고 관리자에게."""
    _, car_dm, _ = _env(monkeypatch)
    _failing_send(monkeypatch, [{'duty': 1}])
    monkeypatch.setattr(va, 'next_workday', lambda today=None: DAY)
    monkeypatch.setattr(va, 'assigners', lambda: ['jw@example.com'])
    monkeypatch.setattr(hr, 'is_admin_email', lambda e: True)
    monkeypatch.setattr(hr, 'find_by_email', lambda e: {'slack_id': 'U' + e.split('@')[0].upper()})
    _confirm()
    res = vp.auto_send_held()
    assert res['fail_text'] == '당번 1명'
    assert car_dm and all('못 받은 사람: 당번 1명' in t and '차량 배정 화면에서 다시' in t for _, t in car_dm)
    assert vp.can_send_now(DAY)


def test_combined_send_clears_failed(db, monkeypatch):
    """차와 함께 보낸 날은 차량 배정 결과가 따로 알려 줌 — 일정만 실패 기록은 지운다."""
    _env(monkeypatch)
    _failing_send(monkeypatch, [{'mgr': 1}, {}])
    _confirm()
    vp.send_plan_dms(DAY, by='p@example.com', with_cars=False, only_held=True)
    assert vp.confirmed_info(DAY)['dm_failed'] == '담당자 1명'
    vp.send_plan_dms(DAY, by='p@example.com', with_cars=True)
    assert vp.confirmed_info(DAY)['dm_failed'] == ''


def test_confirm_after_auto_send_records_failed(db, monkeypatch):
    """16:30 뒤 확정(일정만 바로 보냄)에서 당번이 못 받으면 — 차량 배정 화면에서 다시 보낼 수 있게 남김."""
    _env(monkeypatch)
    monkeypatch.setattr(vp, '_past_auto_send', lambda day, now=None: True)
    monkeypatch.setattr(vas, 'commit_plan', lambda parsed, target_date=None, **k: {
        'ok': True, 'dm': {'visit_mgr_sent': 3, 'online_duty_sent': 0, 'online_duty_failed': 1}})
    _confirm()
    assert vp.dm_mode(DAY) == vp.DM_PLAIN
    assert vp.confirmed_info(DAY)['dm_failed'] == '당번 1명' and vp.can_send_now(DAY)


# ── ② U+ 위치 API 만 실패 ────────────────────────────────────────────────
@pytest.fixture
def loc_reset(monkeypatch):
    monkeypatch.setattr(up, '_loc_fail', {'count': 0, 'msg': ''})
    monkeypatch.setattr(up, 'enabled', lambda name='status': True)


def test_car_status_records_location_failure(loc_reset, monkeypatch, caplog):
    monkeypatch.setattr(up, '_pages', lambda name, body, **k: [{'vehicle_number': '12가3456', 'created_at': ''}])
    monkeypatch.setattr(up, '_plate', lambda d: d['vehicle_number'])

    def boom():
        raise up.UplusError('location HTTP 502')
    monkeypatch.setattr(up, '_location_map', boom)
    for _ in range(up.LOC_FAIL_ERROR_AT):
        out = up.car_status()
        assert out and out[0]['lat'] is None                       # 상태는 그대로 받음
    assert 'location HTTP 502' in up.location_error()
    errs = [r for r in caplog.records if r.levelno >= logging.ERROR and '위치 API' in r.getMessage()]
    assert len(errs) == 1 and getattr(errs[0], 'force_alert', False) is True
    monkeypatch.setattr(up, '_location_map', lambda: {'12가3456': (37.5, 127.0)})
    out = up.car_status()
    assert out[0]['lat'] == 37.5 and up.location_error() == ''


def test_now_view_shows_location_error(loc_reset, monkeypatch):
    from dashboard.services import vehicle_api_sync as vs
    monkeypatch.setattr(vs, 'refresh_state', lambda max_age_sec=0: {'saved': 1})
    monkeypatch.setattr(vs, 'states', lambda: {})
    monkeypatch.setattr(vs, 'last_seen', lambda: datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    monkeypatch.setattr(vs, 'company', lambda: (37.6, 126.7))
    monkeypatch.setattr(va, 'fleet', lambda active=True: [])
    monkeypatch.setattr(va, 'car_rows', lambda day: {})
    monkeypatch.setattr(va, '_who_map', lambda: {})
    monkeypatch.setattr(up, 'config_errors', lambda: [])
    assert vs.now_view()['loc_error'] == ''
    up._loc_fail.update(count=1, msg='location HTTP 502')
    v = vs.now_view()
    assert v['error'] == '' and 'U+ 위치 연결' in v['loc_error']
    monkeypatch.setattr(vs, 'refresh_state', lambda max_age_sec=0: {'error': 'x'})   # 상태까지 실패면 원래 error 하나만
    v = vs.now_view()
    assert v['error'] and v['loc_error'] == ''
