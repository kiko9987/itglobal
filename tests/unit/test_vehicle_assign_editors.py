from datetime import datetime
from dashboard.services import visit_plan as vp, vehicle_assign as va


def test_past_auto_send(monkeypatch):
    # 11-25(수) 16:51 확정 → 다음 근무일 11-26 의 16:30 자동 발송은 이미 지남
    assert vp._past_auto_send('2026-11-26', datetime(2026, 11, 25, 16, 51))
    assert not vp._past_auto_send('2026-11-26', datetime(2026, 11, 25, 16, 29))
    assert not vp._past_auto_send('2026-11-27', datetime(2026, 11, 25, 17, 0))     # 모레 일정은 내일 16:30 에
    assert vp._past_auto_send('2026-11-26', datetime(2026, 11, 26, 8, 0))          # 당일


def test_assign_editors(monkeypatch):
    from dashboard.services import hr
    monkeypatch.setattr(hr, 'is_admin_email', lambda e: e == 'boss@example.com')
    monkeypatch.setattr(va, 'assign_editors', lambda: ['helper@example.com'])
    assert va.can_assign('boss@example.com') and va.can_assign('Helper@example.com') and not va.can_assign('x@example.com')


def test_past_auto_send_monday_plan_confirmed_on_sunday():
    """11-29 점검 — 월요일 일정의 자동 발송은 토요일 16:30. 일요일 16:30 전에 확정해도 이미 지난 것으로 봐 바로 보냄."""
    from datetime import datetime
    from dashboard.services import visit_plan as vp
    assert vp._past_auto_send('2026-11-30', datetime(2026, 11, 29, 10, 0))          # 일요일 오전 → 월요일 일정
    assert vp._past_auto_send('2026-11-30', datetime(2026, 11, 28, 16, 30))         # 토요일 16:30
    assert not vp._past_auto_send('2026-11-30', datetime(2026, 11, 28, 16, 29))
    assert not vp._past_auto_send('2026-12-01', datetime(2026, 11, 29, 20, 0))      # 화요일 일정은 월요일 16:30 에
