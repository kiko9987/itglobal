from dashboard.services import visit_plan as vp, vehicle_assign as va


def test_assign_editors(monkeypatch):
    from dashboard.services import hr
    monkeypatch.setattr(hr, 'is_admin_email', lambda e: e == 'boss@example.com')
    monkeypatch.setattr(va, 'assign_editors', lambda: ['helper@example.com'])
    assert va.can_assign('boss@example.com') and va.can_assign('Helper@example.com') and not va.can_assign('x@example.com')
