"""리드 상태 변경 감사 로그 (11-29)."""
from flask import Flask

from dashboard.services import lead_service as ls


def _repo(monkeypatch):
    logs = []

    class R:
        def log_action(self, *a, **k):
            logs.append((a, k))
    import dashboard.utils.user_database as udb
    monkeypatch.setattr(udb, 'get_audit_repository', lambda: R())
    return logs


def test_logs_change_with_user_and_path(monkeypatch):
    logs = _repo(monkeypatch)
    app = Flask('t'); app.secret_key = 't'
    with app.test_request_context('/api/leads/L-1/status', method='PUT'):
        from flask import session
        session['user'] = {'email': 'mw@itg-aircon.com'}
        ls._audit_lead_status('L-1', '방문 완료', '공사 확정')
    (a, k), = logs
    assert a == ('mw@itg-aircon.com', 'LEAD_STATUS')
    assert k['project_code'] == 'L-1' and k['old_value'] == '방문 완료' and k['new_value'] == '공사 확정'
    assert '/api/leads/L-1/status' in k['details']


def test_no_log_when_same_and_system_without_request(monkeypatch):
    logs = _repo(monkeypatch)
    ls._audit_lead_status('L-1', '공사 확정', '공사 확정')
    assert logs == []
    ls._audit_lead_status('L-1', 'nan', '상담 대기')
    (a, k), = logs
    assert a[0] == 'system' and k['old_value'] == '' and "'빈칸' → '상담 대기'" in k['details']
