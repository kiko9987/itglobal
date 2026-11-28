"""관리자 세션 목록·강제 로그아웃(2026-11-28) — 실제 키 접두사(itg_session:)·Flask-Session 0.8 msgpack 으로 읽는지."""
import fnmatch
from unittest.mock import patch

from flask import Flask
from flask_session.base import MsgSpecSerializer

from dashboard.blueprints import monitoring as mon


class FakeRedis:
    def __init__(self):
        self.d = {}

    def scan_iter(self, pattern, count=None):
        return [k for k in list(self.d) if fnmatch.fnmatchcase(k.decode(), pattern)]

    def get(self, k):
        return self.d.get(k if isinstance(k, bytes) else k.encode())

    def ttl(self, k):
        return 600

    def delete(self, k):
        return 1 if self.d.pop(k if isinstance(k, bytes) else k.encode(), None) is not None else 0


def _app():
    app = Flask(__name__)
    app.secret_key = 'test'
    r = FakeRedis()
    ser = MsgSpecSerializer(format='msgpack', app=app)

    class Iface:
        client, key_prefix, serializer = r, 'itg_session:', ser
    for sid, email, ssid in [('aaa', 'kim@itg-aircon.com', 's1'), ('bbb', 'Kim@itg-aircon.com', 's2'),
                             ('ccc', 'lee@itg-aircon.com', 's3')]:
        r.d[f'itg_session:{sid}'.encode()] = ser.encode({'user': {'email': email, 'name': 'x'}, 'session_id': ssid})
    r.d[b'itg_session:broken'] = b'\x00not-msgpack'
    r.d[b'other:zzz'] = ser.encode({'user': {'email': 'kim@itg-aircon.com'}})
    return app, r, Iface


def _call(view, app, iface, *a):
    with app.test_request_context(), patch.object(app, 'session_interface', iface()):
        resp = view.__wrapped__(*a)
        return resp if isinstance(resp, tuple) else (resp, 200)


def test_list_reads_real_prefix_and_msgpack():
    app, r, iface = _app()
    resp, code = _call(mon.get_all_sessions, app, iface)
    body = resp.get_json()
    assert code == 200 and body['total_count'] == 3          # 깨진 것·다른 접두사는 빠짐
    assert sorted(s['session_id'] for s in body['sessions']) == ['aaa', 'bbb', 'ccc']


def test_force_logout_one_session_revokes_socket():
    app, r, iface = _app()
    with patch('dashboard.utils.socket_session_guard.revoke_session') as rv:
        resp, code = _call(mon.force_logout_session, app, iface, 'aaa')
    assert code == 200 and b'itg_session:aaa' not in r.d
    rv.assert_called_once_with('s1')
    resp, code = _call(mon.force_logout_session, app, iface, 'nope')
    assert code == 404


def test_logout_all_sessions_of_user_case_insensitive():
    app, r, iface = _app()
    with patch('dashboard.utils.socket_session_guard.revoke_session'):
        resp, code = _call(mon.logout_user_all_sessions, app, iface, 'kim@itg-aircon.com')
    assert resp.get_json()['deleted_count'] == 2
    assert b'itg_session:ccc' in r.d and b'other:zzz' in r.d   # 다른 사람·다른 접두사는 그대로
