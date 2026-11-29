# -*- coding: utf-8 -*-
"""모니터 여러 대에 띄워 두기(11-29 부장님) — 하루 한 번 로그인 · 화면별 앱 설치 정보."""
from datetime import datetime, timedelta

import pytest
from flask import Flask, session

from dashboard import auth


# ── 하루 한 번 로그인 ─────────────────────────────────────────────────
def test_workday_resets_at_4am():
    d = datetime(2026, 11, 30)
    assert auth.session_workday(d.replace(hour=3, minute=59)) == datetime(2026, 11, 29).date()
    assert auth.session_workday(d.replace(hour=4)) == d.date()
    assert auth.session_workday(d.replace(hour=23, minute=59)) == d.date()


class _DB:
    def get_user_by_email(self, email):
        return {'email': email, 'is_active': True, 'permission_level': 'viewer'}


@pytest.fixture
def ctx(monkeypatch):
    monkeypatch.setattr(auth, 'get_user_database', lambda: _DB())
    app = Flask(__name__)
    app.secret_key = 'test'

    def run(login_time, login_at=None, now=None, field=False):
        with app.test_request_context('/api/x', method='POST', json={}):
            session['user'] = {'email': 'a@itg-aircon.com', 'name': '가', 'permission_level': 'viewer'}
            if field:
                session['user']['gw_field'] = True
            session['login_time'] = login_time.isoformat()
            if login_at:
                session['login_at'] = login_at.isoformat()
            if now:
                monkeypatch.setattr(auth, 'datetime', type('D', (datetime,), {'now': staticmethod(lambda: now)}))
            out = auth._validate_session()
            return out, dict(session)
    return run


def test_open_window_keeps_login_all_day(ctx):
    # 아침 8시 로그인 → 화면이 30분마다 연장(login_time 갱신) → 저녁 9시에도 그대로
    out, s = ctx(login_time=datetime(2026, 11, 30, 20, 40), login_at=datetime(2026, 11, 30, 8, 0),
                 now=datetime(2026, 11, 30, 21, 0))
    assert out is None and s['login_at'].startswith('2026-11-30T08:00')


def test_login_ends_after_4am(ctx):
    out, s = ctx(login_time=datetime(2026, 12, 1, 3, 50), login_at=datetime(2026, 11, 30, 8, 0),
                 now=datetime(2026, 12, 1, 4, 5))
    assert out is not None and out[1] == 401 and 'user' not in s
    # 밤 11시 로그인 → 자정 넘어 새벽 1시에도 그대로(4시 전은 전날)
    out, _ = ctx(login_time=datetime(2026, 12, 1, 0, 50), login_at=datetime(2026, 11, 30, 23, 0),
                 now=datetime(2026, 12, 1, 1, 0))
    assert out is None


def test_first_request_marks_login_day(ctx):
    now = datetime(2026, 11, 30, 9, 0)
    out, s = ctx(login_time=now - timedelta(minutes=1), now=now)
    assert out is None and s['login_at'] == (now - timedelta(minutes=1)).isoformat()


def test_closed_windows_still_end_after_4h(ctx):
    now = datetime(2026, 11, 30, 15, 0)
    out, _ = ctx(login_time=now - timedelta(hours=5), login_at=now - timedelta(hours=5), now=now)
    assert out is not None and out[1] == 401


def test_field_phone_session_not_day_capped(ctx, monkeypatch):
    import dashboard.services.gw_login as gl
    monkeypatch.setattr(gl, 'field_session_valid', lambda u: True)
    out, _ = ctx(login_time=datetime(2026, 12, 1, 4, 30), login_at=datetime(2026, 11, 30, 8, 0),
                 now=datetime(2026, 12, 1, 5, 0), field=True)
    assert out is None


def test_interceptor_pings_instead_of_idle_logout():
    import os
    p = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard', 'src', 'js', 'utils', 'authInterceptor.js')
    src = open(p, encoding='utf-8').read()
    assert 'KEEPALIVE_MS = 30 * 60 * 1000' in src and "originalFetch('/api/auth/ping'" in src
    assert 'session-warning-banner' not in src and 'mousedown' not in src     # 손 안 대도 끊지 않음


# ── 화면별 앱 ─────────────────────────────────────────────────────────
def test_manifest_url_per_page():
    from dashboard.blueprints.groupware import web_app_manifest_url, web_app_short_name, field_path_allowed
    assert web_app_manifest_url('/schedule') == '/manifest-schedule.webmanifest'
    assert web_app_manifest_url('/projects') == '/manifest-projects.webmanifest'
    assert web_app_manifest_url('/projects/R1234') == '/manifest-projects.webmanifest'
    assert web_app_manifest_url('/projectsx') == '/manifest.webmanifest'
    assert web_app_manifest_url('/home') == '/manifest.webmanifest'
    assert web_app_short_name('/schedule') == '일정' and web_app_short_name('/home') == ''
    assert field_path_allowed('GET', '/manifest-schedule.webmanifest')


@pytest.mark.parametrize('url,app_id,start,name', [
    ('/manifest.webmanifest', '/home', '/home', '아이티글로벌'),
    ('/manifest-schedule.webmanifest', '/schedule', '/schedule', '일정'),
    ('/manifest-projects.webmanifest', '/projects', '/projects', '프로젝트'),
])
def test_manifests_are_separate_apps(url, app_id, start, name):
    from dashboard.blueprints.groupware import groupware_bp
    app = Flask(__name__, static_folder='../../dashboard/static')
    app.register_blueprint(groupware_bp)
    r = app.test_client().get(url)
    assert r.status_code == 200 and r.mimetype == 'application/manifest+json'
    m = r.get_json(force=True)
    assert (m['id'], m['start_url'], m['short_name'], m['scope']) == (app_id, start, name, '/')


@pytest.mark.parametrize('url,name', [('/manifest-schedule.webmanifest', 'schedule'),
                                      ('/manifest-projects.webmanifest', 'projects')])
def test_page_apps_have_badge_icons(url, name):
    import os
    import struct
    from dashboard.blueprints.groupware import groupware_bp
    app = Flask(__name__, static_folder='../../dashboard/static')
    app.register_blueprint(groupware_bp)
    m = app.test_client().get(url).get_json(force=True)
    srcs = {i['sizes']: i['src'] for i in m['icons']}
    root = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard', 'static', 'images')
    for size in ('512', '192', '180'):
        assert srcs[f'{size}x{size}'].startswith(f'/static/images/app-{name}-{size}.png?v=')
    for size in (512, 192, 180, 32):
        with open(os.path.join(root, f'app-{name}-{size}.png'), 'rb') as fh:
            head = fh.read(24)
        assert head[:8] == b'\x89PNG\r\n\x1a\n' and struct.unpack('>II', head[16:24]) == (size, size)
