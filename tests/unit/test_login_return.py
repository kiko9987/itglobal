"""로그인이 끊겼다 다시 로그인하면 보던 화면으로, 없으면 그룹웨어 홈으로 (11-30 부장님 '항상 프로젝트 화면')."""
from unittest.mock import MagicMock, patch

import pytest
from flask import Blueprint, Flask

from dashboard import auth as A


@pytest.mark.parametrize('raw,want', [
    ('/schedule', '/schedule'),
    ('/schedule?ev=abc&d=2026-12-01', '/schedule?ev=abc&d=2026-12-01'),
    ('/projects', '/projects'),
    ('', ''), (None, ''),
    ('https://evil.example/x', ''),          # 다른 사이트
    ('//evil.example/x', ''),                # 주소창이 다른 사이트로 읽는 모양
    ('/\\evil.example', ''),
    ('/login', ''), ('/login?next=/x', ''), ('/', ''), ('/logout', ''),
    ('/api/schedule', ''), ('/auth/google', ''), ('/static/x.js', ''),
    ('/home\r\nSet-Cookie: x', ''),
])
def test_safe_next(raw, want):
    assert A.safe_next(raw) == want


@pytest.fixture
def app():
    from dashboard.blueprints.auth import auth_bp
    app = Flask(__name__)
    app.secret_key = 'test'
    projects = Blueprint('projects', __name__)
    projects.add_url_rule('/projects', 'project_list', lambda: 'ok')
    app.register_blueprint(projects)
    app.register_blueprint(auth_bp)

    @app.route('/schedule')
    @A.login_required
    def schedule():
        return 'schedule'
    return app


def test_logged_out_page_sends_next(app):
    r = app.test_client().get('/schedule?ev=abc')
    assert r.status_code == 302
    from urllib.parse import urlsplit, parse_qs
    u = urlsplit(r.headers['Location'])
    assert u.path == '/login' and parse_qs(u.query)['next'] == ['/schedule?ev=abc']


def test_login_page_remembers_next_and_logged_in_goes_back(app):
    c = app.test_client()
    page = patch('dashboard.blueprints.auth.render_template', side_effect=lambda t, **kw: f"{t}|{kw.get('login_next')}")
    with patch('dashboard.blueprints.auth.is_oauth_configured', return_value=True), page:
        r = c.get('/login?next=/schedule')
        assert r.status_code == 200 and r.data == b'login.html|/schedule'     # 구글 버튼에 붙일 주소
        with c.session_transaction() as s:
            assert s['login_next'] == '/schedule'
            s['user'] = {'email': 'a@itg-aircon.com', 'name': 'a'}
        assert c.get('/login?next=/schedule').headers['Location'] == '/schedule'
        assert c.get('/login').headers['Location'] == A.HOME_AFTER_LOGIN
        assert c.get('/login?next=https://evil.example').headers['Location'] == A.HOME_AFTER_LOGIN


def _login(c, login_next=None):
    mgr = MagicMock()
    mgr.get_user_info.return_value = ({'email': 'a@itg-aircon.com'}, None)
    um = MagicMock()
    um.authenticate_google_user.return_value = {'email': 'a@itg-aircon.com', 'name': '에이'}
    with c.session_transaction() as s:
        s['oauth_state'] = 'st'
        if login_next is not None:
            s['login_next'] = login_next
    with patch('dashboard.blueprints.auth.is_oauth_configured', return_value=True), \
         patch('dashboard.blueprints.auth.get_google_oauth', return_value=mgr), \
         patch('dashboard.blueprints.auth.user_manager', um):
        return c.get('/auth/callback?state=st&code=x')


def test_callback_returns_to_saved_page(app):
    c = app.test_client()
    r = _login(c, '/schedule')
    assert r.status_code == 302 and r.headers['Location'] == '/schedule'
    with c.session_transaction() as s:
        assert 'login_next' not in s and s['user']['email'] == 'a@itg-aircon.com'


def test_callback_without_saved_page_goes_home(app):
    r = _login(app.test_client())
    assert r.headers['Location'] == A.HOME_AFTER_LOGIN


def test_callback_ignores_unsafe_saved_page(app):
    r = _login(app.test_client(), '//evil.example')
    assert r.headers['Location'] == A.HOME_AFTER_LOGIN
