"""그룹웨어 견적 단가표 화면·API(견적서 0단계, 12-02) — 관리자만, 저장·버전 충돌·사용 시작. 임시 DB만 쓴다."""
import pytest
from flask import Flask

from dashboard.services import estimates as est
from dashboard.services import groupware as gw
from dashboard.services import hr

ADMIN = {'email': 'gw-admin@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
STAFF = {'email': 'staff@itg-aircon.com', 'name': '김직원', 'permission_level': 'user'}


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, est):
        monkeypatch.setattr(mod, '_db', lambda: d)
        if hasattr(mod, '_table_ready'):
            monkeypatch.setattr(mod, '_table_ready', False)
    monkeypatch.delenv('EST_PRICE_EDITORS', raising=False)
    monkeypatch.delenv('EST_PRICE_ACTIVATORS', raising=False)
    return d


@pytest.fixture
def client(db, monkeypatch):
    import dashboard.auth as auth
    from flask import Blueprint
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    from dashboard.blueprints.groupware import groupware_bp
    from dashboard.blueprints.hr import hr_bp
    from dashboard.blueprints.gw_estimates import gw_estimates_bp
    app = Flask('t')
    app.secret_key = 't'
    app.register_blueprint(groupware_bp)
    app.register_blueprint(hr_bp)
    app.register_blueprint(gw_estimates_bp)
    a = Blueprint('auth', __name__)
    a.add_url_rule('/login', 'login_page', lambda: 'login')
    app.register_blueprint(a)
    gw.set_open_all(True, 'gw-admin@itg-aircon.com')
    with est._conn() as conn:
        est.import_book(conn, {'source_key': 'import:t:lg', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12',
                               'title': 'LG 엘림 12월'},
                        [{'model': 'TW0722Y2SR', 'kind': '싱글원형', 'list_price': 3026100, 'buy_price': 1970000,
                          'buy_vat_included': 1}], '시험')
        est.import_keyed(conn, 'est_sale_rate', [{'source_key': 'r1', 'item_code': 'drain', 'name': '드레인',
                                                  'unit': '대', 'price': 100000}], '시험')
        est.import_keyed(conn, 'est_labor_item', [{'source_key': 'l1', 'trade': '천싱', 'name': '배관', 'spec': '12',
                                                   'unit': 'm', 'price': 22000}], '시험')
    return app.test_client()


def _login(client, user):
    with client.session_transaction() as s:
        s.clear()
        s['user'] = dict(user)


def test_staff_and_field_blocked(client):
    _login(client, STAFF)
    assert client.get('/api/estimates/prices/meta').status_code == 403
    assert client.post('/api/estimates/prices/items/1/edit', json={'changes': {'note': 'x'}, 'version': 1}).status_code == 403
    assert client.post('/api/estimates/prices/books/1/activate', json={}).status_code == 403
    r = client.get('/estimates/prices')
    assert r.status_code == 302 and r.headers['Location'].endswith('/home')
    _login(client, dict(ADMIN, gw_field=True))         # 현장 세션은 관리자 등급이어도 못 봄
    assert client.get('/api/estimates/prices/meta').status_code in (302, 403)


def test_admin_reads_and_edits(client):
    _login(client, ADMIN)
    j = client.get('/api/estimates/prices/meta').get_json()
    assert j['success'] and j['can_activate'] and len(j['books']) == 1 and j['default_discount_pct'] == 5.0
    bid = j['books'][0]['id']
    b = client.get(f'/api/estimates/prices/books/{bid}').get_json()
    it = b['items'][0]
    assert it['sale'] == 1872000 and it['cost'] == 1790909
    r = client.post(f'/api/estimates/prices/items/{it["id"]}/edit', json={'changes': {'buy_price': '2,000,000'}, 'version': 1})
    assert r.get_json() == {'success': True, 'changed': 1}
    r = client.post(f'/api/estimates/prices/items/{it["id"]}/edit', json={'changes': {'buy_price': '1'}, 'version': 1})
    assert r.status_code == 409 and r.get_json()['stale']
    r = client.post(f'/api/estimates/prices/items/{it["id"]}/edit', json={'changes': {'buy_price': '많이'}, 'version': 2})
    assert r.status_code == 400 and '숫자' in r.get_json()['message']
    assert client.post(f'/api/estimates/prices/items/{it["id"]}/edit', json={'changes': 'x'}).status_code == 400
    assert client.post('/api/estimates/prices/items/999/edit', json={'changes': {'note': 'x'}, 'version': 1}).status_code == 404
    log = client.get(f'/api/estimates/prices/log?tbl=est_price_item&row={it["id"]}').get_json()['rows']
    assert log[0]['actor'] == '고광일' and log[0]['after'] == '2000000'
    assert client.get('/api/estimates/prices/log?tbl=users').status_code == 400


def test_admin_activate_copy_rates_labor(client):
    _login(client, ADMIN)
    bid = client.get('/api/estimates/prices/meta').get_json()['books'][0]['id']
    assert client.post(f'/api/estimates/prices/books/{bid}/activate', json={}).get_json()['success']
    it = client.get(f'/api/estimates/prices/books/{bid}').get_json()['items'][0]
    r = client.post(f'/api/estimates/prices/items/{it["id"]}/edit', json={'changes': {'note': 'x'}, 'version': 1})
    assert r.status_code == 400 and '복사' in r.get_json()['message']
    r = client.post(f'/api/estimates/prices/books/{bid}/copy', json={'title': '1월', 'base_month': '2027-01'}).get_json()
    assert r['success'] and r['book_id'] != bid
    rate = client.get('/api/estimates/prices/rates').get_json()['rows'][0]
    assert client.post(f'/api/estimates/prices/rates/{rate["id"]}/edit',
                       json={'changes': {'status': 'confirmed'}, 'version': 1}).get_json()['changed'] == 1
    lab = client.get('/api/estimates/prices/labor').get_json()['rows'][0]
    assert client.post(f'/api/estimates/prices/labor/{lab["id"]}/edit',
                       json={'changes': {'price': '23,000'}, 'version': 1}).get_json()['changed'] == 1


def test_activators_env_only_activates(client, monkeypatch):
    monkeypatch.setenv('EST_PRICE_EDITORS', 'staff@itg-aircon.com')
    _login(client, STAFF)
    j = client.get('/api/estimates/prices/meta').get_json()
    assert j['success'] and j['can_activate'] is False
    assert client.post(f'/api/estimates/prices/books/{j["books"][0]["id"]}/activate', json={}).status_code == 403


def test_menu_admin_only():
    nav_admin = gw.build_nav('/estimates/prices', 'admin')
    nav_staff = gw.build_nav('/home', 'user')
    hrefs = lambda nav: {c['href'] for a in nav['areas'] for c in a['children']}  # noqa: E731
    assert '/estimates/prices' in hrefs(nav_admin) and '/estimates/prices' not in hrefs(nav_staff)
    assert any(i['href'] == '/estimates/prices' and i['active'] for i in nav_admin['items'])


def test_plain_value_error_is_500_not_400(client, monkeypatch):
    """화면용 PriceError 만 400 — 코드 버그 ValueError 는 로그와 함께 500(내부 문구가 화면에 새지 않게)."""
    _login(client, ADMIN)
    monkeypatch.setattr(est, 'update_labor_item', lambda *a: int('x'))
    r = client.post('/api/estimates/prices/labor/1/edit', json={'changes': {'price': '1'}, 'version': 1})
    assert r.status_code == 500 and 'invalid literal' not in r.get_json()['message']
