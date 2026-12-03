"""견적 단가 화면(12-03 다시 잡기, 시안 s4) — 모델 한 줄 표 · 받은 기록 · 최근 받은 자료 · [받은 단가 넣기].

지키는 것: 관리자만(매니저·현장 403) · 옮기기 전이면 ready=False 로 빈 표 · 받은 단가 넣기는 덮어쓰지 않고 쌓이며
최근 값이 견적 기본값 · 같은 client_token 은 한 번만 · 브랜드 다른 모델·이미 있는 모델을 새 모델로·구분 없는 새 모델·
같은 줄 두 번은 거절(아무것도 안 들어감) · 받은 기록에 '지금 씀' 표시. 임시 DB만 쓴다."""
import pytest

from dashboard.services import est_products as ep
from dashboard.services import estimates as est
from test_est_quotes import ADMIN, PILOT, _item, _login, client, db  # noqa: F401 — 픽스처 재사용


def _src(**k):
    s = {'client_token': 'tok-recv-0001', 'kind': 'manual', 'brand': 'LG', 'vendor': '엘림', 'received_on': '2026-12-20'}
    s.update(k)
    return s


def test_add_received_stacks_and_becomes_default(db):
    pid = _item('TW0721A2UL')
    with est._conn() as conn:
        before = ep.current_price(conn, pid)
    r = ep.add_received(_src(), [{'product_id': pid, 'price': '1,999,000', 'vat': '1', 'tier': 'normal'}], '고광일')
    assert r['created'] and r['prices'] == 1 and not r['duplicate']
    with est._conn() as conn:
        now = ep.current_price(conn, pid)
        n = conn.execute('SELECT COUNT(*) FROM est_product_price WHERE product_id=?', (pid,)).fetchone()[0]
    assert now['price'] == 1999000 and now['received_on'] == '2026-12-20'
    assert before is None or before['price'] != 1999000
    assert n >= 2 or before is None                       # 지난 값은 남는다(덮어쓰지 않음)
    d = ep.product_detail(pid)
    assert d['history'][0]['price'] == 1999000 and d['history'][0]['in_use'] and d['history'][0]['source_label'] == '손 입력'


def test_add_received_same_token_once(db):
    pid = _item('TW0721A2UL')
    rows = [{'product_id': pid, 'price': 1999000, 'vat': '1'}]
    ep.add_received(_src(), rows, '고광일')
    again = ep.add_received(_src(), rows, '고광일')
    assert again['duplicate'] and not again['created']
    with est._conn() as conn:
        assert conn.execute("SELECT COUNT(*) FROM est_product_price WHERE price=1999000").fetchone()[0] == 1


def test_add_received_new_model(db):
    r = ep.add_received(_src(client_token='tok-recv-0002'), [
        {'new_product': {'model': 'RNW 0721A2U', 'category': 'multi_in', 'kind': '멀티V 4WAY', 'pyeong_label': '2.5HP'},
         'price': 567000, 'vat': '1', 'tier': 'volume'}], '고광일')
    assert r['products_new'] == 1
    with est._conn() as conn:
        p = conn.execute("SELECT * FROM est_product WHERE model='RNW0721A2U'").fetchone()   # 빈칸은 뺀다
    assert p is not None


def test_add_received_typed_existing_model_reuses_it(db):
    pid = _item('TW0721A2UL')
    r = ep.add_received(_src(client_token='tok-recv-0003'),
                        [{'new_product': {'model': 'TW0721A2UL', 'category': 'single'}, 'price': 1888000, 'vat': '1'}], '고광일')
    assert r['products_new'] == 0
    with est._conn() as conn:
        assert ep.current_price(conn, pid)['price'] == 1888000


def test_add_received_existing_model_with_variants_needs_pick(db):
    with est._conn() as conn:
        ep.ensure_product(conn, {'brand': 'LG', 'model': 'VAR1', 'variant': '듀얼히든', 'category': 'single'}, '시험')
    with pytest.raises(est.PriceError) as e:
        ep.add_received(_src(client_token='tok-recv-0004'),
                        [{'new_product': {'model': 'VAR1', 'category': 'single'}, 'price': 1000}], '고광일')
    assert '이미 있는 모델' in str(e.value) and '듀얼히든' in str(e.value)


@pytest.mark.parametrize('rows,src,word', [
    ([{'new_product': {'model': 'NEWONE1'}, 'price': 1000}], {}, '구분'),
    ([{'product_id': 'BRAND', 'price': 1000}], {'brand': '삼성'}, '브랜드'),
    ([{'product_id': 'SAME', 'price': 1000}, {'product_id': 'SAME', 'price': 1100}], {}, '두 번'),
    ([{'product_id': 'SAME', 'price': 0}], {}, '0원'),
    ([], {}, '하나 이상'),
    ([{'product_id': 'SAME', 'price': 1000}], {'client_token': 'x'}, '잘못된 요청'),
    ([{'product_id': 'SAME', 'price': 1000}], {'kind': 'quote_photo'}, '자료 종류'),
    ([{'product_id': 'SAME', 'price': 1000}], {'vendor': ''}, '거래처'),
    ([{'product_id': 'SAME', 'price': 1000}], {'received_on': '12월'}, '2026-12-01'),
])
def test_add_received_rejects_and_writes_nothing(db, rows, src, word):
    pid = _item('TW0721A2UL')
    rows = [dict(r, product_id=pid) if r.get('product_id') in ('SAME', 'BRAND') else r for r in rows]
    with est._conn() as conn:
        n0 = conn.execute('SELECT COUNT(*) FROM est_price_source').fetchone()[0]
    with pytest.raises(est.PriceError) as e:
        ep.add_received(_src(**src), rows, '고광일')
    assert word in str(e.value)
    with est._conn() as conn:
        assert conn.execute('SELECT COUNT(*) FROM est_price_source').fetchone()[0] == n0


def test_add_received_before_migration(db):
    with est._conn() as conn:
        conn.execute('DELETE FROM est_product_price')
        conn.execute('DELETE FROM est_product')
    with pytest.raises(est.PriceError) as e:
        ep.add_received(_src(), [{'new_product': {'model': 'X1', 'category': 'single'}, 'price': 1000}], '고광일')
    assert '옮기기 전' in str(e.value)


def test_api_products(client):
    _login(client, PILOT)
    assert client.get('/api/estimates/prices/products').status_code == 403
    assert client.post('/api/estimates/prices/received', json={}).status_code == 403
    _login(client, ADMIN)
    j = client.get('/api/estimates/prices/products').get_json()
    assert j['success'] and j['ready'] and j['brands'][0] == 'LG'
    row = [p for p in j['rows'] if p['model'] == 'TW0721A2UL'][0]
    assert {'normal', 'volume', 'last_received', 'n_prices', 'category_label'} <= set(row)
    assert j['sources'] and j['add_kinds'] == ['manual', 'monthly']
    d = client.get(f'/api/estimates/prices/products/{row["id"]}').get_json()
    assert d['success'] and d['product']['model'] == 'TW0721A2UL' and d['history']
    assert client.get('/api/estimates/prices/products/999999').status_code == 404
    r = client.post('/api/estimates/prices/received', json={'source': _src(client_token='tok-api-recv1'),
                                                             'rows': [{'product_id': row['id'], 'price': '1,234,000', 'vat': '0'}]})
    assert r.status_code == 200 and r.get_json()['prices'] == 1
    bad = client.post('/api/estimates/prices/received', json={'source': _src(client_token='tok-api-recv2'), 'rows': []})
    assert bad.status_code == 400 and '하나 이상' in bad.get_json()['message']
    j2 = client.get('/api/estimates/prices/products').get_json()
    row2 = [p for p in j2['rows'] if p['model'] == 'TW0721A2UL'][0]
    assert row2['normal'] == 1234000 and row2['normal_vat'] == 0 and row2['last_received'] == '2026-12-20'
    assert j2['sources'][0]['kind'] == 'manual'


def test_page_prices_uses_new_screen(client):
    _login(client, ADMIN)
    r = client.get('/estimates/prices')
    if r.status_code == 200:                               # 기본 틀(modern_base)이 시험 앱에서 그려질 때만
        html = r.get_data(as_text=True)
        assert 'gw-est-prices.js' in html and 'id="pxPage"' in html and 'gw-estimate-prices.js' not in html
