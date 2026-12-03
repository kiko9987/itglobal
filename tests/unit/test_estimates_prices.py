"""견적서 0단계 단가표(12-02) — 계산 규칙(설계 2-3)·넣기 중복 방지·고치기·판 복사·사용 시작. 임시 DB만 쓴다."""
import sqlite3

import pytest

from dashboard.services import estimates as est


# ── 계산 규칙 ──
@pytest.mark.parametrize('vendor, pct, want', [
    (1970000, 5, 1872000),      # 1,871,500 → 천 원 올림
    (1330000, 5, 1264000),      # 1,263,500
    (800000, 5, 760000),        # 나누어떨어지면 그대로
    (1550000, 5, 1473000),      # 삼한 AC090BS4PBH7SY
    (1000, 5, 1000),            # 950 → 1,000
    (1970000, 0, 1970000),
    (1970000, 10, 1773000),
    (1970000, 2.5, 1921000),    # 1,920,750
    ('1,970,000', 5, 1872000),  # 글자로 온 값
])
def test_sale_price(vendor, pct, want):
    assert est.sale_price(vendor, pct) == want


def test_sale_price_default_discount_is_5():
    assert est.DEFAULT_DISCOUNT_PCT == 5.0
    assert est.sale_price(1970000) == 1872000
    assert est.sale_price(1970000, None) == 1872000


@pytest.mark.parametrize('vendor', [None, '', 0, -1, 'abc', float('nan'), True])
def test_sale_price_unknown_is_none_not_zero(vendor):
    assert est.sale_price(vendor) is None


@pytest.mark.parametrize('pct', [-1, 100, 150, 'x'])
def test_sale_price_bad_discount(pct):
    with pytest.raises(est.PriceError):
        est.sale_price(1000000, pct)


@pytest.mark.parametrize('vendor, vat, want', [
    (1970000, True, 1790909),   # 1,790,909.09
    (1100000, True, 1000000),
    (1155, True, 1050),
    (1, True, 1),               # 0.909 → 1 (반올림)
    (1562970, False, 1562970),  # VAT 별도로 받은 값은 그대로
])
def test_cost_price(vendor, vat, want):
    assert est.cost_price(vendor, vat) == want


@pytest.mark.parametrize('vendor, vat', [(None, True), (0, True), (-5, True), (1000000, None), ('', True)])
def test_cost_price_unknown(vendor, vat):
    assert est.cost_price(vendor, vat) is None      # 모름 — 0 이 아님


def test_parse_won_and_pyeong():
    assert est.parse_won('3,026,100') == 3026100
    assert est.parse_won('₩ 1,000원') == 1000
    assert est.parse_won(7965100.000000001) == 7965100
    assert est.parse_won('') is None and est.parse_won('-') is None and est.parse_won(None) is None
    assert est.parse_won('-30000', allow_negative=True) == -30000
    with pytest.raises(est.PriceError):
        est.parse_won('-30000')
    with pytest.raises(est.PriceError):
        est.parse_won('삼십만')
    assert est.parse_pyeong('18평') == 18 and est.parse_pyeong('30_(4등급/3상)') == 30
    assert est.parse_pyeong('1Way / 6') == 1      # 첫 숫자 — 표23 처럼 '방향 / 평' 은 넣기 스크립트가 따로 뽑는다
    assert est.parse_pyeong('17+6') == 17 and est.parse_pyeong(23) == 23.0 and est.parse_pyeong('블랙') is None


def test_permissions_one_place(monkeypatch):
    monkeypatch.delenv('EST_PRICE_EDITORS', raising=False)
    monkeypatch.delenv('EST_PRICE_ACTIVATORS', raising=False)
    assert est.can_edit_prices({'permission_level': 'admin'})
    assert est.can_activate_books({'permission_level': 'super_admin'})
    assert not est.can_edit_prices({'permission_level': 'user', 'email': 'a@itg-aircon.com'})
    assert not est.can_edit_prices({'permission_level': 'admin', 'gw_field': True})
    assert not est.can_edit_prices(None)
    monkeypatch.setenv('EST_PRICE_ACTIVATORS', 'A@itg-aircon.com, b@itg-aircon.com')
    assert est.can_activate_books({'permission_level': 'user', 'email': 'a@itg-aircon.com'})
    assert not est.can_edit_prices({'permission_level': 'user', 'email': 'a@itg-aircon.com'})


# ── DB ──
@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(est, '_db', lambda: d)
    monkeypatch.setattr(est, '_table_ready', False)
    return d


def _book(key='import:t:1', **kw):
    b = {'source_key': key, 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12', 'scope': 'single',
         'title': 'LG 엘림 12월'}
    b.update(kw)
    return b


ITEMS = [
    {'category': 'single', 'kind': '싱글원형', 'pyeong': 18, 'pyeong_label': '18평', 'model': 'TW0722Y2SR',
     'list_price': 3026100, 'buy_price': 1970000, 'buy_vat_included': 1},
    {'category': 'single', 'kind': '싱글 일반', 'model': 'TQ0232U2S', 'list_price': 1174800, 'buy_price': None,
     'buy_vat_included': 1},
]


def _import(db, key='import:t:1', items=ITEMS, **kw):
    with est._conn() as conn:
        return est.import_book(conn, _book(key, **kw), items, '넣기 스크립트')


def test_import_is_idempotent_and_commits(db):
    r1 = _import(db)
    r2 = _import(db)
    assert r1['created'] and r1['items'] == 2
    assert not r2['created'] and r2['book_id'] == r1['book_id'] and r2['items'] == 2
    # 새 연결로 읽어도 남아 있어야 한다(커밋 빠짐 방지)
    c = sqlite3.connect(db.db_path)
    assert c.execute('SELECT COUNT(*) FROM est_price_item').fetchone()[0] == 2
    assert c.execute('SELECT COUNT(*) FROM est_price_book').fetchone()[0] == 1
    assert est.summary(c) == {'books': 1, 'items': 2, 'rates': 0, 'labor': 0}


def test_summary_does_not_create_tables(tmp_path):
    p = tmp_path / 'empty.db'
    sqlite3.connect(p).close()
    ro = sqlite3.connect(f'file:{p}?mode=ro', uri=True)
    assert est.summary(ro) == {'books': 0, 'items': 0, 'rates': 0, 'labor': 0}


def test_get_book_sale_and_cost_unknown(db):
    bid = _import(db)['book_id']
    g = est.get_book(bid)
    a, b = g['items']
    assert g['book']['discount_pct'] == 5.0
    assert a['sale'] == 1872000 and a['cost'] == 1790909
    assert b['sale'] is None and b['cost'] is None          # 거래처 판매가 없음 → 모름


def test_cost_unknown_when_vat_unknown(db):
    bid = _import(db, items=[{'model': 'X', 'buy_price': 1100000, 'buy_vat_included': None}])['book_id']
    it = est.get_book(bid)['items'][0]
    assert it['cost'] is None and it['sale'] == 1045000


def test_multi_rows_have_no_sale_rule(db):
    bid = _import(db, items=[{'category': 'multi_in', 'model': 'AM072CN2DBH1', 'list_price': 998800,
                              'buy_price': 642000, 'buy_vat_included': 1}])['book_id']
    it = est.get_book(bid)['items'][0]
    assert it['sale'] is None and it['cost'] == 583636     # 멀티 판매 규칙은 아직 안 정함(설계 Q1)


def test_update_item_logs_and_version(db):
    bid = _import(db)['book_id']
    it = est.get_book(bid)['items'][1]
    assert est.update_item(it['id'], {'buy_price': '800,000', 'note': '확인'}, it['version'], '고광일') == 2
    it2 = est.get_book(bid)['items'][1]
    assert it2['buy_price'] == 800000 and it2['version'] == 2 and it2['sale'] == 760000
    log = est.recent_log('est_price_item', it['id'])
    assert {(x['field'], x['before'], x['after'], x['actor']) for x in log} == {
        ('buy_price', None, '800000', '고광일'), ('note', '', '확인', '고광일')}
    with pytest.raises(est.StaleVersion):
        est.update_item(it['id'], {'note': '또'}, 1, '고광일')
    assert est.update_item(it['id'], {'note': '확인'}, 2, '고광일') == 0     # 같은 값이면 안 씀


def test_update_item_rejects_bad_values(db):
    bid = _import(db)['book_id']
    it = est.get_book(bid)['items'][0]
    for ch in ({'buy_price': '삼백'}, {'buy_price': -1}, {'category': 'x'}, {'nope': 1}, {'note': 'x' * 201}):
        with pytest.raises(est.PriceError):
            est.update_item(it['id'], ch, it['version'], 'k')
    with pytest.raises(LookupError):
        est.update_item(999, {'note': 'x'}, 1, 'k')


def test_update_pyeong_label_reparses(db):
    bid = _import(db)['book_id']
    it = est.get_book(bid)['items'][0]
    est.update_item(it['id'], {'pyeong_label': '25평'}, it['version'], 'k')
    assert est.get_book(bid)['items'][0]['pyeong'] == 25


def test_activate_copy_and_draft_only_edits(db):
    old = _import(db, 'import:t:old', base_month='2026-11')['book_id']
    new = _import(db, 'import:t:new')['book_id']
    other_vendor = _import(db, 'import:t:carrier', brand='캐리어', vendor='캐리어 도매')['book_id']
    est.activate_book(old, '고광일')
    est.activate_book(other_vendor, '고광일')
    r = est.activate_book(new, '고광일')
    assert r['retired'] == [old]
    st = {b['id']: b['status'] for b in est.list_books()}
    assert st == {old: 'retired', new: 'active', other_vendor: 'active'}
    with pytest.raises(est.PriceError):
        est.activate_book(new, '고광일')
    it = est.get_book(new)['items'][0]
    with pytest.raises(est.PriceError):           # 사용 중인 판은 복사해서 고친다
        est.update_item(it['id'], {'buy_price': 1}, it['version'], 'k')
    cid = est.copy_book(new, '고광일', base_month='2027-01')
    c = est.get_book(cid)
    assert c['book']['status'] == 'draft' and c['book']['copied_from'] == new and c['book']['base_month'] == '2027-01'
    assert [i['model'] for i in c['items']] == ['TW0722Y2SR', 'TQ0232U2S']
    assert est.update_item(c['items'][0]['id'], {'buy_price': 2000000}, 1, 'k') == 1
    assert est.get_book(new)['items'][0]['buy_price'] == 1970000          # 원래 판은 그대로
    with pytest.raises(est.PriceError):
        est.copy_book(new, 'k', base_month='2027-13')


def test_activate_needs_month_and_rows(db):
    empty = _import(db, 'import:t:empty')['book_id']
    with est._conn() as conn:                       # 쓰는 줄이 하나도 없는 판
        conn.execute('UPDATE est_price_item SET active=0 WHERE book_id=?', (empty,))
    with pytest.raises(est.PriceError):
        est.activate_book(empty, 'k')
    nomonth = _import(db, 'import:t:nomonth', base_month='')['book_id']
    with pytest.raises(est.PriceError):
        est.activate_book(nomonth, 'k')


def test_update_book_fields(db):
    bid = _import(db)['book_id']
    assert est.update_book(bid, {'default_discount_pct': '3', 'title': '새 이름'}, 1, 'k') == 2
    g = est.get_book(bid)
    assert g['book']['discount_pct'] == 3.0 and g['items'][0]['sale'] == est.sale_price(1970000, 3)
    with pytest.raises(est.PriceError):
        est.update_book(bid, {'default_discount_pct': '100'}, 2, 'k')
    with pytest.raises(est.PriceError):
        est.update_book(bid, {'base_month': '2026-1'}, 2, 'k')
    est.activate_book(bid, 'k')
    with pytest.raises(est.PriceError):
        est.update_book(bid, {'title': 'x'}, 3, 'k')
    assert est.update_book(bid, {'note': '메모'}, 3, 'k') == 1          # 사용 중이어도 메모는 됨


def test_import_keyed_rates_and_labor(db):
    rates = [{'source_key': 'b:drain', 'item_code': 'drain', 'name': '드레인', 'unit': '대', 'price': 100000}]
    labor = [{'source_key': 'l:1', 'trade': '천싱', 'name': '천장형 1way (1대)', 'unit': '대', 'price': 500000},
             {'source_key': 'l:2', 'trade': '기타', 'name': '제품교체설치', 'unit': '대', 'price': None},
             {'source_key': 'l:3', 'trade': '천싱', 'name': '천장형신규설치', 'unit': '대', 'price': -30000}]
    with est._conn() as conn:
        assert est.import_keyed(conn, 'est_sale_rate', rates, 's') == {'new': 1, 'skipped': 0}
        assert est.import_keyed(conn, 'est_labor_item', labor, 's') == {'new': 3, 'skipped': 0}
        assert est.import_keyed(conn, 'est_labor_item', labor, 's') == {'new': 0, 'skipped': 3}
        with pytest.raises(est.PriceError):
            est.import_keyed(conn, 'est_labor_item', [{'source_key': 'l:9', 'trade': '없음'}], 's')
    r = est.list_sale_rates()[0]
    assert r['status'] == 'confirmed' and r['status_label'] == '쓰는 값'        # 12-03 후보·확정 없앰 — 넣은 줄은 쓰는 값
    lab = {x['source_key']: x for x in est.list_labor()}
    assert lab['l:2']['price'] is None                         # 양식에 비어 있으면 0 이 아니라 비어 있음
    assert est.update_sale_rate(r['id'], {'status': 'retired', 'price': '110,000'}, 1, '고광일') == 2
    assert est.list_sale_rates()[0]['price'] == 110000
    with pytest.raises(est.PriceError):
        est.update_sale_rate(r['id'], {'status': 'x'}, 2, 'k')
    l3 = lab['l:3']
    assert est.update_labor_item(l3['id'], {'price': '-50,000'}, 1, 'k') == 1      # 차감 항목은 음수 허용


def test_import_refuses_empty_book(db):
    """빈 판을 만들면 다음 넣기에서 '이미 있음'으로 건너뛰어 영영 비어 있게 되므로 처음부터 넣지 않는다."""
    with pytest.raises(est.PriceError):
        _import(db, 'import:t:none', items=[])
    assert est.summary()['books'] == 0


@pytest.mark.parametrize('v', ['1e40', '1E+30', 'Infinity', '-inf', 'NaN'])
def test_parse_won_huge_or_special_is_price_error(v):
    """'1e40' 같은 값이 decimal.InvalidOperation(코드 오류·500)으로 새지 않고 입력 오류로 잡혀야 한다."""
    with pytest.raises(est.PriceError):
        est.parse_won(v, '금액')


def test_writes_take_write_lock_first(db, monkeypatch):
    """사용 시작·고치기는 읽기 전에 쓰기 잠금(BEGIN IMMEDIATE) — 동시에 눌러 사용 중인 판이 둘이 되지 않게."""
    bid = _import(db)['book_id']
    seen = []
    real = est._conn

    from contextlib import contextmanager

    @contextmanager
    def spy():
        with real() as conn:
            class C:
                in_transaction = property(lambda self: conn.in_transaction)

                def execute(self, q, *a):
                    seen.append(q.strip().split()[0].upper() + (' IMMEDIATE' if 'IMMEDIATE' in q else ''))
                    return conn.execute(q, *a)
            yield C()
    monkeypatch.setattr(est, '_conn', spy)
    est.activate_book(bid, 'k')
    assert seen[0] == 'BEGIN IMMEDIATE'
