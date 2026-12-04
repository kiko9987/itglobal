"""견적 단가 다시 잡기 1단계(12-03) — 모델별 단가 이력 표(est_product·est_price_source·est_product_price)와 옛 판 옮기기.

지키는 것: 받은 자료는 다시 넣어도 한 번 · 견적 기본값 고르기(일반/물량 할인·대체·거래처·확인 전 제외·모름 제외) ·
옮기기(겹치는 모델 variant · 꺼 둔 줄 · 비고 물량 할인가 · 1.23배 · 다시 돌려도 같음 · 대조 0) · 사진 값 CSV ·
옮긴 뒤 옛 판은 읽기 전용 · 새 표가 비어 있을 때 화면이 깨지지 않음 · 견적 줄에 고른 단가 id 저장.
임시 DB만 쓴다(운영 users.db·Redis 안 건드림)."""
import pytest

from dashboard.services import est_products as ep
from dashboard.services import est_quotes as eq
from dashboard.services import estimates as est
from dashboard.services import groupware as gw
from dashboard.services import hr
from test_est_quotes import ADMIN, LABOR, NAMES, RATES, SS_ITEMS, _item, _ln, _new, db  # noqa: F401 — 픽스처 재사용

LG = [
    # 모델이 겹치는 두 줄(듀얼히든/듀얼일반) → variant 로 나뉨
    {'model': 'TW0721B2HL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼히든) PRO3', 'direction': '4Way', 'phase': '단상',
     'pyeong_label': '18평', 'buy_price': 1690000, 'buy_vat_included': 1},
    {'model': 'TW0721B2HL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼일반)', 'direction': '4Way', 'phase': '단상',
     'pyeong_label': '18평', 'buy_price': 1670000, 'buy_vat_included': 1},
    # PAC 자재박스 포함/미포함 — 포함 줄은 꺼 둠
    {'model': 'PQ0900T2SF', 'kind': 'PAC 기획', 'subkind': '포함', 'material': '포함', 'pyeong_label': '25평',
     'buy_price': 1350000, 'buy_vat_included': 1},
    {'model': 'PQ0900T2SF', 'kind': 'PAC 기획', 'subkind': '미포함', 'material': '미포함', 'pyeong_label': '25평',
     'buy_price': 1200000, 'buy_vat_included': 1},
    {'model': 'TW1101A2HL', 'kind': '싱글 일반', 'subkind': '4WAY', 'direction': '4Way', 'phase': '단상', 'pyeong_label': '30평',
     'buy_price': 2070000, 'buy_vat_included': 1, 'note': '물량 할인가 1,990,000'},
    {'model': 'TW0601X9XX', 'kind': '싱글 일반', 'subkind': '4WAY', 'pyeong_label': '15평', 'buy_price': None,
     'buy_vat_included': None},
]
MULTI = [
    {'model': 'ARUN080', 'category': 'multi_out', 'buy_price': 5000000, 'buy_vat_included': 1, 'note': '물량 할인가 4,800,000'},
    {'model': 'ARNU07', 'category': 'multi_in', 'buy_price': 700000, 'buy_vat_included': 1},
    {'model': 'ARNU15', 'category': 'multi_in', 'buy_price': 900000, 'buy_vat_included': 1,
     'note': '물량 할인 견적에서만 본 값'},
    {'model': '430A', 'category': 'accessory', 'buy_price': 20000, 'buy_vat_included': 1},
    {'model': 'PMBL5620', 'category': 'accessory', 'buy_price': 80000, 'buy_vat_included': 1,
     'note': '1,000,000(1.23배) 견적도 있음'},
    {'model': 'NOTINPHOTO', 'category': 'multi_in', 'buy_price': 650000, 'buy_vat_included': 1},
]


@pytest.fixture
def raw(tmp_path, monkeypatch):
    """옛 판만 있고 아직 옮기지 않은 DB."""
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, est, eq):
        monkeypatch.setattr(mod, '_db', lambda: d)
        if hasattr(mod, '_table_ready'):
            monkeypatch.setattr(mod, '_table_ready', False)
    from test_est_quotes import seed_sales
    seed_sales(('김담당', '기술영업', 'pilot@itg-aircon.com'))
    import dashboard.services.gw_schedule as gs
    monkeypatch.setattr(gs, 'owner_names', lambda: dict(NAMES))
    with est._conn() as conn:
        est.import_book(conn, {'source_key': 'lg', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12', 'title': 'LG 12월'},
                        LG, '시험')
        est.import_book(conn, {'source_key': 'ss', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2026-11', 'title': '삼성'},
                        SS_ITEMS, '시험')
        est.import_book(conn, {'source_key': 'lgm', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-11', 'title': 'LG 멀티',
                               'scope': 'multi'}, MULTI, '시험')
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
        est.import_keyed(conn, 'est_labor_item', LABOR, '시험')
        conn.execute("UPDATE est_price_item SET active=0 WHERE model='PQ0900T2SF' AND material='포함'")
    return d


def _prices(conn, model, variant=None):
    q = ('SELECT x.price, x.tier, x.vat, x.status, x.received_on, s.source_key FROM est_product_price x '
         'JOIN est_product p ON p.id=x.product_id JOIN est_price_source s ON s.id=x.source_id WHERE p.model=?')
    args = [model]
    if variant is not None:
        q += ' AND p.variant=?'
        args.append(variant)
    return [dict(zip(('price', 'tier', 'vat', 'status', 'received_on', 'key'), r)) for r in conn.execute(q + ' ORDER BY x.id', args)]


def _pid(conn, model, variant=''):
    return conn.execute('SELECT id FROM est_product WHERE model=? AND variant=?', (model, variant)).fetchone()[0]


# ── 옮기기 ────────────────────────────────────────────────────────────
def test_migrate_books_products_variants_and_check(raw):
    with est._conn() as conn:
        rep = ep.migrate_books(conn, '시험')
        rows = [tuple(r) for r in conn.execute('SELECT model, variant, active FROM est_product ORDER BY model, variant')]
        assert ('TW0721B2HL', '듀얼일반', 1) in rows and ('TW0721B2HL', '듀얼히든', 1) in rows
        assert ('PQ0900T2SF', '자재 포함', 0) in rows and ('PQ0900T2SF', '자재 미포함', 1) in rows   # 꺼 둔 줄은 active 0
        assert ('TW1101A2HL', '', 1) in rows                                  # 겹치지 않으면 variant 빈 값
        assert _prices(conn, 'TW0601X9XX') == []                              # 판매가 빈 줄 → 제품만
        assert [(p['price'], p['tier']) for p in _prices(conn, 'TW1101A2HL')] == [(2070000, 'normal'), (1990000, 'volume')]
        assert [(p['price'], p['tier']) for p in _prices(conn, 'ARNU15')] == [(900000, 'volume')]   # 물량 할인 견적에서만 본 값
        assert (1000000, 'unknown') in [(p['price'], p['tier']) for p in _prices(conn, 'PMBL5620')]
        assert _prices(conn, 'TW0721B2HL', '듀얼히든')[0]['received_on'] == '2026-12-01'          # 받은 날 = 기준 달 1일
    assert rep['products_new'] == len(LG) + len(SS_ITEMS) + len(MULTI)
    c = rep['check']
    # 물량 할인만 있는 ARNU15 는 일반가 자리에 물량 할인가를 대신 씀(fallback) — 값은 옛 판과 같음
    assert c['diff'] == [] and c['no_price'] == [] and c['old_active_items'] == len(LG) + len(SS_ITEMS) + len(MULTI) - 1   # 꺼 둔 PAC 포함 줄 하나
    # 다시 돌려도 같음
    with est._conn() as conn:
        rep2 = ep.migrate_books(conn, '시험')
        n = conn.execute('SELECT COUNT(*) FROM est_product_price').fetchone()[0]
    assert rep2['products_new'] == 0 and rep2['prices_new'] == 0 and rep2['skipped_sources'] == len(rep['books'])
    assert n == rep['prices_new']


def test_migrate_with_photo_csv(raw):
    rows = [
        {'사진': 'p1', '견적일': '2026-11-20', '합계(VAT포함)': '9,000,000', '품명': '실외기', '모델': 'ARUN080', '수량': '1',
         '단가': '5,000,000', '비고': ''},
        {'사진': 'p1', '견적일': '2026-11-20', '합계(VAT포함)': '9,000,000', '품명': '실내기', '모델': 'ARNU07', '수량': '2',
         '단가': '700,000', '비고': ''},
        {'사진': 'p1', '견적일': '2026-11-20', '합계(VAT포함)': '9,000,000', '품명': '실내기', '모델': 'ARNU07', '수량': '1',
         '단가': '700,000', '비고': '거실'},                                  # 같은 사진·모델·값 → 수량 더해 한 줄
        {'사진': 'p1', '견적일': '2026-11-20', '합계(VAT포함)': '9,000,000', '품명': '받침대', '모델': '430받침대', '수량': '1',
         '단가': '20,000', '비고': ''},                                       # 별칭 → 430A
        {'사진': 'p2', '견적일': '2026-12-02', '합계(VAT포함)': '', '품명': '실외기', '모델': 'ARUN080', '수량': '3',
         '단가': '4,800,000', '비고': ''},                                    # 비고의 물량 할인가와 같음 → 물량 할인
        {'사진': 'p2', '견적일': '2026-12-02', '합계(VAT포함)': '', '품명': '실내기', '모델': 'ARNU15(무광)', '수량': '1',
         '단가': '900,000', '비고': ''},                                      # (무광) 떼고 · 물량 할인 견적에서만 본 값
        {'사진': 'p2', '견적일': '2026-12-02', '합계(VAT포함)': '', '품명': '싱글', '모델': 'TW1101A2HL', '수량': '1',
         '단가': '2,000,000', '비고': ''},                                    # 멀티 사진에 섞인 싱글 → 모름
        {'사진': 'p2', '견적일': '2026-12-02', '합계(VAT포함)': '', '품명': '?', '모델': 'ZZZ999', '수량': '1',
         '단가': '1,000', '비고': ''},                                        # 못 맞춤
    ]
    with est._conn() as conn:
        rep = ep.migrate_books(conn, '시험', photo_rows=rows, photo_dir='docs/x')
        ph = rep['photos']
        assert ph['photos'] == 2 and ph['unmatched'] == ['p2: ZZZ999']
        arnu07 = [tuple(r) for r in conn.execute("SELECT x.qty, s.source_key, s.kind, s.file_ref, s.quote_total FROM est_product_price x "
                              "JOIN est_product p ON p.id=x.product_id JOIN est_price_source s ON s.id=x.source_id "
                              "WHERE p.model='ARNU07'")]
        assert arnu07 == [(3.0, 'photo:p1', 'quote_photo', 'docs/x/p1.png', 9000000)]
        assert [p['tier'] for p in _prices(conn, 'ARUN080')] == ['normal', 'volume']
        assert [p['tier'] for p in _prices(conn, 'ARNU15')] == ['volume']
        assert [p['key'] for p in _prices(conn, '430A')] == ['photo:p1']
        assert ('unknown', 'photo:p2') in [(p['tier'], p['key']) for p in _prices(conn, 'TW1101A2HL')]
        # 사진에 없는 멀티 모델은 판 값으로
        assert [p['key'] for p in _prices(conn, 'NOTINPHOTO')] == ['migrate:multi-books-rest']
        assert 'PMBL5620' in ph['models_only_in_book']
        # 멀티 판 줄 자체는 이력으로 넣지 않음(사진이 대신)
        assert conn.execute("SELECT COUNT(*) FROM est_price_source WHERE source_key='migrate:book:3'").fetchone()[0] == 0
        rep2 = ep.migrate_books(conn, '시험', photo_rows=rows, photo_dir='docs/x')
    assert rep2['prices_new'] == 0 and rep2['products_new'] == 0


def test_books_frozen_after_migration(raw):
    with est._conn() as conn:
        assert est.books_frozen(conn) is False
        ep.migrate_books(conn, '시험')
        assert est.books_frozen(conn) is True
        with pytest.raises(est.PriceError):
            est.import_book(conn, {'source_key': 'new', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2027-01',
                                   'title': 'x'}, LG[:1], '시험')
        item_id, ver = conn.execute('SELECT id, version FROM est_price_item LIMIT 1').fetchone()
        book_id, bver = conn.execute('SELECT id, version FROM est_price_book LIMIT 1').fetchone()
    for call in (lambda: est.update_item(item_id, {'buy_price': 1}, ver, '시험'),
                 lambda: est.update_book(book_id, {'title': 'y'}, bver, '시험'),
                 lambda: est.copy_book(book_id, '시험'),
                 lambda: est.activate_book(book_id, '시험')):
        with pytest.raises(est.PriceError):
            call()


def test_migrate_leaves_rate_status_alone(raw):
    """후보·확정 상태를 없앤 뒤(12-03) 옮기기는 판매 기준가 상태를 쓰지 않는다(운영 DB 값을 그대로 두고 읽을 때 쓰는 값으로 봄)."""
    with est._conn() as conn:
        before = conn.execute('SELECT id, status FROM est_sale_rate ORDER BY id').fetchall()
        rep = ep.migrate_books(conn, '시험')
        after = conn.execute('SELECT id, status FROM est_sale_rate ORDER BY id').fetchall()
    assert [tuple(r) for r in before] == [tuple(r) for r in after] and 'rates_confirmed' not in rep


# ── 받은 자료·견적 기본값 ──────────────────────────────────────────────
def test_record_source_idempotent_and_validates(raw):
    src = {'source_key': 'photo:a', 'kind': 'quote_photo', 'vendor': '엘림', 'brand': 'LG', 'received_on': '2026-12-03'}
    new = [{'product': {'model': 'NEW1', 'category': 'multi_in'}, 'price': '1,000,000', 'vat': 1, 'qty': 2}]
    with est._conn() as conn:
        r1 = ep.record_source(conn, src, new, '시험')
        r2 = ep.record_source(conn, src, new, '시험')
        assert r1['created'] and r1['products_new'] == 1 and r2 == {'source_id': r1['source_id'], 'created': False,
                                                                    'prices': 1, 'products_new': 0}
        assert conn.execute("SELECT COUNT(*) FROM est_product_price").fetchone()[0] == 1
        for bad_src, bad_prices in ((dict(src, source_key='b', vendor=''), new),
                                    (dict(src, source_key='c'), [dict(new[0], tier='cheap')]),
                                    (dict(src, source_key='d'), [dict(new[0], price=0)]),
                                    (dict(src, source_key='e', received_on='12/03'), new),
                                    (dict(src, source_key='f'), [])):
            with pytest.raises(est.PriceError):
                ep.record_source(conn, bad_src, bad_prices, '시험')


def _r(i, price, tier='normal', vendor='엘림', on='2026-12-01', status='confirmed'):
    return {'id': i, 'price': price, 'tier': tier, 'vendor': vendor, 'received_on': on, 'status': status, 'vat': 1}


def test_choose_price_rules():
    rows = [_r(1, 100, on='2026-11-01'), _r(2, 110, on='2026-12-01'), _r(3, 95, 'volume', on='2026-12-02'),
            _r(4, 999, on='2026-12-09', status='pending'), _r(5, 123, 'unknown', on='2026-12-10'),
            _r(6, 105, vendor='다른 곳', on='2026-12-08')]
    assert ep.choose_price(rows, 'LG')['price_id'] == 2                     # 엘림(LG 기본 거래처)·확인함·최근 일반가
    assert ep.choose_price(rows, 'LG', vendor='다른 곳')['price'] == 105
    assert ep.choose_price(rows, '없는 브랜드')['price'] == 105             # 기본 거래처 없으면 가장 최근
    v = ep.choose_price(rows, 'LG', 'volume')
    assert (v['price'], v['fallback']) == (95, '')
    only_normal = [_r(1, 100)]
    assert ep.choose_price(only_normal, 'LG', 'volume')['fallback'] == 'no_volume'
    only_vol = [_r(1, 90, 'volume')]
    c = ep.choose_price(only_vol, 'LG')
    assert (c['price'], c['tier'], c['fallback']) == (90, 'volume', 'normal_missing')
    assert ep.choose_price([_r(1, 1, 'unknown'), _r(2, 2, status='pending')], 'LG') is None
    # 같은 날이면 나중에 넣은 줄
    assert ep.choose_price([_r(7, 1), _r(8, 2)], 'LG')['price_id'] == 8


def test_compare_note_kinds():
    rows = [_r(1, 1000000, on='2026-11-03'), _r(2, 960000, 'volume', on='2026-11-20')]
    assert ep.compare_note([], 1)['kind'] == 'new'
    assert ep.compare_note(rows, 1000000) == {'kind': 'same', 'text': '일반가 11-03과 같음'}
    assert ep.compare_note(rows, 960000)['kind'] == 'same'
    assert ep.compare_note(rows, 950000)['kind'] == 'tier'
    n = ep.compare_note(rows, 1030000)
    assert n['kind'] == 'chg' and '30,000원 높음' in n['text']


def test_record_line_price_upserts(raw):
    with est._conn() as conn:
        ep.migrate_books(conn, '시험')
        pid = _pid(conn, 'ARNU07')
        a = ep.record_line_price(conn, product_id=pid, estimate_id=1, line_id=77, vendor='엘림', price=710000, vat=1,
                                 tier='normal', received_on='2026-12-03', source_id=None, qty=2, actor='시험')
        b = ep.record_line_price(conn, product_id=pid, estimate_id=1, line_id=77, vendor='엘림', price=720000, vat=1,
                                 tier='normal', received_on='2026-12-03', source_id=None, qty=2, actor='시험')
        assert a == b
        assert [tuple(r) for r in conn.execute('SELECT price FROM est_product_price WHERE estimate_line_id=77')] == [(720000,)]


# ── 견적과 이어짐 ─────────────────────────────────────────────────────
def test_empty_new_tables_screen_does_not_break(raw):
    """병합→재시작→옮기기 사이(새 표 비어 있음): 목록·기기 고르기는 비어 보이고 오류가 나지 않는다."""
    with est._conn() as conn:
        assert ep.products_ready(conn) is False
        cat = eq.catalog(conn, 'LG')
        assert cat['items'] == [] and cat['book'] is None
        assert ep.list_products(conn) == []
    meta = eq.editor_meta()
    assert meta['products_ready'] is False
    no = _new()
    d = eq.get(no)
    assert d['options'][0]['lines'] == []
    assert ep.recent_sources() == []


def test_saved_estimate_keeps_frozen_values_without_new_tables(db):
    """옮긴 뒤 저장한 견적 — 새 표 줄이 사라져도(되돌리기) 굳힌 값으로 그대로 열린다. 줄에는 고른 단가 id 가 남는다."""
    no = _new()
    d = eq.get(no)
    o = d['options'][0]
    b = eq.add_product(no, _item('TW1101A2HL'), 1, o['discount_pct'], [])
    o['lines'], o['labor'] = b['lines'], b['labor']
    s = eq.save(no, {'version': d['estimate']['_version'], 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    line = s['options'][0]['lines'][0]
    assert line['source_type'] == 'product' and line['price_id']
    with eq._conn() as conn:
        stored = conn.execute('SELECT price_id, vendor_price FROM estimate_line WHERE id=?', (line['id'],)).fetchone()
        assert tuple(stored) == (line['price_id'], 2070000)
        conn.execute('DELETE FROM est_product_price')
        conn.execute('DELETE FROM est_price_source')
        conn.execute('DELETE FROM est_product')
    again = eq.get(no)['options'][0]
    assert again['lines'][0]['unit_price'] == line['unit_price'] and again['lines'][0]['vendor_price'] == 2070000
    assert again['totals']['supply'] == s['options'][0]['totals']['supply']


def test_new_price_item_lines_refused(db):
    """옮긴 뒤에는 옛 판 줄(source_type price_item)을 새로 넣을 수 없다 — 저장된 옛 줄은 그대로 열림."""
    no = _new()
    d = eq.get(no)
    o = d['options'][0]
    b = eq.add_product(no, _item('TW1101A2HL'), 1, o['discount_pct'], [])
    o['lines'], o['labor'] = b['lines'], b['labor']
    o['lines'][0]['source_type'] = 'price_item'
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': d['estimate']['_version'], 'estimate': {}, 'options': [o]}, ADMIN, 'KK')


def test_product_line_tamper_rejected(db):
    """화면이 다른 제품의 단가 id 나 확인 전 단가를 보내면 거절."""
    no = _new()
    d = eq.get(no)
    o = d['options'][0]
    b = eq.add_product(no, _item('TW1101A2HL'), 1, o['discount_pct'], [])
    o['lines'], o['labor'] = b['lines'], b['labor']
    with eq._conn() as conn:
        other = conn.execute("SELECT x.id FROM est_product_price x JOIN est_product p ON p.id=x.product_id "
                             "WHERE p.model='AC072BS4PBH7SY'").fetchone()[0]
    o['lines'][0]['price_id'] = other
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': d['estimate']['_version'], 'estimate': {}, 'options': [o]}, ADMIN, 'KK')


def test_photo_csv_alternatives_and_duplicate_shot(raw):
    """견적사진 세션 12-03 표시: 한 장에 '1안'·'2안'(합계 칸은 안별) → 안마다 자료 한 건, 같은 견적을 두 번 찍은 사진은 한 번만,
    '합계 밖 대안' 줄은 받은 값으로 넣고 메모·자료에 표시."""
    def row(photo, model, price, note='', total='1,000,000', day='2026-12-02'):
        return {'사진': photo, '견적일': day, '합계(VAT포함)': total, '품명': '', '모델': model, '수량': '1', '단가': price, '비고': note}
    rows = [row('q4', 'ARUN080', '5,000,000'), row('q4', 'ARNU07', '700,000'),
            row('q4', 'ARNU15', '900,000', '합계 밖 대안(단상)'),
            row('q5', 'ARUN080', '5,000,000', 'q4 와 같은 견적'), row('q5', 'ARNU07', '700,000'),
            row('q6', 'ARNU07', '700,000', '1안', total='800,000'), row('q6', 'ARNU07', '861,000', '2안', total='900,000')]
    with est._conn() as conn:
        ph = ep.migrate_books(conn, '시험', photo_rows=rows)['photos']
        keys = {r[0]: (r[1], r[2]) for r in conn.execute("SELECT source_key, quote_total, note FROM est_price_source "
                                                          "WHERE kind='quote_photo'")}
    assert ph['same_quote_skipped'] == ['q5'] and ph['photos'] == 3 and ph['sources'] == 3 and ph['outside_total'] == 1
    assert set(keys) == {'photo:q4', 'photo:q6:1안', 'photo:q6:2안'}
    assert keys['photo:q6:1안'][0] == 800000 and keys['photo:q6:2안'][0] == 900000
    assert '합계 밖 대안' in keys['photo:q4'][1]
