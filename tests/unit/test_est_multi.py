"""견적 멀티 반자동(12-03 다시 잡기, 시안 s3) — 거래처 견적 사진의 모델·수량·받은 단가 → 견적서 줄 자동, 받은 단가는 이력에.

지키는 것: 시안 s3 금액 그대로(공급가 8,514,000 · 합계 9,365,400) · 멀티 판매 단가 가안(실외기 ×0.95, 실내기·부속 ×1.19, 천 원 올림) ·
공사 줄이 실내기 대수를 따라감(분기관 = 실내기 − 1) · 멀티 정산 도급은 마력·대수로 고름 · 견적명 '(실내기 N대)' ·
저장 때 받은 단가 이력(견적 줄 id 로 한 줄, 다시 저장해도 한 줄, 줄을 지우면 이력도 빠짐) · 사진 정보 없이 저장 막음 ·
지난 값과 견줌 · 싱글 모델을 멀티 줄로 보내면 거절. 임시 DB만 쓴다."""
import pytest

from dashboard.services import est_products as ep
from dashboard.services import est_quotes as eq
from dashboard.services import estimates as est
from test_est_quotes import ADMIN, _item, _new, db  # noqa: F401 — 픽스처 재사용

MULTI = [('RPUW121S9S', 'multi_out', '멀티V MINI상업용(S) 냉난방겸용', '12HP', 3667000),
         ('RNW1101A2U', 'multi_in', '멀티V 4WAY 프리미엄', '4HP', 605000),
         ('PFP-WA4CW', 'accessory', '4WAY 듀얼베인 판넬', '', 104000),
         ('PREMTB200', 'accessory', '유선리모컨', '', 69000),
         ('UXA', 'accessory', '실외기BASE [8HP - 12HP]', '', 125000)]
RATES = [{'source_key': 'm1', 'item_code': 'multi_labor', 'name': '멀티 공사비', 'unit': '대', 'price': 350000},
         {'source_key': 'm2', 'item_code': 'multi_material', 'name': '멀티 자재비', 'unit': '대', 'price': 250000},
         {'source_key': 'm3', 'item_code': 'branch', 'name': '분기관', 'unit': 'EA', 'price': 50000},
         {'source_key': 'm4', 'item_code': 'nitrogen', 'name': '질소·기밀', 'unit': 'LINE', 'price': 50000},
         {'source_key': 'm5', 'item_code': 'protect', 'name': '보양', 'unit': '개소', 'price': 50000}]
LABOR = [{'source_key': 'ml1', 'trade': '멀티', 'name': '멀티 정산(가지관대당10m)', 'spec': '실내기수량당', 'unit': '대',
          'price': 670000, 'remark': '12~16마력/ 4대이하'},
         {'source_key': 'ml2', 'trade': '멀티', 'name': '멀티 정산(가지관대당10m)', 'spec': '실내기수량당', 'unit': '대',
          'price': 600000, 'remark': '12~16마력/10대이하'},
         {'source_key': 'ml3', 'trade': '멀티', 'name': '멀티 정산(가지관대당10m)', 'spec': '실내기수량당', 'unit': '대',
          'price': 500000, 'remark': '4~5마력 / 5대기준'}]


@pytest.fixture
def mdb(db):
    with est._conn() as conn:
        ep.record_source(conn, {'source_key': 'photo:old', 'kind': 'quote_photo', 'vendor': '엘림', 'brand': 'LG',
                                'received_on': '2026-12-01'},
                         [{'product': {'model': m, 'category': c, 'kind': k, 'pyeong_label': h}, 'price': p, 'vat': 1}
                          for m, c, k, h, p in MULTI], '시험')
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
        est.import_keyed(conn, 'est_labor_item', LABOR, '시험')
    return db


def _pid(model):
    with eq._conn() as conn:
        return conn.execute('SELECT id FROM est_product WHERE model=?', (model,)).fetchone()[0]


def _rows(indoor=3):
    q = {'RPUW121S9S': 1, 'RNW1101A2U': indoor, 'PFP-WA4CW': indoor, 'PREMTB200': indoor, 'UXA': 1}
    return [{'product_id': _pid(m), 'qty': q[m], 'price': p, 'vat': 1} for m, c, k, h, p in MULTI]


def _code(o, c):
    return next(l for l in o['lines'] if (l['item_code'] or l['spec']) == c)


SRC = {'vendor': '엘림', 'received_on': '2026-12-03', 'quote_total': '6,126,000', 'valid_until': '2026-12-10',
       'file_ref': '엘림_멀티견적_20261203_9'}


def _multi_option(no):
    d = eq.get(no)
    o = d['options'][0]
    b = eq.add_multi(no, _rows(), [], [])
    o['lines'], o['labor'] = b['lines'], b['labor']
    return d, o


def test_mockup_s3_amounts_and_follow(mdb):
    no = _new()
    d, o = _multi_option(no)
    assert [l['compare']['kind'] for l in o['lines'] if l['source_type'] == 'received'] == ['same'] * 5   # 12-01 값과 같음
    r = eq.preview(no, o)
    sale = {l['spec']: l['unit_price'] for l in r['lines'] if l['source_type'] == 'received'}
    assert sale == {'RPUW121S9S': 3484000, 'RNW1101A2U': 720000, 'PFP-WA4CW': 124000, 'PREMTB200': 83000, 'UXA': 149000}
    names = [l['name'] for l in r['lines']]
    assert names == ['실외기', '실내기(4WAY)', '판넬', '유선리모컨', '실외기받침대',
                     '멀티 공사비', '멀티 자재비', '분기관', '질소·기밀', '보양', '전기공사']
    assert [(_code(r, c)['qty']) for c in ('multi_labor', 'multi_material', 'branch', 'nitrogen', 'protect', 'electric')] \
        == [3, 3, 2, 1, 1, 1]
    t = r['totals']
    assert (t['supply'], t['vat'], t['total']) == (8514000, 851400, 9365400)
    assert r['title'] == 'LG 시스템 냉난방기 설치 공사의 건 (실내기 3대)'
    w = next(w for w in r['labor'] if w['from_line_key'] == _code(r, 'multi_labor')['key'])
    assert (w['unit_price'], w['qty']) == (670000, 3) and len(w['alt_ids']) == 2      # 12마력·3대 → '4대이하' 칸
    assert any('멀티 자재비' in x for x in t['unknown'])                                 # 자재비 원가는 아직 모름
    # 실내기 5대로 → 공사 줄이 따라감(분기관 4)
    next(l for l in o['lines'] if l['spec'] == 'RNW1101A2U')['qty'] = 5
    r2 = eq.preview(no, o)
    assert [_code(r2, c)['qty'] for c in ('multi_labor', 'multi_material', 'branch')] == [5, 5, 4]
    assert r2['title'].endswith('(실내기 5대)')


def test_save_records_received_prices_once(mdb):
    no = _new()
    d, o = _multi_option(no)
    with pytest.raises(eq.QuoteError):                         # 사진 정보 없이는 저장하지 않음(이력에 날짜·거래처가 필요)
        eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    o['multi_source'] = SRC
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    so = s['options'][0]
    assert so['multi_source']['quote_total'] == 6126000 and so['totals']['total'] == 9365400
    rec = [l for l in so['lines'] if l['source_type'] == 'received']
    assert all(l['price_id'] for l in rec)
    with eq._conn() as conn:
        rows = conn.execute("SELECT x.estimate_line_id, x.price, x.received_on, s.kind, s.quote_total FROM est_product_price x "
                            "JOIN est_price_source s ON s.id=x.source_id WHERE x.estimate_line_id IS NOT NULL").fetchall()
    assert len(rows) == 5 and {tuple(r)[2:] for r in rows} == {('2026-12-03', 'quote_photo', 6126000)}
    # 값을 고쳐 다시 저장 → 같은 줄이 바뀜(새 줄 아님), 견줌은 자기 줄을 빼고
    so['lines'][1]['vendor_price'] = 610000
    s2 = eq.save(no, {'version': 2, 'estimate': {}, 'options': [so]}, ADMIN, 'KK')
    l1 = next(l for l in s2['options'][0]['lines'] if l['spec'] == 'RNW1101A2U')
    assert l1['unit_price'] == 726000 and l1['compare']['kind'] == 'chg'                 # 610,000 × 1.19 = 725,900 → 올림
    with eq._conn() as conn:
        assert conn.execute('SELECT COUNT(*) FROM est_product_price WHERE estimate_line_id IS NOT NULL').fetchone()[0] == 5
    # 받침대 줄을 지우고 저장 → 그 줄의 이력도 빠짐(사진에서 옮긴 값은 그대로)
    o3 = s2['options'][0]
    o3['lines'] = [l for l in o3['lines'] if l['spec'] != 'UXA']
    eq.save(no, {'version': 3, 'estimate': {}, 'options': [o3]}, ADMIN, 'KK')
    with eq._conn() as conn:
        assert conn.execute('SELECT COUNT(*) FROM est_product_price WHERE estimate_line_id IS NOT NULL').fetchone()[0] == 4
        assert conn.execute("SELECT COUNT(*) FROM est_product_price x JOIN est_product p ON p.id=x.product_id "
                            "WHERE p.model='UXA'").fetchone()[0] == 1


def test_received_line_must_be_multi_product(mdb):
    no = _new()
    d, o = _multi_option(no)
    o['multi_source'] = SRC
    o['lines'][0]['source_id'] = _item('TW1101A2HL')           # 싱글 모델을 멀티 줄로
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    with pytest.raises(eq.QuoteError):
        eq.add_multi(no, [{'product_id': _item('TW1101A2HL'), 'qty': 1, 'price': 1}], [], [])
    with pytest.raises(eq.QuoteError):
        eq.add_multi(no, [{'product_id': _pid('UXA'), 'qty': 1, 'price': 0}], [], [])


def test_multi_sale_rule_and_hp():
    assert eq.multi_sale(3667000, 'multi_out') == 3484000 and eq.multi_sale(69000, 'accessory') == 83000
    assert eq.multi_sale(None, 'multi_in') is None and eq.multi_sale(1000, 'single') is None
    for model, hp in (('RPUW121S9S', 12), ('RPUW12BX9D', 12), ('RP-W242X9T', 24), ('RPUW042S2S', 4), ('PFP-WA4CW', None)):
        assert eq.product_hp({'model': model, 'pyeong_label': ''}) == hp
    assert eq.product_hp({'model': 'X', 'pyeong_label': '4.5HP'}) == 4.5


def test_second_photo_adds_no_duplicate_work_lines(mdb):
    no = _new()
    d, o = _multi_option(no)
    codes = [l['item_code'] for l in o['lines'] if l['item_code']]
    b = eq.add_multi(no, [{'product_id': _pid('RNW1101A2U'), 'qty': 2, 'price': 605000}], codes, o['lines'])
    assert [l['source_type'] for l in b['lines']] == ['received'] and b['labor'] == []
    o['lines'] += b['lines']
    r = eq.preview(no, o)
    assert _code(r, 'branch')['qty'] == 4 and r['title'].endswith('(실내기 5대)')
