"""그룹웨어 견적서 1단계(싱글 견적 입력, 12-03) — 서비스 규칙과 화면 API. 임시 DB만 쓴다(운영 users.db·Redis 안 건드림).

지키는 것: 권한(관리자 + 기술영업 인원 — 인사카드 부서, 12-04) · 담당 본인만 · 두 번 눌러도 한 건 · 기본 줄 묶음 · 단가 굳히기 ·
버전 충돌 409 · 저장 실패면 하나도 안 쓰임 · 원가 모르면 마진 비움(0 아님) · 브랜드 바꾸기 · 기록 남김 · 메뉴."""
import pytest
from flask import Flask

from dashboard.services import est_quotes as eq
from dashboard.services import est_products as ep
from dashboard.services import estimates as est
from dashboard.services import groupware as gw
from dashboard.services import hr

ADMIN = {'email': 'gw-admin@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
PILOT = {'email': 'pilot@itg-aircon.com', 'name': '김담당', 'permission_level': 'user'}
OTHER = {'email': 'other@itg-aircon.com', 'name': '이다른', 'permission_level': 'user'}
NAMES = {'KK': '고광일', 'PL': '김담당', 'OT': '이다른'}

LG_ITEMS = [
    {'model': 'TW0721B2HL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼히든) PRO3', 'mode': '냉난방', 'direction': '4Way',
     'phase': '단상', 'pyeong': 18, 'pyeong_label': '18평', 'buy_price': 1690000, 'buy_vat_included': 1},
    {'model': 'TW0721A2UL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼일반)', 'mode': '냉난방', 'direction': '4Way',
     'phase': '단상', 'pyeong': 18, 'pyeong_label': '18평', 'buy_price': 1590000, 'buy_vat_included': 1},
    {'model': 'TW1101A2HL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼히든) PRO3', 'mode': '냉난방', 'direction': '4Way',
     'phase': '단상', 'pyeong': 30, 'pyeong_label': '30평', 'buy_price': 2070000, 'buy_vat_included': 1},
    {'model': 'PQ0830T2SF', 'kind': 'PAC 기획', 'subkind': '포함', 'mode': '냉난방', 'phase': '단상', 'pyeong': 23,
     'pyeong_label': '23평', 'buy_price': 1500000, 'buy_vat_included': 1},
    {'model': 'TW0721X9XX', 'kind': '싱글 일반', 'subkind': '4WAY', 'mode': '냉난방', 'direction': '4Way', 'phase': '단상',
     'pyeong': 18, 'pyeong_label': '18평', 'buy_price': None, 'buy_vat_included': None},
]
SS_ITEMS = [
    {'model': 'AC072BS4PBH7SY', 'kind': '무풍 4way 냉난방 프리미엄 +Wifi내장', 'direction': '4Way', 'phase': '단상', 'pyeong': 18,
     'pyeong_label': '18', 'buy_price': 1410000, 'buy_vat_included': 1, 'pipe_spec': '6/12'},
]
RATES = [
    {'source_key': 'r-inst', 'item_code': 'install', 'name': '제품 설치비', 'unit': '대', 'kind_filter': '천장형_냉난방기',
     'spec': '4Way / 18', 'pyeong_from': 18, 'pyeong_to': 18, 'price': 400000},
    {'source_key': 'r-inst-g', 'item_code': 'install', 'name': '제품 설치비', 'unit': '대', 'kind_filter': '천장형', 'price': 400000},
    {'source_key': 'r-drain', 'item_code': 'drain', 'name': '드레인공사비', 'unit': '대', 'price': 100000},
    {'source_key': 'r-drain-s', 'item_code': 'drain', 'name': '드레인공사비', 'unit': '식', 'price': 100000},
    {'source_key': 'r-base', 'item_code': 'base', 'name': '실외기받침대', 'spec': 'SG430', 'unit': 'EA', 'price': 20000},
    {'source_key': 'r-base2', 'item_code': 'base', 'name': '실외기받침대', 'spec': 'SG520', 'unit': 'EA', 'price': 30000},
    {'source_key': 'r-pipe', 'item_code': 'pipe', 'name': '배관', 'unit': 'm', 'price': 35000},
    {'source_key': 'r-elec', 'item_code': 'electric', 'name': '전기', 'unit': '식', 'price': 100000},
    {'source_key': 'r-ag', 'item_code': 'air_guide', 'name': '에어가이드', 'spec': '풍향변경', 'unit': 'EA', 'price': 30000},
    {'source_key': 'r-ag2', 'item_code': 'air_guide', 'name': '에어가이드', 'spec': '알루미늄/외', 'unit': 'EA', 'price': 20000},
]
LABOR = [
    {'source_key': 'l1', 'trade': '천싱', 'name': '천장형 4way (1대)', 'spec': '15~18평', 'unit': '대', 'price': 600000, 'remark': '당일설치15m기준'},
    {'source_key': 'l2', 'trade': '천싱', 'name': '천장형 4way (1대)', 'spec': '15~18평', 'unit': '대', 'price': 650000, 'remark': '2일설치 15m 기준'},
    {'source_key': 'l3', 'trade': '천싱', 'name': '천장형 4way (3대)', 'spec': '15~18평', 'unit': '대', 'price': 600000, 'remark': '2일설치 15m 기준'},
    {'source_key': 'l4', 'trade': '천싱', 'name': '배관', 'spec': '12', 'unit': 'm', 'price': 22000},
    {'source_key': 'l5', 'trade': '천싱', 'name': '배관', 'spec': '15', 'unit': 'm', 'price': 26000},
    {'source_key': 'l6', 'trade': '천싱', 'name': '철거', 'spec': '천장형', 'unit': '대', 'price': 150000},
    {'source_key': 'l7', 'trade': '스', 'name': '철거', 'spec': '천장형', 'unit': '대', 'price': 150000},
    {'source_key': 'l8', 'trade': '천싱', 'name': '장비임대료', 'spec': '', 'unit': '식', 'price': None},
    {'source_key': 'l9', 'trade': '천싱', 'name': '에어가이드', 'spec': '상부 (소)', 'unit': 'ea', 'price': 20000},
]


def seed_sales(*people, status='재직'):
    """인사카드에 (이름, 부서, 로그인 메일) 사람을 넣는다 — 견적서 권한은 부서(기술영업)로 판정(12-04)."""
    with hr._conn() as conn:
        for name, dept, email in people:
            conn.execute("INSERT INTO hr_people (name, department, status, login_email, access) VALUES (?, ?, ?, ?, 'staff')",
                         (name, dept, status, email))


SEAL_PNG = b'\x89PNG\r\n\x1a\n' + b'\x00' * 16


def seed_seals(tmp_path, monkeypatch, keys=('itg', 'group')):
    """시험용 도장 그림 폴더(운영 instance/cert 를 읽지 않게)."""
    d = tmp_path / 'cert'
    d.mkdir(exist_ok=True)
    for k in keys:
        (d / f'seal_{k}.png').write_bytes(SEAL_PNG)
    monkeypatch.setenv('CERT_SEAL_DIR', str(d))
    return d


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, est, eq):
        monkeypatch.setattr(mod, '_db', lambda: d)
        if hasattr(mod, '_table_ready'):
            monkeypatch.setattr(mod, '_table_ready', False)
    seed_sales(('김담당', '기술영업', 'pilot@itg-aircon.com'), ('이다른', 'CEO · 기술영업', 'other@itg-aircon.com'))
    seed_seals(tmp_path, monkeypatch)
    import dashboard.services.gw_schedule as gs
    monkeypatch.setattr(gs, 'owner_names', lambda: dict(NAMES))
    with est._conn() as conn:
        est.import_book(conn, {'source_key': 'lg', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12', 'title': 'LG 엘림 12월'},
                        LG_ITEMS, '시험')
        est.import_book(conn, {'source_key': 'ss', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2026-11', 'title': '삼성 삼한 11월'},
                        SS_ITEMS, '시험')
        est.import_book(conn, {'source_key': 'lgm', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-11', 'title': 'LG 멀티',
                               'scope': 'multi'}, [{'model': 'MULTI1', 'category': 'multi_in', 'buy_price': 1}], '시험')
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
        est.import_keyed(conn, 'est_labor_item', LABOR, '시험')
        conn.execute("UPDATE est_price_item SET active=0 WHERE model='PQ0830T2SF'")    # 자재박스 포함 줄은 꺼 둠(0단계 규칙)
        # 12-03 다시 잡기 — 옛 판을 새 표(모델별 단가)로 옮긴 뒤 견적을 만든다. 아래 금액은 옮기기 전과 같아야 한다.
        ep.migrate_books(conn, '시험')
    return d


def _item(model):
    with eq._conn() as conn:
        return conn.execute('SELECT id FROM est_product WHERE model=?', (model,)).fetchone()[0]


def _new(user=ADMIN, me='KK', token='tok-aaaaaaaa', **f):
    return eq.create(user, me, dict({'customer': '시험 고객', 'lead_no': 'L-04321'}, **f), token)['est_no']


def _ln(o, code):
    return next(l for l in o['lines'] if (l['item_code'] or l['kind']) == code)


def _costs_known(o, base=20000, electric=50000):
    """받침대·전기 원가를 넣어 '원가 모름' 까닭을 없앤다(기본 줄 중 원가가 단가표에 없는 두 줄)."""
    b, e = _ln(o, 'base'), _ln(o, 'electric')
    b['cost_unit'], b['cost_manual'] = base, True
    e['cost_kind'], e['cost_unit'], e['cost_manual'] = 'other', electric, True


# 기본 줄(B 양식) 금액 — 제품 하나 대수 n, 배관 m: 설치 400,000·드레인 100,000·배관 35,000/m·받침대 SG520 30,000,
# 안에 한 번: 전기 100,000(1)·에어가이드 20,000(1)·장비 0
def _extra(n, pipe_m=None):
    pipe_m = 15 * n if pipe_m is None else pipe_m
    return n * 400000 + n * 100000 + pipe_m * 35000 + n * 30000


SHARED = 100000 + 20000


def _with_product(no, model='TW0721B2HL', qty=1):
    d = eq.get(no)
    o = d['options'][0]
    b = eq.add_product(no, _item(model), qty, o['discount_pct'], [])
    o['lines'], o['labor'] = b['lines'], b['labor']
    return d, o


# ── 서비스 ────────────────────────────────────────────────────────────
def test_create_is_idempotent_and_numbered(db):
    a = eq.create(ADMIN, 'KK', {'customer': 'x'}, 'tok-11111111')
    b = eq.create(ADMIN, 'KK', {'customer': 'x'}, 'tok-11111111')        # 두 번 누름
    c = eq.create(ADMIN, 'KK', {'customer': 'y'}, 'tok-22222222')
    assert a == {'est_no': a['est_no'], 'created': True} and b == {'est_no': a['est_no'], 'created': False}
    assert a['est_no'].startswith('E-') and c['est_no'][-4:] == '0002'
    d = eq.get(a['est_no'])
    assert len(d['options']) == 1 and d['options'][0]['brand'] == 'LG' and d['events'][0]['action'] == 'create'
    with pytest.raises(eq.QuoteError):
        eq.create(ADMIN, 'KK', {}, 'x')                                   # 토큰 없음/짧음


def test_catalog_single_only_and_draft_basis(db):
    with eq._conn() as conn:
        cat = eq.catalog(conn, 'LG')
        basis = eq.basis(conn)
    models = {i['model'] for i in cat['items']}
    assert 'PQ0830T2SF' not in models and 'MULTI1' not in models        # 쓰기 꺼진 모델·멀티는 안 냄
    assert cat['book']['draft'] is False                                 # 판이 없어져 '초안 단가표' 표시는 없음
    # 브랜드별 가장 최근 받은 달(옮긴 판의 기준 달) — 옛 화면 호환용
    assert [(b['brand'], b['month'], b['draft']) for b in basis] == [('LG', '12월', False), ('삼성', '11월', False)]
    tw = [i for i in cat['items'] if i['model'] == 'TW0721B2HL'][0]
    assert (tw['vendor_price'], tw['vendor'], tw['received_on']) == (1690000, '엘림', '2026-12-01') and tw['price_id']
    lines = {i['line'] for i in cat['items']}
    assert any('듀얼히든' in x for x in lines) and any('듀얼일반' in x for x in lines)   # 듀얼히든/듀얼일반 따로 고름


def test_default_bundle_and_labor(db):
    no = _new()
    d, o = _with_product(no, qty=3)
    codes = [l['item_code'] or l['kind'] for l in o['lines']]
    assert codes == ['product', 'install', 'drain', 'pipe', 'base', 'electric', 'air_guide', 'equip']   # B 양식 순서
    p = o['lines'][0]
    assert p['unit_price'] == 1606000 and p['cost_unit'] == 1536364      # 1,690,000 × 0.95 천 원 올림 / ÷ 1.1
    assert p['name'] == '천장형 냉난방기' and p['remark'] == '4Way / 18평형'
    inst = o['lines'][1]
    assert inst['qty'] == 3 and inst['unit_price'] == 400000 and inst['rate_candidate'] is False
    assert (_ln(o, 'drain')['qty'], _ln(o, 'drain')['unit'], _ln(o, 'drain')['spec']) == (3, '식', 'PVC/보온')
    assert (_ln(o, 'pipe')['qty'], _ln(o, 'pipe')['remark']) == (45, '45m 기준')
    assert (_ln(o, 'base')['spec'], _ln(o, 'base')['qty']) == ('SG520*520', 3)
    assert (_ln(o, 'electric')['qty'], _ln(o, 'electric')['remark']) == (1, '현장 확인 필요')
    assert (_ln(o, 'air_guide')['qty'], _ln(o, 'air_guide')['unit_price']) == (1, 20000)
    assert (_ln(o, 'equip')['qty'], _ln(o, 'equip')['remark']) == (0, '사용 시 추가')
    names = [(w['name'], w['rule']) for w in o['labor']]
    assert names == [('천장형 4way (3대)', 'install15'), ('배관', 'pipe'), ('에어가이드', 'per_line')]   # 여러 대 → (3대)
    assert o['labor'][1]['note']                                        # LG 는 배관 굵기를 몰라 15로 넣었다고 알림
    # 전기·에어가이드·장비는 안에 한 번 — 두 번째 제품은 제 묶음만
    b2 = eq.add_product(no, _item('TW1101A2HL'), 1, 5, [l['item_code'] for l in o['lines']])
    assert [l['item_code'] or l['kind'] for l in b2['lines']] == ['product', 'install', 'drain', 'pipe', 'base']
    assert b2['lines'][4]['spec'] == 'SG520*520' and b2['lines'][3]['qty'] == 15
    with pytest.raises(eq.QuoteError):
        eq.add_product(no, _item('PQ0830T2SF'), 1, 5, [])                # 꺼진 줄은 못 넣음
    with pytest.raises(eq.QuoteError):
        eq.add_product(no, _item('TW0721B2HL'), 0, 5, [])


def test_calc_pipe_deduction_margin_unknown_reasons(db):
    no = _new()
    d, o = _with_product(no, qty=2)
    _ln(o, 'pipe')['qty'], _ln(o, 'pipe')['qty_manual'] = 50, True     # 배관 50m(손으로 고침)
    r = eq.preview(no, o)
    pipe = [w for w in r['labor'] if w['rule'] == 'pipe'][0]
    assert pipe['qty'] == 20 and pipe['amount'] == 20 * 26000            # 50 − 15 × 2
    assert _ln(r, 'pipe')['remark'] == '50m 기준'
    t = r['totals']
    assert t['margin_amount'] is None                                   # 받침대·전기 원가를 몰라 마진 비움
    assert any('실외기받침대' in x for x in t['unknown']) and any('전기공사' in x for x in t['unknown'])
    assert t['supply'] == 2 * 1606000 + _extra(2, 50) + SHARED
    # 받침대·전기 원가를 넣으면 마진이 나온다
    _costs_known(o)
    t2 = eq.preview(no, o)['totals']
    assert t2['unknown'] == [] and t2['margin_amount'] == t2['supply'] - t2['cost_total']
    # 에어가이드 도급 줄을 지우면 다시 '모름'(원가가 도급비인데 이어진 줄이 없음)
    o['labor'] = [w for w in o['labor'] if w['from_line_key'] != _ln(o, 'air_guide')['key']]
    t3 = eq.preview(no, o)['totals']
    assert t3['margin_amount'] is None and any('에어가이드' in x for x in t3['unknown'])
    # 제품 원가(VAT 모름) → 제품대 모름
    d4, o4 = _with_product(_new(token='tok-cccccccc'), model='TW1101A2HL')
    o4['lines'][0]['vendor_vat'] = None
    with eq._conn() as conn:
        conn.execute("UPDATE est_product_price SET vat=NULL WHERE product_id=(SELECT id FROM est_product WHERE model='TW1101A2HL')")
    o4['lines'][0]['id'] = None
    t4 = eq.preview(d4['estimate']['est_no'], o4)['totals']
    assert t4['margin_amount'] is None and any('제품 원가' in x for x in t4['unknown'])


def test_empty_price_is_not_zero(db):
    no = _new()
    d = eq.get(no)
    o = d['options'][0]
    o['lines'] = [{'key': 'm1', 'kind': 'other', 'name': '직접 줄', 'qty': 2, 'unit': '식', 'unit_price': None,
                   'cost_kind': 'other', 'source_type': 'manual'}]
    t = eq.preview(no, o)['totals']
    assert t['incomplete'] and t['margin_amount'] is None and t['supply'] == 0


def test_save_freezes_prices_and_records_event(db):
    no = _new()
    d, o = _with_product(no, qty=2)
    _ln(o, 'pipe')['qty'], _ln(o, 'pipe')['qty_manual'] = 40, True
    s = eq.save(no, {'version': d['estimate']['_version'], 'estimate': {'customer': '바뀐 고객'}, 'options': [o]}, ADMIN, 'KK')
    so = s['options'][0]
    assert s['estimate']['customer'] == '바뀐 고객' and s['estimate']['_version'] == 2
    assert so['title'] == 'LG 천장형 냉난방기 설치 공사의 건 (2대)'
    assert so['totals']['supply'] == 2 * 1606000 + _extra(2, 40) + SHARED
    assert _ln(so, 'pipe')['qty'] == 40 and _ln(so, 'pipe')['qty_manual'] is True    # 손으로 고친 수량은 저장 뒤에도
    # 새 단가를 받거나 기준가를 바꿔도 저장된 줄 단가는 그대로(설계 2-2) — 화면에는 '새 단가 있음'만
    with eq._conn() as conn:
        ep.record_source(conn, {'source_key': 'photo:new', 'kind': 'monthly', 'vendor': '엘림', 'brand': 'LG',
                                'received_on': '2026-12-20'},
                         [{'product_id': _item('TW0721B2HL'), 'price': 9990000, 'vat': 1}], '시험')
        conn.execute("UPDATE est_sale_rate SET price=999000 WHERE item_code='drain'")
    again = eq.get(no)['options'][0]
    assert again['lines'][0]['unit_price'] == 1606000 and again['lines'][2]['unit_price'] == 100000
    assert again['lines'][0]['newer']['price'] == 9990000 and again['lines'][0]['newer']['old'] == 1690000
    # 화면이 단가표 값을 바꿔 보내도 굳힌 거래처 판매가를 씀
    again['lines'][0]['vendor_price'] = 1
    s2 = eq.save(no, {'version': 2, 'estimate': {}, 'options': [again]}, ADMIN, 'KK')
    assert s2['options'][0]['lines'][0]['unit_price'] == 1606000
    acts = [e['action'] for e in s2['events']]
    assert acts == ['save', 'save', 'create'] and s2['events'][1]['detail']['head']['customer'] == ['시험 고객', '바뀐 고객']


def test_price_override_marked_and_discount(db):
    no = _new()
    d, o = _with_product(no)
    o['lines'][1]['unit_price'] = 450000
    o['lines'][1]['price_overridden'] = True
    o['discount_pct'] = 10
    o['discount_amount'] = 6000
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')['options'][0]
    assert s['lines'][1]['price_overridden'] is True and s['lines'][1]['base_price'] == 400000
    assert s['lines'][0]['unit_price'] == 1521000                       # 1,690,000 × 0.9 천 원 올림
    assert s['totals']['supply'] == 1521000 + _extra(1) + 50000 + SHARED - 6000      # 설치 50,000 더 받음
    assert s['totals']['vat'] == 274000 and s['totals']['discount_warn'] is False
    o2 = s
    o2['lines'][1]['unit_price'] = 400000                                # 기준가로 되돌리면 표시도 풀림
    s3 = eq.save(no, {'version': 2, 'estimate': {}, 'options': [o2]}, ADMIN, 'KK')['options'][0]
    assert s3['lines'][1]['price_overridden'] is False


def test_stale_version_and_failed_save_writes_nothing(db):
    no = _new()
    d, o = _with_product(no)
    eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    with pytest.raises(eq.StaleQuote):
        eq.save(no, {'version': 1, 'estimate': {'customer': '늦은 저장'}, 'options': [o]}, ADMIN, 'KK')
    cur = eq.get(no)
    good = cur['options'][0]
    bad = dict(good, lines=good['lines'] + [{'key': 'x', 'kind': 'other', 'name': '이상한 줄', 'qty': '많이', 'source_type': 'manual'}])
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': 2, 'estimate': {'customer': '반쯤 저장?'}, 'options': [bad]}, ADMIN, 'KK')
    after = eq.get(no)
    assert after['estimate']['customer'] == '시험 고객' and after['estimate']['_version'] == 2   # 머리도 안 바뀜(한 트랜잭션)
    # 다른 견적의 줄 id 를 끼워 넣으면 거절
    no2 = _new(token='tok-bbbbbbbb')
    d2, o2 = _with_product(no2)
    s2 = eq.save(no2, {'version': 1, 'estimate': {}, 'options': [o2]}, ADMIN, 'KK')
    foreign = dict(after['options'][0], lines=after['options'][0]['lines'] + [s2['options'][0]['lines'][0]])
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': 2, 'estimate': {}, 'options': [foreign]}, ADMIN, 'KK')
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': 2, 'estimate': {'status': 'won'}, 'options': [after['options'][0]]}, ADMIN, 'KK')


def test_copy_option_and_brand_switch(db):
    no = _new()
    d, o = _with_product(no, qty=2)
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    o1 = s['options'][0]
    sw = eq.brand_switch(no, dict(o1), '삼성')
    p = sw['lines'][0]
    assert sw['brand'] == '삼성' and p['spec'] == 'AC072BS4PBH7SY' and p['remark'] == '4Way / 18평형' and p['check_note'].startswith('브랜드를 바꿔')
    assert p['unit_price'] == 1340000 and p['qty'] == 2                  # 1,410,000 × 0.95 천 원 올림
    assert sw['title'].startswith('삼성 천장형')
    # 맞는 평형이 없으면 '모델 고르기 필요' — 금액 0, 합계 덜 됨
    with eq._conn() as conn:
        conn.execute("UPDATE est_product SET pyeong=19 WHERE model='AC072BS4PBH7SY'")
    sw2 = eq.brand_switch(no, dict(o1), '삼성')
    assert sw2['lines'][0]['needs_pick'] is True and sw2['lines'][0]['amount'] == 0
    assert sw2['totals']['margin_amount'] is None and sw2['totals']['incomplete']
    # 두 안으로 저장 → 1안 그대로, 2안 새로
    sw['label'] = '2안'                                                  # 화면 [이 안 복사]처럼 id 를 비운 새 안
    sw['id'] = None
    for x in sw['lines'] + sw['labor']:
        x['id'] = None
    s2 = eq.save(no, {'version': 2, 'estimate': {}, 'options': [o1, sw]}, ADMIN, 'KK')
    assert [x['label'] for x in s2['options']] == ['1안', '2안']
    assert s2['options'][0]['lines'][0]['spec'] == 'TW0721B2HL' and s2['options'][1]['brand'] == '삼성'
    # 2안 지우기
    s3 = eq.save(no, {'version': 3, 'estimate': {}, 'options': [s2['options'][0]]}, ADMIN, 'KK')
    assert len(s3['options']) == 1 and s3['events'][0]['detail']['removed'] == ['2안']


def test_list_filters_and_owner(db):
    a = _new(token='tok-aaaa1111')
    _new(user=PILOT, me='PL', token='tok-aaaa2222', customer='담당 고객')
    mine = eq.list_estimates('PL', PILOT['email'])
    assert [r['customer'] for r in mine['rows']] == ['담당 고객'] and mine['stats']['draft'] == 1
    allr = eq.list_estimates(None, '')
    assert len(allr['rows']) == 2
    assert [r['est_no'] for r in eq.list_estimates(None, '', q=a[-4:])['rows']] == [a]
    assert eq.list_estimates(None, '', status='won')['rows'] == []
    with pytest.raises(eq.QuoteError):
        eq.list_estimates(None, '', date_from='12/01')


def test_permissions_unit(db, monkeypatch):
    assert eq.can_use(ADMIN) and eq.can_use(PILOT) and not eq.can_use({'email': 'x@y', 'permission_level': 'user'})
    assert not eq.can_use(dict(ADMIN, gw_field=True))
    row = {'owner_initial': 'PL', 'created_by_email': 'pilot@itg-aircon.com'}
    assert eq.can_open(PILOT, row, 'PL') and eq.can_open(ADMIN, row, 'KK') and not eq.can_open(OTHER, row, 'OT')
    assert eq.can_use(OTHER)                                       # 'CEO · 기술영업' 겸직(JW·YG)도 기술영업
    monkeypatch.setenv('EST_USERS', 'nobody@itg-aircon.com')        # 옛 .env 명단은 더 읽지 않는다
    assert eq.can_use(PILOT)


def test_permissions_by_department(db, monkeypatch, caplog):
    monkeypatch.setattr(eq, '_alert_at', {})
    """12-04 부장님 "견적서는 어드민을 포함한 기술영업인원" — 다른 부서·퇴사·휴직·현장 직원은 닫힘."""
    seed_sales(('박지원', '경영지원', 'support@itg-aircon.com'), ('최시공', '기술영업', 'field@itg-aircon.com'))
    seed_sales(('정휴직', '기술영업', 'leave@itg-aircon.com'), status='휴직')
    seed_sales(('한퇴사', '기술영업', 'gone@itg-aircon.com'), status='퇴사')
    u = lambda email, **k: dict({'email': email, 'permission_level': 'user'}, **k)  # noqa: E731
    assert not eq.can_use(u('support@itg-aircon.com'))
    assert not eq.can_use(u('leave@itg-aircon.com')) and not eq.can_use(u('gone@itg-aircon.com'))
    assert not eq.can_use(u('field@itg-aircon.com', gw_field=True))
    assert eq.can_use(u('PILOT@itg-aircon.com'))                    # 메일 대소문자 무관
    assert not eq.can_use(u('')) and not eq.can_use(None)

    def boom(_e):
        raise RuntimeError('db locked')
    monkeypatch.setattr(hr, 'find_by_email', boom)                  # 부서를 못 읽으면 닫고 경고
    with caplog.at_level('WARNING'):
        assert not eq.can_use(PILOT)
    assert eq.can_use(ADMIN)                                        # 관리자는 부서와 무관
    hits = [r for r in caplog.records if '부서를 읽지 못해' in r.getMessage()]
    assert hits and hits[0].levelname == 'ERROR'                    # 처음은 ERROR(슬랙 에러 알림), 곧바로 다시는 WARNING
    caplog.clear()
    with caplog.at_level('WARNING'):
        assert not eq.can_use(OTHER)
    assert [r.levelname for r in caplog.records if '부서를 읽지 못해' in r.getMessage()] == ['WARNING']


def test_menu_and_guard_use_same_rule(db, client):
    """메뉴 표시(groupware._est_menu)와 화면·API 가드가 같은 can_use 를 쓴다."""
    from dashboard.blueprints.groupware import _est_menu
    assert _est_menu(PILOT) and not _est_menu({'email': 'x@itg-aircon.com', 'permission_level': 'user'})
    _login(client, {'email': 'x@itg-aircon.com', 'name': '김밖', 'permission_level': 'user'})
    assert client.get('/api/estimates/list').status_code == 403
    assert client.get('/api/estimates/seal/G').status_code == 403
    _login(client, PILOT)
    assert client.get('/api/estimates/list').status_code == 200


# ── 화면 API ─────────────────────────────────────────────────────────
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
    return app.test_client()


def _login(client, user):
    with client.session_transaction() as s:
        s.clear()
        s['user'] = dict(user)


def test_api_flow(client):
    _login(client, PILOT)
    r = client.post('/api/estimates/create', json={'client_token': 'tok-api00001', 'customer': '고객'}).get_json()
    no = r['est_no']
    assert r['success'] and r['created']
    assert client.post('/api/estimates/create', json={'client_token': 'tok-api00001'}).get_json()['est_no'] == no
    g = client.get(f'/api/estimates/{no}').get_json()
    assert g['estimate']['owner_initial'] == 'PL' and 'client_token' not in g['estimate']
    m = client.get('/api/estimates/meta').get_json()
    assert m['brands'] == ['LG', '삼성'] and len(m['labor']) == 8     # 철거 두 공종은 하나로(중복 정리)
    assert m['staff'][-1]['name'] == '대표번호'
    cat = client.get('/api/estimates/catalog?brand=LG').get_json()
    item = [i for i in cat['items'] if i['model'] == 'TW0721B2HL'][0]
    o = g['options'][0]
    b = client.post(f'/api/estimates/{no}/add-product', json={'item_id': item['id'], 'qty': 1, 'discount_pct': 5}).get_json()['result']
    o['lines'], o['labor'] = b['lines'], b['labor']
    c = client.post(f'/api/estimates/{no}/calc', json={'option': o}).get_json()['result']
    assert c['totals']['supply'] == 1606000 + _extra(1) + SHARED
    s = client.post(f'/api/estimates/{no}/save', json={'version': 1, 'estimate': {}, 'options': [o]})
    assert s.status_code == 200 and s.get_json()['estimate']['_version'] == 2
    r409 = client.post(f'/api/estimates/{no}/save', json={'version': 1, 'estimate': {}, 'options': [o]})
    assert r409.status_code == 409 and r409.get_json()['stale']
    bad = client.post(f'/api/estimates/{no}/save', json={'version': 2, 'estimate': {'lead_no': '없는번호'}, 'options': [o]})
    assert bad.status_code == 400 and '리드 번호' in bad.get_json()['message']
    lst = client.get('/api/estimates/list').get_json()
    assert [x['est_no'] for x in lst['rows']] == [no]
    # 다른 시범 사용자는 남의 견적을 못 봄, 관리자는 봄
    _login(client, OTHER)
    assert client.get(f'/api/estimates/{no}').status_code == 403
    assert client.post(f'/api/estimates/{no}/save', json={'version': 2, 'estimate': {}, 'options': [o]}).status_code == 403
    assert client.get('/api/estimates/list').get_json()['rows'] == []
    assert client.get('/api/estimates/list?who=all').get_json()['rows'] == []    # 관리자가 아니면 '전체'도 내 것만
    _login(client, ADMIN)
    assert client.get(f'/api/estimates/{no}').status_code == 200
    assert len(client.get('/api/estimates/list?who=all').get_json()['rows']) == 1
    assert client.get('/api/estimates/E-9999-0001').status_code == 404


def test_api_blocked_without_pilot(client, monkeypatch):
    _login(client, {'email': 'staff@itg-aircon.com', 'name': '박직원', 'permission_level': 'user'})
    assert client.get('/api/estimates/list').status_code == 403
    assert client.post('/api/estimates/create', json={'client_token': 'tok-xxxxxxxx'}).status_code == 403
    r = client.get('/estimates')
    assert r.status_code == 302 and r.headers['Location'].endswith('/home')
    _login(client, dict(ADMIN, gw_field=True))
    assert client.get('/api/estimates/list').status_code in (302, 403)


def test_menu_shows_estimates_only_for_pilot():
    def labels(nav):
        return [i['label'] for a in nav['areas'] for i in a.get('items', [])] if 'areas' in nav else []
    staff = gw.build_nav('/estimates', 'user')
    pilot = gw.build_nav('/estimates', 'user', est=True)
    flat = lambda nav: [i['label'] for i in nav['items']]
    assert '견적서' not in flat(staff) and '견적서' in flat(pilot)
    act = [i['label'] for i in gw.build_nav('/estimates/E-2612-0001', 'admin', est=True)['items'] if i['active']]
    assert act == ['견적서']
    act2 = [i['label'] for i in gw.build_nav('/estimates/prices', 'admin', est=True)['items'] if i['active']]
    assert act2 == ['견적 단가표']


def test_linked_labor_qty_zero_is_unknown_not_free(db):
    """설치 도급 수량을 손으로 0으로 두면 원가 0이 아니라 '모름'(12-03 조용한 실패 점검)."""
    no = _new()
    d, o = _with_product(no)
    _costs_known(o)                                                     # 받침대·전기 원가는 넣어 '모름' 까닭을 하나로
    assert eq.preview(no, o)['totals']['unknown'] == []
    inst = [w for w in o['labor'] if w['rule'] == 'install15'][0]
    inst['qty'], inst['qty_manual'] = 0, True
    t = eq.preview(no, o)['totals']
    assert t['margin_amount'] is None and any('수량이 0' in x for x in t['unknown'])


def test_save_with_unknown_cost_stores_no_partial_cost(db):
    """원가를 다 모르면 일부만 더한 원가·마진을 DB에 남기지 않는다(목록·통계가 그 값을 믿지 않게)."""
    no = _new()
    d, o = _with_product(no)
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    assert s['options'][0]['totals']['margin_amount'] is None
    with eq._conn() as conn:
        r = conn.execute('SELECT supply, cost_product, cost_labor, margin_amount, margin_pct, cost_unknown '
                         'FROM estimate_option').fetchone()
    assert r['supply'] > 0 and r['cost_product'] is None and r['cost_labor'] is None and r['margin_amount'] is None
    assert '실외기받침대' in r['cost_unknown']


def test_staff_contact_can_be_changed_again(db):
    """견적서 꼬리 '담 당 자 : 이름 / 전화' — 한 번 넣은 뒤에도 다른 사람·이름만·전화만·비우기로 다시 바꿔 저장되고, 다시 열면 그 값(12-05 부장님)."""
    no = _new()
    d = eq.get(no)
    v = d['estimate']['_version']

    def put(**head):
        nonlocal v
        s = eq.save(no, {'version': v, 'estimate': head, 'options': d['options']}, ADMIN, 'KK')
        v = s['estimate']['_version']
        e = eq.get(no)['estimate']
        return e['staff_name'], e['staff_phone']

    assert put(staff_name='강정권', staff_phone='01037115314') == ('강정권', '010-3711-5314')   # 처음 넣기(번호 모양 정리)
    assert put(staff_name='권진현', staff_phone='010-8555-3859') == ('권진현', '010-8555-3859')   # 다른 사람으로
    assert put(staff_phone='010-1111-2222') == ('권진현', '010-1111-2222')                        # 전화만
    assert put(staff_name='권진현 과장') == ('권진현 과장', '010-1111-2222')                       # 이름만
    assert put(staff_name='', staff_phone='') == ('', '')                                        # 비우기
    assert '담당자 연락처' in eq.form_missing(eq.get(no)['estimate'])                              # 비우면 보내기 전 채울 칸으로
