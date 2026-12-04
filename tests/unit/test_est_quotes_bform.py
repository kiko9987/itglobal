"""견적서 기본 줄 = 부장님 삼성 양식(B, '삼성_견적서_양식_삼한_입고가 기준_2025.01_글로벌.xlsx') 대조(12-03).

기준: 담당자가 기기(브랜드·종류·평형)를 고르고 수량만 넣으면 고객에게 나갈 수 있는 견적이 된다(12-03 부장님 "삼성 양식은 기기값과
수량만 바꾸면 완성본으로 나갈 수 있게 해놓은거야"). 그래서 B 양식에 같은 입력을 넣었을 때의 줄 구성(품명·규격·단위·수량·비고)과
견적명·금액 한글을 표본 10건으로 못 박는다. 금액은 단가표가 달라(B 는 2025.01 출하가) 맞추지 않는다 — 설치비만 B 표23 값.

B 양식 수식(싱글_단일품목 1·2·3대 장):
  제품    K='{종류} ({등급})'(단가표 C열 '_'→' ') · X=모델명 · AG='대' · AU='{Way} / {평형}평형'(천장형) 또는 '{평형}평형'
  설치    '제품 설치비' · '표준설치비' · '대' · 단가 = 표23[종류/평형]
  드레인  '드레인공사비' · 'PVC/보온' · '식'
  배관    '배관공사비' · '동관 및 통신선' · 'm' · 15 · AU=수량&'m 기준'
  받침대  '실외기받침대' · 'SG520*520' · 'EA'
  (안에 한 번) '전기공사' · '차단기 및 실/내외 전원' · 'EA' · 1 · '현장확인 필요'
             '에어가이드' · '알류미늄/풍향변경' · 'EA' · 1 · '선택사항'
             '장비사용료' · '크레인/사다리차' · 'EA' · 0 · '사용시 추가'
             '할인' · 'NEGO' · '식' · 1 · '현장 확인 후 협의'
  견적명 ="삼성 "&종류(여럿이면 ' / ')&" 설치 공사의 건 ("&대수&"대)" · 금액 ="일금 "&NUMBERSTRING(합계,1)&" 원정 (VAT별도)"
B 와 일부러 다르게 둔 것(맞춤법·띄어쓰기만): '알류미늄'→'알루미늄', '현장확인 필요'→'현장 확인 필요', '선택사항'→'선택 사항',
'사용시 추가'→'사용 시 추가'. B 는 같은 제품 여러 대일 때 묶음 줄 수량을 손으로 바꿔야 하지만 여기서는 대수를 따라간다.
"""
import pytest

from dashboard.services import est_quotes as eq
from dashboard.services import est_products as ep
from dashboard.services import estimates as est
from dashboard.services import groupware as gw
from dashboard.services import hr

USER = {'email': 'gw-admin@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}

# 삼성 삼한 단가표 줄(운영 단가표의 모양 그대로 — 묶음 이름·방향·등급·평형) + LG 하나
SS = [
    {'model': 'AC110BS4PHH7SY', 'kind': '무풍 4way 냉난방 프리미엄 +Wifi내장', 'direction': '4Way', 'grade': '4', 'phase': '3상',
     'pyeong': 30, 'pyeong_label': '30', 'buy_price': 1690000, 'buy_vat_included': 1, 'pipe_spec': '9/15'},
    {'model': 'AC023CS1PBH1SY', 'kind': '무풍 1way 냉난방 +Wifi내장', 'direction': '1Way', 'grade': '3', 'phase': '단상',
     'pyeong': 6, 'pyeong_label': '6', 'buy_price': 920000, 'buy_vat_included': 1, 'pipe_spec': '6/9'},
    {'model': 'AP110CSPDBC1S', 'kind': 'PAC 인버터 (냉전)', 'direction': '', 'grade': '3', 'phase': '단상',
     'pyeong': 30, 'pyeong_label': '30', 'buy_price': 1470000, 'buy_vat_included': 1, 'pipe_spec': '9/15'},
    {'model': 'AR07C9180HZS', 'kind': '무풍벽걸이 냉난방', 'direction': '벽걸이', 'grade': '2', 'phase': '단상',
     'pyeong': 7, 'pyeong_label': '7', 'buy_price': 830000, 'buy_vat_included': 1, 'pipe_spec': '6/9'},
    {'model': 'AP072BAPPBH2S', 'kind': 'PAC 냉난방 인버터 고효율', 'direction': '', 'grade': '4', 'phase': '단상',
     'pyeong': 18, 'pyeong_label': '18', 'buy_price': 1200000, 'buy_vat_included': 1, 'pipe_spec': '6/12'},
    {'model': 'AP29QCAPDHH1S', 'kind': 'PAC 냉난방 인버터 고효율', 'direction': '', 'grade': '등급대상제외', 'phase': '3상',
     'pyeong': 80, 'pyeong_label': '80', 'buy_price': 4740000, 'buy_vat_included': 1, 'pipe_spec': '12/25'},
]
LG = [
    {'model': 'TW1101A2HL', 'kind': '싱글 일반', 'subkind': '4WAY 프리미엄+ (듀얼히든) PRO3', 'mode': '냉난방', 'direction': '4Way',
     'phase': '단상', 'pyeong': 30, 'pyeong_label': '30평', 'buy_price': 2070000, 'buy_vat_included': 1},
]
# B 표23(설치비) 가운데 표본에 쓰는 줄 — 0단계가 운영 판매 기준가에 넣은 것과 같은 모양
T23 = [
    ('천장형_냉난방기', '4Way / 30_(3상)', 30, 400000), ('천장형_냉난방기', '4Way / 30_(단상)', 30, 400000),
    ('천장형_냉난방기', '1Way / 6', 6, 280000), ('스탠드_냉방기', '30_(3등급)', 30, 250000),
    ('벽걸이_냉난방기', '7_(2등급)', 7, 100000), ('스탠드_냉난방기', '18_(4등급)', 18, 230000),
    ('스탠드_냉난방기', '80_(등급제외)', 80, 450000),
]
RATES = [{'source_key': f't23-{i}', 'item_code': 'install', 'name': '제품 설치비', 'unit': '대', 'kind_filter': k, 'spec': s,
          'pyeong_from': p, 'pyeong_to': p, 'price': v} for i, (k, s, p, v) in enumerate(T23)] + [
    {'source_key': 'drain-s', 'item_code': 'drain', 'name': '드레인', 'unit': '식', 'price': 100000},
    {'source_key': 'pipe', 'item_code': 'pipe', 'name': '냉매 배관', 'unit': 'm', 'price': 35000},
    {'source_key': 'b520', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG520', 'unit': 'EA', 'price': 30000},
    {'source_key': 'b730', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG730', 'unit': 'EA', 'price': 50000},
    {'source_key': 'elec', 'item_code': 'electric', 'name': '전기공사', 'unit': '식', 'price': 100000},
    {'source_key': 'ag', 'item_code': 'air_guide', 'name': '에어가이드', 'spec': '알루미늄/외', 'unit': 'EA', 'price': 20000},
]


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, est, eq):
        monkeypatch.setattr(mod, '_db', lambda: d)
        if hasattr(mod, '_table_ready'):
            monkeypatch.setattr(mod, '_table_ready', False)
    import dashboard.services.gw_schedule as gs
    monkeypatch.setattr(gs, 'owner_names', lambda: {'KK': '고광일'})
    with est._conn() as conn:
        est.import_book(conn, {'source_key': 'ss', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2026-11', 'title': '삼성'},
                        SS, '시험')
        est.import_book(conn, {'source_key': 'lg', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12', 'title': 'LG'},
                        LG, '시험')
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
        est.import_keyed(conn, 'est_labor_item', LABOR, '시험')
        ep.migrate_books(conn, '시험')          # 12-03 다시 잡기 — 옛 판 → 모델별 단가. 아래 B 양식 금액은 그대로여야 한다
    return d


LABOR = [
    {'source_key': 'c4-1', 'trade': '천싱', 'name': '천장형 4way (1대)', 'spec': '25~40평', 'unit': '대', 'price': 650000,
     'remark': '당일설치15m기준'},
    {'source_key': 'c4-3', 'trade': '천싱', 'name': '천장형 4way (3대)', 'spec': '25~40평', 'unit': '대', 'price': 650000,
     'remark': '2일설치 15m 기준'},
    {'source_key': 'c1-1', 'trade': '천싱', 'name': '천장형 1way (1대)', 'spec': '6~10평', 'unit': '대', 'price': 450000,
     'remark': '당일설치15m기준'},
    {'source_key': 'w1', 'trade': '벽', 'name': '벽걸이', 'spec': '6평 ~11평', 'unit': '대', 'price': 80000, 'remark': '기본배관없음'},
    {'source_key': 'wp9', 'trade': '벽', 'name': '배관', 'spec': '9', 'unit': 'm', 'price': 18000},
    {'source_key': 'p9', 'trade': '천싱', 'name': '배관', 'spec': '9', 'unit': 'm', 'price': 18000},
    {'source_key': 'p15', 'trade': '천싱', 'name': '배관', 'spec': '15', 'unit': 'm', 'price': 26000},
]


def _build(picks):
    """picks = [(모델, 대수), ...] — 화면에서 제품 고르기를 차례로 누른 것과 같게 한 안을 만들어 계산."""
    no = eq.create(USER, 'KK', {'customer': '시험'}, 'tok-bform-' + '-'.join(m[:4] for m, _ in picks).lower())['est_no']
    o = eq.get(no)['options'][0]
    o['lines'], o['labor'] = [], []
    with eq._conn() as conn:
        ids = {r[0]: r[1] for r in conn.execute('SELECT model, id FROM est_product')}
    for model, n in picks:
        b = eq.add_product(no, ids[model], n, 0, [l['item_code'] for l in o['lines']])
        o['lines'] += b['lines']
        o['labor'] += b['labor']
    return eq.preview(no, o)


def _rows(o):
    return [(r['name'], r['spec'], r['unit'], r['qty'], r['remark']) for r in eq.form_lines(o)]


def _block(name, model, n, remark):
    return [(name, model, '대', n, remark),
            ('제품 설치비', '표준설치비', '대', n, ''),
            ('드레인공사비', 'PVC/보온', '식', n, ''),
            ('배관공사비', '동관 및 통신선', 'm', 15 * n, f'{15 * n}m 기준'),
            ('실외기받침대', 'SG520*520', 'EA', n, '')]


TAIL = [('전기공사', '차단기 및 실/내외 전원', 'EA', 1, '현장 확인 필요'),
        ('에어가이드', '알루미늄/풍향변경', 'EA', 1, '선택 사항'),
        ('장비사용료', '크레인/사다리차', 'EA', 0, '사용 시 추가'),
        ('할인', 'NEGO', '식', 1, '현장 확인 후 협의')]

CEIL30 = ('천장형 냉난방기 (4등급)', 'AC110BS4PHH7SY', '4Way / 30평형')
CEIL6 = ('천장형 냉난방기 (3등급)', 'AC023CS1PBH1SY', '1Way / 6평형')
STAND_C30 = ('스탠드 냉방기 (3등급)', 'AP110CSPDBC1S', '30평형')
WALL7 = ('벽걸이 냉난방기 (2등급)', 'AR07C9180HZS', '7평형')
STAND_H18 = ('스탠드 냉난방기 (4등급)', 'AP072BAPPBH2S', '18평형')


def _blk(p, n):
    return _block(p[0], p[1], n, p[2])


# (이름, 고른 것, 기대 줄, 기대 견적명, 설치비 단가들(B 표23))
SAMPLES = [
    ('1대 장 그대로 — 천장형 4Way 30(3상)', [('AC110BS4PHH7SY', 1)], _blk(CEIL30, 1) + TAIL,
     '삼성 천장형 냉난방기 설치 공사의 건 (1대)', [400000]),
    ('천장형 1Way 6', [('AC023CS1PBH1SY', 1)], _blk(CEIL6, 1) + TAIL,
     '삼성 천장형 냉난방기 설치 공사의 건 (1대)', [280000]),
    ('스탠드 냉방 30', [('AP110CSPDBC1S', 1)], _blk(STAND_C30, 1) + TAIL,
     '삼성 스탠드 냉방기 설치 공사의 건 (1대)', [250000]),
    ('벽걸이 냉난방 7 — 받침대도 넣음(B 2대 장)', [('AR07C9180HZS', 1)], _blk(WALL7, 1) + TAIL,
     '삼성 벽걸이 냉난방기 설치 공사의 건 (1대)', [100000]),
    ('2대 장 — 천장형 1Way 6 + 벽걸이 7', [('AC023CS1PBH1SY', 1), ('AR07C9180HZS', 1)],
     _blk(CEIL6, 1) + _blk(WALL7, 1) + TAIL,
     '삼성 천장형 냉난방기 / 벽걸이 냉난방기 설치 공사의 건 (2대)', [280000, 100000]),
    ('3대 장 — 천장형 6 + 스탠드 냉방 30 + 벽걸이 7', [('AC023CS1PBH1SY', 1), ('AP110CSPDBC1S', 1), ('AR07C9180HZS', 1)],
     _blk(CEIL6, 1) + _blk(STAND_C30, 1) + _blk(WALL7, 1) + TAIL,
     '삼성 천장형 냉난방기 / 스탠드 냉방기 / 벽걸이 냉난방기 설치 공사의 건 (3대)', [280000, 250000, 100000]),
    ('같은 천장형 3대 — 묶음 수량이 대수를 따라감', [('AC110BS4PHH7SY', 3)], _blk(CEIL30, 3) + TAIL,
     '삼성 천장형 냉난방기 설치 공사의 건 (3대)', [400000]),
    ('스탠드 냉난방 18 2대', [('AP072BAPPBH2S', 2)], _blk(STAND_H18, 2) + TAIL,
     '삼성 스탠드 냉난방기 설치 공사의 건 (2대)', [230000]),
    ('벽걸이 2대 + 천장형 1대', [('AR07C9180HZS', 2), ('AC110BS4PHH7SY', 1)],
     _blk(WALL7, 2) + _blk(CEIL30, 1) + TAIL,
     '삼성 벽걸이 냉난방기 / 천장형 냉난방기 설치 공사의 건 (3대)', [100000, 400000]),
    ('LG 천장형 30 — 등급 없는 단가표는 품명에 등급 없음', [('TW1101A2HL', 1)],
     _block('천장형 냉난방기', 'TW1101A2HL', 1, '4Way / 30평형') + TAIL,
     'LG 천장형 냉난방기 설치 공사의 건 (1대)', [400000]),
]


@pytest.mark.parametrize('label,picks,rows,title,inst', SAMPLES, ids=[s[0] for s in SAMPLES])
def test_lines_match_b_form(db, label, picks, rows, title, inst):
    o = _build(picks)
    assert _rows(o) == rows
    assert o['title'] == title
    assert [l['unit_price'] for l in o['lines'] if l['item_code'] == 'install'] == inst
    # 기기와 수량만 넣었을 때 합계가 다 된다(단가 빈 줄·모델 고르기 없음)
    assert o['totals']['incomplete'] == []
    assert o['totals']['amount_text'] == f"일금 {eq.won_korean(o['totals']['supply'])} 원정 (VAT별도)"


def test_qty_follows_units_until_hand_edit(db):
    o = _build([('AC110BS4PHH7SY', 1)])
    p = o['lines'][0]
    p['qty'] = 4
    r = eq.calc_option(o)
    assert [(l['item_code'] or 'product', l['qty']) for l in r['lines'][:5]] == \
        [('product', 4), ('install', 4), ('drain', 4), ('pipe', 60), ('base', 4)]
    assert r['lines'][3]['remark'] == '60m 기준'
    pipe = [w for w in r['labor'] if w['rule'] == 'pipe'][0]
    assert pipe['qty'] == 0                                              # 60 − 15 × 4
    # 배관을 손으로 고치면 더는 따라가지 않고, 비고는 그 수량으로
    r['lines'][3]['qty'], r['lines'][3]['qty_manual'] = 70, True
    r['lines'][0]['qty'] = 2
    r2 = eq.calc_option(r)
    assert r2['lines'][3]['qty'] == 70 and r2['lines'][3]['remark'] == '70m 기준' and r2['lines'][1]['qty'] == 2
    assert [w for w in r2['labor'] if w['rule'] == 'pipe'][0]['qty'] == 40   # 70 − 15 × 2
    # 비고를 손으로 바꾸면 그대로 둔다
    r2['lines'][3]['remark'] = '천장 안 배관'
    assert eq.calc_option(r2)['lines'][3]['remark'] == '천장 안 배관'


def test_pipe_deduction_is_per_block(db):
    """제품마다 배관 줄이 하나 — 도급 15m 차감도 그 묶음 설치 대수만큼(두 묶음 합으로 두 번 빼지 않음)."""
    o = _build([('AC110BS4PHH7SY', 2), ('AC023CS1PBH1SY', 1)])
    pipes = [l for l in o['lines'] if l['item_code'] == 'pipe']
    assert [l['qty'] for l in pipes] == [30, 15]
    pipes[0]['qty'], pipes[0]['qty_manual'] = 50, True
    r = eq.calc_option(o)
    lab = {w['from_line_key']: w['qty'] for w in r['labor'] if w['rule'] == 'pipe'}
    assert lab[pipes[0]['key']] == 20 and lab[pipes[1]['key']] == 0       # 50 − 15×2, 15 − 15×1
    # 벽걸이 설치 도급은 배관을 품지 않아(기본배관없음, per_line) 그 묶음 배관은 빼지 않는다 — 옆 묶음 대수로 빼지도 않음
    w = eq.calc_option(_build([('AC110BS4PHH7SY', 3), ('AR07C9180HZS', 1)]))
    wpipe = [l for l in w['lines'] if l['item_code'] == 'pipe'][1]
    assert {x['from_line_key']: x['qty'] for x in w['labor'] if x['rule'] == 'pipe'}[wpipe['key']] == 15


def test_big_unit_base_and_grade_excluded(db):
    """B 양식에 없는 40평 넘는 제품만 받침대 SG730(JK 기준), 등급 '대상 제외'는 '(등급제외)'."""
    o = _build([('AP29QCAPDHH1S', 1)])
    assert o['lines'][0]['name'] == '스탠드 냉난방기 (등급제외)'
    assert [l['spec'] for l in o['lines'] if l['item_code'] == 'base'] == ['SG730']


@pytest.mark.parametrize('n,text', [(2490000, '이백사십구만'), (3030000, '삼백삼만'), (6380000, '육백삼십팔만'),
                                    (12345, '일만이천삼백사십오'), (100000000, '일억'), (0, '영')])
def test_won_korean_matches_numberstring(n, text):
    """B 양식 금액 칸 3개(1·2·3대 장 계산값) + 엑셀 NUMBERSTRING(…,1) 규칙."""
    assert eq.won_korean(n) == text


def test_order_keeps_blocks_after_adding_second_product(db):
    """두 번째 제품을 넣어도 B 순서 — 제품 묶음들 → 전기·에어가이드·장비 → 직접 넣은 줄."""
    o = _build([('AC023CS1PBH1SY', 1)])
    o['lines'].append(eq._blank_line(name='직접 줄', qty=1, unit='식', unit_price=10000))
    with eq._conn() as conn:
        iid = conn.execute("SELECT id FROM est_product WHERE model='AR07C9180HZS'").fetchone()[0]
    b = eq.add_product(eq.list_estimates(None, '')['rows'][0]['est_no'], iid, 1, 0, [l['item_code'] for l in o['lines']])
    o['lines'] += b['lines']
    r = eq.calc_option(o)
    assert [l['item_code'] or l['kind'] for l in r['lines']] == \
        ['product', 'install', 'drain', 'pipe', 'base'] * 2 + ['electric', 'air_guide', 'equip', 'other']


def test_form_head_values_and_missing(db, monkeypatch):
    """갑지 머리·꼬리 값 — 수신자·담당자 연락처는 견적에, 공급자·유효기간은 FORM 에. 빈 칸은 form_missing 이 알려 준다."""
    monkeypatch.delenv('EST_BANK_ACCOUNT', raising=False)
    no = eq.create(USER, 'KK', {'customer': '', 'attn': '김과장'}, 'tok-bform-head')['est_no']
    g = eq.get(no)
    assert g['estimate']['attn'] == '김과장'
    # 인사카드가 없어 담당자 전화를 못 찾음 → 대표번호로 슬쩍 채우지 않고 비워 '빠진 칸'으로 알린다
    assert (g['estimate']['staff_name'], g['estimate']['staff_phone']) == ('', '')
    assert {'수신 업체명(고객)', '담당자 연락처'} <= set(g['form_missing']) and any('입금 계좌' in x for x in g['form_missing'])
    s = eq.save(no, {'version': 1, 'estimate': {'customer': '시험상회', 'staff_name': '고광일', 'staff_phone': '010-0000-0000'},
                     'options': g['options']}, USER, 'KK')
    assert s['estimate']['staff_name'] == '고광일' and '수신 업체명(고객)' not in s['form_missing']
    assert eq.FORM['supplier']['name'] == '(주) 아이티글로벌' and eq.FORM['valid_days'] == 15


def test_one_unit_uses_current_base_prices_and_electric(db):
    """12-03 부장님: 배관·받침대·전기는 지금 기준가(B 양식 값 아님), 1대에도 전기공사 줄. 꼬리 문구는 줄을 따른다."""
    o = _build([('AC110BS4PHH7SY', 1)])
    price = {l['item_code']: (l['qty'], l['unit_price']) for l in o['lines'] if l['item_code'] in ('pipe', 'base', 'electric')}
    assert price == {'pipe': (15, 35000), 'base': (1, 30000), 'electric': (1, 100000)}
    # 꼬리 문구는 전기공사 줄을 따른다 — 있으면 '포함', 지우거나 0이면 '미포함'(인테리어에서 전기를 하는 현장)
    assert o['totals']['notes'][:2] == ['VAT 별도', '전기 공사 포함']
    o['lines'] = [l for l in o['lines'] if l['item_code'] != 'electric']
    assert eq.calc_option(o)['totals']['notes'][1] == '전기 공사 미포함'
    assert eq.form_notes([{'item_code': 'electric', 'qty': 0}])[1] == '전기 공사 미포함'


def test_old_tables_get_new_columns(tmp_path, monkeypatch):
    """1단계로 이미 만든 표(운영)에 새 칸(수신자·담당자 연락처·수량 따라가기)이 ALTER 로 붙는다."""
    import re
    import sqlite3
    conn = sqlite3.connect(str(tmp_path / 'old.db'))
    new = {'estimate': ('attn', 'staff_name', 'staff_phone'), 'estimate_line': ('follow_key', 'qty_rule', 'qty_manual')}
    for ddl in eq._DDL:                                                   # 1단계 모양 = 지금 DDL 에서 새 칸만 뺀 것
        m = re.search(r'CREATE TABLE IF NOT EXISTS (\w+) \(', ddl)
        drop = new.get(m.group(1), ()) if m else ()
        rows = [ln for ln in ddl.splitlines() if ln.strip().split(' ')[0] not in drop]
        conn.execute(re.sub(r',\s*\)$', ')', '\n'.join(rows).rstrip()))
    conn.execute("INSERT INTO estimate_line (option_id, remark) VALUES (1, '옛 줄')")
    eq.ensure_tables(conn)
    cols = {r[1] for r in conn.execute('PRAGMA table_info(estimate)')}
    lcols = {r[1] for r in conn.execute('PRAGMA table_info(estimate_line)')}
    assert {'attn', 'staff_name', 'staff_phone'} <= cols and {'follow_key', 'qty_rule', 'qty_manual'} <= lcols
    assert conn.execute('SELECT follow_key, qty_rule, qty_manual FROM estimate_line').fetchone() == ('', '', 0)
    eq.ensure_tables(conn)                                                # 두 번 돌려도 그대로


def test_air_guide_labor_size_follows_biggest_product(db):
    """에어가이드 도급(상부 소·중·대)은 안의 가장 큰 제품 — 벽걸이 뒤에 천장형 30평을 더하면 '소'는 어긋남으로 알린다."""
    o = _build([('AR07C9180HZS', 1), ('AC110BS4PHH7SY', 1)])
    assert eq.air_guide_size([l for l in o['lines'] if l['kind'] == 'product']) == '상부 (중)'
    ag = next(l for l in o['lines'] if l['item_code'] == 'air_guide')
    o['labor'] = [w for w in o['labor'] if w['from_line_key'] != ag['key']] + [
        eq._labor_line({'id': 1, 'name': '에어가이드', 'spec': '상부 (소)', 'unit': 'ea', 'remark': '', 'price': 20000}, 1, ag['key'], 'per_line')]
    t = eq.calc_option(o)['totals']
    assert t['margin_amount'] is None and any('에어가이드 상부 (중)' in x for x in t['unknown'])


def test_legacy_pipe_line_deducts_only_legacy_installs(db):
    """묶음이 없는 옛 줄(1단계 저장분)의 배관 도급은 옛 설치 도급 대수만 뺀다 — 새로 더한 묶음 대수까지 빼지 않는다."""
    o = _build([('AC110BS4PHH7SY', 3)])
    blk = o['lines'][0]['key']
    for l in o['lines']:
        if l.get('follow_key') == blk:
            l['follow_key'], l['qty_rule'] = '', ''                       # 1단계처럼 묶음 없는 줄로
    pipe = next(l for l in o['lines'] if l['item_code'] == 'pipe')
    pipe['qty'] = 60
    o2 = _build([('AC023CS1PBH1SY', 2)])                                  # 새 묶음 2대
    o['lines'] += o2['lines'][:5]
    o['labor'] += [w for w in o2['labor'] if w['from_line_key'] in {l['key'] for l in o2['lines'][:5]}]
    r = eq.calc_option(o)
    assert {w['from_line_key']: w['qty'] for w in r['labor'] if w['rule'] == 'pipe'}[pipe['key']] == 15   # 60 − 15×3


def test_nego_line_zero_is_plain_zero():
    """할인이 0이어도 B 양식처럼 할인·NEGO 줄은 남고, 단가·금액은 0(음수 0이 아님 — 미리 보기 '-0' 방지, 12-03 총괄)."""
    rows = eq.form_lines({'lines': [], 'discount_amount': 0})
    nego = rows[-1]
    assert (nego['name'], nego['spec'], nego['unit'], nego['qty'], nego['remark']) == ('할인', 'NEGO', '식', 1, '현장 확인 후 협의')
    assert nego['unit_price'] == 0 and nego['amount'] == 0 and str(nego['amount']) == '0'
    assert eq.form_lines({'lines': [], 'discount_amount': 50000})[-1]['amount'] == -50000


@pytest.mark.parametrize('raw,want', [
    ('01012345678', '010-1234-5678'), ('010-1234-5678', '010-1234-5678'), ('010 1234 5678', '010-1234-5678'),
    ('0319041374', '031-904-1374'), ('1899-1377', '1899-1377'), ('', ''), (None, ''), ('문의 바람', '문의 바람'),
])
def test_staff_phone_text(raw, want):
    assert eq.staff_phone_text(raw) == want


def test_staff_phone_hyphenated_in_list_get_and_save(db):
    """인사카드에 붙여 적힌 전화도 고르는 목록·견적 읽기·저장 모두 010-0000-0000 꼴(고객 견적서에 찍히는 값, 12-03 총괄)."""
    with hr._conn() as conn:
        conn.execute("INSERT INTO hr_people (name, phone, status, department) VALUES ('고광일', '01099998888', '재직', '기술영업')")
    with eq._conn() as conn:
        lst = eq.staff_contacts(conn)
    assert {'name': '고광일', 'phone': '010-9999-8888'} in lst
    no = eq.create(USER, 'KK', {'customer': '시험'}, 'tok-bform-phone')['est_no']
    g = eq.get(no)
    assert g['estimate']['staff_phone'] == '010-9999-8888'
    s = eq.save(no, {'version': g['estimate']['_version'], 'estimate': {'staff_name': '고광일', 'staff_phone': '01011112222'},
                     'options': g['options']}, USER, 'KK')
    assert s['estimate']['staff_phone'] == '010-1111-2222'
    with eq._conn() as conn:
        assert conn.execute('SELECT staff_phone FROM estimate WHERE est_no=?', (no,)).fetchone()[0] == '010-1111-2222'


# ── 담당자 연락처 고르기 = 기술영업 + 대표번호(12-03 부장님 "기술영업 과 대표 번호만") ──
def _people(rows):
    with hr._conn() as conn:
        for name, dept, status in rows:
            conn.execute("INSERT INTO hr_people (name, phone, status, department) VALUES (?, '01012340000', ?, ?)", (name, status, dept))


def test_staff_contacts_sales_only(db):
    _people([('가영업', '기술영업', '재직'), ('나사무', '경영지원', '재직'), ('다대표', 'CEO · 기술영업', '재직'),
             ('라시공', '기술시공', '재직'), ('마퇴사', '기술영업', '퇴사')])
    with eq._conn() as conn:
        names = [s['name'] for s in eq.staff_contacts(conn)]
        full = [s['name'] for s in eq.staff_contacts(conn, team_only=False)]
    assert names == ['가영업', '다대표', '대표번호']                  # 겸직(CEO · 기술영업) 포함, 사무·시공·퇴사 빠짐
    assert full == ['가영업', '나사무', '다대표', '라시공', '대표번호']


def test_staff_contacts_main_phone_always(db):
    with eq._conn() as conn:
        assert eq.staff_contacts(conn) == [{'name': '대표번호', 'phone': eq.FORM['main_phone']}]
    _people([('가영업', '기술영업', '재직')])
    with eq._conn() as conn:
        assert eq.staff_contacts(conn)[-1] == {'name': '대표번호', 'phone': eq.FORM['main_phone']}


def test_staff_default_keeps_non_sales_owner(db):
    """기술영업이 아닌 담당(고광일 = 경영지원으로 둠)이 만든 견적도 본인 번호로 채워지고, 저장 값이 그대로 남는다
    (고르는 목록에는 없어도 화면 staffSelect 가 저장된 사람을 맨 위에 둔다)."""
    _people([('고광일', '경영지원', '재직'), ('가영업', '기술영업', '재직')])
    with eq._conn() as conn:
        assert '고광일' not in [s['name'] for s in eq.staff_contacts(conn)]
    no = eq.create(USER, 'KK', {'customer': '시험'}, 'tok-staff-nonsales')['est_no']
    g = eq.get(no)
    assert (g['estimate']['staff_name'], g['estimate']['staff_phone']) == ('고광일', '010-1234-0000')
    s = eq.save(no, {'version': g['estimate']['_version'], 'estimate': {}, 'options': g['options']}, USER, 'KK')
    assert s['estimate']['staff_name'] == '고광일'


def test_staff_contacts_dept_failure_falls_back_to_all(db, monkeypatch, caplog):
    _people([('가영업', '기술영업', '재직'), ('나사무', '경영지원', '재직')])

    def boom(_):
        raise RuntimeError('부서 읽기 실패')
    monkeypatch.setattr(hr, 'dept_roles', boom)
    with eq._conn() as conn, caplog.at_level('WARNING'):
        names = [s['name'] for s in eq.staff_contacts(conn)]
    assert names == ['가영업', '나사무', '대표번호'] and '부서 판정 실패' in caplog.text


def test_staff_contacts_no_sales_falls_back_to_all(db, caplog):
    _people([('나사무', '경영지원', '재직')])
    with eq._conn() as conn, caplog.at_level('WARNING'):
        names = [s['name'] for s in eq.staff_contacts(conn)]
    assert names == ['나사무', '대표번호'] and '기술영업 중 전화가 있는 사람이 없음' in caplog.text
