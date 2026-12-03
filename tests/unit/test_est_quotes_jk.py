"""견적 계산 교차 검증 — JK 양식(D) '싱글_견적서' 수식과 est_quotes.calc_option 이 같은 값을 내는지(견적서 1단계, 12-03).

JK 수식(엑셀 원본에서 옮김):
  AU25 = 단가표 값 / 1.1                       (제품 원가, 공급가)
  AJ25 = ROUNDUP((AU25*1.1)*(1-AV25), -3)      (제품 판매 단가, AV25 = 할인율 5%)
  AO   = 수량 × 판매 단가                        (줄 금액)
  AW25 = 수량 × AU25                            (제품대 원가 — 반올림 없음)
  AX26 = (AU26 + AV26) × Z26                    (설치 도급 = (도급 단가 + 대당 가감) × 대수)
  AV28 = IF(차감없음, 0, -15 × Z25),  AX28 = IF(Z28+AV28<0, 0, AU28 × (Z28+AV28))   (배관 도급: 15m × 대수 차감)
  AJ46 = SUBTOTAL(금액들),  AJ47 = AJ46 × 0.1,  AJ48 = AJ46 + AJ47
  마진 = 공급가 − (제품대 + 받침대 원가 + 도급비)

표본 10개(LG·삼성 섞음)의 모델·단가는 JK 'LG_삼성통합' 장(12월 판)에서, 저장돼 있던 시나리오 1개는 엑셀이 계산해 둔 값 그대로다.
우리 원가는 대당 원 단위로 반올림(estimates.cost_price)하고 JK 는 반올림하지 않아 제품대가 대수 × 0.5원 안에서 다를 수 있다.
"""
import math

import pytest

from dashboard.services import est_quotes as eq

# (브랜드, 종류, 방향, 평형, 전기, 모델, JK 단가표 값(VAT 포함), 대수, 배관 m, 설치 판매 단가, 설치 도급 단가, 배관 도급 단가(m), 받침대(판매, 매입))
SAMPLES = [
    ('LG', '천장형', '2Way', 13, '단상', 'TW0522S2S', 1750000, 1, 10, 400000, 600000, 26000, ('SG430', 20000, 22000)),
    ('삼성', '천장형', '4Way', 15, '단상', 'AC060BS4PBH7SY', 1300000, 2, 40, 400000, 600000, 26000, ('SG430', 20000, 22000)),
    ('삼성', '천장형', '4Way', 18, '단상', 'AC072BS4PBH7SY', 1410000, 3, 60, 400000, 600000, 30000, ('SG430', 20000, 22000)),
    ('LG', '천장형', '4Way', 18, '단상', 'TW0721B2HL', 1690000, 1, 22, 400000, 600000, 30000, ('SG430', 20000, 22000)),
    ('삼성', '천장형', '4Way', 25, '단상', 'AC090BS4PBH7SY', 1550000, 4, 50, 450000, 650000, 30000, ('SG520', 30000, 24000)),
    ('삼성', '천장형', '4Way', 28, '단상', 'AC100CS4FBH2SY', 2570000, 2, 45, 450000, 650000, 30000, ('SG520', 30000, 24000)),
    ('삼성', '천장형', '원형', 30, '3상', 'AC110CS6PHH1SY', 2330000, 1, 15, 450000, 650000, 30000, ('SG520', 30000, 24000)),
    ('LG', '천장형', '4Way', 30, '단상', 'TW1101A2HL', 2070000, 5, 120, 450000, 650000, 34000, ('SG520', 30000, 24000)),
    ('LG', '천장형', '4Way', 36, '3상', 'TW1301M9L', 1850000, 3, 20, 450000, 650000, 34000, ('SG520', 30000, 24000)),
    ('LG', '천장형', '원형', 40, '3상', 'TW1450Y9SR', 2990000, 2, 70, 500000, 650000, 34000, ('SG520', 30000, 24000)),
]


def _roundup_k(x: float) -> int:
    """엑셀 ROUNDUP(x,-3) — 엑셀처럼 15자리에서 끊은 뒤 올림(1750000/1.1*1.1 이 1750000.0000000002 로 되는 것 막기)."""
    return int(math.ceil(round(x, 6) / 1000) * 1000)


def jk_reference(price, qty, pipe_m, inst_sale, inst_labor, pipe_labor, base, deduct=True, disc=0.05):
    """JK 수식을 그대로 옮긴 계산(비교 기준). 돌려줌 dict(원 단위, 반올림 없음)."""
    au25 = price / 1.1
    aj25 = _roundup_k((au25 * 1.1) * (1 - disc))
    amounts = [qty * aj25, qty * inst_sale, qty * 100000, pipe_m * 35000, qty * base[1]]
    aw = qty * au25 + qty * (base[2] / 1.1)
    ax26 = inst_labor * qty
    av28 = -15 * qty if deduct else 0
    ax28 = 0 if pipe_m + av28 < 0 else pipe_labor * (pipe_m + av28)
    supply = sum(amounts)
    vat = supply * 0.1
    return {'unit': aj25, 'supply': supply, 'vat': vat, 'total': supply + vat, 'product_cost': aw, 'labor': ax26 + ax28,
            'margin': supply - (aw + ax26 + ax28)}


def _line(**kw):
    base = {'id': None, 'key': kw.pop('key'), 'kind': 'install', 'item_code': '', 'name': '', 'spec': '', 'qty': 0, 'unit': '',
            'unit_price': None, 'base_price': None, 'price_overridden': False, 'amount': 0, 'cost_kind': 'labor',
            'cost_unit': None, 'cost_manual': False, 'source_type': 'sale_rate', 'source_id': 1, 'rate_candidate': True,
            'vendor_price': None, 'vendor_vat': None, 'product_key': None, 'needs_pick': False, 'remark': ''}
    base.update(kw)
    return base


def _labor(key, price, qty, from_key, rule, manual=False):
    return {'id': None, 'key': key, 'labor_item_id': 1, 'name': '도급', 'spec': '', 'unit': '', 'labor_remark': '', 'qty': qty,
            'unit_price': price, 'amount': None, 'from_line_key': from_key, 'rule': rule, 'qty_manual': manual, 'alt_ids': [],
            'note': ''}


def our_option(brand, model, price, qty, pipe_m, inst_sale, inst_labor, pipe_labor, base, deduct=True):
    it = {'id': 1, 'model': model, 'kind': '싱글', 'subkind': '', 'mode': '냉난방', 'direction': '4Way', 'phase': '단상',
          'pyeong': 18.0, 'pyeong_label': '18평', 'buy_price': price, 'buy_vat_included': 1, 'pipe_spec': ''}
    it['brand'] = brand                       # 12-03 다시 잡기 — 제품(est_product) + 고른 받은 단가
    p = eq.product_line(it, {'price_id': 1, 'price': price, 'vat': 1, 'tier': 'normal', 'received_on': '2026-12-01',
                             'vendor': '엘림', 'fallback': ''}, qty, 5)
    p['key'] = 'p'
    lines = [p,
             _line(key='i', item_code='install', name='제품 설치비', qty=qty, unit_price=inst_sale, base_price=inst_sale),
             _line(key='d', item_code='drain', name='드레인공사비', qty=qty, unit_price=100000, base_price=100000),
             _line(key='pp', item_code='pipe', name='배관공사비', qty=pipe_m, unit_price=35000, base_price=35000),
             _line(key='b', kind='material', item_code='base', name='실외기받침대', spec=base[0], qty=qty, unit_price=base[1],
                   base_price=base[1], cost_kind='material', cost_unit=eq.est.cost_price(base[2], True))]
    labor = [_labor('w1', inst_labor, qty, 'i', 'install15'),
             _labor('w2', pipe_labor, pipe_m if not deduct else 0, 'pp', 'pipe', manual=not deduct)]
    return eq.calc_option({'discount_pct': 5, 'discount_amount': 0, 'lines': lines, 'labor': labor})


@pytest.mark.parametrize('s', SAMPLES, ids=[s[5] for s in SAMPLES])
def test_jk_samples_match(s):
    brand, _g, _d, _py, _ph, model, price, qty, pipe_m, inst_sale, inst_labor, pipe_labor, base = s
    ref = jk_reference(price, qty, pipe_m, inst_sale, inst_labor, pipe_labor, base)
    o = our_option(brand, model, price, qty, pipe_m, inst_sale, inst_labor, pipe_labor, base)
    t = o['totals']
    assert o['lines'][0]['unit_price'] == ref['unit']                 # AJ25 천 원 올림
    assert t['supply'] == ref['supply']                               # AJ46
    assert t['vat'] == round(ref['vat'])                              # AJ47(공급가가 천 원 단위라 소수 없음)
    assert t['total'] == round(ref['total'])                          # AJ48
    assert t['cost_labor'] == ref['labor']                            # AX26 + AX28(15m × 대수 차감)
    assert abs(t['cost_product'] + t['cost_material'] - ref['product_cost']) <= qty   # 대당 원 단위 반올림 차이만
    assert t['margin_amount'] is not None and abs(t['margin_amount'] - ref['margin']) <= qty + 1
    assert t['unknown'] == [] and t['incomplete'] == []


def test_jk_pipe_deduction_floor_zero():
    """배관이 15m × 대수보다 짧으면 배관 도급은 0(음수 아님) — JK AX28 IF(..<0,0,..)."""
    o = our_option('LG', 'X', 1690000, 3, 30, 400000, 600000, 26000, ('SG430', 20000, 22000))
    pipe = [w for w in o['labor'] if w['rule'] == 'pipe'][0]
    assert pipe['qty'] == 0 and pipe['amount'] == 0


def test_jk_saved_scenario_exact():
    """JK 파일에 저장돼 있던 계산 결과(TW1301A9HR 3대, 줄 18개, 배관 '차감없음') — 엑셀이 계산해 둔 값과 같아야 한다.
    공급가 13,589,000 · 부가세 1,358,900 · 합계 14,947,900 · 제품대(받침대·덕트 포함) 954.727만 · 도급비 410.1만."""
    it = {'id': 1, 'model': 'TW1301A9HR', 'kind': '싱글', 'subkind': '', 'mode': '냉난방', 'direction': '4Way', 'phase': '3상',
          'pyeong': 36.0, 'pyeong_label': '36평', 'buy_price': 3110000, 'buy_vat_included': 1, 'pipe_spec': ''}
    it['brand'] = 'LG'
    p = eq.product_line(it, {'price_id': 1, 'price': 3110000, 'vat': 1, 'tier': 'normal', 'received_on': '2026-12-01',
                             'vendor': '엘림', 'fallback': ''}, 3, 5)
    p['key'] = 'p'
    assert p['unit_price'] == 2955000
    rows = [  # key, 품명, 수량, 판매 단가, 원가 구분, 원가 단가(자재·기타), 도급 단가, 도급 수량
        ('i', '설치', 3, 450000, 'labor', None, 650000, 3), ('d', '드레인', 3, 100000, 'labor', None, 0, 3),
        ('pp', '배관', 12, 32000, 'labor', None, 26000, 12), ('b', '받침대 SG520', 3, 30000, 'material', 21818, None, 0),
        ('e1', '전원선', 15, 12000, 'labor', None, 5900, 15), ('e2', '차단기', 1, 50000, 'labor', None, 20000, 1),
        ('e3', '하이박스', 1, 50000, 'labor', None, 30000, 1), ('dt', '덕트', 12, 50000, 'other', None, None, 0),
        ('ag', '에어가이드', 2, 30000, 'labor', None, 50000, 2), ('tp', '천막', 2, 60000, 'labor', None, 90000, 1),
        ('an', '앵글', 1, 200000, 'labor', None, 180000, 1), ('db', '도비', 2, 80000, 'labor', None, 20000, 2),
        ('rc', '리모컨', 1, 30000, 'labor', None, 15000, 1), ('hs', '함석', 1, 50000, 'labor', None, 40000, 1),
        ('sd', '보조덕트', 5, 200000, 'labor', None, 180000, 5), ('wv', '풍향', 1, 50000, 'labor', None, 20000, 1),
        ('rf', '냉매', 1, 50000, 'labor', None, 15500, 1), ('cl', '철거', 2, 0, 'labor', None, 150000, 2),
    ]
    lines, labor = [p], []
    for k, name, q, price, ck, cu, lp, lq in rows:
        lines.append(_line(key=k, item_code='drain' if k == 'd' else ('pipe' if k == 'pp' else ''), name=name, qty=q,
                           unit_price=price, base_price=price, cost_kind=ck, cost_unit=cu, cost_manual=cu is not None,
                           kind='material' if ck == 'material' else 'install'))
        if lp is not None and ck == 'labor':
            labor.append(_labor('w' + k, lp, lq, k, '', manual=True))
    # 덕트는 JK 에서 원가 칸(AW)에 직접 1,000,000 — 기타비 줄로
    lines[[i for i, l in enumerate(lines) if l['key'] == 'dt'][0]]['cost_unit'] = 1000000 // 12
    o = eq.calc_option({'discount_pct': 5, 'discount_amount': 0, 'lines': lines, 'labor': labor})
    t = o['totals']
    assert (t['supply'], t['vat'], t['total']) == (13589000, 1358900, 14947900)
    assert t['cost_labor'] == 4101000
    # 제품대 2,827,272.73×3 + 받침대 21,818.18×3 + 덕트 1,000,000 = 9,547,272.7 → 대당·줄당 반올림 차이 몇 원 안
    assert abs(t['cost_product'] + t['cost_material'] + t['cost_other'] - 9547272.7) <= 10
    assert t['margin_amount'] is not None and abs(t['margin_amount'] - (13589000 - 9547272.7 - 4101000)) <= 10
