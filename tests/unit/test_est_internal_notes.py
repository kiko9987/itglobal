"""비고(고객 견적서에 찍힘)에 내부 말을 두지 않는다 — 12-03 총괄 검수 1·3번.

'가까운 평형 값을 넣었어요'·'브랜드 바꿈 — 모델 확인' 같은 안내는 줄의 check_note → 화면 '맞는지 봐 주세요'로만 보인다.
옛 코드가 비고에 넣어 둔 같은 말은 읽을 때 옮긴다. 미리 보기·내보내기에 실리는 값(form_lines 비고)은 정한 고객용 말만. 임시 DB만 쓴다."""
import re

from dashboard.services import est_quotes as eq
from test_est_quotes import ADMIN, _item, _new, _with_product, db  # noqa: F401 — 픽스처 재사용

# 고객 견적서 비고에 나가도 되는 말(B 양식 그대로)
CUSTOMER_REMARK = re.compile(r'^(|현장 확인 필요|선택 사항|사용 시 추가|현장 확인 후 협의|\d+(\.\d+)?m 기준|\d+(\.\d+)?HP|'
                             r'(1Way|2Way|4Way|원형|스탠드|벽걸이)?.*\d+평형?)$')
INTERNAL = ('기준가', '없어', '골라 주세요', '모델 확인', '바꿈', '후보', '넣어 주세요', '.env', '봐 주세요')


def _customer_remarks(o):
    return [x['remark'] for x in eq.form_lines(eq.calc_option(o))]


def test_install_near_value_goes_to_checks_not_remark(db):
    no = _new()
    d, o = _with_product(no, 'TW1101A2HL')                      # 30평 — 같은 평형 설치비 줄이 없음
    inst = next(l for l in o['lines'] if l['item_code'] == 'install')
    assert inst['remark'] == '' and inst['check_note'].endswith('값을 넣었어요')
    r = eq.calc_option(o)
    assert any(c.startswith('제품 설치비') and '값을 넣었어요' in c for c in r['totals']['checks'])
    assert r['totals']['margin_amount'] is not None or r['totals']['unknown']   # 확인할 말은 마진을 막지 않음
    for rm in _customer_remarks(o):
        assert not any(w in rm for w in INTERNAL), rm


def test_typing_own_price_ends_the_note(db):
    no = _new()
    d, o = _with_product(no, 'TW1101A2HL')
    inst = next(l for l in o['lines'] if l['item_code'] == 'install')
    inst['unit_price'], inst['price_overridden'] = 450000, True
    r = eq.calc_option(o)
    assert not r['totals']['checks'] and next(l for l in r['lines'] if l['item_code'] == 'install')['check_note'] == ''


def test_legacy_internal_remark_is_moved(db):
    no = _new()
    d, o = _with_product(no)
    p = next(l for l in o['lines'] if l['kind'] == 'product')
    inst = next(l for l in o['lines'] if l['item_code'] == 'install')
    inst['remark'] = '같은 평형 기준가가 없어 가까운 큰 평형 값'          # 옛 코드가 남긴 비고
    p['remark'] = '4Way / 18평형 · 브랜드 바꿈 — 모델 확인(후보 2개)'
    r = eq.calc_option(o)
    ri = next(l for l in r['lines'] if l['item_code'] == 'install')
    rp = next(l for l in r['lines'] if l['kind'] == 'product')
    assert ri['remark'] == '' and '한 단계 큰 평형' in ri['check_note']
    assert rp['remark'] == '4Way / 18평형' and '브랜드를 바꿔' in rp['check_note']
    assert len(r['totals']['checks']) == 2


def test_check_note_survives_save(db):
    no = _new()
    d, o = _with_product(no, 'TW1101A2HL')
    s = eq.save(no, {'version': d['estimate']['_version'], 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    inst = next(l for l in s['options'][0]['lines'] if l['item_code'] == 'install')
    assert inst['check_note'] and inst['remark'] == ''
    inst['check_note'] = ''                                          # [맞아요]
    s2 = eq.save(no, {'version': s['estimate']['_version'], 'estimate': {}, 'options': s['options']}, ADMIN, 'KK')
    assert not s2['options'][0]['totals']['checks']


def test_switch_brand_note_is_internal(db):
    no = _new()
    d, o = _with_product(no, 'AC072BS4PBH7SY')                      # 삼성 18평 → LG 로
    with eq._conn() as conn:
        r = eq.switch_brand(conn, o, 'LG')
    p = next(l for l in r['lines'] if l['kind'] == 'product')
    assert '바꿈' not in (p['remark'] or '') and '후보' not in (p['remark'] or '') and '모델이 없어요' not in (p['remark'] or '')
    assert p['check_note'].startswith('브랜드를 바꿔') and '봐 주세요' not in p['check_note']      # 묶음 제목과 겹치지 않게
    assert any(c.startswith(p['name']) for c in r['totals']['checks'])


def test_every_default_remark_is_customer_wording(db):
    for model in ('TW0721B2HL', 'TW1101A2HL', 'AC072BS4PBH7SY'):
        no = _new(token='tok-' + model[:8].lower().ljust(8, 'x'))
        d, o = _with_product(no, model, qty=2)
        for rm in _customer_remarks(o):
            assert CUSTOMER_REMARK.match(rm), (model, rm)
