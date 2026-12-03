"""에어가이드 도급 다시 고르기(12-03 총괄 — '기기와 수량만 넣으면 완성'). 기기를 하나씩 넣으면 첫 기기 크기로 남던 것을
가장 큰 제품 기준으로 다시 고른다. 직접 고른(item_manual)·단가 고친(price_manual) 줄과 '상부' 아닌 항목은 그대로."""
import pytest

from dashboard.services import est_quotes as eq

ITEMS = [{'id': 1, 'trade': '천싱', 'name': '에어가이드', 'spec': '상부 (소)', 'unit': 'ea', 'price': 20000, 'remark': ''},
         {'id': 2, 'trade': '천싱', 'name': '에어가이드', 'spec': '상부 (중)', 'unit': 'ea', 'price': 30000, 'remark': ''},
         {'id': 3, 'trade': '천싱', 'name': '에어가이드', 'spec': '상부 (대)', 'unit': 'ea', 'price': 40000, 'remark': ''},
         {'id': 4, 'trade': '천싱', 'name': '에어가이드', 'spec': '측면', 'unit': 'ea', 'price': 25000, 'remark': ''}]


def _lines(*pyeongs):
    out = [{'kind': 'product', 'key': f'p{i}', 'product_key': {'group': '천장형', 'pyeong': py}} for i, py in enumerate(pyeongs)]
    out.append({'kind': 'shared', 'key': 'ag', 'item_code': 'air_guide'})
    return out


def _w(item_id, **k):
    it = [i for i in ITEMS if i['id'] == item_id][0]
    return dict({'from_line_key': 'ag', 'labor_item_id': it['id'], 'name': it['name'], 'spec': it['spec'], 'unit': 'ea',
                 'unit_price': it['price'], 'item_manual': False, 'price_manual': False}, **k)


@pytest.mark.parametrize('pyeongs,want', [((18, 25), 2), ((18, 30, 45), 3), ((18,), 1), ((18, 23), 1)])
def test_follows_largest_product(pyeongs, want):
    w = _w(1)
    changed = eq.repick_air_guide_labor(ITEMS, _lines(*pyeongs), [w])
    assert w['labor_item_id'] == want and changed == (want != 1)
    assert w['unit_price'] == [i for i in ITEMS if i['id'] == want][0]['price']


def test_shrinks_back_when_big_one_removed():
    w = _w(2)
    assert eq.repick_air_guide_labor(ITEMS, _lines(18), [w]) and w['spec'] == '상부 (소)'


@pytest.mark.parametrize('w', [_w(1, item_manual=True), _w(1, price_manual=True, unit_price=15000), _w(4),
                               _w(1, from_line_key='other')])
def test_leaves_hand_picked_lines(w):
    before = dict(w)
    assert not eq.repick_air_guide_labor(ITEMS, _lines(18, 45), [w])
    assert w == before


def test_no_air_guide_line_or_no_items():
    w = _w(1)
    lines = [l for l in _lines(45) if l['key'] != 'ag']
    assert not eq.repick_air_guide_labor(ITEMS, lines, [w])
    assert not eq.repick_air_guide_labor([], _lines(45), [w])
    assert not eq.repick_air_guide_labor([i for i in ITEMS if i['id'] != 3], _lines(45), [w])   # 맞는 항목이 없으면 그대로
