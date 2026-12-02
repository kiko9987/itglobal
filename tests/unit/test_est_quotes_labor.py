"""도급비 자동 입력·직접 고침(12-03 부장님: "도급비도 자동으로 들어가야 … 조금 더 줘야 하면 수동으로 고칠 수 있게").

이미 자동이던 것(표준설치·배관·에어가이드 도급, 수량 따라가기)을 고정하고, 이번에 더한 것:
- 설치 대수가 바뀌면 표준설치 도급 항목을 다시 고름((1대) 당일설치 ↔ (3대) 대당) — 직접 고른·고친 줄은 그대로
- 도급 단가 직접 고침(price_manual): 수량이 바뀌거나 다시 계산·저장해도 그대로, 기준 단가로 되돌릴 수 있음, 기준표는 그대로
fixture 는 test_est_quotes_bform 것(임시 users.db).
"""
import pytest

from dashboard.services import est_quotes as eq
from dashboard.services import estimates as est
from tests.unit.test_est_quotes_bform import USER, _build, db  # noqa: F401  (fixture)

CEIL30 = 'AC110BS4PHH7SY'       # 천장형 4Way 30평(3상)
EXTRA = [
    {'source_key': 'c4-1b', 'trade': '천싱', 'name': '천장형 4way (1대)', 'spec': '25~40평', 'unit': '대', 'price': 700000,
     'remark': '2일설치 15m 기준'},
]


@pytest.fixture
def ldb(db):
    with est._conn() as conn:
        est.import_keyed(conn, 'est_labor_item', EXTRA, '시험')
        # 여러 대 대당 단가를 1대와 다르게(대수 따라 바뀌는지 보려고)
        rid = conn.execute("SELECT id, version FROM est_labor_item WHERE source_key='c4-3'").fetchone()
    est.update_labor_item(rid[0], {'price': '600,000'}, rid[1], '시험')
    return db


def _labor_ids():
    with est._conn() as conn:
        return {r[0]: r[1] for r in conn.execute('SELECT source_key, id FROM est_labor_item')}


def _inst(o):
    return [w for w in o['labor'] if w['rule'] == 'install15'][0]


def _pipe(o):
    return [w for w in o['labor'] if w['rule'] == 'pipe'][0]


def _no(o):
    with eq._conn() as conn:
        return conn.execute('SELECT est_no FROM estimate ORDER BY id DESC LIMIT 1').fetchone()[0]


def test_already_auto_install_pipe_and_qty_follow(ldb):
    """기기·수량만 넣으면 도급도 손대지 않고 채워진다(이미 되던 것) — 1대는 (1대) 당일설치, 배관은 15m 뺀 나머지."""
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    w = _inst(o)
    assert (w['labor_item_id'], w['unit_price'], w['qty']) == (ids['c4-1'], 650000, 1)
    assert 'c4-1b' not in [k for k, v in ids.items() if v == w['labor_item_id']]      # 2일설치가 아니라 당일설치
    assert _pipe(o)['qty'] == 0 and o['totals']['cost_labor'] >= 650000


def test_unit_count_change_repicks_install_labor(ldb):
    """이번에 자동으로: 대수를 3대로 바꾸면 (3대) 대당 단가로, 다시 1대로 바꾸면 (1대) 당일설치로."""
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    no = _no(o)
    o['lines'][0]['qty'] = 3
    r = eq.preview(no, o)
    w = _inst(r)
    assert (w['labor_item_id'], w['unit_price'], w['qty']) == (ids['c4-3'], 600000, 3)
    r['lines'][0]['qty'] = 1
    r2 = eq.preview(no, r)
    assert (_inst(r2)['labor_item_id'], _inst(r2)['unit_price']) == (ids['c4-1'], 650000)


def test_manual_item_pick_is_kept_when_units_change(ldb):
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    no = _no(o)
    w = _inst(o)
    w.update(labor_item_id=ids['c4-1b'], item_manual=True)          # 담당자가 '(1대) 2일설치'를 고름
    o['lines'][0]['qty'] = 3
    r = eq.preview(no, o)
    assert (_inst(r)['labor_item_id'], _inst(r)['unit_price'], _inst(r)['item_manual']) == (ids['c4-1b'], 700000, True)


def test_manual_price_survives_qty_change_save_and_revert(ldb):
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    no = _no(o)
    w = _inst(o)
    w.update(unit_price=720000, price_manual=True)                  # 기준 650,000 보다 더 줌
    o['lines'][0]['qty'] = 3                                         # 대수가 바뀌어도
    r = eq.preview(no, o)
    w = _inst(r)
    assert (w['labor_item_id'], w['unit_price'], w['price_manual'], w['qty']) == (ids['c4-1'], 720000, True, 3)
    assert w['amount'] == 720000 * 3
    # 저장하고 다시 읽어도 그대로, 기준표는 그대로
    g = eq.get(no)
    r['id'] = g['options'][0]['id']
    s = eq.save(no, {'version': g['estimate']['_version'], 'estimate': {}, 'options': [r]}, USER, 'KK')
    sw = _inst(s['options'][0])
    assert (sw['unit_price'], sw['price_manual']) == (720000, True)
    assert [x for x in est.list_labor() if x['id'] == ids['c4-1']][0]['price'] == 650000
    # 다시 계산·저장해도(같은 항목) 조용히 기준값으로 돌아가지 않는다
    again = eq.preview(no, s['options'][0])
    assert _inst(again)['unit_price'] == 720000
    # 기준 단가로 되돌리기: price_manual 을 끄면 기준 단가 — 지금 3대라 (3대) 대당 단가로 다시 고른다
    back = s['options'][0]
    _inst(back).update(price_manual=False, unit_price=None)
    rb = eq.preview(no, back)
    assert (_inst(rb)['labor_item_id'], _inst(rb)['unit_price'], _inst(rb)['price_manual']) == (ids['c4-3'], 600000, False)


def test_manual_price_same_as_base_is_not_manual_and_empty_is_refused(ldb):
    o = _build([(CEIL30, 1)])
    no = _no(o)
    _inst(o).update(unit_price=650000, price_manual=True)
    assert _inst(eq.preview(no, o))['price_manual'] is False
    _inst(o).update(unit_price=None, price_manual=True)
    with pytest.raises(eq.QuoteError):
        eq.preview(no, o)


def test_old_labor_table_gets_manual_columns(tmp_path):
    import sqlite3
    conn = sqlite3.connect(str(tmp_path / 'old.db'))
    for ddl in eq._DDL:
        conn.execute(ddl.replace("        note TEXT NOT NULL DEFAULT '',\n        price_manual INTEGER NOT NULL DEFAULT 0,\n"
                                 "        item_manual INTEGER NOT NULL DEFAULT 0\n", "        note TEXT NOT NULL DEFAULT ''\n"))
    assert 'price_manual' not in {r[1] for r in conn.execute('PRAGMA table_info(estimate_labor_line)')}
    eq.ensure_tables(conn)
    assert {'price_manual', 'item_manual'} <= {r[1] for r in conn.execute('PRAGMA table_info(estimate_labor_line)')}


def test_legacy_picked_item_without_flag_is_not_repicked(ldb):
    """item_manual 칸이 생기기 전에 고른 '(1대) 2일설치' 줄 — 표시가 없어도 기본 항목이 아니면 계산·저장 때 바꾸지 않는다."""
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    no = _no(o)
    _inst(o).update(labor_item_id=ids['c4-1b'], item_manual=False)     # 옛 줄 흉내(표시 없음)
    r = eq.preview(no, o)
    assert (_inst(r)['labor_item_id'], _inst(r)['unit_price']) == (ids['c4-1b'], 700000)
    r['lines'][0]['qty'] = 3                                          # 대수가 바뀌어도 기본 항목이 아니니 그대로
    assert _inst(eq.preview(no, r))['labor_item_id'] == ids['c4-1b']


def test_typing_current_base_over_old_frozen_price_is_taken(ldb):
    """저장 때 650,000 으로 굳은 줄에, 도급비 표가 680,000 으로 오른 뒤 680,000 을 넣으면 그 값으로(옛 값으로 되돌지 않음)."""
    ids = _labor_ids()
    o = _build([(CEIL30, 1)])
    no = _no(o)
    g = eq.get(no)
    o['id'] = g['options'][0]['id']
    s = eq.save(no, {'version': g['estimate']['_version'], 'estimate': {}, 'options': [o]}, USER, 'KK')
    with est._conn() as conn:
        v = conn.execute('SELECT version FROM est_labor_item WHERE id=?', (ids['c4-1'],)).fetchone()[0]
    est.update_labor_item(ids['c4-1'], {'price': '680,000'}, v, '시험')
    so = s['options'][0]
    assert _inst(eq.preview(no, so))['unit_price'] == 650000          # 손대지 않으면 굳힌 값 그대로
    _inst(so).update(unit_price=680000, price_manual=False)
    w = _inst(eq.preview(no, so))
    assert (w['unit_price'], w['price_manual']) == (680000, False)


def test_manual_price_zero_is_refused(ldb):
    o = _build([(CEIL30, 1)])
    no = _no(o)
    _inst(o).update(unit_price=0, price_manual=True)
    with pytest.raises(eq.QuoteError):
        eq.preview(no, o)


def test_get_says_server_takes_manual_labor_price(ldb):
    o = _build([(CEIL30, 1)])
    assert eq.get(_no(o))['labor_manual'] is True
