"""견적 개편 조용한 실패 점검(12-03) — 받은 줄을 모두 지운 저장, 겹친 줄 코드, 빈 받은 자료. 임시 DB만 쓴다."""
from dashboard.blueprints import gw_estimates as gwe
from dashboard.services import est_products as ep
from dashboard.services import est_quotes as eq
from test_est_multi import SRC, _multi_option, mdb  # noqa: F401 — 픽스처 재사용
from test_est_quotes import ADMIN, _new, db  # noqa: F401


def _line_prices():
    with eq._conn() as conn:
        return conn.execute('SELECT COUNT(*) FROM est_product_price WHERE estimate_line_id IS NOT NULL').fetchone()[0]


def test_removing_every_line_also_removes_its_received_prices(mdb):
    no = _new()
    d, o = _multi_option(no)
    o['multi_source'] = SRC
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    assert _line_prices() == 5
    so = s['options'][0]
    so['lines'], so['labor'], so['multi_source'] = [], [], {}
    eq.save(no, {'version': 2, 'estimate': {}, 'options': [so]}, ADMIN, 'KK')
    assert _line_prices() == 0                       # 'NOT IN (NULL)' 이면 0줄이 아니라 5줄이 남았다


def test_empty_received_source_leaves_the_recent_strip(mdb):
    no = _new()
    d, o = _multi_option(no)
    o['multi_source'] = SRC
    s = eq.save(no, {'version': 1, 'estimate': {}, 'options': [o]}, ADMIN, 'KK')
    assert any(no in (g['title'] or '') for g in ep.recent_sources(30))
    so = s['options'][0]
    so['lines'], so['labor'], so['multi_source'] = [], [], {}
    eq.save(no, {'version': 2, 'estimate': {}, 'options': [so]}, ADMIN, 'KK')
    assert not any(no in (g['title'] or '') for g in ep.recent_sources(30))
    assert all(g['prices'] for g in ep.recent_sources(30))


def test_existing_codes_are_deduped_before_cut():
    raw = ['pipe'] * 80 + ['drain'] * 80 + ['multi_labor']
    out = gwe._codes(raw)
    assert out == ['pipe', 'drain', 'multi_labor']  # 옛 [:50] 은 'multi_labor' 를 잘라 멀티 공사 줄이 두 번 들어갔다
    assert gwe._codes(None) == [] and gwe._codes('pipe') == []
