"""판매 기준가 상태는 '쓰는 값'·'안 씀' 둘(12-03 부장님 "네, 없애 줘").

옛 'candidate' 줄은 DB 값을 고치지 않고 읽을 때 쓰는 값으로 본다. 견적 줄의 '후보' 표시(rate_candidate)는 꺼진다.
종류별 확정 API 는 없앴고, 재시작 전 탭의 옛 버튼이 불러도 아무것도 바꾸지 않고 안내만(410). 값 고치기·안 씀 돌리기와 기록은 그대로.
fixture(db·client)는 test_gw_estimates 것(임시 users.db)."""
from dashboard.services import est_quotes as eq
from dashboard.services import estimates as est
from tests.unit.test_gw_estimates import ADMIN, _login, client, db  # noqa: F401  (fixture)

RATES = [
    {'source_key': 'c1', 'item_code': 'pipe', 'name': '냉매 배관', 'unit': 'm', 'price': 35000, 'status': 'candidate'},
    {'source_key': 'k1', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG430', 'unit': 'EA', 'price': 20000,
     'status': 'confirmed'},
    {'source_key': 'r1', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG730', 'unit': 'EA', 'price': 50000,
     'status': 'retired'},
]


def _seed():
    with est._conn() as conn:
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
    return {r['source_key']: r for r in est.list_sale_rates()}


def test_two_states_only_and_old_candidate_reads_as_in_use(db):
    r = _seed()
    assert est.RATE_STATUS == {'confirmed': '쓰는 값', 'retired': '안 씀'}
    assert (r['c1']['status'], r['c1']['status_label']) == ('confirmed', '쓰는 값')
    assert (r['r1']['status'], r['r1']['status_label']) == ('retired', '안 씀')
    with est._conn() as conn:                                   # DB 값은 그대로(되돌리기 쉽게)
        assert conn.execute("SELECT status FROM est_sale_rate WHERE source_key='c1'").fetchone()[0] == 'candidate'


def test_estimate_uses_all_but_retired_and_no_candidate_mark(db):
    _seed()
    with eq._conn() as conn:
        rates = eq._rates(conn)
        line = eq._rate_line(next(x for x in rates if x['source_key'] == 'c1'), 'pipe', '배관', 'm', 15)
    assert {x['source_key'] for x in rates} >= {'c1', 'k1'} and 'r1' not in {x['source_key'] for x in rates}
    assert line['rate_candidate'] is False
    assert all(x['candidate'] is False for x in eq.editor_meta()['rates'])


def test_edit_retire_and_back_are_logged(db):
    r = _seed()
    est.update_sale_rate(r['c1']['id'], {'status': 'retired'}, r['c1']['version'], '고광일')
    v = next(x for x in est.list_sale_rates() if x['id'] == r['c1']['id'])['version']
    est.update_sale_rate(r['c1']['id'], {'status': 'confirmed'}, v, '고광일')
    logs = [x for x in est.recent_log('est_sale_rate') if x['field'] == 'status']
    assert [(x['before'], x['after']) for x in logs][:2] in ([('retired', 'confirmed'), ('candidate', 'retired')],
                                                            [('candidate', 'retired'), ('retired', 'confirmed')])
    try:
        est.update_sale_rate(r['k1']['id'], {'status': 'candidate'}, r['k1']['version'], '고광일')
        raise AssertionError('후보로는 못 돌린다')
    except est.PriceError:
        pass


def test_old_confirm_api_is_gone_with_message(client):
    _login(client, ADMIN)
    res = client.post('/api/estimates/prices/rates/confirm', json={'item_code': 'pipe', 'rows': [{'id': 1, 'version': 1}]})
    j = res.get_json()
    assert res.status_code == 410 and j['success'] is False and '확정할 필요가 없어요' in j['message']
    meta = client.get('/api/estimates/prices/meta').get_json()
    assert meta['rate_confirm'] is False and set(meta['rate_status']) == {'confirmed', 'retired'}
