"""판매 기준가 종류별 확정(12-03 부장님 "종류별로 확정") — 종류·상태·버전을 줄마다 다시 보고, 안 된 줄은 까닭과 함께 돌려준다.
fixture(db·client)는 test_gw_estimates 것(임시 users.db). 운영 DB 의 후보는 건드리지 않는다.
"""
from dashboard.services import estimates as est
from tests.unit.test_gw_estimates import ADMIN, STAFF, _login, client, db  # noqa: F401  (fixture)

RATES = [
    {'source_key': 'p1', 'item_code': 'pipe', 'name': '냉매 배관', 'unit': 'm', 'price': 35000},
    {'source_key': 'b1', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG430', 'unit': 'EA', 'price': 20000},
    {'source_key': 'b2', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG520', 'unit': 'EA', 'price': 30000},
    {'source_key': 'b3', 'item_code': 'base', 'name': '실외기 받침대', 'spec': 'SG730', 'unit': 'EA', 'price': 50000,
     'status': 'retired'},
    {'source_key': 'b4', 'item_code': 'base', 'name': '실외기 받침대', 'spec': '특수', 'unit': 'EA', 'price': None},
]


def _seed():
    with est._conn() as conn:
        est.import_keyed(conn, 'est_sale_rate', RATES, '시험')
    return {r['source_key']: r for r in est.list_sale_rates()}


def _logs():
    return [x for x in est.recent_log('est_sale_rate') if x['action'] == 'edit' and x['field'] == 'status']


def test_confirms_only_that_kind_candidates_and_reports_skips(db):
    r = _seed()
    rows = [{'id': r[k]['id'], 'version': r[k]['version']} for k in ('b1', 'b2', 'b3', 'b4', 'p1')]
    out = est.confirm_rates('base', rows, '고광일')
    assert sorted(out['confirmed']) == sorted([r['b1']['id'], r['b2']['id']])
    why = {x['id']: x['why'] for x in out['skipped']}
    assert why == {r['b3']['id']: "이미 '안 씀'", r['b4']['id']: '판매 단가가 비어 있음', r['p1']['id']: '다른 종류'}
    now = {x['source_key']: x for x in est.list_sale_rates()}
    assert [now[k]['status'] for k in ('b1', 'b2', 'b3', 'b4', 'p1')] == ['confirmed', 'confirmed', 'retired', 'candidate', 'candidate']
    assert len(_logs()) == 2 and all(x['actor'] == '고광일' and x['after'] == 'confirmed' for x in _logs())
    # 다시 눌러도 이미 확정인 줄은 건드리지 않는다
    again = est.confirm_rates('base', [{'id': r['b1']['id'], 'version': now['b1']['version']}], '고광일')
    assert again == {'confirmed': [], 'skipped': [{'id': r['b1']['id'], 'why': "이미 '확정'"}]}


def test_stale_row_is_reported_not_silently_confirmed(db):
    r = _seed()
    est.update_sale_rate(r['b1']['id'], {'price': '21,000'}, 1, '다른 사람')
    out = est.confirm_rates('base', [{'id': r['b1']['id'], 'version': 1}, {'id': r['b2']['id'], 'version': 1}], '고광일')
    assert out['confirmed'] == [r['b2']['id']] and out['skipped'] == [{'id': r['b1']['id'], 'why': '다른 사람이 먼저 고침'}]


def test_needs_kind_and_rows(db):
    _seed()
    for code, rows in (('', [{'id': 1, 'version': 1}]), ('base', []), ('base', None), ('base', [{'id': 'x'}])):
        try:
            est.confirm_rates(code, rows, 'k')
            raise AssertionError('막혀야 함')
        except est.PriceError:
            pass


def test_api_permission_and_result(client):
    r = _seed()
    rows = [{'id': r['p1']['id'], 'version': 1}]
    _login(client, STAFF)
    assert client.post('/api/estimates/prices/rates/confirm', json={'item_code': 'pipe', 'rows': rows}).status_code == 403
    _login(client, ADMIN)
    assert client.get('/api/estimates/prices/meta').get_json()['rate_confirm'] is True
    bad = client.post('/api/estimates/prices/rates/confirm', json={'item_code': '', 'rows': rows})
    assert bad.status_code == 400 and '종류' in bad.get_json()['message']
    ok = client.post('/api/estimates/prices/rates/confirm', json={'item_code': 'pipe', 'rows': rows}).get_json()
    assert ok['success'] and ok['confirmed'] == [r['p1']['id']] and ok['skipped'] == []


def test_duplicate_ids_once_and_bad_version_rolls_back_all(db):
    r = _seed()
    b1, b2 = r['b1']['id'], r['b2']['id']
    out = est.confirm_rates('base', [{'id': b1, 'version': 1}, {'id': b1, 'version': 1}], 'k')
    assert out == {'confirmed': [b1], 'skipped': []}
    # 버전 값이 잘못되면 오류로 끝나고(조용히 넘기지 않음) 그 줄은 후보 그대로
    try:
        est.confirm_rates('base', [{'id': b2, 'version': 'x'}], 'k')
        raise AssertionError('잘못된 버전을 받음')
    except est.PriceError:
        pass
    assert {x['source_key']: x['status'] for x in est.list_sale_rates()}['b2'] == 'candidate'
    try:
        est.confirm_rates('pipe', [{'id': r['p1']['id'], 'version': 1}, {'id': True, 'version': 1}], 'k')
        raise AssertionError('True 를 id 로 받음')
    except est.PriceError:
        pass
    assert {x['source_key']: x['status'] for x in est.list_sale_rates()}['p1'] == 'candidate'
