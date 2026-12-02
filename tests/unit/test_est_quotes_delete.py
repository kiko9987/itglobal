"""견적 지우기(12-03 부장님 "기존거 삭제하고 싶은데 어디서 해?") — 초안만·권한·기록·결번·지운 견적 저장 안내.

지우기는 숨김(status='deleted')이다. 줄·안은 그대로 남고 번호는 결번으로 남아 다시 쓰지 않는다.
fixture(db·client)는 test_est_quotes 것을 그대로 쓴다(임시 users.db, 운영 DB·Redis 안 씀).
"""
import json

from dashboard.services import est_quotes as eq
from tests.unit.test_est_quotes import ADMIN, OTHER, PILOT, _login, _new, client, db  # noqa: F401  (fixture)


def _events(no):
    with eq._conn() as conn:
        eid = conn.execute('SELECT id FROM estimate WHERE est_no=?', (no,)).fetchone()[0]
        return [(r[0], json.loads(r[1])) for r in conn.execute(
            'SELECT action, detail FROM estimate_event WHERE estimate_id=? ORDER BY id', (eid,))]


def test_delete_hides_keeps_rows_and_number_not_reused(db):
    a = _new(token='tok-del-aaaa')
    b = _new(token='tok-del-bbbb')
    assert eq.get(b)['delete_block'] == ''
    r = eq.delete(b, 1, ADMIN)
    assert r == {'est_no': b, 'deleted': True}
    # 목록·열기에서 사라짐 — 누가 지웠는지 알려 주는 404
    assert [x['est_no'] for x in eq.list_estimates(None, '')['rows']] == [a]
    try:
        eq.get(b)
        raise AssertionError('지운 견적이 열림')
    except LookupError as e:
        assert '지운 견적' in str(e) and ADMIN['name'] in str(e)
    # 줄·안은 그대로 남고, 기록에 누가·무엇을
    with eq._conn() as conn:
        row = conn.execute('SELECT status, deleted_by, deleted_at FROM estimate WHERE est_no=?', (b,)).fetchone()
        n_opt = conn.execute('SELECT COUNT(*) FROM estimate_option o JOIN estimate e ON e.id=o.estimate_id '
                             'WHERE e.est_no=?', (b,)).fetchone()[0]
    assert row[0] == 'deleted' and row[1] == ADMIN['name'] and row[2]
    assert n_opt == 1
    act, d = _events(b)[-1]
    assert act == 'delete' and d['est_no'] == b and d['customer'] == '시험 고객' and d['lead_no'] == 'L-04321'
    # 결번: 마지막 번호를 지워도 다음 견적은 그 다음 번호
    c = _new(token='tok-del-cccc')
    assert int(c.rsplit('-', 1)[1]) == int(b.rsplit('-', 1)[1]) + 1


def test_delete_blocked_unless_plain_draft(db):
    no = _new(token='tok-del-dddd')
    with eq._conn() as conn:
        conn.execute("UPDATE estimate SET status='lost' WHERE est_no=?", (no,))
    for why in ('작성 중인 견적만',):
        assert why in eq.get(no)['delete_block']
    try:
        eq.delete(no, 1, ADMIN)
        raise AssertionError('막혀야 함')
    except eq.QuoteError as e:
        assert '작성 중인 견적만' in str(e)
    cases = [("UPDATE estimate SET status='draft', project_code='P-26-001' WHERE est_no=?", '공사에 이어진'),
             ("UPDATE estimate SET project_code='', confirmed_option_id=1 WHERE est_no=?", '확정'),
             ("UPDATE estimate SET confirmed_option_id=NULL WHERE est_no=?", None)]
    for sql, why in cases:
        with eq._conn() as conn:
            conn.execute(sql, (no,))
        assert (why or '') in eq.get(no)['delete_block'] and bool(eq.get(no)['delete_block']) == bool(why)
    # 내보낸 안이 있으면 막음(2단계 내보내기 뒤에도 안전)
    with eq._conn() as conn:
        conn.execute("UPDATE estimate_option SET exported_at='2026-12-03 10:00:00' WHERE estimate_id="
                     "(SELECT id FROM estimate WHERE est_no=?)", (no,))
    assert '내보낸 안' in eq.get(no)['delete_block']
    assert '내보낸 안' in [x for x in eq.list_estimates(None, '')['rows'] if x['est_no'] == no][0]['delete_block']
    # 리드 번호만 있는 초안은 지울 수 있다(리드는 견적을 모름 — 부장님 두 건이 이 경우)
    other = _new(token='tok-del-eeee')
    assert eq.get(other)['delete_block'] == '' and eq.get(other)['estimate']['lead_no'] == 'L-04321'


def test_delete_needs_current_version(db):
    no = _new(token='tok-del-ffff')
    g = eq.get(no)
    eq.save(no, {'version': 1, 'estimate': {'memo': '누가 먼저 고침'}, 'options': g['options']}, ADMIN, 'KK')
    try:
        eq.delete(no, 1, ADMIN)
        raise AssertionError('옛 버전으로 지워짐')
    except eq.StaleQuote:
        pass
    assert eq.get(no)['estimate']['status'] == 'draft'
    eq.delete(no, 2, ADMIN)


def test_api_delete_permission_and_save_after_delete(client):
    _login(client, PILOT)
    no = client.post('/api/estimates/create', json={'client_token': 'tok-apidel01', 'customer': '고객'}).get_json()['est_no']
    g = client.get(f'/api/estimates/{no}').get_json()
    # 남의 견적은 못 지움(서버에서 다시 확인)
    _login(client, OTHER)
    assert client.post(f'/api/estimates/{no}/delete', json={'version': 1}).status_code == 403
    # 옛 버전 → 409, 버전 없음 → 400
    _login(client, PILOT)
    assert client.post(f'/api/estimates/{no}/delete', json={}).status_code == 400
    assert client.post(f'/api/estimates/{no}/delete', json={'version': 7}).status_code == 409
    r = client.post(f'/api/estimates/{no}/delete', json={'version': 1})
    assert r.status_code == 200 and r.get_json()['deleted']
    # 다른 창에 열려 있던 견적을 저장하면 조용히 실패하지 않고 404 + 지운 견적 안내
    s = client.post(f'/api/estimates/{no}/save', json={'version': 1, 'estimate': {}, 'options': g['options']})
    assert s.status_code == 404 and '지운 견적' in s.get_json()['message']
    assert client.post(f'/api/estimates/{no}/delete', json={'version': 2}).status_code == 404
    assert client.get('/api/estimates/list').get_json()['rows'] == []
    # 관리자는 남의 견적도 지움
    no2 = client.post('/api/estimates/create', json={'client_token': 'tok-apidel02', 'customer': '고객2'}).get_json()['est_no']
    _login(client, ADMIN)
    assert client.post(f'/api/estimates/{no2}/delete', json={'version': 1}).status_code == 200


def test_old_table_gets_deleted_columns(tmp_path):
    import sqlite3
    conn = sqlite3.connect(str(tmp_path / 'old.db'))
    for ddl in eq._DDL:
        conn.execute(ddl.replace("        deleted_by TEXT NOT NULL DEFAULT '',\n", '')
                        .replace("        deleted_at TEXT NOT NULL DEFAULT '',\n", ''))
    assert 'deleted_by' not in {r[1] for r in conn.execute('PRAGMA table_info(estimate)')}
    eq.ensure_tables(conn)
    assert {'deleted_by', 'deleted_at'} <= {r[1] for r in conn.execute('PRAGMA table_info(estimate)')}


def test_double_click_token_for_deleted_estimate_is_refused(db):
    no = _new(token='tok-del-gggg')
    eq.delete(no, 1, ADMIN)
    try:
        eq.create(ADMIN, 'KK', {}, 'tok-del-gggg')
        raise AssertionError('지운 견적 번호로 보냄')
    except eq.QuoteError as e:
        assert '지워졌어요' in str(e)
