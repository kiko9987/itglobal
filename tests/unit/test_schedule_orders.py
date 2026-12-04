"""일정 발주 표시(12-04 부장님) — 일정마다 발주 완료·발주 전, 누가 언제, 그사이 바뀌면 덮지 않음."""
import inspect
from datetime import date
from unittest.mock import patch

import pytest
from flask import Flask

from dashboard.services import gw_schedule as sc
from dashboard.services import schedule_orders as so


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(so, '_db', lambda: d)
    monkeypatch.setattr(so, '_ready', False)
    audits = []
    monkeypatch.setattr(so, '_audit', lambda *a: audits.append(a))
    return audits


def test_set_get_and_clear(db):
    assert so.get_many(['evt00001']) == {}
    r = so.set_state('evt00001', 'todo', '김가짜', 'a@itg-aircon.com', title='JW 남진열 강남', expect='')
    assert r['state'] == 'todo' and r['by'] == '김가짜' and r['source'] == 'manual' and r['at']
    r = so.set_state('evt00001', 'done', '박민재', 'b@itg-aircon.com', expect='todo')
    got = so.get_many(['evt00001', 'evt00002'])
    assert list(got) == ['evt00001'] and got['evt00001']['state'] == 'done' and got['evt00001']['by'] == '박민재'
    assert so.set_state('evt00001', '', '박민재', 'b@itg-aircon.com', expect='done') == {'state': ''}
    assert so.get_many(['evt00001']) == {}
    assert [(a[3], a[4]) for a in db] == [('', 'todo'), ('todo', 'done'), ('done', '')]     # 바뀔 때마다 기록


def test_same_state_is_no_op(db):
    so.set_state('evt00001', 'done', '김가짜', 'a@x', expect='')
    so.set_state('evt00001', 'done', '김가짜', 'a@x', expect='done')
    assert len(db) == 1


def test_conflict_keeps_other_persons_mark(db):
    so.set_state('evt00001', 'done', '박민재', 'b@x', expect='')
    with pytest.raises(so.ConflictError) as ei:
        so.set_state('evt00001', 'todo', '김가짜', 'a@x', expect='')        # 화면은 '표시 없음'을 보고 있었음
    assert '박민재님이' in str(ei.value) and ei.value.current['state'] == 'done'
    assert so.get_many(['evt00001'])['evt00001']['state'] == 'done'          # 덮지 않음


def test_bad_input(db):
    with pytest.raises(ValueError):
        so.set_state('../x', 'done', 'a', 'a@x')
    with pytest.raises(ValueError):
        so.set_state('evt00001', 'maybe', 'a', 'a@x')


def test_range_view_attaches_marks_and_reports_failure(monkeypatch):
    monkeypatch.setattr(sc, '_cache', {})          # 이 시험의 달 캐시가 다른 시험에 남지 않게(통째로 바꿨다 되돌림)
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: None)
    monkeypatch.setattr(sc, '_last_write', 0.0)
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', 'yg@itg-aircon.com')
    monkeypatch.setattr(sc, 'owner_names', lambda: {'JW': '박정우'})
    monkeypatch.setattr(sc, 'team_codes', lambda names: [])
    monkeypatch.setattr(sc, 'holidays_note', lambda s, e: '')
    monkeypatch.setattr(sc, 'event_projects', lambda ids: {})
    for f in ('leave_items', 'holidays', 'sat_off', 'birthdays'):
        monkeypatch.setattr(sc, f, lambda *a: [])

    class Svc:
        def events(self):
            return self

        def list(self, **kw):
            return self

        def execute(self, num_retries=0):
            return {'items': [{'id': 'evt00001', 'summary': 'JW 남진열 강남', 'start': {'date': '2026-11-03'},
                               'end': {'date': '2026-11-04'}, 'organizer': {'email': 'jw@itg-aircon.com'}, 'updated': 'u'}]}
    sc.google_events(date(2026, 11, 2), date(2026, 11, 8), svc=Svc())
    monkeypatch.setattr(so, 'get_many', lambda ids: {'evt00001': {'state': 'done', 'by': '박민재', 'at': 'x', 'source': 'manual'}})
    r = sc.range_view(date(2026, 11, 2), date(2026, 11, 8), '박정우')
    assert r['orders'] is True and r['events'][0]['order']['state'] == 'done'

    def boom(ids):
        raise RuntimeError('db locked')
    monkeypatch.setattr(so, 'get_many', boom)
    r = sc.range_view(date(2026, 11, 2), date(2026, 11, 8), '박정우')
    assert r['orders'] is False and 'order' not in r['events'][0]
    assert any('발주 표시를 읽지 못했어요' in n for n in r['notes'])          # '발주 전 없음'처럼 보이지 않게


@pytest.fixture
def bp(monkeypatch):
    from dashboard.blueprints import gw_schedule as b
    monkeypatch.setattr(b, '_is_field', lambda: False)
    monkeypatch.setattr(b, '_me', lambda: 'jw@itg-aircon.com')
    monkeypatch.setattr(b, '_my_name', lambda: '김가짜')
    return b


def _post(b, body, eid='evt00001'):
    app = Flask(__name__)
    with app.test_request_context(f'/api/schedule/events/{eid}/order', method='POST', json=body):
        r = inspect.unwrap(b.api_event_order)(eid)
    return r if isinstance(r, tuple) else (r, 200)


def test_api_order(bp, db):
    resp, st = _post(bp, {'state': 'todo', 'expect': '', 'title': 'JW 남진열 강남'})
    assert st == 200 and resp.get_json()['order']['state'] == 'todo' and resp.get_json()['order']['by'] == '김가짜'
    resp, st = _post(bp, {'state': 'done', 'expect': ''})                 # 화면이 옛 상태를 보고 있었음
    assert st == 409 and resp.get_json()['order']['state'] == 'todo'
    resp, st = _post(bp, {'state': 'nope'})
    assert st == 400


def test_api_order_field_session_blocked(bp, monkeypatch):
    monkeypatch.setattr(bp, '_is_field', lambda: True)
    resp, st = _post(bp, {'state': 'done'})
    assert st == 403


def test_api_order_db_failure_is_500_and_logged(bp, monkeypatch):
    def boom(*a, **k):
        raise RuntimeError('db locked')
    monkeypatch.setattr(so, 'set_state', boom)
    with patch.object(bp.logger, 'error') as err:
        resp, st = _post(bp, {'state': 'done'})
    assert st == 500 and resp.get_json()['success'] is False and err.called


def test_mark_wakes_other_screens(db):
    v0 = sc.write_ver()
    so.set_state('evt00001', 'done', '김가짜', 'a@x', expect='')
    assert sc.write_ver() != v0                    # 다른 직원 화면이 20초 물음에서 새로 받게
    g0 = sc._gen
    so.set_state('evt00001', '', '김가짜', 'a@x', expect='done')
    assert sc._gen == g0                           # 구글 캐시 세대는 그대로(구글을 다시 읽지 않음)
