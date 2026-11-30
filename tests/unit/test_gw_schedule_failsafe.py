"""그룹웨어 「일정」 서버 조용한 실패 점검(11-30) — 저장 직후 캐시·뒤에서 받기 실패 표시·알림 규칙·동시 고치기·
공사 정보 줄 지키기·재시도·중복 만들기 막기·공사 일정 확인 실패. 구글은 가짜, 운영으로 아무것도 안 나감. 이름은 모두 가짜."""
import inspect
import threading
import time
from datetime import date
from unittest.mock import patch

import pytest
from flask import Flask

from dashboard.services import gw_schedule as sc

NAMES = {'JW': '김가짜', 'MW': '이가짜', 'YG': '박가짜'}
CAL = 'yg@itg-aircon.com'


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    sc.clear_cache()
    sc._cache.clear()    # clear_cache 는 이제 '새로 받아야 함' 표시만 함(11-30) — 시험마다 빈 캐시로
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: None)   # 시험이 뒤에서 진짜 구글을 읽지 않게(11-30 점검)
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', CAL)
    monkeypatch.setenv('GW_SCHEDULE_GUESTS', 'office@itg-aircon.com')
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
    monkeypatch.setattr(sc, '_last_write', 0.0)
    monkeypatch.setattr(sc, '_failed', {})
    monkeypatch.setattr(sc, '_fail_streak', 0)
    monkeypatch.setattr(sc, '_streak_alerted', False)
    monkeypatch.setattr(sc, '_auth_alerted_at', 0.0)
    yield
    sc.clear_cache()


def gev(eid='e1', title='JW 현장', day='2026-11-02', org='jw@itg-aircon.com', **kw):
    e = {'id': eid, 'summary': title, 'status': 'confirmed', 'start': {'date': day}, 'end': {'date': day},
         'organizer': {'email': org}, 'creator': {'email': org}, 'updated': 'u0'}
    e.update(kw)
    return e


class ListSvc:
    """달 읽기 흉내 — execute 에 넘긴 num_retries 를 적어 둔다. on_execute 로 읽는 도중 할 일을 끼울 수 있음."""

    def __init__(self, items=None, fail=None, on_execute=None):
        self.items, self.fail, self.on_execute = items or [], fail, on_execute
        self.calls, self.retries = 0, []

    def events(self):
        return self

    def list(self, **kw):
        return self

    def execute(self, num_retries=0):
        self.calls += 1
        self.retries.append(num_retries)
        if self.on_execute:
            self.on_execute()
        if self.fail:
            raise self.fail
        return {'items': list(self.items)}


def http_error(status, text='err'):
    e = RuntimeError(text)
    e.resp = type('R', (), {'status': status})()
    return e


# ── S1. 저장 직후 받은 달은 30초만 믿음 · 읽는 사이 저장되면 캐시에 안 넣음 · 저장이 구글 읽기를 안 기다림 ──
def test_month_loaded_right_after_write_is_trusted_30s_only():
    sc.clear_cache()                                   # 방금 저장함
    svc = ListSvc([gev()])
    t = time.time()
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=t)
    assert sc._cache['2026-11']['settling'] is True
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=t + sc.FORCE_MIN_SEC + 1)
    assert svc.calls == 2                              # 5분 기다리지 않고 다시 받음


def test_month_loaded_long_after_write_keeps_five_minutes(monkeypatch):
    monkeypatch.setattr(sc, '_last_write', time.time() - sc.RECENT_WRITE_SEC - 5)
    svc = ListSvc([gev()])
    t = time.time()
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=t)
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=t + sc.FORCE_MIN_SEC + 1)
    assert svc.calls == 1 and sc._cache['2026-11']['settling'] is False


def test_read_overlapping_a_write_is_not_cached_but_still_shown():
    svc = ListSvc([gev(eid='old')], on_execute=sc.clear_cache)      # 읽는 도중 누가 저장함
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0)
    assert '2026-11' not in sc._cache                                # 옛 모습이 새 캐시를 덮지 않음
    assert [e['id'] for e in r['events']] == ['old'] and not r['error'] and r['missing'] == []


def test_fresh_read_wins_over_dirty_old_month():
    # 11-30 점검 — 저장 뒤 '새로 받아야 함' 표시만 남은 옛 달이 방금 받은 달을 가리던 것
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc([gev(eid='old')]), now=1000.0)
    svc = ListSvc([gev(eid='new')], on_execute=sc.clear_cache)        # 읽는 도중 누가 저장함
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0 + 86400 * 2)
    assert [e['id'] for e in r['events']] == ['new'] and not r['error']


def test_clear_cache_does_not_wait_for_google_read():
    done = threading.Event()
    with sc._fetch_lock:                                             # 누가 구글을 읽는 중
        th = threading.Thread(target=lambda: (sc.clear_cache(), done.set()))
        th.start()
        assert done.wait(2), 'clear_cache 가 구글 읽기를 기다림'
    th.join(2)


# ── S2. 뒤에서 새로 받기 실패도 화면·홈에 알림 + 알림 규칙 ──────────────────
def test_background_refresh_failure_is_shown(monkeypatch):
    t0 = time.time() - 600                                           # 10분 전에 받아 둠
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc([gev()]), now=t0)
    monkeypatch.setattr(sc, '_reader', lambda: ListSvc(fail=http_error(503, 'backend')))
    with patch.object(sc.logger, 'warning'), patch.object(sc.logger, 'error'):
        sc._load(CAL, ['2026-11'], t0 + 400, parallel=False)        # 뒤에서 받기(go)와 같은 길 — 실패
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: None)
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), stale_ok=True)
    assert [e['id'] for e in r['events']] == ['e1']
    assert r['stale'] is True and '보이는 일정은' in r['error'] and '받은 것이에요' in r['error']
    assert r['fetched_at']                                           # 'YYYY-MM-DD HH:MM' 그대로
    # 홈 '오늘 현장 일정'도 같은 표시
    t = sc.today_view('김가짜', today=date(2026, 11, 2))
    assert t['stale'] is True and '보이는 일정은' in t['error']
    # 다시 받으면 표시가 풀림
    monkeypatch.setattr(sc, '_reader', lambda: ListSvc([gev()]))
    sc._load(CAL, ['2026-11'], time.time(), parallel=False)
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), stale_ok=True)
    assert r['stale'] is False and r['error'] == '' and '2026-11' not in sc._failed


def test_home_api_carries_stale(monkeypatch):
    from dashboard.blueprints import gw_schedule as bp
    monkeypatch.setattr(bp, '_is_field', lambda: False)
    monkeypatch.setattr(bp, '_my_name', lambda: '김가짜')
    monkeypatch.setattr(sc, 'today_view', lambda name: {'today': [], 'tomorrow': 0, 'me': 'JW', 'fetched_at': '2026-11-30 09:00',
                                                         'stale': True, 'error': '구글 캘린더를 지금 읽지 못했어요.', 'off': False})
    app = Flask(__name__)
    with app.test_request_context('/api/home/schedule'):
        resp = inspect.unwrap(bp.api_home_schedule)()
    d = resp.get_json()
    assert d['stale'] is True and d['error'] and d['fetched_at'] == '2026-11-30 09:00'


def _forced(mock):
    return [c for c in mock.call_args_list if (c.kwargs.get('extra') or {}).get('force_alert')]


def test_auth_error_alerts_right_away_once_an_hour(monkeypatch):
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning') as warn:
        sc._read_failed('x', http_error(403, 'forbidden'))
        sc._read_failed('x', RuntimeError('unauthorized_client'))
        assert len(_forced(err)) == 1 and warn.call_count == 1
        monkeypatch.setattr(sc, '_auth_alerted_at', time.time() - sc.AUTH_ALERT_SEC - 1)
        sc._read_failed('x', RuntimeError('access_denied'))
    assert len(_forced(err)) == 2


def test_transient_error_waits_for_three_in_a_row():
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning'):
        for _ in range(2):
            sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc(fail=http_error(503)), now=1000.0)
        assert not err.called                                        # 새벽 일시 503 은 경고만
        sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc([gev()]), now=1000.0)
        for _ in range(2):
            sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc(fail=http_error(503)), now=1000.0 + 400)
        assert not err.called                                        # 받으면 처음부터 다시 셈
        sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ListSvc(fail=http_error(503)), now=1000.0 + 800)
    assert len(_forced(err)) == 1


def test_write_auth_error_is_forced_alert():
    def boom():
        raise http_error(403, 'forbidden')
    with patch.object(sc.logger, 'error') as err:
        with pytest.raises(sc.ScheduleError) as e:
            sc._google(boom, '일정 고치기')
    assert '권한' in str(e.value) and len(_forced(err)) == 1
    with patch.object(sc.logger, 'error') as err:
        with pytest.raises(sc.ScheduleError):
            sc._google(lambda: (_ for _ in ()).throw(http_error(500)), '일정 고치기')
    assert err.called and not _forced(err)


# ── S3. 내용 표에 시간·장소 ────────────────────────────────────────────
def test_content_sig_covers_time_and_place():
    ev = {'title': 'JW 현장', 'start': '2026-12-02', 'end': '2026-12-02', 'all_day': False, 'time': '09:00',
          'time_end': '10:00', 'place': '서울 어딘가', 'desc': '메모\n\n프로젝트 코드: R1'}
    assert sc.content_sig(ev) == 'JW 현장|2026-12-02|2026-12-02|0|09:00|10:00|서울 어딘가|메모'
    seen = dict(ev, time='13:00', updated='T1')                     # 옛 창이 본 모습(그사이 B가 시간을 바꿈)
    with pytest.raises(sc.ScheduleError):
        sc._conflict(dict(ev, updated='T2'), 'T1', sc.content_sig(seen))
    with pytest.raises(sc.ScheduleError):
        sc._conflict(dict(ev, updated='T2'), 'T1', sc.content_sig(dict(ev, place='다른 곳')))
    sc._conflict(dict(ev, updated='T2'), 'T1', sc.content_sig(dict(ev)))   # 내용 같으면 통과


def test_public_event_has_fields_for_sig():
    e = sc.normalize(gev(start={'dateTime': '2026-11-02T09:00:00+09:00'}, end={'dateTime': '2026-11-02T10:00:00+09:00'},
                         location='현장'), set(NAMES), NAMES)
    out = sc.public_event(e, [], 'JW', False)
    for k in ('title', 'start', 'end', 'all_day', 'time', 'time_end', 'place', 'desc'):
        assert k in out
    assert sc.content_sig(out) == sc.content_sig(e)


# ── S4·S5. 고치기·만들기(구글 흉내) ───────────────────────────────────
class WriteSvc:
    def __init__(self, g, subject):
        self.g, self.subject, self._op = g, subject, None

    def events(self):
        return self

    def get(self, calendarId, eventId):
        self._op = ('get', calendarId, eventId, None)
        return self

    def insert(self, calendarId, body, sendUpdates):
        self._op = ('insert', calendarId, None, body)
        return self

    def update(self, calendarId, eventId, body, sendUpdates):
        self._op = ('update', calendarId, eventId, body)
        return self

    def delete(self, calendarId, eventId, sendUpdates):
        self._op = ('delete', calendarId, eventId, None)
        return self

    def execute(self, num_retries=0):
        op, cal, eid, body = self._op
        self.g.log.append((op, num_retries))
        if op == 'get':
            if eid not in self.g.store:
                raise http_error(404, 'not found')
            return dict(self.g.store[eid])
        if op == 'insert':
            new_id = body.get('id') or 'new1'
            if new_id in self.g.store:
                raise http_error(409, 'The requested identifier already exists.')
            out = dict(body, id=new_id, organizer={'email': self.subject}, creator={'email': self.subject},
                       updated='u1', status='confirmed')
            self.g.store[new_id] = out
            return out
        if op == 'update':
            self.g.store[eid] = dict(body, updated='u2')
            return self.g.store[eid]
        self.g.store.pop(eid, None)
        return ''


@pytest.fixture
def g(monkeypatch):
    monkeypatch.setattr(sc, '_audit', lambda *a, **k: None)
    st = type('G', (), {})()
    st.store, st.log = {}, []
    st.factory = lambda subject='': WriteSvc(st, subject)
    return st


MEMO = '프로젝트 코드: R1-JW\n공사 내용: 냉난방기 설치\n고객명: 홍가짜\n연락처: 010-0000-0000'


def _edit(g, desc, drop=False):
    sc.update_event('evt001', {'title': '현장', 'owner': 'JW', 'start': '2026-11-02', 'desc': desc}, 'u0',
                    'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False, factory=g.factory, drop_project=drop)
    return g.store['evt001'].get('description')


def test_edit_without_memo_lines_keeps_google_description(g):
    g.store['evt001'] = gev(eid='evt001', description=f'열쇠 경비실\n\n{MEMO}')
    assert _edit(g, '열쇠 경비실') == f'열쇠 경비실\n\n{MEMO}'          # 메모 그대로 → 원문 그대로(줄 안 지움)


def test_edit_changed_memo_keeps_project_lines(g):
    g.store['evt001'] = gev(eid='evt001', description=f'열쇠 경비실\n\n{MEMO}\n\n{_foot()}')
    assert _edit(g, '주차 B2') == f'주차 B2\n\n{MEMO}\n\n{_foot()}'      # with_memo 와 같은 꼴
    g.store['evt001'] = gev(eid='evt001', description=f'열쇠 경비실\n\n{MEMO}')
    assert _edit(g, '') == MEMO                                        # 메모를 다 지워도 공사 정보는 남음


def test_edit_with_project_removed_drops_lines(g):
    g.store['evt001'] = gev(eid='evt001', description=f'열쇠 경비실\n\n{MEMO}')
    assert _edit(g, '주차 B2', drop=True) == '주차 B2'


def test_edit_plain_event_memo_change(g):
    g.store['evt001'] = gev(eid='evt001', description='열쇠 경비실')
    assert _edit(g, '주차 B2') == '주차 B2'


def _foot():
    from dashboard.services.auto_calendar import AUTO_FOOT
    return AUTO_FOOT


def test_reads_and_deletes_retry(g):
    g.store['evt001'] = gev(eid='evt001')
    _edit(g, '')
    assert ('get', 2) in g.log and ('update', 0) in g.log            # 고치기(PUT)는 그대로
    g.log.clear()
    sc.delete_event('evt001', 'u2', 'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert g.log[-1] == ('delete', 2)
    svc = ListSvc([gev()])
    sc._fetch_month(svc, CAL, '2026-11')
    assert svc.retries == [2]


CID = '0123456789abcdefghijklmnop'      # 26자 [0-9a-v]


def test_create_with_client_id_is_idempotent(g):
    body = {'title': '현장', 'owner': 'JW', 'start': '2026-11-30', 'client_id': CID}
    a = sc.create_event(dict(body), 'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert a['id'] == CID and ('insert', 2) in g.log
    with patch.object(sc.logger, 'info') as info:
        b = sc.create_event(dict(body), 'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert b['id'] == CID and list(g.store) == [CID]                  # 두 번 눌러도 하나
    assert any('앞선 시도' in str(c) for c in info.call_args_list)


def test_create_without_or_bad_client_id_does_not_retry(g):
    sc.create_event({'title': '현장', 'start': '2026-11-30', 'client_id': 'BAD!'}, 'jw@itg-aircon.com',
                    ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert g.log == [('insert', 0)] and 'new1' in g.store


def test_create_409_on_deleted_id_is_not_success(g):
    g.store[CID] = gev(eid=CID, status='cancelled')
    with pytest.raises(sc.ScheduleError) as e:
        sc.create_event({'title': '현장', 'start': '2026-11-30', 'client_id': CID}, 'jw@itg-aircon.com',
                        ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert e.value.status == 409


# ── S6·S7·S4(블루프린트) ─────────────────────────────────────────────
@pytest.fixture
def bp(monkeypatch):
    from dashboard.blueprints import gw_schedule as b
    monkeypatch.setattr(b, '_is_field', lambda: False)
    monkeypatch.setattr(b, '_me', lambda: 'jw@itg-aircon.com')
    monkeypatch.setattr(b, '_my_emails', lambda: ['jw@itg-aircon.com'])
    monkeypatch.setattr(b, '_my_name', lambda: '김가짜')
    monkeypatch.setattr(b, '_is_admin', lambda: False)
    return b


def test_project_events_failure_is_503_not_empty(bp, monkeypatch):
    from dashboard.services import auto_calendar as ac

    def boom(code):
        raise RuntimeError('db locked')
    monkeypatch.setattr(ac, 'links', boom)
    app = Flask(__name__)
    with patch.object(bp.logger, 'error') as err, app.test_request_context('/api/schedule/projects/R1-JW/events'):
        resp, status = inspect.unwrap(bp.api_project_events)('R1-JW')
    assert status == 503 and resp.get_json()['success'] is False and '확인하지 못했어요' in resp.get_json()['message']
    assert err.called


def _post(bp, view, path, body, *a):
    app = Flask(__name__)
    with app.test_request_context(path, method='POST', json=body):
        r = inspect.unwrap(view)(*a)
    return r if isinstance(r, tuple) else (r, 200)


def test_edit_passes_drop_project_only_when_cleared(bp, monkeypatch):
    from dashboard.services import auto_calendar as ac
    seen = []
    monkeypatch.setattr(sc, 'update_event', lambda *a, **k: seen.append(k['drop_project']) or {'id': 'evt001'})
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: None)
    monkeypatch.setattr(ac, 'staff_unlink', lambda eid, who: None)
    _post(bp, bp.api_schedule_edit, '/api/schedule/events/evt001/edit', {'title': 'a', 'start': '2026-11-02', 'project': ''}, 'evt001')
    _post(bp, bp.api_schedule_edit, '/api/schedule/events/evt001/edit', {'title': 'a', 'start': '2026-11-02'}, 'evt001')
    assert seen == [True, False]


def test_link_cleanup_failure_after_delete_is_error(bp, monkeypatch):
    from dashboard.services import auto_calendar as ac
    monkeypatch.setattr(sc, 'delete_event', lambda *a, **k: {'id': 'evt001', 'title': 'JW 현장'})

    def boom(eid):
        raise RuntimeError('db locked')
    monkeypatch.setattr(ac, 'link_by_event', boom)
    with patch.object(bp.logger, 'error') as err, patch.object(bp.logger, 'warning') as warn:
        resp, status = _post(bp, bp.api_schedule_delete, '/api/schedule/events/evt001/delete', {}, 'evt001')
    assert status == 200 and resp.get_json()['success'] is True and err.called and not warn.called


# ── S9. 시공팀 명단 실패는 기록 ───────────────────────────────────────
def test_crew_list_failure_is_logged(monkeypatch):
    import sys
    monkeypatch.setitem(sys.modules, 'dashboard.services.project_checks', None)     # import → ImportError
    with patch.object(sc.logger, 'warning') as warn:
        assert sc.our_crew() == [] and sc.crew_names() == ['아이티']
    assert warn.call_count == 2



# ── 나눠서 하는 공사 공정 API(11-30) ──────────────────────────────────
def test_stage_api_write_permission_errors_and_failure(bp, monkeypatch):
    from dashboard.services import auto_calendar as ac
    monkeypatch.setattr(bp, '_can_write', lambda: False)
    r, st = _post(bp, bp.api_stage_set, '/api/schedule/projects/G1-YG/stages/ab12', {'date': '2026-12-20'}, 'G1-YG', 'ab12')
    assert st == 403
    monkeypatch.setattr(bp, '_can_write', lambda: True)
    monkeypatch.setattr(bp, '_project_rec', lambda code: None)
    r, st = _post(bp, bp.api_stage_set, '/api/schedule/projects/G1-YG/stages/ab12', {'date': '2026-12-20'}, 'G1-YG', 'ab12')
    assert st == 404
    monkeypatch.setattr(bp, '_project_rec', lambda code: {'프로젝트 코드': code})

    def bad(*a, **k):
        raise ValueError('이미 일정이 있는 공정이에요. 달력에서 날짜를 고쳐 주세요.')
    monkeypatch.setattr(ac, 'set_stage_date', bad)
    r, st = _post(bp, bp.api_stage_set, '/api/schedule/projects/G1-YG/stages/ab12', {'date': '2026-12-20'}, 'G1-YG', 'ab12')
    assert st == 400 and '달력에서' in r.get_json()['message']

    def boom(*a, **k):
        raise RuntimeError('503')
    monkeypatch.setattr(ac, 'set_stage_date', boom)
    with patch.object(bp.logger, 'error') as err:
        r, st = _post(bp, bp.api_stage_set, '/api/schedule/projects/G1-YG/stages/ab12', {'date': '2026-12-20'}, 'G1-YG', 'ab12')
    assert st == 502 and r.get_json()['success'] is False and err.called
    seen = []
    monkeypatch.setattr(ac, 'drop_stage', lambda code, k, who: seen.append((code, k)))
    r, st = _post(bp, bp.api_stage_set, '/api/schedule/projects/G1-YG/stages/ab12', {'drop': True}, 'G1-YG', 'ab12')
    assert st == 200 and seen == [('G1-YG', 'ab12')]


def test_project_events_stage_read_failure_is_flagged(bp, monkeypatch):
    from dashboard.services import auto_calendar as ac
    monkeypatch.setattr(ac, 'links', lambda code: [])
    monkeypatch.setattr(ac, 'stages_of', lambda code: (_ for _ in ()).throw(RuntimeError('db locked')))
    from dashboard.services import project_checks as pc
    monkeypatch.setattr(pc, 'matches_for_code', lambda code: [])
    app = Flask(__name__)
    with patch.object(bp.logger, 'error') as err, app.test_request_context('/api/schedule/projects/R1-JW/events'):
        r = inspect.unwrap(bp.api_project_events)('R1-JW')
    j = r.get_json()
    assert j['success'] is True and j['stages_error'] is True and err.called
