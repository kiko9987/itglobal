"""그룹웨어 「일정」(2026-11-29) — 구글 캘린더 '일정공유' 읽기·캐시·실패 안내·휴가 표기·메뉴·현장 차단·만들기·고치기·지우기."""
from datetime import date
from unittest.mock import patch

import pytest


def test_watch_crews_are_outside_leaders_only():
    # 11-30 영업 건의 — 일정이 빈 날을 보여 줄 팀: 외주 팀장님만(아이티·덕트 협력업체 우성덕트 빼고)
    from dashboard.services import gw_schedule as sc
    w = sc.watch_crews()
    assert w and '아이티' not in w and '우성덕트' not in w and '남진열' in w
    assert not set(w) & sc.ENDED_CREW                      # 거래 끝낸 팀장님(이종혁, 11-30)
    assert '김석홍' not in w and '김석홍' not in sc.ENDED_CREW   # 세척 팀장님 — 거래 중이지만 대기는 안 봄(12-02 부장님)

from dashboard.services import gw_schedule as sc

CODES = {'JW', 'MW', 'TH', 'YG', 'SJ', 'JSH'}
NAMES = {'JW': '박정우', 'MW': '박민우', 'TH': '권태훈', 'YG': '박용구', 'SJ': '빈승정', 'JSH': '조성헌'}


def ev(title='JW 아이티 강남 LG 1대', start=None, end=None, org='jw@itg-aircon.com', **kw):
    e = {'id': kw.pop('id', 'e1'), 'summary': title, 'status': 'confirmed',
         'start': start or {'date': '2026-11-02'}, 'end': end or {'date': '2026-11-03'},
         'organizer': {'email': org}, 'htmlLink': 'https://www.google.com/calendar/event?eid=x',
         'attendees': [{'email': 'office@itg-aircon.com'}]}
    e.update(kw)
    return e


# ── 일정 하나 바꾸기 ──────────────────────────────────────────────────
def test_all_day_end_is_exclusive_in_google():
    x = sc.normalize(ev(start={'date': '2026-10-31'}, end={'date': '2026-11-05'}), CODES, NAMES)
    assert (x['start'], x['end'], x['all_day']) == ('2026-10-31', '2026-11-04', True)
    assert x['owner'] == 'JW' and x['owner_name'] == '박정우'
    assert 'attendees' not in x and 'office@' not in str(x)          # 참석자 메일은 화면으로 안 나감


def test_timed_midnight_to_midnight_shows_as_days():
    x = sc.normalize(ev(start={'dateTime': '2026-11-23T00:00:00+09:00'}, end={'dateTime': '2026-11-26T00:00:00+09:00'}),
                     CODES, NAMES)
    assert (x['start'], x['end'], x['all_day'], x['time']) == ('2026-11-23', '2026-11-25', True, '')


def test_timed_event_keeps_seoul_time():
    x = sc.normalize(ev(start={'dateTime': '2026-11-02T00:30:00Z'}, end={'dateTime': '2026-11-02T02:00:00Z'}), CODES, NAMES)
    assert (x['start'], x['end'], x['all_day'], x['time'], x['time_end']) == ('2026-11-02', '2026-11-02', False, '09:30', '11:00')


@pytest.mark.parametrize('title,org,want', [
    ('JW 아이티(2) 강남', 'yg@itg-aircon.com', 'JW'),        # 제목 이니셜이 먼저
    ('(오전)MW 세척', 'yg@itg-aircon.com', 'MW'),
    ('TH아이티(2)(준연+정일)(0.5)포천LG', 'yg@itg-aircon.com', 'TH'),
    ('JSH 아이티1 혜당병원', 'jsh@itg-aircon.com', 'JSH'),
    ('김학현 휴무', 'yg@itg-aircon.com', 'YG'),               # 이니셜 없으면 만든 사람
    ('정건우 개인일정', 'sj@itg-aircon.com', 'SJ'),
    ('LG 오남프라자', 'yg@itg-aircon.com', 'YG'),             # 'LG' 는 아는 이니셜이 아님
    ('봉천동 내과', 'someone@itg-aircon.com', ''),
])
def test_owner_of(title, org, want):
    assert sc.owner_of(title, org, CODES) == want


def test_cancelled_and_html_description():
    assert sc.normalize(ev(status='cancelled'), CODES, NAMES) is None
    x = sc.normalize(ev(description='<b>열쇠</b> 경비실<br>주차 B2'), CODES, NAMES)
    assert x['desc'] == '열쇠 경비실 주차 B2'


# ── 구글 읽기·캐시·실패 ───────────────────────────────────────────────
class FakeSvc:
    def __init__(self, items=None, fail=False):
        self.items, self.fail, self.calls = items or [], fail, 0

    def events(self):
        return self

    def list(self, **kw):
        self.kw = kw
        return self

    def execute(self, num_retries=0):
        self.calls += 1
        if self.fail:
            raise RuntimeError('403 forbidden')
        return {'items': self.items}


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    sc.clear_cache()
    sc._cache.clear()    # clear_cache 는 이제 표시만 함(11-30) — 시험마다 빈 캐시로
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: None)   # 시험이 뒤에서 진짜 구글을 읽지 않게(11-30 점검)
    monkeypatch.setattr(sc, '_last_write', 0.0)                 # 시험 준비의 clear_cache 는 '저장'이 아님(11-30)
    monkeypatch.setattr(sc, '_failed', {})
    monkeypatch.setattr(sc, '_fail_streak', 0)
    monkeypatch.setattr(sc, '_streak_alerted', False)
    monkeypatch.setattr(sc, '_auth_alerted_at', 0.0)
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', 'yg@itg-aircon.com')
    monkeypatch.setenv('GW_SCHEDULE_GUESTS', 'office@itg-aircon.com, yg@itg-aircon.com')
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
    monkeypatch.setattr(sc, 'team_codes', lambda names: [])     # 인사카드는 아래 시험에서만
    monkeypatch.setattr(sc, 'holidays_note', lambda s, e: '')   # 휴가 DB 를 읽지 않게(11-29)
    yield
    sc.clear_cache()


def test_off_without_calendar(monkeypatch):
    monkeypatch.delenv('GW_SHARED_CALENDAR_ID')
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30))
    assert r['off'] is True and r['events'] == [] and not r['error']


def test_cache_five_minutes_and_month_boundary():
    svc = FakeSvc([ev(id='a', start={'date': '2026-10-31'}, end={'date': '2026-11-05'}), ev(id='b')])
    r = sc.google_events(date(2026, 10, 26), date(2026, 11, 8), svc=svc, now=1000.0)
    assert svc.calls == 2                                   # 10월·11월
    assert [e['id'] for e in r['events']] == ['a', 'b']     # 두 달에 다 있는 일정은 한 번만
    sc.google_events(date(2026, 10, 26), date(2026, 11, 8), svc=svc, now=1000.0 + 200)
    assert svc.calls == 2                                   # 5분 안 → 다시 안 읽음
    sc.google_events(date(2026, 10, 26), date(2026, 11, 8), svc=svc, now=1000.0 + 301)
    assert svc.calls == 4


def test_save_keeps_months_for_screen_but_marks_refresh(monkeypatch):
    # 11-30 '날짜 이동할 때 로딩' — 저장 뒤에도 화면(stale_ok)은 받아 둔 달을 바로 쓰고, 뒤에서 새로 받음
    svc = FakeSvc([ev(id='a')])
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0)
    sc.clear_cache()
    assert sc._cache['2026-11']['dirty'] is True
    calls = []
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: calls.append(months))
    monkeypatch.setattr(sc.time, 'time', lambda: 1010.0)
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), stale_ok=True)
    assert [e['id'] for e in r['events']] == ['a'] and not r['error'] and calls == [['2026-11']]
    r2 = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1010.0)   # 정확해야 하는 곳은 새로 받음
    assert svc.calls == 2 and not sc._cache['2026-11'].get('dirty')


def test_month_lost_without_error_is_reported(monkeypatch):
    # 받는 사이 저장이 캐시를 비워 오류 없이 달이 빈 경우 — '일정 0건인 달'로 보이면 팀장님이 모두 '대기'로 보임(11-30 점검)
    monkeypatch.setattr(sc, '_load', lambda cal, need, now, svc=None, got=None: '')
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=FakeSvc())
    assert r['events'] == [] and '11월' in r['error'] and r['missing'] == ['2026-11']


def test_failure_shows_saved_copy_with_time():
    ok = FakeSvc([ev(id='a')])
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=ok)
    saved_at = sc._cache['2026-11']['at']
    bad = FakeSvc(fail=True)
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning'):
        r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=bad, now=saved_at + 400)
    assert [e['id'] for e in r['events']] == ['a']
    assert r['stale'] is True and r['error'] and r['fetched_at']
    assert err.call_count <= 1


def test_failure_without_copy_is_not_silent():
    with patch.object(sc.logger, 'error'), patch.object(sc.logger, 'warning'):
        r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=FakeSvc(fail=True))
    assert r['events'] == [] and r['stale'] is False
    assert '읽지 못했어요' in r['error']


def test_alert_after_three_failures_in_a_row():
    """일시 오류는 경고만, 3번 이어지면 한 번 꼭 알림, 받으면 처음부터(11-30 점검 — 예전엔 하루 한 번)."""
    e = RuntimeError('503 backend error')
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning') as warn:
        sc._read_failed('x', e)
        sc._read_failed('x', e)
        assert err.call_count == 0 and warn.call_count == 2
        sc._read_failed('x', e)
        sc._read_failed('x', e)
        assert err.call_count == 1 and err.call_args.kwargs['extra'] == {'force_alert': True}
        sc._read_ok()
        for _ in range(3):
            sc._read_failed('x', e)
    assert err.call_count == 2                       # 다시 3번 이어지면 또 한 번


def test_range_limit():
    with pytest.raises(ValueError):
        sc.range_view(date(2026, 1, 1), date(2026, 4, 1))


# ── 휴가 표기(회사 전체 캘린더와 같은 규칙) ───────────────────────────
@pytest.mark.parametrize('entry,want', [
    ({'type': '연차', 'half': ''}, '연차'),
    ({'type': '반차 (오전)', 'half': '오전'}, '오전 반차'),
    ({'type': '병가', 'half': ''}, '휴가'),
    ({'type': '보건', 'half': ''}, '휴가'),
    ({'type': '산전후', 'half': ''}, '휴가'),
    ({'type': '경조사 (본인 결혼)', 'half': ''}, '경조사 휴가'),
    ({'type': '배우자 출산', 'half': ''}, '배우자 출산 휴가'),
    ({'type': '군소집훈련', 'half': ''}, '군소집훈련'),
])
def test_leave_what(entry, want):
    assert sc.leave_what(entry) == want


def test_leave_items_only_approved_and_no_reason():
    from dashboard.services import leave_view as lvv
    rows = [{'source': 'slack', 'id': 1, 'name': '김가', 'type': '병가', 'half': '', 'start': '2026-11-03', 'end': '2026-11-04', 'status': lvv.ST_OK},
            {'source': 'slack', 'id': 2, 'name': '이나', 'type': '연차', 'half': '', 'start': '2026-11-05', 'end': '2026-11-05', 'status': lvv.ST_WAIT}]
    with patch.object(lvv, 'calendar', return_value=rows):
        out = sc.leave_items(date(2026, 11, 1), date(2026, 11, 30))
    assert out == [{'id': 'slack:1', 'name': '김가', 'what': '휴가', 'start': '2026-11-03', 'end': '2026-11-04'}]


# ── 만들기 링크·내 이니셜 ─────────────────────────────────────────────
def test_create_link_prefills_guests_and_day():
    u = sc.create_link(date(2026, 12, 1), 'JW ')
    assert 'dates=20261201/20261202' in u and 'text=JW%20' in u
    assert 'add=yg@itg-aircon.com,office@itg-aircon.com' in u        # 일정공유 먼저, 겹친 주소는 한 번


def test_my_initial():
    assert sc.my_initial('박정우', NAMES) == 'JW'
    assert sc.my_initial('고광일', NAMES) == ''


def test_today_view_puts_mine_first():
    svc = FakeSvc([ev(id='a', title='MW 세척', org='mw@itg-aircon.com', start={'date': '2026-11-02'}, end={'date': '2026-11-03'}),
                   ev(id='b', title='JW 설치', start={'date': '2026-11-02'}, end={'date': '2026-11-03'}),
                   ev(id='c', title='TH 내일', org='th@itg-aircon.com', start={'date': '2026-11-03'}, end={'date': '2026-11-04'})])
    sc.google_events(date(2026, 11, 2), date(2026, 11, 3), svc=svc)
    r = sc.today_view('박정우', today=date(2026, 11, 2))
    assert [e['id'] for e in r['today']] == ['b', 'a'] and r['tomorrow'] == 1 and r['me'] == 'JW'


# ── 메뉴·현장 차단 ────────────────────────────────────────────────────
def test_menu_after_home_for_office_only():
    from dashboard.services import groupware as gw
    keys = [a['key'] for a in gw.build_nav('/schedule', 'viewer')['areas']]
    assert keys[:2] == ['home', 'schedule']
    assert gw.build_nav('/schedule', 'viewer')['items'][0]['active'] is True
    assert 'schedule' not in [a['key'] for a in gw.build_nav('/leave', 'viewer', field=True)['areas']]


def test_field_session_cannot_open_schedule():
    from dashboard.blueprints.groupware import field_path_allowed
    assert not field_path_allowed('GET', '/schedule')
    assert not field_path_allowed('GET', '/api/schedule')
    assert not field_path_allowed('GET', '/api/home/schedule')


# ── 만들기·고치기·지우기(11-29 '내 일정 + 관리자') ───────────────────────
class WriteSvc:
    """구글 흉내 — 이름을 빌린 계정(subject)별로 호출을 적어 둔다."""

    def __init__(self, store, log, subject):
        self.store, self.log, self.subject = store, log, subject
        self._op = None

    def events(self):
        return self

    def get(self, calendarId, eventId):
        self._op = ('get', calendarId, eventId, None, None)
        return self

    def insert(self, calendarId, body, sendUpdates):
        self._op = ('insert', calendarId, None, body, sendUpdates)
        return self

    def update(self, calendarId, eventId, body, sendUpdates):
        self._op = ('update', calendarId, eventId, body, sendUpdates)
        return self

    def delete(self, calendarId, eventId, sendUpdates):
        self._op = ('delete', calendarId, eventId, None, sendUpdates)
        return self

    def execute(self, num_retries=0):
        op, cal, eid, body, su = self._op
        self.log.append((self.subject, op, cal, eid, su))
        if op == 'get':
            if eid not in self.store:
                err = RuntimeError('not found')
                err.resp = type('R', (), {'status': 404})()
                raise err
            return dict(self.store[eid])
        if op == 'insert':
            out = dict(body, id='new1', organizer={'email': self.subject}, creator={'email': self.subject},
                       updated='u1', status='confirmed')
            self.store['new1'] = out
            return out
        if op == 'update':
            self.store[eid] = dict(body, updated='u2')
            return self.store[eid]
        self.store.pop(eid, None)
        return ''


@pytest.fixture
def g(monkeypatch):
    store, log, audits = {}, [], []
    monkeypatch.setattr(sc, '_audit', lambda *a, **k: audits.append(a))
    factory = lambda subject='': WriteSvc(store, log, subject)       # noqa: E731
    return type('G', (), {'store': store, 'log': log, 'audits': audits, 'factory': staticmethod(factory)})


def shared(eid='evt001', title='JW 아이티 강남', org='jw@itg-aircon.com', **kw):
    e = ev(id=eid, title=title, org=org, **kw)
    e.setdefault('updated', 'u0')
    e.setdefault('creator', {'email': org})
    return e


def test_writer_of_and_permissions():
    assert sc.writer_of('jw@itg-aircon.com', '') == ('jw@itg-aircon.com', 'primary')
    assert sc.writer_of('abc@group.calendar.google.com', 'mw@itg-aircon.com') == ('mw@itg-aircon.com', 'abc@group.calendar.google.com')
    assert sc.writer_of('x@gmail.com', 'x@gmail.com') is None
    e = sc.normalize(shared(title='MW 세척', org='jw@itg-aircon.com'), CODES, NAMES)
    assert sc.can_edit(e, ['jw@itg-aircon.com'], 'JW', False)          # 만든 사람
    assert sc.can_edit(e, ['mw@itg-aircon.com'], 'MW', False)          # 맡은 사람(제목 이니셜)
    assert not sc.can_edit(e, ['th@itg-aircon.com'], 'TH', False)      # 남의 일정
    assert sc.can_edit(e, ['kiko@itg-aircon.com'], '', True)           # 관리자
    out = sc.normalize(shared(org='x@gmail.com'), CODES, NAMES)
    assert not sc.can_edit(out, [], '', True)                          # 회사 밖 일정은 관리자도 못 고침


def test_public_event_has_no_emails():
    x = sc.public_event(sc.normalize(shared(), CODES, NAMES), ['jw@itg-aircon.com'], 'JW', False)
    assert x['can_edit'] is True and '@' not in str({k: v for k, v in x.items() if k != 'link'})
    sc.google_events(date(2026, 11, 2), date(2026, 11, 8), svc=FakeSvc([shared()]))     # 캐시에 넣어 두고
    with patch.object(sc, 'leave_items', lambda *a: []), patch.object(sc, 'holidays', lambda *a: []),             patch.object(sc, 'sat_off', lambda *a: []):
        r = sc.range_view(date(2026, 11, 2), date(2026, 11, 8), '박정우', my_emails=['th@itg-aircon.com'])
    assert r['events'] and r['events'][0]['can_edit'] is True                  # 내 이니셜(JW) 일정
    assert all('_org' not in e for e in r['events']) and r['staff'] and r['admin'] is False


@pytest.mark.parametrize('owner,text,want', [
    ('JW', '아이티 강남', 'JW 아이티 강남'),
    ('MW', 'JW 아이티 강남', 'MW 아이티 강남'),          # 앞 이니셜 자리를 바꿈
    ('MW', '(오전)JW 세척', '(오전)MW 세척'),
    ('', '봉천동 내과', '봉천동 내과'),
    ('JW', '  LG   오남프라자 ', 'JW LG 오남프라자'),   # LG 는 이니셜 아님 → 앞에 붙임, 빈칸 정리
])
def test_compose_title(owner, text, want):
    assert sc.compose_title(owner, text, CODES) == want


def test_parse_body_all_day_and_timed():
    b = sc.parse_body({'title': '강남', 'owner': 'JW', 'start': '2026-11-30', 'end': '2026-12-02'}, CODES)
    assert b['start'] == {'date': '2026-11-30'} and b['end'] == {'date': '2026-12-03'}     # 구글 종일 끝 = 다음 날
    t = sc.parse_body({'title': '강남', 'start': '2026-11-30', 'all_day': False, 'time': '09:00', 'time_end': '10:30'}, CODES)
    assert t['start'] == {'dateTime': '2026-11-30T09:00:00', 'timeZone': 'Asia/Seoul'}
    assert t['end']['dateTime'] == '2026-11-30T10:30:00'


@pytest.mark.parametrize('body,msg', [
    ({'title': ' ', 'start': '2026-11-30'}, '적어 주세요'),
    ({'title': 'a', 'start': ''}, '날짜'),
    ({'title': 'a', 'start': '2026-11-30', 'end': '2026-11-29'}, '끝 날짜'),
    ({'title': 'a', 'start': '2026-01-01', 'end': '2026-12-31'}, '92일'),
    ({'title': 'a', 'start': '2026-11-30', 'all_day': False, 'time': '10:00', 'time_end': '09:00'}, '끝 시간'),
    ({'title': 'a', 'start': '2026-11-30', 'all_day': False, 'time': '25:00', 'time_end': '26:00'}, '시간을 골라'),
    ({'title': 'a', 'owner': 'ZZ', 'start': '2026-11-30'}, '담당자'),
])
def test_parse_body_rejects(body, msg):
    with pytest.raises(sc.ScheduleError) as e:
        sc.parse_body(body, CODES)
    assert msg in str(e.value)


def test_create_in_my_calendar_inviting_shared(g):
    out = sc.create_event({'title': '강남', 'owner': 'JW', 'start': '2026-11-30'}, 'jw@itg-aircon.com',
                          ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    subject, op, cal, _, su = g.log[-1]
    assert (subject, op, cal, su) == ('jw@itg-aircon.com', 'insert', 'primary', 'none')
    body = g.store['new1']
    assert body['summary'] == 'JW 강남'
    assert [a['email'] for a in body['attendees']] == ['yg@itg-aircon.com', 'office@itg-aircon.com']
    assert out['can_edit'] and out['title'] == 'JW 강남' and g.audits[0][1] == 'GW_SCHEDULE_CREATE'


def test_create_needs_company_account(g):
    with pytest.raises(sc.ScheduleError) as e:
        sc.create_event({'title': '강남', 'start': '2026-11-30'}, 'me@gmail.com', ['me@gmail.com'], '', False,
                        factory=g.factory)
    assert e.value.status == 409 and not g.log


def test_edit_as_organizer_keeps_untouched_memo(g):
    g.store['evt001'] = shared(title='MW 세척', org='jw@itg-aircon.com', description='<b>열쇠</b> 경비실')
    sc.update_event('evt001', {'title': '세척 2대', 'owner': 'MW', 'start': '2026-11-02', 'desc': '열쇠 경비실'}, 'u0',
                    'mw@itg-aircon.com', ['mw@itg-aircon.com'], 'MW', False, factory=g.factory)
    # 권한은 일정공유(yg@ 이름)로 다시 읽고, 고치기는 만든 사람(jw@) 이름으로
    assert g.log[0][:3] == ('', 'get', 'yg@itg-aircon.com')
    assert g.log[-1][:3] == ('jw@itg-aircon.com', 'update', 'primary')
    assert g.store['evt001']['summary'] == 'MW 세척 2대'
    assert g.store['evt001']['description'] == '<b>열쇠</b> 경비실'                # 안 건드린 메모는 원문 그대로
    assert g.audits[-1][1] == 'GW_SCHEDULE_EDIT'


def test_edit_refuses_others_conflict_and_recurring(g):
    g.store['evt001'] = shared(title='JW 강남')
    body = {'title': '강남', 'start': '2026-11-02'}
    with pytest.raises(sc.ScheduleError) as e:
        sc.update_event('evt001', body, 'u0', 'th@itg-aircon.com', ['th@itg-aircon.com'], 'TH', False, factory=g.factory)
    assert e.value.status == 403
    with pytest.raises(sc.ScheduleError) as e:
        sc.update_event('evt001', body, 'old', 'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False, factory=g.factory)
    assert e.value.status == 409 and '바뀌었어요' in str(e.value)
    g.store['rec001'] = shared(eid='rec001', recurringEventId='base')
    with pytest.raises(sc.ScheduleError) as e:
        sc.delete_event('rec001', '', 'kiko@itg-aircon.com', [], '', True, factory=g.factory)
    assert '반복' in str(e.value)
    assert not [x for x in g.log if x[1] in ('update', 'delete')]


def test_admin_deletes_as_organizer(g):
    g.store['evt001'] = shared(title='TH 포천', org='th@itg-aircon.com')
    r = sc.delete_event('evt001', 'u0', 'kiko@itg-aircon.com', ['kiko@itg-aircon.com'], '', True, factory=g.factory)
    assert r['title'] == 'TH 포천' and 'evt001' not in g.store
    assert g.log[-1] == ('th@itg-aircon.com', 'delete', 'primary', 'evt001', 'none')
    assert g.audits[-1][1] == 'GW_SCHEDULE_DELETE'


def test_missing_event_and_bad_id(g):
    with pytest.raises(sc.ScheduleError) as e:
        sc.delete_event('gone1', '', 'kiko@itg-aircon.com', [], '', True, factory=g.factory)
    assert e.value.status == 404
    with pytest.raises(sc.ScheduleError):
        sc.delete_event('../x', '', 'kiko@itg-aircon.com', [], '', True, factory=g.factory)


def test_write_needs_calendar(monkeypatch, g):
    monkeypatch.delenv('GW_SHARED_CALENDAR_ID')
    with pytest.raises(sc.ScheduleError) as e:
        sc.create_event({'title': 'a', 'start': '2026-11-30'}, 'jw@itg-aircon.com', ['jw@itg-aircon.com'], 'JW', False,
                        factory=g.factory)
    assert e.value.status == 409


def test_field_session_cannot_write():
    from dashboard.blueprints.groupware import field_path_allowed
    assert not field_path_allowed('POST', '/api/schedule/events')
    assert not field_path_allowed('POST', '/api/schedule/events/e1/edit')
    assert not field_path_allowed('POST', '/api/schedule/events/e1/delete')


# ── 담당자 목록: 기술영업 재직자는 일정이 없어도(11-29) ─────────────────────
_REAL_TEAM_CODES = sc.team_codes


def _people(monkeypatch, rows):
    from dashboard.services import hr
    monkeypatch.setattr(hr, 'list_people', lambda include_resigned=False: rows)


def test_team_codes_sales_only(monkeypatch):
    _people(monkeypatch, [
        {'name': '박정우', 'department': '기술영업'},
        {'name': '빈승정', 'department': '기술영업'},
        {'name': '박용구', 'department': 'CEO · 기술영업'},  # 대표도 영업을 같이 함
        {'name': '박정우', 'department': 'CEO'},            # 겸하지 않으면 빠짐(아래 첫 줄과 이름이 같아 한 번만)
        {'name': '박민우', 'department': '경영지원'},       # 다른 부서
        {'name': '새직원', 'department': '기술영업'},       # 아직 이니셜 없음(로그인 전)
    ])
    assert _REAL_TEAM_CODES(dict(NAMES)) == ['JW', 'SJ', 'YG']
    names = dict(NAMES, KH='새직원')                        # 로그인해 이니셜이 생기면 저절로
    assert _REAL_TEAM_CODES(names) == ['JW', 'SJ', 'YG', 'KH']


def test_team_codes_hr_failure(monkeypatch):
    from dashboard.services import hr

    def boom(include_resigned=False):
        raise RuntimeError('db')
    monkeypatch.setattr(hr, 'list_people', boom)
    assert _REAL_TEAM_CODES(dict(NAMES)) == []


def test_range_view_lists_team_without_events(monkeypatch):
    monkeypatch.setattr(sc, 'team_codes', lambda names: ['JW', 'SJ', 'JSH'])
    sc.google_events(date(2026, 11, 2), date(2026, 11, 8), svc=FakeSvc([shared()]))
    for f in ('leave_items', 'holidays', 'sat_off'):
        monkeypatch.setattr(sc, f, lambda *a: [])
    r = sc.range_view(date(2026, 11, 2), date(2026, 11, 8), '박정우')
    got = {o['code']: o['count'] for o in r['owners']}
    assert got['SJ'] == 0 and got['JSH'] == 0 and got['JW'] >= 1
    assert r['owners'][0]['code'] == 'JW'                          # 나 먼저
    assert [o['code'] for o in r['owners']] == ['JW', 'SJ', 'JSH']      # 그다음 이름 가나다순(빈승정·조성헌)


def test_our_crew_for_member_buttons():
    names = [m['short'] for m in sc.our_crew()]
    assert names[:2] == ['종연', '태현'] and '학현' in names and all(m['full'] for m in sc.our_crew())


def test_conflict_ignores_time_only_change():
    ev = {'title': 'TH 남진열 인천', 'start': '2026-12-02', 'end': '2026-12-02', 'desc': '메모\n\n프로젝트 코드: R1', 'updated': 'T2'}
    sc._conflict(ev, 'T1', sc.content_sig(dict(ev, desc='메모')))      # 시각만 다름(내용 같음) → 통과
    with pytest.raises(sc.ScheduleError):
        sc._conflict(ev, 'T1', sc.content_sig(dict(ev, title='다른 제목')))
    with pytest.raises(sc.ScheduleError):
        sc._conflict(ev, 'T1')                                            # 표 없이 시각만 보면 예전처럼


def test_birthdays_month_day_only_and_leap_day(monkeypatch):
    from dashboard.services import hr
    monkeypatch.setattr(hr, 'birthdays_month_day', lambda: [('박용구', 12, 7), ('권태훈', 2, 29), ('황샛별', 1, 3)])
    got = sc.birthdays(date(2026, 11, 30), date(2027, 3, 7))
    assert got == [{'day': '2026-12-07', 'name': '박용구'}, {'day': '2027-01-03', 'name': '황샛별'},
                   {'day': '2027-02-28', 'name': '권태훈'}]                 # 평년 2월 29일생은 28일
    assert sc.birthdays(date(2028, 2, 1), date(2028, 2, 29)) == [{'day': '2028-02-29', 'name': '권태훈'}]


def test_active_staff_is_sales_and_ceo_only(monkeypatch):
    from dashboard.services import hr
    monkeypatch.setattr(sc, 'team_codes', _REAL_TEAM_CODES)              # 위 공통 설정이 [] 로 바꿔 둠
    monkeypatch.setattr(hr, 'list_people', lambda: [{'name': '박용구', 'department': 'CEO · 기술영업'},
                                                    {'name': '권태훈', 'department': '기술영업'},
                                                    {'name': '황샛별', 'department': '경영지원'}])
    out = sc.active_staff({'YG': '박용구', 'TH': '권태훈', 'SB': '황샛별', 'SH': '퇴사한사람'})
    assert [s['code'] for s in out] == ['TH', 'YG']                       # 이름 가나다순, 퇴사자·경영지원 빠짐
    monkeypatch.setattr(hr, 'list_people', lambda: (_ for _ in ()).throw(RuntimeError('db')))
    assert len(sc.active_staff({'YG': '박용구', 'SH': '퇴사한사람'})) == 2   # 인사카드 못 읽으면 전체


def test_with_crews_counts_our_team_and_leaders():
    evs = [{'title': 'JW 아이티(2) 강남 설치'}, {'title': 'MJ 노성현(0.5) : 안산 스탠드'},
           {'title': 'SH 아이티 태현+노성현 광명 마무리'}, {'title': 'MW 남진열(0.3) 광주'},
           {'title': '정건우 개인휴무'}, {'title': 'TH 우성덕트 용인 급기'}, {'title': '시험 일정'}]
    out, crews = sc.with_crews(evs)
    assert out[2]['crew'] == ['아이티', '노성현'] and out[5]['crew'] == ['우성덕트'] and out[6]['crew'] == []
    assert [c['name'] for c in crews] == ['아이티', '남진열', '노성현', '우성덕트', '정건우', '']   # 아이티 → 가나다 → 모름
    assert crews[0]['count'] == 2


# ── 빠르게(11-29): 받아 둔 것 먼저·동시에 받기·미리 받기 ─────────────────
def test_stale_ok_shows_saved_copy_and_refreshes_in_background(monkeypatch):
    svc = FakeSvc([ev(id='a')])
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0)
    queued = []
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: queued.append(months))
    monkeypatch.setattr(sc, '_reader', lambda: (_ for _ in ()).throw(AssertionError('기다리며 받으면 안 됨')))
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), now=1000.0 + 400, stale_ok=True)
    assert [e['id'] for e in r['events']] == ['a'] and not r['error']
    assert queued == [['2026-11']]


def test_stale_ok_does_not_reuse_partial_copy(monkeypatch):
    monkeypatch.setattr(sc, 'owner_names', lambda: {})            # 담당자 표를 못 읽고 받은 달
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=FakeSvc([ev(id='a')]), now=1000.0)
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
    fresh = FakeSvc([ev(id='b')])
    monkeypatch.setattr(sc, '_reader', lambda: fresh)
    r = sc.google_events(date(2026, 11, 1), date(2026, 11, 30), now=1000.0 + 400, stale_ok=True)
    assert [e['id'] for e in r['events']] == ['b']                 # 반쪽 자료는 기다려서라도 새로


def test_many_months_load_together_with_own_connection(monkeypatch):
    made = []

    def reader():
        s = FakeSvc([ev(id='x%d' % len(made), start={'date': '2026-11-03'}, end={'date': '2026-11-04'})])
        made.append(s)
        return s
    monkeypatch.setattr(sc, '_reader', reader)
    r = sc.google_events(date(2026, 10, 26), date(2026, 12, 6))     # 10·11·12월
    assert len(made) == 3 and not r['error']


def test_prefetch_asks_only_stale_neighbours(monkeypatch):
    queued = []
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: queued.append(months))
    sc._cache['2026-10'] = {'at': __import__('time').time(), 'events': []}
    sc.prefetch(date(2026, 10, 26), date(2026, 12, 6))
    assert queued == [['2026-09', '2027-01']]
    sc._cache['2026-09'] = sc._cache['2027-01'] = {'at': __import__('time').time(), 'events': []}
    queued.clear()
    sc.prefetch(date(2026, 10, 26), date(2026, 12, 6))
    assert queued == []


def test_sat_off_marks_full_day(monkeypatch):
    """관리자가 정한 전체 휴무 토요일은 막대에 '전체'로(11-29 부장님) — 자료에 full·note 를 싣는다."""
    from dashboard.services import sat_off as so
    monkeypatch.setattr(so, 'calendar_month', lambda y, m: [
        {'day': '2026-12-19', 'names': ['가나다'], 'status': so.CONFIRMED},
        {'day': '2026-12-26', 'names': ['가나다', '라마바', '사아자'], 'status': so.CONFIRMED}])
    monkeypatch.setattr(so, 'full_days', lambda month: {'2026-12-26': '연말'})
    out = sc.sat_off(date(2026, 12, 1), date(2026, 12, 31))
    assert out[0]['full'] is False and out[1] == {'day': '2026-12-26', 'names': ['가나다', '라마바', '사아자'],
                                                 'full': True, 'note': '연말'}
