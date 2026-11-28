"""그룹웨어 「일정」(2026-11-29) — 구글 캘린더 '일정공유' 읽기·캐시·실패 안내·휴가 표기·메뉴·현장 차단."""
from datetime import date
from unittest.mock import patch

import pytest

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

    def execute(self):
        self.calls += 1
        if self.fail:
            raise RuntimeError('403 forbidden')
        return {'items': self.items}


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    sc.clear_cache()
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', 'yg@itg-aircon.com')
    monkeypatch.setenv('GW_SCHEDULE_GUESTS', 'office@itg-aircon.com, yg@itg-aircon.com')
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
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


def test_alert_once_a_day():
    sc._alerted_on = None
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning') as warn:
        sc._alert('x')
        sc._alert('y')
    assert err.call_count == 1 and warn.call_count == 1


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
