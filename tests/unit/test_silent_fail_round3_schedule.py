"""11-29 조용한 실패 3차 점검 — 일정·캘린더·휴일 묶음 '고치면 좋은 것'.
구글·슬랙은 가짜, DB 는 tmp 만 쓴다(운영으로 아무것도 안 나감). 이름은 모두 가짜."""
import sys
from datetime import date
from unittest.mock import patch

import pytest

from dashboard.services import company_holidays as ch
from dashboard.services import gw_schedule as sc
from dashboard.services import leave as lv
from dashboard.services import leave_calendar as lc

TODAY = date(2026, 11, 25)
BOSS = ('boss@example.com', '경영가')


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(lv, '_db', lambda: d)
    monkeypatch.setattr(lv, '_table_ready', False)
    monkeypatch.delenv('LEAVE_APPROVER_IDS', raising=False)
    monkeypatch.setattr(ch, '_legal_failed', {})
    monkeypatch.setattr(ch, '_rows_failed', {'err': ''})
    monkeypatch.setattr(ch, '_alerted_at', {})
    ch.invalidate()
    yield d
    ch.invalidate()


def _forced(mock):
    return [c for c in mock.call_args_list if (c.kwargs.get('extra') or {}).get('force_alert')]


# ── 1. 공휴일 라이브러리 실패 ─────────────────────────────────────────
def test_legal_library_failure_alerts_and_blocks_leave(db, monkeypatch):
    monkeypatch.setattr(ch, '_legal_cache', {})
    monkeypatch.setitem(sys.modules, 'holidays', None)          # import holidays → ImportError
    with patch.object(ch.logger, 'error') as err, patch.object(ch.logger, 'warning'):
        assert ch.legal(2026) == {date(2026, 5, 1): '노동절'}
        ch.legal(2026)
        assert ch.problem([2026]) == ch.PROBLEM_MSG
    assert len(_forced(err)) == 1                               # 꼭 알림은 1시간에 한 번
    errs = lv.validate('김가짜', lv.ANNUAL, '', date(2026, 12, 28), date(2026, 12, 28))
    assert errs == {'start': ch.UNAVAILABLE_MSG}                # 공휴일 빠진 일수로 연차를 떼지 않음
    with pytest.raises(ValueError, match='셀 수 없어요'):
        ch.save('add', {'name': '연말 휴무', 'kind': ch.KIND_COMPANY, 'start': '2026-12-29'}, *BOSS,
                today=TODAY, notify=False)
    assert ch.rows(fresh=True) == []                            # 아무것도 저장 안 됨
    monkeypatch.delitem(sys.modules, 'holidays')                # 라이브러리가 돌아오면 풀림
    assert ch.problem([2026]) == '' and date(2026, 12, 25) in ch.legal(2026)


# ── 2. 회사 쉬는 날 첫 읽기 실패 ──────────────────────────────────────
def test_first_rows_failure_is_not_empty(db, monkeypatch):
    real = ch._load_rows

    def boom():
        raise RuntimeError('db locked')
    monkeypatch.setattr(ch, '_load_rows', boom)
    with patch.object(ch.logger, 'error') as err, patch.object(ch.logger, 'warning'):
        assert ch.rows() == []
        assert ch.problem() == ch.PROBLEM_MSG
        assert ch.year_list(2026)['problem'] == ch.PROBLEM_MSG
    assert len(_forced(err)) == 1
    monkeypatch.setattr(ch, '_load_rows', real)
    assert ch.problem() == ''                                   # 다시 읽히면 표시가 풀림
    # 받아 둔 값이 있으면 그 값으로(실패 표시 아님)
    monkeypatch.setattr(ch, '_load_rows', boom)
    with patch.object(ch.logger, 'warning') as warn:
        assert ch.rows(fresh=True) == [] and ch.problem() == ''
    assert warn.called


# ── 11. 다시 센 뒤 DM 못 보낸 사람 이름 ────────────────────────────────
def test_notify_returns_failed_names(monkeypatch):
    from dashboard.blueprints import slack_leave

    class C:
        def conversations_open(self, users):
            if users == 'UBAD':
                raise RuntimeError('channel_not_found')
            return {'channel': {'id': 'D1'}}

        def chat_postMessage(self, **k):
            return {'ok': True}
    monkeypatch.setattr(slack_leave, '_client', lambda: C())
    aff = [dict(id=1, name='김가짜', slack_id='UOK', period='12/29', type_label='연차', old_days=3, new_days=2,
                delta=-1, deducts=True),
           dict(id=2, name='이가짜', slack_id='UBAD', period='12/29', type_label='연차', old_days=1, new_days=0,
                delta=-1, deducts=True),
           dict(id=3, name='박가짜', slack_id='', period='12/29', type_label='연차', old_days=1, new_days=0,
                delta=-1, deducts=True)]
    with patch.object(ch.logger, 'warning'):
        sent, failed = ch._notify(aff, '연말 휴무', 'add')
    assert sent == 1 and failed == ['박가짜', '이가짜']


# ── 3. 일정 읽기 실패 알림은 꼭 알림 ──────────────────────────────────
def test_schedule_read_alert_is_forced(monkeypatch):
    """권한 오류는 첫 번째에 바로 꼭 알림(1시간에 한 번) — 문구에 'timeout' 이 섞여도(11-30 점검)."""
    monkeypatch.setattr(sc, '_auth_alerted_at', 0.0)
    monkeypatch.setattr(sc, '_fail_streak', 0)
    e = RuntimeError('invalid_grant: timeout')
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning') as warn:
        sc._read_failed('구글 캘린더 읽기 실패: timeout', e)
        sc._read_failed('구글 캘린더 읽기 실패: timeout', e)
    assert len(_forced(err)) == 1 and warn.call_count == 1


# ── 5·6. 못 받은 달 / 담당자 표 실패는 짧게만 ─────────────────────────
class FakeSvc:
    """달마다 list 를 부른다. fail_months 에 든 달(timeMin 앞 7자)은 실패."""

    def __init__(self, fail_months=()):
        self.fail_months, self.calls = set(fail_months), 0

    def events(self):
        return self

    def list(self, **kw):
        self.kw = kw
        return self

    def execute(self, num_retries=0):
        self.calls += 1
        if self.kw['timeMin'][:7] in self.fail_months:
            raise RuntimeError('503 backend error')
        return {'items': [{'id': 'e' + self.kw['timeMin'][:7], 'summary': 'JW 현장', 'status': 'confirmed',
                           'start': {'date': self.kw['timeMin'][:10]}, 'end': {'date': self.kw['timeMin'][:8] + '02'},
                           'organizer': {'email': 'jw@itg-aircon.com'}}]}


@pytest.fixture
def sched(monkeypatch):
    sc.clear_cache()
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', 'yg@itg-aircon.com')
    monkeypatch.setattr(sc, 'owner_names', lambda: {'JW': '박정우'})
    monkeypatch.setattr(sc, '_last_write', 0.0)
    monkeypatch.setattr(sc, '_failed', {})
    monkeypatch.setattr(sc, '_fail_streak', 0)
    monkeypatch.setattr(sc, '_streak_alerted', False)
    yield
    sc.clear_cache()


def test_missing_month_is_named_not_shown_as_saved(sched):
    sc.google_events(date(2026, 10, 1), date(2026, 10, 31), svc=FakeSvc(), now=1000.0)      # 10월만 받아 둠
    with patch.object(sc.logger, 'error'), patch.object(sc.logger, 'warning'):
        r = sc.google_events(date(2026, 10, 26), date(2026, 11, 8), svc=FakeSvc(fail_months={'2026-11'}), now=1400.0)
    assert r['stale'] is True and r['missing'] == ['2026-11']
    assert '11월 일정은 받지 못해' in r['error']
    with patch.object(sc.logger, 'error'), patch.object(sc.logger, 'warning'), \
            patch.object(sc, 'google_events', return_value=r):
        t = sc.today_view('박정우', today=date(2026, 11, 2))
    assert t['stale'] is False and '읽지 못했어요' in t['error']   # 오늘이 든 달을 못 받음 → '0건' 아님


def test_partial_cache_when_owner_table_failed(sched, monkeypatch):
    monkeypatch.setattr(sc, 'owner_names', lambda: {})            # 담당자 표 못 읽음
    svc = FakeSvc()
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0)
    assert sc._cache['2026-11']['partial'] is True
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=1000.0 + sc.FORCE_MIN_SEC + 1)
    assert svc.calls == 2                                         # 5분 기다리지 않고 다시 받음
    monkeypatch.setattr(sc, 'owner_names', lambda: {'JW': '박정우'})
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=2000.0)
    assert svc.calls == 3 and sc._cache['2026-11']['partial'] is False
    sc.google_events(date(2026, 11, 1), date(2026, 11, 30), svc=svc, now=2000.0 + sc.FORCE_MIN_SEC + 1)
    assert svc.calls == 3                                         # 제대로 받은 달은 5분 그대로


# ── 7. 감사 기록 실패는 ERROR ─────────────────────────────────────────
def test_audit_failure_is_error(monkeypatch):
    import dashboard.utils.user_database as udb

    def boom():
        raise RuntimeError('audit db')
    monkeypatch.setattr(udb, 'get_audit_repository', boom)
    with patch.object(sc.logger, 'error') as err, patch.object(sc.logger, 'warning') as warn:
        sc._audit('kiko@example.com', 'GW_SCHEDULE_EDIT', {'title': 'JW 현장'}, None)
    assert err.called and not warn.called


# ── 8. 일정 화면도 쉬는 날 실패를 알림 ────────────────────────────────
def test_holidays_note(monkeypatch):
    monkeypatch.setattr(ch, 'problem', lambda years=(): ch.PROBLEM_MSG)
    assert sc.holidays_note(date(2026, 11, 1), date(2026, 11, 30)) == ch.PROBLEM_MSG
    monkeypatch.setattr(ch, 'problem', lambda years=(): '')
    assert sc.holidays_note(date(2026, 11, 1), date(2026, 11, 30)) == ''


# ── 4. 휴가 캘린더: 읽기·쓰기 실패 알림은 따로 ─────────────────────────
class _Req:
    def __init__(self, fn):
        self.fn = fn

    def execute(self):
        return self.fn()


class _FailWrites:
    def events(self):
        return self

    def insert(self, calendarId, body):
        def run():
            raise RuntimeError('500 backend')
        return _Req(run)


def test_leave_calendar_write_alert_not_eaten_by_read_alert(monkeypatch):
    monkeypatch.setattr(lc, 'calendar_id', lambda: 'cal-test')
    monkeypatch.setattr(lc.time, 'sleep', lambda s: None)
    monkeypatch.setattr(lc, '_alerted_on', None)
    monkeypatch.setattr(lc, '_write_alerted_on', None)
    want = {'leave:1': lc._event('🌴 [김가짜] 연차', date(2026, 12, 1), date(2026, 12, 1))}
    monkeypatch.setattr(lc, 'desired', lambda today=None: want)
    reads = {'n': 0}

    def existing(svc, cal, ws, we):
        reads['n'] += 1
        if reads['n'] == 1:
            raise RuntimeError('read timeout')
        return {}, {}
    monkeypatch.setattr(lc, '_existing', existing)
    with patch.object(lc.logger, 'error') as err, patch.object(lc.logger, 'warning'), patch.object(lc.logger, 'info'):
        assert 'error' in lc.sync(TODAY, svc=_FailWrites())         # 읽기 실패 → 알림
        r = lc.sync(TODAY, svc=_FailWrites())                       # 같은 날 쓰기 실패 → 이것도 알림
        lc.sync(TODAY, svc=_FailWrites())                           # 쓰기 실패 두 번째 → 경고만
    assert r['errors']
    assert len(_forced(err)) == 2
