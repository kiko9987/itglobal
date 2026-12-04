"""방금 저장한 일정을 바로 보이기(12-02 부장님 R4345-SJ — 공사 등록 자동 일정이 새로 고침을 여러 번 해야 보였음).
일정공유 사본은 30초~1분 늦게 바뀌고 화면은 받아 둔 달을 먼저 보여 줌 → 저장 뒤 RECENT_WRITE_SEC 안에 받은 자료에 덧씌움.
구글은 가짜, 이름은 모두 가짜."""
import time
from datetime import date

import pytest

from dashboard.services import gw_schedule as sc

NAMES = {'JW': '김가짜', 'SJ': '이가짜', 'YG': '박가짜'}
CAL = 'yg@itg-aircon.com'
NOV = (date(2026, 11, 1), date(2026, 11, 30))


@pytest.fixture(autouse=True)
def _clean(monkeypatch):
    sc._cache.clear()
    monkeypatch.setattr(sc, '_refresh_async', lambda cal, months: None)
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', CAL)
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
    monkeypatch.setattr(sc, '_failed', {})
    yield
    sc._cache.clear()


def gev(eid='e1', title='JW 현장', day='2026-11-02', org='jw@itg-aircon.com'):
    return {'id': eid, 'summary': title, 'status': 'confirmed', 'start': {'date': day}, 'end': {'date': day},
            'organizer': {'email': org}, 'creator': {'email': org}, 'updated': 'u0'}


def norm(raw):
    return sc.normalize(raw, set(NAMES) | {'YG'}, NAMES)


class ListSvc:
    def __init__(self, items):
        self.items = items

    def events(self):
        return self

    def list(self, **kw):
        return self

    def execute(self, num_retries=0):
        return {'items': list(self.items)}


def load(items, at):
    sc.google_events(*NOV, svc=ListSvc(items), now=at)


def ids(r):
    return [e['id'] for e in r['events']]


def test_new_event_shows_before_shared_copy_arrives():
    load([gev()], time.time() - 60)                                   # 1분 전에 받아 둔 달
    sc.clear_cache()
    sc.remember('new1', norm(gev('new1', 'SJ 남가짜 화성 설치', '2026-11-05', 'sj@itg-aircon.com')))
    r = sc.google_events(*NOV, stale_ok=True)                         # 화면 — 받아 둔 달(새 일정 없음)을 바로 씀
    assert ids(r) == ['e1', 'new1'] and r['events'][1]['owner'] == 'SJ'
    # 일정공유에 들어온 뒤 받은 자료에도 두 번 나오지 않음
    load([gev(), gev('new1', 'SJ 남가짜 화성 설치', '2026-11-05', 'sj@itg-aircon.com')], time.time())
    assert ids(sc.google_events(*NOV, stale_ok=True)) == ['e1', 'new1']


def test_google_wins_for_months_read_well_after_the_write():
    sc.remember('new1', norm(gev('new1', 'SJ 설치', '2026-11-05', 'sj@itg-aircon.com')))
    sc._recent['new1']['at'] -= sc.RECENT_WRITE_SEC + 10              # 3분 넘게 지난 저장
    load([gev()], time.time())                                        # 그 뒤 받은 달엔 없음(사람이 구글에서 지움 등)
    assert ids(sc.google_events(*NOV)) == ['e1']


def test_edit_and_move_and_delete_overlay():
    load([gev(), gev('e2', 'JW 다른 현장', '2026-11-10')], time.time() - 30)
    sc.remember('e1', norm(gev('e1', 'JW 현장 (고침)', '2026-11-03')))
    sc.remember('e2', None)                                           # 지움
    r = sc.google_events(*NOV, stale_ok=True)
    assert ids(r) == ['e1'] and r['events'][0]['title'] == 'JW 현장 (고침)' and r['events'][0]['start'] == '2026-11-03'
    sc.remember('e1', norm(gev('e1', 'JW 현장', '2026-12-03')))      # 다음 달로 옮김 — 11월에서 빠짐
    assert ids(sc.google_events(*NOV, stale_ok=True)) == []


def test_overlay_respects_range():
    load([gev()], time.time() - 30)
    sc.remember('x', norm(gev('x', 'SJ 설치', '2026-12-05', 'sj@itg-aircon.com')))
    assert ids(sc.google_events(*NOV, stale_ok=True)) == ['e1']


def test_write_ver_and_just_made():
    v = sc.write_ver()
    sc.clear_cache()
    assert sc.write_ver() == v + 1
    sc.remember('a', norm(gev('a')), made=True)
    assert sc.write_ver() == v + 2                                   # 기억도 ver 를 올림(clear_cache 앞에 부름)
    sc.remember('b', None)
    sc.remember('c', norm(gev('c')))                                 # 고친 일정은 '방금 만듦' 아님
    assert sc.just_made('a') and not sc.just_made('b') and not sc.just_made('c') and not sc.just_made('zzz')


def test_unknown_result_is_not_remembered_as_deleted():
    load([gev()], time.time() - 30)
    sc.remember('e1', {})                                            # 저장 결과를 못 읽음 — '지움'으로 적지 않음
    sc.remember('e1', dict(norm(gev('zz')), id='zz'))                # id 가 다름
    assert 'e1' not in sc._recent and ids(sc.google_events(*NOV, stale_ok=True)) == ['e1']


def test_moved_across_months_uses_both_months():
    t = time.time()
    sc.google_events(date(2026, 11, 1), date(2026, 12, 31), svc=ListSvc([gev()]), now=t - 30)   # 두 달 받아 둠
    sc._cache['2026-12']['at'] = t + sc.RECENT_WRITE_SEC + 5         # 12월만 저장 한참 뒤에 다시 받음(가짜)
    sc.remember('e1', norm(gev('e1', 'JW 현장', '2026-12-03')))       # 11월 → 12월로 옮김
    sc._recent['e1']['at'] = t
    r = sc.google_events(date(2026, 11, 1), date(2026, 12, 31), stale_ok=True, now=t + 1)
    assert [(e['id'], e['start']) for e in r['events']] == [('e1', '2026-12-03')]


def test_old_entries_pruned():
    sc.remember('old', norm(gev('old')))
    sc._recent['old']['at'] -= sc.RECENT_KEEP_SEC + 1
    sc.remember('new', norm(gev('new')))
    assert 'old' not in sc._recent and 'new' in sc._recent


def test_edit_of_just_made_event_is_not_treated_as_gone(monkeypatch):
    """방금 만든 일정을 일정공유에서 못 찾으면(사본이 아직) '없음'으로 보고 공사 연결을 지우지 않는다."""
    sc.remember('newev1', norm(gev('newev1', 'SJ 설치', '2026-11-05', 'sj@itg-aircon.com')), made=True)

    def boom(fn, what):
        raise sc.ScheduleError('구글에서 이 일정을 찾지 못했어요.', 404)
    monkeypatch.setattr(sc, '_google', boom)
    gone = []
    monkeypatch.setattr(sc, '_forget_gone', lambda eid: gone.append(eid))
    monkeypatch.setattr(sc, '_need_on', lambda: None)
    with pytest.raises(sc.ScheduleError) as ei:
        sc.delete_event('newev1', '', 'kiko@itg-aircon.com', ['kiko@itg-aircon.com'], 'YG', True,
                        factory=lambda who: None)
    assert ei.value.status == 409 and '1분쯤 뒤' in str(ei.value) and gone == []


def test_auto_calendar_get_does_not_call_just_made_event_gone(monkeypatch):
    """자동 일정 쪽 읽기(_get)도 방금 만든 일정이 아직 없으면 None('지워짐') 대신 알림 — 연결을 지우고 다시 만들지 않게."""
    from dashboard.services import auto_calendar as ac
    sc.remember('madeev1', norm(gev('madeev1', 'SJ 설치', '2026-11-05', 'sj@itg-aircon.com')), made=True)

    class G:
        def events(self):
            return self

        def get(self, **kw):
            return self

        def execute(self, num_retries=0):
            e = RuntimeError('nf')
            e.resp = type('R', (), {'status': 404})()
            raise e
    class Owner(G):
        def execute(self, num_retries=0):
            return {'id': 'madeev1', 'status': 'confirmed'}
    monkeypatch.setattr(ac, '_retry', lambda fn, what: fn())
    # 일정공유엔 아직 없고 만든 사람 캘린더엔 있음 = 사본이 늦는 것 → 알림
    with pytest.raises(LookupError):
        ac._get('madeev1', factory=lambda who: Owner() if who == 'sj@itg-aircon.com' else G())
    # 만든 사람 캘린더에도 없음 = 그사이 사람이 지움 → 예전처럼 '지워짐'
    assert ac._get('madeev1', factory=lambda who: G()) is None
    assert ac._get('oldev99', factory=lambda who: G()) is None


def test_event_projects_links_first_then_matches(monkeypatch, tmp_path):
    """일정 → 공사 코드(12-04 A안) — 연결 표 먼저, 없으면 짐작 아닌 점검 짝, 못 읽으면 빈 표."""
    import sqlite3
    from contextlib import contextmanager
    from dashboard.services import auto_calendar as ac
    from dashboard.services import project_checks as pc
    db = str(tmp_path / 'u.db')
    with sqlite3.connect(db) as c:
        c.execute("CREATE TABLE schedule_links (event_id TEXT, code TEXT, state TEXT)")
        c.execute("CREATE TABLE schedule_matches (event_id TEXT, code TEXT, guess INTEGER)")
        c.execute("INSERT INTO schedule_links VALUES ('e1','G1-YG','live'), ('e9','G9-JW','gone')")
        c.executemany("INSERT INTO schedule_matches VALUES (?,?,?)",
                      [('e1', 'G2-MJ', 0), ('e2', 'G3-YG', 0), ('e2', 'G4-JW', 0), ('e3', 'G5-YG', 1), ('e9', 'G9-JW', 0)])

    @contextmanager
    def conn():
        with sqlite3.connect(db) as c:
            yield c
    monkeypatch.setattr(ac, '_conn', conn)
    monkeypatch.setattr(pc, '_conn', conn)
    assert sc.event_projects(['e1', 'e2', 'e3', 'e9', '']) == {'e1': ['G1-YG'], 'e2': ['G3-YG', 'G4-JW'], 'e9': ['G9-JW']}

    def boom():
        raise RuntimeError('db')
    monkeypatch.setattr(ac, '_conn', boom)
    assert sc.event_projects(['e1']) == {}
