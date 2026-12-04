"""공사 → 캘린더 자동 일정(A안, 2026-11-29) — 제목·만들기·이어받기·애매하면 묻기·옮기기·지우기·되돌리기·작업량."""
import json

import pytest

from dashboard.services import auto_calendar as ac
from dashboard.services import gw_schedule as sc

NAMES = {'MW': '박민우', 'YG': '박용구', 'JW': '박정우', 'TH': '김태현'}
_REAL_FIND = ac.find_manual


class FakeGoogle:
    """일정공유 캘린더 흉내 — 만든 사람 계정·일정공유 계정 모두 같은 일정 모음을 본다."""

    def __init__(self):
        self.store, self.n, self.calls = {}, 0, []

    def __call__(self, subject=''):
        self.subject = subject
        return self

    def _ev(self, body, eid=None):
        self.n += 1
        eid = eid or f'ev{self.n:05d}'
        raw = {'id': eid, 'summary': body['summary'], 'start': body['start'], 'end': body['end'],
               'description': body.get('description', ''), 'updated': f'u{self.n}',
               'organizer': {'email': self.subject or 'mw@itg-aircon.com'}, 'creator': {'email': self.subject or 'mw@itg-aircon.com'}}
        self.store[eid] = raw
        return raw

    def events(self):
        return self

    def insert(self, calendarId, body, sendUpdates):
        assert sendUpdates == 'none'
        self.calls.append(('insert', body['summary']))

        def go():
            if body.get('id') in self.store:                     # 구글 — 같은 id 는 409
                err = RuntimeError('409 duplicate')
                err.resp = type('R', (), {'status': 409})()
                raise err
            return self._ev(body, body.get('id'))
        self._pending = go
        return self

    def get(self, calendarId, eventId):
        def go():
            if eventId not in self.store:
                err = RuntimeError('404')
                err.resp = type('R', (), {'status': 404})()
                raise err
            return self.store[eventId]
        self._pending = go
        return self

    def patch(self, calendarId, eventId, body, sendUpdates):
        def go():
            raw = self.store[eventId]
            raw.update(body)
            self.n += 1
            raw['updated'] = f'u{self.n}'
            self.calls.append(('patch', eventId, body))
            return raw
        self._pending = go
        return self

    def delete(self, calendarId, eventId, sendUpdates):
        def go():
            self.calls.append(('delete', eventId))
            self.store.pop(eventId)
        self._pending = go
        return self

    def execute(self):
        return self._pending()


@pytest.fixture
def g(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(ac, '_db', lambda: d)
    monkeypatch.setattr(ac, '_table_ready', False)
    monkeypatch.setattr(ac, 'RETRIES', ())
    monkeypatch.setenv('GW_SHARED_CALENDAR_ID', 'yg@itg-aircon.com')
    monkeypatch.setenv('GW_SCHEDULE_GUESTS', 'office@itg-aircon.com')
    monkeypatch.setenv('GW_AUTO_CALENDAR', '1')
    monkeypatch.setattr(sc, 'owner_names', lambda: dict(NAMES))
    monkeypatch.setattr(ac, 'owner_email', lambda ini: {'MW': 'mw@itg-aircon.com', 'YG': 'yg@itg-aircon.com'}.get(ini, ''))
    fake = FakeGoogle()
    monkeypatch.setattr(ac, '_factory', lambda: fake)
    monkeypatch.setattr(ac, '_audit', lambda *a, **k: None)
    monkeypatch.setattr(ac, 'find_manual', lambda rec, events=None, records=None, with_maybe=False: ([], []) if with_maybe else [])
    sc.clear_cache()
    return fake


def rec(code='G4178-MW', start='2026-12-03', end='', crew='이경택', addr='용인 기흥구 예현로 41',
        what='LG 천장형 냉난방기 40평 2대 설치 공사 건', spec=''):
    return {'프로젝트 코드': code, '공사 시작': start, '공사 종료': end, '시공자': crew, '현장 주소': addr,
            '공사 내용': what, '수금 관련 특이사항': spec}


# ── 제목 ──
def test_title_parts():
    assert ac.crew_title('김태현, 남상흔') == '아이티(2) 태현,상흔'
    assert ac.crew_title('김준연, YM+MW') == '아이티(1) 준연'
    assert ac.crew_title('아이티') == '아이티' and ac.crew_title('-') == '' and ac.crew_title('이경택') == '이경택'
    assert ac.crew_title('최태식, 아이티') == '최태식 아이티'
    assert ac.region('용인 기흥구 예현로 41') == '용인' and ac.region('강남구 도산대로 1') == '강남'
    assert ac.region('서울 송파구 법원로 128') == '송파' and ac.region('인천 부평구 부영로 1') == '인천'
    assert ac.work_text('LG 천장형 냉난방기 40평 2대 설치 공사 건') == 'LG 천장형 40평 2대 설치'
    assert ac.build_title('MW', '이경택', 'day', '용인 기흥구 예현로 41', 'LG 천장형 냉난방기 40평 2대 설치 공사 건') == \
        'MW 이경택(1일) 용인 LG 천장형 40평 2대 설치'           # 작업량은 시공팀에 붙여 씀(11-30)


def test_workload_swaps_only_its_part():
    assert ac.with_workload('MW 이경택 (1일) 용인 천장형', 'half') == 'MW 이경택 (0.5) 용인 천장형'
    assert ac.with_workload('MW 이경택 (0.5) 용인 천장형', '') == 'MW 이경택 용인 천장형'
    assert ac.with_workload('MW 이경택 용인 천장형', 'day') == 'MW 이경택(1일) 용인 천장형'


def test_sweep_gone_marks_deleted_events(monkeypatch):
    import sqlite3
    db = sqlite3.connect(':memory:')
    db.execute("CREATE TABLE schedule_links (event_id TEXT, code TEXT, state TEXT)")
    db.executemany("INSERT INTO schedule_links VALUES (?,?,?)", [('a', 'G1-TH', 'live'), ('b', 'G2-TH', 'live'), ('c', 'G3-TH', 'gone')])
    class C:
        def __enter__(self): return db
        def __exit__(self, *a): return False
    monkeypatch.setattr(ac, '_conn', lambda: C())
    monkeypatch.setattr(ac, '_get', lambda eid, f=None: None if eid == 'b' else {'id': eid})
    gone = []
    monkeypatch.setattr(ac, '_update_link', lambda eid, **kw: gone.append((eid, kw['state'])))
    assert ac.sweep_gone() == 1 and gone == [('b', 'gone')]
    assert ac.live_link_map() == {'a': 'G1-TH', 'b': 'G2-TH'}


def test_sweep_gone_holds_when_too_many_vanish(monkeypatch):
    # 11-30 점검 — 캘린더 접근 404 도 '없음'으로 읽혀 연결이 전부 '지워짐'이 될 수 있음 → 한꺼번에 많으면 반영 안 함
    import sqlite3
    db = sqlite3.connect(':memory:')
    db.execute("CREATE TABLE schedule_links (event_id TEXT, code TEXT, state TEXT)")
    db.executemany("INSERT INTO schedule_links VALUES (?,?,?)", [(f'e{i}', 'G1-TH', 'live') for i in range(10)])
    class C:
        def __enter__(self): return db
        def __exit__(self, *a): return False
    monkeypatch.setattr(ac, '_conn', lambda: C())
    monkeypatch.setattr(ac, '_get', lambda eid, f=None: None)
    gone = []
    monkeypatch.setattr(ac, '_update_link', lambda eid, **kw: gone.append(eid))
    assert ac.sweep_gone() == 0 and gone == []


def test_memo_block_goes_to_google_only():
    rec = {'프로젝트 코드': 'R1-TH', '공사 내용': '천장형', '발주처 담당자': '대표님', '발주처 연락처': '010-0000-0000'}
    d = ac.with_memo('주차는 지하 2층', rec)
    assert d.startswith('주차는 지하 2층\n\n프로젝트 코드: R1-TH') and ac.strip_memo(d) == '주차는 지하 2층'
    assert ac.with_memo(d, dict(rec, **{'발주처 연락처': '010-1111-1111'})).count('프로젝트 코드') == 1   # 다시 붙여도 한 번
    a = ac.with_memo('', rec, auto=True)
    assert a.endswith(ac.AUTO_FOOT) and ac.strip_memo(a) == ''
    assert ac.event_details(rec)[1] == a


def test_staff_link_and_unlink(monkeypatch):
    rows = {}
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: rows.get(eid))
    monkeypatch.setattr(ac, '_save_link', lambda code, ev, origin, wl, subj: rows.__setitem__(
        ev['id'], {'code': code, 'origin': origin, 'state': 'live', 'written_title': ev['title'],
                   'written_start': ev['start'], 'written_end': ev['end']}))
    monkeypatch.setattr(ac, '_update_link', lambda eid, **kw: rows[eid].update(kw))
    monkeypatch.setattr(ac, '_clear_fail', lambda code: None)
    monkeypatch.setattr(ac, '_audit', lambda *a, **k: None)
    ev = {'id': 'e1', 'title': 'TH 남진열 인천 선배관', 'start': '2026-12-02', 'end': '2026-12-02', 'updated': ''}
    assert ac.staff_link('R4322-TH', ev, 'kiko') is True
    assert rows['e1']['origin'] == 'staff'
    assert ac.staff_link('R4322-TH', ev, 'kiko') is False                 # 같은 공사면 그대로
    assert ac.staff_unlink('e1', 'kiko') is True and rows['e1']['state'] == 'unlinked'
    assert ac.staff_unlink('e1', 'kiko') is False
    rows['e2'] = {'code': 'G1-TH', 'origin': 'auto', 'state': 'live', 'written_title': '', 'written_start': '', 'written_end': ''}
    with pytest.raises(ValueError):
        ac.staff_link('R4322-TH', dict(ev, id='e2'), 'kiko')              # 자동 일정은 다른 공사로 못 옮김
    with pytest.raises(ValueError):
        ac.staff_unlink('e2', 'kiko')


def test_find_projects_code_first_then_recent():
    from dashboard.blueprints.gw_schedule import find_projects
    recs = [{'프로젝트 코드': 'G4100-TH', '현장 주소': '인천 미추홀구 독정이로 1', '공사 시작': '2026-10-01'},
            {'프로젝트 코드': 'R4322-TH', '현장 주소': '인천 미추홀구 독정이로 82', '공사 시작': '2026-12-02'},
            {'프로젝트 코드': 'R4320-YM', '현장 주소': '서울 강남구', '공사 시작': ''},
            {'프로젝트 코드': 'G4300-SJ', '현장 주소': '수원', '공사 내용': 'R432 교체'}]
    assert [r['프로젝트 코드'] for r in find_projects(recs, '독정이로')] == ['R4322-TH', 'G4100-TH']
    assert [r['프로젝트 코드'] for r in find_projects(recs, 'r432')] == ['R4322-TH', 'R4320-YM', 'G4300-SJ']
    assert find_projects(recs, '없는곳') == []


def test_event_details_like_old_calendar():
    place, desc = ac.event_details({'프로젝트 코드': 'G4178-MW', '현장 주소': '용인 기흥구 예현로 41', '공사 내용': 'LG 천장형 2대',
                                    '발주처 담당자': '홍길동', '발주처 연락처': '010-0000-0000'})
    assert place == '용인 기흥구 예현로 41'
    assert desc.splitlines()[:4] == ['프로젝트 코드: G4178-MW', '공사 내용: LG 천장형 2대', '고객명: 홍길동', '연락처: 010-0000-0000']
    assert '고객명: -' in ac.event_details({'프로젝트 코드': 'X', '발주처 담당자': '-'})[1]


def test_workload_values_and_title_forms():
    # 실제 일정공유 제목 모양(11-30 1년치) — 0.3·0.7·(0.5일)·(오전0.5)·괄호 없는 0.3·0.4일
    assert ac.wl_norm('0.3') == '0.3' and ac.wl_norm('half') == '0.5' and ac.wl_norm('day') == 'day'
    assert ac.wl_norm('1.5') is None and ac.wl_norm('0.0') is None and ac.wl_norm('week') is None
    assert ac.build_title('JSH', '노성현', '0.3', '용산구 한강대로 1', '벽걸이 1대 설치') == 'JSH 노성현(0.3) 용산 벽걸이 1대 설치'
    assert ac.build_title('TH', '김태현,김종연', '0.5', '인천 미추홀구', '천장형 설치') == 'TH 아이티(2)(0.5) 태현,종연 인천 천장형 설치'
    memo = ac.event_memo({'프로젝트 코드': 'R1-TH', '공사 내용': '천장형', '발주처 담당자': '-'})
    assert memo.splitlines() == ['프로젝트 코드: R1-TH', '공사 내용: 천장형', '고객명: -', '연락처: -']
    assert ac.with_workload('JSH 노성현(0.3) : 용산 벽1설치 공사', '0.7') == 'JSH 노성현(0.7) : 용산 벽1설치 공사'
    assert ac.with_workload('HS 아이티(0.5일) 하남 천1', '0.3') == 'HS 아이티(0.3일) 하남 천1'
    assert ac.with_workload('SH 남진열 (오전0.5)마곡 스탠드', '0.3') == 'SH 남진열 (오전0.3)마곡 스탠드'
    assert ac.with_workload('YM 아이티2 0.3 (종연+승우) 효도로', '0.5') == 'YM 아이티2 0.5 (종연+승우) 효도로'
    assert ac.with_workload('SH 아이티 2 (준연+정일) 0.4일 : 용산', '0.6') == 'SH 아이티 2 (준연+정일) 0.6일 : 용산'
    assert ac.with_workload('HS 아이티(0.5일) 하남 천1', 'day') == 'HS 아이티(1일) 하남 천1'
    assert ac.with_workload('YM 아이티2 0.3 (종연+승우) 효도로', '') == 'YM 아이티2 (종연+승우) 효도로'
    # 인원 (2)·범위 0.5~6 은 작업량이 아님 → 작업량이 없던 제목은 시공팀 바로 뒤에(11-30 부장님), 시공팀이 없으면 끝에
    assert ac.with_workload('JW 아이티(2) 영등포 앵글', '0.5') == 'JW 아이티(2)(0.5) 영등포 앵글'
    assert ac.with_workload('노성현 (0.5~6): 여의도 이동설치', '0.3') == '노성현(0.3) (0.5~6): 여의도 이동설치'
    assert ac.with_workload('TH 아이티(2)(종연+준연) 영등포', 'day') == 'TH 아이티(2)(종연+준연)(1일) 영등포'
    assert ac.with_workload('TH 우성덕트 용인 급기', '0.7') == 'TH 우성덕트(0.7) 용인 급기'
    assert ac.with_workload('YG 아이티글로벌 결재일', '0.5') == 'YG 아이티글로벌 결재일 (0.5)'     # 회사 이름은 시공팀 아님
    assert ac.with_workload('고척동 모델하우스 결재일', '0.5') == '고척동 모델하우스 결재일 (0.5)'
    assert ac.parse_workload('SH 남진열 (오후 0.2) 마곡') == '0.2'
    assert ac.parse_workload('아이티 2 0.7일(학현+준연) 용인') == '0.7'
    assert ac.parse_workload('SJ 아이티(2)(태현+상흔)(1일) 가산') == 'day'
    assert ac.parse_workload('JW 아이티(6) 인천') == '' and ac.parse_workload('드레인 수정(0.05일)') == ''


def test_workload_keeps_half_day_mark():
    """오전·오후(12-04) — 작업량을 없애도 오전·오후는 남고, '(오후)'에 작업량을 넣으면 한 괄호로."""
    assert ac.with_workload('SH 남진열 (오전0.5)마곡 스탠드', '') == 'SH 남진열 (오전)마곡 스탠드'
    assert ac.with_workload('JW 남진열(오후) 마포 삼성', '0.5') == 'JW 남진열(오후0.5) 마포 삼성'
    assert ac.with_workload('JW 남진열(오후) 마포 삼성', '') == 'JW 남진열(오후) 마포 삼성'
    assert ac.with_workload('JW 남진열(오후) 마포 삼성', 'day') == 'JW 남진열(오후)(1일) 마포 삼성'
    assert ac.with_workload('JW 아이티(오후2) 종연,상흔', '0.5') == 'JW 아이티(오후2)(0.5) 종연,상흔'   # 오후2 = 인원
    assert ac.with_workload('JW 노성현(오전0.5) 성북', '0.5') == 'JW 노성현(오전0.5) 성북'          # 화면이 먼저 맞춘 제목은 그대로
    assert ac.parse_workload('JW 노성현(오후0.3) 성북') == '0.3'


def test_span_and_skip():
    assert ac.span_of(rec(end='')) == ('2026-12-03', '2026-12-03')
    assert ac.span_of(rec(end='2026-12-05')) == ('2026-12-03', '2026-12-05')
    assert ac.span_of(rec(end='2026-12-01')) == ('2026-12-03', '2026-12-03')       # 종료가 앞이면 하루
    assert ac.skip_reason(rec(start='')) == '날짜 없음'
    assert ac.skip_reason(rec(spec='공사 취소')) == '취소 공사'
    assert ac.skip_reason(rec(addr='김포 걸포로 134-84')) == '회사 주소(중고 판매)'


# ── 만들기·이어받기 ──
def test_ensure_creates_once_with_long_bar(g):
    r = ac.ensure(rec(end='2026-12-05'), 'mw@itg-aircon.com', 'day')
    assert r['did'] == 'created'
    raw = g.store[r['event']]
    assert raw['summary'] == 'MW 이경택(1일) 용인 LG 천장형 40평 2대 설치'
    assert raw['start'] == {'date': '2026-12-03'} and raw['end'] == {'date': '2026-12-06'}   # 구글 종일 끝 = 다음 날
    assert ac.ensure(rec(), 'x')['did'] == 'exists'                                          # 두 번 저장해도 하나
    assert len([c for c in g.calls if c[0] == 'insert']) == 1


def test_ensure_off_skip_linked_and_ambiguous(g, monkeypatch):
    monkeypatch.setenv('GW_AUTO_CALENDAR', '0')
    assert ac.ensure(rec(), 'x')['did'] == 'off'
    monkeypatch.setenv('GW_AUTO_CALENDAR', '1')
    assert ac.ensure(rec(addr='김포 걸포로 134-84'), 'x')['did'] == 'skip'
    hand = {'id': 'hand0001', 'title': 'MW 이경택 용인 천2', 'start': '2026-12-03', 'end': '2026-12-03', 'updated': 'h1'}
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([hand], []))
    assert ac.ensure(rec(), 'x')['did'] == 'linked' and ac.links('G4178-MW')[0]['origin'] == 'manual'
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([], [hand]))
    r = ac.ensure(rec(code='G4179-MW'), 'x')
    assert r['did'] == 'ambiguous' and not ac.links('G4179-MW')                             # 겹칠 수 있으면 만들지 않음
    assert ac.failures()[0]['what'] == 'ambiguous'
    assert not [c for c in g.calls if c[0] == 'insert']


# ── 확인 창·옮기기·지우기·되돌리기 ──
def test_view_links_marks_touched_and_default_check(g):
    eid = ac.ensure(rec(), 'x')['event']
    v = ac.view_links('G4178-MW')
    assert v[0]['origin'] == 'auto' and not v[0]['touched'] and v[0]['checked']
    g.store[eid]['updated'] = 'google-bumped'                                              # 구글이 시각만 바꿈(손님 복사 등)
    assert not ac.view_links('G4178-MW')[0]['touched']
    g.store[eid]['start'] = {'date': '2026-12-04'}                                         # 사람이 구글에서 날짜를 옮김
    v = ac.view_links('G4178-MW')
    assert v[0]['touched'] and not v[0]['checked']
    ac.set_workload('G4178-MW', eid, '0.5', 'x')                                            # 작업량을 바꿔도 '사람이 고침'은 남음
    assert ac.view_links('G4178-MW')[0]['touched']


def test_move_auto_to_sheet_span_and_manual_by_days(g):
    eid = ac.ensure(rec(), 'x')['event']
    g.subject = 'mw@itg-aircon.com'
    hand = g._ev({'summary': 'MW 용인 마무리', 'start': {'date': '2026-12-04'}, 'end': {'date': '2026-12-05'}})
    ac._save_link('G4178-MW', {'id': hand['id'], 'start': '2026-12-04', 'end': '2026-12-04', 'updated': hand['updated']},
                  'manual', '', '')
    done = ac.move('G4178-MW', [eid, hand['id']], ('2026-12-03', '2026-12-03'), ('2026-12-07', '2026-12-08'), 'x')
    assert set(done) == {eid, hand['id']}
    assert g.store[eid]['start'] == {'date': '2026-12-07'} and g.store[eid]['end'] == {'date': '2026-12-09'}
    assert g.store[hand['id']]['start'] == {'date': '2026-12-08'}                          # 4일 → 4일 밀어 8일
    assert not ac.view_links('G4178-MW')[0]['touched']                                      # 우리가 옮긴 건 '사람이 고침' 아님


def test_remove_then_restore_and_cancel_list(g):
    eid = ac.ensure(rec(), 'x')['event']
    assert ac.remove('G4178-MW', [eid], 'x', reason='공사 취소') == [eid]
    assert eid not in g.store and ac.links('G4178-MW') == []
    back = ac.deleted_on_cancel('G4178-MW')
    assert back and back[0]['title'].startswith('MW 이경택') and back[0]['checked']
    new = ac.restore('G4178-MW', [eid], 'x')
    assert len(new) == 1 and new[0] in g.store and ac.links('G4178-MW')[0]['event_id'] == new[0]


def test_set_workload_changes_title_only(g):
    eid = ac.ensure(rec(), 'x')['event']
    r = ac.set_workload('G4178-MW', eid, 'half', 'x')
    assert '(0.5)' in r['title'] and g.store[eid]['summary'] == r['title']
    r = ac.set_workload('G4178-MW', eid, '0.3', 'x')
    assert '(0.3)' in r['title'] and '(0.5)' not in r['title']
    assert not ac.view_links('G4178-MW')[0]['touched']
    with pytest.raises(ValueError):
        ac.set_workload('G4178-MW', eid, 'week', 'x')


# 오전·오후(12-05 일정 창 시간대) — 화면 gw-schedule.js withHalf·halfOf 와 같은 예시로 같은 결과(12-05 양쪽 대조 20건 일치)
HALF_CASES = [
    ('JW 남진열(오후) 마포 삼성', '오전', 'JW 남진열(오전) 마포 삼성', '오후'),
    ('JW 남진열(오후) 마포 삼성', '', 'JW 남진열 마포 삼성', '오후'),
    ('SH 남진열 (오전0.5)마곡 스탠드', '오후', 'SH 남진열 (오후0.5)마곡 스탠드', '오전'),
    ('SH 남진열 (오전0.5)마곡 스탠드', '', 'SH 남진열 (0.5)마곡 스탠드', '오전'),
    ('SH 오전 아이티 마곡', '', 'SH 아이티 마곡', '오전'),
    ('SH 오전 아이티 마곡', '오후', 'SH 아이티(오후) 마곡', '오전'),
    ('JW 노성현 오후(0.5) 성북', '오전', 'JW 노성현 (오전0.5) 성북', '오후'),
    ('JW 아이티 (오후2시~) 방문', '오전', 'JW 아이티(오전) (오후2시~) 방문', ''),       # 시각은 안 건드림
    ('JW 아이티 (오후2시~) 방문', '', 'JW 아이티 (오후2시~) 방문', ''),
    ('JW 남진열(오후0.5), 이경택(오후0.5) 마포', '오전', 'JW 남진열(오전0.5), 이경택(오전0.5) 마포', '오후'),   # 여러 자리 같이
    ('JW 남진열(오후0.5), 이경택(오후0.5) 마포', '', 'JW 남진열(0.5), 이경택(0.5) 마포', '오후'),
    ('MW 이경택(0.5) 용인', '오후', 'MW 이경택(오후0.5) 용인', ''),
    ('JW 아이티(오후2) 종연,상흔', '', 'JW 아이티(오후2) 종연,상흔', ''),               # 오후2 = 인원
    ('YG 아이티글로벌 결재일', '오전', 'YG 아이티글로벌 결재일 (오전)', ''),             # 회사 이름은 시공팀 아님
    ('JW 아이티(오전일찍) 강남', '오후', 'JW 아이티(오전일찍)(오후) 강남', ''),
    ('HG 오후 2시 방문 아이티', '오전', 'HG 오후 2시 방문 아이티(오전)', ''),
    ('HS 아이티(0.5일) 하남 천1', '오후', 'HS 아이티(오후0.5일) 하남 천1', ''),
]


@pytest.mark.parametrize('title,half,want,had', HALF_CASES)
def test_with_half_same_rule_as_screen(title, half, want, had):
    assert ac.with_half(title, half) == want
    assert ac.half_of(title) == had


def test_set_workload_with_half(g):
    eid = ac.ensure(rec(), 'x')['event']
    r = ac.set_workload('G4178-MW', eid, '0.5', 'x', half='오후')
    assert '(오후0.5)' in r['title'] and r['half'] == '오후' and g.store[eid]['summary'] == r['title']
    r = ac.set_workload('G4178-MW', eid, '0.5', 'x')                          # half 안 옴 = 오전·오후 그대로
    assert '(오후0.5)' in r['title'] and r['half'] == '오후'
    r = ac.set_workload('G4178-MW', eid, 'day', 'x', half='오후')             # 하루면 오전·오후는 뺌
    assert '(1일)' in r['title'] and '오후' not in r['title'] and r['half'] == ''
    r = ac.set_workload('G4178-MW', eid, '', 'x', half='오전')                # 작업량 없음이어도 '(오전)'
    assert '(오전)' in r['title'] and r['half'] == '오전'
    r = ac.set_workload('G4178-MW', eid, '', 'x', half='')
    assert '오전' not in r['title'] and r['half'] == ''
    assert not ac.view_links('G4178-MW')[0]['touched']                        # 우리가 고친 건 '사람이 고침' 아님
    with pytest.raises(ValueError):
        ac.set_workload('G4178-MW', eid, '0.5', 'x', half='저녁')


def test_set_workload_half_keeps_human_title(g):
    eid = ac.ensure(rec(), 'x')['event']
    g.store[eid]['summary'] = 'MW 이경택(0.5) 용인 천장형 2대 — 주차 지하2층'               # 사람이 구글에서 고친 제목
    r = ac.set_workload('G4178-MW', eid, '0.5', 'x', half='오전')
    assert r['title'] == 'MW 이경택(오전0.5) 용인 천장형 2대 — 주차 지하2층'


def test_gone_event_is_not_recreated(g):
    eid = ac.ensure(rec(), 'x')['event']
    g.store.pop(eid)                                                                       # 사람이 구글에서 지움
    assert ac.view_links('G4178-MW') == []
    assert ac.links('G4178-MW', states=('gone',))[0]['event_id'] == eid


# ── 저장 뒤 처리 ──
def test_after_save_creates_on_first_date_and_moves_only_checked(g):
    before = rec(start='')
    out = ac.after_save(before, rec(), 'x', None)
    assert out['ensure']['did'] == 'created'
    eid = out['ensure']['event']
    out = ac.after_save(rec(), rec(start='2026-12-10'), 'x', None)                       # 화면 밖 — 옮기지 않음
    assert 'moved' not in out and g.store[eid]['start'] == {'date': '2026-12-03'}
    out = ac.after_save(rec(), rec(start='2026-12-10'), 'x', {'move': [eid], 'delete': [], 'workload': None})
    assert out['moved'] == [eid] and g.store[eid]['start'] == {'date': '2026-12-10'}
    out = ac.after_save(rec(start='2026-12-10'), rec(start=''), 'x', {'move': [], 'delete': [eid], 'workload': None})
    assert out['deleted'] == [eid] and eid not in g.store


def test_rekey_moves_links(g):
    ac.ensure(rec(), 'x')
    ac.rekey('G4178-MW', 'G4178-YG')
    assert ac.links('G4178-MW') == [] and len(ac.links('G4178-YG')) == 1


def test_calendar_decision_parsing():
    from dashboard.blueprints.projects import _calendar_decision, _event_ids
    assert _event_ids(['abcde123', 'bad id!', 7, 'x']) == ['abcde123']
    assert _calendar_decision({}) is None
    d = _calendar_decision({'_calendar': {'move': ['abcde123'], 'workload': 'half', 'workload_event': 'abcde123'}})
    assert d == {'move': ['abcde123'], 'delete': [], 'workload': '0.5', 'workload_event': 'abcde123'}
    assert _calendar_decision({'_calendar': {'workload': '0.7'}})['workload'] == '0.7'
    assert _calendar_decision({'_calendar': {'workload': 'week'}})['workload'] is None


# ── 확인할 공사 질문 ──
def test_check_items_follow_cancel_and_failures(g, monkeypatch):
    eid = ac.ensure(rec(), 'x')['event']
    items, codes = ac.check_items([rec()])
    assert items == [] and codes == {'G4178-MW'}                                            # 시트=캘린더 → 묻지 않음
    items, _ = ac.check_items([rec(start='2026-12-10')])                                   # 화면 밖에서 시트만 바뀜
    it = items[0]
    assert it['q'] == '시트 날짜가 바뀌었어요' and it['action'] == {'type': 'calfollow', 'event_ids': [eid]}
    assert ac.follow_sheet('G4178-MW', [eid], rec(start='2026-12-10'), 'x') == [eid]
    assert g.store[eid]['start'] == {'date': '2026-12-10'}
    items, _ = ac.check_items([rec(start='2026-12-10', spec='공사 취소')])
    assert items[0]['action']['type'] == 'calremove' and items[0]['q'].startswith('취소된 공사')
    hand = {'id': 'hand0002', 'title': 'MW 용인', 'start': '2026-12-03', 'end': '2026-12-03', 'updated': 'h'}
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([], [hand]))
    ac.ensure(rec(code='G4179-MW'), 'x')
    items, _ = ac.check_items([rec(code='G4179-MW')])
    assert items[0]['action']['type'] == 'callink' and items[0]['action']['events'][0]['id'] == 'hand0002'
    assert ac.ensure(rec(code='G4179-MW'), 'x', force=True)['did'] == 'created'          # '따로 새로 만들기'


def test_link_manual(g):
    g.subject = 'mw@itg-aircon.com'
    raw = g._ev({'summary': 'MW 손 일정', 'start': {'date': '2026-12-03'}, 'end': {'date': '2026-12-04'}})
    ac.link_manual('G4178-MW', raw['id'], 'x')
    assert ac.links('G4178-MW')[0]['origin'] == 'manual'
    with pytest.raises(ValueError):
        ac.link_manual('G4180-MW', raw['id'], 'x')


def test_check_items_off_when_switch_off(g, monkeypatch):
    monkeypatch.setenv('GW_AUTO_CALENDAR', '0')
    assert ac.check_items([rec()]) == ([], set())


def test_human_link_from_checks_is_sure(g, monkeypatch):
    """'확인할 공사'에서 직원이 이은 일정 — 근거가 약해도·범위 밖이어도 확실한 이어받기(11-29 부장님)."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)                    # 픽스처가 고정해 둔 것을 진짜로
    r = rec(code='G4300-MW', start='2026-12-10')
    near = {'id': 'evnear001', 'title': '아무 제목', 'start': '2026-12-10', 'end': '2026-12-10', 'owner': ''}
    monkeypatch.setattr(ac, 'human_links', lambda: {'evnear001': 'G4300-MW', 'evfar0001': 'G4300-MW'})
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: None)
    far = {'id': 'evfar0001', 'title': '먼 일정', 'start': '2027-02-01', 'end': '2027-02-01', 'owner': 'MW', 'updated': 'x'}
    monkeypatch.setattr(ac, '_get', lambda eid, factory=None: far if eid == 'evfar0001' else None)
    sure, maybe = ac.find_manual(r, events=[near], records=[r], with_maybe=True)
    assert {e['id'] for e in sure} == {'evnear001', 'evfar0001'} and not maybe

def test_second_round_guess_is_maybe_not_sure(g, monkeypatch):
    """12-01 점검 — 확인할 공사의 둘째 판 짐작(일정이 없는 공사에 가장 그럴듯한 일정)은 자동 일정이 이어받지 않고 묻는다."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)
    monkeypatch.setattr(ac, 'human_links', lambda: {})
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: None)
    from dashboard.services import project_checks as pc
    real = pc.match_events

    def as_guess(projects, events, links):
        by, loose = real(projects, events, links)
        return {c: [dict(e, second=True) for e in es] for c, es in by.items()}, loose
    monkeypatch.setattr(pc, 'match_events', as_guess)
    r = rec(code='G4300-MW', start='2026-12-10', crew='이경택', addr='관악구 봉천로 1')
    ev = {'id': 'evguess01', 'title': 'MW 이경택 관악구 설치', 'start': '2026-12-10', 'end': '2026-12-10', 'owner': 'MW'}
    sure, maybe = ac.find_manual(r, events=[ev], records=[r], with_maybe=True)
    assert not sure and [e['id'] for e in maybe] == ['evguess01']


def test_same_owner_other_site_is_not_ambiguous(g, monkeypatch):
    """11-30 G4340-YG — 공사 기간이 길면 같은 담당의 다른 현장 일정('강남 …')까지 '애매함'으로 걸려 일정을 못 만들었음.
    시작일 앞뒤 사흘 안이고 다른 지역 이름이 없는 일정만 묻는다."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)
    monkeypatch.setattr(ac, 'human_links', lambda: {})
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: None)
    r = rec(code='G4340-YG', start='2026-12-03', end='2026-12-29', crew='아이티', addr='성북구 솔샘로25길 28 정릉풍림아이원',
            what='삼성 5마력 1대 설치공사')
    other = rec(code='G4100-YG', start='2026-11-20', addr='강남구 테헤란로 1 해빛빌딩')
    evs = [{'id': 'evgangnam1', 'title': '정건우 : 해빛 강남 1층 2층 삼성 제품 설치마무리', 'start': '2026-12-04', 'end': '2026-12-04', 'owner': 'YG'},
           {'id': 'evlate0001', 'title': '김재광 : 정릉 제품 설치 마무리', 'start': '2026-12-10', 'end': '2026-12-10', 'owner': 'YG'},
           {'id': 'evnear0001', 'title': '아이티 2 제품 설치', 'start': '2026-12-03', 'end': '2026-12-03', 'owner': 'YG'}]
    sure, maybe = ac.find_manual(r, events=evs, records=[r, other], with_maybe=True)
    ids = {e['id'] for e in sure + maybe}
    assert 'evgangnam1' not in ids                 # 다른 지역(강남) — 묻지 않음
    assert 'evnear0001' in ids                     # 시작일·같은 담당·지역 다툼 없음 — 묻거나 이어받음


# ── 조용한 실패 점검(11-30) ──
def _http(status):
    err = RuntimeError(f'{status}')
    err.resp = type('R', (), {'status': status})()
    return err


def _raise(e):
    raise e


def test_view_links_transient_error_keeps_link(g, monkeypatch):
    """B1 — 502·403 은 '지워짐'으로 바꾸지 않고 올린다(다음 저장에 일정이 하나 더 생기던 것)."""
    ac.ensure(rec(), 'x')
    monkeypatch.setattr(ac, '_get', lambda eid, factory=None: _raise(_http(502)))
    with pytest.raises(RuntimeError):
        ac.view_links('G4178-MW')
    assert len(ac.links('G4178-MW')) == 1 and not ac.links('G4178-MW', states=('gone',))


def test_after_save_skips_finished_project_on_unrelated_save(g, monkeypatch):
    """B2 — 끝난 공사의 다른 칸 저장은 만들지 않음. 날짜를 바꾸거나 처음 넣으면 만듦. 앞으로 할 공사는 만듦."""
    monkeypatch.setattr(ac, '_today', lambda: '2026-11-30')
    old = rec(code='R4225-MW', start='2026-10-10')
    assert ac.after_save(old, dict(old), 'x', None) == {}
    assert not [c for c in g.calls if c[0] == 'insert']
    assert ac.after_save(old, rec(code='R4225-MW', start='2026-10-11'), 'x', None)['ensure']['did'] == 'created'
    soon = rec(code='G4400-MW', start='2026-12-05')
    assert ac.after_save(soon, dict(soon), 'x', None)['ensure']['did'] == 'created'
    assert ac.after_save(None, rec(code='G4401-MW', start='2026-10-01'), 'x', None)['ensure']['did'] == 'created'   # 등록


def test_after_save_does_not_recreate_deleted_unless_date_changes(g, monkeypatch):
    """B3 — 사람이 지운 자동 일정은 다른 칸 저장으로 다시 만들지 않고, 날짜를 바꾸면 다시 만든다."""
    monkeypatch.setattr(ac, '_today', lambda: '2026-11-30')
    eid = ac.ensure(rec(), 'x')['event']
    g.store.pop(eid)
    ac.view_links('G4178-MW')                                                   # 지워짐으로
    assert ac.after_save(rec(), rec(), 'x', None) == {}
    assert ac.after_save(rec(), rec(start='2026-12-04'), 'x', None)['ensure']['did'] == 'created'


def test_find_manual_refuses_short_sheet(g, monkeypatch):
    """B4 — 시트를 못 읽어 몇 줄만 오면 짝짓기를 미루고, ensure 는 실패로 남긴다."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)
    from dashboard.services import project_service
    monkeypatch.setattr(project_service, 'get_project_records', lambda *a, **k: [rec(), rec(code='X1-MW')])
    with pytest.raises(RuntimeError, match='공사 목록을 읽지 못해'):
        ac.find_manual(rec())
    with pytest.raises(RuntimeError):
        ac.ensure(rec(), 'x')
    assert ac.failures()[0]['what'] == 'create' and not [c for c in g.calls if c[0] == 'insert']


def test_find_manual_raises_when_staff_linked_event_unreadable(g, monkeypatch):
    """B4 — 직원이 이은 일정을 못 읽으면(404 말고) 올린다. 404 면 건너뜀."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)
    r = rec(code='G4300-MW', start='2026-12-10')
    monkeypatch.setattr(ac, 'human_links', lambda: {'evfar0001': 'G4300-MW'})
    monkeypatch.setattr(ac, '_get', lambda eid, factory=None: _raise(_http(503)))
    with pytest.raises(RuntimeError):
        ac.find_manual(r, events=[], records=[r], with_maybe=True)
    monkeypatch.setattr(ac, '_get', lambda eid, factory=None: None)
    assert ac.find_manual(r, events=[], records=[r], with_maybe=True) == ([], [])


def test_insert_retry_after_lost_response_makes_one_event(g, monkeypatch):
    """B5 — 첫 만들기는 들어갔는데 답을 못 받음 → 다시 보내면 409 → 그 일정을 씀(두 개 안 생김)."""
    monkeypatch.setattr(ac, 'RETRIES', (0,))
    real_insert = g.insert
    state = {'lost': False}

    def flaky(calendarId, body, sendUpdates):
        real_insert(calendarId, body, sendUpdates)
        inner = g._pending
        if not state['lost']:
            def lost():
                inner()
                state['lost'] = True
                raise _http(503)
            g._pending = lost
        return g
    monkeypatch.setattr(g, 'insert', flaky)
    r = ac.ensure(rec(), 'x')
    assert r['did'] == 'created' and len(g.store) == 1 and r['event'] in g.store
    assert len(r['event']) == 26 and all(ch in '0123456789abcdefghijklmnopqrstuv' for ch in r['event'])


def test_rekey_moves_failures_and_pending(g):
    """B6 — 코드가 바뀌면 실패 기록·처리 중 표시도 새 코드로."""
    ac._fail('G4178-MW', 'create', 'x')
    ac._set_pending('G4178-MW')
    ac.rekey('G4178-MW', 'G4178-YG')
    assert [f['code'] for f in ac.failures()] == ['G4178-YG']
    with ac._conn() as conn:
        assert [r[0] for r in conn.execute('SELECT code FROM schedule_link_pending')] == ['G4178-YG']


def test_check_items_save_failure_is_not_reinsert(g):
    """B8 — 옮기기 실패는 '못 넣었어요 [다시 넣기]'가 아니라 달력에서 날짜를 보라고."""
    ac.ensure(rec(), 'x')
    ac._fail('G4178-MW', 'save', 'HttpError 500')
    items, _ = ac.check_items([rec()])
    it = [i for i in items if i['key'].endswith('calsave')][0]
    assert it['q'] == '캘린더 일정을 옮기지 못했어요' and it['action'] == {'type': 'schedule', 'date': '2026-12-03'}
    assert it['keep'] == '확인했어요' and not [i for i in items if i['key'].endswith('calfail')]


def test_after_save_failure_kinds(g, monkeypatch):
    """B8 — 만들기 단계 실패는 'create'(다시 넣기), 옮기기 실패는 'save'."""
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: _raise(RuntimeError('시트')))
    ac.after_save(rec(start=''), rec(), 'x', None)
    assert ac.failures()[0]['what'] == 'create'
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([], []))
    eid = ac.ensure(rec(), 'x')['event']
    monkeypatch.setattr(ac, '_patch', lambda *a, **k: _raise(_http(500)))
    out = ac.after_save(rec(), rec(start='2026-12-10'), 'x', {'move': [eid], 'delete': [], 'workload': None})
    assert out['error'] and ac.failures()[0]['what'] == 'save'


def test_remove_continues_and_restore_records_failure(g, monkeypatch):
    """B10 — 하나가 실패해도 나머지는 지우고/되살리고, 못 한 것은 올린다. 되살리기 실패는 '확인할 공사'에 남김."""
    a = ac.ensure(rec(), 'x')['event']
    g.subject = 'mw@itg-aircon.com'
    hand = g._ev({'summary': 'MW 용인 마무리', 'start': {'date': '2026-12-04'}, 'end': {'date': '2026-12-05'}})
    ac._save_link('G4178-MW', {'id': hand['id'], 'start': '2026-12-04', 'end': '2026-12-04', 'updated': ''}, 'manual', '', '')
    real_delete = ac._delete
    monkeypatch.setattr(ac, '_delete', lambda ev, factory=None: _raise(PermissionError('밖 계정'))
                        if ev['id'] == a else real_delete(ev, factory))
    with pytest.raises(ac.PartialFailure) as e:
        ac.remove('G4178-MW', [a, hand['id']], 'x', reason='공사 취소')
    assert e.value.done == [hand['id']] and hand['id'] not in g.store and a in g.store
    monkeypatch.setattr(ac, '_insert', lambda *a_, **k: _raise(_http(500)))
    with pytest.raises(ac.PartialFailure):
        ac.restore('G4178-MW', [hand['id']], 'x')
    assert ac.failures()[0]['what'] == 'restore'
    items, _ = ac.check_items([rec()])
    assert any(i['q'] == '지웠던 캘린더 일정을 되살리지 못했어요' and i['action'] == {'type': 'calensure'} for i in items)


def test_pending_marker_shows_when_cut(g, monkeypatch):
    """B12 — 저장 뒤 처리가 끊기면(처리 중 표시가 10분 넘게 남음) '확인할 공사'가 묻고, 끝나면 지운다."""
    monkeypatch.setattr(ac, '_today', lambda: '2026-11-30')
    assert ac.mark_pending(rec(), rec(), None) is True                     # 앞으로 할 공사·일정 없음 → 만들 일 있음
    assert ac.check_items([rec()])[0] == []                                 # 방금 적은 것은 아직 안 물음
    with ac._conn() as conn:
        conn.execute("UPDATE schedule_link_pending SET at='2026-01-01 00:00:00'")
    items, _ = ac.check_items([rec()])
    assert items[0]['q'] == '저장 뒤 캘린더 처리가 끊겼어요' and items[0]['action'] == {'type': 'calensure'}
    ac.after_save(rec(), rec(), 'x', None)
    assert ac.check_items([rec()])[0] == []
    old = rec(code='R4225-MW', start='2026-10-10')
    assert ac.mark_pending(old, dict(old), None) is False                   # 할 일 없으면 적지 않음


def test_sweep_gone_alerts_when_all_fail(monkeypatch, caplog):
    """B11 — 거의 다 못 읽으면(권한 등) 한 번 묶어 ERROR."""
    import logging
    import sqlite3
    db = sqlite3.connect(':memory:')
    db.execute("CREATE TABLE schedule_links (event_id TEXT, code TEXT, state TEXT)")
    db.executemany("INSERT INTO schedule_links VALUES (?,?,?)", [(f'e{i}', 'G1-TH', 'live') for i in range(8)])

    class C:
        def __enter__(self): return db
        def __exit__(self, *a): return False
    monkeypatch.setattr(ac, '_conn', lambda: C())
    calls = []
    monkeypatch.setattr(ac, '_get', lambda eid, f=None: calls.append(eid) or _raise(_http(403)))
    with caplog.at_level(logging.WARNING):
        assert ac.sweep_gone() == 0
    assert len(calls) == 5                                                  # 처음부터 다 실패면 다섯 번에서 멈춤
    errs = [r for r in caplog.records if r.levelno == logging.ERROR]
    assert errs and getattr(errs[0], 'force_alert', False)


# ── 공정 분리(11-30 부장님 — 선배관 먼저, 제품 설치는 인테리어 진행 뒤) ──
APT = dict(code='G4340-YG', start='2026-12-03', end='2026-12-29', crew='아이티', addr='서울 성북구 보문로 1',
           what='삼성 5마력1대 설치 공사 건')


def test_clean_stages_rejects_bad_rows():
    st = ac.clean_stages([{'stage': ' 선배관 ', 'date': '2026-12-03'}, {'stage': '제품 설치', 'date': ''}])
    assert [(s['stage'], s['date'], s['event_id']) for s in st] == [('선배관', '2026-12-03', ''), ('제품 설치', '', '')]
    assert st[0]['k'] != st[1]['k']
    for bad in ('x', [{'stage': '', 'date': ''}], [{'stage': '선배관', 'date': '12/3'}], [{'stage': '선배관', 'date': '2026-02-30'}]):
        with pytest.raises(ValueError):
            ac.clean_stages(bad)


def test_stage_title_follows_create_window_order():
    # 일정 만들기 창과 같은 순서 — 이니셜 시공팀 지역 공정 할 일
    assert ac.stage_title('YG', rec(**APT), '선배관') == 'YG 아이티 성북 선배관 삼성 5마력1대'
    assert ac.stage_title('YG', rec(**APT), '제품 설치') == 'YG 아이티 성북 제품 설치 삼성 5마력1대'
    assert ac.stage_title('YG', rec(**APT), '선배관', '0.5') == 'YG 아이티(0.5) 성북 선배관 삼성 5마력1대'
    assert ac.stage_title('YG', rec(**dict(APT, what='삼성 선배관 공사')), '선배관') == 'YG 아이티 성북 삼성 선배관'


def test_split_project_makes_one_day_event_per_dated_stage(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '제품 설치', 'date': ''},
                                {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    r = ac.ensure(rec(**APT), 'x')
    assert r['did'] == 'created' and len(r['events']) == 2
    days = sorted((g.store[e]['start']['date'], g.store[e]['end']['date'], g.store[e]['summary']) for e in r['events'])
    assert days == [('2026-12-03', '2026-12-04', 'YG 아이티 성북 선배관 삼성 5마력1대'),
                    ('2026-12-29', '2026-12-30', 'YG 아이티 성북 마무리 삼성 5마력1대')]   # 막대 없이 하루씩
    plan = ac.stages_of('G4340-YG')
    assert [bool(s['event_id']) for s in plan] == [True, False, True]
    assert ac.ensure(rec(**APT), 'x')['did'] == 'exists'                                   # 다시 저장해도 더 안 만듦
    # 날짜 미정 공정에 날짜를 넣으면 그날 하루
    k = plan[1]['k']
    r2 = ac.set_stage_date('G4340-YG', k, '2026-12-20', rec(**APT), 'x')
    assert r2['did'] == 'created' and g.store[r2['event']['id']]['start'] == {'date': '2026-12-20'}
    assert all(s['event_id'] for s in ac.stages_of('G4340-YG'))
    with pytest.raises(ValueError):                                                         # 일정 있는 공정은 달력에서
        ac.set_stage_date('G4340-YG', k, '2026-12-21', rec(**APT), 'x')
    with pytest.raises(ValueError):
        ac.drop_stage('G4340-YG', k, 'x')


def test_split_partial_failure_retries_only_missing(g, monkeypatch):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    real = ac._insert
    calls = {'n': 0}

    def flaky(*a, **k):
        calls['n'] += 1
        if calls['n'] == 2:
            raise RuntimeError('503 backend')
        return real(*a, **k)
    monkeypatch.setattr(ac, '_insert', flaky)
    r = ac.ensure(rec(**APT), 'x')
    assert r['did'] == 'partial' and r['failed'] == 1 and len(r['events']) == 1
    assert ac.failures()[0]['what'] == 'create'                                             # 확인할 공사 [다시 넣기]
    r = ac.ensure(rec(**APT), 'x')                                                          # 다시 넣기 = 빠진 공정만
    assert r['did'] == 'created' and len(r['events']) == 1
    assert len([c for c in g.calls if c[0] == 'insert']) == 2 and not ac.failures()


def _boom(*a, **kw):
    raise RuntimeError('503')


def test_set_stage_date_failure_keeps_stage_undated(g, monkeypatch):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '제품 설치', 'date': ''}], 'x')
    ac.ensure(rec(**APT), 'x')
    k = ac.stages_of('G4340-YG')[1]['k']
    monkeypatch.setattr(ac, '_insert', _boom)
    with pytest.raises(RuntimeError):
        ac.set_stage_date('G4340-YG', k, '2026-12-20', rec(**APT), 'x')
    s = ac.stages_of('G4340-YG')[1]
    assert s['date'] == '' and s['event_id'] == ''                                          # 날짜만 남고 일정 없는 공정 X
    ac.drop_stage('G4340-YG', k, 'x')
    assert [s['stage'] for s in ac.stages_of('G4340-YG')] == ['선배관']


def test_split_project_dates_are_not_stretched_or_followed(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    evs = ac.ensure(rec(**APT), 'x')['events']
    items, codes = ac.check_items([rec(**APT)])
    assert items == [] and 'G4340-YG' in codes                                              # 시트 기간과 달라도 묻지 않음
    items, _ = ac.check_items([rec(**dict(APT, start='2026-12-05'))])
    assert not [i for i in items if i['action'].get('type') == 'calfollow']
    with pytest.raises(ValueError):
        ac.follow_sheet('G4340-YG', evs, rec(**APT), 'x')
    # 확인 창을 거쳐 옮기더라도 공사 기간 한 막대로 늘리지 않고 같은 날수만큼 민다
    ac.move('G4340-YG', evs, ('2026-12-03', '2026-12-29'), ('2026-12-05', '2026-12-31'), 'x')
    got = sorted((g.store[e]['start']['date'], g.store[e]['end']['date']) for e in evs)
    assert got == [('2026-12-05', '2026-12-06'), ('2026-12-31', '2027-01-01')]


def test_undated_stage_reminder_near_end(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '제품 설치', 'date': ''}], 'x')
    ac.ensure(rec(**APT), 'x')
    cur = {'G4340-YG': rec(**APT)}
    live = {'G4340-YG': ac.links('G4340-YG')}
    assert ac.stage_items(cur, ac.all_stages(), live, today='2026-12-10') == []            # 종료(12/29)가 멀면 안 물음
    it = ac.stage_items(cur, ac.all_stages(), live, today='2026-12-23')[0]
    assert it['q'] == '날짜를 안 정한 공정이 있어요' and '제품 설치' in it['qs'] and it['action'] == {'type': 'project'}
    assert ac.stage_items(cur, ac.all_stages(), live, today='2027-03-01') == []            # 너무 지난 공사는 안 물음
    cur = {'G4340-YG': rec(**dict(APT, spec='공사 취소'))}
    assert ac.stage_items(cur, ac.all_stages(), live, today='2026-12-23') == []


def test_split_manual_event_fills_its_stage(g, monkeypatch):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    hand = {'id': 'hand0003', 'title': 'YG 성북 선배관', 'start': '2026-12-03', 'end': '2026-12-03', 'updated': 'h'}
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([hand], []))
    assert ac.ensure(rec(**APT), 'x')['did'] == 'linked'
    plan = ac.stages_of('G4340-YG')
    assert plan[0]['event_id'] == 'hand0003' and plan[1]['event_id']                      # 손 일정이 덮은 선배관은 그대로
    assert [c[1] for c in g.calls if c[0] == 'insert'] == ['YG 아이티 성북 마무리 삼성 5마력1대']   # 덮지 않은 마무리만 새로


def test_rekey_moves_stages(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}], 'x')
    ac.rekey('G4340-YG', 'G4340-JW')
    assert ac.stages_of('G4340-YG') is None and ac.stages_of('G4340-JW')[0]['stage'] == '선배관'


def test_save_stages_twice_keeps_first_and_made_events(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    ac.ensure(rec(**APT), 'x')
    before = ac.stages_of('G4340-YG')
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    assert ac.stages_of('G4340-YG') == before                                               # 등록 처리가 다시 돌아도 안 덮임
    assert ac.ensure(rec(**APT), 'x')['did'] == 'exists'
    assert len([c for c in g.calls if c[0] == 'insert']) == 2


def test_restore_after_cancel_keeps_stage_ids(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    evs = ac.ensure(rec(**APT), 'x')['events']
    ac.remove('G4340-YG', evs, 'x', reason='공사 취소')
    new = ac.restore('G4340-YG', evs, 'x')
    assert sorted(s['event_id'] for s in ac.stages_of('G4340-YG')) == sorted(new)
    assert ac.missing_stages('G4340-YG', ac.stages_of('G4340-YG')) == []


def test_gap_item_when_dated_stage_has_no_event(g, monkeypatch):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '마무리', 'date': '2026-12-29'}], 'x')
    hand = {'id': 'hand0004', 'title': 'YG 성북 선배관', 'start': '2026-12-03', 'end': '2026-12-03', 'updated': 'h'}
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([hand], []))
    r = ac.ensure(rec(**APT), 'x')                                                          # 손 일정 + 마무리는 새로
    assert r['did'] == 'linked' and r['stages']['did'] == 'created'
    eid = r['stages']['events'][0]
    g.store.pop(eid)
    ac._update_link(eid, state='gone', reason='구글에서 지워짐')                              # 사람이 구글에서 지움
    items, codes = ac.check_items([rec(**APT)])
    gap = [i for i in items if i['key'].endswith('calstagegap')]
    assert gap and '마무리' in gap[0]['qs'] and gap[0]['action'] == {'type': 'calensure'} and 'G4340-YG' in codes
    assert ac.ensure(rec(**APT), 'x')['did'] == 'created'                                   # [다시 넣기]
    items, _ = ac.check_items([rec(**APT)])
    assert not [i for i in items if i['key'].endswith('calstagegap')]


def test_all_stages_dropped_never_makes_long_bar(g):
    ac.save_stages('G4340-YG', [{'stage': '제품 설치', 'date': ''}], 'x')
    ac.drop_stage('G4340-YG', ac.stages_of('G4340-YG')[0]['k'], 'x')
    assert ac.stages_of('G4340-YG') == []
    assert ac.ensure(rec(**APT), 'x')['did'] == 'skip' and not g.calls                      # 한 막대 안 만듦


def test_broken_stage_record_raises_instead_of_long_bar(g):
    with ac._conn() as conn:
        conn.execute("INSERT INTO project_stages (code, stages) VALUES ('G4340-YG', '{broken')")
    with pytest.raises(RuntimeError):
        ac.ensure(rec(**APT), 'x')
    assert not g.calls


def test_undated_reminder_comes_back_next_week(g):
    ac.save_stages('G4340-YG', [{'stage': '선배관', 'date': '2026-12-03'}, {'stage': '제품 설치', 'date': ''}], 'x')
    ac.ensure(rec(**APT), 'x')
    cur = {'G4340-YG': rec(**APT)}
    a = ac.stage_items(cur, ac.all_stages(), {}, today='2026-12-23')
    b = ac.stage_items(cur, ac.all_stages(), {}, today='2026-12-30')
    fa = [i['fp'] for i in a if i['key'].endswith('calstage')]
    fb = [i['fp'] for i in b if i['key'].endswith('calstage')]
    assert fa and fb and fa != fb


def test_set_stage_date_refuses_cancelled(g):
    ac.save_stages('G4340-YG', [{'stage': '제품 설치', 'date': ''}], 'x')
    with pytest.raises(ValueError):
        ac.set_stage_date('G4340-YG', ac.stages_of('G4340-YG')[0]['k'], '2026-12-20', rec(**dict(APT, spec='공사 취소')), 'x')


# ── 캘린더 누락 위험 점검(11-30 부장님 '전부 고쳐') ──
def test_same_crew_far_from_start_is_not_sure(g, monkeypatch):
    """1번 — 공사 기간이 길면 같은 시공팀의 다른 날 일정이 '확실'로 조용히 이어졌음. 시작일 사흘 안만 확실."""
    monkeypatch.setattr(ac, 'find_manual', _REAL_FIND)
    monkeypatch.setattr(ac, 'human_links', lambda: {})
    monkeypatch.setattr(ac, 'link_by_event', lambda eid: None)
    r = rec(code='G4400-MW', start='2026-12-03', end='2026-12-29', crew='노성현', addr='성북구 솔샘로25길 28',
            what='삼성 천장형 3대 설치공사')
    late = {'id': 'evlate0002', 'title': '노성현 제품 설치', 'start': '2026-12-20', 'end': '2026-12-20', 'owner': 'MW'}
    sure, maybe = ac.find_manual(r, events=[late], records=[r], with_maybe=True)
    assert 'evlate0002' not in {e['id'] for e in sure}
    first = dict(late, id='evfirst002', start='2026-12-04', end='2026-12-04')
    sure, _ = ac.find_manual(r, events=[first], records=[r], with_maybe=True)
    assert 'evfirst002' in {e['id'] for e in sure}                 # 시작일 가까우면 그대로 확실


def test_cancel_only_by_cancel_mark(g):
    """5번 — '카드 취소 후 재결제' 같은 메모는 취소 공사가 아님."""
    assert ac.skip_reason(rec(spec='카드 취소 후 재결제')) == ''
    assert ac.skip_reason(rec(spec='공사 취소 (사유: 고객 변심)')) == '취소 공사'
    assert ac.ensure(rec(spec='카드 취소 후 재결제'), 'x')['did'] == 'created'


def test_fill_missing_creates_for_future_without_links(g):
    """2·3번 — 이어진 일정이 없는 앞으로 할 공사는 밤 점검이 등록 때와 같은 처리를 한다."""
    from datetime import date
    today = date(2026, 12, 1)
    recs = [rec(code='G4401-MW', start='2026-12-05'),                    # 넣음
            rec(code='G4402-MW', start='2026-11-20'),                    # 오래 전 시작 — 안 건드림
            rec(code='G4403-MW', start='2027-03-01'),                    # 너무 먼 공사 — 안 건드림
            rec(code='G4404-MW', start='2026-12-06', spec='공사 취소'),    # 취소
            rec(code='G4405-MW', start='2026-12-07'),                    # 이미 실패 기록 — 확인할 공사가 묻는 중
            rec(code='G4406-MW', start='')]                              # 날짜 없음
    ac._fail('G4405-MW', 'create', '503')
    assert [r['프로젝트 코드'] for r in ac.fill_candidates(recs, today)] == ['G4401-MW']
    done = ac.fill_missing(recs, today)
    assert done == {'G4401-MW': 'created'} and ac.links('G4401-MW')
    assert ac.fill_candidates(recs, today) == []                          # 다음 밤엔 다시 안 함


def test_fill_missing_respects_removed_links(g):
    """사람이 지운·뺀 일정이 있는 공사는 다시 만들지 않는다(정한 것)."""
    from datetime import date
    r = rec(code='G4407-MW', start='2026-12-05')
    ev = ac.ensure(r, 'x')['event']
    ac.remove('G4407-MW', [ev], 'x', reason='날짜 지움')
    assert ac.fill_candidates([r], date(2026, 12, 1)) == []


def test_resume_without_restore_creates_event(g):
    """6번 — 지운 일정이 없는 공사(자동 일정을 켜기 전에 취소했거나 슬랙으로 되돌림)는 재개 때 새로 만들거나 잇는다."""
    r = rec(code='G4410-MW', start='2026-12-05')
    ac._set_pending('G4410-MW')
    ac._resume_job(dict(r, **{'수금 관련 특이사항': ''}), [], 'x')
    assert len(ac.links('G4410-MW')) == 1
    with ac._conn() as conn:
        assert not conn.execute('SELECT 1 FROM schedule_link_pending').fetchall()

def test_resume_with_restore_does_not_double(g):
    r = rec(code='G4411-MW', start='2026-12-05')
    ev = ac.ensure(r, 'x')['event']
    ac.remove('G4411-MW', [ev], 'x', reason='공사 취소')
    ac._resume_job(r, [ev], 'x')
    assert len(ac.links('G4411-MW')) == 1                                 # 되살린 것 하나만
    assert len([c for c in g.calls if c[0] == 'insert']) == 2             # 처음 + 되살림


def test_resume_bg_strips_cancel_mark(g, monkeypatch):
    seen = {}
    monkeypatch.setattr(ac, 'run_bg', lambda fn, *a, **k: seen.setdefault('rec', a[0]))
    ac.resume_bg(rec(code='G4412-MW', spec='공사 취소'), [], 'x')
    assert seen['rec']['수금 관련 특이사항'] == ''


def test_ensure_job_clears_pending_and_notifies(g, monkeypatch):
    """4번 — 애매해서 안 만들면 등록한 사람에게 알림, '처리 중' 표시는 걷음."""
    sent = []
    monkeypatch.setattr(ac, 'notify_owner', lambda code, email, did: sent.append((code, email, did)))
    hand = {'id': 'handamb1', 'title': 'MW 이경택 제품 설치', 'start': '2026-12-03', 'end': '2026-12-03', 'updated': 'h'}
    monkeypatch.setattr(ac, 'find_manual', lambda *a, **k: ([], [hand]))
    ac._set_pending('G4178-MW')
    assert ac._ensure_job(rec(), 'x', 'mw@itg-aircon.com')['did'] == 'ambiguous'
    assert sent == [('G4178-MW', 'mw@itg-aircon.com', 'ambiguous')]
    with ac._conn() as conn:
        assert not conn.execute('SELECT 1 FROM schedule_link_pending').fetchall()


def test_fail_question_returns_weekly(g, monkeypatch):
    """8번 — [나중에 할게요]를 눌러도 다음 주엔 다시 묻는다(지문에 주)."""
    from datetime import date as _d
    ac._fail('G4178-MW', 'create', '503')
    a = [i for i in ac.check_items([rec()])[0] if i.get('action', {}).get('type') == 'calensure']

    class D(_d):
        @classmethod
        def today(cls):
            return _d.today() + __import__('datetime').timedelta(days=7)
    monkeypatch.setattr(ac, 'date', D)
    b = [i for i in ac.check_items([rec()])[0] if i.get('action', {}).get('type') == 'calensure']
    assert a and b and a[0]['fp'] != b[0]['fp']


def test_resume_skips_when_deleted_left_unchosen_or_ended(g):
    """점검 2 — 지운 일정을 일부러 안 골랐거나 끝난 공사면 재개 때 새로 만들지 않는다."""
    r = rec(code='G4413-MW', start='2026-12-05')
    ev = ac.ensure(r, 'x')['event']
    ac.remove('G4413-MW', [ev], 'x', reason='공사 취소')
    ac._resume_job(r, [], 'x')
    assert not ac.links('G4413-MW')
    old = rec(code='G4414-MW', start='2025-10-01')
    ac._resume_job(old, [], 'x')
    assert not ac.links('G4414-MW')


def test_fill_missing_over_cap_makes_nothing(g, monkeypatch):
    """점검 3 — 한도를 넘으면 하나도 만들지 않는다."""
    from datetime import date
    monkeypatch.setattr(ac, 'FILL_MAX', 2)
    recs = [rec(code=f'G46{i:02d}-MW', start='2026-12-05') for i in range(3)]
    assert ac.fill_missing(recs, date(2026, 12, 1)) == {}
    assert not any(ac.links(f'G46{i:02d}-MW') for i in range(3))


def test_fill_skips_split_without_dated_stage(g):
    from datetime import date
    ac.save_stages('G4415-MW', [{'stage': '선배관', 'date': ''}, {'stage': '제품 설치', 'date': ''}], 'x')
    assert ac.fill_candidates([rec(code='G4415-MW', start='2026-12-05')], date(2026, 12, 1)) == []


def test_pending_with_event_is_not_weekly(g, monkeypatch):
    """점검 1 — 일정이 있는 '처리 중' 줄('확인했어요')은 주가 바뀌어도 지문이 같다."""
    import datetime as _dt
    ac.ensure(rec(), 'x')
    with ac._conn() as conn:                                   # 10분 넘게 끝나지 않은 처리
        conn.execute("INSERT OR REPLACE INTO schedule_link_pending (code, at) VALUES ('G4178-MW', '2026-01-01 00:00:00')")
    a = [i for i in ac.check_items([rec()])[0] if i.get('keep') == '확인했어요']

    class D(_dt.date):
        @classmethod
        def today(cls):
            return _dt.date.today() + _dt.timedelta(days=7)
    monkeypatch.setattr(ac, 'date', D)
    b = [i for i in ac.check_items([rec()])[0] if i.get('keep') == '확인했어요']
    assert a and b and a[0]['fp'] == b[0]['fp']


# ── 시공자 바뀜 → 자동 일정 제목의 시공팀(12-02 부장님 G4344-JW '아이티 → 노성현이 캘린더엔 안 바뀜') ──
def test_swap_crew_forms():
    assert ac.swap_crew('JW 아이티 김포 LG 싱글 천2 설치', '아이티', '노성현') == 'JW 노성현 김포 LG 싱글 천2 설치'
    assert ac.swap_crew('JW 아이티(0.5) 김포 설치', '아이티', '노성현') == 'JW 노성현(0.5) 김포 설치'
    assert ac.swap_crew('MW 아이티(2)(0.5) 태현,준연 수원 설치', '김태현,김준연', '노성현') == 'MW 노성현(0.5) 수원 설치'
    assert ac.swap_crew('YG 성북 설치', '', '노성현') == 'YG 노성현 성북 설치'          # 비어 있던 시공팀
    assert ac.swap_crew('YG 노성현(0.3) 성북 설치', '노성현', '') == 'YG 성북 설치 (0.3)'
    assert ac.swap_crew('YG 바뀐 제목', '노성현', '아이티') is None                    # 자리를 못 찾으면 그대로
    assert ac.swap_crew('YG 노성현 성북', '노성현', '노성현') == 'YG 노성현 성북'


def test_after_save_retitles_untouched_auto_event_only(g):
    eid = ac.ensure(rec(crew='아이티'), 'x')['event']
    assert ' 아이티 ' in g.store[eid]['summary']
    out = ac.after_save(rec(crew='아이티'), rec(crew='노성현'), 'x', None)          # 화면 밖 저장도
    assert out['crew']['done'] == [eid] and g.store[eid]['summary'].startswith('MW 노성현 용인')
    assert not ac.view_links('G4178-MW')[0]['touched']                               # 우리가 고친 것 — '사람이 고침' 아님
    # 사람이 구글에서 제목을 고친 일정은 덮지 않음
    g.store[eid]['summary'] = 'MW 노성현 용인 사람이 고친 제목'
    out = ac.after_save(rec(crew='노성현'), rec(crew='이경택'), 'x', None)
    assert out['crew'] == {'done': [], 'kept': [eid]} and g.store[eid]['summary'] == 'MW 노성현 용인 사람이 고친 제목'


def test_plan_crew_step_only_when_crew_changes_and_linked(g):
    assert 'crew' not in ac._plan(rec(crew='아이티'), rec(crew='노성현'), None)        # 이어진 일정 없음
    ac.ensure(rec(crew='아이티'), 'x')
    assert ac._plan(rec(crew='아이티'), rec(crew='노성현'), None) == ['crew']
    assert ac._plan(rec(crew='노성현'), rec(crew='노성현'), None) == []
    assert ac._plan(rec(crew='아이티'), rec(crew=' 아이티 '), None) == []              # 제목 모양이 같으면 안 고침
