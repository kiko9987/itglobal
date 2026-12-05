"""그룹웨어 일정 > 방문 일정(12-05 1단계) — 보기만. 코스(사람마다 하루 한 줄)·확정 우선·기간 방문·날짜 확인 필요·
못 읽으면 '방문 0'처럼 보이지 않기. 이름·번호는 모두 가짜."""
import json
from datetime import date, timedelta

import pytest
from flask import Flask

import dashboard.services.visit_assignment_sync as vas
from dashboard.services import groupware as gw
from dashboard.services import gw_schedule as sc
from dashboard.services import gw_visit_schedule as vs
from dashboard.services import hr
from dashboard.services import vehicle_assign as va
from dashboard.services import visit_plan as vp
from dashboard.services.visit_canvas_sync import visit_open

STAFF = [{'code': c, 'name': n, 'slack_id': 'U' + c, 'dept': ''} for c, n in [
    ('YM', '김가람'), ('LSH', '이나래'), ('TH', '서준'), ('JK', '강해')]]
TODAY = date(2026, 12, 7)
D1 = date(2026, 12, 9)
D2 = date(2026, 12, 10)


def _lead(no, day, who='', status='방문 예약', note='천장형 실측'):
    return {'리드 No': no, '방문 예정일': day, '상태': status, '영업 담당자': who, '고객명': no + '상호',
            '고객 연락처': '010-0000-0000', '방문 주소': f'가상시 {no}로 1', '플랫폼': '홈페이지',
            '상담 내용': note, '온라인 상담자': '', '본인 방문 여부': ''}


class _FakeRedis:
    def __init__(self, done=()):
        self.done = set(done)

    def ping(self):
        return True

    def get(self, k):
        return b'1' if k.split(':', 1)[1] in self.done else None


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, va, hr):
        monkeypatch.setattr(mod, '_db', lambda: d)
        monkeypatch.setattr(mod, '_table_ready', False)
    monkeypatch.setattr(vp, '_table_ready', False)
    monkeypatch.setattr(va, 'staff', lambda: [dict(p) for p in STAFF])
    monkeypatch.setattr(vas, '_load_initial_maps',
                        lambda: ({p['code']: p['name'] for p in STAFF}, {p['name']: p['code'] for p in STAFF}))
    monkeypatch.setattr(vp, '_open_leads', lambda leads: [l for l in leads if visit_open(l, None)])
    monkeypatch.setattr(vs, '_redis', lambda: _FakeRedis())
    monkeypatch.setattr(sc, 'leave_items', lambda a, b: [{'id': 'x:1', 'name': '서준', 'what': '연차', 'start': D1.isoformat(), 'end': D1.isoformat()}])
    monkeypatch.setattr(sc, 'holidays', lambda a, b: [])
    monkeypatch.setattr(sc, 'holidays_note', lambda a, b: '')
    monkeypatch.setattr(sc, 'sat_off', lambda a, b: [])
    gw._invalidate()
    yield d
    gw._invalidate()


def _confirm(day, plan):
    with vp._conn() as conn:
        conn.execute('INSERT OR REPLACE INTO visit_plan_day (day, plan, confirmed_plan, confirmed_at) VALUES (?, ?, ?, ?)',
                     (day.isoformat(), json.dumps(plan), json.dumps(plan), '2026-12-08 17:00:00'))


def test_courses_sheet_and_none(db):
    """확정 전 날 — 시트 영업 담당자 조합대로 코스 한 줄, 담당이 없으면 그날 '배정 전' 한 줄."""
    leads = [_lead('L-1', '2026-12-09', '김가람,이나래'), _lead('L-2', '2026-12-09', '김가람,이나래'),
             _lead('L-3', '2026-12-09', '서준'), _lead('L-4', '2026-12-09'),
             _lead('L-5', '2026-12-09', '서준', status='유선 상담')]          # 가지 않은 리드는 빠짐
    out = vs.range_view(D1, D1, leads, '김가람', TODAY)
    cs = [(c['members'], c['state'], [s['lead_no'] for s in c['sites']]) for c in out['courses']]
    assert cs == [(['LSH', 'YM'], 'sheet', ['L-1', 'L-2']), (['TH'], 'sheet', ['L-3']), ([], 'none', ['L-4'])]
    assert out['me'] == 'YM'
    ppl = {p['code']: p['count'] for p in out['people']}
    assert ppl['YM'] == 1 and ppl['TH'] == 1 and ppl['JK'] == 0 and ppl[''] == 1     # 명단의 0건도, 배정 전은 '' 한 줄
    assert out['leave'][0]['name'] == '서준' and out['notes'] == [] and out['failed_days'] == []
    assert 'phone' not in out['courses'][0]['sites'][0]                                # 연락처는 싣지 않음(리드 화면에서)


def test_confirmed_plan_wins(db):
    """그룹웨어에서 확정한 날은 확정 코스 그대로 — 시트 담당자와 달라도. 사내 업무 코스는 방문 줄이 아님."""
    leads = [_lead('L-1', '2026-12-09', '서준'), _lead('L-2', '2026-12-09', '서준'), _lead('L-3', '2026-12-09')]
    _confirm(D1, {'courses': [{'members': ['JK'], 'leads': ['L-2', 'L-1'], 'memo': '오전 먼저'},
                              {'members': ['TH'], 'leads': [], 'memo': '창고 정리', 'kind': 'work'}],
                  'online': [], 'online_shared': False})
    out = vs.range_view(D1, D1, leads, '', TODAY)
    c0 = out['courses'][0]
    assert (c0['members'], c0['state'], c0['memo']) == (['JK'], 'confirmed', '오전 먼저')
    assert [s['lead_no'] for s in c0['sites']] == ['L-2', 'L-1']          # 확정한 순서
    assert c0['label']
    assert [(c['state'], [s['lead_no'] for s in c['sites']]) for c in out['courses'][1:]] == [('none', ['L-3'])]


def test_range_visit_once(db):
    """기간 방문(9~11일 중 하루) — 확정 전엔 시작 날에만(사흘 내내 가는 일로 읽히지 않게), 다른 날 확정 코스에 있으면 그날에만."""
    leads = [_lead('L-7', '2026-12-09~11', '서준')]
    out = vs.range_view(D1, date(2026, 12, 11), leads, '', TODAY)
    assert [(c['day'], c['sites'][0].get('span')) for c in out['courses']] == [('2026-12-09', '12/9~12/11')]
    _confirm(D2, {'courses': [{'members': ['TH'], 'leads': ['L-7'], 'memo': ''}], 'online': [], 'online_shared': False})
    out = vs.range_view(D1, date(2026, 12, 11), leads, '', TODAY)
    assert [(c['day'], c['state']) for c in out['courses']] == [('2026-12-10', 'confirmed')]


def test_done_flag_past_day(db):
    """지난 날 — 방문 완료한 현장도 보이고 done 표시(시트 K열 완료 표시로)."""
    leads = [_lead('L-8', '2026-12-04', '서준', note='실측 ─── [12.04 10:00 TH · 방문 완료]'),
             _lead('L-9', '2026-12-04', '서준', status='공사 확정')]
    out = vs.range_view(date(2026, 12, 4), date(2026, 12, 4), leads, '', TODAY)
    done = {s['lead_no']: s['done'] for c in out['courses'] for s in c['sites']}
    assert done == {'L-8': True, 'L-9': False}


def test_date_checks(db):
    """날짜 확인 필요 — 방문 예약만, 방문 완료 처리한 것 빼고. 못 읽음 → 앞뒤 바뀜 → 지남(최근 것부터)."""
    leads = [_lead('L-10', '-'), _lead('L-11', '2026-10-24~20'), _lead('L-12', '2026-12-01'), _lead('L-13', '2026-11-20'),
             _lead('L-14', '2026-12-20'),                                           # 앞으로의 방문 — 정상
             _lead('L-15', '2026-11-01', status='공사 확정'),                       # 공사 확정은 지난 날짜가 보통
             _lead('L-16', '2026-11-02', note='실측 ─── [11.02 10:00 TH · 방문 완료]'),
             _lead('L-17', '')]
    ch = vs.date_checks(leads, TODAY, None)
    assert [(x['lead_no'], x['kind']) for x in ch] == [('L-10', 'unread'), ('L-17', 'unread'), ('L-11', 'reversed'),
                                                       ('L-12', 'past'), ('L-13', 'past')]
    assert ch[0]['text'] == '방문 날짜를 읽지 못했어요'


def test_no_leads_is_failure(db):
    """리드 시트를 못 읽으면 '방문 0'이 아니라 실패."""
    for bad in (None, []):
        with pytest.raises(vs.LeadsUnavailable):
            vs.range_view(D1, D1, bad, '', TODAY)


def test_partial_failures_are_told(db, monkeypatch):
    """하루를 못 읽으면 그날만 failed_days + 알림 한 줄, 확정 기록·완료 여부·날짜 확인을 못 읽어도 알림(조용히 빠지지 않게)."""
    leads = [_lead('L-1', '2026-12-09', '서준'), _lead('L-2', '2026-12-10', '서준')]
    real = vs.day_courses

    def boom(day, *a, **k):
        if day == D2:
            raise RuntimeError('x')
        return real(day, *a, **k)
    monkeypatch.setattr(vs, 'day_courses', boom)
    monkeypatch.setattr(vs, '_confirmed_rows', lambda a, b, bad=None: (_ for _ in ()).throw(RuntimeError('db')))
    import dashboard.services.visit_canvas_sync as vcs
    calls = {'n': 0}
    real_open = vcs.visit_open

    def open_once(l, rc):            # 기간 전체를 한 번에 볼 때 첫 리드에서만 실패(날짜별 확인은 그대로)
        calls['n'] += 1
        if calls['n'] == 1:
            raise RuntimeError('redis')
        return real_open(l, rc)
    monkeypatch.setattr(vcs, 'visit_open', open_once)
    monkeypatch.setattr(vs, 'date_checks', lambda *a: (_ for _ in ()).throw(RuntimeError('chk')))
    out = vs.range_view(D1, D2, leads, '', TODAY)
    assert out['failed_days'] == ['2026-12-10'] and [c['day'] for c in out['courses']] == ['2026-12-09']
    assert out['checks_ok'] is False
    joined = ' '.join(out['notes'])
    assert '1일의 방문을 불러오지 못했어요' in joined and '확정한 배정을 읽지 못해' in joined and '방문 완료 여부를' in joined


def test_too_long_range(db):
    with pytest.raises(ValueError):
        vs.range_view(D1, D1 + timedelta(days=70), [_lead('L-1', '2026-12-09')], '', TODAY)


def test_api(db, monkeypatch):
    """보기는 방문 배정과 같은 사람(시공·미화 빼고), 리드 시트를 못 읽으면 503 — 빈 달력이 아니라 까닭."""
    import dashboard.blueprints.gw_schedule_more as bp
    import dashboard.blueprints.gw_vehicles as gv
    import dashboard.auth as auth
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    monkeypatch.setattr(gw, 'can_use', lambda e: True)
    monkeypatch.setattr(gw, 'DEV_PREVIEW_USERS', ())
    monkeypatch.setattr(bp, 'render_template', lambda name, **k: name)
    monkeypatch.setattr(hr, 'find_by_email', lambda e: {'name': '김가람', 'department': '영업', 'status': '재직'} if e == 'staff@example.com'
                        else {'name': '현장', 'department': '시공팀', 'status': '재직'})
    rows = {'v': [_lead('L-1', '2026-12-09', '김가람')]}
    monkeypatch.setattr(gv, '_lead_rows', lambda: rows['v'])
    app = Flask(__name__)
    app.secret_key = 'x'
    app.register_blueprint(bp.gw_schedule_more_bp)
    with app.test_client() as cl:
        with cl.session_transaction() as s:
            s['user'] = {'email': 'staff@example.com', 'permission_level': 'user'}
        assert cl.get('/schedule/visits').get_data(as_text=True) == 'gw/visit_schedule.html'
        j = cl.get('/api/schedule/visits?start=2026-12-09&end=2026-12-09').get_json()
        assert j['success'] and j['courses'][0]['members'] == ['YM']
        rows['v'] = None
        r = cl.get('/api/schedule/visits?start=2026-12-09&end=2026-12-09')
        assert r.status_code == 503 and '리드 시트를 읽지 못해' in r.get_json()['message']
        assert cl.get('/api/schedule/visits?start=2026-12-09&end=2027-03-01').status_code == 400
        assert cl.get('/schedule/bids').get_data(as_text=True) == 'gw/bid_schedule.html'     # 입찰 일정(12-05 2단계)
        with cl.session_transaction() as s:
            s['user'] = {'email': 'crew@example.com', 'permission_level': 'user'}
        assert cl.get('/api/schedule/visits?start=2026-12-09&end=2026-12-09').status_code == 403
        assert cl.get('/schedule/visits').status_code == 302
        monkeypatch.setattr(bp, '_can_view_visits', lambda: None)     # 권한 확인이 실패하면 '볼 수 없음'이 아니라 잠시 뒤 다시
        assert cl.get('/api/schedule/visits?start=2026-12-09&end=2026-12-09').status_code == 503


def test_same_people_one_course_any_order(db):
    """확정 전 날 — 같은 사람들이면 시트 담당자 칸 이름 순서가 달라도 한 막대(코스), 담당자별 숫자는 각자 1."""
    leads = [_lead('L-1', '2026-12-09', '김가람,이나래'), _lead('L-2', '2026-12-09', '이나래, 김가람'),
             _lead('L-3', '2026-12-09', '이나래,김가람')]
    out = vs.range_view(D1, D1, leads, '', TODAY)
    assert [(c['members'], len(c['sites'])) for c in out['courses']] == [(['LSH', 'YM'], 3)]
    ppl = {p['code']: p['count'] for p in out['people']}
    assert ppl['YM'] == 1 and ppl['LSH'] == 1
    assert vs.course_key(['YM', 'LSH', 'YM']) == vs.course_key(['LSH', 'YM'])


def test_course_car(db):
    """코스의 차 — 차량 배정 기록에서 어느 차, 본인 차로 간 사람. 차가 달라도 막대는 코스 하나."""
    leads = [_lead('L-1', '2026-12-04', '서준'), _lead('L-2', '2026-12-04', '서준')]
    _confirm(date(2026, 12, 4), {'courses': [{'members': ['TH', 'JK'], 'leads': ['L-1', 'L-2'], 'memo': ''}],
                                 'online': [], 'online_shared': False})
    with va._conn() as conn:
        conn.execute("INSERT INTO vehicle_assign (day, plate, people) VALUES ('2026-12-04', '12가3456', 'TH')")
        conn.execute("INSERT INTO vehicle_assign (day, plate, people) VALUES ('2026-12-04', ?, 'JK')", (va.OWN,))
    out = vs.range_view(date(2026, 12, 4), date(2026, 12, 4), leads, '', TODAY)
    assert len(out['courses']) == 1
    assert out['courses'][0]['car'] == {'cars': [{'plate': '12가3456', 'label': '12가3456'}], 'own': ['JK']}
    out = vs.range_view(D1, D1, [_lead('L-3', '2026-12-09', '서준')], '', TODAY)
    assert 'car' not in out['courses'][0]                         # 차량 배정 기록이 없는 날


def test_quiet_gaps_are_told(db, monkeypatch):
    """조용한 실패 점검(12-05) — Redis 응답 없음·확정 기록 깨짐·명단에 없는 담당자·시트 열 빠짐을 알린다."""
    class Down(_FakeRedis):
        def ping(self):
            raise ConnectionError('x')
    monkeypatch.setattr(vs, '_redis', lambda: Down())
    with vp._conn() as conn:
        conn.execute("INSERT OR REPLACE INTO visit_plan_day (day, plan, confirmed_plan) VALUES ('2026-12-09', '{}', '{깨짐')")
    out = vs.range_view(D1, D1, [_lead('L-1', '2026-12-09', '없는사람'), _lead('L-2', '2026-12-09', '서준')], '', TODAY)
    joined = ' '.join(out['notes'])
    assert '시트 표시로만 판단' in joined and '1일의 확정 배정 기록을 읽지 못해' in joined and '없는사람' in joined
    assert [(c['state'], [s['lead_no'] for s in c['sites']]) for c in out['courses']] == [('sheet', ['L-2']), ('none', ['L-1'])]
    with pytest.raises(vs.LeadsUnavailable):                      # 헤더가 바뀌어 열이 없으면 '방문 0'이 아니라 못 읽음
        vs.range_view(D1, D1, [{'리드 No': 'L-1', '상태': '방문 예약'}], '', TODAY)


# ── 차량 기록으로 순서·도착 시각(12-05) ─────────────────────────────────────────
from dashboard.services import vehicle_api_sync as vas_  # noqa: E402

PAST = date(2026, 12, 4)
PT = {'가상시 L-1로 1': (37.50, 127.00), '가상시 L-2로 1': (37.60, 127.10), '가상시 L-3로 1': (37.70, 127.20)}


@pytest.fixture
def car_db(db, monkeypatch):
    monkeypatch.setattr(vas_, '_db', lambda: db)
    monkeypatch.setattr(vas_, '_table_ready', False)
    calls = []

    def geo(addr):
        calls.append(addr)
        return PT.get(addr), ''
    monkeypatch.setattr(vas_, '_geocode', geo)
    monkeypatch.setattr(vas_, 'COMPANY_PT', (37.0, 126.0))
    leads = [_lead('L-1', '2026-12-04', '서준'), _lead('L-2', '2026-12-04', '서준'), _lead('L-3', '2026-12-04', '서준')]
    _confirm(PAST, {'courses': [{'members': ['TH', 'JK'], 'leads': ['L-1', 'L-2', 'L-3'], 'memo': ''}],
                    'online': [], 'online_shared': False})
    with va._conn() as conn:
        conn.execute("INSERT INTO vehicle_assign (day, plate, people) VALUES ('2026-12-04', '12가3456', 'TH')")
        conn.execute("INSERT INTO vehicle_assign (day, plate, people) VALUES ('2026-12-04', ?, 'JK')", (va.OWN,))
    with vas_._conn() as conn:
        conn.execute("INSERT INTO vehicle_api_days (day, synced_at, trips) VALUES ('2026-12-04', '2026-12-05 03:00:00', 4)")
        for st, end, lat, lon, commute in [('08:00', '08:40', 37.0, 126.0, 0),            # 회사 근처 → 뺌
                                           ('09:00', '09:50', 37.6001, 127.1001, 0),      # L-2 에 먼저
                                           ('11:00', '11:30', 37.5001, 127.0001, 0),      # 그다음 L-1
                                           ('13:00', '13:20', 37.5002, 127.0002, 0),      # L-1 근처 다시 섬 — 처음 시각이 도착
                                           ('18:00', '18:40', 37.70, 127.20, 1)]:         # 퇴근 운행 → 뺌
            conn.execute('INSERT INTO vehicle_trip_metrics (plate, day, start_time, end_at, to_lat, to_lon, commute) '
                         "VALUES ('12가3456', '2026-12-04', ?, ?, ?, ?, ?)", (st, f'2026-12-04 {end}:00', lat, lon, commute))
    return leads, calls


def test_arrivals_order_and_times(car_db):
    """회사 차가 선 자리와 방문지 주소 좌표를 맞춰 도착 시각 — 맞춘 것만, 시각은 지어내지 않음(L-3 는 비움)."""
    leads, calls = car_db
    r = vs.arrivals(PAST, 'L-1', leads, TODAY)
    assert r['state'] == 'ok' and r['times'] == {'L-2': '09:50', 'L-1': '11:30'}
    assert (r['matched'], r['total'], r['geo_fail']) == (2, 3, 0)
    assert sorted(calls) == sorted(PT)                             # 그 코스 방문지 주소만 물음(이름·전화 없음)
    assert 'lat' not in str(r) and '12가3456' not in str(r)        # 좌표·번호판은 내려보내지 않음


def test_arrivals_states(car_db, monkeypatch):
    """못 맞추는 까닭은 상태로 — 앞날·기록 받기 전·본인 차만·한 차 두 코스·배정 기록 없음."""
    leads, _ = car_db
    assert vs.arrivals(TODAY, 'L-1', leads, TODAY)['state'] == 'future'
    with vas_._conn() as conn:
        conn.execute("DELETE FROM vehicle_api_days")
    r = vs.arrivals(PAST, 'L-1', leads, TODAY)
    assert r['state'] == 'pending' and r['times'] == {} and '받기 전' in r['text']
    with va._conn() as conn:
        conn.execute("DELETE FROM vehicle_assign WHERE plate = '12가3456'")
    assert vs.arrivals(PAST, 'L-1', leads, TODAY)['state'] == 'own'
    with va._conn() as conn:
        conn.execute("DELETE FROM vehicle_assign")
    assert vs.arrivals(PAST, 'L-1', leads, TODAY)['state'] == 'no_car'
    _confirm(PAST, {'courses': [{'members': ['TH'], 'leads': ['L-1'], 'memo': ''},
                                {'members': ['JK'], 'leads': ['L-2', 'L-3'], 'memo': ''}], 'online': [], 'online_shared': False})
    with va._conn() as conn:
        conn.execute("INSERT INTO vehicle_assign (day, plate, people) VALUES ('2026-12-04', '12가3456', 'TH,JK')")
    assert vs.arrivals(PAST, 'L-1', leads, TODAY)['state'] == 'shared'
    with pytest.raises(vs.CourseNotFound):
        vs.arrivals(PAST, 'L-9', leads, TODAY)


def test_match_stops_radius():
    """반경 밖은 짝 없음, 좌표 없는 방문지는 건너뜀, 한 정차는 한 방문지에만."""
    stops = [{'end_at': '2026-12-04 10:00:00', 'lat': 37.5, 'lon': 127.0}]
    assert vs.match_stops([('A', (37.51, 127.0)), ('B', None)], stops) == {}           # 약 1.1km
    assert vs.match_stops([('A', (37.5005, 127.0)), ('B', (37.5001, 127.0))], stops) == {'B': '10:00'}


def test_month_reads_name_maps_once(db, monkeypatch):
    """한 달 보기에서 직원 이름 표(users.db)는 한 번만 — 날마다 다시 읽던 것(12-05)."""
    n = {'maps': 0}
    real = vas._load_initial_maps

    def counted():
        n['maps'] += 1
        return real()
    monkeypatch.setattr(vas, '_load_initial_maps', counted)
    leads = [_lead(f'L-{i}', (date(2026, 12, 1) + timedelta(days=i % 28)).isoformat(), '서준') for i in range(60)]
    vs.range_view(date(2026, 11, 30), date(2027, 1, 10), leads, '', TODAY)
    assert n['maps'] == 1


def test_arrivals_api(car_db, monkeypatch):
    import dashboard.blueprints.gw_schedule_more as bp
    import dashboard.blueprints.gw_vehicles as gv
    import dashboard.auth as auth
    leads, _ = car_db
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    monkeypatch.setattr(gw, 'can_use', lambda e: True)
    monkeypatch.setattr(gw, 'DEV_PREVIEW_USERS', ())
    monkeypatch.setattr(bp, '_can_view_visits', lambda: True)
    monkeypatch.setattr(gv, '_lead_rows', lambda: leads)
    monkeypatch.setattr(vs, 'date', type('D', (date,), {'today': classmethod(lambda c: TODAY)}))
    app = Flask(__name__)
    app.secret_key = 'x'
    app.register_blueprint(bp.gw_schedule_more_bp)
    with app.test_client() as cl:
        with cl.session_transaction() as s:
            s['user'] = {'email': 'staff@example.com', 'permission_level': 'user'}
        j = cl.get('/api/schedule/visits/arrivals?day=2026-12-04&lead=L-1').get_json()
        assert j['success'] and j['times'] == {'L-2': '09:50', 'L-1': '11:30'}
        assert cl.get('/api/schedule/visits/arrivals?day=x&lead=L-1').status_code == 400
        assert cl.get('/api/schedule/visits/arrivals?day=2026-12-04&lead=L-9').status_code == 404


def test_arrivals_geo_error_is_not_zero(car_db, monkeypatch):
    """주소 검색 오류로 하나도 못 맞추면 'ok · 0곳'이 아니라 geo_error(다시 열면 다시 찾음)."""
    leads, _ = car_db
    monkeypatch.setattr(vas_, '_geocode', lambda addr: (None, '카카오 일시 오류'))
    r = vs.arrivals(PAST, 'L-1', leads, TODAY)
    assert r['state'] == 'geo_error' and r['times'] == {} and r['geo_error'] == 3


def test_arrivals_quiet_gaps(car_db, monkeypatch):
    """조용한 실패 점검(12-05 2차) — 받는 기간 지난 날·이 차 받기 오류·도착 좌표 빈 운행·차량 배정 못 읽음."""
    leads, _ = car_db
    old = [_lead('L-1', '2026-12-04', '서준'), _lead('L-2', '2026-12-04', '서준'), _lead('L-3', '2026-12-04', '서준')]
    with vas_._conn() as conn:
        conn.execute("DELETE FROM vehicle_api_days")
    assert vs.arrivals(PAST, 'L-1', old, date(2026, 12, 20))['state'] == 'no_record'
    with vas_._conn() as conn:
        conn.execute("INSERT INTO vehicle_api_days (day, synced_at, trips, error) VALUES ('2026-12-04', '2026-12-05 03:00:00', 4, '12가3456: 시간 초과')")
        conn.execute("UPDATE vehicle_trip_metrics SET to_lat = NULL, to_lon = NULL WHERE start_time = '09:00'")
        conn.execute("UPDATE vehicle_trip_metrics SET from_lat = 37.6001, from_lon = 127.1001 WHERE start_time = '11:00'")
    r = vs.arrivals(PAST, 'L-1', leads, TODAY)
    assert r['times'] == {'L-2': '09:50', 'L-1': '11:30'}                  # 빈 끝 좌표는 다음 운행 출발점으로
    assert any('오류' in w for w in r['warn'])
    with vas_._conn() as conn:
        conn.execute("UPDATE vehicle_trip_metrics SET from_lat = NULL WHERE start_time = '11:00'")
    r = vs.arrivals(PAST, 'L-1', leads, TODAY)
    assert 'L-2' not in r['times'] and any('도착 위치가 없는 운행이 1건' in w for w in r['warn'])
    monkeypatch.setattr(vs, '_car_rows', lambda a, b: (_ for _ in ()).throw(RuntimeError('db')))
    assert vs.arrivals(PAST, 'L-1', leads, TODAY)['state'] == 'car_error'     # '배정 기록 없음'이 아니라 못 읽음


def test_match_stops_second_stop_near_matched_site():
    """이미 맞춘 방문지 근처에 다시 선 것은 가까운 다른 방문지 도착으로 잡지 않음."""
    stops = [{'end_at': '2026-12-04 10:00:00', 'lat': 37.5, 'lon': 127.0},
             {'end_at': '2026-12-04 13:00:00', 'lat': 37.5005, 'lon': 127.0}]
    assert vs.match_stops([('A', (37.5, 127.0)), ('B', (37.5015, 127.0))], stops) == {'A': '10:00'}
