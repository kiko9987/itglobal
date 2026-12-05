"""그룹웨어 일정 > 입찰 일정(12-05 2단계) — 표시한 공고만 마감일에, 입찰 불가능 탭으로 간 공고는 빼고 수만 알림."""
import json
from datetime import date, datetime

import pytest
from flask import Flask

from dashboard.services import g2b_bids as g
from dashboard.services import groupware as gw
from dashboard.services import gw_bid_schedule as bs
from dashboard.services import gw_schedule as sc

NOW = datetime(2026, 12, 6, 9, 0)
D1, D2 = date(2026, 11, 29), date(2027, 1, 9)


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(g, '_db', lambda: d)
    monkeypatch.setattr(g, '_table_ready', False)
    monkeypatch.setattr(g, '_profile_cache', {'at': 0.0, 'val': None})
    monkeypatch.setattr(sc, 'holidays', lambda a, b: [{'day': '2026-12-25', 'name': '성탄절'}])
    monkeypatch.setattr(sc, 'holidays_note', lambda a, b: '')
    return d


def _bid(no, close, mark='review', category=g.ELIGIBLE, rules=(), raw=None, **kw):
    row = {'bid_no': no, 'title': f'{no} 냉난방 공사', 'org': '경기도김포교육지원청', 'demand_org': '김포OO초',
           'close_at': close, 'open_at': close, 'category': category, 'mark': mark,
           'mark_by': '고광일' if mark else '', 'mark_at': '2026-12-05 10:00:00' if mark else '',
           'excl_rules': json.dumps([{'code': c, 'why': f'{c} 사유'} for c in rules]),
           'reason': '' if category == g.ELIGIBLE else '김포 업체 참가 불가(지역 제한)',
           'raw': json.dumps(raw if raw is not None else {'bidQlfctRgstDt': '2026-12-08 18:00:00',
                                                          'dcmtgOprtnDt': '2026-12-07 14:00', 'dcmtgOprtnPlce': '본관 2층'}),
           'price': 58208182, 'detail_url': 'https://www.g2b.go.kr/x', 'first_seen': '2026-12-01', 'updated_at': '2026-12-01'}
    row.update(kw)
    with g._conn() as conn:
        cols = ','.join(row)
        conn.execute(f'INSERT INTO g2b_bids ({cols}) VALUES ({",".join("?" * len(row))})', tuple(row.values()))


def test_only_marked_eligible_on_close_day(db):
    _bid('J1', '2026-12-09 10:00', mark='join')
    _bid('R1', '2026-12-09 09:00', mark='review')
    _bid('N1', '2026-12-09 11:00', mark='')            # 표시 안 함 — 달력에 없음
    _bid('S1', '2026-12-09 11:00', mark='skip')        # 안 함 — 달력에 없음
    _bid('X1', '2027-02-01 11:00', mark='join')        # 기간 밖
    _bid('O1', '2026-12-01 16:00', mark='join')        # 마감 지난 공고도 그 날에(지난 달 보기)
    out = bs.range_view(D1, D2, now=NOW)
    by = {b['bid_no']: b for b in out['bids']}
    assert sorted(by) == ['J1', 'O1', 'R1']
    j = by['J1']
    assert j['day'] == '2026-12-09' and j['close_hm'] == '10:00' and j['mark_label'] == '참여' and not j['closed']
    assert j['qual_at'] == '2026-12-08 18:00' and j['briefing_at'] == '2026-12-07 14:00' and j['briefing_place'] == '본관 2층'
    assert j['mark_by'] == '고광일' and by['O1']['closed']
    assert 'raw' not in j and 'ours' not in j            # 화면에 쓰는 것만
    assert out['holidays'] == [{'day': '2026-12-25', 'name': '성탄절'}]
    assert out['blocked'] == [] and out['undated'] == 0 and out['notes'] == [] and out['rules_off'] == []


def test_blocked_tab_bids_left_out_but_counted(db):
    """입찰 불가능 탭으로 간 공고(기본 분류 불가 · 켠 제외 규칙에 걸림)는 표시했어도 올리지 않고 따로 알린다."""
    _bid('A1', '2026-12-09 10:00', mark='join')
    _bid('B1', '2026-12-09 10:00', mark='join', category=g.OTHER)
    _bid('C1', '2026-12-10 10:00', mark='review', rules=('credit_rating',))
    out = bs.range_view(D1, D2, now=NOW)
    assert [b['bid_no'] for b in out['bids']] == ['A1']
    blocked = {x['bid_no']: x for x in out['blocked']}
    assert sorted(blocked) == ['B1', 'C1']
    assert '지역 제한' in blocked['B1']['reason'] and 'credit_rating 사유' in blocked['C1']['reason']
    assert blocked['C1']['day'] == '2026-12-10' and blocked['C1']['mark_label'] == '검토 중'
    # 입찰 공고 화면에서 그 조건을 풀어 두었으면(같은 뜻의 hide) 올라오고, 풀어 둔 조건 이름을 알린다
    out2 = bs.range_view(D1, D2, hide=['delivery_record'], now=NOW)
    assert sorted(b['bid_no'] for b in out2['bids']) == ['A1', 'C1']
    assert [x['bid_no'] for x in out2['blocked']] == ['B1']
    assert out2['rules_off'] == ['신용등급 미달']


def test_same_rule_as_bids_page(db):
    """판정은 입찰 공고 화면과 같은 함수 — 그 화면 '입찰 가능' 탭(마감 지난 것 포함)에 있는 표시 공고 = 달력의 공고."""
    _bid('A1', '2026-12-09 10:00', mark='join')
    _bid('C1', '2026-12-10 10:00', mark='review', rules=('delivery_record',))
    _bid('D1', '2026-12-11 10:00', mark='review', category=g.LICENSE_ONLY)
    for hide in (None, [], ['credit_rating']):
        page = {x['bid_no'] for x in g.list_bids(g.ELIGIBLE, include_closed=True, hide=hide)['items'] if x['mark'] in ('review', 'join')}
        cal = {b['bid_no'] for b in bs.range_view(D1, D2, hide=hide, now=NOW)['bids']}
        assert page == cal


def test_undated_and_broken_are_told(db, monkeypatch):
    _bid('U1', '', mark='join')
    _bid('A1', '2026-12-09 10:00', mark='join')
    _bid('Z1', '2026-12-09 11:00', mark='join')
    real = g._view

    def view(r, now_s):
        if r['bid_no'] == 'Z1':
            raise ValueError('깨진 값')
        return real(r, now_s)
    monkeypatch.setattr(g, '_view', view)
    out = bs.range_view(D1, D2, now=NOW)
    assert [b['bid_no'] for b in out['bids']] == ['A1']
    assert out['undated'] == 1
    assert any('1건을 읽지 못해' in n for n in out['notes'])


def test_date_only_close_and_empty_raw(db):
    """공동주택처럼 시각 없이 날짜만 있거나 raw 가 비어도 — 줄은 놓고 빈 칸은 비움."""
    _bid('K1', '2026-12-09', mark='join', raw={}, open_at='')
    b = bs.range_view(D1, D2, now=NOW)['bids'][0]
    assert b['day'] == '2026-12-09' and b['close_hm'] == '' and b['qual_at'] == '' and b['briefing_at'] == '' and b['open_at'] == ''


def test_holiday_failure_is_a_note(db, monkeypatch):
    def boom(a, b):
        raise RuntimeError('x')
    monkeypatch.setattr(sc, 'holidays', boom)
    out = bs.range_view(D1, D2, now=NOW)
    assert out['holidays'] == [] and any('쉬는 날' in n for n in out['notes'])


def test_too_long_range(db):
    with pytest.raises(ValueError):
        bs.range_view(D1, date(2027, 3, 1), now=NOW)


def test_api(db, monkeypatch):
    """보는 사람은 입찰 공고 화면과 같게(사무실 직원), off = 입찰 공고 화면에서 끈 조건(같은 함수로 읽음)."""
    import dashboard.blueprints.gw_schedule_more as bp
    import dashboard.auth as auth
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    monkeypatch.setattr(gw, 'can_use', lambda e: True)
    monkeypatch.setattr(gw, 'DEV_PREVIEW_USERS', ())
    monkeypatch.setattr(bp, 'render_template', lambda name, **k: name)
    _bid('A1', '2026-12-09 10:00', mark='join')
    _bid('C1', '2026-12-10 10:00', mark='review', rules=('credit_rating',))
    app = Flask(__name__)
    app.secret_key = 'x'
    app.register_blueprint(bp.gw_schedule_more_bp)
    with app.test_client() as cl:
        with cl.session_transaction() as s:
            s['user'] = {'email': 'staff@example.com', 'permission_level': 'user'}
        assert cl.get('/schedule/bids').get_data(as_text=True) == 'gw/bid_schedule.html'
        j = cl.get('/api/schedule/bids?start=2026-11-29&end=2027-01-09').get_json()
        assert j['success'] and [b['bid_no'] for b in j['bids']] == ['A1'] and [x['bid_no'] for x in j['blocked']] == ['C1']
        j = cl.get('/api/schedule/bids?start=2026-11-29&end=2027-01-09&off=credit_rating').get_json()
        assert sorted(b['bid_no'] for b in j['bids']) == ['A1', 'C1'] and j['rules_off'] == ['신용등급 미달']
        assert cl.get('/api/schedule/bids?start=2026-12-09&end=2027-03-01').status_code == 400
        assert cl.get('/api/schedule/bids?start=2026-13-01').status_code == 400
        assert cl.get('/schedule/whatever').headers['Location'].endswith('/schedule')
        monkeypatch.setattr(bs, 'range_view', lambda *a, **k: (_ for _ in ()).throw(RuntimeError('db')))
        r = cl.get('/api/schedule/bids?start=2026-12-01&end=2026-12-31')
        assert r.status_code == 500 and '불러오지 못했어요' in r.get_json()['message']
        with cl.session_transaction() as s:   # 현장 세션 — 화면·자료 모두 막음
            s['user'] = {'email': 'crew@example.com', 'permission_level': 'user', 'gw_field': True}
        assert cl.get('/schedule/bids').status_code == 302
        assert cl.get('/api/schedule/bids?start=2026-12-01&end=2026-12-31').status_code == 403


def test_odd_close_format_still_placed_or_counted(db):
    """0 없는 날짜·점 구분도 그날에 놓고, 못 읽는 값은 '입찰 가능'인 것만 세어 알림(불가능 공고는 세지 않음)."""
    _bid('P1', '2026-12-9 9:00', mark='join')
    _bid('P2', '2026.12.10', mark='review')
    _bid('P3', '2027-02-9 10:00', mark='join')                    # 기간 밖 — 세지도 않음
    _bid('U1', '마감 미정', mark='join')
    _bid('U2', '', mark='join', category=g.OTHER)                 # 불가능 — 안내 수에 넣지 않음
    out = bs.range_view(D1, D2, now=NOW)
    by = {b['bid_no']: b for b in out['bids']}
    assert sorted(by) == ['P1', 'P2']
    assert by['P1']['day'] == '2026-12-09' and by['P1']['close_hm'] == '09:00'
    assert by['P2']['day'] == '2026-12-10' and by['P2']['close_hm'] == ''
    assert out['undated'] == 1 and out['blocked'] == []
