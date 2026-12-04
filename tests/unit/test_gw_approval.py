"""그룹웨어 결재함·플렉스 보관함(2026-11-10) — 권한·상자·처리 단추(슬랙과 같은 함수)·보관함 가져오기."""
import json

import pytest
from cryptography.fernet import Fernet
from flask import Flask

from dashboard.services import e_approval as ea
from dashboard.services import groupware as gw
from dashboard.services import gw_approval as ga
from dashboard.services import gw_login
from dashboard.services import hr

KIKO, JW, MW = 'U04UL2ZLJAX', 'U051ENK8AAY', 'UMW'


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, gw_login, ea):
        monkeypatch.setattr(mod, '_db', lambda: d)
        if hasattr(mod, '_table_ready'):
            monkeypatch.setattr(mod, '_table_ready', False)
    monkeypatch.setattr(ga, '_db', lambda: d)
    monkeypatch.setattr(ga, '_archive_ready', False)
    # 슬랙 신원 확인(2026-11-13) — 테스트에선 슬랙 디렉터리 = 인사카드 slack_id 로 흉내
    from dashboard.services import gw_approval as _ga
    _ga._SID_CACHE.clear()
    monkeypatch.setattr(_ga, '_lookup_slack_id', lambda email: (hr.find_by_email(email) or {}).get('slack_id') or '')
    for k in ('EAPPROVAL_EXECUTOR_DM_IDS', 'EAPPROVAL_APPROVER_IDS', 'EAPPROVAL_FINAL_APPROVER_IDS',
              'EAPPROVAL_N_EXECUTOR_IDS', 'SLACK_SETTLEMENT_CHECKER_ID', 'SLACK_SETTLEMENT_CHECKER_EMAIL',
              'EAPPROVAL_FINAL_ENABLED'):
        monkeypatch.delenv(k, raising=False)
    monkeypatch.setenv('GW_HR_KEY', Fernet.generate_key().decode())
    gw._invalidate()
    for fid, name, email, sid in (('K', '고광일', 'kiko@itg-aircon.com', KIKO), ('M', '박민우', 'mw@itg-aircon.com', MW),
                                  ('O', '김다른', 'other@itg-aircon.com', 'UOTHER'), ('N', '이연결없음', 'none@itg-aircon.com', '')):
        hr.upsert_from_flex({'flex_id': fid, 'name': name, 'status': '재직', 'login_email': email, 'work_email': email,
                             'slack_id': sid}, [])
    yield d
    gw._invalidate()


def _approval(d, status, requester, name='박민우', form='fund', amount=550000, extra=None, account='110-123-456789'):
    with d._get_connection() as conn:
        ea._ensure_tables(conn)
        cur = conn.execute('INSERT INTO approvals (form, requester_id, requester_name, status, amount, grn, partner, account, '
                           "project_code, content, card_channel, card_ts, extra) VALUES (?,?,?,?,?, 'G', '알만상사', ?, 'G4266-MJ', "
                           "'배관 자재', 'C1', '1700000000.123456', ?)",
                           (form, requester, name, status, amount, account, json.dumps(extra or {}, ensure_ascii=False)))
        conn.commit()
        return cur.lastrowid


def test_viewer_boxes_and_permissions(db):
    mine = _approval(db, ea.PENDING, MW)
    other = _approval(db, ea.PENDING, 'UOTHER', '김다른')
    k, m, o = ga.viewer('kiko@itg-aircon.com'), ga.viewer('mw@itg-aircon.com'), ga.viewer('other@itg-aircon.com')
    assert k['see_all'] and not m['see_all'] and m['linked']
    assert not ga.viewer('none@itg-aircon.com')['linked']

    kl = ga.list_docs(k, box='todo')
    assert [i['id'] for i in kl['items']] == [other, mine] and kl['counts'] == {'todo': 2, 'mine': 0, 'all': 2}
    assert all(i['my_turn'] for i in kl['items'])
    ml = ga.list_docs(m, box='mine')
    assert [i['id'] for i in ml['items']] == [mine] and 'all' not in ml['counts']
    assert ga.list_docs(m, box='all')['box'] == 'todo'                 # 전체는 결재선 사람만
    assert ga.list_docs(k, box='all', q='알만')['items'] and not ga.list_docs(k, box='all', q='없는말')['items']
    assert ga.list_docs(k, box='all', status='done')['items'] == []

    assert ga.detail(other, m) is None                                 # 남의 결재는 못 봄
    d = ga.detail(mine, m)
    assert d['amount'] == 550000 and any(f['label'] == '계좌번호' and f['value'] == '110-123-456789' for f in d['fields'])
    assert [a['key'] for a in d['actions']] == ['cancel']               # 요청자: 취소만
    kd = ga.detail(mine, k)
    assert [a['key'] for a in kd['actions']] == ['approve', 'reject', 'revise', 'cancel']
    assert kd['slack_link'].endswith('/archives/C1/p1700000000123456')
    assert ga.detail(o and other, o)['actions'] == [{'key': 'cancel', 'label': '요청 취소', 'needs_reason': False, 'primary': False}]


def test_form_fields_and_secret(db):
    aid = _approval(db, ea.PENDING, MW, form='expense', amount=33000,
                    extra={'title': '개인경비', 'f': {'reason': '주차비', 'amount': '33000', 'bank': '신한은행', 'account': '110-1'}})
    k = ga.viewer('kiko@itg-aircon.com')
    labels = {f['label']: f['value'] for f in ga.detail(aid, k)['fields']}
    assert any('계좌' in l for l in labels) and '110-1' in labels.values()


def test_act_calls_same_slack_function(db, monkeypatch):
    from dashboard.blueprints import slack_eapproval as se
    calls = []
    monkeypatch.setattr(se, 'apply_action', lambda a, aid, uid, reason='', expected_rev=None:
                        calls.append((a, aid, uid, reason, expected_rev)) or None)
    aid = _approval(db, ea.PENDING, MW)
    k = ga.viewer('kiko@itg-aircon.com')
    assert ga.act(aid, 'approve', k, rev=0) is None and calls[-1] == ('approve', aid, KIKO, '', 0)
    # 판 번호 없는 옛 화면의 승인은 거절(11-14) — 반려·수정 요청은 판 번호 없어도 됨
    assert '새로 고친' in ga.act(aid, 'approve', k) and len(calls) == 1
    assert ga.act(aid, 'reject', k, '  ') == '사유를 적어 주세요.' and len(calls) == 1
    assert ga.act(aid, 'reject', k, '증빙 없음') is None and calls[-1][3] == '증빙 없음'
    assert ga.act(aid, 'hack', k) == '알 수 없는 처리입니다.'
    assert '슬랙 계정' in ga.act(aid, 'approve', ga.viewer('none@itg-aircon.com'), rev=0)


def test_flex_archive_import_mask_and_scope(db, tmp_path):
    exp = tmp_path / 'flex_workflow_export_20261101.json'
    exp.write_text(json.dumps({'exported_at': '2026-11-01', 'count': 3, 'docs': [
        {'c': '2026-1001', 't': '자금집행요청(전자계산서용)', 's': 'DONE', 'w': '박민우', 'at': '2026-10-01T01:00:00Z',
         'up': '2026-10-01T02:00:00Z', 'att': 1, 'memo': '자재 대금',
         'f': {'총 금액(VAT포함)': '1,100,000', '프로젝트 코드': 'G4100-MW', '상호명': '알만상사', '계좌번호': '110-1'}},
        {'c': '2026-1002', 't': '2026년 06월 법인카드지출결의서_황샛별 매니저', 's': 'DECLINED', 'w': '황샛별',
         'at': '2026-06-30T01:00:00Z', 'up': '', 'att': 0, 'memo': '',
         'f': {'카드번호': '1234-5678-9012-3456', '청구 금액': '50000'}},
        {'c': '2026-1003', 't': 'R계약서 작성 요청', 's': 'IN_PROGRESS', 'w': '김다른', 'at': '2026-09-01T01:00:00Z',
         'up': '', 'att': 0, 'memo': '', 'f': {}},
    ]}, ensure_ascii=False), encoding='utf-8')
    assert ga.latest_export(str(tmp_path)) == str(exp)
    out = ga.import_flex_export(str(exp))
    assert out['blocked'] and out['no_card_writers'] == ['황샛별']           # 인사카드 없는 작성자 → 안 씀(5차 #9)
    assert ga.list_docs(ga.viewer('kiko@itg-aircon.com'), box='all')['flex_total'] == 0
    out = ga.import_flex_export(str(exp), allow_no_card=True)              # 확인 뒤 허용
    assert out['count'] == 3 and out['by_status'] == {'완료': 1, '반려': 1, '진행 중(플렉스)': 1}
    ga.import_flex_export(str(exp), allow_no_card=True)                    # 다시 돌려도 3건
    # 옛 문서는 이름 + 본인 근무 기간으로 묶는다(11-14) — 입사일 있는 카드여야 본인 문서가 보인다
    with db._get_connection() as conn:
        conn.execute("UPDATE hr_people SET hire_date='2024-01-02' WHERE name='박민우'")
        conn.commit()
    k, m = ga.viewer('kiko@itg-aircon.com'), ga.viewer('mw@itg-aircon.com')
    all_ = ga.list_docs(k, box='all')
    assert all_['flex_total'] == 3 and {i['form_label'] for i in all_['items']} == {
        '자금집행요청(전자계산서용)', '법인카드 지출결의', '계약서 작성 요청'}
    first = [i for i in all_['items'] if i['doc_no'] == '2026-1001'][0]
    assert first['amount'] == 1100000 and first['project_code'] == 'G4100-MW' and '알만상사' in first['what']
    card = ga.archive_detail('2026-1002', k)
    assert {'label': '카드번호', 'value': '****-3456'} in card['fields']    # 카드번호 뒤 4자리만
    assert [i['doc_no'] for i in ga.list_docs(m, box='mine')['items']] == ['2026-1001']   # 본인 것만
    assert ga.archive_detail('2026-1002', m) is None
    assert ga.list_docs(k, box='all', q='알만')['total'] == 1
    assert ga.list_docs(k, box='all', form='flex:법인카드 지출결의')['total'] == 1
    assert ga.list_docs(k, box='all', date_from='2026-09-01', date_to='2026-10-01')['total'] == 2


@pytest.fixture
def client(db, monkeypatch):
    import dashboard.auth as auth
    from flask import Blueprint, session
    real = auth._validate_session
    monkeypatch.setattr(auth, '_validate_session',
                        lambda require_admin=False: real(require_admin) if session.get('user', {}).get('gw_field') else None)
    from dashboard.blueprints.groupware import groupware_bp
    from dashboard.blueprints.hr import hr_bp
    from dashboard.blueprints.gw_approval import gw_approval_bp
    app = Flask('t')
    app.secret_key = 't'
    for bp in (groupware_bp, hr_bp, gw_approval_bp):
        app.register_blueprint(bp)
    a = Blueprint('auth', __name__)
    a.add_url_rule('/login', 'login_page', lambda: 'login')
    app.register_blueprint(a)
    gw.set_open_all(True, 'kiko@itg-aircon.com')
    hr.upsert_from_flex({'flex_id': 'F', 'name': '김현장', 'status': '재직', 'access': 'field', 'slack_id': 'UF'}, [])
    return app.test_client()


def test_api_list_detail_act_export_and_field_blocked(client, db, monkeypatch):
    from dashboard.blueprints import slack_eapproval as se
    seen = []
    monkeypatch.setattr(se, 'apply_action', lambda a, aid, uid, reason='', expected_rev=None: seen.append(expected_rev))
    aid = _approval(db, ea.PENDING, MW)
    with client.session_transaction() as s:
        s['user'] = {'email': 'kiko@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
    j = client.get('/api/approval/list?box=todo').get_json()
    assert j['success'] and j['items'][0]['id'] == aid and j['see_all']
    doc = client.get(f'/api/approval/{aid}').get_json()['doc']
    assert doc['actions'][0]['key'] == 'approve' and doc['rev'] == 0
    r = client.post(f'/api/approval/{aid}/act', json={'action': 'approve'})   # 판 번호 없음(옛 화면) → 거절
    assert r.status_code == 409 and '새로 고친' in r.get_json()['message'] and not seen
    for bad in ('0', True, -1, 1.5):   # 숫자 아닌 값은 판 번호 없음과 같다
        assert client.post(f'/api/approval/{aid}/act', json={'action': 'approve', 'rev': bad}).status_code == 409
    r = client.post(f'/api/approval/{aid}/act', json={'action': 'approve', 'rev': doc['rev']})
    assert r.status_code == 200 and r.get_json()['success'] and seen == [0]
    assert client.post(f'/api/approval/{aid}/act', json={'action': 'reject'}).status_code == 409   # 사유 없음
    x = client.get('/api/approval/export.xlsx?box=all')
    assert x.status_code == 200 and x.data[:2] == b'PK'

    with client.session_transaction() as s:
        s['user'] = {'email': 'other@itg-aircon.com', 'name': '김다른', 'permission_level': 'editor'}
    assert client.get(f'/api/approval/{aid}').status_code == 404

    tok = gw_login.issue('UF').rsplit('/', 1)[1]
    with client.session_transaction() as s:
        s.clear()
    client.get(f'/gw/login/{tok}')
    assert client.get('/approval').headers['Location'].endswith('/home')            # 현장은 결재함 X
    assert client.get('/api/approval/list').status_code == 403


# ── 12-04 플렉스 옛 문서를 결재함 목록에 섞기 ─────────────────────────
def _flex(d, doc_no, writer, at, form='자금집행요청', status='완료', title=None, amount=0, fields=None, partner=''):
    with ga._aconn() as conn:
        conn.execute('INSERT INTO flex_approval_archive (doc_no, title, form, status, writer, created_at, amount, partner, fields) '
                     'VALUES (?,?,?,?,?,?,?,?,?)',
                     (doc_no, title or form, form, status, writer, at, amount, partner,
                      json.dumps(fields or {}, ensure_ascii=False)))


def _hire(d, name, hire, resign='', birth=''):
    with d._get_connection() as conn:
        conn.execute('UPDATE hr_people SET hire_date=?, resign_date=?, birth_date=? WHERE name=?', (hire, resign, birth, name))
        conn.commit()


def _set_created(d, aid, at):
    with d._get_connection() as conn:
        conn.execute('UPDATE approvals SET created_at=? WHERE id=?', (at, aid))
        conn.commit()


def test_merged_list_mixes_flex_by_date_but_not_in_todo(db):
    _hire(db, '박민우', '2024-01-02')
    new = _approval(db, ea.PENDING, MW)
    old = _approval(db, ea.DONE, MW)
    _set_created(db, new, '2026-11-20 10:00:00')
    _set_created(db, old, '2026-11-05 09:00:00')
    _flex(db, 'F-1', '박민우', '2026-11-10 01:00')                # 한국 시각 11-10 10:00 — 두 결재 사이
    _flex(db, 'F-2', '김다른', '2026-11-25 01:00', status='반려')   # 남의 문서(가장 최근)
    k, m = ga.viewer('kiko@itg-aircon.com'), ga.viewer('mw@itg-aircon.com')

    al = ga.list_docs(k, box='all')
    assert [(i['src'], i['id']) for i in al['items']] == [('flex', 'F-2'), ('ea', new), ('flex', 'F-1'), ('ea', old)]
    assert al['total'] == 4 and al['counts']['all'] == 4 and al['flex_total'] == 2 and not al['has_more']
    f1 = al['items'][2]
    assert f1['created_at'] == '2026-11-10 10:00' and f1['status'] == 'done' and f1['status_label'] == '완료'
    assert f1['requester'] == '박민우' and not f1['my_turn'] and f1['form'] == 'flex:자금집행요청'

    td = ga.list_docs(k, box='todo')                               # 내 차례엔 안 섞임
    assert [i['src'] for i in td['items']] == ['ea'] and td['flex_total'] == 0 and td['total'] == 1

    ml = ga.list_docs(m, box='mine')                               # 본인 것만 — 남의 플렉스 문서는 없다
    assert [(i['src'], i['id']) for i in ml['items']] == [('ea', new), ('flex', 'F-1'), ('ea', old)]
    assert ml['counts'] == {'todo': 0, 'mine': 3} and 'all' not in ml['counts']
    assert ga.list_docs(m, box='all')['box'] == 'todo'             # 전체는 결재선 사람만(그대로)
    # 결재선 사람의 '내가 올린 결재'도 본인 이름 문서만 — 전부 보는 권한은 '전체'에서만
    assert ga.list_docs(k, box='mine')['total'] == 0


def test_merged_list_never_shows_other_peoples_flex_docs(db):
    """합친 뒤에도 남의 옛 결재가 안 보인다 — 이름 다름·근무 기간 밖·동명이인 겹침·이름 없음·검색·양식 필터 모두."""
    _hire(db, '박민우', '2025-03-01', birth='1990-01-01')
    hr.upsert_from_flex({'flex_id': 'M0', 'name': '박민우', 'status': '퇴사', 'login_email': 'old@itg-aircon.com',
                         'work_email': 'old@itg-aircon.com', 'slack_id': 'UOLD'}, [])
    with db._get_connection() as conn:   # 생년월일이 다른 동명이인(먼저 다니다 퇴사)
        conn.execute("UPDATE hr_people SET hire_date='2023-01-01', resign_date='2025-03-31', birth_date='1980-05-05' "
                     "WHERE login_email='old@itg-aircon.com'")
        conn.commit()
    _flex(db, 'OLD-1', '박민우', '2024-06-01 01:00', fields={'상호명': '비밀상사'})   # 옛 박민우 것(내 입사 전)
    _flex(db, 'MIX-1', '박민우', '2025-03-15 01:00', fields={'상호명': '비밀상사'})   # 둘이 겹쳐 다닌 날 — 누구 것인지 모름
    _flex(db, 'ME-1', '박민우', '2025-06-01 01:00', fields={'상호명': '비밀상사'})    # 내 것
    _flex(db, 'OTH-1', '김다른', '2025-06-02 01:00', fields={'상호명': '비밀상사'})   # 이름 다름
    _flex(db, 'NON-1', '', '2025-06-03 01:00', fields={'상호명': '비밀상사'})         # 작성자 빈 문서
    m = ga.viewer('mw@itg-aircon.com')
    assert not m['see_all']

    def docs(v, **kw):
        return sorted(i['id'] for i in ga.list_docs(v, **kw)['items'] if i['src'] == 'flex')
    for box in ('mine', 'all', 'todo', 'nope'):
        for kw in ({}, {'q': '비밀상사'}, {'q': '박민우'}, {'form': 'flex:*'}, {'form': 'fund'}, {'form': 'flex:자금집행요청'},
                   {'status': 'done'}, {'date_from': '2020-01-01', 'date_to': '2030-01-01'}):
            got = docs(m, box=box, **kw)
            assert got in ([], ['ME-1']), (box, kw, got)
    assert docs(m, box='mine') == ['ME-1'] and ga.list_docs(m, box='mine')['counts']['mine'] == 1
    assert ga.list_docs(m, box='mine')['flex_forms'] == [] and ga.list_docs(m, box='mine')['has_flex']
    for no in ('OLD-1', 'MIX-1', 'OTH-1', 'NON-1'):
        assert ga.archive_detail(no, m) is None
    assert ga.archive_detail('ME-1', m)['src'] == 'flex'

    # 인사카드 없는 사람(이름 없음)·슬랙 미연결: 작성자 빈 문서도, 남의 문서도 안 보인다
    nobody = ga.viewer('ghost@itg-aircon.com')
    assert not nobody['name'] and docs(nobody, box='mine') == [] and ga.list_docs(nobody, box='mine')['counts']['mine'] == 0
    assert docs(ga.viewer('none@itg-aircon.com'), box='mine') == []
    # see_all 이 아닌 사람을 전부 보기 범위로 불러도 본인 범위로 좁혀진다
    assert ga._flex_scope(m, own=False) == ga._flex_scope(m, own=True)
    assert ga._flex_scope(nobody, own=False) is None
    # 결재선 사람은 '전체'에서 다 본다(지금 보관함과 같음)
    assert docs(ga.viewer('kiko@itg-aircon.com'), box='all') == ['ME-1', 'MIX-1', 'NON-1', 'OLD-1', 'OTH-1']


def test_merged_filters_apply_to_both_sides(db):
    cur = _approval(db, ea.DONE, MW)                      # 지금 결재: 자금집행·완료
    cancelled = _approval(db, ea.CANCELLED, MW, form='supply')
    _set_created(db, cur, '2026-11-20 10:00:00')
    _set_created(db, cancelled, '2026-11-21 10:00:00')
    _flex(db, 'A', '박민우', '2026-10-01 01:00', form='자금집행요청(전자계산서용)', status='완료', partner='알만 상사')
    _flex(db, 'B', '박민우', '2026-10-02 01:00', form='비품 신청(프로젝트0)', status='취소')
    _flex(db, 'C', '박민우', '2026-10-03 01:00', form='사직서', status='반려')
    _flex(db, 'D', '박민우', '2026-10-04 01:00', form='계약서 작성 요청', status='진행 중(플렉스)')
    _flex(db, 'E', '박민우', '2026-10-05 20:00', form='자금집행요청', status='완료')   # 한국 시각 10-06 05:00
    k = ga.viewer('kiko@itg-aircon.com')

    def ids(**kw):
        return [i['id'] for i in ga.list_docs(k, box='all', **kw)['items']]
    assert ids(form='fund') == [cur, 'E', 'A']                       # 지금 양식을 고르면 같은 플렉스 양식도
    assert ids(form='supply') == [cancelled, 'B']
    assert ids(form='flex:사직서') == ['C'] and ids(form='flex:*') == ['E', 'D', 'C', 'B', 'A']
    assert ids(form='waste') == [] and ids(form='nope') == []
    assert ids(status='done') == [cur, 'E', 'A'] and ids(status='cancelled') == [cancelled, 'B']
    assert ids(status='rejected') == ['C'] and ids(status='open') == ['D']
    assert ids(date_from='2026-10-06', date_to='2026-11-20') == [cur, 'E']   # 플렉스 날짜는 한국 시각으로 거름
    assert ids(date_to='2026-10-05') == ['D', 'C', 'B', 'A']
    assert ids(q='알만상사') == [cancelled, cur, 'A'] and ids(q='ALMAN') == []    # 띄어쓰기 무시(양쪽 같음)
    assert ids(q='%') == [] and ids(q='_') == []                       # LIKE 기호는 글자 그대로
    what = {i['id']: i['what'] for i in ga.list_docs(k, box='all', form='flex:*')['items']}
    assert what['A'] == '알만 상사' and what['C'] == '사직서'      # 제목=양식이면 거래처만, 거래처·메모 없으면 제목
    out = ga.list_docs(k, box='all')
    assert out['flex_forms'] == ['사직서'] and out['has_flex']          # 지금 양식에 없는 것만 따로
    assert {f['key'] for f in out['forms']} == {'fund', 'supply', 'contract'}
    assert ga.flex_form_key('(매출)카드결제요청') == 'cardpay' and ga.flex_form_key('법인카드 지출결의') == 'cardexp'
    assert ga.flex_form_key('육아휴직신청서') == ''


def test_merged_paging(db):
    for i in range(5):
        _set_created(db, _approval(db, ea.DONE, MW), f'2026-11-{10 + i:02d} 10:00:00')
    for i in range(7):
        _flex(db, f'P-{i}', '박민우', f'2026-10-{10 + i:02d} 01:00')
    k = ga.viewer('kiko@itg-aircon.com')
    full = [i['id'] for i in ga.list_docs(k, box='all')['items']]
    assert len(full) == 12
    got, off = [], 0
    while True:
        r = ga.list_docs(k, box='all', offset=off, limit=5)
        got += [i['id'] for i in r['items']]
        off += len(r['items'])
        assert r['total'] == 12
        if not r['has_more']:
            break
    assert got == full and len(set(map(str, got))) == 12              # 빠지거나 겹치는 줄 없이 같은 순서
    assert ga.list_docs(k, box='all', offset=50, limit=5)['items'] == []


def test_export_keeps_current_ledger_only_and_flex_failure_degrades(db, monkeypatch):
    import io as _io
    import openpyxl
    aid = _approval(db, ea.DONE, MW)
    _flex(db, 'X-1', '박민우', '2026-10-01 01:00')
    k = ga.viewer('kiko@itg-aircon.com')
    ws = openpyxl.load_workbook(_io.BytesIO(ga.export_xlsx(k, box='all'))).active
    assert [r[0].value for r in ws.iter_rows(min_row=2)] == [str(aid)] or [r[0].value for r in ws.iter_rows(min_row=2)] == [aid]
    assert ws.max_row == 2                                            # 엑셀엔 지금 결재만(지금 동작 유지)

    # 플렉스 표를 못 읽어도 지금 결재는 그대로 나오고, 화면에 알릴 표시가 붙는다
    def boom(*a, **kw):
        raise RuntimeError('db locked')
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(ga, '_flex_scope', boom)
        r = ga.list_docs(k, box='all')
    assert [i['id'] for i in r['items']] == [aid] and r['flex_error'] and r['total'] == 1

    # 건수를 센 뒤 줄을 읽다 실패해도 탭 건수·양식 목록이 반쯤 더해진 채 나가지 않는다
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(ga, '_flex_rows', boom)
        r = ga.list_docs(k, box='all')
    assert r['flex_error'] and r['counts'] == {'todo': 0, 'mine': 0, 'all': 1} and [f['key'] for f in r['forms']] == ['fund']
    assert ga.list_docs(k, box='all', status='nope')['total'] == 2      # 모르는 상태 값은 양쪽 다 무시

    # 동명이인 조회가 안 되면 본인 플렉스 문서를 숨기되(닫는 쪽) '못 불러옴'으로 알린다
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(hr, 'same_name_people', boom)
        m = ga.viewer('mw@itg-aircon.com')
    r = ga.list_docs(m, box='mine')
    assert r['flex_error'] and [i['src'] for i in r['items']] == ['ea'] and r['counts']['mine'] == 1


def test_api_merged_list_archive_redirect_and_readonly(client, db):
    _hire(db, '박민우', '2024-01-02')
    _flex(db, 'R-1', '박민우', '2026-10-01 01:00', fields={'카드번호': '****-3456', '청구 금액': '50000'})
    _flex(db, 'R-2', '김다른', '2026-10-02 01:00')
    with client.session_transaction() as s:
        s['user'] = {'email': 'mw@itg-aircon.com', 'name': '박민우', 'permission_level': 'editor'}
    j = client.get('/api/approval/list?box=mine&limit=1').get_json()
    assert [i['id'] for i in j['items']] == ['R-1'] and j['total'] == 1 and not j['has_more']
    assert client.get('/api/approval/list?box=mine&limit=abc&offset=-3').get_json()['total'] == 1   # 이상한 값은 기본값
    # limit 을 안 보내는 옛 화면(재시작 전부터 열려 있던 탭)엔 예전처럼 슬랙 결재만 전부 — 플렉스 줄 없음
    old_js = client.get('/api/approval/list?box=mine').get_json()
    assert old_js['items'] == [] and old_js['flex_total'] == 0 and not old_js['has_more']
    r = client.get('/approval/archive')                               # 옛 주소 → 결재함(본인 문서 쪽)
    assert r.status_code == 302 and r.headers['Location'].endswith('/approval?box=mine&form=flex%3A*')
    assert client.get('/api/approval/archive/R-2').status_code == 404  # 남의 문서
    doc = client.get('/api/approval/archive/R-1').get_json()['doc']
    assert doc['status_key'] == 'done' and doc['created_kst'] == '2026-10-01 10:00' and 'actions' not in doc
    # 플렉스 문서엔 처리 길이 없다 — 문서 번호로 처리 API 를 불러도 닿지 않음
    assert client.post('/api/approval/R-1/act', json={'action': 'approve', 'rev': 0}).status_code == 404
    assert client.get('/api/approval/archive').status_code == 404      # 옛 목록 API 는 없앰
    with client.session_transaction() as s:
        s['user'] = {'email': 'kiko@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
    assert client.get('/approval/archive').headers['Location'].endswith('/approval?box=all&form=flex%3A*')
