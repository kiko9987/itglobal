# -*- coding: utf-8 -*-
"""그룹웨어 공지사항·개발 노트(11-25). 슬랙은 가짜 클라이언트(운영 슬랙으로 아무것도 안 나감)."""
import sys

sys.path.insert(0, '.')

import pytest
from cryptography.fernet import Fernet

from dashboard.services import groupware as gw
from dashboard.services import hr
from dashboard.services import notices as ns

ADMIN = 'kiko@itg-aircon.com'


@pytest.fixture
def env(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, hr, ns):
        monkeypatch.setattr(mod, '_db', lambda: d)
        monkeypatch.setattr(mod, '_table_ready', False)
    monkeypatch.setenv('GW_HR_KEY', Fernet.generate_key().decode())
    monkeypatch.setenv('GW_NOTICE_FILES_DIR', str(tmp_path / 'files'))
    gw._invalidate()
    people = {}
    for name, dept, access in (('사무가', '기술영업', 'staff'), ('사무나', '경영지원', 'staff'),
                               ('현장가', '기술시공', 'field'), ('미화가', '미화', 'field')):
        people[name] = hr.create_person({'name': name, 'status': '재직', 'hire_date': '2022-05-23', 'department': dept,
                                         'access': access, 'work_email': f'{len(people)}x@itg-aircon.com'}, ADMIN)
    yield {n: hr.get_person(pid if isinstance(pid, int) else pid['id']) for n, pid in people.items()}
    gw._invalidate()


def V(p, admin=False):
    return ns.viewer(p, admin=admin)


def _cat(name):
    return next(c for c in ns.categories() if c['name'] == name)


AUTHOR = {'name': '고광일', 'email': ADMIN, 'key': 'eadmin'}


def _post(cat, title, kind=ns.NOTICE, **kw):
    data = dict({'title': title, 'body': '본문', 'category_id': _cat(cat)['id'] if cat else None}, **kw)
    return ns.save(kind, data, AUTHOR, True)['id']


def test_default_categories_and_audience(env):
    # 전사 / 영업 / 시공(11-25 부장님) — 경영지원만 보는 공지는 없음
    assert [c['name'] for c in ns.categories()] == ['전사 공지', '영업 공지', '시공 공지']
    a, b, f, m = env['사무가'], env['사무나'], env['현장가'], env['미화가']
    _post('전사 공지', '급여일 변경')
    _post('영업 공지', '매출계약서 양식')
    _post('시공 공지', '현장 안전')
    _post(None, '그룹웨어 업데이트', kind=ns.DEVNOTE)
    titles = lambda v, k=ns.NOTICE: sorted(n['title'] for n in ns.list_notices(k, v))
    assert titles(V(a)) == ['급여일 변경', '매출계약서 양식']          # 기술영업
    assert titles(V(b)) == ['급여일 변경']                           # 경영지원(관리자가 아니면 전사만)
    assert titles(V(f)) == ['급여일 변경', '현장 안전']               # 기술시공
    assert titles(V(m)) == ['급여일 변경']                           # 미화
    assert titles(V(b, admin=True)) == ['급여일 변경', '매출계약서 양식', '현장 안전']
    assert titles(V(a), ns.DEVNOTE) == ['그룹웨어 업데이트']
    assert titles(V(f), ns.DEVNOTE) == []                       # 개발 노트는 현장·미화 제외
    field_only = next(n['id'] for n in ns.list_notices(ns.NOTICE, V(a, True)) if n['title'] == '현장 안전')
    with pytest.raises(PermissionError):
        ns.get(field_only, V(a))                                   # 영업은 시공 공지를 못 봄


def test_only_admin_writes(env):
    with pytest.raises(PermissionError):
        ns.save(ns.NOTICE, {'title': 't', 'category_id': _cat('전사 공지')['id']}, AUTHOR, False)
    with pytest.raises(ns.NoticeError):
        ns.save(ns.NOTICE, {'title': '', 'category_id': _cat('전사 공지')['id']}, AUTHOR, True)
    with pytest.raises(ns.NoticeError):
        ns.save(ns.NOTICE, {'title': '카테고리 없음'}, AUTHOR, True)


def test_pinned_first_then_newest_and_unread(env):
    a = env['사무가']
    first = _post('전사 공지', '옛 공지')
    _post('전사 공지', '새 공지')
    _post('전사 공지', '고정 공지', pinned=True)
    items = ns.list_notices(ns.NOTICE, V(a))
    assert [n['title'] for n in items] == ['고정 공지', '새 공지', '옛 공지']
    assert ns.unread_count(ns.NOTICE, V(a)) == 3
    ns.get(first, V(a))
    assert ns.unread_count(ns.NOTICE, V(a)) == 2
    assert ns.get(first, V(a), mark_read=False)['read'] is True


def test_read_status_counts_only_audience(env):
    a, b, f = env['사무가'], env['사무나'], env['현장가']
    c = ns.save_category({'name': '내근 공지', 'audience': ns.AUD_OFFICE}, True)
    nid = ns.save(ns.NOTICE, {'title': '결재 방법', 'category_id': c['id']}, AUTHOR, True)['id']
    ns.get(nid, V(a))
    r = ns.read_status(nid)
    assert r['total'] == 2                                        # 현장·미화 제외 2명
    assert [p['name'] for p in r['read']] == ['사무가'] and [p['name'] for p in r['unread']] == ['사무나']
    all_id = _post('전사 공지', '차량 보험')
    ns.get(all_id, V(f))
    r = ns.read_status(all_id)
    assert r['total'] == 4 and [p['name'] for p in r['read']] == ['현장가']
    assert 'reads' in ns.get(all_id, V(b, admin=True)) and 'reads' not in ns.get(all_id, V(b))


def test_dept_category(env):
    a, b = env['사무가'], env['사무나']
    c = ns.save_category({'name': '영업 회의 공지', 'audience': ns.AUD_DEPT, 'depts': ['기술영업']}, True)
    ns.save(ns.NOTICE, {'title': '영업 회의', 'category_id': c['id']}, AUTHOR, True)
    assert [n['title'] for n in ns.list_notices(ns.NOTICE, V(a))] == ['영업 회의']
    assert ns.list_notices(ns.NOTICE, V(b)) == []
    with pytest.raises(ns.NoticeError):
        ns.save_category({'name': '빈 부서', 'audience': ns.AUD_DEPT, 'depts': []}, True)
    with pytest.raises(ns.NoticeError):
        ns.save_category({'name': '영업 회의 공지', 'audience': ns.AUD_ALL}, True)      # 같은 이름
    with pytest.raises(ns.NoticeError):
        ns.delete_category(c['id'], True)                                           # 글이 있으면 못 지움
    with pytest.raises(PermissionError):
        ns.save_category({'name': 'x'}, False)


def test_files_follow_notice_audience(env):
    a, f = env['사무가'], env['현장가']
    nid = _post('영업 공지', '양식')
    got = ns.add_file(nid, '계약서.pdf', b'%PDF-1', True)
    assert ns.file_for(got['id'], V(a))['name'] == '계약서.pdf'
    with pytest.raises(PermissionError):
        ns.file_for(got['id'], V(f))
    with pytest.raises(ns.NoticeError):
        ns.add_file(nid, 'run.exe', b'MZ', True)
    with pytest.raises(PermissionError):
        ns.add_file(nid, 'x.pdf', b'1', False)
    ns.remove_file(got['id'], True)
    assert ns.get(nid, V(a))['files'] == []


def test_delete_hides(env):
    a = env['사무가']
    nid = _post('전사 공지', '지울 글')
    ns.delete(nid, True, '고광일')
    assert ns.list_notices(ns.NOTICE, V(a)) == []
    with pytest.raises(LookupError):
        ns.get(nid, V(a))


class FakeSlack:
    def __init__(self):
        self.posts = []

    def chat_postMessage(self, channel, text, **kw):
        self.posts.append((channel, text))
        return {'ts': '1.2'}


def test_slack_notify_needs_channel(env):
    nid = _post('전사 공지', '급여일')
    fake = FakeSlack()
    with pytest.raises(ns.NoticeError):
        ns.notify(nid, True, client=fake)                          # 카테고리에 채널 없음
    c = _cat('전사 공지')
    ns.save_category({'name': c['name'], 'audience': c['audience'], 'slack_channel': 'C0ABCDEF12'}, True, c['id'])
    ns.notify(nid, True, client=fake)
    assert fake.posts[0][0] == 'C0ABCDEF12' and '[전사 공지] 급여일' in fake.posts[0][1] and f'/notices/{nid}' in fake.posts[0][1]
    assert ns.list_notices(ns.NOTICE, V(env['사무가']))[0]['slack_sent'] is True
    with pytest.raises(ns.NoticeError):
        ns.save_category({'name': '잘못', 'audience': ns.AUD_ALL, 'slack_channel': '#전체'}, True)


def test_slack_text_has_body_and_link(env):
    # 11-30 부장님: 예전 업데이트 안내처럼 본문이 그대로 올라가고 맨 아래에 그룹웨어 링크
    nid = ns.save(ns.DEVNOTE, {'title': '업데이트 안내 (2026-11-30)', 'body': '🔹 일정\r\n1. A < B & C'}, AUTHOR, True)['id']
    t = ns.slack_text(ns._get_row(nid))
    assert t.startswith('🔔 *업데이트 안내 (2026-11-30)*')
    assert '1. A &lt; B &amp; C' in t                                 # 슬랙 특수 글자는 글자 그대로
    last = t.rstrip().split('\n')[-1]
    assert last.startswith('👉 <') and last.endswith(f'/devnotes/{nid}|그룹웨어에서 확인하기>')   # 예전 공지의 링크 줄 모양
    long_nid = ns.save(ns.DEVNOTE, {'title': '긴 글', 'body': '가' * (ns.SLACK_BODY_MAX + 500)}, AUTHOR, True)['id']
    lt = ns.slack_text(ns._get_row(long_nid))
    assert '이어지는 내용은 그룹웨어에서' in lt and len(lt) < ns.SLACK_BODY_MAX + 300


def test_body_kept_as_written(env):
    nid = ns.save(ns.NOTICE, {'title': '  제목  ', 'body': '첫 줄\r\n둘째 줄', 'category_id': _cat('전사 공지')['id']},
                  AUTHOR, True)['id']
    n = ns.get(nid, V(env['사무가']))
    assert n['title'] == '제목' and n['body'] == '첫 줄\n둘째 줄'


def test_ceo_counts_as_sales():
    """'CEO · 기술영업'(JW·YG)은 영업 공지 대상(11-29). 시공 공지·CEO 만은 그대로."""
    from dashboard.services import notices as nt
    assert nt._dept_match('CEO · 기술영업', ['기술영업']) and nt._dept_match('CEO · 기술영업', ['CEO'])
    assert not nt._dept_match('CEO · 기술영업', ['기술시공'])
    assert not nt._dept_match('CEO', ['기술영업'])
    assert nt._dept_match('기술영업', ['기술영업']) and not nt._dept_match('경영지원', ['기술영업'])


def test_sat_off_members_stay_sales_dept_only():
    """휴가·토요일 스케줄 근무는 CEO 를 넣지 않는다(11-29 부장님 '휴가에는 넣지 않아도 돼')."""
    from dashboard.services import sat_off, leave
    assert sat_off.MEMBER_DEPT == '기술영업'                    # 'CEO · 기술영업'은 정확히 같지 않아 빠짐
    from unittest.mock import patch
    with patch.object(leave, '_department', lambda name: 'CEO · 기술영업'):
        assert leave.work_pattern('x') == leave.WORK_WEEKDAY     # 첫 부서(CEO) 기준 — 월~금
    with patch.object(leave, '_department', lambda name: '기술영업'):
        assert leave.work_pattern('x') == leave.WORK_SAT_SCHEDULE


def test_file_route_accepts_file_over_app_request_limit(monkeypatch):
    """11-29 점검 — 운영 요청 한도는 8MB 인데 첨부는 한 파일 15MB 까지라 큰 파일은 늘 413 이었음.
    첨부 경로만 한 파일 한도 + 여유로 올린다(그보다 크면 여전히 413)."""
    import inspect
    import io
    from flask import Flask
    from werkzeug.exceptions import RequestEntityTooLarge
    from dashboard.blueprints import gw_notices as bp
    view = inspect.unwrap(bp.api_file_add)
    app = Flask(__name__)
    app.config['MAX_CONTENT_LENGTH'] = 8 * 1024 * 1024
    got = []
    monkeypatch.setattr(bp, '_admin', lambda: True)
    monkeypatch.setattr(ns, 'add_file', lambda nid, name, data, admin: got.append(len(data)) or {'name': name})
    big = b'x' * (12 * 1024 * 1024)
    with app.test_request_context('/api/notices/1/files', method='POST',
                                  data={'file': (io.BytesIO(big), 'a.pdf')}, content_type='multipart/form-data'):
        resp = view(1)
        assert resp.get_json()['success'] and got == [len(big)]
    too_big = b'x' * (ns.FILE_MAX_BYTES + 2 * 1024 * 1024)
    with app.test_request_context('/api/notices/1/files', method='POST',
                                  data={'file': (io.BytesIO(too_big), 'b.pdf')}, content_type='multipart/form-data'):
        with pytest.raises(RequestEntityTooLarge):
            view(1)


# ── 11-29 조용한 실패 점검 ─────────────────────────────────────────────
class _Log:
    def __init__(self):
        self.calls = []

    def __getattr__(self, level):
        return lambda msg, *a, **k: self.calls.append((level, str(msg), k.get('extra')))


def test_remove_file_again_is_ok(env):
    """고치기를 다시 누를 때 이미 뺀 첨부를 또 빼려다 404 로 멈추던 것 — 이미 빠졌으면 그대로 성공."""
    nid = _post('전사 공지', '첨부')
    got = ns.add_file(nid, 'a.pdf', b'%PDF-1', True)
    ns.remove_file(got['id'], True)
    ns.remove_file(got['id'], True)                         # 두 번째도 오류 없음
    with pytest.raises(LookupError):
        ns.remove_file(99999, True)                         # 아예 없는 번호만 404


def test_file_route_reports_partial_save(monkeypatch):
    """여러 파일 중 일부만 저장돼도 전체 실패로 답하던 것 — 저장된 것·못 올린 것을 나눠 답함."""
    import inspect
    import io
    from flask import Flask
    from dashboard.blueprints import gw_notices as bp
    view = inspect.unwrap(bp.api_file_add)
    app = Flask(__name__)
    monkeypatch.setattr(bp, '_admin', lambda: True)

    def add(nid, name, data, admin):
        if name.endswith('.exe'):
            raise ns.NoticeError('올릴 수 없는 파일 형식이에요(문서·사진·압축 파일만).')
        return {'id': 1, 'name': name, 'size': len(data)}
    monkeypatch.setattr(ns, 'add_file', add)
    with app.test_request_context('/api/notices/1/files', method='POST', content_type='multipart/form-data',
                                  data={'file': [(io.BytesIO(b'1'), 'a.pdf'), (io.BytesIO(b'2'), 'b.exe')]}):
        j = view(1).get_json()
    assert j['success'] and [f['name'] for f in j['files']] == ['a.pdf']
    assert j['failed'] == [{'name': 'b.exe', 'message': '올릴 수 없는 파일 형식이에요(문서·사진·압축 파일만).'}]
    with app.test_request_context('/api/notices/1/files', method='POST', content_type='multipart/form-data',
                                  data={'file': (io.BytesIO(b'2'), 'b.exe')}):
        resp, code = view(1)
    assert code == 400 and resp.get_json()['success'] is False   # 하나도 못 올리면 예전처럼 오류


def test_viewer_without_card_logs_and_uses_name_dept(env, monkeypatch):
    """인사카드를 메일로 못 찾으면 부서 공지가 안 보이던 것 — 로그, 이름이 한 사람과만 맞으면 그 부서로."""
    log = _Log()
    monkeypatch.setattr(ns, 'logger', log)
    monkeypatch.setattr(ns, '_no_card_warned', set())
    _post('영업 공지', '매출계약서 양식')
    v = ns.viewer(None, 'other@itg-aircon.com', name='사무가')        # 사무가 = 기술영업
    assert v['dept'] == '기술영업' and v['key'] == 'eother@itg-aircon.com'
    assert [n['title'] for n in ns.list_notices(ns.NOTICE, v)] == ['매출계약서 양식']
    ns.viewer(None, 'other@itg-aircon.com', name='사무가')
    assert sum(1 for lv, m, _ in log.calls if lv == 'warning' and '인사카드를 못 찾음' in m) == 1   # 한 번만
    v2 = ns.viewer(None, 'nobody@itg-aircon.com', name='없는사람')
    assert v2['dept'] == '' and any('안 보임' in m for _, m, _ in log.calls)


class _FailSlack:
    def __init__(self):
        self.posts = 0

    def chat_postMessage(self, channel, text, **kw):
        self.posts += 1
        raise RuntimeError('not_in_channel')


def _with_channel():
    c = _cat('전사 공지')
    ns.save_category({'name': c['name'], 'audience': c['audience'], 'slack_channel': 'C0ABCDEF12'}, True, c['id'])


def test_notify_claim_released_on_slack_failure(env):
    nid = _post('전사 공지', '급여일')
    _with_channel()
    with pytest.raises(ns.NoticeError):
        ns.notify(nid, True, client=_FailSlack())
    assert ns._get_row(nid)['slack_ts'] is None                      # 선점을 풀어 다시 알릴 수 있음
    fake = FakeSlack()
    ns.notify(nid, True, client=fake)
    assert len(fake.posts) == 1 and ns._get_row(nid)['slack_ts'] == '1.2'
    with pytest.raises(ns.NoticeError):
        ns.notify(nid, True, client=fake)                              # 이미 알린 글은 다시 안 올림
    assert len(fake.posts) == 1


def test_notify_record_failure_does_not_post_twice(env, monkeypatch):
    """슬랙에 올린 뒤 '올렸음' 기록이 실패하면 다시 누를 때 두 번 올라가던 것 — 선점이 남아 막고, 꼭 알림 ERROR."""
    from contextlib import contextmanager
    log = _Log()
    monkeypatch.setattr(ns, 'logger', log)
    nid = _post('전사 공지', '급여일')
    _with_channel()
    real = ns._conn

    class _BreakAfterPost(FakeSlack):
        def chat_postMessage(self, channel, text, **kw):
            r = super().chat_postMessage(channel, text, **kw)

            @contextmanager
            def broken():
                raise RuntimeError('database is locked')
                yield
            monkeypatch.setattr(ns, '_conn', broken)
            return r
    fake = _BreakAfterPost()
    ns.notify(nid, True, client=fake)
    assert any(lv == 'error' and '기록 못 함' in m and ex == {'force_alert': True} for lv, m, ex in log.calls)
    monkeypatch.setattr(ns, '_conn', real)
    assert ns._get_row(nid)['slack_ts'] == ns.SLACK_SENDING
    with pytest.raises(ns.NoticeError):
        ns.notify(nid, True, client=fake)
    assert len(fake.posts) == 1
