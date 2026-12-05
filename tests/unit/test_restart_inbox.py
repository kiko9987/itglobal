# -*- coding: utf-8 -*-
"""재시작 의뢰함 (2026-12-05) — 일반 사용자는 쪽지만, 서버가 받아 기록 저장 + 카드 발송.

사고: 11-15 에 요청 기록을 SYSTEM 폴더로 옮긴 뒤 request_restart.py(일반 사용자)가 카드는 보내고
기록 저장은 PermissionError — 눌러도 아무 일 없는 카드가 남았다.
"""
import json
import os
import sys
import time

import pytest

sys.path.insert(0, '.')

from dashboard.services import restart_request as rr

ADMIN = 'U_ADMIN'


class FakeClient:
    def __init__(self, fail_post=False):
        self.posts, self.updates, self.fail_post = [], [], fail_post

    def chat_postMessage(self, **kw):
        if self.fail_post:
            raise RuntimeError('slack down')
        self.posts.append(kw)
        return {'channel': 'D_ADMIN', 'ts': '111.222'}

    def chat_update(self, **kw):
        self.updates.append(kw)


@pytest.fixture
def env(monkeypatch, tmp_path):
    monkeypatch.setenv('SLACK_ADMIN_CHANNEL', ADMIN)
    monkeypatch.setattr(rr, 'last_server_start', lambda: '2026-12-05 08:00:00')
    monkeypatch.setattr(rr, 'commits_since', lambda since: ['abc1234 fix: 수정'])
    monkeypatch.setattr(rr, 'frontend_build_needed', lambda: False)
    sysdir = tmp_path / 'sys'
    sysdir.mkdir()
    inbox = tmp_path / 'inbox'
    return {'path': sysdir / 'restart_request.json', 'inbox': inbox}


def _buttons(blocks):
    return [e['action_id'] for b in blocks if b['type'] == 'actions' for e in b['elements']]


# ── 의뢰 → 서버가 받아 카드·기록 ─────────────────────────────
def test_ticket_becomes_request_with_card(env):
    tid = rr.submit_ticket('문서 변환 반영', env['inbox'])
    c = FakeClient()
    out = rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    saved = rr.load_request(env['path'])
    assert out == [(tid, saved['id'])]
    assert saved['status'] == 'pending' and saved['ts'] == '111.222' and saved['tickets'] == [tid]
    assert saved['reasons'] == ['문서 변환 반영']
    assert _buttons(c.posts[0]['blocks']) == [rr.APPROVE_ACTION, rr.CANCEL_ACTION]
    assert rr.load_seen(env['path'])[tid]['ok'] is True
    # 서버는 쪽지를 지우지 않고(사용자 폴더에서 SYSTEM 이 지우면 링크 바꿔치기로 아무 파일이나 지울 수 있음)
    # 장부로 한 번만 처리한다
    assert rr.ticket_path(tid, env['inbox']).exists()
    assert rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path']) == []
    assert len(c.posts) == 1


def test_second_ticket_appends_to_pending_card(env):
    c = FakeClient()
    rr.submit_ticket('첫 이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    t2 = rr.submit_ticket('둘째 이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    saved = rr.load_request(env['path'])
    assert len(c.posts) == 1 and saved['reasons'] == ['첫 이유', '둘째 이유'] and t2 in saved['tickets']
    assert c.updates[-1]['ts'] == '111.222'


def test_empty_inbox_makes_no_client(env):
    def boom():
        raise AssertionError('쪽지가 없으면 슬랙 클라이언트를 만들지 않아요')
    assert rr.process_inbox(boom, inbox_dir=env['inbox'], path=env['path']) == []


# ── 쪽지로는 카드만 — 승인·상태·다른 값은 못 넘긴다 ─────────
def test_ticket_cannot_approve_or_set_fields(env):
    env['inbox'].mkdir()
    (env['inbox'] / ('restart-ticket-' + 'a' * 32 + '.json')).write_text(json.dumps({
        'reason': '이유', 'status': 'approved', 'decided_by': ADMIN, 'approved_at': time.time(),
        'id': 'evil', 'channel': 'C_OTHER', 'ts': '9.9'}), encoding='utf-8')
    c = FakeClient()
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    saved = rr.load_request(env['path'])
    assert saved['status'] == 'pending' and 'decided_by' not in saved and 'approved_at' not in saved
    assert saved['id'] != 'evil' and saved['ts'] == '111.222' and c.posts[0]['channel'] == ADMIN


def test_ticket_cannot_touch_approved_request(env):
    c = FakeClient()
    rr.submit_ticket('이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    rid = rr.load_request(env['path'])['id']
    rr.decide(rid, ADMIN, True, c, path=env['path'])
    rr.submit_ticket('또', env['inbox'])
    out = rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert out[0][1] is None and rr.load_request(env['path'])['status'] == 'approved'
    assert len(c.posts) == 1


@pytest.mark.parametrize('name,body', [
    ('restart-ticket-xyz.json', {'reason': '이름 규칙 위반'}),                   # 번호가 hex 아님
    ('restart_request.json', {'reason': '다른 이름'}),
    ('restart-ticket-' + 'b' * 32 + '.json', {'reason': ''}),                   # 이유 없음
    ('restart-ticket-' + 'c' * 32 + '.json', {'reason': 123}),
    ('restart-ticket-' + 'd' * 32 + '.json', ['리스트']),
])
def test_bad_tickets_ignored(env, name, body):
    env['inbox'].mkdir()
    (env['inbox'] / name).write_text(json.dumps(body), encoding='utf-8')
    c = FakeClient()
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert c.posts == [] and rr.load_request(env['path']) is None


def test_oversized_and_stale_tickets_dropped(env):
    env['inbox'].mkdir()
    big = env['inbox'] / ('restart-ticket-' + 'e' * 32 + '.json')
    big.write_text(json.dumps({'reason': '가' * 5000}), encoding='utf-8')
    old = env['inbox'] / ('restart-ticket-' + 'f' * 32 + '.json')
    old.write_text(json.dumps({'reason': '옛 쪽지'}), encoding='utf-8')
    t = time.time() - rr.TICKET_TTL_SEC - 60
    os.utime(old, (t, t))
    c = FakeClient()
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert c.posts == [] and len(list(env['inbox'].iterdir())) == 2     # 건드리지 않음


def test_reason_cleaned(env):
    rr.submit_ticket('<!channel> 줄\n바꿈\t' + '가' * 400, env['inbox'])
    c = FakeClient()
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    reason = rr.load_request(env['path'])['reasons'][0]
    assert '<!channel>' not in reason and '&lt;!channel&gt;' in reason and '\n' not in reason
    assert len(reason) <= rr.REASON_MAX_LEN + 20


def test_ticket_count_capped_per_run(env):
    for i in range(rr.TICKETS_PER_RUN + 3):
        rr.submit_ticket(f'이유 {i}', env['inbox'])
    c = FakeClient()
    out = rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert len(out) == rr.TICKETS_PER_RUN
    assert len(rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])) == 3   # 다음 회차에 나머지


def test_inbox_that_is_not_a_plain_folder_is_refused(env, monkeypatch, caplog):
    env['inbox'].mkdir()
    rr.submit_ticket('이유', env['inbox'])
    monkeypatch.setattr(rr, '_is_reparse', lambda st: True)     # 연결 지점(junction)으로 바꿔치기된 경우
    c = FakeClient()
    assert rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path']) == []
    assert c.posts == [] and '일반 폴더가 아니에요' in caplog.text


# ── 반쪽 상태 없음 ───────────────────────────────────────────
def test_no_card_when_record_cannot_be_saved(env, tmp_path, caplog):
    rr.submit_ticket('이유', env['inbox'])
    c = FakeClient()
    missing = tmp_path / 'no_such_sysdir' / 'restart_request.json'
    out = rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=missing)
    assert out == [] and c.posts == []
    assert '장부를 쓰지 못해' in caplog.text


def test_no_card_when_record_save_fails(env, monkeypatch, caplog):
    def deny(req, path=None):
        raise PermissionError('denied')
    monkeypatch.setattr(rr, 'save_request', deny)
    tid = rr.submit_ticket('이유', env['inbox'])
    c = FakeClient()
    out = rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert out == [(tid, None)] and c.posts == []
    seen = rr.load_seen(env['path'])[tid]
    assert seen['ok'] is False and 'denied' in seen['message']
    assert '재시작 요청을 만들지 못했어요' in caplog.text


def test_card_marked_failed_when_second_save_fails(env, monkeypatch, caplog):
    real_save = rr.save_request
    calls = {'n': 0}

    def flaky_save(req, path=None):
        calls['n'] += 1
        if calls['n'] == 2:
            raise PermissionError('denied')
        real_save(req, path)
    monkeypatch.setattr(rr, 'save_request', flaky_save)
    rr.submit_ticket('이유', env['inbox'])
    c = FakeClient()
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert len(c.posts) == 1
    last = c.updates[-1]
    assert last['ts'] == '111.222' and _buttons(last['blocks']) == []
    assert '재시작 요청 실패' in last['blocks'][0]['text']['text']
    assert '재시작 요청을 만들지 못했어요' in caplog.text


def test_card_post_failure_leaves_no_active_record(env):
    rr.submit_ticket('이유', env['inbox'])
    rr.process_inbox(lambda: FakeClient(fail_post=True), inbox_dir=env['inbox'], path=env['path'])
    assert rr.load_request(env['path'])['status'] == 'request_failed'
    assert rr.active_request(env['path']) is None
    c = FakeClient()                      # 다음 요청은 새 카드로 정상
    rr.submit_ticket('다시', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    assert len(c.posts) == 1 and rr.load_request(env['path'])['status'] == 'pending'


# ── 버튼 — 승인자만, 기록 없는 카드는 닫기, 만료 ─────────────
def test_non_approver_rejected_even_on_orphan(env):
    c = FakeClient()
    msg = rr.decide('orphan1', 'U_OTHER', True, c, path=env['path'], card=('D_ADMIN', '5.5'))
    assert '승인 담당자만' in msg and c.updates == []


def test_orphan_card_is_closed_with_clear_notice(env):
    c = FakeClient()     # 12-05 사고처럼 기록 파일이 아예 없음
    msg = rr.decide('orphan1', ADMIN, True, c, path=env['path'], card=('D_ADMIN', '5.5'))
    assert msg == rr.ORPHAN_NOTICE
    assert c.updates[-1]['ts'] == '5.5' and _buttons(c.updates[-1]['blocks']) == []
    assert rr.load_request(env['path']) is None              # 아무 기록도 만들지 않음


def test_old_card_closed_when_newer_request_exists(env):
    c = FakeClient()
    rr.submit_ticket('이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    msg = rr.decide('oldid', ADMIN, True, c, path=env['path'], card=('D_ADMIN', '1.0'))
    assert msg == rr.ORPHAN_NOTICE and rr.load_request(env['path'])['status'] == 'pending'


def test_pending_expires(env):
    c = FakeClient()
    rr.submit_ticket('이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'], now=1000)
    rid = rr.load_request(env['path'])['id']
    msg = rr.decide(rid, ADMIN, True, c, path=env['path'], now=1000 + rr.PENDING_TTL_SEC + 1,
                    card=('D_ADMIN', '111.222'))
    assert '만료' in msg and rr.load_request(env['path'])['status'] == 'expired'


# ── 반쪽 기록·동시 처리 ──────────────────────────────────────
def test_pending_without_card_is_closed_and_replaced(env):
    rr.save_request({'id': 'half1', 'status': 'pending', 'created_at': time.time(), 'reasons': ['옛']}, env['path'])
    c = FakeClient()
    rr.submit_ticket('새 이유', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    saved = rr.load_request(env['path'])
    assert len(c.posts) == 1 and saved['id'] != 'half1' and saved['ts'] == '111.222'


def test_unreadable_record_does_not_close_live_card(env):
    env['path'].write_text('{깨진', encoding='utf-8')
    c = FakeClient()
    msg = rr.decide('id1', ADMIN, True, c, path=env['path'], card=('D_ADMIN', '111.222'))
    assert '잠깐 읽지 못했어요' in msg and c.updates == []


def test_approve_during_append_is_not_overwritten(env, monkeypatch):
    import threading
    c = FakeClient()
    rr.submit_ticket('첫', env['inbox'])
    rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path'])
    rid = rr.load_request(env['path'])['id']
    started, release = threading.Event(), threading.Event()

    def slow_commits(since):
        started.set()
        release.wait(2)
        return []
    monkeypatch.setattr(rr, 'commits_since', slow_commits)
    rr.submit_ticket('둘째', env['inbox'])
    t = threading.Thread(target=rr.process_inbox, args=(lambda: c,),
                         kwargs={'inbox_dir': env['inbox'], 'path': env['path']})
    t.start()
    started.wait(2)
    res = {}
    t2 = threading.Thread(target=lambda: res.setdefault('m', rr.decide(rid, ADMIN, True, c, path=env['path'])))
    t2.start()
    time.sleep(0.1)
    release.set()
    t.join(3)
    t2.join(3)
    assert res['m'] == '' and rr.load_request(env['path'])['status'] == 'approved'


# ── 스크립트 ────────────────────────────────────────────────
def _load_script(name):
    import importlib.util
    spec = importlib.util.spec_from_file_location(name, 'scripts/request_restart.py')
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


@pytest.fixture
def script(env, monkeypatch):
    mod = _load_script('request_restart_script')
    monkeypatch.setenv('ITG_RESTART_INBOX', str(env['inbox']))
    monkeypatch.setattr(rr, 'REQUEST_PATH', env['path'])
    monkeypatch.setattr(mod, '_load_env', lambda root: None)
    return mod


def test_script_submits_ticket_and_reports(env, script, monkeypatch, capsys):
    c = FakeClient()
    monkeypatch.setattr(script.time, 'sleep',
                        lambda s: rr.process_inbox(lambda: c, inbox_dir=env['inbox'], path=env['path']))
    assert script.main(['화면 수정 반영'], wait_sec=5, poll_sec=0) == 0
    out = capsys.readouterr().out
    assert '(pending)' in out and len(c.posts) == 1
    assert list(env['inbox'].iterdir()) == []                  # 자기 쪽지는 스크립트가 정리
    assert not hasattr(script, 'WebClient')                     # 스크립트는 슬랙에 직접 보내지 않음


def test_script_reports_server_failure(env, script, monkeypatch, capsys):
    monkeypatch.setattr(script.time, 'sleep', lambda s: rr.process_inbox(
        lambda: FakeClient(fail_post=True), inbox_dir=env['inbox'], path=env['path']))
    assert script.main(['이유'], wait_sec=5, poll_sec=0) == 1
    assert '서버가 요청을 만들지 못했어요' in capsys.readouterr().out


def test_script_withdraws_unread_ticket_and_refuses_while_approved(env, script, capsys):
    assert script.main(['이유'], wait_sec=0.05, poll_sec=0.01) == 1     # 서버가 꺼져 있음
    assert '거둬들였어요' in capsys.readouterr().out
    assert list(env['inbox'].iterdir()) == []                  # 늦게 카드가 뜨지 않게 쪽지 회수
    env['path'].write_text(json.dumps({'id': 'x', 'status': 'approved', 'created_at': time.time()}), encoding='utf-8')
    assert script.main(['또'], wait_sec=0.05, poll_sec=0.01) == 1
    assert list(env['inbox'].iterdir()) == []
    assert script.main(['--status']) == 0 and '"approved"' in capsys.readouterr().out
