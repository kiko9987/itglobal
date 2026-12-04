# -*- coding: utf-8 -*-
"""슬랙 → 카톡 보내기 (2단계) — 2026-12-04. 핵심: 거래처 방에 같은 글이 두 번 가지 않는다."""
import json
import sys

import pytest
from flask import Flask

sys.path.insert(0, '.')

import dashboard.blueprints.kakao_inbound as ki
import dashboard.blueprints.slack_kakao as sk
import dashboard.services.kakao_bridge as kb
import dashboard.services.kakao_send as ks

ELIM = 'LG엘림+아이티글로벌'
ELIM_CH = 'C0CP8E77JEQ'
NOW = 1_800_000_000.0


class FakeRedis:
    def __init__(self):
        self.kv, self.l = {}, {}

    def get(self, k):
        return self.kv.get(k)

    def set(self, k, v, nx=False, ex=None):
        if nx and k in self.kv:
            return None
        self.kv[k] = str(v)
        return True

    def delete(self, k):
        self.kv.pop(k, None)

    def rpush(self, name, v):
        self.l.setdefault(name, []).append(v)

    def lpush(self, name, v):
        self.l.setdefault(name, []).insert(0, v)

    def lpop(self, name):
        lst = self.l.get(name) or []
        return lst.pop(0) if lst else None

    def lindex(self, name, i):
        lst = self.l.get(name) or []
        return lst[i] if -len(lst) <= i < len(lst) else None

    def llen(self, name):
        return len(self.l.get(name, []))

    def lrange(self, name, a, b):
        lst = self.l.get(name, [])
        return lst[a:] if b == -1 else lst[a:b + 1]

    def hget(self, name, k):
        return (self.kv.get('__hash__' + name) or {}).get(k)

    def sadd(self, name, v):
        self.kv.setdefault('__set__' + name, set()).add(v)

    def srem(self, name, v):
        self.kv.get('__set__' + name, set()).discard(v)

    def smembers(self, name):
        return set(self.kv.get('__set__' + name, set()))


def fin(r, job_id, res, now, client=None):
    """폰처럼 지금 시도 표(attempt)를 붙여 결과를 알린다."""
    job = ks.load_job(r, job_id)
    return ks.finish(r, job_id, dict(res, attempt=job.get('attempt')), now, client=client)


class FakeSlack:
    def __init__(self):
        self.posts, self.updates, self.pins, self.eph, self.views = [], [], [], [], []

    def chat_postMessage(self, **kw):
        self.posts.append(kw)
        return {'ok': True, 'ts': f'1.{len(self.posts)}'}

    def chat_update(self, **kw):
        self.updates.append(kw)

    def pins_add(self, **kw):
        self.pins.append(kw)

    def chat_postEphemeral(self, **kw):
        self.eph.append(kw)

    def views_open(self, **kw):
        self.views.append(kw)

    def reactions_add(self, **kw):
        self.rx = getattr(self, 'rx', set())
        if kw['name'] in self.rx:
            raise _Err('already_reacted')
        self.rx.add(kw['name'])

    def reactions_remove(self, **kw):
        self.rx = getattr(self, 'rx', set())
        if kw['name'] not in self.rx:
            raise _Err('no_reaction')
        self.rx.discard(kw['name'])

    def users_info(self, user):
        return {'user': {'profile': {'display_name': '민재'}}}


class _Err(Exception):
    def __init__(self, code):
        super().__init__(code)
        self.response = {'error': code}


def _job(r, text='내일 오전 출고 부탁드립니다', files=None, name='김민재', now=NOW, card=True):
    job = ks.new_job(channel=ELIM_CH, room=ELIM, user_id='U1', name=name, text=text, files=files or [],
                     reply_to=None, now=now)
    if card:
        job['card_ts'] = '1.1'
    ks.enqueue(r, job)
    return job


@pytest.fixture(autouse=True)
def _send_all(monkeypatch):
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', '*')


# ── 글 모양 ──

def test_staff_label_and_prefix():
    assert ks.staff_label({'name': '주영민', 'job_rank': '매니저'}) == '주영민 매니저'
    assert ks.staff_label({'name': '박정우', 'job_rank': '대표이사', 'job_title': '실장'}) == '박정우 실장'
    assert ks.staff_label({'name': '고광일', 'job_rank': '부장', 'job_title': None}) == '고광일 부장'
    assert ks.staff_label({'name': '김민재'}) == '김민재'
    assert ks.staff_label({'name': '박용구', 'job_rank': '대표이사'}) == '박용구'
    assert ks.staff_label({'name': '황샛별', 'job_rank': '매니저'}) == '황샛별 매니저'
    assert ks.kakao_text('민재', ' 출고 부탁드립니다 ') == '[민재] 출고 부탁드립니다'
    assert ks.kakao_text('민재', '  ') == ''


def test_validate():
    assert ks.validate('', []) is not None
    assert ks.validate('안녕하세요', []) is None
    assert ks.validate('', [{'name': 'a.pdf', 'size': 10}]) is None
    assert '30MB' in ks.validate('', [{'name': 'big.zip', 'size': ks.MAX_FILE_BYTES + 1}])
    assert ks.validate('', [{'name': str(i), 'size': 1} for i in range(11)]) is not None
    assert ks.validate('가' * (ks.MAX_TEXT + 1), []) is not None


def test_room_for_channel():
    assert ks.room_for_channel(ELIM_CH) == ELIM
    assert ks.room_for_channel('CNOPE') is None


def test_phone_view_hides_slack_urls():
    r = FakeRedis()
    job = _job(r, files=[{'id': 'F1', 'name': '도면.pdf', 'mimetype': 'application/pdf', 'size': 5,
                          'url_private': 'https://files.slack.com/secret'}])
    v = ks.phone_view(job)
    assert v['text'] == '[김민재] 내일 오전 출고 부탁드립니다'
    assert v['files'] == [{'idx': 0, 'name': '도면.pdf', 'mime': 'application/pdf', 'size': 5}]
    assert 'secret' not in json.dumps(v)


# ── 줄·결과 ──

def test_take_in_order_and_sent():
    r, s = FakeRedis(), FakeSlack()
    a, b = _job(r, text='첫째'), _job(r, text='둘째')
    got = ks.take_next(r, NOW, client=s)
    assert got['id'] == a['id'] and got['status'] == ks.ST_SENDING and got['tries'] == 1
    assert '보내는 중' in s.updates[-1]['text']
    done = fin(r, a['id'], {'ok': True, 'done_steps': ['text']}, NOW + 5, client=s)
    assert done['status'] == ks.ST_SENT and '카톡 전송' in s.updates[-1]['text']
    assert ks.take_next(r, NOW + 6, client=s)['id'] == b['id']


def test_failure_before_send_retries_then_fails():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    for i in range(ks.MAX_AUTO_TRIES):
        got = ks.take_next(r, NOW + i, client=s)
        assert got and got['id'] == a['id']
        res = fin(r, a['id'], {'ok': False, 'pressed_send': False, 'error': '방을 못 찾음'}, NOW + i, client=s)
    assert res['status'] == ks.ST_FAILED
    assert ks.take_next(r, NOW + 10, client=s) is None
    assert any(b.get('type') == 'actions' for b in s.updates[-1]['blocks'])   # [다시 보내기]


def test_retry_goes_to_front_of_queue():
    r, s = FakeRedis(), FakeSlack()
    a, b = _job(r, text='a'), _job(r, text='b')
    ks.take_next(r, NOW, client=s)
    fin(r, a['id'], {'ok': False, 'pressed_send': False}, NOW, client=s)
    assert ks.take_next(r, NOW + 1, client=s)['id'] == a['id']   # 순서를 지킨다


def test_failure_after_pressing_send_is_unknown_not_retried():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    res = fin(r, a['id'], {'ok': False, 'pressed_send': True, 'error': '확인 못함'}, NOW, client=s)
    assert res['status'] == ks.ST_UNKNOWN
    assert ks.take_next(r, NOW + 1, client=s) is None
    assert '확인하지 못했습니다' in s.updates[-1]['text']


def test_lost_job_is_never_handed_out_twice():
    """폰 앱이 다시 켜져 앞 작업 결과 없이 다음을 찾으면 — 앞 작업을 또 주지 않는다."""
    r, s = FakeRedis(), FakeSlack()
    a, b = _job(r, text='a'), _job(r, text='b')
    ks.take_next(r, NOW, client=s)
    nxt = ks.take_next(r, NOW + 1, client=s)
    assert nxt['id'] == b['id']
    assert ks.load_job(r, a['id'])['status'] == ks.ST_UNKNOWN


def test_lease_expiry_marks_unknown():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    assert ks.expire_stale(r, NOW + 60, client=s) is None
    job = ks.expire_stale(r, NOW + ks.LEASE_SEC + 1, client=s)
    assert job['status'] == ks.ST_UNKNOWN and r.get(ks.K_ACTIVE) is None
    # 늦게 온 '보냄'은 전송으로 고친다(사람이 다시 보내지 않게)
    assert fin(r, a['id'], {'ok': True}, NOW + ks.LEASE_SEC + 2, client=s)['status'] == ks.ST_SENT


def test_done_steps_kept_across_retry():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r, files=[{'name': 'a.jpg', 'mimetype': 'image/jpeg', 'size': 1, 'url_private': 'u'}])
    ks.take_next(r, NOW, client=s)
    fin(r, a['id'], {'ok': False, 'pressed_send': False, 'done_steps': ['text']}, NOW, client=s)
    got = ks.take_next(r, NOW + 1, client=s)
    assert ks.phone_view(got)['done_steps'] == ['text']


def test_resend_rules():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    fin(r, a['id'], {'ok': True}, NOW, client=s)
    assert ks.resend(r, a['id'], NOW) == '이미 카톡으로 간 글입니다.'
    b = _job(r)
    ks.take_next(r, NOW, client=s)
    fin(r, b['id'], {'ok': False, 'pressed_send': True, 'done_steps': ['text']}, NOW, client=s)
    assert ks.resend(r, b['id'], NOW) is None
    again = ks.take_next(r, NOW + 1, client=s)
    assert again['id'] == b['id'] and again['done_steps'] == []   # 갔는지 모름 → 처음부터
    assert ks.resend(r, 'nope', NOW) is not None


def test_room_unmapped_after_queue_is_failed_not_sent(monkeypatch):
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    monkeypatch.setattr(ks, 'ROOM_CHANNELS', {})
    assert ks.take_next(r, NOW, client=s) is None
    assert ks.load_job(r, a['id'])['status'] == ks.ST_FAILED


def test_watch_alerts_stale_queue():
    r = FakeRedis()
    _job(r)
    assert ks.watch_alerts(r, NOW + 60) == []
    keys = [k for k, _ in ks.watch_alerts(r, NOW + ks.QUEUE_STALE_SEC + 60)]
    assert keys == ['kakao_send_stale']


def test_card_update_failure_does_not_break_flow():
    class Broken(FakeSlack):
        def chat_update(self, **kw):
            raise RuntimeError('down')
    r = FakeRedis()
    a = _job(r)
    assert ks.take_next(r, NOW, client=Broken())['id'] == a['id']


def test_pin_cards_once():
    r, s = FakeRedis(), FakeSlack()
    ks.ensure_pin_cards(r, s)
    n = len(s.posts)
    assert n == len(kb.ROOM_CHANNELS) and len(s.pins) == n
    ks.ensure_pin_cards(r, s)
    assert len(s.posts) == n


def test_reply_blocks():
    blocks = kb.reply_blocks('*김과장*\n출고', '김과장', '출고')
    assert blocks[0]['accessory']['action_id'] == ks.A_REPLY
    assert json.loads(blocks[0]['accessory']['value']) == {'s': '김과장', 't': '출고'}
    assert kb.reply_blocks('가' * 3000, 'x', 'y') is None


# ── 슬랙 창 ──

class FakeApp:
    def __init__(self):
        self.actions, self.views = {}, {}

    def action(self, aid):
        def deco(fn):
            self.actions[aid] = fn
            return fn
        return deco

    def view(self, cid):
        def deco(fn):
            self.views[cid] = fn
            return fn
        return deco

    def event(self, name):
        def deco(fn):
            self.events = getattr(self, 'events', {})
            self.events[name] = fn
            return fn
        return deco


class Ack:
    def __init__(self):
        self.kw = None

    def __call__(self, **kw):
        self.kw = kw


@pytest.fixture
def slack_app(monkeypatch):
    r = FakeRedis()
    monkeypatch.setattr(sk, '_redis', lambda: r)
    app = FakeApp()
    sk.register_kakao_handlers(app)
    app.r = r
    return app


def _submit(app, s, text='', files=None, channel=ELIM_CH, room=ELIM, user='U1', view_id=None):
    import uuid
    view = {'id': view_id or uuid.uuid4().hex, 'private_metadata': json.dumps({'channel': channel, 'room': room}),
            'state': {'values': {'text': {'text': {'value': text}}, 'files': {'files': {'files': files or []}}}}}
    ack = Ack()
    app.views[ks.V_SEND](ack=ack, body={'user': {'id': user}}, client=s, view=view)
    return ack


def test_send_view_queues_and_posts_card(slack_app, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '김민재 매니저')
    s = FakeSlack()
    ack = _submit(slack_app, s, text='출고 부탁드립니다')
    assert ack.kw == {}
    assert slack_app.r.llen(ks.K_QUEUE) == 1
    job = ks.load_job(slack_app.r, slack_app.r.lindex(ks.K_QUEUE, 0))
    assert job['kakao_text'] == '[김민재 매니저] 출고 부탁드립니다' and job['card_ts'] == '1.1'
    assert s.posts[0]['channel'] == ELIM_CH


def test_send_view_rejects_non_staff(slack_app, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '')
    ack = _submit(slack_app, FakeSlack(), text='hi')
    assert ack.kw['response_action'] == 'errors'
    assert slack_app.r.llen(ks.K_QUEUE) == 0


def test_send_view_rejects_empty_and_wrong_channel(slack_app, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '김민재 매니저')
    assert _submit(slack_app, FakeSlack(), text='  ').kw['response_action'] == 'errors'
    assert _submit(slack_app, FakeSlack(), text='hi', channel='COTHER').kw['response_action'] == 'errors'
    assert _submit(slack_app, FakeSlack(), text='hi', room='다른 방').kw['response_action'] == 'errors'
    assert slack_app.r.llen(ks.K_QUEUE) == 0


def test_compose_button_outside_linked_channel(slack_app):
    s = FakeSlack()
    slack_app.actions[ks.A_COMPOSE](ack=lambda: None, body={'channel': {'id': 'COTHER'}, 'user': {'id': 'U1'},
                                                             'trigger_id': 't'}, client=s)
    assert not s.views and s.eph
    slack_app.actions[ks.A_COMPOSE](ack=lambda: None, body={'channel': {'id': ELIM_CH}, 'user': {'id': 'U1'},
                                                             'trigger_id': 't'}, client=s)
    meta = json.loads(s.views[0]['view']['private_metadata'])
    assert meta['room'] == ELIM


def test_resend_button(slack_app, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '김민재 매니저')
    r, s = slack_app.r, FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    fin(r, a['id'], {'ok': False, 'pressed_send': True}, NOW, client=s)
    slack_app.actions[ks.A_RESEND](ack=lambda: None, body={'channel': {'id': ELIM_CH}, 'user': {'id': 'U1'},
                                                            'actions': [{'value': a['id']}]}, client=s)
    assert ks.load_job(r, a['id'])['status'] == ks.ST_QUEUED


# ── 폰 주소 ──

@pytest.fixture
def phone(monkeypatch):
    r = FakeRedis()
    monkeypatch.setenv('KAKAO_BRIDGE_TOKENS', 'fold:s3cret')
    monkeypatch.setattr(ki, '_redis', lambda: r)
    monkeypatch.setattr(ks, 'kakao_client', lambda: FakeSlack())
    app = Flask(__name__)
    app.register_blueprint(ki.kakao_bp)
    c = app.test_client()
    c.fake_redis = r
    return c


def test_route_next_empty_and_auth(phone):
    assert phone.post('/kakao/outbox/next', json={'token': 'bad'}).status_code == 401
    res = phone.post('/kakao/outbox/next', json={'token': 's3cret'})
    assert res.status_code == 200 and res.get_json() == {'job': None}


def test_route_next_result_and_file(phone, monkeypatch):
    r = phone.fake_redis
    a = _job(r, files=[{'name': 'a.pdf', 'mimetype': 'application/pdf', 'size': 3, 'url_private': 'u'}])
    got = phone.post('/kakao/outbox/next', json={'token': 's3cret'}).get_json()['job']
    assert got['id'] == a['id'] and got['files'][0]['name'] == 'a.pdf'
    monkeypatch.setattr(ks, 'fetch_file', lambda job, idx: (b'%PDF', 'a.pdf', 'application/pdf'))
    f = phone.post('/kakao/outbox/file', json={'token': 's3cret', 'job': a['id'], 'idx': 0})
    assert f.status_code == 200 and f.data == b'%PDF'
    assert phone.post('/kakao/outbox/file', json={'token': 's3cret', 'job': a['id'], 'idx': 5}).status_code == 404
    assert phone.post('/kakao/outbox/progress', json={'token': 's3cret', 'job': a['id'],
                                                      'attempt': got['attempt']}).get_json() == {'go': True}
    assert phone.post('/kakao/outbox/progress', json={'token': 's3cret', 'job': a['id'],
                                                      'attempt': 'old'}).get_json() == {'go': False}
    res = phone.post('/kakao/outbox/result', json={'token': 's3cret', 'job': a['id'], 'ok': True,
                                                   'attempt': got['attempt'], 'done_steps': ['text', 'file:0']})
    assert res.get_json() == {'status': 'sent'}
    # 끝난 작업의 파일은 더 내주지 않는다
    assert phone.post('/kakao/outbox/file', json={'token': 's3cret', 'job': a['id'], 'idx': 0}).status_code == 404


def test_route_file_fetch_failure_is_502(phone, monkeypatch):
    r = phone.fake_redis
    a = _job(r, files=[{'name': 'a.pdf', 'mimetype': 'application/pdf', 'size': 3, 'url_private': 'u'}])
    phone.post('/kakao/outbox/next', json={'token': 's3cret'})

    def boom(job, idx):
        raise RuntimeError('slack down')
    monkeypatch.setattr(ks, 'fetch_file', boom)
    assert phone.post('/kakao/outbox/file', json={'token': 's3cret', 'job': a['id'], 'idx': 0}).status_code == 502


def test_heartbeat_clicker_off_alerts():
    class R(FakeRedis):
        def __init__(self):
            super().__init__()
            self.h = {}

        def hset(self, name, key=None, value=None, mapping=None):
            self.h.setdefault(name, {}).update({k: str(v) for k, v in (mapping or {}).items()})

        def hgetall(self, name):
            return dict(self.h.get(name, {}))

        def expire(self, *a):
            pass
    r = R()
    r.delete = lambda k: (r.kv.pop(k, None), r.h.pop(k, None))
    kb.record_heartbeat(r, {'listener': 'true', 'clicker': 'false', 'network': 'wifi', 'battery': 80,
                            'charging': 'true', 'queue': 0}, 'fold', now=NOW)
    assert 'kakao_hb_clicker' in {k for k, _ in kb.heartbeat_alerts(r, now=NOW)}


# ── 점검 반영 (12-04) ──

def test_old_attempt_result_ignored():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    assert ks.finish(r, a['id'], {'ok': True, 'attempt': 'old'}, NOW, client=s)['status'] == ks.ST_SENDING
    assert ks.finish(r, a['id'], {'ok': True}, NOW, client=s)['status'] == ks.ST_SENDING


def test_progress_extends_lease():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    got = ks.take_next(r, NOW, client=s)
    assert ks.progress(r, a['id'], got['attempt'], NOW + ks.LEASE_SEC - 10)
    assert ks.expire_stale(r, NOW + ks.LEASE_SEC + 1, client=s) is None
    assert ks.load_job(r, a['id'])['status'] == ks.ST_SENDING
    assert not ks.progress(r, a['id'], 'other', NOW)


def test_late_ok_after_unknown_and_resend_is_not_sent_twice():
    """기한이 지나 '갔는지 모름' → 사람이 [다시 보내기] → 그 뒤 폰의 '보냄'이 늦게 옴: 전송으로 고치고 다시 보내지 않는다."""
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    got = ks.take_next(r, NOW, client=s)
    ks.expire_stale(r, NOW + ks.LEASE_SEC + 1, client=s)
    assert ks.resend(r, a['id'], NOW + ks.LEASE_SEC + 2) is None
    late = ks.finish(r, a['id'], {'ok': True, 'attempt': got['attempt']}, NOW + ks.LEASE_SEC + 3, client=s)
    assert late['status'] == ks.ST_SENT
    assert ks.take_next(r, NOW + ks.LEASE_SEC + 4, client=s) is None


def test_resend_refused_while_phone_active_and_double_click():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    ks.take_next(r, NOW, client=s)
    job = ks.load_job(r, a['id'])
    job['status'] = ks.ST_UNKNOWN
    ks.save_job(r, job)                       # 상태만 바뀌고 폰은 아직 처리 중
    assert '처리하고' in ks.resend(r, a['id'], NOW)
    r.delete(ks.K_ACTIVE)
    r.delete(ks.K_RESEND_LOCK + a['id'])
    assert ks.resend(r, a['id'], NOW) is None
    assert ks.resend(r, a['id'], NOW) == '이미 다시 보내는 중입니다.'


def test_orphan_queued_job_requeued_and_orphan_sending_unknown():
    r, s = FakeRedis(), FakeSlack()
    a = _job(r)
    r.l[ks.K_QUEUE] = []                      # Redis 순단으로 줄에서 빠짐
    ks.expire_stale(r, NOW + 30, client=s)
    assert r.llen(ks.K_QUEUE) == 0            # 1분은 기다린다(막 넣는 중일 수 있음)
    ks.expire_stale(r, NOW + 120, client=s)
    assert r.lindex(ks.K_QUEUE, 0) == a['id']
    ks.take_next(r, NOW + 130, client=s)
    r.delete(ks.K_ACTIVE)                     # 처리 중 표시가 사라짐
    ks.expire_stale(r, NOW + 300, client=s)
    assert ks.load_job(r, a['id'])['status'] == ks.ST_UNKNOWN


def test_view_double_submit_queues_once(slack_app, monkeypatch):
    import threading
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '김민재 매니저')

    class Now:
        def __init__(self, target, args=(), daemon=None):
            self.t, self.a = target, args

        def start(self):
            self.t(*self.a)
    monkeypatch.setattr(threading, 'Thread', Now)
    s = FakeSlack()
    _submit(slack_app, s, text='출고 부탁드립니다', view_id='V1')
    _submit(slack_app, s, text='출고 부탁드립니다', view_id='V1')
    assert slack_app.r.llen(ks.K_QUEUE) == 1 and len(s.posts) == 1


def test_staff_lookup_error_message(slack_app, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: None)
    ack = _submit(slack_app, FakeSlack(), text='hi')
    assert '오류' in ack.kw['errors']['text']


def test_send_channels_gate(monkeypatch, slack_app):
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', 'C0CPE3AJG82')
    assert ks.send_enabled('C0CPE3AJG82') and not ks.send_enabled(ELIM_CH)
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', '')
    assert not ks.send_enabled('C0CPE3AJG82')
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', 'C0CPE3AJG82')
    r, s = FakeRedis(), FakeSlack()
    ks.ensure_pin_cards(r, s)
    assert [p['channel'] for p in s.posts] == ['C0CPE3AJG82']
    # 꺼진 채널: 창이 안 열리고, 줄에 있던 것도 보내지 않는다
    slack_app.actions[ks.A_COMPOSE](ack=lambda: None, body={'channel': {'id': ELIM_CH}, 'user': {'id': 'U1'},
                                                             'trigger_id': 't'}, client=s)
    assert not s.views and '시험 중' in s.eph[-1]['text']
    a = _job(r)
    assert ks.take_next(r, NOW, client=s) is None
    assert ks.load_job(r, a['id'])['status'] == ks.ST_FAILED


# ── 실시간 방식: 채널에 바로 쓴 글 (12-04) ──

def _ev(**kw):
    e = {'type': 'message', 'channel': ELIM_CH, 'user': 'U1', 'ts': '100.1', 'text': '출고 부탁드립니다'}
    e.update(kw)
    return e


@pytest.fixture
def staff(monkeypatch):
    r = FakeRedis()
    r.kv['__hash__' + kb.K_HEARTBEAT] = {'app_version': '2.10'}
    monkeypatch.setattr(sk, '_redis', lambda: r)
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '김민재 매니저')
    return r


def test_channel_message_queues_with_hourglass(staff):
    s = FakeSlack()
    sk.handle_channel_message(_ev(), s)
    job = ks.load_job(staff, staff.lindex(ks.K_QUEUE, 0))
    assert job['kakao_text'] == '[김민재 매니저] 출고 부탁드립니다' and job['msg_ts'] == '100.1'
    assert s.rx == {ks.RX_WAIT}
    sk.handle_channel_message(_ev(), s)            # 슬랙이 같은 글을 또 보내도 한 번만
    assert staff.llen(ks.K_QUEUE) == 1


def test_channel_message_skips_thread_bot_edit_and_disabled(staff, monkeypatch):
    s = FakeSlack()
    sk.handle_channel_message(_ev(thread_ts='99.0', ts='100.2'), s)
    sk.handle_channel_message(_ev(bot_id='B1', ts='100.3'), s)
    sk.handle_channel_message(_ev(subtype='message_changed', ts='100.4'), s)
    sk.handle_channel_message(_ev(channel='COTHER', ts='100.5'), s)
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', 'C0CPE3AJG82')
    sk.handle_channel_message(_ev(ts='100.6'), s)
    assert staff.llen(ks.K_QUEUE) == 0
    # 스레드 첫 글(thread_ts == ts)은 채널 글이다
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', '*')
    sk.handle_channel_message(_ev(thread_ts='100.7', ts='100.7'), s)
    assert staff.llen(ks.K_QUEUE) == 1


def test_channel_message_with_files(staff):
    s = FakeSlack()
    sk.handle_channel_message(_ev(subtype='file_share', text='', files=[
        {'id': 'F1', 'name': '도면.pdf', 'mimetype': 'application/pdf', 'size': 9, 'url_private': 'u'}]), s)
    job = ks.load_job(staff, staff.lindex(ks.K_QUEUE, 0))
    assert job['kakao_text'] == '[김민재 매니저] 파일' and job['files'][0]['name'] == '도면.pdf'


def test_kakao_text_names_file_only_posts():
    img = {'mimetype': 'image/png'}
    pdf = {'mimetype': 'application/pdf'}
    assert ks.kakao_text('광일', '', [img]) == '[광일] 사진'
    assert ks.kakao_text('광일', ' ', [img, img, pdf]) == '[광일] 사진 2장, 파일'
    assert ks.kakao_text('광일', '', [pdf, pdf]) == '[광일] 파일 2개'
    assert ks.kakao_text('광일', '도면 보냅니다', [pdf]) == '[광일] 도면 보냅니다'
    assert ks.kakao_text('광일', '', []) == ''


def test_channel_message_non_staff_gets_warning_thread(staff, monkeypatch):
    monkeypatch.setattr(sk, '_staff_name', lambda c, u: '')
    s = FakeSlack()
    sk.handle_channel_message(_ev(), s)
    assert staff.llen(ks.K_QUEUE) == 0
    assert s.rx == {ks.RX_FAIL}
    assert s.posts[-1]['thread_ts'] == '100.1' and '인사카드' in s.posts[-1]['text']


def test_reactions_follow_status_and_resend_note(staff):
    s = FakeSlack()
    sk.handle_channel_message(_ev(), s)
    jid = staff.lindex(ks.K_QUEUE, 0)
    ks.take_next(staff, NOW, client=s)
    fin(staff, jid, {'ok': False, 'pressed_send': True, 'error': '확인 못함'}, NOW, client=s)
    assert s.rx == {ks.RX_UNKNOWN}
    job = ks.load_job(staff, jid)
    assert job['note_ts'] and s.posts[-1]['thread_ts'] == '100.1'
    assert ks.resend(staff, jid, NOW) is None
    ks.update_card(ks.load_job(staff, jid), s, staff)
    ks.take_next(staff, NOW + 1, client=s)
    fin(staff, jid, {'ok': True}, NOW + 2, client=s)
    assert s.rx == {ks.RX_SENT}
    assert '다시 보내서' in s.updates[-1]['text']


def test_slack_to_plain():
    s = FakeSlack()
    assert sk.slack_to_plain('a &amp; b &lt;c&gt;') == 'a & b <c>'
    assert sk.slack_to_plain('<https://x.com|여기>') == '여기 (https://x.com)'
    assert sk.slack_to_plain('<https://x.com>') == 'https://x.com'
    assert sk.slack_to_plain('<@U1> 확인', s) == '@민재 확인'
    assert sk.slack_to_plain('<mailto:a@b.c|a@b.c>') == 'a@b.c'


def test_pin_card_upgrade_from_button_version():
    r, s = FakeRedis(), FakeSlack()
    r.set(ks.K_PIN + 'C0CPE3AJG82', '1.5')       # 예전 버튼 카드
    import os
    os.environ['KAKAO_SEND_CHANNELS'] = 'C0CPE3AJG82'
    ks.ensure_pin_cards(r, s)
    assert not s.posts and s.updates[-1]['ts'] == '1.5' and 'actions' not in json.dumps(s.updates[-1]['blocks'])
    ks.ensure_pin_cards(r, s)
    assert len(s.updates) == 1


# ── 슬랙 이모지 → 카톡 공감 (12-04) ──

def _rx(**kw):
    e = {'type': 'reaction_added', 'user': 'U1', 'reaction': '+1', 'item': {'type': 'message', 'channel': ELIM_CH, 'ts': '200.1'}}
    e.update(kw)
    return e


def _posted(r, ts='200.1', text='12일 출고 가능합니다', media=False):
    kb.remember_posted(r, ELIM_CH, ts, {'room': ELIM, 'sender': '윤현국', 'sent_at': 123}, text, media)


def test_reaction_label_maps_kakao_six():
    assert ks.reaction_label('+1') == '좋아요' and ks.reaction_label('+1::skin-tone-3') == '좋아요'
    assert ks.reaction_label('heart') == '하트' and ks.reaction_label('white_check_mark') == '체크'
    assert ks.reaction_label('rocket') is None
    t = ks.reaction_target('-1')                                 # 슬랙 👎 이름은 '-1'
    assert t['names'][0] == '엄지내림' and t['fallback'] == ''
    assert ks.reaction_target('clap')['fallback'] == '좋아요' and ks.reaction_target('heart_hands')['label'] == '손하트'


def test_reaction_on_kakao_message_queues_once(staff):
    s = FakeSlack()
    _posted(staff)
    sk.handle_reaction(_rx(), s)
    sk.handle_reaction(_rx(user='U2', reaction='heart'), s)   # 두 번째 공감은 보내지 않는다(카톡에서 바뀜·취소)
    assert staff.llen(ks.K_QUEUE) == 1
    job = ks.load_job(staff, staff.lindex(ks.K_QUEUE, 0))
    v = ks.phone_view(job)
    assert v['kind'] == 'react' and v['react'] == {'label': '좋아요', 'names': [], 'fallback': '', 'sender': '윤현국',
                                                   'text': '12일 출고 가능합니다', 'sent_at': 123}
    assert not s.rx if hasattr(s, 'rx') else True             # 슬랙 글에 ⏳ 같은 상태 이모지를 달지 않는다


def test_reaction_ignored_for_unknown_emoji_staff_post_and_disabled(staff, monkeypatch):
    s = FakeSlack()
    _posted(staff)
    sk.handle_reaction(_rx(reaction='rocket'), s)
    sk.handle_reaction(_rx(item={'type': 'message', 'channel': ELIM_CH, 'ts': '999.9'}), s)   # 카톡에서 온 글 아님
    monkeypatch.setenv('KAKAO_SEND_CHANNELS', 'C0CPE3AJG82')
    sk.handle_reaction(_rx(), s)
    assert staff.llen(ks.K_QUEUE) == 0 and not s.eph


def test_reaction_on_media_post_explains(staff):
    s = FakeSlack()
    _posted(staff, text='사진 3장을 보냈습니다', media=True)
    sk.handle_reaction(_rx(), s)
    assert staff.llen(ks.K_QUEUE) == 0 and '사진·파일' in s.eph[-1]['text']


def test_reaction_job_failure_tells_reactor_once(staff):
    s = FakeSlack()
    _posted(staff)
    sk.handle_reaction(_rx(), s)
    jid = staff.lindex(ks.K_QUEUE, 0)
    ks.take_next(staff, NOW, client=s)
    fin(staff, jid, {'ok': False, 'pressed_send': True, 'error': '눌렀지만 확인 못함'}, NOW, client=s)
    job = ks.load_job(staff, jid)
    assert job['status'] == ks.ST_UNKNOWN and len(s.eph) == 1 and s.eph[0]['user'] == 'U1'
    ks.update_card(job, s, staff)
    assert len(s.eph) == 1 and not s.posts


def test_reaction_job_ok_does_not_touch_recent(staff, monkeypatch):
    called = []
    monkeypatch.setattr(ks, 'remember_recent', lambda *a: called.append(a))
    s = FakeSlack()
    _posted(staff)
    sk.handle_reaction(_rx(), s)
    jid = staff.lindex(ks.K_QUEUE, 0)
    ks.take_next(staff, NOW, client=s)
    fin(staff, jid, {'ok': True}, NOW, client=s)
    assert ks.load_job(staff, jid)['status'] == ks.ST_SENT and not called and not s.eph


def test_reaction_job_not_handed_to_old_app_and_can_retry(staff):
    s = FakeSlack()
    staff.kv['__hash__' + kb.K_HEARTBEAT] = {'app_version': '2.9'}
    _posted(staff)
    sk.handle_reaction(_rx(), s)
    jid = staff.lindex(ks.K_QUEUE, 0)
    assert ks.take_next(staff, NOW, client=s) is None           # 옛 앱은 공감을 '빈 보내기'로 성공 처리한다
    assert ks.load_job(staff, jid)['status'] == ks.ST_FAILED and '2.10' in s.eph[-1]['text']
    staff.kv['__hash__' + kb.K_HEARTBEAT] = {'app_version': '2.10'}
    sk.handle_reaction(_rx(), s)                                 # 앱을 올린 뒤 이모지를 다시 달면 다시 간다
    assert ks.take_next(staff, NOW, client=s)['kind'] == 'react'
