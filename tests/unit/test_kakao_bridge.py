# -*- coding: utf-8 -*-
"""카톡 봇 폰 → 슬랙 (1단계 받기·살아 있음 신호) — 2026-12-03."""
import base64
import json
import sys

import pytest
from flask import Flask

sys.path.insert(0, '.')

import dashboard.blueprints.kakao_inbound as ki
import dashboard.services.kakao_bridge as kb


class FakeRedis:
    def __init__(self):
        self.kv, self.h, self.l = {}, {}, {}

    def get(self, k):
        return self.kv.get(k)

    def set(self, k, v, nx=False, ex=None):
        if nx and k in self.kv:
            return None
        self.kv[k] = str(v)
        return True

    def delete(self, k):
        self.kv.pop(k, None)
        self.h.pop(k, None)

    def hset(self, name, key=None, value=None, mapping=None):
        d = self.h.setdefault(name, {})
        if mapping:
            d.update({k: str(v) for k, v in mapping.items()})
        if key is not None:
            d[key] = str(value)

    def hgetall(self, name):
        return dict(self.h.get(name, {}))

    def lpush(self, name, v):
        self.l.setdefault(name, []).insert(0, v)

    def llen(self, name):
        return len(self.l.get(name, []))

    def ltrim(self, name, a, b):
        self.l[name] = self.l.get(name, [])[a:b + 1]

    def incr(self, k):
        self.kv[k] = str(int(self.kv.get(k) or 0) + 1)
        return int(self.kv[k])

    def lrange(self, name, a, b):
        return list(self.l.get(name, []))[a:None if b == -1 else b + 1]

    def expire(self, name, ttl):
        pass


class FakeSlack:
    def __init__(self, fail=False):
        self.posts, self.files, self.fail = [], [], fail

    def chat_postMessage(self, **kw):
        if self.fail:
            raise RuntimeError('slack down')
        self.posts.append(kw)

    def files_upload_v2(self, **kw):
        if self.fail:
            raise RuntimeError('slack down')
        self.files.append(kw)


class _SlackErr(Exception):
    def __init__(self, code):
        super().__init__(code)
        self.response = {'error': code}


ELIM = 'LG엘림+아이티글로벌'
NOW = 1_800_000_000.0


def _msg(**kw):
    base = {'room': ELIM, 'sender': '김과장', 'text': '내일 오전 출고 가능합니다', 'sent_at': int(NOW * 1000),
            'is_group': True}
    base.update(kw)
    return base


def test_posts_to_room_channel_and_dedups():
    r, s = FakeRedis(), FakeSlack()
    res = kb.ingest_message(r, _msg(), now=NOW, client=s)
    assert res == {'status': 'posted', 'channel': 'C0CP8E77JEQ'}
    assert s.posts[0]['channel'] == 'C0CP8E77JEQ'
    assert '*김과장*' in s.posts[0]['text'] and '출고' in s.posts[0]['text']
    assert kb.ingest_message(r, _msg(), now=NOW, client=s)['status'] == 'duplicate'
    assert len(s.posts) == 1


def test_same_text_different_time_is_not_duplicate():
    r, s = FakeRedis(), FakeSlack()
    kb.ingest_message(r, _msg(text='네'), now=NOW, client=s)
    kb.ingest_message(r, _msg(text='네', sent_at=int(NOW * 1000) + 5000), now=NOW, client=s)
    assert len(s.posts) == 2


def test_room_name_spacing_normalized():
    assert kb.channel_for('  SAMSUNG삼한+아이티글로벌   신규 ') == 'C0CPZ4BQMK2'


def test_slack_failure_releases_claim_so_retry_posts():
    r = FakeRedis()
    with pytest.raises(kb.PostError):
        kb.ingest_message(r, _msg(), now=NOW, client=FakeSlack(fail=True))
    s = FakeSlack()
    assert kb.ingest_message(r, _msg(), now=NOW, client=s)['status'] == 'posted'
    assert len(s.posts) == 1


def test_unmatched_room_kept_and_admin_notified():
    r, s, sent = FakeRedis(), FakeSlack(), []
    res = kb.ingest_message(r, _msg(room='바뀐 방 이름'), now=NOW, client=s,
                            notify=lambda k, t: sent.append((k, t)))
    assert res['status'] == 'kept'
    assert not s.posts
    kept = json.loads(r.l[kb.K_UNMATCHED][0])
    assert kept['room'] == '바뀐 방 이름' and kept['text'].startswith('내일')
    assert sent and '바뀐 방 이름' in sent[0][1]


def test_one_to_one_chat_never_posted_to_room_channel():
    r, s = FakeRedis(), FakeSlack()
    res = kb.ingest_message(r, _msg(room=ELIM, is_group=False), now=NOW, client=s)
    assert res['status'] == 'kept' and not s.posts


def test_slack_markup_escaped():
    r, s = FakeRedis(), FakeSlack()
    kb.ingest_message(r, _msg(text='<!channel> 확인 <https://x|견적서>'), now=NOW, client=s)
    t = s.posts[0]['text']
    assert '<!channel>' not in t and '&lt;!channel&gt;' in t


def test_image_uploaded_with_caption():
    r, s = FakeRedis(), FakeSlack()
    img = base64.b64encode(b'\x89PNG fake').decode()
    kb.ingest_message(r, _msg(text='사진을 보냈습니다.', image_b64=img, image_mime='image/png'), now=NOW, client=s)
    f = s.files[0]
    assert f['channel'] == 'C0CP8E77JEQ' and f['file_uploads'][0]['filename'].endswith('.png')
    assert '사진을 보냈습니다' not in f['initial_comment']      # 알림 글자는 빼고 보낸 사람만


def test_media_only_text_without_files_says_check_kakao():
    r, s = FakeRedis(), FakeSlack()
    kb.ingest_message(r, _msg(text='사진 5장을 보냈습니다.'), now=NOW, client=s)
    assert '봇 폰이 사진·파일을 꺼내지 못했습니다 — 카톡 방에서 확인' in s.posts[0]['text']
    kb.ingest_message(r, _msg(text='파일: 견적서.pdf', media_note='파일이 커서(12MB) 옮기지 못함', sent_at=2),
                      now=NOW, client=s)
    assert '꺼내지 못했습니다(파일이 커서(12MB) 옮기지 못함) — 카톡 방에서 확인' in s.posts[1]['text']
    kb.ingest_message(r, _msg(text='이모티콘을 보냈습니다.', sent_at=3), now=NOW, client=s)
    assert '⚠️' not in s.posts[2]['text']
    # 사람이 직접 친 글은 알림 글자가 아니다 — 경고 없음
    for i, t in enumerate(['사진 2장 보내드려요', '파일: 확인했습니다', '사진']):
        kb.ingest_message(r, _msg(text=t, sent_at=10 + i), now=NOW, client=s)
        assert '⚠️' not in s.posts[-1]['text'], t
    # 나눠 보낸 뒤 조각이 파일 없이 까닭만 와도 올라간다(빈 글로 보관하지 않음)
    res = kb.ingest_message(r, _msg(text='', part='2/2', media_note='사진·파일이 너무 커서 옮기지 못함', sent_at=20),
                            now=NOW, client=s)
    assert res['status'] == 'posted' and '너무 커서 옮기지 못함' in s.posts[-1]['text']


def test_file_upload_temporary_error_retried_twice_then_text():
    class UpFail(FakeSlack):
        def files_upload_v2(self, **kw):
            raise RuntimeError('timeout')
    r, s = FakeRedis(), UpFail()
    m = _msg(text='파일: 견적서.pdf', files=[{'name': '견적서.pdf', 'b64': base64.b64encode(b'x').decode()}])
    for _ in range(2):
        with pytest.raises(kb.PostError):
            kb.ingest_message(r, m, now=NOW, client=s)
    assert kb.ingest_message(r, m, now=NOW, client=s)['status'] == 'posted'
    assert '사진·파일을 슬랙에 올리지 못함' in s.posts[-1]['text']


def test_bundle_files_uploaded_in_one_post_and_parts_deduped_apart():
    """앱 1.7: 카톡 [공유]로 꺼낸 사진 묶음·파일을 한 글에 함께 올린다. 많으면 나눠 온 조각(part)마다 따로 중복 확인."""
    r, s = FakeRedis(), FakeSlack()
    b = lambda x: base64.b64encode(x).decode()
    files = [{'name': '사진_1.jpg', 'mime': 'image/jpeg', 'b64': b(b'a')},
             {'name': '사진_2.jpg', 'mime': 'image/jpeg', 'b64': b(b'b')},
             {'name': '깨짐.jpg', 'mime': 'image/jpeg', 'b64': '!!!'}]
    m = _msg(text='사진 3장을 보냈습니다.', files=files)
    assert kb.ingest_message(r, m, now=NOW, client=s)['status'] == 'posted'
    up = s.files[0]
    assert [f['filename'] for f in up['file_uploads']] == ['사진_1.jpg', '사진_2.jpg']
    assert '사진 3장을 보냈습니다' not in up['initial_comment'] and '빠진 파일 있음: 깨짐.jpg' in up['initial_comment']
    assert kb.ingest_message(r, m, now=NOW, client=s)['status'] == 'duplicate'
    m2 = dict(m, text='', part='2/2', files=files[:1])
    assert kb.ingest_message(r, m2, now=NOW, client=s)['status'] == 'posted'
    assert '사진·파일 2/2' in s.files[1]['initial_comment']


def test_late_message_shows_original_time():
    r, s = FakeRedis(), FakeSlack()
    kb.ingest_message(r, _msg(sent_at=int((NOW - 3600) * 1000)), now=NOW, client=s)
    assert '_카톡 ' in s.posts[0]['text']


def test_broken_image_still_posts_text_with_warning():
    r, s = FakeRedis(), FakeSlack()
    res = kb.ingest_message(r, _msg(text='사진을 보냈습니다.', image_b64='!!!notbase64'), now=NOW, client=s)
    assert res['status'] == 'posted' and not s.files
    assert '사진 데이터가 깨짐' in s.posts[0]['text'] and '준비 중' not in s.posts[0]['text']


def test_image_upload_failure_falls_back_to_text():
    class ImgFail(FakeSlack):
        def files_upload_v2(self, **kw):
            raise RuntimeError('upload timeout')
    r, s = FakeRedis(), ImgFail()
    img = base64.b64encode(b'jpgdata').decode()
    assert kb.ingest_message(r, _msg(image_b64=img), now=NOW, client=s)['status'] == 'posted'
    assert '사진·파일을 슬랙에 올리지 못함' in s.posts[0]['text']


def test_permanent_slack_error_is_kept_not_retried():
    class NotInChannel(FakeSlack):
        def chat_postMessage(self, **kw):
            raise _SlackErr('not_in_channel')
    r, sent = FakeRedis(), []
    res = kb.ingest_message(r, _msg(), now=NOW, client=NotInChannel(), notify=lambda k, t: sent.append(k))
    assert res['status'] == 'kept'
    assert json.loads(r.l[kb.K_UNMATCHED][0])['reason'] == '슬랙 오류 not_in_channel'
    assert sent == ['kakao_slack_not_in_channel']
    assert kb.ingest_message(r, _msg(), now=NOW, client=NotInChannel())['status'] == 'duplicate'


def test_no_room_no_sender_is_kept():
    r, sent = FakeRedis(), []
    res = kb.ingest_message(r, _msg(room='', sender=''), now=NOW, client=FakeSlack(),
                            notify=lambda k, t: sent.append(k))
    assert res['status'] == 'kept' and sent == ['kakao_no_room']


def test_empty_text_is_kept_quietly():
    r = FakeRedis()
    assert kb.ingest_message(r, _msg(text='  '), now=NOW, client=FakeSlack())['status'] == 'kept'
    assert json.loads(r.l[kb.K_UNMATCHED][0])['reason'] == '빈 글'


def test_lone_surrogate_does_not_crash():
    r, s = FakeRedis(), FakeSlack()
    assert kb.ingest_message(r, _msg(text='확인 \ud83d 부탁'), now=NOW, client=s)['status'] == 'posted'


# ── 살아 있음 신호 ──

def test_no_heartbeat_ever_is_quiet_without_tokens(monkeypatch):
    monkeypatch.setenv('KAKAO_BRIDGE_TOKENS', '')
    assert kb.heartbeat_alerts(FakeRedis(), now=NOW) == []


def test_no_heartbeat_ever_alerts_when_configured(monkeypatch):
    monkeypatch.setenv('KAKAO_BRIDGE_TOKENS', 'fold:x')
    assert [k for k, _ in kb.heartbeat_alerts(FakeRedis(), now=NOW)] == ['kakao_hb_never']


def test_heartbeat_replaces_old_fields():
    r = FakeRedis()
    kb.record_heartbeat(r, {'network': 'wifi', 'queue': 3, 'oldest_queued': int((NOW - 900) * 1000)}, 'fold', now=NOW)
    kb.record_heartbeat(r, {'network': 'wifi', 'queue': 0}, 'fold', now=NOW)
    assert 'oldest_queued' not in r.h[kb.K_HEARTBEAT]


def test_stale_heartbeat_alerts():
    r = FakeRedis()
    kb.record_heartbeat(r, {'network': 'wifi', 'listener': 'true'}, 'fold', now=NOW - 20 * 60)
    keys = [k for k, _ in kb.heartbeat_alerts(r, now=NOW)]
    assert keys == ['kakao_hb_stale']


def test_cellular_alert_once_until_back_on_wifi():
    r = FakeRedis()
    kb.record_heartbeat(r, {'network': 'cellular'}, 'fold', now=NOW)
    assert [k for k, _ in kb.heartbeat_alerts(r, now=NOW)] == ['kakao_hb_cellular']
    assert kb.heartbeat_alerts(r, now=NOW) == []
    kb.record_heartbeat(r, {'network': 'wifi'}, 'fold', now=NOW)
    kb.heartbeat_alerts(r, now=NOW)
    kb.record_heartbeat(r, {'network': 'cellular'}, 'fold', now=NOW)
    assert [k for k, _ in kb.heartbeat_alerts(r, now=NOW)] == ['kakao_hb_cellular']


def test_listener_battery_queue_alerts():
    r = FakeRedis()
    kb.record_heartbeat(r, {'network': 'wifi', 'listener': 'false', 'battery': 15, 'charging': 'false',
                            'queue': 4, 'oldest_queued': int((NOW - 900) * 1000)}, 'fold', now=NOW)
    keys = {k for k, _ in kb.heartbeat_alerts(r, now=NOW)}
    assert keys == {'kakao_hb_listener', 'kakao_hb_battery', 'kakao_hb_queue'}


# ── 라우트 ──

@pytest.fixture
def client(monkeypatch):
    r = FakeRedis()
    monkeypatch.setenv('KAKAO_BRIDGE_TOKENS', 'fold:s3cret')
    monkeypatch.setattr(ki, '_redis', lambda: r)
    monkeypatch.setattr(ki, '_notify', lambda k, t: None)
    app = Flask(__name__)
    app.register_blueprint(ki.kakao_bp)
    c = app.test_client()
    c.fake_redis = r
    return c


def test_route_rejects_bad_token(client):
    assert client.post('/kakao/inbound', json={'token': 'nope'}).status_code == 401


def test_route_not_configured(client, monkeypatch):
    monkeypatch.setenv('KAKAO_BRIDGE_TOKENS', '')
    assert client.post('/kakao/inbound', json={'token': 's3cret'}).status_code == 503


def test_route_slack_failure_is_503(client, monkeypatch):
    monkeypatch.setattr(kb, '_slack_client', lambda: FakeSlack(fail=True))
    resp = client.post('/kakao/inbound', json=dict(_msg(), token='s3cret'))
    assert resp.status_code == 503


def test_route_posts(client, monkeypatch):
    s = FakeSlack()
    monkeypatch.setattr(kb, '_slack_client', lambda: s)
    resp = client.post('/kakao/inbound', json=dict(_msg(), token='s3cret'))
    assert resp.status_code == 200 and resp.get_json()['status'] == 'posted'
    assert len(s.posts) == 1


def test_route_non_json_is_kept_on_phone(client):
    assert client.post('/kakao/inbound', data='room=x', content_type='text/plain').status_code == 415


def test_route_too_large_is_413(client):
    client.application.config['MAX_CONTENT_LENGTH'] = 100
    resp = client.post('/kakao/inbound', json=dict(_msg(), token='s3cret', image_b64='A' * 500))
    assert resp.status_code == 413


def test_route_heartbeat(client):
    resp = client.post('/kakao/heartbeat', json={'token': 's3cret', 'network': 'wifi', 'battery': 80})
    assert resp.status_code == 200
    assert client.fake_redis.h[kb.K_HEARTBEAT]['device'] == 'fold'


def test_mention_staff_turns_kakao_at_into_slack_mention():
    ids = {'주영민': 'U1', '고광일': 'U2', '민재': 'U3'}
    m = kb.mention_staff
    assert m('@주영민 매니저 실외기 , 베이스만 출고해 드리면되나요?', ids) == '<@U1> 실외기 , 베이스만 출고해 드리면되나요?'
    assert m('@주영민매니저님 확인 부탁', ids) == '<@U1> 확인 부탁'
    assert m('@고광일 부장님 @주영민 매니저', ids) == '<@U2> <@U1>'
    assert m('@남진열팀장 일정', ids) == '@남진열팀장 일정'        # 직원 아님 → 그대로
    assert m('메일 a@b.com', ids) == '메일 a@b.com'
    assert m('@주영민 매니저', {}) == '@주영민 매니저'


def test_mention_staff_by_given_name_or_initials():
    rows = [('고광일', 'U2', 'kiko@itg-aircon.com', ''), ('주영민', 'U1', 'ym@itg-aircon.com', ''),
            ('박민우', 'U5', 'mw@itg-aircon.com', ''), ('김민우', 'U6', '', ''),   # '민우'가 둘 → 이름만은 안 씀
            ('박정우', 'U7', '', 'jw@itg-aircon.com'), ('이근혁', '', 'resigned3@x.com', '')]
    ids = kb.staff_aliases(rows)
    assert ids['광일'] == 'U2' and ids['kiko'] == 'U2' and ids['jw'] == 'U7' and ids['mw'] == 'U5'
    assert '민우' not in ids and 'resigned' not in ids
    m = kb.mention_staff
    assert m('@광일 / KiKO 확인부탁드립니다', ids) == '<@U2> 확인부탁드립니다'
    assert m('@광일 부장님 확인', ids) == '<@U2> 확인'
    assert m('@KiKO 확인 @YM 매니저', ids) == '<@U2> 확인 <@U1>'
    assert m('@kikoo 확인', ids) == '@kikoo 확인'                  # 이니셜 뒤에 영문이 더 붙으면 다른 말
    assert m('메일 jw@kiko.com', ids) == '메일 jw@kiko.com'        # 메일 주소는 그대로
    assert m('@민우 확인', ids) == '@민우 확인'                      # 두 사람이라 누군지 모름


def test_format_text_applies_mention(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {'주영민': 'U1'})
    out = kb.format_text('윤현국', '@주영민 매니저 확인 부탁 <b>', 0, NOW)
    assert '<@U1> 확인 부탁 &lt;b&gt;' in out


def test_format_text_reply_quote(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {'주영민': 'U1'})
    out = kb.format_text('윤현국', 'R4271-YM\n확인했습니다.', 0, NOW,
                         reply_to={'nick': '주영민 매니저', 'text': 'R4271-YM\n12월4일 오후1~2시\n\n위현장 실외기만 먼저 출고 부탁드립니다\n설치 및 인수자:남진열팀장\n발주 및 출고'})
    lines = out.split('\n')
    assert lines[0] == '*윤현국*'
    assert lines[1] == '↪ <@U1>에게 답장'
    # 원래 글은 회색 칸(코드 블록) — 빈 줄 하나는 그대로
    assert lines[2:10] == ['```', 'R4271-YM', '12월4일 오후1~2시', '', '위현장 실외기만 먼저 출고 부탁드립니다',
                           '설치 및 인수자:남진열팀장', '발주 및 출고', '```']
    assert lines[10:] == ['R4271-YM', '확인했습니다.']
    out2 = kb.format_text('윤현국', '네', 0, NOW, reply_to={'nick': '아이티글로벌', 'text': '[광일] <테스트> ```x```'})
    assert "↪ 아이티글로벌에게 답장\n```\n[광일] &lt;테스트&gt; '''x'''\n```" in out2
    out3 = kb.format_text('윤현국', '네', 0, NOW, reply_to={'nick': 'x', 'text': '앞부분만', 'cut': True})
    assert '```\n앞부분만 …\n```' in out3
    assert kb.format_text('윤현국', '네', 0, NOW, reply_to={'nick': 'x', 'text': ''}) == kb.format_text('윤현국', '네', 0, NOW)


LONG = ('12월4일 금요일 - 오전9시 제품설치\nG4174-YG\n의정부 서광로 169 고산 대광로제비앙더퍼스트 103동 2202호\n'
        '주거용 단배관 5마력 실외기 1대\n1W-72-1\n1W-3\n1W-4\n설치 및 인수자: 남진열팀장')


def test_reply_quote_completed_from_recent_messages(monkeypatch):
    """카톡은 답장 칸에 원래 글을 약 100자까지만 담는다 → 최근 글에서 앞부분이 같은 글로 다 잇는다(12-04)."""
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {})
    r = FakeRedis()
    room = '슬랙 연동 개발 테스트'
    kb.remember_recent(r, room, '광일 / KiKO', LONG)
    kb.remember_recent(r, room, '다른 사람', LONG + ' 다른 글')          # 보낸 사람이 다르면 쓰지 않음
    cut = LONG[:99].replace('\n', ' ', 1)                                # 줄바꿈·띄어쓰기가 달라도 맞춘다
    got = kb.complete_reply(r, room, {'nick': '광일 / KiKO', 'text': cut + '…'})
    assert got['text'] == LONG and not got.get('cut')
    # 못 찾으면 그대로 + 끝에 '…'
    miss = kb.complete_reply(r, '다른 방', {'nick': '광일 / KiKO', 'text': cut})
    assert miss['cut'] is True and miss['text'] == cut
    # 짧은 원래 글(안 잘림)은 건드리지 않는다
    short = {'nick': '광일 / KiKO', 'text': '12월4일'}
    assert kb.complete_reply(r, room, short) is short
    # 우리가 카톡으로 보낸 글(보낸 사람 칸 비움)은 봇 이름으로 보여도 맞춘다
    kb.remember_recent(r, room, '', '[주영민 매니저] ' + LONG)
    got2 = kb.complete_reply(r, room, {'nick': '아이티글로벌', 'text': ('[주영민 매니저] ' + LONG)[:99]})
    assert got2['text'] == '[주영민 매니저] ' + LONG


def test_ingest_remembers_text_and_completes_reply(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {})
    r, s = FakeRedis(), FakeSlack()
    room = '슬랙 연동 개발 테스트'
    monkeypatch.setitem(kb._ROOMS_NORM, kb.norm_room(room), 'C0TEST')
    kb.ingest_message(r, {'room': room, 'sender': '광일 / KiKO', 'text': LONG, 'sent_at': 1}, now=NOW, client=s)
    kb.ingest_message(r, {'room': room, 'sender': '윤현국', 'text': '확인부탁드립니다', 'sent_at': 2,
                          'reply_to': {'nick': '광일 / KiKO', 'text': LONG[:99]}}, now=NOW, client=s)
    assert '설치 및 인수자: 남진열팀장' in s.posts[-1]['text'] and ' …' not in s.posts[-1]['text']


def test_reply_lookup_failures_warn_once_at_five(caplog):
    class R:
        def __init__(self): self.v = {}
        def incr(self, k): self.v[k] = self.v.get(k, 0) + 1; return self.v[k]
        def expire(self, k, s): pass
        def delete(self, k): self.v.pop(k, None)
    r = R()
    import logging
    with caplog.at_level(logging.ERROR):
        for _ in range(6):
            kb._track_reply_lookup(r, {'reply_lookup': 'failed'}, '방', '사람')
    assert sum('연속 실패' in m for m in caplog.messages) == 1
    kb._track_reply_lookup(r, {'reply_lookup': 'ok'}, '방', '사람')
    assert kb.K_LOOKUP_FAIL not in r.v


def test_wait_shared_waits_until_file_message_is_in_channel():
    """12-04: 파일 글이 늦게 떠서 다음 글이 사진 위에 끼던 것 — 채널에 보일 때까지 기다린다."""
    calls = []

    class C:
        def files_info(self, file):
            calls.append(file)
            shares = {} if len(calls) < 3 else {'public': {'C1': [{'ts': '1.2'}]}}
            return {'file': {'id': file, 'shares': shares}}

    slept = []
    assert kb._wait_shared(C(), {'files': [{'id': 'F1'}, {'id': 'F2'}]}, 'C1', sleep=slept.append) is True
    assert calls == ['F2', 'F2', 'F2'] and len(slept) == 2


def test_wait_shared_gives_up_quietly():
    class Boom:
        def files_info(self, file):
            raise _SlackErr('missing_scope')

    assert kb._wait_shared(Boom(), {'files': [{'id': 'F1'}]}, 'C1', sleep=lambda s: None) is False
    assert kb._wait_shared(Boom(), None, 'C1') is False

    class Never:
        def files_info(self, file):
            return {'file': {'shares': {}}}

    assert kb._wait_shared(Never(), {'files': [{'id': 'F1'}]}, 'C1', timeout=0, sleep=lambda s: None) is False


def test_shared_ts_returns_file_message_ts():
    class C:
        def files_info(self, file):
            return {'file': {'shares': {'private': {'C1': [{'ts': '55.5'}]}}}}
    assert kb._shared_ts(C(), {'files': [{'id': 'F1'}]}, 'C1', sleep=lambda s: None) == '55.5'


def test_posted_text_message_is_remembered_for_reactions():
    class R(dict):
        def set(self, k, v, ex=None, nx=False):
            self[k] = v
            return True
    r = R()
    kb.remember_posted(r, 'C1', '1.2', {'room': '방', 'sender': '가', 'sent_at': 5}, '안녕', False)
    r.get = dict.get.__get__(r)
    assert kb.posted_message(r, 'C1', '1.2')['text'] == '안녕'
    kb.remember_posted(r, 'C1', 'shared', {'room': '방'}, 'x', True)
    assert kb.posted_message(r, 'C1', 'shared') is None


class _MediaSlack(FakeSlack):
    """사진 답장 미리보기 시험용 — 파일 ID·공유 ts·썸네일·링크를 흉내."""
    def __init__(self):
        super().__init__()
        self.n = 0

    def files_upload_v2(self, **kw):
        self.files.append(kw)
        self.n += 1
        return {'files': [{'id': f'F{self.n}'}]}

    def files_info(self, file):
        return {'file': {'id': file, 'thumb_160': f'https://files/{file}/160', 'permalink': f'https://files/{file}/view',
                         'shares': {'private': {kw_ch: [{'ts': f'{file}.ts'}] for kw_ch in ('C0CP8E77JEQ',)}}}}

    def chat_getPermalink(self, channel, message_ts):
        return {'permalink': f'https://slack/{channel}/{message_ts}'}

    def chat_postMessage(self, **kw):
        self.posts.append(kw)
        return {'ts': f'{len(self.posts)}.0'}


def test_find_media_photo_latest_and_file_by_name():
    r = FakeRedis()
    kb.remember_media(r, 'C1', '1.0', '승정', 1000, [{'id': 'FA', 'name': '사진_1.jpg'}])
    kb.remember_media(r, 'C1', '2.0', '승정', 2000, [{'id': 'FB', 'name': '롯데홈쇼핑 냉난방 설비 설치 및 시설 보수 공사 계약서(확인용).pdf'}])
    kb.remember_media(r, 'C1', '3.0', '승정', 3000, [{'id': 'FC', 'name': 'kakao_1.png'}])
    assert kb.find_media(r, 'C1', '승정', '사진')['file']['id'] == 'FC'          # 가장 최근 사진
    assert kb.find_media(r, 'C1', '승정', '사진 3장')['file']['id'] == 'FC'
    got = kb.find_media(r, 'C1', '승정', '롯데홈쇼핑 냉난방 설비 설치 및 시설 보수…인용).pdf')
    assert got['file']['id'] == 'FB' and not got['photo']
    assert kb.find_media(r, 'C1', '승정', '이게 최선인가요') is None              # 보통 글
    assert kb.find_media(r, 'C1', '민재', '사진') is None                         # 다른 사람
    assert kb.find_media(r, 'C1', '승정', '다른파일.pdf') is None


def test_reply_to_photo_gets_small_preview(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {})
    monkeypatch.setattr(kb, '_download_slack', lambda url: b'jpegbytes')
    monkeypatch.setattr(kb, 'SHARE_WAIT_S', 0)
    r, s = FakeRedis(), _MediaSlack()
    img = base64.b64encode(b'\xff\xd8' + b'x' * 100).decode()
    kb.ingest_message(r, _msg(sender='승정', text='사진을 보냈습니다', image_b64=img, sent_at=int(NOW * 1000)),
                      now=NOW, client=s)
    assert len(s.files) == 1
    kb.ingest_message(r, _msg(sender='광일 / KiKO', text='이게 최선인가요', sent_at=int(NOW * 1000) + 5000,
                              reply_to={'nick': '승정', 'text': '사진'}), now=NOW + 5, client=s)
    post = s.posts[-1]
    assert 'https://slack/C0CP8E77JEQ/F1.ts|사진 · ' in post['text'] and '```' not in post['text']
    assert '<https://files/F1/view|원본 크게 보기>' in post['text']             # 원본 파일로 바로 가는 링크
    assert post['blocks'][1] == {'type': 'image', 'slack_file': {'id': 'F2'}, 'alt_text': '답장한 원래 사진'}
    assert post['blocks'][2]['text']['text'] == '이게 최선인가요'
    assert s.files[-1]['content'] == b'jpegbytes' and 'channel' not in s.files[-1]   # 미리보기 그림은 채널에 안 올림
    # 같은 사진에 또 답장하면 미리보기 그림을 다시 올리지 않는다
    kb.ingest_message(r, _msg(sender='민재', text='저도요', sent_at=int(NOW * 1000) + 9000,
                              reply_to={'nick': '승정', 'text': '사진'}), now=NOW + 9, client=s)
    assert len(s.files) == 2 and s.posts[-1]['blocks'][1]['slack_file']['id'] == 'F2'


def test_reply_preview_failure_falls_back_to_text_quote(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {})
    r, s = FakeRedis(), FakeSlack()       # 링크·파일 조회가 없는 슬랙 → 미리보기 없이 예전처럼
    kb.remember_media(r, 'C0CP8E77JEQ', '1.0', '승정', 1, [{'id': 'FA', 'name': 'a.jpg'}])
    kb.ingest_message(r, _msg(sender='광일', text='확인', reply_to={'nick': '승정', 'text': '사진'}), now=NOW, client=s)
    assert '```\n사진\n```' in s.posts[-1]['text'] and 'blocks' not in s.posts[-1]


def test_low_res_photo_gets_note(monkeypatch):
    monkeypatch.setattr(kb, '_staff_slack_ids', lambda: {})
    r, s = FakeRedis(), FakeSlack()
    img = base64.b64encode(b'\xff\xd8' + b'x' * 100).decode()
    kb.ingest_message(r, _msg(text='사진을 보냈습니다.', image_b64=img, low_res=True), now=NOW, client=s)
    assert '흐린 사진' in s.files[-1]['initial_comment']
    kb.ingest_message(r, _msg(text='사진을 보냈습니다.', image_b64=img, sent_at=int(NOW * 1000) + 1), now=NOW, client=s)
    assert '흐린 사진' not in s.files[-1]['initial_comment']
