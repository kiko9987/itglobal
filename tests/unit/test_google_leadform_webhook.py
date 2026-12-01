"""구글 Ads 리드 양식 웹훅 → 리드 자동 등록 (2026-12-01).

운영 Redis·시트·슬랙에 닿지 않게 Redis 는 메모리 가짜, 시트 등록·카드 발송은 가로채서 확인한다.
"""
import pytest
from flask import Flask

from dashboard.blueprints import google_leadform as gl
from dashboard.blueprints.google_leadform import google_leadform_bp

URL = '/webhooks/google-leadform'
KEY = 'test-only-key'


class FakeRedis:
    def __init__(self):
        self.d = {}

    def set(self, k, v, nx=False, ex=None):
        if nx and k in self.d:
            return None
        self.d[k] = v
        return True

    def get(self, k):
        return self.d.get(k)

    def delete(self, k):
        self.d.pop(k, None)


class _Wrap:
    def __init__(self, r):
        self.redis = r


@pytest.fixture
def env(monkeypatch):
    fake = FakeRedis()
    appended, cards = [], []
    state = {'fail': 0, 'next_no': 5001, 'block': False}

    monkeypatch.setenv('GOOGLE_LEADFORM_WEBHOOK_KEY', KEY)
    monkeypatch.setattr('dashboard.utils.redis_client.get_redis_client', lambda: _Wrap(fake))

    import dashboard.services.lead_sync as ls
    import dashboard.services.lead_service as lsvc

    def _append(leads):
        if state['fail']:
            state['fail'] -= 1
            raise RuntimeError('Google Sheets append 응답 이상')
        appended.append(leads[0])
        if state['block']:
            return ['']
        ln = f"L-{state['next_no']:05d}"
        state['next_no'] += 1
        return [ln]

    def _send(leads, lead_nos, source='당근'):
        cards.append((source, list(lead_nos)))
        return set(lead_nos)

    monkeypatch.setattr(ls, '_append_leads_to_main', _append)
    monkeypatch.setattr(ls, '_send_slack_notifications', _send)
    monkeypatch.setattr(lsvc, 'load_leads_data', lambda force_refresh=False: None)

    app = Flask(__name__)
    app.register_blueprint(google_leadform_bp)
    return {'client': app.test_client(), 'redis': fake, 'appended': appended, 'cards': cards,
            'state': state}


def _payload(**over):
    p = {
        'lead_id': 'TeSter-123-ABCDEFGHIJKLMNOPQRSTUVWXYZ',
        'api_version': '1.0',
        'form_id': 444670381999,
        'campaign_id': 23411132338,
        'google_key': KEY,
        'is_test': False,
        'gcl_id': 'EAIaIQobChMI-test',
        'lead_submit_time': '2026-12-01T03:05:42Z',
        'user_column_data': [
            {'column_name': 'Full Name', 'string_value': '홍길동', 'column_id': 'FULL_NAME'},
            {'column_name': 'User Phone', 'string_value': '+821012345678', 'column_id': 'PHONE_NUMBER'},
            {'column_name': 'City', 'string_value': '수원시', 'column_id': 'CITY'},
        ],
    }
    p.update(over)
    return p


# ── 키 확인 ───────────────────────────────────────────────
def test_key_not_configured_returns_retryable_and_registers_nothing(env, monkeypatch):
    monkeypatch.delenv('GOOGLE_LEADFORM_WEBHOOK_KEY', raising=False)
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 503            # 5XX → 구글이 다시 보냄(.env 넣고 재시작하면 받힘)
    assert env['appended'] == []


@pytest.mark.parametrize('bad', [{'google_key': 'wrong'}, {'google_key': ''}, {'google_key': None},
                                 {'google_key': '한글키'}])
def test_wrong_key_on_real_lead_alerts_and_asks_retry(env, bad, caplog):
    """구글 화면 키를 다시 만들었거나 .env 오타 — 4XX 면 구글이 안 다시 보내 리드가 사라지므로 5XX + 알림."""
    with caplog.at_level('ERROR'):
        r = env['client'].post(URL, json=_payload(**bad))
    assert r.status_code == 503
    assert env['appended'] == []
    assert env['redis'].d == {}            # 선점도 안 함
    errs = [x for x in caplog.records if x.levelname == 'ERROR' and '키 불일치' in x.getMessage()]
    assert errs and getattr(errs[0], 'force_alert', False)


def test_wrong_key_on_non_lead_body_rejected_quietly(env, caplog):
    with caplog.at_level('WARNING'):
        r = env['client'].post(URL, json={'google_key': 'wrong', 'hello': 1})
    assert r.status_code == 403
    assert not [x for x in caplog.records if x.levelname == 'ERROR']


def test_non_json_rejected(env):
    r = env['client'].post(URL, data='lead_id=1', content_type='application/x-www-form-urlencoded')
    assert r.status_code == 400
    assert env['appended'] == []


# ── 테스트 리드 ───────────────────────────────────────────
@pytest.mark.parametrize('flag', [True, 'true', 'TRUE'])
def test_is_test_only_logs(env, flag):
    r = env['client'].post(URL, json=_payload(is_test=flag))
    assert r.status_code == 200 and r.get_json() == {}
    assert env['appended'] == [] and env['cards'] == []
    assert env['redis'].d == {}


# ── 정상 등록 ─────────────────────────────────────────────
def test_registers_lead_with_existing_rules(env):
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 200 and r.get_json() == {}

    assert len(env['appended']) == 1
    lead = env['appended'][0]
    assert lead['플랫폼'] == '구글'
    assert lead['상태'] == '상담 대기'
    assert lead['고객명'] == '홍길동'
    assert lead['고객 연락처'] == '010-1234-5678'          # +82 국제 표기 → 국내 표기
    assert lead['방문 주소'] == '수원시'
    assert lead['_meta_address_level'] == 'raw'            # 카드에 [주소 확인 필요]
    assert lead['gclid'] == 'EAIaIQobChMI-test'            # Q열 — 오프라인 전환 업로드용
    assert lead['상담 시간'] == '2026.12.01. 12:05'        # UTC 03:05 → 한국 12:05
    assert lead['문의 내용'].startswith('[유입:구글/리드폼]\n')
    assert gl.NO_INQUIRY_TEXT in lead['문의 내용']

    assert env['cards'] == [('구글', ['L-05001'])]
    assert env['redis'].get('google_leadform:' + _payload()['lead_id']) == 'L-05001'
    assert 'pending_slack_notify:L-05001' not in env['redis'].d   # 카드 나갔으면 재발송 큐에서 지움


def test_card_failure_keeps_pending_queue(env, monkeypatch):
    import dashboard.services.lead_sync as ls
    monkeypatch.setattr(ls, '_send_slack_notifications', lambda leads, nos, source='': set())
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 200                            # 시트엔 들어갔으니 성공 — 카드는 큐가 다시 보냄
    assert 'pending_slack_notify:L-05001' in env['redis'].d


def test_leading_zero_dropped_phone_restored(env):
    cols = _payload()['user_column_data']
    cols[1] = {'column_id': 'PHONE_NUMBER', 'string_value': '1012345678'}
    env['client'].post(URL, json=_payload(user_column_data=cols))
    assert env['appended'][0]['고객 연락처'] == '010-1234-5678'


def test_first_last_name_and_extra_questions(env):
    cols = [
        {'column_id': 'FIRST_NAME', 'string_value': '길동'},
        {'column_id': 'LAST_NAME', 'string_value': '홍'},
        {'column_id': 'PHONE_NUMBER', 'string_value': '+82 10-9150-1411'},
        {'column_id': 'SERVICE', 'column_name': '설치 장소', 'string_value': '사무실'},
    ]
    env['client'].post(URL, json=_payload(user_column_data=cols, gcl_id=None))
    lead = env['appended'][0]
    assert lead['고객명'] == '홍길동'
    assert lead['고객 연락처'] == '010-9150-1411'
    assert lead['방문 주소'] == '-' and lead['_meta_address_level'] == ''
    assert lead['gclid'] == ''
    assert '설치 장소 : 사무실' in lead['문의 내용']
    assert gl.NO_INQUIRY_TEXT not in lead['문의 내용']


def test_missing_submit_time_uses_now(env):
    env['client'].post(URL, json=_payload(lead_submit_time=None))
    assert env['appended'][0]['상담 시간'].startswith('20')


def test_missing_lead_id_rejected(env):
    r = env['client'].post(URL, json=_payload(lead_id=''))
    assert r.status_code == 400
    assert env['appended'] == []


# ── 같은 lead_id 한 번만 ─────────────────────────────────
def test_same_lead_id_registered_once(env):
    c = env['client']
    assert c.post(URL, json=_payload()).status_code == 200
    assert c.post(URL, json=_payload()).status_code == 200
    assert len(env['appended']) == 1 and len(env['cards']) == 1


def test_in_flight_duplicate_asks_google_to_retry(env):
    env['redis'].d['google_leadform:' + _payload()['lead_id']] = gl._CLAIM_PENDING + ':abc'
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 503            # 앞 요청이 실패해도 구글 재전송으로 다시 받게
    assert env['appended'] == []


def test_sheet_guard_block_counts_as_done(env):
    env['state']['block'] = True           # 같은 연락처·분 리드가 이미 시트에 있음
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 200
    assert env['cards'] == []
    assert env['redis'].get('google_leadform:' + _payload()['lead_id']) == 'sheet-duplicate'


def _sheet_with(ln):
    import pandas as pd
    return pd.DataFrame([{'리드 No': ln, '고객 연락처': '010-1234-5678', '상담 시간': '2026.12.01. 12:05'}])


def test_guard_block_requeues_card_when_previous_try_died_after_sheet_write(env, monkeypatch):
    """앞 시도가 시트엔 쓰고 응답 전에 실패 → 재전송은 가드에 막힘. 그 리드에 카드 흔적이 없으면 재발송 큐에 넣음."""
    import dashboard.services.lead_service as lsvc
    monkeypatch.setattr(lsvc, 'load_leads_data', lambda force_refresh=False: _sheet_with('L-04999'))
    env['state']['block'] = True
    assert env['client'].post(URL, json=_payload()).status_code == 200
    assert 'pending_slack_notify:L-04999' in env['redis'].d


def test_guard_block_leaves_existing_card_alone(env, monkeypatch):
    import dashboard.services.lead_service as lsvc
    monkeypatch.setattr(lsvc, 'load_leads_data', lambda force_refresh=False: _sheet_with('L-04999'))
    env['redis'].d['lead_card_msg:L-04999'] = 'C1|1.2'
    env['state']['block'] = True
    env['client'].post(URL, json=_payload())
    assert 'pending_slack_notify:L-04999' not in env['redis'].d


def test_card_and_queue_both_failing_alerts(env, monkeypatch, caplog):
    import dashboard.services.lead_sync as ls
    monkeypatch.setattr(ls, '_send_slack_notifications', lambda leads, nos, source='': set())

    class Broken(FakeRedis):
        def set(self, k, v, nx=False, ex=None):
            if k.startswith('pending_slack_notify:'):
                raise ConnectionError('redis blip')
            return super().set(k, v, nx=nx, ex=ex)
    broken = Broken()
    monkeypatch.setattr('dashboard.utils.redis_client.get_redis_client', lambda: _Wrap(broken))
    with caplog.at_level('ERROR'):
        assert env['client'].post(URL, json=_payload()).status_code == 200
    errs = [x for x in caplog.records if '카드 미발송·재발송 큐 없음' in x.getMessage()]
    assert errs and getattr(errs[0], 'force_alert', False)


def test_late_failure_does_not_release_someone_elses_claim(env, monkeypatch):
    """선점이 만료돼 다른 요청이 새로 선점한 뒤 앞 요청이 실패해도 그 선점을 지우지 않음."""
    import dashboard.services.lead_sync as ls
    key = 'google_leadform:' + _payload()['lead_id']

    def _append(leads):
        env['redis'].d[key] = gl._CLAIM_PENDING + ':other'   # 그 사이 다른 요청이 선점
        raise RuntimeError('늦은 실패')
    monkeypatch.setattr(ls, '_append_leads_to_main', _append)
    assert env['client'].post(URL, json=_payload()).status_code == 500
    assert env['redis'].d[key] == gl._CLAIM_PENDING + ':other'


# ── 실패는 알리고 구글이 다시 보내게 ─────────────────────
def test_registration_failure_alerts_releases_claim_and_retry_succeeds(env, caplog):
    env['state']['fail'] = 1
    c = env['client']
    with caplog.at_level('ERROR'):
        r = c.post(URL, json=_payload())
    assert r.status_code == 500            # 5XX → 구글이 다시 보냄
    errs = [rec for rec in caplog.records if rec.levelname == 'ERROR' and 'GoogleLeadForm' in rec.getMessage()]
    assert errs and getattr(errs[0], 'force_alert', False)   # 에러 슬랙 알림 길(일시 오류 문구여도 알림)
    assert 'google_leadform:' + _payload()['lead_id'] not in env['redis'].d   # 선점 풀림

    r2 = c.post(URL, json=_payload())
    assert r2.status_code == 200
    assert env['cards'] == [('구글', ['L-05001'])]


def test_redis_down_still_registers(env, monkeypatch):
    monkeypatch.setattr(gl, '_redis', lambda: None)
    r = env['client'].post(URL, json=_payload())
    assert r.status_code == 200
    assert len(env['appended']) == 1


def test_key_value_never_logged(env, caplog):
    with caplog.at_level('DEBUG'):
        env['client'].post(URL, json=_payload(google_key='leaked-guess'))
        env['client'].post(URL, json=_payload(is_test=True))
        env['client'].post(URL, json=_payload())
    text = '\n'.join(r.getMessage() for r in caplog.records)
    assert KEY not in text and 'leaked-guess' not in text


# ── 카드 표기 ─────────────────────────────────────────────
def test_card_shows_google_leadform():
    from dashboard.services.lead_sync import build_inquiry_blocks
    lead = gl.build_lead(_payload())
    blocks, fallback = build_inquiry_blocks(lead, 'L-05001', source=gl.GOOGLE_LEADFORM_PLATFORM)
    text = blocks[0]['text']['text']
    assert '새 문의 접수 알림 - 온라인 (구글)*' in text
    assert '*광고 소재* : 검색 광고 리드 양식' in text
    assert '수원시  ⚠️ *[주소 확인 필요]*' in text
    assert '[유입:' not in text


def test_orphan_recovery_covers_google_platform():
    from dashboard.services.lead_sync import _AUTO_SYNC_PLATFORMS
    assert gl.GOOGLE_LEADFORM_PLATFORM in _AUTO_SYNC_PLATFORMS


# ── 보안 미들웨어: 세션·CSRF 없이 라우트까지 닿음 ─────────
def test_security_middleware_lets_webhook_through(env):
    from dashboard.utils.security_middleware import SecurityMiddleware
    app = Flask('t')
    app.secret_key = 't'
    mw = SecurityMiddleware(app, 't')
    app.before_request(mw.process_request)
    app.register_blueprint(google_leadform_bp)
    r = app.test_client().post(URL, json={'google_key': 'wrong'})
    assert r.status_code == 403
    assert r.get_json() == {'message': 'invalid google_key'}   # CSRF 거절이 아니라 라우트의 키 거절
    r = app.test_client().post(URL, json=_payload())
    assert r.status_code == 200 and len(env['appended']) == 1
