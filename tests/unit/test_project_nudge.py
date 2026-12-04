# -*- coding: utf-8 -*-
"""공사 담당자에게 알리기(12-04) — 권한, 사유 미리 고르기, 하루 한 번, 실패 경로. 임시 DB·가짜 슬랙만 쓴다."""
from datetime import date, datetime, timedelta

import pytest
from flask import Blueprint, Flask
from slack_sdk.errors import SlackApiError

from dashboard.services import project_nudge as pn

TODAY = date(2026, 12, 4)
ADMIN = {'email': 'admin@example.com', 'name': '김관리', 'permission_level': 'admin'}
SUPER = {'email': 'super@example.com', 'name': '이총괄', 'permission_level': 'super_admin'}
EDITOR = {'email': 'editor@example.com', 'name': '박매니저', 'permission_level': 'editor'}
VIEWER = {'email': 'viewer@example.com', 'name': '최조회', 'permission_level': 'viewer'}


def _rec(**kw):
    base = {'프로젝트 코드': 'G9001-TT', '담당자': '홍담당', '사업자명': '(주)시험상사', '현장 주소': '서울 시험구 시험로 1 24.03.15',
            '총액 1': 1_000_000, '총액 2': 1_100_000, '부가세': 'TRUE',
            '계약금': 0, '중도금': 0, '잔금': 0, '미수금': 1_100_000,
            '계약금 계산서': '', '중도금 계산서': '', '잔금 계산서': '',
            '공사 종료': '2027-01-31', '수금 확인': 'FALSE', '수금 관련 특이사항': '',
            '계약금_메모': None, '중도금_메모': None, '잔금_메모': None, '계산서_메모': ''}   # 칸 메모까지 읽힌 공사
    base.update(kw)
    return base


class FakeSlack:
    """보낸 것만 적어 두는 가짜 슬랙 — 실제 슬랙에는 아무것도 가지 않는다."""

    def __init__(self, open_error=None, post_error=None):
        self.opened, self.posted = [], []
        self.open_error, self.post_error = open_error, post_error

    def conversations_open(self, users):
        if self.open_error:
            raise self.open_error
        self.opened.append(users)
        return {'channel': {'id': f'D-{users}'}}

    def chat_postMessage(self, **kw):
        if self.post_error:
            raise self.post_error
        self.posted.append(kw)
        return {'ok': True}


@pytest.fixture
def env(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(pn, '_db', lambda: d)
    monkeypatch.setattr(pn, '_table_ready', False)
    monkeypatch.setenv('GW_PUBLIC_URL', 'https://gw.example.test')
    state = {'rec': _rec(), 'issued': None, 'manager': ('홍담당', 'hong@example.com'), 'sid': 'U123', 'users': []}
    monkeypatch.setattr(pn, 'find_record', lambda code: state['rec'] if state['rec'] and code == state['rec']['프로젝트 코드'] else None)
    monkeypatch.setattr(pn, '_issued_summary', lambda code: state['issued'])
    monkeypatch.setattr(pn, '_lookup_slack_id', lambda email: state['sid'])
    monkeypatch.setattr(d, 'get_all_users', lambda: state['users'])
    import dashboard.services.as_service as as_service
    monkeypatch.setattr(as_service, 'resolve_project_manager', lambda code, proj=None: state['manager'])
    return state


def _send(reason='invoice', memo='', client=None, today=TODAY, by=ADMIN):
    client = client or FakeSlack()
    res = pn.send('G9001-TT', reason, memo, by_name=by['name'], by_email=by['email'], client=client, today=today)
    return res, client


# ── 사유 미리 고르기 ─────────────────────────────────────────────────
def test_collected_but_no_invoice_suggests_invoice():
    rec = _rec(잔금=1_100_000, 미수금=0, **{'공사 종료': '2026-11-20'})
    ev = pn.evaluate(rec, today=TODAY)
    assert ev['order'][0] == 'invoice'
    assert ev['reasons']['invoice']['level'] == 'strong'
    assert '잔금' in ev['reasons']['invoice']['lines'][0] and '수금은 끝났는데' in ev['reasons']['invoice']['lines'][0]
    assert ev['reasons']['collect']['lines'] == []


@pytest.mark.parametrize('biz', ['-', ' - ', '–', '', None, '·'])
def test_blank_business_name_marker_is_not_shown_as_site(biz):
    # 12-04 G4123-MJ: 사업자명 '-' 가 그대로 실려 DM 현장 줄이 '- · 서초구 …' 가 됐다
    rec = _rec(사업자명=biz, **{'현장 주소': '서초구 서초대로 274 블루콤타워 13층'})
    assert pn.site_name(rec) == '서초구 서초대로 274 블루콤타워 13층'


def test_site_name_keeps_real_values_and_falls_back_to_dash():
    assert pn.site_name(_rec()) == '(주)시험상사 · 서울 시험구 시험로 1'
    assert pn.site_name(_rec(**{'현장 주소': '-'})) == '(주)시험상사'
    assert pn.site_name(_rec(사업자명='-', **{'현장 주소': ' - '})) == '-'
    for biz in ('한', 'LG', '7', '三星商事'):     # 한 글자·영문·숫자·한자 상호는 지우지 않는다
        assert pn.site_name(_rec(사업자명=biz)) == f'{biz} · 서울 시험구 시험로 1'


def test_dm_site_line_has_no_blank_marker(env):
    env['rec'] = _rec(사업자명='-', 중도금=550_000, 잔금=550_000, 미수금=0,
                      **{'현장 주소': '서초구 서초대로 274', '수금 확인': True, '공사 종료': '2026-09-23',
                         '계약금 계산서': '-', '중도금 계산서': '미발행', '잔금 계산서': '미발행'})
    _, client = _send()
    text = client.posted[0]['blocks'][0]['text']['text']
    assert '현장: 서초구 서초대로 274\n' in text
    assert '지금 상태: 수금은 끝났는데 중도금·잔금 계산서가 아직 없습니다.' in text
    assert pn.status('G9001-TT')['site'] == '서초구 서초대로 274'


def test_finished_with_unpaid_suggests_collect():
    rec = _rec(계약금=500_000, 미수금=600_000, **{'계약금 계산서': '발행', '공사 종료': '2026-11-20'})
    ev = pn.evaluate(rec, today=TODAY)
    assert ev['order'] == ['collect']
    assert '600,000원' in ev['reasons']['collect']['lines'][0] and '11월 20일' in ev['reasons']['collect']['lines'][0]


def test_in_progress_partial_is_weak_invoice_then_collect():
    rec = _rec(계약금=500_000, 미수금=600_000)        # 공사 종료 2027-01-31 = 아직 공사 중
    ev = pn.evaluate(rec, today=TODAY)
    assert ev['order'] == ['invoice', 'collect']
    assert ev['reasons']['invoice']['level'] == 'weak' and ev['reasons']['collect']['level'] == 'weak'


def test_amount_evidence_only_from_what_can_be_judged():
    # 받은 돈이 총액보다 많음 + 계산서 합 초과 + 칸 값≠메모 합
    rec = _rec(계약금=600_000, 잔금=600_000, 미수금=-100_000,
               **{'계약금 계산서': '발행', '잔금 계산서': '발행', '잔금_메모': '12/01 입금 500,000원 시험상사'})
    ev = pn.evaluate(rec, issued={'over_issued': 1_300_000}, today=TODAY)
    lines = ' '.join(ev['reasons']['amount']['lines'])
    assert '100,000원 많습니다' in lines
    assert '1,300,000원' in lines and '계산서 합계' in lines
    assert '잔금 칸 금액' in lines and '500,000원' in lines
    assert ev['order'][0] == 'amount'


def test_nothing_to_flag_selects_nothing_but_amount_can_still_be_sent(env):
    env['rec'] = _rec(계약금=1_100_000, 미수금=0, **{'계약금 계산서': '발행', '공사 종료': '2026-11-20'})
    st = pn.status('G9001-TT', today=TODAY)
    assert st['suggested'] == ''
    assert all(not r['lines'] for r in st['reasons'])
    res, client = _send('amount', memo='견적서 금액과 다릅니다')
    assert res['sent']['label'] == '금액 확인' and len(client.posted) == 1
    assert '지금 상태' not in client.posted[0]['blocks'][0]['text']['text']     # 근거가 없으면 상태 줄을 지어내지 않는다


def test_cancelled_project_suggests_only_amount_with_evidence():
    note = '2026-11-01 공사 취소'
    plain = _rec(잔금=1_100_000, 미수금=0, **{'수금 관련 특이사항': note})
    assert pn.evaluate(plain, today=TODAY)['order'] == []          # 취소된 공사는 계산서·수금을 저절로 고르지 않는다
    over = _rec(계약금=1_400_000, 미수금=-300_000, **{'계약금 계산서': '발행', '수금 관련 특이사항': note})
    assert pn.evaluate(over, today=TODAY)['order'] == ['amount']   # 돌려줄 돈처럼 금액 근거가 있을 때만


# ── 보내기 ───────────────────────────────────────────────────────────
def test_send_goes_to_manager_dm_only_with_required_fields(env):
    env['rec'] = _rec(잔금=1_100_000, 미수금=0, **{'공사 종료': '2026-11-20'})
    res, client = _send('invoice', memo='이번 주 안에 부탁드립니다')
    assert client.opened == ['U123']
    assert len(client.posted) == 1 and client.posted[0]['channel'] == 'D-U123'      # 개인 DM 방 하나뿐, 스레드·채널 없음
    assert 'thread_ts' not in client.posted[0]
    text = client.posted[0]['blocks'][0]['text']['text']
    for must in ('G9001-TT', '(주)시험상사', '세금계산서 발행을 확인해 주세요', '잔금 계산서', '이번 주 안에 부탁드립니다', '보낸 사람: 김관리'):
        assert must in text
    assert '24.03.15' not in text                                                    # 주소 끝 날짜 꼬리는 뺀다
    assert '<https://gw.example.test/projects?search=G9001-TT&fresh=1|공사 화면 열기>' in text
    assert len(client.posted[0]['blocks']) == 1                                       # 누르면 봇에 신호가 가는 버튼은 넣지 않는다
    assert res['to_name'] == '홍담당' and res['recorded'] is True
    st = pn.status('G9001-TT', today=TODAY)
    inv = next(r for r in st['reasons'] if r['key'] == 'invoice')
    assert inv['sent_today']['by_name'] == '김관리' and st['suggested'] != 'invoice'
    assert st['history'][0]['label'] == '계산서 발행' and st['history'][0]['state'] == 'sent'
    assert pn.last_summary('G9001-TT')['memo'] == '이번 주 안에 부탁드립니다'


def test_dm_escapes_slack_markup(env):
    env['rec'] = _rec(사업자명='<!channel> 상사')
    _, client = _send('collect', memo='<https://evil.example|눌러 보세요>')
    text = client.posted[0]['blocks'][0]['text']['text']
    assert '<!channel>' not in text and '&lt;!channel&gt;' in text
    assert '<https://evil.example' not in text


def test_same_reason_once_a_day(env):
    _, c1 = _send('collect')
    c2 = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=c2, by=SUPER)
    assert ei.value.code == 'ALREADY_SENT' and ei.value.status == 409
    assert '김관리' in ei.value.message and ei.value.data['sent']['by_name'] == '김관리'
    assert c2.opened == [] and c2.posted == []                    # 두 번째는 슬랙에 닿지도 않는다
    _, c3 = _send('amount')                                       # 다른 사유는 같은 날에도 됨
    assert len(c3.posted) == 1
    _, c4 = _send('collect', today=TODAY + timedelta(days=1))     # 다음 날은 다시 됨
    assert len(c4.posted) == 1
    assert len(pn.history('G9001-TT', 10)) == 3


def test_fresh_sending_claim_blocks_and_stale_one_is_taken_over(env, monkeypatch):
    with pn._conn() as conn:
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, created_at) VALUES (?, ?, ?, 'sending', ?)",
                     ('G9001-TT', 'collect', TODAY.isoformat(), pn._ts(datetime.now())))
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=c)
    assert ei.value.code == 'BUSY' and c.posted == []
    with pn._conn() as conn:                                      # 서버가 도중에 멈춘 옛 자리
        conn.execute('UPDATE project_nudge SET created_at = ?', (pn._ts(datetime.now() - timedelta(minutes=10)),))
    _, c2 = _send('collect')
    assert len(c2.posted) == 1 and pn.sent_today('G9001-TT', TODAY)['collect']['by_name'] == '김관리'


# ── 실패 경로: 보낸 것처럼 보이지 않는다 ────────────────────────────────
def _assert_nothing_recorded():
    assert pn.history('G9001-TT') == [] and pn.sent_today('G9001-TT', TODAY) == {}


@pytest.mark.parametrize('manager, code, word', [
    (('', ''), 'NO_MANAGER', '담당자가 없어'),
    (('퇴사자', ''), 'NO_MANAGER', '계정을 찾지 못해'),
])
def test_no_manager(env, manager, code, word):
    env['manager'] = manager
    st = pn.status('G9001-TT', today=TODAY)
    assert st['manager']['ok'] is False and word in st['manager']['why']
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=c)
    assert ei.value.code == code and word in ei.value.message and c.posted == []
    _assert_nothing_recorded()


def test_resigned_manager(env):
    env['users'] = [{'email': 'hong@example.com', 'name': '홍담당', 'is_resigned': 1, 'is_active': 1}]
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect')
    assert ei.value.code == 'NO_MANAGER' and '퇴사' in ei.value.message
    _assert_nothing_recorded()


@pytest.mark.parametrize('sid, code', [('', 'NO_SLACK'), (None, 'SLACK_UNAVAILABLE')])
def test_slack_id_missing_or_lookup_down(env, sid, code):
    env['sid'] = sid
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=c)
    assert ei.value.code == code and c.opened == []
    _assert_nothing_recorded()


def test_no_bot_token(env, monkeypatch):
    monkeypatch.setattr(pn, '_client', lambda: None)
    with pytest.raises(pn.NudgeError) as ei:
        pn.send('G9001-TT', 'collect', '', by_name='김관리', by_email='admin@example.com', today=TODAY)
    assert ei.value.code == 'SLACK_UNAVAILABLE'
    _assert_nothing_recorded()


@pytest.mark.parametrize('client', [
    FakeSlack(open_error=RuntimeError('timeout')),
    FakeSlack(post_error=SlackApiError('x', {'error': 'channel_not_found'})),
])
def test_definite_slack_failure_leaves_no_record_and_allows_retry(env, client):
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=client)
    assert ei.value.code == 'SLACK_FAILED' and '보내지 못했습니다' in ei.value.message
    _assert_nothing_recorded()
    _, c2 = _send('collect')
    assert len(c2.posted) == 1


def test_unknown_result_is_marked_unknown_not_sent(env):
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=FakeSlack(post_error=TimeoutError('read timed out')))
    assert ei.value.code == 'SLACK_UNKNOWN' and '갔는지 알 수 없습니다' in ei.value.message
    assert pn.sent_today('G9001-TT', TODAY) == {}                 # '오늘 보냄'으로 잠기지 않는다
    assert pn.history('G9001-TT')[0]['state'] == 'unknown'        # 기록에는 '갔는지 모름'으로 남는다
    _, c2 = _send('collect')                                      # 다시 보낼 수 있고, 보내면 그 줄이 '보냄'이 된다
    assert len(c2.posted) == 1
    h = pn.history('G9001-TT', 10)
    assert len(h) == 1 and h[0]['state'] == 'sent'


def test_validation_and_missing_project(env):
    for reason, memo, code in (('', '', 'VALIDATION_ERROR'), ('etc', '', 'VALIDATION_ERROR'),
                               ('collect', '가' * (pn.MEMO_MAX + 1), 'VALIDATION_ERROR')):
        c = FakeSlack()
        with pytest.raises(pn.NudgeError) as ei:
            _send(reason, memo=memo, client=c)
        assert ei.value.code == code and c.posted == []
    env['rec'] = None
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect')
    assert ei.value.code == 'PROJECT_NOT_FOUND' and ei.value.status == 404
    with pytest.raises(pn.NudgeError):
        pn.status('G9001-TT', today=TODAY)


def test_record_failure_after_send_is_reported_not_hidden(env, monkeypatch):
    real = pn._finish

    def boom(claimed, state, now):
        if state == 'sent':
            raise RuntimeError('database is locked')
        return real(claimed, state, now)
    monkeypatch.setattr(pn, '_finish', boom)
    res, client = _send('collect')
    assert len(client.posted) == 1 and res['recorded'] is False   # DM 은 갔고, 기록이 빠졌다고 알린다


def test_record_not_applied_after_send_is_reported(env, monkeypatch):
    real = pn._finish
    monkeypatch.setattr(pn, '_finish', lambda claimed, state, now:
                        False if state == 'sent' else real(claimed, state, now))
    res, client = _send('collect')
    assert len(client.posted) == 1 and res['recorded'] is False


# ── 확인하지 못한 것은 '문제 없음'으로 보이지 않는다 ─────────────────────
def test_unread_memo_columns_are_reported_as_unchecked():
    rec = _rec()
    for k in ('계약금_메모', '중도금_메모', '잔금_메모', '계산서_메모'):
        rec.pop(k)                                                # 칸 메모를 못 읽은 날 — 열 자체가 없다
    ev = pn.evaluate(rec, issued={'over_issued': 1_300_000}, today=TODAY)
    amt = ev['reasons']['amount']
    assert amt['lines'] == [] and 'amount' not in ev['order']     # 못 읽은 값으로 근거를 지어내지 않는다
    assert '발행한 계산서 합계' in amt['unchecked'] and '수금 칸과 입금 메모 합계' in amt['unchecked']


def test_failed_lookups_are_reported_as_unchecked(env, monkeypatch):
    import dashboard.services.payer_split as payer_split
    import dashboard.services.invoice_collection_remind as icr

    def boom(*a, **k):
        raise RuntimeError('boom')
    monkeypatch.setattr(payer_split, 'split_share_notice', boom)
    monkeypatch.setattr(icr, '_bill_stages', boom)
    env['issued'] = pn.ISSUED_FAILED
    st = pn.status('G9001-TT', today=TODAY)
    by = {r['key']: r for r in st['reasons']}
    assert by['invoice']['unchecked'] == ['계산서 발행 상태'] and by['invoice']['lines'] == []
    assert '발행한 계산서 합계' in by['amount']['unchecked'] and '부담액 합계' in by['amount']['unchecked']
    res, client = _send('amount', memo='금액 확인 부탁드립니다')     # 근거를 못 읽어도 사람이 골라 보내는 길은 열려 있다
    assert len(client.posted) == 1
    assert '확인하지 못' not in client.posted[0]['blocks'][0]['text']['text']     # DM 에는 넣지 않는다


def test_manager_differs_from_cell_is_noted(env):
    env['manager'] = ('김다른', 'kim@example.com')                 # 담당자 칸(홍담당) 이름의 계정이 없어 코드 이니셜로 잡힌 경우
    mgr = pn.status('G9001-TT', today=TODAY)['manager']
    assert mgr['ok'] is True and '홍담당' in mgr['note'] and '김다른' in mgr['note']
    env['manager'] = ('홍담당', 'hong@example.com')
    assert pn.status('G9001-TT', today=TODAY)['manager']['note'] == ''


# ── 슬랙 오류 가르기 ─────────────────────────────────────────────────
class _Resp:
    def __init__(self, data, status_code=200):
        self.data, self.status_code = data, status_code


@pytest.mark.parametrize('error', [
    SlackApiError('x', _Resp({'ok': False, 'error': 'fatal_error'})),
    SlackApiError('x', _Resp({}, 503)),
    SlackApiError('x', _Resp({'ok': False, 'error': 'Received a response in a non-JSON format: <html>'}, 502)),
])
def test_server_side_slack_error_is_unknown_not_failed(env, error):
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=FakeSlack(post_error=error))
    assert ei.value.code == 'SLACK_UNKNOWN'
    assert pn.history('G9001-TT')[0]['state'] == 'unknown' and pn.sent_today('G9001-TT', TODAY) == {}


@pytest.mark.parametrize('client', [
    FakeSlack(post_error=SlackApiError('x', {'error': 'invalid_auth'})),
    FakeSlack(open_error=SlackApiError('x', {'error': 'missing_scope'})),
])
def test_permanent_slack_error_says_retry_will_not_help(env, client):
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=client)
    assert ei.value.code == 'SLACK_FAILED' and '다시 눌러도 같으니' in ei.value.message
    _assert_nothing_recorded()


def test_unknown_trace_survives_a_later_definite_failure(env):
    with pytest.raises(pn.NudgeError):
        _send('collect', memo='첫 시도', client=FakeSlack(post_error=TimeoutError('read timed out')))
    with pytest.raises(pn.NudgeError) as ei:                       # 두 번째는 슬랙이 분명히 거절
        _send('collect', memo='두 번째', client=FakeSlack(post_error=SlackApiError('x', {'error': 'ratelimited'})), by=SUPER)
    assert ei.value.code == 'SLACK_FAILED'
    h = pn.history('G9001-TT', 10)                                 # 갔을 수도 있는 첫 시도의 흔적이 그대로 남는다
    assert len(h) == 1 and h[0]['state'] == 'unknown' and h[0]['memo'] == '첫 시도' and h[0]['by_name'] == '김관리'


def test_stale_sending_row_shows_as_unknown_in_history(env):
    with pn._conn() as conn:
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, by_name, created_at) VALUES (?, ?, ?, 'sending', ?, ?)",
                     ('G9001-TT', 'collect', TODAY.isoformat(), '김관리', pn._ts(datetime.now() - timedelta(minutes=10))))
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, by_name, created_at) VALUES (?, ?, ?, 'sending', ?, ?)",
                     ('G9001-TT', 'amount', TODAY.isoformat(), '김관리', pn._ts(datetime.now())))
    h = pn.history('G9001-TT', 10)
    assert [(x['reason'], x['state']) for x in h] == [('collect', 'unknown')]     # 방금 잡은 자리는 아직 보이지 않는다
    assert pn.last_summary('G9001-TT')['state'] == 'unknown'


def test_error_before_claim_is_answered_as_not_sent(env, monkeypatch):
    def boom(*a, **k):
        raise RuntimeError('sheet read failed')
    monkeypatch.setattr(pn, 'evaluate', boom)
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send('collect', client=c)
    assert ei.value.code == 'NOT_SENT' and '보내지 않았습니다' in ei.value.message
    assert c.opened == [] and c.posted == []
    _assert_nothing_recorded()


# ── 권한: 서버도 관리자만 ────────────────────────────────────────────
@pytest.fixture
def client(env, monkeypatch):
    import dashboard.auth as auth
    monkeypatch.setattr(auth, '_validate_session', lambda require_admin=False: None)
    from dashboard.blueprints.project_nudge import project_nudge_bp
    app = Flask('t')
    app.secret_key = 't'
    app.register_blueprint(project_nudge_bp)
    a = Blueprint('auth', __name__)
    a.add_url_rule('/login', 'login_page', lambda: 'login')
    app.register_blueprint(a)
    fake = FakeSlack()
    monkeypatch.setattr(pn, '_client', lambda: fake)
    c = app.test_client()
    c.fake = fake
    return c


def _login(client, user):
    with client.session_transaction() as s:
        s.clear()
        s['user'] = dict(user)


@pytest.mark.parametrize('user', [EDITOR, VIEWER])
def test_non_admin_is_refused_everywhere(client, user):
    _login(client, user)
    assert client.get('/api/project-nudge/G9001-TT').status_code == 403
    assert client.get('/api/project-nudge/G9001-TT/last').status_code == 403
    r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect'})
    assert r.status_code == 403 and r.get_json()['success'] is False
    assert client.fake.posted == [] and pn.history('G9001-TT') == []


@pytest.mark.parametrize('user', [ADMIN, SUPER])
def test_admin_can_open_and_send(client, user):
    _login(client, user)
    r = client.get('/api/project-nudge/G9001-TT')
    assert r.status_code == 200 and r.get_json()['data']['manager']['name'] == '홍담당'
    assert client.get('/api/project-nudge/G9001-TT/last').get_json()['data']['last'] is None
    r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect', 'memo': '확인 부탁드립니다'})
    assert r.status_code == 200 and r.get_json()['data']['sent']['by_name'] == user['name']
    assert len(client.fake.posted) == 1
    assert client.get('/api/project-nudge/G9001-TT/last').get_json()['data']['last']['label'] == '수금'
    again = client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect'})
    assert again.status_code == 409 and again.get_json()['error']['code'] == 'ALREADY_SENT'
    assert len(client.fake.posted) == 1


def test_api_errors_carry_reason_text(client, env):
    _login(client, ADMIN)
    env['sid'] = ''
    r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect'})
    assert r.status_code == 409 and '슬랙 계정을 찾지 못해' in r.get_json()['error']['message']
    assert client.get('/api/project-nudge/X0000-ZZ').status_code == 404


def test_not_logged_in_is_refused(env):
    from dashboard.blueprints.project_nudge import project_nudge_bp
    app = Flask('t2')
    app.secret_key = 't'
    app.register_blueprint(project_nudge_bp)
    r = app.test_client().post('/api/project-nudge/G9001-TT', json={'reason': 'collect'})
    assert r.status_code == 401 and pn.history('G9001-TT') == []


# ── 감사 로그 ────────────────────────────────────────────────────────
class _FakeAudit:
    def __init__(self, ok=True):
        self.rows, self.ok = [], ok

    def log_action(self, email, action, details='', project_code=''):
        self.rows.append((email, action, details, project_code))
        return self.ok


def test_send_and_unknown_attempt_leave_audit_rows(client, env, monkeypatch):
    import dashboard.utils.user_database as udb
    audit = _FakeAudit()
    monkeypatch.setattr(udb, 'get_audit_repository', lambda: audit)
    _login(client, ADMIN)
    assert client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect'}).status_code == 200
    client.fake.post_error = TimeoutError('read timed out')
    r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'amount'})
    assert r.status_code == 502 and r.get_json()['error']['code'] == 'SLACK_UNKNOWN'
    assert [(a[0], a[1], a[3]) for a in audit.rows] == [('admin@example.com', 'project_nudge_send', 'G9001-TT')] * 2
    assert '수금 → 홍담당' in audit.rows[0][2] and '갔는지 확인 안 됨' in audit.rows[1][2]
    client.fake.post_error = SlackApiError('x', {'error': 'channel_not_found'})      # 가지 않은 것은 적지 않는다
    assert client.post('/api/project-nudge/G9001-TT', json={'reason': 'invoice'}).status_code == 502
    assert len(audit.rows) == 2


def test_audit_failure_does_not_turn_a_sent_dm_into_an_error(client, env, monkeypatch, caplog):
    import dashboard.utils.user_database as udb
    monkeypatch.setattr(udb, 'get_audit_repository', lambda: _FakeAudit(ok=False))
    _login(client, ADMIN)
    with caplog.at_level('ERROR'):
        r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'collect'})
    assert r.status_code == 200 and len(client.fake.posted) == 1
    assert any('감사 로그를 남기지 못함' in m for m in caplog.messages)


def test_non_object_body_is_a_validation_error_not_a_crash(client):
    _login(client, ADMIN)
    r = client.post('/api/project-nudge/G9001-TT', json=['collect'])
    assert r.status_code == 400 and client.fake.posted == []


# ── 공용 알림 봇 (12-04) ─────────────────────────────────────────────
@pytest.mark.parametrize('notify, main, want', [
    ('xoxb-notify', 'xoxb-main', 'xoxb-notify'),   # 공용 알림 봇이 있으면 그 봇
    ('', 'xoxb-main', 'xoxb-main'),                # 아직 설치 전이면 지금까지처럼 메인봇
    ('  ', '', ''),                                # 둘 다 없으면 빈 값 → 발송처가 '보낼 수 없음'으로 처리
])
def test_notify_bot_token_prefers_notify_bot(monkeypatch, notify, main, want):
    from dashboard.services.slack_notify_bot import notify_bot_token
    monkeypatch.setenv('SLACK_NOTIFY_BOT_TOKEN', notify)
    monkeypatch.setenv('SLACK_BOT_TOKEN', main)
    assert notify_bot_token() == want


def test_nudge_and_dm_clients_use_notify_bot(monkeypatch):
    monkeypatch.setenv('SLACK_NOTIFY_BOT_TOKEN', 'xoxb-notify')
    monkeypatch.setenv('SLACK_BOT_TOKEN', 'xoxb-main')
    assert pn._client().token == 'xoxb-notify'
    from dashboard.blueprints.slack_bot import _dm_client
    assert _dm_client().token == 'xoxb-notify'
    monkeypatch.setenv('SLACK_NOTIFY_BOT_TOKEN', '')
    monkeypatch.setenv('SLACK_BOT_TOKEN', '')
    assert pn._client() is None and _dm_client() is None


# ── 공사 메모(수금 관련 특이사항) 한 줄 (12-04) ─────────────────────
@pytest.mark.parametrize('raw, want', [
    ('사업자등록증 안나와서 11월 중순쯤 계산서 발행 예정', '사업자등록증 안나와서 11월 중순쯤 계산서 발행 예정'),
    ('-', ''), ('  ', ''), (None, ''), ('·', ''),
    ('첫 줄\n  둘째   줄', '첫 줄 둘째 줄'),
])
def test_project_note_shape(raw, want):
    assert pn.project_note(_rec(**{'수금 관련 특이사항': raw})) == want


def test_long_project_note_is_cut():
    note = pn.project_note(_rec(**{'수금 관련 특이사항': '가' * 500}))
    assert len(note) == pn.NOTE_MAX and note.endswith('…')


def test_dm_and_window_carry_project_note(env):
    env['rec'] = _rec(잔금=1_100_000, 미수금=0,
                      **{'공사 종료': '2026-11-20', '수금 관련 특이사항': '등록증 대기 <!channel> & 발행 예정'})
    assert pn.status('G9001-TT')['note'] == '등록증 대기 <!channel> & 발행 예정'
    _, client = _send()
    text = client.posted[0]['blocks'][0]['text']['text']
    lines = text.split('\n')
    i = next(k for k, x in enumerate(lines) if x.startswith('지금 상태: '))
    assert lines[i + 1] == '공사 메모: 등록증 대기 &lt;!channel&gt; &amp; 발행 예정'


def test_no_project_note_line_when_blank(env):
    env['rec'] = _rec(**{'수금 관련 특이사항': '-'})
    _, client = _send('collect')
    assert '공사 메모' not in client.posted[0]['blocks'][0]['text']['text']
    assert pn.status('G9001-TT')['note'] == ''


def test_amount_reason_not_raised_for_same_amount_in_float_shape():
    # 12-04 G4123-MJ: 캐시 값 4730000.0 이 '47300000' 으로 읽혀 '4,730,000원과 4,730,000원이 다릅니다'가 나갔다
    rec = _rec(중도금=4730000.0, 잔금=4730000.0, 미수금=0, **{'총액 2': 9_460_000,
               '중도금_메모': '2026/09/21 22:47\n입금 4,730,000원\n장명',
               '잔금_메모': '2026/10/28 14:07\n입금 4,730,000원\n장명'})
    ev = pn.evaluate(rec, today=TODAY)
    assert ev['reasons']['amount']['lines'] == [] and 'amount' not in ev['order']


def test_amount_reason_numbers_come_from_the_compared_values():
    rec = _rec(중도금='4,730,000원', 미수금=0, **{'중도금_메모': '입금 4,000,000원'})
    line = next(x for x in pn.evaluate(rec, today=TODAY)['reasons']['amount']['lines'] if x.startswith('중도금 칸'))
    assert line == '중도금 칸 금액(4,730,000원)과 입금 메모 합계(4,000,000원)가 다릅니다.'


def test_unreadable_cell_is_reported_as_unchecked_not_silently_equal():
    rec = _rec(중도금='4,730,000원(카드)', 미수금=0, **{'중도금_메모': '입금 4,000,000원'})
    amt = pn.evaluate(rec, today=TODAY)['reasons']['amount']
    assert not any(x.startswith('중도금 칸') for x in amt['lines'])
    assert amt['unchecked'].count('수금 칸과 입금 메모 합계') == 1


# ── 여러 사유를 한 통으로·계약서 사유 (12-05) ─────────────────────────────
def _rows(env_code='G9001-TT'):
    with pn._conn() as conn:
        return [dict(r) for r in conn.execute('SELECT * FROM project_nudge WHERE code = ? ORDER BY id', (env_code,))]


def test_two_reasons_go_as_one_dm_with_headings_and_memo_once(env):
    env['rec'] = _rec(잔금=550_000, 미수금=550_000, **{'공사 종료': '2026-11-20'})
    res, client = _send(['collect', 'invoice'], memo='이번 주 안에 부탁드립니다')
    assert len(client.posted) == 1
    text = client.posted[0]['blocks'][0]['text']['text']
    assert client.posted[0]['text'] == 'G9001-TT 공사, 아래 두 가지를 확인해 주세요.'
    assert text.index('*1. 세금계산서 발행*') < text.index('*2. 수금*')                # 정해진 순서(고른 순서와 무관)
    assert text.count('지금 상태:') == 2 and text.count('메모: 이번 주') == 1 and text.count('보낸 사람:') == 1
    assert res['sent']['reasons'] == ['invoice', 'collect'] and res['sent']['label'] == '계산서 발행 · 수금'
    rows = _rows()
    assert [r['state'] for r in rows] == ['sent', 'sent'] and rows[0]['batch'] and rows[0]['batch'] == rows[1]['batch']
    assert rows[0]['sent_at'] == rows[1]['sent_at']
    assert set(pn.sent_today('G9001-TT', TODAY)) == {'invoice', 'collect'}            # 하루 한 번은 사유별로
    h = pn.history('G9001-TT')
    assert len(h) == 1 and h[0]['label'] == '계산서 발행 · 수금' and h[0]['reasons'] == ['invoice', 'collect']
    assert pn.last_summary('G9001-TT')['label'] == '계산서 발행 · 수금'


def test_single_reason_keeps_old_format(env):
    _, a = _send('collect', memo='확인 부탁')
    env['rec'] = _rec()
    _, b = _send(['amount'], memo='확인 부탁')
    ta, tb = (c.posted[0]['blocks'][0]['text']['text'] for c in (a, b))
    assert a.posted[0]['text'] == 'G9001-TT 공사, 수금을 확인해 주세요.'
    assert '1.' not in ta and '가지를' not in ta and '\n\n' not in ta and '\n\n' not in tb


def test_partly_sent_today_blocks_the_whole_message(env):
    _send('collect')
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send(['invoice', 'collect'], client=c, by=SUPER)
    assert ei.value.code == 'ALREADY_SENT' and ei.value.data['already'] == ['collect']
    assert '하나도 보내지 않았습니다' in ei.value.message and '수금(김관리 님' in ei.value.message
    assert c.opened == [] and c.posted == []
    assert set(pn.sent_today('G9001-TT', TODAY)) == {'collect'} and len(_rows()) == 1   # 계산서 자리도 잡지 않았다
    _, c2 = _send(['invoice'], by=SUPER)                                               # 빼고 다시 보내면 간다
    assert len(c2.posted) == 1


def test_busy_reason_blocks_the_rest_too(env):
    with pn._conn() as conn:
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, created_at) VALUES (?, 'collect', ?, 'sending', ?)",
                     ('G9001-TT', TODAY.isoformat(), pn._ts(datetime.now())))
    with pytest.raises(pn.NudgeError) as ei:
        _send(['invoice', 'collect'])
    assert ei.value.code == 'BUSY' and [r['reason'] for r in _rows()] == ['collect']


def test_definite_failure_clears_every_reason(env):
    with pytest.raises(pn.NudgeError) as ei:
        _send(['invoice', 'collect', 'amount'], client=FakeSlack(post_error=SlackApiError('x', {'error': 'ratelimited'})))
    assert ei.value.code == 'SLACK_FAILED' and _rows() == []
    _, c = _send(['invoice', 'collect', 'amount'])
    assert len(c.posted) == 1 and c.posted[0]['text'].endswith('아래 세 가지를 확인해 주세요.')


def test_unsure_marks_every_reason_unknown_together(env):
    with pytest.raises(pn.NudgeError) as ei:
        _send(['invoice', 'collect'], client=FakeSlack(post_error=TimeoutError('read timed out')))
    assert ei.value.code == 'SLACK_UNKNOWN'
    assert [r['state'] for r in _rows()] == ['unknown', 'unknown'] and pn.sent_today('G9001-TT', TODAY) == {}
    h = pn.history('G9001-TT')
    assert len(h) == 1 and h[0]['state'] == 'unknown' and h[0]['label'] == '계산서 발행 · 수금'
    _, c = _send(['invoice', 'collect'])                                               # 다시 보내면 두 줄 모두 '보냄'
    assert len(c.posted) == 1 and [r['state'] for r in _rows()] == ['sent', 'sent']
    assert len(pn.history('G9001-TT')) == 1


def test_failure_restores_taken_over_unknown_row_and_drops_new_one(env):
    with pytest.raises(pn.NudgeError):
        _send('collect', memo='첫 시도', client=FakeSlack(post_error=TimeoutError('t')))
    with pytest.raises(pn.NudgeError):
        _send(['invoice', 'collect'], memo='두 번째', client=FakeSlack(post_error=SlackApiError('x', {'error': 'ratelimited'})))
    rows = _rows()
    assert [(r['reason'], r['state'], r['memo']) for r in rows] == [('collect', 'unknown', '첫 시도')]


def test_finish_is_all_or_nothing(env):
    res, c = _send('collect')
    with pn._conn() as conn:
        conn.execute("UPDATE project_nudge SET state = 'sending'")
    rid, b = _rows()[0]['id'], _rows()[0]['batch']
    with pytest.raises(KeyError):                                                       # 두 번째 줄에서 오류 → 첫 줄도 그대로
        pn._finish([('collect', rid, None, b), ('amount', 999, {}, b)], None, datetime.now())
    assert [r['state'] for r in _rows()] == ['sending']


def test_mixed_states_in_one_message_show_as_unknown(env):
    _send(['invoice', 'collect'])
    with pn._conn() as conn:
        conn.execute("UPDATE project_nudge SET state = 'unknown', sent_at = '' WHERE reason = 'collect'")
    with pn._conn() as conn:
        conn.execute("UPDATE project_nudge SET sent_at = created_at WHERE reason = 'invoice'")
    h = pn.history('G9001-TT')
    assert len(h) == 1 and h[0]['state'] == 'unknown'


def test_contract_needs_a_memo(env):
    for reasons in (['contract'], ['invoice', 'contract'], 'contract'):
        c = FakeSlack()
        with pytest.raises(pn.NudgeError) as ei:
            _send(reasons, memo='  ', client=c)
        assert ei.value.code == 'VALIDATION_ERROR' and '메모' in ei.value.message and c.posted == []
    assert _rows() == []
    _, c = _send('contract', memo='사업자등록증 사본이 없습니다')
    text = c.posted[0]['blocks'][0]['text']['text']
    assert c.posted[0]['text'] == 'G9001-TT 공사, 계약서에 쓸 정보를 확인해 주세요.'
    assert '지금 상태' not in text and '메모: 사업자등록증 사본이 없습니다' in text


def test_contract_is_listed_but_never_preselected(env):
    env['rec'] = _rec(잔금=1_100_000, 미수금=0, **{'공사 종료': '2026-11-20'})
    st = pn.status('G9001-TT', today=TODAY)
    keys = [r['key'] for r in st['reasons']]
    assert keys == ['invoice', 'collect', 'amount', 'contract'] and st['memo_required'] == ['contract']
    assert 'contract' not in pn.evaluate(env['rec'], today=TODAY)['order']
    for name in ('plain', 'cancelled'):
        rec = _rec(**({'수금 관련 특이사항': '공사 취소'} if name == 'cancelled' else {}))
        assert 'contract' not in pn.evaluate(rec, today=TODAY)['order']


@pytest.mark.parametrize('bad', [[], [''], ['nope'], ['collect', 'nope'], {'a': 1}, 3])
def test_bad_reason_lists_are_refused_before_anything(env, bad):
    c = FakeSlack()
    with pytest.raises(pn.NudgeError) as ei:
        _send(bad, client=c)
    assert ei.value.code == 'VALIDATION_ERROR' and c.opened == [] and _rows() == []


def test_api_accepts_new_list_and_old_single(client, env):
    _login(client, ADMIN)
    r = client.post('/api/project-nudge/G9001-TT', json={'reasons': ['collect', 'amount'], 'memo': '확인 부탁드립니다'})
    assert r.status_code == 200 and r.get_json()['data']['sent']['reasons'] == ['collect', 'amount']
    r = client.post('/api/project-nudge/G9001-TT', json={'reason': 'invoice'})            # 옛 화면
    assert r.status_code == 200 and r.get_json()['data']['sent']['label'] == '계산서 발행'
    r = client.post('/api/project-nudge/G9001-TT', json={'reasons': ['contract']})
    assert r.status_code == 400 and '메모' in r.get_json()['error']['message']
    assert len(client.fake.posted) == 2
    assert [h['label'] for h in client.get('/api/project-nudge/G9001-TT').get_json()['data']['history']] == \
        ['계산서 발행', '수금 · 금액 확인']


def test_old_table_without_batch_column_is_upgraded(env):
    d = pn._db()
    with d._get_connection() as conn:
        conn.execute('DROP TABLE IF EXISTS project_nudge')
        conn.execute(pn._DDL[0].replace(",\n        batch TEXT NOT NULL DEFAULT ''", ''))
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, created_at, sent_at) "
                     "VALUES ('G9001-TT', 'collect', ?, 'sent', '2026-12-03 10:00:00', '2026-12-03 10:00:01')",
                     ((TODAY - timedelta(days=1)).isoformat(),))
        conn.execute("INSERT INTO project_nudge (code, reason, day, state, created_at, sent_at) "
                     "VALUES ('G9001-TT', 'amount', ?, 'sent', '2026-12-03 10:00:00', '2026-12-03 10:00:01')",
                     ((TODAY - timedelta(days=1)).isoformat(),))
        conn.commit()
    pn._table_ready = False
    assert [h['label'] for h in pn.history('G9001-TT')] == ['금액 확인', '수금']        # 예전 줄은 한 줄이 한 통
    _send(['invoice', 'collect'])
    assert [h['label'] for h in pn.history('G9001-TT')][0] == '계산서 발행 · 수금'


NL = chr(10)


def test_heading_without_evidence_points_to_memo(env):
    _, c = _send(['amount', 'contract'], memo='사업자번호가 없습니다')
    text = c.posted[0]['blocks'][0]['text']['text']
    assert '*1. 금액 확인*' + NL + '아래 메모를 봐 주세요.' in text and '*2. 계약서 정보*' + NL + '아래 메모를 봐 주세요.' in text


def test_slow_request_does_not_touch_rows_taken_over_by_another(env):
    """A 가 2분 넘게 걸리는 동안 B 가 같은 줄을 이어받았으면, A 의 정리는 B 의 줄을 건드리지 않는다."""
    with pn._conn() as conn:
        a = pn._claim_all(conn, 'G9001-TT', ['invoice', 'collect'], TODAY.isoformat(), datetime.now() - timedelta(minutes=5),
                          {'memo': '', 'to_name': '', 'to_email': '', 'to_slack_id': '', 'by_name': 'A', 'by_email': ''},
                          {'invoice': '', 'collect': ''}, 'batchA')
    with pn._conn() as conn:
        b = pn._claim_all(conn, 'G9001-TT', ['collect'], TODAY.isoformat(), datetime.now(),
                          {'memo': '', 'to_name': '', 'to_email': '', 'to_slack_id': '', 'by_name': 'B', 'by_email': ''},
                          {'collect': ''}, 'batchB')
    assert pn._finish(a, None, datetime.now()) is False            # 실패 정리 — 하나도 안 바꾸고 되돌림
    rows = {r['reason']: r for r in _rows()}
    assert rows['collect']['batch'] == 'batchB' and rows['collect']['state'] == 'sending'
    assert rows['invoice']['state'] == 'sending'                    # 한 통의 줄이 어긋나지 않게 이것도 그대로
    assert pn._finish(a, 'sent', datetime.now()) is False           # DM 이 간 경우 — 바꿀 수 있는 줄만, False 로 알림
    rows = {r['reason']: r for r in _rows()}
    assert rows['invoice']['state'] == 'sent' and rows['collect']['state'] == 'sending'
    assert pn._finish(b, 'sent', datetime.now()) is True            # B 는 자기 줄을 정상으로 마무리


# ── 연결 끊김 자동 재시도로 DM 이 두 번 가지 않게 (12-05) ─────────────────
#   진짜 slack_sdk WebClient 를 쓰되 전송 계층(urlopen)만 가짜로 — 밖으로는 아무것도 나가지 않는다.
class _FakeWire:
    """slack_sdk.web.base_client.urlopen 대신. 메서드별로 몇 번 불렸는지 세고, 정해 둔 오류를 낸다."""

    def __init__(self, fail=None):
        self.calls = []
        self.fail = fail or {}          # {'chat.postMessage': [오류, 오류, ...]} — 차례로 내고, 다 쓰면 성공

    def __call__(self, req, context=None, timeout=None):
        import io
        import json
        from email.message import Message
        method = req.full_url.rsplit('/', 1)[-1]
        self.calls.append(method)
        errs = self.fail.get(method) or []
        if errs:
            raise errs.pop(0)
        body = {'conversations.open': {'ok': True, 'channel': {'id': 'D123'}},
                'chat.postMessage': {'ok': True, 'ts': '1.1'}}.get(method, {'ok': True})
        h = Message()
        h['Content-Type'] = 'application/json; charset=utf-8'
        r = io.BytesIO(json.dumps(body).encode())
        r.headers, r.code, r.status = h, 200, 200
        return r


def _wire(monkeypatch, fail=None):
    """전송 계층을 가짜로 바꾼 뒤에만 api_call 원본을 되살린다(conftest 의 실제 슬랙 호출 차단은 이 시험 안에서만 비켜 둠).
    원본은 slack_sdk 소스를 따로 읽어 얻는다 — 그 api_call 이 부르는 전송(_perform_urllib_http_request_internal)은
    원래 모듈의 urlopen(가짜)을 쓴다."""
    import importlib.util
    import slack_sdk.web.base_client as bc
    import time as _time
    w = _FakeWire(fail)
    monkeypatch.setattr(bc, 'urlopen', w)
    monkeypatch.setattr(_time, 'sleep', lambda s: None)     # 재시도 사이 대기 없이
    spec = importlib.util.spec_from_file_location('slack_sdk.web._base_client_fresh_for_test', bc.__file__)
    fresh = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(fresh)
    monkeypatch.setattr(bc.BaseClient, 'api_call', fresh.BaseClient.api_call)
    return w


def _gone():
    from http.client import RemoteDisconnected
    return RemoteDisconnected('Remote end closed connection without response')   # 요청은 갔는데 답 전에 끊김


def test_default_slack_client_resends_post_after_disconnect(monkeypatch):
    """실증: 설치된 slack_sdk 의 기본 WebClient 는 끊기면 chat.postMessage 를 한 번 더 보낸다 — 두 번 갈 수 있는 원인."""
    from slack_sdk import WebClient
    w = _wire(monkeypatch, {'chat.postMessage': [_gone()]})
    c = WebClient(token='xoxb-test', timeout=10)
    assert [type(h).__name__ for h in c.retry_handlers] == ['ConnectionErrorRetryHandler']
    c.chat_postMessage(channel='D123', text='x')
    assert w.calls == ['chat.postMessage', 'chat.postMessage']


def test_nudge_post_is_not_resent_after_disconnect_and_is_marked_unknown(env, monkeypatch):
    from slack_sdk import WebClient
    w = _wire(monkeypatch, {'chat.postMessage': [_gone(), _gone()]})
    shared = WebClient(token='xoxb-test', timeout=10)
    monkeypatch.setattr(pn, '_client', lambda: shared)
    with pytest.raises(pn.NudgeError) as ei:
        pn.send('G9001-TT', ['invoice', 'collect'], '', by_name='김관리', by_email='admin@example.com', today=TODAY)
    assert w.calls == ['conversations.open', 'chat.postMessage']               # 발송은 딱 한 번
    assert ei.value.code == 'SLACK_UNKNOWN' and '갔는지 알 수 없습니다' in ei.value.message
    assert [r['state'] for r in _rows()] == ['unknown', 'unknown']             # 한 통의 모든 사유가 같은 '모름'
    h = pn.history('G9001-TT')
    assert len(h) == 1 and h[0]['state'] == 'unknown' and h[0]['label'] == '계산서 발행 · 수금'
    assert pn.sent_today('G9001-TT', TODAY) == {}                              # 다시 보낼지 사람이 정할 수 있다
    assert [type(x).__name__ for x in shared.retry_handlers] == ['ConnectionErrorRetryHandler']   # 공용 설정은 그대로


def test_nudge_room_open_keeps_its_retry(env, monkeypatch):
    """DM 방 열기는 되풀이해도 같은 방 — 끊김 한 번은 저절로 다시 시도해 그대로 보낸다."""
    from slack_sdk import WebClient
    w = _wire(monkeypatch, {'conversations.open': [_gone()]})
    monkeypatch.setattr(pn, '_client', lambda: WebClient(token='xoxb-test', timeout=10))
    res = pn.send('G9001-TT', 'collect', '', by_name='김관리', by_email='admin@example.com', today=TODAY)
    assert w.calls == ['conversations.open', 'conversations.open', 'chat.postMessage']
    assert res['recorded'] is True and [r['state'] for r in _rows()] == ['sent']


def test_nudge_rate_limited_post_is_a_clear_failure(env, monkeypatch):
    """429 는 슬랙이 받지 않은 것 — 기본 재시도에도 들어 있지 않고, 자리를 지워 바로 다시 보낼 수 있다."""
    import io
    from email.message import Message
    from urllib.error import HTTPError
    from slack_sdk import WebClient
    h = Message()
    h['Content-Type'] = 'application/json'
    h['Retry-After'] = '1'
    err = HTTPError('https://slack.com/api/chat.postMessage', 429, 'Too Many Requests', h,
                    io.BytesIO(b'{"ok": false, "error": "ratelimited"}'))
    w = _wire(monkeypatch, {'chat.postMessage': [err]})
    monkeypatch.setattr(pn, '_client', lambda: WebClient(token='xoxb-test', timeout=10))
    with pytest.raises(pn.NudgeError) as ei:
        pn.send('G9001-TT', 'collect', '', by_name='김관리', by_email='admin@example.com', today=TODAY)
    assert w.calls == ['conversations.open', 'chat.postMessage'] and ei.value.code == 'SLACK_FAILED'
    assert _rows() == []


def test_api_shows_unsure_text_after_disconnect(client, env, monkeypatch):
    from slack_sdk import WebClient
    _wire(monkeypatch, {'chat.postMessage': [_gone()]})
    monkeypatch.setattr(pn, '_client', lambda: WebClient(token='xoxb-test', timeout=10))
    _login(client, ADMIN)
    r = client.post('/api/project-nudge/G9001-TT', json={'reasons': ['collect', 'amount'], 'memo': '확인 부탁'})
    j = r.get_json()
    assert r.status_code == 502 and j['error']['code'] == 'SLACK_UNKNOWN'
    assert '갔는지 알 수 없습니다' in j['error']['message']
    last = client.get('/api/project-nudge/G9001-TT/last').get_json()['data']['last']
    assert last['state'] == 'unknown' and last['label'] == '수금 · 금액 확인'


# ── 한 번 입금이 여러 공사 몫 (12-05) ──
_LB = '2025/09/01 12:49\n입금 5,500,000원\n리드브릿\n452***38801011\n기업'


def _lb_rec(code, amount):
    return {'프로젝트 코드': code, '총액 2': amount, '계약금': 0, '중도금': 0, '잔금': amount,
            '계약금_메모': '', '중도금_메모': '', '잔금_메모': _LB, '계산서_메모': ''}


def test_amount_reason_accepts_one_deposit_over_two_projects(monkeypatch):
    from dashboard.services.payment_note_sum import index_from_records
    recs = [_lb_rec('G2639-JW', 4950000), _lb_rec('G2687-JW', 550000)]
    monkeypatch.setattr(pn, '_deposit_index', lambda: index_from_records(recs))
    un = []
    lines = pn._amount_lines(recs[1], None, un)
    assert not any('입금 메모 합계' in l for l in lines) and un == []


def test_amount_reason_names_the_other_project_when_sum_is_off(monkeypatch):
    from dashboard.services.payment_note_sum import index_from_records
    recs = [_lb_rec('G2639-JW', 4950000), _lb_rec('G2687-JW', 500000)]
    monkeypatch.setattr(pn, '_deposit_index', lambda: index_from_records(recs))
    lines = pn._amount_lines(recs[1], None, [])
    line = next(l for l in lines if '입금 메모 합계' in l)
    assert '잔금 칸 금액(500,000원)과 입금 메모 합계(5,500,000원)가 다릅니다.' in line
    assert '같은 입금이 G2639-JW 잔금에도 적혀 있는데' in line


def test_amount_reason_index_failure_keeps_old_warning(monkeypatch):
    def boom():
        raise RuntimeError('캐시 없음')
    monkeypatch.setattr(pn, '_deposit_index', boom)
    un = []
    lines = pn._amount_lines(_lb_rec('G2687-JW', 550000), None, un)
    assert any('입금 메모 합계(5,500,000원)가 다릅니다.' in l for l in lines)
    assert '수금 칸과 입금 메모 합계' not in un


def test_deposit_index_only_built_when_a_cell_is_off(monkeypatch):
    called = []
    monkeypatch.setattr(pn, '_deposit_index', lambda: called.append(1))
    rec = _lb_rec('G2687-JW', 5500000)
    pn._amount_lines(rec, None, [])
    assert called == []
