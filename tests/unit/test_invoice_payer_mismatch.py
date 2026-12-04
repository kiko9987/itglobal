# -*- coding: utf-8 -*-
"""계산서 첨부 자동 기록 전 '부담자 몫 대조' (2026-12-05).

나눠 내는 공사에서 나누기 전 전체 금액으로 만든 옛 요청 카드에 파일이 붙으면, 봇이 그 금액·사업자명을
부담자 칸에 '발행'으로 적어 다른 사람 몫까지 발행된 것처럼 보이고 미발행 알림이 사라졌다.
→ 카드 단계·금액이 그 칸 부담자 몫과 어긋나면 카드 완료·시트 기록·계산서 읽기를 멈추고 스레드에 안내 한 번.
부담자 없는 공사·몫과 맞는 요청·현금영수증·수정발행은 예전과 같다. 슬랙·시트·Redis 는 모두 가짜. 이름·금액은 지어낸 값.
"""
import logging
import sys

sys.path.insert(0, '.')

import pytest

import dashboard.blueprints.slack_bot as sb
from dashboard.services import payer_split as ps

_REAL_MARK = sb._mark_invoice_issued_in_sheet   # 시트 기록 함수 진짜(행 못 찾음 시험용)

CODE = 'G9001-XX'
SPLIT = {'프로젝트 코드': CODE, '총액 1': 9_090_909, '총액 2': 10_000_000, '부가세': True,
         '계약금': 0, '중도금': 0, '잔금': 0,
         '계약금 부담자': '본점 · 가나상사 · 6,000,000 · 계산서',
         '잔금 부담자': '지점 · 다라상사 · 4,000,000 · 계산서'}
PLAIN = {'프로젝트 코드': CODE, '총액 1': 9_090_909, '총액 2': 10_000_000, '부가세': True,
         '계약금': 0, '중도금': 0, '잔금': 0, '계약금 부담자': '-', '잔금 부담자': '-'}


class _Redis:
    def __init__(self, fail=False):
        self.d, self.fail = {}, fail

    def set(self, k, v, nx=False, ex=None):
        if self.fail:
            raise RuntimeError('redis down')
        if nx and k in self.d:
            return None
        self.d[k] = v
        return True

    def delete(self, k):
        self.d.pop(k, None)

    def exists(self, k):
        if self.fail:
            raise RuntimeError('redis down')
        return int(k in self.d)


class _Client:
    def __init__(self, fail=False):
        self.posts, self.fail = [], fail

    def chat_postMessage(self, **kw):
        if self.fail:
            raise RuntimeError('slack down')
        self.posts.append(kw)
        return {'ok': True}


@pytest.fixture
def env(monkeypatch):
    """공사 레코드·발행 요약·Redis·뒤 단계(카드 완료·시트 기록·계산서 읽기)를 가짜로."""
    import dashboard.services.project_service as svc
    import dashboard.utils.redis_client as rcm
    st = {'rec': SPLIT, 'issued': None, 'calls': [], 'redis': _Redis()}
    monkeypatch.setattr(svc, 'get_project_records', lambda *a, **k: [st['rec']])
    monkeypatch.setattr(sb, '_project_issued_invoice', lambda code, stage=None: st['issued'])
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': st['redis']})())
    monkeypatch.setattr(sb, '_save_license_from_invoice_thread', lambda *a, **k: False)

    def _done(*a, **k):
        st['calls'].append('complete')
        return True
    monkeypatch.setattr(sb, '_auto_complete_invoice_card', _done)
    monkeypatch.setattr(sb, '_mark_invoice_issued_in_sheet',
                        lambda *a, **k: st['calls'].append(('mark', a[1], a[2], k.get('biz'))))
    monkeypatch.setattr(sb, '_learn_if_checker_upload', lambda *a, **k: st['calls'].append('learn'))
    return st


def _meta(**kw):
    m = {'code': CODE, 'stages': '잔금', 'amt': '9090909', 'vat': 'sep', 'biz': '어느 아파트', 'doc': 'tax'}
    m.update(kw)
    return m


PDF = [{'mimetype': 'application/pdf'}]


def _run(client, meta, ts='111.222', files=None):
    sb._process_invoice_thread_upload(client, 'CINV', ts, {'user': 'U1', 'files': files or PDF}, meta)


# ── 막는 경우 ────────────────────────────────────────────────────────────────

def test_old_full_amount_card_is_not_recorded(env):
    """나누기 전 전체 금액(공급가 9,090,909 → 합계 10,000,000)으로 만든 잔금 카드 — 잔금 몫 4,000,000 과 다름."""
    c = _Client()
    _run(c, _meta())
    assert env['calls'] == []                     # 카드 완료·시트 기록·계산서 읽기 모두 안 함
    assert len(c.posts) == 1 and c.posts[0]['thread_ts'] == '111.222'
    text = c.posts[0]['text']
    assert text.startswith('시트에 자동으로 기록하지 않았습니다.')
    assert '요청 금액(합계) 10,000,000원이 잔금 칸 부담자(다라상사) 몫 4,000,000원과 맞지 않습니다.' in text
    assert '요청 카드도 완료로 바꾸지 않았습니다.' in text and '부담자를 골라 계산서 요청을 다시 보내고' in text
    assert ':warning:' not in text and '*' not in text     # 과한 경고·굵은 글씨 없음


def test_reattach_does_not_pile_comments(env):
    c = _Client()
    _run(c, _meta())
    _run(c, _meta())                              # 같은 스레드에 다시 첨부
    assert len(c.posts) == 1 and env['calls'] == []
    _run(c, _meta(), ts='333.444')                # 다른 카드 스레드면 그 스레드엔 한 번
    assert len(c.posts) == 2


def test_over_remaining_share_after_partial_issue(env):
    env['issued'] = {'total2': 4_000_000, 'issued_gross': 1_000_000, 'uncertain': False}
    c = _Client()
    _run(c, _meta(amt='3500000', vat='incl'))
    assert env['calls'] == []
    assert '이미 1,000,000원을 발행해 남은 몫은 3,000,000원입니다.' in c.posts[0]['text']


def test_stage_without_payer_on_split_project(env):
    c = _Client()
    _run(c, _meta(stages='중도금', amt='1000000', vat='incl'))
    assert env['calls'] == []
    assert '나눠 내는 공사인데 중도금 칸에는 부담자가 없습니다(요청 금액(합계) 1,000,000원).' in c.posts[0]['text']


# ── 통과(예전과 같음) ─────────────────────────────────────────────────────────

FULL = ['complete', ('mark', '잔금', '3636364', '다라상사'), 'learn']


def test_matching_share_records_as_before(env):
    c = _Client()
    _run(c, _meta(amt='3636364', biz='다라상사'))          # 4,000,000 ÷ 1.1 반올림 = 3,636,364
    assert env['calls'] == FULL and c.posts == []


def test_card_total_hint_and_incl(env):
    c = _Client()
    _run(c, _meta(amt='3636364', biz='다라상사', gross=4_000_000))
    _run(c, _meta(amt='4000000', vat='incl', biz='다라상사'), ts='2.2')
    assert env['calls'].count('complete') == 2 and c.posts == []


def test_split_issue_within_remaining_and_full_share(env):
    env['issued'] = {'total2': 4_000_000, 'issued_gross': 1_000_000, 'uncertain': False}
    c = _Client()
    _run(c, _meta(amt='2000000', vat='incl'))              # 남은 몫 3,000,000 이하 나눠 끊기
    _run(c, _meta(amt='3000000', vat='incl'), ts='2.2')    # 남은 몫 전부
    _run(c, _meta(amt='4000000', vat='incl'), ts='3.3')    # 몫 전액
    assert env['calls'].count('complete') == 3 and c.posts == []


def test_plain_project_unchanged(env):
    env['rec'] = PLAIN
    c = _Client()
    _run(c, _meta())                                       # 부담자 없는 공사 — 전체 금액 그대로 기록
    assert env['calls'] == ['complete', ('mark', '잔금', '9090909', '어느 아파트'), 'learn'] and c.posts == []


def test_cash_receipt_and_replace_unchanged(env):
    c = _Client()
    _run(c, _meta(doc='cash'))                             # 현금영수증 — 대조 안 함, 계산서 읽기 없음
    assert env['calls'] == ['complete', ('mark', '잔금', '9090909', '어느 아파트')]
    env['calls'].clear()
    _run(c, _meta(replace=[{'stage': '잔금', 'amt': '4000000', 'biz': '다라상사'}]), ts='2.2')   # 수정발행
    assert env['calls'] == ['complete', ('mark', '잔금', '9090909', '어느 아파트'), 'learn']
    assert c.posts == []


def test_vat_free_payer_compares_without_vat(env):
    env['rec'] = dict(SPLIT, **{'잔금 부담자': '지점 · 다라상사 · 4,000,000 · 현금 · 부가세 없음'})
    c = _Client()
    _run(c, _meta(amt='4000000', biz='다라상사'))
    assert env['calls'][0] == 'complete' and c.posts == []


# ── 조용한 실패 없음 ──────────────────────────────────────────────────────────

def test_check_error_records_as_before_with_warning(env, monkeypatch, caplog):
    import dashboard.services.project_service as svc

    def boom(*a, **k):
        raise RuntimeError('캐시 없음')
    monkeypatch.setattr(svc, 'get_project_records', boom)
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta())
    assert env['calls'][0] == 'complete' and c.posts == []
    assert any('부담자 몫 대조 실패 — 기존대로 기록' in r.getMessage() and r.levelno == logging.ERROR
               for r in caplog.records)


def test_empty_project_list_records_with_alert(env, monkeypatch, caplog):
    import dashboard.services.project_service as svc
    monkeypatch.setattr(svc, 'get_project_records', lambda *a, **k: [])
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta())
    assert env['calls'][0] == 'complete' and c.posts == []
    assert any('공사 목록이 비어' in r.getMessage() and r.levelno == logging.ERROR for r in caplog.records)


def test_second_file_on_recorded_card_not_flagged(env):
    """맞는 카드에 첫 파일로 기록한 뒤(이 장이 '이미 발행'에 잡힘) 같은 스레드에 파일을 또 올려도 어긋남 안내 없음."""
    env['issued'] = {'total2': 4_000_000, 'issued_gross': 4_000_000, 'uncertain': False}
    env['redis'].d['invoice_memo_card:CINV:111.222'] = '1'      # 첫 첨부 때 메모 줄을 적은 표시
    c = _Client()
    _run(c, _meta(amt='1000000', vat='incl'))
    assert env['calls'][0] == 'complete' and c.posts == []


def test_non_invoice_file_not_checked(env):
    c = _Client()
    _run(c, _meta(), files=[{'mimetype': 'application/vnd.ms-excel'}])
    assert c.posts == [] and env['redis'].d == {}               # 안내·30일 표시 없음 (카드 완료 쪽이 그대로 거름)


def test_comment_failure_is_loud_and_retryable(env, caplog):
    c = _Client(fail=True)
    with caplog.at_level(logging.WARNING):
        _run(c, _meta())
    assert env['calls'] == []
    assert any('부담자 몫 안내 댓글 실패' in r.getMessage() and r.levelno == logging.ERROR for r in caplog.records)
    assert env['redis'].d == {}                            # 표시를 풀어 다음 첨부 때 다시 남김
    c2 = _Client()
    _run(c2, _meta())
    assert len(c2.posts) == 1


def test_redis_down_still_comments(env):
    env['redis'].fail = True
    c = _Client()
    _run(c, _meta())
    assert len(c.posts) == 1 and env['calls'] == []


def test_payer_invoice_fit_rules():
    p = {'amount': 4_000_000}
    assert ps.payer_invoice_fit(p, 4_000_000)['ok']
    assert ps.payer_invoice_fit(p, 3_999_999)['ok'] and ps.payer_invoice_fit(p, 4_000_001)['ok']   # 끝자리 1원
    assert not ps.payer_invoice_fit(p, 4_000_002)['ok']
    assert ps.payer_invoice_fit(p, 1_000_000)['ok']                       # 나눠 끊기
    f = ps.payer_invoice_fit(p, 3_000_002, issued_gross=1_000_000)
    assert not f['ok'] and (f['issued'], f['left'], f['req']) == (1_000_000, 3_000_000, 3_000_002)
    assert not ps.payer_invoice_fit(p, 0)['ok'] and not ps.payer_invoice_fit({'amount': 0}, 5)['ok']


# ── 이미 발행한 금액을 못 읽음 (12-05 부장님 승인) ───────────────────────────────

def test_issued_unknown_within_share_records_with_alert(env, caplog):
    """나눠 내는 공사 발행 요약 None = 못 읽음 — 몫 이하면 기록하되 ERROR 알림."""
    env['issued'] = None
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta(amt='3000000', vat='incl'))
    assert env['calls'][0] == 'complete' and c.posts == []
    assert any('이미 발행한 금액을 못 읽어' in r.getMessage() and r.levelno == logging.ERROR for r in caplog.records)


def test_issued_uncertain_over_share_still_blocked(env):
    env['issued'] = {'total2': 4_000_000, 'issued_gross': 0, 'uncertain': True}
    c = _Client()
    _run(c, _meta())                                       # 합계 10,000,000 > 몫 4,000,000
    assert env['calls'] == [] and len(c.posts) == 1


def test_issued_known_no_alert(env, caplog):
    env['issued'] = {'total2': 4_000_000, 'issued_gross': 0, 'uncertain': False}
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta(amt='3000000', vat='incl'))
    assert not any('못 읽어' in r.getMessage() for r in caplog.records)


# ── 시트에서 행을 못 찾음: 카드는 완료 → 알림 + 스레드 안내 한 번 ───────────────────

class _FakeSheet:
    def find_row_by_project_code(self, *a, **k):
        return None


def test_row_missing_alerts_and_comments_once(env, monkeypatch, caplog):
    import dashboard.services.lead_service as ls
    monkeypatch.setattr(ls, 'get_sheets_manager', lambda: _FakeSheet())
    monkeypatch.setenv('GOOGLE_SHEET_ID', 'SID')
    monkeypatch.setenv('GOOGLE_SHEET_NAME', '공사 현황')
    monkeypatch.setattr(sb, '_mark_invoice_issued_in_sheet', _REAL_MARK)   # env 가 가짜로 바꾼 것을 진짜로
    env['rec'] = PLAIN
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta())
        _run(c, _meta())                                   # 재첨부 — 안내는 한 번
    assert env['calls'].count('complete') == 2
    assert len(c.posts) == 1
    assert c.posts[0]['text'] == ('카드는 발행 완료로 바꿨지만 시트에서 이 공사(G9001-XX)를 찾지 못해 계산서 칸에 '
                                  '기록하지 못했습니다. 프로젝트 코드를 확인해 주세요.')
    assert any('공사 행을 못 찾음' in r.getMessage() and r.levelno == logging.ERROR for r in caplog.records)


def test_sheet_config_missing_alerts(env, monkeypatch, caplog):
    monkeypatch.delenv('GOOGLE_SHEET_ID', raising=False)
    monkeypatch.setattr(sb, '_mark_invoice_issued_in_sheet', _REAL_MARK)
    env['rec'] = PLAIN
    c = _Client()
    with caplog.at_level(logging.WARNING):
        _run(c, _meta())
    assert '시트 설정을 찾지 못해' in c.posts[0]['text']
    assert any('시트 설정 없음' in r.getMessage() and r.levelno == logging.ERROR for r in caplog.records)

