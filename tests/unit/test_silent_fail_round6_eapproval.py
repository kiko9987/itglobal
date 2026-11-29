"""11-29 조용한 실패 점검 3차 — 전자결재 비품 [🛒 구매 완료] 뒤 단계.

- 요청자 DM·스레드 줄은 실제 결제 금액으로(요청 금액이 아니라)
- 구매 완료 뒤 금액 기록·요청자 DM 이 실패하면 결재는 '완료'라 카드 버튼이 없음 →
  못 한 단계를 남기고 누른 사람에게 [다시 하기] 버튼 DM, 누르면 못 한 것만 다시
슬랙은 가짜 클라이언트. 이름·번호는 모두 가짜."""
import json
import logging

from dashboard.services import e_approval as ea
from test_e_approval import KIKO, MGR, SB, _approved_supply, _no_final_by_default, se, tmp_db  # noqa: F401
from test_silent_fail_round2_notify import _alerts, _dm_texts, _eap_dm_fails_for


def test_purchase_dm_uses_paid_amount(se):
    row = _approved_supply(se)                                     # 요청 190,000원
    assert se.process_purchase(SB, row['id'], 180600, '', ea.revision(row['id'])) is None
    texts = _dm_texts(se._fake, MGR)
    assert any('구매가 끝났어요' in t and '180,600원' in t for t in texts)
    assert not any('190,000원' in t for t in texts)
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == row['card_ts']]
    assert any('구매 완료' in t and '180,600원' in t for t in logs)
    assert ea.kv_get(se._purchase_key(row['id'])) == ''           # 다시 할 일 없음
    assert not any(b.get('elements', [{}])[0].get('action_id') == ea.A_PURCHASE_RETRY
                   for kw in se._fake.of('chat_postMessage') for b in (kw.get('blocks') or []) if b.get('type') == 'actions')


def test_purchase_dm_failure_leaves_retry_button(se, monkeypatch, caplog):
    caplog.set_level(logging.WARNING)
    row = _approved_supply(se)
    st = _eap_dm_fails_for(se._fake, MGR, monkeypatch)
    assert se.process_purchase(SB, row['id'], 180600, '', ea.revision(row['id'])) is None
    done = ea.get(row['id'])
    assert done['status'] == ea.DONE and done['amount'] == 180600     # 금액 기록은 됨
    assert _alerts(caplog, '요청자 알림')
    assert _alerts(caplog, '못 한 단계', '요청자 구매 완료 DM')
    retry = [kw for kw in se._fake.of('chat_postMessage') if kw.get('channel') == 'D-' + SB and kw.get('blocks')
             and any(e.get('action_id') == ea.A_PURCHASE_RETRY for b in kw['blocks'] if b.get('type') == 'actions'
                     for e in b['elements'])]
    assert retry and '다시 하기' in retry[0]['text']
    # 경영지원이 아니면 못 누름
    assert '경영지원' in se.retry_purchase(MGR, row['id'])
    # 아직 DM 이 막혀 있으면 남김
    assert '요청자 구매 완료 DM' in se.retry_purchase(SB, row['id'])
    st['on'] = False
    assert se.retry_purchase(SB, row['id']) is None
    assert any('구매가 끝났어요' in t and '180,600원' in t for t in _dm_texts(se._fake, MGR))
    assert se.retry_purchase(SB, row['id']) == '다시 할 일이 없어요. 이미 끝났을 수 있어요.'


def test_purchase_record_failure_retry(se, monkeypatch, caplog):
    caplog.set_level(logging.WARNING)
    row = _approved_supply(se)
    real = ea.record_purchase

    def broken(aid, paid, memo=''):
        raise RuntimeError('database is locked')
    monkeypatch.setattr(ea, 'record_purchase', broken)
    assert se.process_purchase(SB, row['id'], 180600, '배송 12/1', ea.revision(row['id'])) is None
    assert ea.get(row['id'])['status'] == ea.DONE and ea.get(row['id'])['amount'] == 190000
    assert _alerts(caplog, '실제 결제 금액 기록 실패')
    pend = json.loads(ea.kv_get(se._purchase_key(row['id'])))
    assert pend['todo'] == ['record'] and pend['paid'] == 180600 and pend['memo'] == '배송 12/1'
    monkeypatch.setattr(ea, 'record_purchase', real)
    assert se.retry_purchase(SB, row['id']) is None
    done = ea.get(row['id'])
    assert done['amount'] == 180600 and ea.extra(done)['requested_amount'] == 190000
    assert ea.extra(done)['purchase_memo'] == '배송 12/1'


def test_retry_handler_registered(se):
    handlers = {}

    class App:
        def action(self, aid):
            return lambda fn: handlers.setdefault(aid, fn) or fn

        def view(self, cid):
            return lambda fn: fn

        def __getattr__(self, name):
            return lambda *a, **k: (lambda fn: fn)
    se.register_eapproval_handlers(App())
    assert ea.A_PURCHASE_RETRY in handlers
