# -*- coding: utf-8 -*-
"""공사 취소 — 이미 받은 돈을 요청 카드·완료 DM 에 보여 준다 (2026-11-30 R4322-TH 계약금).

예전엔 '매출 0원 반영 요청' 카드와 ✅ 뒤 담당자 DM 에 받은 돈이 없어, 돌려줘야 할 계약금을 아무도 안내받지 못했다.
"""
import pytest

PROJECT = {
    '프로젝트 코드': 'R9999-TH', '사업자명': '-', '거래처명': '온라인', '현장 주소': '인천 미추홀구',
    '총액 1': '8,700,000', '부가세': True, '계약금': 870000.0, '중도금': 0.0, '잔금': '',
}


class _Client:
    def __init__(self, ok=False):
        self.texts = []
        self.ok = ok

    def conversations_join(self, **kw):
        return {'ok': True}

    def conversations_open(self, **kw):
        return {'channel': {'id': 'D_TEST'}}

    def chat_postMessage(self, **kw):
        self.texts.append(kw.get('text', ''))
        return {'ok': self.ok}


@pytest.fixture
def sb(monkeypatch):
    from dashboard.blueprints import slack_bot
    monkeypatch.setenv('SLACK_INVOICE_CHANNEL_ID', 'C_TEST')
    return slack_bot


def test_received_sum(sb):
    assert sb._project_cancel_received(PROJECT) == (870000, '계약금 870,000원')
    both = dict(PROJECT, 잔금='1,130,000')
    assert sb._project_cancel_received(both) == (2000000, '계약금 870,000원 · 잔금 1,130,000원')
    assert sb._project_cancel_received({'계약금': 0, '중도금': 'x'}) == (0, '')
    assert sb._project_cancel_received({}) == (0, '')


def test_request_card_shows_received(sb, monkeypatch):
    c = _Client()
    monkeypatch.setattr(sb, '_project_client', lambda: c)
    sb._send_cancel_money_request_card(PROJECT, '고객 취소', 'TH', 'U_TEST')
    assert '💳 이미 받은 돈 : 계약금 870,000원' in c.texts[0]


def test_request_card_no_line_when_nothing_received(sb, monkeypatch):
    c = _Client()
    monkeypatch.setattr(sb, '_project_client', lambda: c)
    sb._send_cancel_money_request_card(dict(PROJECT, 계약금=0), '고객 취소', 'TH', 'U_TEST')
    assert '이미 받은 돈' not in c.texts[0]


def test_done_dm_refund_line(sb, monkeypatch):
    c = _Client(ok=True)
    monkeypatch.setattr(sb, '_dm_client', lambda: c)
    sb._dm_project_cancel_done('U_TH', 'R9999-TH', {'reason': '고객 취소'}, 'SB', project=PROJECT)
    assert '이미 받은 돈 : 계약금 870,000원' in c.texts[0]
    assert '자금집행 결재로 반환' in c.texts[0]


def test_done_dm_without_project_unchanged(sb, monkeypatch):
    c = _Client(ok=True)
    monkeypatch.setattr(sb, '_dm_client', lambda: c)
    sb._dm_project_cancel_done('U_TH', 'R9999-TH', {'reason': '고객 취소'}, 'SB')
    assert '매출(총액)이 0원으로 처리' in c.texts[0]
    assert '이미 받은 돈' not in c.texts[0]
