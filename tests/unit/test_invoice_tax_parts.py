# -*- coding: utf-8 -*-
"""계산서 요청 — 공급가액·세액·합계 끝자리 맞춤 (2026-12-04 부장님 결정).

부담자 몫 계산서 요청 창은 'VAT 별도'가 기본이고 발행 금액 = 그 사람 남은 공급가(÷1.1 반올림).
10% 절사만 하면 받을 돈 10,000,000 → 9,090,909 + 909,090 = 9,999,999 로 1원 적게 발행된다.
→ 세액 = 받을 돈 − 공급가액(909,091)으로 맞추고, 요청 창·요청 카드에 공급가액·세액·합계를 같이 보여 준다.
받을 돈을 모르면 총액 2 와 같은 규칙(10% 절사 + 끝자리 1이면 −1, 9면 +1). 금액·이름은 지어낸 값.
"""
import sys

sys.path.insert(0, '.')

import dashboard.blueprints.slack_bot as sb
from dashboard.services import payer_split as ps
from dashboard.services.project_service import _calculate_total2

from test_invoice_prebill_memo_date import _FakeManager, _run   # noqa: E402


def test_invoice_tax_parts_rules():
    assert ps.invoice_tax_parts(9_090_909, 'sep', 10_000_000) == (9_090_909, 909_091, 10_000_000)
    # 받을 돈을 몰라도 총액2 규칙이면 같은 값(9,999,999 끝자리 9 → +1)
    assert ps.invoice_tax_parts(9_090_909, 'sep') == (9_090_909, 909_091, 10_000_000)
    assert ps.invoice_tax_parts(10_000_000, 'incl') == (9_090_909, 909_091, 10_000_000)
    assert ps.invoice_tax_parts('9,090,909', 'sep') == (9_090_909, 909_091, 10_000_000)
    assert ps.invoice_tax_parts(0) == (0, 0, 0)
    # 공급가액이 받을 돈 ÷1.1 과 다르면(직접 고친 금액) 받을 돈에 억지로 맞추지 않음 — 총액2 규칙
    assert ps.invoice_tax_parts(5_000_000, 'sep', 10_000_000) == (5_000_000, 500_000, 5_500_000)
    # 총액2 규칙과 같은 값인지 넓게 확인
    for s in range(1_000_000, 1_000_000 + 30_000, 7):
        assert ps.invoice_tax_parts(s)[2] == int(_calculate_total2(float(s), True))


def test_parts_close_any_payer_gross():
    """어떤 받을 돈이든: 남은 공급가(÷1.1 반올림)로 요청하면 공급가액 + 세액 = 받을 돈."""
    for g in list(range(1_000, 200_000, 13)) + [10_000_000, 6_646_200, 11_046_200, 99_999_999]:
        s = int(round(g / 1.1))
        sup, tax, tot = ps.invoice_tax_parts(s, 'sep', g)
        assert (sup, sup + tax, tot) == (s, g, g)


def _recs(monkeypatch, rec, issued=None):
    import dashboard.services.project_service as svc
    monkeypatch.setattr(svc, 'get_project_records', lambda *a, **k: [rec])
    monkeypatch.setattr(sb, '_project_issued_invoice', lambda code, stage=None: issued)


SPLIT = {'프로젝트 코드': 'G9001-XX', '총액 1': 18_181_818, '총액 2': 20_000_000, '부가세': True,
         '계약금': 0, '중도금': 0, '잔금': 0,
         '계약금 부담자': '본점 · 가나상사 · 10,000,000 · 계산서',
         '잔금 부담자': '지점 · 다라상사 · 10,000,000 · 계산서'}


def test_request_parts_split_payer(monkeypatch):
    _recs(monkeypatch, SPLIT, issued={'total2': 10_000_000, 'issued_gross': 0, 'uncertain': False})
    assert sb._invoice_request_tax_parts('G9001-XX', '계약금', '9090909', 'sep') == (9_090_909, 909_091, 10_000_000)
    line = sb._invoice_tax_line((9_090_909, 909_091, 10_000_000))
    assert '공급가액 9,090,909원 · 세액 909,091원 · 합계 10,000,000원' in line
    assert '홈택스 세액 칸을 909,091원으로' in line            # 10% 절사(909,090)와 다르니 안내
    assert '홈택스' not in sb._invoice_tax_line((2_620_000, 262_000, 2_882_000))


def test_request_parts_after_partial_issue(monkeypatch):
    """이미 4,000,000(VAT 포함) 발행 → 남은 받을 돈 6,000,000 → 공급가 5,454,545 + 세액 545,455."""
    _recs(monkeypatch, SPLIT, issued={'total2': 10_000_000, 'issued_gross': 4_000_000, 'uncertain': False})
    assert sb._invoice_request_tax_parts('G9001-XX', '계약금', '5454545', 'sep') == (5_454_545, 545_455, 6_000_000)


def test_request_parts_none_for_vat_free_and_no_vat(monkeypatch):
    rec = dict(SPLIT, **{'계약금 부담자': '본점 · 가나상사 · 6,000,000 · 현금 · 부가세 없음'})
    _recs(monkeypatch, rec, issued=None)
    assert sb._invoice_request_tax_parts('G9001-XX', '계약금', '6000000', 'sep') is None
    _recs(monkeypatch, dict(SPLIT, **{'총액 2': 18_181_818, '부가세': False,
                                      '계약금 부담자': '-', '잔금 부담자': '-'}), issued=None)
    assert sb._invoice_request_tax_parts('G9001-XX', '잔금', '5000000', 'sep') is None


def test_request_parts_none_when_project_unknown(monkeypatch):
    """공사를 못 찾으면(조회 실패·빈 캐시) 부가세 여부를 모르니 세액 줄 없음 — 부가세 없는 공사에 10%가 붙지 않게."""
    import dashboard.services.project_service as svc

    def boom(*a, **k):
        raise RuntimeError('캐시 없음')
    monkeypatch.setattr(svc, 'get_project_records', boom)
    assert sb._invoice_request_tax_parts('G9001-XX', '잔금', '5000000', 'sep') is None
    assert sb._invoice_request_tax_parts('G9001-XX', '잔금', '5000000', 'sep', with_close=True) == (None, False)
    monkeypatch.setattr(svc, 'get_project_records', lambda *a, **k: [])
    assert sb._invoice_request_tax_parts('G9001-XX', '잔금', '5000000', 'sep') is None


def test_request_parts_counts_replaced_sheet(monkeypatch):
    """수정발행: 대체할 장 금액은 아직 안 끊은 돈으로 되돌려 센다 — 받을 돈 1,000,005 재발행이 1,000,004 로 어긋나지 않게."""
    rec = dict(SPLIT, **{'계약금 부담자': '본점 · 가나상사 · 1,000,005 · 계산서'})
    _recs(monkeypatch, rec, issued={'total2': 1_000_005, 'issued_gross': 1_000_005, 'uncertain': False})
    rep = [{'date': '2026-11-01', 'stage': '계약금', 'amt': '1000005', 'biz': '가나상사'},
           {'date': '2026-11-02', 'stage': '잔금', 'amt': '500000', 'biz': '다라상사'}]   # 다른 사람 장은 빼고 셈
    assert sb._invoice_request_tax_parts('G9001-XX', '계약금', '909095', 'sep', with_close=True, replace=rep) ==         ((909_095, 90_910, 1_000_005), True)
    parts, closes = sb._invoice_request_tax_parts('G9001-XX', '계약금', '909095', 'sep', with_close=True)
    assert parts == (909_095, 90_909, 1_000_004) and closes is False


def test_request_parts_close_flag(monkeypatch):
    """발행 메모에 카드 합계를 쓰는 건 받을 돈과 딱 맞을 때만 — 총액2가 1.1배와 다른 공사는 예전 비율 환산."""
    _recs(monkeypatch, SPLIT, issued={'total2': 10_000_000, 'issued_gross': 0, 'uncertain': False})
    assert sb._invoice_request_tax_parts('G9001-XX', '계약금', '9090909', 'sep', with_close=True) ==         ((9_090_909, 909_091, 10_000_000), True)
    odd = dict(SPLIT, **{'총액 1': 10_000_000, '총액 2': 10_500_000, '계약금 부담자': '-', '잔금 부담자': '-'})
    _recs(monkeypatch, odd, issued=None)
    parts, closes = sb._invoice_request_tax_parts('G9001-XX', '잔금', '10000000', 'sep', with_close=True)
    assert parts == (10_000_000, 1_000_000, 11_000_000) and closes is False


def test_memo_line_uses_card_total(monkeypatch):
    """발행 뒤 계산서_메모 장 금액 = 카드에 적은 합계(gross_hint). 그 사람 계산서 상태는 '발행 완료'."""
    from datetime import datetime
    fm = _FakeManager()
    # 공사 총액 비율이 1.1에서 벗어난 공사(받을 돈 비율로 환산하면 1원 다를 수 있음)를 흉내
    fm.vals.update({'R10': 18_181_819, 'T10': 20_000_001})
    monkeypatch.setenv('GOOGLE_SHEET_ID', 'SID')
    monkeypatch.setenv('GOOGLE_SHEET_NAME', '공사 현황')
    import dashboard.services.lead_service as ls
    monkeypatch.setattr(ls, 'get_sheets_manager', lambda: fm)
    import dashboard.utils.user_database as udb
    monkeypatch.setattr(udb, 'get_audit_repository',
                        lambda: type('A', (), {'log_action': lambda self, **k: None})())
    sb._mark_invoice_issued_in_sheet('R4100-MS', '잔금', invoice_amt='9090909', vat_val='sep',
                                     gross_hint=10_000_000)
    today = f'{datetime.now():%Y-%m-%d}'
    assert fm.notes['Y10'] == f'{today} 잔금 발행 10,000,000원 (9,090,909원 VAT 별도)'
    # 옛 카드(합계 없음)는 예전 그대로
    fm2 = _FakeManager()
    _run(monkeypatch, fm2)
    assert '2,882,000원 (2,620,000원 VAT 별도)' in fm2.notes['Y10']


def test_payer_bill_state_not_short_by_one():
    """부담액 10,000,000 에 장 합계 10,000,000 → 발행 완료(1원 모자란 '일부 발행'으로 안 뜸)."""
    p = ps.parse_payer_cell('본점 · 가나상사 · 10,000,000 · 계산서')
    p = dict(p, received=10_000_000)
    assert ps.payer_bill_state(p, '발행', 10_000_000, True)['state'] == 'issued'
    # 예전처럼 9,999,999 가 적혀도 1원 허용이라 '발행' — 이번 수정은 카드·홈택스 금액을 받을 돈에 맞추는 것
    assert ps.payer_bill_state(p, '발행', 9_999_999, True)['state'] == 'issued'


def test_request_card_shows_supply_tax_total(monkeypatch):
    """요청 카드(발행 담당이 보는 글)에 공급가액·세액·합계 줄 — 실제 슬랙 발송 없음(가짜 클라이언트)."""
    posted = []

    class _C:
        def conversations_join(self, **kw):
            return {}

        def chat_postMessage(self, **kw):
            posted.append(kw)
            return {'ok': False}     # 발송 실패로 끝내 Redis·스레드 처리까지 가지 않음

    class _App:
        client = _C()
    monkeypatch.setenv('SLACK_INVOICE_REQUEST_CHANNEL_ID', 'CINV')
    monkeypatch.setattr(sb, '_invoice_slack_app', _App())
    monkeypatch.setattr(sb, '_partner_status_warn', lambda biz: '')
    _recs(monkeypatch, SPLIT, issued={'total2': 10_000_000, 'issued_gross': 0, 'uncertain': False})
    sb.post_invoice_request('G9001-XX', '가나상사', '어딘가', '9090909', 'sep', 'a@b.example', '', 'XX',
                            stages='계약금', dedup_check=False)
    text = posted[0]['blocks'][0]['text']['text']
    assert '9,090,909원 (VAT 별도)' in text
    assert '공급가액 9,090,909원 · 세액 909,091원 · 합계 10,000,000원' in text
