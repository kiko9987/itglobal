"""전자결재 나머지 양식 (2026-11-01) — 양식 = 입력 칸 + 결재선 정의, 창·읽기·검사·카드는 공용.

플렉스 1년치(1,311건) 기준으로 남은 양식:
  업무요청형(① 경영지원 처리 완료 한 단계): 계약서 작성 요청 · 보증보험 신청 · 카드결제 요청 ·
                                          법인서류 요청 · 법인카드 지출결의서(월별)
  지출형(① 승인 → ② 이체 완료):           개인경비 청구
자금집행·비품 신청은 따로 만든 창(e_approval.new_request_view / supply_request_view)을 쓴다.

칸 값은 approvals.extra['f'] 에 {칸 key: 값}. 금액 칸은 amount, 현장은 project_code 열에도 넣는다.
설계: docs/e_approval_design.md 4-2·4-4~4-9
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date, timedelta
from typing import Dict, List, Optional, Tuple

FORM_CONTRACT, FORM_INSURANCE, FORM_CARDPAY = 'contract', 'insurance', 'cardpay'
FORM_CORPDOCS, FORM_CARDEXP, FORM_EXPENSE = 'corpdocs', 'cardexp', 'expense'

A_FORM_PROJECT = 'eap_fproject'   # 양식 창 현장 external_select (고르면 공사현황 값으로 채움)
CB_FORM = 'eap_form_submit'

CARD_COMPANIES = ['국민', '신한', '삼성', '현대', '롯데', '하나', '우리', '비씨', '농협', '씨티', '기타']
INSTALLMENTS = ['일시불'] + [f'{n}개월' for n in range(2, 13)]   # 카드사 앱처럼(1개월 할부는 없음)
GUARANTEE_TYPES = ['입찰보증', '계약보증', '선금보증', '하자보증', '지급보증', '공사이행보증']
# 계약서에 적어 두는 보증(11-01) — 보증보험 신청 종류와 같은 이름이라 그대로 맞춰 본다
CONTRACT_GUARANTEES = ['계약보증', '선금보증', '하자보증']
PERSONAL_CUSTOMER = '개인 고객 (사업자 없음)'
PRE_LICENSE = '사업자등록증 발급 전'   # 새로 여는 가게 등 — 등록증은 세금계산서 요청 때 받는다(12-01 부장님)
GRN_OPTIONS = ['G (글로벌)', 'R (글로벌그룹)', 'N (사업자 없음)']

# 은행 — 직접 쓰면 '국민/국민은행/KB국민', '신한은핸' 처럼 29가지로 갈려(11-05 장부 확인) 고르기로.
# 농협은 NH농협은행·지역농협을 매니저가 구분하기 어려워 하나로 두고 경영지원이 계좌번호로 판단(플렉스 때와 같음).
BANKS = ['KB국민은행', '신한은행', '우리은행', '하나은행', 'IBK기업은행', '농협', '카카오뱅크', '토스뱅크',
         '케이뱅크', '새마을금고', '신협', '수협', '우체국', 'SC제일은행', '한국씨티은행', 'iM뱅크(대구)',
         '부산은행', '경남은행', '광주은행', '전북은행', '제주은행', 'KDB산업은행', '기타']
BANK_HINT = '목록에 없으면 「기타」를 고르고 은행 이름을 비고·사유 칸에 적어 주세요.'
_BANK_KEYS = [('국민', 'KB국민은행'), ('신한', '신한은행'), ('우리', '우리은행'), ('하나', '하나은행'),
              ('기업', 'IBK기업은행'), ('ibk', 'IBK기업은행'), ('농협', '농협'), ('축협', '농협'), ('nh', '농협'),
              ('카카오', '카카오뱅크'), ('토스', '토스뱅크'), ('케이뱅크', '케이뱅크'), ('k뱅크', '케이뱅크'),
              ('새마을', '새마을금고'), ('신협', '신협'), ('수협', '수협'), ('우체국', '우체국'),
              ('제일', 'SC제일은행'), ('스탠다드', 'SC제일은행'), ('sc', 'SC제일은행'), ('씨티', '한국씨티은행'),
              ('citi', '한국씨티은행'), ('대구', 'iM뱅크(대구)'), ('im뱅크', 'iM뱅크(대구)'), ('부산', '부산은행'),
              ('경남', '경남은행'), ('광주', '광주은행'), ('전북', '전북은행'), ('제주', '제주은행'),
              ('산업', 'KDB산업은행'), ('kdb', 'KDB산업은행')]


def normalize_bank(name: str) -> str:
    """예전에 직접 쓴 은행 이름 → BANKS 값. 둘 이상에 걸리거나(예: '신한은행(농협)') 모르면 ''(다시 고르게)."""
    s = re.sub(r'\s+', '', str(name or '')).lower()
    if not s:
        return ''
    if name in BANKS:
        return name
    hits = {bank for key, bank in _BANK_KEYS if key in s}
    return hits.pop() if len(hits) == 1 else ''
GUARANTEE_KEYS = {'계약보증': 'g_contract', '선금보증': 'g_advance', '하자보증': 'g_defect'}
CORP_DOC_TYPES = ['인감증명서', '사용인감계', '법인등기사항전부증명서', '주주명부', '재무제표', '부가가치세증명원',
                  '국세완납증명서', '지방세완납증명서', '4대보험완납증명서', '4대보험가입자명부', '산업재해율확인서',
                  '중소기업확인서', '신용평가보고서', '고용보험완납증명서', '건설업등록증', '면허수첩', '기타']


@dataclass
class F:
    """입력 칸. kind: text·multiline·money·number·date·select·multiselect·project·check.
    check = 체크 상자(하나만 고르는 것 — 다시 누르면 풀림). 값은 고른 글자 하나, 안 고르면 '', 둘 이상이면 목록(검사에서 막음)."""
    key: str
    label: str
    kind: str = 'text'
    required: bool = True
    options: List[str] = field(default_factory=list)
    placeholder: str = ''
    hint: str = ''
    auto: str = ''          # 현장을 고르면 채울 공사현황 칸(또는 특수값)
    card: bool = True       # 카드에 보일지
    show_if: Optional[Tuple[str, str]] = None   # (칸 key, 값) — 그 칸에서 값을 골랐을 때만 보이는 칸
    dispatch: bool = False  # 고르면 창을 다시 그림(show_if 칸 펼치기)
    section: str = ''       # 이 칸 앞에 구분선 + 묶음 제목(칸이 많은 양식, 11-05). '-' 면 구분선만
    zero_ok: bool = False   # 금액 칸에 0 허용(카드결제 수수료 — 회사·고객 부담이면 0)


@dataclass
class Form:
    key: str
    label: str
    emoji: str
    kind: str               # 'task'(업무요청형) / 'spend'(지출형)
    fields: List[F]
    amount_key: str = ''    # 금액 열에 넣을 칸
    menu: bool = True
    project_card: bool = False   # 공사확정 카드 [📋 결재 요청]에 보일지
    note: str = ''          # 창 맨 위 안내
    note_fixed: Optional[str] = None   # 현장이 고정돼 열릴 때(공사 카드) 안내 — None 이면 note 그대로


FORMS: Dict[str, Form] = {}


def _add(form: Form) -> None:
    FORMS[form.key] = form


_add(Form(FORM_CONTRACT, '계약서 작성 요청', '📑', 'task', project_card=True, amount_key='total',
          # 사업자등록증 확인은 현장이 정해지면 상태(공사 폴더·같은 사업자·거래처 탭)로 따로 보여 준다(extra_note)
          note='프로젝트를 고르면 총액·인수자·연락처가 공사현황 값으로 채워지고, 사업자등록증 확인 결과가 보여요.',
          note_fixed='',
          fields=[
              # 칸이 많아 묶음마다 구분선·제목(11-05). 총 금액을 대금 묶음 맨 위로 — 총액 → 나눠 받는 금액 순
              F('project', '프로젝트', 'project'),
              # 사업자 정보 없는 공사는 계약서 요청을 막고, 이걸 고른 것만 통과(12-01 SB 제보·부장님)
              #   개인 고객 = 사업자명이 빈 공사만 / 발급 전 = 사업자명이 비었거나 등록증이 아직 없는 공사
              F('personal', '고객 구분', 'check', required=False, options=[PERSONAL_CUSTOMER, PRE_LICENSE],
                hint='사업자등록증이 없을 때만 하나 골라 주세요. 개인 고객은 계약서에 이름·주소·연락처·주민번호가 필요해요.'),
              F('total', '총 금액 (VAT 포함, 원)', 'money', auto='총액 2', section='💰 대금'),
              F('deposit', '계약금 (VAT 포함, 원)', 'money', required=False),
              F('deposit_date', '계약금 입금 일자', 'date', required=False),
              F('mid', '중도금 (VAT 포함, 원)', 'money', required=False),
              F('mid_date', '중도금 입금 일자', 'date', required=False),
              F('balance', '잔금 (VAT 포함, 원)', 'money', required=False),
              F('balance_date', '잔금 입금 일자', 'date', required=False),
              F('receiver', '인수자명', auto='발주처 담당자', section='📦 인수·납기'),
              F('receiver_phone', '인수자 연락처', auto='발주처 연락처'),
              F('delivery', '납기 및 제품인도 기간', 'date'),   # 필수(11-16 SB 요청 — 계약서에 꼭 들어간다)
              F('send', '계약서 발송 방법', 'select', options=['이메일', '카카오톡', '대면'], section='✉️ 계약서 발송'),
              F('contact', '이메일 또는 전화번호', auto='발주처 이메일'),
              F('guarantees', '보증 종류', 'multiselect', required=False, options=CONTRACT_GUARANTEES, dispatch=True,
                card=False, section='🛡️ 보증 조건 (계약서 기재)',
                hint='계약서에 적힌 보증만 나중에 보증보험을 신청할 수 있어요. 고르면 보증금율·기간 칸이 생겨요.'),
              *[f for g, k in GUARANTEE_KEYS.items() for f in (
                  F(f'{k}_rate', f'{g} 보증금율 (%)', 'number', placeholder='예: 10', show_if=('guarantees', g), card=False),
                  F(f'{k}_years', f'{g} 기간 (년)', 'number', placeholder='예: 2', show_if=('guarantees', g), card=False))],
              F('memo', '비고 (특이사항)', 'multiline', required=False, section='-'),
          ]))

_add(Form(FORM_INSURANCE, '보증보험 신청', '🛡️', 'task', project_card=True, amount_key='total',
          fields=[
              F('kind', '보증 종류', 'select', options=GUARANTEE_TYPES, dispatch=True),   # 고르면 계약서 조건 채움
              F('project', '프로젝트', 'project'),
              F('total', '총 금액 (VAT 포함, 원)', 'money', auto='총액 2'),
              F('rate', '보증금율 (%)', 'number', placeholder='예: 10', auto='@contract'),   # 계약서 보증 조건(11-05)
              F('start', '보증 시작일', 'date'),
              F('years', '보증 기간 (년)', 'number', placeholder='예: 2', auto='@contract'),
              F('send', '전달 방법', 'select', options=['이메일', '담당자 직접 전달']),
              F('email', '이메일 주소', required=False, auto='발주처 이메일', hint='전달 방법이 이메일일 때'),
              F('memo', '비고 (특이사항)', 'multiline', required=False),
          ]))

_add(Form(FORM_CARDPAY, '카드결제 요청', '💳', 'task', project_card=True, amount_key='total',
          # 수수료는 3% 고정이 아니다 — 플렉스 36건에 0%·1.5%·3%(회사·고객 부담 협의). 직접 넣고 합계 검수(11-05)
          note='고객 카드로 공사 대금을 결제하는 요청이에요. 수수료는 보통 원 매출의 3%예요.',
          fields=[
              F('project', '프로젝트', 'project'),
              F('card_co', '카드사', 'select', options=CARD_COMPANIES),
              # 카드번호는 가리지 않는다(10-30 사용자 결정: 사내 전용). 플렉스 때 CVC·비밀번호를 지워 달라던 일이 있어 안내만(11-06)
              F('card_no', '카드번호', placeholder='예: 1234-5678-9012-3456', hint='CVC·비밀번호는 적지 마세요.'),
              F('expiry', '유효기간 (MM/YY)', placeholder='예: 08/29'),
              F('sales', '원 매출 (VAT 포함, 원)', 'money'),
              F('fee', '수수료 (VAT 포함, 원)', 'money', zero_ok=True, placeholder='예: 30000',
                hint='보통 원 매출의 3%. 회사·고객이 부담해 없으면 0'),
              F('total', '결제 요청 금액 (VAT 포함, 원)', 'money', hint='원 매출 + 수수료'),
              F('installment', '할부', 'select', options=INSTALLMENTS),
              F('memo', '비고 (특이사항)', 'multiline', required=False),
          ]))

_add(Form(FORM_CORPDOCS, '법인서류 요청', '🏢', 'task',
          fields=[
              F('grn', '사업자 구분', 'select', options=GRN_OPTIONS),
              F('project', '프로젝트', 'project', required=False),
              F('docs', '서류 종류', 'multiselect', options=CORP_DOC_TYPES),
              F('year', '발행 연도', 'select', required=False, options=[]),   # 열 때 올해부터 채움
              F('other', '기타 선택 시 서류 이름', required=False),
              F('reason', '사유', placeholder='예: 입찰 제출용'),   # 한 줄(11-05)
              F('cert_memo', '증명서 기재 내용', 'multiline', required=False),
              # 플렉스 17건 중 마감일 적은 건 2건·주소 없는 건 4건(직접 받음) — 마감일 선택, 직접 수령 추가(11-06 검수)
              F('due', '제출 마감일', 'date', required=False),
              F('receive', '수령 방법', 'select', options=['이메일', '등기', '직접 수령']),
              F('dest', '이메일 또는 등기 주소', required=False, hint='이메일·등기일 때만'),
          ]))

_add(Form(FORM_CARDEXP, '법인카드 지출결의서', '🧾', 'task',
          note='지난달 법인카드 사용분이에요. 영수증은 맨 아래 「첨부 파일」에 올려 주세요.',
          fields=[
              F('card_no', '카드번호', auto='@card', placeholder='예: 4518-****-****-1234'),
              F('start', '사용 시작일', 'date', auto='@prev_month_start'),
              F('end', '사용 종료일', 'date', auto='@prev_month_end'),
              F('memo', '비고 (특이사항)', 'multiline', required=False),
          ]))

_add(Form(FORM_EXPENSE, '개인경비 청구', '🙋‍♂️', 'spend', amount_key='amount',   # 캔버스 '본인 방문' 아이콘과 같게(11-05)
          note='본인 돈으로 먼저 쓴 비용을 돌려받는 요청이에요. 계좌는 카드에 보이지 않고 경영지원에게만 보여요.',
          fields=[
              F('use_date', '사용일자', 'date'),
              F('project', '프로젝트', 'project'),
              # 사업자 구분은 넣지 않는다 — 경영지원이 처리할 때 판단(플렉스도 없었음, 11-05)
              F('cost', '원가 분류', 'select', options=[]),   # COST_CATEGORIES 로 채움
              F('amount', '청구 금액 (원)', 'money'),
              F('bank', '은행', 'select', options=BANKS, auto='@my_bank', card=False, hint=BANK_HINT),
              F('account', '계좌번호', auto='@my_account', card=False, hint='계좌번호는 숫자와 하이픈으로'),
              F('reason', '사유', placeholder='예: 현장 주차비'),   # 한 줄·맨 아래(11-05 경영지원 의견)
          ]))


# 폐기물 처리(11-09 SB) — 철거한 실외기·배관 등을 고철로 넘기고 받은 돈(잡수익). #영업_관리에 '고철잡수익 /
# 코드 / 265KG * 1,200원 = 318,000원' 처럼 글로 올리던 것. 경영지원이 잡수익으로 넣고 [처리 완료].
FORM_WASTE = 'waste'
_add(Form(FORM_WASTE, '폐기물 처리', '♻️', 'task', project_card=True, amount_key='amount',
          note='철거한 실외기·배관 등을 고철로 넘기고 받은 돈을 알려 주세요. 경영지원이 잡수익으로 넣어요.',
          fields=[
              F('project', '프로젝트', 'project'),
              F('date', '처리 일자', 'date', auto='@today'),
              F('items', '품목·수량', 'multiline', required=False,
                placeholder='예: 실외기 410kg (2대), 실내기 204kg (12대)'),
              F('weight', '무게 (kg)', 'number', placeholder='예: 265', card=False),
              F('unit', '단가 (원/kg)', 'money', required=False, placeholder='예: 1200', card=False,
                hint='kg당 값 없이 한 번에 받았으면 비워 두세요.'),
              F('amount', '받은 금액 (원)', 'money', placeholder='예: 318000', card=False),   # 카드 둘째 줄에 있음
              F('receive', '받은 방법', 'select', options=['통장 입금', '현금 수령']),
              F('buyer', '고철상', required=False, placeholder='예: ○○자원'),
              F('memo', '비고 (특이사항)', 'multiline', required=False),
          ]))


TASK_FORMS = tuple(k for k, f in FORMS.items() if f.kind == 'task')
SPEND_FORMS = tuple(k for k, f in FORMS.items() if f.kind == 'spend')


def get(form_key: str) -> Optional[Form]:
    return FORMS.get(form_key)


def menu_options() -> List[dict]:
    return [{'text': {'type': 'plain_text', 'text': f'{f.emoji} {f.label}', 'emoji': True}, 'value': f.key}
            for f in FORMS.values() if f.menu]


def project_card_options() -> List[dict]:
    return [{'text': {'type': 'plain_text', 'text': f'{f.emoji} {f.label}', 'emoji': True}, 'value': f.key}
            for f in FORMS.values() if f.project_card]


# ── 자동 채움 ─────────────────────────────────────────────────────────
def prev_month(today: Optional[date] = None) -> Tuple[date, date]:
    t = today or date.today()
    end = t.replace(day=1) - timedelta(days=1)
    return end.replace(day=1), end


def _num_str(v) -> str:
    s = str(v or '').strip()
    if s in ('', '-', 'None', 'nan'):
        return ''
    try:
        n = int(float(s.replace(',', '')))
        return str(n) if n else ''
    except ValueError:
        return s


def prefill(form: Form, rec: Optional[dict], memory: Optional[dict] = None,
            today: Optional[date] = None) -> Dict[str, str]:
    """auto 칸 값 — rec=공사현황 레코드, memory={'card','bank','account'}(본인 기억)."""
    mem = memory or {}
    start, end = prev_month(today)
    out = {}
    for f in form.fields:
        if not f.auto:
            continue
        if f.auto == '@prev_month_start':
            out[f.key] = start.isoformat()
        elif f.auto == '@prev_month_end':
            out[f.key] = end.isoformat()
        elif f.auto == '@today':
            out[f.key] = (today or date.today()).isoformat()
        elif f.auto == '@card':
            out[f.key] = mem.get('card', '')
        elif f.auto == '@my_bank':
            out[f.key] = normalize_bank(mem.get('bank', ''))   # 예전 직접 입력값 → 고르기 항목
        elif f.auto == '@my_account':
            out[f.key] = mem.get('account', '')
        elif rec:
            v = rec.get(f.auto)
            out[f.key] = _num_str(v) if f.kind == 'money' else ('' if str(v or '').strip() in ('-', 'None') else str(v).strip())
    return {k: v for k, v in out.items() if v}


# ── 창 ────────────────────────────────────────────────────────────────
def _plain(t: str) -> dict:
    return {'type': 'plain_text', 'text': t, 'emoji': True}


def _opt(v: str) -> dict:
    return {'text': _plain(v[:75]), 'value': v[:150]}


def _field_options(form: Form, f: F, today: Optional[date] = None) -> List[str]:
    if f.key == 'year' and form.key == FORM_CORPDOCS:
        y = (today or date.today()).year
        return [f'{x}년' for x in range(y, 2018, -1)]
    if f.key == 'cost' and form.key == FORM_EXPENSE:
        from dashboard.services.purchase_invoice_assign import COST_CATEGORIES
        return [label for _v, label in COST_CATEGORIES]
    return f.options


def _element(form: Form, f: F, value: str, today: Optional[date] = None) -> dict:
    aid = f.key
    if f.kind == 'project':
        el = {'type': 'external_select', 'action_id': A_FORM_PROJECT, 'min_query_length': 0,
              'placeholder': _plain('코드·상호·주소로 검색 (누르면 내 담당 프로젝트가 최근 순으로 나와요)')}
        if value:
            el['initial_option'] = {'text': _plain(value[:75]), 'value': value}
        return el
    if f.kind == 'date':
        el = {'type': 'datepicker', 'action_id': aid}
        if value:
            el['initial_date'] = value
        return el
    if f.kind == 'check':   # 고르기 칸은 한 번 고르면 못 비워서 체크 상자로(잘못 눌러도 다시 누르면 풀림)
        opts = [_opt(o) for o in f.options]
        el = {'type': 'checkboxes', 'action_id': aid, 'options': opts}
        vals = value if isinstance(value, list) else ([value] if value else [])
        picked = [o for o in opts if o['value'] in vals]
        if picked:
            el['initial_options'] = picked
        return el
    if f.kind in ('select', 'multiselect'):
        opts = [_opt(o) for o in _field_options(form, f, today)]
        el = {'type': 'static_select' if f.kind == 'select' else 'multi_static_select',
              'action_id': aid, 'options': opts, 'placeholder': _plain(f.label)}
        vals = value if isinstance(value, list) else ([value] if value else [])
        picked = [o for o in opts if o['value'] in vals]
        if picked:
            if f.kind == 'select':
                el['initial_option'] = picked[0]
            else:
                el['initial_options'] = picked
        return el
    el = {'type': 'plain_text_input', 'action_id': aid, 'multiline': f.kind == 'multiline',
          'max_length': 1000 if f.kind == 'multiline' else 300}   # 길면 카드가 잘려 결재 줄이 안 보였다(11-06 검수)
    if f.placeholder:
        el['placeholder'] = _plain(f.placeholder)
    if value:
        el['initial_value'] = str(value)[:el['max_length']]   # 한도보다 길면 슬랙이 창을 거부한다
    return el


ATTACH_BLOCK = 'attach'
_ATTACH_HINTS = {
    FORM_CONTRACT: '견적서·도면 등',
    FORM_INSURANCE: '계약서 사본 등',
    FORM_CORPDOCS: '제출처 양식 등',
    FORM_CARDEXP: '영수증',
    FORM_EXPENSE: '영수증',
    'waste': '계량표·고철 사진 등',
}


def attach_block(what: str = '세금계산서·견적서·영수증 등') -> dict:
    """「첨부 파일」 칸(11-05) — 플렉스처럼 창에서 바로 올리고, 제출하면 결재 카드 스레드에 붙는다."""
    return {'type': 'input', 'block_id': ATTACH_BLOCK, 'optional': True, 'label': _plain('첨부 파일'),
            'element': {'type': 'file_input', 'action_id': ATTACH_BLOCK, 'max_files': 10},
            'hint': _plain(f'{what}. 올리면 결재 카드 스레드에 붙어요.')}


def read_attachments(view: dict) -> List[dict]:
    """창에서 올린 파일 [{id, name, url}] — 카드 스레드로 옮겨 올릴 때 쓴다."""
    el = (((view.get('state') or {}).get('values') or {}).get(ATTACH_BLOCK) or {}).get(ATTACH_BLOCK) or {}
    return [{'id': f.get('id', ''), 'name': f.get('name') or f.get('title') or 'file',
             'url': f.get('url_private_download') or f.get('url_private') or ''}
            for f in (el.get('files') or []) if f.get('id')]


FOLDER_DOCS_BLOCK = 'folder_docs'
FOLDER_DOC_FORMS = (FORM_CONTRACT, FORM_INSURANCE, FORM_CARDPAY)   # 공사 폴더 서류를 불러오는 양식(11-05)
LICENSE_DOC = 'lic'                                                # 사업자등록증 고르기 값(제출 때 링크를 찾는다)


def folder_docs_block(docs: List[dict]) -> Optional[dict]:
    """「공사 폴더 서류」 — 견적서 및 계약서 폴더의 파일을 골라 카드 스레드에 링크로 붙인다(11-05).
    docs: [{id, name, note, checked}] (최대 10, 슬랙 고르기 한도)."""
    if not docs:
        return None
    opts = [{'text': _plain(d['name'][:75]), 'value': d['id'][:150],
             **({'description': _plain(d['note'][:75])} if d.get('note') else {})} for d in docs[:10]]
    el = {'type': 'checkboxes', 'action_id': FOLDER_DOCS_BLOCK, 'options': opts}
    init = [o for o, d in zip(opts, docs) if d.get('checked')]
    if init:
        el['initial_options'] = init
    return {'type': 'input', 'block_id': FOLDER_DOCS_BLOCK, 'optional': True, 'label': _plain('공사 폴더 서류'),
            'element': el, 'hint': _plain('고른 파일이 결재 카드 스레드에 그대로 붙어요. 공사 폴더 링크도 같이 붙어요.'
                                          + (' 확정·최종 견적서와 사업자등록증은 미리 골라 두었어요.' if init else ''))}


def carry_folder_docs(view: dict) -> Optional[dict]:
    """창을 다시 그릴 때(보증 종류·보증 고르기) 서류 칸을 지금 고른 그대로 옮긴다."""
    blk = next((b for b in view.get('blocks') or [] if b.get('block_id') == FOLDER_DOCS_BLOCK), None)
    if not blk:
        return None
    blk = json.loads(json.dumps(blk))
    st = (((view.get('state') or {}).get('values') or {}).get(FOLDER_DOCS_BLOCK) or {}).get(FOLDER_DOCS_BLOCK)
    if st is not None:
        picked = {o.get('value') for o in st.get('selected_options') or []}
        sel = [o for o in blk['element']['options'] if o['value'] in picked]
        blk['element'].pop('initial_options', None)
        if sel:
            blk['element']['initial_options'] = sel
    return blk


def read_folder_docs(view: dict) -> List[dict]:
    """고른 공사 폴더 서류 [{id, name}]."""
    el = (((view.get('state') or {}).get('values') or {}).get(FOLDER_DOCS_BLOCK) or {}).get(FOLDER_DOCS_BLOCK) or {}
    return [{'id': o.get('value', ''), 'name': ((o.get('text') or {}).get('text') or '')}
            for o in el.get('selected_options') or []]


def edit_texts(meta: dict, title: str, submit: str) -> Tuple[str, str]:
    """수정 모드면 (제목 '… 수정', 버튼 '다시 올리기')."""
    if meta.get('edit'):
        return (title[:21] + ' 수정')[:24], '다시 올리기'
    return title[:24], submit


def form_view(form_key: str, meta: dict, values: Optional[dict] = None, project_label: str = '',
              today: Optional[date] = None) -> dict:
    """양식 창. meta: {'form', 'project'(고정이면), 'pv'(채운 횟수 — 바뀌면 칸 block_id 를 바꿔 새 값이 보이게)}."""
    form = FORMS[form_key]
    values = values or {}
    pv = int(meta.get('pv') or 0)
    sfx = f'_{pv}' if pv else ''
    blocks: List[dict] = []
    note = form.note_fixed if (meta.get('project') and form.note_fixed is not None) else form.note
    if note:
        blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': note}]})
    if meta.get('extra_note'):   # 보증보험: 이 현장 계약서에 적힌 보증 안내
        blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': meta['extra_note']}]})
    for f in form.fields:
        if not is_shown(f, values):
            continue
        if f.section:   # 위 칸에 붙어 보여 빈 줄 하나 띄우고 구분선(카드 여백과 같은 '⠀' 빈 글자)
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': '⠀'}]})
            blocks.append({'type': 'divider'})
            if f.section != '-':
                blocks.append({'type': 'section', 'text': {'type': 'mrkdwn', 'text': f'*{f.section}*'}})
        if f.kind == 'project' and meta.get('project'):
            blocks.append({'type': 'section', 'text': {'type': 'mrkdwn',
                                                       'text': f'*프로젝트* {project_label or meta["project"]}'}})
            continue
        v = values.get(f.key, '')
        b = {'type': 'input', 'block_id': f.key + (sfx if f.auto and f.kind != 'project' else ''),
             'optional': not f.required, 'label': _plain(f.label), 'element': _element(form, f, v, today)}
        if f.dispatch:
            b['dispatch_action'] = True
        if f.kind == 'project':
            b['dispatch_action'] = True
            if v and values.get('_project_label'):
                b['element']['initial_option'] = {'text': _plain(values['_project_label'][:75]), 'value': v}
        if f.hint:
            b['hint'] = _plain(f.hint)
        blocks.append(b)
    docs_blk = values.get('_docs_block') or folder_docs_block(values.get('_docs') or [])
    if docs_blk:
        blocks.append(docs_blk)
    blocks.append(attach_block(_ATTACH_HINTS.get(form_key, '견적서·관련 서류 등')))
    title, submit = edit_texts(meta, form.label, '요청')
    return {
        'type': 'modal', 'callback_id': CB_FORM,
        'title': _plain(title),
        'submit': _plain(submit), 'close': _plain('취소'), 'notify_on_close': True,
        # 한글을 \uXXXX(6글자)로 바꾸지 않게 — 사업자등록증·계약서 안내(extra_note)가 길면 3,000자 한도를 넘겨 창이 안 열렸다(11-06 검수)
        'private_metadata': json.dumps({**meta, 'form': form_key}, ensure_ascii=False),
        'blocks': blocks,
    }


def is_shown(f: F, vals: Dict) -> bool:
    if not f.show_if:
        return True
    key, want = f.show_if
    got = vals.get(key) or []
    return want in (got if isinstance(got, list) else [got])


def guarantee_summary(vals: Dict) -> str:
    """'하자보증 3% · 2년, 계약보증 10% · 1년' — 계약서에 적을 보증."""
    out = []
    for g in vals.get('guarantees') or []:
        k = GUARANTEE_KEYS.get(g)
        if not k:
            continue
        rate, years = str(vals.get(f'{k}_rate') or '').strip(), str(vals.get(f'{k}_years') or '').strip()
        out.append(g + (f' {rate}%' if rate else '') + (f' · {years}년' if years else ''))
    return ', '.join(out)


def _state_value(values: dict, f: F):
    from dashboard.services.e_approval import field_block_id
    bid = field_block_id(values, f.key)
    st = values.get(bid) or {}
    if f.kind == 'project':
        el = st.get(A_FORM_PROJECT) or {}
        return ((el.get('selected_option') or {}).get('value') or '').strip()
    el = st.get(f.key) or {}
    if f.kind == 'date':
        return el.get('selected_date') or ''
    if f.kind == 'select':
        return (el.get('selected_option') or {}).get('value') or ''
    if f.kind == 'multiselect':
        return [o.get('value') for o in (el.get('selected_options') or [])]
    if f.kind == 'check':
        got = [o.get('value') for o in (el.get('selected_options') or [])]
        return got[0] if len(got) == 1 else (got or '')
    return (el.get('value') or '').strip()


def read_form(view: dict) -> Tuple[str, Dict]:
    """(form_key, {칸: 값}) — 고정 현장은 meta 에서."""
    meta = json.loads(view.get('private_metadata') or '{}')
    form = FORMS[meta['form']]
    values = view['state']['values']
    out = {f.key: _state_value(values, f) for f in form.fields}
    if meta.get('project'):
        out['project'] = meta['project']
    return form.key, out


def _parse_int(s) -> int:
    d = re.sub(r'[^\d]', '', str(s or ''))
    return int(d) if d else 0


def validate(form_key: str, vals: Dict) -> Dict[str, str]:
    """{칸 key: 문구} — 슬랙 block_id 로 바꾸는 건 호출부(field_block_id)."""
    form = FORMS[form_key]
    errs = {}
    for f in form.fields:
        if not is_shown(f, vals):
            continue
        v = vals.get(f.key)
        if (f.required or f.show_if) and (not v or (isinstance(v, list) and not v)):
            errs[f.key] = f'{f.label}을(를) 넣어 주세요.' if f.kind not in ('select', 'multiselect', 'project', 'date') \
                else f'{f.label}을(를) 골라 주세요.'
            continue
        if f.kind == 'check' and isinstance(v, list):
            errs[f.key] = '하나만 골라 주세요.'
            continue
        if v and f.kind == 'money' and _parse_int(v) <= 0 \
                and not (f.zero_ok and re.fullmatch(r'[\s0,]+', str(v))):
            errs[f.key] = '금액을 숫자로 넣어 주세요.'
        elif v and f.kind == 'money' and re.search(r'[^\d,\s원]', str(v)):   # '35만원' → 35원 막기(11-06 검수)
            errs[f.key] = '숫자로만 넣어 주세요. 예: 350000 (「35만」처럼 쓰면 35원이 돼요)'
        if v and f.kind == 'number' and not re.fullmatch(r'\d+(\.\d+)?', str(v).replace(',', '').strip()):
            errs[f.key] = '숫자로 넣어 주세요.'
    # 합계 검수(11-05, 경영지원 의견) — 플렉스 계약서 156건 중 4건이 나눠 받는 금액 합 ≠ 총액이었다
    if form_key == FORM_CONTRACT and 'total' not in errs:
        parts = sum(_parse_int(vals.get(k)) for k in ('deposit', 'mid', 'balance'))
        if parts and parts != _parse_int(vals.get('total')):
            errs['total'] = f'계약금+중도금+잔금 합계({parts:,}원)와 총 금액이 달라요.'
    if form_key == FORM_CARDPAY and not {'sales', 'fee', 'total'} & set(errs):
        want = _parse_int(vals.get('sales')) + _parse_int(vals.get('fee'))
        if want != _parse_int(vals.get('total')):
            errs['total'] = f'원 매출+수수료({want:,}원)와 결제 요청 금액이 달라요.'
    if form_key == FORM_CARDPAY:
        if vals.get('card_no') and len(re.sub(r'\D', '', vals['card_no'])) < 14:
            errs['card_no'] = '카드번호를 숫자로 넣어 주세요.'
        if vals.get('expiry') and not re.fullmatch(r'\s*(0[1-9]|1[0-2])\s*/\s*\d{2}\s*', vals['expiry']):
            errs['expiry'] = 'MM/YY 로 넣어 주세요. 예: 08/29'
    if form_key == FORM_EXPENSE and vals.get('account') and len(re.sub(r'\D', '', vals['account'])) < 8:
        errs['account'] = '계좌번호를 숫자로 넣어 주세요.'
    if form_key == FORM_EXPENSE and vals.get('cost') and 'project' not in errs:   # 공통비 분류는 공통비 현장에만(11-06)
        from dashboard.services.purchase_invoice_assign import COST_CATEGORIES, cost_project_error
        e = cost_project_error({lb: v for v, lb in COST_CATEGORIES}.get(vals['cost'], vals['cost']), vals.get('project') or '')
        if e:
            errs['cost'] = e
    if form_key == FORM_WASTE and vals.get('unit') and not {'weight', 'unit', 'amount'} & set(errs):
        want = round(float(str(vals.get('weight')).replace(',', '')) * _parse_int(vals.get('unit')))
        if abs(want - _parse_int(vals.get('amount'))) > 1:
            errs['amount'] = f'무게×단가({want:,}원)와 받은 금액이 달라요.'
    if form_key == FORM_INSURANCE and vals.get('send') == '이메일' and not vals.get('email'):
        errs['email'] = '이메일로 받으려면 주소를 넣어 주세요.'
    if form_key == FORM_CORPDOCS and '기타' in (vals.get('docs') or []) and not vals.get('other'):
        errs['other'] = '기타를 골랐으면 서류 이름을 적어 주세요.'
    if form_key == FORM_CORPDOCS and vals.get('receive') in ('이메일', '등기') and not vals.get('dest'):
        errs['dest'] = f"{vals['receive']}로 받으려면 {'이메일 주소' if vals['receive'] == '이메일' else '주소'}를 넣어 주세요."
    return errs


def amount_of(form_key: str, vals: Dict) -> int:
    """금액 열 값 — 양식의 amount_key 칸(카드결제는 결제 요청 금액 = 원 매출 + 수수료, 검수됨)."""
    form = FORMS[form_key]
    return _parse_int(vals.get(form.amount_key)) if form.amount_key else 0


def grn_of(form_key: str, vals: Dict) -> str:
    g = str(vals.get('grn') or '')[:1].upper()
    if g in ('G', 'R', 'N'):
        return g
    c = str(vals.get('project') or '')[:1].upper()
    return c if c in ('G', 'R') else ''


def doc_title(form_key: str, vals: Dict, requester_name: str, today: Optional[date] = None) -> str:
    """카드 머리에 붙일 이름 — 계약서는 G/R, 법인카드는 'YYYY년 MM월 …_이름 매니저'."""
    form = FORMS[form_key]
    if form_key == FORM_CARDEXP:
        s = vals.get('start') or prev_month(today)[0].isoformat()
        return f'{s[:4]}년 {s[5:7]}월 법인카드지출결의서_{requester_name} 매니저'
    g = grn_of(form_key, vals)
    if form_key in (FORM_CONTRACT, FORM_INSURANCE, FORM_CARDPAY) and g in ('G', 'R'):
        return f'{g}{form.label}'
    return form.label


# ── 카드 ──────────────────────────────────────────────────────────────
def _fmt(f: F, v) -> str:
    if isinstance(v, list):
        return ', '.join(v)
    if f.kind == 'money':
        n = _parse_int(v)
        return f'{n:,}원' if n else ''
    if f.kind == 'date' and v:
        return str(v).replace('-', '.')
    if f.kind == 'select' and f.key == 'grn':
        return str(v)
    if f.kind == 'number' and v not in (None, ''):   # '보증금율 (%)'·'보증 기간 (년)' — 카드엔 이름표 괄호가 빠져 단위도 빠졌다(11-06)
        unit = re.search(r'\((%|년|kg)\)', f.label)
        return f'{v}{unit.group(1)}' if unit else str(v)
    return str(v or '')


def card_lines(form_key: str, vals: Dict) -> List[str]:
    """카드 본문 줄(현장 줄은 엔진이 따로)."""
    form = FORMS[form_key]
    lines = []
    for f in form.fields:
        if f.kind == 'project' or not f.card:
            continue
        s = _fmt(f, vals.get(f.key))
        if s:
            lines.append(f'{f.label.split(" (")[0]}: {s}')
    if form_key == FORM_CONTRACT:
        g = guarantee_summary(vals)
        lines.insert(max(0, len(lines) - (1 if vals.get('memo') else 0)), f'보증 조건: {g or "없음"}')
    return lines   # 개인경비 '본인 계좌(경영지원 DM)'는 카드 둘째 줄에 있다(11-06 — 두 번 나오던 것)


def summary(form_key: str, vals: Dict) -> str:
    """DM 한 줄 요약에 쓸 '무엇'."""
    if form_key == FORM_CORPDOCS:
        return ', '.join(vals.get('docs') or [])[:60] or '법인서류'
    if form_key == FORM_INSURANCE:
        return vals.get('kind') or '보증보험'
    if form_key == FORM_CARDPAY:
        return f"{vals.get('card_co') or ''} 카드결제".strip()
    if form_key == FORM_CARDEXP:
        return f"{vals.get('start', '')[:7]} 사용분"
    if form_key == FORM_EXPENSE:
        return (vals.get('reason') or '개인경비')[:40]
    if form_key == FORM_WASTE:   # '고철 265kg × 1,200원' — 예전 #영업_관리 글 모양
        w, u = str(vals.get('weight') or '').strip(), _parse_int(vals.get('unit'))
        return '고철' + (f' {w}kg' if w else '') + (f' × {u:,}원' if u else '')
    if form_key == FORM_CONTRACT:   # 나눠 받는 금액 — '계약서 작성 요청'을 또 쓰던 것(11-06 시뮬)
        parts = [f"{nm} {_parse_int(vals.get(k)):,}원" for k, nm in
                 (('deposit', '계약금'), ('mid', '중도금'), ('balance', '잔금')) if _parse_int(vals.get(k))]
        return ' · '.join(parts) or (f"인수자 {vals['receiver']}" if vals.get('receiver') else FORMS[form_key].label)
    return FORMS[form_key].label
