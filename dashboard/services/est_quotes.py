"""그룹웨어 견적서 1단계 — 싱글 견적 입력(2026-12-03).

설계: docs/designs/gw-estimate-design-2026-12-02.md (2장 데이터 모델·판/안/확정, 2-3 계산, 2-4 판매 줄과 도급 줄, 4장 화면 흐름,
부록 A 칸 목록). 단가표(est_price_*·est_sale_rate·est_labor_item)는 0단계 services/estimates.py 가 갖고, 이 모듈은 견적 본체
(estimate·estimate_option·estimate_line·estimate_labor_line·estimate_event)를 맡는다.

계산(설계 2-3·2-4, JK 양식 '싱글_견적서' 수식과 같은 값 — tests/unit/test_est_quotes_jk.py 가 표본으로 고정)
- 제품 단가는 모델별 받은 단가(services/est_products.py, 12-03 다시 잡기 — 판 없음)에서 고르고 줄에 그때 값으로 굳힌다.
- 제품 판매 단가 = 거래처 판매가 × (1 − 안의 할인율), 천 원 올림(estimates.sale_price, JK AJ25).
- 제품 원가(공급가) = 거래처 판매가 ÷ 1.1(estimates.cost_price, JK AU25). VAT 여부를 모르면 '모름'.
- 시공·자재 줄의 판매 단가는 판매 기준가(est_sale_rate)를 그때 값으로 굳힌다. 기준가가 '후보'면 값은 쓰고 표시한다.
- 원가는 판매 줄에 붙이지 않는다. 도급비는 estimate_labor_line 으로 따로(설치 도급 단가엔 배관 15m가 들어 있어
  배관 도급 = 배관 m − 15m × 설치 대수, JK AV28·AX28). 자재(받침대)·직접 줄은 줄마다 원가 칸.
- 공급가 = 줄 금액 합 − 합계 할인, 부가세 = 공급가 × 10%(원 단위 반올림), 합계 = 공급가 + 부가세.
- 마진 = 공급가 − (제품대 + 자재비 + 도급비 + 기타비). 원가를 모르는 줄이 하나라도 있으면 마진은 비우고(None) 까닭을 적는다
  — 0으로 계산하지 않는다(설계 9장 2).

저장
- 화면은 견적 한 건(머리 + 안 전부)을 들고 있다가 [저장]으로 한 번에 보낸다. 서버는 금액을 화면 값으로 믿지 않고 다시 계산한다.
- 단가는 처음 저장할 때 굳는다(설계 2-2). 이미 저장된 줄의 거래처 판매가·기준가는 화면이 보낸 값이 아니라 DB 값을 쓴다.
- 같은 견적을 두 곳에서 고치면 _version 으로 막는다(409). 새 견적 만들기는 화면이 보낸 client_token 을 UNIQUE 로 두어
  두 번 눌러도 한 건만 생긴다(조회 뒤 저장이 아니라 선점 — 메모리 project_duplicate_create_claim).
- 내보내기·판 잠금·확정·공사 등록 연결·멀티 줄은 2·3단계 몫. 칸(locked·exported_at·confirmed_option_id·project_code…)만 둔다.

users.db 연결은 estimates._conn 과 같은 규칙 — with 끝에서 commit, 쓰기는 BEGIN IMMEDIATE.
"""
from __future__ import annotations

import json
import os
import re
import sqlite3
import time
from contextlib import contextmanager
from datetime import datetime
from decimal import ROUND_CEILING, ROUND_HALF_UP, Decimal
from typing import Any, Dict, Iterable, List, Optional, Tuple

from dashboard.services import estimates as est
from dashboard.services import est_products as ep
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

STATUS = {'draft': '작성 중', 'sent': '보냄', 'won': '계약', 'lost': '안 됨', 'void': '취소'}
# 지운 견적 — 줄은 지우지 않고 이 상태로 숨긴다(번호 결번 유지·기록 보존). STATUS 에 없어 목록·상태 고르기에 안 나온다.
DELETED = 'deleted'
# 1단계에서 손으로 바꿀 수 있는 상태 — '보냄'은 내보내기(2단계), '계약'은 확정(3단계)이 바꾼다.
MANUAL_STATUS = ('draft', 'lost', 'void')
LINE_KINDS = {'product': '제품', 'material': '자재', 'install': '시공', 'other': '기타'}
COST_KINDS = {'product': '제품대', 'material': '자재비', 'labor': '도급비', 'other': '기타비', 'none': '원가 없음'}
LABOR_RULES = ('', 'install15', 'per_line', 'pipe')
PIPE_FREE_M = 15                 # 설치 도급 단가에 들어 있는 배관 길이(대당, 도급비 양식 '15m 기준')
PIPE_DEFAULT_M = 15              # 부장님 삼성 양식(B) 배관공사비 기본 수량 — 제품 1대에 15m
# 판매 줄 수량이 제품 줄을 따라가는 규칙(B 양식은 제품 1대마다 설치·드레인·배관·받침대 줄이 한 묶음).
#   units: 제품 대수 그대로 · pipe15: 제품 대수 × 15m. 담당자가 수량을 손으로 고치면(qty_manual) 더는 따라가지 않는다.
#   indoor·branch(멀티, 12-03 다시 잡기): 줄 하나가 아니라 안 전체의 실내기 대수를 따른다(follow_key 없음).
#   indoor: 실내기 대수 합(멀티 공사비·자재비) · branch: 실내기 대수 − 1(분기관).
QTY_RULES = ('', 'units', 'pipe15', 'indoor', 'branch')
OPTION_QTY_RULES = ('indoor', 'branch')
MULTI_CATS = ('multi_out', 'multi_in', 'accessory')
# 멀티 판매 단가 — **가안**(설계 Q1 미정. 12-03 시안: 최근 엘림 견적의 판매/받은 값 중앙값). 받은 단가 × 비율, 천 원 올림.
# 부장님이 정하면 이 표만 바꾼다. 화면은 MULTI_SALE_DRAFT 이면 '가안'이라고 적는다.
MULTI_SALE_RATE = {'multi_out': Decimal('0.95'), 'multi_in': Decimal('1.19'), 'accessory': Decimal('1.19')}
MULTI_SALE_DRAFT = True
_PIPE_REMARK_RE = re.compile(r'^\s*\d+(?:\.\d+)?\s*m 기준\s*$')
# 고객용 견적서(갑지·내역)에 늘 같은 값 — 부장님 양식 머리·꼬리(2단계 내보내기가 쓴다). 입금 계좌는 bank_info()(법인별 자동).
FORM = {
    # 상호·대표만(G). 주소는 법인별 회사 정보(certificates.company) 한 곳에서만 읽는다 — 양식의 옛 주소 글자는 12-04 걷어 냄
    #   (부장님 "사업자가 다르면 주소지도 다르게"). 전화·팩스는 SUPPLIER_LINE(두 법인 같음).
    'supplier': {'name': '(주) 아이티글로벌', 'ceo': '박정우'},
    'attn_suffix': '님', 'delivery_place': '귀사 지정장소', 'due': '협의', 'valid_days': 15,
    'main_phone': '1899-1377',
    # 둘째 줄(전기 공사 포함/미포함)은 form_notes 가 전기공사 줄이 있는지 보고 넣는다 — 인테리어에서 전기를 하면 줄을 지움(12-03 부장님)
    'notes': ['VAT 별도', '견적 유효기간 - 견적일로부터 15일', '견적 외 작업 시 추가 비용이 발생할 수 있습니다.'],
}
# 견적서 머리 유선 연락처 — 두 법인 같은 번호(12-04 부장님 "R법인도 유선 연락처는 G 글로벌과 동일해").
# 팩스까지 같다고 본 것은 총괄 해석(부장님 확인 대기) — 두 법인 양식 파일(2025.01)에도 같은 번호가 적혀 있다.
SUPPLIER_LINE = {'tel': '031) 904-1374', 'fax': '031) 904-1384'}
MAX_OPTIONS = 10
MAX_LINES = 120
MAX_QTY = 100000
_TEXT_MAX = 200

# 마진 경고선·할인율 허용 범위는 아직 안 정함(설계 10장 Q2) — 값만 여기 한 곳에 두고 막지 않는다.
MARGIN_WARN_PCT = float(os.getenv('EST_MARGIN_WARN_PCT') or 10)
DISCOUNT_WARN_PCT = float(os.getenv('EST_DISCOUNT_WARN_PCT') or 10)

_DDL = [
    # 견적 한 건(리드·현장 하나). client_token: 새 견적 두 번 누름 방지(UNIQUE 선점).
    '''CREATE TABLE IF NOT EXISTS estimate (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        est_no TEXT NOT NULL UNIQUE,
        client_token TEXT UNIQUE,
        lead_no TEXT NOT NULL DEFAULT '',
        project_code TEXT NOT NULL DEFAULT '',
        customer TEXT NOT NULL DEFAULT '',
        contact TEXT NOT NULL DEFAULT '',
        site_address TEXT NOT NULL DEFAULT '',
        owner_initial TEXT NOT NULL DEFAULT '',
        supplier_entity TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'draft',
        confirmed_option_id INTEGER,
        drive_folder_id TEXT NOT NULL DEFAULT '',
        memo TEXT NOT NULL DEFAULT '',
        attn TEXT NOT NULL DEFAULT '',
        staff_name TEXT NOT NULL DEFAULT '',
        staff_phone TEXT NOT NULL DEFAULT '',
        deleted_by TEXT NOT NULL DEFAULT '',
        deleted_at TEXT NOT NULL DEFAULT '',
        created_by TEXT NOT NULL DEFAULT '',
        created_by_email TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT '',
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        _version INTEGER NOT NULL DEFAULT 1
    )''',
    'CREATE INDEX IF NOT EXISTS ix_estimate_owner ON estimate (owner_initial, updated_at)',
    'CREATE INDEX IF NOT EXISTS ix_estimate_lead ON estimate (lead_no)',
    # 안 하나의 한 판. 판(rev)·잠김(locked)·내보낸 때는 2단계(내보내기)부터 쓴다.
    '''CREATE TABLE IF NOT EXISTS estimate_option (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        estimate_id INTEGER NOT NULL REFERENCES estimate(id),
        group_no INTEGER NOT NULL DEFAULT 1,
        rev INTEGER NOT NULL DEFAULT 1,
        sort INTEGER NOT NULL DEFAULT 0,
        label TEXT NOT NULL DEFAULT '',
        title TEXT NOT NULL DEFAULT '',
        title_manual INTEGER NOT NULL DEFAULT 0,
        brand TEXT NOT NULL DEFAULT '',
        price_book_ids TEXT NOT NULL DEFAULT '[]',
        discount_pct REAL NOT NULL DEFAULT 5,
        discount_amount INTEGER NOT NULL DEFAULT 0,
        discount_label TEXT NOT NULL DEFAULT '',
        supply INTEGER NOT NULL DEFAULT 0,
        vat INTEGER NOT NULL DEFAULT 0,
        total INTEGER NOT NULL DEFAULT 0,
        cost_product INTEGER,
        cost_material INTEGER,
        cost_labor INTEGER,
        cost_other INTEGER,
        margin_amount INTEGER,
        margin_pct REAL,
        cost_unknown TEXT NOT NULL DEFAULT '[]',
        locked INTEGER NOT NULL DEFAULT 0,
        exported_at TEXT NOT NULL DEFAULT '',
        exported_file_ids TEXT NOT NULL DEFAULT '[]',
        created_at TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE INDEX IF NOT EXISTS ix_estimate_option_est ON estimate_option (estimate_id)',
    # 고객에게 보이는 품목 줄. 단가는 처음 저장할 때 굳는다(vendor_price·base_price).
    #   cost_kind: product(거래처 판매가 ÷ 1.1) · material·other(cost_unit) · labor(도급 줄에서) · none(원가 없음)
    '''CREATE TABLE IF NOT EXISTS estimate_line (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        option_id INTEGER NOT NULL REFERENCES estimate_option(id),
        seq INTEGER NOT NULL DEFAULT 0,
        line_key TEXT NOT NULL DEFAULT '',
        line_kind TEXT NOT NULL DEFAULT 'other',
        item_code TEXT NOT NULL DEFAULT '',
        name TEXT NOT NULL DEFAULT '',
        spec TEXT NOT NULL DEFAULT '',
        qty REAL NOT NULL DEFAULT 0,
        unit TEXT NOT NULL DEFAULT '',
        unit_price INTEGER,
        amount INTEGER NOT NULL DEFAULT 0,
        base_price INTEGER,
        price_overridden INTEGER NOT NULL DEFAULT 0,
        cost_kind TEXT NOT NULL DEFAULT 'none',
        cost_unit INTEGER,
        cost_manual INTEGER NOT NULL DEFAULT 0,
        source_type TEXT NOT NULL DEFAULT 'manual',
        source_id INTEGER,
        rate_candidate INTEGER NOT NULL DEFAULT 0,
        vendor_price INTEGER,
        vendor_vat INTEGER,
        product_key TEXT NOT NULL DEFAULT '',
        needs_pick INTEGER NOT NULL DEFAULT 0,
        remark TEXT NOT NULL DEFAULT '',
        follow_key TEXT NOT NULL DEFAULT '',
        qty_rule TEXT NOT NULL DEFAULT '',
        qty_manual INTEGER NOT NULL DEFAULT 0
    )''',
    'CREATE INDEX IF NOT EXISTS ix_estimate_line_opt ON estimate_line (option_id, seq)',
    # 도급 원가 줄(고객에게 안 보임). rule: install15(설치 줄 수량을 따름, 배관 15m 포함) · per_line · pipe(배관 m − 15m×설치 대수)
    '''CREATE TABLE IF NOT EXISTS estimate_labor_line (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        option_id INTEGER NOT NULL REFERENCES estimate_option(id),
        seq INTEGER NOT NULL DEFAULT 0,
        line_key TEXT NOT NULL DEFAULT '',
        labor_item_id INTEGER,
        name TEXT NOT NULL DEFAULT '',
        spec TEXT NOT NULL DEFAULT '',
        unit TEXT NOT NULL DEFAULT '',
        labor_remark TEXT NOT NULL DEFAULT '',
        qty REAL NOT NULL DEFAULT 0,
        unit_price INTEGER,
        amount INTEGER,
        from_line_key TEXT NOT NULL DEFAULT '',
        rule TEXT NOT NULL DEFAULT '',
        qty_manual INTEGER NOT NULL DEFAULT 0,
        alt_ids TEXT NOT NULL DEFAULT '[]',
        note TEXT NOT NULL DEFAULT '',
        price_manual INTEGER NOT NULL DEFAULT 0,
        item_manual INTEGER NOT NULL DEFAULT 0
    )''',
    'CREATE INDEX IF NOT EXISTS ix_estimate_labor_opt ON estimate_labor_line (option_id, seq)',
    '''CREATE TABLE IF NOT EXISTS estimate_event (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        estimate_id INTEGER NOT NULL,
        option_id INTEGER,
        actor TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL,
        action TEXT NOT NULL,
        detail TEXT NOT NULL DEFAULT '{}'
    )''',
    'CREATE INDEX IF NOT EXISTS ix_estimate_event_est ON estimate_event (estimate_id, id)',
]
# 1단계 뒤에 더한 칸(12-03 B 양식 대조) — 이미 만든 표에는 ALTER 로 더한다.
_ADD_COLUMNS = {
    'estimate': [('attn', "TEXT NOT NULL DEFAULT ''"), ('staff_name', "TEXT NOT NULL DEFAULT ''"),
                 ('staff_phone', "TEXT NOT NULL DEFAULT ''"),
                 ('deleted_by', "TEXT NOT NULL DEFAULT ''"), ('deleted_at', "TEXT NOT NULL DEFAULT ''"),
                 # 입금 계좌를 이 견적에만 손으로 바꿈(관공서 건 하도급지킴이 등, 12-03). 비면 법인 계좌 자동
                 ('bank_override', "TEXT NOT NULL DEFAULT ''")],
    # price_id(12-03 다시 잡기): 어느 받은 단가 이력 줄(est_product_price)을 썼나 — 단가 값은 줄에 그대로 굳어 있다
    'estimate_line': [('follow_key', "TEXT NOT NULL DEFAULT ''"), ('qty_rule', "TEXT NOT NULL DEFAULT ''"),
                      ('qty_manual', 'INTEGER NOT NULL DEFAULT 0'), ('price_id', 'INTEGER'),
                      # check_note(12-03 총괄 검수): 담당자만 보는 '확인할 것' 말. 비고(remark)는 고객 견적서에 그대로 찍혀 내부 말을 두지 않는다
                      ('check_note', "TEXT NOT NULL DEFAULT ''")],
    # 도급 단가 직접 고침(기준보다 더 줄 때)·도급 항목 직접 고름(12-03 부장님) — 둘 다 그 견적에만, 도급비 기준표는 그대로
    'estimate_labor_line': [('price_manual', 'INTEGER NOT NULL DEFAULT 0'), ('item_manual', 'INTEGER NOT NULL DEFAULT 0')],
    # multi_source(12-03 다시 잡기): 멀티 안의 거래처 견적 사진 한 장 {vendor, received_on, quote_total, valid_until, file_ref}
    'estimate_option': [('multi_source', "TEXT NOT NULL DEFAULT ''")],
}
_table_ready = False


class QuoteError(est.PriceError):
    """화면에 그대로 보여 줄 입력·상태 오류(400)."""


class StaleQuote(est.StaleVersion):
    """다른 곳에서 먼저 저장한 견적(409)."""


# ── 권한(한 곳) ──────────────────────────────────────────────────────
# 메뉴·화면은 관리자 + 기술영업 인원(12-04 부장님 "견적서는 어드민을 포함한 기술영업인원이야" — 옛 .env EST_USERS 명단 대신).
# 기술영업 판정은 인사카드 부서(재직)로 — 담당자 연락처·일정 담당자와 같은 기준(gw_schedule.TEAM_DEPARTMENTS × hr.dept_roles,
# 'CEO · 기술영업' 겸직 JW·YG 포함). 부서를 못 읽으면 닫고(숨김) 경고 로그.
# 견적 한 건은 담당 본인(이니셜 = gw_schedule.my_initial)·만든 사람·관리자만 보고 고친다.
# 원가·마진은 담당 본인도 본다(12-03 부장님 "담당자도 보기", 설계 10장 Q5 가안).
def _admin(user: Optional[dict]) -> bool:
    return (user or {}).get('permission_level') in ('admin', 'super_admin')


_ALERT_EVERY = 600.0
_alert_at: Dict[str, float] = {}


def _log_config_fault(key: str, msg: str, exc_info: bool = False) -> None:
    """설정·DB 결함 로그 — 처음과 10분마다 한 번은 ERROR(슬랙 에러 알림이 받음), 그 사이는 WARNING(화면을 열 때마다 불려 알림이 쏟아지지 않게)."""
    now = time.monotonic()
    if now - _alert_at.get(key, -_ALERT_EVERY) >= _ALERT_EVERY:
        _alert_at[key] = now
        logger.error(msg, exc_info=exc_info)
    else:
        logger.warning(msg, exc_info=exc_info)


def is_sales_member(email: str) -> bool:
    """재직 중인 기술영업 부서 사람인가(겸직 포함). 인사카드를 못 읽으면 False + 경고 로그."""
    e = (email or '').strip().lower()
    if not e:
        return False
    try:
        from dashboard.services import hr
        from dashboard.services.gw_schedule import TEAM_DEPARTMENTS
        p = hr.find_by_email(e)
        if not p or p.get('status') != hr.STATUS_ACTIVE:
            return False
        return bool(set(hr.dept_roles(p.get('department') or '')) & set(TEAM_DEPARTMENTS))
    except Exception as ex:
        _log_config_fault('hr', f'[견적서] 부서를 읽지 못해 견적서를 닫음({e}): {type(ex).__name__}: {ex}', exc_info=True)
        return False


def can_use(user: Optional[dict]) -> bool:
    u = user or {}
    if u.get('gw_field'):
        return False
    return _admin(u) or is_sales_member(u.get('email') or '')


def can_open(user: Optional[dict], row: dict, me_initial: str) -> bool:
    u = user or {}
    if not can_use(u):
        return False
    if _admin(u):
        return True
    if me_initial and (row.get('owner_initial') or '') == me_initial:
        return True
    email = (u.get('email') or '').lower()
    return bool(email) and (row.get('created_by_email') or '').lower() == email


# ── 계산 도우미 ─────────────────────────────────────────────────────
def _won(d: Decimal) -> int:
    return int(d.quantize(Decimal(1), rounding=ROUND_HALF_UP))


def _qty(v, label='수량') -> float:
    if v is None or v == '':
        return 0.0
    d = est._dec(v)
    if d is None:
        raise QuoteError(f'{label}을(를) 숫자로 적어 주세요.')
    if d < 0:
        raise QuoteError(f'{label}은(는) 0보다 작을 수 없어요.')
    if d > MAX_QTY:
        raise QuoteError(f'{label}이(가) 너무 커요.')
    return float(d)


def _text(v, label='', limit=_TEXT_MAX) -> str:
    s = '' if v is None else str(v).strip()
    if len(s) > limit:
        raise QuoteError(f'{label}이(가) 너무 길어요({limit}자까지).')
    return s


def _pct(v) -> float:
    if v is None or v == '':
        return est.DEFAULT_DISCOUNT_PCT
    d = est._dec(str(v).replace('%', '').strip())
    if d is None or d < 0 or d >= 100:
        raise QuoteError('할인율은 0 이상 100 미만 숫자로 적어 주세요.')
    return float(d)


def amount_of(qty, unit_price) -> Optional[int]:
    """줄 금액 = 수량 × 단가(원 단위 반올림). 단가를 모르면 None."""
    if unit_price is None:
        return None
    return _won(Decimal(str(qty or 0)) * Decimal(int(unit_price)))


# ── 제품 분류(단가표 줄 → 고르는 단계) ────────────────────────────────
# 단가표의 kind 칸은 엑셀 장의 묶음 이름이라 거래처마다 다르다. 고르기 화면은 종류(천장형·스탠드·벽걸이·덕트) →
# 제품군(kind·subkind·mode 묶음 — 듀얼히든/듀얼일반이 여기서 갈림) → 평형 → (남으면 전기·모델) 순서로 좁힌다.
GROUPS = ('천장형', '스탠드', '벽걸이', '덕트', '기타')
_CEIL_DIRS = ('1way', '2way', '4way', '원형')


def classify(it: dict) -> dict:
    """단가표 줄 → {'group','cool','direction','line'} (화면 고르기·브랜드 바꾸기·설치비 찾기에 쓴다)."""
    kind, sub, mode = (it.get('kind') or ''), (it.get('subkind') or ''), (it.get('mode') or '')
    direction = (it.get('direction') or '').strip()
    low = f'{kind} {sub} {mode} {direction}'.lower()
    if direction == '덕트' or '덕트' in kind:
        group = '덕트'
    elif direction.lower() in _CEIL_DIRS or '천장' in kind or '실링' in kind or re.search(r'\b(1|2|4)\s*way\b', low):
        group = '천장형'
    elif direction == '벽걸이' or '벽걸이' in kind:
        group = '벽걸이'
    elif 'pac' in low or '스탠드' in low or direction == '스탠드':
        group = '스탠드'
    else:
        # 묶음 이름으로 모를 때는 모델 앞글자(삼성 AP·AF=스탠드, AR=벽걸이, AC=천장형)
        m = (it.get('model') or '').upper()
        group = {'AP': '스탠드', 'AF': '스탠드', 'AR': '벽걸이', 'AC': '천장형'}.get(m[:2], '기타')
    text = f'{kind} {mode}'
    cool = ('냉전' in text or '냉방' in text) and '냉난방' not in text
    parts = [kind]
    if sub and sub not in ('미포함', '포함', '단상', '삼상', 'R32') and sub not in kind:
        parts.append(sub)
    if mode and mode not in ('덕트',) and mode not in kind:
        parts.append(mode)
    line = ' · '.join(p for p in parts if p)
    d = direction if direction.lower() in _CEIL_DIRS else ''
    return {'group': group, 'cool': cool, 'direction': d, 'line': line}


def _phase(it: dict) -> str:
    p = (it.get('phase') or '').strip()
    return '3상' if p in ('3상', '삼상') else ('단상' if p == '단상' else '')


def _gas_size(pipe_spec: str) -> str:
    """삼한 표 배관 칸 '9/15' → 굵은 쪽(가스관) '15'. 모르면 ''."""
    nums = re.findall(r'\d+', pipe_spec or '')
    return nums[-1] if nums else ''


# ── DB ───────────────────────────────────────────────────────────────
def _db():
    return est._db()


def ensure_tables(conn) -> None:
    est.ensure_tables(conn)
    for ddl in _DDL:
        conn.execute(ddl)
    for table, cols in _ADD_COLUMNS.items():
        have = {r[1] for r in conn.execute(f'PRAGMA table_info({table})')}
        for name, decl in cols:
            if name not in have:
                try:
                    conn.execute(f'ALTER TABLE {table} ADD COLUMN {name} {decl}')
                except sqlite3.OperationalError as e:    # 다른 요청이 같은 때 먼저 더함 — 그 밖의 오류는 그대로
                    if 'duplicate column' not in str(e):
                        raise


@contextmanager
def _conn():
    global _table_ready
    with _db()._get_connection() as conn:
        if not _table_ready:
            ensure_tables(conn)
            _table_ready = True
        yield conn
        conn.commit()


@contextmanager
def _wconn():
    with _conn() as conn:
        if not conn.in_transaction:
            conn.execute('BEGIN IMMEDIATE')
        yield conn


def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _rows(cur) -> List[dict]:
    return est._rows(cur)


def _event(conn, estimate_id: int, actor: str, action: str, detail: Optional[dict] = None, option_id=None, at='') -> None:
    conn.execute('INSERT INTO estimate_event (estimate_id, option_id, actor, at, action, detail) VALUES (?,?,?,?,?,?)',
                 (estimate_id, option_id, actor or '', at or _now(), action,
                  json.dumps(detail or {}, ensure_ascii=False)))


# ── 제품 고르기(12-03 다시 잡기: 판 대신 모델별 단가 — services/est_products.py) ──────────
PRODUCT_SOURCES = ('price_item', 'product')     # price_item = 옛 판 줄에서 온 줄(그때 값으로 굳어 있음), product = 새 표


def _month_label(d: str) -> str:
    m = re.fullmatch(r'(\d{4})-(\d{2})(?:-\d{2})?', d or '')
    return f'{int(m.group(2))}월' if m else (d or '날짜 없음')


def brand_list(conn) -> List[str]:
    return ep.brands(conn)


def basis(conn) -> List[dict]:
    """옛 화면(재시작 전 템플릿·JS) 호환용 '단가표 기준' — 판이 없어져 브랜드별 가장 최근 받은 달만. 새 화면은 안 쓴다."""
    out = []
    for b in brand_list(conn):
        r = conn.execute('SELECT MAX(pp.received_on) FROM est_product_price pp JOIN est_product p ON p.id=pp.product_id '
                         "WHERE p.brand=? AND pp.status='confirmed'", (b,)).fetchone()
        out.append({'brand': b, 'month': _month_label(r[0] or ''), 'draft': False, 'book_id': None,
                    'title': f'{b} 모델별 단가', 'vendor': ep.DEFAULT_VENDOR.get(b, '')})
    return out


def _md(d: str) -> str:
    m = re.fullmatch(r'\d{4}-(\d{2})-(\d{2})', d or '')
    return f'{m.group(1)}-{m.group(2)}' if m else (d or '')


def _item_choice(p: dict, price: Optional[dict]) -> dict:
    c = classify(p)
    vp = price['price'] if price else None
    vat = price['vat'] if price else None
    return {'id': p['id'], 'model': p['model'], 'variant': p.get('variant') or '', 'pyeong': p['pyeong'],
            'pyeong_label': p['pyeong_label'], 'phase': _phase(p), 'vendor_price': vp,
            'cost': est.cost_price(vp, None if vat is None else bool(vat)), 'vat_known': vat is not None,
            'price_id': price['price_id'] if price else None, 'received_on': price['received_on'] if price else '',
            'received_md': _md(price['received_on']) if price else '', 'vendor': price['vendor'] if price else '',
            'price_fallback': price['fallback'] if price else '', 'note': p.get('note') or '', **c}


def catalog(conn, brand: str, tier: str = 'normal') -> dict:
    """한 브랜드의 고를 수 있는 싱글 제품(쓰는 모델만 — 꺼 둔 '자재박스 포함' 모델은 안 냄)과 지금 쓰는 단가.
    새 표가 비어 있으면(데이터 옮기기 전) book=None·items=[] — 화면은 '단가를 옮기기 전'을 보인다."""
    prods = _rows(conn.execute("SELECT * FROM est_product WHERE brand=? AND active=1 AND category='single' "
                               'AND pyeong IS NOT NULL ORDER BY sort, model, variant', (brand or '',)))
    if not prods:
        return {'book': None, 'items': [], 'ready': ep.products_ready(conn)}
    pr = ep.price_rows(conn, [p['id'] for p in prods])
    items = [_item_choice(p, ep.choose_price(pr.get(p['id'], []), brand, tier)) for p in prods]
    last = max((i['received_on'] for i in items if i['received_on']), default='')
    # book: 옛 JS 호환(재시작 전 화면이 '단가표가 없어요'로 막지 않게) — 새 화면은 쓰지 않는다
    return {'book': {'id': None, 'title': f'{brand} 모델별 단가', 'base_month': last[:7], 'month': _month_label(last),
                     'draft': False, 'discount_pct': est.DEFAULT_DISCOUNT_PCT, 'vendor': ep.DEFAULT_VENDOR.get(brand, '')},
            'items': items, 'ready': True}


# ── 판매 기준가·도급비 찾기 ─────────────────────────────────────────
def _rates(conn) -> List[dict]:
    return _rows(conn.execute("SELECT * FROM est_sale_rate WHERE status<>'retired' ORDER BY sort, id"))


def _rate(rates: List[dict], code: str, spec: str = '', unit: str = '') -> Optional[dict]:
    for r in rates:
        if r['item_code'] == code and (not spec or r['spec'] == spec) and (not unit or r['unit'] == unit) \
                and not r['kind_filter'] and r['price'] is not None:
            return r
    return None


def install_rate(rates: List[dict], group: str, cool: bool, direction: str, pyeong, phase: str) -> Tuple[Optional[dict], str]:
    """제품 설치비 기준가(종류×평형, B 양식 표23). 돌려줌 (줄, how) — how: exact · near(가까운 큰 평형) · generic(종류 하나 값) · none."""
    inst = [r for r in rates if r['item_code'] == 'install' and r['price'] is not None]
    if group == '덕트':
        filters = ['매립덕트']
    elif group in ('천장형', '스탠드', '벽걸이'):
        filters = [f'{group}_{"냉방기" if cool else "냉난방기"}', f'{group}_냉난방기']
    else:
        filters = []
    py = float(pyeong) if pyeong is not None else None

    def ok_dir(r):
        if group != '천장형':
            return True
        sp = (r['spec'] or '').lower()
        return bool(direction) and sp.startswith(direction.lower())

    def ok_phase(r):
        sp = r['spec'] or ''
        if '(단상)' in sp or '단상)' in sp or '/단상' in sp:
            return phase != '3상'
        if '(3상)' in sp or '3상)' in sp or '/3상' in sp:
            return phase == '3상'
        return True

    for kf in dict.fromkeys(filters):
        cands = [r for r in inst if r['kind_filter'] == kf and ok_dir(r) and r['pyeong_from'] is not None]
        if not cands or py is None:
            continue
        exact = [r for r in cands if r['pyeong_from'] == py]
        if exact:
            pick = [r for r in exact if ok_phase(r)] or exact
            return pick[0], 'exact'
        bigger = sorted((r for r in cands if r['pyeong_from'] > py), key=lambda r: r['pyeong_from'])
        if bigger:
            return bigger[0], 'near'
    gen = next((r for r in inst if r['kind_filter'] == group and r['pyeong_from'] is None), None)
    if gen:
        return gen, 'generic'
    return None, 'none'


def base_spec(group: str, pyeong) -> str:
    """실외기 받침대 규격(JK '받침대_수동': 1팬 6~25평 SG430, 2팬 25~40평 SG520, 그 위 SG730). 벽걸이는 받침대 대신 앵글이라 ''."""
    if group == '벽걸이' or pyeong is None:
        return ''
    p = float(pyeong)
    if p <= 23:
        return 'SG430'
    if p <= 40:
        return 'SG520'
    return 'SG730'


def labor_items(conn) -> List[dict]:
    return _rows(conn.execute('SELECT * FROM est_labor_item WHERE active=1 ORDER BY sort, id'))


def labor_choices(items: List[dict]) -> List[dict]:
    """도급비 고르는 목록 — 공종 장마다 같은 항목이 되풀이되니(385줄 → 서로 다른 항목 약 165개) 품명·규격·단위·단가·비고가
    같은 줄은 하나로 보인다. 고르면 첫 줄 id 를 쓰고, 같은 항목의 다른 공종 id 는 also 에 둔다."""
    seen: Dict[tuple, dict] = {}
    for it in items:
        if it['name'].startswith('참고사항'):
            continue
        key = (it['name'].strip(), (it['spec'] or '').strip(), (it['unit'] or '').strip().lower(), it['price'],
               (it['remark'] or '').strip())
        if key in seen:
            seen[key]['trades'].append(it['trade'])
            seen[key]['also'].append(it['id'])
            continue
        seen[key] = {'id': it['id'], 'name': it['name'], 'spec': it['spec'], 'unit': it['unit'], 'price': it['price'],
                     'remark': it['remark'], 'trades': [it['trade']], 'also': []}
    return list(seen.values())


def _range(spec: str) -> Optional[Tuple[float, float]]:
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', spec or '')]
    if len(nums) >= 2:
        return min(nums[0], nums[1]), max(nums[0], nums[1])
    if len(nums) == 1:
        return nums[0], nums[0]
    return None


def _pick_range(cands: List[dict], pyeong) -> List[dict]:
    """규격 칸의 평형 구간('15~18평'·'60-80평')에 맞는 줄. 맞는 구간이 없으면 가장 가까운 구간."""
    if pyeong is None:
        return cands
    p = float(pyeong)
    ranged = [(c, _range(c['spec'])) for c in cands]
    hit = [c for c, r in ranged if r and r[0] <= p <= r[1]]
    if hit:
        return hit
    ranged = [(c, r) for c, r in ranged if r]
    if not ranged:
        return cands
    best = min(abs(p - r[0]) if p < r[0] else abs(p - r[1]) for _, r in ranged)
    return [c for c, r in ranged if (abs(p - r[0]) if p < r[0] else abs(p - r[1])) == best]


_TRADE = {'천장형': '천싱', '덕트': '천싱', '스탠드': '스', '벽걸이': '벽'}


def install_labor(items: List[dict], group: str, direction: str, pyeong, units: float) -> Tuple[Optional[dict], List[dict]]:
    """제품 한 줄에 맞는 표준설치 도급 항목(고른 것, 고를 수 있는 것들). 1대는 '당일설치', 여러 대는 '(3대)' 줄을 먼저."""
    trade = _TRADE.get(group)
    if not trade:
        return None, []
    pool = [i for i in items if i['trade'] == trade]
    if group == '천장형':
        prefix = '천장형 1way' if direction.lower() == '1way' else '천장형 4way'
        cands = [i for i in pool if i['name'].lower().startswith(prefix)]
    elif group == '덕트':
        cands = [i for i in pool if i['name'] == '매립덕트공사비']
        new = [i for i in cands if '신규' in (i['spec'] or '')]
        return (new or cands or [None])[0], cands
    elif group == '스탠드':
        cands = [i for i in pool if i['name'] in ('스텐드', '스탠드')]
    else:
        cands = [i for i in pool if i['name'] == '벽걸이']
    cands = _pick_range(cands, pyeong)
    if not cands:
        return None, []
    if group == '천장형':
        if units and units >= 2:
            # 여러 대: '(3대)' 대당 단가. 도급비 표 25~40평 칸에 '(3대)'가 두 줄(700,000·650,000)이라 — 앞 줄은 JK 표의
            # '(1대) 2일설치'가 이름만 잘못 들어간 것으로 보임 — 낮은 값을 고른다(부장님 확인 필요로 보고).
            same = sorted((i for i in cands if '(3대)' in i['name']), key=lambda i: (i['price'] is None, i['price'] or 0))
            return (same or cands)[0], cands
        same = [i for i in cands if '(1대)' in i['name']] or cands
        day = [i for i in same if '당일' in (i['remark'] or '')]
        return (day or same)[0], cands
    return cands[0], cands


def pipe_labor(items: List[dict], group: str, size: str) -> Optional[dict]:
    trade = _TRADE.get(group, '천싱')
    pool = [i for i in items if i['trade'] == trade and i['name'] == '배관']
    return next((i for i in pool if (i['spec'] or '').strip() == size), None)


# ── 줄 만들기 ───────────────────────────────────────────────────────
def _key(prefix='l') -> str:
    return f'{prefix}{datetime.now().strftime("%H%M%S%f")}{os.urandom(2).hex()}'


def _blank_line(**kw) -> dict:
    d = {'id': None, 'key': _key(), 'kind': 'other', 'item_code': '', 'name': '', 'spec': '', 'qty': 0, 'unit': '',
         'unit_price': 0, 'base_price': None, 'price_overridden': False, 'amount': 0, 'cost_kind': 'none',
         'cost_unit': None, 'cost_manual': False, 'source_type': 'manual', 'source_id': None, 'rate_candidate': False,
         'vendor_price': None, 'vendor_vat': None, 'product_key': None, 'needs_pick': False, 'remark': '',
         'follow_key': '', 'qty_rule': '', 'qty_manual': False, 'price_id': None, 'check_note': ''}
    d.update(kw)
    return d


def _rate_line(r: Optional[dict], code: str, name: str, unit: str, qty, spec='', remark='', kind='install',
               cost_kind='labor', check_note='') -> dict:
    """판매 기준가 줄. 기준가가 없으면 단가 0이 아니라 '단가 없음'(None) — 화면이 칸을 비워 두고 넣게 한다."""
    price = r['price'] if r else None
    cost_unit = None
    if cost_kind == 'material' and r is not None and r.get('cost_vat_incl') is not None:
        cost_unit = est.cost_price(r['cost_vat_incl'], True)
    return _blank_line(kind=kind, item_code=code, name=name, spec=spec or (r['spec'] if r else ''), qty=qty, unit=unit,
                       unit_price=price, base_price=price, cost_kind=cost_kind, cost_unit=cost_unit,
                       source_type='sale_rate' if r else 'manual', source_id=r['id'] if r else None,
                       rate_candidate=False, remark=remark, check_note=check_note)


def _product_name(group: str, cool: bool) -> str:
    if group in ('천장형', '스탠드', '벽걸이'):
        return f'{group} {"냉방기" if cool else "냉난방기"}'
    if group == '덕트':
        return '매립덕트형 냉난방기'
    return '냉난방기'


def _grade(it: dict) -> str:
    """에너지 등급 표기(B 양식 품명 '천장형 냉난방기 (4등급)'). 모르면 ''."""
    g = str(it.get('grade') or '').strip()
    if not g:
        return ''
    if '제외' in g:
        return '등급제외'
    return g if g.endswith('등급') else f'{g}등급'


def _num_txt(v) -> str:
    if v is None or v == '':
        return ''
    d = Decimal(str(v))
    return f'{int(d)}' if d == int(d) else f'{d.normalize()}'


def _product_remark(direction: str, pyeong) -> str:
    """B 양식 비고 '4Way / 30평형'(천장형) · '30평형'(그 밖)."""
    p = _num_txt(pyeong)
    size = f'{p}평형' if p else ''
    return ' / '.join(x for x in (direction, size) if x)


def product_line(p: dict, price: Optional[dict], qty, discount_pct) -> dict:
    """제품 하나(est_product) + 고른 단가(est_products.choose_price 결과, 없으면 None) → 제품 줄(판매 단가·원가는 그때 값으로 굳힘).
    품명·비고는 부장님 삼성 양식(B) 모양 — 품명 '천장형 냉난방기 (4등급)'(브랜드는 견적명에), 규격은 모델명, 비고 '4Way / 30평형'.
    단가가 없으면(받은 값 없음) 판매 단가를 비워 '단가를 넣어 주세요'(합계 미완성)로 둔다 — 0으로 치지 않는다."""
    c = classify(p)
    vp = price['price'] if price else None
    vat = price['vat'] if price else None
    pk = {'brand': p['brand'], 'product_id': p['id'], 'price_id': price['price_id'] if price else None,
          'variant': p.get('variant') or '', 'category': p.get('category') or 'single', 'model': p['model'],
          'group': c['group'], 'cool': c['cool'], 'direction': c['direction'], 'pyeong': p['pyeong'], 'phase': _phase(p),
          'line': c['line'], 'pipe_spec': p.get('pipe_spec') or '', 'vendor': price['vendor'] if price else '',
          'received_on': price['received_on'] if price else '', 'tier': price['tier'] if price else '',
          'price_fallback': price['fallback'] if price else ''}
    sale = est.sale_price(vp, discount_pct)
    grade = _grade(p)
    name = _product_name(c['group'], c['cool']) + (f' ({grade})' if grade else '')
    return _blank_line(kind='product', name=name, spec=p['model'], qty=qty,
                       unit='대', unit_price=sale, base_price=sale, cost_kind='product',
                       cost_unit=est.cost_price(vp, None if vat is None else bool(vat)),
                       source_type='product', source_id=p['id'], vendor_price=vp, vendor_vat=vat,
                       price_id=price['price_id'] if price else None,
                       product_key=pk, remark=_product_remark(c['direction'], p['pyeong']))


def base_rate_spec(pyeong) -> str:
    """B 양식 받침대는 'SG520*520' 하나(1·2·3대 장 모두, 벽걸이도). 40평이 넘는 큰 제품만 SG730(B 양식에 없는 크기 — JK 기준)."""
    if pyeong is not None and float(pyeong) > 40:
        return 'SG730'
    return 'SG520'


_BASE_LABEL = {'SG520': 'SG520*520'}


def default_bundle(conn, it: dict, price: Optional[dict], qty, discount_pct, existing_codes: Iterable[str]) -> dict:
    """제품을 넣으면 함께 넣는 기본 줄 — 부장님 삼성 양식(B, 2025.01) 그대로(12-03 대조).
    제품마다 한 묶음: 제품 → 제품 설치비 → 드레인공사비 → 배관공사비(대당 15m) → 실외기받침대. 묶음 줄 수량은 제품 대수를
    따라간다(follow_key·qty_rule). 안에 한 번만: 전기공사(1) → 에어가이드(1, 선택 사항) → 장비사용료(0, 사용 시 추가).
    합계 할인 줄(할인·NEGO)은 안의 합계 할인 칸이 맡는다(form_lines 가 고객용 내역에 줄로 넣음).
    기기와 수량만 넣으면 고객에게 낼 수 있는 견적이 되는 것이 기준(12-03 부장님)."""
    rates = _rates(conn)
    c = classify(it)
    have = set(existing_codes or ())
    p = product_line(it, price, qty, discount_pct)
    pk = p['key']
    lines = [p]
    r, how = install_rate(rates, c['group'], c['cool'], c['direction'], it['pyeong'], _phase(it))
    # 기준가를 가까운 값으로 넣었을 때의 안내는 비고가 아니라 '확인할 것'(check_note) — 비고는 고객 견적서에 찍힌다.
    # 기준가가 아예 없으면(none) 단가가 비어 '단가를 넣어 주세요'가 이미 뜬다.
    why = {'near': '같은 평형 설치비가 없어 한 단계 큰 평형 값을 넣었어요', 'generic': '평형별 설치비가 없어 종류 공통 값을 넣었어요'}.get(how, '')
    follow = {'follow_key': pk, 'qty_rule': 'units'}
    lines.append(dict(_rate_line(r, 'install', '제품 설치비', '대', qty, spec='표준설치비', check_note=why), **follow))
    lines.append(dict(_rate_line(_rate(rates, 'drain', unit='식') or _rate(rates, 'drain'), 'drain', '드레인공사비', '식', qty,
                                 spec='PVC/보온'), **follow))
    pipe_m = float(Decimal(str(qty)) * PIPE_DEFAULT_M)
    lines.append(dict(_rate_line(_rate(rates, 'pipe'), 'pipe', '배관공사비', 'm', pipe_m, spec='동관 및 통신선',
                                 remark=f'{_num_txt(pipe_m)}m 기준'), follow_key=pk, qty_rule='pipe15'))
    bspec = base_rate_spec(it['pyeong'])
    lines.append(dict(_rate_line(_rate(rates, 'base', spec=bspec), 'base', '실외기받침대', 'EA', qty,
                                 spec=_BASE_LABEL.get(bspec, bspec), kind='material', cost_kind='material'), **follow))
    if 'electric' not in have:
        lines.append(_rate_line(_rate(rates, 'electric'), 'electric', '전기공사', 'EA', 1, spec='차단기 및 실/내외 전원',
                                remark='현장 확인 필요'))
    if 'air_guide' not in have:
        ag = _rate(rates, 'air_guide', spec='알루미늄/외') or _rate(rates, 'air_guide')
        lines.append(_rate_line(ag, 'air_guide', '에어가이드', 'EA', 1, spec='알루미늄/풍향변경', remark='선택 사항'))
    if 'equip' not in have:
        lines.append(_blank_line(kind='other', item_code='equip', name='장비사용료', spec='크레인/사다리차', unit='EA',
                                 qty=0, unit_price=0, cost_kind='other', remark='사용 시 추가'))
    return {'lines': lines, 'labor': suggest_labor_for(labor_items(conn), lines)}


# ── 멀티 반자동(12-03 다시 잡기, 시안 s3) ──────────────────────────────
# 담당자가 거래처 견적 사진을 보고 모델·수량·받은 단가만 넣는다. 받은 단가는 저장 때 모델별 단가 이력에도 쌓인다
# (est_products.record_line_price). 견적서 공사 줄(멀티 공사비·자재비·분기관·질소·보양·전기)은 실내기 대수를 따라 자동.
_HP_RE = re.compile(r'(\d+(?:\.\d+)?)\s*HP', re.I)


def multi_sale(vendor_price, category) -> Optional[int]:
    """멀티 판매 단가(가안) = 받은 단가 × MULTI_SALE_RATE[구분], 천 원 올림. 값이 없으면 None."""
    v = est._dec(vendor_price)
    rate = MULTI_SALE_RATE.get(category or '')
    if v is None or v <= 0 or rate is None:
        return None
    x = v * rate / est.SALE_ROUND_UNIT
    return int(x.to_integral_value(rounding=ROUND_CEILING)) * est.SALE_ROUND_UNIT


def indoor_units(lines: List[dict]) -> Decimal:
    return sum((Decimal(str(l.get('qty') or 0)) for l in lines
                if l.get('kind') == 'product' and (l.get('product_key') or {}).get('category') == 'multi_in'), Decimal(0))


def product_hp(p: dict) -> Optional[float]:
    """멀티 실외기·실내기 마력 — 단가표 '12HP' 칸, 없으면 엘림 모델 이름(RPUW121S9S → 12, RPUW12BX9D → 12, RP-W242 → 24)."""
    m = _HP_RE.search(p.get('pyeong_label') or '')
    if m:
        return float(m.group(1))
    model = (p.get('model') or '').upper()
    m = re.match(r'RPU[WQ](\d{2})BX', model) or re.match(r'RP-W(\d{2})\d', model)
    if m:
        return float(m.group(1))
    m = re.match(r'RPU[WQ](\d{2})\d[A-Z]', model)
    if m:
        return float(int(m.group(1)))
    return None


def _multi_name(p: dict) -> str:
    """B 양식 품명 — 실외기 · 실내기(4WAY) · 판넬 · 유선리모컨 · 실외기받침대(시안 s3)."""
    kind = p.get('kind') or ''
    cat = p.get('category')
    if cat == 'multi_out':
        return '실외기'
    if cat == 'multi_in':
        for k, label in (('4WAY', '4WAY'), ('2WAY', '2WAY'), ('1WAY', '1WAY'), ('매립덕트', '매립덕트'), ('스탠드', '스탠드'),
                         ('벽걸이', '벽걸이')):
            if k.lower() in kind.lower():
                return f'실내기({label})'
        return '실내기'
    for k, label in (('판넬', '판넬'), ('유선리모컨', '유선리모컨'), ('무선리모컨', '무선리모컨'), ('BASE', '실외기받침대'),
                     ('분지관', '분기관'), ('환기', '환기')):
        if k.lower() in kind.lower():
            return label
    return kind or '부속'


def multi_line(p: dict, vendor_price: int, vat, qty) -> dict:
    """멀티 제품 하나 + 받은 단가 → 견적 줄(source_type 'received'). 판매 단가는 calc_option 이 멀티 규칙으로 계산한다."""
    hp = product_hp(p)
    hp_txt = f'{_num_txt(hp)}HP' if hp else ''
    pk = {'brand': p['brand'], 'product_id': p['id'], 'category': p['category'], 'model': p['model'],
          'variant': p.get('variant') or '', 'group': '멀티', 'cool': '냉방' in (p.get('kind') or '') and '냉난방' not in (p.get('kind') or ''),
          'hp': hp, 'kind_text': p.get('kind') or ''}
    unit = '대' if p['category'] in ('multi_out', 'multi_in') else 'EA'
    return _blank_line(kind='product', name=_multi_name(p), spec=p['model'], qty=qty, unit=unit,
                       unit_price=multi_sale(vendor_price, p['category']), base_price=multi_sale(vendor_price, p['category']),
                       cost_kind='product', cost_unit=est.cost_price(vendor_price, None if vat is None else bool(vat)),
                       source_type='received', source_id=p['id'], vendor_price=vendor_price, vendor_vat=vat,
                       product_key=pk, remark=hp_txt if p['category'] != 'accessory' else '')


# 멀티 공사 줄 — (기준가 코드, 품명, 단위, 수량 규칙, 원가 구분). 원가 구분은 **가안**: 질소·보양은 도급비 표에 맞는 항목이
# 없어(보양작업 단가 빈 칸) '원가 없음'으로 둔다 — 부장님 확인 뒤 바꾼다.
MULTI_WORK = (('multi_labor', '멀티 공사비', '대', 'indoor', 'labor'),
              ('multi_material', '멀티 자재비', '대', 'indoor', 'material'),
              ('branch', '분기관', 'EA', 'branch', 'material'),
              ('nitrogen', '질소·기밀', 'LINE', '', 'none'),
              ('protect', '보양', '개소', '', 'none'))


def multi_bundle(conn, lines: List[dict], existing_codes: Iterable[str]) -> dict:
    """멀티 받은 줄(lines)을 넣을 때 함께 넣는 공사 줄 — 안에 이미 있는 코드는 건너뛴다. 전기공사는 싱글과 같은 줄 하나."""
    rates = _rates(conn)
    have = set(existing_codes or ())
    indoor = float(indoor_units(lines))
    out = []
    for code, name, unit, rule, ck in MULTI_WORK:
        if code in have:
            continue
        r = _rate(rates, code)
        q = indoor if rule == 'indoor' else (max(0.0, indoor - 1) if rule == 'branch' else 1)
        kind = 'material' if ck == 'material' else 'install'
        ln = _rate_line(r, code, name, unit, q, spec='', kind=kind, cost_kind=ck)
        ln['qty_rule'] = rule
        out.append(ln)
    if 'electric' not in have:
        out.append(_rate_line(_rate(rates, 'electric'), 'electric', '전기공사', 'EA', 1, spec='차단기 및 실/내외 전원',
                              remark='현장 확인 필요'))
    mine = {l['key'] for l in out}
    labor = [w for w in suggest_labor_for(labor_items(conn), list(lines) + out) if w.get('from_line_key') in mine]
    return {'lines': out, 'labor': labor}


_MULTI_LABOR_RE = re.compile(r'(\d+)\s*(?:~\s*(\d+))?\s*마력\s*/\s*(\d+)\s*대\s*(이하|이상|기준)')


def multi_labor_item(items: List[dict], lines: List[dict]) -> Tuple[Optional[dict], List[dict], str]:
    """도급 '멀티 정산(가지관대당10m)' 고르기 — 실외기 마력(가장 큰 실외기)·실내기 대수. 돌려줌 (항목, 대안들, 안내)."""
    cands = []
    for it in items:
        if not str(it['name']).startswith('멀티 정산'):
            continue
        m = _MULTI_LABOR_RE.search((it.get('remark') or '').replace('  ', ' '))
        if not m:
            continue
        lo = int(m.group(1))
        hi = int(m.group(2) or m.group(1))
        cands.append((lo, hi, int(m.group(3)), m.group(4), it))
    if not cands:
        return None, [], '멀티 정산 도급 항목이 없어요 — 목록에서 골라 주세요'
    outs = [l for l in lines if l.get('kind') == 'product' and (l.get('product_key') or {}).get('category') == 'multi_out']
    hps = [(l.get('product_key') or {}).get('hp') for l in outs]
    hps = [h for h in hps if h]
    n = float(indoor_units(lines))
    if not hps:
        return None, [c[4] for c in cands], '실외기 마력을 몰라 멀티 정산 항목을 고르지 못했어요 — 골라 주세요'
    hp = max(hps)
    # 마력 칸: 범위 안, 없으면 바로 위 칸(7마력 → 8마력 칸)
    ranges = sorted({(c[0], c[1]) for c in cands})
    rng = next((r for r in ranges if r[0] <= hp <= r[1]), None) or next((r for r in ranges if r[0] >= hp), None)
    if rng is None:
        return None, [c[4] for c in cands], f'{_num_txt(hp)}마력에 맞는 멀티 정산 항목이 없어요 — 골라 주세요'
    row = sorted((c for c in cands if (c[0], c[1]) == rng), key=lambda c: (c[3] == '이상', c[2]))
    alts = [c[4] for c in row]
    pick = None
    for lo, hi, cnt, how, it in row:
        if how == '이상' and n >= cnt:
            pick = it
        elif how in ('이하', '기준') and n <= cnt and pick is None:
            pick = it
    note = ''
    if pick is None:
        pick = row[-1][4]
        note = f'실내기 {_num_txt(n)}대에 맞는 칸이 없어 가장 가까운 칸으로 넣었어요 — 맞는지 봐 주세요'
    elif row[0][3] == '기준':
        note = f'도급 표가 \'{row[0][2]}대 기준\' 한 칸뿐이에요 — 실내기 {_num_txt(n)}대면 맞는지 봐 주세요' if n != row[0][2] else ''
    return pick, alts, note


def multi_catalog(conn, brand: str) -> dict:
    """멀티 고르기 — 브랜드의 멀티 실외기·실내기·부속과 최근 받은 값(참고)."""
    prods = _rows(conn.execute("SELECT * FROM est_product WHERE brand=? AND active=1 AND category IN "
                               "('multi_out','multi_in','accessory') ORDER BY category, model, variant", (brand or '',)))
    pr = ep.price_rows(conn, [p['id'] for p in prods])
    items = []
    for p in prods:
        rows = [r for r in pr.get(p['id'], []) if r['status'] == 'confirmed']
        last = max(rows, key=lambda r: (r['received_on'] or '', r['id'])) if rows else None
        hp = product_hp(p)
        items.append({'id': p['id'], 'model': p['model'], 'variant': p.get('variant') or '', 'category': p['category'],
                      'role': ep.MULTI_ROLES.get(p['category'], ''), 'kind': p.get('kind') or '', 'name': _multi_name(p),
                      'hp': hp, 'hp_label': f'{_num_txt(hp)}HP' if hp else '',
                      'last_price': last['price'] if last else None, 'last_on': last['received_on'] if last else '',
                      'last_tier': last['tier'] if last else ''})
    return {'items': items, 'ready': ep.products_ready(conn)}


def received_notes(conn, lines: List[dict]) -> Dict[str, dict]:
    """멀티 받은 줄마다 '지난 값과 견줌'(시안 s3) — {줄 key: {'kind','text'}}. 이 줄이 저장 때 남긴 이력은 빼고 견준다."""
    want = [l for l in lines if l.get('source_type') == 'received' and l.get('source_id') and l.get('vendor_price')]
    if not want:
        return {}
    pr = ep.price_rows(conn, [l['source_id'] for l in want])
    return {l['key']: ep.compare_note(pr.get(l['source_id'], []), l['vendor_price'], exclude_line_id=l.get('id') or -1)
            for l in want}


def clean_source(raw) -> dict:
    """멀티 안의 거래처 견적 사진 정보(화면 → 저장). 비어 있으면 {}."""
    if not raw:
        return {}
    if not isinstance(raw, dict):
        raise QuoteError('잘못된 요청이에요(견적 사진).')
    out = {'vendor': _text(raw.get('vendor'), '거래처', 40), 'received_on': (raw.get('received_on') or '').strip(),
           'valid_until': (raw.get('valid_until') or '').strip(), 'file_ref': _text(raw.get('file_ref'), '사진 이름'),
           'quote_total': None}
    for k, label in (('received_on', '견적 날짜'), ('valid_until', '유효 기한')):
        if out[k] and not re.fullmatch(r'\d{4}-\d{2}-\d{2}', out[k]):
            raise QuoteError(f'{label}은(는) 2026-12-03 처럼 적어 주세요.')
    qt = raw.get('quote_total')
    if qt not in (None, ''):
        out['quote_total'] = est.parse_won(qt, '사진 합계')
    return out


def sync_received_prices(conn, e: dict, oid: int, src: dict, lines: List[dict], ids: Dict[str, int], actor: str) -> int:
    """저장 때 멀티 받은 줄 → 모델별 단가 이력(받은 자료 한 건 = 이 안의 견적 사진). 돌려줌: 이력 줄 수."""
    rec = [l for l in lines if l.get('source_type') == 'received']
    if not rec:
        return 0
    if not src.get('vendor') or not src.get('received_on'):
        raise QuoteError('멀티 견적 사진의 거래처와 견적 날짜를 적어 주세요(받은 단가 이력에 남아요).')
    key = f'estimate:{e["est_no"]}:{oid}'
    row = conn.execute('SELECT id FROM est_price_source WHERE source_key=?', (key,)).fetchone()
    brand = (rec[0].get('product_key') or {}).get('brand') or ''
    if row:
        sid = row[0]
        conn.execute('UPDATE est_price_source SET vendor=?, brand=?, received_on=?, title=?, file_ref=?, quote_total=?, '
                     'valid_until=? WHERE id=?',
                     (src['vendor'], brand, src['received_on'], f'{e["est_no"]} 견적 사진', src.get('file_ref') or '',
                      src.get('quote_total'), src.get('valid_until') or '', sid))
    else:
        sid = conn.execute('INSERT INTO est_price_source (source_key, kind, vendor, brand, received_on, title, file_ref, '
                           'quote_total, valid_until, note, estimate_id, created_by, created_at) '
                           'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)',
                           (key, 'quote_photo', src['vendor'], brand, src['received_on'], f'{e["est_no"]} 견적 사진',
                            src.get('file_ref') or '', src.get('quote_total'), src.get('valid_until') or '',
                            '견적 화면에서 넣음', e['id'], actor, _now())).lastrowid
    for l in rec:
        lid = ids.get(l['key'])
        if not lid:
            continue
        pid = ep.record_line_price(conn, product_id=l['source_id'], estimate_id=e['id'], line_id=lid,
                                   vendor=src['vendor'], price=l['vendor_price'], vat=l.get('vendor_vat'), tier='normal',
                                   received_on=src['received_on'], source_id=sid, qty=l.get('qty'), actor=actor)
        conn.execute('UPDATE estimate_line SET price_id=? WHERE id=?', (pid, lid))
    return len(rec)


def _labor_line(item: Optional[dict], qty, from_key='', rule='', alts=None, note='') -> dict:
    return {'id': None, 'key': _key('w'), 'labor_item_id': item['id'] if item else None,
            'name': item['name'] if item else '', 'spec': (item['spec'] or '') if item else '',
            'unit': (item['unit'] or '') if item else '', 'labor_remark': (item['remark'] or '') if item else '',
            'qty': qty, 'unit_price': item['price'] if item else None, 'amount': None, 'from_line_key': from_key,
            'rule': rule, 'qty_manual': False, 'alt_ids': [a['id'] for a in (alts or [])], 'note': note,
            'price_manual': False, 'item_manual': False}


def suggest_labor_for(items: List[dict], lines: List[dict]) -> List[dict]:
    """판매 줄 → 도급 줄 제안. 설치 줄마다 표준설치 항목 하나, 배관 줄에 배관 도급(배관 m − 15m × 설치 대수).
    드레인은 펌프를 쓸 때만 도급이 붙어(JK AU27) 제안하지 않는다. 철거·도비·앵글·타공 같은 추가 항목은 담당자가 고른다."""
    out: List[dict] = []
    prod = [l for l in lines if l['kind'] == 'product' and l.get('product_key')]
    by_key = {l.get('key'): l for l in lines if l.get('key')}
    inst_lines = [l for l in lines if l.get('item_code') == 'install']
    for i, inst in enumerate(inst_lines):
        p = by_key.get(inst.get('follow_key') or '')
        if p is None or not p.get('product_key'):
            p = prod[i] if i < len(prod) else (prod[0] if prod else None)
        if not p:
            continue
        pk = p['product_key']
        item, alts = install_labor(items, pk['group'], pk.get('direction') or '', pk.get('pyeong'), float(inst['qty'] or 0))
        if item is None:
            out.append(_labor_line(None, inst['qty'], inst['key'], 'per_line', note='맞는 표준설치 도급 항목이 없어요 — 목록에서 골라 주세요'))
            continue
        rule = 'install15' if '15m' in (item['remark'] or '').replace(' ', '') else 'per_line'
        out.append(_labor_line(item, inst['qty'], inst['key'], rule, alts))
    # 배관: 제품 묶음마다 배관 줄이 하나(B 양식) — 도급은 그 묶음 설치 대수만큼 15m 를 뺀다(calc_option).
    for pipe in (l for l in lines if l.get('item_code') == 'pipe'):
        p = by_key.get(pipe.get('follow_key') or '')
        if p is None or not p.get('product_key'):
            p = prod[0] if prod else None
        if p is None:
            continue
        pk = p['product_key']
        size = _gas_size(pk.get('pipe_spec') or '')
        note = ''
        if not size:
            size, note = '15', '배관 굵기를 몰라 15로 넣었어요'
        item = pipe_labor(items, pk['group'], size)
        if item is None:
            item = pipe_labor(items, '천장형', size)
        out.append(_labor_line(item, pipe['qty'], pipe['key'], 'pipe',
                               note=note or ('' if item else '맞는 배관 도급 항목이 없어요 — 목록에서 골라 주세요')))  # note 는 화면 '맞는지 봐 주세요'로
    # 에어가이드: 도급 '에어가이드 상부(소·중·대)' — 안에서 가장 큰 제품 크기로(벽걸이·1팬 소, 40평까지 중, 그 위 대).
    ag = next((l for l in lines if l.get('item_code') == 'air_guide'), None)
    if ag is not None and prod:
        item = air_guide_item(items, prod)
        out.append(_labor_line(item, ag['qty'], ag['key'], 'per_line',
                               note='' if item else '맞는 에어가이드 도급 항목이 없어요 — 목록에서 골라 주세요'))
    # 멀티 공사비: 도급 '멀티 정산(가지관대당10m)' — 실외기 마력·실내기 대수로 고른다(같은 마력 칸의 다른 대수 칸은 바꿔 고르기로)
    ml = next((l for l in lines if l.get('item_code') == 'multi_labor'), None)
    if ml is not None:
        item, alts, note = multi_labor_item(items, lines)
        out.append(_labor_line(item, ml['qty'], ml['key'], 'per_line', alts, note=note))
    return out


def repick_install_labor(items: List[dict], lines: List[dict], labor: List[dict]) -> bool:
    """설치 줄 대수가 바뀌면 그 줄 몫 표준설치 도급 항목을 다시 고른다(1대 '(1대) 당일설치' ↔ 여러 대 '(3대)').
    담당자가 항목을 직접 골랐거나(item_manual) 단가를 직접 고친(price_manual) 줄은 건드리지 않는다. 바꾼 게 있으면 True."""
    if not items:
        return False
    by_key = {l.get('key'): l for l in lines if l.get('key')}
    by_id = {i['id']: i for i in items}
    changed = False
    for w in labor:
        if w.get('rule') not in ('install15', 'per_line') or w.get('item_manual') or w.get('price_manual'):
            continue
        inst = by_key.get(w.get('from_line_key') or '')
        if inst is None or inst.get('item_code') != 'install' or not w.get('labor_item_id'):
            continue
        cur = by_id.get(w['labor_item_id'])
        if cur is None or not str(cur['name']).startswith('천장형'):      # 대수별 단가는 천장형만 있다(도급비 표)
            continue
        p = by_key.get(inst.get('follow_key') or '')
        pk = (p or {}).get('product_key') or {}
        if not pk.get('group'):
            continue
        units = float(inst.get('qty') or 0)
        item, alts = install_labor(items, pk['group'], pk.get('direction') or '', pk.get('pyeong'), units)
        if item is None or item['id'] == w['labor_item_id']:
            continue
        # 지금 항목이 '반대쪽 대수'의 기본 항목일 때만 바꾼다(1대 기본 ↔ 여러 대 기본). 그 밖의 항목은 담당자가 고른 것으로 본다 —
        # item_manual 칸이 생기기 전에 고른 옛 줄('(1대) 2일설치' 등)과 도급비 표가 바뀐 뒤의 저장 줄을 조용히 바꾸지 않게.
        other, _ = install_labor(items, pk['group'], pk.get('direction') or '', pk.get('pyeong'), 1 if units >= 2 else 2)
        if other is None or other['id'] != w['labor_item_id']:
            continue
        w.update(labor_item_id=item['id'], name=item['name'], spec=item['spec'] or '', unit=item['unit'] or '',
                 labor_remark=item['remark'] or '', unit_price=item['price'], alt_ids=[a['id'] for a in alts],
                 rule='install15' if '15m' in (item['remark'] or '').replace(' ', '') else 'per_line')
        changed = True
    return changed


def air_guide_item(items: List[dict], prod: List[dict]) -> Optional[dict]:
    """안의 가장 큰 제품에 맞는 에어가이드 도급 항목(그 제품 공종 먼저, 없으면 아무 공종)."""
    size = air_guide_size(prod)
    if not size:
        return None
    bpk = max(prod, key=lambda l: float((l['product_key'] or {}).get('pyeong') or 0))['product_key']
    trade = _TRADE.get(bpk.get('group'), '천싱')
    return next((i for i in items if i['trade'] == trade and i['name'] == '에어가이드' and (i['spec'] or '') == size), None) \
        or next((i for i in items if i['name'] == '에어가이드' and (i['spec'] or '') == size), None)


def repick_air_guide_labor(items: List[dict], lines: List[dict], labor: List[dict]) -> bool:
    """기기를 더하거나 지워 가장 큰 제품이 바뀌면 에어가이드 도급(상부 소·중·대)을 다시 고른다(12-03 '기기와 수량만 넣으면 완성').
    담당자가 항목을 직접 골랐거나(item_manual) 단가를 직접 고친(price_manual) 줄, '상부' 아닌 항목은 건드리지 않는다. 바꾼 게 있으면 True."""
    if not items:
        return False
    ag = next((l for l in lines if l.get('item_code') == 'air_guide'), None)
    prod = [l for l in lines if l['kind'] == 'product' and l.get('product_key')]
    if ag is None or not prod:
        return False
    want = air_guide_item(items, prod)
    if want is None:
        return False
    changed = False
    for w in labor:
        if w.get('from_line_key') != ag.get('key') or w.get('item_manual') or w.get('price_manual'):
            continue
        if w.get('name') != '에어가이드' or not (w.get('spec') or '').startswith('상부') or w.get('labor_item_id') == want['id']:
            continue
        w.update(labor_item_id=want['id'], name=want['name'], spec=want['spec'] or '', unit=want['unit'] or '',
                 labor_remark=want['remark'] or '', unit_price=want['price'], note='')
        changed = True
    return changed


def calc_with_labor(o: dict, items: List[dict]) -> dict:
    """calc_option + 대수에 맞춘 표준설치 도급·가장 큰 제품에 맞춘 에어가이드 도급 다시 고르기(설치 줄 수량은 calc 가 제품 대수를
    따라 맞춘 뒤라 두 번 계산)."""
    r = calc_option(o)
    a = repick_install_labor(items, r['lines'], r['labor'])
    b = repick_air_guide_labor(items, r['lines'], r['labor'])
    if a or b:
        r = calc_option(r)
    return r


def air_guide_size(prod: List[dict]) -> str:
    """에어가이드 도급 규격 — 안에서 가장 큰 제품: 벽걸이·23평 이하(1팬) '상부 (소)', 40평까지(2팬) '상부 (중)', 그 위 '상부 (대)'."""
    if not prod:
        return ''
    pk = max(prod, key=lambda l: float((l.get('product_key') or {}).get('pyeong') or 0)).get('product_key') or {}
    py = float(pk.get('pyeong') or 0)
    if pk.get('group') == '벽걸이' or py <= 23:
        return '상부 (소)'
    return '상부 (중)' if py <= 40 else '상부 (대)'


# ── 줄 순서(B 양식) ─────────────────────────────────────────────────
_BLOCK_ORDER = ('install', 'drain', 'pipe', 'base')
_SHARED_ORDER = ('electric', 'air_guide', 'equip')


def order_lines(lines: List[dict]) -> List[dict]:
    """B 양식 순서 — 제품마다 [제품, 설치, 드레인, 배관, 받침대] 묶음 → 묶음 밖 시공 줄 → 전기·에어가이드·장비사용료 →
    담당자가 직접 넣은 줄. 같은 자리끼리는 넣은 순서 그대로."""
    keys = {l.get('key') for l in lines if l.get('key')}
    followers: Dict[str, List[dict]] = {}
    for l in lines:
        fk = l.get('follow_key') or ''
        if l['kind'] != 'product' and fk and fk in keys:
            followers.setdefault(fk, []).append(l)
    out: List[dict] = []
    for p in (l for l in lines if l['kind'] == 'product'):
        out.append(p)
        fl = followers.get(p.get('key'), [])
        out += sorted(fl, key=lambda l: _BLOCK_ORDER.index(l['item_code']) if l.get('item_code') in _BLOCK_ORDER else 9)
    placed = {id(l) for l in out}

    def rank(l):
        c = l.get('item_code') or ''
        if c in _BLOCK_ORDER:
            return 0, _BLOCK_ORDER.index(c)
        if c in _SHARED_ORDER:
            return 2, _SHARED_ORDER.index(c)
        if l.get('source_type') == 'manual':
            return 3, 0
        return 1, 0
    return out + sorted((l for l in lines if id(l) not in placed), key=rank)


def follow_qty(lines: List[dict]) -> None:
    """묶음 줄 수량을 제품 대수에 맞춘다(손으로 고친 줄은 그대로). 배관 비고 'Nm 기준'은 수량을 따라 고친다(B AU28)."""
    by_key = {l.get('key'): l for l in lines if l.get('key')}
    for l in lines:
        src = by_key.get(l.get('follow_key') or '')
        if src is None or src is l or l.get('qty_manual') or l.get('qty_rule') not in ('units', 'pipe15'):
            continue
        sq = Decimal(str(src.get('qty') or 0))
        l['qty'] = float(sq * PIPE_DEFAULT_M) if l['qty_rule'] == 'pipe15' else float(sq)
    indoor = indoor_units(lines)
    for l in lines:
        if l.get('qty_manual') or l.get('qty_rule') not in OPTION_QTY_RULES:
            continue
        l['qty'] = float(indoor) if l['qty_rule'] == 'indoor' else float(max(Decimal(0), indoor - 1))
    for l in lines:
        if l.get('item_code') != 'pipe':
            continue
        rm = l.get('remark') or ''
        if not rm or _PIPE_REMARK_RE.match(rm):
            q = l.get('qty') or 0
            l['remark'] = f'{_num_txt(q)}m 기준' if q else ''


# ── 안 계산(순수 함수 — 서버 저장·미리 계산 모두 이것으로) ─────────────
# 옛 코드가 비고(고객 견적서에 찍힘)에 넣던 내부 말 — 읽을 때 '확인할 것'(check_note)으로 옮기거나 뺀다(12-03 총괄 검수)
_INTERNAL_REMARKS = (
    (re.compile(r'^같은 평형 기준가가 없어 가까운 큰 평형 값$'), '같은 평형 설치비가 없어 한 단계 큰 평형 값을 넣었어요'),
    (re.compile(r'^종류×평형 기준가가 없어 종류 하나 값$'), '평형별 설치비가 없어 종류 공통 값을 넣었어요'),
    (re.compile(r'^설치비 기준가가 없어요 — 단가를 넣어 주세요$'), ''),
    (re.compile(r'^\S+에 맞는 모델이 없어요 — 모델을 골라 주세요$'), ''),
    (re.compile(r'^(?:(?P<keep>.+?) · )?브랜드 바꿈 — 모델 확인(?:\(후보 \d+개\))?$'), '브랜드를 바꿔 모델을 새로 골랐어요'),
)


def _move_internal_remark(l: dict) -> None:
    rm = (l.get('remark') or '').strip()
    if not rm:
        return
    for rx, note in _INTERNAL_REMARKS:
        m = rx.match(rm)
        if m:
            l['remark'] = (m.groupdict().get('keep') or '') if m.groupdict() else ''
            if note and not l.get('check_note'):
                l['check_note'] = note
            return


def calc_option(opt: dict) -> dict:
    """안 하나를 다시 계산해 돌려준다(입력 dict 를 바꾸지 않음). 줄 단가는 굳힌 값(vendor_price·base_price)에서.
    돌려줌의 totals: supply·vat·total·cost_*·margin_amount·margin_pct·unknown(마진을 비운 까닭)·incomplete(합계가 덜 된 까닭)."""
    o = dict(opt)
    disc_pct = _pct(o.get('discount_pct'))
    lines = [dict(l) for l in (o.get('lines') or [])]
    labor = [dict(w) for w in (o.get('labor') or [])]
    follow_qty(lines)
    lines = order_lines(lines)
    unknown: List[str] = []
    incomplete: List[str] = []
    checks: List[str] = []
    sums = {'product': Decimal(0), 'material': Decimal(0), 'other': Decimal(0)}
    gross = 0
    for l in lines:
        q = Decimal(str(l.get('qty') or 0))
        if l['kind'] == 'product' and l.get('source_type') in PRODUCT_SOURCES and not l.get('needs_pick'):
            l['base_price'] = est.sale_price(l.get('vendor_price'), disc_pct)
            l['cost_unit'] = est.cost_price(l.get('vendor_price'), None if l.get('vendor_vat') is None else bool(l['vendor_vat']))
        elif l['kind'] == 'product' and l.get('source_type') == 'received':
            # 멀티는 제품 할인율 대신 멀티 판매 단가 규칙(가안)
            l['base_price'] = multi_sale(l.get('vendor_price'), (l.get('product_key') or {}).get('category'))
            l['cost_unit'] = est.cost_price(l.get('vendor_price'), None if l.get('vendor_vat') is None else bool(l['vendor_vat']))
        if not l.get('price_overridden'):
            if l.get('source_type') in PRODUCT_SOURCES + ('sale_rate', 'received'):
                l['unit_price'] = l.get('base_price')
        elif l.get('base_price') is not None and l.get('unit_price') == l.get('base_price'):
            l['price_overridden'] = False
        label = ' '.join(x for x in (l.get('name') or '', l.get('spec') or '') if x) or '이름 없는 줄'
        _move_internal_remark(l)
        if l.get('check_note') and l.get('price_overridden'):
            l['check_note'] = ''                     # 담당자가 단가를 직접 넣었으면 '가까운 값' 안내는 끝
        if l.get('check_note'):
            checks.append(f'{label}: {l["check_note"]}')
        if l.get('needs_pick'):
            l['amount'] = 0
            incomplete.append(f'{label}: 모델을 골라 주세요')
            continue
        if l.get('unit_price') is None:
            l['amount'] = 0
            if q > 0:
                incomplete.append(f'{label}: 단가를 넣어 주세요')
            continue
        l['amount'] = amount_of(l['qty'], l['unit_price'])
        gross += l['amount']
        if q <= 0:
            continue
        ck = l.get('cost_kind') or 'none'
        if ck in sums:
            if l.get('cost_unit') is None:
                if ck == 'product':
                    unknown.append(f'{label}: 제품 원가를 몰라요(거래처 판매가나 VAT 포함 여부가 비어 있음)')
                else:
                    unknown.append(f'{label}: 원가를 넣어 주세요')
            else:
                sums[ck] += q * Decimal(int(l['cost_unit']))
    # 도급 줄 수량 따라가기(설치 줄 수량, 배관 m − 15m × 설치 대수) — 담당자가 손으로 바꾼 수량은 그대로.
    by_key = {l['key']: l for l in lines if l.get('key')}
    # 배관 차감은 설치 도급 수량이 정해진 뒤에 — 먼저 설치 줄 수량부터 따라간다.
    for w in labor:
        src = by_key.get(w.get('from_line_key') or '')
        if src is not None and not w.get('qty_manual') and w.get('rule') in ('install15', 'per_line'):
            w['qty'] = src.get('qty') or 0
    # 15m 차감은 묶음마다 — 배관 줄과 같은 제품을 따르는 설치 도급 수량만(묶음이 없는 옛 줄은 전체 합).
    inst15_by: Dict[str, Decimal] = {}
    for w in labor:
        if w.get('rule') != 'install15':
            continue
        blk = (by_key.get(w.get('from_line_key') or '') or {}).get('follow_key') or ''
        inst15_by[blk] = inst15_by.get(blk, Decimal(0)) + Decimal(str(w.get('qty') or 0))
    inst15_all = sum(inst15_by.values(), Decimal(0))
    cost_labor = Decimal(0)
    for w in labor:
        src = by_key.get(w.get('from_line_key') or '')
        if src is not None and not w.get('qty_manual') and w.get('rule') == 'pipe':
            blk = src.get('follow_key') or ''
            # 묶음이 있으면 그 묶음만 — 벽걸이처럼 설치 도급에 배관이 없는(규칙 per_line) 묶음은 0m 를 뺀다.
            inst15 = inst15_by.get(blk, Decimal(0))      # 옛 줄(묶음 없음)은 묶음 없는 설치 도급끼리('' 묶음)
            w['qty'] = float(max(Decimal(0), Decimal(str(src.get('qty') or 0)) - PIPE_FREE_M * inst15))
        if w.get('unit_price') is None:
            w['amount'] = None
            if (w.get('qty') or 0) > 0 or not w.get('labor_item_id'):
                unknown.append(f'도급 {w.get("name") or "항목"}: 단가가 없어요 — 넣어 주세요')
            continue
        w['amount'] = amount_of(w.get('qty') or 0, w['unit_price'])
        cost_labor += Decimal(w['amount'])
    # 원가가 도급비인 판매 줄은 이어진 도급 줄이 있어야 원가를 안다(드레인은 설치 도급에 들어 있음 — JK AU27, 펌프 쓸 때만 따로).
    # 이어진 줄이 없으면 0으로 치지 않고 '모름' — 담당자가 도급 줄을 잇거나 원가 구분을 '원가 없음'으로 바꾼다.
    linked: dict = {}
    for w in labor:
        if w.get('from_line_key'):
            linked.setdefault(w['from_line_key'], []).append(w)
    for l in lines:
        if (l.get('cost_kind') != 'labor' or (l.get('qty') or 0) <= 0 or l.get('needs_pick')
                or l.get('item_code') == 'drain'):
            continue
        label = ' '.join(x for x in (l.get('name') or '', l.get('spec') or '') if x) or '이름 없는 줄'
        ws = linked.get(l.get('key'))
        if not ws:
            unknown.append(f'{label}: 이어진 도급 줄이 없어요 — 도급 줄을 넣거나 원가 구분을 바꿔 주세요')
            continue
        # 배관 도급은 15m 차감으로 0이 될 수 있다(정상). 그 밖의 이어진 도급이 모두 0개면 원가 0으로 치지 않는다.
        rest = [w for w in ws if w.get('rule') != 'pipe']
        if rest and all((w.get('qty') or 0) <= 0 for w in rest):
            unknown.append(f'{label}: 이어진 도급 줄 수량이 0이에요 — 수량을 넣거나 원가 구분을 바꿔 주세요')
        # 에어가이드 도급 크기(상부 소·중·대)는 안의 가장 큰 제품을 따른다 — 제품을 더하거나 지워 어긋나면 '모름'
        if l.get('item_code') == 'air_guide':
            want = air_guide_size([x for x in lines if x['kind'] == 'product' and x.get('product_key')])
            have_sz = [(w.get('spec') or '') for w in ws if w.get('name') == '에어가이드' and (w.get('spec') or '').startswith('상부')]
            if want and have_sz and want not in have_sz:
                unknown.append(f'{label}: 도급 크기가 제품과 달라요 — 가장 큰 제품에는 \'에어가이드 {want}\'가 맞아요')
    disc_amt = est.parse_won(o.get('discount_amount') or 0, '합계 할인') or 0
    supply = gross - disc_amt
    vat = _won(Decimal(supply) / 10)
    totals = {'gross': gross, 'discount_amount': disc_amt, 'supply': supply, 'vat': vat, 'total': supply + vat,
              'cost_product': _won(sums['product']), 'cost_material': _won(sums['material']),
              'cost_labor': _won(cost_labor), 'cost_other': _won(sums['other']),
              'unknown': list(dict.fromkeys(unknown)), 'incomplete': list(dict.fromkeys(incomplete)),
              'checks': list(dict.fromkeys(checks)),
              'amount_text': amount_text(supply), 'notes': form_notes(lines)}
    cost_total = totals['cost_product'] + totals['cost_material'] + totals['cost_labor'] + totals['cost_other']
    totals['cost_total'] = cost_total
    if unknown or incomplete or supply <= 0:
        totals['margin_amount'] = None
        totals['margin_pct'] = None
        if supply <= 0 and not unknown and not incomplete:
            totals['unknown'] = ['공급가가 0원이라 마진을 계산하지 않았어요']
    else:
        totals['margin_amount'] = supply - cost_total
        totals['margin_pct'] = float((Decimal(supply - cost_total) * 100 / Decimal(supply)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))
    totals['margin_warn'] = totals['margin_pct'] is not None and totals['margin_pct'] < MARGIN_WARN_PCT
    totals['discount_warn'] = disc_pct > DISCOUNT_WARN_PCT
    o['discount_pct'] = disc_pct
    o['discount_amount'] = disc_amt
    o['lines'] = lines
    o['labor'] = labor
    o['totals'] = totals
    if not o.get('title_manual'):
        o['title'] = auto_title(lines)
    return o


def auto_title(lines: List[dict]) -> str:
    """견적명 '{브랜드} {종류} 설치 공사의 건 (N대)'(B 양식). 제품이 없으면 '냉난방기 설치 공사의 건'."""
    prod = [l for l in lines if l['kind'] == 'product' and (l.get('qty') or 0) > 0]
    if not prod:
        return '냉난방기 설치 공사의 건'
    brands = list(dict.fromkeys((l.get('product_key') or {}).get('brand') or '' for l in prod))
    # 멀티(12-03): '{브랜드} 시스템 냉난방기 설치 공사의 건 (실내기 N대)' — 실외기·부속은 대수에 넣지 않는다
    multi = [l for l in prod if ((l.get('product_key') or {}).get('category') or 'single') != 'single']
    single = [l for l in prod if l not in multi]
    if multi:
        n_in = sum((Decimal(str(l.get('qty') or 0)) for l in multi
                    if (l.get('product_key') or {}).get('category') == 'multi_in'), Decimal(0))
        kinds = list(dict.fromkeys(_product_name((l.get('product_key') or {}).get('group') or '',
                                                 bool((l.get('product_key') or {}).get('cool'))) for l in single))
        kinds.append('시스템 냉난방기')
        brand = brands[0] if len(brands) == 1 and brands[0] else ''
        n = n_in + sum((Decimal(str(l.get('qty') or 0)) for l in single), Decimal(0))
        n_txt = f'{int(n)}' if n == int(n) else f'{n.normalize()}'
        cnt = f'실내기 {n_txt}대' if not single else f'{n_txt}대'
        return f'{brand + " " if brand else ""}{" / ".join(kinds)} 설치 공사의 건 ({cnt})'
    n = sum(Decimal(str(l.get('qty') or 0)) for l in prod)
    n_txt = f'{int(n)}' if n == int(n) else f'{n.normalize()}'
    brand = brands[0] if len(brands) == 1 and brands[0] else ''
    # B 양식: 종류가 여럿이면 ' / '로 잇는다('삼성 천장형 냉난방기 / 스탠드 냉방기 설치 공사의 건 (2대)'). 냉방 전용은 '냉방기'.
    kinds = list(dict.fromkeys(_product_name((l.get('product_key') or {}).get('group') or '',
                                             bool((l.get('product_key') or {}).get('cool'))) for l in prod))
    kind = ' / '.join(kinds) if kinds else '냉난방기'
    return f'{brand + " " if brand else ""}{kind} 설치 공사의 건 ({n_txt}대)'


_DIGITS = '영일이삼사오육칠팔구'


def won_korean(n: int) -> str:
    """엑셀 NUMBERSTRING(n, 1)과 같은 한글 금액 — 2,490,000 → '이백사십구만', 12,345 → '일만이천삼백사십오'."""
    n = int(n)
    if n == 0:
        return '영'
    neg, n = n < 0, abs(n)
    parts, i = [], 0
    while n > 0:
        chunk, n = n % 10000, n // 10000
        if chunk:
            s = ''.join(_DIGITS[chunk // 10 ** j % 10] + ('', '십', '백', '천')[j]
                        for j in range(3, -1, -1) if chunk // 10 ** j % 10)
            parts.append(s + ('', '만', '억', '조', '경')[i])
        i += 1
    return ('마이너스 ' if neg else '') + ''.join(reversed(parts))


def amount_text(supply: int) -> str:
    """B 양식 금액 칸 '일금 이백사십구만 원정 (VAT별도)'."""
    return f'일금 {won_korean(supply)} 원정 (VAT별도)'


def form_lines(o: dict) -> List[dict]:
    """고객용 내역 줄(B 양식 '세부 내역' 그대로 — 번호·품명·규격·수량·단위·단가·금액·비고, 마지막에 할인 줄).
    o 는 calc_option 을 거친 안. 2단계 내보내기(PDF·엑셀)가 이 줄을 그대로 쓴다."""
    out = []
    for l in o.get('lines') or []:
        out.append({'no': len(out) + 1, 'name': l.get('name') or '', 'spec': l.get('spec') or '', 'qty': l.get('qty') or 0,
                    'unit': l.get('unit') or '', 'unit_price': l.get('unit_price'), 'amount': l.get('amount') or 0,
                    'remark': l.get('remark') or ''})
    disc = int(o.get('discount_amount') or 0)
    out.append({'no': len(out) + 1, 'name': o.get('discount_label') or '할인', 'spec': 'NEGO', 'qty': 1, 'unit': '식',
                'unit_price': -disc if disc else 0, 'amount': -disc if disc else 0, 'remark': '현장 확인 후 협의'})
    return out


def form_notes(lines: List[dict]) -> List[str]:
    """견적서 꼬리 문구. 전기공사 줄(수량 > 0)이 있으면 '전기 공사 포함', 지웠거나 0이면 '전기 공사 미포함'."""
    has_elec = any(l.get('item_code') == 'electric' and float(l.get('qty') or 0) > 0 for l in lines or [])
    n = list(FORM['notes'])
    return n[:1] + ['전기 공사 포함' if has_elec else '전기 공사 미포함'] + n[1:]


# ── 브랜드 바꾸기(안 복사 뒤 같은 구성으로) ─────────────────────────
def switch_brand(conn, opt: dict, brand: str) -> dict:
    """제품 줄을 다른 브랜드의 같은 종류·방향·평형(전기 같으면 우선) 모델로 바꾼다. 여럿이면 거래처 판매가가 가장 낮은 것
    (가장 기본형)을 고르고 비고에 '브랜드 바꿈 — 모델 확인'을 남긴다. 맞는 모델이 없으면 그 줄은 '모델 고르기 필요'.
    시공·자재 줄은 종류·평형이 같아 그대로 둔다. 단가는 그 브랜드의 지금 단가(모델별 받은 단가)."""
    cat = catalog(conn, brand)
    if not cat['items']:
        raise QuoteError(f'{brand} 제품 단가가 없어요.')
    o = json.loads(json.dumps(opt))
    o['brand'] = brand
    o['price_book_ids'] = []
    if o.get('discount_pct') in (None, ''):
        o['discount_pct'] = est.DEFAULT_DISCOUNT_PCT
    for l in o.get('lines') or []:
        if l['kind'] != 'product' or not l.get('product_key'):
            continue
        pk = l['product_key']
        if (pk.get('category') or 'single') != 'single':
            continue                                   # 멀티 줄은 거래처 견적 사진 값이라 브랜드를 바꿔 고르지 않는다
        cands = [i for i in cat['items'] if i['group'] == pk.get('group') and i['cool'] == pk.get('cool')
                 and (i['direction'] or '') == (pk.get('direction') or '') and i['pyeong'] == pk.get('pyeong')]
        same_phase = [i for i in cands if i['phase'] == (pk.get('phase') or '')] if pk.get('phase') else []
        cands = same_phase or cands
        l['id'] = None
        if not cands:
            l.update(needs_pick=True, spec='', unit_price=None, base_price=None, vendor_price=None, vendor_vat=None,
                     cost_unit=None, source_id=None, price_id=None,
                     name=_product_name(pk.get('group') or '', bool(pk.get('cool'))),
                     remark='', check_note='')                   # '모델을 골라 주세요'는 needs_pick 이 띄운다
            l['product_key'] = dict(pk, brand=brand, product_id=None, price_id=None, model='')
            continue
        pick = sorted(cands, key=lambda i: (i['vendor_price'] is None, i['vendor_price'] or 0))[0]
        prod = ep.get_product(conn, pick['id'])
        price = ep.get_price_row(conn, pick['price_id']) if pick['price_id'] else None
        nl = product_line(prod, _price_view(price), l.get('qty') or 0, o.get('discount_pct'))
        nl['key'] = l['key']
        nl['check_note'] = '브랜드를 바꿔 모델을 새로 골랐어요' + (f'(같은 조건 모델 {len(cands)}개 중 가장 싼 것)' if len(cands) > 1 else '')
        l.clear()
        l.update(nl)
    for w in o.get('labor') or []:
        w['id'] = None
    o['title_manual'] = False
    return calc_option(o)


def _price_view(row: Optional[dict], fallback: str = '') -> Optional[dict]:
    """이력 줄 → choose_price 와 같은 모양."""
    if not row:
        return None
    return {'price_id': row['id'], 'price': row['price'], 'vat': row['vat'], 'tier': row['tier'],
            'received_on': row['received_on'], 'vendor': row['vendor'], 'fallback': fallback}


# ── 화면에서 온 안 정리(검증) ─────────────────────────────────────────
def _bool(v) -> bool:
    return v in (True, 1, '1', 'true', 'True')


def _clean_line(raw: dict, stored: Optional[dict], conn, rates_by_id: Dict[int, dict]) -> dict:
    """화면에서 온 줄 하나 → 저장할 줄. 이미 저장된 줄(stored)은 굳힌 값(거래처 판매가·기준가·출처)을 DB 값으로 쓴다.
    새 줄이 단가표·기준가에서 왔으면 지금 그 값을 읽어 굳힌다(화면이 보낸 단가를 그대로 믿지 않음)."""
    if not isinstance(raw, dict):
        raise QuoteError('잘못된 요청이에요(줄).')
    kind = raw.get('kind') or 'other'
    if kind not in LINE_KINDS:
        raise QuoteError('줄 구분이 잘못됐어요.')
    ck = raw.get('cost_kind') or 'none'
    if ck not in COST_KINDS:
        raise QuoteError('원가 구분이 잘못됐어요.')
    l = _blank_line(key=_text(raw.get('key') or _key(), '줄 키', 40), kind=kind,
                    item_code=_text(raw.get('item_code'), '항목 코드', 40), name=_text(raw.get('name'), '품명'),
                    spec=_text(raw.get('spec'), '규격'), qty=_qty(raw.get('qty')), unit=_text(raw.get('unit'), '단위', 20),
                    remark=_text(raw.get('remark'), '비고'), cost_kind=ck, needs_pick=_bool(raw.get('needs_pick')),
                    price_overridden=_bool(raw.get('price_overridden')), cost_manual=_bool(raw.get('cost_manual')),
                    follow_key=_text(raw.get('follow_key'), '따라갈 줄', 40), qty_rule=raw.get('qty_rule') or '',
                    qty_manual=_bool(raw.get('qty_manual')), check_note=_text(raw.get('check_note'), '확인할 말'))
    if l['qty_rule'] not in QTY_RULES:
        raise QuoteError('수량 규칙이 잘못됐어요.')
    if not l['follow_key'] and l['qty_rule'] not in OPTION_QTY_RULES:
        l['qty_rule'] = ''
    l['id'] = stored['id'] if stored else None
    up = raw.get('unit_price')
    l['unit_price'] = None if up is None or up == '' else est.parse_won(up, '단가', allow_negative=True)
    cu = raw.get('cost_unit')
    l['cost_unit'] = None if cu is None or cu == '' else est.parse_won(cu, '원가')
    src_type = raw.get('source_type') or 'manual'
    if (stored and stored['source_type'] == 'received') or (not stored and src_type == 'received'):
        # 멀티 — 거래처 견적 사진에서 담당자가 넣은 받은 단가. 값은 화면(사람)이 준 것이라 저장 뒤에도 고칠 수 있다.
        # 제품은 DB 에서 다시 읽어 확인한다(멀티 실외기·실내기·부속만).
        prod = ep.get_product(conn, raw.get('source_id'))
        if not prod or prod['category'] not in MULTI_CATS:
            raise QuoteError(f'{l["spec"] or "멀티 줄"}: 멀티 모델을 찾지 못했어요. 다시 골라 주세요.')
        vp = est.parse_won(raw.get('vendor_price'), f'{prod["model"]} 받은 단가')
        if vp is None or vp <= 0:
            raise QuoteError(f'{prod["model"]}: 받은 단가를 넣어 주세요.')
        vat = raw.get('vendor_vat')
        vat = 0 if vat in (0, False, '0') else 1
        fresh = multi_line(prod, vp, vat, l['qty'])
        for k in ('source_type', 'source_id', 'vendor_price', 'vendor_vat', 'product_key', 'kind', 'cost_kind'):
            l[k] = fresh[k]
        l['name'] = l['name'] or fresh['name']
        l['spec'] = l['spec'] or fresh['spec']
        l['price_id'] = stored.get('price_id') if stored else None
        l['rate_candidate'] = False
        l['follow_key'], l['qty_rule'], l['needs_pick'] = '', '', False
        return l
    if stored:
        for k in ('source_type', 'source_id', 'vendor_price', 'vendor_vat', 'base_price', 'rate_candidate', 'price_id'):
            l[k] = stored.get(k)
        l['rate_candidate'] = False                  # 후보·확정 상태 없앰(12-03) — 옛 줄의 표시도 끈다
        l['product_key'] = json.loads(stored['product_key']) if stored['product_key'] else None
        if stored['source_type'] != 'manual':
            l['kind'] = stored['line_kind']         # 단가표·기준가에서 온 줄은 구분을 바꾸지 않는다
        if stored['needs_pick'] and not l['needs_pick'] and stored['source_type'] not in PRODUCT_SOURCES:
            l['needs_pick'] = True          # 고르기 필요 줄은 모델을 고른 새 줄로만 풀린다
    elif src_type == 'product' and not l['needs_pick']:
        # 새 줄 — 화면이 보낸 단가를 믿지 않고 제품·받은 단가 이력에서 다시 읽어 굳힌다
        prod = ep.get_product(conn, raw.get('source_id'))
        if not prod or not prod['active']:
            raise QuoteError(f'{l["spec"] or "제품"}: 쓸 수 없는 모델이에요. 다시 골라 주세요.')
        pid = raw.get('price_id')
        price = None
        if pid not in (None, ''):
            row = ep.get_price_row(conn, pid)
            if not row or row['product_id'] != prod['id'] or row['status'] != 'confirmed':
                raise QuoteError(f'{prod["model"]}: 고른 단가를 찾지 못했어요. 다시 골라 주세요.')
            price = _price_view(row)
        fresh = product_line(prod, price, l['qty'], est.DEFAULT_DISCOUNT_PCT)
        for k in ('source_type', 'source_id', 'vendor_price', 'vendor_vat', 'product_key', 'price_id'):
            l[k] = fresh[k]
        if not l['name']:
            l['name'] = fresh['name']
        l['spec'] = l['spec'] or fresh['spec']
        l['kind'] = 'product'
        l['cost_kind'] = 'product'
    elif src_type == 'price_item' and not l['needs_pick']:
        raise QuoteError(f'{l["spec"] or "제품"}: 예전 단가표 줄이에요. 기기 칸에서 다시 골라 주세요.')
    elif src_type == 'sale_rate':
        r = rates_by_id.get(raw.get('source_id')) if raw.get('source_id') is not None else None
        if r is None:
            raise QuoteError(f'{l["name"] or "줄"}: 판매 기준가를 찾지 못했어요. 다시 넣어 주세요.')
        l.update(source_type='sale_rate', source_id=r['id'], base_price=r['price'], rate_candidate=False)
        if ck == 'material' and not l['cost_manual'] and r.get('cost_vat_incl') is not None:
            l['cost_unit'] = est.cost_price(r['cost_vat_incl'], True)
    else:
        l['source_type'] = 'manual'
        if src_type in PRODUCT_SOURCES and l['needs_pick']:
            pk = raw.get('product_key')
            l['product_key'] = pk if isinstance(pk, dict) else None
            l['kind'] = 'product'
            l['cost_kind'] = 'product'
    if l['kind'] == 'product' and l['source_type'] in PRODUCT_SOURCES:
        l['cost_kind'] = 'product'
    if l['source_type'] == 'manual':
        l['price_overridden'] = False
        l['base_price'] = None
    if l['unit_price'] is None and l['source_type'] == 'manual' and l['qty'] > 0 and not l['needs_pick']:
        pass        # 단가 빈 직접 줄 — calc 가 '단가를 넣어 주세요'로 합계 미완성 표시
    return l


def _clean_labor(raw: dict, labor_by_id: Dict[int, dict], stored: Optional[dict]) -> dict:
    if not isinstance(raw, dict):
        raise QuoteError('잘못된 요청이에요(도급 줄).')
    w = {'id': stored['id'] if stored else None, 'key': _text(raw.get('key') or _key('w'), '줄 키', 40),
         'qty': _qty(raw.get('qty'), '도급 수량'), 'from_line_key': _text(raw.get('from_line_key'), '연결', 40),
         'rule': raw.get('rule') or '', 'qty_manual': _bool(raw.get('qty_manual')), 'note': _text(raw.get('note'), '메모'),
         'alt_ids': [int(x) for x in (raw.get('alt_ids') or []) if str(x).isdigit()][:20]}
    if w['rule'] not in LABOR_RULES:
        raise QuoteError('도급 줄 규칙이 잘못됐어요.')
    lid = raw.get('labor_item_id')
    if lid not in (None, ''):
        try:
            lid = int(lid)
        except (TypeError, ValueError):
            raise QuoteError('도급 항목이 잘못됐어요.')
        it = labor_by_id.get(lid)
        if it is None:
            raise QuoteError('도급비 목록에 없는 항목이에요. 다시 골라 주세요.')
        same = stored is not None and stored['labor_item_id'] == lid
        w.update(labor_item_id=lid, name=it['name'], spec=it['spec'] or '', unit=it['unit'] or '',
                 labor_remark=it['remark'] or '', item_manual=_bool(raw.get('item_manual')), price_manual=False,
                 # 단가도 그때 값으로 굳힌다 — 이미 저장한 같은 항목은 저장 때 값 그대로
                 unit_price=stored['unit_price'] if same and not stored.get('price_manual') else it['price'])
        if it['price'] is None and raw.get('unit_price') not in (None, ''):
            w['unit_price'] = est.parse_won(raw.get('unit_price'), '도급 단가', allow_negative=True)
        elif it['price'] is not None:
            # 기준보다 더(또는 덜) 줘야 할 때 담당자가 고친 단가 — 이 견적에만. 도급비 기준표(est_labor_item)는 그대로.
            # 표시가 없어도 저장 때 굳힌 값과 다른 단가가 오면 받는다(굳힌 값이 옛 기준가일 때 지금 기준가를 넣는 경우).
            up = raw.get('unit_price')
            sent = None if up in (None, '') else est.parse_won(up, '도급 단가', allow_negative=True)
            if _bool(raw.get('price_manual')) and sent is None:
                raise QuoteError(f'도급 {it["name"]}: 고친 단가를 넣어 주세요(기준 단가로 되돌리려면 [기준 단가로]).')
            if sent is not None and (_bool(raw.get('price_manual')) or (same and sent != w['unit_price'])):
                if sent <= 0:
                    raise QuoteError(f'도급 {it["name"]}: 단가는 0원보다 커야 해요. 이 도급을 빼려면 줄을 지워 주세요.')
                w['unit_price'] = sent
                w['price_manual'] = sent != it['price']
    else:
        w.update(labor_item_id=None, name=_text(raw.get('name'), '도급 품명'), spec=_text(raw.get('spec'), '도급 규격'),
                 unit=_text(raw.get('unit'), '단위', 20), labor_remark='')
        up = raw.get('unit_price')
        w['unit_price'] = None if up in (None, '') else est.parse_won(up, '도급 단가', allow_negative=True)
        w.update(price_manual=False, item_manual=False)
    return w


# ── 만들기·읽기·저장 ─────────────────────────────────────────────────
EST_NO_RE = re.compile(r'^E-\d{4}-\d{4,}$')


def _next_no(conn, now: datetime) -> str:
    prefix = f'E-{now.strftime("%y%m")}-'
    r = conn.execute('SELECT est_no FROM estimate WHERE est_no LIKE ? ORDER BY length(est_no) DESC, est_no DESC LIMIT 1',
                     (prefix + '%',)).fetchone()
    n = int(r[0].rsplit('-', 1)[1]) + 1 if r else 1
    return f'{prefix}{n:04d}'


def create(user: dict, me_initial: str, fields: dict, client_token: str) -> dict:
    """새 견적 + 빈 1안. 같은 client_token 이면 새로 만들지 않고 처음 만든 견적을 돌려준다(두 번 누름)."""
    token = _text(client_token, '요청', 64)
    if not token or not re.fullmatch(r'[A-Za-z0-9_-]{8,64}', token):
        raise QuoteError('잘못된 요청이에요(새로 고친 뒤 다시 해 주세요).')
    actor = (user.get('name') or user.get('email') or '').strip()
    with _wconn() as conn:
        r = conn.execute('SELECT est_no, status FROM estimate WHERE client_token=?', (token,)).fetchone()
        if r:
            if r[1] == DELETED:                     # 두 번 누름으로 돌아왔는데 그사이 지운 견적 — 지운 번호로 보내지 않는다
                raise QuoteError('그 견적은 지워졌어요. 새로 고친 뒤 다시 만들어 주세요.')
            return {'est_no': r[0], 'created': False}
        now = datetime.now()
        at = now.strftime('%Y-%m-%d %H:%M:%S')
        est_no = _next_no(conn, now)
        owner = me_initial
        if _admin(user) and fields.get('owner_initial'):
            owner = _text(fields.get('owner_initial'), '담당', 8).upper()
        staff = default_staff(conn, owner)
        cur = conn.execute(
            'INSERT INTO estimate (est_no, client_token, lead_no, customer, contact, site_address, owner_initial, status, '
            'drive_folder_id, attn, staff_name, staff_phone, created_by, created_by_email, created_at, updated_by, updated_at) '
            'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (est_no, token, _text(fields.get('lead_no'), '리드 번호', 20), _text(fields.get('customer'), '고객'),
             _text(fields.get('contact'), '연락처', 40), _text(fields.get('site_address'), '현장 주소'), owner, 'draft',
             _text(fields.get('drive_folder_id'), '폴더', 100), _text(fields.get('attn'), '수신자', 40),
             staff['name'], staff['phone'], actor, (user.get('email') or '').lower(), at, actor, at))
        eid = cur.lastrowid
        brands = brand_list(conn)
        brand = fields.get('brand') if fields.get('brand') in brands else ('LG' if 'LG' in brands else next(iter(brands), ''))
        conn.execute('INSERT INTO estimate_option (estimate_id, group_no, rev, sort, label, title, brand, price_book_ids, '
                     'discount_pct, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?)',
                     (eid, 1, 1, 1, '1안', auto_title([]), brand, '[]', est.DEFAULT_DISCOUNT_PCT, at, at))
        _event(conn, eid, actor, 'create', {'lead_no': fields.get('lead_no') or '', 'owner': owner}, at=at)
    return {'est_no': est_no, 'created': True}


def _load(conn, est_no: str) -> Tuple[dict, List[dict], List[dict], List[dict]]:
    rows = _rows(conn.execute('SELECT * FROM estimate WHERE est_no=?', (est_no,)))
    if not rows:
        raise LookupError('없는 견적이에요.')
    e = rows[0]
    _not_deleted(e)
    opts = _rows(conn.execute('SELECT * FROM estimate_option WHERE estimate_id=? ORDER BY sort, id', (e['id'],)))
    ids = [o['id'] for o in opts] or [0]
    q = ','.join('?' * len(ids))
    lines = _rows(conn.execute(f'SELECT * FROM estimate_line WHERE option_id IN ({q}) ORDER BY seq, id', ids))
    labor = _rows(conn.execute(f'SELECT * FROM estimate_labor_line WHERE option_id IN ({q}) ORDER BY seq, id', ids))
    return e, opts, lines, labor


def row_access(est_no: str) -> dict:
    """권한 판단용 머리 줄만."""
    with _conn() as conn:
        rows = _rows(conn.execute('SELECT id, est_no, owner_initial, created_by_email, status, deleted_by, deleted_at '
                                  'FROM estimate WHERE est_no=?', (est_no,)))
    if not rows:
        raise LookupError('없는 견적이에요.')
    _not_deleted(rows[0])
    return rows[0]


def _not_deleted(e: dict) -> None:
    if e.get('status') == DELETED:
        who = ' '.join(x for x in ((e.get('deleted_at') or '')[:16], e.get('deleted_by') or '') if x)
        raise LookupError(f'지운 견적이에요({who}). 목록에서 다른 견적을 열어 주세요.' if who else
                          '지운 견적이에요. 목록에서 다른 견적을 열어 주세요.')


def delete_block_reason(e: dict, opts: List[dict]) -> str:
    """견적을 지울 수 없는 까닭(지울 수 있으면 ''). 지울 수 있는 것은 아직 아무 데도 쓰이지 않은 초안뿐.
    리드 번호는 막지 않는다 — 견적이 리드를 가리킬 뿐 리드 쪽은 견적을 모른다(지워도 리드는 그대로)."""
    if e.get('status') != 'draft':
        return f"'{STATUS.get(e.get('status'), e.get('status'))}' 상태인 견적은 지울 수 없어요. 작성 중인 견적만 지울 수 있어요."
    if e.get('confirmed_option_id') or (e.get('project_code') or '').strip():
        return '확정했거나 공사에 이어진 견적이라 지울 수 없어요.'
    if any(o.get('exported_at') or o.get('locked') for o in opts):
        return '고객에게 내보낸 안이 있어 지울 수 없어요. 상태를 \'취소\'로 바꿔 주세요.'
    return ''


def _line_view(l: dict) -> dict:
    return {'id': l['id'], 'key': l['line_key'] or f'db{l["id"]}', 'kind': l['line_kind'], 'item_code': l['item_code'],
            'name': l['name'], 'spec': l['spec'], 'qty': l['qty'], 'unit': l['unit'], 'unit_price': l['unit_price'],
            'base_price': l['base_price'], 'price_overridden': bool(l['price_overridden']), 'amount': l['amount'],
            'cost_kind': l['cost_kind'], 'cost_unit': l['cost_unit'], 'cost_manual': bool(l['cost_manual']),
            'source_type': l['source_type'], 'source_id': l['source_id'], 'rate_candidate': False,
            'vendor_price': l['vendor_price'], 'vendor_vat': l['vendor_vat'],
            'product_key': json.loads(l['product_key']) if l['product_key'] else None,
            'needs_pick': bool(l['needs_pick']), 'remark': l['remark'], 'follow_key': l['follow_key'] or '',
            'qty_rule': l['qty_rule'] or '', 'qty_manual': bool(l['qty_manual']), 'price_id': l.get('price_id'),
            'check_note': l.get('check_note') or ''}


def _labor_view(w: dict) -> dict:
    return {'id': w['id'], 'key': w['line_key'] or f'dbw{w["id"]}', 'labor_item_id': w['labor_item_id'], 'name': w['name'],
            'spec': w['spec'], 'unit': w['unit'], 'labor_remark': w['labor_remark'], 'qty': w['qty'],
            'unit_price': w['unit_price'], 'amount': w['amount'], 'from_line_key': w['from_line_key'], 'rule': w['rule'],
            'qty_manual': bool(w['qty_manual']), 'alt_ids': json.loads(w['alt_ids'] or '[]'), 'note': w['note'],
            'price_manual': bool(w.get('price_manual')), 'item_manual': bool(w.get('item_manual'))}


def _source_view(raw) -> dict:
    try:
        v = json.loads(raw) if raw else {}
    except ValueError:
        logger.warning(f'[견적서] 멀티 견적 사진 칸을 읽지 못함: {raw!r:.80}')
        v = {}
    return v if isinstance(v, dict) else {}


def _option_view(o: dict, lines: List[dict], labor: List[dict]) -> dict:
    v = {'id': o['id'], 'label': o['label'], 'title': o['title'], 'title_manual': bool(o['title_manual']), 'brand': o['brand'],
         'price_book_ids': json.loads(o['price_book_ids'] or '[]'), 'discount_pct': o['discount_pct'],
         'discount_amount': o['discount_amount'], 'discount_label': o['discount_label'], 'rev': o['rev'],
         'locked': bool(o['locked']), 'multi_source': _source_view(o.get('multi_source')),
         'lines': [_line_view(l) for l in lines if l['option_id'] == o['id']],
         'labor': [_labor_view(w) for w in labor if w['option_id'] == o['id']]}
    return calc_option(v)


def delete(est_no: str, version, user: dict) -> dict:
    """견적 한 건 지우기(숨김). 줄·안은 그대로 두고 status='deleted' — 번호는 결번으로 남고 다시 쓰지 않는다
    (_next_no 가 지운 번호도 센다). 누가·언제·무엇을 지웠는지 estimate_event 'delete' 에 남긴다."""
    try:
        ver = int(version)
    except (TypeError, ValueError):
        raise QuoteError('잘못된 요청이에요(새로 고친 뒤 다시 해 주세요).')
    actor = (user.get('name') or user.get('email') or '').strip()
    with _wconn() as conn:
        e, opts, _l, _w = _load(conn, est_no)
        if e['_version'] != ver:
            raise StaleQuote('다른 곳에서 먼저 저장했어요. 새로 고쳐 바뀐 내용을 본 뒤 다시 지워 주세요.')
        why = delete_block_reason(e, opts)
        if why:
            raise QuoteError(why)
        at = _now()
        cur = conn.execute('UPDATE estimate SET status=?, deleted_by=?, deleted_at=?, updated_by=?, updated_at=?, '
                           '_version=_version+1 WHERE id=? AND _version=?',
                           (DELETED, actor, at, actor, at, e['id'], ver))
        if cur.rowcount != 1:
            raise StaleQuote('다른 곳에서 먼저 저장했어요. 새로 고쳐 바뀐 내용을 본 뒤 다시 지워 주세요.')
        first = opts[0] if opts else {}
        _event(conn, e['id'], actor, 'delete',
               {'est_no': est_no, 'customer': e['customer'], 'lead_no': e['lead_no'], 'owner': e['owner_initial'],
                'options': len(opts), 'title': first.get('title', ''), 'total': first.get('total', 0)}, at=at)
    logger.info(f'[견적서] {est_no} 지움 — {actor} ({e["customer"] or "고객 없음"}, 리드 {e["lead_no"] or "-"})')
    return {'est_no': est_no, 'deleted': True}


def newer_prices(conn, lines: List[dict]) -> Dict[int, dict]:
    """저장된 제품 줄 중 같은 모델에 더 새 '확인함' 단가가 있는 줄 → {줄 id: {'price_id','price','received_on','tier'}}.
    견적 금액은 자동으로 바꾸지 않는다 — 화면이 '새 단가 있음 · a → b [새 단가로]'만 보인다(구조안 2-4)."""
    want = [l for l in lines if l.get('source_type') == 'product' and l.get('source_id') and not l.get('needs_pick')]
    if not want:
        return {}
    pr = ep.price_rows(conn, [l['source_id'] for l in want])
    brands = {r[0]: r[1] for r in conn.execute(
        f'SELECT id, brand FROM est_product WHERE id IN ({",".join("?" * len(pr))})', list(pr))} if pr else {}
    out = {}
    for l in want:
        pk = json.loads(l['product_key']) if l.get('product_key') else {}
        if (pk.get('category') or 'single') != 'single':
            continue                    # 멀티 줄은 그 견적 사진 값 — '새 단가'로 바꾸라고 하지 않는다
        cur = ep.choose_price(pr.get(l['source_id'], []), brands.get(l['source_id'], ''), pk.get('tier') or 'normal')
        if cur and cur['price_id'] != l.get('price_id') and cur['price'] != l.get('vendor_price') \
                and (cur['received_on'] or '') >= (pk.get('received_on') or ''):
            out[l['id']] = {'price_id': cur['price_id'], 'price': cur['price'], 'received_on': cur['received_on'],
                            'tier': cur['tier'], 'old': l.get('vendor_price')}
    return out


def get(est_no: str) -> dict:
    with _conn() as conn:
        e, opts, lines, labor = _load(conn, est_no)
        bas = basis(conn)
        newer = newer_prices(conn, lines)
        bank = bank_info(conn, e)
        bank_all = {k: bank_info(conn, dict(e, supplier_entity=k)) for k in BANK_ENTITIES}
        events = _rows(conn.execute('SELECT actor, at, action, detail FROM estimate_event WHERE estimate_id=? '
                                    'ORDER BY id DESC LIMIT 50', (e['id'],)))
    e = dict(e)
    e['status_label'] = STATUS.get(e['status'], e['status'])
    e['staff_phone'] = staff_phone_text(e.get('staff_phone'))
    e.pop('client_token', None)
    for ev in events:
        try:
            ev['detail'] = json.loads(ev['detail'] or '{}')
        except ValueError:
            ev['detail'] = {}
    views = [_option_view(o, lines, labor) for o in opts]
    with _conn() as conn:
        notes = received_notes(conn, [l for v in views for l in v['lines']])
    for v in views:
        for l in v['lines']:
            if l.get('id') in newer:
                l['newer'] = newer[l['id']]
            if l.get('key') in notes:
                l['compare'] = notes[l['key']]
    e['bank'] = bank
    e['supplier'] = supplier_info(e)
    # 공급 법인을 화면에서 바꾸면 저장 전에도 그 법인 계좌가 보이게 두 법인 값을 함께 준다
    e['bank_all'] = bank_all
    e['supplier_all'] = {k: supplier_info(dict(e, supplier_entity=k)) for k in BANK_ENTITIES}
    miss = form_missing(e, bank) + [f'{v["label"] or "안"}: 덜 된 줄(모델·단가)' for v in views if v['totals']['incomplete']]
    return {'estimate': e, 'options': views, 'basis': bas, 'events': events, 'form_missing': miss,
            'delete_block': delete_block_reason(e, opts),
            'labor_manual': True}       # 도급 단가 직접 고침을 받는 서버(재시작 전 서버면 JS 가 단가 칸을 잠근다)


# ── 입금 계좌(12-03 부장님 "네, 자동으로") ─────────────────────────────
# 견적의 공급자 법인 → 입출금 장부 계좌 표(bank_accounts, 자금일보 계좌 — 운영에서 쓰는 것은 DB 표이고 SEED_ACCOUNTS 는
# 처음 한 번 넣는 값)에서 그 법인의 '고객 입금 문자가 자동으로 잡히는 계좌'(sms=1) 하나. 계좌번호를 여기 다시 적지 않는다.
# 예금주 = 전자결재 법인 간 이체의 받는 통장 이름(e_approval.ENTITY_PAYEE payee_name) — 법인 정식 이름이 코드에 있는 유일한 곳.
# supplier_entity 가 비면 FORM['supplier'](견적서 머리 공급자 = (주) 아이티글로벌)의 법인 G 로 본다(머리와 계좌가 어긋나지 않게).
# .env EST_BANK_ACCOUNT 는 더 읽지 않는다(무시) — 운영 .env 에 그 줄이 없고, 계좌를 두 곳에 두면 한쪽만 고쳐 틀리기 쉽다.
FORM_ENTITY = 'G'
BANK_ENTITIES = ('G', 'R')


def _entity_names() -> Dict[str, str]:
    from dashboard.services.e_approval import ENTITY_PAYEE      # 무거운 모듈 — 쓸 때만
    return {k: v.get('payee_name', '') for k, v in ENTITY_PAYEE.items()}


# 공급 법인 → 회사 정보 키(증명서 발급과 같은 상수 certificates.COMPANIES 를 같이 쓴다 — 견적 코드에 다시 적지 않음)
_CERT_KEY = {'G': 'itg', 'R': 'group'}
_CORP_PREFIX_RE = re.compile(r'^\s*(?:㈜|\(\s*주\s*\)|주식회사)\s*')


def corp_name(name: str) -> str:
    """견적서에 찍히는 법인 표기 — '(주) 법인명'(괄호 주 + 한 칸, 12-04 부장님 기준).
    '㈜ 아이티글로벌'·'(주)아이티글로벌그룹'·'주식회사 …' 모두 같은 꼴로. 견적서 쪽에서만 쓴다 — 회사 정보(certificates)·
    전자결재 받는 통장 이름 상수는 다른 화면(증명서·이체)이 그대로 쓰므로 바꾸지 않는다."""
    t = (name or '').strip()
    m = _CORP_PREFIX_RE.match(t)
    return f'(주) {t[m.end():].strip()}' if m and t[m.end():].strip() else t


ENTITY_LABELS = {'G': corp_name('(주)아이티글로벌'), 'R': corp_name('(주)아이티글로벌그룹')}   # 공급 법인 고르기 라벨도 같은 표기


_PNG_SIG = b'\x89PNG\r\n\x1a\n'


def seal_file(ent: str) -> Tuple[str, str]:
    """공급 법인 도장 그림(11-20 증명서 직인과 같은 파일, certificates.seal_path — instance/cert, 깃 밖).
    돌려줌 (경로, 문제) — 읽을 수 있는 PNG 면 문제 ''. 못 읽으면 경로 ''·문제에 까닭(조용히 빼지 않게 missing 으로 남긴다).
    그림은 static 으로 복사하지 않는다 — 권한을 확인하는 /api/estimates/seal/<법인> 으로만 내보낸다."""
    if ent not in _CERT_KEY:
        return '', '공급 법인이 정해지지 않았어요'
    from dashboard.services import certificates as cert
    p = cert.seal_path(_CERT_KEY[ent])
    try:
        with open(p, 'rb') as f:
            head = f.read(8)
    except OSError as ex:
        _log_config_fault(f'seal-{ent}', f'[견적서] {ent} 도장 그림을 읽지 못함({p}): {type(ex).__name__}: {ex}')
        return '', '도장 그림 파일을 읽지 못했어요'
    if head != _PNG_SIG:
        _log_config_fault(f'seal-{ent}', f'[견적서] {ent} 도장 그림이 PNG 가 아님({p})')
        return '', '도장 그림 파일이 PNG 가 아니에요'
    return p, ''


def supplier_info(e: dict) -> dict:
    """견적서 머리 공급자(발신). 12-04 부장님 결정으로 다시 잡음:
    - 상호·대표: G 는 부장님 B 양식 표기(FORM['supplier']), R 은 회사 정보(certificates.company('group')).
    - 주소: 두 법인 모두 그 법인 회사 정보(certificates.company)에서만 — 다른 법인 주소가 섞일 길을 없앰.
    - 전화·팩스: SUPPLIER_LINE(두 법인 같음).
    - 도장: seal_url(권한 확인 경로). 그림을 못 읽으면 seal_url '' + missing '도장'.
    사업자번호는 양식에 없어 넣지 않음(12-03 부장님). 비는 값은 지어내지 않고 빈 칸 + missing 에 이름을 남긴다."""
    from dashboard.services import certificates as cert        # 무거운 모듈 아님 — 견적서 모듈이 늦게 읽게만
    ent = (e.get('supplier_entity') or '').strip() or FORM_ENTITY
    if ent not in _CERT_KEY:
        return {'entity': ent, 'name': '', 'ceo': '', 'address': '', 'tel': '', 'fax': '', 'seal_url': '',
                'seal_problem': '', 'missing': ['공급 법인']}
    c = cert.company(_CERT_KEY[ent])
    head = FORM['supplier'] if ent == FORM_ENTITY else c
    out = {'name': corp_name(head.get('name') or ''), 'ceo': head.get('ceo') or '', 'address': c.get('address') or '',
           'tel': SUPPLIER_LINE['tel'], 'fax': SUPPLIER_LINE['fax']}
    _, problem = seal_file(ent)
    out.update(entity=ent, seal_url='' if problem else f'/api/estimates/seal/{ent}', seal_problem=problem)
    out['missing'] = [lbl for k, lbl in (('name', '상호'), ('ceo', '대표'), ('address', '주소'),
                                         ('tel', '전화'), ('fax', '팩스'), ('seal_url', '도장')) if not out.get(k)]
    return out


def bank_info(conn, e: dict) -> dict:
    """견적서에 찍을 입금 계좌. 돌려줌 {entity, text, auto, manual, problem, parts}(parts = 자동 값의 은행·번호·예금주, 없으면 None). text = manual(손으로 바꿈) 또는 auto(법인 계좌).
    자동 값을 못 정하면 auto 는 ''·problem 에 까닭 — text 가 비면 form_missing 이 '확인할 것'에 남긴다(빈 채로 내보내지 않게)."""
    ent = (e.get('supplier_entity') or '').strip() or FORM_ENTITY
    out = {'entity': ent, 'text': '', 'auto': '', 'manual': (e.get('bank_override') or '').strip(), 'problem': '', 'parts': None}
    if ent not in BANK_ENTITIES:
        out['problem'] = '공급자 법인이 정해지지 않았어요'
    else:
        try:
            rows = _rows(conn.execute("SELECT bank, number FROM bank_accounts WHERE entity=? AND sms=1 ORDER BY sort, id", (ent,)))
        except sqlite3.OperationalError as ex:
            if 'no such table' not in str(ex):
                raise
            rows = None
        holder = ''
        try:
            holder = corp_name(_entity_names().get(ent, ''))      # 예금주 줄도 견적서 표기('(주) 법인명')로
        except ImportError:
            logger.error('[견적서] 예금주 이름을 읽지 못했어요(e_approval)', exc_info=True)
        if rows is None:
            out['problem'] = '회사 계좌 목록을 읽지 못했어요'
        elif len(rows) != 1:
            out['problem'] = f'이 법인의 입금 계좌가 {len(rows)}개예요'
        elif not holder:
            out['problem'] = '예금주 이름을 찾지 못했어요'
        else:
            out['auto'] = f'{rows[0]["bank"]} {rows[0]["number"]} {holder}'
            # 미리 보기·내보내기가 B 양식 꼬리처럼 '1. 은행명 : 은행 / 번호' '2. 예금주 : 이름' 두 줄로 쓰게 나눠서도 준다
            out['parts'] = {'bank': rows[0]['bank'] or '', 'number': rows[0]['number'] or '', 'holder': holder}
    out['text'] = out['manual'] or out['auto']          # problem 은 자동 값의 문제 — 손으로 바꿨다 되돌리면 다시 보이게 남긴다
    return out


def form_missing(e: dict, bank: Optional[dict] = None) -> List[str]:
    """고객용 견적서(B 양식 갑지·내역)를 낼 때 비어 있으면 안 되는 칸. 2단계 내보내기가 막는 기준과 같게 쓴다."""
    miss = []
    if not (e.get('customer') or '').strip():
        miss.append('수신 업체명(고객)')
    if not (e.get('staff_name') or '').strip() or not (e.get('staff_phone') or '').strip():
        miss.append('담당자 연락처')
    sp = e.get('supplier')
    if sp and sp.get('missing'):
        miss.append(f'발신(우리 회사) {"·".join(sp["missing"])} — 관리자에게 알려 주세요')
    if bank is None or not bank.get('text'):
        # 매니저가 읽는 말로: 까닭은 괄호에 짧게, 할 일은 '계좌를 적어 주세요'(견적 정보 창 입금 계좌 칸)
        why = f'({bank["problem"]})' if bank and bank.get('problem') else ''
        miss.append(f'입금 계좌를 자동으로 넣지 못했어요{why} — 계좌를 적어 주세요')
    return miss


# ── 담당자 연락처(B 양식 꼬리 '담 당 자 : 이름 / 전화') ─────────────────
def staff_contacts(conn, team_only: bool = True) -> List[dict]:
    """고를 수 있는 담당자 연락처 — 인사카드 재직자 중 전화가 있는 사람 + 대표번호(B 양식 '미정 / 1899-1377').
    team_only(기본) = 기술영업 부서만(12-03 부장님 "기술영업 과 대표 번호만"). 부서 판정은 일정 담당자 목록과 같은 것
    (gw_schedule.TEAM_DEPARTMENTS × hr.dept_roles — 'CEO · 기술영업' 겸직 JW·YG 포함).
    부서를 못 읽거나 기술영업이 한 명도 안 잡히면 전 직원 목록으로(고를 사람이 사라지지 않게) + 경고 로그.
    목록 밖 사람이 저장된 옛 견적은 화면(staffSelect)이 그 사람을 목록 맨 위에 그대로 둔다."""
    try:
        rows = conn.execute("SELECT name, phone, department FROM hr_people WHERE status='재직' AND IFNULL(phone, '')<>'' "
                            "ORDER BY name").fetchall()
    except sqlite3.OperationalError as e:
        if 'no such table' not in str(e):         # 잠김 같은 운영 오류는 숨기지 않는다
            raise
        logger.warning(f'[견적서] 인사 표가 없어 담당자 연락처는 대표번호만: {e}')
        rows = []
    if team_only and rows:
        try:
            from dashboard.services.hr import dept_roles
            from dashboard.services.gw_schedule import TEAM_DEPARTMENTS
            team = [r for r in rows if set(dept_roles(r[2] or '')) & set(TEAM_DEPARTMENTS)]
        except Exception as e:
            logger.warning(f'[견적서] 부서 판정 실패 — 담당자 연락처는 전 직원으로: {type(e).__name__}: {e}')
            team = None
        if team:
            rows = team
        elif team is not None:
            logger.warning('[견적서] 재직 기술영업 중 전화가 있는 사람이 없음 — 담당자 연락처는 전 직원으로')
    out = [{'name': r[0], 'phone': staff_phone_text(r[1])} for r in rows]
    out.append({'name': '대표번호', 'phone': FORM['main_phone']})
    return out


def staff_phone_text(v) -> str:
    """고객 견적서에 찍히는 담당자 전화 — 번호만 있는 바른 번호면 010-0000-0000 꼴로(인사카드에 붙여 적힌 번호도).
    번호가 아니거나 모양이 이상하면 그대로 둔다."""
    from dashboard.services.lead_helpers import tidy_phone_for_sheet
    t = (v or '').strip() if isinstance(v, str) else ('' if v is None else str(v))
    return tidy_phone_for_sheet(t) if t else ''


def default_staff(conn, owner_initial: str) -> dict:
    """새 견적의 담당자 연락처 — 담당 이니셜의 이름으로 인사카드 전화를 찾는다. 못 찾으면 비워 둔다
    (대표번호로 슬쩍 채우지 않음 — form_missing 이 '담당자 연락처'로 알려 담당자가 고른다)."""
    from dashboard.services.gw_schedule import owner_names
    name = owner_names().get((owner_initial or '').upper(), '')
    for s in staff_contacts(conn, team_only=False):      # 기술영업이 아닌 담당(사무직 등)이 만든 견적도 본인 번호로(12-03)
        if name and s['name'] == name:
            return s
    logger.info(f'[견적서] 담당자 연락처 기본값 없음(이니셜 {owner_initial or "-"} → 이름 {name or "-"}) — 비워 둠')
    return {'name': '', 'phone': ''}


def save(est_no: str, payload: dict, user: dict, me_initial: str) -> dict:
    """견적 한 건 저장(머리 + 안 전부, 한 트랜잭션). 버전이 다르면 StaleQuote. 금액은 서버에서 다시 계산한다."""
    if not isinstance(payload, dict):
        raise QuoteError('잘못된 요청이에요.')
    try:
        ver = int(payload.get('version'))
    except (TypeError, ValueError):
        raise QuoteError('잘못된 요청이에요(버전).')
    head = payload.get('estimate') if isinstance(payload.get('estimate'), dict) else {}
    raw_opts = payload.get('options')
    if not isinstance(raw_opts, list) or not raw_opts:
        raise QuoteError('안이 하나는 있어야 해요.')
    if len(raw_opts) > MAX_OPTIONS:
        raise QuoteError(f'안은 {MAX_OPTIONS}개까지예요.')
    actor = (user.get('name') or user.get('email') or '').strip()
    with _wconn() as conn:
        e, opts, lines, labor = _load(conn, est_no)
        if e['_version'] != ver:
            raise StaleQuote('다른 곳에서 먼저 저장했어요. 새로 고친 뒤 다시 고쳐 주세요.')
        now = _now()
        rates_by_id = {r['id']: r for r in _rows(conn.execute('SELECT * FROM est_sale_rate'))}
        labor_by_id = {r['id']: r for r in _rows(conn.execute('SELECT * FROM est_labor_item'))}
        active_labor = [r for r in labor_by_id.values() if r['active']]
        active_labor.sort(key=lambda r: (r['sort'], r['id']))
        old_opts = {o['id']: o for o in opts}
        old_lines = {l['id']: l for l in lines}
        old_labor = {w['id']: w for w in labor}
        # 머리
        status = head.get('status', e['status'])
        if status != e['status'] and (status not in MANUAL_STATUS or e['status'] not in MANUAL_STATUS):
            raise QuoteError('이 상태는 여기서 바꿀 수 없어요.')
        newh = {'customer': _text(head.get('customer', e['customer']), '고객'),
                'contact': _text(head.get('contact', e['contact']), '연락처', 40),
                'site_address': _text(head.get('site_address', e['site_address']), '현장 주소'),
                'lead_no': _text(head.get('lead_no', e['lead_no']), '리드 번호', 20),
                'memo': _text(head.get('memo', e['memo']), '메모', 1000), 'status': status,
                'owner_initial': e['owner_initial'], 'attn': _text(head.get('attn', e['attn']), '수신자', 40),
                'staff_name': _text(head.get('staff_name', e['staff_name']), '담당자', 40),
                'staff_phone': staff_phone_text(_text(head.get('staff_phone', e['staff_phone']), '담당자 연락처', 40)),
                'bank_override': _text(head.get('bank_override', e.get('bank_override') or ''), '입금 계좌', 80),
                'supplier_entity': _text(head.get('supplier_entity', e.get('supplier_entity') or ''), '공급 법인', 4)}
        if newh['supplier_entity'] not in ('',) + BANK_ENTITIES:
            raise QuoteError('공급 법인을 다시 골라 주세요.')
        if _admin(user) and head.get('owner_initial'):
            newh['owner_initial'] = _text(head['owner_initial'], '담당', 8).upper()
        if newh['lead_no'] and not re.fullmatch(r'L-\d{3,6}', newh['lead_no']):
            raise QuoteError('리드 번호는 L-04321 처럼 적어 주세요.')
        changed = {k: [e[k], v] for k, v in newh.items() if e[k] != v}
        conn.execute('UPDATE estimate SET customer=?, contact=?, site_address=?, lead_no=?, memo=?, status=?, owner_initial=?, '
                     'attn=?, staff_name=?, staff_phone=?, bank_override=?, supplier_entity=?, updated_by=?, updated_at=?, _version=_version+1 '
                     'WHERE id=? AND _version=?',
                     (newh['customer'], newh['contact'], newh['site_address'], newh['lead_no'], newh['memo'],
                      newh['status'], newh['owner_initial'], newh['attn'], newh['staff_name'], newh['staff_phone'],
                      newh['bank_override'], newh['supplier_entity'], actor, now, e['id'], ver))
        keep_opt_ids = set()
        summary = []
        for sort, ro in enumerate(raw_opts, start=1):
            if not isinstance(ro, dict):
                raise QuoteError('잘못된 요청이에요(안).')
            oid = ro.get('id')
            if oid is not None and oid not in old_opts:
                raise QuoteError('이 견적의 안이 아니에요. 새로 고친 뒤 다시 해 주세요.')
            if oid is not None and old_opts[oid]['locked']:
                raise QuoteError('내보낸 안은 고칠 수 없어요.')
            rl = ro.get('lines') or []
            rw = ro.get('labor') or []
            if not isinstance(rl, list) or not isinstance(rw, list) or len(rl) > MAX_LINES or len(rw) > MAX_LINES:
                raise QuoteError(f'줄은 안마다 {MAX_LINES}개까지예요.')
            clean_lines = []
            for x in rl:
                lid = x.get('id') if isinstance(x, dict) else None
                st = old_lines.get(lid) if lid is not None else None
                if lid is not None and (st is None or st['option_id'] != oid):
                    raise QuoteError('이 안의 줄이 아니에요. 새로 고친 뒤 다시 해 주세요.')
                clean_lines.append(_clean_line(x, st, conn, rates_by_id))
            clean_labor = []
            for x in rw:
                wid = x.get('id') if isinstance(x, dict) else None
                st = old_labor.get(wid) if wid is not None else None
                if wid is not None and (st is None or st['option_id'] != oid):
                    raise QuoteError('이 안의 도급 줄이 아니에요. 새로 고친 뒤 다시 해 주세요.')
                clean_labor.append(_clean_labor(x, labor_by_id, st))
            o = calc_with_labor({'discount_pct': ro.get('discount_pct'), 'discount_amount': ro.get('discount_amount') or 0,
                                 'title': _text(ro.get('title'), '견적명'), 'title_manual': _bool(ro.get('title_manual')),
                                 'lines': clean_lines, 'labor': clean_labor}, active_labor)
            t = dict(o['totals'])
            if t['unknown'] or t['incomplete']:
                # 원가를 다 모르면 일부만 더한 원가·마진을 남기지 않는다 — 비워 두고 까닭은 cost_unknown 에.
                for k in ('cost_product', 'cost_material', 'cost_labor', 'cost_other', 'margin_amount', 'margin_pct'):
                    t[k] = None
            label = _text(ro.get('label') or f'{sort}안', '안 이름', 40)
            brand = _text(ro.get('brand'), '브랜드', 20)
            src = clean_source(ro.get('multi_source'))
            # price_book_ids 칸은 두고 안 쓴다(판이 없어짐 — 줄마다 price_id, 구조안 2-4)
            vals = (sort, label, o['title'], int(o.get('title_manual') or 0), brand, '[]',
                    o['discount_pct'], o['discount_amount'], _text(ro.get('discount_label'), '할인 이름', 40),
                    t['supply'], t['vat'], t['total'], t['cost_product'], t['cost_material'], t['cost_labor'],
                    t['cost_other'], t['margin_amount'], t['margin_pct'],
                    json.dumps(t['unknown'] + t['incomplete'], ensure_ascii=False), now)
            if oid is None:
                cur = conn.execute('INSERT INTO estimate_option (sort, label, title, title_manual, brand, price_book_ids, '
                                   'discount_pct, discount_amount, discount_label, supply, vat, total, cost_product, '
                                   'cost_material, cost_labor, cost_other, margin_amount, margin_pct, cost_unknown, updated_at, '
                                   'estimate_id, group_no, rev, created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                                   vals + (e['id'], sort, 1, now))
                oid = cur.lastrowid
            else:
                conn.execute('UPDATE estimate_option SET sort=?, label=?, title=?, title_manual=?, brand=?, price_book_ids=?, '
                             'discount_pct=?, discount_amount=?, discount_label=?, supply=?, vat=?, total=?, cost_product=?, '
                             'cost_material=?, cost_labor=?, cost_other=?, margin_amount=?, margin_pct=?, cost_unknown=?, '
                             'updated_at=? WHERE id=?', vals + (oid,))
            keep_opt_ids.add(oid)
            ids = _write_lines(conn, oid, o['lines'], o['labor'], old_lines, old_labor)
            conn.execute('UPDATE estimate_option SET multi_source=? WHERE id=?',
                         (json.dumps(src, ensure_ascii=False) if src else '', oid))
            sync_received_prices(conn, e, oid, src, o['lines'], ids, actor)
            before = old_opts.get(oid)
            summary.append({'label': label, 'total': t['total'], 'before': before['total'] if before else None,
                            'lines': len(o['lines']), 'labor': len(o['labor'])})
        gone = [i for i in old_opts if i not in keep_opt_ids]
        for gid in gone:
            if old_opts[gid]['locked']:
                raise QuoteError('내보낸 안은 지울 수 없어요.')
            if e['confirmed_option_id'] == gid:
                raise QuoteError('확정한 안은 지울 수 없어요.')
            conn.execute('DELETE FROM estimate_line WHERE option_id=?', (gid,))
            conn.execute('DELETE FROM estimate_labor_line WHERE option_id=?', (gid,))
            conn.execute('DELETE FROM estimate_option WHERE id=?', (gid,))
        # 지운 멀티 줄·안이 남긴 받은 단가 이력도 뺀다(견적 줄 id 로 이어진 줄만 — 옮긴 값·단가 화면에서 넣은 값은 그대로)
        live = [r[0] for r in conn.execute('SELECT l.id FROM estimate_line l JOIN estimate_option o ON o.id=l.option_id '
                                           'WHERE o.estimate_id=?', (e['id'],))]
        # 줄이 하나도 안 남았으면 NOT IN 조건 없이 지운다('NOT IN (NULL)'은 어느 줄과도 맞지 않아 아무것도 안 지움)
        keep_sql = f' AND estimate_line_id NOT IN ({",".join("?" * len(live))})' if live else ''
        conn.execute('DELETE FROM est_product_price WHERE estimate_id=? AND estimate_line_id IS NOT NULL' + keep_sql,
                     [e['id']] + live)
        _event(conn, e['id'], actor, 'save', {'head': changed, 'options': summary,
                                              'removed': [old_opts[g]['label'] for g in gone]}, at=now)
    return get(est_no)


def _write_lines(conn, oid: int, lines: List[dict], labor: List[dict], old_lines: Dict[int, dict],
                 old_labor: Dict[int, dict]) -> Dict[str, int]:
    """줄 저장 — id 가 있으면 고치고, 없으면 넣고, 화면에서 빠진 줄은 지운다(2단계 단가 이력이 줄 id 를 잡을 수 있게 id 유지)."""
    keep = set()
    ids: Dict[str, int] = {}
    for seq, l in enumerate(lines, start=1):
        vals = (seq, l['key'], l['kind'], l.get('item_code') or '', l['name'], l['spec'], l['qty'], l['unit'],
                l['unit_price'], l['amount'] or 0, l.get('base_price'), int(bool(l.get('price_overridden'))),
                l['cost_kind'], l.get('cost_unit'), int(bool(l.get('cost_manual'))), l['source_type'], l.get('source_id'),
                int(bool(l.get('rate_candidate'))), l.get('vendor_price'), l.get('vendor_vat'),
                json.dumps(l['product_key'], ensure_ascii=False) if l.get('product_key') else '',
                int(bool(l.get('needs_pick'))), l.get('remark') or '', l.get('follow_key') or '', l.get('qty_rule') or '',
                int(bool(l.get('qty_manual'))), l.get('price_id'), l.get('check_note') or '')
        if l.get('id'):
            conn.execute('UPDATE estimate_line SET seq=?, line_key=?, line_kind=?, item_code=?, name=?, spec=?, qty=?, unit=?, '
                         'unit_price=?, amount=?, base_price=?, price_overridden=?, cost_kind=?, cost_unit=?, cost_manual=?, '
                         'source_type=?, source_id=?, rate_candidate=?, vendor_price=?, vendor_vat=?, product_key=?, '
                         'needs_pick=?, remark=?, follow_key=?, qty_rule=?, qty_manual=?, price_id=?, check_note=? WHERE id=? AND option_id=?',
                         vals + (l['id'], oid))
            keep.add(l['id'])
            ids[l['key']] = l['id']
        else:
            cur = conn.execute('INSERT INTO estimate_line (seq, line_key, line_kind, item_code, name, spec, qty, unit, unit_price, '
                               'amount, base_price, price_overridden, cost_kind, cost_unit, cost_manual, source_type, source_id, '
                               'rate_candidate, vendor_price, vendor_vat, product_key, needs_pick, remark, follow_key, qty_rule, '
                               'qty_manual, price_id, check_note, option_id) '
                               'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)', vals + (oid,))
            keep.add(cur.lastrowid)
            ids[l['key']] = cur.lastrowid
    for lid, st in old_lines.items():
        if st['option_id'] == oid and lid not in keep:
            conn.execute('DELETE FROM estimate_line WHERE id=?', (lid,))
    keepw = set()
    for seq, w in enumerate(labor, start=1):
        vals = (seq, w['key'], w.get('labor_item_id'), w['name'], w['spec'], w['unit'], w.get('labor_remark') or '',
                w['qty'], w.get('unit_price'), w.get('amount'), w.get('from_line_key') or '', w.get('rule') or '',
                int(bool(w.get('qty_manual'))), json.dumps(w.get('alt_ids') or []), w.get('note') or '',
                int(bool(w.get('price_manual'))), int(bool(w.get('item_manual'))))
        if w.get('id'):
            conn.execute('UPDATE estimate_labor_line SET seq=?, line_key=?, labor_item_id=?, name=?, spec=?, unit=?, '
                         'labor_remark=?, qty=?, unit_price=?, amount=?, from_line_key=?, rule=?, qty_manual=?, alt_ids=?, '
                         'note=?, price_manual=?, item_manual=? WHERE id=? AND option_id=?', vals + (w['id'], oid))
            keepw.add(w['id'])
        else:
            cur = conn.execute('INSERT INTO estimate_labor_line (seq, line_key, labor_item_id, name, spec, unit, labor_remark, '
                               'qty, unit_price, amount, from_line_key, rule, qty_manual, alt_ids, note, price_manual, '
                               'item_manual, option_id) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)', vals + (oid,))
            keepw.add(cur.lastrowid)
    for wid, st in old_labor.items():
        if st['option_id'] == oid and wid not in keepw:
            conn.execute('DELETE FROM estimate_labor_line WHERE id=?', (wid,))
    return ids


# ── 미리 계산(저장 안 함) ─────────────────────────────────────────────
def preview(est_no: str, ro: dict) -> dict:
    """화면에서 고치는 중인 안 하나를 서버 규칙으로 다시 계산(저장하지 않음). 저장과 같은 정리를 거친다."""
    if not isinstance(ro, dict):
        raise QuoteError('잘못된 요청이에요.')
    with _conn() as conn:
        e, opts, lines, labor = _load(conn, est_no)
        rates_by_id = {r['id']: r for r in _rows(conn.execute('SELECT * FROM est_sale_rate'))}
        labor_by_id = {r['id']: r for r in _rows(conn.execute('SELECT * FROM est_labor_item'))}
        old_lines = {l['id']: l for l in lines}
        old_labor = {w['id']: w for w in labor}
        oid = ro.get('id')
        cl = []
        for x in ro.get('lines') or []:
            lid = x.get('id') if isinstance(x, dict) else None
            st = old_lines.get(lid) if lid is not None else None
            if st is not None and st['option_id'] != oid:
                st = None
            cl.append(_clean_line(x, st, conn, rates_by_id))
        cw = []
        for x in ro.get('labor') or []:
            wid = x.get('id') if isinstance(x, dict) else None
            st = old_labor.get(wid) if wid is not None else None
            if st is not None and st['option_id'] != oid:
                st = None
            cw.append(_clean_labor(x, labor_by_id, st))
        items = labor_items(conn)
        notes = received_notes(conn, cl)
    o = dict(ro)
    o.update(lines=cl, labor=cw)
    r = calc_with_labor(o, items)
    for l in r['lines']:
        if l.get('key') in notes:
            l['compare'] = notes[l['key']]
    return r


def _item_id(v) -> int:
    try:
        return int(v)
    except (TypeError, ValueError):
        raise QuoteError('제품을 골라 주세요.')


def _single_product(conn, product_id) -> dict:
    p = ep.get_product(conn, _item_id(product_id))
    if not p or not p['active'] or p['category'] != 'single':
        raise QuoteError('쓸 수 없는 모델이에요. 다시 골라 주세요.')
    return p


def _tier(v) -> str:
    return 'volume' if v == 'volume' else 'normal'


def add_product(est_no: str, item_id: int, qty, discount_pct, existing_codes: List[str], tier: str = 'normal') -> dict:
    """기기 하나(제품 id) → 제품 줄 + 부장님 양식 기본 줄 묶음 + 도급 줄. 단가는 그 모델의 지금 단가(tier: 일반/물량 할인)."""
    with _conn() as conn:
        _load(conn, est_no)
        p = _single_product(conn, item_id)
        q = _qty(qty, '대수')
        if q <= 0:
            raise QuoteError('대수를 1 이상으로 적어 주세요.')
        price = ep.current_price(conn, p['id'], _tier(tier))
        return default_bundle(conn, p, price, q, _pct(discount_pct), existing_codes or [])


def pick_model(est_no: str, item_id: int, qty, discount_pct, price_id=None, tier: str = 'normal') -> dict:
    """제품 줄 하나(기본 줄 묶음 없이) — '모델 고르기 필요' 줄 채우기·기기 칸에서 모델 바꾸기·[새 단가로].
    price_id 를 주면 그 이력 줄(같은 모델·확인함)로, 없으면 지금 단가."""
    with _conn() as conn:
        _load(conn, est_no)
        p = _single_product(conn, item_id)
        if price_id not in (None, ''):
            row = ep.get_price_row(conn, _item_id(price_id))
            if not row or row['product_id'] != p['id'] or row['status'] != 'confirmed':
                raise QuoteError('고른 단가를 찾지 못했어요. 새로 고친 뒤 다시 해 주세요.')
            price = _price_view(row)
        else:
            price = ep.current_price(conn, p['id'], _tier(tier))
        return product_line(p, price, _qty(qty, '대수'), _pct(discount_pct))


def suggest_labor(est_no: str, ro: dict) -> List[dict]:
    o = preview(est_no, ro)
    with _conn() as conn:
        items = labor_items(conn)
    return suggest_labor_for(items, o['lines'])


def brand_switch(est_no: str, ro: dict, brand: str) -> dict:
    o = preview(est_no, ro)
    with _conn() as conn:
        return switch_brand(conn, o, brand)


def editor_meta() -> dict:
    with _conn() as conn:
        bas = basis(conn)
        ready = ep.products_ready(conn)
        choices = labor_choices(labor_items(conn))
        rates = _rates(conn)
        staff = staff_contacts(conn)
    return {'basis': bas, 'brands': [b['brand'] for b in bas], 'products_ready': ready, 'labor': choices, 'staff': staff,
            'form': {k: FORM[k] for k in ('delivery_place', 'due', 'valid_days')},
            'rates': [{'id': r['id'], 'item_code': r['item_code'], 'name': r['name'], 'spec': r['spec'], 'unit': r['unit'],
                       'price': r['price'], 'candidate': False, 'kind_filter': r['kind_filter'],
                       'cost_vat_incl': r.get('cost_vat_incl')}
                      for r in rates if r['item_code'] != 'install' or not r['kind_filter']],
            'default_discount_pct': est.DEFAULT_DISCOUNT_PCT, 'margin_warn_pct': MARGIN_WARN_PCT,
            'discount_warn_pct': DISCOUNT_WARN_PCT, 'status': STATUS, 'manual_status': list(MANUAL_STATUS),
            'cost_kinds': COST_KINDS, 'default_vendor': ep.DEFAULT_VENDOR,
            'multi_sale': {k: float(v) for k, v in MULTI_SALE_RATE.items()}, 'multi_sale_draft': MULTI_SALE_DRAFT,
            'entities': [[k, ENTITY_LABELS[k]] for k in BANK_ENTITIES], 'form_entity': FORM_ENTITY}


def multi_catalog_for(brand: str) -> dict:
    with _conn() as conn:
        return multi_catalog(conn, brand)


def add_multi(est_no: str, rows: List[dict], existing_codes: List[str], existing_lines: List[dict]) -> dict:
    """멀티 받은 줄 여러 개(사진 한 장) → 견적 줄 + 처음이면 공사 줄 묶음. rows: [{product_id, qty, price, vat}].
    existing_lines: 안에 이미 있는 줄(실내기 대수를 세려고 — 화면 값, 저장하지 않음)."""
    if not isinstance(rows, list) or not rows or len(rows) > 60:
        raise QuoteError('넣을 멀티 줄이 없어요.')
    with _conn() as conn:
        _load(conn, est_no)
        out = []
        for r in rows:
            if not isinstance(r, dict):
                raise QuoteError('잘못된 요청이에요(멀티 줄).')
            p = ep.get_product(conn, r.get('product_id'))
            if not p or p['category'] not in MULTI_CATS or not p['active']:
                raise QuoteError('멀티 모델을 찾지 못했어요. 다시 골라 주세요.')
            q = _qty(r.get('qty'), f'{p["model"]} 수량')
            if q <= 0:
                raise QuoteError(f'{p["model"]}: 수량을 1 이상으로 적어 주세요.')
            vp = est.parse_won(r.get('price'), f'{p["model"]} 받은 단가')
            if vp is None or vp <= 0:
                raise QuoteError(f'{p["model"]}: 받은 단가를 넣어 주세요.')
            out.append(multi_line(p, vp, 0 if r.get('vat') in (0, '0', False) else 1, q))
        ctx = [l for l in (existing_lines or []) if isinstance(l, dict)]
        b = multi_bundle(conn, ctx + out, existing_codes or [])
        notes = received_notes(conn, out)
    for l in out:
        if l['key'] in notes:
            l['compare'] = notes[l['key']]
    return {'lines': out + b['lines'], 'labor': b['labor']}


def catalog_for(brand: str, tier: str = 'normal') -> dict:
    with _conn() as conn:
        return catalog(conn, brand, _tier(tier))


# ── 목록 ─────────────────────────────────────────────────────────────
def list_estimates(owner: Optional[str], email: str, status: str = '', date_from: str = '', date_to: str = '',
                   q: str = '') -> dict:
    """owner=None 이면 전체(관리자). 아니면 담당 이니셜이 owner 이거나 내가 만든 견적."""
    where, args = ['e.status<>?'], [DELETED]
    if owner is not None:
        where.append('(e.owner_initial=? OR lower(e.created_by_email)=?)')
        args += [owner or '\x00', (email or '').lower() or '\x00']
    if status:
        if status not in STATUS:
            raise QuoteError('상태가 잘못됐어요.')
        where.append('e.status=?')
        args.append(status)
    for v, op in ((date_from, '>='), (date_to, '<=')):
        if v:
            if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', v):
                raise QuoteError('날짜는 2026-12-01 처럼 적어 주세요.')
            where.append(f'substr(e.updated_at,1,10){op}?')
            args.append(v)
    sql = ('SELECT e.id, e.est_no, e.lead_no, e.customer, e.site_address, e.owner_initial, e.status, e.created_at, '
           'e.updated_at, e.updated_by, e.created_by, e.confirmed_option_id, e.project_code, e._version, '
           "(SELECT COUNT(*) FROM estimate_option o WHERE o.estimate_id=e.id AND (o.exported_at<>'' OR o.locked)) AS n_sent, "
           '(SELECT COUNT(*) FROM estimate_option o WHERE o.estimate_id=e.id) AS n_options, '
           '(SELECT o.title FROM estimate_option o WHERE o.estimate_id=e.id ORDER BY o.sort, o.id LIMIT 1) AS title, '
           '(SELECT o.total FROM estimate_option o WHERE o.estimate_id=e.id ORDER BY o.sort, o.id LIMIT 1) AS total, '
           '(SELECT GROUP_CONCAT(o.brand, \' · \') FROM estimate_option o WHERE o.estimate_id=e.id) AS brands '
           'FROM estimate e')
    if where:
        sql += ' WHERE ' + ' AND '.join(where)
    sql += ' ORDER BY e.updated_at DESC, e.id DESC LIMIT 1000'
    with _conn() as conn:
        rows = _rows(conn.execute(sql, args))
    qq = (q or '').strip().lower().replace(' ', '')
    if qq:
        rows = [r for r in rows if qq in ''.join(str(r[k] or '') for k in
                                                 ('est_no', 'lead_no', 'customer', 'site_address', 'title')).lower().replace(' ', '')]
    month = datetime.now().strftime('%Y-%m')
    stats = {'draft': sum(1 for r in rows if r['status'] == 'draft'), 'sent': sum(1 for r in rows if r['status'] == 'sent'),
             'won_month': sum(1 for r in rows if r['status'] == 'won' and (r['updated_at'] or '').startswith(month)),
             'all': len(rows)}
    for r in rows:
        r['status_label'] = STATUS.get(r['status'], r['status'])
        r['delete_block'] = delete_block_reason(r, [{'locked': 1}] * int(r.pop('n_sent') or 0))
        r['brands'] = ' · '.join(dict.fromkeys(x for x in (r['brands'] or '').split(' · ') if x))
    return {'rows': rows, 'stats': stats}
