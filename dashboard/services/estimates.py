"""그룹웨어 견적서 — 0단계 단가표(2026-12-02).

설계: docs/designs/gw-estimate-design-2026-12-02.md (2장 데이터 모델, 2-3 계산 규칙, 3장 최신 유지, 부록 A).
- 제품 단가표(est_price_book 판 + est_price_item 줄), 판매 기준가(est_sale_rate), 도급비 항목(est_labor_item),
  모델별 단가 이력(est_vendor_price — 표만, 1차 2단계부터 쌓임), 고친 기록(est_price_log).
- 견적 본체 표(estimate·estimate_option·estimate_line…)는 1단계에서 만든다. 멀티 판매 규칙(설계 Q1)·원가를
  누가 보나(Q5) 답에 따라 칸이 바뀔 수 있어, 지금 CREATE TABLE IF NOT EXISTS 로 굳혀 두면 나중에 칸을 못 바꾼다.

계산 규칙(설계 2-3 확정안, 12-02)
- 단가표 줄의 기준 값 = 거래처 판매가(엘림 '최종판매가'·삼한 '판매가', VAT 포함) = buy_price 칸.
- 판매 단가 = 거래처 판매가 × (1 − 할인율), 천 원 올림. 기본 할인율 5%.
- 제품 원가(공급가) = 거래처 판매가 ÷ 1.1 (VAT 별도로 받은 값이면 그대로).
- 거래처 판매가가 비었거나 VAT 포함 여부를 모르면 원가는 None('모름') — 0으로 계산하지 않는다.

판 규칙
- 넣기 스크립트·판 복사로 생긴 판은 '초안'. 초안만 고칠 수 있다(사용 중인 판은 복사해서 고친다 — 지난 견적이
  어떤 값을 썼는지 남기려고).
- '사용 시작'을 누르면 같은 브랜드·거래처·범위(싱글/멀티)의 사용 중인 판은 '지난 판'이 된다.
- 고칠 수 있는 사람·사용 시작을 누를 수 있는 사람은 아래 can_edit_prices·can_activate_books 한 곳에서 정한다
  (설계 10장 Q4 답이 나오면 여기만 바꾼다).

users.db 연결은 _conn() — with 끝에서 반드시 commit(UserDatabase._get_connection 은 닫기만 한다, 11-30 매입 확인 교훈).
"""
from __future__ import annotations

import os
import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from decimal import ROUND_CEILING, ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any, Dict, Iterable, List, Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

DEFAULT_DISCOUNT_PCT = 5.0       # 싱글 기본 할인율(설계 2-3) — 판마다 default_discount_pct 로 바꿀 수 있음
SALE_ROUND_UNIT = 1000           # 판매 단가 천 원 올림(JK 양식 AJ25 ROUNDUP)
VAT_RATE = Decimal('1.1')

CATEGORIES = {'single': '싱글', 'multi_in': '멀티 실내기', 'multi_out': '멀티 실외기', 'accessory': '부속', 'other': '기타'}
BOOK_STATUS = {'draft': '초안', 'active': '사용 중', 'retired': '지난 판'}
BOOK_SCOPES = {'single': '싱글', 'multi': '멀티', 'all': '전체'}
RATE_STATUS = {'candidate': '후보(미확정)', 'confirmed': '확정', 'retired': '안 씀'}
LABOR_TRADES = ('천싱', '스', '벽', '멀티', '전열교환기', '기타')

_DDL = [
    # 단가표 한 판 = 브랜드 × 거래처 × 기준 달(× 범위). source_key 로 넣기 스크립트를 다시 돌려도 판이 겹치지 않는다.
    '''CREATE TABLE IF NOT EXISTS est_price_book (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        source_key TEXT NOT NULL UNIQUE,
        brand TEXT NOT NULL,
        vendor TEXT NOT NULL,
        base_month TEXT NOT NULL DEFAULT '',
        scope TEXT NOT NULL DEFAULT 'single',
        title TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'draft',
        source TEXT NOT NULL DEFAULT 'import',
        source_file TEXT NOT NULL DEFAULT '',
        source_sheet TEXT NOT NULL DEFAULT '',
        copied_from INTEGER,
        default_discount_pct REAL,
        note TEXT NOT NULL DEFAULT '',
        created_by TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT '',
        activated_by TEXT NOT NULL DEFAULT '',
        activated_at TEXT NOT NULL DEFAULT '',
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        version INTEGER NOT NULL DEFAULT 1
    )''',
    # 제품 한 모델. list_price = 출하가(계산에 안 씀), buy_price = 거래처 판매가(= 우리 매입가, 계산 기준).
    #   buy_vat_included: 1 포함 · 0 별도 · NULL 모름(모르면 원가를 계산하지 않음).
    '''CREATE TABLE IF NOT EXISTS est_price_item (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        book_id INTEGER NOT NULL REFERENCES est_price_book(id),
        sort INTEGER NOT NULL,
        category TEXT NOT NULL DEFAULT 'single',
        kind TEXT NOT NULL DEFAULT '',
        subkind TEXT NOT NULL DEFAULT '',
        mode TEXT NOT NULL DEFAULT '',
        direction TEXT NOT NULL DEFAULT '',
        grade TEXT NOT NULL DEFAULT '',
        phase TEXT NOT NULL DEFAULT '',
        material TEXT NOT NULL DEFAULT '',
        pyeong REAL,
        pyeong_label TEXT NOT NULL DEFAULT '',
        multi_capacity_w INTEGER,
        model TEXT NOT NULL DEFAULT '',
        model_raw TEXT NOT NULL DEFAULT '',
        list_price INTEGER,
        buy_price INTEGER,
        buy_vat_included INTEGER,
        pipe_spec TEXT NOT NULL DEFAULT '',
        power_cable TEXT NOT NULL DEFAULT '',
        breaker TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        active INTEGER NOT NULL DEFAULT 1,
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        version INTEGER NOT NULL DEFAULT 1,
        UNIQUE (book_id, sort)
    )''',
    'CREATE INDEX IF NOT EXISTS ix_est_price_item_model ON est_price_item (model)',
    # 회사 판매 기준가(설치비·배관·드레인…). status: candidate(후보, 부장님 확정 전) · confirmed · retired
    '''CREATE TABLE IF NOT EXISTS est_sale_rate (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        source_key TEXT NOT NULL UNIQUE,
        item_code TEXT NOT NULL,
        name TEXT NOT NULL DEFAULT '',
        spec TEXT NOT NULL DEFAULT '',
        unit TEXT NOT NULL DEFAULT '',
        kind_filter TEXT NOT NULL DEFAULT '',
        pyeong_from REAL,
        pyeong_to REAL,
        price INTEGER,
        status TEXT NOT NULL DEFAULT 'candidate',
        valid_from TEXT NOT NULL DEFAULT '',
        source TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        sort INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL DEFAULT '',
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        version INTEGER NOT NULL DEFAULT 1
    )''',
    # 도급비 한 항목(최신 도급비 양식 26.10.29 의 공종 장). price NULL = 양식에 단가가 비어 있음(0 아님).
    '''CREATE TABLE IF NOT EXISTS est_labor_item (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        source_key TEXT NOT NULL UNIQUE,
        code TEXT NOT NULL DEFAULT '',
        trade TEXT NOT NULL,
        name TEXT NOT NULL DEFAULT '',
        spec TEXT NOT NULL DEFAULT '',
        unit TEXT NOT NULL DEFAULT '',
        price INTEGER,
        remark TEXT NOT NULL DEFAULT '',
        valid_from TEXT NOT NULL DEFAULT '',
        source_version TEXT NOT NULL DEFAULT '',
        sort INTEGER NOT NULL DEFAULT 0,
        active INTEGER NOT NULL DEFAULT 1,
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        version INTEGER NOT NULL DEFAULT 1
    )''',
    # 견적 사진에서 쌓이는 모델별 단가(설계 3-0). 0단계는 표만 — 1차 2단계(손 입력 멀티 줄)부터 쌓인다.
    #   estimate_line_id UNIQUE: 같은 견적 줄을 고쳐 다시 저장하면 새 줄을 더하지 않고 그 줄을 바꾼다.
    '''CREATE TABLE IF NOT EXISTS est_vendor_price (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vendor TEXT NOT NULL,
        model TEXT NOT NULL,
        unit_price_vat_incl INTEGER NOT NULL,
        quote_date TEXT NOT NULL DEFAULT '',
        source TEXT NOT NULL DEFAULT 'manual',
        attachment_id INTEGER,
        estimate_id INTEGER,
        estimate_line_id INTEGER UNIQUE,
        confirmed_by TEXT NOT NULL DEFAULT '',
        confirmed_at TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE INDEX IF NOT EXISTS ix_est_vendor_price_model ON est_vendor_price (vendor, model, quote_date)',
    # 누가 언제 무엇을 고쳤나(단가표 세 가지 + 판 복사·사용 시작·넣기)
    '''CREATE TABLE IF NOT EXISTS est_price_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        at TEXT NOT NULL,
        actor TEXT NOT NULL DEFAULT '',
        tbl TEXT NOT NULL,
        row_id INTEGER,
        action TEXT NOT NULL,
        field TEXT NOT NULL DEFAULT '',
        before TEXT,
        after TEXT
    )''',
    'CREATE INDEX IF NOT EXISTS ix_est_price_log_row ON est_price_log (tbl, row_id)',
    # ── 12-03 다시 잡기: 판 대신 '모델 하나에 한 줄 + 받은 단가 이력'(docs/designs/gw-estimate-redesign-2026-12-03.md 2장) ──
    # 규칙·함수는 services/est_products.py. 옛 판 표(est_price_book·est_price_item)는 지우지 않고 읽기 전용(되돌리는 길, 2-6).
    # 모델 하나(+ 구분). 키 = (brand, model, variant) — variant 는 같은 모델명인데 값이 다를 때만('듀얼히든'·'자재 포함' 등).
    '''CREATE TABLE IF NOT EXISTS est_product (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        brand TEXT NOT NULL,
        model TEXT NOT NULL,
        variant TEXT NOT NULL DEFAULT '',
        category TEXT NOT NULL DEFAULT 'single',
        kind TEXT NOT NULL DEFAULT '',
        subkind TEXT NOT NULL DEFAULT '',
        mode TEXT NOT NULL DEFAULT '',
        direction TEXT NOT NULL DEFAULT '',
        grade TEXT NOT NULL DEFAULT '',
        phase TEXT NOT NULL DEFAULT '',
        material TEXT NOT NULL DEFAULT '',
        pyeong REAL,
        pyeong_label TEXT NOT NULL DEFAULT '',
        multi_capacity_w INTEGER,
        model_raw TEXT NOT NULL DEFAULT '',
        list_price INTEGER,
        pipe_spec TEXT NOT NULL DEFAULT '',
        power_cable TEXT NOT NULL DEFAULT '',
        breaker TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        active INTEGER NOT NULL DEFAULT 1,
        sort INTEGER NOT NULL DEFAULT 0,
        legacy_item_id INTEGER,
        created_by TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT '',
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT '',
        version INTEGER NOT NULL DEFAULT 1,
        UNIQUE (brand, model, variant)
    )''',
    'CREATE INDEX IF NOT EXISTS ix_est_product_model ON est_product (model)',
    # 받은 자료 한 건 — 달별 단가표 사진 · 거래처 견적 사진 1장(= 공사 1건) · 손 입력 · 옮김(옛 판 하나).
    '''CREATE TABLE IF NOT EXISTS est_price_source (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        source_key TEXT NOT NULL UNIQUE,
        kind TEXT NOT NULL,
        vendor TEXT NOT NULL DEFAULT '',
        brand TEXT NOT NULL DEFAULT '',
        received_on TEXT NOT NULL DEFAULT '',
        title TEXT NOT NULL DEFAULT '',
        file_ref TEXT NOT NULL DEFAULT '',
        quote_total INTEGER,
        valid_until TEXT NOT NULL DEFAULT '',
        note TEXT NOT NULL DEFAULT '',
        legacy_book_id INTEGER,
        estimate_id INTEGER,
        created_by TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT ''
    )''',
    # 받은 단가 한 번. vat: 1 포함 · 0 별도 · NULL 모름(원가 안 냄). tier: normal 일반 · volume 물량 할인 · unknown 모름.
    #   status: confirmed 확인함(견적 기본값에 씀) · pending 확인 전(2차 글자 읽기 — 기본값에 안 씀).
    #   estimate_line_id UNIQUE: 견적 화면 손 입력(멀티) 줄을 고쳐 다시 저장하면 새 줄이 아니라 그 줄을 바꾼다.
    '''CREATE TABLE IF NOT EXISTS est_product_price (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id INTEGER NOT NULL REFERENCES est_product(id),
        source_id INTEGER REFERENCES est_price_source(id),
        vendor TEXT NOT NULL DEFAULT '',
        price INTEGER NOT NULL,
        vat INTEGER,
        tier TEXT NOT NULL DEFAULT 'normal',
        received_on TEXT NOT NULL DEFAULT '',
        qty REAL,
        quote_total INTEGER,
        estimate_id INTEGER,
        estimate_line_id INTEGER UNIQUE,
        status TEXT NOT NULL DEFAULT 'confirmed',
        note TEXT NOT NULL DEFAULT '',
        created_by TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT '',
        updated_by TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE INDEX IF NOT EXISTS ix_est_product_price_p ON est_product_price (product_id, status, tier, received_on)',
    'CREATE INDEX IF NOT EXISTS ix_est_product_price_src ON est_product_price (source_id)',
]
_table_ready = False


class PriceError(ValueError):
    """화면에 그대로 보여 줄 입력·상태 오류."""


class StaleVersion(PriceError):
    """다른 사람이 먼저 고친 줄."""


# ── 권한(한 곳) ──────────────────────────────────────────────────────
# 0단계는 관리자만(설계 8장). 설계 10장 Q4(사용 시작 권한자)·Q5 답이 나오면 여기만 바꾼다.
#   .env EST_PRICE_EDITORS / EST_PRICE_ACTIVATORS 에 쉼표로 이메일을 적으면 관리자가 아니어도 허용.
_ADMIN_LEVELS = ('admin', 'super_admin')


def _env_emails(key: str) -> set:
    return {x.strip().lower() for x in (os.getenv(key) or '').split(',') if x.strip()}


def can_edit_prices(user: Optional[dict]) -> bool:
    u = user or {}
    if u.get('gw_field'):
        return False
    return u.get('permission_level') in _ADMIN_LEVELS or (u.get('email') or '').lower() in _env_emails('EST_PRICE_EDITORS')


def can_activate_books(user: Optional[dict]) -> bool:
    u = user or {}
    if u.get('gw_field'):
        return False
    return u.get('permission_level') in _ADMIN_LEVELS or (u.get('email') or '').lower() in _env_emails('EST_PRICE_ACTIVATORS')


# ── 계산(순수 함수) ──────────────────────────────────────────────────
def _dec(v) -> Optional[Decimal]:
    if v is None or isinstance(v, bool):
        return None
    try:
        d = Decimal(v.replace(',', '').strip() if isinstance(v, str) else str(v))
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def sale_price(vendor_price, discount_pct=DEFAULT_DISCOUNT_PCT) -> Optional[int]:
    """판매 단가 = 거래처 판매가 × (1 − 할인율), 천 원 올림. 값이 없거나 0 이하면 None(계산하지 않음)."""
    v = _dec(vendor_price)
    if v is None or v <= 0:
        return None
    d = _dec(DEFAULT_DISCOUNT_PCT if discount_pct is None else discount_pct)
    if d is None or d < 0 or d >= 100:
        raise PriceError('할인율은 0 이상 100 미만이어야 해요.')
    x = v * (Decimal(100) - d) / Decimal(100) / SALE_ROUND_UNIT
    return int(x.to_integral_value(rounding=ROUND_CEILING)) * SALE_ROUND_UNIT


def cost_price(vendor_price, vat_included=True) -> Optional[int]:
    """제품 원가(공급가) = 거래처 판매가 ÷ 1.1(원 단위 반올림). VAT 별도로 받은 값이면 그대로.
    값이 없거나 0 이하, VAT 포함 여부를 모르면(None) None — '모름'으로 두고 0으로 계산하지 않는다."""
    v = _dec(vendor_price)
    if v is None or v <= 0 or vat_included is None:
        return None
    if not vat_included:
        return int(v.quantize(Decimal(1), rounding=ROUND_HALF_UP))
    return int((v / VAT_RATE).quantize(Decimal(1), rounding=ROUND_HALF_UP))


def parse_won(v, field: str = '금액', allow_negative: bool = False) -> Optional[int]:
    """화면·엑셀에서 온 금액 → 정수 원. 빈 칸·'-' 는 None(모름). 숫자가 아니면 PriceError."""
    if v is None:
        return None
    if isinstance(v, bool):
        raise PriceError(f'{field}을(를) 숫자로 적어 주세요.')
    if isinstance(v, (int, float)):
        d = _dec(v)
    else:
        s = str(v).strip().replace(',', '').replace('원', '').replace('₩', '').strip()
        if s in ('', '-'):
            return None
        d = _dec(s)
    if d is None or not d.is_finite():
        raise PriceError(f'{field}을(를) 숫자로 적어 주세요.')
    if abs(d) > 10_000_000_000:          # quantize 전에 — '1e40' 같은 값이 InvalidOperation(500)으로 새지 않게
        raise PriceError(f'{field}이(가) 너무 커요.')
    n = int(d.quantize(Decimal(1), rounding=ROUND_HALF_UP))
    if n < 0 and not allow_negative:
        raise PriceError(f'{field}은(는) 0보다 작을 수 없어요.')
    if abs(n) > 10_000_000_000:
        raise PriceError(f'{field}이(가) 너무 커요.')
    return n


_PY_RE = re.compile(r'(\d+(?:\.\d+)?)')


def parse_pyeong(label) -> Optional[float]:
    """'18평'·'30_(4등급/3상)'·'1Way / 6'·'17+6'·'7(5)' → 첫 숫자(평). 숫자가 없으면 None."""
    if label is None:
        return None
    if isinstance(label, (int, float)) and not isinstance(label, bool):
        return float(label)
    m = _PY_RE.search(str(label))
    return float(m.group(1)) if m else None


# ── DB ───────────────────────────────────────────────────────────────
def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


def ensure_tables(conn) -> None:
    for ddl in _DDL:
        conn.execute(ddl)
    # 1단계(12-03): 자재 기준가의 매입 원가(VAT 포함) — 받침대처럼 판매 줄에 원가가 바로 붙는 자재용. 비면 '원가 모름'.
    cols = {r[1] for r in conn.execute('PRAGMA table_info(est_sale_rate)')}
    if 'cost_vat_incl' not in cols:
        conn.execute('ALTER TABLE est_sale_rate ADD COLUMN cost_vat_incl INTEGER')


@contextmanager
def _conn():
    """users.db 연결 — with 끝에서 커밋(빠뜨리면 쓴 것이 다 사라짐)."""
    global _table_ready
    with _db()._get_connection() as conn:
        if not _table_ready:
            ensure_tables(conn)
            _table_ready = True
        yield conn
        conn.commit()


@contextmanager
def _wconn():
    """쓰기용 — 읽고 확인한 뒤 쓰는 사이에 다른 요청이 끼지 못하게 처음부터 쓰기 잠금(BEGIN IMMEDIATE).
    같은 판 두 개를 동시에 '사용 시작'해 사용 중인 판이 둘이 되는 일 등을 막는다. 예외면 커밋 없이 닫혀 되돌려짐."""
    with _conn() as conn:
        if not conn.in_transaction:
            conn.execute('BEGIN IMMEDIATE')
        yield conn


def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _log(conn, actor: str, tbl: str, row_id, action: str, field: str = '', before=None, after=None, at: str = '') -> None:
    conn.execute('INSERT INTO est_price_log (at, actor, tbl, row_id, action, field, before, after) VALUES (?,?,?,?,?,?,?,?)',
                 (at or _now(), actor or '', tbl, row_id, action, field,
                  None if before is None else str(before), None if after is None else str(after)))


def _rows(cur) -> List[dict]:
    cols = [c[0] for c in cur.description]
    return [dict(zip(cols, r)) for r in cur.fetchall()]


# 12-03 다시 잡기 뒤 — 새 표(est_product)에 줄이 생기면 옛 판 표는 읽기 전용(되돌리는 길로만 남김, 구조안 2-6).
# 옛 판에 넣거나 고치면 새 견적·단가 화면이 그 값을 안 읽어 조용히 사라지므로 막는다.
BOOKS_FROZEN_MSG = ('단가표 판은 더 쓰지 않아요(12-03부터 모델별 단가). 받은 단가는 「견적 단가」 화면이나 '
                    'est_products.record_source 로 넣어 주세요.')


def books_frozen(conn) -> bool:
    try:
        return conn.execute('SELECT 1 FROM est_product LIMIT 1').fetchone() is not None
    except sqlite3.OperationalError as e:
        if 'no such table' in str(e):
            return False
        raise


def _refuse_if_frozen(conn) -> None:
    if books_frozen(conn):
        raise PriceError(BOOKS_FROZEN_MSG)


# ── 넣기(일회성 스크립트가 쓴다 — conn 을 받아 대상 DB 를 고를 수 있게) ──
def import_book(conn, book: dict, items: Iterable[dict], actor: str) -> dict:
    """판 하나와 그 줄을 넣는다. 같은 source_key 판이 이미 있으면 아무것도 쓰지 않는다(다시 돌려도 중복 없음).
    돌려줌: {'book_id', 'created': bool, 'items': 넣은 줄 수}. 커밋은 부르는 쪽이 한다."""
    ensure_tables(conn)
    _refuse_if_frozen(conn)
    items = list(items)
    r = conn.execute('SELECT id FROM est_price_book WHERE source_key=?', (book['source_key'],)).fetchone()
    if r:
        n = conn.execute('SELECT COUNT(*) FROM est_price_item WHERE book_id=?', (r[0],)).fetchone()[0]
        return {'book_id': r[0], 'created': False, 'items': n}
    if not items:   # 빈 판을 만들면 다음 넣기에서 '이미 있음'으로 건너뛰어 영영 비어 있게 된다
        raise PriceError(f"줄이 없는 판은 넣지 않아요: {book.get('title') or book['source_key']}")
    now = _now()
    status = book.get('status') or 'draft'
    if status not in BOOK_STATUS:
        raise PriceError(f'판 상태가 잘못됐어요: {status}')
    scope = book.get('scope') or 'single'
    if scope not in BOOK_SCOPES:
        raise PriceError(f'판 범위가 잘못됐어요: {scope}')
    cur = conn.execute(
        'INSERT INTO est_price_book (source_key, brand, vendor, base_month, scope, title, status, source, source_file, '
        'source_sheet, default_discount_pct, note, created_by, created_at, updated_by, updated_at) '
        'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
        (book['source_key'], book['brand'], book['vendor'], book.get('base_month') or '', scope,
         book.get('title') or '', status, book.get('source') or 'import', book.get('source_file') or '',
         book.get('source_sheet') or '', book.get('default_discount_pct'), book.get('note') or '',
         actor, now, actor, now))
    bid = cur.lastrowid
    n = 0
    for sort, it in enumerate(items, start=1):
        cat = it.get('category') or 'single'
        if cat not in CATEGORIES:
            raise PriceError(f'구분이 잘못됐어요: {cat}')
        conn.execute(
            'INSERT INTO est_price_item (book_id, sort, category, kind, subkind, mode, direction, grade, phase, material, '
            'pyeong, pyeong_label, multi_capacity_w, model, model_raw, list_price, buy_price, buy_vat_included, '
            'pipe_spec, power_cable, breaker, note, updated_by, updated_at) '
            'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (bid, sort, cat, it.get('kind') or '', it.get('subkind') or '', it.get('mode') or '',
             it.get('direction') or '', it.get('grade') or '', it.get('phase') or '', it.get('material') or '',
             it.get('pyeong'), it.get('pyeong_label') or '', it.get('multi_capacity_w'), it.get('model') or '',
             it.get('model_raw') or '', it.get('list_price'), it.get('buy_price'), it.get('buy_vat_included'),
             it.get('pipe_spec') or '', it.get('power_cable') or '', it.get('breaker') or '', it.get('note') or '',
             actor, now))
        n += 1
    _log(conn, actor, 'est_price_book', bid, 'import', 'items', None, n, at=now)
    return {'book_id': bid, 'created': True, 'items': n}


def import_keyed(conn, table: str, rows: Iterable[dict], actor: str) -> dict:
    """판매 기준가·도급비 항목 넣기 — source_key 가 이미 있으면 건너뜀. 돌려줌 {'new', 'skipped'}."""
    ensure_tables(conn)
    if table not in ('est_sale_rate', 'est_labor_item'):
        raise PriceError('넣을 수 없는 표예요.')
    now = _now()
    new = skipped = 0
    for r in rows:
        if conn.execute(f'SELECT 1 FROM {table} WHERE source_key=?', (r['source_key'],)).fetchone():
            skipped += 1
            continue
        if table == 'est_sale_rate':
            st = r.get('status') or 'candidate'
            if st not in RATE_STATUS:
                raise PriceError(f'기준가 상태가 잘못됐어요: {st}')
            cur = conn.execute(
                'INSERT INTO est_sale_rate (source_key, item_code, name, spec, unit, kind_filter, pyeong_from, pyeong_to, '
                'price, status, valid_from, source, note, sort, created_at, updated_by, updated_at) '
                'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                (r['source_key'], r['item_code'], r.get('name') or '', r.get('spec') or '', r.get('unit') or '',
                 r.get('kind_filter') or '', r.get('pyeong_from'), r.get('pyeong_to'), r.get('price'), st,
                 r.get('valid_from') or '', r.get('source') or '', r.get('note') or '', r.get('sort') or 0,
                 now, actor, now))
        else:
            if r.get('trade') not in LABOR_TRADES:
                raise PriceError(f'공종이 잘못됐어요: {r.get("trade")}')
            cur = conn.execute(
                'INSERT INTO est_labor_item (source_key, code, trade, name, spec, unit, price, remark, valid_from, '
                'source_version, sort, updated_by, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)',
                (r['source_key'], r.get('code') or '', r['trade'], r.get('name') or '', r.get('spec') or '',
                 r.get('unit') or '', r.get('price'), r.get('remark') or '', r.get('valid_from') or '',
                 r.get('source_version') or '', r.get('sort') or 0, actor, now))
        _log(conn, actor, table, cur.lastrowid, 'import', at=now)
        new += 1
    return {'new': new, 'skipped': skipped}


# ── 읽기 ─────────────────────────────────────────────────────────────
def list_books() -> List[dict]:
    with _conn() as conn:
        books = _rows(conn.execute(
            'SELECT b.*, (SELECT COUNT(*) FROM est_price_item i WHERE i.book_id=b.id) AS n_items, '
            '(SELECT COUNT(*) FROM est_price_item i WHERE i.book_id=b.id AND i.active=1 AND i.buy_price IS NULL) AS n_no_buy '
            'FROM est_price_book b ORDER BY CASE b.status WHEN \'active\' THEN 0 WHEN \'draft\' THEN 1 ELSE 2 END, '
            'b.brand, b.vendor, b.base_month DESC, b.id DESC'))
    for b in books:
        b['status_label'] = BOOK_STATUS.get(b['status'], b['status'])
        b['scope_label'] = BOOK_SCOPES.get(b['scope'], b['scope'])
    return books


def _item_view(it: dict, discount_pct) -> dict:
    it = dict(it)
    it['category_label'] = CATEGORIES.get(it['category'], it['category'])
    vat = it.get('buy_vat_included')
    it['sale'] = sale_price(it.get('buy_price'), discount_pct) if it.get('category') == 'single' else None
    it['cost'] = cost_price(it.get('buy_price'), None if vat is None else bool(vat))
    return it


def get_book(book_id: int) -> dict:
    with _conn() as conn:
        rows = _rows(conn.execute('SELECT * FROM est_price_book WHERE id=?', (book_id,)))
        if not rows:
            raise LookupError('없는 판이에요.')
        items = _rows(conn.execute('SELECT * FROM est_price_item WHERE book_id=? ORDER BY sort', (book_id,)))
    b = rows[0]
    b['status_label'] = BOOK_STATUS.get(b['status'], b['status'])
    b['scope_label'] = BOOK_SCOPES.get(b['scope'], b['scope'])
    disc = b['default_discount_pct'] if b['default_discount_pct'] is not None else DEFAULT_DISCOUNT_PCT
    b['discount_pct'] = disc
    return {'book': b, 'items': [_item_view(i, disc) for i in items]}


def list_sale_rates() -> List[dict]:
    with _conn() as conn:
        rows = _rows(conn.execute('SELECT * FROM est_sale_rate ORDER BY sort, id'))
    for r in rows:
        r['status_label'] = RATE_STATUS.get(r['status'], r['status'])
    return rows


def list_labor() -> List[dict]:
    with _conn() as conn:
        return _rows(conn.execute('SELECT * FROM est_labor_item ORDER BY sort, id'))


def recent_log(tbl: str = '', row_id: Optional[int] = None, limit: int = 200) -> List[dict]:
    q, args = 'SELECT * FROM est_price_log', []
    if tbl:
        q += ' WHERE tbl=?'
        args.append(tbl)
        if row_id is not None:
            q += ' AND row_id=?'
            args.append(row_id)
    q += ' ORDER BY id DESC LIMIT ?'
    args.append(max(1, min(int(limit), 1000)))
    with _conn() as conn:
        return _rows(conn.execute(q, args))


# ── 고치기 ───────────────────────────────────────────────────────────
# 칸 이름 → (화면 이름, 종류). 종류: text · won · num · vat · bool · choice
_ITEM_FIELDS = {
    'category': ('구분', 'choice'), 'kind': ('종류', 'text'), 'subkind': ('세부', 'text'), 'mode': ('냉방·냉난방', 'text'),
    'direction': ('방향', 'text'), 'grade': ('등급', 'text'), 'phase': ('전기', 'text'), 'material': ('자재', 'text'),
    'pyeong_label': ('평형', 'text'), 'multi_capacity_w': ('멀티 능력(W)', 'num'), 'model': ('모델', 'text'),
    'list_price': ('출하가', 'won'), 'buy_price': ('거래처 판매가', 'won'), 'buy_vat_included': ('VAT', 'vat'),
    'pipe_spec': ('배관', 'text'), 'power_cable': ('전원선', 'text'), 'breaker': ('차단기', 'text'),
    'note': ('비고', 'text'), 'active': ('쓰기', 'bool'),
}
_RATE_FIELDS = {
    'name': ('항목', 'text'), 'spec': ('규격·조건', 'text'), 'unit': ('단위', 'text'), 'kind_filter': ('적용 종류', 'text'),
    'price': ('판매 단가', 'won'), 'status': ('상태', 'rate_status'), 'valid_from': ('적용 시작일', 'date'),
    'note': ('근거·메모', 'text'), 'cost_vat_incl': ('매입 원가(VAT 포함)', 'won'),
}
_LABOR_FIELDS = {
    'name': ('품명', 'text'), 'spec': ('규격', 'text'), 'unit': ('단위', 'text'), 'price': ('도급 단가', 'won_signed'),
    'remark': ('비고', 'text'), 'active': ('쓰기', 'bool'),
}
_TEXT_MAX = 200


def _clean(field: str, kind: str, label: str, v) -> Any:
    if kind == 'text':
        s = '' if v is None else str(v).strip()
        if len(s) > _TEXT_MAX:
            raise PriceError(f'{label}이(가) 너무 길어요({_TEXT_MAX}자까지).')
        return s
    if kind == 'won':
        return parse_won(v, label)
    if kind == 'won_signed':     # 도급비 '2대 이상 당일 설치 대당 차감' 같은 음수 항목이 있다
        return parse_won(v, label, allow_negative=True)
    if kind == 'num':
        n = parse_won(v, label)
        return n
    if kind == 'vat':
        if v in (None, '', 'unknown'):
            return None
        if str(v) in ('1', 'true', 'True', 'incl'):
            return 1
        if str(v) in ('0', 'false', 'False', 'excl'):
            return 0
        raise PriceError('VAT 포함 여부를 골라 주세요.')
    if kind == 'bool':
        if str(v) in ('1', 'true', 'True'):
            return 1
        if str(v) in ('0', 'false', 'False'):
            return 0
        raise PriceError(f'{label} 값이 잘못됐어요.')
    if kind == 'choice':
        if v not in CATEGORIES:
            raise PriceError(f'{label}을(를) 목록에서 골라 주세요.')
        return v
    if kind == 'rate_status':
        if v not in RATE_STATUS:
            raise PriceError(f'{label}을(를) 목록에서 골라 주세요.')
        return v
    if kind == 'date':
        s = '' if v is None else str(v).strip()
        if s and not re.fullmatch(r'\d{4}-\d{2}-\d{2}', s):
            raise PriceError(f'{label}은(는) 2026-12-01 처럼 적어 주세요.')
        return s
    raise PriceError('고칠 수 없는 칸이에요.')


def _update_row(conn, table: str, row: dict, fields: dict, changes: dict, version, actor: str) -> int:
    """바뀐 칸만 쓰고 칸마다 기록을 남긴다. 버전이 다르면 StaleVersion. 돌려줌: 바뀐 칸 수."""
    try:
        ver = int(version)
    except (TypeError, ValueError):
        raise PriceError('잘못된 요청이에요(버전).')
    if ver != row['version']:
        raise StaleVersion('다른 사람이 먼저 고쳤어요.')
    sets, args, logs = [], [], []
    for k, v in (changes or {}).items():
        if k not in fields:
            raise PriceError(f'고칠 수 없는 칸이에요: {k}')
        label, kind = fields[k]
        nv = _clean(k, kind, label, v)
        if nv == row[k]:
            continue
        sets.append(f'{k}=?')
        args.append(nv)
        logs.append((k, row[k], nv))
    if not sets:
        return 0
    now = _now()
    if table == 'est_price_item' and any(k == 'pyeong_label' for k, _, _ in logs):
        sets.append('pyeong=?')
        args.append(parse_pyeong(changes.get('pyeong_label')))
    sets += ['updated_by=?', 'updated_at=?', 'version=version+1']
    args += [actor, now, row['id'], ver]
    cur = conn.execute(f'UPDATE {table} SET {", ".join(sets)} WHERE id=? AND version=?', args)
    if cur.rowcount != 1:
        raise StaleVersion('다른 사람이 먼저 고쳤어요.')
    for k, b, a in logs:
        _log(conn, actor, table, row['id'], 'edit', k, b, a, at=now)
    return len(logs)


def update_item(item_id: int, changes: dict, version, actor: str) -> int:
    with _wconn() as conn:
        _refuse_if_frozen(conn)
        rows = _rows(conn.execute(
            'SELECT i.*, b.status AS book_status FROM est_price_item i JOIN est_price_book b ON b.id=i.book_id WHERE i.id=?',
            (item_id,)))
        if not rows:
            raise LookupError('없는 줄이에요.')
        if rows[0]['book_status'] != 'draft':
            raise PriceError('초안 판만 고칠 수 있어요. [판 복사]로 새 판을 만들어 고쳐 주세요.')
        return _update_row(conn, 'est_price_item', rows[0], _ITEM_FIELDS, changes, version, actor)


def update_sale_rate(rate_id: int, changes: dict, version, actor: str) -> int:
    with _wconn() as conn:
        rows = _rows(conn.execute('SELECT * FROM est_sale_rate WHERE id=?', (rate_id,)))
        if not rows:
            raise LookupError('없는 항목이에요.')
        return _update_row(conn, 'est_sale_rate', rows[0], _RATE_FIELDS, changes, version, actor)


def confirm_rates(item_code: str, rows, actor: str) -> dict:
    """판매 기준가 종류별 확정(12-03 부장님 "종류별로 확정"). 화면에서 그 종류만 걸러 놓고 남은 후보 줄을 한 번에 확정한다.
    rows = [{'id', 'version'}] — 화면에 보인 그대로. 서버가 줄마다 종류·상태·버전을 다시 보고, 맞는 줄만 confirmed 로 바꾸고
    줄마다 est_price_log 에 남긴다. 안 된 줄은 까닭과 함께 돌려준다(조용히 넘기지 않음). 이미 확정·안 씀인 줄은 건드리지 않는다."""
    code = str(item_code or '').strip()
    if not code:
        raise PriceError('확정할 종류를 먼저 골라 주세요.')
    if not isinstance(rows, list) or not rows:
        raise PriceError('확정할 후보 줄이 없어요.')
    if len(rows) > 500:
        raise PriceError('한 번에 500줄까지 확정할 수 있어요.')
    want, seen = [], set()
    for r in rows:
        try:
            rid = int(str(r.get('id')))               # '7'·7 만 — 1.7·True 같은 값은 거절
        except (AttributeError, TypeError, ValueError):
            raise PriceError('잘못된 요청이에요(줄).')
        if rid in seen:                               # 같은 줄이 두 번 오면 한 번만
            continue
        seen.add(rid)
        want.append((rid, r.get('version')))
    done, skipped = [], []
    with _wconn() as conn:
        have = {x['id']: x for x in _rows(conn.execute(
            f'SELECT * FROM est_sale_rate WHERE id IN ({",".join("?" * len(want))})', [i for i, _ in want]))}
        for rid, ver in want:
            row = have.get(rid)
            if row is None:
                skipped.append({'id': rid, 'why': '없는 줄'})
            elif row['item_code'] != code:
                skipped.append({'id': rid, 'why': '다른 종류'})
            elif row['status'] != 'candidate':
                skipped.append({'id': rid, 'why': f"이미 '{RATE_STATUS.get(row['status'], row['status'])}'"})
            elif row['price'] is None:
                skipped.append({'id': rid, 'why': '판매 단가가 비어 있음'})
            else:
                try:
                    _update_row(conn, 'est_sale_rate', row, _RATE_FIELDS, {'status': 'confirmed'}, ver, actor)
                    done.append(rid)
                except StaleVersion:
                    skipped.append({'id': rid, 'why': '다른 사람이 먼저 고침'})
    return {'confirmed': done, 'skipped': skipped}


def update_labor_item(labor_id: int, changes: dict, version, actor: str) -> int:
    with _wconn() as conn:
        rows = _rows(conn.execute('SELECT * FROM est_labor_item WHERE id=?', (labor_id,)))
        if not rows:
            raise LookupError('없는 항목이에요.')
        return _update_row(conn, 'est_labor_item', rows[0], _LABOR_FIELDS, changes, version, actor)


_BOOK_FIELDS = {
    'title': ('판 이름', 'text'), 'base_month': ('기준 달', 'month'), 'note': ('메모', 'text'),
    'default_discount_pct': ('기본 할인율', 'pct'),
}


def update_book(book_id: int, changes: dict, version, actor: str) -> int:
    """판 이름·기준 달·메모·기본 할인율. 초안만(메모는 언제나)."""
    with _wconn() as conn:
        _refuse_if_frozen(conn)
        rows = _rows(conn.execute('SELECT * FROM est_price_book WHERE id=?', (book_id,)))
        if not rows:
            raise LookupError('없는 판이에요.')
        row = rows[0]
        try:
            ver = int(version)
        except (TypeError, ValueError):
            raise PriceError('잘못된 요청이에요(버전).')
        if ver != row['version']:
            raise StaleVersion('다른 사람이 먼저 고쳤어요.')
        sets, args, logs = [], [], []
        for k, v in (changes or {}).items():
            if k not in _BOOK_FIELDS:
                raise PriceError(f'고칠 수 없는 칸이에요: {k}')
            label, kind = _BOOK_FIELDS[k]
            if k != 'note' and row['status'] != 'draft':
                raise PriceError('초안 판만 고칠 수 있어요. 메모만 바꿀 수 있어요.')
            if kind == 'month':
                nv = '' if v is None else str(v).strip()
                if nv and not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', nv):
                    raise PriceError('기준 달은 2026-12 처럼 적어 주세요.')
            elif kind == 'pct':
                if v in (None, ''):
                    nv = None
                else:
                    d = _dec(str(v).replace('%', '').strip())
                    if d is None or d < 0 or d >= 100:
                        raise PriceError('할인율은 0 이상 100 미만 숫자로 적어 주세요.')
                    nv = float(d)
            else:
                nv = _clean(k, kind, label, v)
            if nv == row[k]:
                continue
            sets.append(f'{k}=?')
            args.append(nv)
            logs.append((k, row[k], nv))
        if not sets:
            return 0
        now = _now()
        cur = conn.execute(f'UPDATE est_price_book SET {", ".join(sets)}, updated_by=?, updated_at=?, version=version+1 '
                           'WHERE id=? AND version=?', args + [actor, now, book_id, ver])
        if cur.rowcount != 1:
            raise StaleVersion('다른 사람이 먼저 고쳤어요.')
        for k, b, a in logs:
            _log(conn, actor, 'est_price_book', book_id, 'edit', k, b, a, at=now)
        return len(logs)


def copy_book(book_id: int, actor: str, title: str = '', base_month: str = '') -> int:
    """판 복사 → 새 초안. 줄을 모두 옮긴다(고친 기록은 옮기지 않음). 돌려줌: 새 판 id."""
    base_month = (base_month or '').strip()
    if base_month and not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', base_month):
        raise PriceError('기준 달은 2026-12 처럼 적어 주세요.')
    title = (title or '').strip()
    if len(title) > _TEXT_MAX:
        raise PriceError('판 이름이 너무 길어요.')
    with _wconn() as conn:
        _refuse_if_frozen(conn)
        rows = _rows(conn.execute('SELECT * FROM est_price_book WHERE id=?', (book_id,)))
        if not rows:
            raise LookupError('없는 판이에요.')
        b = rows[0]
        now = _now()
        key = f'copy:{book_id}:{datetime.now().strftime("%Y%m%d%H%M%S%f")}'
        cur = conn.execute(
            'INSERT INTO est_price_book (source_key, brand, vendor, base_month, scope, title, status, source, source_file, '
            'source_sheet, copied_from, default_discount_pct, note, created_by, created_at, updated_by, updated_at) '
            'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (key, b['brand'], b['vendor'], base_month or b['base_month'], b['scope'],
             title or f'{b["title"]} (복사)', 'draft', 'copy', b['source_file'], b['source_sheet'], book_id,
             b['default_discount_pct'], '', actor, now, actor, now))
        nid = cur.lastrowid
        cols = ('sort, category, kind, subkind, mode, direction, grade, phase, material, pyeong, pyeong_label, '
                'multi_capacity_w, model, model_raw, list_price, buy_price, buy_vat_included, pipe_spec, power_cable, '
                'breaker, note, active')
        n = conn.execute(f'INSERT INTO est_price_item (book_id, {cols}, updated_by, updated_at) '
                         f'SELECT ?, {cols}, ?, ? FROM est_price_item WHERE book_id=? ORDER BY sort',
                         (nid, actor, now, book_id)).rowcount
        _log(conn, actor, 'est_price_book', nid, 'copy', 'from', book_id, n, at=now)
    return nid


def activate_book(book_id: int, actor: str) -> dict:
    """'사용 시작' — 이 판을 사용 중으로, 같은 브랜드·거래처·범위의 사용 중인 판은 지난 판으로(한 트랜잭션)."""
    with _wconn() as conn:
        _refuse_if_frozen(conn)
        rows = _rows(conn.execute('SELECT * FROM est_price_book WHERE id=?', (book_id,)))
        if not rows:
            raise LookupError('없는 판이에요.')
        b = rows[0]
        if b['status'] == 'active':
            raise PriceError('이미 사용 중인 판이에요.')
        n = conn.execute('SELECT COUNT(*) FROM est_price_item WHERE book_id=? AND active=1', (book_id,)).fetchone()[0]
        if not n:
            raise PriceError('줄이 없는 판은 사용할 수 없어요.')
        if not (b['base_month'] or '').strip():
            raise PriceError('기준 달을 먼저 적어 주세요.')
        now = _now()
        olds = [r[0] for r in conn.execute(
            "SELECT id FROM est_price_book WHERE status='active' AND brand=? AND vendor=? AND scope=? AND id<>?",
            (b['brand'], b['vendor'], b['scope'], book_id)).fetchall()]
        for oid in olds:
            conn.execute("UPDATE est_price_book SET status='retired', updated_by=?, updated_at=?, version=version+1 "
                         'WHERE id=?', (actor, now, oid))
            _log(conn, actor, 'est_price_book', oid, 'retire', 'status', 'active', 'retired', at=now)
        conn.execute("UPDATE est_price_book SET status='active', activated_by=?, activated_at=?, updated_by=?, "
                     'updated_at=?, version=version+1 WHERE id=?', (actor, now, actor, now, book_id))
        _log(conn, actor, 'est_price_book', book_id, 'activate', 'status', b['status'], 'active', at=now)
    return {'retired': olds}


def summary(conn: Optional[sqlite3.Connection] = None) -> dict:
    """판·줄·기준가·도급비 개수(넣기 스크립트 확인용). 표를 만들지 않는다 — 읽기 전용 연결에서도 돈다(표가 없으면 0)."""
    names = {'books': 'est_price_book', 'items': 'est_price_item', 'rates': 'est_sale_rate', 'labor': 'est_labor_item'}

    def _q(c):
        have = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'est_%'")}
        return {k: (c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] if t in have else 0) for k, t in names.items()}
    if conn is not None:
        return _q(conn)
    with _conn() as c:
        return _q(c)
