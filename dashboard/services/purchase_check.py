"""매입 확인 · 원가 자동 입력 (2026-11-30) — 그룹웨어 /purchases.

부장님 요청(11-30): 삼한(삼성)·엘림(LG) 거래처 장부를 종이로 매니저에게 돌려 "내 공사 것이 맞는지·견적과 같은지·
겹치지 않는지" 보게 하던 일을 자동으로. 원가(제품대·도급비)를 하는 사람만 입력하는 문제도 함께.
설계 docs/designs/purchase-check-design-2026-11-30.md.

  · 자료: 이카운트 밤 대조(ecount_recon)가 읽은 매입 전표 — 거래처 장부와 금액이 1원까지 같다(11-30 조사).
  · 밤마다(run) 공사별로 매입을 모아 점검하고, 이상한 공사만 담당 매니저에게 묻는다(화면은 결과만 읽음).
  · 원가 칸 쓰기(부장님 11-30 결정):
      ② 이상 없는 공사는 바로 넣는다.
      ① 물어본 공사라도 확정 뒤 45일이 지나면 빈칸만 '미확인'으로 넣는다.
      사람이 넣은 값은 덮어쓰지 않고 묻는다. 우리가 넣은 값만 새 매입으로 고친다(매입이 빠지면 비운다).
  · 쓰기는 시트 쓰기 대기열(purchase_cost_push) — 바뀐 원가 칸 + _version+1, 쓰는 순간 지금 값이 예상과 다르면 안 씀.
  · ③ 견적 예상 원가는 시트에 넣지 않고 화면에서 비교만.
  · 11-30 조용한 실패 점검 반영: DB 커밋, 'apply' 는 답할 때 본 칸·값만, 매입이 빠진 우리 값 되돌림, 견적을 못 읽은 밤은
    바로 넣지 않음, 쓰기 결과(넣음·넣는 중·안 씀·실패)를 기록대로 보여 줌, 보낸 답은 되돌리기 막음, 경영지원 묶음 나눠 보내기.
"""

import hashlib
import json
import os
import re
import threading
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from typing import Dict, List, Optional, Tuple

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

COST_FIELDS = ('제품대', '도급비', '자재비', '기타비')
QUEUE_OP = 'purchase_cost_push'
CODE_RE = re.compile(r'^[GRN]\d{4}-[A-Z]{2,3}$')
INTERNAL_CODE_RE = re.compile(r'^(0+|프로젝트\d*)$')    # 내부 묶음 코드('000' 공통·'프로젝트1' 팀) — 공사가 아님
UNCONFIRMED_DAYS = 45            # ① 확정 뒤 이만큼 지나면 미확인으로 빈칸 채움
NOCONF_DAYS = 30                 # 확정 없이 매입이 이만큼 지나면 묻는다
EST_TOL = 0.05                   # 견적 제품대와 5% 넘게 다르면 묻는다
EST_TOL_WON = 50000
MARGIN_RATIO = 0.95              # 원가가 공급가 매출의 95%를 넘으면 묻는다
MIN_SHEET_ROWS = 3000
READ_MAX_AGE_H = 80              # 금요일 밤 읽기를 월요일 밤까지 씀(주말엔 대조가 안 돎)
TOL = 10                         # 원 단위 반올림 차이
QUEUED_ALERT_H = 24              # 대기열에 넣은 뒤 이만큼 지나도 '넣는 중'이면 실패로 바꾸고 알림
SLACK_BLOCK_MAX = 2800

# 거래처 → 원가 칸 기본표 — 11-30 공사 현황에 이미 들어간 원가와 이카운트 매입을 맞춰 배운 것(한 칸으로 90% 넘게 간 거래처).
#   거래처 이름에 이 낱말이 들어 있으면 그 칸. 경영지원이 화면에서 정한 것(purchase_vendor_field)이 먼저.
DEFAULT_VENDOR_FIELDS = (
    ('삼한공조', '제품대'), ('엘림공조', '제품대'), ('주원씨앤아이', '제품대'), ('일산캐리어', '제품대'),
    ('[중고]재고자산', '제품대'),
    ('아이티(시공)', '도급비'), ('제이와이공조', '도급비'), ('정성시스템', '도급비'), ('가인공조', '도급비'),
    ('다인공조', '도급비'), ('태성공조', '도급비'), ('건우공조', '도급비'), ('토탈홈케어', '도급비'),
    ('김석홍', '도급비'), ('영암공조', '도급비'), ('모아시스템', '도급비'), ('현시스탬', '도급비'),
    ('에스제이시스템', '도급비'), ('미리시스템', '도급비'),
    ('일산전기조명', '자재비'),
    ('지급운반비', '기타비'), ('서울크레인', '기타비'), ('리베이트(지급)', '기타비'), ('베테랑퀵', '기타비'),
    ('삼일스카이', '기타비'), ('사다리차', '기타비'), ('고철', '기타비'),
    # 큐플레이스(공사 소개 인테리어 플랫폼) — 소개받은 공사를 하면 공사한 달 말에 수수료를 냄.
    #   경영지원이 이카운트에 '큐플레이스' 매입전표로 공사 코드와 함께 넣음 → 공사 원가는 기타비(12-01 부장님)
    ('큐플레이스', '기타비'),
)
PRODUCT_BRANDS = (('삼한공조', '삼성'), ('엘림공조', 'LG'), ('주원씨앤아이', 'LG'), ('일산캐리어', '캐리어'))

KIND_ORDER = ('code', 'missing', 'cancel', 'noconf', 'sheet', 'link', 'dup', 'brand', 'est', 'margin', 'vendor')
ADMIN_ONLY = ('vendor',)
# 제품 매입이 안 보이는 공사(12-01 부장님 — 거래처·이카운트가 코드를 잘못 적으면 진짜 담당은 '내 공사'에서 못 봄).
#   삼한은 경영지원이 월말에 몰아 넣으므로 공사 시작 다음 달 10일이 지나서 묻는다. 후보 매입은 공사 시작 앞뒤 기간에서.
MISSING_GRACE_DAY = 10
CAND_BEFORE_DAYS, CAND_AFTER_DAYS = 60, 45
MAX_CANDS = 8

_DDL = [
    '''CREATE TABLE IF NOT EXISTS purchase_kv (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL DEFAULT ''
    )''',
    # 매니저 답 — 공사(코드)마다 한 줄. fp(매입 전표) 가 같을 때만 유효. seen = 'apply' 때 본 시트 값 {칸: [시트, 매입]}
    '''CREATE TABLE IF NOT EXISTS purchase_marks (
        code TEXT PRIMARY KEY,
        fp TEXT NOT NULL DEFAULT '',
        choice TEXT NOT NULL DEFAULT '',
        memo TEXT NOT NULL DEFAULT '',
        seen TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT '',
        sent INTEGER NOT NULL DEFAULT 0
    )''',
    # 이카운트 전표 → 다른 공사(시트에 없는 코드·취소 공사로 들어온 매입을 매니저가 이어 준 것)
    '''CREATE TABLE IF NOT EXISTS purchase_links (
        line_id TEXT PRIMARY KEY,
        eco_code TEXT NOT NULL DEFAULT '',
        code TEXT NOT NULL DEFAULT '',
        from_code TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT '',
        sent INTEGER NOT NULL DEFAULT 0
    )''',
    # 원가 칸에 넣은 기록 — 되돌리기와 '우리가 넣은 값' 판단에 씀. state: queued → done·skipped·failed
    '''CREATE TABLE IF NOT EXISTS purchase_cost_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT NOT NULL,
        field TEXT NOT NULL,
        before INTEGER NOT NULL DEFAULT 0,
        after INTEGER NOT NULL DEFAULT 0,
        mode TEXT NOT NULL DEFAULT '',
        fp TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT '',
        state TEXT NOT NULL DEFAULT 'queued',
        note TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE INDEX IF NOT EXISTS ix_purchase_cost_log_code ON purchase_cost_log (code, field)',
    '''CREATE TABLE IF NOT EXISTS purchase_vendor_field (
        keyword TEXT PRIMARY KEY,
        field TEXT NOT NULL,
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT ''
    )''',
    # '제품 매입이 안 보여요' 답(12-01) — 같은 공사의 다른 질문 답(purchase_marks)과 섞이지 않게 따로.
    #   choice: claim(후보 매입을 이 공사로 이음, seen=줄 id) · none(제품 매입이 따로 없는 공사) · ask(모르겠어요 → 경영지원)
    '''CREATE TABLE IF NOT EXISTS purchase_missing (
        code TEXT PRIMARY KEY,
        choice TEXT NOT NULL,
        memo TEXT NOT NULL DEFAULT '',
        seen TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT '',
        sent INTEGER NOT NULL DEFAULT 0
    )''',
]
_table_ready = False
_run_lock = threading.Lock()


class PurchaseUnavailable(Exception):
    """자료(시트·이카운트 읽기)를 제대로 못 읽음 — 화면은 지난 결과, 쓰기는 하지 않는다."""


class AlreadySent(ValueError):
    """경영지원에 이미 보낸 답 — 되돌리지 않는다."""


def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


@contextmanager
def _conn():
    """users.db 연결 — 끝에 커밋(UserDatabase._get_connection 은 닫기만 한다. 빠뜨리면 쓴 것이 다 사라짐, 11-30 점검)."""
    global _table_ready
    with _db()._get_connection() as conn:
        if not _table_ready:
            for ddl in _DDL:
                conn.execute(ddl)
            _table_ready = True
        yield conn
        conn.commit()


def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _kv_get(key: str) -> str:
    with _conn() as conn:
        r = conn.execute('SELECT value FROM purchase_kv WHERE key=?', (key,)).fetchone()
    return r[0] if r else ''


def _kv_set(key: str, value: str) -> None:
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO purchase_kv (key, value) VALUES (?, ?)', (key, value))


def _fp(*parts) -> str:
    return hashlib.sha1(json.dumps(parts, ensure_ascii=False, sort_keys=True, default=str).encode()).hexdigest()[:16]


def num(v) -> int:
    """시트 금액 칸('₩2,245,454'·'') → 원. 수식('=')·오류('#REF!')·숫자 아닌 글자('확인중')는 ValueError — 판단하지 않음."""
    if v is None or isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return int(round(v)) if v == v else 0
    s = str(v).strip()
    if not s:
        return 0
    if s.startswith(('=', '#')):
        raise ValueError('수식·오류 칸')
    t = re.sub(r'[₩원,\s]', '', s)
    if not re.fullmatch(r'-?\d+(\.\d+)?', t):
        raise ValueError('숫자가 아닌 칸')
    return int(round(float(t)))


def from_date() -> str:
    """이 날 이후 매입이 들어온 공사만 본다. 처음엔 11월부터 — 지난 매입을 한꺼번에 채우는 소급은 따로(백업·승인)."""
    return (os.getenv('PURCHASE_CHECK_FROM') or '2026-11-01').strip()


def max_writes() -> int:
    try:
        return int(os.getenv('PURCHASE_CHECK_MAX_WRITES', '100'))
    except ValueError:
        return 100


def write_enabled() -> bool:
    """원가 칸 쓰기 — .env PURCHASE_CHECK_WRITE=true 일 때만(처음엔 화면만 켜고 결과를 본 뒤 켬)."""
    return os.getenv('PURCHASE_CHECK_WRITE', '').strip().lower() in ('1', 'true', 'yes')


# ── 거래처 ──────────────────────────────────────────────────────────
def norm_partner(p: str) -> str:
    s = str(p or '')
    s = s.replace('（', '(').replace('）', ')')
    s = re.sub(r'\(주\)|주식회사', '', s)
    return re.sub(r'\s+', '', s)


def short_partner(p: str) -> str:
    """화면용 짧은 이름 — '（주）삼한공조시스템' → '삼한', '정성시스템/노성현' → '정성'."""
    s = norm_partner(p).split('/')[0]
    s = re.sub(r'(공조시스템|공조|시스템|이엔지|에어컨)$', '', s) or s
    return s[:8]


def vendor_map() -> List[Tuple[str, str]]:
    """(낱말, 원가 칸) — 경영지원이 정한 것 먼저, 그다음 기본표."""
    with _conn() as conn:
        rows = conn.execute('SELECT keyword, field FROM purchase_vendor_field').fetchall()
    custom = [(norm_partner(k), f) for k, f in rows if f in COST_FIELDS]
    return custom + [(norm_partner(k), f) for k, f in DEFAULT_VENDOR_FIELDS]


def field_of(partner: str, vmap: List[Tuple[str, str]]) -> Optional[str]:
    p = norm_partner(partner)
    for k, f in vmap:
        if k and k in p:
            return f
    return None


def brand_of(partner: str) -> str:
    p = norm_partner(partner)
    for k, b in PRODUCT_BRANDS:
        if k in p:
            return b
    return ''


def set_vendor_field(partner: str, field: str, by: str) -> None:
    if field not in COST_FIELDS:
        raise ValueError('원가 칸을 골라 주세요.')
    key = norm_partner(partner).split('/')[0]
    if not key:
        raise ValueError('거래처 이름이 비었어요.')
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO purchase_vendor_field (keyword, field, by_name, at) VALUES (?, ?, ?, ?)',
                     (key, field, by, _now()))


# ── 이카운트 매입 ────────────────────────────────────────────────────
def latest_read() -> Tuple[Optional[dict], str]:
    """밤 대조가 남긴 가장 최근 성공한 이카운트 읽기 (자료, 'M/D HH:MM' 기준) — 오래됐으면 (None, 사유).
    최근 파일이 실패 파일이면 그 전 성공 파일을 쓰되 기준 시각에 '(지난 읽기)'를 붙인다."""
    from dashboard.services import ecount_recon as er
    files = sorted(er.OUT_DIR.glob('ecount_read_*.json'), key=lambda p: p.stat().st_mtime, reverse=True) \
        if er.OUT_DIR.exists() else []
    skipped = 0
    for p in files[:6]:
        try:
            data = er.load_read(p)
        except Exception as e:
            skipped += 1
            logger.warning(f'[매입 확인] 이카운트 읽기 파일 건너뜀 {p.name}: {type(e).__name__}: {e}')
            continue
        age = er.read_age_hours(p)
        if age is None or age > READ_MAX_AGE_H:
            return None, f'이카운트 읽기가 오래됐어요({p.name})'
        st = str(data.get('started') or '')
        try:
            t = datetime.fromisoformat(st.replace('Z', '+00:00')).astimezone()
            basis = f'{t.month}/{t.day} {t:%H:%M}'
        except ValueError:
            basis = ''
        return data, basis + (' (최근 읽기 실패 — 지난 읽기)' if skipped else '')
    return None, '이카운트 읽기 파일이 없어요'


def lines_of(data: dict) -> List[dict]:
    """매입 전표 줄 — 매출전표·입금보고서는 뺀다(ecount_recon 과 같은 규칙)."""
    from dashboard.services import ecount_recon as er
    out = []
    for r in (data.get('buy') or {}).get('rows') or []:
        if r.get('typ') in er.NOT_BUY_TYPES:
            continue
        d = str(r.get('d') or '')
        m = re.match(r'(\d{4})/(\d{2})/(\d{2})\s*(-?\d+)?', d)
        if not m:
            continue
        code = str(r.get('code') or '').strip().upper()
        out.append({'id': f"{m.group(1)}{m.group(2)}{m.group(3)}{m.group(4) or ''}|{r.get('partner') or ''}|{r.get('s') or 0}",
                    'date': f'{m.group(1)}-{m.group(2)}-{m.group(3)}', 'slip': d,
                    'code': code, 'eco': code, 'site': str(r.get('site') or '').strip(),
                    'partner': str(r.get('partner') or '').strip(), 's': int(r.get('s') or 0),
                    'v': int(r.get('v') or 0), 'typ': r.get('typ') or ''})
    return out


# ── 판정 ────────────────────────────────────────────────────────────
def _addr_key(addr: str):
    from dashboard.services.project_checks import addr_key
    return addr_key(addr)


def _confirm(r: dict) -> str:
    return str(r.get('공사 확정') or '').strip()[:10]


def _canceled(r: dict) -> bool:
    return not _confirm(r) and '취소' in str(r.get('수금 관련 특이사항') or '')


def owner_of(code: str) -> str:
    return code.split('-', 1)[1] if '-' in code else ''


def missing_due(start: str, today: date) -> bool:
    """공사 시작 다음 달 10일이 지났나 — 삼한 매입은 월말에 몰아 들어온다."""
    try:
        d = date.fromisoformat(start)
    except ValueError:
        return False
    y, m = (d.year + 1, 1) if d.month == 12 else (d.year, d.month + 1)
    return today >= date(y, m, MISSING_GRACE_DAY)


def sheet_costs(r: dict) -> Dict[str, Optional[int]]:
    """원가 칸 지금 값 — 수식·오류·글자 칸은 None(판단하지 않음, project_pm_formula_cost_cells)."""
    out: Dict[str, Optional[int]] = {}
    for f in COST_FIELDS:
        try:
            out[f] = num(r.get(f))
        except ValueError:
            out[f] = None
    return out


def ours_last() -> Dict[Tuple[str, str], int]:
    """(코드, 칸) → 우리가 마지막으로 넣은 값(넣었거나 넣는 중인 것). 안 쓴(skipped)·실패(failed) 기록은 우리 값이 아님."""
    with _conn() as conn:
        rows = conn.execute("SELECT code, field, after FROM purchase_cost_log WHERE state IN ('queued', 'done') "
                            'ORDER BY id').fetchall()
    return {(c, f): a for c, f, a in rows}


def judge(code: str, r: dict, lines: List[dict], vmap, est: Optional[dict], ours: Dict[Tuple[str, str], int],
          today: date, by_addr: Optional[dict] = None) -> dict:
    """공사 하나 → {flags:[...], put:{칸: 원}, sheet:{칸: 원}, writes:{칸: 원}, differ, ...}. 순수 함수(시험 쉬움).
    writes 의 0 은 '우리가 넣은 값을 비움'(그 칸 매입이 다른 공사로 옮겨 감)."""
    flags: List[dict] = []
    put: Dict[str, int] = {}
    unknown: Dict[str, int] = {}
    for ln in lines:
        f = field_of(ln['partner'], vmap)
        if f:
            put[f] = put.get(f, 0) + ln['s']
        else:
            unknown[ln['partner']] = unknown.get(ln['partner'], 0) + ln['s']
    sheet = sheet_costs(r)
    conf = _confirm(r)
    first = min((ln['date'] for ln in lines), default='')

    if lines and _canceled(r):
        flags.append({'kind': 'cancel', 'q': '취소된 공사로 매입이 들어왔어요',
                      'qs': f"매입 {len(lines)}건", 'ask': '이 매입은 어느 공사 것인가요?',
                      'why': '공사 현황에서 취소된 공사예요. 다른 공사로 옮겨야 원가가 맞아요.'})
    elif lines and not conf and (today - date.fromisoformat(first)).days >= NOCONF_DAYS:
        flags.append({'kind': 'noconf', 'q': '확정 전 공사로 매입이 들어왔어요',
                      'qs': f'첫 매입 {first[5:].replace("-", "/")}',
                      'ask': '이 공사가 확정됐나요?', 'why': f'매입이 들어온 지 {NOCONF_DAYS}일이 넘었는데 공사 확정 날짜가 비어 있어요.'})

    linked = [ln for ln in lines if ln.get('linked')]
    if linked:
        flags.append({'kind': 'link', 'q': '다른 코드에서 이어 온 매입이 있어요',
                      'qs': f"{linked[0].get('from') or linked[0].get('eco')} → 이 공사 · {len(linked)}건",
                      'ask': '이어 온 매입이 이 공사 것인가요?',
                      'why': '다른 사람이 이카운트의 다른 코드로 들어온 매입을 이 공사로 이었어요.'})

    # 같은 금액 두 번(반품 짝 없이) · 짝 없는 반품 — 제품 거래처만(신용정보 수수료·크레인처럼 되풀이 비용은 겹침이 아님)
    prod = [ln for ln in lines if field_of(ln['partner'], vmap) == '제품대']
    pos: Dict[Tuple[str, int], List[dict]] = {}
    for ln in prod:
        if ln['s'] > 0:
            pos.setdefault((norm_partner(ln['partner']), ln['s']), []).append(ln)
    negs = [ln for ln in prod if ln['s'] < 0]
    for ln in negs:      # 같은 금액 반품이 있으면 짝을 지워 둠
        k = (norm_partner(ln['partner']), -ln['s'])
        if pos.get(k):
            pos[k].pop()
    twice = [v for v in pos.values() if len(v) > 1]
    loose_neg = [ln for ln in negs if not any(
        norm_partner(x['partner']) == norm_partner(ln['partner']) and x['s'] == -ln['s'] for x in prod)]
    if twice:
        a = twice[0][0]
        flags.append({'kind': 'dup', 'q': '같은 금액 매입이 두 번 있어요',
                      'qs': f"{short_partner(a['partner'])} {a['s']:,}원 × {len(twice[0])}",
                      'ask': '두 매입 모두 이 공사 것인가요?', 'why': '같은 거래처에서 같은 금액이 다른 전표로 두 번 들어왔어요.'})
    elif loose_neg:
        rest = sum(ln['s'] for ln in prod)
        flags.append({'kind': 'dup', 'q': '들어왔다가 반품된 매입이 섞여 있어요',
                      'qs': f'반품 {len(loose_neg)}건 · 남은 제품 매입 {rest:,}원',
                      'ask': f'반품하고 남은 {rest:,}원이 맞나요?', 'why': '반품 금액이 나간 금액과 달라 일부만 반품됐거나 다른 제품으로 바뀐 것 같아요.'})

    brands: Dict[str, int] = {}
    for ln in lines:
        b = brand_of(ln['partner'])
        if b:
            brands[b] = brands.get(b, 0) + ln['s']
    live = [b for b, v in brands.items() if v > TOL]
    if len(live) > 1:
        flags.append({'kind': 'brand', 'q': '두 회사 제품이 함께 들어왔어요', 'qs': ' · '.join(live),
                      'ask': '두 회사 제품을 모두 이 공사에 썼나요?',
                      'why': '한 공사에 여러 제조사 제품 매입이 남아 있어요. 바꾼 뒤 반품이 빠졌을 수 있어요.'})

    # 주소 비교는 하지 않는다 — 이카운트 전표의 현장은 경영지원이 시트 주소를 옮겨 적은 것이라 늘 같다(11-30 미리 돌려 보기
    #   124줄 모두 같음). 거래처 장부의 배송지로 맞춰 보는 것은 2단계.

    est_p = ((est or {}).get('cost') or {}).get('제품대') or 0
    if est_p and put.get('제품대'):
        d = put['제품대'] - est_p
        if abs(d) > max(EST_TOL * est_p, EST_TOL_WON):
            more = '많아요' if d > 0 else '적어요'
            flags.append({'kind': 'est', 'q': f'견적보다 제품 매입이 {abs(d) // 10000:,}만 원 {more}',
                          'qs': f"견적 제품대 {est_p:,} · 실제 {put['제품대']:,} ({d * 100 // est_p:+d}%)",
                          'ask': f"제품 매입 {put['제품대']:,}원이 맞나요?",
                          'why': f'확정 견적의 제품대 합계와 {abs(d) * 100 // est_p}% 달라요. 견적에 없던 품목이 더 나갔거나 빠졌을 수 있어요.'})

    try:
        sales = num(r.get('총액 1'))
    except ValueError:
        sales = 0
    total_cost = sum(v for v in put.values())
    if sales and total_cost > MARGIN_RATIO * sales:
        flags.append({'kind': 'margin', 'q': '원가가 매출에 가까워요',
                      'qs': f'매입 {total_cost:,} · 매출(공급가) {sales:,}',
                      'ask': '매입이 모두 이 공사 것인가요?', 'why': '원가가 매출의 95%를 넘어요. 다른 공사 매입이 섞였을 수 있어요.'})

    # 시트에 사람이 넣은 값이 다르면 묻고, 빈칸·우리가 넣은 값이면 쓸 후보. 우리가 넣었는데 그 칸 매입이 사라졌으면 비움(0)
    writes: Dict[str, int] = {}
    differ: Dict[str, Tuple[int, int]] = {}
    for f in COST_FIELDS:
        v = put.get(f, 0)
        cur = sheet.get(f)
        if cur is None:          # 수식·오류·글자 칸 — 건드리지 않음
            continue
        mine = ours.get((code, f))
        if v <= 0:               # 합이 0 이하(고철 판매·환급만, 다른 공사로 옮겨 감) — 우리가 넣은 값이면 비움
            if mine is not None and mine == cur and cur != 0:
                writes[f] = 0
            continue
        if abs(cur - v) <= TOL:
            continue
        if cur == 0 or mine == cur:
            writes[f] = v
        else:
            differ[f] = (cur, v)
    if differ:
        flags.append({'kind': 'sheet', 'q': '시트 원가가 매입과 달라요',
                      'qs': ' · '.join(f'{f} 시트 {c:,} / 매입 {v:,}' for f, (c, v) in differ.items()),
                      'ask': f"{'·'.join(differ)}를 매입대로 바꿀까요?",
                      'why': '시트에 사람이 넣은 값이 있어서 그대로 두었어요. 맞는 쪽을 골라 주세요.',
                      'differ': {f: [c, v] for f, (c, v) in differ.items()}})
    if unknown:
        p, v = next(iter(unknown.items()))
        flags.append({'kind': 'vendor', 'q': '원가 칸을 모르는 거래처예요', 'qs': f'{short_partner(p)} {v:,}원',
                      'ask': f'{norm_partner(p)} 매입은 어느 원가 칸인가요?',
                      'why': '처음 보는 거래처라 원가에 넣지 않았어요. 한 번 정하면 다음부터 그 칸으로 넣어요.',
                      'partner': p})
    flags.sort(key=lambda x: KIND_ORDER.index(x['kind']))
    return {'flags': flags, 'put': put, 'sheet': {f: sheet.get(f) for f in COST_FIELDS}, 'writes': writes,
            'differ': {f: [c, v] for f, (c, v) in differ.items()}, 'unknown': unknown, 'conf': conf, 'first': first}


def unconfirmed_due(conf: str, today: date) -> bool:
    try:
        return bool(conf) and date.fromisoformat(conf) + timedelta(days=UNCONFIRMED_DAYS) <= today
    except ValueError:
        return False


def decide_writes(item: dict, mark: Optional[dict], today: date, est_ok: bool) -> Tuple[str, Dict[str, int]]:
    """공사 하나를 오늘 밤 원가 칸에 쓸지 → (mode, {칸: 값}). 순수 함수.
    auto(② 이상 없음) · confirm(맞아요·시트가 맞아요·매입대로) · unconfirmed(① 45일, 빈칸만) · ''(안 씀)."""
    w = dict(item.get('writes') or {})
    sheet = item.get('sheet') or {}
    if item.get('orphan') or item.get('state') == 'sent':
        return '', {}
    if [f for f in item['flags'] if f['kind'] in ('cancel', 'noconf')] or not item.get('conf'):
        return '', {}                                   # 확정 전·취소 공사는 쓰지 않음
    clears = {f: v for f, v in w.items() if v == 0}      # 우리 값 비우기는 이상 여부와 상관없이(틀린 원가가 남지 않게)
    open_flags = [f for f in item['flags'] if f['kind'] not in ADMIN_ONLY]
    answered = bool(mark and mark.get('fp') == item.get('fp'))
    if not open_flags:
        if not est_ok:                                   # 견적 원가를 못 읽은 밤 — 견적 차이를 못 봤으니 바로 넣지 않음
            return ('auto', clears) if clears else ('', {})
        return ('auto', w) if w else ('', {})
    if answered and mark['choice'] in ('yes', 'keep', 'apply'):
        if mark['choice'] == 'apply':                    # 매입대로 — 답할 때 본 칸만, 지금 시트 값이 그때와 같을 때만
            try:
                seen = json.loads(mark.get('seen') or '{}')
            except ValueError:
                seen = {}
            for f, pair in seen.items():
                put_now = (item.get('put') or {}).get(f, 0)
                if f in (item.get('differ') or {}) and sheet.get(f) == pair[0] and put_now > 0:
                    w[f] = put_now
        return ('confirm', w) if w else ('', {})
    if unconfirmed_due(item.get('conf') or '', today):
        w = {f: v for f, v in w.items() if v > 0 and (sheet.get(f) or 0) == 0}
        w.update(clears)
        return ('unconfirmed', w) if w else ('', {})
    return ('auto', clears) if clears else ('', {})


# ── 밤 작업 ─────────────────────────────────────────────────────────
def running() -> bool:
    return _run_lock.locked()


def run(today: Optional[date] = None, apply: bool = True) -> dict:
    """밤 작업(화~토 02:30) — 공사별 매입 점검 → 결과 저장 → (켜져 있으면) 원가 칸 쓰기."""
    if not _run_lock.acquire(blocking=False):
        return {'ok': False, 'why': 'running'}
    try:
        return _run(today or date.today(), apply)
    except PurchaseUnavailable as e:
        _kv_set('last_error', json.dumps({'at': _now(), 'msg': str(e)}, ensure_ascii=False))
        logger.error(f'[매입 확인] 자료를 못 읽어 지난 결과를 그대로 둠: {e}', extra={'force_alert': True})
        return {'ok': False, 'why': str(e)}
    except Exception as e:      # 화면에도 '지난 결과'라고 보이게 남김(알림은 스케줄러가)
        try:
            _kv_set('last_error', json.dumps({'at': _now(), 'msg': f'{type(e).__name__}'}, ensure_ascii=False))
        except Exception:
            pass
        raise
    finally:
        _run_lock.release()


def _records() -> List[dict]:
    from dashboard.services.project_service import get_project_records
    try:
        recs = get_project_records() or []
    except Exception as e:
        raise PurchaseUnavailable(f'공사 현황을 읽지 못했어요: {type(e).__name__}: {e}') from e
    if len(recs) < MIN_SHEET_ROWS:
        raise PurchaseUnavailable(f'공사 현황이 {len(recs)}행만 읽혔어요(대체 자료일 수 있음)')
    return recs


def _links() -> Dict[str, Tuple[str, str]]:
    with _conn() as conn:
        return {lid: (c, f) for lid, c, f in conn.execute('SELECT line_id, code, from_code FROM purchase_links').fetchall()}


def _marks() -> Dict[str, dict]:
    with _conn() as conn:
        cur = conn.execute('SELECT code, fp, choice, memo, seen, by_name, at, sent FROM purchase_marks')
        return {r[0]: {'fp': r[1], 'choice': r[2], 'memo': r[3], 'seen': r[4], 'by': r[5], 'at': r[6], 'sent': r[7]}
                for r in cur.fetchall()}


def _alert_stuck_queue() -> None:
    cut = (datetime.now() - timedelta(hours=QUEUED_ALERT_H)).strftime('%Y-%m-%d %H:%M:%S')
    with _conn() as conn:
        n = conn.execute("SELECT COUNT(*) FROM purchase_cost_log WHERE state='queued' AND at < ?", (cut,)).fetchone()[0]
        conn.execute("UPDATE purchase_cost_log SET state='failed', note='대기열에서 처리되지 않음' "
                     "WHERE state='queued' AND at < ?", (cut,))
    if n:
        logger.error(f'[매입 확인] 원가 쓰기 {n}건이 {QUEUED_ALERT_H}시간 넘게 대기열에서 처리되지 않아 실패로 바꿈 — 대기열 확인',
                     extra={'force_alert': True})


def _cand_pool(items: List[dict], bad_lines: List[dict], marks: Dict[str, dict], vmap) -> List[dict]:
    """다른 데로 갔을 수 있는 제품 매입 — 시트에 없는 코드·담당이 [아니에요]라고 한 공사·취소/확정 전 공사·
    코드 모양이 틀린 매입. 이미 다른 코드에서 이어 온 줄은 뺀다(고르면 늘 '그사이 이어졌어요'로 막힘, 12-01 점검)."""
    pool: List[dict] = []

    def add(ln: dict, why: str) -> None:
        if ln.get('linked'):
            return
        if ln['s'] > 0 and field_of(ln['partner'], vmap) == '제품대':
            pool.append({'id': ln['id'], 'date': ln['date'], 'partner': short_partner(ln['partner']), 's': ln['s'],
                         'code': ln['code'], 'eco': ln.get('eco') or ln['code'], 'why': why})
    for it in items:
        m = marks.get(it['code'])
        if it.get('orphan'):
            for ln in it['lines']:
                add(ln, '시트에 없는 코드')
        elif m and m['choice'] == 'no' and m['fp'] == it['fp']:
            for ln in it['lines']:
                add(ln, '담당이 아니라고 한 매입')
        elif any(f['kind'] == 'cancel' for f in it['flags']):
            for ln in it['lines']:
                add(ln, '취소된 공사')
        elif any(f['kind'] == 'noconf' for f in it['flags']):
            for ln in it['lines']:
                add(ln, '확정 전 공사')
    for ln in bad_lines:
        add(ln, '코드 모양이 틀림')
    return pool


def _claim_alive(ma: Optional[dict], code: str, links: Dict[str, Tuple[str, str]]) -> bool:
    """'고른 매입을 이 공사로 이음' 답이 아직 살아 있나 — 이은 줄이 지워졌거나 다른 공사로 바뀌었으면 답이 없는 것으로 본다."""
    if not ma or ma['choice'] != 'claim':
        return bool(ma)
    try:
        ids = [str(x) for x in json.loads(ma.get('seen') or '[]')]
    except ValueError:
        return False
    return bool(ids) and all((links.get(i) or (None,))[0] == code for i in ids)


def _add_missing(items: List[dict], by_code: Dict[str, dict], dup_rows: set, groups: Dict[str, List[dict]],
                 bad_lines: List[dict], marks: Dict[str, dict], vmap, ests: Dict[str, dict], since: str, today: date,
                 links: Optional[Dict[str, Tuple[str, str]]] = None) -> Dict[str, int]:
    """제품 매입이 안 보이는 공사 — 확정됐고 공사 시작 다음 달 10일이 지났는데 이 코드로 들어온 제품 매입이 없고,
    확정 견적에 제품대가 있으며 시트 제품대도 비어 있는 공사. 진짜 담당이 다른 데로 간 매입을 찾게 한다(12-01 부장님)."""
    pool = _cand_pool(items, bad_lines, marks, vmap)
    by_item = {it['code']: it for it in items}
    answered = _missing_marks()
    links = links or {}
    skip = {'시작일 없음': 0, '견적 원가 칸 없음': 0, '시트 제품대 있음': 0}   # 빠진 이유(결과·로그에 남김, 12-01 점검)
    for code, r in by_code.items():
        if code in dup_rows or not CODE_RE.match(code) or not _confirm(r) or _canceled(r):
            continue
        ma = answered.get(code)
        if ma and not _claim_alive(ma, code, links):
            ma = None                                             # 이은 줄이 풀림 — 다시 묻는다
        if ma and ma['choice'] == 'none':
            continue                                              # 제품 매입이 따로 없는 공사라고 답함
        start = str(r.get('공사 시작') or '').strip()[:10]
        if not re.match(r'^\d{4}-\d{2}-\d{2}$', start):
            start = _confirm(r)                                   # 시작일이 비면 확정일로
            if not re.match(r'^\d{4}-\d{2}-\d{2}$', start):
                if _confirm(r) >= since:
                    skip['시작일 없음'] += 1
                continue
        if start < since or not missing_due(start, today):
            continue
        est = int(((ests.get(code) or {}).get('cost') or {}).get('제품대') or 0)
        try:
            sheet_prod = num(r.get('제품대'))
        except ValueError:
            sheet_prod = 1                                        # 수식·글자 칸 — 판단하지 않음(사람이 다룸)
        if sum(ln['s'] for ln in groups.get(code, []) if field_of(ln['partner'], vmap) == '제품대') > 0:
            continue
        if sheet_prod > 0:
            skip['시트 제품대 있음'] += 1                          # 사람이 넣은 제품대가 있음 — 묻지 않음
            continue
        if est <= 0:
            skip['견적 원가 칸 없음'] += 1
            continue
        if sum(ln['s'] for ln in groups.get(code, []) if field_of(ln['partner'], vmap) == '제품대') > 0:
            continue
        lo = (date.fromisoformat(start) - timedelta(days=CAND_BEFORE_DAYS)).isoformat()
        hi = (date.fromisoformat(start) + timedelta(days=CAND_AFTER_DAYS)).isoformat()
        cands = sorted((c for c in pool if lo <= c['date'] <= hi and c['code'] != code),
                       key=lambda c: abs(c['s'] - est))[:MAX_CANDS]
        flag = {'kind': 'missing', 'q': '제품 매입이 아직 안 보여요',
                'qs': f'견적 제품대 {est:,}원 · 공사 시작 {start[5:].replace("-", "/")}',
                'ask': '이 공사 제품은 어디서 매입했나요?',
                'why': ('공사 시작 다음 달 10일이 지났는데 이카운트에 이 공사 코드로 들어온 제품 매입이 없어요. '
                        '다른 코드로 들어갔을 수 있어요.' + (' 아래 매입 가운데 이 공사 것이 있으면 골라 주세요.' if cands else ''))}
        it = by_item.get(code)
        if it is not None:                                        # 도급비만 들어온 공사 — 같은 줄에 질문을 더함
            it['flags'] = sorted(it['flags'] + [flag], key=lambda x: KIND_ORDER.index(x['kind']))
            it['cands'] = cands
            if not ma and it.get('state') == 'ok':
                it['state'] = 'ask'
            continue
        items.append({'code': code, 'owner': owner_of(code), 'orphan': False, 'missing': True,
                      'site': str(r.get('현장 주소') or '')[:40], 'work': str(r.get('공사 내용') or '')[:40],
                      'conf': _confirm(r), 'lines': [], 'fp': _fp('missing', code), 'put': {}, 'sheet': sheet_costs(r),
                      'writes': {}, 'differ': {}, 'est': (ests.get(code) or {}).get('cost') or {}, 'has_est': True,
                      'cands': cands, 'flags': [flag], 'mode': '',
                      'state': ('sent' if ma['choice'] == 'ask' else 'ok') if ma else 'ask'})
    return skip


def _missing_marks() -> Dict[str, dict]:
    with _conn() as conn:
        cur = conn.execute('SELECT code, choice, memo, seen, by_name, at, sent FROM purchase_missing')
        return {r[0]: {'choice': r[1], 'memo': r[2], 'seen': r[3], 'by': r[4], 'at': r[5], 'sent': r[6]}
                for r in cur.fetchall()}


def _open_flags(it: dict, mark_: Optional[dict], miss: Optional[dict]) -> List[dict]:
    """아직 답을 기다리는 질문 — 다른 질문은 purchase_marks 답(fp 같을 때), 제품 매입 질문은 purchase_missing 답."""
    out = []
    for f in it['flags']:
        if f['kind'] in ADMIN_ONLY:
            continue
        if f['kind'] == 'missing':
            if not miss:
                out.append(f)
        elif not (mark_ and mark_['fp'] == it['fp']):
            out.append(f)
    return out


def _run(today: date, apply: bool) -> dict:
    data, basis = latest_read()
    if data is None:
        raise PurchaseUnavailable(basis)
    recs = _records()
    _alert_stuck_queue()
    by_code: Dict[str, dict] = {}
    dup_rows = set()
    for r in recs:
        c = str(r.get('프로젝트 코드') or '').strip()
        if not c:
            continue
        if c in by_code:
            dup_rows.add(c)
        by_code[c] = r
    by_addr: Dict[tuple, List[str]] = {}
    by_num: Dict[str, List[str]] = {}
    for c, r in by_code.items():
        k = _addr_key(str(r.get('현장 주소') or ''))
        if k:
            by_addr.setdefault(k, []).append(c)
        by_num.setdefault(c.split('-', 1)[0], []).append(c)
    vmap = vendor_map()
    links = _links()
    marks = _marks()
    ours = ours_last()
    est_ok = True
    try:
        from dashboard.services.project_checks import est_costs
        ests = est_costs()
    except Exception as e:
        est_ok, ests = False, {}
        logger.error(f'[매입 확인] 견적 원가를 못 읽어 오늘 밤은 원가를 바로 넣지 않음: {type(e).__name__}: {e}',
                     extra={'force_alert': True})

    # 오늘 이후 날짜 줄은 아직 굳지 않은 매입(엘림은 발주를 미리 넣고 전표를 그 자리에서 고침) — 어제까지만 본다(12-01 SB)
    lines, held = [], 0
    for ln in lines_of(data):
        if ln['date'] < today.isoformat():
            lines.append(ln)
        else:
            held += 1
    if held:
        logger.info(f'[매입 확인] 오늘({today}) 이후 날짜 매입 {held}줄은 날짜가 지난 뒤 맞춰 봄')
    since = from_date()
    groups: Dict[str, List[dict]] = {}
    bad_codes: Dict[str, int] = {}
    bad_lines: List[dict] = []
    for ln in lines:
        to, frm = links.get(ln['id']) or (None, None)
        code = to or ln['code']
        if to:
            ln = dict(ln, code=to, linked=True, **{'from': frm})
        if not code or not CODE_RE.match(code):
            if code and not INTERNAL_CODE_RE.match(code) and ln['date'] >= since:
                bad_codes[code] = bad_codes.get(code, 0) + 1      # 오타 코드 — 관리자에게 보여 줌
                bad_lines.append(ln)                              # 제품 매입이 없는 공사의 후보로도 씀
            continue
        groups.setdefault(code, []).append(ln)
    targets = {c for c, ls in groups.items() if any(ln['date'] >= since for ln in ls)}
    targets |= {c for (c, _f) in ours if c in by_code}      # 우리가 넣은 공사는 매입이 빠져도 다시 맞춤

    items, writes_all = [], []
    for code in sorted(targets):
        ls = sorted(groups.get(code, []), key=lambda x: (x['date'], x['slip']))
        r = by_code.get(code)
        fp = _fp([(ln['id'], ln['s'], ln['code']) for ln in ls])
        if r is None:
            # 후보 = 같은 번호(R4296-JSH → R4296-JK) + 같은 주소 공사. 후보 공사 담당에게도 보인다(12-01 부장님)
            k = next((_addr_key(ln['site']) for ln in ls if _addr_key(ln['site'])), None)
            cand = []
            for c in (by_num.get(code.split('-', 1)[0]) or []) + ((by_addr.get(k) or []) if k else []):
                if c != code and c not in cand:
                    cand.append(c)
            watchers = sorted({owner_of(c) for c in cand} - {owner_of(code), ''})
            item = {'code': code, 'owner': owner_of(code), 'orphan': True, 'site': ls[0]['site'][:40] if ls else '',
                    'work': '', 'conf': '', 'cand': cand[0] if len(cand) == 1 else '', 'cands_code': cand[:3],
                    'watchers': watchers, 'lines': ls, 'fp': fp,
                    'put': {}, 'sheet': {}, 'writes': {}, 'differ': {}, 'est': {},
                    'flags': [{'kind': 'code', 'q': '시트에 없는 코드로 들어온 매입이에요',
                               'qs': (f'비슷한 공사 {cand[0]}' if len(cand) == 1 else
                                      (f'비슷한 공사 {", ".join(cand[:3])}' if cand else '비슷한 공사를 찾지 못했어요')),
                               'ask': (f'이 매입이 {cand[0]} 공사 것인가요?' if len(cand) == 1 else '이 매입은 어느 공사 것인가요?'),
                               'why': f'이카운트에 {code}(으)로 들어왔는데 공사 현황에 그 코드가 없어요.'}]}
        else:
            j = judge(code, r, ls, vmap, ests.get(code), ours, today, by_addr)
            if code in dup_rows:
                j['flags'].insert(0, {'kind': 'sheet', 'q': '공사 현황에 같은 코드가 두 줄이에요', 'qs': code,
                                      'ask': '공사 현황에서 한 줄을 정리해 주세요', 'why': '줄이 둘이라 원가 칸에 넣지 않았어요.'})
                j['writes'] = {}
            if not ls and not j['writes']:
                continue                                          # 우리 값과 같고 매입도 없음 — 보여 줄 것 없음
            item = {'code': code, 'owner': owner_of(code), 'orphan': False,
                    'site': str(r.get('현장 주소') or '')[:40], 'work': str(r.get('공사 내용') or '')[:40],
                    'lines': ls, 'fp': fp, **j, 'est': (ests.get(code) or {}).get('cost') or {},
                    'has_est': code in ests}
            if any(f['kind'] == 'cancel' for f in j['flags']):      # 코드를 다시 매기며 옛 코드를 취소로 남긴 경우(12-01 점검)
                cand = [c for c in (by_num.get(code.split('-', 1)[0]) or []) if c != code and not _canceled(by_code[c])]
                item['cands_code'] = cand[:3]
                item['watchers'] = sorted({owner_of(c) for c in cand} - {owner_of(code), ''})
        m = marks.get(code)
        answered = bool(m and m['fp'] == fp)
        open_flags = [f for f in item['flags'] if f['kind'] not in ADMIN_ONLY]
        if answered and m['choice'] == 'no':
            item['state'] = 'sent'
        elif open_flags and not answered:
            item['state'] = 'ask'
        else:
            item['state'] = 'ok'
        mode, w = decide_writes(item, m, today, est_ok)
        if mode and w:
            writes_all.append({'code': code, 'fields': w, 'expect': {f: item['sheet'].get(f) or 0 for f in w},
                               'mode': mode, 'fp': fp, 'by': (m or {}).get('by') or ''})
        item['mode'] = mode
        item['writes'] = w if mode else {}
        items.append(item)

    if est_ok:
        miss_skip = _add_missing(items, by_code, dup_rows, groups, bad_lines, marks, vmap, ests, since, today, links)
    else:
        miss_skip = {'견적을 못 읽은 밤': 1}
        logger.warning('[매입 확인] 견적 원가를 못 읽어 오늘 밤은 제품 매입이 안 보이는 공사를 찾지 않음')
    if any(miss_skip.values()):
        logger.info('[매입 확인] 제품 매입 확인에서 빠진 공사: ' + ', '.join(f'{k} {v}' for k, v in miss_skip.items() if v))

    applied, why = 0, ''
    if apply and writes_all:
        applied, why = _enqueue_writes(writes_all)
    out = {'at': _now(), 'basis': basis, 'since': since, 'items': items, 'writes': len(writes_all), 'applied': applied,
           'why_not': why, 'write_enabled': write_enabled(), 'est_ok': est_ok,
           'bad_codes': sorted(bad_codes.items(), key=lambda x: -x[1])[:20], 'missing_skip': miss_skip}
    _kv_set('result', json.dumps(out, ensure_ascii=False, default=str))
    _kv_set('last_error', '')
    logger.info(f'[매입 확인] 공사 {len(items)}개 · 물어볼 것 {sum(1 for i in items if i["state"] == "ask")} · '
                f'원가 쓸 것 {len(writes_all)} · 대기열 {applied}{" · " + why if why else ""}')
    return {'ok': True, 'items': len(items), 'writes': len(writes_all), 'applied': applied, 'why_not': why}


def _enqueue_writes(writes: List[dict]) -> Tuple[int, str]:
    """(대기열에 넣은 공사 수, 안 넣은 이유)."""
    if not write_enabled():
        return 0, '원가 쓰기 꺼짐'
    if len(writes) > max_writes():
        logger.error(f'[매입 확인] 원가 쓸 공사가 {len(writes)}개로 한도({max_writes()})를 넘어 하나도 쓰지 않음 — 확인 필요',
                     extra={'force_alert': True})
        return 0, f'한도({max_writes()}) 넘음'
    from dashboard.services.sheet_write_queue import enqueue
    from dashboard.utils.google_sheets import main_sheet_name
    sid = os.getenv('GOOGLE_SHEET_ID', '').strip()
    if not sid:
        logger.error('[매입 확인] 시트 ID 가 없어 원가를 쓰지 못함', extra={'force_alert': True})
        return 0, '시트 ID 없음'
    ids = []
    with _conn() as conn:
        for w in writes:
            for f, v in w['fields'].items():
                cur = conn.execute('INSERT INTO purchase_cost_log (code, field, before, after, mode, fp, by_name, at, state) '
                                   "VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'queued')",
                                   (w['code'], f, w['expect'].get(f) or 0, v, w['mode'], w['fp'], w['by'], _now()))
                ids.append(cur.lastrowid)
    items = [{'code': w['code'], 'fields': w['fields'], 'expect': w['expect']} for w in writes]
    enqueue(QUEUE_OP, {'sheet_id': sid, 'sheet_name': main_sheet_name(), 'items': items, 'log_ids': ids},
            meta={'source': 'purchase_check'})
    return len(writes), ''


# ── 원가 쓰기 (대기열) ───────────────────────────────────────────────
def _col(i: int) -> str:
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _set_log_state(log_ids: List[int], res: Dict[str, str], default: str, note: str = '') -> None:
    """기록 state — res 는 {코드: 'done'|'skipped:사유'}, 없는 코드는 default."""
    with _conn() as conn:
        for lid in log_ids or []:
            row = conn.execute('SELECT code FROM purchase_cost_log WHERE id=?', (lid,)).fetchone()
            if not row:
                continue
            state, _, why = res.get(row[0], default).partition(':')
            conn.execute('UPDATE purchase_cost_log SET state=?, note=? WHERE id=?', (state, why or note, lid))


def _write_items(payload: dict) -> Dict[str, str]:
    """원가 칸 + _version+1. 행은 쓰는 순간 코드로 다시 찾고, 지금 값이 밤에 본 값과 다르면 그 공사는 안 쓴다
    (그사이 사람이 고친 값을 덮지 않음 — 다음 밤에 다시 판단). 지금 값이 이미 넣을 값이면 넣은 것으로 본다(재시도)."""
    from dashboard.services.personal_cost_tabs import _svc
    svc = _svc()
    sid, name = payload['sheet_id'], payload['sheet_name']
    hdr = [str(h).strip() for h in svc.spreadsheets().values().get(
        spreadsheetId=sid, range=f"'{name}'!1:1").execute()['values'][0]]
    L = {f: _col(hdr.index(f)) for f in COST_FIELDS}
    vcol = _col(hdr.index('_version'))
    ccol = _col(hdr.index('프로젝트 코드'))
    ranges = [f"'{name}'!{ccol}2:{ccol}", f"'{name}'!{vcol}2:{vcol}"] + [f"'{name}'!{L[f]}2:{L[f]}" for f in COST_FIELDS]
    got = svc.spreadsheets().values().batchGet(spreadsheetId=sid, ranges=ranges,
                                               valueRenderOption='UNFORMATTED_VALUE').execute()['valueRanges']
    codes = [str(r[0]).strip() if r else '' for r in got[0].get('values', [])]
    vers = got[1].get('values', [])
    cur_cols = {f: got[2 + i].get('values', []) for i, f in enumerate(COST_FIELDS)}
    rows: Dict[str, List[int]] = {}
    for i, c in enumerate(codes):
        if c:
            rows.setdefault(c, []).append(i)
    data, res = [], {}
    for it in payload['items']:
        hit = rows.get(it['code'], [])
        if len(hit) != 1:
            res[it['code']] = f'skipped:공사 현황에 줄이 {len(hit)}개'
            continue
        i = hit[0]
        nows = {}
        for f in it['fields']:
            col = cur_cols[f]
            raw = col[i][0] if i < len(col) and col[i] else ''
            try:
                nows[f] = num(raw)
            except ValueError:
                nows[f] = None
        if all(nows[f] is not None and abs(nows[f] - (v or 0)) <= TOL for f, v in it['fields'].items()):
            res[it['code']] = 'done'                          # 이미 넣은 값(재시도) — 다시 쓰지 않음
            continue
        if any(nows[f] is None or abs(nows[f] - (it['expect'].get(f) or 0)) > TOL for f in it['fields']):
            res[it['code']] = 'skipped:그사이 시트 값이 바뀜'
            continue
        try:
            ver = int(float(vers[i][0])) if i < len(vers) and vers[i] and str(vers[i][0]).strip() else 0
        except (TypeError, ValueError):
            ver = 0
        for f, v in it['fields'].items():
            data.append({'range': f"'{name}'!{L[f]}{i + 2}", 'values': [[v if v else '']]})
        data.append({'range': f"'{name}'!{vcol}{i + 2}", 'values': [[str(ver + 1)]]})
        res[it['code']] = 'done'
    if data:
        svc.spreadsheets().values().batchUpdate(spreadsheetId=sid,
                                                body={'valueInputOption': 'RAW', 'data': data}).execute()
    return res


def _register_queue_handler():
    from dashboard.services.sheet_write_queue import register

    @register(QUEUE_OP)
    def _handle(payload: dict) -> None:
        try:
            res = _write_items(payload)
        except Exception as e:      # 대기열이 다시 시도한다 — 기록은 '실패'로(성공하면 다시 done 으로 바뀜)
            _set_log_state(payload.get('log_ids') or [], {}, 'failed', f'{type(e).__name__}')
            raise
        _set_log_state(payload.get('log_ids') or [], res, 'skipped', '')
        skipped = {c: s for c, s in res.items() if s != 'done'}
        if skipped:
            logger.warning('[매입 확인] 원가 안 씀: ' + ', '.join(f'{c}({s.partition(":")[2]})' for c, s in skipped.items()))
        done = [c for c, s in res.items() if s == 'done']
        if done:
            from dashboard.services.project_service import invalidate_project_cache
            invalidate_project_cache(None, trigger_refresh=True)
            logger.info(f'[매입 확인] 원가 넣음 {len(done)}개: ' + ', '.join(done[:20]))


_register_queue_handler()


# ── 화면 ────────────────────────────────────────────────────────────
def result() -> Optional[dict]:
    raw = _kv_get('result')
    if not raw:
        return None
    try:
        return json.loads(raw)
    except ValueError:
        return None


def last_error() -> dict:
    raw = _kv_get('last_error')
    try:
        return json.loads(raw) if raw else {}
    except ValueError:
        return {}


def _log_states() -> Dict[Tuple[str, str], dict]:
    """(코드, 칸) → 마지막 기록 {state, after, note}."""
    since = (datetime.now() - timedelta(days=60)).strftime('%Y-%m-%d')
    with _conn() as conn:
        rows = conn.execute('SELECT code, field, state, after, note FROM purchase_cost_log WHERE at >= ? ORDER BY id',
                            (since,)).fetchall()
    return {(c, f): {'state': s, 'after': a, 'note': n} for c, f, s, a, n in rows}


def view(me: str, see_all: bool, admin: bool) -> dict:
    """화면용 — 매니저는 내 공사만(금액이 있어 서버에서 거름), 경영지원·대표·관리자는 전체."""
    res = result()
    if res is None:
        return {'ready': False, 'items': [], 'basis': '', 'error': last_error()}
    marks = _marks()
    misses = _missing_marks()
    links = _links()
    logs = _log_states()
    out = []
    for it in res['items']:
        watch = bool(me) and it['owner'] != me and me in (it.get('watchers') or [])
        if not see_all and it['owner'] != me and not watch:
            continue
        m = marks.get(it['code'])
        mi = misses.get(it['code']) if any(f['kind'] == 'missing' for f in it['flags']) else None
        if mi and not _claim_alive(mi, it['code'], links):
            mi = None                                    # 이은 줄이 그사이 풀렸으면 다시 묻는다
        answered = bool(m and m['fp'] == it['fp'])        # 밤 뒤에 누른 답·되돌리기도 바로 보이게
        flags = [f for f in it['flags'] if admin or f['kind'] not in ADMIN_ONLY]
        open_flags = _open_flags(it, m, mi)
        if open_flags:
            state = 'ask'
        elif (answered and m['choice'] == 'no') or (mi and mi['choice'] == 'ask'):
            state = 'sent'
        else:
            state = 'ok'
        lines = [{'date': ln['date'][5:].replace('-', '/'), 'partner': short_partner(ln['partner']),
                  'site': ln['site'][:30], 's': ln['s'], 'hl': bool(ln.get('linked'))} for ln in it['lines']]
        vend: Dict[str, int] = {}
        for ln in it['lines']:
            k = short_partner(ln['partner'])
            vend[k] = vend.get(k, 0) + ln['s']
        cells = {f: logs[(it['code'], f)] for f in COST_FIELDS if (it['code'], f) in logs}
        out.append({'code': it['code'], 'owner': it['owner'], 'site': it['site'], 'work': it.get('work') or '',
                    'conf': it.get('conf') or '', 'orphan': it.get('orphan', False), 'cand': it.get('cand') or '',
                    'cands_code': it.get('cands_code') or [], 'watch': watch, 'missing': bool(it.get('missing')),
                    'cands': [dict(c, date=c['date'][5:].replace('-', '/')) for c in it.get('cands') or []],
                    'fp': it['fp'], 'flags': flags, 'lines': lines,
                    'vend': sorted(vend.items(), key=lambda x: -abs(x[1])),
                    'put': it.get('put') or {}, 'sheet': it.get('sheet') or {}, 'est': it.get('est') or {},
                    'has_est': bool(it.get('has_est')), 'mode': it.get('mode') or '', 'writes': it.get('writes') or {},
                    'log': cells, 'state': state,
                    'mark': {'choice': m['choice'], 'by': m['by'], 'at': m['at'], 'sent': m['sent']} if answered else None,
                    'miss': {'choice': mi['choice'], 'by': mi['by'], 'at': mi['at'], 'sent': mi['sent']} if mi else None})
    return {'ready': True, 'items': out, 'basis': res.get('basis') or '', 'at': res.get('at') or '',
            'since': res.get('since') or '', 'write_enabled': res.get('write_enabled', False),
            'why_not': res.get('why_not') or '', 'est_ok': res.get('est_ok', True),
            'bad_codes': (res.get('bad_codes') or []) if admin else [], 'error': last_error()}


def can_answer(code: str, me: str) -> str:
    """'owner'(코드 담당) · 'watch'(시트에 없는 코드의 비슷한 공사 담당 — 잇기만) · ''."""
    if not me:
        return ''
    if owner_of(code) == me:
        return 'owner'
    it = next((x for x in (result() or {}).get('items') or [] if x['code'] == code), None)
    return 'watch' if it and me in (it.get('watchers') or []) else ''


def mark_missing(code: str, choice: str, by: str, memo: str = '', line_ids: Optional[List[str]] = None) -> None:
    """'제품 매입이 안 보여요' 답 — claim(고른 후보 매입을 이 공사로 이음) · none(제품 매입이 따로 없음) · ask(모르겠어요)."""
    if choice not in ('claim', 'none', 'ask'):
        raise ValueError('잘못된 선택이에요.')
    if running():
        raise ValueError('지금 매입을 다시 맞춰 보는 중이에요. 1분쯤 뒤 다시 해 주세요.')
    it = next((x for x in (result() or {}).get('items') or [] if x['code'] == code), None)
    if it is None or not any(f['kind'] == 'missing' for f in it['flags']):
        raise ValueError('이 공사를 찾지 못했어요. 새로 고친 뒤 다시 해 주세요.')
    picked: List[dict] = []
    if choice == 'claim':
        ids = list(dict.fromkeys(str(x) for x in (line_ids or [])))
        by_id = {c['id']: c for c in it.get('cands') or []}
        picked = [by_id[i] for i in ids if i in by_id]
        if not picked or len(picked) != len(ids) or len(ids) > MAX_CANDS:
            raise ValueError('고른 매입을 찾지 못했어요. 새로 고친 뒤 다시 골라 주세요.')
    with _conn() as conn:
        old = conn.execute('SELECT sent, choice FROM purchase_missing WHERE code=?', (code,)).fetchone()
        if old and old[0]:
            raise AlreadySent('경영지원에 이미 보낸 공사예요. 바꾸려면 경영지원에 알려 주세요.')
        if old:
            raise ValueError('이미 답한 공사예요. 바꾸려면 되돌린 뒤 다시 해 주세요.')
        for c in picked:
            other = conn.execute('SELECT code FROM purchase_links WHERE line_id=?', (c['id'],)).fetchone()
            if other and other[0] != code:
                raise ValueError(f"{c['date'][5:].replace('-', '/')} {c['partner']} 매입은 그사이 {other[0]} 공사로 이어졌어요. "
                                 '새로 고쳐 주세요.')
            conn.execute('INSERT OR REPLACE INTO purchase_links (line_id, eco_code, code, from_code, by_name, at, sent) '
                         'VALUES (?, ?, ?, ?, ?, ?, 0)', (c['id'], c['eco'], code, c['code'], by, _now()))
        conn.execute('INSERT OR REPLACE INTO purchase_missing (code, choice, memo, seen, by_name, at, sent) '
                     'VALUES (?, ?, ?, ?, ?, ?, 0)',
                     (code, choice, (memo or '').strip()[:300], json.dumps([c['id'] for c in picked]), by, _now()))


def unmark_missing(code: str) -> None:
    with _conn() as conn:
        m = conn.execute('SELECT sent, choice, seen FROM purchase_missing WHERE code=?', (code,)).fetchone()
        if not m:
            return
        try:
            ids = [str(x) for x in json.loads(m[2] or '[]')]
        except ValueError:
            ids = []
        sent = bool(m[0]) or any((conn.execute('SELECT sent FROM purchase_links WHERE line_id=? AND code=?', (i, code))
                                  .fetchone() or (0,))[0] for i in ids)
        if sent:
            raise AlreadySent('경영지원에 이미 보낸 것이라 되돌릴 수 없어요. 경영지원에 알려 주세요.')
        for i in ids:
            conn.execute('DELETE FROM purchase_links WHERE line_id=? AND code=? AND sent=0', (i, code))
        conn.execute('DELETE FROM purchase_missing WHERE code=?', (code,))


def mark(code: str, fp: str, choice: str, by: str, memo: str = '', link_code: str = '',
         known_codes: Optional[set] = None) -> None:
    """매니저 답. yes=맞아요 · apply=시트 값보다 매입대로(본 칸·값만) · keep=시트가 맞아요 · no=아니에요(경영지원에게) ·
    link=다른 공사 것(시트에 없는 코드·취소 공사로 들어온 매입을 그 공사로)."""
    if choice not in ('yes', 'apply', 'keep', 'no', 'link'):
        raise ValueError('잘못된 선택이에요.')
    if not code or len(code) > 30 or not fp or len(fp) > 40:
        raise ValueError('잘못된 요청이에요.')
    if running():
        raise ValueError('지금 매입을 다시 맞춰 보는 중이에요. 1분쯤 뒤 다시 해 주세요.')
    memo = (memo or '').strip()[:300]
    res = result() or {}
    it = next((x for x in res.get('items') or [] if x['code'] == code), None)
    if it is None:
        raise ValueError('이 공사를 찾지 못했어요. 새로 고친 뒤 다시 해 주세요.')
    if it['fp'] != fp:
        raise ValueError('그사이 매입이 바뀌었어요. 새로 고친 뒤 다시 확인해 주세요.')
    seen = ''
    if choice == 'apply':
        sf = next((f for f in it['flags'] if f['kind'] == 'sheet' and f.get('differ')), None)
        if not sf:
            raise ValueError('바꿀 칸이 없어요. 새로 고쳐 주세요.')
        seen = json.dumps(sf['differ'], ensure_ascii=False)
    with _conn() as conn:
        old = conn.execute('SELECT sent, choice, fp FROM purchase_marks WHERE code=?', (code,)).fetchone()
        if old and old[0] and old[1] == 'no':
            raise AlreadySent('경영지원에 이미 보낸 공사예요. 바꾸려면 경영지원에 알려 주세요.')
        if old and old[2] == fp:      # 코드 담당·비슷한 공사 담당이 같이 볼 수 있어 나중 답이 앞 답을 덮지 않게(12-01 점검)
            raise ValueError('이미 답한 공사예요. 바꾸려면 되돌린 뒤 다시 해 주세요.')
        if choice == 'link':
            link_code = (link_code or '').strip().upper()
            if not CODE_RE.match(link_code):
                raise ValueError('공사 코드를 G1234-AB 모양으로 넣어 주세요.')
            if link_code == code:
                raise ValueError('지금 공사와 같은 코드예요.')
            if known_codes is not None and link_code not in known_codes:
                raise ValueError(f'{link_code} 공사를 찾지 못했어요. 코드를 다시 확인해 주세요.')
            moved = 0
            for ln in it['lines']:
                other = conn.execute('SELECT code FROM purchase_links WHERE line_id=?', (ln['id'],)).fetchone()
                if other and other[0] not in (code, link_code):
                    continue                              # 다른 사람이 이미 다른 공사로 이은 줄 — 덮지 않음
                conn.execute('INSERT OR REPLACE INTO purchase_links (line_id, eco_code, code, from_code, by_name, at, sent) '
                             'VALUES (?, ?, ?, ?, ?, ?, 0)', (ln['id'], ln.get('eco') or ln['code'], link_code, code, by, _now()))
                moved += 1
            if not moved:
                raise ValueError('이 매입은 그사이 다른 공사로 이어졌어요. 새로 고쳐 주세요.')
        conn.execute('INSERT OR REPLACE INTO purchase_marks (code, fp, choice, memo, seen, by_name, at, sent) '
                     'VALUES (?, ?, ?, ?, ?, ?, ?, 0)', (code, fp, choice, memo, seen, by, _now()))


def unmark(code: str) -> None:
    """답 되돌리기 — 경영지원에 이미 보낸 것('아니에요'·잇기)은 되돌리지 않는다(경영지원이 모르게 바뀌지 않게)."""
    with _conn() as conn:
        m = conn.execute('SELECT sent, choice FROM purchase_marks WHERE code=?', (code,)).fetchone()
        sent_links = conn.execute('SELECT COUNT(*) FROM purchase_links WHERE from_code=? AND sent=1', (code,)).fetchone()[0]
        if (m and m[0] and m[1] in ('no', 'link')) or sent_links:
            raise AlreadySent('경영지원에 이미 보낸 것이라 되돌릴 수 없어요. 경영지원에 알려 주세요.')
        claimed = set()
        for (seen,) in conn.execute("SELECT seen FROM purchase_missing WHERE choice='claim'").fetchall():
            try:
                claimed.update(str(x) for x in json.loads(seen or '[]'))
            except ValueError:
                pass
        conn.execute('DELETE FROM purchase_marks WHERE code=?', (code,))
        for (lid,) in conn.execute('SELECT line_id FROM purchase_links WHERE from_code=? AND sent=0', (code,)).fetchall():
            if lid not in claimed:          # 진짜 담당이 '제품 매입' 답으로 이은 줄은 그대로(12-01 점검)
                conn.execute('DELETE FROM purchase_links WHERE line_id=? AND sent=0', (lid,))


def recent_writes(days: int = 31) -> List[dict]:
    since = (datetime.now() - timedelta(days=days)).strftime('%Y-%m-%d')
    with _conn() as conn:
        rows = conn.execute("SELECT code, field, before, after, mode, by_name, at, state, note FROM purchase_cost_log "
                            "WHERE at >= ? ORDER BY id DESC LIMIT 500", (since,)).fetchall()
    return [dict(zip(('code', 'field', 'before', 'after', 'mode', 'by', 'at', 'state', 'note'), r)) for r in rows]


# ── 알림 ────────────────────────────────────────────────────────────
def _slack_id(name: str) -> str:
    try:
        from dashboard.services import hr
        with hr._conn() as conn:
            r = conn.execute("SELECT slack_id FROM hr_people WHERE name = ? AND status != '퇴사' ORDER BY id LIMIT 1",
                             (name,)).fetchone()
        return (r[0] or '').strip() if r else ''
    except Exception as e:
        logger.warning(f'[매입 확인] {name} 슬랙 ID 찾기 실패: {e}')
        return ''


def _base_url() -> str:
    return (os.getenv('GW_PUBLIC_URL') or 'https://gw.itg-aircon.com').rstrip('/')


def _open_button(action_id: str) -> dict:
    return {'type': 'actions', 'elements': [{'type': 'button', 'text': {'type': 'plain_text', 'text': '매입 확인 열기'},
                                             'url': f'{_base_url()}/purchases', 'action_id': action_id}]}


def _mrkdwn_esc(s: str) -> str:
    return str(s or '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def send_monthly_dm(today: Optional[date] = None) -> dict:
    """매월 5~7일 09:00 — 물어볼 것이 남은 매니저에게만 한 번(명령어 없이 [매입 확인 열기] 버튼).
    5일에 서버가 내려가 있었으면 6·7일에 보낸다(보낸 달은 kv 에)."""
    today = today or date.today()
    month = today.strftime('%Y-%m')
    if _kv_get('monthly_dm') == month:
        return {'ok': True, 'sent': 0, 'why': 'already'}
    res = result()
    if not res:
        return {'ok': False, 'why': 'no_result'}
    marks = _marks()
    misses = _missing_marks()
    per: Dict[str, int] = {}
    for it in res['items']:
        if _open_flags(it, marks.get(it['code']), misses.get(it['code'])):
            for who in {it['owner'], *(it.get('watchers') or [])}:
                per[who] = per.get(who, 0) + 1
    if not per:
        _kv_set('monthly_dm', month)
        return {'ok': True, 'sent': 0}
    from slack_sdk import WebClient
    from dashboard.services.staff_directory import suffix_to_owner
    tok = os.getenv('SLACK_BOT_TOKEN', '').strip()
    if not tok:
        return {'ok': False, 'why': 'no_token'}
    c = WebClient(token=tok)
    owners = suffix_to_owner()
    sent, miss = 0, []
    for ini, n in sorted(per.items()):
        name = owners.get(ini.upper()) or ''
        uid = _slack_id(name) if name else ''
        if not uid:
            miss.append(ini)
            continue
        text = f'확인할 매입이 {n}건 있어요. 겹치거나 견적과 다른 매입, 제품 매입이 안 보이는 공사만 골랐어요.'
        try:
            ch = ((c.conversations_open(users=uid).get('channel') or {}) or {}).get('id', '')
            c.chat_postMessage(channel=ch, text=text, unfurl_links=False,
                               blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}, _open_button('purchase_open')])
            sent += 1
        except Exception as e:
            miss.append(ini)
            logger.warning(f'[매입 확인] {ini} DM 실패: {e}')
    _kv_set('monthly_dm', month)
    if miss:
        logger.error(f'[매입 확인] 월초 알림을 못 보낸 매니저: {", ".join(miss)}', extra={'force_alert': True})
    return {'ok': not miss, 'sent': sent, 'miss': miss}


def send_sb_digest() -> dict:
    """평일 09:10 — 매니저가 '아니에요'로 보낸 것·다른 공사로 이은 매입(이카운트 코드 고칠 것)·원가 칸을 모르는 새 거래처를
    경영지원(SB)에게 한 번에. 블록 글자 한도에 맞춰 나눠 보내고, 보낸 줄만 '보냄'으로 표시한다."""
    with _conn() as conn:
        nos = conn.execute("SELECT code, memo, by_name FROM purchase_marks WHERE choice='no' AND sent=0").fetchall()
        miss_asks = conn.execute("SELECT code, memo, by_name FROM purchase_missing WHERE choice='ask' AND sent=0").fetchall()
        lks = conn.execute('SELECT eco_code, code, by_name, COUNT(*) FROM purchase_links WHERE sent=0 '
                           'GROUP BY eco_code, code, by_name').fetchall()
    res = result() or {}
    try:
        known = set(json.loads(_kv_get('vendors_told') or '[]'))
    except ValueError:
        known = set()
    unknown: Dict[str, int] = {}
    for it in res.get('items') or []:
        for f in it.get('flags') or []:
            if f['kind'] == 'vendor' and f.get('partner') and norm_partner(f['partner']) not in known:
                unknown[f['partner']] = unknown.get(f['partner'], 0) + 1
    entries = []      # (글, 보냄 표시할 것)
    for code, memo, by in nos:
        entries.append((f'• {code} — {_mrkdwn_esc(by)}: {_mrkdwn_esc(memo) or "(메모 없음)"}', ('no', code)))
    for code, memo, by in miss_asks:
        entries.append((f'• {code} 제품 매입이 이카운트에 안 보여요 — {_mrkdwn_esc(by)}: {_mrkdwn_esc(memo) or "(메모 없음)"}',
                        ('miss', code)))
    for eco, code, by, n in lks:
        entries.append((f'• 이카운트 {_mrkdwn_esc(eco)} 매입 {n}건 → {code} 공사 것({_mrkdwn_esc(by)}). 이카운트 코드를 고쳐 주세요.',
                        ('link', eco, code)))
    for p, n in unknown.items():
        entries.append((f'• 원가 칸을 모르는 거래처: {_mrkdwn_esc(norm_partner(p))}(공사 {n}개). 매입 확인 화면에서 칸을 정해 주세요.',
                        ('vendor', norm_partner(p))))
    if not entries:
        return {'ok': True, 'sent': 0}
    from dashboard.services.pin_remind import open_todo_dm
    c, ch = open_todo_dm()
    if not c:
        logger.error('[매입 확인] 경영지원 DM 을 열지 못함', extra={'force_alert': True})
        return {'ok': False, 'why': 'no_dm'}
    chunks, cur = [], []
    for e in entries:
        if cur and len('\n'.join(x[0] for x in cur + [e])) > SLACK_BLOCK_MAX:
            chunks.append(cur)
            cur = []
        cur.append((e[0][:SLACK_BLOCK_MAX], e[1]))
    if cur:
        chunks.append(cur)
    sent = 0
    for i, chunk in enumerate(chunks):
        text = ('매입 확인에서 넘어온 것이에요.\n' if i == 0 else '') + '\n'.join(x[0] for x in chunk)
        try:
            c.chat_postMessage(channel=ch, text=text[:3000], unfurl_links=False,
                               blocks=[{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text[:3000]}},
                                       _open_button(f'purchase_open_sb_{i}')])
        except Exception as e:
            logger.error(f'[매입 확인] 경영지원 DM 일부 실패({sent}/{len(entries)} 보냄): {e}', extra={'force_alert': True})
            return {'ok': False, 'sent': sent}
        with _conn() as conn:
            for _t, key in chunk:
                if key[0] == 'no':
                    conn.execute("UPDATE purchase_marks SET sent=1 WHERE code=? AND choice='no'", (key[1],))
                elif key[0] == 'miss':
                    conn.execute("UPDATE purchase_missing SET sent=1 WHERE code=? AND choice='ask'", (key[1],))
                elif key[0] == 'link':
                    conn.execute('UPDATE purchase_links SET sent=1 WHERE eco_code=? AND code=? AND sent=0', (key[1], key[2]))
                else:
                    known.add(key[1])
        _kv_set('vendors_told', json.dumps(sorted(known), ensure_ascii=False))
        sent += len(chunk)
    return {'ok': True, 'sent': sent}
