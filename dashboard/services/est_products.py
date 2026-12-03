"""견적 단가 — 모델 하나에 한 줄 + 받은 단가 이력(12-03 다시 잡기).

설계: docs/designs/gw-estimate-redesign-2026-12-03.md 2장(구조안). 표는 services/estimates.py _DDL
(est_product · est_product_price · est_price_source). 판매 단가·원가 계산 규칙(설계 2-3)은 estimates.sale_price·cost_price 그대로.

- 모델 키 = (brand, model, variant). variant 는 같은 모델명인데 값이 다를 때만('듀얼히든'·'듀얼일반', '자재 포함'·'자재 미포함').
- 받은 자료 한 건(est_price_source) = 달별 단가표 · 거래처 견적 사진 1장(= 공사 1건) · 손 입력 · 옮김(옛 판 하나).
- 받은 단가 한 번(est_product_price) — 덮어쓰지 않고 날짜별로 쌓는다(엘림 물량 할인 두 단계, 설계 3-0·부록 D-1).
- 견적 기본값(current_price) = 그 브랜드 기본 거래처 · tier · '확인함' 중 가장 최근(받은 날 → 넣은 순서).
  tier 'unknown'(예: 일반가의 약 1.23배, 원인 미확인)은 기본값에 쓰지 않는다. '확인 전'(2차 글자 읽기)도 쓰지 않는다.
- 견적에 들어간 단가는 견적 줄에 그때 값으로 굳는다(estimate_line.vendor_price·vendor_vat·price_id). 여기 값이 바뀌어도
  지난 견적 금액은 바뀌지 않는다.

연결: estimates._conn/_wconn(with 끝에서 commit, 쓰기는 BEGIN IMMEDIATE). 넣기 함수는 conn 을 받아 스크립트가 대상 DB 를 고른다.
"""
from __future__ import annotations

import re
from typing import Any, Dict, Iterable, List, Optional, Tuple

from dashboard.services import estimates as est
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

TIERS = {'normal': '일반', 'volume': '물량 할인', 'unknown': '모름'}
SOURCE_KINDS = {'monthly': '달별 단가표', 'quote_photo': '거래처 견적 사진', 'manual': '손 입력', 'migrated': '옮김'}
PRICE_STATUS = {'confirmed': '확인함', 'pending': '확인 전'}
# 견적 기본값을 고를 때 먼저 보는 거래처(구조안 2-2). 그 거래처 값이 없으면 다른 거래처의 가장 최근 값.
DEFAULT_VENDOR = {'LG': '엘림', '삼성': '삼한', '캐리어': '캐리어 도매'}
BRAND_ORDER = {'LG': 0, '삼성': 1, '캐리어': 2}
# 손 입력 멀티 줄의 구분 → 제품 구분(category)
MULTI_ROLES = {'multi_out': '실외기', 'multi_in': '실내기', 'accessory': '부속'}

_PRODUCT_ATTRS = ('category', 'kind', 'subkind', 'mode', 'direction', 'grade', 'phase', 'material', 'pyeong', 'pyeong_label',
                  'multi_capacity_w', 'model_raw', 'list_price', 'pipe_spec', 'power_cable', 'breaker', 'note')
_TEXT_ATTRS = {'kind', 'subkind', 'mode', 'direction', 'grade', 'phase', 'material', 'pyeong_label', 'model_raw',
               'pipe_spec', 'power_cable', 'breaker', 'note'}


def _now() -> str:
    return est._now()


def _rows(cur) -> List[dict]:
    return est._rows(cur)


def products_ready(conn) -> bool:
    """새 표에 제품이 하나라도 있나(데이터 옮기기 전이면 False — 화면은 '단가를 옮기기 전이에요'를 보인다)."""
    return est.books_frozen(conn)


def _date(v, label='받은 날') -> str:
    s = '' if v is None else str(v).strip()
    if not s:
        return ''
    if re.fullmatch(r'\d{4}-\d{2}', s):
        return s + '-01'
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', s):
        raise est.PriceError(f'{label}은(는) 2026-12-01 처럼 적어 주세요.')
    return s


def _vat(v) -> Optional[int]:
    if v is None or v == '' or v == 'unknown':
        return None
    if v in (1, True, '1', 'incl', 'true'):
        return 1
    if v in (0, False, '0', 'excl', 'false'):
        return 0
    raise est.PriceError('VAT 포함 여부를 골라 주세요.')


# ── 제품 ─────────────────────────────────────────────────────────────
def find_products(conn, brand: str, model: str) -> List[dict]:
    return _rows(conn.execute('SELECT * FROM est_product WHERE brand=? AND model=? ORDER BY variant, id',
                              (brand or '', (model or '').strip())))


def ensure_product(conn, attrs: dict, actor: str) -> Tuple[int, bool]:
    """(brand, model, variant)로 찾고 없으면 만든다. 있으면 설명 칸은 그대로 둔다(덮어쓰지 않음). 돌려줌 (id, 새로 만듦)."""
    brand = (attrs.get('brand') or '').strip()
    model = (attrs.get('model') or '').strip()
    variant = (attrs.get('variant') or '').strip()
    if not brand or not model:
        raise est.PriceError('브랜드와 모델은 꼭 있어야 해요.')
    if len(model) > 80 or len(variant) > 40:
        raise est.PriceError('모델 이름이 너무 길어요.')
    r = conn.execute('SELECT id FROM est_product WHERE brand=? AND model=? AND variant=?', (brand, model, variant)).fetchone()
    if r:
        return r[0], False
    cat = attrs.get('category') or 'single'
    if cat not in est.CATEGORIES:
        raise est.PriceError(f'구분이 잘못됐어요: {cat}')
    now = _now()
    vals = {k: attrs.get(k) for k in _PRODUCT_ATTRS}
    for k in _TEXT_ATTRS:
        vals[k] = (vals[k] or '') if not isinstance(vals[k], str) else vals[k].strip()
    vals['category'] = cat
    if vals['pyeong'] is None and vals['pyeong_label']:
        vals['pyeong'] = est.parse_pyeong(vals['pyeong_label']) if cat == 'single' else None
    cols = ['brand', 'model', 'variant'] + list(_PRODUCT_ATTRS) + ['active', 'sort', 'legacy_item_id', 'created_by',
                                                                 'created_at', 'updated_by', 'updated_at']
    row = [brand, model, variant] + [vals[k] for k in _PRODUCT_ATTRS] + [
        0 if attrs.get('active') in (0, False, '0') else 1, int(attrs.get('sort') or 0), attrs.get('legacy_item_id'),
        actor, now, actor, now]
    cur = conn.execute(f'INSERT INTO est_product ({", ".join(cols)}) VALUES ({",".join("?" * len(cols))})', row)
    est._log(conn, actor, 'est_product', cur.lastrowid, 'create', at=now)
    return cur.lastrowid, True


def _clean_price(p: dict) -> dict:
    price = est.parse_won(p.get('price'), '단가')
    if price is None or price <= 0:
        raise est.PriceError('단가는 0원보다 커야 해요.')
    tier = p.get('tier') or 'normal'
    if tier not in TIERS:
        raise est.PriceError(f'단가 구분이 잘못됐어요: {tier}')
    status = p.get('status') or 'confirmed'
    if status not in PRICE_STATUS:
        raise est.PriceError(f'확인 상태가 잘못됐어요: {status}')
    qty = p.get('qty')
    if qty not in (None, ''):
        q = est._dec(qty)
        if q is None or q < 0:
            raise est.PriceError('수량을 숫자로 적어 주세요.')
        qty = float(q)
    else:
        qty = None
    note = '' if p.get('note') is None else str(p.get('note')).strip()
    if len(note) > 300:
        raise est.PriceError('메모가 너무 길어요(300자까지).')
    return {'price': price, 'vat': _vat(p.get('vat')), 'tier': tier, 'status': status, 'qty': qty, 'note': note}


def record_source(conn, source: dict, prices: Iterable[dict], actor: str) -> dict:
    """받은 자료 한 건과 그 단가 줄을 넣는다. 같은 source_key 가 이미 있으면 아무것도 쓰지 않는다(다시 돌려도 중복 없음).
    prices 의 줄마다 product_id 또는 product(브랜드·모델·variant·구분… — 없으면 새 제품) 와 price·vat·tier·qty·note·status.
    돌려줌 {'source_id','created','prices','products_new'}. 커밋은 부르는 쪽(스크립트)이 한다 — 하나라도 틀리면 PriceError."""
    est.ensure_tables(conn)
    key = (source.get('source_key') or '').strip()
    if not key:
        raise est.PriceError('받은 자료 키(source_key)가 없어요.')
    kind = source.get('kind') or 'manual'
    if kind not in SOURCE_KINDS:
        raise est.PriceError(f'받은 자료 종류가 잘못됐어요: {kind}')
    r = conn.execute('SELECT id FROM est_price_source WHERE source_key=?', (key,)).fetchone()
    if r:
        n = conn.execute('SELECT COUNT(*) FROM est_product_price WHERE source_id=?', (r[0],)).fetchone()[0]
        return {'source_id': r[0], 'created': False, 'prices': n, 'products_new': 0}
    prices = list(prices)
    if not prices:
        raise est.PriceError('단가 줄이 없는 자료는 넣지 않아요.')
    vendor = (source.get('vendor') or '').strip()
    if not vendor:
        raise est.PriceError('거래처를 적어 주세요.')
    received = _date(source.get('received_on'))
    total = est.parse_won(source.get('quote_total'), '견적 합계') if source.get('quote_total') not in (None, '') else None
    now = _now()
    cur = conn.execute(
        'INSERT INTO est_price_source (source_key, kind, vendor, brand, received_on, title, file_ref, quote_total, valid_until, '
        'note, legacy_book_id, estimate_id, created_by, created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
        (key, kind, vendor, (source.get('brand') or '').strip(), received, (source.get('title') or '').strip(),
         (source.get('file_ref') or '').strip(), total, _date(source.get('valid_until'), '유효 기한'),
         (source.get('note') or '').strip(), source.get('legacy_book_id'), source.get('estimate_id'), actor, now))
    sid = cur.lastrowid
    new_products = 0
    for p in prices:
        pid = p.get('product_id')
        if pid is None:
            attrs = dict(p.get('product') or {})
            attrs.setdefault('brand', source.get('brand') or '')
            pid, made = ensure_product(conn, attrs, actor)
            new_products += int(made)
        elif not conn.execute('SELECT 1 FROM est_product WHERE id=?', (pid,)).fetchone():
            raise est.PriceError('없는 제품이에요.')
        c = _clean_price(p)
        conn.execute(
            'INSERT INTO est_product_price (product_id, source_id, vendor, price, vat, tier, received_on, qty, quote_total, '
            'status, note, created_by, created_at, updated_by, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (pid, sid, (p.get('vendor') or vendor), c['price'], c['vat'], c['tier'], _date(p.get('received_on')) or received,
             c['qty'], total, c['status'], c['note'], actor, now, actor, now))
    est._log(conn, actor, 'est_price_source', sid, 'import', 'prices', None, len(prices), at=now)
    return {'source_id': sid, 'created': True, 'prices': len(prices), 'products_new': new_products}


def record_line_price(conn, *, product_id: int, estimate_id: int, line_id: int, vendor: str, price: int, vat,
                      tier: str, received_on: str, source_id: Optional[int], qty, actor: str) -> int:
    """견적 화면 손 입력(멀티) 줄 → 이력 한 줄. 같은 견적 줄이면 새 줄을 더하지 않고 그 줄을 바꾼다(설계 3-0). 돌려줌: 이력 줄 id."""
    c = _clean_price({'price': price, 'vat': vat, 'tier': tier or 'normal', 'qty': qty})
    now = _now()
    r = conn.execute('SELECT id FROM est_product_price WHERE estimate_line_id=?', (line_id,)).fetchone()
    if r:
        conn.execute('UPDATE est_product_price SET product_id=?, source_id=?, vendor=?, price=?, vat=?, tier=?, received_on=?, '
                     'qty=?, updated_by=?, updated_at=? WHERE id=?',
                     (product_id, source_id, vendor, c['price'], c['vat'], c['tier'], _date(received_on), c['qty'], actor, now,
                      r[0]))
        return r[0]
    cur = conn.execute(
        'INSERT INTO est_product_price (product_id, source_id, vendor, price, vat, tier, received_on, qty, estimate_id, '
        'estimate_line_id, status, created_by, created_at, updated_by, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
        (product_id, source_id, vendor, c['price'], c['vat'], c['tier'], _date(received_on), c['qty'], estimate_id, line_id,
         'confirmed', actor, now, actor, now))
    return cur.lastrowid


# ── 지금 단가 고르기 ─────────────────────────────────────────────────
def _pick(rows: List[dict], tier: str, prefer_vendor: str) -> Optional[dict]:
    same = [r for r in rows if r['tier'] == tier]
    if not same:
        return None
    mine = [r for r in same if prefer_vendor and r['vendor'] == prefer_vendor]
    pool = mine or same
    return max(pool, key=lambda r: (r['received_on'] or '', r['id']))


def choose_price(rows: List[dict], brand: str, tier: str = 'normal', vendor: str = '') -> Optional[dict]:
    """한 제품의 이력 줄들(확인함만 들어온다고 보지 않음)에서 견적 기본값 하나.
    tier normal: 일반가 최근 값, 없으면 물량 할인가(fallback 'normal_missing').
    tier volume: 물량 할인가 최근 값, 없으면 일반가(fallback 'no_volume'). tier unknown 줄·확인 전 줄은 쓰지 않는다."""
    ok = [r for r in rows if r.get('status') == 'confirmed' and r.get('tier') in ('normal', 'volume')]
    pv = vendor or DEFAULT_VENDOR.get(brand, '')
    want = 'volume' if tier == 'volume' else 'normal'
    other = 'normal' if want == 'volume' else 'volume'
    hit = _pick(ok, want, pv)
    fb = ''
    if hit is None:
        hit = _pick(ok, other, pv)
        fb = ('no_volume' if want == 'volume' else 'normal_missing') if hit else ''
    if hit is None:
        return None
    return {'price_id': hit['id'], 'price': hit['price'], 'vat': hit['vat'], 'tier': hit['tier'],
            'received_on': hit['received_on'], 'vendor': hit['vendor'], 'fallback': fb}


def price_rows(conn, product_ids: Iterable[int]) -> Dict[int, List[dict]]:
    ids = sorted({int(i) for i in product_ids if i is not None})
    out: Dict[int, List[dict]] = {i: [] for i in ids}
    for i in range(0, len(ids), 500):
        part = ids[i:i + 500]
        for r in _rows(conn.execute(f'SELECT * FROM est_product_price WHERE product_id IN ({",".join("?" * len(part))})',
                                    part)):
            out[r['product_id']].append(r)
    return out


def current_price(conn, product_id: int, tier: str = 'normal', vendor: str = '') -> Optional[dict]:
    p = conn.execute('SELECT brand FROM est_product WHERE id=?', (product_id,)).fetchone()
    if not p:
        return None
    return choose_price(price_rows(conn, [product_id]).get(product_id, []), p[0], tier, vendor)


def get_price_row(conn, price_id: int) -> Optional[dict]:
    rows = _rows(conn.execute('SELECT * FROM est_product_price WHERE id=?', (price_id,)))
    return rows[0] if rows else None


def get_product(conn, product_id) -> Optional[dict]:
    try:
        pid = int(product_id)
    except (TypeError, ValueError):
        return None
    rows = _rows(conn.execute('SELECT * FROM est_product WHERE id=?', (pid,)))
    return rows[0] if rows else None


def brands(conn) -> List[str]:
    rows = [r[0] for r in conn.execute('SELECT DISTINCT brand FROM est_product WHERE active=1')]
    return sorted(rows, key=lambda b: (BRAND_ORDER.get(b, 9), b))


def compare_note(rows: List[dict], price: int, exclude_line_id=None) -> dict:
    """받은 단가를 같은 모델의 지난 값과 견준다(시안 s3 '지난 값과 견줌'). 돌려줌 {'kind': same·tier·chg·new, 'text'}.
    물량 할인 차이(약 3~5% 낮음)는 가격 변동과 따로 표시한다(메모리 elim 물량 할인)."""
    past = [r for r in rows if r.get('status') == 'confirmed' and r.get('tier') in ('normal', 'volume')
            and (exclude_line_id is None or r.get('estimate_line_id') != exclude_line_id)]
    if not past:
        return {'kind': 'new', 'text': '처음 받는 모델'}
    for t in ('normal', 'volume'):
        same = [r for r in past if r['tier'] == t and r['price'] == price]
        if same:
            last = max(same, key=lambda r: (r['received_on'] or '', r['id']))
            return {'kind': 'same', 'text': f'{TIERS[t]}가 {_md(last["received_on"])}과 같음'}
    normal = [r for r in past if r['tier'] == 'normal']
    ref = max(normal or past, key=lambda r: (r['received_on'] or '', r['id']))
    ratio = price / ref['price'] if ref['price'] else 0
    if ref['tier'] == 'normal' and 0.94 <= ratio < 0.98:
        return {'kind': 'tier', 'text': f'일반가의 {ratio * 100:.1f}% — 물량 할인으로 보여요'}
    diff = price - ref['price']
    return {'kind': 'chg', 'text': f'{TIERS[ref["tier"]]}가 {_md(ref["received_on"])} {ref["price"]:,}원보다 '
                                   f'{abs(diff):,}원 {"높음" if diff > 0 else "낮음"}'}


def _md(d: str) -> str:
    m = re.fullmatch(r'\d{4}-(\d{2})-(\d{2})', d or '')
    return f'{m.group(1)}-{m.group(2)}' if m else (d or '날짜 없음')


# ── 단가 화면 읽기 ───────────────────────────────────────────────────
def list_products(conn=None) -> List[dict]:
    """모델 한 줄 표(시안 s4): 일반가·물량 할인가(지금 견적에 쓰는 값)·최근 받은 날·받은 횟수·VAT."""
    def _q(c):
        prods = _rows(c.execute('SELECT * FROM est_product ORDER BY brand, category, sort, model, variant'))
        pr = price_rows(c, [p['id'] for p in prods])
        out = []
        for p in prods:
            rows = pr.get(p['id'], [])
            n = choose_price(rows, p['brand'], 'normal')
            v = choose_price(rows, p['brand'], 'volume')
            conf = [r for r in rows if r['status'] == 'confirmed']
            last = max((r['received_on'] or '' for r in conf), default='')
            p = dict(p)
            p.update(category_label=est.CATEGORIES.get(p['category'], p['category']),
                     normal=n['price'] if n and n['tier'] == 'normal' else None,
                     normal_vat=n['vat'] if n and n['tier'] == 'normal' else None,
                     volume=v['price'] if v and v['tier'] == 'volume' else None,
                     last_received=last, n_prices=len(conf), n_pending=len(rows) - len(conf),
                     n_unknown=sum(1 for r in conf if r['tier'] == 'unknown'))
            out.append(p)
        return out
    if conn is not None:
        return _q(conn)
    with est._conn() as c:
        return _q(c)


def product_detail(product_id: int) -> dict:
    with est._conn() as conn:
        p = get_product(conn, product_id)
        if not p:
            raise LookupError('없는 모델이에요.')
        rows = _rows(conn.execute(
            'SELECT pp.*, s.kind AS source_kind, s.title AS source_title, s.file_ref, s.quote_total AS source_total, '
            's.estimate_id AS source_estimate_id FROM est_product_price pp LEFT JOIN est_price_source s ON s.id=pp.source_id '
            'WHERE pp.product_id=? ORDER BY pp.received_on DESC, pp.id DESC', (product_id,)))
        est_nos = {r[0]: r[1] for r in conn.execute(
            'SELECT id, est_no FROM estimate WHERE id IN (SELECT estimate_id FROM est_product_price WHERE product_id=? '
            'AND estimate_id IS NOT NULL)', (product_id,))} if _has_table(conn, 'estimate') else {}
    p['category_label'] = est.CATEGORIES.get(p['category'], p['category'])
    n = choose_price(rows, p['brand'], 'normal')
    v = choose_price(rows, p['brand'], 'volume')
    for r in rows:
        r['tier_label'] = TIERS.get(r['tier'], r['tier'])
        r['source_label'] = SOURCE_KINDS.get(r.get('source_kind') or '', '견적 화면 손 입력' if r.get('estimate_line_id') else '')
        r['status_label'] = PRICE_STATUS.get(r['status'], r['status'])
        r['est_no'] = est_nos.get(r.get('estimate_id'))
        r['in_use'] = bool(n and r['id'] == n['price_id']) or bool(v and r['id'] == v['price_id'])
    return {'product': p, 'normal': n, 'volume': v, 'history': rows}


def _has_table(conn, name: str) -> bool:
    return conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone() is not None


def recent_sources(limit: int = 8) -> List[dict]:
    """'최근 받은 자료' 띠(시안 s4) — 같은 날·같은 거래처·같은 종류 사진은 묶어 '엘림 견적 사진 3장'으로."""
    with est._conn() as conn:
        rows = _rows(conn.execute(
            'SELECT s.*, (SELECT COUNT(*) FROM est_product_price p WHERE p.source_id=s.id) AS n_prices, '
            "(SELECT COUNT(*) FROM est_product_price p WHERE p.source_id=s.id AND p.status='pending') AS n_pending, "
            '(SELECT COUNT(*) FROM est_product_price p WHERE p.source_id=s.id AND p.vat IS NULL) AS n_vat_unknown '
            'FROM est_price_source s ORDER BY s.received_on DESC, s.id DESC LIMIT 400'))
    groups: List[dict] = []
    by: Dict[tuple, dict] = {}
    for r in rows:
        k = (r['received_on'], r['vendor'], r['kind']) if r['kind'] == 'quote_photo' else ('#', r['id'])
        g = by.get(k)
        if g is None:
            g = {'kind': r['kind'], 'kind_label': SOURCE_KINDS.get(r['kind'], r['kind']), 'vendor': r['vendor'],
                 'brand': r['brand'], 'received_on': r['received_on'], 'title': r['title'], 'count': 0, 'prices': 0,
                 'pending': 0, 'vat_unknown': 0, 'created_by': r['created_by']}
            by[k] = g
            groups.append(g)
        g['count'] += 1
        g['prices'] += r['n_prices']
        g['pending'] += r['n_pending']
        g['vat_unknown'] += r['n_vat_unknown']
    groups = [g for g in groups if g['prices']]   # 줄이 다 빠진 자료(견적에서 받은 줄을 지움)는 띠에 두지 않는다
    return groups[:max(1, min(int(limit), 30))]


# ── 단가 화면 [받은 단가 넣기](시안 s4) ──────────────────────────────
ADD_KINDS = ('manual', 'monthly')        # 화면에서 넣는 자료. 거래처 견적 사진은 견적 화면 멀티 칸에서(그 견적과 이어지게)
NEW_PRODUCT_CATS = ('single', 'multi_in', 'multi_out', 'accessory', 'other')


def add_received(source: dict, rows: List[dict], actor: str) -> dict:
    """받은 자료 한 건(손 입력·달별 단가표)과 단가 줄을 넣는다. client_token 으로 두 번 눌러도 한 번만 들어간다.
    줄마다 product_id(있는 모델) 또는 new_product{model, variant, category, kind, pyeong_label}(새 모델).
    돌려줌 record_source 결과 + 'duplicate'(같은 토큰으로 이미 넣음)."""
    token = str(source.get('client_token') or '').strip()
    if not re.fullmatch(r'[A-Za-z0-9_.:-]{8,64}', token):
        raise est.PriceError('잘못된 요청이에요. 새로 고친 뒤 다시 해 주세요.')
    kind = source.get('kind') or 'manual'
    if kind not in ADD_KINDS:
        raise est.PriceError('자료 종류를 골라 주세요.')
    brand = (source.get('brand') or '').strip()
    if not brand:
        raise est.PriceError('브랜드를 골라 주세요.')
    vendor = (source.get('vendor') or '').strip()
    if not vendor or len(vendor) > 40:
        raise est.PriceError('거래처를 적어 주세요.')
    if not _date(source.get('received_on')):
        raise est.PriceError('받은 날을 적어 주세요.')
    title = (source.get('title') or '').strip()
    if len(title) > 80:
        raise est.PriceError('자료 이름이 너무 길어요(80자까지).')
    if not isinstance(rows, list) or not rows:
        raise est.PriceError('단가 줄을 하나 이상 적어 주세요.')
    if len(rows) > 300:
        raise est.PriceError('한 번에 300줄까지 넣을 수 있어요.')
    with est._wconn() as conn:
        if not products_ready(conn):
            raise est.PriceError('단가를 새 표로 옮기기 전이에요. 옮긴 뒤에 넣어 주세요.')
        prices, seen = [], set()
        for i, r in enumerate(rows, 1):
            if not isinstance(r, dict):
                raise est.PriceError(f'{i}번째 줄이 잘못됐어요.')
            p = {k: r.get(k) for k in ('price', 'vat', 'tier', 'qty', 'note')}
            p['status'] = 'confirmed'                         # 사람이 보고 넣은 값(구조안 2-5: 손 입력은 넣는 순간 확인함)
            if r.get('product_id') not in (None, ''):
                prod = get_product(conn, r.get('product_id'))
                if not prod:
                    raise est.PriceError(f'{i}번째 줄: 없는 모델이에요.')
                if prod['brand'] != brand:
                    raise est.PriceError(f'{i}번째 줄: {prod["model"]}은(는) {prod["brand"]} 모델이에요. 브랜드를 맞춰 주세요.')
                p['product_id'] = prod['id']
                key = ('id', prod['id'], p.get('tier') or 'normal')
            else:
                np_ = r.get('new_product') if isinstance(r.get('new_product'), dict) else {}
                model = re.sub(r'\s+', '', str(np_.get('model') or ''))
                if not model:
                    raise est.PriceError(f'{i}번째 줄: 모델을 적어 주세요.')
                cat = np_.get('category') or ''
                if cat not in NEW_PRODUCT_CATS:
                    raise est.PriceError(f'{i}번째 줄: 새 모델의 구분을 골라 주세요.')
                variant = str(np_.get('variant') or '').strip()
                same = find_products(conn, brand, model)
                hit = [x for x in same if x['variant'] == variant]
                if hit:                                       # 목록에서 안 고르고 똑같이 적음 → 그 모델로(새로 만들지 않음)
                    p['product_id'] = hit[0]['id']
                    key = ('id', hit[0]['id'], p.get('tier') or 'normal')
                elif same and not variant:
                    raise est.PriceError(f'{i}번째 줄: {model}은(는) 이미 있는 모델이에요({", ".join(x["variant"] for x in same)}). '
                                         '목록에서 골라 주세요.')
                else:
                    p['product'] = {'brand': brand, 'model': model, 'variant': variant, 'category': cat,
                                    'kind': str(np_.get('kind') or '').strip()[:60],
                                    'pyeong_label': str(np_.get('pyeong_label') or '').strip()[:20]}
                    key = ('new', model, variant, p.get('tier') or 'normal')
            if key in seen:
                raise est.PriceError(f'{i}번째 줄: 같은 모델·단가 구분이 두 번 적혀 있어요.')
            seen.add(key)
            prices.append(p)
        src = {'source_key': f'screen:{token}', 'kind': kind, 'vendor': vendor, 'brand': brand,
               'received_on': source.get('received_on'), 'title': title or f'{vendor} {SOURCE_KINDS[kind]}',
               'file_ref': str(source.get('file_ref') or '').strip()[:120], 'note': str(source.get('note') or '').strip()[:300]}
        res = record_source(conn, src, prices, actor)
    res['duplicate'] = not res['created']
    return res


# ── 옛 판 → 새 표 옮기기(구조안 2-6) ─────────────────────────────────
_VOL_RE = re.compile(r'물량 할인가\s*([\d,]+)')
_X123_RE = re.compile(r'([\d,]{5,})\s*\(1\.\d+배\)')
ONLY_VOLUME_MARK = '물량 할인 견적에서만 본 값'
CSV_ALIAS = {'430받침대': '430A', '730받침대': '730A'}
_ALT_RE = re.compile(r'(?<![\d.])(\d)안')
OUTSIDE_TOTAL_MARK = '합계 밖 대안'


def _variant_of(it: dict) -> str:
    mat = (it.get('material') or '').strip()
    sub = it.get('subkind') or ''
    if mat in ('포함', '미포함'):
        return f'자재 {mat}'
    for w in ('듀얼히든', '듀얼일반', '싱글베인'):
        if w in sub:
            return w
    return sub.strip()


def plan_variants(items: List[dict]) -> Dict[int, str]:
    """옛 판 줄 id → variant. 같은 브랜드에서 모델명이 겹치는 줄만 variant 를 채운다(보통은 빈 값)."""
    groups: Dict[tuple, List[dict]] = {}
    for it in items:
        groups.setdefault((it['brand'], (it['model'] or '').strip()), []).append(it)
    out: Dict[int, str] = {}
    for (_b, _m), its in groups.items():
        if len(its) == 1:
            out[its[0]['id']] = ''
            continue
        seen: Dict[str, int] = {}
        for it in its:
            v = _variant_of(it) or f'줄{it["id"]}'
            if v in seen:                       # 그래도 겹치면 줄 번호로 — 합치지 않는다(값이 다를 수 있음)
                v = f'{v} 줄{it["id"]}'
            seen[v] = it['id']
            out[it['id']] = v
    return out


def _book_items(conn) -> Tuple[List[dict], List[dict]]:
    books = _rows(conn.execute('SELECT * FROM est_price_book ORDER BY id'))
    items = _rows(conn.execute('SELECT i.*, b.brand, b.vendor, b.base_month, b.scope, b.status AS book_status '
                               'FROM est_price_item i JOIN est_price_book b ON b.id=i.book_id ORDER BY i.book_id, i.sort'))
    return books, items


def _product_attrs(it: dict, variant: str) -> dict:
    a = {k: it.get(k) for k in _PRODUCT_ATTRS}
    a.update(brand=it['brand'], model=(it['model'] or '').strip(), variant=variant, active=it['active'], sort=it['sort'],
             legacy_item_id=it['id'])
    return a


def _tier_from_csv(price: int, ref: Optional[int], vol_noted: Optional[int], only_volume: bool, category: str) -> Tuple[str, str]:
    """사진 한 줄의 tier — 옛 판의 일반가(ref)와 견줘서. 돌려줌 (tier, 메모)."""
    if category == 'single':
        return 'unknown', '멀티 견적에 섞인 싱글 값(단가표와 다를 수 있음)'
    if only_volume:
        return 'volume', '물량 할인 견적(큰 건)에서 본 값'
    if ref and price == ref:
        return 'normal', ''
    if vol_noted and price == vol_noted:
        return 'volume', ''
    if ref:
        ratio = price / ref
        if 0.94 <= ratio < 0.98:
            return 'volume', f'일반가의 {ratio * 100:.1f}%'
        if ratio >= 1.15:
            return 'unknown', f'일반가의 {ratio:.2f}배 — 원인 미확인'
        return 'unknown', f'옛 판 일반가 {ref:,}원과 다름({ratio * 100:.1f}%)'
    return 'normal', ''


def migrate_books(conn, actor: str, photo_rows: Optional[List[dict]] = None, photo_dir: str = '',
                  confirm_rates: bool = False) -> dict:
    """옛 판 표 → 새 표. 다시 돌려도 같은 결과(자료마다 source_key, 제품은 키로 합침). 커밋은 부르는 쪽.
    - 판 하나 → est_price_source 한 줄(kind 옮김, 받은 날 = 기준 달 1일). 판 줄 → 제품(키로 합침) + 이력(tier 일반, 확인함).
      꺼 둔 줄(PAC 자재박스 포함 등)은 제품 active=0. 거래처 판매가가 빈 줄은 제품만(단가 '모름').
    - 비고의 '물량 할인가 N' → tier 물량 할인 줄 하나 더, '물량 할인 견적에서만 본 값' → tier 물량 할인만, 'N(1.23배)' → tier 모름.
    - photo_rows(옮긴값.csv) 를 주면 멀티 판(scope multi)은 판 줄 대신 사진 한 장 = 자료 한 줄, 줄 = 이력 한 줄로 넣는다
      (같은 사진 안 같은 모델·같은 값은 수량을 더해 한 줄). 사진에 없는 멀티 판 모델은 판 줄로 넣는다.
    - confirm_rates: 판매 기준가 '후보' 중 단가가 있는 줄을 '확정'으로(부장님 12-03 기준가 결정, 구조안 2-5).
    돌려줌: 보고(판별 줄 수 → 제품·이력 수, 사진, 대조 결과)."""
    est.ensure_tables(conn)
    books, items = _book_items(conn)
    variants = plan_variants(items)
    use_photos = bool(photo_rows)
    rep: Dict[str, Any] = {'books': [], 'photos': None, 'products_new': 0, 'prices_new': 0, 'skipped_sources': 0,
                           'rates_confirmed': 0, 'warnings': []}
    pid_by_item: Dict[int, int] = {}
    # 1) 제품 — 옛 판 줄마다(키로 합침)
    for it in items:
        pid, made = ensure_product(conn, _product_attrs(it, variants[it['id']]), actor)
        pid_by_item[it['id']] = pid
        rep['products_new'] += int(made)
        if it['active']:
            conn.execute('UPDATE est_product SET active=1 WHERE id=? AND active=0', (pid,))
    # 2) 판 → 자료 + 이력
    for b in books:
        its = [i for i in items if i['book_id'] == b['id']]
        photo_book = use_photos and b['scope'] == 'multi'
        entry = {'book_id': b['id'], 'title': b['title'], 'brand': b['brand'], 'vendor': b['vendor'], 'status': b['status'],
                 'items': len(its), 'active': sum(1 for i in its if i['active']),
                 'products': len({pid_by_item[i['id']] for i in its}), 'prices': 0, 'by_photo': photo_book}
        prices = []
        for it in its:
            if photo_book:
                continue
            note = it.get('note') or ''
            if it['buy_price'] is None:
                continue
            only_vol = ONLY_VOLUME_MARK in note
            prices.append({'product_id': pid_by_item[it['id']], 'price': it['buy_price'], 'vat': it['buy_vat_included'],
                           'tier': 'volume' if only_vol else 'normal', 'note': '물량 할인 견적에서만 본 값' if only_vol else ''})
            m = _VOL_RE.search(note)
            if m:
                prices.append({'product_id': pid_by_item[it['id']], 'price': int(m.group(1).replace(',', '')),
                               'vat': it['buy_vat_included'], 'tier': 'volume', 'note': '옛 판 비고의 물량 할인가'})
            for x in _X123_RE.findall(note):
                prices.append({'product_id': pid_by_item[it['id']], 'price': int(x.replace(',', '')),
                               'vat': it['buy_vat_included'], 'tier': 'unknown', 'note': '일반가의 약 1.23배 — 원인 미확인'})
        if prices:
            r = record_source(conn, {'source_key': f'migrate:book:{b["id"]}', 'kind': 'migrated', 'vendor': b['vendor'],
                                     'brand': b['brand'], 'received_on': (b['base_month'] or '')[:7],
                                     'title': b['title'], 'file_ref': b['source_file'] or '',
                                     'note': f'옛 판 {b["id"]}번 옮김 · {b["note"] or ""}'.strip(' ·'),
                                     'legacy_book_id': b['id']}, prices, actor)
            entry['prices'] = r['prices']
            rep['prices_new'] += r['prices'] if r['created'] else 0
            rep['skipped_sources'] += 0 if r['created'] else 1
        rep['books'].append(entry)
    # 3) 사진(옮긴값.csv)
    if use_photos:
        rep['photos'] = _migrate_photos(conn, actor, photo_rows, photo_dir, items, pid_by_item, rep)
    # 4) 판매 기준가 확정
    if confirm_rates:
        now = _now()
        rows = _rows(conn.execute("SELECT id, status FROM est_sale_rate WHERE status='candidate' AND price IS NOT NULL"))
        for r in rows:
            conn.execute("UPDATE est_sale_rate SET status='confirmed', updated_by=?, updated_at=?, version=version+1 WHERE id=?",
                         (actor, now, r['id']))
            est._log(conn, actor, 'est_sale_rate', r['id'], 'edit', 'status', 'candidate', 'confirmed', at=now)
        rep['rates_confirmed'] = len(rows)
    rep['check'] = check_migration(conn, items, pid_by_item)
    return rep


def _migrate_photos(conn, actor, photo_rows, photo_dir, items, pid_by_item, rep) -> dict:
    multi_items = [i for i in items if i['scope'] == 'multi']
    by_model: Dict[str, dict] = {}
    for it in multi_items:
        by_model.setdefault((it['model'] or '').strip(), it)
    singles: Dict[str, dict] = {}
    for it in items:
        if it['scope'] != 'multi':
            singles.setdefault((it['brand'], (it['model'] or '').strip()), it)
    photos: Dict[str, dict] = {}
    for r in photo_rows:
        name = (r.get('사진') or '').strip()
        if not name:
            continue
        # 한 장에 안이 둘(비고 '1안'·'2안', 합계 칸은 안별) → 안마다 받은 자료 한 건(견적사진 세션 12-03 표시)
        alt = _ALT_RE.search(r.get('비고') or '')
        key = f'{name}:{alt.group(1)}안' if alt else name
        ph = photos.setdefault(key, {'name': name, 'alt': alt.group(1) if alt else '', 'date': (r.get('견적일') or '').strip(),
                                     'total': (r.get('합계(VAT포함)') or '').strip(), 'lines': {}})
        raw = (r.get('모델') or '').strip()
        model = CSV_ALIAS.get(raw, re.sub(r'\((무광|유광)\)$', '', raw).strip())
        try:
            price = int(str(r.get('단가') or '').replace(',', ''))
            qty = float(str(r.get('수량') or '0').replace(',', '') or 0)
        except ValueError:
            rep['warnings'].append(f'{name} {raw}: 단가·수량을 읽지 못해 건너뜀')
            continue
        k = (model, price)
        ln = ph['lines'].setdefault(k, {'raw': raw, 'model': model, 'price': price, 'qty': 0.0, 'notes': []})
        ln['qty'] += qty
        if (r.get('비고') or '').strip():
            ln['notes'].append(r['비고'].strip())
    out = {'photos': len({ph['name'] for ph in photos.values()}), 'sources': len(photos), 'csv_rows': len(photo_rows),
           'lines': 0, 'tiers': {t: 0 for t in TIERS}, 'unmatched': [], 'same_quote_skipped': [], 'outside_total': 0}
    # 같은 견적을 두 번 찍은 사진(예: 대안 줄 없는 판) — 같은 날·같은 합계이고 줄이 다른 사진 줄의 일부면 넣지 않는다
    def _sig(ph):
        return {(m, p, ln['qty']) for (m, p), ln in ph['lines'].items()}
    for key, ph in sorted(photos.items()):
        for k2, other in photos.items():
            if k2 != key and other['date'] == ph['date'] and other['total'] == ph['total'] and k2 not in out['same_quote_skipped']                     and _sig(ph) <= _sig(other) and (_sig(ph) != _sig(other) or k2 < key):
                out['same_quote_skipped'].append(key)
                break
    for name in out['same_quote_skipped']:
        photos.pop(name)
    out['sources'] = len(photos)
    for key, ph in photos.items():
        name = ph['name']
        prices = []
        for (model, price), ln in ph['lines'].items():
            it = by_model.get(model)
            if it is None:
                it = singles.get(('LG', model))
            if it is None:
                out['unmatched'].append(f'{name}: {ln["raw"]}')
                continue
            note = it.get('note') or ''
            ref = None if ONLY_VOLUME_MARK in note else it['buy_price']
            m = _VOL_RE.search(note)
            tier, why = _tier_from_csv(price, ref, int(m.group(1).replace(',', '')) if m else None,
                                       ONLY_VOLUME_MARK in note, it['category'])
            nt = ' · '.join(x for x in [why] + list(dict.fromkeys(ln['notes'])) if x)
            out['outside_total'] += int(any(OUTSIDE_TOTAL_MARK in x for x in ln['notes']))
            prices.append({'product_id': pid_by_item[it['id']], 'price': price, 'vat': 1, 'tier': tier, 'qty': ln['qty'],
                           'note': nt[:300]})
            out['tiers'][tier] += 1
        if not prices:
            continue
        r = record_source(conn, {'source_key': f'photo:{key}', 'kind': 'quote_photo', 'vendor': '엘림', 'brand': 'LG',
                                 'received_on': ph['date'], 'title': f'{name} {ph["alt"]}안' if ph['alt'] else name,
                                 'file_ref': f'{photo_dir.rstrip("/")}/{name}.png' if photo_dir else f'{name}.png',
                                 'quote_total': ph['total'] or None,
                                 'note': '옮긴값.csv 에서 옮김' + (' · 합계 밖 대안 줄 있음(견적 합계에 안 듦)'
                                                               if any(OUTSIDE_TOTAL_MARK in x['note'] for x in prices) else '')},
                          prices, actor)
        out['lines'] += r['prices']
        rep['prices_new'] += r['prices'] if r['created'] else 0
        rep['skipped_sources'] += 0 if r['created'] else 1
    # 사진에 없는 멀티 판 모델 — 판 줄 값으로(그 판의 자료 한 줄)
    seen = {pid for (pid,) in conn.execute("SELECT DISTINCT p.product_id FROM est_product_price p JOIN est_price_source s "
                                           "ON s.id=p.source_id WHERE s.kind='quote_photo'")}
    left = [i for i in multi_items if pid_by_item[i['id']] not in seen and i['buy_price'] is not None]
    out['models_only_in_book'] = [i['model'] for i in left]
    if left:
        r = record_source(conn, {'source_key': 'migrate:multi-books-rest', 'kind': 'migrated', 'vendor': left[0]['vendor'],
                                 'brand': left[0]['brand'], 'received_on': (left[0]['base_month'] or '')[:7],
                                 'title': '멀티 판 줄 중 사진에 없는 모델', 'note': '옛 멀티 판 줄 값'},
                          [{'product_id': pid_by_item[i['id']], 'price': i['buy_price'], 'vat': i['buy_vat_included'],
                            'tier': 'normal'} for i in left], actor)
        rep['prices_new'] += r['prices'] if r['created'] else 0
    return out


def check_migration(conn, items: List[dict], pid_by_item: Dict[int, int]) -> dict:
    """대조(구조안 2-6의 3): 옛 쓰는 줄마다 새 '견적 기본값(일반가)'이 옛 거래처 판매가와 같은가 · 제품 수."""
    pr = price_rows(conn, pid_by_item.values())
    brand_of = {r[0]: r[1] for r in conn.execute('SELECT id, brand FROM est_product')}
    diff, missing = [], []
    for it in items:
        if not it['active'] or it['buy_price'] is None:
            continue
        pid = pid_by_item[it['id']]
        c = choose_price(pr.get(pid, []), brand_of[pid], 'normal')
        if c is None:
            missing.append(it['model'])
        elif c['price'] != it['buy_price'] or c['vat'] != it['buy_vat_included']:
            diff.append({'model': it['model'], 'book_id': it['book_id'], 'old': it['buy_price'], 'new': c['price'],
                         'new_tier': c['tier'], 'fallback': c['fallback'], 'received_on': c['received_on']})
    active_items = [i for i in items if i['active']]
    return {'old_active_items': len(active_items),
            'products_for_active': len({pid_by_item[i['id']] for i in active_items}),
            'products_total': conn.execute('SELECT COUNT(*) FROM est_product').fetchone()[0],
            'products_active': conn.execute('SELECT COUNT(*) FROM est_product WHERE active=1').fetchone()[0],
            'prices_total': conn.execute('SELECT COUNT(*) FROM est_product_price').fetchone()[0],
            'diff': diff, 'no_price': missing}
