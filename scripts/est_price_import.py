"""견적서 0단계 — 단가표·도급비·판매 기준가 처음 넣기(한 번만, 2026-12-02).

설계 docs/designs/gw-estimate-design-2026-12-02.md 8장 0단계·부록 A·B. 규칙은 dashboard/services/estimates.py.
create_app() 을 부르지 않는다(스케줄러 이중 기동 방지). 엑셀은 드라이브에서 받아 둔 파일 경로를 인자로 준다.

넣는 것
  - JK 양식 '싱글_자동견적서_261106 (JK).xlsx'
      '엘림 12월단가표'(LG 싱글, 출하가·최종판매가) · '삼한9월단가표'(삼성 싱글, 판매가) · '캐리어 가격표'(도매가)
  - 부장님 B 양식 '삼성_견적서_양식_삼한_입고가 기준_2025.01_글로벌.xlsx' '단가표'
      멀티 실내기·실외기 → 출하가 칸에만(매입가 비움), 싱글 → 삼한 판매가 수준(설계 2-3·D-2)이라 거래처 판매가 칸에,
      2025.01 값이라 '지난 판'으로 넣는다(싱글 최신은 삼한 9월판).
      '싱글기준' 표23(U2:Y109, 종류×방향×평형 설치비) → 판매 기준가 '후보'
  - '★최신 도급비 양식 26.10.29.xlsx' 공종 장(천싱·스·벽·멀티·전열교환기·기타) → 도급비 항목
  - 설계 부록 B 의 판매 기준가 후보(최근 견적에서 가장 흔한 값) → 판매 기준가 '후보'
  제품 판은 모두 '초안'으로 들어간다(사용 시작은 단가표 화면에서 사람이 누른다). B 싱글만 '지난 판'.

다시 돌려도 중복이 생기지 않는다: 판·항목마다 source_key 가 있고, 이미 있으면 건너뛴다.
기본은 미리 보기(--apply 없이). --apply 는 쓰기 전에 대상 DB 를 같은 폴더에 백업(sqlite backup API)한다.
운영 users.db(instance/users.db)에 쓰려면 --prod-ok 도 줘야 한다(부장님 확인 뒤에만).

예) .venv/Scripts/python.exe scripts/est_price_import.py --jk JK.xlsx --b B.xlsx --labor 도급비.xlsx --db 사본.db
    .venv/Scripts/python.exe scripts/est_price_import.py ... --db 사본.db --apply
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sqlite3
import sys
from collections import Counter
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from dashboard.services import estimates as est  # noqa: E402

ACTOR = '넣기 스크립트(12-02)'
PROD_DB = os.path.normcase(os.path.abspath(os.path.join(ROOT, 'instance', 'users.db')))


# ── 칸 다듬기 ─────────────────────────────────────────────────────────
def _s(v) -> str:
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _won(v, warn: list, where: str):
    """엑셀 금액 → 정수. 비었거나 '-' 면 None. 숫자가 아니면 경고에 남기고 None(0 으로 두지 않음)."""
    try:
        return est.parse_won(v, where, allow_negative=True)
    except est.PriceError:
        warn.append(f'{where}: 금액이 숫자가 아님 {v!r} → 비움')
        return None


def _direction(*texts) -> str:
    t = ' '.join(_s(x) for x in texts).upper()
    for key, label in (('4WAY', '4Way'), ('2WAY', '2Way'), ('1WAY', '1Way'), ('원형', '원형'), ('360', '원형'),
                       ('덕트', '덕트'), ('벽걸이', '벽걸이'), ('스탠드', '스탠드')):
        if key.upper() in t:
            return label
    return ''


def _phase(text) -> str:
    t = _s(text)
    if '삼상' in t or '3상' in t:
        return '3상'
    if '단상' in t:
        return '단상'
    return ''


_BRACKET = re.compile(r'\s*\[[^\]]*\]\s*')


# ── 제품 단가표 ───────────────────────────────────────────────────────
def parse_elim(rows, warn) -> list:
    """'엘림 12월단가표' — 3행 머리(대분류·비고·세부구분/자재박스·평형·SET 모델명·출하가·최종판매가·특이사항)."""
    out = []
    for n, r in enumerate(rows, start=1):
        if n <= 3:
            continue
        r = list(r) + [None] * 8
        kind, mode, sub, py, model, lp, bp, note = r[:8]
        if not _s(model):
            continue
        where = f'엘림 {n}행'
        raw = _s(model)
        out.append({
            'category': 'single', 'kind': _s(kind), 'mode': _s(mode), 'subkind': _s(sub),
            'material': _s(sub) if _s(sub) in ('포함', '미포함') else '',
            'direction': _direction(kind, sub), 'phase': _phase(raw) or _phase(sub),
            'pyeong_label': _s(py), 'pyeong': est.parse_pyeong(py),
            'model': _BRACKET.sub('', raw).strip(), 'model_raw': raw,
            'list_price': _won(lp, warn, where + ' 출하가'), 'buy_price': _won(bp, warn, where + ' 최종판매가'),
            'buy_vat_included': 1, 'note': _s(note),
        })
    return out


def parse_samhan(rows, warn) -> list:
    """'삼한9월단가표' — 3행 머리(구분·평형·등급·세트모델·사양·판매가·전원선·차단기·배관·비고/기타). 끝 4줄은 회사 안내."""
    out = []
    for n, r in enumerate(rows, start=1):
        if n <= 3:
            continue
        r = list(r) + [None] * 10
        kind, py, grade, model, spec, price, cable, breaker, pipe, note = r[:10]
        if not _s(model):
            continue
        if price in (None, ''):
            warn.append(f'삼한 {n}행: 모델 {_s(model)} 판매가가 빈 줄 → 넣지 않음')
            continue
        where = f'삼한 {n}행'
        ph = _phase(spec)
        out.append({
            'category': 'single', 'kind': _s(kind), 'subkind': '' if ph else _s(spec), 'grade': _s(grade),
            'direction': _direction(kind), 'phase': ph, 'pyeong_label': _s(py), 'pyeong': est.parse_pyeong(py),
            'model': _s(model), 'model_raw': _s(model), 'list_price': None,
            'buy_price': _won(price, warn, where + ' 판매가'), 'buy_vat_included': 1,
            'power_cable': _s(cable), 'breaker': _s(breaker), 'pipe_spec': _s(pipe), 'note': _s(note),
        })
    return out


_CARRIER_MODEL = re.compile(r'^[A-Z][A-Z0-9\-]{4,}')


def _carrier_category(kind: str) -> str:
    if any(k in kind for k in ('옵션', '브라켓')):
        return 'accessory'
    if any(k in kind for k in ('제습기', '공기청정기', '온풍기', 'Heat', '히트펌프')):
        return 'other'
    return 'single'


def parse_carrier(rows, warn) -> list:
    """'캐리어 가격표' — 3행 머리, 세 묶음(냉방 0~5열 · 냉난방 7~12열 · 기타 14~17열).
    도매가(자재포함)와 자재미포함을 따로 줄로(엘림 '포함/미포함'과 같은 꼴). VAT 포함 여부는 표에 없어 '모름'."""
    out = []
    blocks = [(0, '냉방', True), (7, '냉난방', True), (14, '', False)]
    for c0, mode, has_mat in blocks:
        for n, r in enumerate(rows, start=1):
            if n <= 3:
                continue
            r = list(r) + [None] * 18
            kind, py, model = _s(r[c0]), r[c0 + 1], _s(r[c0 + 2])
            if not model:
                continue
            where = f'캐리어 {n}행 {c0 + 1}열'
            m = _CARRIER_MODEL.match(model)
            base = {
                'category': _carrier_category(kind), 'kind': kind, 'mode': mode, 'direction': _direction(kind),
                'phase': _phase(model) or _phase(kind), 'pyeong_label': _s(py), 'pyeong': est.parse_pyeong(py),
                'model': m.group(0) if m else model, 'model_raw': model, 'list_price': None, 'buy_vat_included': None,
            }
            if has_mat:
                incl, excl, mat = r[c0 + 3], r[c0 + 4], r[c0 + 5]
                out.append(dict(base, material='포함', buy_price=_won(incl, warn, where + ' 도매가(자재포함)'),
                                note=f'자재비 {_s(mat)}' if _s(mat) not in ('', '-') else ''))
                ex = _won(excl, warn, where + ' 자재미포함')
                if ex is not None:
                    out.append(dict(base, material='미포함', buy_price=ex, note=''))
            else:
                out.append(dict(base, material='', buy_price=_won(r[c0 + 3], warn, where + ' 도매가'), note=''))
    return out


_B_CATEGORY = {'SINGLE': 'single', 'MULTI실내기': 'multi_in', 'MULTI실외기': 'multi_out'}


def parse_b(rows, warn) -> tuple:
    """B '단가표' — 1행 머리(병합·품명·구분1~5·평형·모델명·출하가·MULTI 능력; 1~11열), 오른쪽(13열~)은 실외기 선정 표라 안 읽음.
    돌려줌 (싱글 줄, 멀티 줄)."""
    single, multi = [], []
    seen_cat = Counter()
    for n, r in enumerate(rows, start=1):
        if n <= 1:
            continue
        r = list(r) + [None] * 12
        _, _, name, g1, g2, g3, g4, g5, py, model, price, cap = r[:12]
        model = _s(model)
        if not model:
            continue
        if price in (None, ''):
            warn.append(f'B {n}행: 모델 {model} 출하가가 빈 줄 → 넣지 않음')
            continue
        cat = _B_CATEGORY.get(_s(g1))
        seen_cat[_s(g1)] += 1
        if not cat:
            warn.append(f'B {n}행: 모르는 구분1 {g1!r} → 부속으로')
            cat = 'accessory'
        where = f'B {n}행'
        kind = _s(g2).lstrip('_').strip()
        it = {
            # 구분4 는 '단상'·'3상' 외에 '실내전원'·'2.5SQ' 같은 전원 표기도 섞여 있다 → 전기/전원선 칸으로 나눔
            'category': cat, 'kind': kind, 'grade': _s(g3).strip('()'), 'phase': _phase(g4),
            'power_cable': '' if _phase(g4) or _s(g4) == '-' else _s(g4),
            'subkind': _s(g5), 'direction': _direction(g2, py), 'pyeong_label': _s(py),
            'pyeong': est.parse_pyeong(py) if cat != 'multi_out' else None,
            'multi_capacity_w': _won(cap, warn, where + ' MULTI 능력'), 'model': model, 'model_raw': model,
            'note': _s(name),
        }
        v = _won(price, warn, where + ' 출하가')
        if cat == 'single':
            single.append(dict(it, list_price=None, buy_price=v, buy_vat_included=1))
        else:
            multi.append(dict(it, list_price=v, buy_price=None, buy_vat_included=None))
    return single, multi, seen_cat


# ── 판매 기준가 ───────────────────────────────────────────────────────
# 설계 부록 B(9~11월 견적 523장에서 가장 흔한 값). 모두 '후보' — 부장님 확정(설계 Q7) 전.
APPENDIX_B = [
    ('drain', '드레인', '', '대', '', 100000, '306줄 중 62%(다음 90,000 19%)'),
    ('drain', '드레인', '', '식', '', 100000, '229줄 중 62%(다음 50,000 10%)'),
    ('air_guide', '에어가이드', '풍향변경', 'EA', '', 30000, '206줄 중 52%(규격으로 갈림)'),
    ('air_guide', '에어가이드', '알루미늄/외', 'EA', '', 20000, '206줄 중 37%(규격으로 갈림)'),
    ('base', '실외기 받침대', 'SG430', 'EA', '', 20000, '규격별로 일관'),
    ('base', '실외기 받침대', 'SG520', 'EA', '', 30000, '규격별로 일관(25,000·20,000 도 섞임, B 양식 20,000)'),
    ('base', '실외기 받침대', 'SG730', 'EA', '', 50000, '규격별로 일관'),
    ('base', '실외기 받침대', 'MV10BASE', 'EA', '', 150000, '규격별로 일관'),
    ('multi_labor', '멀티 공사비', '', '대', '', 350000, '287줄 중 63%'),
    ('multi_material', '멀티 자재비', '', '대', '', 250000, '282줄 중 47%(다음 220,000 26%)'),
    ('branch', '분기관', '', 'EA', '', 50000, '257줄 중 35% — 흩어짐(규격 차이로 보임, B 양식 45,000)'),
    ('remote', '리모컨', '', 'EA', '', 20000, '349줄 중 33% — 흩어짐(유선·무선·중앙제어 섞임)'),
    ('nitrogen', '질소·기밀', '', 'LINE', '', 50000, '94줄 중 80%'),
    ('protect', '보양', '', '개소', '', 50000, '28줄 중 78%'),
    ('core', '코아 타공', '', '개소', '', 100000, '19줄 중 94%(표본 적음)'),
    ('pipe', '냉매 배관', '', 'm', '', 35000, '519줄 중 18% — 흩어짐, 굵기별 값일 수 있음(B 양식 22,000)'),
    ('install', '제품 설치비', '', '대', '천장형', 400000, '146줄 중 36% — 평형에 따라 갈림(표23 참고)'),
    ('install', '제품 설치비', '', '대', '스탠드', 350000, '66줄 중 30% — 평형에 따라 갈림(표23 참고)'),
    ('install', '제품 설치비', '', '대', '벽걸이', 150000, '25줄 중 36% — 흩어짐'),
    ('electric', '전기공사', '', '식', '', 100000, '124줄 중 54% — 단위가 섞여 표로 정하기 어려움'),
]


def sale_rates_appendix_b() -> list:
    out = []
    for i, (code, name, spec, unit, kind, price, why) in enumerate(APPENDIX_B, start=1):
        out.append({'source_key': f'design-b:{code}:{kind}:{spec}:{unit}', 'item_code': code, 'name': name,
                    'spec': spec, 'unit': unit, 'kind_filter': kind, 'price': price, 'status': 'candidate',
                    'source': '설계 부록 B(9~11월 견적)', 'note': why, 'sort': i})
    return out


_T23_SPEC = re.compile(r'(?:(1Way|2Way|4Way|원형)\s*/\s*)?(\d+(?:\.\d+)?)', re.I)


def parse_table23(rows, warn) -> list:
    """B '싱글기준' 표23 — U:Y 열(종류·구분·견적명·병합·설치비), 2행 머리. 견적명 칸은 위아래가 어긋나 있어 쓰지 않는다."""
    out = []
    for n, r in enumerate(rows, start=2):
        if n <= 2:
            continue
        r = list(r) + [None] * 5
        kind, spec, _, key, price = r[:5]
        if not _s(kind) or not _s(spec):
            continue
        m = _T23_SPEC.search(_s(spec))
        py = float(m.group(2)) if m else None
        out.append({'source_key': f'b-t23:{_s(key) or (_s(kind) + "/" + _s(spec))}', 'item_code': 'install',
                    'name': '제품 설치비', 'spec': _s(spec), 'unit': '대', 'kind_filter': _s(kind),
                    'pyeong_from': py, 'pyeong_to': py,
                    'price': _won(price, warn, f'표23 {n}행 설치비'), 'status': 'candidate',
                    'source': 'B 양식 싱글기준!표23(2025.01)', 'note': '', 'sort': 1000 + n})
    return out


# ── 도급비 ────────────────────────────────────────────────────────────
def parse_labor(sheet_rows: dict, warn, version='26.10.29', valid_from='2026-10-29') -> list:
    """공종 장 — 5행 머리(번호·품명·규격·수량·단위·단가·금액·비고), 7행부터 항목(B~I 열)."""
    out = []
    for trade in est.LABOR_TRADES:
        rows = sheet_rows.get(trade)
        if rows is None:
            warn.append(f'도급비: {trade} 장이 없음')
            continue
        k = 0
        for n, r in enumerate(rows, start=1):
            if n < 7:
                continue
            r = list(r) + [None] * 9
            name, spec, unit, price, remark = r[2], r[3], r[5], r[6], r[8]
            if not _s(name):
                continue
            k += 1
            out.append({'source_key': f'labor:{version}:{trade}:{n}', 'code': f'{trade}-{k:03d}', 'trade': trade,
                        'name': _s(name), 'spec': _s(spec), 'unit': _s(unit),
                        'price': _won(price, warn, f'도급비 {trade} {n}행 단가'), 'remark': _s(remark),
                        'valid_from': valid_from, 'source_version': version, 'sort': len(out) + 1})
    return out


# ── 엑셀 읽기 ─────────────────────────────────────────────────────────
def _sheet(wb, name, warn, **kw):
    if name not in wb.sheetnames:
        warn.append(f'장 없음: {name}')
        return []
    return list(wb[name].iter_rows(values_only=True, **kw))


def _meta(path) -> dict:
    """같은 폴더에 <파일>.meta.json(드라이브 id·이름·수정 시각)이 있으면 출처로 남긴다."""
    p = path + '.meta.json'
    if os.path.exists(p):
        with open(p, encoding='utf-8') as f:
            m = json.load(f)
        return {'name': m.get('name') or os.path.basename(path), 'id': m.get('id') or '',
                'modified': m.get('modifiedTime') or ''}
    return {'name': os.path.basename(path), 'id': '', 'modified': ''}


def _src(m: dict) -> str:
    return ' · '.join(x for x in (m['name'], f'드라이브 {m["id"]}' if m['id'] else '', m['modified'][:10]) if x)


def build(jk_path, b_path, labor_path):
    import openpyxl
    warn = []
    books, rates, labor = [], [], []
    if jk_path:
        m = _meta(jk_path)
        wb = openpyxl.load_workbook(jk_path, data_only=True, read_only=True)
        tag = 'jk-261106'
        books.append(({'source_key': f'import:{tag}:엘림 12월단가표', 'brand': 'LG', 'vendor': '엘림', 'base_month': '2026-12',
                       'scope': 'single', 'title': 'LG 엘림 12월 단가표', 'source_file': _src(m),
                       'source_sheet': '엘림 12월단가표',
                       'note': "표 머리 '10월 추가할인적용'. 최종판매가 = 우리 매입가(VAT 포함, 설계 2-3)"},
                      parse_elim(_sheet(wb, '엘림 12월단가표', warn), warn)))
        books.append(({'source_key': f'import:{tag}:삼한9월단가표', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2026-09',
                       'scope': 'single', 'title': '삼성 삼한 9월 단가표', 'source_file': _src(m),
                       'source_sheet': '삼한9월단가표', 'note': '판매가 = 우리 매입가(VAT 포함, 설계 2-3). 출하가 칸 없음'},
                      parse_samhan(_sheet(wb, '삼한9월단가표', warn), warn)))
        books.append(({'source_key': f'import:{tag}:캐리어 가격표', 'brand': '캐리어', 'vendor': '캐리어 도매',
                       'base_month': '2026-07', 'scope': 'single', 'title': '캐리어 7월 도매 가격표', 'source_file': _src(m),
                       'source_sheet': '캐리어 가격표',
                       'note': '도매가(자재포함)·자재미포함을 따로 줄로. VAT 포함 여부가 표에 없어 원가는 모름으로 둠(확인 필요)'},
                      parse_carrier(_sheet(wb, '캐리어 가격표', warn), warn)))
        wb.close()
    if b_path:
        m = _meta(b_path)
        wb = openpyxl.load_workbook(b_path, data_only=True, read_only=True)
        single, multi, seen = parse_b(_sheet(wb, '단가표', warn, max_col=12), warn)
        tag = 'b-202501'
        books.append(({'source_key': f'import:{tag}:단가표:multi', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2025-01',
                       'scope': 'multi', 'title': '삼성 멀티 출하가 2025.01(B 양식)', 'source_file': _src(m),
                       'source_sheet': '단가표',
                       'note': '멀티 실내기·실외기 출하가. 매입가는 비움 — 멀티 매입가는 거래처 견적 사진으로 받는다(설계 3-0)'},
                      multi))
        books.append(({'source_key': f'import:{tag}:단가표:single', 'brand': '삼성', 'vendor': '삼한', 'base_month': '2025-01',
                       'scope': 'single', 'title': '삼성 싱글 2025.01(B 양식, 참고)', 'status': 'retired',
                       'source_file': _src(m), 'source_sheet': '단가표',
                       'note': "B 양식 '출하가' 칸은 실제로 삼한 판매가 수준(설계 2-3·D-2)이라 거래처 판매가 칸에 넣음. "
                               '싱글 최신은 삼한 9월판 — 참고용 지난 판'},
                      single))
        rates += parse_table23(list(wb['싱글기준'].iter_rows(min_row=2, max_row=109, min_col=21, max_col=25,
                                                           values_only=True)) if '싱글기준' in wb.sheetnames
                               else warn.append('장 없음: 싱글기준') or [],
                               warn)
        wb.close()
        print('B 단가표 구분1:', dict(seen))
    rates = sale_rates_appendix_b() + rates
    if labor_path:
        wb = openpyxl.load_workbook(labor_path, data_only=True, read_only=True)
        labor = parse_labor({t: _sheet(wb, t, warn, max_col=9) for t in est.LABOR_TRADES}, warn)
        wb.close()
    return books, rates, labor, warn


# ── 보고 ──────────────────────────────────────────────────────────────
def _table(head, rows):
    w = [max(len(str(h)), *(len(str(r[i])) for r in rows)) if rows else len(str(h)) for i, h in enumerate(head)]
    line = lambda r: ' | '.join(str(v).ljust(w[i]) for i, v in enumerate(r))  # noqa: E731
    print(line(head))
    print('-+-'.join('-' * x for x in w))
    for r in rows:
        print(line(r))


def report(books, rates, labor, existing: dict):
    print('\n[제품 단가표]')
    rows = []
    for b, items in books:
        cats = Counter(it['category'] for it in items)
        rows.append((b['title'], b['brand'], b['vendor'], b['base_month'], est.BOOK_STATUS[b.get('status') or 'draft'],
                     len(items), sum(1 for i in items if i.get('list_price') is not None),
                     sum(1 for i in items if i.get('buy_price') is not None),
                     ' '.join(f'{est.CATEGORIES[c]} {n}' for c, n in cats.items()),
                     '이미 있음' if b['source_key'] in existing.get('books', set()) else '새로'))
    _table(('판', '브랜드', '거래처', '기준 달', '상태', '줄', '출하가 있음', '거래처 판매가 있음', '구분', 'DB'), rows)
    print('\n[판매 기준가] 모두 후보(미확정)')
    by = Counter(r['source'] for r in rates)
    new = sum(1 for r in rates if r['source_key'] not in existing.get('rates', set()))
    _table(('출처', '항목 수'), list(by.items()))
    print(f'새로 넣을 것 {new} · 이미 있음 {len(rates) - new} · 단가 빈 칸 {sum(1 for r in rates if r["price"] is None)}')
    print('\n[도급비 항목] 26.10.29')
    by = Counter(r['trade'] for r in labor)
    _table(('공종', '항목 수'), [(t, by.get(t, 0)) for t in est.LABOR_TRADES])
    distinct = {(r['name'], r['spec'], r['price']) for r in labor}
    priced = {d for d in distinct if d[2] is not None}
    new = sum(1 for r in labor if r['source_key'] not in existing.get('labor', set()))
    print(f'모두 {len(labor)}줄(공종 장마다 같은 항목이 되풀이됨) · 서로 다른 (품명·규격·단가) {len(distinct)}개'
          f'(그중 단가 있는 것 {len(priced)}개) · 단가 빈 칸 {sum(1 for r in labor if r["price"] is None)}줄'
          f'(장비임대료·보양작업·참고사항 등 — 0 이 아니라 빈 칸으로) · 새로 넣을 것 {new}')


def _existing(conn) -> dict:
    have = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    out = {}
    for key, t in (('books', 'est_price_book'), ('rates', 'est_sale_rate'), ('labor', 'est_labor_item')):
        out[key] = {r[0] for r in conn.execute(f'SELECT source_key FROM {t}')} if t in have else set()
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description='견적 단가표 처음 넣기 — 기본은 미리 보기')
    ap.add_argument('--jk', help='싱글_자동견적서_261106 (JK).xlsx')
    ap.add_argument('--b', help='삼성_견적서_양식_삼한_입고가 기준_2025.01_글로벌.xlsx')
    ap.add_argument('--labor', help='★최신 도급비 양식 26.10.29.xlsx')
    ap.add_argument('--db', help='대상 users.db 경로(미리 보기에선 읽기만)')
    ap.add_argument('--apply', action='store_true', help='실제로 넣기(넣기 전 같은 폴더에 백업)')
    ap.add_argument('--prod-ok', action='store_true', help='운영 instance/users.db 에 쓰기 허락(부장님 확인 뒤에만)')
    ap.add_argument('--samples', action='store_true', help='판마다 처음·끝 줄 보기')
    a = ap.parse_args(argv)

    books, rates, labor, warn = build(a.jk, a.b, a.labor)
    existing = {}
    if a.db:
        if not os.path.exists(a.db):
            sys.exit(f'DB 가 없어요: {a.db}')
        ro = sqlite3.connect(f'file:{os.path.abspath(a.db)}?mode=ro', uri=True)
        existing = _existing(ro)
        print('대상 DB 지금:', est.summary(ro))
        ro.close()
    report(books, rates, labor, existing)
    if a.samples:
        for b, items in books:
            print(f'\n· {b["title"]}')
            for it in items[:2] + items[-1:]:
                print('  ', {k: it.get(k) for k in ('kind', 'pyeong_label', 'model', 'list_price', 'buy_price', 'phase')})
    if warn:
        print(f'\n[경고 {len(warn)}]')
        for w in warn:
            print(' -', w)
    if not a.apply:
        print('\n미리 보기만 했어요. 넣으려면 --apply (대상 --db 필요).')
        return 0
    if not a.db:
        sys.exit('--apply 에는 --db 가 필요해요.')
    # 장이 없거나 빈 판이 있으면 넣지 않는다 — 넣고 나면 source_key 가 같아 다시 돌려도 채워지지 않는다
    blocked = [w for w in warn if w.startswith('장 없음')] +               [f"줄 0개 판: {b['title']}" for b, items in books if not items]
    if not rates:
        blocked.append('판매 기준가 0개')
    if not labor:
        blocked.append('도급비 0줄')
    if blocked:
        sys.exit('넣지 않았어요 — 원본을 먼저 확인해 주세요: ' + ' / '.join(blocked))
    if os.path.normcase(os.path.abspath(a.db)) == PROD_DB and not a.prod_ok:
        sys.exit('운영 users.db 예요. 부장님 확인을 받은 뒤 --prod-ok 를 함께 주세요.')
    bak = f'{a.db}.before_est_import_{datetime.now().strftime("%Y%m%d_%H%M%S")}'
    src = sqlite3.connect(a.db)
    dst = sqlite3.connect(bak)
    src.backup(dst)
    dst.close()
    print(f'\n백업: {bak}')
    try:
        src.execute('PRAGMA foreign_keys = ON')
        res = []
        for b, items in books:
            res.append((b['title'], est.import_book(src, b, items, ACTOR)))
        r1 = est.import_keyed(src, 'est_sale_rate', rates, ACTOR)
        r2 = est.import_keyed(src, 'est_labor_item', labor, ACTOR)
        src.commit()
    except Exception:
        src.rollback()
        src.close()
        print('넣다가 멈춰서 하나도 넣지 않았어요(되돌림).')
        raise
    for t, r in res:
        print(f'  {t}: {"새 판" if r["created"] else "이미 있음"} · 줄 {r["items"]}')
    print(f'  판매 기준가: 새로 {r1["new"]} · 건너뜀 {r1["skipped"]}')
    print(f'  도급비: 새로 {r2["new"]} · 건너뜀 {r2["skipped"]}')
    print('넣은 뒤 DB:', est.summary(src))
    src.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
