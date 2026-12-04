# -*- coding: utf-8 -*-
"""수금 칸 메모 → 금액 합 (2026-11-16 상태 머신 점검 — 값 합 = 메모 합 상시 점검).

계약금·중도금·잔금 칸 값은 입금마다 '값 += 금액, 메모 += 입금 문자'로 함께 바뀐다. 둘이 어긋나면
(메모만 지워짐·값만 고쳐짐·한쪽 쓰기 실패) 수금 카드·미수금이 틀어진다. 정합성 점검이 칸마다
메모 합을 다시 계산해 값과 비교한다.

규칙(블록 = 빈 줄로 나뉜 한 입금):
- '⚠'(이상징후 이력)·'◆'(부담자 표시) 줄은 뺀다.
- 대체수금 블록은 그 금액.
- '카드 실결제 X원'이 있는 블록은 X(칸 값은 수수료 빼기 전 금액으로 적는다).
- 그 밖엔 '입금 X원'을 더하고, '출금 X원'(반환·이체로 빠진 돈)을 뺀다.
- 금액 줄을 하나도 못 찾으면 None — 옛 양식(빈 '입금일:' 틀, 카톡 요약 등)이라 비교하지 않는다.
"""
import re
from collections import defaultdict
from typing import Dict, Iterable, List, Optional, Set, Tuple

_IN = re.compile(r'입금\s*:?\s*(-?[\d,]+)\s*원')
_OUT = re.compile(r'출금\s*:?\s*-?\s*([\d,]+)\s*원')
_CARD = re.compile(r'카드\s*실결제\s*([\d,]+)\s*원')


def _n(s: str) -> int:
    try:
        return int(str(s).replace(',', '').strip() or 0)
    except ValueError:
        return 0


def _blocks(note: Optional[str]) -> List[str]:
    """메모 한 칸 → 입금 블록 글 목록('⚠'·'◆' 줄은 뺌)."""
    if not note or not str(note).strip():
        return []
    lines = [l for l in str(note).splitlines() if not l.strip().startswith(('⚠', '◆'))]
    text = '\n'.join(lines).strip()
    if not text:
        return []
    return [b for b in re.split(r'\n\s*\n', text) if b.strip()]


_SUB = None


def _substitute_fns():
    """대체수금 판정 함수 — 한 번만 불러온다. 못 불러오면 남긴다(대체수금 블록 금액을 못 읽게 되므로)."""
    global _SUB
    if _SUB is None:
        try:
            from dashboard.services.payment_sync import _is_substitute_text, _substitute_amount
            _SUB = (_is_substitute_text, _substitute_amount)
        except Exception as exc:                               # pragma: no cover — 순수 함수로도 쓰게
            import logging
            logging.getLogger(__name__).warning(f'[메모 합] 대체수금 판정을 불러오지 못함: {exc}')
            _SUB = (None, None)
    return _SUB


def _block_amount(block: str) -> Optional[int]:
    """블록 하나의 금액(출금은 뺌). 금액 줄이 없으면 None."""
    _is_substitute_text, _substitute_amount = _substitute_fns()
    if _is_substitute_text and _is_substitute_text(block):
        amt = _substitute_amount(block) or 0
        if amt > 0:
            return amt
    total, found = 0, False
    card = _CARD.search(block)
    if card:
        total += _n(card.group(1))
        found = True
    else:
        for m in _IN.finditer(block):
            total += abs(_n(m.group(1)))
            found = True
    for m in _OUT.finditer(block):
        total -= _n(m.group(1))
        found = True
    return total if found else None


def note_amount_total(note: Optional[str]) -> Optional[int]:
    """메모 한 칸의 입금 합(출금은 뺌). 금액 줄이 없으면 None."""
    total, found = 0, False
    for block in _blocks(note):
        amt = _block_amount(block)
        if amt is not None:
            total += amt
            found = True
    return total if found else None


_CELL_NUM = re.compile(r'-?\d+(?:\.\d+)?')


def cell_amount(value) -> Optional[int]:
    """수금 칸 값 → 원 단위 정수. 빈칸은 0, 금액으로 읽을 수 없는 글은 None.

    2026-12-04: 공사 캐시는 칸 값을 4730000.0(소수) 으로 들고 있는데, 숫자 아닌 글자를 다 지우던 옛 방식이
    '.' 까지 지워 47300000 으로 읽었다 → 알리기 창이 '4,730,000원과 4,730,000원이 다릅니다'를 냈다(G4123-MJ).
    비교하는 숫자와 문장에 찍는 숫자가 이 함수 하나에서 나오게 한다.
    """
    if value is None or isinstance(value, bool):
        return 0 if value is None else None
    if isinstance(value, (int, float)):
        return 0 if value != value else int(round(value))           # NaN = 빈칸(문자열 'nan' 과 같게)
    s = re.sub(r'[,\s원₩]', '', str(value))
    if s in ('', '-', 'nan', 'None'):
        return 0
    if not _CELL_NUM.fullmatch(s):
        return None
    return int(round(float(s)))


def cell_note_mismatch(value, note) -> Optional[int]:
    """칸 값과 메모 합이 다르면 메모 합, 같거나 비교할 수 없으면 None."""
    tot = note_amount_total(note)
    if tot is None:
        return None
    v = cell_amount(value)
    if v is None:
        return None
    return tot if tot != v else None


def cell_unreadable(value, note) -> bool:
    """메모엔 입금 합이 있는데 칸 값을 금액으로 읽지 못함 — cell_note_mismatch 가 None 이어도 '같음'이 아니다.
    호출처가 '확인하지 못함'으로 드러내게 한다(조용히 건너뛰지 않게)."""
    return note_amount_total(note) is not None and cell_amount(value) is None


# ── 한 번 입금이 여러 공사 몫 (2026-12-05 부장님 가 안) ──
#   예: 2025-09-01 12:49 리드브릿 5,500,000원 한 번 = G2639-JW 잔금 4,950,000 + G2687-JW 잔금 550,000.
#   두 공사 메모에 같은 입금 문자가 통째로 적혀 있어, 칸마다 비교하면 둘 다 '다르다'로 걸렸다.
#   규칙: 블록 글이 완전히 같은 입금(시각·금액이 있는 블록)으로 이어진 칸들을 한 묶음으로 보고,
#   묶음의 칸 금액 합이 묶음 메모 금액(같은 블록은 한 번만)과 ±1원 안이면 맞음으로 본다.
#   합이 안 맞거나 칸 금액을 읽지 못하면 지금처럼 어긋남으로 남긴다.
_TIME = re.compile(r'\d{1,2}:\d{2}')
Cell = Tuple[str, str]                      # (공사 코드, 단계)


def block_key(block: str) -> Optional[str]:
    """같은 입금으로 볼 블록 글 — 줄 앞뒤 공백·빈 줄만 정리. 시각과 0 아닌 금액이 있어야 한다
    (금액 한 줄뿐인 블록은 다른 입금과 우연히 같을 수 있어 묶지 않는다)."""
    key = '\n'.join(l.strip() for l in block.splitlines() if l.strip())
    if not _TIME.search(key) or not _block_amount(block):
        return None
    return key


class SharedDepositIndex:
    """칸들의 메모에서 같은 입금 블록을 찾아 두는 색인. cells = [(코드, 단계, 칸 값, 메모)]."""

    def __init__(self, cells: Iterable[Tuple[str, str, object, Optional[str]]]):
        self._cells: Dict[Cell, Tuple[object, Optional[str]]] = {}
        self._keys: Dict[Cell, List[str]] = {}
        self._by_key: Dict[str, Set[Cell]] = defaultdict(set)
        self._dup: Set[Cell] = set()                 # 같은 코드 행이 둘 — 어느 값이 맞는지 몰라 묶음 판정 안 함
        for code, stage, value, note in cells:
            keys = [k for k in (block_key(b) for b in _blocks(note)) if k]
            if not keys:
                continue
            cell = (str(code or '').strip(), stage)
            if cell in self._cells:
                self._dup.add(cell)
            self._cells[cell] = (value, note)
            self._keys[cell] = keys
            for k in keys:
                self._by_key[k].add(cell)

    def _group(self, cell: Cell) -> Set[Cell]:
        seen, todo = {cell}, [cell]
        while todo:
            for k in self._keys.get(todo.pop(), []):
                for other in self._by_key.get(k, ()):
                    if other not in seen:
                        seen.add(other)
                        todo.append(other)
        return seen

    def resolve(self, code: str, stage: str) -> Tuple[bool, List[Cell]]:
        """(맞음 여부, 같은 입금이 적힌 다른 칸들). 다른 칸이 없으면 (False, [])."""
        cell = (str(code or '').strip(), stage)
        if cell not in self._cells:
            return False, []
        group = self._group(cell)
        others = sorted(group - {cell})
        if not others:
            return False, []
        if group & self._dup:
            return False, others
        values, expect, shared = 0, 0, {}
        for c in group:
            value, note = self._cells[c]
            v = cell_amount(value)
            if v is None:
                return False, others                        # 칸을 읽지 못하면 맞다고 하지 않는다
            values += v
            counts: Dict[str, int] = defaultdict(int)
            own, shared_here = 0, 0
            for b in _blocks(note):
                amt = _block_amount(b)
                if amt is None:
                    continue
                k = block_key(b)
                if k and len(self._by_key.get(k, ())) > 1:
                    counts[k] += 1                           # 여러 칸에 적힌 입금 — 묶음에서 한 번만
                    shared_here += amt
                else:
                    own += amt                               # 이 칸만의 입금
            # 칸마다 같은 입금의 몫이 0원보다 크고 그 입금액을 넘지 않아야 한다 —
            # 입금 문자만 엉뚱한 공사에 붙고 칸 값은 그대로인 실수(몫 0원)를 '맞음'으로 넘기지 않게
            if not (1 <= v - own <= shared_here + 1):
                return False, others
            expect += own
            if any(n > 1 for n in counts.values()):
                return False, others                         # 한 칸에 같은 입금이 두 번 — 복사 실수일 수 있어 맞다고 하지 않음
            for k in counts:
                shared[k] = 1
        for k in shared:
            expect += _block_amount(k) or 0
        return abs(values - expect) <= 1, others


def index_from_records(records: Iterable[dict], stages=('계약금', '중도금', '잔금')) -> SharedDepositIndex:
    """공사 캐시 레코드 → 색인. 메모 열이 없는 레코드는 건너뛴다(메모를 못 읽은 날)."""
    def _cells():
        for r in records or []:
            code = str(r.get('프로젝트 코드') or '').strip()
            if not code:
                continue
            for s in stages:
                note = r.get(f'{s}_메모')
                if note:
                    yield code, s, r.get(s), note
    return SharedDepositIndex(_cells())


def cell_note_problem(code: str, stage: str, value, note, index: Optional[SharedDepositIndex] = None):
    """칸 값 ≠ 메모 합인데 같은 입금 묶음으로도 설명되지 않으면 {'note_total', 'shared_with'}, 아니면 None.
    index 가 None 이면 예전처럼 칸 하나만 본다."""
    m = cell_note_mismatch(value, note)
    if m is None:
        return None
    if index is not None:
        try:
            ok, others = index.resolve(code, stage)
        except Exception as exc:                     # 판정 실패는 맞음이 아니다 — 이 칸만 어긋남으로 남긴다
            import logging
            logging.getLogger(__name__).warning(f'[메모 합] 같은 입금 판정 실패 — 칸 하나만 비교 ({code} {stage}): {exc}',
                                                exc_info=True)
            return {'note_total': m, 'shared_with': []}
        if ok:
            return None
        return {'note_total': m, 'shared_with': others}
    return {'note_total': m, 'shared_with': []}


def shared_text(others: List[Cell], limit: int = 3) -> str:
    """'G2639-JW 잔금, G2640-JW 중도금 외 1칸'."""
    names = [f'{c} {s}' for c, s in others[:limit]]
    more = len(others) - limit
    return ', '.join(names) + (f' 외 {more}칸' if more > 0 else '')
