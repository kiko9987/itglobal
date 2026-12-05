"""그룹웨어 일정 > 입찰 일정(12-05 2단계 — 공사·방문·입찰은 따로 보는 캘린더 셋).

보기만 한다 — 공고 표시(검토 중·참여)는 지금처럼 입찰 공고 화면(/bids)에서만 바꾼다(일정에서 다시 고르게 하지 않음).
막대 하나 = 공고 하나. 표시(review·join)한 공고만, 마감일에 놓는다. 참가 등록 마감·현장설명회·개찰은 창 안에.
입찰 불가능 탭으로 간 공고(기본 분류가 불가능이거나, 켠 제외 규칙에 걸림)는 표시했어도 올리지 않는다 —
판정은 입찰 공고 화면과 같은 함수(g2b_bids._view·_apply_rules·hide_set)를 그대로 쓴다. 뺀 공고는 수만 알려
'표시했는데 왜 안 보이지'가 되지 않게 한다.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from typing import Iterable, Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

MAX_DAYS = 62                  # 한 번에 묻는 범위(달 보기 6주 + 여유) — 공사·방문 일정과 같게
SHOW_MARKS = ('review', 'join')
_WHEN = re.compile(r'^\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T]+(\d{1,2}):(\d{2}))?')


def _when(s: str) -> str:
    """'YYYY-MM-DD HH:MM'(시각이 없으면 'YYYY-MM-DD')로 맞춤 — 0 없는 달·일, 점·빗금 구분도 읽음. 못 읽으면 ''."""
    m = _WHEN.match(s or '')
    if not m:
        return ''
    try:
        d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return ''
    if m.group(4) is None:
        return d.isoformat()
    h, mi = int(m.group(4)), int(m.group(5))
    return f'{d.isoformat()} {h:02d}:{mi:02d}' if h < 24 and mi < 60 else d.isoformat()


def _hm(s: str) -> str:
    return s[11:16] if len(s or '') >= 16 else ''


def _item(v: dict) -> dict:
    """화면용 — 입찰 공고 화면 값(_view)에서 일정에 쓰는 것만."""
    d = v.get('detail') or {}
    close = _when(v.get('close_at'))
    return {
        'bid_no': v['bid_no'], 'title': v.get('title') or '', 'org': v.get('org') or '',
        'demand_org': v.get('demand_org') or '', 'kind': v.get('bid_kind') or '공사', 'source': v.get('source') or '나라장터',
        'mark': v.get('mark') or '', 'mark_label': v.get('mark_label') or '',
        'mark_by': v.get('mark_by') or '', 'mark_at': (v.get('mark_at') or '')[:16],
        'day': close[:10], 'close_at': close, 'close_hm': _hm(close), 'closed': bool(v.get('closed')),
        'open_at': _when(v.get('open_at')), 'qual_at': _when(d.get('qual_at')),
        'briefing_at': _when(d.get('briefing_at')), 'briefing_place': d.get('briefing_place') or '',
        'price': int(v.get('price') or 0), 'area': v.get('area') or '', 'site_region': v.get('site_region') or '',
        'contract_method': v.get('contract_method') or '', 'detail_url': v.get('detail_url') or '',
    }


def range_view(start: date, end: date, hide: Optional[Iterable[str]] = None, now: Optional[datetime] = None) -> dict:
    """화면 한 번에 — 표시한 공고(마감일 기준) + 쉬는 날.
    hide = 켠 제외 규칙(입찰 공고 화면과 같은 뜻, None = 모두 켬)."""
    from dashboard.services import g2b_bids as g
    from dashboard.services import gw_schedule as sc
    if end < start:
        start, end = end, start
    if (end - start).days > MAX_DAYS:
        raise ValueError(f'한 번에 {MAX_DAYS}일까지만 볼 수 있어요.')
    now = now or datetime.now()
    now_s = now.strftime('%Y-%m-%d %H:%M')
    on = g.hide_set(hide)
    q = ','.join('?' * len(SHOW_MARKS))
    a, b = start.isoformat(), end.isoformat()
    with g._conn() as conn:
        # 기간 안(바른 모양) + 모양이 어긋난 마감 일시(빈 값·0 없는 날짜 등)는 모두 가져와 아래에서 다시 읽는다
        rows = [dict(r) for r in conn.execute(
            f"SELECT * FROM g2b_bids WHERE mark IN ({q}) AND (substr(close_at, 1, 10) BETWEEN ? AND ? "
            "OR close_at IS NULL OR close_at NOT GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]*') "
            'ORDER BY close_at, bid_no', (*SHOW_MARKS, a, b))]

    items, blocked, broken, undated = [], [], 0, 0
    for r in rows:
        close = _when(r.get('close_at'))
        if close and not (a <= close[:10] <= b):
            continue
        try:
            v = g._apply_rules(g._view(r, now_s), on)
        except Exception as e:     # 한 공고 값이 깨져도 나머지는 보여 주고, 빠진 수를 알린다
            logger.error(f"[입찰 일정] 공고 값 읽기 실패 {r.get('bid_no')}: {type(e).__name__}: {e}", exc_info=True)
            broken += 1
            continue
        if v['category'] != g.ELIGIBLE:
            if close:   # 마감 일시를 못 읽는 불가능 공고는 어느 달에도 안 걸리므로 이 목록에도 넣지 않음
                blocked.append({'bid_no': v['bid_no'], 'title': v.get('title') or '', 'reason': v.get('reason') or '',
                                'mark_label': v.get('mark_label') or '', 'day': close[:10],
                                'closed': bool(v.get('closed'))})
            continue
        if not close:   # 입찰 가능인데 놓을 날이 없음 — 기간과 상관없이 따로 세어 알림
            logger.warning(f"[입찰 일정] 마감 일시를 읽지 못한 표시 공고 {r.get('bid_no')}: {r.get('close_at')!r}")
            undated += 1
            continue
        items.append(_item(v))

    hol, e1 = sc._safe(sc.holidays, '쉬는 날', start, end)
    e1 = e1 or sc.holidays_note(start, end)
    notes = [x for x in (e1,) if x]
    if broken:
        notes.append(f'표시한 공고 {broken}건을 읽지 못해 달력에서 빠졌어요. 입찰 공고 화면에서 확인해 주세요.')
    return {
        'start': start.isoformat(), 'end': end.isoformat(), 'now': now_s,
        'bids': items, 'blocked': blocked, 'undated': undated,
        'holidays': hol, 'notes': notes,
        # 입찰 공고 화면에서 풀어 둔 조건 — 그 공고들도 올라오므로 화면에 한 줄(홈·알림 기준과 다름)
        'rules_off': [lbl for c, lbl in g.EXCL_RULES if c not in on],
    }
