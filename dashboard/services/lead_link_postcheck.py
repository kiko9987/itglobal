"""공사-리드 연결 사후 점검 (2026-11-29 부장님).

등록 창의 대조 알림(lead_project_match)을 지나 리드 번호 없이 등록된 공사, 그리고 '공사 확정'으로
바뀌었는데 어느 공사에도 안 붙은 리드를 하루 두 번 정합성 점검에서 다시 찾는다. 알림만 하고 고치지 않음 —
11-28~29 소급 정리에서 자동 판단이 틀린 일(같은 곳 다른 공사, 기타 방문)이 있어 사람이 본다.

① 공사에 리드 번호 빠짐 (missing_lead_links)
  - 공사: 최근 RECENT_DAYS 안에 확정, Lead No 비어 있음, 취소 아님
  - 리드: L- 번호, 어느 공사에도 안 붙음, 방문한 것(방문 완료·견적 제출·지난 방문 예약·공사 확정),
          매니저가 등록 창에서 '다른 현장입니다'로 넘긴 리드 아님
  - 날짜: 리드 방문일(없으면 상담일)이 확정 BEFORE_DAYS 전 ~ 확정 AFTER_DAYS 뒤
  - 근거 두 가지 이상: 연락처(끝 8자리, 거래처 건 제외 — 담당자 번호에 방문 수십 건) · 주소(도로명+번지)
          · 이름(사업자명과 고객명이 한쪽이 다른 쪽을 포함, 3자 이상)
  - 후보가 하나이고, 그 리드도 이 공사 하나에만 맞을 때만 (한 리드를 여러 공사에 못 박지 않게)
② '공사 확정' 리드에 공사 없음 (orphan_confirmed_leads)
  - L- 리드, 상태 '공사 확정', 어느 공사에도 안 붙음, 방문일이 ORPHAN_MIN_DAYS~ORPHAN_MAX_DAYS 전
    (방금 확정돼 등록 전인 것과 9/3 일괄 채우기 때 남은 옛 건은 뺌) — ①에서 후보로 나온 리드는 ①에서만 알림
"""
import re
from datetime import date, timedelta
from typing import Dict, Iterable, List, Optional, Set, Tuple

from .lead_project_match import _parse_date, _phone_key
from .lead_sync import _addr_core

RECENT_DAYS = 30
BEFORE_DAYS = 120
AFTER_DAYS = 3
ORPHAN_MIN_DAYS = 7
ORPHAN_MAX_DAYS = 90
VISITED = ('방문 완료', '견적 제출', '방문 예약', '공사 확정')
PARTNER = '거래처'

_LEGAL_RE = re.compile(r'\(\s*주\s*\)|㈜|주식회사|\(\s*유\s*\)|유한회사|\[\s*폐업\s*\]')


def _s(v) -> str:
    s = str(v if v is not None else '').strip()
    return '' if s in ('-', 'nan', 'None', 'NaT') else s


def _name_key(v) -> str:
    return re.sub(r'[\s()\[\]·.,]', '', _LEGAL_RE.sub('', _s(v))).lower()


def _names_match(a, b) -> bool:
    ka, kb = _name_key(a), _name_key(b)
    if len(ka) < 3 or len(kb) < 3:
        return False
    return ka in kb or kb in ka


def _lead_date(lead: dict) -> Optional[date]:
    return _parse_date(lead.get('방문 예정일')) or _parse_date(lead.get('상담 시간'))


def linked_lead_nos(records: Iterable[dict]) -> Set[str]:
    out = set()
    for r in records or []:
        for no in re.findall(r'L-\d+', _s(r.get('Lead No'))):
            out.add(no)
    return out


def _lead_keys(lead: dict) -> Tuple[str, str, str]:
    """리드 쪽 비교 키(연락처·주소·이름)를 한 번만 만든다 — 공사마다 다시 만들면 화면이 느려짐."""
    return (_phone_key(lead.get('고객 연락처')), _addr_core(_s(lead.get('방문 주소'))), _name_key(lead.get('고객명')))


def _evidence(rec: dict, lead: dict, keys: Optional[Tuple[str, str, str]] = None) -> List[str]:
    lp, la, ln = keys or _lead_keys(lead)
    how = []
    partner = _s(rec.get('유입 구분')) == PARTNER or _s(lead.get('플랫폼')) == PARTNER
    p1 = _phone_key(rec.get('발주처 연락처'))
    if p1 and not partner and p1 == lp:
        how.append('연락처')
    a1 = _addr_core(_s(rec.get('현장 주소')))
    if a1 and a1 == la:
        how.append('주소')
    n1 = _name_key(rec.get('사업자명'))
    if len(n1) >= 3 and len(ln) >= 3 and (n1 in ln or ln in n1):
        how.append('이름')
    return how


def missing_lead_links(records: List[dict], leads: List[dict], dismissed: Set[str] = frozenset(),
                       today: Optional[date] = None,
                       is_cancelled=None) -> List[Tuple[dict, dict, List[str]]]:
    """[(공사, 리드, 근거)] — 리드 번호가 빠진 것으로 보이는 공사."""
    today = today or date.today()
    linked = linked_lead_nos(records)
    pool = []
    for l in leads or []:
        no = _s(l.get('리드 No'))
        st = _s(l.get('상태'))
        if not no.startswith('L-') or no in linked or no in dismissed or st not in VISITED:
            continue
        d = _lead_date(l)
        if not d or (st == '방문 예약' and d > today):
            continue
        pool.append((l, d, _lead_keys(l)))

    cands: Dict[str, List[Tuple[dict, dict, List[str]]]] = {}
    for r in records or []:
        code = _s(r.get('프로젝트 코드'))
        conf = _parse_date(r.get('공사 확정'))
        if not code or _s(r.get('Lead No')) or not conf or not (today - timedelta(days=RECENT_DAYS) <= conf <= today):
            continue
        if is_cancelled and is_cancelled(r):
            continue
        hits = []
        for l, d, keys in pool:
            if not (conf - timedelta(days=BEFORE_DAYS) <= d <= conf + timedelta(days=AFTER_DAYS)):
                continue
            how = _evidence(r, l, keys)
            if len(how) >= 2:
                hits.append((r, l, how))
        if len(hits) == 1:
            cands[code] = hits

    per_lead: Dict[str, int] = {}
    for hits in cands.values():
        no = _s(hits[0][1].get('리드 No'))
        per_lead[no] = per_lead.get(no, 0) + 1
    return [hits[0] for code, hits in sorted(cands.items())
            if per_lead[_s(hits[0][1].get('리드 No'))] == 1]


def orphan_confirmed_leads(records: List[dict], leads: List[dict], skip: Set[str] = frozenset(),
                           today: Optional[date] = None) -> List[Tuple[dict, date]]:
    """[(리드, 방문일)] — '공사 확정'인데 어느 공사에도 안 붙은 리드."""
    today = today or date.today()
    linked = linked_lead_nos(records)
    out = []
    for l in leads or []:
        no = _s(l.get('리드 No'))
        if not no.startswith('L-') or no in linked or no in skip or _s(l.get('상태')) != '공사 확정':
            continue
        d = _lead_date(l)
        if d and ORPHAN_MIN_DAYS <= (today - d).days <= ORPHAN_MAX_DAYS:
            out.append((l, d))
    return sorted(out, key=lambda x: x[1])


def dismissed_lead_nos(rows: Iterable[str]) -> Set[str]:
    """감사 로그 LEAD_MATCH_DISMISS 의 old_value('L-1, L-2') → 리드 번호 집합."""
    out = set()
    for v in rows or []:
        out.update(re.findall(r'L-\d+', str(v or '')))
    return out


def load_dismissed(db_path: str) -> Set[str]:
    """'다른 현장' 표시된 리드 — 등록 창의 '다른 현장입니다'(감사 로그 LEAD_MATCH_DISMISS)와
    확인할 공사의 '다른 현장이에요'(project_check_marks, kind=lead·keep, 되돌리면 지워짐)."""
    import sqlite3
    db = sqlite3.connect(f'file:{db_path}?mode=ro', uri=True, timeout=10)
    try:
        out = dismissed_lead_nos(r[0] for r in db.execute(
            "select old_value from audit_logs where action='LEAD_MATCH_DISMISS'"))
        try:
            out |= dismissed_lead_nos(r[0] for r in db.execute(
                "select link_code from project_check_marks where kind='lead' and mark='keep'"))
        except sqlite3.OperationalError:      # 확인할 공사 표가 아직 없는 DB
            pass
        return out
    finally:
        db.close()
