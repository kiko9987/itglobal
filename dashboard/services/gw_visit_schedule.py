"""그룹웨어 일정 > 방문 일정(12-05 부장님 — 공사·방문·입찰은 따로 보는 캘린더 셋).

보기만 한다 — 시트·슬랙·캔버스에 쓰지 않는다. 방문 날짜·담당 고치기는 지금처럼 리드 화면·영업 > 방문 배정에서.
한 날짜의 방문 = 영업 > 방문 배정(services/visit_plan.visits)과 같은 기준(캔버스1 현장: 방문 예약·공사 확정, 가지 않은 리드 빼고).
코스(사람마다 하루 한 줄):
  - 그룹웨어 [일정 확정]을 한 날 → 확정한 코스 그대로(state 'confirmed')
  - 아니면 시트 영업 담당자 조합대로 묶음(state 'sheet' — 슬랙으로 확정한 날·확정 전 날)
  - 담당자가 없는 방문은 그날 '배정 전' 한 줄(state 'none')
  막대 하나 = 코스 하나(12-05 부장님 '코스대로 한 막대로 — 한 차로 쭉 돌고, 방문 배정 기록이나 마찬가지').
  같은 사람들이면 시트 담당자 칸 이름 순서가 달라도 한 코스(course_key). 차는 코스로 나누지 않고 창에 '어느 차·본인 차'만.
날짜 확인 필요(설계 8절, 12-05 부장님 '옮긴 뒤 끄기') — 16시 캔버스 점검의 시트 자료 검사를 화면으로:
  날짜를 못 읽음 · 끝 날짜가 시작보다 앞 · 날짜가 지났는데 방문 완료 처리가 안 됨. 이런 방문은 달력에서 조용히 빠지므로 따로 모아 보인다.
"""
from __future__ import annotations

import json
from datetime import date, timedelta
from typing import Dict, Iterable, List, Optional, Tuple

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

MAX_DAYS = 62                 # 한 번에 묻는 범위(달 보기 6주 + 여유) — 공사 일정과 같게
CHECK_KINDS = ('unread', 'reversed', 'past')
CHECK_TEXT = {
    'unread': '방문 날짜를 읽지 못했어요',
    'reversed': '끝 날짜가 시작보다 앞이에요',
    'past': '날짜가 지났는데 방문 완료 처리가 안 됐어요',
}
_SITE_KEYS = ('lead_no', 'date', 'platform', 'addr', 'text', 'cat', 'place', 'contact', 'must', 'owner')


_NEED_COLS = ('리드 No', '상태', '방문 예정일')   # 이 열이 없으면 '방문 0'이 아니라 못 읽음(헤더가 바뀐 경우)


class LeadsUnavailable(Exception):
    """리드 시트를 못 읽음 — 방문이 없는 것처럼 보이면 안 되므로 화면 전체를 실패로."""


def course_key(codes: Iterable[str]) -> Tuple[str, ...]:
    """확정 전 날 코스를 묶는 기준 — 같은 사람들이면 한 막대(이름 순서 무관). 묶는 단위를 바꿀 땐 여기만."""
    return tuple(sorted(dict.fromkeys(c for c in codes if c)))


def _span(vd) -> Tuple[Optional[date], Optional[date]]:
    from dashboard.services import visit_assignment_sync as vas
    return vas._parse_visit_date_start(vd), vas._parse_visit_date_end(vd)


def _raw_date(lead: dict) -> str:
    return str(lead.get('방문 예정일') or '').strip().lstrip("'")


def _redis():
    try:
        from dashboard.utils.redis_client import get_redis_client
        return get_redis_client().redis
    except Exception as e:
        logger.warning(f'[방문 일정] Redis 연결 실패 — 방문 완료는 시트 표시로만 판단: {e}')
        return None


def range_leads(leads: Iterable[dict], start: date, end: date) -> List[dict]:
    """방문 예정일이 기간에 걸친 리드만(날짜를 읽을 수 있는 것). 끝이 시작보다 앞이면 시작 하루로 본다(날짜 확인 필요에 따로)."""
    out = []
    for l in leads:
        st, en = _span(l.get('방문 예정일'))
        if not st:
            continue
        en = en if en and en >= st else st
        if st <= end and en >= start:
            out.append(l)
    return out


def date_checks(leads: Iterable[dict], today: date, rc=None) -> List[Dict]:
    """날짜 확인 필요 — 상태 '방문 예약'이고 아직 방문 완료 처리 전인데 달력에 제대로 놓이지 않는 방문.
    공사 확정은 방문 예정일이 지난 게 보통이라(계약 뒤 현장 일) 넣지 않는다."""
    from dashboard.services.visit_canvas_sync import visit_open
    out = []
    for l in leads:
        if str(l.get('상태') or '').strip() != '방문 예약':
            continue
        no = str(l.get('리드 No') or '').strip()
        if not no or not visit_open(l, rc):
            continue
        vd = _raw_date(l)
        st, en = _span(vd)
        if not st or not en:
            kind = 'unread'
        elif en < st:
            kind = 'reversed'
        elif en < today:
            kind = 'past'
        else:
            continue
        out.append({'lead_no': no, 'kind': kind, 'text': CHECK_TEXT[kind], 'date': vd,
                    'start': st.isoformat() if st else '', 'name': str(l.get('고객명') or '').strip(),
                    'who': str(l.get('영업 담당자') or '').strip(), 'addr': str(l.get('방문 주소') or '').strip()})
    # 못 읽음 → 앞뒤 바뀜 → 지난 방문(최근 것부터 — 오래된 것일수록 이미 처리했을 가능성이 커서 아래로)
    order = {k: i for i, k in enumerate(CHECK_KINDS)}
    out.sort(key=lambda x: x['start'], reverse=True)
    out.sort(key=lambda x: order[x['kind']])
    return out


def _confirmed_rows(start: date, end: date, bad: Optional[List[str]] = None) -> Dict[str, dict]:
    """그 기간 그룹웨어에서 확정한 날 {day: confirmed_plan}. 기록이 깨진 날은 bad 에 모은다(화면이 알림)."""
    from dashboard.services import visit_plan as vp
    out = {}
    with vp._conn() as conn:
        for r in conn.execute('SELECT day, confirmed_plan FROM visit_plan_day WHERE day >= ? AND day <= ? '
                              "AND confirmed_plan IS NOT NULL AND confirmed_plan != ''",
                              (start.isoformat(), end.isoformat())).fetchall():
            try:
                plan = json.loads(r['confirmed_plan'])
            except (TypeError, ValueError):
                plan = None
            if isinstance(plan, dict):
                out[r['day']] = plan
            else:
                logger.error(f"[방문 일정] {r['day']} 확정 배정 기록을 읽지 못함 → 시트 담당자 기준으로 보임")
                if bad is not None:
                    bad.append(r['day'])
    return out


def _car_rows(start: date, end: date) -> Tuple[Dict[str, Dict[str, Dict]], Dict[str, str]]:
    """그 기간 차량 배정 {day: {plate: {people, pm}}}, 차 이름 {plate: label}. 보기만."""
    from dashboard.services import vehicle_assign as va
    rows: Dict[str, Dict[str, Dict]] = {}
    with va._conn() as conn:
        for r in conn.execute('SELECT * FROM vehicle_assign WHERE day >= ? AND day <= ?',
                              (start.isoformat(), end.isoformat())).fetchall():
            r = dict(r)
            pm = r.get('pm_people')
            rows.setdefault(r['day'], {})[r['plate']] = va._row(va._split(r.get('people')), r.get('note') or '',
                                                                va._split(pm) if pm is not None else None)
    labels = {c['plate']: (c.get('label') or c['plate']) for c in va.fleet(include_inactive=True)}
    return rows, labels


def course_cars(members: Iterable[str], rows: Optional[Dict[str, Dict]], labels: Dict[str, str]) -> Optional[Dict]:
    """코스의 차 — {'cars': [{plate, label}], 'own': [본인 차로 간 사람]}. 그날 차량 배정이 없으면 None."""
    from dashboard.services import vehicle_assign as va
    if not rows:
        return None
    mem = set(members)
    cars, own = [], []
    for plate, r in rows.items():
        who = mem.intersection(va.riders(r))
        if not who:
            continue
        if plate == va.OWN:
            own += sorted(who)
        else:
            cars.append({'plate': plate, 'label': labels.get(plate, plate)})
    return {'cars': cars, 'own': own}


def _site(v: dict, done: bool, span: str) -> Dict:
    s = {k: v.get(k) for k in _SITE_KEYS}
    s['done'] = done
    if span:
        s['span'] = span
    return s


def _span_text(lead: Optional[dict]) -> str:
    """여러 날 중 하루 가는 방문 — '12/9~12/11'. 하루짜리는 ''."""
    if not lead:
        return ''
    st, en = _span(lead.get('방문 예정일'))
    if not st or not en or en <= st:
        return ''
    return f'{st.month}/{st.day}~{en.month}/{en.day}'


def day_courses(day: date, leads: List[dict], today: date, by_name: Dict[str, str], open_nos: set,
                confirmed: Optional[dict], used_elsewhere: set, unmapped: Optional[set] = None) -> List[Dict]:
    """하루 방문 → 코스 줄들. leads 는 기간 리드(range_leads).
    여러 날 방문(기간)은 확정한 날이 있으면 그날만, 없으면 시작 날에만(사흘 내내 가는 일로 읽히지 않게)."""
    from dashboard.services import vehicle_assign as va
    from dashboard.services import visit_plan as vp
    di = day.isoformat()
    vs = vp.visits(di, leads, done=day <= today)
    if not vs:
        return []
    by_no = {str(l.get('리드 No') or '').strip(): l for l in leads}
    in_plan = set()
    if confirmed:
        for c in vp._courses_of(confirmed):
            in_plan.update(c.get('leads') or [])
    keep = []
    for v in vs:
        lead = by_no.get(v['lead_no'])
        span = _span_text(lead)
        if span and v['lead_no'] not in in_plan:
            st, _ = _span(lead.get('방문 예정일'))
            if v['lead_no'] in used_elsewhere or st != day:
                continue
        keep.append((v, span))
    if not keep:
        return []
    vmap = {v['lead_no']: (v, span) for v, span in keep}
    out: List[Dict] = []
    used = set()

    def add(members, nos, state, label='', memo=''):
        sites = []
        for n in nos:
            if n in used or n not in vmap:
                continue
            used.add(n)
            v, span = vmap[n]
            sites.append(_site(v, n not in open_nos, span))
        if sites:
            out.append({'day': di, 'members': list(members), 'state': state, 'label': label, 'memo': memo,
                        'sites': sites})

    if confirmed:
        for label, c in vp._labeled(confirmed):
            if vp.is_work(c) or not c.get('members'):
                continue          # 사내 업무·사람 없는 코스는 방문 줄이 아님(사람 없는 현장은 아래 '배정 전')
            add(c['members'], c.get('leads') or [], 'confirmed', label, c.get('memo') or '')
    else:
        groups: Dict[tuple, List[str]] = {}
        for g in va.day_schedule(di, [by_no[n] for n in vmap if n in by_no]):
            for it in g['items']:
                n = it.get('lead_no')
                who = [w for w in it.get('who') or [] if w]
                if unmapped is not None:
                    unmapped.update(w for w in who if w not in by_name)
                codes = course_key(by_name[w] for w in who if w in by_name)
                if n in vmap and codes:
                    groups.setdefault(codes, []).append(n)
        for codes, nos in groups.items():
            add(codes, nos, 'sheet')
    add((), [v['lead_no'] for v, _ in keep], 'none')
    return out


def _people(courses: List[Dict], names: Dict[str, str], staff: List[dict]) -> List[Dict]:
    """담당자 목록 — 현장 명단(0건도) + 코스에 나온 사람, 이 기간 코스 수. 배정 전은 맨 끝 '-'."""
    counts: Dict[str, int] = {p['code']: 0 for p in staff if p.get('code')}
    none = 0
    for c in courses:
        if not c['members']:
            none += 1
        for m in c['members']:
            counts[m] = counts.get(m, 0) + 1
    out = [{'code': k, 'name': names.get(k, ''), 'count': n} for k, n in counts.items()]
    if none:
        out.append({'code': '', 'name': '', 'count': none})
    return out


def range_view(start: date, end: date, leads: Optional[List[dict]], my_name: str = '',
               today: Optional[date] = None) -> dict:
    """화면 한 번에 — 방문 코스 + 휴가·쉬는 날·토요 휴무 + 담당자 목록 + 날짜 확인 필요.
    leads=None(리드 시트를 못 읽음)이면 LeadsUnavailable — '방문 0'처럼 보이지 않게 화면이 실패로 알린다."""
    from dashboard.services import gw_schedule as sc
    from dashboard.services import visit_plan as vp
    from dashboard.services.visit_assignment_sync import _load_initial_maps
    if end < start:
        start, end = end, start
    if (end - start).days > MAX_DAYS:
        raise ValueError(f'한 번에 {MAX_DAYS}일까지만 볼 수 있어요.')
    if not leads or any(k not in leads[0] for k in _NEED_COLS):
        if leads:
            logger.error(f'[방문 일정] 리드 시트에 필요한 열이 없음: {[k for k in _NEED_COLS if k not in leads[0]]}')
        raise LeadsUnavailable()
    today = today or date.today()
    notes: List[str] = []
    rc = _redis()
    if rc is not None:
        try:
            rc.ping()
        except Exception as e:
            logger.error(f'[방문 일정] Redis 응답 없음 — 방문 완료는 시트 표시로만 판단: {type(e).__name__}: {e}')
            rc = None
    if rc is None:
        notes.append('방문 완료 기록 일부를 읽지 못해 시트 표시로만 판단했어요. 다녀온 방문이 다녀오기 전처럼 보이거나 '
                     '날짜 확인 필요에 잘못 올라올 수 있어요.')

    ini_to_name, name_to_ini = _load_initial_maps()
    staff = vp._staff()
    by_name = dict(name_to_ini)
    by_name.update({p['name']: p['code'] for p in staff})
    names = dict(ini_to_name)
    names.update({p['code']: p['name'] for p in staff})

    if not by_name:
        notes.append('직원 이니셜 표를 읽지 못해 시트 담당자 방문이 배정 전으로 보일 수 있어요.')

    sub = range_leads(leads, start, end)
    try:
        from dashboard.services.visit_canvas_sync import visit_open
        open_nos = {str(l.get('리드 No') or '').strip() for l in sub if visit_open(l, rc)}
    except Exception as e:
        logger.error(f'[방문 일정] 방문 완료 여부 확인 실패: {type(e).__name__}: {e}', exc_info=True)
        open_nos = {str(l.get('리드 No') or '').strip() for l in sub}
        notes.append('방문 완료 여부를 확인하지 못했어요. 다녀온 방문도 다녀오기 전처럼 보일 수 있어요.')
    bad: List[str] = []
    try:
        confirmed = _confirmed_rows(start, end, bad)
        if bad:
            notes.append(f'{len(bad)}일의 확정 배정 기록을 읽지 못해 그날은 시트 담당자 기준으로 보여 드려요.')
    except Exception as e:
        logger.error(f'[방문 일정] 확정한 배정 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
        confirmed = {}
        notes.append('그룹웨어에서 확정한 배정을 읽지 못해 시트 담당자 기준으로 보여 드려요.')
    # 여러 날 방문이 다른 날 확정 코스에 들어 있으면 그날에만
    used_elsewhere = {n for p in confirmed.values() for c in vp._courses_of(p) for n in (c.get('leads') or [])}

    courses: List[Dict] = []
    failed: List[str] = []
    unmapped: set = set()
    d = start
    while d <= end:
        try:
            courses += day_courses(d, sub, today, by_name, open_nos, confirmed.get(d.isoformat()), used_elsewhere,
                                   unmapped)
        except Exception as e:
            logger.error(f'[방문 일정] {d} 방문 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
            failed.append(d.isoformat())
        d += timedelta(days=1)
    if failed:
        notes.append(f'{len(failed)}일의 방문을 불러오지 못했어요. 그날은 비어 보여도 방문이 있을 수 있어요.')
    if unmapped:
        notes.append(f"영업 담당자 이름을 직원 명단에서 찾지 못해 배정 전으로 보이는 방문이 있어요: {', '.join(sorted(unmapped))}")
    # 차(창에 '어느 차·본인 차') — 그날 차량 배정 기록이 있을 때만
    try:
        car_rows, labels = _car_rows(start, end)
        for c in courses:
            if c['members']:
                car = course_cars(c['members'], car_rows.get(c['day']), labels)
                if car is not None:
                    c['car'] = car
    except Exception as e:
        logger.error(f'[방문 일정] 차량 배정 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
        notes.append('차량 배정을 읽지 못해 코스의 차를 보여 드리지 못했어요.')

    try:
        checks, checks_ok = date_checks(leads, today, rc), True
    except Exception as e:
        logger.error(f'[방문 일정] 날짜 확인 필요 계산 실패: {type(e).__name__}: {e}', exc_info=True)
        checks, checks_ok = [], False

    leave, e1 = sc._safe(sc.leave_items, '휴가', start, end)
    hol, e2 = sc._safe(sc.holidays, '쉬는 날', start, end)
    e2 = e2 or sc.holidays_note(start, end)
    sat, e3 = sc._safe(sc.sat_off, '토요 휴무', start, end)
    me = by_name.get((my_name or '').strip(), '')
    return {
        'start': start.isoformat(), 'end': end.isoformat(), 'today': today.isoformat(),
        'courses': courses, 'failed_days': failed,
        'people': _people(courses, names, staff), 'me': me,
        'checks': checks, 'checks_ok': checks_ok,
        'leave': leave, 'holidays': hol, 'sat_off': sat,
        'notes': notes + [x for x in (e1, e2, e3) if x],
    }
