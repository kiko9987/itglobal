"""공사 → 일정공유 캘린더 자동 반영 (A안, 2026-11-29 설계 docs/designs/schedule-auto-calendar-2026-12.md).

  · 방향은 한쪽 — 시트(프로젝트) → 캘린더. 캘린더를 고쳐도 시트는 안 바뀐다. 예전 calendar_service(양방향)는 쓰지 않는다.
  · 새로 만드는 것은 바로(지우거나 덮는 일이 아니라서). 옮기기·지우기는 **사람이 확인한 것만**(PM 확인 창의 체크) —
    화면 밖(시트 직접·슬랙 수정)에서 바뀐 날짜는 옮기지 않고 '확인할 공사'가 묻는다.
  · 공사와 일정의 연결은 users.db `schedule_links`(시트 열을 늘리지 않음). 우리가 마지막으로 쓴 값과 그때 구글 updated 를
    기억해 사람이 구글에서 고쳤는지(touched) 안다.
  · 켜기 스위치 .env GW_AUTO_CALENDAR=1 — 꺼져 있으면 아무것도 쓰지 않는다(미리보기·연결 조회만).
"""

import base64
import json
import os
import re
import secrets
import threading
import time
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from typing import Dict, List, Optional, Tuple

from dashboard.services.project_state import is_cancelled
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

COMPANY_ADDR = re.compile(r'걸포로\s*134-84')      # 회사 주소 = 우리 물건 중고 판매(설치 없음)
# 작업량(11-30 부장님) — 일정공유 1년치 제목에 0.5 말고도 0.3·0.7·0.2·0.6·0.4·0.8·0.1 을 씀. 값은 '0.1'~'0.9' 또는 'day'(하루).
#   옛 값 'half' 는 '0.5' 로 읽는다. 괄호 안 정수 (2)·(6) 은 인원(아이티(n))이라 작업량이 아님.
_WL_NUM = re.compile(r'^0\.[1-9]$')
# 제목 속 작업량: (0.3) (0.5일) (오전0.5) (오후 0.2) (1일) / 괄호 없는 0.3 · 0.4일 ('0.5~6' 같은 범위는 건드리지 않음)
_WL_PAREN = re.compile(r'\((\s*(?:오전|오후)\s*)?(?:0?\.\d{1,2}\s*일?|\d(?:\.\d)?\s*일)\s*\)')
_HALF_PAREN = re.compile(r'\(\s*(오전|오후)\s*\)')     # 작업량 없이 쓴 '남진열(오후)'
_WL_BARE = re.compile(r'(?<![\d.~(])0\.\d{1,2}(?:\s*일)?(?![\d.~])')
RETRIES = (2, 5, 12)                                 # 구글 일시 실패 재시도 간격(초)
SEARCH_PAD = 14                                      # 손 일정 이어받기 — 시작일 앞뒤 며칠을 볼까

_DDL = [
    '''CREATE TABLE IF NOT EXISTS schedule_links (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT NOT NULL,
        event_id TEXT NOT NULL,
        origin TEXT NOT NULL DEFAULT 'auto',
        workload TEXT NOT NULL DEFAULT '',
        written_start TEXT NOT NULL DEFAULT '',
        written_end TEXT NOT NULL DEFAULT '',
        written_title TEXT NOT NULL DEFAULT '',
        written_updated TEXT NOT NULL DEFAULT '',
        state TEXT NOT NULL DEFAULT 'live',
        reason TEXT NOT NULL DEFAULT '',
        snapshot TEXT NOT NULL DEFAULT '',
        subject TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE INDEX IF NOT EXISTS ix_schedule_links_code ON schedule_links (code)',
    'CREATE UNIQUE INDEX IF NOT EXISTS ux_schedule_links_event ON schedule_links (event_id)',
    '''CREATE TABLE IF NOT EXISTS schedule_link_failures (
        code TEXT PRIMARY KEY,
        what TEXT NOT NULL DEFAULT '',
        detail TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT ''
    )''',
    # 저장 뒤 캘린더 처리가 도는 중 — 서버 재시작 등으로 끊기면 남아 '확인할 공사'가 묻는다(11-30 점검)
    '''CREATE TABLE IF NOT EXISTS schedule_link_pending (
        code TEXT PRIMARY KEY,
        at TEXT NOT NULL DEFAULT ''
    )''',
    # 공정 분리 공사의 공정(11-30 부장님 — 인테리어 연계 아파트: 선배관 먼저, 기계는 인테리어 진행 뒤).
    #   stages = [{k, stage, date('' = 날짜 미정), event_id('' = 아직 일정 없음)}]. 시트 열은 늘리지 않음
    '''CREATE TABLE IF NOT EXISTS project_stages (
        code TEXT PRIMARY KEY,
        stages TEXT NOT NULL DEFAULT '[]',
        actor TEXT NOT NULL DEFAULT '',
        updated_at TEXT NOT NULL DEFAULT ''
    )''',
]
STAGE_NAMES = ('선배관', '제품 설치', '마무리', '철거·이전', '타공', '덕트', 'A/S·점검', '세척')   # 등록 창 고르기 목록 = 일정 만들기 창 공정 버튼(gw-schedule.js STAGES), 직접 적기도 됨
STAGE_MAX = 8
_DAY = re.compile(r'^\d{4}-\d{2}-\d{2}$')
PENDING_STALE_MIN = 10                               # 이만큼 지나도 끝나지 않은 저장 뒤 처리 = 끊김
_table_ready = False
_announced = False
_code_locks: Dict[str, threading.Lock] = {}
_locks_lock = threading.Lock()


def enabled() -> bool:
    global _announced
    from dashboard.services import gw_schedule
    on = os.getenv('GW_AUTO_CALENDAR', '').strip() == '1'
    ok = on and gw_schedule.enabled()
    if not _announced:
        # 서버가 뜬 뒤 처음 볼 때 한 번 — 꺼져 있어도 조용하지 않게(11-30 점검)
        _announced = True
        if on and not ok:
            logger.warning('[자동 일정] GW_AUTO_CALENDAR=1 인데 일정공유 캘린더(GW_SHARED_CALENDAR_ID)가 비어 있어 꺼져 있어요')
        else:
            logger.info(f"[자동 일정] {'켜짐' if ok else '꺼짐'}")
    return ok


def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


@contextmanager
def _conn():
    global _table_ready
    with _db()._get_connection() as conn:
        if not _table_ready:
            for ddl in _DDL:
                conn.execute(ddl)
            conn.commit()
            _table_ready = True
        yield conn
        conn.commit()


def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _lock_for(code: str) -> threading.Lock:
    with _locks_lock:
        return _code_locks.setdefault(code, threading.Lock())


def _s(v) -> str:
    return '' if v is None else str(v).strip()


# ── 제목 ────────────────────────────────────────────────────────────
_OUR = {'김종연': '종연', '김태현': '태현', '남상흔': '상흔', '박정일': '정일', '김준연': '준연', '김학현': '학현'}
_METRO = ('서울',)


def crew_title(crew: str) -> str:
    """시트 '시공자' → 제목 시공팀. 우리 시공팀은 '아이티(인원) 이름,이름'(성 뺌), 외주는 팀장 이름, 비면 ''."""
    c = _s(crew)
    if c in ('', '-', '미정'):
        return ''
    parts = [p.strip() for p in re.split(r'[,/+·]', c) if p.strip() and not re.fullmatch(r'[A-Za-z]{2,3}', p.strip())]   # 'YM+MW' 같은 이니셜은 뺌
    ours = [_OUR[p] for p in parts if p in _OUR]
    outs = [p for p in parts if p not in _OUR and p != '아이티']
    team = ''
    if ours:
        team = f'아이티({len(ours)}) ' + ','.join(ours)
    elif '아이티' in parts:
        team = '아이티'
    return ' '.join([x for x in [' '.join(outs), team] if x])


def region(addr: str) -> str:
    """주소 → 짧은 지역. 서울은 구(강남), 경기·인천 등은 시(용인·인천). '서울' 이 빠진 '강남구 …' 도 구로."""
    toks = _s(addr).split()
    if not toks:
        return ''
    if toks[0] in _METRO and len(toks) > 1:
        toks = toks[1:]
    t = toks[0]
    if t.endswith('구') and len(t) >= 2:
        return t[:-1] if len(t) > 2 else t
    if t.endswith(('시', '군')) and len(t) > 2:
        return t[:-1]
    return t


def work_text(what: str) -> str:
    """공사 내용 → 제목용으로 짧게. '냉난방기·공사 건' 같은 말을 줄인다."""
    t = _s(what)
    t = re.sub(r'냉난방기\s*', '', t)
    t = re.sub(r'\s*(설치\s*)?공사\s*건\s*$', ' 설치', t)
    t = re.sub(r'\s*공사\s*$', '', t)
    t = re.sub(r'\s+', ' ', t).strip()
    return t[:40]


def wl_norm(v) -> Optional[str]:
    """작업량 값 정리 — '0.1'~'0.9'·'day'·''(없음). 옛 'half'='0.5'. 못 쓰는 값은 None."""
    v = _s(v)
    if v == 'half':
        return '0.5'
    if v in ('', 'day') or _WL_NUM.match(v):
        return v
    return None


def _wl_num(v: str) -> str:
    return '1일' if v == 'day' else v


def wl_label(v) -> str:
    """제목에 붙는 모양 — '0.3' → '(0.3)', 'day' → '(1일)'."""
    v = wl_norm(v) or ''
    return f'({_wl_num(v)})' if v else ''


def parse_workload(title: str) -> str:
    """제목에서 작업량 읽기(일정 화면 버튼 표시용) — '0.3'·'day'·''. 0.05 처럼 버튼에 없는 값은 ''."""
    t = title or ''
    m = _WL_PAREN.search(t) or _WL_BARE.search(t)
    if not m:
        return ''
    num = re.sub(r'[^\d.]', '', m.group(0).replace('오전', '').replace('오후', ''))
    if not num:
        return ''
    if num.startswith('.'):
        num = '0' + num
    if '일' in m.group(0) and not num.startswith('0'):
        return 'day' if num == '1' else ''
    return num if _WL_NUM.match(num) else ''


def build_title(initial: str, crew: str, workload: str, addr: str, what: str) -> str:
    """자동 일정 제목 — '이니셜 시공팀 지역 공사 내용', 작업량은 직원들 손 일정처럼 시공팀에 붙여 씀
    ('노성현(0.3)', '아이티(2)(0.5) 태현,준연' — 11-30 부장님, 예전엔 '노성현 (0.3)'으로 띄웠음). 시공팀이 없으면 끝에."""
    bits = [initial, crew_title(crew), region(addr), work_text(what)]
    base = re.sub(r'\s+', ' ', ' '.join(b for b in bits if b)).strip()
    return (with_workload(base, workload) if wl_norm(workload) else base)[:200]


def stage_title(initial: str, rec: dict, stage: str, workload: str = '') -> str:
    """공정 분리 공사의 공정 일정 제목 — 일정 만들기 창과 같은 '이니셜 시공팀 지역 공정 할 일' 순서
    ('YG 아이티 성북 선배관 삼성 5마력1대'). 공사 내용 끝의 '설치'는 공정이 대신하고, 내용에 이미 공정 낱말이 있으면 두 번 안 씀
    (11-30 부장님 '원래 제목 기준 따라가야지 끝에 붙이면 안돼')."""
    stage = _s(stage)
    what = re.sub(r'\s*설치$', '', work_text(_s(rec.get('공사 내용'))))
    bits = [initial, crew_title(_s(rec.get('시공자'))), region(_s(rec.get('현장 주소'))),
            '' if stage and stage in what else stage, what]
    base = re.sub(r'\s+', ' ', ' '.join(b for b in bits if b)).strip()
    return (with_workload(base, workload) if wl_norm(workload) else base)[:200]


def with_workload(title: str, workload: str) -> str:
    """제목의 작업량만 바꾼다 — 사람이 제목을 고쳤어도 숫자 자리만. (오전0.5) 의 '오전' 같은 말은 남긴다.
    괄호 없이 쓴 0.3 은 그 숫자만 바꾼다. 작업량이 없던 제목이면 끝에 붙인다."""
    v = wl_norm(workload) or ''
    t = title or ''
    m = _WL_PAREN.search(t)
    il = lambda mm: '일' if v != 'day' and '일' in mm.group(0) and '.' in mm.group(0) else ''   # '0.5일' 로 쓰던 제목은 '일'을 남김((1일)→(0.5))
    half_p = _HALF_PAREN.search(t) if v and v != 'day' else None
    if m:
        # 작업량을 없애도 '(오전0.5)'의 오전·오후는 '(오전)'으로 남김(12-04 부장님 오전·오후 고르기)
        half = (m.group(1) or '').strip()
        rep = f'({half}{_wl_num(v)}{il(m)})' if v else (f'({half})' if half else '')
        out = t[:m.start()] + rep + t[m.end():]
    else:
        m = _WL_BARE.search(t)
        if m:
            out = t[:m.start()] + (_wl_num(v) + il(m) if v else '') + t[m.end():]
        elif half_p:
            # '남진열(오후)'에 0.5 → '남진열(오후0.5)' — '(오후)(0.5)'로 두 번 안 붙임
            out = t[:half_p.start()] + f'({half_p.group(1)}{_wl_num(v)})' + t[half_p.end():]
        else:
            c = _crew_re().search(t) if v else None
            # 작업량이 없던 제목 — 직원들이 쓰는 모양대로 시공팀 바로 뒤('노성현(0.5)', '아이티(2)(태현+상흔)(1일)'),
            #   시공팀이 없는 제목(메모 등)만 끝에(11-30 부장님 '원래 끝에 안 붙지 않았어?')
            out = (t[:c.end()] + wl_label(v) + t[c.end():]) if c else (f'{t} {wl_label(v)}' if v else t)
    return re.sub(r'\s+', ' ', out).strip()


# ── 오전·오후(12-04 부장님, 12-05 일정 창에서도) — 화면 gw-schedule.js halfOf·dropHalf·withHalf 와 같은 규칙 ──
#   직원들이 쓰던 모양 그대로: 작업량이 있으면 '(오전0.5)', 없으면 시공팀 뒤 '(오전)'. 옛 제목 '남진열(오후)'·'(오전0.5)'·
#   'SH 오전 아이티'·'오후(0.5)' 중 하나를 읽고 그 자리만 바꿈. '(오후2시~)'·'아이티(오후2)'(인원)·'(오전일찍)'·
#   '오후 2시 방문'처럼 뒤에 다른 말·숫자가 붙은 건 오전·오후 표시로 안 봄
HALVES = ('오전', '오후')
_HALF_TOKEN = re.compile(r'(^|[\s(:,])(오전|오후)(?=$|[):,(]|0?\.\d|\s(?!\d))')


def half_of(title: str) -> str:
    """제목에 적힌 오전·오후 — '오전'·'오후'·''."""
    t = title or ''
    m = _WL_PAREN.search(t)
    if m and m.group(1):
        return m.group(1).strip()
    m = _HALF_TOKEN.search(t)
    return m.group(2) if m else ''


def _drop_half(t: str) -> str:
    m = _WL_PAREN.search(t)
    if m and m.group(1):
        return t[:m.start()] + '(' + re.sub(r'^\s*(?:오전|오후)\s*', '', m.group(0)[1:]) + t[m.end():]
    p = re.search(r'\(\s*(?:오전|오후)\s*\)', t)
    if p:
        return t[:p.start()] + ' ' + t[p.end():]
    m = _HALF_TOKEN.search(t)
    if m:
        return t[:m.start() + len(m.group(1))] + t[m.end():]
    return t


def with_half(title: str, half: str) -> str:
    """제목의 오전·오후 자리만 바꾼다('' = 빼기). 여러 팀장님 일정('남진열(오후0.5), 이경택(오후0.5)')은 모든 자리를 같이."""
    s = title or ''
    for _ in range(8):
        if not half_of(s):
            break
        prev, s = s, _drop_half(s)
        if s == prev:
            break
    if half:
        if _WL_PAREN.search(s):
            s = _WL_PAREN.sub(lambda w: '(' + half + w.group(0)[1:].lstrip(), s)
        else:
            c = _crew_re().search(s)
            s = (s[:c.end()] + f'({half})' + s[c.end():]) if c else f'{s} ({half})'
    s = re.sub(r'\(\s+', '(', s)
    s = re.sub(r'\s+\)', ')', s)
    s = s.replace('()', '')
    return re.sub(r'\s+', ' ', s).strip()


def swap_crew(title: str, old_crew: str, new_crew: str) -> Optional[str]:
    """제목의 시공팀 자리만 시트 '시공자' 변경대로 바꾼다(12-02 부장님 G4344-JW '아이티 → 노성현이 캘린더엔 안 바뀜').
    작업량 '(0.5)'·지역·공사 내용은 그대로. 바꿀 자리를 못 찾으면 None(그대로 두고 '확인할 공사'가 묻는다)."""
    t = title or ''
    o, n = crew_title(old_crew), crew_title(new_crew)
    if o == n:
        return t
    tidy = lambda x: re.sub(r'\s+', ' ', x).strip()
    if o and not n:                                      # 시공자를 비움 — 붙어 있던 작업량은 떼었다가 끝에 다시
        wl = parse_workload(t)
        base = with_workload(t, '') if wl else t
        if o not in base:
            return None
        out = tidy(base.replace(o, '', 1))
        if re.search(r'(^|\s)\(', out):                   # 괄호만 남는 모양('YG (0.05) …')이면 손대지 않음
            return None
        return tidy(with_workload(out, wl)) if wl else out
    if o and o in t:                                     # '아이티(0.5) …'·'노성현 …' — 붙은 작업량 괄호는 남음
        return tidy(t.replace(o, n, 1))
    if o:
        # 우리 팀 '아이티(2) 태현,준연' 사이에 작업량이 낀 제목('아이티(2)(0.5) 태현,준연') — 작업량을 떼고 바꾼 뒤 다시 붙임
        wl = parse_workload(t)
        base = with_workload(t, '') if wl else ''
        if wl and o in base:
            return tidy(with_workload(base.replace(o, n, 1), wl))
        return None
    m = re.match(r'^([A-Za-z]{2,3})\s+', t)              # 시공팀이 비어 있던 제목 — 이니셜 바로 뒤에 넣음
    return tidy(f'{m.group(1)} {n} {t[m.end():]}') if m else None


def _crew_re():
    """제목 속 시공팀 자리 — '아이티'·협력 팀장 이름(+숫자) 뒤 바로 붙은 괄호들까지('아이티1(종연)', '아이티(2)(태현+상흔)')."""
    from dashboard.services.project_checks import OUTSIDE_CREW
    names = sorted(['아이티'] + list(OUTSIDE_CREW), key=len, reverse=True)
    return re.compile('(?:' + '|'.join(map(re.escape, names)) + r')\d*(?=[\s(:+,/]|$)(?:\([^()]*\))*')


def span_of(rec: dict) -> Optional[Tuple[str, str]]:
    """공사 기간 → 일정 기간. 시작만 있으면 그날 하루, 종료가 뒤면 시작~종료 한 막대."""
    st = _s(rec.get('공사 시작'))[:10]
    if not re.match(r'^\d{4}-\d{2}-\d{2}$', st):
        return None
    en = _s(rec.get('공사 종료'))[:10]
    if not re.match(r'^\d{4}-\d{2}-\d{2}$', en) or en < st:
        en = st
    return st, en


def skip_reason(rec: dict) -> str:
    """만들지 않을 공사면 그 이유('' = 만들어도 됨)."""
    if is_cancelled(rec):            # '공사 취소' 표시만 — '카드 취소 후 재결제' 같은 메모로 일정이 빠지지 않게(11-30 점검)
        return '취소 공사'
    if COMPANY_ADDR.search(_s(rec.get('현장 주소'))):
        return '회사 주소(중고 판매)'
    if not span_of(rec):
        return '날짜 없음'
    return ''


def owner_email(initial: str) -> str:
    """담당 이니셜 → 회사 구글 계정(인사카드 회사 메일 → 로그인 메일). 못 찾으면 ''."""
    from dashboard.services import gw_schedule, hr
    name = gw_schedule.owner_names().get(initial, '')
    if not name:
        return ''
    try:
        for p in hr.list_people():
            if _s(p.get('name')) == name:
                for k in ('work_email', 'login_email'):
                    e = _s(p.get(k)).lower()
                    if e and gw_schedule._ours(e):
                        return e
    except Exception as e:
        logger.warning(f'[자동 일정] 담당 메일 찾기 실패({initial}): {type(e).__name__}: {e}')
    return ''


# ── 공정 분리 공사의 공정 ─────────────────────────────────────────
def clean_stages(raw) -> List[dict]:
    """등록 창 공정 줄 → [{k, stage, date, event_id}]. 날짜 미정은 date ''. 못 쓰는 값이면 ValueError."""
    if not isinstance(raw, list):
        raise ValueError('공정 줄을 다시 확인해 주세요.')
    out = []
    for s in raw[:STAGE_MAX]:
        if not isinstance(s, dict):
            raise ValueError('공정 줄을 다시 확인해 주세요.')
        name = re.sub(r'\s+', ' ', _s(s.get('stage')))[:20]
        day = _s(s.get('date'))[:10]
        if not name:
            raise ValueError('공정 이름을 골라 주세요.')
        if day:
            if not _DAY.match(day):
                raise ValueError(f'{name} 날짜를 다시 골라 주세요.')
            date.fromisoformat(day)
        out.append({'k': secrets.token_hex(4), 'stage': name, 'date': day, 'event_id': ''})
    return out


class StageRecordError(RuntimeError):
    """구글에는 일정을 만들었는데 우리 기록(공정 표)을 못 적음 — 다시 누르면 일정이 두 개가 되니 따로 알린다."""


def stages_of(code: str) -> Optional[List[dict]]:
    """이 공사의 공정 — 공정 분리 공사가 아니면 None(공정을 다 뺀 공정 분리 공사는 []).
    기록이 깨졌으면 올린다(빈 것으로 보면 공사 기간 한 막대가 생김)."""
    with _conn() as conn:
        r = conn.execute('SELECT stages FROM project_stages WHERE code=?', (code,)).fetchone()
    if not r:
        return None
    try:
        v = json.loads(r[0] or '[]')
    except ValueError:
        logger.error(f'[자동 일정] {code} 공정 기록을 읽지 못했어요: {str(r[0])[:120]}', extra={'force_alert': True})
        raise RuntimeError(f'{code} 공정 기록이 깨졌어요')
    return [s for s in v if isinstance(s, dict)]


def all_stages() -> Dict[str, List[dict]]:
    """공정 분리 전부 — 깨진 기록은 [](공정 분리 공사로는 보되 공정은 모름)."""
    with _conn() as conn:
        rows = conn.execute('SELECT code, stages FROM project_stages').fetchall()
    out = {}
    for code, raw in rows:
        try:
            out[code] = [s for s in json.loads(raw or '[]') if isinstance(s, dict)]
        except ValueError:
            logger.error(f'[자동 일정] {code} 공정 기록을 읽지 못했어요')
            out[code] = []
    return out


def put_stages(code: str, stages: List[dict], actor: str = '') -> None:
    """공정 표 바꿔 쓰기 — 공정을 다 빼도 줄은 남긴다(공정 분리 표시가 사라지면 한 막대가 생김)."""
    with _conn() as conn:
        conn.execute('INSERT INTO project_stages (code, stages, actor, updated_at) VALUES (?, ?, ?, ?) '
                     'ON CONFLICT(code) DO UPDATE SET stages=excluded.stages, actor=excluded.actor, updated_at=excluded.updated_at',
                     (code, json.dumps(stages, ensure_ascii=False), actor, _now()))


def save_stages(code: str, raw, actor: str = '') -> List[dict]:
    """등록 때(요청 안에서, 코드를 정한 바로 뒤) — 공정을 적어 둔다(자동 일정 켜짐과 상관없이).
    이미 적혀 있으면 그대로 둔다(같은 등록이 다시 돌아도 공정 열쇠·만든 일정이 덮이지 않게)."""
    st = clean_stages(raw)
    if not st:
        return st
    with _conn() as conn:
        cur = conn.execute('INSERT INTO project_stages (code, stages, actor, updated_at) VALUES (?, ?, ?, ?) '
                           'ON CONFLICT(code) DO NOTHING', (code, json.dumps(st, ensure_ascii=False), actor, _now()))
        fresh = cur.rowcount == 1
    if fresh:
        logger.info(f"[자동 일정] {code} 공정 분리 — " + ', '.join(f"{s['stage']} {s['date'] or '미정'}" for s in st))
    else:
        logger.info(f'[자동 일정] {code} 공정이 이미 적혀 있어 그대로 둠')
    return st


def _stage_event_ids(code: str) -> set:
    return {s.get('event_id') for s in (stages_of(code) or []) if s.get('event_id')}


def _live(code: str, event_id: str) -> bool:
    if not event_id:
        return False
    ln = link_by_event(event_id)
    return bool(ln and ln['code'] == code and ln['state'] == 'live')


def missing_stages(code: str, plan: Optional[List[dict]]) -> List[dict]:
    """날짜를 정했는데 이어진 일정이 없는 공정(넣다 실패·구글에서 지움·자동 반영이 꺼져 있을 때 날짜를 넣음)."""
    return [s for s in (plan or []) if s.get('date') and not _live(code, s.get('event_id', ''))]


def _restage(code: str, old_id: str, new_id: str, actor: str = '') -> None:
    """공정 일정의 구글 id 가 바뀜(되돌리기로 다시 만듦) — 공정 표도 새 id 로. 부른 쪽이 공사 잠금을 잡고 있어야 함."""
    plan = stages_of(code)
    if not plan:
        return
    hit = False
    for s in plan:
        if s.get('event_id') == old_id:
            s['event_id'] = new_id
            hit = True
    if hit:
        put_stages(code, plan, actor)


def _subject_for(code: str) -> str:
    """새 일정을 만들 담당 구글 계정 — 못 찾으면 일정공유 계정(알림 남김)."""
    initial = code.split('-')[-1] if '-' in code else ''
    subject = owner_email(initial)
    if not subject:
        from dashboard.services import gw_schedule as sc
        subject = sc.calendar_id()
        logger.warning(f'[자동 일정] {code} 담당({initial}) 구글 계정을 못 찾아 일정공유 계정으로 만듦')
    return subject


def _create_stages(code: str, rec: dict, plan: List[dict], actor: str, factory=None) -> dict:
    """날짜를 정했는데 일정이 없는 공정마다 하루짜리 일정. 하나가 실패해도 나머지는 만들고, 실패는 남겨
    '확인할 공사'의 [다시 넣기]가 빠진 공정만 다시 만든다. 반환 did = created·partial(일부 실패)·failed·skip.
    호출하는 쪽이 공사 잠금을 잡고 있어야 함."""
    todo = missing_stages(code, plan)
    if not todo:
        return {'did': 'skip', 'why': '날짜를 정한 공정 없음'}
    subject = _subject_for(code)
    made, bad = [], []
    for s in todo:
        s['event_id'] = ''
        try:
            ev = _stage_event(code, rec, s, subject, actor, factory)
            put_stages(code, plan, actor)     # 만들 때마다 적음 — 중간에 끊겨도 만든 공정은 다시 안 만듦
        except Exception as e:
            bad.append(f"{s['stage']}: {type(e).__name__}: {str(e)[:120]}")
            continue
        made.append(ev['id'])
    if bad:
        _fail(code, 'create', ' / '.join(bad)[:600])
        logger.error(f'[자동 일정] {code} 공정 일정 {len(bad)}개 만들기 실패: ' + ' / '.join(bad)[:300], extra={'force_alert': True})
        return {'did': 'partial' if made else 'failed', 'events': made, 'failed': len(bad)}
    _clear_fail(code)
    return {'did': 'created', 'events': made}


def _stage_event(code: str, rec: dict, s: dict, subject: str, actor: str, factory=None) -> dict:
    """공정 하나 → 그날 하루 자동 일정 + 연결. 연결을 적은 뒤에 s['event_id'] 를 채운다(공정 표에 적는 건 부른 쪽).
    구글에는 들어갔는데 연결을 못 적으면 알림(그 일정은 공사와 이어지지 않아 취소 때 안 지워짐)."""
    initial = code.split('-')[-1] if '-' in code else ''
    title = stage_title(initial, rec, s['stage'])
    ev = _insert(subject, title, s['date'], s['date'], code, factory, rec=rec)
    try:
        _save_link(code, ev, 'auto', '', subject)
    except Exception as e:
        logger.error(f"[자동 일정] {code} 공정 일정은 만들었는데 연결을 못 적음({ev.get('id')} {title} {s['date']}): "
                     f'{type(e).__name__}: {e}', extra={'force_alert': True})
        raise
    s['event_id'] = ev['id']
    _audit(actor, 'GW_AUTO_CALENDAR_CREATE', code, None, ev)
    logger.info(f"[자동 일정] {code} 공정 일정 만듦: {title} {s['date']}")
    return ev


def set_stage_date(code: str, key: str, day: str, rec: dict, actor: str, factory=None) -> dict:
    """공사 일정 칸에서 날짜 미정(또는 일정이 없는) 공정에 날짜를 넣음 → 그날 하루 일정을 만든다.
    이미 일정이 있는 공정은 달력에서 고친다. 구글에 못 넣으면 날짜도 적지 않고 올린다."""
    day = _s(day)[:10]
    if not _DAY.match(day):
        raise ValueError('날짜를 골라 주세요.')
    date.fromisoformat(day)
    if is_cancelled(rec):
        raise ValueError('취소된 공사라 일정을 만들지 않아요.')
    with _lock_for(code):
        plan = stages_of(code)
        s = next((x for x in (plan or []) if x.get('k') == key), None)
        if not s:
            raise LookupError('이 공정을 찾지 못했어요. 화면을 새로 고쳐 주세요.')
        if _live(code, s.get('event_id', '')):
            raise ValueError('이미 일정이 있는 공정이에요. 달력에서 날짜를 고쳐 주세요.')
        if not enabled():
            s.update(date=day, event_id='')
            put_stages(code, plan, actor)
            return {'did': 'off'}
        s2 = dict(s, date=day, event_id='')
        ev = _stage_event(code, rec, s2, _subject_for(code), actor, factory)
        s.update(date=day, event_id=ev['id'])
        try:
            put_stages(code, plan, actor)
        except Exception as e:
            logger.error(f'[자동 일정] {code} 공정 일정은 만들었는데 공정 표를 못 적음({ev.get("id")}): {type(e).__name__}: {e}',
                         extra={'force_alert': True})
            raise StageRecordError('일정은 만들었는데 공정 기록을 못 했어요. 다시 누르지 말고 달력에서 확인해 주세요.')
        return {'did': 'created', 'event': ev}


def drop_stage(code: str, key: str, actor: str) -> None:
    """일정이 없는 공정을 뺌(하지 않기로 한 공정). 일정이 있는 공정은 달력에서 지운다."""
    with _lock_for(code):
        plan = stages_of(code)
        s = next((x for x in (plan or []) if x.get('k') == key), None)
        if not s:
            raise LookupError('이 공정을 찾지 못했어요. 화면을 새로 고쳐 주세요.')
        if _live(code, s.get('event_id', '')):
            raise ValueError('일정이 있는 공정이에요. 달력에서 일정을 지워 주세요.')
        put_stages(code, [x for x in plan if x is not s], actor)
        _audit(actor, 'GW_PROJECT_STAGE_DROP', code, {'stage': s.get('stage'), 'date': s.get('date')}, None)


# ── 연결 표 ─────────────────────────────────────────────────────────
def links(code: str, states=('live',)) -> List[dict]:
    with _conn() as conn:
        rows = conn.execute(
            f"SELECT * FROM schedule_links WHERE code=? AND state IN ({','.join('?' * len(states))}) ORDER BY id",
            (code, *states)).fetchall()
    return [dict(r) for r in rows]


def link_by_event(event_id: str) -> Optional[dict]:
    with _conn() as conn:
        r = conn.execute('SELECT * FROM schedule_links WHERE event_id=?', (event_id,)).fetchone()
    return dict(r) if r else None


def _save_link(code: str, ev: dict, origin: str, workload: str, subject: str) -> None:
    with _conn() as conn:
        conn.execute('''INSERT INTO schedule_links (code, event_id, origin, workload, written_start, written_end, written_title,
                        written_updated, state, subject, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?, 'live', ?, ?, ?)
                        ON CONFLICT(event_id) DO UPDATE SET code=excluded.code, state='live', updated_at=excluded.updated_at''',
                     (code, ev['id'], origin, workload, ev.get('start', ''), ev.get('end', ''), ev.get('title', ''),
                      ev.get('updated', ''), subject, _now(), _now()))


def _update_link(event_id: str, **kw) -> None:
    if not kw:
        return
    kw['updated_at'] = _now()
    cols = ', '.join(f'{k}=?' for k in kw)
    with _conn() as conn:
        conn.execute(f'UPDATE schedule_links SET {cols} WHERE event_id=?', (*kw.values(), event_id))


def rekey(old: str, new: str) -> None:
    """공사 코드가 바뀌면(담당자·사업자 변경) 연결도 새 코드로 — project_rekey 와 같은 자리에서 부른다.
    실패 기록·처리 중 표시도 같이 옮긴다(옛 코드에 남으면 '확인할 공사'에서 사라짐, 11-30 점검)."""
    if old and new and old != new:
        with _conn() as conn:
            conn.execute('UPDATE schedule_links SET code=?, updated_at=? WHERE code=?', (new, _now(), old))
            conn.execute('UPDATE OR REPLACE schedule_link_failures SET code=? WHERE code=?', (new, old))
            conn.execute('UPDATE OR REPLACE schedule_link_pending SET code=? WHERE code=?', (new, old))
            conn.execute('UPDATE OR REPLACE project_stages SET code=? WHERE code=?', (new, old))


def _fail(code: str, what: str, detail: str) -> None:
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO schedule_link_failures (code, what, detail, at) VALUES (?,?,?,?)',
                     (code, what, detail[:1500], _now()))


def _clear_fail(code: str) -> None:
    """실패 기록을 지운다 — 일정이 제대로 이어졌다는 뜻이라 '처리 중' 표시도 같이 지운다."""
    with _conn() as conn:
        conn.execute('DELETE FROM schedule_link_failures WHERE code=?', (code,))
        conn.execute('DELETE FROM schedule_link_pending WHERE code=?', (code,))


def _set_pending(code: str) -> None:
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO schedule_link_pending (code, at) VALUES (?,?)', (code, _now()))


def _clear_pending(code: str) -> None:
    with _conn() as conn:
        conn.execute('DELETE FROM schedule_link_pending WHERE code=?', (code,))


def failures() -> List[dict]:
    with _conn() as conn:
        return [dict(r) for r in conn.execute('SELECT * FROM schedule_link_failures ORDER BY at').fetchall()]


# ── 구글 ────────────────────────────────────────────────────────────
def _factory():
    from dashboard.services import gw_schedule
    return gw_schedule._service


def _status(e) -> Optional[int]:
    return getattr(getattr(e, 'resp', None), 'status', None)


def _retry(fn, what: str):
    """일시 실패는 몇 번 더 — 권한·없는 일정(403·404)은 바로 올린다."""
    last = None
    for i, wait in enumerate((0,) + RETRIES):
        if wait:
            time.sleep(wait)
        try:
            return fn()
        except Exception as e:
            last = e
            status = getattr(getattr(e, 'resp', None), 'status', None)
            if status in (400, 403, 404, 410):
                break
            logger.warning(f'[자동 일정] {what} 실패 {i + 1}번째: {type(e).__name__}: {str(e)[:160]}')
    raise last


def _get(event_id: str, factory=None) -> Optional[dict]:
    """일정공유 캘린더에서 지금 모습(normalize). 없으면 None."""
    from dashboard.services import gw_schedule as sc
    factory = factory or _factory()
    names = sc.owner_names()
    try:
        raw = _retry(lambda: factory('').events().get(calendarId=sc.calendar_id(), eventId=event_id).execute(), '일정 읽기')
    except Exception as e:
        if getattr(getattr(e, 'resp', None), 'status', None) in (404, 410):
            # 방금 만든 일정은 일정공유에 30초~1분 늦게 들어온다 — None('지워짐')으로 보면 부르는 곳이 연결을 '지워짐'으로
            #   바꾸고 다음에 일정을 하나 더 만듦(12-02 점검: 화면에 바로 보이게 한 뒤 작업량을 곧바로 바꾸는 길)
            if sc.still_at_owner(event_id, factory):
                raise LookupError('방금 만든 일정이라 아직 일정공유에 들어오는 중이에요. 1분쯤 뒤 다시 해 주세요.') from e
            return None
        raise
    if (raw or {}).get('status') == 'cancelled':
        return None
    ev = sc.normalize(raw, set(names) | {'YG'}, names)
    if ev is not None:
        ev['_raw'] = raw
    return ev


def _all_day(start: str, end: str) -> Tuple[dict, dict]:
    e = date.fromisoformat(end) + timedelta(days=1)          # 구글 종일 일정 끝 = 다음 날
    return {'date': start}, {'date': e.isoformat()}


def event_memo(rec: dict) -> str:
    """설명 칸 네 줄 — 프로젝트 코드·공사 내용·고객명·연락처(옛 캘린더 연동 설계). 일정 만들기 창의 서브 일정 메모도 같게(11-30 부장님)."""
    v = lambda k: '' if _s(rec.get(k)) in ('', '-') else _s(rec.get(k))
    return '\n'.join([f"프로젝트 코드: {_s(rec.get('프로젝트 코드'))}",
                      f"공사 내용: {v('공사 내용') or '-'}",
                      f"고객명: {v('발주처 담당자') or '-'}",
                      f"연락처: {v('발주처 연락처') or '-'}"])


AUTO_FOOT = '그룹웨어 공사 등록으로 자동으로 만든 일정이에요.'
_MEMO_KEYS = ('프로젝트 코드:', '공사 내용:', '고객명:', '연락처:')


def strip_memo(desc: str) -> str:
    """구글 설명에서 공사 정보 네 줄·자동 일정 끝 줄을 뺀 것 = 직원이 적은 메모(그룹웨어 화면은 이것만 보임, 11-30 부장님)."""
    keep = [l for l in str(desc or '').split('\n') if not l.strip().startswith(_MEMO_KEYS) and l.strip() != AUTO_FOOT]
    return '\n'.join(keep).strip()


def with_memo(desc: str, rec: dict, auto: bool = False) -> str:
    """직원 메모 + 공사 정보 네 줄(구글 캘린더 앱에서 고객명·연락처가 보이게). 이미 붙어 있던 네 줄은 새로 바꿔 붙인다."""
    base = strip_memo(desc)
    block = event_memo(rec) + (f'\n\n{AUTO_FOOT}' if auto else '')
    return (f'{base}\n\n{block}' if base else block)[:2000]


def event_details(rec: dict) -> Tuple[str, str]:
    """장소·설명 칸 — 옛 캘린더 연동(2025-10 매니저 요청)과 같은 내용(11-30 부장님).
    장소 = 현장 주소(구글 앱에서 누르면 지도), 설명 = 프로젝트 코드·공사 내용·고객명·연락처.
    사업자·담당자는 코드(R/G·이니셜)로 알 수 있어 뺀다(옛 설계와 같음)."""
    v = lambda k: '' if _s(rec.get(k)) in ('', '-') else _s(rec.get(k))
    return v('현장 주소')[:300], with_memo('', rec, auto=True)


def new_event_id() -> str:
    """구글 일정 id 를 미리 정한다 — base32hex(0-9a-v) 26자. 만들기 답을 못 받아 다시 보내도 같은 id 라 두 개가 안 생김."""
    return base64.b32hexencode(secrets.token_bytes(16)).decode().rstrip('=').lower()


def _insert(subject: str, title: str, start: str, end: str, code: str, factory=None, rec: Optional[dict] = None) -> dict:
    from dashboard.services import gw_schedule as sc
    factory = factory or _factory()
    s, e = _all_day(start, end)
    eid = new_event_id()
    body = {'id': eid, 'summary': title, 'start': s, 'end': e,
            'description': f'{code} · 공사 등록으로 자동으로 만든 일정이에요(그룹웨어).',
            'attendees': [{'email': g} for g in sc.guests() if g.lower() != subject.lower()]}
    if rec:
        place, desc = event_details(rec)
        body['description'] = desc
        if place:
            body['location'] = place

    def go():
        try:
            return factory(subject).events().insert(calendarId='primary', body=body, sendUpdates=sc.SEND_UPDATES).execute()
        except Exception as ex:
            # 409 = 이 id 가 이미 있음 — 앞선 시도는 들어갔는데 답만 못 받은 것. 그 일정을 읽어 그대로 쓴다
            #   (11-30 점검: id 없이 다시 보내 일정이 두 개 생기던 것)
            if _status(ex) == 409:
                logger.info(f'[자동 일정] {code} 만들기 다시 보냄 — 이미 들어가 있어 그 일정을 씀({eid})')
                return factory(subject).events().get(calendarId='primary', eventId=eid).execute()
            raise
    raw = _retry(go, '일정 만들기')
    names = sc.owner_names()
    ev = sc.normalize(raw, set(names) | {'YG'}, names)
    sc.remember(raw.get('id') or '', ev, made=True)     # 일정공유 사본이 늦어도 달력에 바로 보이게(12-02 R4345-SJ)
    sc.clear_cache()
    return ev or {'id': raw.get('id'), 'title': title, 'start': start, 'end': end, 'updated': raw.get('updated', '')}


def _writer(ev: dict) -> Tuple[str, str]:
    from dashboard.services import gw_schedule as sc
    w = sc.writer_of(ev.get('_org', ''), ev.get('_creator', ''))
    if not w:
        raise PermissionError('회사 밖 계정이 만든 일정이라 고칠 수 없어요.')
    return w


def _patch(ev: dict, fields: dict, factory=None) -> dict:
    from dashboard.services import gw_schedule as sc
    factory = factory or _factory()
    subject, cal = _writer(ev)
    raw = _retry(lambda: factory(subject).events().patch(calendarId=cal, eventId=ev['id'], body=fields,
                                                         sendUpdates=sc.SEND_UPDATES).execute(), '일정 고치기')
    names = sc.owner_names()
    out = sc.normalize(raw, set(names) | {'YG'}, names) or {}
    sc.remember(ev['id'], out)
    sc.clear_cache()
    return out


def _delete(ev: dict, factory=None) -> None:
    from dashboard.services import gw_schedule as sc
    factory = factory or _factory()
    subject, cal = _writer(ev)
    _retry(lambda: factory(subject).events().delete(calendarId=cal, eventId=ev['id'],
                                                    sendUpdates=sc.SEND_UPDATES).execute(), '일정 지우기')
    sc.remember(ev['id'], None)
    sc.clear_cache()


def _audit(actor: str, action: str, code: str, before: Optional[dict], after: Optional[dict]) -> None:
    from dashboard.services import gw_schedule as sc
    try:
        from dashboard.utils.user_database import get_audit_repository
        ev = after or before or {}
        get_audit_repository().log_action(
            user_email=actor or 'system', action=action, project_code=code,
            details=f"[자동 일정] {ev.get('title', '')} ({ev.get('start', '')}~{ev.get('end', '')})"[:500],
            field_name='gw_schedule', old_value=sc._brief(before), new_value=sc._brief(after))
    except Exception as e:
        logger.error(f'[자동 일정] 감사 기록 저장 실패({action} {code}): {type(e).__name__}: {e}', exc_info=True)


# ── 손 일정 이어받기 ─────────────────────────────────────────────────
_SURE = {'현장', '호실', '직원 연결'}


def human_links() -> Dict[str, str]:
    """'확인할 공사'에서 직원이 이은 일정 {구글 일정 id: 공사 코드}."""
    try:
        from dashboard.services import project_checks as pc
        return {k[3:]: v['link'] for k, v in pc._marks().items()
                if v['mark'] == 'link' and k.startswith('ev|') and v.get('link')}
    except Exception as e:
        logger.warning(f'[자동 일정] 직원이 이은 일정 읽기 실패: {type(e).__name__}: {e}')
        return {}


def find_manual(rec: dict, events: Optional[List[dict]] = None, records: Optional[List[dict]] = None,
                with_maybe: bool = False):
    """이 공사로 보이는 손 일정 — '확인할 공사'의 짝짓기 규칙으로 **모든 공사를 함께 놓고** 경쟁시켜(공사 하나만 놓으면
    다른 현장 일정까지 끌려옴, 11-29 미리보기), 현장 이름·호실이 맞거나 같은 날·같은 시공팀인 것만 이어받는다."""
    from dashboard.services import gw_schedule as sc
    from dashboard.services import project_checks as pc
    sp = span_of(rec)
    if not sp:
        return []
    code = _s(rec.get('프로젝트 코드'))
    if records is None:
        # 시트를 못 읽으면 빈 목록·대체 엑셀 2줄이 와서 이 공사 혼자 짝짓기 → 다른 현장 일정까지 이 공사로 끌려옴.
        #   '확인할 공사'와 같은 하한으로 막고 만들기를 미뤄 실패로 남긴다(11-30 점검)
        from dashboard.services.project_service import get_project_records
        from dashboard.services.project_checks import _records_ok
        try:
            records = _records_ok(get_project_records())
        except Exception as e:
            raise RuntimeError(f'공사 목록을 읽지 못해 짝짓기를 미뤘어요({type(e).__name__}: {str(e)[:120]})') from e
    projects = pc.window_projects(records, date.fromisoformat(sp[0]))
    if not any(p['code'] == code for p in projects):
        projects.append(pc._proj(rec, sp[0], sp[1]))
    if events is None:
        a = date.fromisoformat(sp[0]) - timedelta(days=SEARCH_PAD)
        b = date.fromisoformat(sp[1]) + timedelta(days=SEARCH_PAD)
        g = sc.google_events(a, b, stale_ok=False)
        if g.get('error'):
            raise RuntimeError(g['error'])
        events = g['events']
    events = [e for e in events if not link_by_event(e['id'])]
    try:                                  # '공사와 관계없음'으로 만든 일정은 이어받지 않음(11-30)
        _none = pc.unrelated_events()
        events = [e for e in events if e['id'] not in _none]
    except Exception as e:
        logger.warning(f'[자동 일정] 관계없는 일정 목록 읽기 실패: {type(e).__name__}: {e}')
    # 직원이 '확인할 공사'의 '캘린더에만 있는 일정'에서 [이 공사 일정이에요]로 이어 둔 일정 — 사람이 정한 것이라 확실한 이어받기
    #   (11-29 부장님 — 본 일정을 공사 등록보다 먼저 올리고 이어 둔 경우). 짝짓기 범위(앞뒤 14일) 밖이어도 이어받는다
    human = human_links()
    by_code, loose = pc.match_events(projects, events, human)
    seen = {e['id'] for e in events}
    for eid, c in human.items():
        if c == code and eid not in seen and not link_by_event(eid):
            # 구글에서 지워진 것(404·410·취소)만 None 으로 건너뜀. 다른 실패는 올린다 — 넘기면 직원이 이어 둔 일정이
            #   있는데도 새로 만들어 겹침(11-30 점검)
            ev = _get(eid)
            if ev:
                by_code.setdefault(code, []).append(dict(ev, g=None, why=['직원 연결'], shared=False))
    # 공사 시작일 앞뒤 사흘 안인지·공사 주소에 없는 다른 지역 이름이 적혔는지 — 공사 기간이 길면(12/3~12/29) 같은 담당의
    #   다른 현장 일정('강남 …')까지 걸려 새 일정을 못 만들고 기다렸음(11-30 부장님 G4340-YG '등록했는데 캘린더에 안 뜸')
    m = pc.Matcher(projects)
    mine = next((p for p in projects if p['code'] == code), None)
    ptext = (mine or {}).get('ptext', '')

    def near(e):
        try:
            return abs((date.fromisoformat(str(e['start'])[:10]) - date.fromisoformat(sp[0])).days) <= 3
        except ValueError:
            return False

    def elsewhere(e):
        # 지역 이름은 주소 낱말로 비교(확인할 공사와 같게 — '서구'가 '강서구'에 맞지 않게, 도로 이름 '양천로'는 엇갈림 아님, 12-01)
        if not mine:
            return any((w in m.region or w in pc.LANDMARK) and not m._has(w, ptext) for w in pc.place_words(e.get('title') or ''))
        return any((w in m.region or w in pc.LANDMARK) and not m.has(w, mine) and not m.road_like(w, mine)
                   for w in pc.place_words(e.get('title') or ''))

    sure, maybe = [], []
    for e in by_code.get(code, []):
        why = set(e.get('why') or [])
        if '직원 연결' in why:                        # 사람이 이어 둔 것 — 그대로
            sure.append(e)
        elif e.get('second'):
            maybe.append(e)                           # 둘째 판 짐작 — 확실하지 않음(12-01 점검)
        elif e.get('shared') or elsewhere(e):
            maybe.append(e)                           # 여러 공사가 같이 걸렸거나 다른 지역 일정 — 사람이 정하게
        elif why & _SURE or ('시공팀' in why and e.get('g') == 0 and near(e)):
            # 같은 시공팀·기간 안이라는 것만으로는 시작일 사흘 안일 때만 확실(11-30 점검 — 긴 공사 기간 안의
            #   '노성현 제품 설치' 같은 다른 현장 일정이 이 공사로 조용히 이어졌음)
            sure.append(e)
        else:
            maybe.append(e)                           # 근거가 약함 — 사람이 정하게
    maybe += [x for x in loose if x.get('guess') == code]
    # 같은 기간·같은 담당 이니셜인데 다른 공사에 짝지어지지 않은 일정 — 이 공사일 수 있으니 새로 만들지 않고 묻는다
    #   (11-29 미리보기 G4336: 11/30 'YM아이티1(준연) 서브덕트…' 이 있는데 만들 뻔함)
    taken = {e['id'] for c, evs in by_code.items() if c != code for e in evs}
    have = {e['id'] for e in sure + maybe}
    ini = code.split('-')[-1] if '-' in code else ''

    for e in events:
        if (e['id'] not in taken and e['id'] not in have and e.get('owner') == ini
                and e['start'] <= sp[1] and e['end'] >= sp[0] and not pc.NONWORK.search(e.get('title') or '')
                and near(e) and not elsewhere(e)):
            maybe.append(e)
    return (sure, maybe) if with_maybe else sure


# ── 하는 일 ─────────────────────────────────────────────────────────
def ensure(rec: dict, actor: str = '', workload: str = '', factory=None, force: bool = False) -> dict:
    """공사에 일정이 없으면 — 손 일정이 있으면 이어받고, 없으면 만든다. 반환 {'did': created|linked|exists|skip, ...}.
    새로 만드는 것은 확인 없이(지우거나 덮지 않음). 같은 공사는 한 번에 하나만(겹친 저장 막기)."""
    code = _s(rec.get('프로젝트 코드'))
    if not enabled():
        return {'did': 'off'}
    why = skip_reason(rec)
    if why:
        return {'did': 'skip', 'why': why}
    with _lock_for(code):
        plan = stages_of(code)
        lns = links(code)
        if lns:
            # 공정 분리 — 날짜를 정했는데 일정이 없는 공정만 다시(넣다 실패·지워짐 — 확인할 공사 [다시 넣기])
            if plan is not None and missing_stages(code, plan):
                return _create_stages(code, rec, plan, actor, factory)
            return {'did': 'exists'}
        try:
            found, maybe = ([], []) if force else find_manual(rec, with_maybe=True)
        except Exception as e:
            # 시트·구글을 못 읽어 짝짓기를 못 함 — 만들지 않고 실패로 남겨 '확인할 공사'에 [다시 넣기](11-30 점검)
            _fail(code, 'create', f'{type(e).__name__}: {e}')
            raise
        if found:
            for e in found:
                _save_link(code, e, 'manual', '', '')
                for s in plan or []:        # 그 날짜 공정은 이 손 일정으로 — 공정 일정을 또 만들지 않음
                    if s.get('date') and not s.get('event_id') and e['start'] <= s['date'] <= e['end']:
                        s['event_id'] = e['id']
            _clear_fail(code)
            logger.info(f"[자동 일정] {code} 손 일정 {len(found)}개 이어받음")
            out = {'did': 'linked', 'events': [e['id'] for e in found]}
            if plan is not None:
                put_stages(code, plan, actor)
                if missing_stages(code, plan):   # 손 일정이 덮지 않은 날짜 공정은 만든다
                    r = _create_stages(code, rec, plan, actor, factory)
                    out['stages'] = r
                    if r['did'] in ('partial', 'failed'):
                        out['did'] = 'partial'
                        out['failed'] = r.get('failed', 0)
            return out
        if maybe:       # 같은 공사일지 모르는 손 일정이 있으면 새로 만들지 않는다(겹침 막기) — '확인할 공사'가 묻는다
            _fail(code, 'ambiguous', json.dumps([{'id': e['id'], 'start': e['start'], 'end': e['end'], 'title': e['title']}
                                                 for e in maybe[:5]], ensure_ascii=False))
            logger.info(f"[자동 일정] {code} 애매한 손 일정 {len(maybe)}개 — 만들지 않고 확인으로")
            return {'did': 'ambiguous', 'events': [e['id'] for e in maybe]}
        if plan is not None:            # 공정 분리 — 한 막대 대신 공정마다 하루짜리(11-30 부장님)
            return _create_stages(code, rec, plan, actor, factory)
        initial = code.split('-')[-1] if '-' in code else ''
        subject = _subject_for(code)
        st, en = span_of(rec)
        workload = wl_norm(workload) or ''
        title = build_title(initial, _s(rec.get('시공자')), workload, _s(rec.get('현장 주소')), _s(rec.get('공사 내용')))
        try:
            ev = _insert(subject, title, st, en, code, factory, rec=rec)
        except Exception as e:
            _fail(code, 'create', f'{type(e).__name__}: {e}')
            logger.error(f'[자동 일정] {code} 일정 만들기 실패: {type(e).__name__}: {str(e)[:200]}', extra={'force_alert': True})
            return {'did': 'failed'}
        _save_link(code, ev, 'auto', workload, subject)
        _clear_fail(code)
        _audit(actor, 'GW_AUTO_CALENDAR_CREATE', code, None, ev)
        logger.info(f"[자동 일정] {code} 만듦: {title} {st}~{en}")
        return {'did': 'created', 'event': ev.get('id')}


def _touched(ln: dict, ev: dict) -> bool:
    """자동 일정을 사람이 구글에서 고쳤나 — 제목·날짜가 우리가 쓴 것과 다른가로 본다(11-30).
    구글 'updated' 시각은 손님 캘린더 복사 등으로 사람이 안 고쳐도 바뀌어서(G4311 — 만든 지 몇 시간 만에 바뀜)
    그걸로 보면 모든 자동 일정이 곧 '사람이 고침'이 되어 확인 창 기본 체크가 풀렸음."""
    if ln['origin'] != 'auto' or not ln['written_start']:
        return False
    return ((ev.get('title') or '').strip(), ev.get('start', ''), ev.get('end', '')) !=         ((ln['written_title'] or '').strip(), ln['written_start'], ln['written_end'])


def view_links(code: str, factory=None) -> List[dict]:
    """확인 창에 보여 줄 연결 일정 — 지금 구글 모습 + 자동/직접 + 사람이 고쳤나 + 기본 체크."""
    out = []
    for ln in links(code):
        # 구글에서 정말 지워진 것(404·410·취소 — _get 이 None)만 '지워짐'. 일시 실패(502·403·네트워크)는 올려
        #   확인 창이 '불러오지 못했어요'로 보이게 — 예전엔 지워짐으로 바꿔 다음 저장 때 일정이 하나 더 생겼음(11-30 점검)
        ev = _get(ln['event_id'], factory)
        if ev is None:
            _update_link(ln['event_id'], state='gone', reason='구글에서 지워짐')
            continue
        touched = _touched(ln, ev)
        out.append({'event_id': ev['id'], 'title': ev.get('title', ''), 'start': ev.get('start'), 'end': ev.get('end'),
                    'origin': ln['origin'], 'touched': touched, 'workload': ln['workload'],
                    'checked': ln['origin'] == 'auto' and not touched, 'updated': ev.get('updated', '')})
    return out


def _shift(day: str, delta: int) -> str:
    return (date.fromisoformat(day) + timedelta(days=delta)).isoformat()


def move(code: str, event_ids: List[str], old_span: Optional[Tuple[str, str]], new_span: Tuple[str, str],
         actor: str, factory=None) -> List[str]:
    """체크한 일정만 옮긴다. 자동 일정은 시트 기간 그대로, 직접 올린 일정은 같은 날수만큼 민다."""
    done = []
    with _lock_for(code):
        staged = _stage_event_ids(code)     # 공정 일정은 공사 기간 한 막대로 늘리지 않는다
        for eid in event_ids:
            ln = link_by_event(eid)
            if not ln or ln['code'] != code or ln['state'] != 'live':
                continue
            if eid in staged and not old_span:
                continue
            ev = _get(eid, factory)
            if ev is None:
                _update_link(eid, state='gone', reason='구글에서 지워짐')
                continue
            if (ln['origin'] == 'auto' and eid not in staged) or not old_span:
                st, en = new_span
            else:
                delta = (date.fromisoformat(new_span[0]) - date.fromisoformat(old_span[0])).days
                st, en = _shift(ev['start'], delta), _shift(ev['end'], delta)
            s, e = _all_day(st, en)
            after = _patch(ev, {'start': s, 'end': e}, factory)
            _update_link(eid, written_start=st, written_end=en, written_updated=after.get('updated', ''),
                         written_title=after.get('title', ev.get('title', '')))
            _audit(actor, 'GW_AUTO_CALENDAR_MOVE', code, ev, after)
            done.append(eid)
    return done


class PartialFailure(RuntimeError):
    """여러 일정 중 일부를 못 함 — done = 해낸 것. 나머지는 끝까지 해 본 뒤 올린다(11-30 점검)."""

    def __init__(self, msg: str, done: List[str]):
        super().__init__(msg)
        self.done = done


def remove(code: str, event_ids: List[str], actor: str, reason: str = '', factory=None) -> List[str]:
    """체크한 일정만 지운다. 지우기 전 모습을 남겨 되돌리기에 쓴다.
    하나가 실패해도(회사 밖 계정 일정·권한·일시 실패) 나머지는 지우고, 끝에 못 지운 것을 올린다(11-30 점검 —
    예전엔 첫 실패에서 멈춰 공사 취소 때 뒤 일정이 남았음). 못 지운 일정은 연결이 그대로라
    '확인할 공사'의 '취소된 공사에 일정이 남아 있어요'·'시트 날짜가 지워졌어요'가 다시 묻는다."""
    done, bad = [], []
    with _lock_for(code):
        for eid in event_ids:
            try:
                ln = link_by_event(eid)
                if not ln or ln['code'] != code or ln['state'] != 'live':
                    continue
                ev = _get(eid, factory)
                if ev is None:
                    _update_link(eid, state='gone', reason='구글에서 지워짐')
                    continue
                snap = {'title': ev.get('title', ''), 'start': ev['start'], 'end': ev['end'], 'subject': _writer(ev)[0],
                        'desc': ev.get('desc', '')}
                _delete(ev, factory)
                _update_link(eid, state='deleted', reason=reason, snapshot=json.dumps(snap, ensure_ascii=False))
                _audit(actor, 'GW_AUTO_CALENDAR_DELETE', code, ev, None)
                done.append(eid)
            except Exception as e:
                bad.append(f'{eid}: {type(e).__name__}: {str(e)[:120]}')
    if bad:
        raise PartialFailure(f'{code} 일정 {len(bad)}개를 지우지 못했어요 — ' + ' / '.join(bad)[:600], done)
    return done


def restore(code: str, event_ids: List[str], actor: str, factory=None) -> List[str]:
    """되돌리기 — 지운 일정을 같은 날짜·제목·손님으로 다시 만들고 연결을 새 id 로.
    하나가 실패해도 나머지는 되살리고, 못 한 것은 실패로 남겨 '확인할 공사'가 [다시 넣기]로 묻는다(11-30 점검 —
    공사 재개 때 실패하면 알림만 가고 아무 데도 안 남았음)."""
    out, bad = [], []
    with _lock_for(code):
        for eid in event_ids:
            try:
                ln = link_by_event(eid)
                if not ln or ln['code'] != code or ln['state'] != 'deleted' or not ln['snapshot']:
                    continue
                snap = json.loads(ln['snapshot'])
                ev = _insert(snap['subject'], snap['title'], snap['start'], snap['end'], code, factory)
                with _conn() as conn:
                    conn.execute("UPDATE schedule_links SET event_id=?, state='live', reason='', snapshot='', written_start=?, "
                                 "written_end=?, written_title=?, written_updated=?, updated_at=? WHERE event_id=?",
                                 (ev['id'], ev.get('start', ''), ev.get('end', ''), ev.get('title', ''), ev.get('updated', ''),
                                  _now(), eid))
                _restage(code, eid, ev['id'], actor)
                _audit(actor, 'GW_AUTO_CALENDAR_RESTORE', code, None, ev)
                out.append(ev['id'])
            except Exception as e:
                bad.append(f'{eid}: {type(e).__name__}: {str(e)[:120]}')
    if bad:
        _fail(code, 'restore', ' / '.join(bad))
        raise PartialFailure(f'{code} 일정 {len(bad)}개를 되살리지 못했어요 — ' + ' / '.join(bad)[:600], out)
    return out


def deleted_on_cancel(code: str) -> List[dict]:
    """공사 취소 때 지운 일정 — 재개 창에서 '다시 만들까요?'에 쓴다."""
    out = []
    for ln in links(code, states=('deleted',)):
        if ln['reason'] == '공사 취소' and ln['snapshot']:
            s = json.loads(ln['snapshot'])
            out.append({'event_id': ln['event_id'], 'title': s['title'], 'start': s['start'], 'end': s['end'],
                        'origin': ln['origin'], 'checked': ln['origin'] == 'auto'})
    return out


def set_workload(code: str, event_id: str, workload: str, actor: str, factory=None, half: Optional[str] = None) -> dict:
    """작업량만 바꾼다(제목의 (0.3)·(1일) 자리) — 확인 없이 바로(지우거나 덮지 않음).
    half(12-05 일정 창 시간대)가 오면 오전·오후 자리도 같이('' = 빼기, None = 그대로). 하루면 오전·오후는 뺌.
    구글에서 읽은 지금 제목에 같은 규칙으로 적용 — 사람이 고친 제목의 다른 글자는 그대로."""
    workload = wl_norm(workload)
    if workload is None:
        raise ValueError('작업량을 다시 골라 주세요.')
    if half is not None and half not in ('',) + HALVES:
        raise ValueError('시간대를 다시 골라 주세요.')
    ln = link_by_event(event_id)
    if not ln or ln['code'] != code or ln['state'] != 'live':
        raise LookupError('이 공사와 이어진 일정이 아니에요.')
    ev = _get(event_id, factory)
    if ev is None:
        _update_link(event_id, state='gone', reason='구글에서 지워짐')
        raise LookupError('구글에서 이 일정을 찾지 못했어요.')
    title = with_workload(ev.get('title', ''), workload)
    if half is not None:
        title = with_half(title, '' if workload == 'day' else half)
    after = _patch(ev, {'summary': title}, factory) if title != ev.get('title') else ev
    kw = {'workload': workload}
    if not _touched(ln, ev):        # 우리만 고친 것 — '사람이 고침'으로 안 보이게(사람이 고친 일정은 그 표시를 남김)
        kw['written_title'] = title
        kw['written_updated'] = after.get('updated', '')
    _update_link(event_id, **kw)
    _audit(actor, 'GW_AUTO_CALENDAR_WORKLOAD', code, ev, after)
    return {'title': title, 'half': half_of(title)}     # 'half' 가 있으면 화면이 '시간대도 저장됨'으로 앎(재시작 전 서버엔 없음)


# ── 저장 뒤 처리(프로젝트 등록·PM 수정에서 부름) ────────────────────────
def retitle_crew(code: str, old_crew: str, new_crew: str, actor: str, factory=None) -> dict:
    """시공자를 바꿨을 때 — 사람이 손대지 않은 자동 일정만 제목의 시공팀을 바꾼다. 사람이 구글에서 고친 일정·직접 올린 일정은
    그대로(그 사람이 쓴 제목을 덮지 않음) — '확인할 공사'의 시공팀 질문이 묻는다. 반환 {'done': [...], 'kept': [...]}"""
    done, kept = [], []
    for ln in links(code):
        if ln['origin'] != 'auto':
            kept.append(ln['event_id'])
            continue
        ev = _get(ln['event_id'], factory)
        if ev is None:
            _update_link(ln['event_id'], state='gone', reason='구글에서 지워짐')
            continue
        if _touched(ln, ev):
            kept.append(ev['id'])
            continue
        title = swap_crew(ev.get('title', ''), old_crew, new_crew)
        if title is None:
            logger.info(f"[자동 일정] {code} 시공팀 자리를 못 찾아 제목 그대로: {ev.get('title', '')}")
            kept.append(ev['id'])
            continue
        if title == ev.get('title'):
            continue
        after = _patch(ev, {'summary': title}, factory)
        _update_link(ev['id'], written_title=title, written_updated=after.get('updated', ''))
        _audit(actor, 'GW_AUTO_CALENDAR_CREW', code, ev, after)
        logger.info(f"[자동 일정] {code} 시공팀 바꿈: {ev.get('title', '')} → {title}")
        done.append(ev['id'])
    return {'done': done, 'kept': kept}


def after_save(rec_before: Optional[dict], rec_after: dict, actor: str, decision: Optional[dict]) -> dict:
    """프로젝트가 저장된 뒤. decision = PM 확인 창 결과 {'move': [...], 'delete': [...], 'workload': ''} 또는 None(화면 밖).
      · 날짜가 처음 생기면 만들기(이어받기)
      · 날짜가 바뀌었고 PM 창에서 고른 것만 옮기기 / 날짜를 지웠으면 고른 것만 지우기
      · 화면 밖(decision None)은 옮기거나 지우지 않음 — '확인할 공사'가 묻는다."""
    if not enabled():
        return {'did': 'off'}
    code = _s(rec_after.get('프로젝트 코드'))
    old, new = span_of(rec_before or {}), span_of(rec_after)
    out = {}
    step = ''
    try:
        for step in _plan(rec_before, rec_after, decision):
            if step == 'ensure':
                out['ensure'] = ensure(rec_after, actor, (decision or {}).get('workload', ''))
            elif step == 'move':
                out['moved'] = move(code, decision['move'], old, new, actor)
            elif step == 'delete':
                out['deleted'] = remove(code, decision['delete'], actor, reason='날짜 지움')
            elif step == 'workload':
                out['workload'] = set_workload(code, decision['workload_event'], decision['workload'], actor)
            elif step == 'crew':
                out['crew'] = retitle_crew(code, _s((rec_before or {}).get('시공자')), _s(rec_after.get('시공자')), actor)
    except Exception as e:
        # 만들기에서 실패 = 아직 일정이 없음 → [다시 넣기]. 옮기기·지우기·작업량 실패 = 일정은 있는데 날짜가 다를 수 있음
        #   → '확인할 공사'가 다른 말로 묻는다(11-30 점검)
        _fail(code, 'create' if step == 'ensure' else 'save', f'{type(e).__name__}: {e}')
        logger.error(f'[자동 일정] {code} 저장 뒤 처리 실패: {type(e).__name__}: {str(e)[:200]}', extra={'force_alert': True})
        out['error'] = str(e)[:200]
    finally:
        _clear_pending(code)
    return out


def _today() -> str:
    from dashboard.services import gw_schedule as sc
    return datetime.now(sc._KST).date().isoformat()


def _should_ensure(code: str, old: Optional[Tuple[str, str]], new: Optional[Tuple[str, str]]) -> bool:
    """저장 뒤 — 살아 있는 연결이 없을 때 새로 만들(이어받을)까(11-30 점검, 부장님 결정).
      · 날짜가 새로 생겼거나(등록·처음 넣음) 기간이 바뀌었으면 만든다
      · 날짜는 그대로인데 다른 칸(수금 날짜 등)만 저장했으면:
          - 사람이 지운 자동 일정(gone·deleted)이 있으면 만들지 않는다. 설계 표는 'gone 은 다시 만들지 않음',
            11-30 4ae4154d 는 지운 연결이 다시 만들기를 막지 않게 하려 했음 — 그 사이 '날짜가 바뀔 때만 다시'로 맞춤
          - 이미 끝난 공사(종료일 < 오늘)는 만들지 않는다 — 10월 공사 수금 날짜를 고쳤더니 손 일정이 이어졌음(R4225)
    밤 점검·일괄 도구는 이 규칙을 쓰지 않는다(ensure 를 바로 부름)."""
    if not new:
        return False
    if old != new:
        return True
    if links(code, states=('gone', 'deleted')):
        return False
    return new[1] >= _today()


def _plan(rec_before: Optional[dict], rec_after: dict, decision: Optional[dict]) -> List[str]:
    """after_save 가 할 일 — 'ensure'·'move'·'delete'·'workload'. 아무것도 없으면 []."""
    code = _s(rec_after.get('프로젝트 코드'))
    old, new = span_of(rec_before or {}), span_of(rec_after)
    steps = []
    if new and not links(code):
        if _should_ensure(code, old, new):
            steps.append('ensure')
    elif decision and new and old != new and decision.get('move'):
        steps.append('move')
    elif decision and not new and decision.get('delete'):
        steps.append('delete')
    if decision and decision.get('workload') is not None and decision.get('workload_event'):
        steps.append('workload')
    # 시공자가 바뀜 — 이미 있는 자동 일정 제목의 시공팀을 따라 바꿈(새로 만드는 일정은 새 시공자로 만들어짐, 12-02)
    if (rec_before is not None and 'ensure' not in steps and crew_title(_s(rec_before.get('시공자')))
            != crew_title(_s(rec_after.get('시공자'))) and links(code)):
        steps.append('crew')
    return steps


def mark_pending(rec_before: Optional[dict], rec_after: dict, decision: Optional[dict]) -> bool:
    """저장 응답 전에(요청 스레드에서) — 뒤에서 할 캘린더 일이 있으면 '처리 중'으로 적어 둔다. after_save 가 끝나면 지움.
    서버 재시작으로 뒤 스레드가 끊기면 남아 '확인할 공사'가 10분 뒤 묻는다(11-30 점검). 할 일이 없으면 적지 않음."""
    if not enabled():
        return False
    code = _s(rec_after.get('프로젝트 코드'))
    if not code or not _plan(rec_before, rec_after, decision):
        return False
    _set_pending(code)
    return True


def after_save_bg(rec_before: Optional[dict], rec_after: dict, actor: str, decision: Optional[dict] = None) -> None:
    """슬랙 공사 카드 수정처럼 다른 곳에서 날짜를 바꾼 뒤 — '처리 중'을 적고 뒤에서 after_save."""
    mark_pending(rec_before, rec_after, decision)
    run_bg(after_save, rec_before, rec_after, actor, decision)


def run_bg(fn, *a, **kw) -> None:
    """저장 응답을 기다리게 하지 않는다 — 실패는 _fail·로그로 남아 '확인할 공사'가 묻는다."""
    def go():
        try:
            fn(*a, **kw)
        except Exception as e:
            logger.error(f'[자동 일정] 뒤에서 처리 실패: {type(e).__name__}: {str(e)[:200]}', extra={'force_alert': True})
    threading.Thread(target=go, daemon=True, name='auto-calendar').start()


def _ensure_job(rec: dict, actor: str, notify: str = '') -> dict:
    """뒤에서 ensure — 끝나면 '처리 중' 표시를 걷는다(만듦·이음은 ensure 가, 그 밖은 여기서. 실패·애매함은 실패 기록이
    '확인할 공사'에 남음). 도중에 예외가 나면 표시가 남아 '저장 뒤 캘린더 처리가 끊겼어요'로 묻는다.
    notify 가 있으면(등록한 사람 메일) 애매함·실패를 그 사람에게 바로 알린다(11-30 점검 — 등록한 사람은 몰랐음)."""
    code = _s(rec.get('프로젝트 코드'))
    r = ensure(rec, actor)
    if r.get('did') not in ('created', 'linked'):
        _clear_pending(code)
    if notify and r.get('did') in ('ambiguous', 'failed', 'partial'):
        notify_owner(code, notify, r['did'])
    return r


def ensure_bg(rec: dict, actor: str, notify: str = '') -> None:
    """다른 길(슬랙 등록 등)에서 공사를 만든 뒤 — '처리 중'을 적고 뒤에서 ensure."""
    code = _s(rec.get('프로젝트 코드'))
    if not enabled() or not code:
        return
    _set_pending(code)
    run_bg(_ensure_job, rec, actor, notify)


def _resume_job(rec: dict, restore_ids: List[str], actor: str) -> None:
    code = _s(rec.get('프로젝트 코드'))
    if restore_ids:
        try:
            restore(code, restore_ids, actor)
        except PartialFailure:
            _clear_pending(code)              # 못 되살린 것은 실패 기록이 묻는다 — 새로 만들면 겹칠 수 있어 여기서 멈춤
            raise
    sp = span_of(rec)
    # 취소 때 지운 일정을 일부러 안 골랐으면(되살리지 말라는 뜻 — 손 일정이면 직원이 다시 올림) 새로 만들지 않고,
    #   이미 끝난 공사(수금 때문에 재개 등)도 만들지 않는다(11-30 점검). 둘 다 아니면 등록 때와 같은 처리
    if links(code) or links(code, states=('deleted',)) or not sp or sp[1] < date.today().isoformat():
        _clear_pending(code)
        return
    _ensure_job(rec, actor)


def resume_bg(rec: dict, restore_ids: List[str], actor: str) -> None:
    """공사 재개 뒤 — 고른 일정을 되살리고, 그래도 이어진 일정이 없으면 새로 만들거나 손 일정을 잇는다
    (11-30 점검 — 되살릴 일정을 안 고르거나 슬랙 [취소 되돌리기]면 일정이 영영 안 생겼음)."""
    code = _s(rec.get('프로젝트 코드'))
    if not enabled() or not code:
        return
    _set_pending(code)
    run_bg(_resume_job, dict(rec, **{'수금 관련 특이사항': ''}) if is_cancelled(rec) else rec, list(restore_ids or []), actor)


def notify_owner(code: str, email: str, did: str) -> bool:
    """등록한 사람에게 슬랙 DM — 캘린더에 바로 안 들어간 까닭과 어디서 고르는지. 못 보내도 '확인할 공사'에는 남아 있다."""
    try:
        from dashboard.services.gw_approval import _lookup_slack_id
        uid = _lookup_slack_id(email) if email and '@' in email else ''
        tok = os.getenv('SLACK_BOT_TOKEN', '').strip()
        if not uid or not tok:
            why = '슬랙 봇 토큰 없음' if not tok else '슬랙 계정을 못 찾음'
            logger.warning(f"[자동 일정] {code} 등록한 사람({email}) 알림 못 보냄 — {why}('확인할 공사'에는 남아 있어요)")
            return False
        base = ((os.getenv('GW_PUBLIC_URL') or '').strip() or 'https://gw.itg-aircon.com').rstrip('/')
        if did == 'ambiguous':
            text = (f'{code} 공사를 등록했어요. 캘린더에 이 공사로 보이는 일정이 이미 있어 새 일정은 넣지 않았어요.\n'
                    f'<{base}/checks|공사 대조>에서 맞는 일정을 골라 주세요.')
        else:
            text = (f'{code} 공사를 등록했는데 캘린더에 일정을 넣지 못했어요.\n'
                    f'<{base}/checks|공사 대조>에서 [다시 넣기]를 눌러 주세요.')
        from slack_sdk import WebClient
        WebClient(token=tok, timeout=10).chat_postMessage(channel=uid, text=text, unfurl_links=False)
        return True
    except Exception as e:
        logger.warning(f'[자동 일정] {code} 등록한 사람 알림 실패: {type(e).__name__}: {str(e)[:160]}')
        return False


FILL_BACK_DAYS = 3        # 막 시작한 공사(사흘 안)까지
FILL_AHEAD_DAYS = 60      # 두 달 뒤 공사까지
FILL_MAX = 15             # 한 밤에 이보다 많으면 이상 — 앞에서부터 이만큼만 하고 알림


def fill_candidates(records: List[dict], today: Optional[date] = None) -> List[dict]:
    """이어진 일정이 하나도 없는 앞으로 할 공사(막 시작한 것 포함) — 시트에 직접 날짜를 넣었거나, 등록 때 끊겼거나,
    자동 일정을 켜기 전 등록한 것. 실패 기록·처리 중 표시가 있거나 연결 기록(지움·뺌 포함)이 있으면 사람이 이미 보고
    있거나 정한 것이라 뺀다."""
    today = today or date.today()
    a = (today - timedelta(days=FILL_BACK_DAYS)).isoformat()
    b = (today + timedelta(days=FILL_AHEAD_DAYS)).isoformat()
    with _conn() as conn:
        linked = {r[0] for r in conn.execute('SELECT DISTINCT code FROM schedule_links').fetchall()}
        busy = {r[0] for r in conn.execute('SELECT code FROM schedule_link_failures').fetchall()}
        busy |= {r[0] for r in conn.execute('SELECT code FROM schedule_link_pending').fetchall()}
    # 날짜 정한 공정이 없는 공정 분리 공사 — 만들 것이 없음(공정 질문이 따로 물음). 밤마다 다시 잡지 않게
    busy |= {c for c, plan in all_stages().items() if not any(s.get('date') for s in plan)}
    out = []
    for r in records:
        code = _s(r.get('프로젝트 코드'))
        if not code or code == '-' or code in linked or code in busy or skip_reason(r):
            continue
        sp = span_of(r)
        if sp and a <= sp[0] <= b:
            out.append(r)
    return sorted(out, key=lambda r: span_of(r)[0])


def fill_missing(records: List[dict], today: Optional[date] = None, factory=None) -> Dict[str, str]:
    """밤 점검 때 — 일정이 없는 앞으로 할 공사에 등록 때와 같은 처리(손 일정 잇기·애매하면 묻기·없으면 만들기).
    예전엔 공사 시작 사흘 뒤에야 '캘린더에 일정이 없어요'로 물었다(11-30 점검)."""
    if not enabled():
        return {}
    todo = fill_candidates(records, today)
    if len(todo) > FILL_MAX:
        # 한꺼번에 많으면 연결 표를 못 읽는 등 이상 — 밤마다 일정이 쌓이지 않게 하나도 만들지 않는다(11-30 점검)
        logger.error(f'[자동 일정] 밤 점검 — 일정 없는 앞으로 할 공사가 {len(todo)}건이라 하나도 넣지 않았어요'
                     f'(한도 {FILL_MAX}건, 연결 표 확인 필요): ' + ', '.join(_s(r.get('프로젝트 코드')) for r in todo[:20]),
                     extra={'force_alert': True})
        return {}
    done = {}
    for r in todo:
        code = _s(r.get('프로젝트 코드'))
        try:
            done[code] = ensure(r, '밤 점검', factory=factory).get('did', '')
        except Exception as e:
            done[code] = 'error'
            try:
                _fail(code, 'create', f'{type(e).__name__}: {e}')
            except Exception:
                pass
            logger.error(f'[자동 일정] 밤 점검 {code} 일정 넣기 실패: {type(e).__name__}: {str(e)[:200]}')
    if done:
        logger.info('[자동 일정] 밤 점검 — 일정 없던 공사: ' + ', '.join(f'{c} {d}' for c, d in done.items()))
    return done


def link_manual(code: str, event_id: str, actor: str, factory=None) -> None:
    """'이 일정에 잇기' — 손 일정을 이 공사 일정으로 이어받는다(제목 안 건드림)."""
    if link_by_event(event_id):
        raise ValueError('이미 다른 공사와 이어진 일정이에요.')
    ev = _get(event_id, factory)
    if ev is None:
        raise LookupError('구글에서 이 일정을 찾지 못했어요.')
    _save_link(code, ev, 'manual', '', '')
    _clear_fail(code)
    _audit(actor, 'GW_AUTO_CALENDAR_LINK', code, None, ev)


# ── 일정 화면에서 직원이 고른 공사로 잇기(11-30 부장님 '서브 일정 관리') ──────────────────
#   일정 만들기·고치기 창의 '공사' 칸. origin 'staff' — 자동 일정이 아닌 다른 연결('manual')과 똑같이 다룬다
#   (PM 날짜 옮기기 창에 나오지만 기본은 안 옮김, 이 공사에 일정이 있으니 자동 일정은 따로 안 만듦).
def staff_link(code: str, ev: dict, actor: str) -> bool:
    """ev = 화면용 일정(id·title·start·end·updated). 바뀐 게 없으면 False."""
    eid = str(ev.get('id') or '')
    if not code or not eid:
        raise ValueError('공사와 일정을 다시 골라 주세요.')
    ln = link_by_event(eid)
    if ln and ln['state'] == 'live':
        if ln['code'] == code:
            return False
        if ln['origin'] == 'auto':
            raise ValueError('공사 등록으로 자동으로 만든 일정이라 다른 공사로 옮길 수 없어요.')
    with _lock_for(code):
        if ln:
            with _conn() as conn:
                conn.execute("""UPDATE schedule_links SET code=?, origin='staff', state='live', reason='', snapshot='',
                                written_start=?, written_end=?, written_title=?, written_updated=?, updated_at=? WHERE event_id=?""",
                             (code, ev.get('start', ''), ev.get('end', ''), ev.get('title', ''), ev.get('updated', ''), _now(), eid))
        else:
            _save_link(code, ev, 'staff', '', '')
        _clear_fail(code)
    _audit(actor, 'GW_SCHEDULE_LINK', code, None, ev)
    logger.info(f"[일정] 공사 연결 {actor}: {code} ← {ev.get('title', '')}")
    return True


def staff_unlink(event_id: str, actor: str) -> bool:
    ln = link_by_event(event_id)
    if not ln or ln['state'] != 'live':
        return False
    if ln['origin'] == 'auto':
        raise ValueError('공사 등록으로 자동으로 만든 일정은 공사에서 뺄 수 없어요.')
    _update_link(event_id, state='unlinked', reason='직원이 뺌')
    _audit(actor, 'GW_SCHEDULE_UNLINK', ln['code'],
           {'title': ln['written_title'], 'start': ln['written_start'], 'end': ln['written_end']}, None)
    logger.info(f"[일정] 공사 연결 뺌 {actor}: {ln['code']} ← {ln['written_title']}")
    return True


def sweep_gone(factory=None) -> int:
    """밤 점검 때 — 구글에서 지워진 일정의 연결을 '지워짐'으로(11-30 점검 B). 남아 있으면 이 공사의 자동 일정이
    다시 만들어지지 않고 이력·확인할 공사가 헷갈림. 일정공유 캘린더에서 하나씩 확인(404·취소만 지워짐으로)."""
    n, ok, bad, first = 0, 0, 0, ''
    with _conn() as conn:
        ids = [r[0] for r in conn.execute("SELECT event_id FROM schedule_links WHERE state='live'").fetchall()]
    gone = []
    for eid in ids:
        try:
            if _get(eid, factory) is None:
                gone.append(eid)
            ok += 1
        except Exception as e:
            bad += 1
            first = first or f'{type(e).__name__}: {str(e)[:200]}'
            logger.warning(f'[자동 일정] 지워진 일정 확인 실패 {eid}: {type(e).__name__}: {e}')
            if bad >= 5 and not ok:
                break                                # 처음부터 다 실패 — 권한·인증 문제, 나머지도 같으니 그만 봄
    # 한꺼번에 많이 '없음'이면 일정이 아니라 캘린더 접근이 문제(캘린더 단위 404 도 '없음'으로 읽힘) — 반영하지 않고 알림(11-30 점검)
    if len(gone) > max(5, len(ids) * 0.3):
        logger.error(f'[자동 일정] 밤 점검 — 연결 {len(ids)}개 중 {len(gone)}개가 구글에 없다고 나와 반영하지 않았어요'
                     '(캘린더 접근·위임 확인 필요)', extra={'force_alert': True})
        gone = []
    for eid in gone:
        try:
            _update_link(eid, state='gone', reason='구글에서 지워짐')
            n += 1
        except Exception as e:
            logger.error(f'[자동 일정] 지워짐 표시 실패 {eid}: {type(e).__name__}: {e}')
    # 거의 다 실패하면(권한·인증 등) 줄마다 WARNING 만으로는 안 보임 — 한 번 묶어 알림(11-30 점검)
    if bad and bad * 2 > bad + ok:
        logger.error(f'[자동 일정] 밤 점검 — 일정 {bad + ok}개 중 {bad}개를 구글에서 읽지 못했어요(첫 오류 {first})',
                     extra={'force_alert': True})
    if n:
        logger.info(f'[자동 일정] 구글에서 지워진 일정 연결 {n}개를 지워짐으로')
    return n


def live_auto_ids() -> List[str]:
    """자동으로 만든 일정 id(살아 있는 것) — 확인할 공사의 시공자 질문에서 뺀다(12-01)."""
    with _conn() as conn:
        return [r[0] for r in conn.execute("SELECT event_id FROM schedule_links WHERE state='live' AND origin='auto'").fetchall()]


def live_link_map() -> Dict[str, str]:
    """살아 있는 연결 — 일정 id → 공사 코드(확인할 공사가 제목 짐작보다 먼저 믿음)."""
    with _conn() as conn:
        return {r[0]: r[1] for r in conn.execute("SELECT event_id, code FROM schedule_links WHERE state='live'").fetchall()}


def follow_sheet(code: str, event_ids: List[str], rec: dict, actor: str, factory=None) -> List[str]:
    """'캘린더를 시트 날짜로 옮기기' — 화면 밖에서 시트 날짜가 바뀐 공사. 직접 올린 일정은 같은 날수만큼."""
    new = span_of(rec)
    if not new:
        raise ValueError('시트에 공사 날짜가 없어요.')
    if stages_of(code) is not None:
        raise ValueError('공정을 나눈 공사라 공정 일정은 달력에서 하나씩 옮겨 주세요.')
    auto = [l for l in links(code) if l['origin'] == 'auto' and l['written_start']]
    old = (auto[0]['written_start'], auto[0]['written_end']) if auto else None
    return move(code, event_ids, old, new, actor, factory)


def _ck(code: str, rec: dict, kind: str, sub: str, fp_parts, **kw) -> dict:
    """'확인할 공사' 줄 하나 — project_checks 의 줄과 같은 모양."""
    import hashlib
    st, en = (span_of(rec) or ('', ''))
    sheet = {'공사 시작': st, '공사 종료': en if st else '', '시공자': _s(rec.get('시공자')), '공사 내용': _s(rec.get('공사 내용'))}
    it = {'key': f'{code}|{sub}', 'code': code, 'owner': code.split('-')[-1] if '-' in code else '', 'kind': kind,
          'site': ' '.join(_s(rec.get('현장 주소')).split()[:4])[:30], 'sub': _s(rec.get('공사 내용'))[:40],
          'version': _s(rec.get('_version')) or '0', 'sheet': sheet, 'folder': ''}
    it.update(kw)
    it['fp'] = hashlib.sha1(json.dumps([sub, fp_parts], ensure_ascii=False, default=str).encode()).hexdigest()[:16]
    return it


def _md(s: str) -> str:
    return f'{int(s[5:7])}/{int(s[8:10])}' if s and len(s) >= 10 else ''


def _sp(a: str, b: str) -> str:
    return _md(a) if not b or a == b else f'{_md(a)}~{_md(b)}'


def check_items(records: List[dict]) -> Tuple[List[dict], set]:
    """'확인할 공사'에 실시간으로 붙일 캘린더 질문 + 밤 결과에서 뺄 공사(자동 일정이 있어 방향이 반대인 날짜·일정 없음 질문).
      · 시트 날짜가 자동 일정과 다름(화면 밖 수정) → 캘린더를 시트 날짜로 옮길까요?
      · 취소된 공사에 일정이 남음 → 지울까요?
      · 만들기 실패 → 다시 넣기 / 애매한 손 일정 → 이 일정에 잇기·따로 새로 만들기"""
    if not enabled():
        return [], set()
    cur = {_s(r.get('프로젝트 코드')): r for r in records}
    with _conn() as conn:
        rows = [dict(r) for r in conn.execute("SELECT * FROM schedule_links WHERE state='live' ORDER BY id").fetchall()]
        fails = [dict(r) for r in conn.execute('SELECT * FROM schedule_link_failures').fetchall()]
        stale = (datetime.now() - timedelta(minutes=PENDING_STALE_MIN)).strftime('%Y-%m-%d %H:%M:%S')
        pend = [dict(r) for r in conn.execute('SELECT * FROM schedule_link_pending WHERE at < ?', (stale,)).fetchall()]
    by_code: Dict[str, List[dict]] = {}
    for r in rows:
        by_code.setdefault(r['code'], []).append(r)
    items, suppress = [], set()
    plans = all_stages()
    suppress |= set(plans)              # 공정 분리 공사는 밤 점검의 '기간 밖 일정'·'일정 없음'을 묻지 않음(공정이 따로 물음)
    items += stage_items(cur, plans, by_code, skip={f['code'] for f in fails})
    for code, lns in by_code.items():
        rec = cur.get(code)
        if not rec:
            continue
        auto = [l for l in lns if l['origin'] == 'auto']
        if auto:
            suppress.add(code)
        ids = [l['event_id'] for l in lns]
        listing = ' · '.join(f"{_sp(l['written_start'], l['written_end'])} {l['written_title']}".strip() for l in lns)[:240]
        if is_cancelled(rec):
            items.append(_ck(code, rec, 'cal', 'calcancel', ids,
                             q='취소된 공사에 일정이 남아 있어요', qs=f'캘린더 일정 {len(lns)}개',
                             ask='캘린더 일정도 지울까요?', why='공사는 취소됐는데 일정공유 캘린더에 이 공사 일정이 남아 있어요.',
                             cmp=[['캘린더', listing, 1]], action={'type': 'calremove', 'event_ids': ids},
                             pri=f'일정 {len(lns)}개 지우기', keep='그대로 둘게요', done=f'캘린더 일정 {len(lns)}개를 지웠어요'))
            continue
        sp = span_of(rec)
        if not auto:
            continue
        if code in plans and sp:             # 공정 분리 — 공정 일정은 시트 기간과 다른 게 정상
            continue
        a = auto[0]
        if sp and (a['written_start'], a['written_end']) != sp:
            items.append(_ck(code, rec, 'date', 'calfollow', [sp, a['written_start'], a['written_end']],
                             q='시트 날짜가 바뀌었어요', qs=f"시트 {_sp(*sp)} · 캘린더 {_sp(a['written_start'], a['written_end'])}",
                             ask=f'캘린더 일정을 {_sp(*sp)}로 옮길까요?',
                             why='프로젝트 화면 밖(시트 직접·슬랙)에서 날짜가 바뀌어 캘린더는 그대로예요.',
                             cmp=[['시트', _sp(*sp), 0], ['캘린더', listing, 1]],
                             action={'type': 'calfollow', 'event_ids': [l['event_id'] for l in auto]},
                             pri=f'{_sp(*sp)}로 옮기기', keep='그대로 둘게요', done=f'캘린더 일정을 {_sp(*sp)}로 옮겼어요'))
        elif not sp:
            items.append(_ck(code, rec, 'date', 'calclear', ids,
                             q='시트 날짜가 지워졌어요', qs=f"캘린더 {_sp(a['written_start'], a['written_end'])}",
                             ask='캘린더 일정도 지울까요?', why='시트 공사 날짜가 비었는데 캘린더 일정은 남아 있어요.',
                             cmp=[['캘린더', listing, 1]], action={'type': 'calremove', 'event_ids': [l['event_id'] for l in auto]},
                             pri='일정 지우기', keep='그대로 둘게요', done='캘린더 일정을 지웠어요'))
    wk = '%d-W%02d' % tuple(date.today().isocalendar()[:2])
    for f in fails:
        rec = cur.get(f['code'])
        if not rec or skip_reason(rec):
            continue
        if f['what'] == 'ambiguous':
            try:
                evs = json.loads(f['detail'])
            except ValueError:
                evs = []
            items.append(_ck(f['code'], rec, 'cal', 'calambig', [e.get('id') for e in evs],
                             q='이 공사로 보이는 일정이 있어요', qs=' · '.join(f"{_md(e['start'])} {e['title']}" for e in evs)[:80],
                             ask='이 일정이 이 공사 일정인가요?', why='겹치지 않게 새로 만들지 않고 기다리고 있어요. 맞는 일정을 골라 주세요.',
                             cmp=[['캘린더', ' · '.join(f"{_md(e['start'])} {e['title']}" for e in evs)[:240], 1]],
                             action={'type': 'callink', 'events': evs}, pri='이 일정이에요', keep='따로 새로 만들기',
                             done='일정을 이었어요'))
        elif f['what'] == 'save':
            # 옮기기·지우기·작업량 실패 — 일정은 있으니 [다시 넣기]가 아니라 달력에서 날짜를 보게(11-30 점검:
            #   예전엔 '못 넣었어요 [다시 넣기]'로 보이고 누르면 '넣었어요'라 했지만 아무것도 안 옮겨졌음)
            items.append(_ck(f['code'], rec, 'cal', 'calsave', [f['at']],
                             q='캘린더 일정을 옮기지 못했어요', qs=f"{_md(f['at'][:10])} 실패",
                             ask='달력에서 날짜를 확인해 주세요.',
                             why='날짜를 바꿨는데 캘린더 일정을 옮기지 못했어요. 달력에서 날짜를 맞춘 뒤 확인했다고 눌러 주세요.',
                             cmp=[['시트', _sp(*(span_of(rec) or ('', ''))), 0]],
                             action={'type': 'schedule', 'date': (span_of(rec) or ('', ''))[0]},
                             pri='일정 화면에서 보기', keep='확인했어요',
                             note='새 창에서 그날 일정 화면이 열려요. 날짜를 맞춘 뒤 아래 버튼을 눌러 주세요.'))
        else:
            restore_fail = f['what'] == 'restore'
            items.append(_ck(f['code'], rec, 'cal', 'calfail', [f['at'], wk],   # 주마다 다시(나중에 할게요가 영영 숨기지 않게)
                             q='지웠던 캘린더 일정을 되살리지 못했어요' if restore_fail else '캘린더에 일정을 못 넣었어요',
                             qs=f"{_md(f['at'][:10])} 실패",
                             ask='다시 넣어 볼까요?',
                             why=('공사를 다시 시작했는데 취소 때 지운 일정을 캘린더에 다시 넣지 못했어요.' if restore_fail
                                  else '구글 캘린더에 저장하지 못했어요. 잠시 뒤 다시 해 보면 대부분 들어가요.'),
                             cmp=[['시트', _sp(*(span_of(rec) or ('', ''))), 0]], action={'type': 'calensure'},
                             pri='다시 넣기', keep='나중에 할게요', done='캘린더에 일정을 넣었어요'))
    # 저장 뒤 캘린더 처리가 10분 넘게 안 끝남 = 서버 재시작 등으로 끊김(11-30 점검). 실패 기록이 있으면 그 줄이 묻는다
    fail_codes = {f['code'] for f in fails}
    for p in pend:
        rec = cur.get(p['code'])
        if not rec or p['code'] in fail_codes or skip_reason(rec):
            continue
        has = bool(by_code.get(p['code']))
        sp0 = (span_of(rec) or ('', ''))[0]
        items.append(_ck(p['code'], rec, 'cal', 'calpending', [p['at']] + ([] if has else [wk]),   # '나중에 할게요'만 주마다 다시
                         q='저장 뒤 캘린더 처리가 끊겼어요', qs=f"{_md(p['at'][:10])} 저장",
                         ask='달력에서 날짜를 확인해 주세요.' if has else '캘린더에 넣어 볼까요?',
                         why=('저장하는 중에 서버가 다시 켜져 캘린더 일정을 옮기거나 고치지 못했을 수 있어요.' if has
                              else '저장하는 중에 서버가 다시 켜져 캘린더에 일정을 넣지 못했을 수 있어요.'),
                         cmp=[['시트', _sp(*(span_of(rec) or ('', ''))), 0]],
                         **({'action': {'type': 'schedule', 'date': sp0}, 'pri': '일정 화면에서 보기', 'keep': '확인했어요',
                             'note': '새 창에서 그날 일정 화면이 열려요. 날짜를 맞춘 뒤 아래 버튼을 눌러 주세요.'} if has else
                            {'action': {'type': 'calensure'}, 'pri': '다시 넣기', 'keep': '나중에 할게요',
                             'done': '캘린더에 일정을 넣었어요'})))
    return items, suppress


STAGE_REMIND_DAYS = 7                                # 공사 종료(없으면 시작) 이만큼 전부터 '날짜 미정 공정' 묻기


def stage_items(cur: Dict[str, dict], plans: Dict[str, List[dict]], by_code: Dict[str, List[dict]],
                today: Optional[str] = None, skip: Optional[set] = None) -> List[dict]:
    """'확인할 공사' — 공정 분리 공사의 공정 질문. 너무 지난 공사(종료 60일 넘음)는 묻지 않는다.
      · 날짜를 정했는데 일정이 없는 공정(넣다 실패·구글에서 지움·꺼져 있을 때 날짜 넣음) → 다시 넣을까요?
        (만들기 실패 기록이 있는 공사는 그 줄이 [다시 넣기]로 묻으니 빼고)
      · 날짜 미정 공정 → 공사 종료 7일 전부터. [확인했어요]를 눌러도 다음 주에 다시 묻는다(잊지 않게)"""
    today = today or _today()
    soon = (date.fromisoformat(today) + timedelta(days=STAGE_REMIND_DAYS)).isoformat()
    old = (date.fromisoformat(today) - timedelta(days=60)).isoformat()
    week = list(date.fromisoformat(today).isocalendar())[:2]
    skip = skip or set()
    out = []
    for code, plan in plans.items():
        rec = cur.get(code)
        if not rec or skip_reason(rec) in ('취소 공사', '회사 주소(중고 판매)'):
            continue
        sp = span_of(rec)
        ref = (sp[1] if sp else '') or ''
        if not ref or ref < old:
            continue
        live = {l['event_id'] for l in by_code.get(code, [])}
        gap = [s for s in plan if s.get('date') and s.get('event_id', '') not in live]
        if gap and code not in skip:
            names = ', '.join(f"{s.get('stage')} {_md(s['date'])}" for s in gap)
            out.append(_ck(code, rec, 'cal', 'calstagegap', [[s.get('k'), s.get('date')] for s in gap],
                           q='일정이 없는 공정이 있어요', qs=names,
                           ask='공정 일정을 캘린더에 넣을까요?',
                           why='날짜를 정한 공정인데 캘린더에 이 공사 일정이 없어요. 넣다가 실패했거나 구글에서 지운 일정이에요.',
                           cmp=[['공정', ' · '.join(f"{x.get('stage')} {_md(x['date']) if x.get('date') else '미정'}" for x in plan), 1]],
                           action={'type': 'calensure'}, pri='다시 넣기', keep='그대로 둘게요', done='공정 일정을 넣었어요'))
        if ref > soon:
            continue
        undated = [s for s in plan if not s.get('date')]
        if not undated:
            continue
        names = ', '.join(s.get('stage', '') for s in undated)
        out.append(_ck(code, rec, 'cal', 'calstage', [[s.get('k') for s in undated], week],
                       q='날짜를 안 정한 공정이 있어요', qs=f'{names} · 날짜 미정',
                       ask='공정 날짜를 정해 주세요.',
                       why=f"공정을 나눈 공사인데 {names} 날짜가 아직 없어요. 공사 종료일이 {_md(ref)}이에요.",
                       cmp=[['공정', ' · '.join(f"{s.get('stage')} {_md(s['date']) if s.get('date') else '미정'}" for s in plan), 1]],
                       action={'type': 'project'}, pri='프로젝트 화면에서 보기', keep='확인했어요',
                       note='새 창에서 프로젝트 화면이 열려요. 공사 일정 칸에서 날짜를 넣으면 일정이 만들어져요. '
                            '하지 않기로 한 공정은 [빼기]를 눌러 주세요.'))
    return out


# ── 켜기 전 미리보기(쓰기 없음) ───────────────────────────────────────
def preview(records: List[dict], today: Optional[date] = None) -> dict:
    """앞으로 시작하는 공사 중 '만들 것 / 이어받을 것 / 만들지 않을 것' — 켜기 전에 부장님께 보여 드린다."""
    from dashboard.services import gw_schedule as sc
    today = today or date.today()
    todo = [r for r in records if span_of(r) and span_of(r)[0] >= today.isoformat()]
    if not todo:
        return {'create': [], 'link': [], 'skip': []}
    a = min(date.fromisoformat(span_of(r)[0]) for r in todo) - timedelta(days=SEARCH_PAD)
    b = max(date.fromisoformat(span_of(r)[1]) for r in todo) + timedelta(days=SEARCH_PAD)
    g = sc.google_events(a, b)
    if g.get('error'):
        raise RuntimeError(g['error'])
    out = {'create': [], 'link': [], 'skip': []}
    for r in todo:
        code = _s(r.get('프로젝트 코드'))
        why = skip_reason(r)
        if why:
            out['skip'].append({'code': code, 'why': why})
            continue
        found, maybe = find_manual(r, g['events'], records, with_maybe=True)
        if found:
            out['link'].append({'code': code, 'events': [f"{e['start']} {e['title']}" for e in found]})
        elif maybe:
            out.setdefault('ask', []).append({'code': code, 'events': [f"{e['start']} {e['title']}" for e in maybe]})
        else:
            ini = code.split('-')[-1] if '-' in code else ''
            out['create'].append({'code': code, 'span': span_of(r), 'owner_email': bool(owner_email(ini)),
                                  'title': build_title(ini, _s(r.get('시공자')), '', _s(r.get('현장 주소')), _s(r.get('공사 내용')))})
    return out
