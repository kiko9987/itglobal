"""그룹웨어 「일정」(2026-11-29 부장님) — 구글 캘린더 '아이티글로벌 일정공유'를 읽어 그룹웨어 달력으로 보여 준다.

- 일정공유 = yg@ 기본 캘린더. 매니저가 자기 캘린더에 일정을 만들고 yg@·office@ 를 초대하는 방식이라
  전 직원 캘린더에 함께 뜬다.
- 만들기·고치기·지우기(11-29 부장님 '내 일정 + 관리자'): 만들기는 누구나 — 그 사람 구글 캘린더에 만들고
  일정공유·전 직원 그룹을 초대(지금 손으로 하는 방식 그대로). 고치기·지우기는 그 일정을 만든 사람·맡은 사람(제목 이니셜)과
  관리자만, 그리고 **만든 사람 이름으로** 고친다(일정공유 쪽 사본만 고치면 다른 직원 캘린더엔 안 퍼짐).
  반복 일정은 구글에서만. 그사이 구글에서 바뀌었으면 덮어쓰지 않는다. 바꾼 것은 감사 기록(audit_logs)에.
- 휴가는 구글 '연차/공휴일' 캘린더를 다시 읽지 않고 그룹웨어 기록을 바로 쓴다(그 캘린더는 그룹웨어가 올리는 곳).
  보이는 종류는 leave_calendar.CAL_WHAT 과 같은 규칙 — 병가·보건 등은 '휴가'로만, 사유는 없음.
- 쉬는 날·공휴일(company_holidays), 확정된 달의 토요 휴무(sat_off)도 같은 달력에.
- 구글은 달마다 5분 캐시. 읽기에 실패하면 받아 둔 것을 '언제 받은 것'과 함께 보여 주고, 받아 둔 것도 없으면
  화면에 '못 읽었다'고 알린다(조용히 비우지 않음). 뒤에서 새로 받기가 실패해도 화면에 '언제 받은 것'을 알린다.
  오류 알림: 권한 오류는 바로(1시간에 한 번), 그 밖은 3번 이어서 실패할 때 한 번(11-30 점검).
- 권한: 서비스 계정 + 도메인 전체 위임(calendar.events)으로 회사 계정 이름(GW_SCHEDULE_CALENDAR_AS,
  없으면 GW_LEAVE_CALENDAR_AS)을 빌려 읽는다. calendarList 는 위임 범위 밖이라 쓰지 않는다.
"""
import os
import re
import threading
import time
from datetime import date, datetime, timedelta
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import quote

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

CACHE_SEC = 300            # 구글 다시 읽는 간격(5분)
STALE_KEEP_SEC = 86400     # 읽기 실패 때 대신 보여 줄 '받아 둔 것'을 얼마나 오래 쓰나
FORCE_MIN_SEC = 30         # [지금 새로 받기] 연타 막기
MAX_DAYS = 62              # 한 번에 묻는 범위(달 보기 6주 + 여유)

RECENT_WRITE_SEC = 180     # 저장한 뒤 이 시간 안에 받은 달은 30초만 믿음 — 일정공유 사본이 30초~1분 늦게 바뀜(11-30 점검)
RECENT_KEEP_SEC = 600      # 방금 저장한 일정을 기억해 두는 시간(_recent) — 그 뒤엔 구글 자료만 믿음
STREAK_ALERT = 3           # 권한 오류가 아닌 읽기 실패는 이만큼 이어지면 꼭 알림
AUTH_ALERT_SEC = 3600      # 권한 오류 꼭 알림 간격

# 잠금 둘(11-30 점검): _lock = 캐시 표·상태만 잠깐(구글을 기다리며 쥐지 않음),
#   _fetch_lock = '같은 달을 여러 명이 열어도 구글은 한 번만'(구글 읽는 동안 쥠). 저장 뒤 clear_cache 가 구글 읽기를 기다리지 않게
_lock = threading.Lock()
_fetch_lock = threading.Lock()
_cache: Dict[str, dict] = {}       # 'YYYY-MM' → {'at': 시각, 'events': [...], 'partial', 'settling'}
_gen = 0                           # clear_cache 마다 +1 — 그 전에 시작한 읽기 결과는 캐시에 넣지 않음(11-30 점검)
_last_write = 0.0                  # 마지막으로 일정을 저장한 시각(clear_cache)
# 방금 저장한 일정(만들기·고치기·지우기) — 일정공유 사본은 30초~1분 늦게 바뀌고 화면은 받아 둔 달을 먼저 보여 줘서,
#   공사 등록으로 만든 자동 일정이 새로 고침을 여러 번 해야 보였다(12-02 부장님 R4345-SJ). 저장 뒤 RECENT_WRITE_SEC 안에
#   받은 자료에는 우리가 아는 모습을 덧씌워 보여 준다. id → {'at': 저장 시각, 'ev': normalize 결과(None = 지움)}
_recent: Dict[str, dict] = {}
_failed: Dict[str, float] = {}     # 'YYYY-MM' → 마지막으로 못 받은 시각(받으면 지움) — 뒤에서 받기 실패도 화면에 알리려고
_fail_streak = 0                   # 이어진 읽기 실패 횟수(받으면 0)
_streak_alerted = False
_auth_alerted_at = 0.0
# 빠르게(11-29 부장님 '첫 페이지·달 넘길 때 오래 걸림' — 처음 여는 달 2.9~3.2초였음):
#   ① 화면은 5분 지난 달도 받아 둔 것을 바로 보여 주고 새로 받기는 뒤에서(stale_ok)
#   ② 여러 달은 동시에 받기(작업 스레드 3개) ③ 구글 연결은 스레드마다 하나 만들어 다시 씀(googleapiclient 는 스레드 공유 금지)
#   ④ 화면 앞뒤 달 미리 받기 ⑤ 서버가 4분마다 이번 달 앞뒤를 미리 받아 둠(warm)
_refreshing: set = set()           # 뒤에서 받는 중인 달
_tls = threading.local()
_pool = None
_pool_lock = threading.Lock()
READER_TTL = 2700                  # 연결을 45분마다 새로(인증 갱신은 google-auth 가 하지만 오래 묵히지 않게)
POOL_WORKERS = 3

# 회사 전체 캘린더라 보이는 휴가 종류는 leave_calendar.CAL_WHAT 과 같게(11-25 부장님 규칙)
_LEAVE_SHOWN = ('연차', '군소집훈련')
_LEAVE_PREFIX = (('경조사', '경조사 휴가'), ('배우자 출산', '배우자 출산 휴가'), ('보상', '보상 휴가'))

_INITIAL_RE = re.compile(r'^\(?(?:오전|오후)?\)?([A-Za-z]{2,3})(?=[\s:(아]|$)')


def calendar_id() -> str:
    return (os.getenv('GW_SHARED_CALENDAR_ID') or '').strip()


def enabled() -> bool:
    return bool(calendar_id())


def guests() -> List[str]:
    """새 일정에 기본으로 넣을 참석자 — 일정공유 캘린더 + 전 직원 그룹(.env GW_SCHEDULE_GUESTS).
    지금 쓰는 방식(매니저 캘린더에 만들고 yg@·office@ 초대)을 [일정 만들기] 링크가 대신 채워 준다."""
    out = [calendar_id()] if calendar_id() else []
    for g in (os.getenv('GW_SCHEDULE_GUESTS') or '').split(','):
        g = g.strip()
        if g and '@' in g and g not in out:
            out.append(g)
    return out


def _service(subject: str = ''):
    """호출마다 새로 만든다(googleapiclient 는 스레드 공유 금지). subject = 이름을 빌릴 회사 계정(없으면 일정공유 읽는 계정)."""
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds_file = (os.getenv('GOOGLE_CREDENTIALS_FILE') or os.getenv('GOOGLE_APPLICATION_CREDENTIALS')
                  or 'credentials.json')
    creds = service_account.Credentials.from_service_account_file(
        creds_file, scopes=['https://www.googleapis.com/auth/calendar.events'])
    who = (subject or os.getenv('GW_SCHEDULE_CALENDAR_AS') or os.getenv('GW_LEAVE_CALENDAR_AS') or '').strip()
    if who:
        creds = creds.with_subject(who)
    return build('calendar', 'v3', credentials=creds, cache_discovery=False)


# ── 담당자 ───────────────────────────────────────────────────────────
def owner_names() -> Dict[str, str]:
    """이니셜 → 이름 (공사 코드 접미사 표). 실패하면 빈 표 — 이니셜만 보인다(그때 받은 일정은 오래 캐시하지 않음)."""
    try:
        from dashboard.services import staff_directory
        return {k.upper(): v for k, v in staff_directory.suffix_to_owner().items()}
    except Exception as e:
        logger.warning(f'[일정] 담당자 표 읽기 실패 — 이니셜만 표시: {e}')
        return {}


# 담당자 목록에 늘 나오는 부서 — 그 달 일정이 없어도(11-29 부장님 "기술영업은 퇴사자 빼고 다").
#   인사카드(퇴사 아님) × 이니셜 표를 화면을 열 때마다 새로 맞춘다 → 새로 입사해 로그인하면(이니셜이 생기면) 저절로 들어옴.
#   부서를 겸하면('CEO · 기술영업', JW·YG) 겸한 부서로도 친다(11-29 부장님, hr.dept_roles).
TEAM_DEPARTMENTS = ('기술영업',)


def team_codes(names: Dict[str, str]) -> List[str]:
    """늘 보일 담당자 이니셜 — 기술영업·CEO 재직·휴직자 중 이니셜이 있는 사람. 실패하면 [](일정 있는 사람만 보임)."""
    try:
        from dashboard.services import hr
        people = hr.list_people()                       # 퇴사자 빠짐
        roles = hr.dept_roles
    except Exception as e:
        logger.warning(f'[일정] 인사카드 읽기 실패 — 담당자 목록은 일정 있는 사람만: {e}')
        return []
    by_name = {}
    for code, who in names.items():
        by_name.setdefault(who, code)
    out = []
    for p in people:
        code = by_name.get((p.get('name') or '').strip())
        if code and set(roles(p.get('department') or '')) & set(TEAM_DEPARTMENTS) and code not in out:
            out.append(code)
    return out


def our_crew() -> List[dict]:
    """우리 시공팀(정규 종연·태현 + 일용직) [{short, full}] — 제목엔 성 뺀 이름('아이티(2) 태현,종연')."""
    try:
        from dashboard.services.project_checks import OUR_CREW
        return [{'short': s, 'full': f} for s, f in OUR_CREW.items()]
    except Exception as e:      # 만들기 창 이름 버튼이 빠짐 — 기록은 남김(11-30 점검)
        logger.warning(f'[일정] 우리 시공팀 명단 읽기 실패 — 이름 버튼 없이: {type(e).__name__}: {e}')
        return []


def crew_names() -> List[str]:
    try:
        from dashboard.services.project_checks import OUTSIDE_CREW
        return ['아이티'] + list(OUTSIDE_CREW)
    except Exception as e:
        logger.warning(f'[일정] 협력 시공팀 명단 읽기 실패 — 아이티만: {type(e).__name__}: {e}')
        return ['아이티']


# 일정이 비는지 지켜볼 팀에서 뺄 곳 — 우성덕트는 덕트만 맡는 협력업체라 늘 채워 줄 팀이 아님(11-30)
IDLE_SKIP = {'우성덕트', '김석홍'}     # 김석홍 = 세척 팀장님 — 세척은 사이드 사업이라 일정을 꼭 채워 줄 팀이 아님(12-02 부장님)
# 거래를 끝낸 외주 팀장님(11-30 부장님) — 빈 팀·만들기 창 시공팀 목록에서 뺌. 옛 일정 제목은 그대로 알아보게
#   project_checks.OUTSIDE_CREW 에는 남겨 둠(확인할 공사·시공팀 목록이 옛 일정을 '기타'로 잘못 묶지 않게)
ENDED_CREW = {'이종혁'}               # 김석홍은 거래 중(세척) — 12-02 부장님, 위 IDLE_SKIP 으로 옮김


def watch_crews() -> List[str]:
    """일정이 비는 날을 보여 줄 외주 팀장님(11-30 영업 건의 — 외주 팀은 일정이 끊기지 않게 계속 채워 줘야 하는 관계).
    우리 시공팀(아이티)·덕트 협력업체는 뺌. 명단을 못 읽으면 crew_names 가 '아이티'만 주므로 빈 목록 → 화면에 안 보임(경고는 그쪽에서 남김)."""
    return [c for c in crew_names() if c != '아이티' and c not in IDLE_SKIP and c not in ENDED_CREW]


def active_staff(names: Dict[str, str]) -> List[dict]:
    """일정 만들기 '담당' 고르기 — 왼쪽 담당자 목록과 같은 사람(기술영업·CEO 재직·휴직자, 퇴사자 빠짐).
    11-30 부장님: 퇴사자 빼기 → 경영지원(SB)도 빼고 기술영업·CEO만. 일정공유는 현장·영업 일정이라서.
    인사카드를 못 읽으면 이니셜 표 전체(고를 수 없는 것보다 낫다). 목록 밖 사람이 맡은 옛 일정을 고칠 땐 화면이 그 이니셜을 그대로 둔다."""
    team = set(team_codes(names))
    return [{'code': c, 'name': n} for c, n in sorted(names.items(), key=lambda kv: kv[1])
            if not team or c in team]


def my_initial(name: str, names: Optional[Dict[str, str]] = None) -> str:
    """로그인한 사람의 이니셜(없으면 '')."""
    name = (name or '').strip()
    if not name:
        return ''
    for code, who in (names if names is not None else owner_names()).items():
        if who == name:
            return code
    return ''


def owner_of(title: str, organizer: str, codes) -> str:
    """담당 이니셜 — 제목 맨 앞 이니셜(JW·(오전)MW·TH아이티…)이 아는 이니셜이면 그것, 아니면 만든 사람 메일 앞부분."""
    m = _INITIAL_RE.match((title or '').strip())
    if m and m.group(1).upper() in codes:
        return m.group(1).upper()
    local = (organizer or '').split('@')[0].upper()
    return local if local in codes else ''


# ── 구글 일정 → 화면용 ───────────────────────────────────────────────
def _d(s: str) -> Optional[date]:
    try:
        return date.fromisoformat(str(s)[:10])
    except (TypeError, ValueError):
        return None


def _dt(s: str) -> Optional[datetime]:
    try:
        return datetime.fromisoformat(str(s).replace('Z', '+00:00'))
    except (TypeError, ValueError):
        return None


try:
    from zoneinfo import ZoneInfo
    _KST = ZoneInfo('Asia/Seoul')
except Exception:          # tzdata 가 없는 PC — +9 고정
    from datetime import timezone
    _KST = timezone(timedelta(hours=9))


def _local(dt_: datetime) -> datetime:
    """구글 시각(+09:00 등) → 서울 시각(벽시계, 시간대 없음)."""
    if dt_.tzinfo is None:
        return dt_
    return dt_.astimezone(_KST).replace(tzinfo=None)


def normalize(ev: dict, codes, names: Dict[str, str]) -> Optional[dict]:
    """구글 일정 하나 → {id, title, start, end(그날 포함), all_day, time, time_end, owner, owner_name, link, desc, place}.
    참석자 메일은 담지 않는다."""
    if ev.get('status') == 'cancelled':
        return None
    st, en = ev.get('start') or {}, ev.get('end') or {}
    if st.get('date'):
        s, e = _d(st['date']), _d(en.get('date') or st['date'])
        if not s:
            return None
        e = (e - timedelta(days=1)) if e and e > s else s          # 종일 일정 끝은 다음 날(구글 규칙)
        t1 = t2 = ''
        all_day = True
    else:
        a, b = _dt(st.get('dateTime')), _dt(en.get('dateTime') or st.get('dateTime'))
        if not a:
            return None
        a, b = _local(a), _local(b or a)
        s = a.date()
        # 밤 12시에 끝나면 그 전날까지(11/23 00:00 ~ 11/26 00:00 → 23~25일)
        e = (b - timedelta(seconds=1)).date() if b > a else s
        if e < s:
            e = s
        t1, t2 = a.strftime('%H:%M'), b.strftime('%H:%M')
        all_day = False
        if t1 == '00:00' and t2 == '00:00':     # 시간 일정인데 하루 단위로 잡은 것 — 종일처럼 보여 줌
            t1 = t2 = ''
            all_day = True
    title = (ev.get('summary') or '').strip() or '(제목 없음)'
    owner = owner_of(title, (ev.get('organizer') or {}).get('email', ''), codes)
    desc = re.sub(r'<[^>]+>', ' ', ev.get('description') or '')
    desc = re.sub(r'[ \t]+', ' ', desc).strip()[:1000]
    return {
        'id': ev.get('id') or '', 'title': title,
        'start': s.isoformat(), 'end': e.isoformat(), 'all_day': all_day,
        'time': t1, 'time_end': t2,
        'owner': owner, 'owner_name': names.get(owner, ''),
        'link': ev.get('htmlLink') or '', 'desc': desc, 'place': (ev.get('location') or '').strip()[:200],
        'recurring': bool(ev.get('recurringEventId') or ev.get('recurrence')), 'updated': ev.get('updated') or '',
        # 고칠 수 있는지 판단용(화면엔 안 보냄 — public_event 가 뺌)
        '_org': ((ev.get('organizer') or {}).get('email') or '').lower(),
        '_creator': ((ev.get('creator') or {}).get('email') or '').lower(),
    }


def _month_range(month: str) -> Tuple[datetime, datetime]:
    y, m = (int(x) for x in month.split('-'))
    a = datetime(y, m, 1, tzinfo=_KST)
    b = datetime(y + (m == 12), (m % 12) + 1, 1, tzinfo=_KST)
    return a, b


def _reader():
    """일정공유 읽기용 연결 — 스레드마다 하나 만들어 다시 쓴다(매번 만들면 인증까지 1초 넘게 걸렸음)."""
    s = getattr(_tls, 'svc', None)
    if s is None or time.time() - getattr(_tls, 'at', 0.0) > READER_TTL:
        s = _service()
        _tls.svc, _tls.at = s, time.time()
    return s


def _executor():
    global _pool
    with _pool_lock:
        if _pool is None:
            from concurrent.futures import ThreadPoolExecutor
            _pool = ThreadPoolExecutor(max_workers=POOL_WORKERS, thread_name_prefix='gw-schedule')
    return _pool


def _settling_now() -> bool:
    """방금(3분 안) 일정을 저장했나 — 그때 받은 달은 일정공유 사본이 아직 옛 모습일 수 있음(11-30 점검)."""
    return 0 <= time.time() - _last_write < RECENT_WRITE_SEC


def _ttl(c: dict, force: bool = False) -> int:
    """받아 둔 달을 얼마나 믿나 — 담당자 표 없이 받은 달(partial)·저장 직후 받은 달(settling)·[지금 새로 받기]는 30초."""
    if c.get('dirty'):           # 저장 뒤 '새로 받아야 함' — 화면(stale_ok)은 받아 둔 것을 바로 쓰고 뒤에서 새로 받음
        return 0
    return FORCE_MIN_SEC if (force or c.get('partial') or c.get('settling')) else CACHE_SEC


def _load(cal: str, need: List[str], now: float, svc=None, parallel: bool = True,
          got: Optional[Dict[str, dict]] = None) -> str:
    """need 달들을 구글에서 받아 _cache 에 넣는다. 반환 = 직원에게 보일 실패 문구(없으면 '').
    got 을 주면 받은 달을 거기에도 담는다 — 읽는 사이 clear_cache 로 캐시에 못 넣은 달도 이번 화면엔 보이게(11-30 점검)."""
    with _lock:
        gen0 = _gen                  # 읽기 시작 때 세대 — 그사이 저장(clear_cache)이 있었으면 캐시에 넣지 않음
    names = owner_names()
    names_ok = bool(names)          # 빈 표 = 못 읽음(직원이 있으니 실제로 빌 일은 없음)
    codes = set(names) | {'YG'}

    def one(m: str) -> None:
        try:
            raw = _fetch_month(svc or _reader(), cal, m)
            evs = [x for x in (normalize(e, codes, names) for e in raw) if x]
        except Exception:
            with _lock:
                _failed[m] = now
            raise
        entry = {'at': now, 'events': evs, 'partial': not names_ok, 'settling': _settling_now()}
        if got is not None:
            got[m] = entry
        with _lock:
            _failed.pop(m, None)
            if _gen == gen0:
                _cache[m] = entry
            else:                    # 읽는 사이 저장됨 — 옛 모습이 새 캐시를 덮지 않게 버림
                logger.debug(f'[일정] {m} 읽는 사이 저장이 있어 캐시에 넣지 않음')

    errors = []
    if svc is not None or not parallel or len(need) == 1:
        for m in need:
            try:
                one(m)
            except Exception as e:
                errors.append(e)
                if svc is not None:      # 시험·주어진 연결은 예전처럼 첫 실패에서 멈춤
                    break
    else:
        futs = [_executor().submit(one, m) for m in need]
        for f in futs:
            try:
                f.result(timeout=60)
            except Exception as e:
                errors.append(e)
    if errors:
        e = errors[0]
        _read_failed(f'구글 캘린더 읽기 실패({cal}): {type(e).__name__}: {str(e)[:200]}', e)
        return '구글 캘린더를 지금 읽지 못했어요.'
    _read_ok()
    return ''


def _refresh_async(cal: str, months: List[str]) -> None:
    """뒤에서 새로 받기 — 같은 달을 겹쳐 받지 않는다. 화면은 기다리지 않는다."""
    with _lock:
        months = [m for m in months if m not in _refreshing]
        _refreshing.update(months)
    if not months:
        return

    def go():
        try:
            # 실패는 _load 가 달마다 _failed 에 적음 → 다음 화면이 '언제 받은 것'을 알림(11-30 점검)
            _load(cal, months, time.time(), parallel=False)
        except Exception as e:
            logger.warning(f'[일정] 뒤에서 새로 받기 실패: {type(e).__name__}: {str(e)[:200]}')
        finally:
            with _lock:
                _refreshing.difference_update(months)
    try:
        _executor().submit(go)
    except Exception as e:      # 서버 끄는 중 등
        with _lock:
            _refreshing.difference_update(months)
        logger.debug(f'[일정] 뒤에서 받기 못 맡김: {e}')


def prefetch(start: date, end: date) -> None:
    """화면 앞뒤 달을 뒤에서 미리 받아 둔다 — 달을 넘길 때 바로 보이게."""
    cal = calendar_id()
    if not cal:
        return
    now = time.time()
    before = (start.replace(day=1) - timedelta(days=1)).strftime('%Y-%m')
    after = (end.replace(day=1) + timedelta(days=32)).replace(day=1).strftime('%Y-%m')
    stale = [m for m in (before, after) if not (_cache.get(m) and now - _cache[m]['at'] < _ttl(_cache[m]))]
    if stale:
        _refresh_async(cal, stale)


def warm(today: Optional[date] = None) -> dict:
    """서버가 미리 받기(4분마다) — 지난달~다다음달을 늘 새로 둔다. 화면을 연 사람이 기다리지 않게."""
    today = today or date.today()
    first = today.replace(day=1)
    last = (first + timedelta(days=95)).replace(day=1) - timedelta(days=1)
    return google_events(first - timedelta(days=1), last)


def _fetch_month(svc, cal: str, month: str) -> List[dict]:
    a, b = _month_range(month)
    out, token = [], None
    for _ in range(20):                 # 2,500건 × 20쪽 — 넘을 일 없음(한 달 100건 안팎)
        r = svc.events().list(calendarId=cal, timeMin=a.isoformat(), timeMax=b.isoformat(), singleEvents=True,
                              orderBy='startTime', maxResults=2500, pageToken=token).execute(num_retries=2)
        out += r.get('items', [])
        token = r.get('nextPageToken')
        if not token:
            break
    return out


_AUTH_WORDS = ('unauthorized_client', 'access_denied', 'invalid_grant')


def _is_auth_error(e: Exception) -> bool:
    """권한·위임 오류(403, 위임 끊김) — 저절로 안 풀려 사람이 고쳐야 하는 것."""
    status = getattr(getattr(e, 'resp', None), 'status', None)
    text = str(e)
    return status == 403 or any(w in text for w in _AUTH_WORDS)


def _read_failed(msg: str, e: Exception) -> None:
    """읽기 실패 알림(11-30 점검 — 예전엔 하루 한 번이라 새벽 일시 503 이 그날 알림을 다 써 버렸음).
    권한 오류 → 바로 꼭 알림(1시간에 한 번). 그 밖 → 경고, 3번 이어서 실패하면 그때 한 번 꼭 알림."""
    global _fail_streak, _streak_alerted, _auth_alerted_at
    with _lock:
        _fail_streak += 1
        streak = _fail_streak
        if _is_auth_error(e):
            loud = time.time() - _auth_alerted_at >= AUTH_ALERT_SEC
            if loud:
                _auth_alerted_at = time.time()
            why = '권한 오류'
        else:
            loud = streak >= STREAK_ALERT and not _streak_alerted
            if loud:
                _streak_alerted = True
            why = f'{streak}번 이어서 실패'
    if loud:
        logger.error(f'[일정] {msg} ({why})', extra={'force_alert': True})
    else:
        logger.warning(f'[일정] {msg} ({why})')


def _read_ok() -> None:
    global _fail_streak, _streak_alerted
    with _lock:
        _fail_streak, _streak_alerted = 0, False


def _stamp(at: float) -> str:
    d = datetime.fromtimestamp(at)
    return f'{d.month}/{d.day} {d.hour}:{d.minute:02d}'


def _months(start: date, end: date) -> List[str]:
    out, m = [], start.replace(day=1)
    while m <= end:
        out.append(m.strftime('%Y-%m'))
        m = (m + timedelta(days=32)).replace(day=1)
    return out


def google_events(start: date, end: date, force: bool = False, svc=None, now: Optional[float] = None,
                  stale_ok: bool = False) -> dict:
    """start~end 에 걸친 일정공유 일정. 반환 {events, fetched_at, stale, error}.
    fetched_at = 가장 오래된 달을 받은 시각(화면에 'HH:MM 기준'). error 는 직원에게 보일 문구.
    stale_ok = 5분 지난 달도 받아 둔 것(하루 안·담당자 표 읽고 받은 것)을 바로 쓰고 새로 받기는 뒤에서(화면용)."""
    cal = calendar_id()
    if not cal:
        return {'events': [], 'fetched_at': None, 'stale': False, 'error': '', 'off': True}
    now = now or time.time()
    months = _months(start, end)
    with _lock:      # 이 화면이 본 캐시 — 사이에 다른 사람 저장으로 비워져도 이번 화면이 빈 달이 되지 않게(11-30 점검)
        snap = {m: _cache[m] for m in months if m in _cache}

    def fresh(m: str) -> bool:
        c = _cache.get(m)
        if not c:
            return False
        # 담당자 표를 못 읽고 받은 달(partial)은 30초만 — 이니셜만 보이는 것이 5분 묵지 않게(11-29 점검)
        # 저장 직후(3분 안) 받은 달(settling)도 30초만 — 일정공유 사본이 바뀌기 전 모습이 5분 묵지 않게(11-30 점검)
        return now - c['at'] < _ttl(c, force)

    need = [m for m in months if not fresh(m)]
    error = ''
    if need and stale_ok and not force and svc is None:
        usable = [m for m in need if _cache.get(m) and not _cache[m].get('partial')
                  and now - _cache[m]['at'] <= STALE_KEEP_SEC]
        if usable:
            _refresh_async(cal, usable)
            need = [m for m in need if m not in usable]
    got: Dict[str, dict] = {}
    if need:
        with _fetch_lock:     # 동시에 여러 명이 열어도 구글은 한 번만(캐시 표 잠금과 따로 — 저장이 이걸 기다리지 않음)
            need = [m for m in need if not fresh(m)]
            if need:
                error = _load(cal, need, now, svc=svc, got=got)
    seen, events, oldest, missing = set(), [], None, []
    month_at: Dict[str, float] = {}      # 달마다 받은 시각 — 방금 저장한 일정 덧씌우기(_overlay)
    behind = None        # 뒤에서 새로 받기에 실패한 채 보여 주는 달 중 가장 오래 받은 시각
    a, b = start.isoformat(), end.isoformat()
    for m in months:
        c = got.get(m) or _cache.get(m) or snap.get(m)      # 이번에 받은 것 먼저 — 저장 뒤 '새로 받아야 함' 표시만 남은 옛 달이
        #   방금 구글에서 받은 달을 가리던 것(11-30 점검: 자동 일정 이어받기가 옛 목록으로 짝짓기·하루 묵으면 '받지 못함')
        if not c or now - c['at'] > STALE_KEEP_SEC:      # 받아 둔 것이 없거나 하루 넘게 묵음 → 그 달은 비움
            missing.append(m)                            # '받아 둔 일정'으로 보이지 않게 따로 알림(11-29 점검)
            continue
        oldest = c['at'] if oldest is None else min(oldest, c['at'])
        month_at[m] = c['at']
        f = _failed.get(m)
        if f is not None and (f >= c['at'] or now - c['at'] > CACHE_SEC * 3):
            # 받아 둔 뒤 새로 받기에 실패함 — 뒤에서 받기 실패도 '오류 없음'으로 보이지 않게(11-30 점검)
            behind = c['at'] if behind is None else min(behind, c['at'])
        for ev in c['events']:
            if ev['id'] in seen or ev['end'] < a or ev['start'] > b:   # 달 경계에 걸친 일정은 두 달에 다 있음
                continue
            seen.add(ev['id'])
            events.append(ev)
    events = _overlay(events, seen, month_at, a, b)
    if error and not events and oldest is None:
        error = '구글 캘린더를 읽지 못했어요. 잠시 뒤 다시 열어 주세요.'
    elif error and missing:
        error += ' ' + ', '.join(f'{int(m[5:])}월' for m in missing) + ' 일정은 받지 못해 비어 있어요.'
    elif not error and missing:
        # 오류 없이 달이 빈 경우(받는 사이 저장이 캐시를 비움 등) — '일정 0건인 달'로 보이면 팀장님이 모두 '대기'로 보임(11-30 점검)
        error = ', '.join(f'{int(m[5:])}월' for m in missing) + ' 일정은 받지 못해 비어 있어요. 잠시 뒤 새로 고쳐 주세요.'
    elif not error and behind is not None:
        error = f'구글 캘린더를 지금 읽지 못했어요. 보이는 일정은 {_stamp(behind)}에 받은 것이에요.'
        if missing:
            error += ' ' + ', '.join(f'{int(m[5:])}월' for m in missing) + ' 일정은 받지 못해 비어 있어요.'
    events.sort(key=lambda x: (x['start'], -(_d(x['end']) - _d(x['start'])).days, not x['all_day'], x['time'], x['title']))
    fetched = datetime.fromtimestamp(oldest).strftime('%Y-%m-%d %H:%M') if oldest else None
    return {'events': events, 'fetched_at': fetched, 'stale': bool(error) and oldest is not None, 'error': error,
            'off': False, 'missing': missing if error else []}


def _forget_gone(event_id: str) -> None:
    """구글에 이미 없는 일정 — 받아 둔 달력에서 빼고 공사 연결도 '지워짐'으로(안 하면 이력에 남고 자동 일정이 다시 안 생김)."""
    remember(event_id, None)
    clear_cache()
    try:
        from dashboard.services import auto_calendar as ac
        ln = ac.link_by_event(event_id)
        if ln and ln['state'] == 'live':
            ac._update_link(event_id, state='gone', reason='지우려 했는데 이미 없음')
    except Exception as e:
        logger.error(f'[일정] 이미 없는 일정 연결 정리 실패 {event_id}: {type(e).__name__}: {e}', exc_info=True)


def clear_cache() -> None:
    """일정을 저장한 뒤 부른다(이 파일·auto_calendar). 받아 둔 달마다 '새로 받아야 함'(dirty) 표시를 하고 세대를 올려
    그 전에 시작한 읽기 결과는 버리고, 저장 시각을 적어 3분 동안 받은 달은 30초만 믿게 한다. 구글 읽기(_fetch_lock)를 기다리지 않는다.
    예전엔 통째로 비워서, 누가 저장하면 다음 미리 받기(4분)까지 달을 넘길 때마다 구글을 기다렸다(1~5초 로딩, 11-30 부장님
    '날짜 이동할 때 로딩'). 화면은 표시된 달을 바로 쓰고 뒤에서 새로 받고, 정확해야 하는 곳(stale_ok 아님)은 새로 받는다."""
    global _gen, _last_write
    with _lock:
        for m, c in list(_cache.items()):
            _cache[m] = dict(c, dirty=True)
        _gen += 1
        _last_write = time.time()


_side_ver = 0                       # 구글 밖 표시(발주 표시 등)를 바꾼 횟수 — 화면 새로 받기만 깨움(구글 캐시·세대는 그대로)


def write_ver() -> int:
    """일정 저장 횟수(서버 켠 뒤) — 화면이 짧게 물어보고 바뀌었으면 새로 받는다(구글은 읽지 않음, 12-02).
    발주 표시처럼 구글 밖 표시가 바뀌어도 올라감(12-04 점검 — 다른 직원 화면에 5분 늦게 보였음)."""
    with _lock:
        return _gen + _side_ver


def bump_side_ver() -> None:
    """구글 일정은 그대로고 우리 DB 표시만 바뀌었을 때 — 다른 화면이 20초 안에 새로 받게. _gen 은 안 올림
    (_gen 을 올리면 그사이 읽던 구글 결과를 캐시에 못 넣어 구글을 다시 읽음)."""
    global _side_ver
    with _lock:
        _side_ver += 1


def remember(event_id: str, ev: Optional[dict], made: bool = False) -> None:
    """방금 저장한 일정을 기억 — ev 는 normalize 결과(만들기·고치기), None 은 지움. made = 새로 만든 일정.
    clear_cache 보다 먼저 부른다 — 그 사이 화면이 새 ver 를 받고 이 일정은 못 받는 틈이 없게(12-02 점검). ver 도 올린다."""
    global _gen
    if not event_id:
        return
    if ev is not None and (not ev or ev.get('id') != event_id):
        # 모르는 모습을 '지움'으로 적으면 있는 일정이 화면·짝짓기에서 빠짐 — 기억하지 않음(12-02 점검)
        logger.warning(f'[일정] 방금 저장한 일정 기억 건너뜀 {event_id}: 저장 결과를 읽지 못함')
        return
    now = time.time()
    with _lock:
        for k in [k for k, v in _recent.items() if now - v['at'] > RECENT_KEEP_SEC]:
            del _recent[k]
        _recent[event_id] = {'at': now, 'ev': dict(ev) if ev else None, 'made': bool(made and ev)}
        _gen += 1


def just_made(event_id: str) -> bool:
    """방금(RECENT_WRITE_SEC 안) 새로 만든 일정 — 일정공유에서 아직 못 찾을 수 있음(고친 일정은 아님)."""
    with _lock:
        r = _recent.get(event_id)
    return bool(r and r.get('made') and time.time() - r['at'] < RECENT_WRITE_SEC)


def still_at_owner(event_id: str, factory) -> bool:
    """방금 만든 일정이 일정공유에 아직 없을 때 — 만든 사람 캘린더에는 있나(= 사본이 늦는 것). 없으면(404·취소) 그사이
    사람이 지운 것. 만든 사람 캘린더도 못 읽으면 '있음'으로 본다(지워짐으로 잘못 정리하는 쪽이 더 나쁨)."""
    if not just_made(event_id):
        return False
    with _lock:
        org = ((_recent.get(event_id) or {}).get('ev') or {}).get('_org', '')
    if not org:
        return True
    try:
        raw = factory(org).events().get(calendarId='primary', eventId=event_id).execute()
    except Exception as e:
        if getattr(getattr(e, 'resp', None), 'status', None) in (404, 410):
            return False
        logger.warning(f'[일정] 방금 만든 일정 확인(만든 사람 캘린더) 실패 {event_id}: {type(e).__name__}: {e}')
        return True
    return (raw or {}).get('status') != 'cancelled'


def _overlay(events: List[dict], seen: set, month_at: Dict[str, float], a: str, b: str) -> List[dict]:
    """받은 일정에 방금 저장한 것을 덧씌움 — 그 달을 저장 뒤 RECENT_WRITE_SEC 안에(또는 저장 전에) 받았을 때만.
    그보다 뒤에 받은 달은 구글이 맞다(그사이 사람이 구글에서 고쳤을 수 있음)."""
    with _lock:
        recent = {k: dict(v) for k, v in _recent.items()}
    if not recent or not month_at:
        return events
    oldest = min(month_at.values())
    by_id = {e['id']: i for i, e in enumerate(events)}
    drop = set()
    def months_of(e: dict) -> List[str]:
        return [m for m in month_at if e['start'][:7] <= m <= e['end'][:7]]

    for eid, r in recent.items():
        ev = r['ev']
        old = events[by_id[eid]] if eid in by_id else None
        # 받은 시각 = 새 모습이 놓일 달 + 옛 모습이 든 달(달을 넘겨 옮긴 일정은 두 달 다), 지움은 옛 모습이 든 달
        ms = set(months_of(old) if old else []) | set(months_of(ev) if ev else [])
        got_at = min(month_at[m] for m in ms) if ms else oldest
        if got_at >= r['at'] + RECENT_WRITE_SEC:         # 저장하고 한참 뒤 받은 자료 — 구글이 맞음
            continue
        if ev is None:                                   # 지움 — 지우기 전에 받은 달에 남아 있으면 뺌
            if old is not None:
                drop.add(eid)
            continue
        if ev['end'] < a or ev['start'] > b:             # 고쳐서 이 기간 밖으로 옮겼으면 옛 모습도 뺌
            if eid in by_id:
                drop.add(eid)
            continue
        if eid in by_id:
            events[by_id[eid]] = dict(ev)
        else:
            events.append(dict(ev))
            seen.add(eid)
    return [e for e in events if e['id'] not in drop] if drop else events


# ── 그룹웨어 기록 ────────────────────────────────────────────────────
def leave_what(entry: dict) -> str:
    """휴가 종류 표기 — 회사 전체 캘린더와 같은 규칙. 반차는 '오전 반차', 병가·보건 등은 '휴가'."""
    if entry.get('half'):
        return f"{entry['half']} 반차"
    t = (entry.get('type') or '').strip()
    if t in _LEAVE_SHOWN:
        return t
    for pre, label in _LEAVE_PREFIX:
        if t.startswith(pre):
            return label
    return '휴가'


def leave_items(start: date, end: date) -> List[dict]:
    """승인된 휴가만 [{id, name, what, start, end}] — 사유·승인 대기는 넣지 않는다."""
    from dashboard.services import leave_view
    out, seen = [], set()
    a, b = start.isoformat(), end.isoformat()
    for m in _months(start, end):
        y, mo = (int(x) for x in m.split('-'))
        for e in leave_view.calendar(y, mo):
            if e.get('status') != leave_view.ST_OK or e['end'] < a or e['start'] > b:
                continue
            key = f"{e.get('source')}:{e.get('id')}"
            if key in seen:
                continue
            seen.add(key)
            out.append({'id': key, 'name': e['name'], 'what': leave_what(e), 'start': e['start'], 'end': e['end']})
    out.sort(key=lambda x: (x['start'], x['name']))
    return out


def holidays(start: date, end: date) -> List[dict]:
    from dashboard.services import company_holidays as ch
    a, b = start.isoformat(), end.isoformat()
    out = []
    for m in _months(start, end):
        y, mo = (int(x) for x in m.split('-'))
        out += [{'day': h['day'], 'name': h['name']} for h in ch.month_days(y, mo) if a <= h['day'] <= b]
    return out


def holidays_note(start: date, end: date) -> str:
    """공휴일·회사 쉬는 날을 못 불러왔으면 화면에 보일 한 줄(빨간 날이 빠졌을 수 있음, 11-29 점검)."""
    try:
        from dashboard.services import company_holidays as ch
        return ch.problem(range(start.year, end.year + 1))
    except Exception as e:
        logger.error(f'[일정] 쉬는 날 상태 확인 실패: {type(e).__name__}: {e}')
        return '쉬는 날을 불러오지 못했어요.'


def birthdays(start: date, end: date) -> List[dict]:
    """직원 생일(재직·휴직, 월·일만) — 날짜 줄에 이름만. 2월 29일생은 평년엔 28일(11-30 부장님)."""
    from dashboard.services import hr
    out = []
    for name, m, d in hr.birthdays_month_day():
        for y in range(start.year, end.year + 1):
            try:
                day = date(y, m, d)
            except ValueError:
                day = date(y, 2, 28) if (m, d) == (2, 29) else None
            if day and start <= day <= end:
                out.append({'day': day.isoformat(), 'name': name})
    out.sort(key=lambda x: (x['day'], x['name']))
    return out


def sat_off(start: date, end: date) -> List[dict]:
    """확정된 달의 토요 휴무만(구글 캘린더에 올라가는 것과 같게)."""
    from dashboard.services import sat_off as so
    a, b = start.isoformat(), end.isoformat()
    out = []
    for m in _months(start, end):
        y, mo = (int(x) for x in m.split('-'))
        full = so.full_days(m)      # 관리자가 정한 전체 휴무 토요일 — 막대는 '전체 스케줄 휴무'(구글 '📅 [전체] …'와 같게, 11-29 부장님)
        out += [{'day': s['day'], 'names': list(s['names']), 'full': s['day'] in full, 'note': full.get(s['day'], '')}
                for s in so.calendar_month(y, mo) if s.get('status') == so.CONFIRMED and a <= s['day'] <= b]
    return out


def _safe(fn, what: str, *args):
    try:
        return fn(*args), ''
    except Exception as e:
        logger.error(f'[일정] {what} 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
        return [], f'{what}을 불러오지 못했어요.'


def event_projects(event_ids: Iterable[str]) -> Dict[str, List[str]]:
    """일정 → 이어진 공사 코드들. 공사 연결 표(자동·직원이 이음, 살아 있는 것) 먼저, 없으면 밤 점검 짝(짐작 guess 는 뺌).
    화면이 '공사 담당이 나면 내 일정(주황)'으로 칠하는 데 씀(12-04 부장님 — 민재가 대표님 공사를 대신 올리면 대표님 화면에 주황이 아니었음).
    못 읽으면 빈 표(주황만 예전처럼 올린 사람 기준)."""
    ids = [i for i in dict.fromkeys(event_ids) if i]
    out: Dict[str, List[str]] = {}
    if not ids:
        return out
    try:
        from dashboard.services import auto_calendar as ac
        from dashboard.services import project_checks as pc
        for i in range(0, len(ids), 400):
            part = ids[i:i + 400]
            q = ','.join('?' * len(part))
            with ac._conn() as conn:
                for eid, code in conn.execute(
                        f"SELECT event_id, code FROM schedule_links WHERE state='live' AND event_id IN ({q})", part).fetchall():
                    out.setdefault(eid, [])
                    if code not in out[eid]:
                        out[eid].append(code)
            linked = set(out)
            with pc._conn() as conn:
                for eid, code in conn.execute(
                        f'SELECT event_id, code FROM schedule_matches WHERE guess=0 AND event_id IN ({q}) ORDER BY code', part).fetchall():
                    if eid in linked:
                        continue                          # 연결 표에 있는 일정은 그 공사만
                    out.setdefault(eid, [])
                    if code not in out[eid]:
                        out[eid].append(code)
    except Exception as e:
        logger.warning(f'[일정] 일정별 공사 읽기 실패 — 주황은 올린 사람 기준으로만: {type(e).__name__}: {e}')
        return {}
    return out


def range_view(start: date, end: date, my_name: str = '', force: bool = False,
               my_emails: Iterable[str] = (), admin: bool = False) -> dict:
    """화면 한 번에 — 구글 일정 + 휴가 + 쉬는 날 + 토요 휴무 + 담당자 목록. 일정마다 can_edit(이 사람이 고칠 수 있나)."""
    if end < start:
        start, end = end, start
    if (end - start).days > MAX_DAYS:
        raise ValueError(f'한 번에 {MAX_DAYS}일까지만 볼 수 있어요.')
    ver = write_ver()          # 받기 전에 읽음 — 받는 사이 저장이 있으면 화면이 다음 물음에서 다시 받게
    g = google_events(start, end, force=force, stale_ok=True)
    prefetch(start, end)
    leave, e1 = _safe(leave_items, '휴가', start, end)
    hol, e2 = _safe(holidays, '쉬는 날', start, end)
    holidays_ok = not e2          # 쉬는 날을 못 읽으면 '대기' 팀장님을 셈하지 않음(공휴일이 평일로 잡힘, 11-30 점검)
    e2 = e2 or holidays_note(start, end)
    sat, e3 = _safe(sat_off, '토요 휴무', start, end)
    bday, _ = _safe(birthdays, '생일', start, end)      # 못 읽으면 생일만 빠짐(알림 줄은 안 띄움)
    names = owner_names()
    me = my_initial(my_name, names)
    counts: Dict[str, int] = {c: 0 for c in team_codes(names)}   # 일정 없는 기술영업도 0건으로
    for ev in g['events']:
        counts[ev['owner']] = counts.get(ev['owner'], 0) + 1
    # 나 먼저 → 이름 가나다순(이름 모르면 이니셜) → 담당 모름(기타) 맨 끝 (11-29 부장님 '가나다순')
    owners = [{'code': c, 'name': names.get(c, ''), 'count': n}
              for c, n in sorted(counts.items(), key=lambda kv: (kv[0] == '', kv[0] != me, names.get(kv[0]) or kv[0]))]
    emails = {e.strip().lower() for e in my_emails if e}
    events, crews = with_crews([public_event(e, emails, me, admin) for e in g['events']])
    projs = event_projects([e['id'] for e in events])
    for e in events:
        if projs.get(e['id']):
            e['projects'] = projs[e['id']]
    # 발주 표시(12-04 부장님) — 못 읽으면 orders=False: 화면이 버튼·아이콘을 숨기고 한 줄로 알림('발주 전 없음'처럼 보이지 않게)
    orders_ok = True
    try:
        from dashboard.services import schedule_orders as so
        marks = so.get_many([e['id'] for e in events])
        for e in events:
            if e['id'] in marks:
                e['order'] = marks[e['id']]
    except Exception as ex:
        orders_ok = False
        logger.error(f'[일정] 발주 표시 읽기 실패: {type(ex).__name__}: {ex}', exc_info=True)
    return {
        'start': start.isoformat(), 'end': end.isoformat(),
        'events': events, 'crews': crews,
        'leave': leave, 'holidays': hol, 'sat_off': sat, 'birthdays': bday,
        'owners': owners, 'me': me, 'admin': bool(admin),
        'staff': active_staff(names),
        'crew_names': crew_names(),                       # 작업량을 시공팀 뒤에 붙일 때 쓰는 이름(화면 미리 보기)
        'our_crew': our_crew(),                           # 우리 시공팀(아이티) 사람 — 만들기 창 이름 버튼(11-30 부장님)
        'watch_crews': watch_crews() if holidays_ok else [],   # 일정이 빈 날을 보여 줄 외주 팀장님(11-30 영업 건의)
        'crew_pick': [c for c in crew_names() if c not in ENDED_CREW],   # 만들기 창 시공팀 고르기(거래 끝낸 팀장님 빼고)
        'fetched_at': g['fetched_at'], 'stale': g['stale'], 'error': g['error'], 'off': g.get('off', False),
        'missing': g.get('missing', []), 'ver': ver,
        'notes': [x for x in (e1, e2, e3) if x] + ([] if orders_ok else ['발주 표시를 읽지 못했어요. 잠시 뒤 새로 고쳐 주세요.']),
        'orders': orders_ok,                              # 발주 표시를 받는 서버·읽기 성공(재시작 전 서버엔 없음)
        'create': create_info(),
    }


def with_crews(events: List[dict]) -> Tuple[List[dict], List[dict]]:
    """일정마다 시공팀(제목에서 — 우리 팀은 '아이티' 하나, 협력 팀장은 이름) + 시공팀별 건수(11-30 부장님).
    순서: 아이티 → 팀장·협력업체 가나다순 → 시공팀 모름(name '') 맨 끝(11-30 부장님). 한 일정에 두 팀이면 두 팀 모두에 셈."""
    from dashboard.services.project_checks import crew_set
    n: Dict[str, int] = {}
    for e in events:
        cs = sorted(crew_set(e.get('title', '')), key=lambda x: (x != '아이티', x))
        e['crew'] = cs
        for c in cs or ['']:
            n[c] = n.get(c, 0) + 1
    crews = [{'name': c, 'count': k} for c, k in sorted(n.items(), key=lambda kv: (kv[0] == '', kv[0] != '아이티', kv[0]))]
    return events, crews


def create_info() -> dict:
    """[일정 만들기] 링크 재료 — 화면이 날짜·제목을 붙여 구글 일정 만들기 화면을 연다."""
    return {'base': 'https://calendar.google.com/calendar/render?action=TEMPLATE',
            'add': ','.join(guests()), 'calendar': calendar_id()}


def create_link(day: date, title: str = '', days: int = 1) -> str:
    """구글 일정 만들기 주소(종일, 참석자 미리 채움) — 테스트·홈 칸용."""
    end = day + timedelta(days=max(1, days))
    url = (f"https://calendar.google.com/calendar/render?action=TEMPLATE"
           f"&dates={day.strftime('%Y%m%d')}/{end.strftime('%Y%m%d')}")
    if title:
        url += '&text=' + quote(title)
    if guests():
        url += '&add=' + quote(','.join(guests()), safe=',@')
    return url


def today_view(my_name: str = '', today: Optional[date] = None) -> dict:
    """홈 '오늘 현장 일정' 칸 — 오늘 일정 전부 + 내일 건수."""
    today = today or date.today()
    tomorrow = today + timedelta(days=1)
    g = google_events(today, tomorrow, stale_ok=True)
    t, n = today.isoformat(), tomorrow.isoformat()
    names = owner_names()
    me = my_initial(my_name, names)
    todays = [e for e in g['events'] if e['start'] <= t <= e['end']]
    todays.sort(key=lambda e: (e['owner'] != me or not me, not e['all_day'], e['time'], e['owner'] or 'ZZ', e['title']))
    todays = [public_event(e, (), me, False) for e in todays]
    stale, error = g['stale'], g['error']
    if today.strftime('%Y-%m') in g.get('missing', []):     # 오늘이 든 달을 못 받았으면 '오늘 0건'이 아니라 못 읽음(11-29 점검)
        stale, error = False, '구글 캘린더를 읽지 못했어요. 잠시 뒤 다시 열어 주세요.'
    return {'today': todays, 'tomorrow': sum(1 for e in g['events'] if e['start'] <= n <= e['end']),
            'me': me, 'fetched_at': g['fetched_at'], 'stale': stale, 'error': error,
            'off': g.get('off', False)}


# ── 만들기·고치기·지우기(11-29 부장님 '내 일정 + 관리자') ─────────────────────
SEND_UPDATES = 'none'      # 초대 메일은 안 보냄 — 같은 회사 계정·그룹은 메일 없이도 캘린더에 바로 들어감
TITLE_MAX, DESC_MAX, PLACE_MAX = 200, 2000, 200
SPAN_MAX_DAYS = 92         # 한 일정 최대 기간(잘못 고른 먼 날짜 막기)
_TIME_RE = re.compile(r'^([01]\d|2[0-3]):[0-5]\d$')
_EVENT_ID_RE = re.compile(r'^[A-Za-z0-9_\-]{5,1024}$')
_CLIENT_ID_RE = re.compile(r'^[0-9a-v]{20,64}$')     # 만들기 창이 보내는 일정 id(구글 규칙 base32hex, 11-30 점검)


class ScheduleError(Exception):
    """직원에게 그대로 보여 줄 문구. status = 돌려줄 HTTP 코드."""

    def __init__(self, msg: str, status: int = 400):
        super().__init__(msg)
        self.status = status


def domain() -> str:
    """회사 구글 도메인 — 일정공유 캘린더 주소에서."""
    cal = calendar_id()
    return cal.split('@', 1)[1].lower() if '@' in cal else ''


def _ours(email: str) -> bool:
    d = domain()
    return bool(d) and (email or '').lower().endswith('@' + d)


def writer_of(org: str, creator: str) -> Optional[Tuple[str, str]]:
    """이 일정을 고칠 때 이름을 빌릴 계정과 캘린더 (subject, calendarId). 회사 밖 일정이면 None.
    보통은 만든 사람 기본 캘린더. 보조 캘린더(…@group.calendar.google.com)에 만든 것은 만든 사람 이름으로 그 캘린더."""
    org, creator = (org or '').lower(), (creator or '').lower()
    if _ours(org):
        return org, 'primary'
    if org.endswith('@group.calendar.google.com') and _ours(creator):
        return creator, org
    return None


def can_edit(ev: dict, my_emails, me: str, admin: bool) -> bool:
    """고치기·지우기 권한 — 관리자, 만든 사람, 맡은 사람(제목 이니셜). 회사 밖 일정은 아무도."""
    if writer_of(ev.get('_org', ''), ev.get('_creator', '')) is None:
        return False
    if admin:
        return True
    mine = {e.lower() for e in my_emails if e}
    if ev.get('_org') in mine or ev.get('_creator') in mine:
        return True
    return bool(me) and ev.get('owner') == me


def public_event(ev: dict, my_emails, me: str, admin: bool) -> dict:
    """화면으로 보낼 일정 — 메일 주소는 빼고 can_edit 를 붙인다."""
    out = {k: v for k, v in ev.items() if not k.startswith('_')}
    out['can_edit'] = can_edit(ev, my_emails, me, admin)
    return out


def google_account(my_emails) -> str:
    """새 일정을 만들 내 회사 구글 계정 — 넘겨받은 순서(회사 메일 → 로그인 메일)대로 회사 도메인인 첫 주소."""
    for e in my_emails:
        if e and _ours(e):
            return e.strip().lower()
    return ''


def compose_title(owner: str, text: str, codes) -> str:
    """제목 = 담당 이니셜 + 내용(지금 직원들이 쓰는 'JW 현장명' 꼴). 내용 앞에 이미 이니셜이 있으면 그 자리를 바꾼다."""
    text = re.sub(r'\s+', ' ', text or '').strip()
    if not text:
        raise ScheduleError('현장명이나 할 일을 적어 주세요.')
    m = _INITIAL_RE.match(text)
    if m and m.group(1).upper() in codes:
        if owner:
            text = text[:m.start(1)] + owner + text[m.end(1):]
    elif owner:
        text = f'{owner} {text}'
    if len(text) > TITLE_MAX:
        raise ScheduleError(f'제목은 {TITLE_MAX}자까지 적을 수 있어요.')
    return text


def parse_body(b: dict, codes) -> dict:
    """화면에서 받은 값 → 구글 일정 몸통(summary·start·end·description·location). 틀리면 ScheduleError."""
    owner = str(b.get('owner') or '').strip().upper()
    if owner and owner not in codes:
        raise ScheduleError('담당자를 다시 골라 주세요.')
    title = compose_title(owner, str(b.get('title') or ''), codes)
    s = _d(b.get('start'))
    e = _d(b.get('end') or b.get('start'))
    if not s or not e or not (2020 <= s.year <= 2100):
        raise ScheduleError('날짜를 골라 주세요.')
    if e < s:
        raise ScheduleError('끝 날짜가 시작 날짜보다 빨라요.')
    if (e - s).days >= SPAN_MAX_DAYS:
        raise ScheduleError(f'한 일정은 {SPAN_MAX_DAYS}일까지만 잡을 수 있어요.')
    if b.get('all_day', True) in (False, 0, '0', 'false'):
        t1, t2 = str(b.get('time') or '').strip(), str(b.get('time_end') or '').strip()
        if not _TIME_RE.match(t1) or not _TIME_RE.match(t2):
            raise ScheduleError('시작·끝 시간을 골라 주세요.')
        if (e, t2) <= (s, t1):
            raise ScheduleError('끝 시간이 시작 시간보다 빨라요.')
        start = {'dateTime': f'{s.isoformat()}T{t1}:00', 'timeZone': 'Asia/Seoul'}
        end = {'dateTime': f'{e.isoformat()}T{t2}:00', 'timeZone': 'Asia/Seoul'}
    else:
        start = {'date': s.isoformat()}
        end = {'date': (e + timedelta(days=1)).isoformat()}      # 구글 종일 일정 끝 = 다음 날
    desc = str(b.get('desc') or '').strip()
    place = re.sub(r'\s+', ' ', str(b.get('place') or '')).strip()
    if len(desc) > DESC_MAX:
        raise ScheduleError(f'메모는 {DESC_MAX}자까지 적을 수 있어요.')
    if len(place) > PLACE_MAX:
        raise ScheduleError(f'장소는 {PLACE_MAX}자까지 적을 수 있어요.')
    return {'summary': title, 'start': start, 'end': end, 'description': desc, 'location': place}


def _google(fn, what: str):
    """구글 호출 — 실패는 로그에 남기고 직원에게 보일 문구로 바꿔 올린다(조용히 넘기지 않음)."""
    try:
        return fn()
    except ScheduleError:
        raise
    except Exception as e:
        status = getattr(getattr(e, 'resp', None), 'status', None)
        text = str(e)
        if status in (404, 410):
            # 이미 지워진 일정(다른 사람이 먼저 지움 등) — 직원 화면에 안내하고 끝나는 정상 상황이라 에러 알림은 안 보냄(11-30 부장님)
            logger.info(f'[일정] {what}: 구글에 없는 일정({status})')
            raise ScheduleError('구글에서 이 일정을 찾지 못했어요. 이미 지워졌을 수 있어요.', 404)
        if _is_auth_error(e):
            # 권한·위임 오류는 저절로 안 풀림 — 꼭 알림(11-30 점검)
            logger.error(f'[일정] {what} 실패(권한): {type(e).__name__}: {text[:300]}', extra={'force_alert': True})
            raise ScheduleError('구글 권한이 없어 저장하지 못했어요. 관리자에게 알려 주세요.', 502)
        logger.error(f'[일정] {what} 실패: {type(e).__name__}: {text[:300]}')
        raise ScheduleError('구글 캘린더에 저장하지 못했어요. 잠시 뒤 다시 해 주세요.', 502)


def _brief(ev: Optional[dict]) -> str:
    if not ev:
        return ''
    import json
    keep = ('id', 'title', 'start', 'end', 'all_day', 'time', 'time_end', 'owner', 'place', 'desc')
    return json.dumps({k: ev.get(k) for k in keep}, ensure_ascii=False)[:4000]


def _audit(actor: str, action: str, before: Optional[dict], after: Optional[dict], ip: str = '') -> None:
    ev = after or before or {}
    try:
        from dashboard.utils.user_database import get_audit_repository
        get_audit_repository().log_action(
            user_email=actor or 'unknown', action=action,
            details=f"[일정] {ev.get('title', '')} ({ev.get('start', '')}~{ev.get('end', '')})"[:500],
            field_name='gw_schedule', old_value=_brief(before), new_value=_brief(after), ip_address=ip or None)
    except Exception as e:      # 누가 바꿨는지 기록이 빠짐 — 경고가 아니라 오류로(11-29 점검)
        logger.error(f'[일정] 감사 기록 저장 실패({action}): {type(e).__name__}: {e}', exc_info=True)


def _need_on():
    if not enabled():
        raise ScheduleError('구글 캘린더가 연결되지 않았어요.', 409)


def _check_event_id(event_id: str) -> None:
    if not _EVENT_ID_RE.match(event_id or ''):
        raise ScheduleError('일정을 다시 골라 주세요.')


def _load_for_change(event_id: str, my_emails, me: str, admin: bool, codes, names, factory) -> Tuple[dict, Tuple[str, str]]:
    """고치기·지우기 전에 일정공유 캘린더에서 지금 모습을 다시 읽어 권한을 본다(화면 캐시를 믿지 않음)."""
    _check_event_id(event_id)
    shared = factory('')
    try:
        raw = _google(lambda: shared.events().get(calendarId=calendar_id(), eventId=event_id).execute(num_retries=2),
                      '일정 읽기')
    except ScheduleError as e:
        # 방금 만든 일정은 일정공유에 30초~1분 늦게 들어온다 — '없음'으로 보고 공사 연결을 '지워짐'으로 바꾸면 안 됨(12-02)
        if e.status == 404 and still_at_owner(event_id, factory):
            raise ScheduleError('방금 만든 일정이라 아직 일정공유에 들어오는 중이에요. 1분쯤 뒤 다시 해 주세요.', 409) from e
        raise
    ev = normalize(raw, codes, names)
    if not ev:
        raise ScheduleError('구글에서 이 일정을 찾지 못했어요. 이미 지워졌을 수 있어요.', 404)
    if ev['recurring']:
        raise ScheduleError('반복 일정은 구글 캘린더에서 고쳐 주세요.', 409)
    w = writer_of(ev['_org'], ev['_creator'])
    if not w:
        raise ScheduleError('회사 밖 계정이 만든 일정이라 여기서는 고칠 수 없어요.', 403)
    if not can_edit(ev, my_emails, me, admin):
        raise ScheduleError('내가 만들었거나 맡은 일정만 고칠 수 있어요. 다른 일정은 관리자에게 부탁해 주세요.', 403)
    return ev, w


def content_sig(ev: dict) -> str:
    """일정 내용 표 — 화면 gw-schedule.js contentSig 와 같은 순서·꼴:
    [제목, 시작, 끝, 종일 '1'/'0', 시작 시간, 끝 시간, 장소, 직원 메모].join('|').
    시간·장소도 넣음 — 그사이 다른 사람이 구글에서 시간·장소만 바꿨을 때 옛 창의 저장이 그걸 되돌리지 않게(11-30 점검)."""
    from dashboard.services.auto_calendar import strip_memo
    return '|'.join([ev.get('title') or '', ev.get('start') or '', ev.get('end') or '',
                     '1' if ev.get('all_day') else '0', ev.get('time') or '', ev.get('time_end') or '',
                     ev.get('place') or '', strip_memo(ev.get('desc') or '')])


def _memo_lines(desc: str) -> List[str]:
    """설명 중 공사 정보 줄(프로젝트 코드·공사 내용·고객명·연락처, 자동 일정 끝 줄) — auto_calendar.strip_memo 가 빼는 줄."""
    from dashboard.services.auto_calendar import AUTO_FOOT, _MEMO_KEYS
    return [ln.strip() for ln in str(desc or '').split('\n')
            if ln.strip().startswith(_MEMO_KEYS) or ln.strip() == AUTO_FOOT]


def _merge_desc(new_desc: str, old_desc: str, drop_project: bool) -> Optional[str]:
    """고칠 때 구글 설명에 쓸 것. None = 구글 원문 그대로 둠.
    화면 메모 칸엔 직원 메모만 있어, 공사 정보 줄을 다시 붙이지 못한 채 온 저장(옛 일정·연결 없는 일정·공사 기록 못 읽음)이
    고객 연락처 줄을 지우던 것을 막는다(11-30 점검). 직원이 공사 칸을 비웠을 때(drop_project)만 그 줄을 뗀다."""
    from dashboard.services.auto_calendar import AUTO_FOOT, strip_memo
    if new_desc == old_desc:
        return None
    if drop_project or _memo_lines(new_desc):
        return new_desc
    if strip_memo(new_desc) == strip_memo(old_desc):
        return None                          # 직원 메모는 그대로 — 구글 원문 그대로
    old_lines = _memo_lines(old_desc)
    if not old_lines:
        return new_desc
    # 직원 메모만 바뀜 → 공사 정보 줄은 auto_calendar.with_memo 와 같은 꼴로 다시 붙임
    keys = [ln for ln in old_lines if ln != AUTO_FOOT]
    block = ('\n'.join(keys) + (f'\n\n{AUTO_FOOT}' if AUTO_FOOT in old_lines else '')).strip()
    base = strip_memo(new_desc)
    return (f'{base}\n\n{block}' if base else block)[:DESC_MAX]


def _conflict(ev: dict, expect: str, sig: str = '') -> None:
    # 고친 시각만 다르고 내용이 같으면 통과 — 만든 사람 캘린더에서 고친 뒤 일정공유 사본의 시각이 몇 초 늦게 바뀌어
    #   '그사이 바뀌었어요'로 막히던 것(11-30 저장 시험에서 찾음)
    if sig and sig == content_sig(ev):
        return
    if expect and ev.get('updated') and ev['updated'] != expect:
        raise ScheduleError('그사이 구글에서 이 일정이 바뀌었어요. 새로 불러온 내용을 보고 다시 해 주세요.', 409)


def create_event(body: dict, actor: str, my_emails, me: str, admin: bool, ip: str = '', factory=None) -> dict:
    """내 구글 캘린더에 만들고 일정공유·전 직원 그룹 초대."""
    _need_on()
    factory = factory or _service
    names = owner_names()
    codes = set(names) | {'YG'}
    ev_body = parse_body(body, codes)
    who = google_account(my_emails)
    if not who:
        raise ScheduleError('내 회사 구글 계정을 찾지 못했어요. 인사카드의 회사 메일을 확인해 주세요.', 409)
    ev_body['attendees'] = [{'email': g} for g in guests() if g.lower() != who]
    # 같은 만들기 창에서 다시 눌러도 두 개 생기지 않게 — 화면이 창마다 한 번 만든 id 를 구글 일정 id 로 씀(11-30 점검)
    cid = str(body.get('client_id') or '').strip()
    cid = cid if _CLIENT_ID_RE.match(cid) else ''
    if cid:
        ev_body['id'] = cid
    svc = factory(who)

    def insert():
        if not cid:      # id 없이 다시 보내면 두 개 생길 수 있어 재시도 안 함
            return svc.events().insert(calendarId='primary', body=ev_body, sendUpdates=SEND_UPDATES).execute()
        try:
            return svc.events().insert(calendarId='primary', body=ev_body,
                                       sendUpdates=SEND_UPDATES).execute(num_retries=2)
        except Exception as e:
            if getattr(getattr(e, 'resp', None), 'status', None) != 409:
                raise
        # 409 = 이 id 가 이미 있음 → 앞선 시도가 저장됐는데 응답만 못 받은 것. 그 일정을 읽어 저장된 것으로 친다
        made = svc.events().get(calendarId='primary', eventId=cid).execute(num_retries=2)
        if (made or {}).get('status') == 'cancelled':
            raise ScheduleError('이 창으로는 다시 만들 수 없어요. 창을 닫고 다시 열어 주세요.', 409)
        _k = lambda x: str((x or {}).get('date') or (x or {}).get('dateTime') or '')[:16]     # 구글이 시간대 표기를 바꿔 돌려줘도 같게
        if ((made or {}).get('summary') != ev_body.get('summary') or _k((made or {}).get('start')) != _k(ev_body.get('start'))
                or _k((made or {}).get('end')) != _k(ev_body.get('end'))):
            # 앞선 시도는 저장됐는데 직원이 내용을 바꿔 다시 누름 — 옛 내용을 '만들었어요'로 돌려주면 바꾼 내용이 사라짐(11-30 점검)
            raise ScheduleError(f"앞서 누른 내용으로 이미 만들어졌어요(‘{(made or {}).get('summary', '')}’). "
                                '바꿀 내용은 달력에서 그 일정을 열어 고쳐 주세요.', 409)
        logger.info(f'[일정] 만들기: 앞선 시도가 이미 저장됨(같은 id {cid}) — 그 일정으로')
        return made
    raw = _google(insert, '일정 만들기')
    ev = normalize(raw, codes, names) or {}
    remember(raw.get('id') or '', ev, made=True)
    clear_cache()
    _audit(actor, 'GW_SCHEDULE_CREATE', None, ev, ip)
    logger.info(f"[일정] 만듦 {actor}: {ev.get('title', '')} {ev.get('start', '')}~{ev.get('end', '')}")
    return public_event(ev, my_emails, me, admin) if ev else {}


def update_event(event_id: str, body: dict, expect: str, actor: str, my_emails, me: str, admin: bool,
                 ip: str = '', factory=None, expect_sig: str = '', drop_project: bool = False) -> dict:
    """만든 사람 이름으로 고친다 — 전 직원 캘린더에 함께 바뀐다.
    drop_project = 직원이 공사 칸을 비웠음(공사 정보 줄을 떼도 됨). 아니면 구글 설명의 공사 정보 줄은 지우지 않는다."""
    _need_on()
    factory = factory or _service
    names = owner_names()
    if not names:      # 담당자 표를 못 읽음 — '담당자를 다시 골라 주세요'로 직원 탓처럼 보이던 것(11-30 점검)
        raise ScheduleError('담당자 표를 읽지 못했어요. 잠시 뒤 다시 해 주세요.', 503)
    codes = set(names) | {'YG'}
    new = parse_body(body, codes)
    before, (subject, cal) = _load_for_change(event_id, my_emails, me, admin, codes, names, factory)
    _conflict(before, expect, expect_sig)
    svc = factory(subject)
    cur = _google(lambda: svc.events().get(calendarId=cal, eventId=event_id).execute(num_retries=2),
                  '일정 읽기(만든 사람)')
    old = normalize(cur, codes, names) or {}
    cur['summary'] = new['summary']
    cur['start'], cur['end'] = new['start'], new['end']
    desc = _merge_desc(new['description'], old.get('desc', ''), drop_project)
    if desc is not None:      # None = 안 건드린 메모 → 구글 원문(서식·공사 정보 줄 포함) 그대로
        cur['description'] = desc
    if new['location'] != old.get('place', ''):
        cur['location'] = new['location']
    raw = _google(lambda: svc.events().update(calendarId=cal, eventId=event_id, body=cur,
                                              sendUpdates=SEND_UPDATES).execute(), '일정 고치기')
    ev = normalize(raw, codes, names) or {}
    remember(event_id, ev)
    clear_cache()
    _audit(actor, 'GW_SCHEDULE_EDIT', before, ev, ip)
    logger.info(f"[일정] 고침 {actor}: {before.get('title', '')} → {ev.get('title', '')}")
    return public_event(ev, my_emails, me, admin) if ev else {}


def delete_event(event_id: str, expect: str, actor: str, my_emails, me: str, admin: bool,
                 ip: str = '', factory=None, expect_sig: str = '') -> dict:
    """만든 사람 이름으로 지운다 — 전 직원 캘린더에서 함께 빠진다."""
    _need_on()
    factory = factory or _service
    names = owner_names()
    codes = set(names) | {'YG'}
    try:
        before, (subject, cal) = _load_for_change(event_id, my_emails, me, admin, codes, names, factory)
        _conflict(before, expect, expect_sig)
        svc = factory(subject)
        _google(lambda: svc.events().delete(calendarId=cal, eventId=event_id,
                                            sendUpdates=SEND_UPDATES).execute(num_retries=2), '일정 지우기')
    except ScheduleError as e:
        if e.status == 404:     # 이미 없음(다른 사람이 지움·재시도 중 지워짐) — 달력·연결에 남지 않게(11-30 점검)
            _forget_gone(event_id)
        raise
    remember(event_id, None)
    clear_cache()
    _audit(actor, 'GW_SCHEDULE_DELETE', before, None, ip)
    logger.info(f"[일정] 지움 {actor}: {before.get('title', '')} {before.get('start', '')}")
    return {'id': event_id, 'title': before.get('title', '')}
