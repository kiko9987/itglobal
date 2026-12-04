"""일정 발주 표시(2026-12-04 부장님) — 일정 하나하나에 '발주 완료'·'발주 전'을 손으로 표시.

영업 건의: 달력에서 이 일정이 발주됐는지 한눈에 보고, 다른 사람이 '아직 발주 안 했어요'를 짚어 줄 수 있게.
나중에 카톡 작업지시서처럼 발주서를 시스템으로 이으면 그 발주서가 같은 표에 source='order' 로 표시를 켠다
(지금 손 표시는 source='manual' — 버리지 않고 그대로 이어 씀).

- 공사 단위가 아니라 일정 단위: 한 공사에 선배관·제품 설치·마무리 일정이 따로고, 일정마다 필요한 발주가 다름.
  '공사와 관계없음' 일정도 표시할 수 있음.
- 표시 없음('')·발주 완료('done')·발주 전('todo'). 누른 버튼을 다시 누르면 표시 없음으로.
- 구글 캘린더 제목은 건드리지 않음(제목을 고치다 지워지지 않게) — 우리 DB 에만.
"""
import re
import threading
from contextlib import contextmanager
from datetime import datetime
from typing import Dict, Iterable, Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

STATES = ('done', 'todo')
STATE_WORD = {'done': '발주 완료', 'todo': '발주 전', '': '표시 없음'}
_EVENT_ID = re.compile(r'^[A-Za-z0-9_\-]{5,200}$')      # 구글 일정 id(반복 일정 회차는 '_날짜'가 붙음)

_DDL = (
    '''CREATE TABLE IF NOT EXISTS schedule_orders (
        event_id TEXT PRIMARY KEY,
        state TEXT NOT NULL,
        source TEXT NOT NULL DEFAULT 'manual',
        by_name TEXT NOT NULL DEFAULT '',
        by_email TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL
    )''',
)
_ready = False
_ready_lock = threading.Lock()


def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


@contextmanager
def _conn():
    global _ready
    with _db()._get_connection() as conn:
        if not _ready:
            with _ready_lock:
                for ddl in _DDL:
                    conn.execute(ddl)
                conn.commit()
                _ready = True
        yield conn
        conn.commit()


def _row(r) -> dict:
    return {'state': r[1], 'source': r[2], 'by': r[3], 'at': r[5]}


class ConflictError(ValueError):
    """그사이 다른 사람이 바꿈 — current 에 지금 표시."""
    def __init__(self, message: str, current: dict):
        super().__init__(message)
        self.current = current


def get_many(event_ids: Iterable[str]) -> Dict[str, dict]:
    """일정 id → {'state','source','by','at'}. 표시 없는 일정은 빠짐. 못 읽으면 예외(부르는 쪽이 '못 읽음'을 알리게)."""
    ids = [i for i in dict.fromkeys(event_ids) if i]
    out: Dict[str, dict] = {}
    if not ids:
        return out
    with _conn() as conn:
        for i in range(0, len(ids), 400):
            part = ids[i:i + 400]
            q = ','.join('?' * len(part))
            for r in conn.execute(f'SELECT event_id, state, source, by_name, by_email, at FROM schedule_orders '
                                  f'WHERE event_id IN ({q})', part).fetchall():
                out[r[0]] = _row(r)
    return out


def set_state(event_id: str, state: str, by_name: str, by_email: str, title: str = '',
              expect: Optional[str] = None) -> dict:
    """발주 표시를 바꾼다. state='' 면 표시를 지움.
    expect(화면이 보고 있던 상태)가 지금과 다르면 그사이 다른 사람이 바꾼 것 — 덮지 않고 ConflictError(지금 표시를 담아).
    반환: 바뀐 뒤 표시({'state': ''} 면 없음)."""
    event_id = (event_id or '').strip()
    state = (state or '').strip()
    if not _EVENT_ID.match(event_id):
        raise ValueError('일정을 찾지 못했어요. 달력을 새로 고친 뒤 다시 해 주세요.')
    if state and state not in STATES:
        raise ValueError('발주 표시를 다시 골라 주세요.')
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    with _conn() as conn:
        cur = conn.execute('SELECT event_id, state, source, by_name, by_email, at FROM schedule_orders WHERE event_id=?',
                           (event_id,)).fetchone()
        before = cur[1] if cur else ''
        if expect is not None and expect != before:
            who = cur[3] if cur else ''
            raise ConflictError(f'{who + "님이" if who else "다른 사람이"} 그사이 {STATE_WORD.get(before, before)}(으)로 바꿨어요. '
                                f'지금 표시를 확인해 주세요.', _row(cur) if cur else {'state': ''})
        if state == before:
            return _row(cur) if cur else {'state': ''}
        if state:
            conn.execute('INSERT OR REPLACE INTO schedule_orders (event_id, state, source, by_name, by_email, at) '
                         'VALUES (?,?,?,?,?,?)', (event_id, state, 'manual', by_name or '', by_email or '', now))
            after = {'state': state, 'source': 'manual', 'by': by_name or '', 'at': now}
        else:
            conn.execute('DELETE FROM schedule_orders WHERE event_id=?', (event_id,))
            after = {'state': ''}
    try:
        from dashboard.services import gw_schedule as sc
        sc.bump_side_ver()           # 다른 직원 화면이 20초 안에 새 표시를 받게
    except Exception as e:
        logger.warning(f'[일정 발주] 화면 새로 받기 신호 실패 — 다음 5분 새로 고침 때 보임: {type(e).__name__}: {e}')
    _audit(by_email, event_id, title, before, state)
    return after


def _audit(actor: str, event_id: str, title: str, before: str, after: str) -> None:
    try:
        from dashboard.utils.user_database import get_audit_repository
        get_audit_repository().log_action(
            user_email=actor or 'system', action='GW_SCHEDULE_ORDER',
            details=f'[일정 발주 표시] {title or event_id}'[:500], field_name='schedule_order',
            old_value=STATE_WORD.get(before, before), new_value=STATE_WORD.get(after, after))
    except Exception as e:
        logger.error(f'[일정 발주] 감사 기록 저장 실패({event_id}): {type(e).__name__}: {e}', exc_info=True)
