"""그룹웨어 결재함 (2026-11-10, KiKO 결정 C안).

역할 나눔: 슬랙 = 알림·작성·빠른 처리, 그룹웨어 = 결재함(목록·검색·엑셀)·문서 상세·처리 단추.
- 장부는 슬랙 전자결재와 같은 표(approvals·approval_steps, services/e_approval.py) 하나.
- 처리 단추는 슬랙 버튼과 같은 함수(blueprints/slack_eapproval.apply_action)를 부른다 →
  권한·상태 전환(동시 클릭 한 번만)·슬랙 카드 갱신·다음 사람 DM 이 슬랙에서 누른 것과 똑같다.
- 사람 구분은 인사카드의 슬랙 ID(로그인 메일 → 인사카드 → slack_id).
- 플렉스 보관함: 플렉스 「내 문서함」 내보내기(instance/flex_export/flex_workflow_export_*.json)를
  flex_approval_archive 표로 옮겨 읽기 전용으로 보여 준다(12/7 플렉스 해지 대비). 카드번호는 뒤 4자리만.
- 12-04 부장님 결정: 보관함 화면을 없애고 결재함의 '내가 올린 결재'·'전체'에 플렉스 옛 문서를 날짜순으로 섞는다
  ('내 차례'엔 안 섞음). 보는 권한은 각자 그대로 — 지금 결재 = 슬랙 계정, 플렉스 = 이름 + 근무 기간(_flex_scope).
"""
from __future__ import annotations

import glob
import io
import json
import os
import re
from contextlib import contextmanager
from typing import Dict, List, Optional, Tuple

from dashboard.services import e_approval as ea
from dashboard.services import hr
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

# ── 슬랙 신원 확인 ────────────────────────────────────────────────────
# 2026-11-13 보안 점검: 웹 결재는 인사카드의 slack_id 를 그대로 처리자로 썼다. 인사카드는 인사 관리자가
# 아무 값으로나 고칠 수 있어, 결재권 없는 인사 관리자가 자기 카드에 결재자 ID 를 넣으면 웹에서 승인·최종 승인
# (그리고 본인 몫인 이체 완료까지) 혼자 할 수 있었다. 이제 로그인 메일로 슬랙에 물어본 그 사람의 ID 와
# 인사카드 ID 가 같을 때만 인정한다. 슬랙 쪽 신원은 인사 관리자가 바꿀 수 없다.
# 값: (슬랙이 아는 ID, 만료 시각, 상태, 마지막으로 확인한 ID, 그 시각)
_SID_CACHE: Dict[str, tuple] = {}
_SID_OK_TTL = 6 * 3600
_SID_FAIL_TTL = 300
_SID_LAST_OK_TTL = 24 * 3600   # 슬랙 조회가 안 될 때 전에 확인한 ID 를 쓰는 기간(11-15)


def _lookup_slack_id(email: str) -> Optional[str]:
    """로그인 메일 → 슬랙 user ID. 슬랙에 없는 메일이면 '', 조회 자체를 못 하면 None."""
    from slack_sdk import WebClient
    from slack_sdk.errors import SlackApiError
    # 메일 조회 권한(users:read.email)은 메인 봇에 있음 — 전자결재 봇엔 없음(2026-11-13 확인)
    for env in ('SLACK_BOT_TOKEN', 'SLACK_PROJECT_BOT_TOKEN', 'SLACK_EAPPROVAL_BOT_TOKEN'):
        tok = os.getenv(env, '').strip()
        if not tok:
            continue
        try:
            r = WebClient(token=tok, timeout=5).users_lookupByEmail(email=email)
            return ((r.get('user') or {}).get('id') or '').strip()
        except SlackApiError as e:   # 슬랙이 답은 했다 — 권한 없는 봇이면 다음 봇으로
            err = str(getattr(getattr(e, 'response', None), 'data', {}) or e)
            if 'users_not_found' in err:
                return ''
            logger.warning(f'[GW결재] 슬랙 신원 조회 실패({env}): {err[:120]}')
        except Exception as e:
            # 연결·시간 초과 — 다른 봇도 같은 슬랙이라 기다려 봐야 같다(봇마다 5초씩 최대 15초 멈추던 것, 11-15)
            logger.warning(f'[GW결재] 슬랙 연결 실패({env}): {str(e)[:120]}')
            return None
    return None


def slack_id_status(email: str, card_sid: str) -> Tuple[str, str]:
    """(인정한 슬랙 ID, 상태). 상태 = 'ok' | 'unlinked'(카드에 없음·슬랙에 없음·서로 다름) |
    'unavailable'(슬랙 확인이 안 되고 전에 확인한 값도 없음 — 화면에 '잠시 뒤 다시' 안내).

    슬랙이 잠깐 안 되면 하루 안에 확인해 둔 ID 를 쓴다 — 예전엔 5분 동안 '슬랙 계정이 연결되지 않아'로 보이고
    웹 승인이 막혔다(11-15). 그 ID 도 인사카드와 다시 맞춰 보므로 카드 바꿔치기 방지는 그대로."""
    email = (email or '').strip().lower()
    card_sid = (card_sid or '').strip()
    if not email or not card_sid:
        return '', 'unlinked'
    import time
    now = time.time()
    hit = _SID_CACHE.get(email)
    if hit and hit[1] > now:
        real, state = hit[0], hit[2]
    else:
        last_id, last_at = (hit[3], hit[4]) if hit else ('', 0.0)
        found = _lookup_slack_id(email)
        if found is not None:
            real, state, exp = found, 'ok', now + _SID_OK_TTL
            if found:
                last_id, last_at = found, now
        elif last_id and now - last_at < _SID_LAST_OK_TTL:
            real, state, exp = last_id, 'ok', now + _SID_FAIL_TTL
            logger.info(f'[GW결재] 슬랙 확인 실패 — 전에 확인한 ID 사용 ({email})')
        else:
            real, state, exp = '', 'unavailable', now + _SID_FAIL_TTL
        _SID_CACHE[email] = (real, exp, state, last_id, last_at)
    if state == 'unavailable':
        return '', 'unavailable'
    if real and real == card_sid:
        return card_sid, 'ok'
    if real:
        logger.warning(f'[GW결재] 인사카드 슬랙 ID 가 본인과 다름 — 결재 신원 인정 안 함 ({email})')
    return '', 'unlinked'


def verified_slack_id(email: str, card_sid: str) -> str:
    """인사카드 slack_id 를 슬랙이 아는 그 사람의 ID 와 같을 때만 돌려준다. 다르거나 확인 못 하면 ''."""
    return slack_id_status(email, card_sid)[0]


# ── 보는 사람 ─────────────────────────────────────────────────────────
def viewer(email: str) -> dict:
    p = hr.find_by_email(email) if email else None
    sid, sid_state = slack_id_status(email, (p or {}).get('slack_id') or '')
    approver = bool(sid) and sid in ea.approver_ids()
    final = bool(sid) and sid in ea.final_approver_ids()
    executor = bool(sid) and (sid in ea.executor_ids() or sid in ea.n_executor_ids())
    see_all = approver or final or executor or hr.is_hr_admin(email)
    return {'email': email, 'slack_id': sid, 'name': (p or {}).get('name') or '', 'see_all': see_all,
            'linked': bool(sid), 'sid_unavailable': sid_state == 'unavailable',
            'archive_windows': _archive_windows(p)}


_ALL_TIME = ('0000-00-00', '9999-12-31')


def _work_window(x: dict) -> Optional[Tuple[str, str]]:
    """인사카드 근무 기간 (입사일, 퇴사일·마지막 근무일 중 늦은 날 — 재직이면 9999-12-31). 입사일 모르면 None."""
    start = (x.get('hire_date') or '').strip()[:10]
    if not start:
        return None
    end = max((x.get('resign_date') or '').strip()[:10], (x.get('last_work_date') or '').strip()[:10])
    return start, end or '9999-12-31'


def _archive_windows(p: Optional[dict]) -> Optional[dict]:
    """플렉스 옛 문서는 작성자 '이름'만 남아 있다(내보내기에 사람 번호 없음) — 이름 + 본인 근무 기간으로 묶는다
    (2026-11-14 보안 점검 3차 #5. 11-13 은 동명이인이 있을 때만 입사일 하한).
    mine = 본인 카드와 같은 사람 카드(생년월일 같음 = 재입사)의 근무 기간, others = 생년월일이 다른 동명이인의 근무
    기간(겹치는 날은 누구 문서인지 모르니 숨김). 근무 기간을 모르는 동명이인이 있으면 전부 숨김.
    11-14 실데이터: 플렉스 문서 1,305건 모두 작성자 근무 기간 안 — 지금 보이던 문서는 그대로 보인다."""
    if not p or not (p.get('name') or '').strip():
        return None
    me_birth = (p.get('birth_date') or '').strip()
    try:
        cards = hr.same_name_people(p['name'])
    except Exception as e:
        # 동명이인을 못 가리면 아무 문서도 안 보여 준다(닫는 쪽). 예전엔 로그도 없어 '옛 문서 0건'으로만 보였다(12-04 점검)
        # — error 표시를 실어 결재함이 '옛 문서를 불러오지 못했어요'라고 알린다
        logger.error(f'[GW결재] 동명이인 조회 실패 — 플렉스 옛 문서를 숨김: {e}', exc_info=True, extra={'force_alert': True})
        return {'mine': [], 'others': [], 'error': True}
    if not any(x.get('id') == p.get('id') for x in cards):
        cards = [p] + list(cards)

    def same(x):
        return x.get('id') == p.get('id') or (bool(me_birth) and (x.get('birth_date') or '').strip() == me_birth)
    mine = [w for x in cards if same(x) for w in [_work_window(x)] if w]
    others = []
    for x in cards:
        if same(x):
            continue
        w = _work_window(x)
        others.append(w or _ALL_TIME)
    return {'mine': mine, 'others': others}


def _window_sql(w: Optional[dict]) -> Tuple[str, list]:
    """근무 기간 창 → SQL 조건(created_at 'YYYY-MM-DD HH:MM' 비교, 끝 날은 그날 끝까지)."""
    if w is None:
        return '', []
    if not w['mine']:
        return '0', []
    inc = ' OR '.join(['(created_at >= ? AND created_at <= ?)'] * len(w['mine']))
    args = [a for s, e in w['mine'] for a in (s, e + ' 99')]
    sql = f'({inc})'
    if w['others']:
        sql += ' AND NOT (' + ' OR '.join(['(created_at >= ? AND created_at <= ?)'] * len(w['others'])) + ')'
        args += [a for s, e in w['others'] for a in (s, e + ' 99')]
    return sql, args


def _in_windows(created_at: str, w: Optional[dict]) -> bool:
    if w is None:
        return True
    at = (created_at or '')[:10]

    def _hit(ws):
        return any(s <= at <= e for s, e in ws)
    return bool(at) and _hit(w['mine']) and not _hit(w['others'])


def _waiting_on(row: dict, sid: str) -> bool:
    from dashboard.services.gw_home import waiting_on
    return bool(sid) and waiting_on(ea, row, sid)


def _can_view(row: dict, v: dict) -> bool:
    if v['see_all']:
        return True
    sid = v['slack_id']
    return bool(sid) and (row.get('requester_id') == sid or _waiting_on(row, sid))


# ── 목록 ──────────────────────────────────────────────────────────────
STATUS_GROUPS = {
    'open': ea.OPEN_STATUSES,
    'done': (ea.DONE,),
    'rejected': (ea.REJECTED,),
    'cancelled': (ea.CANCELLED,),
}


def _all_rows() -> List[dict]:
    with ea._db()._get_connection() as conn:
        ea._ensure_tables(conn)
        return [dict(r) for r in conn.execute('SELECT * FROM approvals ORDER BY id DESC').fetchall()]


def _summary(row: dict, v: dict) -> dict:
    emoji, label = ea.status_label(row)
    return {
        'src': 'ea',
        'id': row['id'], 'title': ea.title(row), 'form': row.get('form'),
        'form_label': ea.FORM_LABELS.get(row.get('form'), row.get('form') or ''),
        'status': row.get('status'), 'status_label': label, 'status_emoji': emoji,
        'requester': row.get('requester_name') or '', 'project_code': row.get('project_code') or '',
        'what': ea.what_of(row), 'amount': int(row.get('amount') or 0),
        'urgent': (row.get('urgency') or '') == '긴급', 'grn': row.get('grn') or '',
        'created_at': (row.get('created_at') or '')[:16], 'updated_at': (row.get('updated_at') or '')[:16],
        'my_turn': _waiting_on(row, v['slack_id']),
    }


def _match(row: dict, q: str) -> bool:
    if not q:
        return True
    q = q.lower().replace(' ', '')
    hay = ' '.join(str(x or '') for x in (
        ea.title(row), row.get('partner'), row.get('content'), row.get('project_code'), row.get('requester_name'),
        row.get('memo'), row.get('payee_name'), ea.what_of(row), row.get('amount'))).lower().replace(' ', '')
    return q in hay


# ── 플렉스 옛 문서를 결재함 목록에 섞기(12-04) ────────────────────────
FLEX_PREFIX = 'flex:'          # 양식 필터 값 — 'flex:<플렉스 양식 이름>' = 그 양식만, 'flex:*' = 플렉스 문서만
FLEX_ONLY = FLEX_PREFIX + '*'
# 상태 필터(진행 중·완료·반려·취소) ↔ 플렉스 한글 상태. 12-04 운영 표엔 이 네 값뿐
FLEX_STATUS_GROUPS = {'open': ('진행 중(플렉스)',), 'done': ('완료',), 'rejected': ('반려',), 'cancelled': ('취소',)}
_FLEX_STATUS_KEY = {name: key for key, names in FLEX_STATUS_GROUPS.items() for name in names}
# 플렉스 양식 이름 → 지금 양식. '자금집행요청(전자계산서용)'처럼 갈래가 붙어도 같은 양식으로 본다.
# 여기 없는 양식(사직서 등)은 필터에 '플렉스에만 있는 양식'으로 따로 나온다
_FLEX_FORM_WORDS = (('자금집행', 'fund'), ('비품', 'supply'), ('계약서', 'contract'), ('법인카드', 'cardexp'),
                    ('개인경비', 'expense'), ('보증보험', 'insurance'), ('카드결제', 'cardpay'), ('법인서류', 'corpdocs'))
# 플렉스 시각은 UTC 로 들어 있다(내보내기 'at' 이 ...Z) — 지금 결재(한국 시각)와 날짜순으로 섞으려면 9시간 더한다.
# 권한(근무 기간 창)은 예전 그대로 원래 값으로 견준다
_FLEX_KST_SQL = "datetime(created_at, '+9 hours')"


def flex_form_key(name: str) -> str:
    """플렉스 양식 이름 → 지금 양식 키(없으면 '')."""
    n = (name or '').replace(' ', '')
    return next((key for word, key in _FLEX_FORM_WORDS if word in n and key in ea.FORM_LABELS), '')


def _kst(s: str) -> str:
    """플렉스 시각(UTC 'YYYY-MM-DD HH:MM') → 한국 시각. 못 읽으면 그대로."""
    from datetime import datetime, timedelta
    try:
        return (datetime.strptime((s or '')[:16], '%Y-%m-%d %H:%M') + timedelta(hours=9)).strftime('%Y-%m-%d %H:%M')
    except ValueError:
        return (s or '')[:16]


def _flex_scope(v: dict, own: bool) -> Optional[Tuple[list, list]]:
    """플렉스 문서를 볼 수 있는 범위(SQL 조건, 값). None = 하나도 못 봄.
    own=True 는 본인 문서만(이름 + 근무 기간, 동명이인 겹침 숨김). 전부 보기(own=False)는 결재선·인사 관리자(see_all)만 —
    see_all 이 아닌데 own=False 로 불러도 본인 범위로 좁힌다."""
    if not own and v.get('see_all'):
        return [], []
    if not v.get('name'):
        return None
    where, args = ['writer = ?'], [v['name']]
    ws, wa = _window_sql(v.get('archive_windows'))
    if ws:
        where.append(ws)
        args += wa
    return where, args


def _like(q: str) -> str:
    q = (q or '').lower().replace(' ', '')
    return '%' + q.replace('\\', '\\\\').replace('%', '\\%').replace('_', '\\_') + '%'


def _flex_filters(conn, q: str = '', form: str = '', status: str = '', date_from: str = '',
                  date_to: str = '') -> Optional[Tuple[list, list]]:
    """검색·양식·상태·기간 → SQL 조건. None = 이 조건엔 플렉스 문서가 없음(지금 양식에만 있는 양식 등)."""
    where, args = [], []
    if form and form != FLEX_ONLY:
        if form.startswith(FLEX_PREFIX):
            where.append('form = ?')
            args.append(form[len(FLEX_PREFIX):])
        else:   # 지금 양식 키 → 같은 양식으로 보는 플렉스 양식들
            names = [r[0] for r in conn.execute('SELECT DISTINCT form FROM flex_approval_archive').fetchall()
                     if flex_form_key(r[0]) == form]
            if not names:
                return None
            where.append('form IN (' + ','.join('?' * len(names)) + ')')
            args += names
    if status in FLEX_STATUS_GROUPS:   # 모르는 값은 지금 결재 쪽(STATUS_GROUPS)처럼 무시
        names = FLEX_STATUS_GROUPS[status]
        where.append('status IN (' + ','.join('?' * len(names)) + ')')
        args += list(names)
    if date_from:
        where.append(f'{_FLEX_KST_SQL} >= ?')
        args.append(date_from)
    if date_to:
        where.append(f'{_FLEX_KST_SQL} <= ?')
        args.append(date_to + ' 99')
    if (q or '').strip():   # 지금 결재(_match)처럼 띄어쓰기·영문 대소문자를 가리지 않는다
        where.append("REPLACE(LOWER(title || ' ' || IFNULL(writer,'') || ' ' || IFNULL(partner,'') || ' ' || "
                     "IFNULL(project_code,'') || ' ' || IFNULL(memo,'') || ' ' || fields || ' ' || doc_no), ' ', '') "
                     "LIKE ? ESCAPE '\\'")
        args.append(_like(q))
    return where, args


_FLEX_COLS = 'doc_no, title, form, status, writer, created_at, amount, project_code, partner, attachments'
_FLEX_LIST_COLS = _FLEX_COLS + ", substr(IFNULL(memo, ''), 1, 60)"   # 목록 '내용' 칸에 쓸 메모 앞머리


def _flex_summary(r) -> dict:
    d = dict(zip(('doc_no', 'title', 'form', 'status', 'writer', 'created_at', 'amount', 'project_code', 'partner',
                  'attachments', 'memo'), r))
    # '내용' 칸 — 지금 결재처럼 '무엇'(거래처)을 앞세운다. 제목이 양식 이름과 같으면 옆 칸과 겹치니 빼고,
    # 다르면(법인 구분 G·R, 법인카드 달·사람) 제목도 같이. 거래처가 없으면 메모 첫 줄, 그것도 없으면 제목
    title = (d['title'] or '').strip()
    head = '' if title == (d['form'] or '') else title
    memo = (d.get('memo') or '').strip().splitlines()[0][:40] if (d.get('memo') or '').strip() else ''
    what = ' · '.join(x for x in (head, (d['partner'] or '').strip()) if x) or memo or title
    return {
        'src': 'flex', 'id': d['doc_no'], 'doc_no': d['doc_no'], 'title': d['title'] or '',
        'form': FLEX_PREFIX + (d['form'] or ''), 'form_label': d['form'] or '',
        # '진행 중(플렉스)' → 목록엔 옆에 '플렉스' 표시가 있어 괄호를 뗀다
        'status': _FLEX_STATUS_KEY.get(d['status'], ''), 'status_label': (d['status'] or '').replace('(플렉스)', ''),
        'status_emoji': '',
        'requester': d['writer'] or '', 'project_code': d['project_code'] or '', 'what': what,
        'amount': int(d['amount'] or 0), 'urgent': False, 'grn': '',
        'created_at': _kst(d['created_at']), 'updated_at': '', 'my_turn': False,
        'attachments': int(d['attachments'] or 0),
    }


def _flex_count(conn, scope: Optional[Tuple[list, list]], filt: Optional[Tuple[list, list]] = ([], [])) -> int:
    if scope is None or filt is None:
        return 0
    where, args = scope[0] + filt[0], scope[1] + filt[1]
    w = ('WHERE ' + ' AND '.join(where)) if where else ''
    return conn.execute(f'SELECT COUNT(*) FROM flex_approval_archive {w}', args).fetchone()[0]


def _flex_rows(conn, scope, filt, limit: Optional[int]) -> list:
    """날짜 내림차순으로 앞에서 limit 건(None = 전부). 목록 칸만 읽는다(fields 본문은 검색 조건에만)."""
    if scope is None or filt is None:
        return []
    where, args = scope[0] + filt[0], scope[1] + filt[1]
    w = ('WHERE ' + ' AND '.join(where)) if where else ''
    sql = f'SELECT {_FLEX_LIST_COLS} FROM flex_approval_archive {w} ORDER BY created_at DESC, doc_no DESC'
    if limit is not None:
        sql += ' LIMIT ?'
        args = args + [int(limit)]
    return conn.execute(sql, args).fetchall()


def list_docs(v: dict, box: str = 'todo', q: str = '', form: str = '', status: str = '',
              date_from: str = '', date_to: str = '', offset: int = 0, limit: Optional[int] = None,
              flex: bool = True) -> dict:
    """결재함 목록. '내가 올린 결재'·'전체'엔 플렉스 옛 문서를 날짜순으로 섞는다(flex=False 면 지금 결재만 — 엑셀).
    offset·limit = 섞은 목록에서 잘라 보내는 범위(limit None = 전부). total = 조건에 맞는 전체 건수."""
    rows = _all_rows()
    sid = v['slack_id']
    todo = [r for r in rows if _waiting_on(r, sid)]
    mine = [r for r in rows if sid and r.get('requester_id') == sid]
    boxes = {'todo': todo, 'mine': mine}
    if v['see_all']:
        boxes['all'] = rows
    if box not in boxes:
        box = 'todo'
    form = form or ''
    if form.startswith(FLEX_PREFIX):     # 플렉스 양식을 골랐으면 지금 결재는 없음
        pick = []
    else:
        pick = boxes[box]
        if form:
            pick = [r for r in pick if r.get('form') == form]
    if status in STATUS_GROUPS:
        pick = [r for r in pick if r.get('status') in STATUS_GROUPS[status]]
    if date_from:
        pick = [r for r in pick if (r.get('created_at') or '')[:10] >= date_from]
    if date_to:
        pick = [r for r in pick if (r.get('created_at') or '')[:10] <= date_to]
    pick = [r for r in pick if _match(r, q)]
    counts = {k: len(b) for k, b in boxes.items()}
    form_keys = {r.get('form') for r in rows if r.get('form')}

    offset = max(0, int(offset or 0))
    end = None if limit is None else offset + max(1, int(limit))
    flex_rows, flex_total, flex_forms, has_flex = [], 0, [], False
    # 동명이인 조회가 안 돼 본인 문서를 숨긴 경우도 '못 불러옴'으로 알린다
    flex_error = bool(flex and (v.get('archive_windows') or {}).get('error'))
    if flex:
        # 플렉스 표를 못 읽어도 지금 결재(특히 '내 차례' 처리)는 막지 않는다 — 대신 화면에 '옛 문서를 못 불러왔다'고 알림
        try:
            with _aconn() as conn:
                own = _flex_scope(v, own=True)
                wide = _flex_scope(v, own=False) if v['see_all'] else own
                # 건수·양식은 따로 모았다가 다 읽은 뒤에만 더한다 — 중간에 실패하면 탭 건수만 부풀던 것(12-04 점검)
                add_mine, add_all, add_keys = _flex_count(conn, own), 0, set()
                if 'all' in counts:
                    add_all = _flex_count(conn, wide)
                if wide is not None:   # 양식 필터 목록 — 이 사람이 볼 수 있는 플렉스 양식만
                    w = ('WHERE ' + ' AND '.join(wide[0])) if wide[0] else ''
                    for name, in conn.execute(f'SELECT form FROM flex_approval_archive {w} GROUP BY form '
                                              f'ORDER BY COUNT(*) DESC', wide[1]).fetchall():
                        has_flex = True
                        key = flex_form_key(name)
                        if key:
                            add_keys.add(key)
                        elif name:
                            flex_forms.append(name)
                if box in ('mine', 'all'):
                    scope = own if box == 'mine' else wide
                    filt = _flex_filters(conn, q, form, status, date_from, date_to)
                    flex_total = _flex_count(conn, scope, filt)
                    flex_rows = _flex_rows(conn, scope, filt, end)
            counts['mine'] += add_mine
            if 'all' in counts:
                counts['all'] += add_all
            form_keys |= add_keys
        except Exception as e:
            logger.error(f'[GW결재] 플렉스 옛 문서 읽기 실패 — 지금 결재만 보냄: {e}', exc_info=True,
                         extra={'force_alert': True})
            flex_rows, flex_total, flex_forms, has_flex, flex_error = [], 0, [], False, True

    if flex_rows:
        # 날짜 내림차순으로 섞기 — 같은 분이면 지금 결재가 먼저(정렬이 안정적이라 각자 순서는 그대로)
        merged = [((r.get('created_at') or '')[:16], r, None) for r in pick]
        merged += [(_kst(r[5]), None, r) for r in flex_rows]
        merged.sort(key=lambda x: x[0], reverse=True)
    else:
        merged = [('', r, None) for r in pick]
    page = merged[offset:end]
    total = len(pick) + flex_total
    forms_seen = sorted(form_keys, key=lambda f: ea.FORM_LABELS.get(f, f))
    return {
        'box': box, 'counts': counts,
        'items': [_summary(r, v) if r is not None else _flex_summary(fr) for _, r, fr in page],
        'total': total, 'offset': offset, 'has_more': offset + len(page) < total,
        'flex_total': flex_total, 'flex_error': flex_error,
        'forms': [{'key': f, 'label': ea.FORM_LABELS.get(f, f)} for f in forms_seen],
        'flex_forms': flex_forms, 'has_flex': has_flex,
        'see_all': v['see_all'], 'linked': v['linked'], 'sid_unavailable': v.get('sid_unavailable', False),
    }


# ── 상세 ──────────────────────────────────────────────────────────────
_COLUMN_LABELS = [
    ('project_code', '현장 코드'), ('cost_category', '비용 구분'), ('content', '내용'), ('evidence', '증빙'),
    ('grn', '통장'), ('partner', '거래처'), ('payee_name', '예금주'), ('bank', '은행'), ('account', '계좌번호'),
    ('amount', '금액'), ('urgency', '긴급도'), ('memo', '비고 (특이사항)'),
]
_SUPPLY_EXTRA = [('link', '상품 링크'), ('qty', '수량'), ('unit_price', '단가'), ('reason', '사유')]
_SENSITIVE = re.compile(r'계좌|카드번호|CVC|유효기간')


def _fields(row: dict, v: dict) -> List[dict]:
    """칸 이름·값 목록. 계좌·카드 칸은 결재선 사람(see_all)과 요청자 본인만."""
    show_secret = v['see_all'] or (v['slack_id'] and row.get('requester_id') == v['slack_id'])
    out = []
    form = ea.forms.get(row.get('form'))
    if form:
        vals = ea.extra(row).get('f') or {}
        for f in form.fields:
            if not ea.forms.is_shown(f, vals):
                continue
            val = vals.get(f.key)
            if isinstance(val, list):
                val = ', '.join(str(x) for x in val)
            if val in (None, ''):
                continue
            if f.kind == 'money':
                try:
                    val = f'{int(str(val).replace(",", "")):,}원'
                except ValueError:
                    pass
            secret = bool(_SENSITIVE.search(f.label))
            out.append({'label': f.label, 'value': '(경영지원·결재자만)' if secret and not show_secret else str(val),
                        'wide': f.kind == 'multiline', 'section': f.section if f.section not in ('', '-') else ''})
        return out
    x = ea.extra(row)
    for key, label in _COLUMN_LABELS:
        val = row.get(key)
        if key == 'amount':
            val = f'{int(val or 0):,}원'
        elif key == 'grn' and val:
            val = ea.GRN_NAMES.get(val, val)
        if val in (None, ''):
            continue
        secret = key in ('account', 'bank', 'payee_name') and row.get('form') == ea.forms.FORM_EXPENSE
        secret = secret or key == 'account'
        out.append({'label': label, 'value': '(경영지원·결재자만)' if secret and not show_secret else str(val),
                    'wide': key in ('content', 'memo'), 'section': ''})
    if row.get('form') == ea.FORM_SUPPLY:
        for key, label in _SUPPLY_EXTRA:
            if x.get(key):
                out.append({'label': label, 'value': str(x[key]), 'wide': key in ('link', 'reason'), 'section': ''})
    return out


_STEP_NAMES = {'request': '요청', 'approve': '승인', 'final': '최종 승인', 'transfer': '처리', 'cancel': '취소', 'revise': '수정 요청',
               'resubmit': '다시 올림'}
_RESULT_NAMES = {'requested': '요청', 'approved': '승인', 'rejected': '반려', 'done': '완료', 'cancelled': '취소', 'revise': '수정 요청',
                 'resubmitted': '다시 올림', 'auto': '자동 통과'}

ACTIONS = ('approve', 'final', 'transfer', 'reject', 'revise', 'cancel')


def actions_for(row: dict, v: dict) -> List[dict]:
    sid = v['slack_id']
    if not sid:
        return []
    out = []
    w = ea.step2_word(row)
    labels = {'approve': '승인', 'final': '최종 승인', 'transfer': f'{w} 완료', 'reject': '반려',
              'revise': '수정 요청', 'cancel': '요청 취소'}
    offered = ea.offered_actions(row)   # 슬랙 채널 카드와 같은 단추만(11-16) — 웹에만 있던 출구를 닫음
    for a in ACTIONS:
        if a not in offered or not ea.can_act(a, row, sid):
            continue
        if a == 'approve' and row.get('requester_id') == sid:
            continue
        out.append({'key': a, 'label': labels[a], 'needs_reason': a in ('reject', 'revise'),
                    'primary': a in ('approve', 'final', 'transfer')})
    return out


def detail(aid: int, v: dict) -> Optional[dict]:
    row = ea.get(aid)
    if not row or not _can_view(row, v):
        return None
    from dashboard.services.gw_home import _card_link
    steps = []
    for s in ea.steps(aid):
        name = _STEP_NAMES.get(s['step'], s['step'])
        if s['result'] == 'rejected':          # 승인 칸에서 반려 → '반려'만
            name = '반려'
        elif s['result'] == 'auto':            # 요청자가 승인자 등 → '승인 (자동)'
            name = f'{name} (자동)'
        elif s['step'] == 'transfer':          # 이체 완료·구매 완료·처리 완료
            name = f'{ea.step2_word(row)} 완료'
        steps.append({'step': name, 'result': name, 'actor': s.get('actor_name') or '',
                      'reason': s.get('reason') or '', 'at': (s.get('at') or '')[:16]})
    # 계좌 바뀜·목록에 없는 계좌·어음·최근 같은 거래처·금액·선입금·계산서 글 작성자 ⚠️ — 슬랙 카드와 같은 줄(5차 점검 #2).
    # 예전 계좌번호가 들어가므로 계좌를 볼 수 있는 사람(결재선·요청자)에게만
    show_secret = v['see_all'] or (v['slack_id'] and row.get('requester_id') == v['slack_id'])
    warnings = ea.fund_warning_lines(row) if show_secret else []
    return dict(_summary(row, v), fields=_fields(row, v), steps=steps, actions=actions_for(row, v),
                warnings=warnings,
                rev=ea.revision(aid),   # 처리 단추가 이 회차를 같이 보낸다 — 화면을 연 뒤 고쳐진 결재 막기(11-14)
                slack_link=_card_link(row), requester_id_is_me=row.get('requester_id') == v['slack_id'])


# 돈·처리가 넘어가는 단추 — 화면에서 본 수정 회차가 꼭 있어야 한다
REV_REQUIRED = ('approve', 'final', 'transfer')


def act(aid: int, action: str, v: dict, reason: str = '', rev: Optional[int] = None) -> Optional[str]:
    """처리 — 실패면 보여 줄 문구, 성공이면 None. 슬랙 버튼과 같은 함수.
    rev = 화면에서 본 수정 회차. 승인·최종 승인·완료는 없으면 거절(옛 화면), 다르면 '내용이 수정됐어요'."""
    if action not in ACTIONS:
        return '알 수 없는 처리입니다.'
    if action in REV_REQUIRED and rev is None:
        return '화면이 오래됐어요. 새로 고친 뒤 다시 눌러 주세요.'
    if not v['slack_id']:
        return '인사카드에 슬랙 계정이 연결되지 않아 처리할 수 없어요. 경영지원에 말씀해 주세요.'
    if action in ('reject', 'revise') and not (reason or '').strip():
        return '사유를 적어 주세요.' if action == 'reject' else '무엇을 고쳐야 하는지 적어 주세요.'
    from dashboard.blueprints import slack_eapproval as se
    return se.apply_action(action, aid, v['slack_id'], (reason or '').strip()[:300], expected_rev=rev)


def export_xlsx(v: dict, **filters) -> bytes:
    import openpyxl
    from openpyxl.styles import Font
    # 엑셀은 지금 결재만(12-04) — 열(통장·긴급·마지막 변경)이 지금 장부 기준이고, 경영지원이 합계를 내는 파일에
    # 옛 문서 1,300여 건이 말없이 섞이면 안 된다. 화면에 '엑셀에는 지금 결재만 담겨요'라고 적어 둠
    data = list_docs(v, flex=False, **filters)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '결재함'
    ws.append(['번호', '양식', '제목', '상태', '요청자', '현장 코드', '무엇', '금액', '긴급', '올린 때', '마지막 변경'])
    for c in ws[1]:
        c.font = Font(bold=True)
    from dashboard.utils.spreadsheet_safe import xlsx_append_text   # 요청자가 쓴 글이 수식으로 안 되게 (2026-11-13)
    for it in data['items']:
        xlsx_append_text(ws, [it['id'], it['form_label'], it['title'], it['status_label'], it['requester'],
                              it['project_code'], it['what'], it['amount'], '긴급' if it['urgent'] else '',
                              it['created_at'], it['updated_at']])
    for col, w in zip('ABCDEFGHIJK', (7, 14, 26, 12, 10, 12, 30, 14, 6, 17, 17)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── 플렉스 보관함 ─────────────────────────────────────────────────────
_ARCHIVE_DDL = '''CREATE TABLE IF NOT EXISTS flex_approval_archive (
    doc_no TEXT PRIMARY KEY,
    title TEXT, form TEXT, status TEXT, writer TEXT,
    created_at TEXT, updated_at TEXT, attachments INTEGER NOT NULL DEFAULT 0,
    memo TEXT, fields TEXT NOT NULL DEFAULT '{}',
    amount INTEGER NOT NULL DEFAULT 0, project_code TEXT, partner TEXT,
    imported_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
)'''
_archive_ready = False

FLEX_STATUS = {'DONE': '완료', 'CANCELED': '취소', 'DECLINED': '반려', 'IN_PROGRESS': '진행 중(플렉스)'}


def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


@contextmanager
def _aconn():
    global _archive_ready
    with _db()._get_connection() as conn:
        if not _archive_ready:
            conn.execute(_ARCHIVE_DDL)
            conn.execute('CREATE INDEX IF NOT EXISTS idx_flex_arch_created ON flex_approval_archive(created_at)')
            conn.commit()
            _archive_ready = True
        yield conn
        conn.commit()


def flex_form(title: str) -> str:
    """플렉스 문서 제목 → 양식 이름(법인카드 지출결의는 달·사람이 제목에 붙어 있음)."""
    t = (title or '').strip()
    if '법인카드' in t:
        return '법인카드 지출결의'
    t = re.sub(r'^[GR](?=(계약서|카드결제|보증보험))', '', t)
    t = re.sub(r'^\(매출\)\s*[GR]?', '(매출)', t)
    return t or '기타'


def _mask_card(v: str) -> str:
    d = re.sub(r'\D', '', v or '')
    return f'****-{d[-4:]}' if len(d) > 4 else (v or '')


def _num(v) -> int:
    try:
        return int(re.sub(r'[^\d\-]', '', str(v or '')) or 0)
    except ValueError:
        return 0


def latest_export(folder: Optional[str] = None) -> Optional[str]:
    folder = folder or os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
                                    'instance', 'flex_export')
    files = sorted(glob.glob(os.path.join(folder, 'flex_workflow_export_*.json')))
    return files[-1] if files else None


def _no_card_writers(rows) -> List[str]:
    """인사카드가 없는 작성자 이름(5차 점검 #9). 보관함은 작성자 '이름'으로만 주인을 가리므로, 카드 없는 작성자가
    지금 직원과 이름이 같으면 그 직원이 자기 근무 기간 안의 남의 문서를 보게 된다. 11-15 운영 1,305건·17명은 모두 카드 있음."""
    names = sorted({(r[4] or '').strip() for r in rows if (r[4] or '').strip()})
    return [n for n in names if not hr.same_name_people(n)]


def import_flex_export(path: str, apply: bool = True, allow_no_card: bool = False) -> dict:
    """플렉스 내보내기 → 보관함. 인사카드 없는 작성자가 있으면 쓰지 않는다(blocked) — 카드를 먼저 만들거나
    (동명이인이면 생년월일·근무 기간까지) 확인한 뒤 allow_no_card=True 로 다시(5차 점검 #9)."""
    with open(path, encoding='utf-8') as fp:
        data = json.load(fp)
    docs = data.get('docs') or []
    rows = []
    for d in docs:
        f = dict(d.get('f') or {})
        for k in list(f):
            if '카드번호' in k:
                f[k] = _mask_card(f[k])
        amount = next((_num(f[k]) for k in ('총 금액(VAT포함)', '청구 금액', '금액(VAT포함)', '원 매출(VAT포함)')
                       if f.get(k)), 0)
        rows.append((str(d.get('c') or ''), d.get('t') or '', flex_form(d.get('t')), FLEX_STATUS.get(d.get('s'), d.get('s') or ''),
                     d.get('w') or '', (d.get('at') or '').replace('T', ' ')[:16], (d.get('up') or '').replace('T', ' ')[:16],
                     int(d.get('att') or 0), d.get('memo') or '', json.dumps(f, ensure_ascii=False), amount,
                     (f.get('프로젝트 코드') or f.get('프로젝트코드') or '').strip(), (f.get('상호명') or '').strip()))
    rows = [r for r in rows if r[0]]
    odd = sorted({r[3] for r in rows if r[3] not in _FLEX_STATUS_KEY})
    if odd:   # 결재함 상태 필터(진행 중·완료·반려·취소)에 안 잡히는 상태 — FLEX_STATUS·FLEX_STATUS_GROUPS 에 더할 것
        logger.warning(f'[GW/플렉스] 모르는 상태 값 {odd} — 결재함 상태 필터에 안 잡힘')
    no_card = _no_card_writers(rows)
    blocked = bool(apply and no_card and not allow_no_card)
    if blocked:
        logger.warning(f'[GW/플렉스] 인사카드 없는 작성자 {len(no_card)}명 — 보관함에 쓰지 않음')
    if apply and not blocked:
        with _aconn() as conn:
            conn.executemany('INSERT OR REPLACE INTO flex_approval_archive (doc_no, title, form, status, writer, created_at, '
                             'updated_at, attachments, memo, fields, amount, project_code, partner) '
                             'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)', rows)
    from collections import Counter
    return {'count': len(rows), 'exported_at': data.get('exported_at'), 'no_card_writers': no_card, 'blocked': blocked,
            'by_status': dict(Counter(r[3] for r in rows)), 'by_form': dict(Counter(r[2] for r in rows).most_common(12))}


def archive_list(v: dict, q: str = '', form: str = '', date_from: str = '', date_to: str = '',
                 page: int = 1, size: int = 50) -> dict:
    """플렉스 문서만 쪽 단위로(옛 보관함 화면용 — 12-04 부터 화면은 결재함 list_docs 가 대신한다).
    권한·조건은 list_docs 와 같은 함수(_flex_scope·_flex_filters)를 쓴다. form = 플렉스 양식 이름."""
    empty = {'items': [], 'total': 0, 'forms': [], 'page': 1, 'size': size}
    scope = _flex_scope(v, own=not v['see_all'])
    if scope is None:
        return empty
    page = max(1, int(page or 1))
    with _aconn() as conn:
        filt = _flex_filters(conn, q, FLEX_PREFIX + form if form else '', '', date_from, date_to)
        if filt is None:
            return empty
        total = _flex_count(conn, scope, filt)
        where, args = scope[0] + filt[0], scope[1] + filt[1]
        w = ('WHERE ' + ' AND '.join(where)) if where else ''
        rows = conn.execute(f'SELECT {_FLEX_COLS} FROM flex_approval_archive {w} '
                            f'ORDER BY created_at DESC, doc_no DESC LIMIT ? OFFSET ?',
                            (*args, size, (page - 1) * size)).fetchall()
        fw = ('WHERE ' + ' AND '.join(scope[0])) if scope[0] else ''
        forms_ = [r[0] for r in conn.execute(f'SELECT form, COUNT(*) c FROM flex_approval_archive {fw} GROUP BY form '
                                              f'ORDER BY c DESC', scope[1]).fetchall()]
    keys = ('doc_no', 'title', 'form', 'status', 'writer', 'created_at', 'amount', 'project_code', 'partner', 'attachments')
    return {'items': [dict(zip(keys, r)) for r in rows], 'total': total, 'forms': forms_, 'page': page, 'size': size}


def archive_detail(doc_no: str, v: dict) -> Optional[dict]:
    with _aconn() as conn:
        r = conn.execute('SELECT doc_no, title, form, status, writer, created_at, updated_at, attachments, memo, fields '
                         'FROM flex_approval_archive WHERE doc_no = ?', (doc_no,)).fetchone()
    if not r:
        return None
    keys = ('doc_no', 'title', 'form', 'status', 'writer', 'created_at', 'updated_at', 'attachments', 'memo', 'fields')
    d = dict(zip(keys, r))
    # 이름이 빈 사람(인사카드 없음)이 작성자 빈 문서를 보는 일 막기 — 목록과 같은 규칙 (2026-11-13)
    if not v['see_all'] and (not v['name'] or d['writer'] != v['name']
                             or not _in_windows(d['created_at'], v.get('archive_windows'))):
        return None
    try:
        fields = json.loads(d['fields'] or '{}')
    except ValueError:
        fields = {}
    d['fields'] = [{'label': k, 'value': str(val)} for k, val in fields.items() if str(val or '').strip()]
    d['src'] = 'flex'
    d['status_key'] = _FLEX_STATUS_KEY.get(d['status'], '')
    d['created_kst'] = _kst(d['created_at'])   # 화면엔 한국 시각(저장은 UTC)
    return d
