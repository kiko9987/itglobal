"""공사 담당자에게 알리기 (2026-12-04) — /projects 아코디언 [담당자에게 알리기] 버튼.

경영지원(SB) 제안, 부장님 결정(12-04): 총액이 안 맞거나 계산서를 안 끊었거나 수금이 늦은 공사를 관리자가
버튼으로 담당자 개인 DM 에 알린다. 자동 발송이 아니다(사람이 누를 때만). 공사 카드 스레드·채널에는 올리지 않는다.

  · 사유 네 가지: 계산서 발행(invoice) · 수금(collect) · 금액 확인(amount) · 계약서(contract, 12-05 SB 제안).
    계약서는 자동 근거가 없다 — 계약서에 쓸 정보가 모자라거나 틀린 것을 메모로 알린다(메모 필수).
  · 여러 사유를 골라 한 통으로 보낼 수 있다(12-05 부장님). 사유마다 소제목·근거 줄, 메모는 한 번.
    사유 하나면 예전 형식 그대로.
  · 창을 열 때 그 공사의 지금 상태를 보여 주고 가장 급한 사유 하나를 미리 골라 둔다(status).
    '총액 ↔ 계약금·중도금·잔금 예정 금액'은 예정 금액 칸이 없어 판정하지 못한다. 금액 확인의 근거는
    지금 판정할 수 있는 것(받은 돈이 총액보다 많음·계산서 합이 총액2 초과·부담액 합 불일치·수금 칸 값≠메모 합)뿐이고,
    근거가 없어도 사람이 골라 보낼 수 있다.
  · 같은 공사·같은 사유는 하루 한 번 — DB 고유 색인(code, reason, day)으로 먼저 자리를 잡고(선점) 보낸다.
    여러 사유는 한 트랜잭션에서 전부 잡는다. 하나라도 오늘 이미 보냈거나 보내는 중이면 하나도 잡지 않고
    통째로 막는다(보는 화면과 다른 내용이 나가지 않게 — 그 사유를 빼고 다시 누르면 된다).
    한 통에 묶인 줄은 batch 값이 같고, 끝날 때도 한 트랜잭션에서 같은 상태로 바꾼다.
    슬랙이 '실패'라고 답하면 자리를 지운다(다시 보낼 수 있음). 답을 못 받으면(시간 초과 등) '보냈는지 모름'으로
    남기고 다시 보내기를 허용한다 — 보낸 것처럼 보이지 않게.
  · 담당자 → 슬랙: as_service.resolve_project_manager(담당자 칸 → 코드 접미어) + gw_approval._lookup_slack_id(메일).
    새 매핑을 만들지 않는다.
  · 기록: users.db project_nudge 표.
"""

import os
import re
import sqlite3
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from typing import Dict, List, Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

REASONS = {'invoice': '계산서 발행', 'collect': '수금', 'amount': '금액 확인', 'contract': '계약서'}
REASON_ORDER = ('invoice', 'collect', 'amount', 'contract')
MEMO_REQUIRED = ('contract',)   # 자동 근거가 없어 메모가 곧 알릴 내용인 사유
_HEAD = {'invoice': '세금계산서 발행을 확인해 주세요',
         'collect': '수금을 확인해 주세요',
         'amount': '금액을 확인해 주세요',
         'contract': '계약서에 쓸 정보를 확인해 주세요'}
# 여러 사유를 한 통으로 보낼 때의 소제목
_TITLE = {'invoice': '세금계산서 발행', 'collect': '수금', 'amount': '금액 확인', 'contract': '계약서 정보'}
_COUNT = {2: '두', 3: '세', 4: '네'}
MEMO_MAX = 200
_STAGES = ('계약금', '중도금', '잔금')
_SENDING_STALE_SEC = 120      # 보내는 중 표시가 이보다 오래되면 서버가 도중에 멈춘 것으로 보고 다시 받는다
_HISTORY_N = 5

_DDL = [
    '''CREATE TABLE IF NOT EXISTS project_nudge (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT NOT NULL,
        reason TEXT NOT NULL,
        day TEXT NOT NULL,
        state TEXT NOT NULL DEFAULT 'sending',
        memo TEXT NOT NULL DEFAULT '',
        detail TEXT NOT NULL DEFAULT '',
        to_name TEXT NOT NULL DEFAULT '',
        to_email TEXT NOT NULL DEFAULT '',
        to_slack_id TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        by_email TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL,
        sent_at TEXT NOT NULL DEFAULT '',
        batch TEXT NOT NULL DEFAULT ''
    )''',
    'CREATE UNIQUE INDEX IF NOT EXISTS ux_project_nudge_day ON project_nudge(code, reason, day)',
]
# 12-05 batch 칸 추가(여러 사유를 한 통으로) — 예전 표에는 칸만 덧붙인다. 예전 줄은 batch '' = 한 줄이 한 통.
_table_ready = False


class NudgeError(Exception):
    """보내지 못한 이유 — message 는 창에 그대로 보여 주는 글, code 는 화면 분기용."""

    def __init__(self, code: str, message: str, status: int = 400, data: Optional[dict] = None):
        super().__init__(message)
        self.code, self.message, self.status, self.data = code, message, status, data or {}


def _db():
    from dashboard.utils.user_database import get_user_database
    return get_user_database()


@contextmanager
def _conn():
    """users.db 연결 — 끝에 커밋(UserDatabase._get_connection 은 닫기만 한다)."""
    global _table_ready
    with _db()._get_connection() as conn:
        if not _table_ready:
            for ddl in _DDL:
                conn.execute(ddl)
            cols = {r[1] for r in conn.execute('PRAGMA table_info(project_nudge)').fetchall()}
            if 'batch' not in cols:
                try:
                    conn.execute("ALTER TABLE project_nudge ADD COLUMN batch TEXT NOT NULL DEFAULT ''")
                except sqlite3.OperationalError as exc:     # 다른 프로세스가 같은 순간 먼저 붙임
                    if 'duplicate column' not in str(exc).lower():
                        raise
            conn.commit()
            _table_ready = True
        yield conn
        conn.commit()


def _now() -> datetime:
    return datetime.now()


def _ts(dt: datetime) -> str:
    return dt.strftime('%Y-%m-%d %H:%M:%S')


def _num(v) -> float:
    try:
        return float(re.sub(r'[^\d.\-]', '', str(v if v is not None else '')) or 0)
    except ValueError:
        return 0.0


def _won(n) -> str:
    return f'{int(round(n)):,}원'


# ── 공사 정보 ────────────────────────────────────────────────────────
def find_record(code: str) -> Optional[dict]:
    from dashboard.services.project_service import get_project_records
    code = (code or '').strip()
    return next((r for r in (get_project_records() or [])
                 if str(r.get('프로젝트 코드') or '').strip() == code), None)


def is_cancelled(rec: dict) -> bool:
    return bool(re.search(r'공사\s*취소', str((rec or {}).get('수금 관련 특이사항') or '')))


_DATE = re.compile(r'\d{2,4}[.\-/]\d{1,2}[.\-/]\d{1,2}')
_HAS_TEXT = re.compile(r'[^\W_]')    # 글자·숫자 하나라도(한자·일본어 상호 포함)


def _shown(v) -> str:
    """시트의 빈 표시 값('-' 등 글자·숫자가 하나도 없는 값)은 빈칸으로 — 그대로 실으면 DM 에 '현장: - · 주소'가 된다
    (12-04 G4123-MJ: 사업자등록증이 아직 없어 사업자명 '-', 시트 전체 약 400건이 '-')."""
    s = str(v if v is not None else '').strip()
    return s if _HAS_TEXT.search(s) else ''


def site_name(rec: dict) -> str:
    """현장 이름 — 사업자명, 없으면 현장 주소(끝에 붙은 날짜·'최종수정' 꼬리 뺌)."""
    biz = _shown((rec or {}).get('사업자명'))
    addr = str((rec or {}).get('현장 주소') or '').split('최종수정')[0]
    addr = _shown(_DATE.sub('', addr).strip(' \n·-'))
    if biz and addr:
        return f'{biz} · {addr}'
    return biz or addr or '-'


NOTE_MAX = MEMO_MAX    # 공사 메모(수금 관련 특이사항)를 DM 에 실을 때 최대 글자 수 — 메모 칸과 같은 기준


def project_note(rec: dict) -> str:
    """공사 메모 한 줄 — '수금 관련 특이사항' 칸(12-04 부장님: G4123-MJ 처럼 사정이 적힌 공사는 DM 에도 보이게).
    빈 표시 값('-')이면 '', 줄바꿈·겹친 빈칸은 한 칸으로 접고, 길면 잘라 '…'를 붙인다. 창에 미리 보이고 DM 에 그대로 실린다."""
    s = re.sub(r'\s+', ' ', _shown((rec or {}).get('수금 관련 특이사항'))).strip()
    if len(s) > NOTE_MAX:
        s = s[:NOTE_MAX - 1].rstrip() + '…'
    return s


def _end_date(rec: dict) -> Optional[date]:
    m = re.search(r'(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})', str((rec or {}).get('공사 종료') or ''))
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


# ── 지금 상태 → 사유별 근거 ──────────────────────────────────────────
#   근거 문장은 창에 보이고 그대로 DM 에 실린다. 그래서 '확인하지 못한 것'을 '문제 없음'으로 보이지 않게
#   unchecked(확인하지 못한 항목 이름)로 따로 돌려준다 — 창에만 보이고 DM 에는 넣지 않는다.
def _invoice_lines(rec: dict, unchecked: List[str]) -> Dict[str, List[str]]:
    """{'strong': [...], 'weak': [...]} — strong = 수금이 끝났는데 미발행, weak = 받은 돈이 있는데 미발행."""
    out = {'strong': [], 'weak': []}
    try:
        from dashboard.services.invoice_collection_remind import _bill_stages, _split_states
        from dashboard.services.payer_split import stage_payers
        if stage_payers(rec) and not _split_states(rec):
            # 나눠 내는 공사인데 사람별 계산서 상태를 못 읽음 — 일반 공사 규칙으로 계산하면 틀린 문장이 나간다
            logger.warning(f"[알리기] 나눠 내는 공사의 계산서 상태를 읽지 못함 ({rec.get('프로젝트 코드')})")
            unchecked.append('계산서 발행 상태')
            return out
        bs = _bill_stages(rec)
    except Exception as exc:
        logger.warning(f"[알리기] 계산서 상태 판정 실패 ({rec.get('프로젝트 코드')}): {exc}", exc_info=True)
        unchecked.append('계산서 발행 상태')
        return out
    done = [s for s in _STAGES if bs.get(s) == '미발행']
    part = [s for s in _STAGES if bs.get(s) == '발행예정']
    if done:
        out['strong'].append(f"수금은 끝났는데 {'·'.join(done)} 계산서가 아직 없습니다.")
    if part:
        out['weak'].append(f"받은 돈이 있는데 {'·'.join(part)} 계산서가 아직 없습니다.")
    return out


def _collect_lines(rec: dict, today: date) -> Dict[str, List[str]]:
    unpaid = _num(rec.get('미수금'))
    out = {'strong': [], 'weak': []}
    if unpaid < 2:
        return out
    end = _end_date(rec)
    if end and end < today:
        out['strong'].append(f'공사는 {end.month}월 {end.day}일에 끝났는데 미수금이 {_won(unpaid)} 남아 있습니다.')
    else:
        out['weak'].append(f'미수금이 {_won(unpaid)} 남아 있습니다.')
    return out


ISSUED_FAILED = False    # _issued_summary 가 조회 자체를 못 했을 때(None = 발행 이력 없음과 구분)


def _amount_lines(rec: dict, issued, unchecked: List[str]) -> List[str]:
    """금액 확인 근거 — 판정할 수 있는 네 가지만. issued = _issued_summary 결과(dict·None·ISSUED_FAILED)."""
    lines = []
    total2 = _num(rec.get('총액 2'))
    paid = sum(_num(rec.get(s)) for s in _STAGES)
    if total2 > 0 and paid - total2 >= 2:
        lines.append(f'받은 돈({_won(paid)})이 총액({_won(total2)})보다 {_won(paid - total2)} 많습니다.')
    memo_loaded = '계산서_메모' in rec     # 칸 메모를 못 읽은 날은 이 열 자체가 없다(project_service 메모 로드 실패)
    if issued is ISSUED_FAILED or not memo_loaded:
        unchecked.append('발행한 계산서 합계')
    else:
        over = int((issued or {}).get('over_issued') or 0)
        if over > 0:
            lines.append(f'발행한 계산서 합계({_won(over)})가 총액({_won(total2)})보다 많습니다.')
    try:
        from dashboard.services.payer_split import split_share_notice
        notice = split_share_notice(rec)
        if notice:
            lines.append(notice)
    except Exception as exc:
        logger.warning(f"[알리기] 부담액 합계 점검 실패 ({rec.get('프로젝트 코드')}): {exc}", exc_info=True)
        unchecked.append('부담액 합계')
    if not memo_loaded:
        unchecked.append('수금 칸과 입금 메모 합계')
    else:
        try:
            from dashboard.services.payment_note_sum import (
                cell_amount, cell_note_mismatch, cell_note_problem, cell_unreadable, shared_text)
            code = str(rec.get('프로젝트 코드') or '').strip()
            index = None              # None = 아직 안 만듦, False = 만들지 못함(칸 하나씩만 비교)
            for s in _STAGES:
                if cell_unreadable(rec.get(s), rec.get(f'{s}_메모')):
                    if '수금 칸과 입금 메모 합계' not in unchecked:
                        unchecked.append('수금 칸과 입금 메모 합계')
                    continue
                if cell_note_mismatch(rec.get(s), rec.get(f'{s}_메모')) is None:
                    continue
                if index is None:       # 어긋난 칸이 있을 때만 — 한 번 입금이 여러 공사 몫인지(12-05)
                    try:
                        index = _deposit_index()
                    except Exception as exc:
                        # 못 풀어 줄 뿐 숨기지 않는다 — 예전처럼 칸 하나만 보고 '다릅니다'를 그대로 낸다
                        logger.warning(f'[알리기] 같은 입금 색인 실패 — 칸 하나씩만 비교 ({code}): {exc}', exc_info=True)
                        index = False
                prob = cell_note_problem(code, s, rec.get(s), rec.get(f'{s}_메모'), index or None)
                if prob is not None:
                    # 문장의 칸 금액도 비교와 같은 함수로 — '같은 숫자인데 다르다'가 나올 수 없게(12-04 G4123-MJ)
                    line = f"{s} 칸 금액({_won(cell_amount(rec.get(s)))})과 입금 메모 합계({_won(prob['note_total'])})가 다릅니다."
                    if prob['shared_with']:
                        line += f" 같은 입금이 {shared_text(prob['shared_with'])}에도 적혀 있는데 칸 금액 합이 입금액과 맞지 않습니다."
                    lines.append(line)
        except Exception as exc:
            logger.warning(f"[알리기] 입금 메모 합계 점검 실패 ({rec.get('프로젝트 코드')}): {exc}", exc_info=True)
            unchecked.append('수금 칸과 입금 메모 합계')
    return lines


def _deposit_index():
    """같은 입금 색인 — 이미 올려 둔 공사 목록(캐시)으로 만든다. 시트를 따로 읽지 않는다.
    실패하면 예외를 올린다 — 부른 쪽은 칸 하나씩만 비교해 어긋남을 그대로 알린다(맞음으로 넘기지 않게)."""
    from dashboard.services.payment_note_sum import index_from_records
    from dashboard.services.project_service import get_project_records
    records = get_project_records()
    if not records:
        raise RuntimeError('공사 목록이 비어 같은 입금을 찾을 수 없음')
    return index_from_records(records)


def _issued_summary(code: str):
    """발행 계산서 요약 dict, 발행 이력이 없으면 None, 조회를 못 했으면 ISSUED_FAILED."""
    try:
        from dashboard.blueprints.slack_bot import _project_issued_invoice
        return _project_issued_invoice(code)
    except Exception as exc:
        logger.warning(f'[알리기] 발행 계산서 합계 조회 실패 ({code}): {exc}', exc_info=True)
        return ISSUED_FAILED


def evaluate(rec: dict, issued=None, today: Optional[date] = None) -> dict:
    """공사 한 건 → {'reasons': {key: {'lines', 'level', 'unchecked'}}, 'order': [미리 고를 순서]}.

    미리 고르는 순서: ① 수금이 끝났는데 계산서 미발행 ② 금액이 안 맞는 근거 ③ 공사가 끝났는데 미수금
    ④ 받은 돈이 있는데 계산서 미발행 ⑤ 미수금(공사 중). 취소된 공사는 금액 근거가 있을 때만 '금액 확인'.
    근거 계산이 실패해도 예외를 내지 않는다 — 사람이 사유를 골라 보내는 길은 막지 않고 unchecked 로만 알린다.
    """
    today = today or date.today()
    un_inv: List[str] = []
    un_amt: List[str] = []
    inv = _invoice_lines(rec, un_inv)
    col = _collect_lines(rec, today)
    amt = _amount_lines(rec, issued, un_amt)
    reasons = {
        'invoice': {'lines': inv['strong'] + inv['weak'], 'unchecked': un_inv,
                    'level': 'strong' if inv['strong'] else ('weak' if inv['weak'] else '')},
        'collect': {'lines': col['strong'] + col['weak'], 'unchecked': [],
                    'level': 'strong' if col['strong'] else ('weak' if col['weak'] else '')},
        'amount': {'lines': amt, 'unchecked': un_amt, 'level': 'strong' if amt else ''},
        # 계약서 — 자동으로 짚는 근거가 없다(무엇이 자주 빠지는지 SB 확인 뒤). 미리 고르는 순서에도 넣지 않는다.
        'contract': {'lines': [], 'unchecked': [], 'level': ''},
    }
    if is_cancelled(rec):
        order = ['amount'] if amt else []
    else:
        order = []
        if inv['strong']:
            order.append('invoice')
        if amt:
            order.append('amount')
        if col['strong']:
            order.append('collect')
        if inv['weak'] and 'invoice' not in order:
            order.append('invoice')
        if col['weak'] and 'collect' not in order:
            order.append('collect')
    return {'reasons': reasons, 'order': order}


# ── 담당자 ───────────────────────────────────────────────────────────
def resolve_manager(code: str, rec: dict) -> dict:
    """{'name', 'email', 'ok', 'why'} — why 는 창에 보여 주는 글(보낼 수 없는 이유). 슬랙 조회는 보낼 때 한다."""
    from dashboard.services.as_service import resolve_project_manager
    raw = str((rec or {}).get('담당자') or '').strip()
    name, email = resolve_project_manager(code, {'manager': raw})
    if not email:
        if name:
            why = f"담당자 '{name}'의 그룹웨어 계정을 찾지 못해 보낼 수 없습니다. 담당자 칸의 이름을 확인해 주세요."
        else:
            why = '이 공사에는 담당자가 없어 보낼 수 없습니다. 담당자 칸을 먼저 채워 주세요.'
        return {'name': name, 'email': '', 'ok': False, 'why': why}
    user = next((u for u in (_db().get_all_users() or [])
                 if (u.get('email') or '').strip().lower() == email.lower()), None)
    if user and (user.get('is_resigned') or not user.get('is_active', True)):
        return {'name': name, 'email': email, 'ok': False,
                'why': f'담당자 {name} 님은 퇴사했거나 계정을 쓰지 않아 보낼 수 없습니다.'}
    note = ''
    if raw and raw != '-' and raw != name:
        # 담당자 칸 이름으로는 계정을 못 찾아 코드 끝 이니셜의 사람이 잡힌 경우 — 받는 사람이 칸과 다르다고 알린다
        note = f"담당자 칸은 '{raw}'인데 그 이름의 계정이 없어, 공사 코드 끝 이니셜의 {name} 님에게 보냅니다."
    return {'name': name, 'email': email, 'ok': True, 'why': '', 'note': note}


# ── 기록 ─────────────────────────────────────────────────────────────
def _stale_cut(now: Optional[datetime] = None) -> str:
    return _ts((now or _now()) - timedelta(seconds=_SENDING_STALE_SEC))


def _hist_row(r) -> dict:
    # 오래된 '보내는 중' = 서버가 도중에 멈춤 — 갔는지 알 수 없으니 '모름'으로 보여 준다(숨기지 않는다)
    state = 'unknown' if r['state'] == 'sending' else r['state']
    return {'reason': r['reason'], 'reasons': [r['reason']], 'label': REASONS.get(r['reason'], r['reason']),
            'day': r['day'], 'state': state, 'at': r['sent_at'] or r['created_at'], 'memo': r['memo'],
            'to_name': r['to_name'], 'by_name': r['by_name']}


def _reason_rank(reason: str) -> int:
    return REASON_ORDER.index(reason) if reason in REASON_ORDER else len(REASON_ORDER)


def _group_rows(rows) -> List[dict]:
    """한 통(batch 가 같은 줄)을 기록 하나로 — 라벨은 '계산서 발행 · 수금'. 예전 줄(batch '')은 한 줄이 한 통.
    한 통인데 상태가 서로 다르면(정리 도중 멈춤 등) 'unknown' — 보낸 것처럼 보이지 않게."""
    groups: Dict[str, list] = {}
    for r in rows:
        groups.setdefault(r['batch'] or f"id:{r['id']}", []).append(r)
    out = []
    for rs in groups.values():
        rs = sorted(rs, key=lambda r: _reason_rank(r['reason']))
        h = _hist_row(rs[0])
        if len(rs) > 1:
            h['reasons'] = [r['reason'] for r in rs]
            h['label'] = ' · '.join(REASONS.get(r['reason'], r['reason']) for r in rs)
            if len({_hist_row(r)['state'] for r in rs}) > 1:
                h['state'] = 'unknown'
        out.append(h)
    return out


def history(code: str, limit: int = _HISTORY_N) -> List[dict]:
    """보낸 기록(최근 것부터, 한 통이 하나) — 보낸 것('sent'), 보냈는지 모르는 것('unknown'·도중에 멈춘 '보내는 중')."""
    with _conn() as conn:
        # 한 통은 사유 수만큼 줄이 있다 — 줄을 넉넉히 읽어 limit 통을 묶는다(한 통의 줄은 시각이 같아 붙어 나온다)
        rows = conn.execute(
            "SELECT * FROM project_nudge WHERE code = ? AND (state IN ('sent', 'unknown') "
            "OR (state = 'sending' AND created_at <= ?)) "
            "ORDER BY COALESCE(NULLIF(sent_at, ''), created_at) DESC, id DESC LIMIT ?",
            (code, _stale_cut(), limit * len(REASONS))).fetchall()
    return _group_rows(rows)[:limit]


def sent_today(code: str, today: Optional[date] = None) -> Dict[str, dict]:
    """오늘 이미 보낸 사유 {reason: 기록} — 사유별(한 통에 묶여 갔어도 사유마다 하루 한 번)."""
    day = (today or date.today()).isoformat()
    with _conn() as conn:
        rows = conn.execute(
            "SELECT * FROM project_nudge WHERE code = ? AND day = ? AND state = 'sent'", (code, day)).fetchall()
    return {r['reason']: _hist_row(r) for r in rows}


_PREV_COLS = ('memo', 'detail', 'to_name', 'to_email', 'to_slack_id', 'by_name', 'by_email', 'created_at', 'batch')


def _already_msg(rows) -> str:
    parts = [f"{REASONS.get(r['reason'], r['reason'])}({r['by_name'] or '다른 관리자'} 님, {(r['sent_at'] or '')[11:16]})"
             for r in sorted(rows, key=lambda r: _reason_rank(r['reason']))]
    return ', '.join(parts)


def _claim_all(conn, code: str, reasons: List[str], day: str, now: datetime, fields: dict,
               details: Dict[str, str], batch: str) -> List[tuple]:
    """오늘 이 공사의 고른 사유 자리를 한꺼번에 잡는다 → [(사유, 줄 id, 이어받기 전 줄 또는 None, batch)].

    한 트랜잭션(BEGIN IMMEDIATE — 다른 쓰기는 끝날 때까지 기다림)에서 전부 잡거나 하나도 안 잡는다.
    하나라도 오늘 이미 보냈으면 ALREADY_SENT, 지금 보내는 중이면 BUSY — 일부만 빼고 보내지 않는다(통째로 막음).
    '보냈는지 모름'·도중에 멈춘 줄은 이어받되 그 전 내용을 돌려준다 — 이번에도 못 보내면 '모름'으로 되돌려 흔적을 남기려고."""
    cols = ('code', 'reason', 'day', 'state', 'memo', 'detail', 'to_name', 'to_email', 'to_slack_id',
            'by_name', 'by_email', 'created_at', 'sent_at', 'batch')
    if conn.in_transaction:
        conn.commit()
    conn.execute('BEGIN IMMEDIATE')
    try:
        claimed, already, busy = [], [], False
        for reason in reasons:
            row = conn.execute('SELECT * FROM project_nudge WHERE code = ? AND reason = ? AND day = ?',
                               (code, reason, day)).fetchone()
            if row is None:
                vals = (code, reason, day, 'sending', fields['memo'], details[reason], fields['to_name'],
                        fields['to_email'], fields['to_slack_id'], fields['by_name'], fields['by_email'], _ts(now), '', batch)
                cur = conn.execute(f"INSERT INTO project_nudge ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})", vals)
                claimed.append((reason, cur.lastrowid, None, batch))
            elif row['state'] == 'sent':
                already.append(row)
            elif row['state'] == 'sending' and row['created_at'] > _stale_cut(now):
                busy = True
            else:
                conn.execute(
                    "UPDATE project_nudge SET state = 'sending', memo = ?, detail = ?, to_name = ?, to_email = ?, "
                    "to_slack_id = ?, by_name = ?, by_email = ?, created_at = ?, sent_at = '', batch = ? WHERE id = ?",
                    (fields['memo'], details[reason], fields['to_name'], fields['to_email'], fields['to_slack_id'],
                     fields['by_name'], fields['by_email'], _ts(now), batch, row['id']))
                claimed.append((reason, row['id'], {k: row[k] for k in _PREV_COLS}, batch))
        if already:
            if len(reasons) == 1:
                r = already[0]
                msg = (f"오늘 {r['by_name'] or '다른 관리자'} 님이 {(r['sent_at'] or '')[11:16]}에 이미 보냈습니다. "
                       '같은 사유는 하루에 한 번만 보냅니다.')
            else:
                msg = (f'오늘 이미 보낸 사유가 섞여 있어 하나도 보내지 않았습니다: {_already_msg(already)}. '
                       '그 사유를 빼고 다시 보내 주세요.')
            raise NudgeError('ALREADY_SENT', msg, 409,
                             {'sent': _hist_row(already[0]), 'already': [r['reason'] for r in already]})
        if busy:
            raise NudgeError('BUSY', '방금 누른 요청을 아직 보내는 중입니다. 잠시 뒤 창을 다시 열어 확인해 주세요.', 409)
        conn.commit()
        return claimed
    except sqlite3.IntegrityError:
        conn.rollback()       # BEGIN IMMEDIATE 안이라 생기지 않아야 하지만, 생기면 아무것도 잡지 않은 것으로
        raise NudgeError('BUSY', '방금 다른 요청과 겹쳐 보내지 않았습니다. 다시 눌러 주세요.', 409)
    except BaseException:
        conn.rollback()
        raise


# ── 창에 보여 줄 것 ──────────────────────────────────────────────────
def last_summary(code: str) -> Optional[dict]:
    h = history(code, 1)
    return h[0] if h else None


def status(code: str, today: Optional[date] = None) -> dict:
    """창을 열 때 — 공사 상태·사유별 근거·미리 고를 사유·담당자·보낸 기록. 공사가 없으면 NudgeError(404)."""
    code = (code or '').strip()
    rec = find_record(code)
    if rec is None:
        raise NudgeError('PROJECT_NOT_FOUND', '공사를 찾지 못했습니다. 화면을 새로 고친 뒤 다시 열어 주세요.', 404)
    today = today or date.today()
    ev = evaluate(rec, _issued_summary(code), today)
    done = sent_today(code, today)
    suggested = next((k for k in ev['order'] if k not in done), '')
    return {
        'code': code,
        'site': site_name(rec),
        'cancelled': is_cancelled(rec),
        'note': project_note(rec),
        'manager': resolve_manager(code, rec),
        'reasons': [{'key': k, 'label': REASONS[k], 'lines': ev['reasons'][k]['lines'],
                     'unchecked': ev['reasons'][k]['unchecked'],
                     'level': ev['reasons'][k]['level'], 'sent_today': done.get(k)} for k in REASON_ORDER],
        'suggested': suggested,
        'history': history(code),
        'memo_max': MEMO_MAX,
        'memo_required': list(MEMO_REQUIRED),
    }


# ── 보내기 ───────────────────────────────────────────────────────────
def _base_url() -> str:
    return (os.getenv('GW_PUBLIC_URL') or 'https://gw.itg-aircon.com').rstrip('/')


def project_url(code: str) -> str:
    from urllib.parse import quote
    return f'{_base_url()}/projects?search={quote(code)}&fresh=1'


def _esc(s) -> str:
    from dashboard.services.lead_helpers import slack_esc
    return slack_esc(s)


def build_dm(code: str, site: str, reasons, lines, memo: str, by_name: str,
             cancelled: bool = False, note: str = '') -> dict:
    """DM 글·블록. 금액은 근거 줄에만 들어간다(담당자 본인만 보는 DM).

    reasons 가 사유 하나(str)면 lines 는 그 근거 줄 목록 — 12-04 형식 그대로.
    여러 사유(list)면 lines 는 {사유: 근거 줄 목록} — 머리말 '아래 n가지를 확인해 주세요' 아래에 사유마다 소제목과 근거 줄.
    공사 메모·메모·보낸 사람·링크는 한 번만."""
    if isinstance(reasons, str):
        reasons, lines = [reasons], {reasons: lines}
    reasons = list(reasons)
    site_line = f'현장: {_esc(site)}' + (' (취소된 공사)' if cancelled else '')
    if len(reasons) == 1:
        r = reasons[0]
        head = f'{code} 공사, {_HEAD[r]}.'
        body = [f'*{_esc(head)}*', site_line]
        if lines.get(r):
            body.append('지금 상태: ' + ' '.join(_esc(x) for x in lines[r]))
    else:
        head = f'{code} 공사, 아래 {_COUNT.get(len(reasons), len(reasons))} 가지를 확인해 주세요.'
        body = [f'*{_esc(head)}*', site_line]
        for n, r in enumerate(reasons, 1):
            body.append('')
            body.append(f'*{n}. {_esc(_TITLE[r])}*')
            if lines.get(r):
                body.append('지금 상태: ' + ' '.join(_esc(x) for x in lines[r]))
            elif memo:
                body.append('아래 메모를 봐 주세요.')     # 근거 줄이 없는 사유(계약서 등) — 소제목만 남지 않게
        body.append('')
    if note:
        body.append(f'공사 메모: {_esc(note)}')
    if memo:
        body.append(f'메모: {_esc(memo)}')
    body.append(f'보낸 사람: {_esc(by_name)}')
    # 링크는 글 안에 — 버튼(url)으로 넣으면 누를 때 슬랙이 봇에 신호를 보내고, 받는 처리기가 없으면 경고 표시가 뜬다
    body.append(f'<{project_url(code)}|공사 화면 열기>')
    text = '\n'.join(body)
    return {'text': head, 'blocks': [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}]}


def _client():
    from slack_sdk import WebClient
    from dashboard.services.slack_notify_bot import notify_bot_token
    tok = notify_bot_token()   # 공용 알림 봇(없으면 메인봇) — 메인봇 이름이 '온라인 문의 알림 봇'이라 헷갈렸다(12-04)
    if not tok:
        return None
    return WebClient(token=tok, timeout=10)


def _no_retry_poster(client):
    """메시지 발송(chat_postMessage)만 쓸, 연결 오류 때 저절로 다시 보내지 않는 클라이언트 (12-05 부장님).

    slack_sdk 기본 WebClient 에는 ConnectionErrorRetryHandler(URLError·ConnectionResetError·RemoteDisconnected,
    1회)가 붙어 있다. 요청이 슬랙에 닿은 뒤 답을 받기 전에 끊겨도 같은 요청을 한 번 더 보내므로 DM 이 두 번 갈 수 있다.
    발송만 재시도를 끄고, 끊기면 '갔는지 확인 안 됨'으로 사람이 기록을 보고 정하게 한다.
    DM 방 열기(conversations_open)는 되풀이해도 같은 방이 나오므로 원래 클라이언트의 재시도를 그대로 쓴다.
    넘겨받은 클라이언트는 고치지 않고 같은 설정의 새 클라이언트를 만든다(다른 기능의 재시도 설정은 그대로).
    WebClient 가 아니면(시험용 가짜) 그대로 돌려준다."""
    from slack_sdk import WebClient
    if not isinstance(client, WebClient):
        return client
    return WebClient(token=client.token, base_url=client.base_url, timeout=client.timeout, ssl=client.ssl,
                     proxy=client.proxy, headers=dict(client.headers or {}), team_id=getattr(client, 'team_id', None),
                     logger=client._logger, retry_handlers=[])


def _lookup_slack_id(email: str) -> Optional[str]:
    from dashboard.services.gw_approval import _lookup_slack_id as _lk
    return _lk(email)


def _finish(claimed: List[tuple], state: Optional[str], now: datetime) -> bool:
    """한 통의 자리 정리(한 트랜잭션) → 모든 줄이 실제로 바뀌었는지. claimed = _claim_all 결과.

    state 'sent'·'unknown' = 모든 줄을 그 상태로. None = 확실한 실패: 새로 잡은 줄은 지우고, '모름' 줄을 이어받은 것은
    (prev) 지우지 않고 그 전 내용의 '모름'으로 되돌린다 — 갔을 수도 있는 앞 시도의 흔적을 없애지 않는다.
    줄마다 batch 까지 맞아야 바꾼다 — 이 요청이 2분 넘게 걸려 다른 요청이 같은 줄을 이어받았으면 그 줄은 건드리지 않는다.
    중간에 오류가 나면 커밋하지 않는다. 바뀐 줄 수가 모자라면(이어받김): 'sent' 는 DM 이 실제로 갔으니 바꿀 수 있는 줄은
    바꿔 두고 False, 실패·모름은 하나도 바꾸지 않고 False(되돌림) — 어느 쪽이든 부른 쪽이 크게 남긴다."""
    changed = 0
    with _conn() as conn:
        for _reason, row_id, prev, batch in claimed:
            if state is None and prev is None:
                cur = conn.execute("DELETE FROM project_nudge WHERE id = ? AND state = 'sending' AND batch = ?",
                                   (row_id, batch))
            elif state is None:
                cur = conn.execute(
                    "UPDATE project_nudge SET state = 'unknown', sent_at = '', memo = ?, detail = ?, to_name = ?, "
                    "to_email = ?, to_slack_id = ?, by_name = ?, by_email = ?, created_at = ?, batch = ? "
                    "WHERE id = ? AND state = 'sending' AND batch = ?",
                    (*[prev[k] for k in _PREV_COLS], row_id, batch))
            else:
                cur = conn.execute("UPDATE project_nudge SET state = ?, sent_at = ? "
                                   "WHERE id = ? AND state = 'sending' AND batch = ?",
                                   (state, _ts(now) if state == 'sent' else '', row_id, batch))
            changed += cur.rowcount
        if changed != len(claimed) and state != 'sent':
            conn.rollback()
    return changed == len(claimed)


def _finish_failed(claimed: List[tuple], state: Optional[str], now: datetime, what: str) -> None:
    """실패 경로의 자리 정리 — 정리 자체가 실패해도 원래 실패 이유(NudgeError)를 가리지 않게 여기서 삼키고 크게 남긴다."""
    ids = ', '.join(str(c[1]) for c in claimed)
    try:
        if not _finish(claimed, state, now):
            logger.error(f'[알리기] {what} 뒤 자리 정리가 반영되지 않음 (줄 {ids})', extra={'force_alert': True})
    except Exception as exc:
        logger.error(f'[알리기] {what} 뒤 자리 정리 실패 (줄 {ids}) — 2분 뒤 기록에 "갔는지 확인 안 됨"으로 보임: {exc}',
                     extra={'force_alert': True})


# 슬랙이 '실패'라고 답했어도 갔는지 알 수 없는 경우(서버 쪽 오류·중간 장비의 5xx)
_SLACK_UNSURE = {'fatal_error', 'internal_error', 'service_unavailable', 'request_timeout'}
# 다시 눌러도 풀리지 않는 설정·계정 문제 — 사람이 고쳐야 한다
_SLACK_PERMANENT = {'invalid_auth', 'not_authed', 'token_revoked', 'token_expired', 'account_inactive', 'missing_scope',
                    'no_permission', 'invalid_blocks', 'invalid_arguments', 'user_disabled', 'user_not_found',
                    'users_not_found', 'channel_not_found', 'cannot_dm_bot', 'not_allowed_token_type'}


def _slack_error(exc) -> tuple:
    """SlackApiError → (오류 코드, 'failed'|'unsure'|'permanent')."""
    resp = getattr(exc, 'response', None)
    data = resp if isinstance(resp, dict) else (getattr(resp, 'data', None) or {})
    code = str((data.get('error') if isinstance(data, dict) else '') or '')
    status = getattr(resp, 'status_code', 200) or 200
    if status >= 500 or code in _SLACK_UNSURE or 'non-JSON' in code or not code:
        return code or f'http_{status}', 'unsure'
    return code, ('permanent' if code in _SLACK_PERMANENT else 'failed')


_MSG_PERMANENT = '슬랙 설정이나 담당자 슬랙 계정에 문제가 있어 보내지 못했습니다. 다시 눌러도 같으니 전산 담당자에게 알려 주세요.'


def normalize_reasons(reasons) -> List[str]:
    """요청의 사유 → 정해진 순서의 목록. 옛 화면은 reason 하나(str)를 보낸다(재시작 전후 화면·서버가 엇갈리는 동안)."""
    if isinstance(reasons, str):
        reasons = [reasons]
    if not isinstance(reasons, (list, tuple)):
        raise NudgeError('VALIDATION_ERROR', '알릴 사유를 골라 주세요.')
    picked = {str(r or '').strip() for r in reasons} - {''}
    if not picked:
        raise NudgeError('VALIDATION_ERROR', '알릴 사유를 하나 이상 골라 주세요.')
    unknown = picked - set(REASONS)
    if unknown:
        raise NudgeError('VALIDATION_ERROR', '알 수 없는 사유가 있습니다. 화면을 새로 고친 뒤 다시 골라 주세요.')
    return sorted(picked, key=_reason_rank)


def send(code: str, reasons, memo: str, by_name: str, by_email: str,
         client=None, today: Optional[date] = None) -> dict:
    """담당자 DM 한 통 보내기(고른 사유 전부) → {'sent': 기록, 'to_name', 'recorded'}. 못 보내면 NudgeError(창에 이유 표시).

    reasons = 사유 하나(str, 옛 화면) 또는 목록. 고른 사유는 전부 같은 상태로 기록된다(보냄·모름·지움)."""
    from slack_sdk.errors import SlackApiError
    import uuid
    code = (code or '').strip()
    reasons = normalize_reasons(reasons)
    memo = re.sub(r'\s+', ' ', str(memo or '')).strip()
    if len(memo) > MEMO_MAX:
        raise NudgeError('VALIDATION_ERROR', f'메모는 {MEMO_MAX}자까지 쓸 수 있습니다. 지금 {len(memo)}자입니다.')
    if not memo and any(r in MEMO_REQUIRED for r in reasons):
        raise NudgeError('VALIDATION_ERROR', '계약서를 고르면 무엇이 모자라거나 틀렸는지 메모에 적어 주세요.')
    label = ' · '.join(REASONS[r] for r in reasons)
    what = f'{code} {label}'

    # ── 여기부터 자리를 잡기 전까지는 아무것도 가지 않는다 — 어떤 오류든 '보내지 않았습니다'로 답한다 ──
    try:
        rec = find_record(code)
        if rec is None:
            raise NudgeError('PROJECT_NOT_FOUND', '공사를 찾지 못했습니다. 화면을 새로 고친 뒤 다시 열어 주세요.', 404)
        mgr = resolve_manager(code, rec)
        if not mgr['ok']:
            raise NudgeError('NO_MANAGER', mgr['why'], 409)
        sid = _lookup_slack_id(mgr['email'])
        if sid is None:
            raise NudgeError('SLACK_UNAVAILABLE', '지금 슬랙에 연결되지 않아 보내지 못했습니다. 잠시 뒤 다시 보내 주세요.', 503)
        if not sid:
            raise NudgeError('NO_SLACK', f"담당자 {mgr['name']} 님의 슬랙 계정을 찾지 못해 보내지 못했습니다. "
                                         '슬랙에 등록된 메일이 그룹웨어 로그인 메일과 같은지 확인해 주세요.', 409)
        client = client or _client()
        if client is None:
            logger.error('[알리기] SLACK_NOTIFY_BOT_TOKEN·SLACK_BOT_TOKEN 이 모두 없어 담당자 알림을 보낼 수 없음', extra={'force_alert': True})
            raise NudgeError('SLACK_UNAVAILABLE', _MSG_PERMANENT, 503)
        today = today or date.today()
        ev = evaluate(rec, _issued_summary(code), today)
        lines = {r: ev['reasons'][r]['lines'] for r in reasons}
        dm = build_dm(code, site_name(rec), reasons, lines, memo, by_name, cancelled=is_cancelled(rec),
                      note=project_note(rec))
        now = _now()
        with _conn() as conn:
            claimed = _claim_all(conn, code, reasons, today.isoformat(), now, {
                'memo': memo, 'to_name': mgr['name'], 'to_email': mgr['email'],
                'to_slack_id': sid, 'by_name': by_name, 'by_email': by_email},
                {r: ' '.join(lines[r]) for r in reasons}, uuid.uuid4().hex)
    except NudgeError:
        raise
    except Exception as exc:
        logger.error(f'[알리기] 보내기 전 단계 오류 ({what}): {exc}', exc_info=True)
        raise NudgeError('NOT_SENT', '보내기 전에 오류가 나서 보내지 않았습니다. 잠시 뒤 다시 보내 주세요.', 500)

    who = f'{what} → {mgr["email"]}'
    try:
        ch = ((client.conversations_open(users=sid).get('channel') or {}) or {}).get('id', '')
        if not ch:
            raise RuntimeError('DM 방 id 가 비어 있음')
    except Exception as exc:       # 방을 여는 단계 — 아직 아무것도 안 갔다
        _finish_failed(claimed, None, now, 'DM 방 열기 실패')
        err, kind = _slack_error(exc) if isinstance(exc, SlackApiError) else (type(exc).__name__, 'failed')
        if kind == 'permanent':
            logger.error(f'[알리기] DM 방 열기 실패 — 설정·계정 문제 {err} ({who})', extra={'force_alert': True})
            raise NudgeError('SLACK_FAILED', _MSG_PERMANENT, 502)
        logger.warning(f'[알리기] DM 방 열기 실패 {err} ({who}): {exc}')
        raise NudgeError('SLACK_FAILED', '슬랙에서 담당자와의 대화방을 열지 못해 보내지 못했습니다. 잠시 뒤 다시 보내 주세요.', 502)
    unsure_msg = ('슬랙의 답을 받지 못해 갔는지 알 수 없습니다. '
                  f"{mgr['name']} 님께 받았는지 물어보거나 다시 보내 주세요.")
    try:
        # 연결 오류 때 저절로 다시 보내지 않는 클라이언트로 — 두 번 가지 않게(끊기면 아래 '모름' 길)
        _no_retry_poster(client).chat_postMessage(channel=ch, text=dm['text'], blocks=dm['blocks'], unfurl_links=False)
    except SlackApiError as exc:
        err, kind = _slack_error(exc)
        if kind == 'unsure':       # 슬랙 서버 쪽 오류·5xx — 갔을 수도 있다
            _finish_failed(claimed, 'unknown', now, 'DM 결과 모름')
            logger.warning(f'[알리기] DM 발송 결과 모름 {err} ({who}): {exc}')
            raise NudgeError('SLACK_UNKNOWN', unsure_msg, 502)
        _finish_failed(claimed, None, now, 'DM 발송 실패')     # 슬랙이 분명히 거절 — 가지 않았다
        if kind == 'permanent':
            logger.error(f'[알리기] DM 발송 실패 — 설정·계정 문제 {err} ({who})', extra={'force_alert': True})
            raise NudgeError('SLACK_FAILED', _MSG_PERMANENT, 502)
        logger.warning(f'[알리기] DM 발송 실패 {err} ({who}): {exc}')
        raise NudgeError('SLACK_FAILED', '슬랙이 메시지를 받지 않아 보내지 못했습니다. 잠시 뒤 다시 보내 주세요.', 502)
    except Exception as exc:       # 답을 못 받음 — 갔는지 알 수 없다
        _finish_failed(claimed, 'unknown', now, 'DM 결과 모름')
        logger.warning(f'[알리기] DM 발송 결과 모름 ({who}): {exc}')
        raise NudgeError('SLACK_UNKNOWN', unsure_msg, 502)
    sent_at = _now()
    logger.info(f'[알리기] {what} → {mgr["email"]} (보낸 사람 {by_email})')
    try:
        recorded = _finish(claimed, 'sent', sent_at)
        if not recorded:
            logger.error(f'[알리기] DM 은 갔는데 보낸 기록이 반영되지 않음 ({what}, 줄 {[c[1] for c in claimed]})',
                         extra={'force_alert': True})
    except Exception as exc:       # DM 은 갔다 — 기록만 못 남김. 보낸 것으로 답하되 기록이 빠졌다고 알린다
        recorded = False
        logger.error(f'[알리기] DM 은 갔는데 보낸 기록을 남기지 못함 ({what}): {exc}',
                     extra={'force_alert': True})
    return {'sent': {'reason': reasons[0], 'reasons': reasons, 'label': label, 'day': today.isoformat(),
                     'state': 'sent', 'at': _ts(sent_at), 'memo': memo, 'to_name': mgr['name'], 'by_name': by_name},
            'to_name': mgr['name'], 'recorded': recorded}
