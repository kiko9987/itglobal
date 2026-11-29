"""연말정산 자료 모으기 (2026-11-10) — 계산·신고는 세무사, 그룹웨어는 모으고·넘기고·나눠 준다.

두 방식 모두 받는다(KiKO 11-10 "둘 다 대비"):
  ① 홈택스 「간소화자료 일괄제공」 — 회사가 직원 명단을 홈택스에 등록 → 직원이 홈택스에서 동의 →
     국세청이 회사·세무사에 바로 넘김. 그룹웨어는 명단(이름·주민번호) 뽑기와 "동의했어요" 확인·알림.
  ② 간소화 PDF 직접 업로드 — 예전 방식.
공통: 부양가족 변경 확인, 간소화에 안 나오는 추가 증빙 업로드, 제출 → 경영지원 현황판(보완 요청·완료·
     미제출자 슬랙 알림·전체 자료 묶음 내려받기) → 세무사 결과(원천징수영수증)를 각자 서류함에.
서류는 인사 서류함(hr_documents)에 꼬리표 ye<귀속연도> 를 붙여 둔다. 열람은 본인 + 인사카드 관리자.
"""
from __future__ import annotations

import csv
import io
import os
import zipfile
from contextlib import contextmanager
from datetime import date, datetime
from typing import Dict, List, Optional

from dashboard.services import hr
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

PREP, OPEN, CLOSED = 'prep', 'open', 'closed'
SEASON_LABEL = {PREP: '준비 중', OPEN: '진행 중', CLOSED: '마감'}
DRAFT, SUBMITTED, RETURNED, DONE = 'draft', 'submitted', 'returned', 'done'
STATUS_LABEL = {DRAFT: '작성 중', SUBMITTED: '제출', RETURNED: '보완 요청', DONE: '완료'}
METHOD_BULK, METHOD_PDF = 'bulk', 'pdf'
KIND_TYPES = {'simple': '연말정산 간소화자료', 'extra': '연말정산 추가증빙', 'result': '원천징수영수증'}

_DDL = [
    '''CREATE TABLE IF NOT EXISTS ye_seasons (
        year INTEGER PRIMARY KEY,
        status TEXT NOT NULL DEFAULT 'prep',
        due_date TEXT,
        notice TEXT,
        updated_by TEXT,
        updated_at TIMESTAMP
    )''',
    '''CREATE TABLE IF NOT EXISTS ye_submissions (
        year INTEGER NOT NULL,
        person_id INTEGER NOT NULL,
        method TEXT,
        bulk_consent INTEGER NOT NULL DEFAULT 0,
        family_consent INTEGER NOT NULL DEFAULT 0,
        family_status TEXT,
        family_note TEXT,
        note TEXT,
        status TEXT NOT NULL DEFAULT 'draft',
        returned_reason TEXT,
        submitted_at TEXT,
        done_at TEXT,
        updated_at TEXT,
        PRIMARY KEY (year, person_id)
    )''',
]
_table_ready = False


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


def current_year(today: Optional[date] = None) -> int:
    """지금 다루는 귀속연도 — 1~3월은 작년 귀속(연말정산 기간), 그 밖엔 올해 귀속(준비)."""
    today = today or date.today()
    return today.year - 1 if today.month <= 3 else today.year


def tag(year: int) -> str:
    return f'ye{year}'


# ── 시즌(경영지원이 열고 닫음) ─────────────────────────────────────────
def season(year: int) -> dict:
    with _conn() as conn:
        r = conn.execute('SELECT * FROM ye_seasons WHERE year = ?', (year,)).fetchone()
    s = dict(r) if r else {'year': year, 'status': PREP, 'due_date': None, 'notice': None}
    s['status_label'] = SEASON_LABEL.get(s['status'], s['status'])
    return s


def set_season(year: int, by: str, status: Optional[str] = None, due_date: Optional[str] = None,
               notice: Optional[str] = None) -> dict:
    if not hr.is_hr_admin(by):
        raise PermissionError('연말정산 설정은 경영지원·대표만 할 수 있습니다.')
    cur = season(year)
    st = status or cur['status']
    if st not in SEASON_LABEL:
        raise ValueError('상태 값이 올바르지 않습니다.')
    due = cur.get('due_date') if due_date is None else (due_date or None)
    if due:
        date.fromisoformat(due)
    nt = cur.get('notice') if notice is None else (notice.strip() or None)
    with _conn() as conn:
        conn.execute('INSERT INTO ye_seasons (year, status, due_date, notice, updated_by, updated_at) VALUES (?,?,?,?,?,?) '
                     'ON CONFLICT(year) DO UPDATE SET status=excluded.status, due_date=excluded.due_date, '
                     'notice=excluded.notice, updated_by=excluded.updated_by, updated_at=excluded.updated_at',
                     (year, st, due, nt, by.lower(), _now()))
    return season(year)


# ── 직원 제출 ─────────────────────────────────────────────────────────
def _sub(year: int, person_id: int) -> dict:
    with _conn() as conn:
        r = conn.execute('SELECT * FROM ye_submissions WHERE year = ? AND person_id = ?', (year, person_id)).fetchone()
    if r:
        d = dict(r)
    else:
        d = {'year': year, 'person_id': person_id, 'method': None, 'bulk_consent': 0, 'family_consent': 0,
             'family_status': None, 'family_note': None, 'note': None, 'status': DRAFT, 'returned_reason': None,
             'submitted_at': None, 'done_at': None}
    for k in ('bulk_consent', 'family_consent'):
        d[k] = bool(d.get(k))
    d['status_label'] = STATUS_LABEL.get(d['status'], d['status'])
    return d


def _save_sub(year: int, person_id: int, **vals) -> None:
    cur = _sub(year, person_id)
    cur.update(vals)
    with _conn() as conn:
        conn.execute('INSERT INTO ye_submissions (year, person_id, method, bulk_consent, family_consent, family_status, '
                     'family_note, note, status, returned_reason, submitted_at, done_at, updated_at) '
                     'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(year, person_id) DO UPDATE SET '
                     'method=excluded.method, bulk_consent=excluded.bulk_consent, family_consent=excluded.family_consent, '
                     'family_status=excluded.family_status, family_note=excluded.family_note, note=excluded.note, '
                     'status=excluded.status, returned_reason=excluded.returned_reason, submitted_at=excluded.submitted_at, '
                     'done_at=excluded.done_at, updated_at=excluded.updated_at',
                     (year, person_id, cur['method'], int(bool(cur['bulk_consent'])), int(bool(cur['family_consent'])),
                      cur['family_status'], cur['family_note'], cur['note'], cur['status'], cur['returned_reason'],
                      cur['submitted_at'], cur['done_at'], _now()))


def my_view(person: dict, year: Optional[int] = None) -> dict:
    year = year or current_year()
    docs = hr.documents(person['id'], tag=tag(year))
    return {
        'year': year, 'season': season(year), 'submission': _sub(year, person['id']),
        'simple_docs': [d for d in docs if d['doc_type'] == KIND_TYPES['simple']],
        'extra_docs': [d for d in docs if d['doc_type'] == KIND_TYPES['extra']],
        'result_docs': [d for d in docs if d['doc_type'] == KIND_TYPES['result']],
        'name': person['name'],
    }


def _editable(year: int, person_id: int) -> dict:
    s = season(year)
    if s['status'] != OPEN:
        raise PermissionError('지금은 연말정산 자료를 받는 기간이 아닙니다.')
    sub = _sub(year, person_id)
    if sub['status'] not in (DRAFT, RETURNED):
        raise PermissionError('이미 제출했습니다. 고치려면 「수정하기」를 눌러 주세요.')
    return sub


def save_answers(person_id: int, year: int, data: Dict) -> dict:
    _editable(year, person_id)
    vals = {}
    if 'method' in data:
        if data['method'] not in (METHOD_BULK, METHOD_PDF, None, ''):
            raise ValueError('자료 제출 방식이 올바르지 않습니다.')
        vals['method'] = data['method'] or None
    for k in ('bulk_consent', 'family_consent'):
        if k in data:
            vals[k] = bool(data[k])
    if 'family_status' in data:
        if data['family_status'] not in ('none', 'changed', None, ''):
            raise ValueError('부양가족 변경 여부가 올바르지 않습니다.')
        vals['family_status'] = data['family_status'] or None
    for k in ('family_note', 'note'):
        if k in data:
            vals[k] = (str(data[k] or '').strip()[:1000]) or None
    _save_sub(year, person_id, **vals)
    return _sub(year, person_id)


def upload(person_id: int, year: int, kind: str, file_name: str, data: bytes, by: str) -> dict:
    """본인 자료 업로드(간소화 PDF·추가 증빙). 기간 안·제출 전에만."""
    if kind not in ('simple', 'extra'):
        raise ValueError('자료 종류가 올바르지 않습니다.')
    _editable(year, person_id)
    return hr.save_document(person_id, KIND_TYPES[kind], file_name, data, by, tag=tag(year), trusted=True)


def delete_upload(person_id: int, year: int, doc_id: int, by: str) -> None:
    _editable(year, person_id)
    d = hr.document_file(doc_id)
    if not d or d['person_id'] != person_id or d.get('tag') != tag(year) or d['doc_type'] == KIND_TYPES['result']:
        raise PermissionError('지울 수 없는 자료입니다.')
    hr.delete_document(doc_id, by, trusted=True)


def problems(view: dict) -> List[str]:
    """제출 전 빠진 것(화면 안내·제출 막기 공용)."""
    sub = view['submission']
    out = []
    if sub['method'] == METHOD_BULK:
        if not sub['bulk_consent']:
            out.append('홈택스에서 회사 자료 제공에 동의한 뒤 「동의했어요」를 체크해 주세요.')
    elif sub['method'] == METHOD_PDF:
        if not view['simple_docs']:
            out.append('홈택스 간소화 자료 PDF를 업로드해 주세요.')
    else:
        out.append('간소화 자료를 어떻게 낼지 골라 주세요.')
    if sub['family_status'] not in ('none', 'changed'):
        out.append('부양가족 변경이 있는지 골라 주세요.')
    elif sub['family_status'] == 'changed' and not (sub.get('family_note') or '').strip():
        out.append('바뀐 부양가족 내용을 적어 주세요.')
    return out


def submit(person_id: int, year: int, person: dict) -> dict:
    _editable(year, person_id)
    v = my_view(person, year)
    p = problems(v)
    if p:
        raise ValueError(p[0])
    _save_sub(year, person_id, status=SUBMITTED, submitted_at=_now(), returned_reason=None)
    hr.log_access(person_id, f'person:{person_id}', 'ye_submit', str(year))
    return _sub(year, person_id)


def reopen(person_id: int, year: int) -> dict:
    """본인이 제출을 되돌려 고치기 — 기간 안이고 경영지원이 완료 처리하기 전까지."""
    if season(year)['status'] != OPEN:
        raise PermissionError('지금은 연말정산 자료를 받는 기간이 아닙니다.')
    sub = _sub(year, person_id)
    if sub['status'] != SUBMITTED:
        raise PermissionError('제출한 상태에서만 수정할 수 있습니다.')
    # 지금 상태를 조건으로 건 UPDATE — 예전엔 읽고 나서 통째로 덮어써서, 그 사이 경영지원이 [완료]·[보완 요청]을
    # 누르면 그걸 '작성 중'으로 덮었다(경영지원 쪽 set_status 는 11-24 에 막음, 이쪽은 11-29 부장님 '미리 수정')
    with _conn() as conn:
        changed = conn.execute('UPDATE ye_submissions SET status = ?, updated_at = ? '
                               'WHERE year = ? AND person_id = ? AND status = ?',
                               (DRAFT, _now(), year, person_id, SUBMITTED)).rowcount == 1
    if not changed:
        now = _sub(year, person_id)['status']
        logger.info(f'[연말정산] 수정하기 충돌 #{person_id} {year}: 지금 {now}')
        if now == DONE:
            raise PermissionError('그 사이 경영지원이 완료 처리했어요. 고칠 게 있으면 경영지원에 말씀해 주세요.')
        raise StatusConflict(STATUS_CONFLICT_MSG)
    hr.log_access(person_id, f'person:{person_id}', 'ye_reopen', str(year))
    return _sub(year, person_id)


# ── 경영지원 현황판 ────────────────────────────────────────────────────
def admin_rows(year: int) -> List[dict]:
    rows = []
    for p in hr.list_people(include_resigned=False):
        sub = _sub(year, p['id'])
        docs = hr.documents(p['id'], tag=tag(year))
        rows.append({
            'person_id': p['id'], 'name': p['name'], 'department': p.get('department') or '',
            'access': p.get('access'), 'job_role': p.get('job_role') or '',
            'status': sub['status'], 'status_label': sub['status_label'], 'method': sub['method'],
            'bulk_consent': sub['bulk_consent'], 'family_consent': sub['family_consent'],
            'family_status': sub['family_status'], 'family_note': sub['family_note'], 'note': sub['note'],
            'returned_reason': sub['returned_reason'], 'submitted_at': sub['submitted_at'],
            'simple': sum(1 for d in docs if d['doc_type'] == KIND_TYPES['simple']),
            'extra': sum(1 for d in docs if d['doc_type'] == KIND_TYPES['extra']),
            'result': sum(1 for d in docs if d['doc_type'] == KIND_TYPES['result']),
        })
    return rows


class StatusConflict(Exception):
    """경영지원 상태 바꾸기 — 화면을 연 뒤 직원이 상태를 바꿔 조건이 안 맞음(라우트가 409)."""


STATUS_CONFLICT_MSG = '그 사이 상태가 바뀌었어요. 새로 고쳐 주세요.'
# 경영지원이 바꿀 수 있는 상태 ← 그 전 상태(현황판 단추와 같음: 제출 → 완료·보완 요청, 완료 → 제출로 되돌리기)
_ADMIN_FROM = {DONE: SUBMITTED, RETURNED: SUBMITTED, SUBMITTED: DONE}


def set_status(person_id: int, year: int, status: str, by: str, reason: str = '') -> dict:
    """경영지원의 완료·보완 요청·완료 취소. 지금 상태를 조건으로 건 UPDATE — 예전엔 확인 없이 덮어써서
    직원이 그 사이 「수정하기」로 '작성 중'이 된 걸 [완료]가 덮을 수 있었다(11-24 조용한 실패 점검).
    조건이 안 맞으면 StatusConflict."""
    if not hr.is_hr_admin(by):
        raise PermissionError('경영지원·대표만 할 수 있습니다.')
    if status not in _ADMIN_FROM:
        raise ValueError('상태 값이 올바르지 않습니다.')
    if status == RETURNED and not reason.strip():
        raise ValueError('보완 요청 사유를 적어 주세요.')
    sets = {RETURNED: ('returned_reason = ?', reason.strip()[:500]),
            DONE: ('done_at = ?', _now()),
            SUBMITTED: ('done_at = ?', None)}[status]
    with _conn() as conn:
        cur = conn.execute(f'UPDATE ye_submissions SET status = ?, {sets[0]}, updated_at = ? '
                           'WHERE year = ? AND person_id = ? AND status = ?',
                           (status, sets[1], _now(), year, person_id, _ADMIN_FROM[status]))
        changed = cur.rowcount == 1
    if not changed:
        now = _sub(year, person_id)['status']
        logger.info(f'[연말정산] 상태 바꾸기 충돌 #{person_id} {year}: {now} → {status} 요청(by {by})')
        raise StatusConflict(STATUS_CONFLICT_MSG)
    hr.log_access(person_id, by, f'ye_{status}', reason.strip()[:200])
    return _sub(year, person_id)


ROSTER_CHECK_SHEET = '확인 필요'      # 명단 엑셀에서 주민번호가 빠진 사람(이름·사유만)


def roster_xlsx(year: int, by: str) -> bytes:
    """홈택스 일괄제공 신청용 명단(재직자 이름·주민번호 전체). 받으면 기록이 남는다."""
    if not hr.is_hr_admin(by):
        raise PermissionError('경영지원·대표만 받을 수 있습니다.')
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f'{year}년 귀속 명단'
    ws.append(['성명', '주민등록번호', '입사일', '제출 방식'])
    from dashboard.utils.spreadsheet_safe import xlsx_append_text   # (2026-11-13)
    # 주민번호 빈칸·'(읽기 실패)'가 로그 없이 명단에 섞여 홈택스 등록에서야 알게 됐다(11-24 조용한 실패 점검) →
    #   '확인 필요' 시트(이름·사유만)에 모으고, 복호화 실패는 ERROR. 주민번호 값·오류 문구는 로그에 넣지 않는다.
    check, read_fail = [], []
    for p in hr.list_people(include_resigned=False):
        full = hr.get_person(p['id'])
        ssn = ''
        if full.get('ssn_enc'):
            try:
                ssn = hr.decrypt_ssn(full['ssn_enc'])
            except hr.SsnKeyMissing:
                ssn = '(읽기 실패)'
                check.append((p['name'], '주민번호를 읽을 열쇠가 서버에 없음 — 부장님께 말해 주세요'))
                read_fail.append((p['name'], '열쇠 없음'))
            except Exception as e:
                ssn = '(읽기 실패)'
                check.append((p['name'], '저장된 주민번호를 읽지 못함 — 인사카드에 다시 넣어 주세요'))
                read_fail.append((p['name'], type(e).__name__))
        else:
            check.append((p['name'], '인사카드에 주민번호 없음 — 인사카드에 넣은 뒤 다시 받아 주세요'))
        m = _sub(year, p['id'])['method']
        xlsx_append_text(ws, [p['name'], ssn, p.get('hire_date') or '',
                              {'bulk': '일괄제공', 'pdf': 'PDF 업로드'}.get(m or '', '')])
    for col, w in zip('ABCD', (12, 18, 12, 12)):
        ws.column_dimensions[col].width = w
    if check:
        cs = wb.create_sheet(ROSTER_CHECK_SHEET)
        cs.append(['성명', '사유'])
        for name, why in check:
            xlsx_append_text(cs, [name, why])
        cs.column_dimensions['A'].width = 12
        cs.column_dimensions['B'].width = 60
    if read_fail:
        logger.error(f'[연말정산] {year}년 명단에서 주민번호를 못 읽은 사람 {len(read_fail)}명 — '
                     + ', '.join(f'{n}({w})' for n, w in read_fail)
                     + '. 명단 엑셀의 「확인 필요」 시트 참고.', force_alert=True)
    buf = io.BytesIO()
    wb.save(buf)
    hr.log_access(None, by, 'ye_roster', f'{year} 재직자 명단(주민번호 포함)' + (f' · 확인 필요 {len(check)}명' if check else ''))
    return buf.getvalue()


MISSING_LIST_NAME = '누락_파일_목록.txt'


def bundle_zip(year: int, by: str) -> bytes:
    """세무사 전달용 — 사람별 폴더에 간소화·추가 증빙 + 요약표(CSV). 받으면 기록이 남는다."""
    return bundle_zip_report(year, by)[0]


def bundle_zip_report(year: int, by: str) -> tuple:
    """bundle_zip + 빠진 파일 수. (zip 바이트, 빠진 파일 수)
    장부엔 있는데 파일이 없거나 못 읽은 서류가 예전엔 조용히 빠져 요약표(장부 기준 개수)와 zip 이 안 맞았다 →
    zip 에 누락_파일_목록.txt(이름·종류·파일명·사유만, 경로·주민번호 X), 요약표에 '누락' 칸, ERROR 알림
    (11-24 조용한 실패 점검)."""
    if not hr.is_hr_admin(by):
        raise PermissionError('경영지원·대표만 받을 수 있습니다.')
    from dashboard.utils.spreadsheet_safe import csv_safe_row   # 직원 메모가 수식으로 안 되게 (2026-11-13)
    buf = io.BytesIO()
    summary = io.StringIO()
    w = csv.writer(summary)
    w.writerow(['성명', '부서', '상태', '제출 방식', '홈택스 동의', '부양가족 동의', '부양가족 변경', '변경 내용', '메모',
                '간소화 PDF', '추가 증빙', '누락', '제출 시각'])
    missing = []          # (이름, 종류, 파일명, 사유)
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for r in admin_rows(year):
            miss_here = 0
            for d in hr.documents(r['person_id'], tag=tag(year)):
                if d['doc_type'] == KIND_TYPES['result']:
                    continue
                kind = '간소화' if d['doc_type'] == KIND_TYPES['simple'] else '추가증빙'
                f = hr.document_file(d['id'])
                why = ''
                if not f:
                    why = '장부에 파일 정보 없음'
                elif not os.path.exists(f['path']):
                    why = '파일 없음'
                else:
                    try:      # 통째로 읽은 뒤 넣는다 — 읽다 실패해 zip 이 깨지지 않게(서류는 8MB 이하)
                        with open(f['path'], 'rb') as fh:
                            data = fh.read()
                    except OSError:
                        why = '파일 읽기 실패'
                    else:
                        z.writestr(f"{r['name']}_{r['person_id']}/{kind}_{d['id']}_{d['file_name']}", data)
                if why:
                    miss_here += 1
                    missing.append((r['name'], kind, d.get('file_name') or '', why))
            w.writerow(csv_safe_row([r['name'], r['department'], r['status_label'],
                        {'bulk': '일괄제공', 'pdf': 'PDF 업로드'}.get(r['method'] or '', ''),
                        '예' if r['bulk_consent'] else '', '예' if r['family_consent'] else '',
                        {'none': '없음', 'changed': '있음'}.get(r['family_status'] or '', ''),
                        r['family_note'] or '', r['note'] or '', r['simple'], r['extra'], miss_here or '',
                        r['submitted_at'] or '']))
        z.writestr(f'{year}년귀속_연말정산_요약.csv', '﻿' + summary.getvalue())
        if missing:
            lines = [f'{year}년 귀속 연말정산 묶음에서 빠진 파일 {len(missing)}개',
                     '장부에는 있는데 서버에서 파일을 찾지 못했어요. 본인에게 다시 올려 달라고 하거나 세무사에 따로 전해 주세요.',
                     '', '이름\t종류\t파일명\t사유']
            lines += ['\t'.join(' '.join(str(v).split()) for v in m) for m in missing]   # 칸 안 탭·줄바꿈은 빈칸으로
            z.writestr(MISSING_LIST_NAME, '﻿' + '\r\n'.join(lines) + '\r\n')
    if missing:
        who = sorted({m[0] for m in missing})
        logger.error(f'[연말정산] {year}년 묶음에서 파일 {len(missing)}개 빠짐 — {", ".join(who)}. '
                     f'zip 안 {MISSING_LIST_NAME} 참고, 다시 올려 받아 주세요.',
                     force_alert=True)   # get_logger 감싸개는 키워드를 그대로 record 칸으로(extra={...} 로 주면 안 먹음)
    hr.log_access(None, by, 'ye_bundle', f'{year} 전체 자료 묶음' + (f' (누락 {len(missing)}개)' if missing else ''))
    return buf.getvalue(), len(missing)


def upload_result(person_id: int, year: int, file_name: str, data: bytes, by: str) -> dict:
    """세무사가 준 근로소득 원천징수영수증 — 그 사람 서류함에(꼬리표 붙여)."""
    if not hr.is_hr_admin(by):
        raise PermissionError('경영지원·대표만 할 수 있습니다.')
    return hr.save_document(person_id, KIND_TYPES['result'], file_name, data, by, tag=tag(year))


# ── 슬랙 알림(휴가 봇 DM) ─────────────────────────────────────────────
def _dm(slack_id: str, text: str) -> bool:
    try:
        from dashboard.blueprints.slack_leave import leave_client
        client = leave_client()
        if not client or not slack_id:
            return False
        client.chat_postMessage(channel=slack_id, text=text)
        return True
    except Exception as e:
        logger.warning(f'[연말정산] 슬랙 DM 실패({slack_id}): {e}')
        return False


def _due_text(year: int) -> str:
    due = season(year).get('due_date')
    if not due:
        return ''
    d = date.fromisoformat(due)
    return f' 마감은 *{d.month}월 {d.day}일*이에요.'


def notify_pending(year: int, by: str) -> dict:
    """아직 제출 안 했거나 보완 요청을 받은 사람에게 DM."""
    if not hr.is_hr_admin(by):
        raise PermissionError('경영지원·대표만 할 수 있습니다.')
    if season(year)['status'] != OPEN:
        raise PermissionError('연말정산이 진행 중일 때만 알림을 보낼 수 있습니다.')
    sent, skipped = [], []
    for r in admin_rows(year):
        if r['status'] in (SUBMITTED, DONE):
            continue
        p = hr.get_person(r['person_id'])
        if r['status'] == RETURNED:
            text = (f'*{year}년 귀속 연말정산* 자료 보완을 요청드려요.\n사유: {r["returned_reason"] or "-"}\n'
                    f'그룹웨어 → 인사 → 연말정산에서 고친 뒤 다시 제출해 주세요.{_due_text(year)}')
        else:
            text = (f'*{year}년 귀속 연말정산* 자료를 아직 제출하지 않으셨어요.\n'
                    f'그룹웨어 → 인사 → 연말정산에서 간소화 자료 제출 방식을 고르고 제출해 주세요.{_due_text(year)}')
        (sent if _dm(p.get('slack_id') or '', text) else skipped).append(r['name'])
    hr.log_access(None, by, 'ye_notify', f'{year} 보냄 {len(sent)} · 못 보냄 {len(skipped)}')
    return {'sent': sent, 'skipped': skipped}


def notify_result(person_id: int, year: int) -> bool:
    p = hr.get_person(person_id)
    return _dm((p or {}).get('slack_id') or '',
               f'*{year}년 귀속 근로소득 원천징수영수증*이 그룹웨어 서류함에 올라왔어요.\n'
               '그룹웨어 → 인사 → 연말정산(또는 내 정보 → 서류)에서 볼 수 있어요.')
