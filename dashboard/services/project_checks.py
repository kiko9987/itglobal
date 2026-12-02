"""확인할 공사 (2026-11-29) — 시트 공사 정보를 견적 파일·일정공유 캘린더와 맞춰 보고, 다른 곳을 직원에게 묻는다.

부장님 결정(11-29): 전 직원이 보고 고친다. 토스 원칙 — 한 줄에 질문 하나, 맞는 쪽 버튼 하나로 끝,
'시트가 맞아요'를 고르면 값이 바뀌기 전까지 다시 묻지 않는다.

  · 밤마다(run) 최근 공사를 다시 맞춰 결과를 users.db 에 둔다. 화면(open_items)은 그 결과에서
    이미 고친 것·'맞아요'를 고른 것·그 사이 값이 바뀐 것을 빼고 보여 준다.
  · 견적: 공사 폴더의 엑셀 견적 중 합계가 시트 '총액 1'과 같은 것(없으면 파일 이름에 '최종'·'공사확정'
    붙은 것)을 확정 견적으로 보고 브랜드·평형·실내기 대수를 비교한다. 폴더 파일이 그대로면 다시 받지 않는다.
  · 캘린더: 일정 제목의 장소(주소·건물·호실·동네 이름)·시공팀·제품·날짜로 공사와 짝을 짓는다.
    제목 앞 이니셜이 있으면 그 담당 공사만 본다(없으면 만든 사람 이니셜이라 담당을 가리지 않음).
  · 고치기는 화면이 프로젝트 수정 API(PUT /api/projects/<코드>)로 바로 보낸다 — 버전 확인·쓰기 대기열·
    카드 댓글이 프로젝트 화면과 똑같다. 여기서는 시트를 쓰지 않는다.

처음 분석: 스크래치패드 est_audit.py·recon3.py(11-29), 결과 기록 메모리 project_gw_schedule.
"""

import hashlib
import io
import json
import re
import threading
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from typing import Dict, Iterable, List, Optional, Tuple

from dashboard.services.project_state import is_cancelled
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

WINDOW_BACK = 75          # 공사 시작이 오늘부터 75일 전 ~ 60일 뒤인 공사
WINDOW_AHEAD = 60
EVENT_PAD = 14            # 캘린더는 그 앞뒤 14일 더
MATCH_BACK_EXTRA = 60     # 점검으로 이을 때 후보 공사는 60일 더 앞까지 — 9/1 시작 공사의 9/19 마무리처럼 기간 앞에서 시작한 공사의
                          #   뒷일정이 '짝 없음'·엉뚱한 공사로 가던 것(11-30 실측: 짝 277→333, 한국가구·토리기조쿠 바로잡힘)
MAX_XLSX = 8              # 공사 하나에 읽는 엑셀 수
NO_CAL_AFTER_DAYS = 3     # 공사 시작 뒤 사흘이 지나도 일정이 없으면 묻는다
MIN_SHEET_ROWS = 1000     # 공사 현황 행 수 하한 — 시트를 못 읽으면 2줄짜리 대체 엑셀이 와서 '모두 맞아요'로 보였음(11-29)
SKIP_ALERT_RATIO = 0.2    # 견적 폴더를 못 읽은 공사가 이 비율을 넘으면 꼭 알림(11-29)

KINDS = ('date', 'crew', 'est', 'cal', 'lead')

# ── 저장소 (users.db) ───────────────────────────────────────────────
_DDL = [
    '''CREATE TABLE IF NOT EXISTS project_check_kv (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL DEFAULT ''
    )''',
    # 직원이 고른 답 — keep: '시트가 맞아요'(fp 가 같을 때만 숨김), link: 캘린더 일정 → 공사 연결
    '''CREATE TABLE IF NOT EXISTS project_check_marks (
        item_key TEXT PRIMARY KEY,
        code TEXT NOT NULL DEFAULT '',
        kind TEXT NOT NULL DEFAULT '',
        fp TEXT NOT NULL DEFAULT '',
        mark TEXT NOT NULL DEFAULT 'keep',
        link_code TEXT NOT NULL DEFAULT '',
        by_name TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT ''
    )''',
    # 점검으로 이은 일정(11-30 부장님 '제목만으로 찾은 공사보다 제대로 다 찾아 연결') — 밤 점검이 공사 전체를 놓고 짝지은 결과.
    #   일정 하나가 여러 공사일 수 있음(같은 현장·같은 날 호실 여럿) → (일정, 공사) 짝마다 한 줄. 밤마다 점검 기간 안은 새로 씀
    '''CREATE TABLE IF NOT EXISTS schedule_matches (
        event_id TEXT NOT NULL,
        code TEXT NOT NULL,
        why TEXT NOT NULL DEFAULT '',
        shared INTEGER NOT NULL DEFAULT 0,
        guess INTEGER NOT NULL DEFAULT 0,
        start TEXT NOT NULL DEFAULT '',
        end TEXT NOT NULL DEFAULT '',
        title TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT '',
        PRIMARY KEY (event_id, code)
    )''',
    'CREATE INDEX IF NOT EXISTS ix_schedule_matches_code ON schedule_matches (code)',
    # 견적 검수 결과 — 폴더 파일(id·수정 시각)이 그대로면 다시 받지 않는다
    '''CREATE TABLE IF NOT EXISTS project_check_est (
        code TEXT PRIMARY KEY,
        fp TEXT NOT NULL DEFAULT '',
        result TEXT NOT NULL DEFAULT '',
        at TEXT NOT NULL DEFAULT ''
    )''',
]
_table_ready = False
_run_lock = threading.Lock()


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
            _table_ready = True
        yield conn
        conn.commit()


def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _kv_get(key: str) -> str:
    with _conn() as conn:
        r = conn.execute('SELECT value FROM project_check_kv WHERE key=?', (key,)).fetchone()
    return r[0] if r else ''


class ChecksUnavailable(RuntimeError):
    """시트·드라이브를 제대로 못 읽음 — 결과를 저장하지 않고(지난 결과 유지) 화면엔 '못 불러왔어요'."""


def _records_ok(records) -> list:
    """공사 현황 레코드 — 너무 적으면(시트 실패 → 대체 엑셀 2줄·빈 목록) 예외. 11-29 조용한 실패 점검."""
    records = list(records or [])
    if len(records) < MIN_SHEET_ROWS:
        raise ChecksUnavailable(f'공사 현황을 {len(records)}줄만 읽었어요(시트 읽기 이상).')
    return records


def running() -> bool:
    return _run_lock.locked()


def last_error() -> dict:
    try:
        return json.loads(_kv_get('last_error') or '{}')
    except ValueError:
        return {}


def _set_error(msg: str) -> None:
    try:
        _kv_set('last_error', json.dumps({'at': _now(), 'message': str(msg)[:200]}, ensure_ascii=False))
    except Exception as e:
        logger.error(f'[확인할 공사] 실패 기록 저장 실패: {e}')


def has_result() -> bool:
    return bool(_kv_get('result'))


def result_age_hours() -> float:
    """마지막 결과가 몇 시간 전 것인지(모르면 큰 값)."""
    try:
        at = json.loads(_kv_get('result') or '{}').get('at') or ''
        return (datetime.now() - datetime.strptime(at[:19], '%Y-%m-%d %H:%M:%S')).total_seconds() / 3600
    except (ValueError, TypeError):
        return 9999.0


def _kv_set(key: str, value: str) -> None:
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO project_check_kv (key, value) VALUES (?, ?)', (key, value))


# ── 글자 규칙 ───────────────────────────────────────────────────────
BRANDS = {'LG': r'LG|엘지', '삼성': r'삼성|SAMSUNG|DVM', '캐리어': r'캐리어|CARRIER', '위니아': r'위니아'}
OUR_CREW = {'종연': '김종연', '태현': '김태현', '상흔': '남상흔', '정일': '박정일', '준연': '김준연', '학현': '김학현'}
OUTSIDE_CREW = ['이경택', '남진열', '노성현', '정건우', '최태식', '김석홍', '김경국', '김재광', '이종혁',
                '우성덕트']          # 우성덕트 = 덕트 전문 협력업체(11-30 부장님)
# 별칭은 쓰지 않음 — 이름으로만 운영(12-02 부장님). 예전 '남소장'→남진열은 틀렸음: 실제 일정 4건이 모두 아이티 일정 안
#   ('아이티 태현+남소장' 등, 아마 남상흔)이라 외주 남진열 일정으로 잘못 셌음. '김석호'(오타 1건)도 짐작하지 않음
CREW_ALIAS: dict = {}
BLANK_CREW = {'', '-', '미정'}
LANDMARK = {'마곡': '강서구', '광교': '영통구', '구월': '남동구', '배곧': '시흥', '검단': '인천서구', '구래': '김포', '영종도': '영종',
            '동탄': '동탄', '일산': '일산', '분당': '분당구', '판교': '분당구', '잠실': '송파구', '여의도': '영등포구', '성수': '성동구'}
NONWORK = re.compile(r'휴무|개인일정|연차|반차|휴가|미팅|회의|교육|건강검진|예비군|결재일|결재')
NONPROJ = re.compile(r'A/?S|에이에스|견적|실측|방문|점검|서비스|누수')
# 짝 없는 일정 중 묻지 않을 것 — 마무리·수정처럼 공사로 따로 등록하지 않는 일
NOT_NEW = re.compile(r'마무리|마감|수정|보수|잔|정리|결재|철거|이동|매입|회수|타공|선배관|배관|누설|조치|커버|교체작업|시운전|가스|전기|청소|회사|사무실|창고')
LOOSE_DAYS = 30
_PRODV = sorted(['LG', '엘지', '삼성', '캐리어', '멀티', '싱글', '주거용', '천장형', '천장', '스탠드', '벽걸이', '실내기', '실외기',
                 '냉난방기', '냉난방', '냉방기', '에어컨', '선배관', '배관', '설치', '공사', '마무리', '작업', '제품', '교체', '이전',
                 '철거', '분해', '타공', '세척', '중고', '매입', '신규', '기존', '아이티', '오전', '오후', '미정', '팀장님', '팀장',
                 '시스템', '덕트', '매립', '전열교환기', '전열', '환기', '서브', '마감', '정리', '수정', '추가', '마력', '특가', '판매',
                 '진행', '리모컨', '유선', '중앙제어', '스파이럴', '드레인', '레벨', '시운전', '결재일', '일정', '자리', '다배관',
                 '단배관', '가스', '누설', '전기', '재작업', '커버', '외부', '내부', '주방', '이동',
                 '잔', '및', '외', '건', '대', '평', '호', '층', '인', '일', '천', '스', '벽', '실'], key=len, reverse=True)
_GENERIC = {'아파트', '빌딩', '타워', '사무실', '주택', '병원', '한의원', '상가', '카페', '프라자', '센터', '월드', '현장', '프로젝트',
            '모델하우스', '학교', '교회', '본사', '지점', '매장', '공장', '창고', '식당', '영업', '콜라보', '메인', '소장님', '남소장님',
            # 12-01 실제 자료 대조 — '배관90M 전후'의 '전후'가 현장 이름으로 잡혀 18일 떨어진 다른 지역 일정이 묶였음
            '전후', '정도', '내외', '이상', '이하', '예정', '가능', '진행', '작업진행', '신규설치', '설치공사', '공사건',
            '실외', '실내'}                                    # '실외기'의 앞부분 — 거래처·현장 낱말로 읽혔음(12-01 구로 두 공사)
_INITIALS = {'JW', 'YG', 'MJ', 'MW', 'YM', 'JK', 'SJ', 'TH', 'SD', 'JSH', 'WAY', 'V', 'RT', 'S'}
_ISO = re.compile(r'^\d{4}-\d{2}-\d{2}$')


_KINDS = {'천장': r'천장|카세트', '벽걸이': r'벽걸이', '스탠드': r'스탠드'}


def feats(text: str) -> dict:
    """제품 특징 — 브랜드·평형·실내기 대수(실외기·마력·철거·이전·매입 대수는 뺌, '총 N대'가 있으면 그것)."""
    t = text or ''
    brand = {k for k, p in BRANDS.items() if re.search(p, t, re.I)}
    py = set(re.findall(r'(\d{1,3})\s*평', t)) | set(re.findall(r'[천스벽]\s*(\d{2})(?:평)?', t))
    tot = re.search(r'총\s*(\d{1,3})\s*대', t)
    u = re.sub(r'(마력|실외기|RT)\s*(실외기)?\s*\d{1,3}\s*대', ' ', t)
    u = re.sub(r'\d{1,3}\s*대\s*(철거|이전|중고매입|매입)', ' ', u)
    units = [int(x) for x in re.findall(r'(?<![총\d])(\d{1,3})\s*대', u)]
    kind = {k for k, p in _KINDS.items() if re.search(p, t)}     # 제품 모양(같은 날 같은 지역 두 공사를 가를 때, 12-01)
    return {'brand': brand, 'py': py, 'units': int(tot.group(1)) if tot else (sum(units) if units else None), 'kind': kind}


def rooms(text: str) -> set:
    """호실 번호 — '301호'·'507,508호'·'501~504호'·'307호+505'."""
    out = set()
    t = text or ''
    for m in re.finditer(r'(\d{3,4})\s*~\s*(\d{1,4})\s*호', t):
        a, b = m.group(1), m.group(2)
        b = a[:len(a) - len(b)] + b if len(b) < len(a) else b
        if int(b) - int(a) <= 50:
            out |= set(range(int(a), int(b) + 1))
    for m in re.finditer(r'((?:\d{3,4}\s*[,+]\s*)*\d{3,4})\s*호', t):
        out |= {int(x) for x in re.findall(r'\d{3,4}', m.group(1))}
    for m in re.finditer(r'호\s*\+\s*(\d{3,4})', t):
        out.add(int(m.group(1)))
    return out


def crew_set(text: str) -> set:
    """시공팀 묶음 — 외부 팀은 이름, 우리 시공팀(아이티·일용직 이름)은 '아이티' 하나로."""
    t = text or ''
    out = {n for n in OUTSIDE_CREW if n in t}
    out |= {n for a, n in CREW_ALIAS.items() if a in t}
    if '아이티' in t or any(f in t for f in OUR_CREW.values()) or any(s in t for s in OUR_CREW):
        out.add('아이티')
    return out


def crew_text(titles: Iterable[str]) -> str:
    """캘린더 제목들 → 시트 '시공자' 칸 글자. 외부 팀 이름 먼저, 우리 팀은 이름이 다 적혔으면 '김태현, 남상흔',
    이름 없이 '아이티(6)'만 적힌 날이 있으면 '아이티'."""
    outs, ours, unnamed = [], [], False
    for t in titles:
        for n in OUTSIDE_CREW:
            if n in t and n not in outs:
                outs.append(n)
        for a, n in CREW_ALIAS.items():
            if a in t and n not in outs:
                outs.append(n)
        names = [OUR_CREW[s] for s in OUR_CREW if s in t]
        if '아이티' in t:
            if not names:
                unnamed = True
            for n in names:
                if n not in ours:
                    ours.append(n)
    if unnamed and ours:
        ours = ['아이티']
    elif unnamed:
        ours = ['아이티']
    return ', '.join(outs + ours)


def place_words(title: str) -> set:
    """일정 제목에서 장소로 쓸 만한 낱말(제품·작업·사람 이름 뺌)."""
    out = set()
    for w in re.findall(r'[가-힣]+|[A-Za-z]+', title or ''):
        if w.upper() in _INITIALS or w in _PRODV:
            continue
        # 지명은 통째로 — '수정구'의 '수정'이 작업 낱말로 지워졌음(12-01). '~시'는 '작업시'처럼 흔해서 뺌
        if len(w) >= 3 and w[-1] in '구군동읍면' and w[:-1] in _PRODV and w[:-1] not in _GENERIC:
            out.add(w)
            out.add(w[:-1])
            continue
        for v in _PRODV:
            if len(v) >= 2:
                w = w.replace(v, ' ')
        for x in w.split():
            if len(x) < 2 or x in _GENERIC or x in OUR_CREW or any(x in n for n in OUTSIDE_CREW):
                continue
            out.add(x)
            if len(x) >= 3 and x[-1] in '구시동도군읍면':
                out.add(x[:-1])
    return out


_DATEISH = re.compile(r'\d{1,2}/\d{1,2}$')


def _batchim(word: str) -> int:
    """마지막 소리의 받침 — 0 없음, 8 ㄹ, 그 밖은 있음. 날짜(10/27)는 '일'로 읽는다."""
    w = (word or '').strip()
    if not w:
        return 0
    if _DATEISH.search(w):
        return 8
    ch = w[-1]
    if '가' <= ch <= '힣':
        return (ord(ch) - 0xAC00) % 28
    if ch.isdigit():
        return {'0': 21, '1': 8, '3': 16, '6': 1, '7': 8, '8': 8}.get(ch, 0)
    return 0


def _ieyo(word: str) -> str:
    """'23평이에요'·'6대예요'."""
    return '이에요' if _batchim(word) else '예요'


def _ro(word: str) -> str:
    """'10/27로'·'김경국으로'·'아이티로'."""
    b = _batchim(word)
    return '으로' if b and b != 8 else '로'


def md(s: str) -> str:
    return f'{int(s[5:7])}/{int(s[8:10])}' if s and _ISO.match(s[:10]) else ''


def span_text(a: str, b: str) -> str:
    if not a:
        return ''
    return md(a) if (not b or a == b) else f'{md(a)}~{md(b)}'


def _fp(*parts) -> str:
    return hashlib.sha1(json.dumps(parts, ensure_ascii=False, sort_keys=True, default=str).encode()).hexdigest()[:16]


# ── 공사 목록 ───────────────────────────────────────────────────────
def _s(v) -> str:
    return '' if v is None else str(v).strip()


def _code_num(code: str) -> int:
    m = re.match(r'[A-Z](\d+)', code or '')
    return int(m.group(1)) if m else 0


def window_projects(records: List[dict], today: date, back: Optional[int] = None) -> List[dict]:
    """맞춰 볼 공사 — 공사 시작이 창 안인 공사 + 그 무렵 등록됐는데 날짜가 빈 공사. 취소는 뺀다.
    back = 창 앞쪽 날 수(기본 WINDOW_BACK, 점검으로 이을 때는 더 넓게)."""
    a = (today - timedelta(days=WINDOW_BACK if back is None else back)).isoformat()
    b = (today + timedelta(days=WINDOW_AHEAD)).isoformat()
    dated, nodate = [], []
    for r in records:
        code = _s(r.get('프로젝트 코드'))
        if not code or is_cancelled(r):     # '공사 취소' 표시만(11-30 점검 — '카드 취소 후 재결제' 메모로 통째 빠졌음)
            continue
        st = _s(r.get('공사 시작'))[:10]
        if _ISO.match(st):
            en = _s(r.get('공사 종료'))[:10]
            if not _ISO.match(en) or en < st:
                en = st
            if a <= st <= b:
                dated.append((r, st, en))
        else:
            nodate.append(r)
    low = min((_code_num(_s(r.get('프로젝트 코드'))) for r, _, _ in dated), default=0)
    out = [_proj(r, st, en) for r, st, en in dated]
    out += [_proj(r, '', '') for r in nodate if low and _code_num(_s(r.get('프로젝트 코드'))) >= low]
    return out


def _proj(r: dict, st: str, en: str) -> dict:
    code = _s(r.get('프로젝트 코드'))
    addr = _s(r.get('현장 주소'))
    what = _s(r.get('공사 내용'))
    crew = _s(r.get('시공자'))
    return {'code': code, 'ini': code.split('-')[-1] if '-' in code else '', 'start': st, 'end': en, 'nodate': not st,
            'addr': addr, 'what': what if what != '-' else '', 'crew': crew, 'crew_set': crew_set(crew),
            'client': _s(r.get('거래처명')), 'biz': _s(r.get('사업자명')), 'amount': _num(r.get('총액 1')),
            'folder': _folder_id(_s(r.get('견적서 및 계약서 폴더 경로'))), 'version': _s(r.get('_version')) or '0',
            'rooms': rooms(addr), 'pf': feats(what),
            'sheet': {'공사 시작': st, '공사 종료': en if st else '', '시공자': crew, '공사 내용': what}}


def _num(v) -> Optional[int]:
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        if v != v or v in (float('inf'), float('-inf')):     # 빈 칸이 NaN 으로 오는 옛 공사(11-30 1~8월 채우기에서 멈춤)
            return None
        return int(round(v))
    d = re.sub(r'[^\d\-]', '', str(v))
    return int(d) if d and d != '-' else None


def _folder_id(v: str) -> str:
    m = re.search(r'([A-Za-z0-9_-]{20,})', v or '')
    return m.group(1) if m else ''


# ── 견적 검수 ───────────────────────────────────────────────────────
_FLAG_FILE = re.compile(r'공사확정|최종')
_PHOTO_DIR = re.compile(r'사진|photo|현장|완료|before|after', re.I)


def _list_xlsx(svc, fid: str, flags: Optional[List[dict]] = None) -> List[dict]:
    """폴더(한 단계 아래까지)의 엑셀. flags 를 주면 '공사확정·최종'이 붙은 다른 파일(PDF 등)도 거기에 모은다(12-01)."""
    out = []

    def walk(f, depth):
        page = None
        while True:
            r = svc.files().list(q="'%s' in parents and trashed=false" % f, supportsAllDrives=True,
                                 includeItemsFromAllDrives=True, pageSize=200, pageToken=page,
                                 fields='nextPageToken, files(id,name,mimeType,modifiedTime)').execute(num_retries=3)
            for x in r.get('files', []):
                if x['mimeType'].endswith('folder'):
                    if depth < 1 and not _PHOTO_DIR.search(x['name']):
                        walk(x['id'], depth + 1)
                elif x['name'].lower().endswith(('.xlsx', '.xlsm')) and not x['name'].startswith('~$'):
                    out.append(x)
                elif flags is not None and _FLAG_FILE.search(x['name']):
                    flags.append(x)
            page = r.get('nextPageToken')
            if not page:
                break
    walk(fid, 0)
    return out


_FLAG_STRIP = re.compile(r'[\s_\-]*[\(\[]?\s*(?:공사\s*확정|최종본?)\s*[\)\]]?')


def flag_base(name: str) -> str:
    """'… 26.07.31 (공사확정).pdf' → '… 26.07.31' — 확정 표시를 PDF 에만 붙인 경우 같은 이름의 엑셀을 찾으려고(12-01 G4083-YG)."""
    n = re.sub(r'\.[A-Za-z0-9]{2,5}$', '', name or '')
    n = _FLAG_STRIP.sub('', n)
    return re.sub(r'\s+', ' ', n).strip().lower()


def mark_flagged(xs: List[dict], flags: List[dict]) -> None:
    """엑셀마다 x['flag'] — 이름에 '공사확정·최종'이 있거나, 그 표시가 붙은 다른 파일(PDF)과 이름이 같으면 확정 견적."""
    bases = {flag_base(f['name']) for f in flags} | {flag_base(x['name']) for x in xs if _FLAG_FILE.search(x['name'])}
    bases.discard('')
    for x in xs:
        x['flag'] = bool(_FLAG_FILE.search(x['name']) or flag_base(x['name']) in bases)


COST_MIN_COL = 44          # AS — 견적 표 오른쪽(원가 칸은 비고 칸 뒤에 있다)
_COST_HEAD = (('제품대', re.compile(r'제품')), ('자재비', re.compile(r'자재')), ('도급비', re.compile(r'도급')))


def _cost_total(vals: List[float]) -> float:
    """원가 칸 숫자들 → 합계. 맨 끝이 앞 숫자들의 합계 줄이면 그 값(JK 양식의 'VAT 별도' 줄), 아니면 다 더함."""
    if not vals:
        return 0.0
    if len(vals) > 1 and abs(vals[-1] - sum(vals[:-1])) <= max(0.01 * abs(vals[-1]), 0.5):
        return vals[-1]
    return sum(vals)


def _cost_won(v: float, manwon: Optional[bool] = None) -> int:
    """원가 칸 값 → 원. 머리 칸에 '만원'이 있으면 만원 단위(86.57 = 865,700원). 단위가 없으면 1,000 미만은 만원,
    그 이상은 원으로 적은 것으로 본다(원으로 적은 자재비 95,000원을 9억 5천만 원으로 읽던 것, 11-30 점검)."""
    if manwon is None:
        manwon = abs(v) < 1000
    return int(round(v * 10000)) if manwon else int(round(v))


def quote_cost(head_cells: list) -> Dict[str, int]:
    """머리 줄 → 원가 칸 위치 {제품대: 열, 자재비: 열, 도급비: 열}. 이름표 있는 칸만(11-30 부장님 '견적서 우측에 단가').
    '매입/도급 단가'처럼 단가 칸은 합계가 아니라 빼고, '총합'은 원가가 아니라 뺀다."""
    cols: Dict[str, int] = {}
    for i, c in enumerate(head_cells):
        if i < COST_MIN_COL or c is None:
            continue
        t = re.sub(r'\s+', '', str(c))
        if not t or '단가' in t or '총합' in t:
            continue
        for key, pat in _COST_HEAD:
            if key not in cols and pat.search(t):
                cols[key] = i
                break
    return cols


def quotes_in(wb) -> List[dict]:
    """견적서 모양 시트마다 {sheet, title, total, items, cost}. 열 위치는 머리 줄(품명·수량)에서 찾는다.
    cost = 오른쪽 원가 칸 합계(원) — 이름표(제품대·자재비·도급비 합계)가 있는 견적만, 없으면 빈 dict."""
    res = []
    for ws in wb.worksheets:
        title = total = None
        items, cols = [], None
        ccols: Dict[str, int] = {}
        cunit: Dict[str, Optional[bool]] = {}
        cvals: Dict[str, List[float]] = {}
        try:
            rows = list(ws.iter_rows(min_row=1, max_row=140, max_col=60, values_only=True))
        except Exception as e:
            logger.warning(f'[확인할 공사] 견적 시트 읽기 실패({ws.title}): {type(e).__name__}: {e}')
            continue
        for r in rows:
            cells = list(r)
            texts = [str(c).strip() if c is not None else '' for c in cells]
            nz = [(i, t) for i, t in enumerate(texts) if t]
            if not nz:
                continue
            joined = ' '.join(t for _, t in nz)
            if title is None and re.search(r'견\s*적\s*명', joined):
                # '견적'·'명'이 다른 칸에 나뉘면 합친 줄엔 맞는데 칸 하나하나엔 없어 StopIteration 으로 밤 작업이
                # 통째로 멈췄음(11-29) — 못 찾으면 나뉜 칸의 끝 칸 다음부터
                k = next((j for j, (i, t) in enumerate(nz) if re.search(r'견\s*적\s*명', t)), None)
                if k is None:
                    k = next((j for j, (i, t) in enumerate(nz) if re.search(r'명\s*$', t)), 0)
                after = [t for _, t in nz[k + 1:] if t not in (':', '：')]
                if after:
                    title = after[0]
                continue
            if cols is None and re.search(r'품\s*명', joined) and re.search(r'수\s*량', joined):
                cols = {}
                for i, t in nz:
                    for key, pat in (('name', r'품\s*명'), ('spec', r'규\s*격'), ('qty', r'수\s*량'), ('unit', r'단\s*위')):
                        if key not in cols and re.search(pat, t):
                            cols[key] = i
                if not ccols:
                    ccols = quote_cost(cells)
                    cunit = {k: (True if '만원' in str(cells[i]) else None) for k, i in ccols.items()}
                continue
            if ccols and cols is not None:          # 원가 칸은 합계 줄 뒤(맨 아래 'VAT 별도' 줄)까지 모은다
                for key, i in ccols.items():
                    v = cells[i] if i < len(cells) else None
                    if isinstance(v, (int, float)) and not isinstance(v, bool) and v == v:
                        cvals.setdefault(key, []).append(float(v))
            if re.search(r'합\s*계|TOTAL', joined, re.I):
                nums = [_num(c) for c in cells if isinstance(c, (int, float)) and c > 1000]
                if nums and total is None:
                    total = nums[0]
                if cols is not None and items:
                    cols = {}
                continue
            if cols and 'name' in cols:
                if not re.match(r'^\d{1,3}$', nz[0][1]):
                    continue
                name = texts[cols['name']] if cols['name'] < len(texts) else ''
                if not name:
                    continue
                spec = texts[cols['spec']] if 'spec' in cols and cols['spec'] < len(texts) else ''
                qty = _num(cells[cols['qty']]) if 'qty' in cols and cols['qty'] < len(cells) else None
                unit = texts[cols['unit']] if 'unit' in cols and cols['unit'] < len(texts) else ''
                items.append({'name': name, 'spec': spec, 'qty': qty, 'unit': unit})
        if title or (items and total):
            if title and re.search(r'000|○○', title) and len({i['name'] for i in items}) <= 1:
                continue                                    # 빈 양식(갑지 자동 등)
            cost = {}
            for k, v in cvals.items():
                if v:
                    tot = _cost_total(v)
                    unit = cunit.get(k)
                    if unit is None:                   # 단위가 없으면 줄 값들로 판단(한 줄이라도 1,000 넘으면 원)
                        unit = max(abs(x) for x in v) < 1000
                    cost[k] = _cost_won(tot, unit)
            res.append({'sheet': ws.title, 'title': title or '', 'total': total, 'items': items[:25],
                        'cost': {k: v for k, v in cost.items() if v}})
    return res


def quote_feats(q: dict) -> dict:
    f = feats(q.get('title') or '')
    if f['units'] is None:
        n = [i['qty'] for i in q.get('items') or [] if i.get('qty')
             and re.search(r'냉난방|냉방|실내기|에어컨|천장|스탠드|벽걸이|덕트', i.get('name') or '')]
        f['units'] = sum(n) if n else None
    if not f['brand']:
        f['brand'] = {k for k, p in BRANDS.items()
                      if any(re.search(p, (i.get('name') or '') + ' ' + (i.get('spec') or ''), re.I) for i in q.get('items') or [])}
    return f


def py_close(a, b) -> bool:
    """평형이 같은가 — 1평 차이는 같은 기계로 본다(30평·31평처럼 제조사마다 표기만 조금 다름, 11-30 부장님)."""
    return any(abs(int(x) - int(y)) <= 1 for x in a for y in b)


def compare_est(pf: dict, qf: dict) -> List[str]:
    diffs = []
    if pf['brand'] and qf['brand'] and not (pf['brand'] & qf['brand']):
        diffs.append('브랜드')
    if pf['py'] and qf['py'] and not py_close(pf['py'], qf['py']):
        diffs.append('평형')
    if pf['units'] and qf['units'] and pf['units'] != qf['units']:
        diffs.append('대수')
    return diffs


def pick_quote(cands: List[Tuple[dict, dict]], amount: Optional[int]) -> Tuple[Optional[Tuple[dict, dict]], str]:
    """확정 견적 고르기 — ① '공사확정·최종'이 붙은 견적(PDF 에만 붙었으면 같은 이름의 엑셀) ② 없으면 합계가 총액과 같은 것(±1,000원).
    12-01 G4083-YG: 확정은 삼성 견적인데 시트 총액이 LG 견적 합계와 같아 LG 견적으로 '공사 내용을 고칠까요?'를 물었음."""
    def same(c):
        return bool(amount and c[1].get('total') and abs(c[1]['total'] - amount) <= 1000)
    flagged = [c for c in cands if c[0].get('flag') or _FLAG_FILE.search(c[0].get('name') or '')]
    if flagged:
        hit = [c for c in flagged if same(c)]
        if hit:
            return hit[0], 'flag'
        real = [c for c in flagged if _real_quote(c[1])]
        if len(real) == 1:                       # 확정 파일에 실제 견적이 한 장뿐 — 그 견적
            return real[0], 'flag'
    exact = [c for c in cands if same(c)]
    if exact:
        return exact[0], 'amount'
    if flagged:
        # 확정 파일에 견적이 여러 장(층별·안별)이거나 빈 양식뿐 — 어느 것인지 몰라 금액은 묻지 않음(예전 동작)
        return flagged[0], 'flag_loose'
    return None, ''


_TEMPLATE_TITLE = re.compile(r'0{3}|0{2}\s*평형|\b0\s*대')


def _real_quote(q: dict) -> bool:
    """실제 견적 한 장 — 합계가 있고(10만 원 이상), 제목이 빈 양식('000 냉난방기 … 00평형 0대')이 아님."""
    t = q.get('total')
    return bool(t and t >= 100_000 and not _TEMPLATE_TITLE.search(q.get('title') or ''))


COMPANY_ADDR = re.compile(r'걸포로\s*134-84')     # 회사 주소로 등록한 공사 = 중고 판매(11-29 부장님) — 견적·설치 일정이 없다
MAX_SEARCH = 6
_XLSX_MIME = ("mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or "
              "mimeType='application/vnd.ms-excel.sheet.macroEnabled.12'")
_drive_id = {'v': None}


def addr_key(addr: str) -> Optional[Tuple[str, str]]:
    """현장 주소 → (도로명, 번지). '강남구 도산대로67길 7 파크빌딩' → ('도산대로67길', '7')."""
    m = re.search(r'([가-힣]+(?:\d+(?:번)?[가-힣]*)?(?:로|길))\s*(\d+(?:-\d+)?)', addr or '')
    return (m.group(1), m.group(2)) if m else None


def addr_match(name: str, key: Tuple[str, str]) -> bool:
    """파일 이름에 같은 도로명·번지가 있나 — 띄어쓰기는 무시('도산대로 67길 7'), '7'이 '72'에 걸리지 않게."""
    return bool(re.search(re.escape(key[0] + key[1]) + r'(?![\d-])', re.sub(r'\s+', '', name or '')))


def _shared_drive(svc, folder: str) -> str:
    """공사 폴더가 있는 공유 드라이브 — 한 번 알아 두고 폴더 없는 공사 찾기에도 쓴다."""
    if not _drive_id['v'] and folder:
        try:
            _drive_id['v'] = svc.files().get(fileId=folder, supportsAllDrives=True, fields='driveId').execute().get('driveId')
        except Exception as e:
            logger.warning(f'[확인할 공사] 공유 드라이브 알아내기 실패: {type(e).__name__}: {str(e)[:120]}')
    return _drive_id['v'] or ''


def _search_xlsx(svc, drive: str, key: Tuple[str, str], skip: set) -> List[dict]:
    """공유 드라이브 전체(글로벌·플렌트 견적서 모음)에서 같은 주소가 들어간 엑셀 — 최근 것부터."""
    token = re.match(r'[가-힣]+', key[0])
    if not drive or not token:
        return []
    q = "name contains '%s' and trashed=false and (%s)" % (token.group(0).replace("'", ''), _XLSX_MIME)
    r = svc.files().list(q=q, corpora='drive', driveId=drive, includeItemsFromAllDrives=True, supportsAllDrives=True,
                         pageSize=100, fields='files(id,name,modifiedTime)').execute(num_retries=3)
    hits = [x for x in r.get('files', []) if x['id'] not in skip and addr_match(x['name'], key) and not x['name'].startswith('~$')]
    return sorted(hits, key=lambda x: x['modifiedTime'], reverse=True)[:MAX_SEARCH]


def _quotes(svc, code: str, xs: List[dict]) -> Tuple[List[Tuple[dict, dict]], List[str]]:
    """엑셀들 → (견적 후보, 내려받지 못한 파일). 깨진 파일·양식은 그 파일만 건너뜀(밤 작업 전체가 멈추지 않게)."""
    import openpyxl
    cands, failed = [], []
    for x in xs:
        try:
            data = svc.files().get_media(fileId=x['id'], supportsAllDrives=True).execute(num_retries=3)
        except Exception as e:
            failed.append(x['name'])
            logger.warning(f"[확인할 공사] 견적 엑셀 내려받기 실패 {code} {x['name']}: {type(e).__name__}: {str(e)[:120]}")
            continue
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=False)
            qs = quotes_in(wb)
        except Exception as e:
            logger.warning(f"[확인할 공사] 견적 엑셀 읽기 실패 {code} {x['name']}: {type(e).__name__}: {str(e)[:120]}")
            continue
        for q in qs:
            cands.append(({'id': x['id'], 'name': x['name'], 'flag': bool(x.get('flag'))}, q))
    return cands, failed


def check_estimate(p: dict, svc) -> dict:
    """공사 하나의 견적 검수. {status: ok|noamt|nofile|skip, ...}.
    ① 시트에 연결된 폴더의 엑셀 ② 거기서 총액이 맞는 견적이 없으면 같은 공유 드라이브에서 같은 주소가 든 엑셀
    (글로벌·플렌트 견적서 모음 어디에 있든, 11-29 부장님 — 공사 폴더엔 계약서·사진만 있고 견적은 담당자 모음에 있는 경우)
    ③ 그래도 없으면 폴더 안 '최종·공사확정' 파일. 주소로 찾은 파일은 총액이 맞을 때만 쓴다(같은 건물 다른 호실 막기).
    파일 목록(id·수정 시각)이 그대로면 지난 결과를 쓴다. 읽기·찾기·내려받기에 실패하면 skip(지난 결과로 대신, 다음 밤 다시)."""
    if COMPANY_ADDR.search(p.get('addr') or ''):
        return {'status': 'skip', 'why': 'company'}
    xs, flags = [], []
    if p['folder']:
        try:
            xs = _list_xlsx(svc, p['folder'], flags)
        except Exception as e:      # 지난 결과로 대신(run) — 예전엔 INFO 로만 남고 견적 항목이 사라졌음(11-29)
            logger.warning(f"[확인할 공사] 폴더 읽기 실패 {p['code']}: {type(e).__name__}: {str(e)[:120]}")
            return {'status': 'skip', 'why': 'list'}
    mark_flagged(xs, flags)
    xs = sorted(xs, key=lambda x: (1 if x['flag'] else 0, x['modifiedTime']), reverse=True)[:MAX_XLSX]
    key = addr_key(p.get('addr') or '')
    found = []
    if key:
        try:
            found = _search_xlsx(svc, _shared_drive(svc, p['folder']), key, {x['id'] for x in xs})
        except Exception as e:      # 찾기 실패도 판정을 굳히지 않는다
            logger.warning(f"[확인할 공사] 주소로 견적 찾기 실패 {p['code']}: {type(e).__name__}: {str(e)[:120]}")
            return {'status': 'skip', 'why': 'search'}
    # 'cost1' — 견적 오른쪽 원가 칸을 읽게 된 판(11-30). 판이 바뀌면 지난 결과를 쓰지 않고 한 번 다시 읽는다
    #   'flag2' — 확정 견적을 먼저 보게 된 판(12-01), 확정 표시가 붙은 PDF 가 생기거나 바뀌어도 다시 읽음
    fp = _fp([(x['id'], x['modifiedTime']) for x in xs], [(x['id'], x['modifiedTime']) for x in found], p['amount'], 'cost1',
             'flag2', sorted((f['id'], f.get('modifiedTime', '')) for f in flags))
    with _conn() as conn:
        row = conn.execute('SELECT fp, result FROM project_check_est WHERE code=?', (p['code'],)).fetchone()
    if row and row[0] == fp:
        try:
            return json.loads(row[1])
        except ValueError:
            pass
    cands, failed = _quotes(svc, p['code'], xs)
    picked, how = pick_quote(cands, p['amount'])
    if how not in ('amount', 'flag') and found:          # 폴더에 확정 견적이 있으면 밖에서 찾지 않음
        more, failed2 = _quotes(svc, p['code'], found)
        failed += failed2
        hit, how2 = pick_quote(more, p['amount'])
        if how2 == 'amount':
            picked, how = hit, 'search'
        cands += more
    if failed and how not in ('amount', 'search'):
        # 내려받지 못한 파일이 있으면 판정('견적 엑셀이 없어요' 등)을 저장하지 않는다 — 저장하면 폴더가 바뀔 때까지
        # 틀린 질문이 굳었음(11-29). 지난 결과로 대신하고 다음 밤에 다시 읽음
        return {'status': 'skip', 'why': 'download', 'failed': len(failed)}
    if picked:
        f, q = picked
        qf = quote_feats(q)
        res = {'status': 'ok', 'how': how, 'file': f['name'], 'title': q.get('title') or '', 'total': q.get('total'),
               'qf': {'brand': sorted(qf['brand']), 'py': sorted(qf['py']), 'units': qf['units']},
               'cost': q.get('cost') or {}}
    elif cands:
        res = {'status': 'noamt', 'n': len(xs) + len(found)}
    elif not p['folder']:
        res = {'status': 'nofile', 'why': 'no_folder'}
    else:
        res = {'status': 'nofile', 'why': 'no_quote' if xs else 'no_xlsx', 'n': len(xs)}
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO project_check_est (code, fp, result, at) VALUES (?, ?, ?, ?)',
                     (p['code'], fp, json.dumps(res, ensure_ascii=False), _now()))
    return res


def est_costs() -> Dict[str, dict]:
    """확정 견적의 오른쪽 원가 칸 {공사 코드: {cost: {제품대·자재비·도급비: 원}, file, total}} — 매입 확인(11-30)이 씀.
    원가 칸에 이름표가 있는 견적만 들어 있다. 밤 점검이 아직 그 공사를 못 읽었으면 없음."""
    out: Dict[str, dict] = {}
    with _conn() as conn:
        rows = conn.execute('SELECT code, result FROM project_check_est').fetchall()
    for code, raw in rows:
        try:
            r = json.loads(raw or '{}')
        except ValueError:
            continue
        if r.get('status') == 'ok' and r.get('cost'):
            out[code] = {'cost': r['cost'], 'file': r.get('file') or '', 'total': r.get('total')}
    return out


# ── 캘린더 대조 ─────────────────────────────────────────────────────
def gap(p: dict, e: dict) -> Optional[int]:
    """일정이 공사 기간과 며칠 떨어졌나(겹치면 0, 앞이면 음수). 날짜 빈 공사는 None."""
    if p['nodate']:
        return None
    if e['start'] <= p['end'] and e['end'] >= p['start']:
        return 0
    if e['end'] < p['start']:
        return -(date.fromisoformat(p['start']) - date.fromisoformat(e['end'])).days
    return (date.fromisoformat(e['start']) - date.fromisoformat(p['end'])).days


class Matcher:
    """공사 목록 하나에 대한 장소 낱말 사전(지역 이름·여러 공사에 걸리는 거래처 낱말)과 점수 계산."""

    def __init__(self, projects: List[dict]):
        self.projects = projects
        self.region = set()
        for p in projects:
            p['ptext'] = ' '.join([p['addr'], p['client'], p['biz'], p.get('est_file', ''), p['what']]).replace(' ', '')
            # 주소 낱말(지역 비교용) — '강서구 양천로73길'의 '양천로'가 '양천구'로, '강서구'가 '서구'로 맞던 것(12-01)
            rt, roads = set(), set()
            for w in p['addr'].split()[:4]:
                w = re.sub(r'[\d\-]+.*$', '', w)
                if len(w) >= 2 and re.search(r'[로길]$', w):
                    roads.add(w)                          # 도로 이름('양천로') — 지역 낱말과 맞지도 엇갈리지도 않음
                elif len(w) >= 2:
                    rt.add(w)
                    if len(w) >= 3 and w[-1] in '시구군동읍면도':
                        rt.add(w[:-1])
            p['rtoks'] = rt
            p['roads'] = roads
            for w in p['addr'].split()[:3]:
                w = re.sub(r'[\d\-]+.*$', '', w)
                if len(w) >= 2 and not re.search(r'[로길]$', w):
                    self.region.add(w)
                    if len(w) >= 3 and w[-1] in '시구군동읍면도':
                        self.region.add(w[:-1])
        self._nh: Dict[str, int] = {}

    def nhit(self, w: str) -> int:
        if w not in self._nh:
            self._nh[w] = sum(1 for p in self.projects if self.has(w, p))
        return self._nh[w]

    @staticmethod
    def _has(w: str, ptext: str) -> bool:
        return w in ptext or (w in LANDMARK and LANDMARK[w] in ptext)

    @staticmethod
    def _rhit(w: str, p: dict) -> bool:
        # 주소 낱말과 같거나, 그 낱말의 앞부분('일산' → '일산서구')
        return any(t == w or (t.startswith(w) and t[-1] in '구시군') for t in p.get('rtoks', ()))

    def has(self, w: str, p: dict) -> bool:
        """공사에 이 낱말이 있나 — 지역 이름은 주소 낱말 단위로(글자 포함이면 '양천로'→'양천', '강서구'→'서구'), 나머지는 글자 포함."""
        if w in LANDMARK:
            lm = LANDMARK[w]
            return self._rhit(lm, p) or self._rhit(lm.rstrip('구시군'), p) or self._rhit(w, p)
        if w in self.region:
            return self._rhit(w, p)
        return w in p['ptext']

    @staticmethod
    def road_like(w: str, p: dict) -> bool:
        """지역 낱말이 이 공사 주소의 도로 이름 앞부분('양천구' ↔ '강서구 양천로') — 근처라 그렇게 적기도 해서 엇갈림으로 보지 않음."""
        stem = w[:-1] if len(w) >= 3 and w[-1] in '시구군동' else w
        return any(r.startswith(stem) for r in p.get('roads', ()))

    def score(self, e: dict, p: dict) -> dict:
        g = gap(p, e)
        s, why = 0, []
        hit = {w for w in e['words'] if self.has(w, p)}
        # 한 공사에만 있는 낱말(건물·현장 이름). 랜드마크(잠실·판교 등)는 지역이지 현장 이름이 아님(12-01 점검)
        spec = {w for w in hit if w not in self.region and w not in LANDMARK and self.nhit(w) <= 1}
        reg = hit - spec
        shared = {w for w in reg if w not in self.region}
        ereg = {w for w in e['words'] if (w in self.region or w in LANDMARK) and not self.road_like(w, p)}
        conflict = bool(shared and not spec and ereg and not (ereg & hit))   # 같은 거래처의 다른 지역 현장
        if spec:
            s += 5
            why.append('현장')
        elif shared:
            s += 3
            why.append('거래처')
            if conflict:
                s -= 5                                       # 같은 거래처라도 일정의 지역이 이 공사 주소에 없음 — 그 거래처의 다른 현장
                #   (11-30 G4340-YG: '해빛 강남 1층 2층'이 해빛디자인의 성북 공사로 짝지어져 자동 일정을 못 만들었음)
        elif reg:
            s += 2
            why.append('지역')
        elif ereg:
            s -= 3                                           # 일정의 지역 이름이 그 공사 주소에 없음
        named = (e['crew'] - {'아이티'}) & (p['crew_set'] - {'아이티'})
        away = bool(ereg and not (ereg & hit))
        # 같은 시공팀은 다른 지역이 아니고, 날짜가 가깝거나(±3일) 제목의 장소 낱말이 이 공사와 맞을 때만 '확실' 근거
        #   (12-01 점검 — 시흥 공사에 '남진열 수원 …', 의정부 공사에 열흘 뒤 '노성현 민락동 …'이 묶였음). 점수는 그대로 더함
        #   같은 날·같은 시공팀·제목의 담당 이니셜이 이 공사 — 지역을 다르게 적었어도 그 공사(12-01 '종로(주교동)' ↔ 중구 주소)
        crew_near = bool(named and ((not away and (g is None or abs(g) <= 3 or hit or not e['words']))
                                    or (g == 0 and e['explicit'] and p['ini'] == e['explicit'])))
        if named:
            s += 3
            if crew_near:
                why.append('시공팀')
        elif '아이티' in e['crew'] and '아이티' in p['crew_set']:
            s += 1
        pf, ef = p['pf'], e['f']
        if ef['brand'] and pf['brand']:
            s += 1 if ef['brand'] & pf['brand'] else -2
        pym = bool(ef['py'] and pf['py'] and py_close(ef['py'], pf['py']))
        if pym:
            s += 2
        if ef['units'] and pf['units'] and ef['units'] == pf['units']:
            s += 1
        if ef.get('kind') and pf.get('kind'):
            s += 1 if ef['kind'] & pf['kind'] else -2          # 천장형·벽걸이·스탠드
        if e['rooms'] and p['rooms']:
            if e['rooms'] & p['rooms']:
                s += 6
                spec = spec | {'호실'}
            else:
                s -= 8
        if g is not None:
            if abs(g) > 14:
                s -= 3
            if g == 0:
                s += 3
            elif abs(g) <= 2:
                s += 2
            elif abs(g) <= 7:
                s += 1
        if e['owner'] == p['ini']:
            s += 1
        if g == 0 and p['start'] != p['end'] and (e['start'] == p['start'] or e['end'] == p['end']):
            s += 1                                           # 여러 날 공사의 첫날·마지막 날과 같음(선배관·마무리, 12-01 성실한 3건)
        brm = bool(ef['brand'] and pf['brand'] and ef['brand'] & pf['brand'])
        # 다른 지역이 적힌 일정은 현장 이름 하나만으로는 확실하지 않음(날짜가 가깝거나 호실이 맞을 때만)
        spec_ok = bool(spec and (not away or '호실' in spec or (g is not None and abs(g) <= 3)))
        # 제품만 같고 제목의 장소 낱말이 하나도 안 맞는 먼 날짜 일정은 확실하지 않음(12-01 점검)
        far_nohit = bool(e['words'] and not hit and (g is None or abs(g) > 3))
        strong = bool(spec_ok or crew_near or (pym and brm and not away and not far_nohit) or (reg and g is not None and abs(g) <= 1)
                      or (shared and not conflict and g is not None and abs(g) <= 2))
        if g is None:
            strong = bool(spec)
        if e['rooms'] and p['rooms'] and e['rooms'] & p['rooms']:
            why.append('호실')
        # 근거가 엇갈림 — 일정 제목의 지역이 이 공사 주소에 없거나, 시공팀이 둘 다 적혔는데 겹치지 않음(아이티 포함, 12-01)
        crewx = bool(e['crew'] and p['crew_set'] and not (e['crew'] & p['crew_set']))
        return {'code': p['code'], 's': s, 'g': g, 'strong': strong, 'place': sorted(spec | shared), 'why': why,
                'away': away, 'crewx': crewx, 'nohit': bool(e['words'] and not hit), 'hit': bool(hit), 'hits': hit}


def explicit_owner(title: str, codes: Iterable[str]) -> str:
    from dashboard.services.gw_schedule import _INITIAL_RE
    m = _INITIAL_RE.match((title or '').strip())
    return m.group(1).upper() if m and m.group(1).upper() in set(codes) else ''


def match_events(projects: List[dict], events: List[dict], links: Dict[str, str]) -> Tuple[Dict[str, list], List[dict]]:
    """일정 → 공사 짝짓기. 반환 (공사 코드 → 일정 목록, 짝 못 찾은 공사 작업 일정 목록).
    links = 직원이 '이 공사 일정이에요'로 이어 준 {일정 id: 공사 코드}."""
    m = Matcher(projects)
    by_code = {p['code']: p for p in projects}
    codes = {p['ini'] for p in projects if p['ini']} | {'JW', 'YG', 'MJ', 'MW', 'YM', 'JK', 'SJ', 'TH', 'SD', 'JSH'}
    out: Dict[str, list] = {}
    loose = []
    for ev in events:
        t = ev.get('title') or ''
        if NONWORK.search(t):
            continue
        kind = 'as' if NONPROJ.search(t) else 'work'
        e = {'id': ev.get('id') or '', 'start': ev['start'], 'end': ev['end'], 'title': t, 'owner': ev.get('owner') or '',
             'explicit': explicit_owner(t, codes), 'f': feats(t), 'crew': crew_set(t), 'words': place_words(t), 'rooms': rooms(t)}
        if e['id'] in links and links[e['id']] in by_code:
            p = by_code[links[e['id']]]
            out.setdefault(p['code'], []).append(dict(e, g=gap(p, e), why=['직원 연결']))
            continue
        link_out = links.get(e['id'], '') if e['id'] in links else ''   # 연결한 공사가 확인 범위 밖(11-29)
        if kind != 'work':
            continue                                         # A/S·서비스는 공사와 짝짓지 않고 묻지도 않는다
        cands = []
        for p in projects:
            if e['explicit'] and p['ini'] != e['explicit']:
                continue
            g = gap(p, e)
            if g is not None and abs(g) > 45:
                continue
            c = m.score(e, p)
            if (c['g'] is None or abs(c['g']) > 14) and not c['place']:
                continue
            cands.append(c)
        cands.sort(key=lambda c: (c['s'], -abs(c['g'] or 0)), reverse=True)
        picked = []
        if cands:
            c0 = cands[0]
            c1 = cands[1]['s'] if len(cands) > 1 else -99
            who = e['explicit'] or e['owner']
            # '그 담당의 그 기간 유일한 공사' 규칙 — 제목에 이니셜이 적혔을 때만(만든 사람 이니셜은 담당이 아님),
            #   근거가 엇갈리면 쓰지 않음(다른 지역·다른 시공팀·장소 낱말이 하나도 안 맞음, 12-01 점검)
            who = e['explicit']
            alone = [c for c in cands if c['g'] == 0 and who and c['code'].endswith('-' + who)]
            mixed = c0.get('away') or (c0.get('crewx') and not c0['place']) or (c0.get('nohit') and not c0['place'])

            def same_site(c):
                # 같은 현장·같은 날 여러 공사(시립대 여러 대·호실 여럿) — 겹치는 낱말이 두 공사 주소에 다 있거나 호실일 때만.
                #   거래처 이름만 같은 건 같은 현장이 아님(12-01 성실한: 같은 거래처의 다른 아파트 두 곳에 같이 묶였음)
                same = (c['g'] == 0 and c0['g'] == 0) or (c['g'] is None and c0['g'] is None and '호실' in c['place'])
                both = set(c['place']) & set(c0['place'])
                a0 = by_code[c0['code']]['addr'].replace(' ', '')
                a1 = by_code[c['code']]['addr'].replace(' ', '')
                return same and bool(both) and ('호실' in both or any(w in a0 and w in a1 for w in both))

            def clean(c):                                     # 근거가 엇갈리지 않고 제목의 장소가 맞음
                return c['strong'] and c['g'] == 0 and c['hit'] and not c['away'] and not c['crewx']
            top = [c for c in cands if c['s'] >= c0['s']]

            def apart(cs):
                # 제목에 적힌 장소가 공사마다 다르거나('관악구 서초'), 같은 건물 주소(번지까지 같음 — 1층·지하)
                hs = [frozenset(c['hits']) for c in cs]
                if len(set(hs)) == len(hs) and all(not (a & b) for i, a in enumerate(hs) for b in hs[i + 1:]):
                    return True
                heads = {' '.join(by_code[c['code']]['addr'].split()[:3]) for c in cs}
                return len(heads) == 1
            # 동점이면 시트 순서로 고르지 않음 — 같은 현장 여러 공사이거나, 제목에 적힌 장소가 각각 맞는 공사들만 함께(12-01 점검,
            #   'MW 이경택 관악구 서초' = 그날 관악·서초 두 현장)
            ok = ((c0['strong'] and c0['s'] >= 6 and c0['s'] - c1 >= 2)
                  or (c0['strong'] and c0['s'] >= 8 and (c0['s'] > c1 or all(same_site(c) for c in top[1:])))
                  or (c0['g'] == 0 and len(alone) == 1 and alone[0]['code'] == c0['code'] and c0['s'] >= 4 and not mixed))
            if not ok and len(top) > 1 and c0['s'] >= 6 and all(clean(c) for c in top) and apart(top):
                picked.extend(top)
            elif ok:
                picked.append(c0)
                for c in cands[1:]:                          # 같은 현장·같은 날 여러 공사(시립대 2대·호실 여럿)
                    if same_site(c) and c['s'] >= c0['s'] - 2:
                        picked.append(c)
        if picked:
            shared = len(picked) > 1
            for c in picked:
                out.setdefault(c['code'], []).append(dict(e, g=c['g'], shared=shared, why=c['why']))
        else:
            # 둘째 판 짐작도 1등이 혼자일 때만(동점이면 짐작하지 않음)
            g0 = cands[0] if (cands and cands[0]['s'] >= 4 and (cands[0]['strong'] or cands[0]['place'])
                              and (len(cands) < 2 or cands[0]['s'] > cands[1]['s'])) else None
            loose.append({'id': e['id'], 'start': e['start'], 'end': e['end'], 'title': t,
                          'owner': e['explicit'] or e['owner'], 'guess': g0['code'] if g0 else '', '_e': e, '_g': g0,
                          'link_out': link_out})
    # 둘째 판: 일정이 하나도 없는 공사는 가장 그럴듯한 짝 없는 일정을 그 공사 일정으로(날짜만 하루이틀 어긋난 경우)
    rest = []
    for x in loose:
        g0 = x.pop('_g')
        e = x.pop('_e')
        if g0 and g0['code'] not in out:
            out[g0['code']] = [dict(e, g=g0['g'], shared=False, why=g0['why'], second=True)]
        else:
            rest.append(x)
    return out, rest


# ── 물을 것 만들기 ──────────────────────────────────────────────────
_SOLID = {'현장', '시공팀', '호실', '직원 연결'}


def _solid(e: dict) -> bool:
    """현장 이름·호실·시공팀·직원 연결로 맞춘 일정 — 날짜가 사흘 넘게 달라도 그 공사 일정으로 믿을 만하다."""
    return bool(_SOLID & set(e.get('why') or []))

def _item(p: dict, kind: str, **kw) -> dict:
    it = {'key': f"{p['code']}|{kind}", 'code': p['code'], 'owner': p['ini'], 'kind': kind,
          'site': _short_addr(p['addr']), 'sub': p['what'][:40], 'version': p['version'], 'sheet': p['sheet'],
          'folder': p['folder']}
    it.update(kw)
    it['fp'] = _fp(kind, p['sheet'], kw.get('action'), kw.get('cmp'))
    return it


def _short_addr(a: str) -> str:
    parts = (a or '').split()
    return ' '.join(parts[:4])[:30]


def _set(fields: dict) -> dict:
    return {'type': 'set', 'fields': fields}


def _days(evs: List[dict]) -> str:
    """일정 날짜 나열 — '9/30·10/1'(같은 날은 한 번, 여러 날 일정은 9/28~9/29)."""
    seen = []
    for e in sorted(evs, key=lambda x: x['start']):
        t = span_text(e['start'], e['end'])
        if t not in seen:
            seen.append(t)
    return '·'.join(seen[:4]) + (f' 외 {len(seen) - 4}개' if len(seen) > 4 else '')


def _sheet_word(p: dict) -> str:
    """'공사일은'(하루)·'공사 기간은'(여러 날)."""
    return '공사일은' if p['start'] == p['end'] else '공사 기간은'


def date_items(p: dict, evs: List[dict], today: date) -> List[dict]:
    titles = [f"{span_text(e['start'], e['end'])}  {e['title']}" for e in evs]
    if p['nodate']:
        if not evs:
            return []                                        # 날짜도 일정도 없으면 아직 정해지지 않은 공사
        a = min(e['start'] for e in evs)
        b = max(e['end'] for e in evs)
        sp = span_text(a, b)
        days = _days(evs)
        why = (f'시트에 공사 날짜가 없는데, 캘린더에 이 공사 일정이 {days}에 있어요.'
               + (f' 첫 일정부터 마지막 일정까지 {sp}{_ro(sp)} 채우자는 거예요.' if a != b else ' 그 날로 채우자는 거예요.'))
        return [_item(p, 'date', q='공사 날짜가 비어 있어요', qs=f'캘린더 {sp}',
                      ask=f'공사 날짜를 {sp}{_ro(sp)} 채울까요?', why=why,
                      cmp=[['시트', '날짜 없음', 0], ['캘린더', ' · '.join(titles)[:240], 1]],
                      action=_set({'공사 시작': a, '공사 종료': b}),
                      pri=f'{sp}{_ro(sp)} 채우기', keep='아직 날짜가 안 정해졌어요',
                      done=f'공사 날짜를 {sp}{_ro(sp)} 채웠어요')]
    if not evs:
        return []
    inside = [e for e in evs if e['g'] == 0]
    a = min(e['start'] for e in evs)
    b = max(e['end'] for e in evs)
    sheet_sp = span_text(p['start'], p['end'])
    if not inside:
        near = min(evs, key=lambda e: abs(e['g']))
        if abs(near['g']) > 2 and not any(_solid(e) for e in evs):
            return []                                        # 근거가 약한 먼 일정으로는 묻지 않는다
        sp = span_text(a, b)
        fields = {}
        if a != p['start']:
            fields['공사 시작'] = a
        if b != p['end']:
            fields['공사 종료'] = b
        if not fields:
            return []
        return [_item(p, 'date', q=f'캘린더는 {sp}{_ieyo(sp)}', qs=f'시트 {sheet_sp}',
                      ask=f'공사한 날이 {sp}인가요?',
                      why=(f"시트 {_sheet_word(p)} {sheet_sp}{_ieyo(sheet_sp)}. 그 안에는 캘린더 일정이 없고, "
                           f"{abs(near['g'])}일 떨어진 {_days(evs)}에만 있어요. 공사 날짜를 옮긴 거면 {sp}{_ro(sp)} 바꿔 주세요."),
                      cmp=[['시트', sheet_sp, 0], ['캘린더', ' · '.join(titles)[:240], 1]],
                      action=_set(fields), pri=f'{sp}{_ro(sp)} 바꾸기', keep='시트 날짜가 맞아요',
                      done=f'공사 날짜를 {sp}{_ro(sp)} 바꿨어요')]
    if len(inside) == len(evs):
        return []
    na, nb = min(a, p['start']), max(b, p['end'])
    fields = {}
    if na != p['start']:
        fields['공사 시작'] = na
    if nb != p['end']:
        fields['공사 종료'] = nb
    if not fields:
        return []
    sp = span_text(na, nb)
    out_titles = [f"{span_text(e['start'], e['end'])}  {e['title']}" for e in evs if e['g'] != 0]
    # 기간 안 일정도 같이 보여 줌 — 기간 밖 줄만 있으면 '하루로 옮긴 것'처럼 보여 '넓힐까요?'가 이상해 보였음(12-01 부장님 R4075)
    in_titles = [f"{span_text(e['start'], e['end'])}  {e['title']}" for e in inside]
    return [_item(p, 'date', q='공사 기간 밖에도 일정이 있어요', qs=f'시트 {sheet_sp} · 캘린더 {span_text(a, b)}',
                  ask=f'공사 기간을 {sp}{_ro(sp)} 넓힐까요?',
                  # 기준(11-30 부장님): 마무리·추가 작업이 늦어지면 공사 종료일을 늘린다. A/S·점검처럼 따로 다녀온 것은 그대로
                  # 왜 이 기간인지 날짜로 — 기간 밖 줄만 보면 하루로 옮긴 것처럼 읽혔음(12-01 부장님 R4075)
                  why=(f"시트 {_sheet_word(p)} {sheet_sp}{_ieyo(sheet_sp)}. 캘린더에는 기간 안 {_days(inside)} 일정 말고도 "
                       f"기간 밖 {_days([e for e in evs if e['g'] != 0])} 일정이 있어서, 모두 담으면 {sp}{_ieyo(sp)}. "
                       '마무리·추가 작업이면 넓히고, A/S·점검처럼 공사가 끝난 뒤 따로 다녀온 거면 그대로 두세요.'),
                  cmp=[['시트', sheet_sp, 0], ['기간 안', ' · '.join(in_titles)[:240], 0], ['기간 밖', ' · '.join(out_titles)[:240], 1]],
                  action=_set(fields), pri=f'{sp}{_ro(sp)} 넓히기', keep='그대로 둘게요',
                  done=f'공사 기간을 {sp}{_ro(sp)} 바꿨어요')]


def crew_items(p: dict, evs: List[dict], auto_ids: Optional[set] = None) -> List[dict]:
    if not evs:
        return []
    # 자동 일정 제목은 만들 때의 시공자 — 시트를 고친 뒤 '옛 시공자로 바꿀까요?'가 나오던 것(12-01 점검)
    auto_ids = auto_ids or set()
    own = [e for e in evs if not e.get('shared') and e.get('id') not in auto_ids
           and (e['g'] == 0 or e['g'] is None or _solid(e))]
    if not own:
        return []
    titles = [e['title'] for e in own]
    cal = crew_text(titles)
    if not cal:
        return []
    cal_set = crew_set(cal)
    sheet = p['crew']
    blank = sheet in BLANK_CREW
    # 이유는 어느 날 일정에 누가 적혀 있는지로 — 매니저가 이 창만 보고 판단하게(12-01 부장님)
    days = _days(own)
    if blank:
        q, qs, ask = '시공자 칸이 비어 있어요', f'캘린더 {cal}', f'시공자를 {cal}{_ro(cal)} 채울까요?'
        new = cal
        why = f'시트 시공자 칸이 비어 있는데, {days} 캘린더 일정 제목에 시공팀이 {cal}{_ro(cal)} 적혀 있어요.'
    elif not (cal_set & p['crew_set']) and p['crew_set'] != {'아이티'}:
        q, qs, ask = '시공팀이 달라요', f'시트 {sheet} · 캘린더 {cal}', f'시공자를 {cal}{_ro(cal)} 바꿀까요?'
        new = cal
        why = f'시트 시공자는 {sheet}인데, {days} 캘린더 일정 제목에는 시공팀이 {cal}{_ro(cal)} 적혀 있어요.'
    else:                                                    # 시트가 '아이티'뿐이면 캘린더 팀을 보탠다
        extra = (cal_set - p['crew_set']) - {'아이티'}
        if not extra:
            return []
        add = [n for n in cal.split(', ') if n in extra]
        new = ', '.join([sheet] + add)
        q, qs = '캘린더에 시공팀이 더 있어요', f'시트 {sheet} · 캘린더 {cal}'
        ask = f'시공자를 {new}{_ro(new)} 바꿀까요?'
        why = f"시트 시공자는 {sheet}뿐인데, {days} 캘린더 일정 제목에 {', '.join(add)}도 적혀 있어요. 함께 공사했다면 같이 적어요."
    if new == sheet:
        return []
    why += ' 시공자 칸은 시공팀 정산에 써요.'
    # 이어진 일정이 하나뿐이면 다른 공정(제품 설치 등)은 다른 시공팀이 맡았을 수도 있음 — 같이 적을 길을 알려 줌
    if len(own) == 1:
        why += ' 캘린더 일정은 이것 하나예요. 다른 공정을 맡은 시공팀이 있으면 ‘다른 시공자로 고치기’에서 같이 적어 주세요.'
    # 일정 제목에서 시공팀으로 읽은 글자 — 화면이 굵게 보여 줌(답 기억 fp 에는 안 들어감)
    names = list(OUTSIDE_CREW) + list(CREW_ALIAS) + list(OUR_CREW.values()) + list(OUR_CREW) + ['아이티']
    hl = [n for n in names if any(n in e['title'] for e in own)]
    return [_item(p, 'crew', q=q, qs=qs, ask=ask, why=why, hl=hl,
                  cmp=[['시트', sheet if not blank else '비어 있음', 0],
                       ['캘린더', ' · '.join(f"{span_text(e['start'], e['end'])}  {e['title']}" for e in own)[:240], 1]],
                  action=_set({'시공자': new}), pri=f'{new}{_ro(new)} {"채우기" if blank else "바꾸기"}',
                  keep='비워 두기' if blank else '시트가 맞아요',
                  done=f'시공자를 {new}{_ro(new)} {"채웠어요" if blank else "바꿨어요"}')]


def cal_items(p: dict, evs: List[dict], today: date) -> List[dict]:
    """공사 시작 뒤 사흘이 지났는데 캘린더에 일정이 없는 공사. 회사 주소로 등록한 중고 판매 건은 설치가 없어 묻지 않는다."""
    if evs or p['nodate'] or COMPANY_ADDR.search(p.get('addr') or '') or p['start'] > (today - timedelta(days=NO_CAL_AFTER_DAYS)).isoformat():
        return []
    sp = span_text(p['start'], p['end'])
    return [_item(p, 'cal', q='캘린더에 일정이 없어요', qs=f'시트 공사 {sp}',
                  ask='이 공사 일정을 캘린더에 넣을까요?', why='일정공유 캘린더에서 이 공사로 볼 일정을 찾지 못했어요.',
                  cmp=[['시트', f"{sp} · {p['what'][:40]}", 0]],
                  action={'type': 'schedule', 'date': p['start']}, pri='일정 화면에서 넣기',
                  keep='일정 없이 끝난 공사예요', done='')]


def est_items(p: dict, est: dict) -> List[dict]:
    st = est.get('status')
    if st in (None, 'ok', 'skip'):
        if st == 'ok' and est.get('how') == 'flag' and est.get('total') and p['amount'] \
                and abs(est['total'] - p['amount']) > 1000:
            return _flag_amount_item(p, est)
        if st == 'ok' and est.get('qf'):
            return _est_diff(p, est)
        return []
    if st == 'noamt':
        amt = f"{p['amount']:,}원" if p['amount'] else '비어 있음'
        return [_item(p, 'est', q='총액과 같은 견적이 없어요', qs=f"폴더 엑셀 {est.get('n', 0)}개 · 시트 총액 {amt}",
                      ask='계약한 견적 파일 이름에 ‘최종’을 붙여 주세요',
                      why='합계가 시트 총액과 같은 견적이 없어요. 이름에 ‘최종’이 붙은 파일을 다음 날부터 확정 견적으로 봐요.',
                      cmp=[['시트 총액', amt, 0], ['폴더', f"견적 엑셀 {est.get('n', 0)}개 · 합계가 총액과 같은 견적 없음", 1]],
                      action={'type': 'folder'}, pri='폴더 열기', keep='확인했어요', done='')]
    if st == 'nofile':
        if est.get('why') == 'no_folder':
            return [_item(p, 'est', q='견적 폴더가 연결되지 않았어요', qs='시트 폴더 경로 칸이 비어 있어요',
                          ask='공사 폴더를 연결해 주세요', why='프로젝트 화면에서 견적서 폴더 경로를 넣으면 견적과 맞춰 볼 수 있어요.',
                          cmp=[['시트', '견적서 및 계약서 폴더 경로 비어 있음', 1]],
                          action={'type': 'project'}, pri='프로젝트 화면에서 열기', keep='폴더 없이 진행한 공사예요', done='')]
        return [_item(p, 'est', q='견적 엑셀이 없어요', qs='공사 폴더에도, 같은 주소로 찾아도 엑셀 견적이 없어요',
                      ask='견적 엑셀을 폴더에 넣어 주세요', why='엑셀 견적이 있어야 공사 내용과 맞춰 볼 수 있어요.',
                      cmp=[['폴더', '엑셀 견적 없음', 1]],
                      action={'type': 'folder'}, pri='폴더 열기', keep='엑셀 견적 없이 진행했어요', done='')]
    return []


def _flag_amount_item(p: dict, est: dict) -> List[dict]:
    """확정 견적('공사확정·최종')의 합계가 시트 총액과 다름 — 금액은 바로 고치지 않고 확인만(금액은 요청 → 경영지원 반영)."""
    qa, sa = f"{est['total']:,}원", f"{p['amount']:,}원"
    title = est.get('title') or ''
    return [_item(p, 'est', q=f'확정 견적은 {qa}이에요', qs=f'시트 총액 {sa}',
                  ask='시트 총액이 맞는지 확인해 주세요',
                  why='‘공사확정’·‘최종’이 붙은 견적의 합계가 시트 총액과 달라요. 추가 공사 등으로 바뀐 금액이면 그대로 두세요.',
                  cmp=[['시트 총액', sa, 0], ['확정 견적', f'{title} · {qa}' if title else qa, 1]],
                  action={'type': 'project'}, pri='프로젝트 화면에서 열기', keep='시트 총액이 맞아요', done='',
                  file=est.get('file') or '')]


def _est_diff(p: dict, est: dict) -> List[dict]:
    qf = {'brand': set(est['qf'].get('brand') or []), 'py': set(est['qf'].get('py') or []), 'units': est['qf'].get('units')}
    diffs = compare_est(p['pf'], qf)
    if not diffs:
        return []
    pf = p['pf']
    q_parts, s_parts = [], []
    if '브랜드' in diffs:
        q_parts.append('·'.join(sorted(qf['brand'])))
        s_parts.append('·'.join(sorted(pf['brand'])))
    if '평형' in diffs:
        q_parts.append('·'.join(f'{x}평' for x in sorted(qf['py'])))
        s_parts.append('·'.join(f'{x}평' for x in sorted(pf['py'])))
    if '대수' in diffs:
        q_parts.append(f"{qf['units']}대")
        s_parts.append(f"{pf['units']}대")
    qtxt = ' '.join(q_parts)
    title = est.get('title') or ''
    suggestion = re.sub(r'^\s*\d\s*안\s*', '', title)
    suggestion = re.sub(r'\s*건\s*(?=\(|$)', ' ', suggestion).strip()
    total = f" · {est['total']:,}원" if est.get('total') else ''
    return [_item(p, 'est', q=f'견적은 {qtxt}{_ieyo(qtxt)}', qs=f"시트 {' '.join(s_parts)}",
                  ask='공사 내용을 견적대로 고칠까요?',
                  why={'amount': '합계가 시트 총액과 같은 견적의 내용이 달라요.',
                       'search': '공사 폴더 밖에서 같은 주소·같은 합계로 찾은 견적의 내용이 달라요.'}.get(
                      est.get('how'), '‘공사확정’·‘최종’이 붙은 견적의 내용이 달라요.'),
                  cmp=[['시트', p['what'] or '비어 있음', 0], ['견적', f'{title}{total}', 1]],
                  action={'type': 'edit', 'field': '공사 내용', 'value': suggestion or p['what']},
                  pri='이렇게 고치기', keep='시트가 맞아요' if p['what'] else '비워 두기', done='공사 내용을 고쳤어요',
                  file=est.get('file') or '')]


def _ga(word: str) -> str:
    """'주소가'·'이름이'."""
    return '이' if _batchim(word) else '가'


def lead_items(records: List[dict], leads: List[dict], dismissed: set, today: Optional[date] = None) -> List[dict]:
    """리드 번호 없이 등록된 최근 공사 중 방문 리드와 근거 두 가지 이상 맞는 것 (11-29 부장님, 사후 점검과 같은 규칙).

    밤 결과가 아니라 화면을 열 때마다 새로 맞춘다 — 등록하자마자 보이고, 연결하면 바로 사라진다."""
    from dashboard.services import lead_link_postcheck as lp
    from dashboard.services.project_state import is_cancelled
    out = []
    for r, l, how in lp.missing_lead_links(records, leads, dismissed, today=today, is_cancelled=is_cancelled):
        p = _proj(r, '', '')
        no = _s(l.get('리드 No'))
        d = lp._lead_date(l)
        when = f'{d.month}/{d.day}' if d else ''
        ev = '·'.join(how)
        plat = _s(l.get('플랫폼'))
        lead_txt = ' · '.join(x for x in (no, f'{when} 방문' if when else '', plat, _s(l.get('고객명'))[:20],
                                          _short_addr(_s(l.get('방문 주소')))) if x)
        p['sheet'] = {'Lead No': ''}
        out.append(_item(p, 'lead', lead=no, q='리드 번호가 비어 있어요', qs=f'{no} · {when} 방문 · {ev} 같음',
                         ask=f'{when} 방문({no})에서 나온 공사인가요?',
                         why=f"{ev}{_ga(how[-1])} 이 방문 리드와 같아요. 연결하면 리드도 ‘공사 확정’이 돼요.",
                         cmp=[['시트', f"리드 번호 비어 있음 · {p['addr'][:40]}", 0], ['리드', lead_txt[:240], 1]],
                         action=_set({'Lead No': no}), pri='이 리드로 연결', keep='다른 현장이에요',
                         done=f'{no} 리드를 연결했어요'))
    return out


# 공사 대조 화면용 리드 목록(12-01 부장님 '공사 대조가 느리다') — 리드 캐시는 1분짜리이고 리드가 고쳐질 때마다 지워져서
#   화면을 열 때마다 리드 5천여 행을 구글에서 새로 읽느라 2초 넘게 걸렸음. 리드 질문의 답은 공사 현황 'Lead No' 에 쓰이므로
#   (공사 목록은 늘 새로 읽음) 리드를 몇 분 묵혀 써도 답한 질문이 다시 나오지 않는다. 5분 안이면 그대로, 그보다 오래됐으면
#   들고 있는 것을 바로 쓰고 뒤에서 한 번만 새로 받는다(30분 넘게 묵었거나 처음이면 기다려서 받음).
_LEAD_TTL, _LEAD_STALE_MAX = 300, 1800
_lead_cache = {'at': 0.0, 'v': None, 'busy': False}
_lead_lock = threading.Lock()


def _load_leads_into_cache() -> Optional[List[dict]]:
    import time
    from dashboard.services.lead_service import get_lead_records
    try:
        v = get_lead_records() or []
    except Exception as e:
        logger.warning(f'[확인할 공사] 리드 새로 받기 실패 — 들고 있던 것을 씀: {type(e).__name__}: {e}')
        v = []
    with _lead_lock:
        _lead_cache['busy'] = False
        if v:                                  # 빈 목록(못 읽음)으로 들고 있던 것을 덮지 않음
            _lead_cache['v'], _lead_cache['at'] = v, time.monotonic()
        return _lead_cache['v']


def _leads_for_checks() -> List[dict]:
    import time
    now = time.monotonic()
    with _lead_lock:
        v, age, busy = _lead_cache['v'], now - _lead_cache['at'], _lead_cache['busy']
        if v is not None and age < _LEAD_TTL:
            return v
        if v is not None and age < _LEAD_STALE_MAX:
            if not busy:
                _lead_cache['busy'] = True
                threading.Thread(target=_load_leads_into_cache, name='checks-leads-refresh', daemon=True).start()
            return v
    return _load_leads_into_cache() or []


def _live_lead_items(records: List[dict]) -> List[dict]:
    try:
        from dashboard.services import lead_link_postcheck as lp
        leads = _leads_for_checks()
        if not leads:          # 리드를 못 읽으면 묻지 않는다(빈 목록이면 '없음'으로 보임) — 사후 점검 DM 은 따로 돈다
            logger.warning('[확인할 공사] 리드를 읽지 못해 리드 연결 질문을 건너뜀')
            return []
        return lead_items(records, leads, lp.load_dismissed(_db().db_path))
    except Exception as e:
        logger.error(f'[확인할 공사] 리드 연결 질문 만들기 실패: {e}', exc_info=True)
        return []


# ── 일정 화면: 일정 하나 → 공사(11-30 부장님 '일정을 누르면 프로젝트 정보') ─────────────
_REC_TTL = 300                  # 공사 4천여 건을 매번 읽으면 0.25초 — 일정 창이 늦게 채워져서 잠깐 들고 있음
_rec_cache = {'at': 0.0, 'v': None}
_rec_lock = threading.Lock()


def cached_records(refresh: bool = False) -> List[dict]:
    """일정 화면용 공사 목록(최대 5분 묵음 — 보여 주기만 하므로 충분). 4분마다 일정 미리 받기 때 새로 둔다."""
    import time
    now = time.monotonic()
    if not refresh and _rec_cache['v'] is not None and now - _rec_cache['at'] < _REC_TTL:
        return _rec_cache['v']
    with _rec_lock:
        if not refresh and _rec_cache['v'] is not None and time.monotonic() - _rec_cache['at'] < _REC_TTL:
            return _rec_cache['v']
        from dashboard.services.project_service import get_project_records
        try:
            v = _records_ok(get_project_records(stale_ok=True))
        except Exception as e:
            # 시트를 못 읽으면 빈 목록·대체 엑셀이 와서 '공사를 찾지 못했어요'·옛 고객 정보로 보이던 것 — 지난 목록 유지(11-30 점검)
            if _rec_cache['v'] is not None:
                logger.warning(f'[일정] 공사 목록 새로 읽기 이상 — 지난 목록 유지: {type(e).__name__}: {e}')
                return _rec_cache['v']
            logger.error(f'[일정] 공사 목록을 읽지 못했어요: {type(e).__name__}: {e}')
            raise ChecksUnavailable('공사 목록을 불러오지 못했어요. 잠시 뒤 다시 해 주세요.') from e
        _rec_cache.update(at=time.monotonic(), v=v)
        return v

def projects_for_event(ev: dict, records: Optional[List[dict]] = None) -> List[Tuple[str, List[str]]]:
    """일정 하나 → [(공사 코드, 근거)] — 확인할 공사와 같은 짝짓기(직원이 이어 준 것 먼저, 그다음 확실한 것만).
    일정 날짜를 기준으로 그 앞뒤 공사만 본다. 애매하면 빈 목록(틀린 공사를 보여 주지 않음)."""
    try:
        d = date.fromisoformat(str(ev.get('start') or '')[:10])
    except ValueError:
        return []
    if records is None:
        records = cached_records()
    projects = window_projects(records or [], d)
    if not projects:
        return []
    e = {'id': ev.get('id') or '', 'title': ev.get('title') or '', 'start': d.isoformat(),
         'end': str(ev.get('end') or ev.get('start'))[:10], 'owner': ev.get('owner') or ''}
    links = {k[3:]: v['link'] for k, v in _marks().items() if v['mark'] == 'link' and k.startswith('ev|')}
    by_code, _ = match_events(projects, [e], links)
    out = [(c, list(evs[0].get('why') or [])) for c, evs in by_code.items() if evs and not evs[0].get('second')]   # 짐작은 뺌(12-01)
    out.sort(key=lambda x: ('직원 연결' not in x[1], x[0]))
    return out[:3]


# ── 한 번 돌리기 ────────────────────────────────────────────────────
def _marks() -> Dict[str, dict]:
    with _conn() as conn:
        rows = conn.execute('SELECT item_key, code, kind, fp, mark, link_code, by_name, at FROM project_check_marks').fetchall()
    return {r[0]: {'code': r[1], 'kind': r[2], 'fp': r[3], 'mark': r[4], 'link': r[5], 'by': r[6], 'at': r[7]} for r in rows}


def build(projects: List[dict], events: List[dict], est: Dict[str, dict], today: date,
          links: Optional[Dict[str, str]] = None, extra: Optional[List[dict]] = None,
          auto_ids: Optional[set] = None) -> dict:
    """공사·일정·견적 결과 → {items, loose}. 순수 함수(시험용).
    extra = 짝짓기 경쟁에만 넣는 공사(창보다 앞에 시작한 공사 — 그 일정이 창 안 공사에 잘못 붙지 않게, 12-01). 질문은 projects 만.
    auto_ids = 자동 일정 id(시공자 질문에서 뺌)."""
    for p in projects:
        p['est_file'] = (est.get(p['code']) or {}).get('file', '')
    codes = {p['code'] for p in projects}
    pool = projects + [p for p in (extra or []) if p['code'] not in codes]
    by_code, loose = match_events(pool, events, links or {})
    items = []
    for p in projects:
        evs = sorted(by_code.get(p['code'], []), key=lambda e: e['start'])
        items += date_items(p, evs, today)
        items += crew_items(p, evs, auto_ids)
        items += cal_items(p, evs, today)
        if not p['nodate']:
            items += est_items(p, est.get(p['code']) or {})
    a = (today - timedelta(days=LOOSE_DAYS)).isoformat()
    b = (today + timedelta(days=LOOSE_DAYS)).isoformat()
    loose = [dict(x, key='ev|' + x['id'], fp=_fp(x['title'], x['start'], x['end'])) for x in loose
             if x['id'] and a <= x['start'] <= b and not NOT_NEW.search(_no_places(x['title']))]
    return {'items': items, 'loose': loose, 'matches': match_rows(by_code)}


def _no_places(t: str) -> str:
    """지명(○○구·○○시·○○동 등)을 뺀 제목 — '수정구'의 '수정'이 마무리·수정 같은 낱말로 읽히지 않게(12-01)."""
    return re.sub(r'[가-힣]{1,4}[구시군동읍면](?=[\s:,·)]|$)', ' ', t or '')


def match_rows(by_code: Dict[str, list]) -> List[dict]:
    """짝지은 결과 → 저장할 줄(일정·공사 짝마다). 둘째 판(날짜만 가까워 붙인 것)은 guess."""
    rows = []
    for code, evs in by_code.items():
        for e in evs:
            if not e.get('id'):
                continue
            rows.append({'event_id': e['id'], 'code': code, 'why': ','.join(e.get('why') or []),
                         'shared': int(bool(e.get('shared'))), 'guess': int(bool(e.get('second'))),
                         'start': str(e.get('start') or '')[:10], 'end': str(e.get('end') or e.get('start') or '')[:10],
                         'title': str(e.get('title') or '')[:300]})
    return rows


def save_matches(rows: List[dict], a: str, b: str) -> int:
    """점검 기간(a~b, 일정 시작일) 안의 짝을 이번 결과로 바꿔 씀 — 직원이 확인할 공사에서 고친 것도 다음 밤에 따라옴."""
    at = _now()
    with _conn() as conn:
        conn.execute('DELETE FROM schedule_matches WHERE start >= ? AND start <= ?', (a, b))
        conn.executemany('INSERT OR REPLACE INTO schedule_matches (event_id, code, why, shared, guess, start, end, title, at) '
                         'VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)',
                         [(r['event_id'], r['code'], r['why'], r['shared'], r['guess'], r['start'], r['end'], r['title'], at)
                          for r in rows if a <= r['start'] <= b])
    return len(rows)


def wide_matches(records: List[dict], events: List[dict], est: Dict[str, dict], today: date,
                 links: Dict[str, str]) -> List[dict]:
    """점검으로 이을 짝 — 후보 공사를 MATCH_BACK_EXTRA 만큼 더 앞까지(견적 파일 이름도 장소 낱말로)."""
    projects = window_projects(records, today, back=WINDOW_BACK + MATCH_BACK_EXTRA)
    for p in projects:
        p['est_file'] = (est.get(p['code']) or {}).get('file', '')
    by_code, _ = match_events(projects, events, links)
    return match_rows(by_code)


def refresh_matches(today: Optional[date] = None) -> int:
    """짝만 다시 맞춰 저장 — 처음 채우기용(견적 폴더는 안 보고, 확인할 공사 결과는 건드리지 않음). 밤 점검과 겹치면 -1."""
    if not _run_lock.acquire(blocking=False):
        return -1
    try:
        today = today or date.today()
        from dashboard.services.project_service import get_project_records
        from dashboard.services import gw_schedule, auto_calendar
        records = _records_ok(get_project_records())
        projects = window_projects(records, today)
        if not projects:
            raise ChecksUnavailable('확인할 기간 안 공사가 0건이에요(시트 칸 이상).')
        a = today - timedelta(days=WINDOW_BACK + EVENT_PAD)
        b = today + timedelta(days=WINDOW_AHEAD + EVENT_PAD)
        g = gw_schedule.google_events(a, b, force=False)
        if g.get('error') or g.get('off'):
            raise RuntimeError(f"캘린더를 읽지 못함: {g.get('error') or '꺼짐'}")
        links = dict(auto_calendar.live_link_map())
        links.update({k[3:]: v['link'] for k, v in _marks().items() if v['mark'] == 'link' and k.startswith('ev|')})
        return save_matches(wide_matches(records, g['events'], _prev_estimates(), today, links), a.isoformat(), b.isoformat())
    finally:
        _run_lock.release()


def matches_for_code(code: str) -> List[dict]:
    with _conn() as conn:
        cur = conn.execute('SELECT * FROM schedule_matches WHERE code=? ORDER BY start', (code,))
        cols = [c[0] for c in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]


def matches_for_event(event_id: str) -> List[dict]:
    with _conn() as conn:
        cur = conn.execute('SELECT * FROM schedule_matches WHERE event_id=? ORDER BY guess, code', (event_id,))
        cols = [c[0] for c in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]


def _prev_estimates() -> Dict[str, dict]:
    out = {}
    with _conn() as conn:
        for code, res in conn.execute('SELECT code, result FROM project_check_est').fetchall():
            try:
                out[code] = json.loads(res)
            except ValueError:
                pass
    return out


def run(today: Optional[date] = None, with_estimate: bool = True) -> dict:
    """밤 작업 — 시트·캘린더·견적 폴더를 다시 맞춰 결과를 저장. 여러 번 겹쳐 돌지 않는다."""
    if not _run_lock.acquire(blocking=False):
        return {'skipped': True}
    try:
        today = today or date.today()
        from dashboard.services.project_service import get_project_records
        from dashboard.services import gw_schedule
        try:
            records = _records_ok(get_project_records())
        except Exception as e:
            _set_error(str(e))
            raise
        projects = window_projects(records, today)
        if not projects:      # 창 안 공사가 0 — 시트 머리 칸이 바뀌었거나 대체 파일. 저장하면 '모두 맞아요'(11-29)
            _set_error('확인할 기간 안 공사가 0건이에요(시트 칸 이상).')
            raise ChecksUnavailable('확인할 기간 안 공사가 0건이에요(시트 칸 이상).')
        a = today - timedelta(days=WINDOW_BACK + EVENT_PAD)
        b = today + timedelta(days=WINDOW_AHEAD + EVENT_PAD)
        g = gw_schedule.google_events(a, b, force=False)
        if g.get('error') or g.get('off'):
            _set_error(f"캘린더를 읽지 못함: {g.get('error') or '꺼짐'}")
            raise RuntimeError(f"캘린더를 읽지 못함: {g.get('error') or '꺼짐'}")
        est = {}
        skips = dl_fail = 0
        if with_estimate:
            from dashboard.utils.google_drive import _get_drive_service
            svc = _get_drive_service()
            if svc is None:      # 인증·연결 실패 — 예전엔 모든 공사가 skip 이 돼 견적 항목이 통째로 사라졌음(11-29)
                _set_error('드라이브에 연결하지 못했어요.')
                raise ChecksUnavailable('드라이브에 연결하지 못했어요.')
            prev = _prev_estimates()
            for p in projects:
                if not p['nodate']:
                    r = check_estimate(p, svc)
                    if r.get('status') == 'skip' and r.get('why') != 'company':   # 회사 주소(중고 판매)는 일부러 안 봄
                        skips += 1
                        dl_fail += int(r.get('failed') or 0)
                        r = prev.get(p['code']) or r       # 지난 결과로 대신(없으면 이번엔 묻지 않음)
                    est[p['code']] = r
            dated = sum(1 for p in projects if not p['nodate'])
            if dated and skips / dated > SKIP_ALERT_RATIO:
                logger.error(f'[확인할 공사] 견적 폴더를 못 읽은 공사 {skips}/{dated}건(내려받기 실패 파일 {dl_fail}개) — '
                             '드라이브 상태를 확인해 주세요. 그 공사들은 지난 결과로 봤어요.', extra={'force_alert': True})
        else:
            with _conn() as conn:
                for code, res in conn.execute('SELECT code, result FROM project_check_est').fetchall():
                    try:
                        est[code] = json.loads(res)
                    except ValueError:
                        pass
        # 이어 둔 일정(자동 일정·이어받은 일정·일정 화면에서 공사를 고른 서브 일정)은 그 공사 일정으로 바로 셈(11-30 점검 B),
        #   '확인할 공사'에서 직원이 이은 것이 그 위에. 지워진 일정 연결은 먼저 정리
        links = {}
        from dashboard.services import auto_calendar
        try:
            auto_calendar.sweep_gone()
        except Exception as e:      # 정리만 못 함 — 짝짓기는 계속(지워진 일정 연결은 다음 밤에)
            logger.error(f'[확인할 공사] 지워진 일정 연결 정리 실패: {type(e).__name__}: {e}', exc_info=True)
        # 일정이 하나도 이어지지 않은 앞으로 할 공사 — 등록 때와 같은 처리를 지금(11-30 점검: 시트에 직접 날짜를 넣었거나
        #   등록 때 끊긴 공사가 공사 시작 사흘 뒤에야 물어졌음). 만든 일정은 아래 연결 표로 바로 셈
        try:
            auto_calendar.fill_missing(records, today)
        except Exception as e:
            logger.error(f'[확인할 공사] 일정 없는 공사 채우기 실패: {type(e).__name__}: {e}', exc_info=True,
                         extra={'force_alert': True})
        try:
            links.update(auto_calendar.live_link_map())
        except Exception as e:      # 제목 짐작만으로 저장하면 이은 서브 일정이 '짝 없음'으로 하루 보임 — 지난 결과를 둠(11-30 점검)
            raise ChecksUnavailable(f'일정 연결 표를 읽지 못했어요: {type(e).__name__}') from e
        links.update({k[3:]: v['link'] for k, v in _marks().items() if v['mark'] == 'link' and k.startswith('ev|')})
        # '공사와 관계없음'으로 만든 일정은 어느 공사에도 짝짓지 않는다(11-30)
        try:
            _none = unrelated_events()
        except Exception as e:
            logger.error(f'[확인할 공사] 관계없는 일정 목록 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
            _none = set()
        evs = [e for e in g['events'] if e.get('id') not in _none]
        try:
            wide = window_projects(records, today, back=WINDOW_BACK + MATCH_BACK_EXTRA)
        except Exception as e:
            logger.error(f'[확인할 공사] 넓은 공사 목록 실패: {type(e).__name__}: {e}', exc_info=True)
            wide = []
        try:
            auto_ids = set(auto_calendar.live_auto_ids())
        except Exception as e:
            logger.error(f'[확인할 공사] 자동 일정 목록 읽기 실패: {type(e).__name__}: {e}', exc_info=True)
            auto_ids = set()
        out = build(projects, evs, est, today, links, extra=wide, auto_ids=auto_ids)
        out.pop('matches', None)
        try:      # 점검으로 이을 짝은 후보 공사를 더 넓게(MATCH_BACK_EXTRA) — 묻는 항목은 그대로
            matches = wide_matches(records, evs, est, today, links)
        except Exception as e:
            logger.error(f'[확인할 공사] 점검으로 이을 짝 맞추기 실패: {type(e).__name__}: {e}', exc_info=True)
            matches = None
        try:
            if matches is not None:
                save_matches(matches, a.isoformat(), b.isoformat())
        except Exception as e:      # 짝 저장만 실패 — 확인할 공사 결과는 저장(어제 짝은 그대로 남음)
            logger.error(f'[확인할 공사] 점검으로 이은 일정 저장 실패: {type(e).__name__}: {e}', exc_info=True)
        out['at'] = _now()
        out['n_projects'] = len(projects)
        _kv_set('result', json.dumps(out, ensure_ascii=False))
        _kv_set('last_error', '')
        logger.info(f"[확인할 공사] 다시 맞춤: 공사 {len(projects)} · 물을 것 {len(out['items'])} · 짝 없는 일정 {len(out['loose'])}"
                    f" · 견적 폴더 못 읽음 {skips}(내려받기 실패 파일 {dl_fail})")
        return {'items': len(out['items']), 'loose': len(out['loose']), 'projects': len(projects)}
    finally:
        _run_lock.release()


# ── 화면 ────────────────────────────────────────────────────────────
def _same(a: str, b: str) -> bool:
    return _s(a) == _s(b) or (_s(a) in BLANK_CREW and _s(b) in BLANK_CREW)


def open_items(records: Optional[List[dict]] = None) -> dict:
    """화면용 — 저장된 결과에서 '맞아요'를 고른 것·그 사이 시트 값이 바뀐 것·취소된 공사를 뺀다."""
    raw = _kv_get('result')
    if not raw:
        return {'items': [], 'loose': [], 'at': '', 'ready': False}
    data = json.loads(raw)
    if records is None:
        from dashboard.services.project_service import get_project_records
        # 시트가 잠깐 안 되면 빈 목록·대체 파일로 모든 줄이 걸러져 '모두 맞아요'가 보였음 → 못 불러왔다고(11-29)
        records = _records_ok(get_project_records())
    cur = {_s(r.get('프로젝트 코드')): r for r in records}
    marks = _marks()
    items = []
    for it in data.get('items', []):
        m = marks.get(it['key'])
        if m and m['mark'] == 'keep' and m['fp'] == it['fp']:
            continue
        r = cur.get(it['code'])
        if r is None or is_cancelled(r):
            continue
        now = {'공사 시작': _s(r.get('공사 시작'))[:10], '공사 종료': _s(r.get('공사 종료'))[:10],
               '시공자': _s(r.get('시공자')), '공사 내용': _s(r.get('공사 내용'))}
        # 밤 결과(_proj)와 같은 규칙 — 시작이 날짜가 아니면 빈칸, 종료가 비었거나 시작보다 앞이면 시작일(12-01 점검:
        #   종료일이 빈 공사는 '그 사이 바뀜'으로 보여 질문이 모두 숨겨졌음)
        if not _ISO.match(now['공사 시작']):
            now['공사 시작'] = ''
        if not now['공사 시작']:
            now['공사 종료'] = ''
        elif not _ISO.match(now['공사 종료']) or now['공사 종료'] < now['공사 시작']:
            now['공사 종료'] = now['공사 시작']
        changed = [f for f, v in (it.get('sheet') or {}).items() if f in now and not _same(now[f], v)]
        if changed:
            continue                                         # 그 사이 누가 고침 — 밤에 다시 맞춰 본다
        it = dict(it, version=_s(r.get('_version')) or '0')
        items.append(it)
    items += _live_lead_items(records)
    # 공사 ↔ 캘린더 자동 일정(A안, 11-29) — 자동 일정이 있는 공사는 밤 결과의 날짜·일정 없음 질문을 빼고
    #   '캘린더를 시트 날짜로 옮길까요?'(방향이 반대) 등 실시간 질문을 붙인다. 스위치가 꺼져 있으면 아무것도 안 함
    try:
        from dashboard.services import auto_calendar
        cal_items, cal_codes = auto_calendar.check_items(records)
    except Exception as e:
        logger.error(f'[확인할 공사] 캘린더 질문 만들기 실패: {e}', exc_info=True)
        cal_items, cal_codes = [], set()
    if cal_codes:
        items = [it for it in items if not (it.get('code') in cal_codes and it.get('kind') in ('date', 'cal'))]
    for it in cal_items:
        m = marks.get(it['key'])
        if not (m and m['mark'] == 'keep' and m['fp'] == it['fp']):
            items.append(it)
    # '이 공사 일정이에요'로 이은 일정은 숨김 — 다만 이은 공사가 확인 범위 밖이라 붙지 않았으면(link_out) 그대로 보임(11-29)
    def hidden(x):
        m = marks.get(x['key'])
        if not m:
            return False
        if m['mark'] == 'link':
            return not x.get('link_out')
        if m['mark'] == 'none':          # 공사와 관계없는 일정 — 제목·날짜가 바뀌어도 묻지 않음
            return True
        return m['fp'] == x['fp']
    loose = [x for x in data.get('loose', []) if not hidden(x)]
    return {'items': items, 'loose': loose, 'at': data.get('at', ''), 'ready': True}


def mark(key: str, fp: str, choice: str, who: str, link_code: str = '') -> None:
    """직원 답 기록 — keep(맞아요·확인했어요)·link(캘린더 일정 → 공사)·none(공사와 관계없는 일정, 11-30 — 일정 만들기에서 고름)."""
    if choice not in ('keep', 'link', 'none'):
        raise ValueError('고를 수 없는 답이에요.')
    if choice == 'none' and not key.startswith('ev|'):
        raise ValueError('잘못된 요청이에요.')
    if not key or len(key) > 200 or not fp or len(fp) > 40:
        raise ValueError('잘못된 요청이에요.')
    code, _, kind = key.partition('|')
    if choice == 'link' and not re.match(r'^[A-Z]{1,2}\d{3,5}-[A-Z]{2,4}$', link_code or ''):
        raise ValueError('공사 코드가 올바르지 않아요.')
    if kind == 'lead' and not re.match(r'^L-\d{1,6}$', link_code or ''):     # '다른 현장이에요' — 어느 리드인지 남겨야 사후 점검도 뺀다
        raise ValueError('리드 번호가 올바르지 않아요.')
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO project_check_marks (item_key, code, kind, fp, mark, link_code, by_name, at) '
                     'VALUES (?, ?, ?, ?, ?, ?, ?, ?)',
                     (key, link_code if code == 'ev' else code, kind, fp, choice, link_code or '', (who or '')[:60], _now()))


def unrelated_events() -> set:
    """'공사와 관계없음'으로 만든 일정 id — 공사 짝짓기·'캘린더에만 있는 일정' 질문에서 뺀다(11-30 부장님)."""
    return {k[3:] for k, v in _marks().items() if v['mark'] == 'none' and k.startswith('ev|')}


def unmark(key: str) -> None:
    """되돌리기."""
    with _conn() as conn:
        conn.execute('DELETE FROM project_check_marks WHERE item_key=?', (key,))
