"""입찰 공고문 자동 읽기 (2026-11-20 부장님 3단계).

추산초처럼 신용등급 통과 기준·제조사 확약서·현장설명 필수 같은 조건은 API 칸에 없고 첨부 공고문에만 있다.
→ 나라장터 첨부 중 '공고문'을 받아 kordoc(doc_viewer)으로 글로 바꾸고,
   ① '입찰참가자격'·'현장설명' 단락 원문 ② 눈여겨볼 조건 문구(확약서·직접생산·실적·신용등급…)를 저장해 상세에 보여 준다.

- 자동: 모으기 뒤 입찰 가능한 공고(마감 전) 중 아직 안 읽은 것만 몇 건씩. 그 밖은 상세의 [공고문 읽기] 버튼.
- 파일·변환 실패는 줄에 사유만 남기고(하루 뒤 다시 시도) 목록은 그대로 보인다.
- 문구 찾기는 '있다'만 알려 준다 — 판정은 사람이(원문 줄을 함께 보여 줌). 신용등급 'OO 이상'만 우리 등급과 비교.
- 12-04: 신용등급 기준이 우리 등급보다 높으면 분류도 '입찰 불가능'으로(credit_block → g2b_bids.classify). 읽을 때마다 그 공고를 다시 분류.
"""
import json
import re
import threading
from datetime import datetime, timedelta
from typing import Dict, List, Optional

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

_MAX_BYTES = 20 * 1024 * 1024
_SECTION_CHARS = 3500          # 단락 하나 상한(글자)
_LINE_CHARS = 400
_run_lock = threading.Lock()

DDL = '''CREATE TABLE IF NOT EXISTS g2b_notice (
    bid_no TEXT PRIMARY KEY,
    status TEXT NOT NULL DEFAULT '',      -- ok / fail / none(공고문 파일 없음)
    message TEXT NOT NULL DEFAULT '',
    file_name TEXT NOT NULL DEFAULT '',
    sections TEXT NOT NULL DEFAULT '[]',
    flags TEXT NOT NULL DEFAULT '[]',
    read_at TEXT NOT NULL DEFAULT '',
    ver INTEGER NOT NULL DEFAULT 0        -- 읽은 규칙 판(PARSER_VER). 옛 표에는 g2b_bids._conn 이 칸을 더한다
)'''


# ── 1) 첨부 중 공고문 고르기 ──
_NOT_NOTICE = ('내역', '시방', '도면', '규격서', '설계', '산출', '특수조건', '청렴', '서약', '양식', '서식', '현황표')
_EXT_RANK = {'hwpx': 0, 'hwp': 1, 'pdf': 2}   # 한글 원본이 표·줄바꿈이 더 깨끗하게 나옴


def pick_notice_file(files: List[dict]) -> Optional[dict]:
    cands = []
    for i, f in enumerate(files or []):
        name = str(f.get('name') or '')
        ext = name.rsplit('.', 1)[-1].lower() if '.' in name else ''
        if ext not in _EXT_RANK or not f.get('url'):
            continue
        stem = name.rsplit('.', 1)[0]
        if '공고' not in stem or any(w in stem for w in _NOT_NOTICE):
            continue
        cands.append((_EXT_RANK[ext], i, f))
    return min(cands, key=lambda x: (x[0], x[1]))[2] if cands else None


# ── 2) 글 다듬기·단락 자르기 ──
def _clean(line: str) -> str:
    s = re.sub(r'<br\s*/?>', ' ', line, flags=re.I)
    s = re.sub(r'<[^>]+>', '', s)
    s = s.replace('**', '').replace('\\*', '*').replace('\\_', '_')
    s = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', s)
    if s.strip().startswith('|'):
        if re.match(r'^\|?\s*:?-{3,}', s.strip()):
            return ''
        s = ' · '.join(c.strip() for c in s.strip().strip('|').split('|') if c.strip())
    s = re.sub(r'\s+', ' ', s).strip()
    if re.match(r'^[\s*\-=_~─━═·.]{5,}$', s):
        return ''
    return s


# 큰 제목: '3. 입찰참가자격', '3 입찰참가자격', 'Ⅲ. …', '제3조 …' 처럼 짧은 줄(3.1. 같은 하위 번호는 아님)
_HEAD_RE = re.compile(r'^(?:(\d{1,2})\s*[.)]?|([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ])\s*\.?)\s+(\S.{0,28})$')


def _heads(lines: List[str]) -> List[tuple]:
    out = []
    for i, ln in enumerate(lines):
        m = _HEAD_RE.match(ln)
        if m and not re.search(r'[다요]\.?$', m.group(3)):   # 문장(…합니다.)은 제목 아님
            out.append((i, m.group(3).strip()))
    return out


_WANT = (('참가자격', '입찰참가자격'), ('현장설명', '현장설명'))


def sections_of(text: str) -> List[dict]:
    lines = [c for c in (_clean(x) for x in text.splitlines()) if c]
    heads = _heads(lines)
    out = []
    for key, title in _WANT:
        for n, (i, h) in enumerate(heads):
            # 앞쪽 목차·근거 법령 줄('Ⅲ. …입찰참가자격등록규정', '…등록증 등록정보 확인')은 건너뜀
            if key not in h.replace(' ', '') or re.search(r'규정|등록증|기준$', h):
                continue
            if n + 1 < len(heads) and heads[n + 1][0] == i + 1:
                continue   # 바로 다음 줄이 또 제목 = 목차
            end = heads[n + 1][0] if n + 1 < len(heads) else min(len(lines), i + 40)
            body, size = [], 0
            for ln in lines[i + 1:end]:
                ln = ln[:_LINE_CHARS]
                if size + len(ln) > _SECTION_CHARS:
                    body.append('… (이하 공고문 참조)')
                    break
                body.append(ln)
                size += len(ln)
            if body:
                out.append({'title': title, 'lines': body})
            break
    return out


# ── 3) 눈여겨볼 조건 문구 ──
#   level: warn(참가·낙찰에 걸릴 수 있음) / info(알아 둘 것)
_RULES = [
    ('credit', 'warn', '신용평가등급 기준', re.compile(r'신용\s*(평가\s*)?등급')),
    ('confirm', 'warn', '제조사·대리점 확약서', re.compile(r'(제조|대리점|공급|A/?S|기술지원).{0,30}확약서|확약서.{0,20}(제조|대리점)')),
    ('direct', 'warn', '직접생산 확인', re.compile(r'직접\s*생산')),
    # 대개 적격심사 평가 항목 — 실적이 참가 조건이면 flags_of 가 perf_req 로 따로 잡음(12-05)
    ('perf', 'warn', '실적 관련 문구', re.compile(r'(이행|납품|시공|공사|수행|계약)\s*실적')),
    ('sme', 'info', '중소기업·소기업 제한', re.compile(r'(중소기업자?\s*(간\s*경쟁|만|로\s*제한|에\s*한)|소기업.{0,12}(제한|만\s*참)|소상공인.{0,12}(제한|만\s*참))')),
    ('brief_must', 'warn', '현장설명 참석 필수', re.compile(r'현장\s*설명.{0,40}(참석하지\s*않은|참석한\s*자|참석\s*(필수|의무)|미참석)')),
    ('brief_none', 'info', '현장설명 없음', re.compile(r'현장\s*설명을?\s*실시하지\s*않')),
    ('region', 'warn', '소재지 제한 문구', re.compile(r'(주된\s*영업소|본점|본사|법인\s*등기부상\s*소재지).{0,50}(소재|두고|있는\s*자|있는\s*업체)')),
    ('ks', 'info', 'KS 인증 제품', re.compile(r'KS\s*[A-Z]?\s*\d{3,4}|KS\s*(제품\s*)?인증')),
    ('energy', 'info', '에너지효율 1등급', re.compile(r'효율\s*1\s*등급')),
    ('nojoint', 'info', '공동도급 불가', re.compile(r'공동\s*도급.{0,20}(허용되지\s*않|불가|허용하지\s*않)')),
]
# 등급 뒤 따옴표·괄호('BB-' 이상, “BB0”이상)도 읽는다(12-04 실측 — 따옴표 때문에 기준을 못 읽던 공고가 있었음)
#   'BB0 미만인 자는 참가할 수 없음'도 같은 뜻(BB0 이상이어야 함)
_G = (r"(?<![A-Za-z])(AAA|AA[+\-0°]?|A[+\-0°]?|BBB[+\-0°]?|BB[+\-0°]?|B[+\-0°]?|CCC[+\-0°]?)"
      r"\s*['’\"”)\]]?\s*(?:등급\s*)?")
_GRADE_RE = re.compile(_G + r"(?:이상|미만.{0,30}?(?:없|불가|제외|제한))")
_GRADE_LOOSE = re.compile(_G + r"(?:이상|이하|미만|초과)")   # 등급 기준이 적힌 줄인지(판정은 못 해도)
# 적격심사 배점표 줄('A- 이상 30점')은 참가 기준이 아니라 점수 — 이 줄로는 '안 됨'이라 하지 않는다
_SCORE_RE = re.compile(r'\d\s*점|배점|평점')
_DASH = str.maketrans({'－': '-', '–': '-', '−': '-', '‐': '-', '＋': '+', '˚': '°', 'º': '°'})   # 전각·수학 빼기 등
PARSER_VER = 3   # 읽는 규칙이 바뀌면 올린다(3 = 실적 참가 조건 줄, 12-05) — 옛 규칙으로 읽어 둔 마감 전 공고문은 run_pending 이 다시 읽음


def _norm(line: str) -> str:
    return (line or '').translate(_DASH)


def _grade_norm(g: str) -> str:
    g = g.replace('°', '0')
    return g + '0' if g in ('AA', 'A', 'BBB', 'BB', 'B') else g


def credit_needs(line: str) -> List[str]:
    """줄에 적힌 'OO 이상' 등급들(우리 등급 표기로). 없으면 []."""
    from dashboard.services.g2b_bids import CREDIT_GRADES
    out = []
    for m in _GRADE_RE.finditer(_norm(line)):
        need = _grade_norm(m.group(1))
        if need in CREDIT_GRADES and need not in out:
            out.append(need)
    return out


def credit_check(line: str, ours: str) -> Optional[bool]:
    """'BB- 이상' 같은 기준이 줄에 있으면 우리 등급이 넘는지(True/False), 판단 못 하면 None.
    한 줄에 기준이 여럿(회사채·기업어음 등)이면 모두 넘을 때만 True, 모두 못 넘을 때만 False."""
    from dashboard.services.g2b_bids import CREDIT_GRADES
    needs = credit_needs(line)
    if not needs or not ours or ours not in CREDIT_GRADES:
        return None
    oks = {CREDIT_GRADES.index(ours) <= CREDIT_GRADES.index(need) for need in needs}
    return oks.pop() if len(oks) == 1 else None


def credit_verdict(flags: Optional[List[dict]], ours: str) -> tuple:
    """공고문의 신용평가등급 기준과 우리 등급 — (판정, 기준 등급).
    'block' = 기준에 못 미침 / 'pass' = 넘음 / 'check' = 등급 기준은 적혀 있는데 자동으로 판정 못 함(사람이 확인)
    / '' = 등급 기준이 적힌 줄 없음(신용등급 일반 안내뿐이거나 배점표뿐).
    '공고문을 읽었다'와 '등급 기준을 판정했다'는 다르다 — check 를 통과처럼 보이게 하지 않는다(12-04 조용한 실패 점검)."""
    from dashboard.services.g2b_bids import CREDIT_GRADES
    lines = []
    for f in flags or []:
        if f.get('key') == 'credit':
            lines += [x for x in (f.get('lines') or [f.get('line') or '']) if _GRADE_LOOSE.search(_norm(x))]
    firm = [ln for ln in lines if not _SCORE_RE.search(ln)]   # 배점표 줄은 점수일 뿐
    if not firm:
        return '', ''
    got = {credit_check(ln, ours) for ln in firm}
    if got == {False}:
        needs = [n for ln in firm for n in credit_needs(ln)]
        return 'block', max(needs, key=CREDIT_GRADES.index)   # 가장 낮은 기준도 못 넘음
    if got == {True}:
        return 'pass', ''
    return 'check', ''


def credit_block(flags: Optional[List[dict]], ours: str) -> str:
    """공고문에 적힌 신용평가등급 기준에 우리 등급이 못 미치면 사유 글, 아니면 ''(12-04)."""
    state, need = credit_verdict(flags, ours)
    return f'신용평가등급 {need} 이상(우리 {ours})' if state == 'block' else ''


# ── 실적이 '참가 조건'인지(12-05 부장님: 실적 신고를 한 적이 없어 납품 실적이 조건이면 들어갈 수 없음) ──
#   참가 조건 = '…실적이 있는 자/업체', '실적 … 보유 업체', '제한경쟁(납품실적 제한)', '시행령 제20조 … 실적 제한'
#   평가 항목 = 적격심사 '이행실적 심사기준·평가요소·배점·평가에서 제외' — 실적이 없으면 점수가 낮을 뿐 참가는 됨
#   (12-05 운영 공고문 216건 실측: 물품 적격심사 공고 대부분이 평가 항목, 참가 조건은 축산 ICT 2건·공사 2건)
#   일반 '실적제한 경쟁입찰' 안내(입찰유의서)는 조건으로 보지 않는다 — 공식 실적제한은 나라장터 공고 정보로 따로 잡음
_PERF_REQ = re.compile(
    r'실적(?:이|을)\s*(?:있는|가진|갖춘|보유한|보유하고)|실적\s*(?:있는|보유)\s*(?:자|업체|업자|사업자|법인)'
    r'|실적.{0,30}보유\s*(?:한\s*)?(?:자|업체|업자|사업자)|실적이\s*.{0,15}이상인\s*(?:자|업체)'
    r'|(?:납품|이행|공급)\s*실적\s*(?:으로\s*)?제한|따른\s*실적\s*제한|제한\s*경쟁\s*\([^)]*실적')
# 평가 항목·부정 문구는 줄 전체가 아니라 조건 문구 둘레만 본다(12-05 조용한 실패 점검 — 표 칸이 합쳐진 긴 줄)
_PERF_EVAL = re.compile(r'(?<!신용)평가|심사|배점|평점|\d\s*점|가산')
_PERF_NOT = re.compile(r'적용하지\s*(?:아니|않)|(?:제한|적용)(?:을|을\s*하지|하지|이|은)?\s*(?:않|없)|미적용|아니오|해당\s*없')
# 납품·이행 실적(물품) — 우리는 실적이 없어 못 넘음. 시공·설치 실적만이면 민간 공사 세금계산서로 될 수도 있어 사람이 확인
_PERF_GOODS = re.compile(r'납품|물품|이행\s*실적|공급\s*실적|제한\s*경쟁\s*\(')
_PERF_LINES = 4


def _perf_hits(line: str) -> List[str]:
    """줄에서 실적 참가 조건 문구마다 'block'/'check'. 평가 항목·'적용하지 아니함' 둘레의 문구는 뺀다."""
    t = _norm(line)
    out = []
    for m in _PERF_REQ.finditer(t):
        near = t[max(0, m.start() - 20):m.end() + 25]
        after = t[m.start():m.end() + 30]
        if _PERF_EVAL.search(near) or _PERF_NOT.search(after):
            continue
        out.append('block' if _PERF_GOODS.search(t[max(0, m.start() - 60):m.end() + 5]) else 'check')
    return out


def perf_req_lines(lines: List[str]) -> List[str]:
    """공고문 줄 중 실적을 참가 조건으로 적은 줄."""
    return [ln for ln in lines if _perf_hits(ln)]


def perf_verdict(flags: Optional[List[dict]]) -> str:
    """공고문에서 실적이 참가 조건인지 — 'block'(납품·이행 실적 조건 → 우리는 못 들어감)
    / 'check'(시공·설치 실적 조건 — 민간 실적으로 될 수도 있어 사람이 확인) / ''(참가 조건 아님·못 찾음).
    저장된 줄에 규칙을 다시 대어 판정한다(규칙을 고치면 다시 읽지 않아도 판정이 따라옴)."""
    hits = []
    for f in flags or []:
        if f.get('key') == 'perf_req':
            for ln in f.get('lines') or [f.get('line') or '']:
                hits += _perf_hits(ln)
    if not hits:
        return ''
    return 'block' if 'block' in hits else 'check'


PERF_BLOCK_REASON = '납품 실적이 참가 조건'


# 같은 조건 문구가 여러 줄이면 실제 기준이 적힌 줄을 먼저(일반 안내·근거 법령 줄보다)
_PREFER = {
    'perf': re.compile(r'실적이\s*있는|실적.{0,15}(이상|보유|있는\s*(자|업체))'),
}
# 제재·위반 사유 목록 줄은 조건이 아님(부정당업자 사유 '직접생산기준을 위반하여 납품하는 행위' 등)
_SKIP = {
    'direct': re.compile(r'위반|하청생산'),
    'perf': re.compile(r'적용기준일|실적\s*증명서?\s*(발급|제출\s*안내)'),
}
_FLAG_CHARS = 320
_CREDIT_LINES = 6   # 등급 기준이 적힌 줄은 여러 개 남긴다 — 먼저 나온 배점표 줄이 진짜 참가 기준을 가리지 않게


def _clip(line: str, rx=None) -> str:
    """긴 표 줄은 등급이 적힌 곳 둘레로 자른다(앞 320자만 남기면 뒤쪽 기준이 잘림)."""
    if len(line) <= _FLAG_CHARS:
        return line
    m = rx.search(_norm(line)) if rx else None
    if not m or m.end() <= _FLAG_CHARS:
        return line[:_FLAG_CHARS]
    start = max(0, m.start() - 200)
    return '… ' + line[start:start + _FLAG_CHARS]


def flags_of(text: str) -> List[dict]:
    lines = [c for c in (_clean(x) for x in text.splitlines()) if c]
    out = []
    for key, level, label, rx in _RULES:
        hits = [ln for ln in lines if rx.search(ln) and not (key in _SKIP and _SKIP[key].search(ln))]
        if not hits:
            continue
        if key == 'credit':
            graded = [ln for ln in hits if _GRADE_LOOSE.search(_norm(ln))]
            graded.sort(key=lambda ln: bool(_SCORE_RE.search(ln)))   # 참가 기준 줄 먼저, 배점표 줄은 뒤로
            flag = {'key': key, 'level': level, 'label': label, 'line': _clip(graded[0] if graded else hits[0], _GRADE_LOOSE)}
            if graded:
                flag['lines'] = [_clip(ln, _GRADE_LOOSE) for ln in graded[:_CREDIT_LINES]]
            out.append(flag)
            continue
        pref = _PREFER.get(key)
        best = next((ln for ln in hits if pref and pref.search(ln)), hits[0])
        out.append({'key': key, 'level': level, 'label': label, 'line': best[:_FLAG_CHARS]})
    if any(f['key'] == 'brief_must' for f in out):
        out = [f for f in out if f['key'] != 'brief_none']
    req = perf_req_lines(lines)
    if req:   # 실적이 참가 조건 — '실적 관련 문구'(대개 평가 항목) 대신 조건 줄을 보여 준다
        out = [f for f in out if f['key'] != 'perf']
        kept = [_clip(ln, _PERF_REQ) for ln in req[:_PERF_LINES]]   # 긴 줄은 조건 문구 둘레로 — 앞에서 자르면 판정이 사라짐
        if [_perf_hits(k) for k in kept] != [_perf_hits(ln) for ln in req[:_PERF_LINES]]:
            kept = req[:_PERF_LINES]   # 잘라서 판정이 달라지면(드묾) 줄 전체를 남긴다
        out.insert(0, {'key': 'perf_req', 'level': 'warn', 'label': '실적 참가 조건', 'line': kept[0], 'lines': kept})
    return out


def analyse(text: str) -> dict:
    return {'sections': sections_of(text), 'flags': flags_of(text)}


# ── 4) 받기·저장 ──
def _now() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


# 이미 읽어 둔(ok) 공고문을 다시 읽다 실패한 시각 — 같은 공고를 run_pending 이 매번 다시 받지 않게(하루 뒤 재시도).
# 프로세스 메모리에만(재시작하면 한 번 더 시도). 표 칸을 늘리지 않으려는 것.
_reread_failed: Dict[str, datetime] = {}


def _save(bid_no: str, status: str, message: str = '', file_name: str = '', res: Optional[dict] = None) -> dict:
    from dashboard.services.g2b_bids import _conn
    if status != 'ok':
        # 이미 ok 로 읽어 둔 공고문이면 다시 읽기 실패(받기·변환·단락 못 찾음)로 덮지 않는다(12-06 검수).
        # 덮으면 flags 가 비어 신용등급 미달·납품 실적 규칙이 풀리고 '입찰 가능'·홈 건수·아침 알림에 섞인다.
        with _conn() as conn:
            old = conn.execute("SELECT * FROM g2b_notice WHERE bid_no=? AND status='ok'", (bid_no,)).fetchone()
        if old:
            _reread_failed[bid_no] = datetime.now()
            logger.warning(f'[G2B] 공고문 다시 읽기 실패 — 전에 읽은 내용을 그대로 둠 {bid_no}: {message}')
            v = view(dict(old))
            v['reread_error'] = message or '공고문을 다시 읽지 못했어요.'
            return v
    else:
        _reread_failed.pop(bid_no, None)
    res = res or {}
    row = {'bid_no': bid_no, 'status': status, 'message': message, 'file_name': file_name,
           'sections': json.dumps(res.get('sections') or [], ensure_ascii=False),
           'flags': json.dumps(res.get('flags') or [], ensure_ascii=False), 'read_at': _now(), 'ver': PARSER_VER}
    with _conn() as conn:
        conn.execute('INSERT OR REPLACE INTO g2b_notice (bid_no, status, message, file_name, sections, flags, read_at, ver) '
                     'VALUES (:bid_no, :status, :message, :file_name, :sections, :flags, :read_at, :ver)', row)
    # 공고문에서 읽힌 신용등급 기준을 분류에 반영(12-04). 실패하면 탭이 그대로라 '통과'처럼 보이므로 알림까지
    try:
        from dashboard.services.g2b_bids import reclassify
        reclassify([bid_no])
    except Exception as e:
        logger.error(f'[G2B] 공고문 읽은 뒤 다시 분류 실패 {bid_no}: {e}', exc_info=True, extra={'force_alert': True})
    return view(row)


def _download(url: str) -> bytes:
    import requests
    r = requests.get(url, timeout=(10, 60), stream=True, headers={'User-Agent': 'Mozilla/5.0'})
    try:
        if r.status_code != 200:
            raise RuntimeError(f'파일을 받지 못했어요(응답 {r.status_code}).')
        if 'text/html' in (r.headers.get('Content-Type') or ''):
            raise RuntimeError('나라장터가 파일 대신 안내 화면을 돌려줬어요.')
        buf = bytearray()
        for chunk in r.iter_content(64 * 1024):
            buf += chunk
            if len(buf) > _MAX_BYTES:
                raise RuntimeError('공고문 파일이 너무 커요(20MB 넘음).')
        return bytes(buf)
    finally:
        r.close()


def read_notice(bid_no: str) -> dict:
    """공고 하나의 공고문을 받아 읽고 저장. 결과(view)를 돌려준다."""
    from dashboard.services import doc_viewer
    from dashboard.services.g2b_bids import _conn, _safe_err, sort_files
    with _conn() as conn:
        r = conn.execute('SELECT files, bid_ord FROM g2b_bids WHERE bid_no=?', (bid_no,)).fetchone()
    if not r:
        raise LookupError('공고를 찾지 못했어요.')
    ord_ = r[1]
    f = pick_notice_file(sort_files(json.loads(r[0] or '[]')))
    if not f:
        return _save(bid_no, 'none', '첨부 중 공고문(한글·PDF)을 찾지 못했어요.')
    ext = f['name'].rsplit('.', 1)[-1].lower()
    try:
        data = _download(f['url'])
        text = doc_viewer.convert_to_markdown(data, ext)
    except doc_viewer.DocConvertError as e:
        return _save(bid_no, 'fail', f'공고문을 글로 바꾸지 못했어요: {e}', f['name'])
    except Exception as e:
        logger.warning(f'[G2B] 공고문 읽기 실패 {bid_no}: {_safe_err(e)}')
        msg = str(e) if isinstance(e, RuntimeError) else '공고문을 받지 못했어요. 잠시 뒤 다시 해 주세요.'
        return _save(bid_no, 'fail', msg, f['name'])
    # 파일을 받는 사이(수 초~수십 초) 정정공고가 들어왔으면 옛 차수 공고문 — 새 차수의 '읽음'으로 남기지 않는다
    with _conn() as conn:
        cur = conn.execute('SELECT bid_ord FROM g2b_bids WHERE bid_no=?', (bid_no,)).fetchone()
    if not cur or cur[0] != ord_:
        logger.info(f'[G2B] 공고문을 읽는 사이 정정공고가 들어옴 {bid_no} — 저장하지 않고 다음에 다시 읽음')
        return view({'status': 'fail', 'message': '읽는 사이 공고가 정정됐어요. 다시 읽어 주세요.', 'file_name': f['name']})
    res = analyse(text)
    if not res['sections'] and not res['flags']:
        return _save(bid_no, 'fail', '공고문은 받았지만 참가자격 단락을 찾지 못했어요. 첨부파일을 직접 확인해 주세요.', f['name'])
    return _save(bid_no, 'ok', '', f['name'], res)


def run_pending(limit: int = 150) -> int:   # 한 건 1~2초(11-20 실측 31건 37초, 12-05 실측 216건 약 6분)
    # 150 = 읽는 규칙 판(PARSER_VER)이 바뀐 뒤 마감 전 공고(12-05 약 100건)를 재시작 직후 한 번에 다시 읽도록(백그라운드)
    """입찰 가능한 공고(마감 전) 중 아직 안 읽은 것·실패 뒤 하루 지난 것·옛 규칙으로 읽은 것을 몇 건씩."""
    from dashboard.services.g2b_bids import ELIGIBLE, _conn, _safe_err
    if not _run_lock.acquire(blocking=False):
        return 0
    try:
        now_s = datetime.now().strftime('%Y-%m-%d %H:%M')
        retry = (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%d %H:%M:%S')
        with _conn() as conn:
            rows = conn.execute(
                "SELECT b.bid_no FROM g2b_bids b LEFT JOIN g2b_notice n ON n.bid_no = b.bid_no "
                "WHERE b.category = ? AND b.close_at >= ? AND b.files NOT IN ('', '[]') "
                "AND (n.bid_no IS NULL OR (n.status = 'fail' AND n.read_at < ?) OR (n.status = 'ok' AND n.ver < ?)) "
                'ORDER BY b.close_at ASC LIMIT ?', (ELIGIBLE, now_s, retry, PARSER_VER, limit)).fetchall()
        done = 0
        for (bid_no,) in rows:
            failed = _reread_failed.get(bid_no)
            if failed and datetime.now() - failed < timedelta(days=1):
                continue   # 옛 판으로 읽어 둔 것을 다시 읽다 실패 — 하루 뒤에(옛 내용은 그대로 쓰임)
            try:
                read_notice(bid_no)
                done += 1
            except Exception as e:
                logger.warning(f'[G2B] 공고문 자동 읽기 실패 {bid_no}: {_safe_err(e)}')
        if done:
            logger.info(f'[G2B] 공고문 읽기 {done}건')
        return done
    finally:
        _run_lock.release()


def view(row: Optional[dict]) -> Optional[dict]:
    if not row:
        return None
    from dashboard.services.g2b_bids import get_profile
    flags = json.loads(row.get('flags') or '[]')
    grade = get_profile().get('credit_grade') or ''
    credit = credit_verdict(flags, grade)[0]   # 분류(credit_block)와 같은 판정을 화면에도
    perf = perf_verdict(flags)                 # 분류(classify)와 같은 판정
    for f in flags:
        if f.get('key') == 'credit':
            f['ok'] = {'block': False, 'pass': True}.get(credit)
        if f.get('key') == 'perf_req':
            f['ok'] = False if perf == 'block' else None
    return {'status': row.get('status') or '', 'message': row.get('message') or '',
            'file_name': row.get('file_name') or '', 'read_at': (row.get('read_at') or '')[:16],
            'sections': json.loads(row.get('sections') or '[]'), 'flags': flags, 'credit': credit, 'perf': perf,
            'stale': row.get('status') == 'ok' and int(row.get('ver') or 0) < PARSER_VER}


def views_for(bid_nos: List[str]) -> Dict[str, dict]:
    from dashboard.services.g2b_bids import _conn
    if not bid_nos:
        return {}
    out = {}
    with _conn() as conn:
        for i in range(0, len(bid_nos), 500):
            part = bid_nos[i:i + 500]
            q = 'SELECT * FROM g2b_notice WHERE bid_no IN (%s)' % ','.join('?' * len(part))
            for r in conn.execute(q, part).fetchall():
                out[r['bid_no']] = view(dict(r))
    return out
