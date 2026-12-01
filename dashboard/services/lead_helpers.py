"""
리드 데이터 공용 정규화 헬퍼 (lead_sync, homepage_mail_sync 공용)

제공:
- normalize_phone(): 휴대폰·서울 02·지역번호·070 모두 처리
- extract_korean_address(): 한국 주소 4단계 정규식 추출
- clean_multiline(): 줄바꿈을 콤마로 통일
"""

import re
from typing import List, Optional, Tuple


# ─────────────────────────────────────────────────────────────
# 키워드 vocabulary (시트 K열 드롭다운과 일치)
# ─────────────────────────────────────────────────────────────
KEYWORD_VOCAB: List[str] = [
    # 기기 종류
    '천장형', '스탠드', '매립덕트', '벽걸이', 'FCU', '전열교환기', '가정용',
    # 추가 키워드 (상태/속성)
    '중고', '매입', '세척', '소상공인',
    # 서비스 카테고리 (거래처/기타 방문 요청 워크플로우)
    'A/S', '수금', '기타',
]


def registrant_name(lead: dict) -> str:
    """방문 카드 등록자 이름 — 영업 담당자 > 온라인 상담자 (시트 실명). 워크플로가 쓰는 '@'는 떼고,
    '-'(미배정)는 빈칸으로 본다. 없으면 ''.

    (2026-10-26 ETC-a1a726: 기타·거래처 '아무나 방문 가능'은 영업 담당자가 '-'라 그 '-'가 이름으로
    잡혀, [정보 수정] 뒤 카드 등록자가 고광일 → '-'로 바뀜.)
    """
    if lead is None:            # dict·판다스 행 둘 다 받음 (행은 'lead or {}'로 쓰면 오류)
        return ''
    for field in ('영업 담당자', '온라인 상담자'):
        v = lead.get(field)
        v = '' if v is None or (isinstance(v, float) and v != v) else str(v).strip().lstrip('@').strip()
        if v and v != '-':
            return v
    return ''


def format_inflow_display(platform: str) -> str:
    """플랫폼(유입 채널) → 카드 헤더/유입 구분 표기.

    - 거래처 → 거래처
    - 소개 → 거래처 (소개)
    - 기타 → 기타
    - 그 외 (홈페이지·카카오톡·채널톡·전화·당근·숨고·큐플레이스·모바일·앱·이메일 등) → 온라인 (X)
    빈값·'-' 은 '-' 반환.
    """
    v = (platform or '').strip()
    if not v or v == '-':
        return '-'
    if v == '거래처':
        return '거래처'
    if v == '소개':
        return '거래처 (소개)'
    if v == '기타':
        return '기타'
    if v == '온라인':   # 플랫폼을 모르는 옛 공사 — '온라인 (온라인)'으로 나오던 것 (2026-10-28)
        return '온라인'
    return f'온라인 ({v})'


def extract_keywords(text: str) -> List[str]:
    """텍스트에서 KEYWORD_VOCAB 매칭. 등장 순서 무관, vocab 순서 유지.

    >>> extract_keywords('천장형, 스탠드 견적 부탁')
    ['천장형', '스탠드']
    >>> extract_keywords('중고 에어컨 매입 + 세척 문의')
    ['중고', '매입', '세척']
    >>> extract_keywords('일반 텍스트')
    []
    """
    if not text:
        return []
    found = []
    for kw in KEYWORD_VOCAB:
        if kw in text and kw not in found:
            found.append(kw)
    return found


def extract_keywords_from_sources(*texts: str) -> str:
    """여러 텍스트에서 키워드 추출, 콤마 join. 시트의 키워드 셀에 그대로 넣을 형태."""
    seen = set()
    result = []
    for t in texts:
        for kw in extract_keywords(t or ''):
            if kw not in seen:
                seen.add(kw)
                result.append(kw)
    return ', '.join(result)


# ─────────────────────────────────────────────────────────────
# 연락처 정규화
# ─────────────────────────────────────────────────────────────
_MOBILE_PREFIXES = ('010', '011', '016', '017', '018', '019')

# 유효 한국 전화번호 자릿수 형태 (하이픈 없는 digits 기준).
# 앞자리 0 복원·정합성 감지 양쪽에서 단일 기준으로 사용.
_VALID_PHONE_RE = re.compile(
    r'^(?:'
    r'01[016789]\d{7,8}'                          # 휴대폰 010/011/016~019
    r'|02\d{7,8}'                                 # 서울 02
    r'|0(?:3[1-3]|4[1-4]|5[1-5]|6[1-4])\d{6,7}'   # 지역번호 031~064
    r'|050\d{7,9}'                                # 평생/안심번호 050
    r'|070\d{8}'                                  # 인터넷전화 070
    r'|080\d{6,8}'                                # 수신자부담 080
    r')$'
)


def is_valid_phone_digits(digits: str) -> bool:
    """하이픈 없는 숫자열이 유효한 한국 전화번호 형태인지."""
    return bool(_VALID_PHONE_RE.match(digits or ''))


def is_valid_phone(raw) -> bool:
    """원본 문자열(하이픈·공백 포함)이 유효 한국 전화번호인지. 빈값·'-' 은 False.

    정합성 체크에서 '값은 있는데 형태가 이상한' 연락처 감지용.
    앞자리 0 탈락·국제표기(+82)는 자동복원 후 판정하므로 True (복원 가능 = 문제 없음).
    """
    return is_valid_phone_digits(canonical_phone_digits(re.sub(r'\D', '', str(raw or ''))))


_PHONE_ONLY_RE = re.compile(r'^[\d\s\-.()+]+$')


# 공개 입력(홈페이지 폼·당근·채널톡 이름·문의)이 그대로 들어가는 자유 글 칸
SHEET_FREE_TEXT_FIELDS = ('고객명', '문의 내용', '상담 내용', '방문 주소', '이메일', '키워드')


def sheet_safe_text(value):
    """시트에 USER_ENTERED 로 쓸 글 — 수식으로 읽힐 수 있는 첫 글자면 앞에 ' 를 붙여 글자로 저장.

    공개 폼의 이름·문의가 '=HYPERLINK(...)' 같은 수식으로 실행돼 시트에 위장 링크·값 오염이 생길 수
    있었음 (2026-10-29 점검). ' 는 시트에 보이지 않음.
    2026-11-13 보안 점검: '-' 로 시작하는 글('-' 한 글자=빈 값 표시는 그대로)과 탭·줄바꿈 시작도 막음.
    글자(str)만 건드림 — 숫자·날짜 문자열('2026.11.13.')은 그대로."""
    if not isinstance(value, str) or not value:
        return value
    if value[0] in _SHEET_FORMULA_LEADS or (value[0] == '-' and value != '-'):
        return "'" + value
    return value


_SHEET_FORMULA_LEADS = ('=', '+', '@', '\t', '\r', '\n')


def slack_esc(text):
    """슬랙 mrkdwn 에 넣을 외부 글 — & < > 만 이스케이프 (채널톡 _slack_esc 와 같은 규칙).

    공개 폼 이름·문의에 '<!channel>' '<https://악성|견적서 확인>' 을 넣으면 리드 봇이 채널 전체 호출이나
    위장 링크를 띄울 수 있었음 (2026-11-13 보안 점검). 슬랙은 &amp; &lt; &gt; 를 원래 글자로 보여 준다."""
    return str(text if text is not None else '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def canvas_md_safe(text) -> str:
    """방문 일정 캔버스(마크다운)에 넣을 고객 글 — 링크·멘션·줄바꿈이 동작하지 않게 (2026-11-14 보안 점검 3차 #3).

    캔버스는 마크다운이라 주소·문의에 '[견적서](https://악성)'·'![](@U123)'·'<https://…|…>' 를 넣으면 위장 링크나
    멘션이 됐다. 링크 문법('](' '![')만 끊고 < > 는 전각으로 — 보통 주소·괄호는 보이는 모양 그대로.
    줄바꿈류(CR·LF·U+0085·U+2028·U+2029)는 새 목록 줄을 만들 수 있어 공백으로."""
    s = re.sub(r'[\r\n\u0085  ]+', ' ', str(text if text is not None else ''))
    s = s.replace('<', '＜').replace('>', '＞')
    s = s.replace('](', '] (').replace('![', '! [')
    return s


def sheet_safe_row(values):
    """행 전체에 sheet_safe_text 적용 — 리드 시트에는 일부러 넣는 수식 칸이 없다 (2026-11-13)."""
    return [sheet_safe_text(v) for v in values]


def tidy_phone_for_sheet(raw):
    """시트에 쓸 연락처 정리 — 번호만 있는 유효 번호면 표준 표기(010-1234-5678)로, 아니면 그대로.

    공백 섞인 번호('010- 4327-1111')가 캔버스1에 그대로 찍히고 JW가 캔버스2로 옮겨 적으면서
    캔버스2 전화 인식이 실패, 담당 DM 누락 (2026-10-26 ETC-587764).
    '-'·'/'·메모·주소·번호 여러 개 등 번호만이 아닌 값과 형태가 이상한 번호는 건드리지 않음.
    """
    if raw is None:
        return raw
    t = str(raw).strip()
    if not t or not _PHONE_ONLY_RE.match(t) or len(re.findall(r'\d', t)) > 13:
        return raw
    if not is_valid_phone(t):
        return raw
    return normalize_phone(t) or raw


_VISIT_DONE_MARK_RE = re.compile(r'·\s*방문 완료\]')
_VISIT_BOOK_MARK_RE = re.compile(r'·\s*방문 예약\]')


def consult_visit_done(consult_text) -> bool:
    """K열 상담 이력 기준 방문 완료 여부 — '방문 완료' 마커가 마지막 '방문 예약' 회차보다 뒤에 있을 때만.

    완료 뒤 재상담으로 새 '방문 예약' 회차가 붙으면 그 방문은 아직 안 끝난 것.
    옛 마커만 보고 완료로 치면 새 방문이 캔버스1에서 빠지고 완료 처리도 막힘 (2026-10-27 L-04129).
    """
    t = str(consult_text or '')
    done = [m.end() for m in _VISIT_DONE_MARK_RE.finditer(t)]
    if not done:
        return False
    book = [m.end() for m in _VISIT_BOOK_MARK_RE.finditer(t)]
    return not book or done[-1] > book[-1]


def restore_leading_zero(digits: str) -> str:
    """스프레드시트 숫자 서식으로 앞자리 0 이 탈락한 번호 복원.

    구글시트 셀이 숫자 서식이면 '01091501411' 입력이 1091501411(앞 0 탈락)로 저장됨.
    0 을 붙였을 때 **유효한 한국 전화번호 형태가 되는 경우에만** 복원 — 애매하면 원본 유지.
    (한국 전화번호는 모두 0 으로 시작하므로, 0 으로 시작 안 하는 것만 복원 대상.)

    >>> restore_leading_zero('1091501411')   # 휴대폰 앞 0 탈락
    '01091501411'
    >>> restore_leading_zero('212345678')    # 서울 02 앞 0 탈락
    '0212345678'
    >>> restore_leading_zero('01091501411')  # 이미 정상
    '01091501411'
    >>> restore_leading_zero('12345')        # 복원해도 유효 아님 → 원본
    '12345'
    """
    if digits and not digits.startswith('0') and is_valid_phone_digits('0' + digits):
        return '0' + digits
    return digits


def _strip_kr_country_code(digits: str) -> str:
    """국제표기 국가번호 82(+82 / 0082) 제거 → 국내 숫자열.

    +82 는 국내번호 앞 0 을 떼고 붙이는 형식(+82 10-9150-1411 = 010-9150-1411).
    82 제거 후 0 을 붙였을 때 유효 번호가 되는 경우에만 제거 (오탐 방지).
    국내번호는 82 로 시작하지 않으므로 안전. 0 복원은 restore_leading_zero 가 담당.
    """
    for prefix in ('0082', '82'):
        if digits.startswith(prefix):
            rest = digits[len(prefix):]
            cand = rest if rest.startswith('0') else '0' + rest
            if is_valid_phone_digits(cand):
                return rest
    return digits


def canonical_phone_digits(digits: str) -> str:
    """숫자열 → 표준 국내 숫자열: 국제표기(82) 제거 + 앞자리 0 복원.

    변환 결과가 유효 번호가 되는 경우만 적용, 아니면 원본 유지.
    유입·표시·매칭·정합성 판정의 단일 정규화 진입점.

    >>> canonical_phone_digits('821091501411')    # +82 휴대폰
    '01091501411'
    >>> canonical_phone_digits('1091501411')      # 앞 0 탈락
    '01091501411'
    >>> canonical_phone_digits('01091501411')     # 이미 정상
    '01091501411'
    """
    return restore_leading_zero(_strip_kr_country_code(digits))


def normalize_phone(raw) -> str:
    """
    한국 전화번호 정규화. 모든 케이스 처리.

    >>> normalize_phone('010-1234-5678')
    '010-1234-5678'
    >>> normalize_phone('01012345678')
    '010-1234-5678'
    >>> normalize_phone('025581105')   # 서울 9자리
    '02-558-1105'
    >>> normalize_phone('0212345678')  # 서울 10자리
    '02-1234-5678'
    >>> normalize_phone('0317771234')  # 지역 10자리
    '031-777-1234'
    >>> normalize_phone('07012345678') # 070 11자리
    '070-1234-5678'
    >>> normalize_phone('+82 10-9150-1411')  # 국제표기
    '010-9150-1411'
    >>> normalize_phone('만료됨')
    ''
    """
    s = str(raw or '').strip()
    if not s or s in ('nan', 'NaN', 'None', '-', '입력되지 않음', '만료됨'):
        return ''

    digits = re.sub(r'\D', '', s)
    digits = canonical_phone_digits(digits)   # 국제표기(+82) 제거 + 앞자리 0 탈락 복원

    # 휴대폰 11자리 (010~019)
    if len(digits) == 11 and digits.startswith(_MOBILE_PREFIXES):
        return f'{digits[:3]}-{digits[3:7]}-{digits[7:]}'

    # 인터넷 전화 070 11자리
    if len(digits) == 11 and digits.startswith('070'):
        return f'{digits[:3]}-{digits[3:7]}-{digits[7:]}'

    # 서울 02
    if digits.startswith('02'):
        if len(digits) == 9:   # 02-XXX-XXXX (옛 국번)
            return f'{digits[:2]}-{digits[2:5]}-{digits[5:]}'
        if len(digits) == 10:  # 02-XXXX-XXXX (신규 국번)
            return f'{digits[:2]}-{digits[2:6]}-{digits[6:]}'

    # 지역번호 (031~064 + 080 등 3자리)
    if len(digits) == 10 and digits.startswith('0'):
        return f'{digits[:3]}-{digits[3:6]}-{digits[6:]}'
    if len(digits) == 11 and digits.startswith('0'):
        return f'{digits[:3]}-{digits[3:7]}-{digits[7:]}'

    return s


# ─────────────────────────────────────────────────────────────
# 한국 주소 추출 (4단계 패턴, 우선순위 순)
# ─────────────────────────────────────────────────────────────
_METRO = '서울|부산|대구|인천|광주|대전|울산|세종'
_PROV = '경기|강원|충북|충남|전북|전남|경북|경남|제주'

# 단지·건물·아파트 브랜드 키워드 (주소 확장용)
_BUILDING = (
    r'(?:아파트|빌딩|타워|오피스텔|상가|건물|단지|마을|클래스원|클래스|센터|'
    r'힐스테이트|자이|푸르지오|아이파크|래미안|롯데캐슬|이편한세상|위브|더샵|'
    r'센트럴파크|역|학교|학원|병원|교회|점포|공장|창고|'
    r'리조트|콘도|호텔|모텔|펜션|게스트하우스|레지던스|'
    r'플라자|몰|마트|시장|타운|파크|가든|스퀘어|허브|컴플렉스|'
    r'프라자|쇼핑몰|백화점|아울렛|마켓|상사|회관|문화회관|체육관)'
)

# 도로명+번지 붙여쓰기 정규화 (2026-08-14 L-03675/L-03678) — 매니저·고객이 도로명과
#   번지를 붙여 입력('동탄반석로172', '상도로 13길4')하면 추출 패턴이 번지를 못 떼내
#   실패·오분리. 세 규칙으로 canonical 스페이싱 복원 (표시·검증 정확도 향상):
_ROAD_GIL_JOIN_RE = re.compile(r'([가-힣]{2,}로)\s+(\d+(?:번|[가나다라마바사아자차카타파하])?안?길)(?=\d|\s|$)')    # 상도로 13길 → 상도로13길, 성현로 135번안길 → 성현로135번안길 (번안길·안길 가족, L-04089)
_ROAD_BEONJI_SPLIT_RE = re.compile(r'([가-힣]{2,}\d*[가-힣]*로)(\d+(?:-\d+)?)(?![가-힣0-9번])')  # 동탄반석로172 → 동탄반석로 172, 향기2로21 → 향기2로 21 (도로명 내부 숫자 허용, L-03828)
_GIL_BEONJI_SPLIT_RE = re.compile(r'(\d+(?:번|[가나다라마바사아자차카타파하])?안?길)(\d+(?:-\d+)?)(?![가-힣0-9])')     # 13길4 → 13길 4
# 도로명/길 + 번지 + 건물명 완전 붙여쓰기 (2026-08-26 L-03806): '가람로124봉명타워'
#   → '가람로 124 봉명타워'. 위 BEONJI/GIL_SPLIT 은 번지 뒤가 한글이면 미분할(로124번길·
#   13길4 도로연속 보호)이라 건물 글루를 못 폄. 도로연속(번?로/길)·번지단위(동/호/층/가)
#   아닌 건물명(2자+ 한글)이 붙었을 때만 양쪽 공백 삽입 → verify 가능해짐(시 미제거·글루 해소).
#   도로와 번지 사이가 띄어진 '시흥대로 399시티렉스'(번지+건물만 붙음)도 같이 분리(2026-10-29 L-04247).
_ROAD_BEONJI_BLDG_SPLIT_RE = re.compile(
    r'([가-힣]{2,}\d*[가-힣]*(?:로|길))\s?(\d+(?:-\d+)?)(?!(?:번|[가나다라마바사아자차카타파하])?안?[로길])(?![동호층가])([가-힣]{2,})')  # 가람로124봉명타워 → 가람로 124 봉명타워. 번안길·안길·가나다길(성현로135번안길·갈현로3나길)은 도로접미라 미분할 (L-03828·L-04089·L-04213)

# 붙여쓴 행정구역 접두 분리 (2026-08-19 L-03741) — '경기도고양시덕양구도내동' →
#   '경기도 고양시 덕양구 도내동'. 시/도(short·full) + 시? + 구/군? + 동/읍/면/리, 각
#   greedy·어간 1~4자('서구'·'우동'·'구로구' 모두 커버). 동 필수 + 2단계 이상 + 매치
#   구간 무공백일 때만 → 이미 띄어쓴 것·도로명·단일 동은 미변경. 붙여쓴 지번주소가
#   ADDRESS_PATTERNS(공백 요구)를 못 타 [추정]으로 빠지던 것 방지.
_ADMIN_PROV = (
    r'(?:서울특별시|부산광역시|대구광역시|인천광역시|광주광역시|대전광역시|울산광역시|'
    r'전남광주통합특별시|광주전남통합특별시|'    # 2026 통합특별시 (L-04297) — 짧은 '전남'·'광주'보다 앞에
    r'세종특별자치시|경기도|강원특별자치도|강원도|충청북도|충청남도|전라북도|전북특별자치도|'
    r'전라남도|경상북도|경상남도|제주특별자치도|서울|부산|대구|인천|광주|대전|울산|세종|'
    r'경기|강원|충북|충남|전북|전남|경북|경남|제주)'
)
_GLUED_ADMIN_RE = re.compile(
    r'(?<![가-힣])(' + _ADMIN_PROV + r')?'
    r'([가-힣]{2,4}시)?([가-힣]{1,4}[구군])?([가-힣]{1,4}[동읍면리])(?=\s|\d|$)'
)


# 숫자 사이 대시류 → 하이픈 (2026-08-25 L-03769) — 갤럭시 등에서 '-' 대신 'ㅡ'(U+3161
#   한글 모음)·en/em대시·全角하이픈·마이너스를 입력하면 번지(2ㅡ9)가 파싱 실패. 숫자
#   사이(공백 허용)에서만 치환 → 일반 텍스트 대시 오변환 방지.
#   2026-11-21 L-04637: 밑줄('878 _9')도 같은 오타 — 숫자 사이 '_' 를 하이픈으로.
_DASH_TO_HYPHEN_RE = re.compile(
    r'(?<=\d)\s*[ㅡ‐‑–—―−－_]\s*(?=\d)'
)

# '동' 을 '종' 으로 친 오타 (2026-11-21 L-04637 '수원시 정자종 878-9'): 자판에서 ㄷ·ㅈ 이
#   붙어 있어 생김. 법정동·리 이름은 '종'으로 끝나지 않으므로, 시·구·군 바로 다음 낱말이
#   '…종' 이고 뒤에 번지가 오면 '…동' 으로 바꾼다. 바꾼 주소도 카카오 확인을 거쳐야 쓰인다.
_DONG_TYPO_RE = re.compile(r'(?<=[가-힣][시구군] )([가-힣]{1,3})종(?=\s*\d)')


# 주소칸에 섞인 평수+상세(주소에서 절단되는 부분) — 문의 내용으로 이동용 (2026-08-25 L-03774)
# 평수 표기 — '25평' 뒤가 한글이 아니거나, '80평형으로'·'30평대'·'50평정도'처럼 평수에 붙는 말일 때
#   (2026-11-23 L-04651: '304호 80평형으로 견적바랍니다' 가 '평형'에서 못 잘려 '304호 80'이 됨).
#   '평택'·'평화' 같은 지명은 앞에 '공백+숫자'가 와야 걸리므로 거의 안 닿지만, 붙는 말만 허용.
PYEONG_AREA = (r'\d+\s*평(?=$|[^가-힣]|형|대|짜리|으로|정도|규모|쯤|내외|이상|이하|이고|이며|이요'
               r'|인데|입니다|이에요|이|에|요)')
_ADDR_OVERFLOW_RE = re.compile(rf'\s({PYEONG_AREA}.*)$')


def extract_address_overflow(address_raw: str) -> str:
    """주소칸 뒤에 붙은 '평수 이후'(문의/상세) 텍스트 반환. 없으면 ''.

    _normalize_road_spacing 이 주소에서 잘라내는 것과 동일 구간을 추출해, 온라인 인입이
    이를 문의 내용으로 옮길 수 있게 함 (버려지지 않도록). 예: '… 25평 인테리어공사시작단계'.
    """
    if not address_raw:
        return ''
    m = _ADDR_OVERFLOW_RE.search(re.sub(r'\s+', ' ', address_raw).strip())
    return m.group(1).strip() if m else ''


# 시 약칭('시' 생략) — 이름+'구'인 실제 구는 없음. '김포구래동'을 '김포구 래동'이 아니라
#   '김포 구래동'으로 나누는 데 사용 (2026-10-26 L-04376). 시도 약칭(광주 등)은 _ADMIN_PROV 가 먼저 잡음.
_CITY_SHORT = frozenset((
    '수원 성남 고양 용인 부천 안산 안양 남양주 화성 평택 의정부 시흥 파주 김포 광명 군포 하남 '
    '오산 이천 안성 의왕 양주 구리 포천 동두천 과천 여주 춘천 원주 강릉 동해 태백 속초 삼척 '
    '청주 충주 제천 천안 공주 보령 아산 서산 논산 계룡 당진 전주 군산 익산 정읍 남원 김제 '
    '목포 여수 순천 나주 광양 포항 경주 김천 안동 구미 영주 영천 상주 문경 경산 창원 진주 '
    '통영 사천 김해 밀양 거제 양산 서귀포').split())


def _unglue_admin_prefix(s: str) -> str:
    def _repl(m):
        seg = m.group(0)
        if not seg or ' ' in seg:
            return seg
        prov, city, gu, dong = m.groups()
        # 실제 시 이름일 때만 시로 본다 (2026-11-25 L-04692 '201호 한라시그마밸리' 가
        #   '한라시'+'그마밸리'(…리)로 잘려 '한라시 그마밸리'가 됨). 건물명 속 '…시' 는 그대로.
        if city and city[:-1] not in _CITY_SHORT and city[:-1] not in ('제주', '광주', '세종'):
            return seg
        if not prov and not city and gu and gu.endswith('구') and gu[:-1] in _CITY_SHORT:
            return f'{gu[:-1]} 구{dong}'      # 김포구래동 → 김포 구래동
        parts = [g for g in m.groups() if g]
        if len(parts) < 2:                    # 최소 2단계(동 포함) — 단일 동 미변경
            return seg
        return ' '.join(parts)
    return _GLUED_ADMIN_RE.sub(_repl, s)


def _normalize_road_spacing(s: str) -> str:
    """도로명+번지 붙여쓰기 → canonical 스페이싱. 도로세그먼트(N길/번길)는 보존.

    가드: '언주로107길'(로+숫자+길)은 도로명 일부라 분리 안 함(뒤 '번/한글/숫자'
    lookahead). '봉은사로 26길'→'봉은사로26길'(canonical 조인)은 결과 동일(무해).
    """
    if not s:
        return s
    # 폭 0 문자 제거 (2026-10-29 L-04167): 카드의 변경 강조용 word joiner(⁠)가 직원이
    #   카드 주소를 복사해 붙일 때 같이 들어와 시트 방문 주소 끝에 숨은 문자로 저장됨.
    s = re.sub(r'[​-‍⁠﻿]', '', s)
    s = _DASH_TO_HYPHEN_RE.sub('-', s)        # 숫자 사이 대시류(ㅡ 등) → '-' (L-03769)
    s = _DONG_TYPO_RE.sub(r'\1동', s)         # '정자종 878' → '정자동 878' (L-04637)
    # 영문 층 표기 → 한글 (2026-10-07 L-04193): '도산대로 428 10F' 의 '10F' 를 층으로 못
    #   알아봐 '10'만 번지 뒤 숫자로 잡히고 검증에서 떨어져 층 정보 유실. 'NF'→'N층',
    #   'BNF'→'지하N층'. 앞이 영숫자(번지·'A10F' 등)·뒤가 영문이면 미대상.
    s = re.sub(r'(?<![A-Za-z0-9-])[Bb](\d{1,3})\s*[Ff](?![A-Za-z])', r'지하\1층', s)
    s = re.sub(r'(?<![A-Za-z0-9-])(\d{1,3})\s*[Ff](?![A-Za-z])', r'\1층', s)
    # 단독 'B2'(층·F 없이 지하층만 표기) → '지하2층' (2026-10-29 ETC-b30611: '…퍼스트 B2'
    #   의 B2 를 층으로 못 알아봐 변환에서 유실). 앞이 공백·처음, 뒤가 공백·끝·구두점일 때만
    #   ('B2B'·'B-104호'·'B2블록'·'B201호' 미대상).
    s = re.sub(r'(?:(?<=\s)|^)[Bb]([1-9])(?=\s|$|[,.)])', r'지하\1층', s)
    # 'B1층'(B + 층) 도 같은 표기로 통일 (2026-10-29 L-04244 '삼하빌딩 B1층 101호').
    s = re.sub(r'(?:(?<=\s)|^)[Bb]([1-9])층', r'지하\1층', s)
    # 평수(면적) 이후는 상세/문의라 절단 (2026-08-25 L-03774): '…2층 25평 인테리어공사
    #   시작단계' → '…2층'. 공백+숫자+평(뒤 한글 아님) 부터 줄 끝까지 제거. '평택로'·
    #   '평화빌딩'(앞 공백+숫자 없음)은 미매치. 문의 내용은 별도 필드라 영향 없음.
    s = re.sub(rf'\s{PYEONG_AREA}.*$', '', s)
    s = _unglue_admin_prefix(s)               # 붙여쓴 행정구역 분리 (L-03741)
    s = _ROAD_GIL_JOIN_RE.sub(r'\1\2', s)
    # 완전 붙여쓰기(로+번지+건물)를 BEONJI_SPLIT 보다 먼저 — 안 그러면 BEONJI_SPLIT 가
    #   백트래킹으로 '가람로 124-5봉명타워'처럼 번지만 떼고 건물을 남김 (L-03806).
    s = _ROAD_BEONJI_BLDG_SPLIT_RE.sub(r'\1 \2 \3', s)  # 가람로124봉명타워 → 가람로 124 봉명타워
    s = _ROAD_BEONJI_SPLIT_RE.sub(r'\1 \2', s)
    s = _GIL_BEONJI_SPLIT_RE.sub(r'\1 \2', s)
    return s


# 종료 키워드 (이 단어 만나기 직전까지 주소로 확장)
_STOP_WORDS = [
    '설치', '공간', '면적', '평수', '평형', '신축', '상담', '견적',
    '문의', '연락', '전화', '예정입니다', '있습니다', '합니다', '드립니다',
    '부탁', '바랍니다', '필요합니다', '희망', '원합니다', '에어컨',
    '냉난방', '냉방', '시스템', '제품',
    # 제품 형태 (2026-11-23 L-04077 '102호 중고 천장형 18평형…' — 평수 절단 뒤 남음)
    '천장형', '스탠드형', '벽걸이', '중고 ',
]


def _mask_stop_exempt(s: str) -> str:
    """종료 키워드 검색용 사본 — 상호 꼬리로 쓰인 '시스템즈/시스템스'의 '시스템'을 같은
    길이 기호로 가려 절단 안 되게 한다(위치 보존). 2026-11-10 L-04529 '8층 파트리지시스템즈'가
    '시스템'에서 잘려 '파트리지 파트리지시스템즈'로 겹침. '시스템에어컨'·'시스템 설치'는 그대로 절단.
    """
    return re.sub(r'시스템(?=[즈스])', '___', s)


# '전화' 추가 (2026-07-30): '구로구 고척동 전화연락 부탁드립니다' 에서 '연락'만
#   잘리고 남은 '전화' 가 상호 fallback 으로 주소에 흡수되던 leak (G5). '전화'
#   substring 이 '전화연락/전화주세요/전화번호' 모두 앞에서 차단.

# 'N가' 법정동(을지로3가·종로5가·성수동2가·명륜4가) 지원 (2026-10-12): 기존엔 위치 토큰이
#   동/로/길로만 끝나 '을지로3가 12'를 '을지로3'까지만 읽고 '가 12'(지번)를 버렸고, 끝 조사
#   정리도 '3가'의 '가'를 조사로 잘랐음. 각 패턴에 숫자 뒤 '가'를 허용, 조사 '가'는 숫자 뒤 제외.
# 'XX리 + 번지'(읍·면 아래 리 지번) 지원 (2026-10-29 L-04077 '오남읍 양자리 661-3'에서 번지
#   유실). '리' 뒤에 숫자가 올 때만 위치 토큰('자리'·'우리' 같은 일반어 오인 방지).
ADDRESS_PATTERNS = [
    # 1. 풀 주소: 광역시 + 시/군/구 + 동/로/길 + 번지 + (괄호) + 단지명 + 동/호/층
    (
        rf'((?:{_METRO})(?:특별시|광역시|특별자치시)?'
        r'\s*[가-힣]+(?:시|군|구)'
        r'\s+[가-힣\d]+(?:동|읍|면|로|길|번지|번길|(?<=\d)가|리(?=\s*\d))'
        r'(?:\s*\d+(?:-\d+)?(?:(?:번지|번길|호)(?![~∼])|(?![\d가-힣~∼-])))*'
        r'(?:\s*\([가-힣\d\s/]+\))?'                # (불로동) 같은 괄호
        rf'(?:\s+[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING})?'  # 신검단중앙역우미린클래스원
        r'(?:\s+[가-힣\d]+(?:동|호|층|번지|번길|관|블록|블럭))?'  # 상가동 2층
        r'(?:\s+\d+(?:호|층|동|번지)?)?'  # 추가 숫자
        r')',
        'level1',
    ),
    # 2. 도 단위 풀 주소 (동일 확장)
    (
        rf'((?:{_PROV})(?:특별자치도|도)?'
        r'\s*[가-힣]+(?:시|군)'
        r'(?:\s+[가-힣]+(?:구|읍|면))?'
        r'\s+[가-힣\d]+(?:동|읍|면|로|길|번지|번길|(?<=\d)가|리(?=\s*\d))'
        r'(?:\s*\d+(?:-\d+)?(?:(?:번지|번길|호)(?![~∼])|(?![\d가-힣~∼-])))*'
        r'(?:\s*\([가-힣\d\s/]+\))?'
        rf'(?:\s+[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING})?'
        r'(?:\s+[가-힣\d]+(?:동|호|층|번지|번길|관|블록|블럭))?'
        r'(?:\s+\d+(?:호|층|동|번지)?)?'
        r')',
        'level2',
    ),
    # 3. 약식: 구/시 + 동 + 번지/로 + 단지/동·호
    #    (선택) {시} + {구|읍|면} 두 단계 행정구역 (예: "화성시 만세구")
    #    2026-07-13: 도로명 `로` 뒤 `지하NNN` 형식 지원 — 지하상가 주소
    #    (예: "강남구 학동로 지하102"). 기존은 `로\s*\d+` 만 매치해서 앞의
    #    "학동" 을 동 이름으로 오인식 → 도로명 놓침.
    (
        r'([가-힣]{1,5}(?:구|시|군)'
        r'(?:\s+[가-힣]{1,5}(?:구|읍|면))?'
        r'\s+[가-힣\d]+(?:(?<=\d)가|동\d*|읍|면|리(?=\s*\d)|로\s*(?:지하\s*)?\d+(?:번길)?|길)'
        r'(?:\s*\d+(?:-\d+)?(?:(?:번지|번길|호)(?![~∼])|(?![\d가-힣~∼-])))*'
        r'(?:\s*\([가-힣\d\s/]+\))?'
        rf'(?:\s+[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING})?'
        r'(?:\s+[가-힣\d]+(?:동|호|층))?'
        r')',
        'level3',
    ),
    # 3b. 구/시 + 단지명만 (동/로 생략) — 예: "광진구 광장힐스테이트 아파트"
    (
        rf'([가-힣]{{1,5}}(?:구|시|군)\s+[가-힣\dA-Za-z]{{1,30}}\s*{_BUILDING}'
        r'(?:\s+[가-힣\d]+(?:동|호|층))?'
        r')',
        'level3b',
    ),
    # 4. 단축: 구/시 + 동 (+ 단지)
    (
        rf'([가-힣]{{1,5}}(?:구|시|군)\s+[가-힣]+(?:[동로]\d+가|동\d*)'
        rf'(?:\s+[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING})?'
        r')',
        'level4',
    ),
    # 5. 광역 + 지역 + (구/시/군/동) — 명시적
    (
        rf'((?:{_METRO}|{_PROV})\s+[가-힣]+(?:구|시|군|동)'
        rf'(?:\s+[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING})?'
        r')',
        'level5',
    ),
    # 6. 시/도 + 짧은 지역명 + 위치 컨텍스트
    # "인근/근처/주변/일대/부근/앞" 같은 위치 보조 키워드도 컨텍스트로 인정
    # 예: "서울 삼성역 인근 사무실"
    (
        rf'((?:{_METRO}|{_PROV})\s+[가-힣]{{2,5}})'
        r'(?=\s*(?:에\s*(?:위치|있는|자리|소재|사는|거주)|'
        r'\s+(?:사무실|학원|상가|건물|매장|점포|업소|병원|학교|회사|공장|창고|아파트|빌딩|타워|마을|단지|오피스)|'
        r'\s+(?:인근|근처|주변|일대|부근|앞)))',
        'level6',
    ),
    # 7. 행정구역 누락 지번 — "신사동648-23", "삼성동 123-45" (시·구 없이 동 + 번지)
    # 동 뒤에 번지번호가 강제로 와야 매칭 → "운동", "활동" 등 일반 단어 오인 차단
    (
        r'([가-힣]{2,}(?:[동로]\d+가|동|리)\s*\d+(?:-\d+)?)',
        'level7',
    ),
]


# 추출 주소 끝점에서 확장 가능한 토큰 패턴 (괄호/단지/동·호·층/숫자)
# 주의: re.compile(...).match(s, pos)에서 pos > 0일 때 '^' 앵커는 매칭 실패하므로 사용 X
_EXTEND_TOKEN_RE = re.compile(
    rf'\s*((?:\([가-힣\d\s/]+\)'                       # (불로동)
    r'|-\d+(?:-\d+)?(?:호|층|동|번지)?'                # -105 / -105-1 / -105호 (지번 보충)
    rf'|[가-힣\dA-Za-z]{{1,30}}?\s*{_BUILDING}'             # 그로브리조트 / 신검단중앙역우미린클래스원 (lazy로 _BUILDING 우선 매칭)
    rf'|{_BUILDING}'                                       # 단독 _BUILDING (예: " 아파트")
    r'|[가-힣\d]+(?:동|호|층|번지|번길|블록|블럭)'      # 상가동 / 2층
    r'|\d+관'                                             # 2관 (건물 동 표기) — '관'은 숫자
    #   뒤에서만 유닛. '전파관리소·미술관·체육관' 등 단어 끝 '관'을 유닛으로 오인해
    #   '중앙전파관 리소'처럼 쪼개던 버그 방지 (L-03638). 한글+관 건물명은 상호 fallback 유지.
    r'|(?:동|호|층|번지|번길|블록|블럭)\d*'                # 단독 동/호/층 (예: "동", "층")
    r'|\d+(?:호|층|동|번지|차)(?![~∼가-힣])'          # 숫자+유닛 ('7차'=건물 차수)
    r'|\d+(?![\d가-힣~∼])'                             # 숫자 — 단, 층 범위 '8~9층'의 앞
    #   숫자는 번지로 grab 금지(2026-09-29 L-04115: '36 8~9층'→'36 8' 오파싱 + enrich 재부착
    #   중복 방지). ADDRESS_PATTERNS 번지 반복 그룹도 동일 가드.
    #   숫자 바로 뒤 한글(유닛 외)이면 이름 일부라 쪼개지 않음 (2026-10-15 L-04261:
    #   '10전투비행단' → '10 전투비행단'). 상호 fallback 이 숫자 시작 이름을 받음.
    r')\s*)',
)


def _extend_address(text: str, base_addr: str, end_offset: int) -> str:
    """
    매칭된 base_addr 끝점에서 추가 토큰(괄호/단지명/동·호·층)을 더 확장.

    종료 조건:
    - 종료 키워드 (_STOP_WORDS) 만남
    - 마침표·줄바꿈·쉼표
    - 80자 초과
    - 더 이상 확장 가능한 토큰 없음
    """
    rest = text[end_offset:end_offset + 80]
    # 종료 키워드 위치
    stop_pos = len(rest)
    _rest_s = _mask_stop_exempt(rest)
    for sw in _STOP_WORDS:
        p = _rest_s.find(sw)
        if 0 <= p < stop_pos:
            stop_pos = p
    # 줄바꿈·쉼표 위치 (마침표는 제외 — "20-16.  1층 일미리금계찜닭" 처럼
    # 매니저가 번지 뒤 마침표 찍고 상세정보 이어붙이는 케이스가 흔함.
    # 2026-07-13 L-03201 관측)
    for ch in ',\n。、':
        p = rest.find(ch)
        if 0 <= p < stop_pos:
            stop_pos = p
    rest = rest[:stop_pos]
    # 마침표를 공백으로 치환 — _EXTEND_TOKEN_RE 첫 그룹이 `\s*` 로 시작해서
    # 마침표를 skip 못 하므로 (2026-07-13 L-03201).
    rest = rest.replace('.', ' ')

    # 확장 가능한 토큰을 한 번에 하나씩 추가
    extended_tail = ''
    pos = 0
    while pos < len(rest):
        m = _EXTEND_TOKEN_RE.match(rest, pos)
        if not m:
            break
        extended_tail += m.group(0)
        pos = m.end()

    # 마지막 fallback — 남은 텍스트에 짧은 한글 명사(상호 후보) 1개만 추가.
    # 매니저는 슬랙 카드 상단 방문 주소만 보므로 상호도 함께 붙어야 방문지 파악 가능
    # (2026-07-13 L-03207 소각커피 / L-03201 일미리금계찜닭 관측).
    # 조건:
    #   - _STOP_WORDS 는 이미 rest 자체 잘라놨으므로 별도 필터 불필요
    #   - 최소 2자 (한글 시작) — 조사·오탈자 회귀 방지
    if pos < len(rest):
        m_shop = re.match(
            r'\s*([가-힣][가-힣A-Za-z0-9]{1,15})(?=\s|$|[.,])',
            rest[pos:],
        )
        # 숫자로 시작하는 이름('10전투비행단'·'3공장') — 날짜·수량·면적 표현은 제외 (L-04261)
        if not m_shop:
            m_shop = re.match(
                r'\s*(\d{1,4}(?!(?:월|일|시|분|년|평|차례|번째|층|호|동|번지|관)'
                r'(?:[가-힣]|\s|$))[가-힣][가-힣A-Za-z0-9]{1,14})(?=\s|$|[.,])',
                rest[pos:],
            )
        # 상호 아닌 설명어는 제외 (2026-10-29 L-04077 '…102호 중고 천장형'의 '중고' 부착)
        if m_shop and m_shop.group(1) not in ('중고', '신규', '기존', '근처', '인근', '부근', '주변'):
            extended_tail += ' ' + m_shop.group(1)

    if extended_tail:
        # base와 extension 사이 공백은 extension의 leading space로 처리
        # (강제 추가하면 "상가" + " " + "동" = "상가 동" 되는 문제)
        return (base_addr + extended_tail).strip()
    return base_addr


def extract_korean_address(text: str) -> Optional[Tuple[str, str]]:
    """
    텍스트에서 한국 주소 추출. 7단계 정규식 + 종료 키워드 fallback 확장.

    Returns:
        (주소, 신뢰도_레벨) 튜플 또는 None
        레벨: 'level1' (최고) ~ 'level7' (추정)

    >>> extract_korean_address('양천구 신정3동')[0]
    '양천구 신정3동'
    >>> extract_korean_address('서울 강남에 위치한 사무실')[0]
    '서울 강남'
    >>> r = extract_korean_address('인천 서구 금정로 11 (불로동) 신검단중앙역우미린클래스원 상가동 2층 건물 중 2층에 설치 예정입니다.')
    >>> '신검단중앙역우미린클래스원' in r[0]
    True
    >>> extract_korean_address('일반 텍스트만 있음') is None
    True
    """
    if not text or not text.strip():
        return None

    # 도로명+번지 붙여쓰기 정규화 (L-03675/L-03678) — 매니저 워크플로 입력이 붙여쓴
    #   케이스 자동 복원. 대부분의 방문 주소는 매니저가 워크플로로 입력하므로 중요.
    text = _normalize_road_spacing(text)

    for pattern, level in ADDRESS_PATTERNS:
        m = re.search(pattern, text)
        if m:
            addr = m.group(1)
            addr = re.sub(r'\s+', ' ', addr).strip()

            # 끝의 조사 정리 — 단, "상가"의 "가" 같은 명사 일부 제거 방지
            # 마지막 단어가 3자 이상일 때만 조사 제거 시도
            words = addr.split()
            if words:
                last_word = words[-1]
                # 단어가 원문에서 계속 이어지면(뒤가 글자) 조사 아님, '마을'의 '을'도 조사 아님
                #   (2026-10-29 L-03686 '봇들마을이지더원' → '봇들마이지더원'으로 잘려 검증 실패)
                _next = text[m.end():m.end() + 1]
                if len(last_word) >= 3 and not re.match(r'[가-힣A-Za-z0-9]', _next):
                    cleaned_last = re.sub(r'(에|에서|(?<!마)을|를|이|(?<!\d)가|은|는)$', '', last_word)
                    if len(cleaned_last) >= 2:
                        words[-1] = cleaned_last
                        addr = ' '.join(words)

            # 옵션 B: 정규식 매칭 끝점에서 종료 키워드까지 추가 확장
            extended = _extend_address(text, addr, m.end())
            extended = re.sub(r'\s+', ' ', extended).strip()

            # 계획 중 장소 표시 '(예정)'·'예정지' 보존 (2026-09-21 L-04066): ADDRESS_PATTERNS·
            #   _extend 는 끝의 괄호 노트 '(예정)'(미개업 장소, [[project_lead_address_normalization]]
            #   _mark_planned L-03600 대상)을 주소 패턴 밖이라 떨궈, 검증돼도 '변환'에서
            #   (예정)이 사라지던 갭. 원문에 **명시적** 계획표시가 있고 결과에 없으면 되살림
            #   → resolve_address 의 _mark_planned 가 'X (예정)' 로 정규화. '설치 예정'(동사구,
            #   괄호·'지' 없음)은 미대상(검증 tail 절단 대상 유지).
            if ('예정' not in extended
                    and (re.search(r'\(\s*예정\s*\)', text) or '예정지' in text)):
                extended = f'{extended} (예정)'

            if len(extended) >= 4:
                return (extended, level)
    return None


# ─────────────────────────────────────────────────────────────
# 텍스트 정리
# ─────────────────────────────────────────────────────────────
def clean_multiline(text: str, sep: str = ', ') -> str:
    """
    텍스트의 연속 공백·줄바꿈을 콤마로 통일.

    >>> clean_multiline('천장형\\n스탠드')
    '천장형, 스탠드'
    >>> clean_multiline('A\\n\\nB\\n  C')
    'A, B, C'
    """
    if not text:
        return ''
    # 연속 공백/줄바꿈 → 단일 \n
    text = re.sub(r'[ \t]*\n[\s]*', '\n', text)
    # 각 줄 trim
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    return sep.join(lines)


ADDRESS_MISSING_LABEL = '주소 미입력'


def is_blank_address(addr) -> bool:
    """주소가 실질적으로 비었는지 판정.

    빈 문자열, '-', 빈 괄호 '()' / '( )', 구두점·괄호·공백만 남는 경우 True.
    고객이 홈페이지 폼 주소란을 안 채우면 resolver 가 '()' 를 남기는 케이스 대응.

    >>> is_blank_address('')
    True
    >>> is_blank_address('()')
    True
    >>> is_blank_address('-')
    True
    >>> is_blank_address('금천구 가산디지털2로 14')
    False
    """
    core = re.sub(r'[\s()（）\[\]{}.,·\-]', '', str(addr or ''))
    return not core


# ─────────────────────────────────────────────────────────────
# 홈페이지 유입 출처(UTM) 마커 (2026-10-02 당근 웹전환 캠페인)
# ─────────────────────────────────────────────────────────────
# 아임웹 폼의 숨은 '유입경로' 필드에 바디 JS 가 "utm_source/utm_campaign/utm_content"
# (예: "daangn/web_install/A") 를 채워 보냄 → 파서가 정규화해 문의 내용에
# `[유입:당근/web_install/A]` 한 줄 마커로 영속화(시트 '문의 내용'에서 필터 가능).
# [세척] 마커가 있으면 그 다음 줄에 붙음(세척 감지는 startswith('[세척]') 이라 순서 유지).
INFLOW_SOURCE_ALIASES = {
    'daangn': '당근', 'karrot': '당근', 'danggeun': '당근', '당근': '당근',
    'google': '구글', 'googleads': '구글', 'adwords': '구글', '구글': '구글',
    'naver': '네이버', '네이버': '네이버',
    'kakao': '카카오', '카카오': '카카오',
    'instagram': '인스타', 'ig': '인스타',
    'facebook': '페이스북', 'fb': '페이스북', 'meta': '메타',
    'youtube': '유튜브',
    # AI 검색 답변의 링크 — ChatGPT 는 링크에 utm_source=chatgpt.com 을 붙임 (2026-10-19, L-04289 첫 사례)
    #   카드 표기 'ChatGPT 검색'(2026-10-27 사장님: 유료 'ChatGPT 광고'와 구분). 옛 마커 '[유입:ChatGPT]'도 'chatgpt' 별칭으로 같은 이름.
    'chatgpt.com': 'ChatGPT 검색', 'chat.openai.com': 'ChatGPT 검색', 'chatgpt': 'ChatGPT 검색', 'openai': 'ChatGPT 검색',
    # ChatGPT 유료 광고(2026-10-26~) — 광고 추적 매개변수 utm_source=chatgpt_ads 로 자연 유입(chatgpt.com)과 구분
    'chatgpt_ads': 'ChatGPT 광고', 'openai_ads': 'ChatGPT 광고',
    'perplexity.ai': 'Perplexity', 'www.perplexity.ai': 'Perplexity', 'perplexity': 'Perplexity',
    'gemini.google.com': 'Gemini', 'gemini': 'Gemini',
    'claude.ai': 'Claude', 'copilot.microsoft.com': 'Copilot', 'copilot': 'Copilot',
}


def _inflow_source_label(src: str) -> str:
    """마커 source 칸 → 표기명. 옛 마커(별칭 추가 전 원값 저장, 예 'chatgpt.com')도 같은 이름으로."""
    s = str(src or '').strip()
    return INFLOW_SOURCE_ALIASES.get(s.lower(), s)


# 광고 표시(utm·n_keyword·gclid) 없이 들어온 방문 (2026-10-27 L-04391 계기) — 바디 JS 가
#   첫 진입 직전 사이트 도메인을 'ref/<도메인>', 그것도 없으면 'direct' 로 보냄.
#   마커엔 원값을 남기고(분석용) 카드엔 아래 이름으로. 앞에서부터 처음 맞는 규칙.
INFLOW_DIRECT_LABEL = '직접 방문 등'   # 주소 입력·즐겨찾기 + 이전 주소를 안 넘기는 앱 안 브라우저
_REFERRER_RULES = (
    (re.compile(r'(^|\.)search\.naver\.com$'), '네이버 검색'),
    (re.compile(r'(^|\.)blog\.naver\.com$'), '네이버 블로그'),
    (re.compile(r'(^|\.)cafe\.naver\.com$'), '네이버 카페'),
    (re.compile(r'(^|\.)(map|place)\.naver\.com$'), '네이버 지도'),
    (re.compile(r'(^|\.)naver\.com$'), '네이버'),
    (re.compile(r'(^|\.)google\.[a-z.]+$'), '구글 검색'),
    (re.compile(r'(^|\.)search\.daum\.net$'), '다음 검색'),
    (re.compile(r'(^|\.)daum\.net$'), '다음'),
    (re.compile(r'(^|\.)map\.kakao\.com$'), '카카오맵'),
    (re.compile(r'(^|\.)bing\.com$'), 'Bing 검색'),
    (re.compile(r'(^|\.)youtube\.com$'), '유튜브'),
    (re.compile(r'(^|\.)instagram\.com$'), '인스타'),
    (re.compile(r'(^|\.)facebook\.com$'), '페이스북'),
)


def referrer_label(host: str) -> str:
    """이전 사이트 도메인 → 채널 이름. 모르는 곳은 도메인 그대로(www. 뗌).

    >>> referrer_label('m.search.naver.com')
    '네이버 검색'
    >>> referrer_label('www.google.co.kr')
    '구글 검색'
    >>> referrer_label('chatgpt.com')
    'ChatGPT 검색'
    >>> referrer_label('www.example.co.kr')
    'example.co.kr'
    """
    h = str(host or '').strip().lower()
    if not h:
        return INFLOW_DIRECT_LABEL
    if h in INFLOW_SOURCE_ALIASES:
        return INFLOW_SOURCE_ALIASES[h]
    for rx, label in _REFERRER_RULES:
        if rx.search(h):
            return label
    return h[4:] if h.startswith('www.') else h


def _inflow_channel(parts) -> str:
    """마커 칸 목록 → 채널 이름 (광고 source 별칭 / ref·direct 는 도메인 이름)."""
    src = parts[0] if parts else ''
    if src == 'direct':
        return INFLOW_DIRECT_LABEL
    if src == 'ref':
        return referrer_label(parts[1] if len(parts) > 1 else '')
    return _inflow_source_label(src)
INFLOW_MARKER_RE = re.compile(r'^[ \t]*\[유입:([^\]\r\n]*)\][ \t]*(?:\r?\n|$)', re.MULTILINE)
_INFLOW_PART_MAX = 30


def _sanitize_inflow_part(part: str) -> str:
    """UTM 값 한 조각 정리 — 외부 입력(URL)이라 허용 문자만 남기고 길이 제한."""
    s = re.sub(r'[^0-9A-Za-z가-힣_\-.]', '', str(part or '').strip())
    return s[:_INFLOW_PART_MAX]


def normalize_inflow(raw: str) -> str:
    """숨은 필드 원값 → 마커 본문. 'daangn/web_install/A' → '당근/web_install/A'.

    자리(source/campaign/content/소재ID) 유지: 중간 빈 칸은 '-', 끝쪽 빈 칸은 생략.
    4번째 칸 = 네이버 소재 ID(n_ad, 2026-10-06 소재 A/B 테스트용) — 카드엔 안 보이고 시트 분석용.
    source 는 별칭 사전으로 한글화(모르면 원값). 전부 비면 ''.

    >>> normalize_inflow('daangn/web_install/A')
    '당근/web_install/A'
    >>> normalize_inflow('daangn//A')
    '당근/-/A'
    >>> normalize_inflow('naver//')
    '네이버'
    >>> normalize_inflow(' / / ')
    ''
    >>> normalize_inflow('naver/냉난방기설치/냉난방기설치업체/nad-a001-01-000000593496019')
    '네이버/냉난방기설치/냉난방기설치업체/nad-a001-01-000000593496019'
    """
    parts = re.split(r'[/|]', str(raw or '').strip())[:4]
    out = []
    for i, p in enumerate(parts):
        s = _sanitize_inflow_part(p)
        if s and i == 0:
            s = INFLOW_SOURCE_ALIASES.get(s.lower(), s)
        out.append(s or '-')
    while out and out[-1] == '-':
        out.pop()
    return '/'.join(out)


def split_inflow_marker(text: str) -> Tuple[str, str]:
    r"""문의 내용에서 [유입:...] 마커 분리 → (마커 본문, 마커 제거한 내용).

    >>> split_inflow_marker('[세척]\n[유입:당근/web_install/A]\n견적 문의')
    ('당근/web_install/A', '[세척]\n견적 문의')
    """
    s = str(text or '')
    m = INFLOW_MARKER_RE.search(s)
    if not m:
        return '', s
    return m.group(1).strip(), INFLOW_MARKER_RE.sub('', s, count=1)


def format_inflow_short(inflow: str) -> str:
    """마커 본문 → 카드 제목용 짧은 표기(채널 + 소재). 소재 없으면 캠페인.

    >>> format_inflow_short('당근/web_install/A')
    '당근 A'
    >>> format_inflow_short('네이버/brand')
    '네이버 brand'
    >>> format_inflow_short('구글')
    '구글'
    >>> format_inflow_short('chatgpt.com')
    'ChatGPT 검색'
    >>> format_inflow_short('ref/search.naver.com')
    '네이버 검색'
    """
    parts = [p.strip() for p in str(inflow or '').split('/')]
    parts = [p if p != '-' else '' for p in parts] + ['', '', '']
    if parts[0] in ('ref', 'direct'):
        return _inflow_channel(parts)
    src, cmp, cnt = _inflow_source_label(parts[0]), parts[1], parts[2]
    if not src:
        return ''
    tail = cnt or cmp
    return f'{src} {tail}' if tail else src


def format_inflow_source(inflow: str) -> str:
    """마커 본문 → 채널명만 (카드 제목 괄호용). '네이버/천장형에어컨/…' → '네이버', 'chatgpt.com' → 'ChatGPT 검색',
    'ref/m.search.naver.com' → '네이버 검색', 'direct' → '직접 방문 등'."""
    s = str(inflow or '').strip()
    return _inflow_channel(s.split('/')) if s else ''


# 당근 리드폼 소재 ID → 카드 표기 이름 (2026-10-06). 당근 자동연동 시트 '소재 ID' 칸 값.
#   서버엔 당근 광고 API 가 없어 정적 매핑 — 새 소재를 만들면 여기 추가(없으면 'ID …끝6자리').
#   당근 광고 관리 화면 '소재 이름'과 동일하게 유지(2026-10-06 사장님 정리): 자동N=전환수 최대화 그룹,
#   수동N=수동입찰 그룹(같은 번호=같은 문구), 홈피A~C=홈페이지 전환 캠페인(UTM A/B/C, 리드폼 아님).
KARROT_MATERIAL_NAMES = {
    # 리드폼 캠페인(6/11~) / 광고그룹_리드폼_수동 입찰 (특정 타겟) = 실제 전환수 최대화
    '1781143078983516000': '자동1 무료방문견적 (읍면동)',
    '1781143326930907000': '자동2 무료방문견적 (시군구)',
    '1781143078913516000': '자동3 설치비용 견적',
    '1781143078942516000': '자동4 여름 전 설치',
    '1791256379108267000': '자동5 난방준비 (읍면동)',        # 2026-10-06 추가
    '1791256379108267001': '자동6 신품중고 비교 (읍면동)',   # 2026-10-06 추가(홈피A와 같은 문구·이미지)
    # 같은 캠페인 / 리드폼 전환 광고 (수동) = 수동 700원
    '1787591723962696000': '수동1 무료방문견적 (읍면동)',
    '1787592191803713000': '수동2 에어컨 견적 받으실 분 (읍면동)',
    '1792647807394491000': '수동3 신품중고 비교 (읍면동)',  # 2026-10-22 추가(자동6과 같은 문구·이미지 → 수동 vs 자동 비교)
    '1794182816387836000': '수동4 교체 무료견적 (읍면동)',  # 2026-11-09 추가(교체 문안 → 11/23 수동3과 비교)
    # 옛 계정 3521691 (2026-10-20 잘못 충전돼 재집행 — 이 계정 리드폼은 자동연동 시트 밖이라 수동 등록)
    '1774231191068053002': '[옛계정] 상가 신품중고 비교',
    '1774231191068053000': '[옛계정] 상가 설치 비용',
    '1774231191068053001': '[옛계정] 공장 병원 견적',
    '1774231191068053003': '[옛계정] 사무실 에어컨 (더워지기 전)',
    '1774483538084425000': '[옛계정] 무료방문견적 (읍면동)',
    '1773989610462319000': '[옛계정] 여름 전 설치',
    '1773984688517319001': '[옛계정] 무료방문견적 (시군구)',
    '1768794426087866000': '[옛계정] 무료방문견적 (시군구) 원본',
    '1765954590946028000': '[옛계정] 무료방문견적 (시군구) 12월',
    '1765938968062635000': '[옛계정] 업체 찾나요 (시군구)',
    # 6/10 옛 캠페인 (꺼짐 — 과거 리드 표기용, 당근 화면 이름은 원문 그대로)
    '1781066222262253000': '[종료] 무료방문견적 (읍면동)',
    '1781066222272253000': '[종료] 설치비용 견적',
    '1781068395714186000': '[종료] 여름 전 설치',
    '1781068887256983000': '[종료] 사무실 에어컨',
}

# 당근 '홈페이지' 캠페인 랜딩 UTM(utm_campaign/utm_content) → 당근 화면 소재 이름 (2026-10-06).
#   [유입:당근/web_install/A] 처럼 들어옴. 새 홈피 소재를 만들면 여기 추가(없으면 'web_install E' 원문).
KARROT_HOMEPAGE_NAMES = {
    ('web_install', 'A'): '홈피A 신품중고 비교 (읍면동)',
    ('web_install', 'B'): '홈피B 매장 평수',
    ('web_install', 'C'): '홈피C 업체 찾나요 (시군구)',
    ('web_install', 'D'): '홈피D 무료방문견적 (읍면동)',   # 2026-10-22 C 대체(수동1 문안의 홈페이지판)
}


# ChatGPT 광고 추적 매개변수 utm_campaign={campaign_id}·utm_content={ad_id} → Ads Manager 이름 (2026-10-27).
#   [유입:ChatGPT 광고/cmpn_…/ad_…] 처럼 들어오는데 홈페이지 스니펫이 값을 30자로 잘라 보내므로
#   앞부분 일치로 찾는다. 새 광고·캠페인을 만들면 여기 추가(없으면 'ChatGPT 광고 (이름 미등록)').
OPENAI_AD_NAMES = {
    'ad_ec5f6668cd5c819081ec96d8389dc440': '수도권 상업용 냉난방기 · 시스템에어컨 설치',
    'ad_5fcdfb6f02d88198b71b0ce926406f7e': '아이티글로벌 온라인 광고 추천 광고',
    'ad_6a41bb4460cc81a28aacb9290f8ad200': '[종료] 상업용 광고',
}
OPENAI_CAMPAIGN_NAMES = {
    'cmpn_7ad5b17f5904819187a476d192034463': '아이티글로벌 GPT 광고',
}
_OPENAI_SOURCES = ('ChatGPT 광고', 'chatgpt_ads', 'openai_ads')


def _prefix_lookup(table: dict, value: str) -> str:
    v = str(value or '').strip()
    if len(v) < 8:
        return ''
    for full, name in table.items():
        if full.startswith(v) or v.startswith(full):
            return name
    return ''


def openai_ad_label(campaign: str, ad: str) -> str:
    """ChatGPT 광고 캠페인·광고 ID(잘린 값 포함) → 표기 이름. 광고 이름 우선, 없으면 캠페인 이름."""
    return (_prefix_lookup(OPENAI_AD_NAMES, ad)
            or _prefix_lookup(OPENAI_CAMPAIGN_NAMES, campaign)
            or 'ChatGPT 광고 (이름 미등록)')


def karrot_material_label(material_id: str) -> str:
    """당근 소재 ID → 표기 이름. 모르는 ID 는 'ID …끝6자리'."""
    mid = re.sub(r'\D', '', str(material_id or ''))
    if not mid:
        return ''
    return KARROT_MATERIAL_NAMES.get(mid) or f'ID …{mid[-6:]}'


def format_inflow_detail(inflow: str):
    """마커 본문 → 카드 본문 한 줄 (라벨, 값). 보여줄 게 없으면 None.

    네이버는 고객이 실제 검색한 말(없으면 등록 키워드)을 '검색 키워드'로,
    그 외 광고(당근 등)는 캠페인·소재를 '광고 소재'로 보여준다. (2026-10-06 사장님 요청:
    제목엔 채널만, 키워드는 문의시간 아래 별도 줄)

    >>> format_inflow_detail('네이버/천장형에어컨/천장형에어컨설치업체')
    ('검색 키워드', '천장형에어컨설치업체')
    >>> format_inflow_detail('당근/web_install/A')
    ('광고 소재', '홈피A 신품중고 비교 (읍면동)')
    >>> format_inflow_detail('당근/web_install/E')
    ('광고 소재', 'web_install E')
    >>> format_inflow_detail('당근/리드폼/1787591723962696000')
    ('광고 소재', '수동1 무료방문견적 (읍면동)')
    >>> format_inflow_detail('구글') is None
    True
    >>> format_inflow_detail('구글/냉난방기설치')
    ('검색 키워드', '냉난방기설치')
    >>> format_inflow_detail('구글/리드폼')
    ('광고 소재', '검색 광고 리드 양식')
    >>> format_inflow_detail('ChatGPT 광고/cmpn_7ad5b17f5904819187a476d19/ad_ec5f6668cd5c819081ec96d8389')
    ('광고 소재', '수도권 상업용 냉난방기 · 시스템에어컨 설치')
    """
    parts = [p.strip() for p in str(inflow or '').split('/')]
    parts = [p if p != '-' else '' for p in parts] + ['', '', '']
    src, cmp, cnt = parts[0], parts[1], parts[2]
    if not src or src in ('ref', 'direct'):   # 광고 아닌 방문 — 채널 이름은 제목에, 소재 없음
        return None
    if src == '네이버':
        kw = cnt or cmp
        return ('검색 키워드', kw) if kw else None
    if src == '구글' and cmp == '리드폼':
        # 구글 Ads 리드 양식 웹훅(google_leadform, 2026-12-01) — 검색 키워드가 아니라 양식으로 들어온 문의
        return ('광고 소재', '검색 광고 리드 양식')
    if src == '구글':
        # 구글 최종 URL 접미사 utm_term={keyword} → 'google/<등록 키워드>' (2026-10-06)
        return ('검색 키워드', cmp) if cmp else None
    if src == '당근' and cmp == '리드폼' and cnt.isdigit():
        # 당근 리드폼(자동연동 시트 '소재 ID') → 소재 문구 (2026-10-06)
        return ('광고 소재', karrot_material_label(cnt))
    if src == '당근' and (cmp, cnt) in KARROT_HOMEPAGE_NAMES:
        # 당근 홈페이지 캠페인(UTM A/B/C) → 당근 화면 소재 이름과 통일 (2026-10-06)
        return ('광고 소재', KARROT_HOMEPAGE_NAMES[(cmp, cnt)])
    if src in _OPENAI_SOURCES:
        # ChatGPT 광고 cmpn_…/ad_… ID → Ads Manager 광고 이름 (2026-10-27 사장님: ID 표기 어려움)
        return ('광고 소재', openai_ad_label(cmp, cnt)) if (cmp or cnt) else None
    detail = ' '.join(p for p in (cmp, cnt) if p)
    return ('광고 소재', detail) if detail else None
