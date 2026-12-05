import os
from dashboard.utils.spreadsheet_safe import (  # USER_ENTERED 쓰기 공통 수식 방지 (2026-11-13)
    sheet_cell_safe, sheet_data_safe, sheet_grid_safe, sheet_row_safe)
import logging
import pandas as pd
import time
import ssl
from google.oauth2.service_account import Credentials as ServiceAccountCredentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from datetime import datetime
from tenacity import (
    retry,
    stop_after_attempt,
    wait_exponential_jitter,
    retry_if_exception_type,
    before_sleep_log,
    after_log
)
from .logging_config import get_logger
from .api_usage_monitor import get_api_monitor
from .ssl_monitor import get_ssl_monitor

# SSL 에러 처리를 위한 import
try:
    import requests.exceptions
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False

# 전역 로깅 설정을 사용하는 로거
logger = get_logger(__name__)


class SSLRetryFailedError(Exception):
    """SSL/TLS 연결이 최대 재시도 후에도 복구되지 않을 때 발생하는 예외"""
    pass


class NoteReadError(RuntimeError):
    """셀 메모를 읽지 못함 — '메모 없음'과 다르다. 덧붙여 쓰기 전에 이걸 받으면 쓰지 말 것."""
    pass


def read_note_for_append(mgr, sheet_id, sheet_name, cell_address) -> str:
    """덧붙여 쓰기 직전 메모 읽기 — 메모가 없으면 '', 읽지 못하면 NoteReadError.

    get_cell_note 는 실패해도 None 을 돌려줘 '메모 없음'과 구분되지 않는다. 그 값에 새 줄을 붙여 쓰면
    입금 이력·자금 이동 요청·발행 줄이 통째로 사라진다(2026-11-16 상태 머신 점검 위험 2).
    get_cell_note_checked 가 없는 매니저(테스트용 가짜 등)는 예전 방식으로 읽는다."""
    fn = getattr(mgr, 'get_cell_note_checked', None)
    if not callable(fn):
        return mgr.get_cell_note(sheet_id, sheet_name, cell_address) or ''
    return fn(sheet_id, sheet_name, cell_address) or ''


# Tenacity 재시도 조건 함수
def _should_retry_http_error(exception):
    """
    HttpError가 재시도 가능한 에러인지 판단

    Args:
        exception: 발생한 예외

    Returns:
        bool: 재시도 가능 여부
    """
    if not isinstance(exception, HttpError):
        return False

    # Rate Limit 및 서버 오류만 재시도 (502·504 게이트웨이 오류도 일시적 — 2026-09-30 추가)
    RATE_LIMIT_ERROR_CODES = [429, 500, 502, 503, 504]
    error_code = exception.resp.status
    return error_code in RATE_LIMIT_ERROR_CODES


# ── 공사 현황 열 지도: 헤더 행에서 읽는다 (2026-10-22) ──────────────────────────────
# 열을 끼워 넣을 때마다(05-22 E 사업자명, 09-07 Z~AB 계산서 3열) 코드에 박힌 열 글자가 어긋나
# 엉뚱한 칸에 쓰였다. 헤더 행을 읽어 {열 글자: 필드명}을 만들고 1분 캐시한다. 읽기에 실패하면
# 마지막으로 읽은 지도(Redis) → 코드의 기본 배치(_STATIC_COLUMN_MAPPING) 순. pytest 중에는 기본 배치.
import threading as _threading

_STATIC_COLUMN_MAPPING = {   # 헤더를 못 읽을 때만 쓰는 기본 배치 — 시트와 같게 유지 (48열 A:AV)
    'A': '프로젝트 코드',
    'B': '사업자',
    'C': '담당자',
    'D': '유입 구분',
    # 2026-10-22: 일을 준 인테리어·업체 (사업자명 = 계산서·수금 상대) — 이후 전부 +1
    'E': '거래처명',
    'F': '사업자명',
    'G': '현장 주소',
    'H': '공사 구분',
    'I': '기계 분류',
    'J': '브랜드',
    'K': '공사 시작',
    'L': '공사 종료',
    'M': '공사 내용',
    'N': '도급 구분',
    'O': '시공자',
    'P': '발주처 담당자',
    'Q': '발주처 연락처',
    'R': '발주처 이메일',
    'S': '총액 1',
    'T': '부가세',
    'U': '총액 2',
    'V': '계약금',
    'W': '중도금',
    'X': '잔금',
    'Y': '미수금',
    'Z': '계산서',
    # 2026-09-07: 단계별 계산서 3열 삽입
    'AA': '계약금 계산서',
    'AB': '중도금 계산서',
    'AC': '잔금 계산서',
    'AD': '수금 날짜',
    'AE': '수금 확인',
    'AF': '제품대',
    'AG': '도급비',
    'AH': '자재비',
    'AI': '기타비',
    'AJ': '순익',
    'AK': '마진율',
    'AL': '수금 관련 특이사항',
    # 2026-10-19: 옛 '○○ 입금자명' → 나눠 내는 공사 '○○ 부담자' (payer_split.py)
    'AM': '계약금 부담자',
    'AN': '중도금 부담자',
    'AO': '잔금 부담자',
    'AP': '견적서 및 계약서 폴더 경로',
    'AQ': '공사 확정',
    # 2026-12-05 부장님: 일의 순서대로 — 옛 'Airtable Record ID'(에어테이블 해지로 안 씀) 자리를 '견적 No'로,
    #   그 오른쪽에 '계약서'·'원가 확정' 2열 삽입
    'AR': '견적 No',
    'AS': '계약서',
    'AT': '원가 확정',
    # 리드 연결 (2026-07 신규)
    'AU': 'Lead No',
    'AV': '_version',
}

_HEADER_MAP_TTL = 60
_header_map_cache = {'at': 0.0, 'map': None}
_header_map_lock = _threading.Lock()
# 이 헤더들이 없으면(이름이 바뀌었거나 행이 깨짐) 헤더 지도를 믿지 않는다
_REQUIRED_HEADERS = ('프로젝트 코드', '사업자명', '총액 1', '총액 2', '계약금', '중도금', '잔금',
                     '미수금', '_version')


def column_letter(index: int) -> str:
    """0-based 열 번호 → 열 글자 (0→A, 25→Z, 26→AA)."""
    s = ''
    n = int(index) + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def column_index(letter: str) -> int:
    """열 글자 → 0-based 열 번호 (A→0, AA→26)."""
    n = 0
    for ch in str(letter).strip().upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def main_sheet_name() -> str:
    return os.getenv('GOOGLE_SHEET_NAME', '').strip() or '공사 현황'


def _header_lookup_enabled() -> bool:
    return 'PYTEST_CURRENT_TEST' not in os.environ or os.getenv('SHEET_HEADER_MAP_FORCE') == '1'


def _read_header_mapping(service):
    """공사 현황 헤더 행 → {열 글자: 필드명}. 쓸 수 없는 헤더면 None."""
    sid = os.getenv('GOOGLE_SHEET_ID', '').strip()
    if service is None or not sid:
        return None
    resp = service.spreadsheets().values().get(
        spreadsheetId=sid, range=f"'{main_sheet_name()}'!1:1").execute()
    rows = resp.get('values') if isinstance(resp, dict) else None
    header = rows[0] if isinstance(rows, list) and rows and isinstance(rows[0], list) else []
    mapping, seen = {}, set()
    for i, h in enumerate(header):
        h = str(h or '').strip()
        if not h:
            continue
        if h in seen:
            logger.error(f'[SHEET/열] 헤더 {h!r} 가 두 번 — 헤더 지도 사용 안 함')
            return None
        seen.add(h)
        mapping[column_letter(i)] = h
    missing = [f for f in _REQUIRED_HEADERS if f not in seen]
    if missing:
        logger.error(f'[SHEET/열] 필수 헤더 없음 {missing} — 헤더 지도 사용 안 함')
        return None
    return mapping


def _header_map_redis_key() -> str:
    return f"sheet_header_map:{os.getenv('GOOGLE_SHEET_ID', '').strip()}:{main_sheet_name()}"


def _store_fresh_mapping(fresh: dict) -> None:
    """방금 헤더에서 읽은 지도를 캐시·Redis(마지막 지도)에 둔다. 배치가 바뀌었으면 로그."""
    cache = _header_map_cache
    if cache['map'] is not None and fresh != cache['map']:
        moved = sorted(set(fresh.items()) ^ set(cache['map'].items()))
        logger.warning(f'[SHEET/열] 공사 현황 열 배치가 바뀜 — {moved[:12]}')
    cache.update(map=dict(fresh), at=time.time())
    try:
        import json as _json
        from .redis_client import get_redis_client
        get_redis_client().redis.set(_header_map_redis_key(), _json.dumps(fresh, ensure_ascii=False))
    except Exception:
        pass


def main_column_mapping(service=None) -> dict:
    """공사 현황 {열 글자: 필드명} — 헤더 기준(1분 캐시). 실패 시 마지막 지도 → 기본 배치."""
    if not _header_lookup_enabled():
        return dict(_STATIC_COLUMN_MAPPING)
    cache = _header_map_cache
    if cache['map'] is not None and time.time() - cache['at'] < _HEADER_MAP_TTL:
        return dict(cache['map'])
    # 다른 스레드가 헤더를 읽는 중이면 기다리지 않고 직전 지도 사용 — 시트 API 가 늦을 때 요청 스레드가
    #   줄줄이 이 락에 묶이지 않게 (08-19 무타임아웃 hang 으로 Waitress 소진 사고 참고)
    # 지도가 아직 없으면(시작 직후) 기다려서 받음
    held = _header_map_lock.acquire(blocking=cache['map'] is None)
    if not held:
        return dict(cache['map'])
    try:
        if cache['map'] is not None and time.time() - cache['at'] < _HEADER_MAP_TTL:
            return dict(cache['map'])
        fresh = None
        try:
            if service is None:   # 매니저 없이 호출된 경우 — 이 스레드의 매니저 service 로 읽음
                service = getattr(GoogleSheetsManager(), 'service', None)
            fresh = _read_header_mapping(service)
        except Exception as exc:
            logger.warning(f'[SHEET/열] 헤더 읽기 실패 — 마지막 지도 사용: {exc}')
        if fresh:
            _store_fresh_mapping(fresh)
        else:
            if cache['map'] is None:
                last = None
                try:
                    import json as _json
                    from .redis_client import get_redis_client
                    raw = get_redis_client().redis.get(_header_map_redis_key())
                    last = _json.loads(raw) if raw else None
                except Exception:
                    last = None
                cache['map'] = last or dict(_STATIC_COLUMN_MAPPING)
            cache['at'] = time.time() - _HEADER_MAP_TTL + 30   # 30초 뒤 다시 읽기
        return dict(cache['map'])
    finally:
        _header_map_lock.release()


def fresh_main_column_mapping(service=None) -> dict:
    """공사 현황 {열 글자: 필드명} — 1분 캐시를 건너뛰고 헤더 행을 지금 읽는다 (2026-12-05).

    쓰기 대기열이 시트에 쓰기 직전에 부른다. 대기열 항목은 넣을 때의 열 글자를 담고 있어, 그 사이 열을
    끼워 넣으면(12-05 견적 No·계약서·원가 확정) 버전 칸 글자가 다른 열(원가 확정)을 가리킨다. 읽은 지도는
    캐시에도 넣어 다른 경로도 곧바로 새 배치를 따른다. 읽지 못하면 지금 지도(캐시→마지막 지도→기본 배치).
    """
    if not _header_lookup_enabled():
        return dict(_STATIC_COLUMN_MAPPING)
    fresh = None
    try:
        svc = service if service is not None else getattr(GoogleSheetsManager(), 'service', None)
        fresh = _read_header_mapping(svc)
    except Exception as exc:
        logger.warning(f'[SHEET/열] 쓰기 전 헤더 읽기 실패 — 지금 지도 사용: {exc}')
    if not fresh:
        return main_column_mapping(service)
    if _header_map_lock.acquire(timeout=5):   # 다른 스레드가 헤더를 읽는 중이면 잠깐만 기다림
        try:
            _store_fresh_mapping(fresh)
        finally:
            _header_map_lock.release()
    return dict(fresh)


def invalidate_main_column_mapping() -> None:
    """다음 조회 때 헤더를 다시 읽게 함 (열을 넣은 직후 등)."""
    _header_map_cache['at'] = 0.0


def main_field_to_letter() -> dict:
    """공사 현황 {필드명: 열 글자} — 매니저 없이 쓰는 헤더 지도."""
    return {field: letter for letter, field in main_column_mapping().items()}


def main_field_to_index() -> dict:
    """공사 현황 {필드명: 0-based 열 번호} — 행 값 리스트에서 꺼낼 때."""
    return {field: column_index(letter) for letter, field in main_column_mapping().items()}


class GoogleSheetsManager:
    """구글 시트 연동 관리 클래스 (스레드별 인스턴스).

    2026-07-09 이전: 프로세스 전역 싱글톤 → googleapiclient not thread-safe
    문제로 heap corruption(0xc0000374) 발생 → Flask 프로세스 크래시.

    현재: 스레드별 독립 인스턴스. threading.local 로 각 스레드가 자기
    GoogleSheetsManager 를 lazy 하게 갖도록 함. 실제로 스레드가 처음
    호출할 때만 credentials 로드 + 인증 (~500ms 초기 1회).
    """

    SCOPES = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive.readonly'
    ]
    # 스레드별 인스턴스 저장소 (threading.local)
    _tls = None

    # 프로젝트 코드 → 행번호 캐시 (메모리)
    _row_cache = {}
    _row_cache_timestamp = None

    # Rate Limiting 및 Retry 설정
    MAX_RETRIES = 5  # 최대 재시도 횟수
    INITIAL_BACKOFF = 1  # 초기 대기 시간 (초)
    MAX_BACKOFF = 32  # 최대 대기 시간 (초)
    # 재시도할 HTTP 에러 코드. 502·504(게이트웨이)는 2026-09-30 추가 — 빠져 있어서 리드 시트
    # 읽기가 502 한 번에 바로 실패 → 슬랙 상담 완료 저장이 통째로 누락 (L-04131, ETC-6e1acd).
    RATE_LIMIT_ERROR_CODES = [429, 500, 502, 503, 504]

    # Backoff Jitter 설정
    JITTER_MIN = 0  # Exponential Backoff 지터 최소값 (초)
    JITTER_MAX = 1  # Exponential Backoff 지터 최대값 (초)

    # 데이터 유효성 검사
    MIN_REQUIRED_ROWS = 2  # 최소 필요 행 수 (헤더 + 데이터 1행)

    # 디버그 로깅 설정
    DEBUG_SAMPLE_PROJECTS = 10  # 디버그 로깅할 최근 프로젝트 수
    DEBUG_SAMPLE_NOTES = 3  # 디버그 로깅할 노트 샘플 행 수

    # UI 표시 설정
    NOTE_PREVIEW_LENGTH = 30  # 노트 미리보기 문자 수

    # Google Sheets 컬럼 설정
    MAX_COLUMN_INDEX = 50  # 배경색 업데이트 최대 컬럼 수 (A~AX)
    
    def __new__(cls, credentials_file='credentials.json'):
        """스레드별 인스턴스. 같은 스레드에서 재호출 시 캐시된 것 반환."""
        if cls._tls is None:
            import threading
            cls._tls = threading.local()
        existing = getattr(cls._tls, 'instance', None)
        if existing is not None:
            return existing
        obj = super(GoogleSheetsManager, cls).__new__(cls)
        obj._initialized = False
        cls._tls.instance = obj
        return obj

    def __getattr__(self, name):
        """_lock 이 어떤 이유로든 부재 시 lazy 생성 — AttributeError 방어."""
        # 2026-07-10 재발 방지: 07-09 heap corruption 이후 threading.local singleton 패턴에서
        # __init__ 중 예외 or 재진입 등으로 _lock 미할당 케이스가 관측됨.
        # __getattr__ 는 정상 lookup 실패 시에만 호출 → 일반 경로에는 부하 없음.
        if name == '_lock':
            import threading as _th
            lock = _th.RLock()
            object.__setattr__(self, '_lock', lock)
            return lock
        raise AttributeError(name)

    def __init__(self, credentials_file='credentials.json'):
        """구글 시트 매니저 초기화 (스레드당 1회)."""
        if self._initialized:
            return
        # 인스턴스 lock — 서비스 재초기화 시 사용 (self._lock 참조 여러 곳 있음)
        # __getattr__ fallback 도 있지만 정상 경로에서는 여기서 만들어짐.
        import threading as _th
        self._lock = _th.RLock()
            
        env_credentials = os.getenv('GOOGLE_APPLICATION_CREDENTIALS') or os.getenv('GOOGLE_CREDENTIALS_FILE')
        if env_credentials:
            credentials_file = env_credentials

        self.credentials_file = os.path.abspath(credentials_file)
        logger.debug(f"Google credentials file resolved to: {self.credentials_file}")
        self.service = None
        self._authenticate()
        self._initialized = True
    
    def _authenticate(self):
        """구글 API 인증 처리 (서비스 계정 방식)"""
        if not os.path.exists(self.credentials_file):
            raise FileNotFoundError(
                f"구글 API 자격증명 파일이 없습니다: {self.credentials_file}\n"
                "Google Cloud Console에서 서비스 계정 JSON 키를 다운로드하여 credentials.json으로 저장하거나,\n"
                "환경 변수 GOOGLE_APPLICATION_CREDENTIALS / GOOGLE_CREDENTIALS_FILE 값을 올바른 경로로 설정하세요."
            )

        try:
            # 서비스 계정 자격증명 로드
            creds = ServiceAccountCredentials.from_service_account_file(
                self.credentials_file, scopes=self.SCOPES
            )

            # 서비스 객체 생성 — HTTP 타임아웃 지정 (2026-08-19)
            # 기본 googleapiclient http 는 소켓 타임아웃이 없어 네트워크 순단 시 시트 호출이
            # 무한 hang → 락(_INTAKE_SHEET_LOCK 등)을 쥔 채 멎으면 Waitress 스레드풀이
            # 소진돼 전체 슬랙(버튼·모달)이 멎는 wedge 발생 (2026-08-19 07:20 Redis/도커
            # 재시작 사고 — 2시간 슬랙 마비, 수동 재시작으로만 복구). 타임아웃으로 hang 을
            # 유한하게 만들어 기존 재시도(reset_service)가 스스로 복구하도록 한다.
            import httplib2
            from google_auth_httplib2 import AuthorizedHttp
            _timeout = int(os.getenv('SHEETS_HTTP_TIMEOUT', '60'))
            authed_http = AuthorizedHttp(creds, http=httplib2.Http(timeout=_timeout))
            self.service = build('sheets', 'v4', http=authed_http, cache_discovery=False)
            logger.info(f"구글 시트 API 인증 완료 (서비스 계정, http timeout={_timeout}s)")

        except Exception as e:
            logger.error(f"구글 API 인증 실패: {str(e)}")
            raise

    def reset_service(self):
        """
        서비스 객체 재초기화 (타임아웃/에러 후 복구용)

        Thread-Safe: _lock을 사용하여 동시 재초기화 방지
        """
        with self._lock:
            try:
                logger.warning("[SERVICE_RESET] Google Sheets 서비스 객체 재초기화 시작")

                # 기존 서비스 객체 정리
                if self.service:
                    try:
                        # HTTP 연결 정리 시도
                        if hasattr(self.service, '_http'):
                            self.service._http.close()
                    except Exception as cleanup_err:
                        logger.debug(f"[SERVICE_RESET] 기존 연결 정리 중 경고: {cleanup_err}")

                # 새로운 서비스 객체 생성
                self._authenticate()

                logger.info("[SERVICE_RESET] Google Sheets 서비스 객체 재초기화 완료")
                return True

            except Exception as e:
                logger.error(f"[SERVICE_RESET] 서비스 재초기화 실패: {e}")
                return False



    def _calculate_backoff_time(self, attempt):
        """Exponential backoff 시간 계산 (지터 포함)

        Args:
            attempt: 현재 시도 횟수 (0부터 시작)

        Returns:
            float: Backoff 시간 (초)
        """
        import random
        return min(
            self.INITIAL_BACKOFF * (2 ** attempt) + random.uniform(self.JITTER_MIN, self.JITTER_MAX),
            self.MAX_BACKOFF
        )


    def _should_retry_http_error(self, error_code):
        """HTTP 에러가 재시도 가능한지 확인

        Args:
            error_code: HTTP 에러 코드

        Returns:
            bool: 재시도 가능 여부 (Rate Limit 또는 Server Error)
        """
        return error_code in self.RATE_LIMIT_ERROR_CODES


    def _log_and_sleep_for_retry(self, operation_name, attempt, error_info, is_http_error=False):
        """재시도를 위한 로깅 및 대기

        Args:
            operation_name: 작업 이름
            attempt: 현재 시도 횟수
            error_info: dict with 'code', 'reason', 'user_message' (HTTP) or 'type', 'message' (General)
            is_http_error: HTTP 에러 여부
        """
        backoff_time = self._calculate_backoff_time(attempt)

        if is_http_error:
            logger.warning(
                f"[Rate Limit/Server Error] {operation_name} - "
                f"HTTP {error_info['code']}: {error_info['reason']} | "
                f"시도 {attempt + 1}/{self.MAX_RETRIES} | "
                f"{backoff_time:.2f}초 후 재시도 | "
                f"사용자 메시지: {error_info['user_message']}"
            )
        else:
            logger.warning(
                f"[일반 에러] {operation_name} - "
                f"{error_info['type']}: {error_info['message']} | "
                f"시도 {attempt + 1}/{self.MAX_RETRIES} | "
                f"{backoff_time:.2f}초 후 재시도"
            )

        time.sleep(backoff_time)


    def _raise_max_retries_error(self, operation_name, attempt, error_info, is_http_error=False):
        """최대 재시도 횟수 초과 시 에러 발생

        Args:
            operation_name: 작업 이름
            attempt: 마지막 시도 횟수
            error_info: dict with error details
            is_http_error: HTTP 에러 여부

        Raises:
            Exception: 사용자 친화적 에러 메시지
        """
        total_time = sum([self.INITIAL_BACKOFF * (2 ** i) for i in range(self.MAX_RETRIES)])

        if is_http_error:
            error_msg = (
                f"Google Sheets API 오류: {error_info['user_message']}\n"
                f"최대 재시도 횟수({self.MAX_RETRIES}회)를 초과했어요. "
                f"잠시 후 다시 시도해주세요."
            )
            logger.error(
                f"[재시도 실패] {operation_name} - "
                f"최대 재시도 횟수 {self.MAX_RETRIES}회 초과 | "
                f"HTTP {error_info['code']}: {error_info['reason']} | "
                f"총 소요 시간: 약 {total_time}초"
            )
        else:
            error_msg = (
                f"Google Sheets 연결 오류: {error_info['type']} - {error_info['message']}\n"
                f"네트워크 연결을 확인하거나 잠시 후 다시 시도해주세요."
            )
            logger.error(
                f"[재시도 실패] {operation_name} - "
                f"최대 재시도 횟수 {self.MAX_RETRIES}회 초과 | "
                f"{error_info['type']}: {error_info['message']}"
            )

        raise Exception(error_msg)


# ============================================
# 메인 함수 (Refactored Main Function)
# ============================================

    def _execute_with_retry(self, request_factory, operation_name="API 호출"):
        """
        Exponential Backoff를 사용한 Google Sheets API 호출 재시도 로직

        Thread-Safe: _lock을 사용하여 동시 API 호출 방지 (OpenSSL race condition 해결)

        Args:
            request_factory: Google API 요청 객체를 생성하는 callable (람다 또는 함수)
                            SSL 에러 후 reset_service()를 통해 세션이 재초기화되면
                            새 요청 객체를 생성하여 유휴 세션 문제 해결
            operation_name: 로깅용 작업 이름

        Returns:
            API 호출 결과

        Raises:
            Exception: 최대 재시도 후에도 실패 시 (사용자 친화적 메시지 포함)
        """
        start_time = time.time()
        ssl_monitor = get_ssl_monitor()
        ssl_error_occurred = False

        for attempt in range(self.MAX_RETRIES):
            try:
                # 매 시도마다 새 request 생성 (SSL 에러 후 reset_service() 효과 반영)
                request = request_factory()

                # 🔒 스레드 안전성 확보: Google API service 객체 동시 접근 방지
                with self._lock:
                    result = request.execute()

                # 재시도 성공 로그
                if attempt > 0:
                    total_time = sum([self.INITIAL_BACKOFF * (2 ** i) for i in range(attempt)])
                    logger.info(
                        f"[재시도 성공] {operation_name} - "
                        f"{attempt + 1}번째 시도에서 성공 (소요 시간: 약 {total_time}초)"
                    )

                    # SSL 에러에서 복구한 경우 모니터링 기록
                    if ssl_error_occurred:
                        recovery_time_ms = (time.time() - start_time) * 1000
                        ssl_monitor.record_ssl_recovery(operation_name, attempt + 1, recovery_time_ms)

                return result

            except ssl.SSLError as ssl_err:
                # SSL 에러 발생 기록
                ssl_error_occurred = True
                ssl_monitor.record_ssl_error(operation_name, "SSLError")

                # SSL 에러 → 재시도 (일시적 네트워크/TLS 세션 문제일 수 있음)
                logger.warning(
                    f"[SSL_ERROR] {operation_name} - SSL/TLS 에러 발생: {ssl_err} | "
                    f"시도 {attempt + 1}/{self.MAX_RETRIES}"
                )
                if attempt < self.MAX_RETRIES - 1:
                    # 첫 번째 SSL 에러 시 서비스 재초기화 (유휴 세션 복구)
                    if attempt == 0:
                        logger.info(f"[SSL_ERROR] {operation_name} - 서비스 재초기화 시도")
                        if self.reset_service():
                            logger.info(f"[SSL_ERROR] {operation_name} - 서비스 재초기화 성공, 즉시 재시도")
                            continue  # backoff 없이 즉시 재시도
                        else:
                            logger.warning(f"[SSL_ERROR] {operation_name} - 서비스 재초기화 실패, backoff 후 재시도")

                    error_info = {
                        'type': 'SSLError',
                        'message': str(ssl_err)
                    }
                    self._log_and_sleep_for_retry(operation_name, attempt, error_info, is_http_error=False)
                    continue
                else:
                    # 최대 재시도 초과 → 실패 기록 및 전용 예외 raise
                    ssl_monitor.record_ssl_failure(operation_name)
                    error_msg = f"SSL/TLS 연결 오류가 지속됩니다. 네트워크 연결 또는 인증서를 확인하세요: {ssl_err}"
                    logger.error(f"[SSL_ERROR] {operation_name} - 최대 재시도 초과: {error_msg}")
                    raise SSLRetryFailedError(error_msg) from ssl_err

            except HttpError as e:
                error_code = e.resp.status
                error_reason = e._get_reason()
                user_friendly_message = self._get_user_friendly_error_message(error_code, error_reason)

                # Rate Limit 또는 Server Error → 재시도
                if self._should_retry_http_error(error_code):
                    if attempt < self.MAX_RETRIES - 1:
                        error_info = {
                            'code': error_code,
                            'reason': error_reason,
                            'user_message': user_friendly_message
                        }
                        self._log_and_sleep_for_retry(operation_name, attempt, error_info, is_http_error=True)
                        continue
                    else:
                        # 최대 재시도 초과
                        error_info = {
                            'code': error_code,
                            'reason': error_reason,
                            'user_message': user_friendly_message
                        }
                        self._raise_max_retries_error(operation_name, attempt, error_info, is_http_error=True)

                # Rate Limit이 아닌 다른 HTTP 에러 → 즉시 raise
                else:
                    error_msg = f"Google Sheets API 오류: {user_friendly_message}"
                    logger.error(
                        f"[API 에러] {operation_name} - "
                        f"HTTP {error_code}: {error_reason} | "
                        f"사용자 메시지: {user_friendly_message}"
                    )
                    raise Exception(error_msg) from e

            except Exception as e:
                # requests 라이브러리의 SSL 에러 체크 → 재시도
                if HAS_REQUESTS and isinstance(e, requests.exceptions.SSLError):
                    # SSL 에러 발생 기록
                    ssl_error_occurred = True
                    ssl_monitor.record_ssl_error(operation_name, "requests.SSLError")

                    logger.warning(
                        f"[REQUESTS_SSL_ERROR] {operation_name} - SSL/TLS 에러 발생: {e} | "
                        f"시도 {attempt + 1}/{self.MAX_RETRIES}"
                    )
                    if attempt < self.MAX_RETRIES - 1:
                        # 첫 번째 SSL 에러 시 서비스 재초기화 (유휴 세션 복구)
                        if attempt == 0:
                            logger.info(f"[REQUESTS_SSL_ERROR] {operation_name} - 서비스 재초기화 시도")
                            if self.reset_service():
                                logger.info(f"[REQUESTS_SSL_ERROR] {operation_name} - 서비스 재초기화 성공, 즉시 재시도")
                                continue  # backoff 없이 즉시 재시도
                            else:
                                logger.warning(f"[REQUESTS_SSL_ERROR] {operation_name} - 서비스 재초기화 실패, backoff 후 재시도")

                        error_info = {
                            'type': 'requests.SSLError',
                            'message': str(e)
                        }
                        self._log_and_sleep_for_retry(operation_name, attempt, error_info, is_http_error=False)
                        continue
                    else:
                        # 최대 재시도 초과 → 실패 기록 및 전용 예외 raise
                        ssl_monitor.record_ssl_failure(operation_name)
                        error_msg = f"SSL/TLS 연결 오류가 지속됩니다 (requests 라이브러리): {e}"
                        logger.error(f"[REQUESTS_SSL_ERROR] {operation_name} - 최대 재시도 초과: {error_msg}")
                        raise SSLRetryFailedError(error_msg) from e

                # 일반 에러 → 재시도
                if attempt < self.MAX_RETRIES - 1:
                    error_info = {
                        'type': type(e).__name__,
                        'message': str(e)
                    }
                    self._log_and_sleep_for_retry(operation_name, attempt, error_info, is_http_error=False)
                    continue
                else:
                    # 최대 재시도 초과
                    error_info = {
                        'type': type(e).__name__,
                        'message': str(e)
                    }
                    self._raise_max_retries_error(operation_name, attempt, error_info, is_http_error=False)

        # 이 라인에 도달하면 안 되지만, 안전을 위해
        raise Exception(f"{operation_name} 실패: 알 수 없는 에러")



    def _get_user_friendly_error_message(self, error_code, error_reason):
        """
        HTTP 에러 코드를 사용자 친화적 메시지로 변환

        Args:
            error_code: HTTP 에러 코드
            error_reason: 원본 에러 메시지

        Returns:
            str: 사용자 친화적 에러 메시지
        """
        error_messages = {
            400: "잘못된 요청이에요. 데이터 형식을 확인해주세요.",
            401: "인증 실패. 서비스 계정 권한을 확인해주세요.",
            403: "접근 권한이 없어요. Google Sheets 공유 설정을 확인해주세요.",
            404: "시트를 찾을 수 없어요. 시트 ID와 범위를 확인해주세요.",
            429: "API 사용량 한도를 초과했어요. 잠시 후 다시 시도돼요.",
            500: "Google 서버 오류예요. 자동으로 재시도해요.",
            503: "Google Sheets 서비스가 일시적으로 사용 불가능해요. 자동으로 재시도해요.",
        }

        user_message = error_messages.get(
            error_code,
            f"예상치 못한 오류가 발생했어요 (HTTP {error_code})"
        )

        return f"{user_message} (상세: {error_reason})"
    
    def get_sheet_data(self, sheet_id, range_name=None):
        """
        구글 시트에서 데이터 가져오기 (에러 처리 강화)

        Args:
            sheet_id: 구글 시트 ID
            range_name: 데이터 범위 (없으면 공사 현황 탭 전체)

        Returns:
            pandas.DataFrame: 시트 데이터
        """
        if not range_name:
            range_name = main_sheet_name()   # 탭 전체 — 열 지도(1분 캐시)와 상관없이 모든 열 (2026-12-05)
        # API 모니터링 시작
        monitor = get_api_monitor()
        request_id = monitor.start_request('google_sheets')

        try:
            if not sheet_id:
                raise ValueError("시트 ID가 제공되지 않았습니다.")

            # 시트 데이터 가져오기 (함수 계산 결과 포함) - Rate Limiting 처리 포함
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().values().get(
                    spreadsheetId=sheet_id,
                    range=range_name,
                    valueRenderOption='FORMATTED_VALUE',  # 함수 계산 결과를 포맷된 값으로
                    dateTimeRenderOption='FORMATTED_STRING'  # 날짜 포맷된 문자열로
                ),
                f"get_sheet_data({range_name})"
            )
            
            values = result.get('values', [])
            
            if not values:
                logger.warning("시트에 데이터가 없습니다.")
                return pd.DataFrame()

            if len(values) < self.MIN_REQUIRED_ROWS:
                logger.warning("시트에 헤더만 있고 데이터가 없습니다.")
                return pd.DataFrame(columns=values[0] if values else [])

            # DataFrame 생성 (불완전한 행 처리)
            header = values[0]
            data_rows = []
            for row in values[1:]:
                # 부족한 컬럼은 빈 문자열로 채움
                padded_row = row + [''] * (len(header) - len(row))
                # 초과 컬럼은 잘라냄
                padded_row = padded_row[:len(header)]
                data_rows.append(padded_row)

            df = pd.DataFrame(data_rows, columns=header)
            
            # 공사 종료 날짜 원시 데이터 재확인 (디버그 모드에서만)
            # RequestContextLogger와 호환성 문제로 가드 제거 (logger가 레벨 체크 수행)
            if '공사 종료' in df.columns:
                logger.debug("=== 최근 10개 프로젝트의 공사 종료 원시 데이터 재확인 ===")
                recent_projects = df.tail(self.DEBUG_SAMPLE_PROJECTS)
                for i, (idx, row) in enumerate(recent_projects.iterrows()):
                    project_code = row.get('프로젝트 코드', 'N/A')
                    start_date = row.get('공사 시작', 'N/A')
                    end_date = row.get('공사 종료', 'N/A')
                    logger.debug(f"  프로젝트 {project_code}: 시작='{start_date}' 종료='{end_date}' (종료타입:{type(end_date)})")
            
            # 데이터 전처리
            df = self._preprocess_data(df)
            
            # 운영 환경에서는 경고만 표시
            if len(df) == 0:
                logger.warning("구글 시트에서 데이터를 가져오지 못했습니다.")
            else:
                logger.debug(f"구글 시트에서 {len(df)}행의 데이터를 가져왔습니다.")

            # API 모니터링 성공 기록
            monitor.end_request(request_id, success=True)
            return df

        except Exception as e:
            error_msg = f"구글 시트 데이터 가져오기 오류: {str(e)}"
            logger.error(error_msg)

            # API 모니터링 실패 기록
            monitor.end_request(request_id, success=False, error_msg=str(e))
            
            # 구체적인 에러 유형별 처리
            if "404" in str(e):
                logger.error("시트를 찾을 수 없습니다. 시트 ID와 권한을 확인하세요.")
            elif "403" in str(e):
                logger.error("시트 접근 권한이 없습니다. 서비스 계정에 뷰어 권한을 부여하세요.")
            elif "401" in str(e):
                logger.error("인증 실패. 서비스 계정 키를 확인하세요.")
            
            raise
    
    def _preprocess_data(self, df):
        """데이터 전처리"""
        # 빈 행 제거
        df = df.dropna(how='all')
        
        # 프로젝트 코드가 있는 행만 필터링 (실제 데이터만)
        # _preprocess_data는 리드 관리 시트 로드에도 재사용되는데, 그 시트에는 애초에
        # '프로젝트 코드' 컬럼이 없다. 이 케이스는 정상 상황이라 DEBUG로 강등해 매니저
        # 편집·리드 로드마다 WARNING이 반복 뜨는 로그 노이즈를 제거 (2026-07-08 fix).
        # 실제로 프로젝트 시트 로드인데 컬럼이 없다면 상위 로직이 다른 방식으로 감지한다.
        if '프로젝트 코드' in df.columns:
            original_count = len(df)
            df = df[df['프로젝트 코드'].notna() & (df['프로젝트 코드'].astype(str).str.strip() != '')]
            filtered_count = len(df)
            logger.debug(f"프로젝트 코드 필터링: {original_count}행 → {filtered_count}행")
        else:
            logger.debug("'프로젝트 코드' 컬럼 없음 (리드 관리 시트 등 프로젝트 외 데이터일 수 있음)")
        
        # 날짜 컬럼 처리 (빈 값은 빈 문자열로 유지)
        date_columns = ['공사 시작', '공사 종료', '수금 날짜', '공사 확정']
        for col in date_columns:
            if col in df.columns:
                # 빈 값이 아닌 경우에만 날짜 변환 시도
                df[col] = df[col].apply(lambda x: 
                    pd.to_datetime(x, errors='coerce') if x and str(x).strip() and str(x).strip().lower() != 'none' 
                    else pd.NaT
                )
        
        # 숫자 컬럼 처리 (함수 계산 결과 포함) - 성능 최적화
        numeric_columns = ['총액 1', '총액 2', '총액2', '계약금', '중도금', '잔금', 
                          '미수금', '미수금W', '제품대', '도급비', '자재비', '기타비', '순익', '마진율']
        
        # 존재하는 숫자 컬럼만 필터링하여 처리 속도 향상
        existing_numeric_columns = [col for col in numeric_columns if col in df.columns]
        
        if existing_numeric_columns:
            # 벡터화된 일괄 처리로 성능 대폭 향상.
            # 2026-07-10 fix — regex 에서 `\-` (마이너스) 를 제거했다. 기존 정규식은 통화 기호와
            # 함께 마이너스까지 지워서 시트 음수 값(-₩310,000 등)이 백엔드에 들어오는 즉시 양수로
            # 손상됐다. 관측 사례: R3649-SD 카드결제 취소 반환(-310,000)이 +310,000 으로 잘못
            # 파싱 → 미수금 재계산이 -620,000 로 표시. 카드 취소·과입금·매출반환 등 음수 값이
            # 있는 모든 프로젝트에 잠재적으로 영향. 마이너스는 pd.to_numeric 이 알아서 처리.
            for col in existing_numeric_columns:
                df[col] = (df[col].astype(str, copy=False)
                          .str.replace(r'[,￦₩]', '', regex=True)
                          .str.strip()
                          .replace(['', 'nan', 'None', 'NaN'], pd.NA))
                df[col] = pd.to_numeric(df[col], errors='coerce')
        
        # 불린 컬럼 처리 (FutureWarning 해결: fillna 다운캐스팅 경고 방지)
        boolean_columns = ['부가세', '수금 확인']
        for col in boolean_columns:
            if col in df.columns:
                # map 후 boolean dtype으로 변환 (NaN은 자동으로 False로 변환됨)
                df[col] = df[col].map({'TRUE': True, 'FALSE': False}).astype('boolean').fillna(False)
        
        return df
    
    def get_sheet_metadata(self, sheet_id):
        """시트 메타데이터 가져오기 - Rate Limiting 처리 포함"""
        try:
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().get(spreadsheetId=sheet_id),
                f"get_sheet_metadata({sheet_id})"
            )
            return {
                'title': result.get('properties', {}).get('title', ''),
                'sheets': [{'title': sheet.get('properties', {}).get('title', ''),
                           'sheetId': sheet.get('properties', {}).get('sheetId', 0)}
                          for sheet in result.get('sheets', [])],
                'last_updated': datetime.now().isoformat(),
                'raw_sheets': result.get('sheets', [])
            }
        except Exception as e:
            logger.error(f"시트 메타데이터 가져오기 오류: {str(e)}")
            return {}

    def get_sheet_id_by_name(self, spreadsheet_id, sheet_name):
        """시트 이름으로 시트 ID(숫자) 가져오기"""
        try:
            metadata = self.get_sheet_metadata(spreadsheet_id)
            for sheet in metadata.get('sheets', []):
                if sheet['title'] == sheet_name:
                    return sheet['sheetId']
            logger.warning(f"시트 '{sheet_name}'을 찾을 수 없습니다.")
            return 0  # 기본값
        except Exception as e:
            logger.error(f"시트 ID 조회 오류: {str(e)}")
            return 0

    def update_row_background_color(self, spreadsheet_id, sheet_name, row_number, color_type='normal'):
        """
        구글 시트 특정 행의 배경색 변경

        Args:
            spreadsheet_id: 스프레드시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호 (1부터 시작)
            color_type: 'cancelled' (연한 빨간색), 'dark_grey' (진한 회색), 'normal' (흰색)
        """
        try:
            # 시트 ID 가져오기
            sheet_id = self.get_sheet_id_by_name(spreadsheet_id, sheet_name)

            # 색상 설정
            if color_type == 'cancelled':
                # 연한 빨간색 (#ffeaea)
                background_color = {
                    "red": 1.0,
                    "green": 0.918,
                    "blue": 0.918
                }
            elif color_type == 'dark_grey':
                # 진한 회색 (#808080)
                background_color = {
                    "red": 0.5,
                    "green": 0.5,
                    "blue": 0.5
                }
            else:
                # 기본 흰색 (#ffffff)
                background_color = {
                    "red": 1.0,
                    "green": 1.0,
                    "blue": 1.0
                }

            # batchUpdate 요청 생성
            request = {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": row_number - 1,  # 0-based index
                        "endRowIndex": row_number,
                        "startColumnIndex": 0,
                        "endColumnIndex": self.MAX_COLUMN_INDEX  # A부터 AX 컬럼까지 (충분히 넓게)
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": background_color
                        }
                    },
                    "fields": "userEnteredFormat.backgroundColor"
                }
            }

            batch_update_request = {
                "requests": [request]
            }

            # API 호출 - Rate Limiting 처리 포함
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().batchUpdate(
                    spreadsheetId=spreadsheet_id,
                    body=batch_update_request
                ),
                f"update_row_background_color(row={row_number})"
            )

            logger.debug(f"[SUCCESS] 행 {row_number} 배경색 변경 완료: {color_type}")
            return True

        except Exception as e:
            logger.error(f"[ERROR] 행 배경색 변경 실패: {str(e)}")
            return False
    
    def validate_connection(self, sheet_id):
        """구글 시트 연결 테스트"""
        try:
            metadata = self.get_sheet_metadata(sheet_id)
            if metadata:
                logger.debug(f"구글 시트 연결 성공: {metadata['title']}")
                return True
            else:
                logger.error("구글 시트 연결 실패")
                return False
        except Exception as e:
            logger.error(f"구글 시트 연결 테스트 오류: {str(e)}")
            return False

    def find_next_empty_row(self, sheet_id, range_name='공사 현황!A:A'):
        """
        다음 빈 행 번호 찾기 (수식이 미리 설정된 행에 데이터 추가용)
        
        Returns:
            int: 다음 빈 행 번호 (1부터 시작)
        """
        try:
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().values().get(
                    spreadsheetId=sheet_id,
                    range=range_name,
                    valueRenderOption='FORMATTED_VALUE'
                ),
                f"find_next_empty_row({range_name})"
            )
            
            values = result.get('values', [])
            
            # 프로젝트 코드(A열)가 비어있는 첫 번째 행 찾기
            for i, row in enumerate(values):
                if i == 0:  # 헤더 행 스킵
                    continue
                    
                if not row or len(row) == 0 or not row[0] or not row[0].strip():
                    return i + 1  # 행 번호는 1부터 시작
            
            # 빈 행을 찾지 못한 경우 마지막 다음 행 반환
            return len(values) + 1
            
        except Exception as e:
            logger.error(f"빈 행 찾기 오류: {str(e)}")
            return None

    def append_row(self, sheet_id, values, range_name=None):
        """
        구글 시트의 다음 빈 행에 데이터 추가 (수식이 미리 설정된 행에 덮어쓰기)
        
        Args:
            sheet_id: 구글 시트 ID
            values: 추가할 데이터 리스트
            range_name: 데이터 범위 (사용하지 않음, 호환성용)
            
        Returns:
            dict: 추가 결과
        """
        try:
            # 다음 빈 행 번호 찾기
            next_row = self.find_next_empty_row(sheet_id)
            if not next_row:
                raise Exception("다음 빈 행을 찾을 수 없습니다")
            
            # 특정 행에 데이터 업데이트 (수식이 있는 빈 행에 덮어쓰기)
            #   범위 끝 = 값 개수만큼 (예전엔 'AS' 고정 → 열을 넣을 때마다 고쳐야 했음, 2026-10-22)
            actual_range = f'{main_sheet_name()}!A{next_row}:{column_letter(len(values) - 1)}{next_row}'
            body = {
                'values': [sheet_row_safe(values)]  # 수식 방지 (2026-11-13 보안 점검 2차)
            }
            
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().values().update(
                    spreadsheetId=sheet_id,
                    range=actual_range,
                    valueInputOption='USER_ENTERED',
                    body=body
                ),
                f"append_row(row={next_row})"
            )

            logger.debug(f"빈 행({next_row})에 데이터 추가 성공: {result.get('updatedCells', 0)}셀 업데이트")
            return result
            
        except Exception as e:
            logger.error(f"빈 행 데이터 추가 오류: {str(e)}")
            raise
    
    def update_row(self, sheet_id, row_number, values, range_name=None):
        """
        구글 시트의 특정 행 업데이트
        
        Args:
            sheet_id: 구글 시트 ID
            row_number: 행 번호 (1부터 시작)
            values: 업데이트할 데이터 리스트
            range_name: 데이터 범위 템플릿
            
        Returns:
            dict: 업데이트 결과
        """
        try:
            # 범위 설정 — 기본은 공사 현황 A~값 개수만큼 (2026-10-22, 예전 'AS' 고정)
            if not range_name:
                range_name = f'{main_sheet_name()}!A{{row}}:{column_letter(len(values) - 1)}{{row}}'
            actual_range = range_name.format(row=row_number)
            
            body = {
                'values': [sheet_row_safe(values)]  # 수식 방지 (2026-11-13 보안 점검 2차)
            }
            
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().values().update(
                    spreadsheetId=sheet_id,
                    range=actual_range,
                    valueInputOption='USER_ENTERED',
                    body=body
                ),
                f"update_row(row={row_number})"
            )

            logger.debug(f"행 업데이트 성공: {row_number}행, {result.get('updatedCells', 0)}셀")
            return result
            
        except Exception as e:
            logger.error(f"행 업데이트 오류: {str(e)}")
            raise
    
    def batch_update_cells(self, sheet_id, updates):
        """
        구글 시트의 여러 셀을 일괄 업데이트

        Args:
            sheet_id: 구글 시트 ID
            updates: 업데이트할 데이터 리스트 [{'range': 'A1', 'values': [['data']]}]

        Returns:
            dict: Google Sheets API 응답 (totalUpdatedCells 등 포함)

        Raises:
            Exception: API 호출 실패 시 발생한 예외를 그대로 전달
        """
        try:
            data = []
            for update in updates:
                data.append({
                    'range': update['range'],
                    'values': sheet_grid_safe(update['values'])  # 수식 방지 (2026-11-13 보안 점검 2차)
                })

            body = {
                'valueInputOption': 'USER_ENTERED',
                'data': data
            }

            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().values().batchUpdate(
                    spreadsheetId=sheet_id,
                    body=body
                ),
                f"batch_update_cells({len(data)} ranges)"
            )

            updated_cells = result.get('totalUpdatedCells', 0)
            logger.debug(f"배치 업데이트 성공: {updated_cells}개 셀 업데이트")
            return result

        except Exception as e:
            logger.error(f"배치 업데이트 오류: {str(e)}")
            raise
    
    def find_row_by_project_code(self, sheet_id, project_code, range_name=None, use_cache=True):
        """
        프로젝트 코드로 행 번호 찾기 (메모리 캐시 사용)

        Args:
            sheet_id: 구글 시트 ID
            project_code: 찾을 프로젝트 코드
            range_name: 검색할 범위 (None이면 환경 변수 GOOGLE_SHEET_NAME 사용)
            use_cache: 캐시 사용 여부 (기본: True)

        Returns:
            int: 행 번호 (없으면 None)
        """
        # 기본 시트명 (환경 변수에서 읽기)
        default_sheet_name = os.getenv('GOOGLE_SHEET_NAME', '공사 현황')

        # range_name이 None이면 기본값 설정
        if range_name is None:
            range_name = f"{default_sheet_name}!A:A"

        # range_name 형식 정규화 (방어 로직)
        if '!' not in range_name:
            # 시트명이 없으면 기본 시트명 추가
            range_name = f"{default_sheet_name}!{range_name}"
            logger.debug(f"[RANGE_NAME_NORMALIZE] 시트명 추가: {range_name}")

        # 캐시 확인 및 검증 (use_cache=True이고 캐시가 있으면)
        if use_cache and project_code in self._row_cache:
            cached_row = self._row_cache[project_code]
            logger.debug(f"[ROW_CACHE_HIT] {project_code} → 행 {cached_row} (검증 중...)")

            # 캐시 검증: 실제로 해당 행에 같은 프로젝트 코드가 있는지 확인
            try:
                sheet_name = range_name.split('!')[0] or default_sheet_name  # 빈 문자열 방어
                single_row_range = f"{sheet_name}!A{cached_row}"
                verify_result = self.service.spreadsheets().values().get(
                    spreadsheetId=sheet_id,
                    range=single_row_range
                ).execute()

                verify_values = verify_result.get('values', [])
                if verify_values and len(verify_values[0]) > 0 and verify_values[0][0] == project_code:
                    logger.debug(f"[ROW_CACHE_VALID] {project_code} → 행 {cached_row}")
                    return cached_row
                else:
                    # 캐시가 틀렸음 - 무효화하고 전체 검색으로 진행
                    actual_value = verify_values[0][0] if (verify_values and verify_values[0]) else '(빈 행)'
                    logger.warning(
                        f"[ROW_CACHE_INVALID] {project_code}: 캐시된 행 {cached_row}이 틀림 "
                        f"(실제 값: {actual_value}). 전체 검색으로 재시도"
                    )
                    del self._row_cache[project_code]
            except Exception as e:
                logger.warning(f"[ROW_CACHE_VERIFY_ERROR] {project_code}: {str(e)}. 전체 검색으로 재시도")
                if project_code in self._row_cache:
                    del self._row_cache[project_code]

        # 2026-07-08 SSL 재시도 로직 추가.
        # 이 함수는 _execute_with_retry를 안 거치는 직접 API 호출이라 SSL 에러 시 그대로
        # None 반환 → 상위 PUT handler가 "시트에서 찾을 수 없음" 500 응답. 매니저 저장 실패.
        # SSL 에러만 명시 감지 → 서비스 재초기화 후 즉시 재시도.
        max_ssl_retries = 2  # 총 (1 + 2) = 3회 시도
        last_exc = None
        for ssl_attempt in range(max_ssl_retries + 1):
            try:
                result = self.service.spreadsheets().values().get(
                    spreadsheetId=sheet_id,
                    range=range_name
                ).execute()

                values = result.get('values', [])

                for i, row in enumerate(values):
                    if row and len(row) > 0 and row[0] == project_code:
                        row_number = i + 1  # 1부터 시작하는 행 번호

                        # 캐시 저장
                        if use_cache:
                            self._row_cache[project_code] = row_number
                            logger.debug(f"[ROW_CACHE_SET] {project_code} → 행 {row_number}")

                        return row_number

                return None

            except ssl.SSLError as ssl_err:
                last_exc = ssl_err
                logger.warning(
                    f"[find_row/SSL] {project_code} SSL 에러 (시도 {ssl_attempt+1}/{max_ssl_retries+1}): {ssl_err}"
                )
                if ssl_attempt < max_ssl_retries:
                    try:
                        self.reset_service()
                        time.sleep(0.3 * (ssl_attempt + 1))
                    except Exception:
                        pass
                    continue
                logger.error(
                    f"[find_row/SSL] {project_code} SSL 재시도 {max_ssl_retries+1}회 모두 실패: {ssl_err}"
                )
                return None
            except Exception as e:
                # 재시도 대상 네트워크 예외 판별
                # (SSL·소켓 timeout·http.client.IncompleteRead — 2026-07-09 IncompleteRead 추가)
                is_network_err = False
                if HAS_REQUESTS and isinstance(e, requests.exceptions.SSLError):
                    is_network_err = True
                    err_kind = 'requests.SSL'
                else:
                    import http.client as _http_client
                    if isinstance(e, (_http_client.IncompleteRead, TimeoutError, ConnectionError)):
                        is_network_err = True
                        err_kind = type(e).__name__

                if is_network_err:
                    last_exc = e
                    logger.warning(
                        f"[find_row/{err_kind}] {project_code} 네트워크 에러 "
                        f"(시도 {ssl_attempt+1}/{max_ssl_retries+1}): {e}"
                    )
                    if ssl_attempt < max_ssl_retries:
                        try:
                            self.reset_service()
                            time.sleep(0.3 * (ssl_attempt + 1))
                        except Exception:
                            pass
                        continue
                    logger.error(
                        f"[find_row/{err_kind}] {project_code} 재시도 모두 실패: {e}"
                    )
                    return None
                # 그 외 예외는 재시도 없이 실패
                logger.error(f"행 찾기 오류: {str(e)}")
                return None
    
    def get_next_project_code(self, sheet_id, region_code='IT'):
        """
        다음 프로젝트 코드 생성
        
        Args:
            sheet_id: 구글 시트 ID
            region_code: 지역 코드 (예: IT, YG, JW 등)
            
        Returns:
            str: 새 프로젝트 코드
        """
        try:
            # 기존 데이터에서 해당 지역의 최대 번호 찾기
            df = self.get_sheet_data(sheet_id)
            
            if df.empty or '프로젝트 코드' not in df.columns:
                return f"G0001-{region_code}"
            
            # 해당 지역 코드가 포함된 프로젝트 코드 찾기
            region_projects = df[df['프로젝트 코드'].str.contains(f'-{region_code}', na=False)]
            
            if region_projects.empty:
                return f"G0001-{region_code}"
            
            # 번호 추출 및 최대값 찾기
            max_num = 0
            for code in region_projects['프로젝트 코드']:
                try:
                    # G0001-IT 형태에서 숫자 부분 추출
                    num_part = code.split('-')[0][1:]  # G 제거 후 숫자 부분
                    num = int(num_part)
                    max_num = max(max_num, num)
                except (ValueError, IndexError):
                    continue
            
            next_num = max_num + 1
            return f"G{next_num:04d}-{region_code}"
            
        except Exception as e:
            logger.error(f"프로젝트 코드 생성 오류: {str(e)}")
            return f"G0001-{region_code}"
    
    def get_column_mapping(self):
        """공사 현황 열 지도 {열 글자: 필드명} — 헤더 행 기준 (main_column_mapping, 2026-10-22).

        예전엔 여기 열 글자를 박아 둬서 열을 끼워 넣을 때마다(05-22 E 사업자명, 09-07 Z~AB 계산서)
        코드가 어긋났다. 이제 헤더를 읽으므로 시트에 열을 넣어도 따라간다. 기본 배치는
        _STATIC_COLUMN_MAPPING (헤더를 못 읽을 때만 사용).
        """
        return main_column_mapping(getattr(self, 'service', None))

    def get_field_to_letter(self):
        """필드명 → 컬럼 레터 (get_column_mapping 역방향, 단일 진실원천).

        하드코딩 레터 대신 이걸 써야 컬럼 시프트(예: 2026-09-07 Z/AA/AB 삽입) 시
        자동 정정됨. 예: get_field_to_letter()['공사 확정'] → 'AP'.
        """
        return {field: letter for letter, field in self.get_column_mapping().items()}

    # 인라인 편집(batch_update_fields)으로 바꿀 수 있는 필드 — 열 글자는 헤더 지도에서 (2026-10-22)
    _INLINE_EDIT_FIELDS = (
        '사업자', '발주처 담당자', '도급 구분', '발주처 연락처', '시공자', '발주처 이메일', '현장 주소',
        '공사 구분', '기계 분류', '브랜드', '공사 시작', '공사 종료', '공사 내용', '공사 확정',
        '견적서 및 계약서 폴더 경로', '유입 구분', '거래처명', '사업자명', '담당자',
    )

    def get_field_column_mapping(self):
        """인라인 편집용 {필드명: 열 글자} — 헤더 지도에서 편집 가능한 필드만.

        예전엔 따로 열 글자를 박은 두 번째 지도였다(05-22 시프트 때 같이 고쳐야 했음).
        """
        f2l = self.get_field_to_letter()
        return {f: f2l[f] for f in self._INLINE_EDIT_FIELDS if f in f2l}

    def get_field_to_index(self):
        """필드명 → 0-based 열 번호 (행 값 리스트에서 꺼낼 때). 예: ['계약금'] → 20."""
        return {field: column_index(letter) for letter, field in self.get_column_mapping().items()}

    def get_last_column_letter(self):
        """공사 현황 마지막 열 글자 (읽기·쓰기 범위 끝). 12-05 열 추가 뒤 AV (그 전 AT)."""
        return column_letter(max(column_index(l) for l in self.get_column_mapping()))

    def _fetch_current_cell_value(self, sheet_id, sheet_name, column, row_number, field_name):
        """
        단일 셀의 현재 값을 조회 (예외 처리 포함)

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            column: 컬럼 (A, B, C 등)
            row_number: 행 번호
            field_name: 필드명 (로깅용)

        Returns:
            str: 현재 값 (실패 시 빈 문자열)
        """
        try:
            result = self.service.spreadsheets().values().get(
                spreadsheetId=sheet_id,
                range=f'{sheet_name}!{column}{row_number}'
            ).execute()
            values = result.get('values', [['']])
            return values[0][0] if values and values[0] else ''
        except Exception as e:
            logger.warning(f"현재 값 조회 실패 ({field_name}): {e}")
            return ''

    def _collect_field_updates(self, sheet_id, sheet_name, row_number, field_data, field_column_mapping):
        """
        필드 데이터에서 변경사항을 수집하고 updates 배열 구성

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호
            field_data: 필드 데이터 딕셔너리
            field_column_mapping: 필드-컬럼 매핑

        Returns:
            tuple: (updates, old_values, changes)
        """
        updates = []
        old_values = {}
        changes = []

        for field_name, new_value in field_data.items():
            if field_name not in field_column_mapping:
                continue

            column = field_column_mapping[field_name]
            old_value = self._fetch_current_cell_value(
                sheet_id, sheet_name, column, row_number, field_name
            )
            old_values[field_name] = old_value

            # 변경사항이 있는 경우에만 업데이트 추가
            if str(old_value) != str(new_value):
                changes.append({
                    'field_name': field_name,
                    'old_value': old_value,
                    'new_value': new_value,
                    'column': column
                })
                updates.append({
                    'range': f'{sheet_name}!{column}{row_number}',
                    'values': [[new_value]]
                })
            # 값 조회가 실패했을 경우에도 업데이트 진행
            elif old_value == '' and new_value != '':
                updates.append({
                    'range': f'{sheet_name}!{column}{row_number}',
                    'values': [[new_value]]
                })

        return updates, old_values, changes

    def _execute_batch_update_request(self, sheet_id, updates):
        """
        batchUpdate API를 실행하고 업데이트된 셀 개수 반환

        Args:
            sheet_id: 구글 시트 ID
            updates: 업데이트할 데이터 배열

        Returns:
            int: 업데이트된 셀 개수

        Raises:
            Exception: API 호출 실패 시
        """
        batch_update_body = {
            'valueInputOption': 'USER_ENTERED',
            'data': sheet_data_safe(updates)  # 수식 방지 (2026-11-13 보안 점검 2차)
        }
        result = self.service.spreadsheets().values().batchUpdate(
            spreadsheetId=sheet_id,
            body=batch_update_body
        ).execute()
        return result.get('totalUpdatedCells', 0)

    def _build_batch_update_response(self, success, updated_cells, old_values, changes, error=None):
        """
        batch_update_fields의 응답 구조 생성

        Args:
            success: 성공 여부
            updated_cells: 업데이트된 셀 개수
            old_values: 이전 값 딕셔너리
            changes: 변경사항 배열
            error: 에러 메시지 (선택)

        Returns:
            dict: 응답 딕셔너리
        """
        response = {
            'success': success,
            'updated_cells': updated_cells,
            'old_values': old_values,
            'changes': changes
        }
        if error:
            response['error'] = error
        return response

    def batch_update_fields(self, sheet_id, sheet_name, row_number, field_data, project_code=None):
        """
        레거시 방식의 개별 필드 배치 업데이트 (batchUpdate API 사용)

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호 (1부터 시작)
            field_data: 필드 데이터 딕셔너리 {'필드명': '값', ...}
            project_code: 프로젝트 코드 (로깅용)

        Returns:
            dict: {
                'success': bool,
                'updated_cells': int,
                'old_values': dict,
                'changes': list
            }
        """
        try:
            # 1. 필드 매핑 조회
            field_column_mapping = self.get_field_column_mapping()

            # 2. 변경사항 수집
            updates, old_values, changes = self._collect_field_updates(
                sheet_id, sheet_name, row_number, field_data, field_column_mapping
            )

            # 3. 업데이트할 항목이 없으면 성공으로 반환
            if not updates:
                logger.info(f"업데이트할 변경사항이 없습니다: {project_code}")
                return self._build_batch_update_response(True, 0, old_values, [])

            # 4. batchUpdate API로 일괄 업데이트
            updated_cells = self._execute_batch_update_request(sheet_id, updates)
            logger.info(f"[SUCCESS] 필드 배치 업데이트 완료: {project_code}, {updated_cells}개 셀 업데이트")

            return self._build_batch_update_response(True, updated_cells, old_values, changes)

        except Exception as e:
            logger.error(f"[ERROR] 필드 배치 업데이트 실패: {project_code}, {str(e)}")
            return self._build_batch_update_response(False, 0, {}, [], error=str(e))

    def get_single_cell_value(self, sheet_id, sheet_name, column, row_number):
        """
        단일 셀 값 조회

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            column: 컬럼 (A, B, C 등)
            row_number: 행 번호 (1부터 시작)

        Returns:
            str: 셀 값
        """
        try:
            result = self.service.spreadsheets().values().get(
                spreadsheetId=sheet_id,
                range=f'{sheet_name}!{column}{row_number}'
            ).execute()
            values = result.get('values', [['']])
            return values[0][0] if values and values[0] else ''
        except Exception as e:
            logger.warning(f"셀 값 조회 실패 ({column}{row_number}): {e}")
            return ''

    def get_column_dropdown_values(self, sheet_id, sheet_name, column, scan_rows=200):
        """
        특정 컬럼의 데이터 유효성 검사(드롭다운) 값 목록을 조회.

        헤더 밑 N개 행을 스캔해 처음 발견된 dataValidation을 사용.
        ONE_OF_LIST (리터럴 목록) 및 ONE_OF_RANGE (다른 범위 참조) 둘 다 대응.

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름 (예: '공사 현황')
            column: 조회할 컬럼 letter (예: 'D')
            scan_rows: 헤더 이후 스캔할 행 수 (기본 200)

        Returns:
            dict: {'values': [...], 'source_row': int, 'condition_type': str, 'raw': dict}
                  values 는 빈 리스트일 수 있음.
        """
        result_meta = {'values': [], 'source_row': 0, 'condition_type': '', 'raw': None}
        try:
            cell_range = f"{sheet_name}!{column}2:{column}{scan_rows + 1}"
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().get(
                    spreadsheetId=sheet_id,
                    ranges=[cell_range],
                    includeGridData=True,
                    fields='sheets(data(startRow,rowData(values(dataValidation))))',
                ),
                f"get_column_dropdown_values({cell_range})"
            )
            sheets = result.get('sheets') or []
            if not sheets:
                logger.info(f"[DROPDOWN] sheets 비어있음 ({column})")
                return result_meta
            data_arr = sheets[0].get('data') or []
            if not data_arr:
                logger.info(f"[DROPDOWN] data 비어있음 ({column})")
                return result_meta

            found_dv = None
            found_row = 0
            for data in data_arr:
                start_row = data.get('startRow', 1)
                row_data = data.get('rowData') or []
                for offset, row in enumerate(row_data):
                    values = row.get('values') or []
                    if not values:
                        continue
                    dv = values[0].get('dataValidation')
                    if dv:
                        found_dv = dv
                        found_row = start_row + offset + 1  # 0-based → 1-based
                        break
                if found_dv:
                    break

            if not found_dv:
                logger.info(f"[DROPDOWN] {column}2:{column}{scan_rows + 1} 범위에서 dataValidation 없음")
                return result_meta

            condition = found_dv.get('condition') or {}
            cond_type = condition.get('type', '')
            cond_values = condition.get('values') or []
            result_meta['source_row'] = found_row
            result_meta['condition_type'] = cond_type
            result_meta['raw'] = found_dv

            if cond_type == 'ONE_OF_LIST':
                result_meta['values'] = [
                    str(v.get('userEnteredValue', '')).strip()
                    for v in cond_values
                    if v.get('userEnteredValue')
                ]
                return result_meta

            if cond_type == 'ONE_OF_RANGE' and cond_values:
                ref = cond_values[0].get('userEnteredValue', '')
                if ref.startswith('='):
                    ref = ref[1:]
                if not ref:
                    return result_meta
                try:
                    ref_result = self._execute_with_retry(
                        lambda: self.service.spreadsheets().values().get(
                            spreadsheetId=sheet_id,
                            range=ref,
                        ),
                        f"get_column_dropdown_values.ref({ref})"
                    )
                    ref_rows = ref_result.get('values') or []
                    seen = []
                    for row in ref_rows:
                        for cell in row:
                            v = str(cell or '').strip()
                            if v and v not in seen:
                                seen.append(v)
                    result_meta['values'] = seen
                    return result_meta
                except Exception as ref_exc:
                    logger.warning(f"[DROPDOWN] 참조 범위 조회 실패 ({ref}): {ref_exc}")
                    return result_meta

            return result_meta
        except Exception as exc:
            logger.warning(f"[DROPDOWN] 유효성 검사 조회 실패 ({column}): {exc}")
            return result_meta

    def get_row_values(self, sheet_id, sheet_name, row_number, start_col='A', end_col=None, value_render_option='FORMATTED_VALUE'):
        """
        특정 행의 값을 조회 (재시도/로깅/모니터링 포함)

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호 (1부터 시작)
            start_col: 시작 컬럼 (기본값: 'A')
            end_col: 끝 컬럼 (없으면 공사 현황 마지막 열)
            value_render_option: 값 렌더링 옵션
                - 'FORMATTED_VALUE': 포맷된 값 (기본값)
                - 'UNFORMATTED_VALUE': 포맷되지 않은 원시 값
                - 'FORMULA': 수식 포함

        Returns:
            list: 행의 값들 (빈 리스트 반환 가능)

        Raises:
            Exception: API 호출 실패 시 (재시도 후에도 실패하면)
        """
        if end_col or start_col != 'A':
            end_col = end_col or self.get_last_column_letter()
            row_range = f'{sheet_name}!{start_col}{row_number}:{end_col}{row_number}'
        else:   # 행 전체 — 열 지도(1분 캐시)가 옛 배치여도 끝 열(_version)까지 받는다 (2026-12-05)
            row_range = f'{sheet_name}!{row_number}:{row_number}'

        # _execute_with_retry를 사용하여 재시도/로깅/모니터링 적용
        result = self._execute_with_retry(
            lambda: self.service.spreadsheets().values().get(
                spreadsheetId=sheet_id,
                range=row_range,
                valueRenderOption=value_render_option
            ),
            operation_name=f"행 값 조회 (Sheet: {sheet_name}, Row: {row_number}, Range: {start_col}-{end_col})"
        )

        # 값 추출 (값이 없으면 빈 리스트)
        values = result.get('values', [[]])
        return values[0] if values else []

    def _column_letter_to_number(self, col):
        """
        컬럼 문자를 숫자 인덱스로 변환 (A->0, B->1, Z->25, AA->26, ...)

        Args:
            col: 컬럼 문자 (A, B, ..., Z, AA, AB, ...)

        Returns:
            int: 0-based 컬럼 인덱스
        """
        num = 0
        for char in col.upper():
            num = num * 26 + (ord(char) - ord('A') + 1)
        return num - 1

    def _number_to_column_letter(self, n):
        """
        숫자 인덱스를 컬럼 문자로 변환 (0->A, 1->B, 25->Z, 26->AA, ...)

        Args:
            n: 0-based 컬럼 인덱스

        Returns:
            str: 컬럼 문자
        """
        result = ""
        while n >= 0:
            result = chr(n % 26 + ord('A')) + result
            n = n // 26 - 1
            if n < 0:
                break
        return result

    def get_cell_notes(self, sheet_id, sheet_name='공사 현황', columns=None):
        """
        특정 컬럼들의 셀 노트(댓글)를 모두 가져오기

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            columns: 읽을 컬럼 리스트 (기본: U, V, W = 계약금, 중도금, 잔금 — 2026-07 컬럼 시프트 반영)

        Returns:
            dict: {
                행번호(1-based): {
                    'U': '계약금 메모',
                    'V': '중도금 메모',
                    'W': '잔금 메모'
                }
            }

        Example:
            {
                5: {'U': '입금일: 2025-01-10\\n입금자: 홍길동', 'V': '입금일: 2025-02-15\\n입금자: 김철수'},
                10: {'W': '입금일: 2025-03-20\\n입금자: 이영희'}
            }
        """
        if not columns:   # 기본: 계약금·중도금·잔금 열 (헤더 지도 기준)
            _f2l = self.get_field_to_letter()
            columns = [_f2l['계약금'], _f2l['중도금'], _f2l['잔금']]
        try:
            # 컬럼 범위 구성 (예: T:V) — 글자 비교 말고 열 번호로 (Z < AA)
            start_col = min(columns, key=column_index)
            end_col = max(columns, key=column_index)
            range_name = f"{sheet_name}!{start_col}:{end_col}"

            logger.info(f"[GET_CELL_NOTES] 셀 노트 읽기 시작: {range_name}")

            # includeGridData=True로 노트를 가져오되 fields 로 '노트·시작 위치'만 (2026-11-15).
            #   예전엔 5열×4천 행의 값·서식·색까지 통째로 받아 3분마다 4.3초 걸렸고, 큰 응답을 푸는 동안
            #   서버 전체가 느려졌다. 다른 메모 읽기(payment_sync·fund_transfer 등)는 이미 이렇게 한다.
            result = self._execute_with_retry(
                lambda: self.service.spreadsheets().get(
                    spreadsheetId=sheet_id,
                    ranges=[range_name],
                    includeGridData=True,
                    fields='sheets(data(startRow,startColumn,rowData(values(note))))',
                ),
                f"get_cell_notes({range_name})"
            )

            notes_by_row = {}
            sheets = result.get('sheets', [])

            if not sheets:
                logger.warning(f"[GET_CELL_NOTES] 시트를 찾을 수 없습니다: {sheet_name}")
                return notes_by_row

            # 첫 번째 시트의 gridData 파싱
            for sheet in sheets:
                grid_data = sheet.get('data', [])

                for data in grid_data:
                    start_row = data.get('startRow', 0)  # 0-based
                    start_col = data.get('startColumn', 0)  # 0-based

                    row_data_list = data.get('rowData', [])

                    for row_idx, row_data in enumerate(row_data_list):
                        actual_row = start_row + row_idx + 1  # 1-based 행번호

                        values = row_data.get('values', [])

                        for col_idx, cell_data in enumerate(values):
                            # 셀에 노트가 있는지 확인
                            note = cell_data.get('note')

                            if note:
                                actual_col_index = start_col + col_idx
                                col_letter = self._number_to_column_letter(actual_col_index)

                                # 해당 컬럼이 요청한 컬럼 리스트에 있는지 확인
                                if col_letter in columns:
                                    if actual_row not in notes_by_row:
                                        notes_by_row[actual_row] = {}
                                    notes_by_row[actual_row][col_letter] = note

            logger.info(f"[GET_CELL_NOTES] 완료: {len(notes_by_row)}개 행에서 노트 발견")

            # 디버그 로깅 (처음 3개 행만)
            # RequestContextLogger와 호환성 문제로 가드 제거 (logger가 레벨 체크 수행)
            if notes_by_row:
                sample_rows = list(notes_by_row.items())[:self.DEBUG_SAMPLE_NOTES]
                for row_num, notes in sample_rows:
                    logger.debug(f"  행 {row_num}: {notes}")

            return notes_by_row

        except Exception as e:
            logger.error(f"[ERROR] 셀 노트 읽기 오류: {str(e)}")
            import traceback
            logger.error(f"스택 트레이스:\n{traceback.format_exc()}")
            return {}

    # ========================================================================
    # 헬퍼 함수: update_cell_note() 리팩토링
    # ========================================================================

    def _parse_cell_address_for_note(self, cell_address):
        """
        셀 주소 파싱 (예: 'T5' → col_letter='T', row_number=5)

        Args:
            cell_address: 셀 주소 (예: 'T5', 'U10', 'V20')

        Returns:
            tuple: (col_letter, row_number, col_index, row_index)
        """
        logger.debug(f"[MEMO_SAVE_STEP_2] 셀 주소 파싱 시작: {cell_address}")
        col_letter = ''.join(filter(str.isalpha, cell_address))
        row_number = int(''.join(filter(str.isdigit, cell_address)))
        col_index = self._column_letter_to_number(col_letter)
        row_index = row_number - 1  # 0-based
        logger.debug(f"[MEMO_SAVE_STEP_2] 파싱 완료: 행={row_index}, 열={col_index}")
        return col_letter, row_number, col_index, row_index

    def _create_note_batch_request(self, numeric_sheet_id, row_index, col_index, note_text):
        """
        셀 노트 업데이트를 위한 batchUpdate 요청 생성

        Args:
            numeric_sheet_id: 시트 ID (숫자)
            row_index: 행 인덱스 (0-based)
            col_index: 열 인덱스 (0-based)
            note_text: 메모 내용 (None이면 삭제)

        Returns:
            list: batchUpdate requests
        """
        logger.debug(f"[MEMO_SAVE_STEP_3] batchUpdate 요청 생성 시작")
        requests = [{
            'updateCells': {
                'range': {
                    'sheetId': numeric_sheet_id,
                    'startRowIndex': row_index,
                    'endRowIndex': row_index + 1,
                    'startColumnIndex': col_index,
                    'endColumnIndex': col_index + 1
                },
                'rows': [{
                    'values': [{
                        'note': note_text if note_text else None
                    }]
                }],
                'fields': 'note'
            }
        }]
        logger.debug(f"[MEMO_SAVE_STEP_3] 요청 생성 완료")
        return requests

    def _execute_note_api_with_monitoring(self, sheet_id, requests, cell_address, process):
        """
        Google Sheets API 호출 (메모리 모니터링 포함)

        Args:
            sheet_id: 구글 시트 ID
            requests: batchUpdate 요청 리스트
            cell_address: 셀 주소 (로깅용)
            process: psutil.Process 객체

        Returns:
            result: API 응답 객체
        """
        logger.debug(f"[MEMO_SAVE_STEP_4] Google Sheets API 호출 시작 (CRITICAL SECTION)")

        # API 호출 전 메모리 체크
        pre_api_memory = process.memory_info().rss / 1024 / 1024
        logger.debug(f"[MEMO_SAVE_STEP_4] API 호출 전 메모리: {pre_api_memory:.1f}MB")

        result = self._execute_with_retry(
            lambda: self.service.spreadsheets().batchUpdate(
                spreadsheetId=sheet_id,
                body={'requests': requests}
            ),
            f"update_cell_note({cell_address})"
        )

        # API 호출 후 메모리 체크
        post_api_memory = process.memory_info().rss / 1024 / 1024
        memory_increase = post_api_memory - pre_api_memory
        logger.debug(f"[MEMO_SAVE_STEP_4] API 호출 후 메모리: {post_api_memory:.1f}MB (증가: {memory_increase:+.1f}MB)")

        logger.debug(f"[MEMO_SAVE_STEP_4] Google Sheets API 호출 성공")
        return result


    def _log_note_operation_error(self, e, cell_address, elapsed_time, memory_change, process):
        """
        셀 노트 저장 실패 시 상세 에러 로깅

        Args:
            e: 발생한 예외
            cell_address: 셀 주소
            elapsed_time: 소요 시간
            memory_change: 메모리 변화량
            process: psutil.Process 객체
        """
        import sys
        import traceback

        logger.error(f"[MEMO_SAVE_ERROR] 셀: {cell_address}")
        logger.error(f"[MEMO_SAVE_ERROR] 에러 타입: {type(e).__name__}")
        logger.error(f"[MEMO_SAVE_ERROR] 에러 메시지: {str(e)}")
        logger.error(f"[MEMO_SAVE_ERROR] 소요시간: {elapsed_time:.2f}초")
        logger.error(f"[MEMO_SAVE_ERROR] 메모리 변화: {memory_change:+.1f}MB")

        import threading
        logger.error(f"[MEMO_SAVE_ERROR] 스레드: {threading.current_thread().name}")
        logger.error(f"[MEMO_SAVE_ERROR] Python 버전: {sys.version}")

        stack_trace = traceback.format_exc()
        logger.error(f"[MEMO_SAVE_ERROR] 스택 트레이스:\n{stack_trace}")

        # 시스템 리소스 정보 덤프
        try:
            cpu_percent = process.cpu_percent(interval=0.1)
            open_files = len(process.open_files())
            num_threads = process.num_threads()
            logger.error(f"[MEMO_SAVE_ERROR] 시스템 상태: CPU={cpu_percent}%, 열린파일={open_files}, 스레드수={num_threads}")
        except Exception as resource_error:
            logger.warning(f"처리 중 오류 무시: {resource_error}")

    # ========================================================================
    # 메인 함수 (리팩토링됨)
    # ========================================================================

    def get_cell_value(self, sheet_id, sheet_name, cell_address):
        """특정 셀의 값(숫자/문자) 조회 — UNFORMATTED_VALUE. 없으면 '' 반환.

        노트(update_cell_note)와 별개인 '셀 값'을 읽는다. 수금 인입에서 기존
        U/V/W 금액에 이번 입금을 합산하기 위해 사용.
        """
        with self._lock:
            try:
                range_name = f"'{sheet_name}'!{cell_address}"
                result = self._execute_with_retry(
                    lambda: self.service.spreadsheets().values().get(
                        spreadsheetId=sheet_id,
                        range=range_name,
                        valueRenderOption='UNFORMATTED_VALUE',
                    ),
                    f"get_cell_value({cell_address})",
                )
                vals = (result or {}).get('values', [])
                if vals and vals[0]:
                    return vals[0][0]
                return ''
            except Exception as e:
                logger.error(f"[CELL_VALUE_GET] {cell_address} 조회 실패: {e}")
                return ''

    def get_cell_formula(self, sheet_id, sheet_name, cell_address):
        """특정 셀의 계산식(수식 칸이면 '=...', 아니면 값) — FORMULA render. 실패·빈칸이면 ''.

        나눠 내는 공사 총액 2 계산식 맞춤(payer_split.sync_total2_formula)에서 지금 식을 비교하려고 추가
        (2026-10-21). get_cell_value 는 계산 결과만 준다.
        """
        with self._lock:
            try:
                result = self._execute_with_retry(
                    lambda: self.service.spreadsheets().values().get(
                        spreadsheetId=sheet_id,
                        range=f"'{sheet_name}'!{cell_address}",
                        valueRenderOption='FORMULA',
                    ),
                    f"get_cell_formula({cell_address})",
                )
                vals = (result or {}).get('values', [])
                return vals[0][0] if vals and vals[0] else ''
            except Exception as e:
                logger.error(f"[CELL_FORMULA_GET] {cell_address} 조회 실패: {e}")
                return ''

    def get_row_map(self, sheet_id, sheet_name, row, last_col=None):
        """한 행 값을 한 번에 — {컬럼 레터: 값} (UNFORMATTED_VALUE, 빈 끝칸은 키 없음). 실패 시 None.

        같은 행 여러 칸을 칸마다 get_cell_value 로 읽으면 칸당 0.5~0.7초씩 쌓인다(수금 인입·반환
        기록에서 칸 10여 개 → 6~8초). 한 번에 읽어 dict 로 (2026-10-15 R4101 반환 기록 지연).

        ⚠️ 이름 주의: 처음엔 get_row_values 로 추가돼 위쪽 기존 get_row_values(row_number=…, list 반환,
        PM 프로젝트 수정 PUT 이 사용)를 덮어써 PM 저장이 전부 500 이 났다(2026-10-16 08:23~). 같은
        클래스에 같은 이름 메서드를 두면 뒤엣것이 조용히 이긴다 — 새 메서드는 고유한 이름으로.
        """
        # 끝 열을 안 주면 행 전체 — 열 지도(1분 캐시)와 상관없이 모든 칸 (2026-12-05)
        rng = f"'{sheet_name}'!A{row}:{last_col}{row}" if last_col else f"'{sheet_name}'!{row}:{row}"
        with self._lock:
            try:
                result = self._execute_with_retry(
                    lambda: self.service.spreadsheets().values().get(
                        spreadsheetId=sheet_id,
                        range=rng,
                        valueRenderOption='UNFORMATTED_VALUE',
                    ),
                    f"get_row_map({row})",
                )
                vals = ((result or {}).get('values') or [[]])[0]
                return {self._number_to_column_letter(i): v for i, v in enumerate(vals)}
            except Exception as e:
                logger.error(f"[ROW_VALUES_GET] {row}행 조회 실패: {e}")
                return None

    def update_cell_value(self, sheet_id, sheet_name, cell_address, value):
        """특정 셀의 값(숫자/문자) 기록 (스레드 안전, 재시도). USER_ENTERED.

        노트가 아닌 '셀 값'을 쓴다. 수금 인입에서 U/V/W 금액 값 기록에 사용.
        """
        with self._lock:
            try:
                range_name = f"'{sheet_name}'!{cell_address}"
                body = {'values': [[sheet_cell_safe(value)]]}  # 수식 방지 (2026-11-13 보안 점검 2차)
                self._execute_with_retry(
                    lambda: self.service.spreadsheets().values().update(
                        spreadsheetId=sheet_id,
                        range=range_name,
                        valueInputOption='USER_ENTERED',
                        body=body,
                    ),
                    f"update_cell_value({cell_address})",
                )
                logger.info(f"[CELL_VALUE_SET] {cell_address} = {value}")
                return True
            except Exception as e:
                logger.error(f"[CELL_VALUE_SET] {cell_address} 기록 실패: {e}")
                return False

    def update_cell_note(self, sheet_id, sheet_name, cell_address, note_text):
        """
        특정 셀에 노트(댓글) 추가/수정/삭제 (스레드 안전, 상세 로깅) - 리팩토링됨

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            cell_address: 셀 주소 (예: 'T5', 'U10', 'V20')
            note_text: 메모 내용 (None 또는 빈 문자열이면 댓글 삭제)

        Returns:
            bool: 성공 여부

        Example:
            manager.update_cell_note(sheet_id, '공사 현황', 'T5', '입금일: 2025-01-10\\n입금자: 홍길동')
            manager.update_cell_note(sheet_id, '공사 현황', 'U10', None)  # 댓글 삭제
        """
        import psutil
        import threading

        # 스레드 안전성 확보: 동시에 여러 메모 저장 방지
        with self._lock:
            start_time = time.time()
            process = psutil.Process()
            initial_memory = process.memory_info().rss / 1024 / 1024  # MB

            try:
                logger.info(f"[MEMO_SAVE_START] 셀: {cell_address}, 스레드: {threading.current_thread().name}, 메모리: {initial_memory:.1f}MB")

                # 1단계: 시트 ID 가져오기
                logger.debug(f"[MEMO_SAVE_STEP_1] 시트 ID 조회 시작: {sheet_name}")
                numeric_sheet_id = self.get_sheet_id_by_name(sheet_id, sheet_name)
                logger.debug(f"[MEMO_SAVE_STEP_1] 시트 ID 조회 완료: {numeric_sheet_id}")

                # 2단계: 셀 주소 파싱
                col_letter, row_number, col_index, row_index = self._parse_cell_address_for_note(cell_address)

                # 3단계: batchUpdate 요청 생성
                requests = self._create_note_batch_request(numeric_sheet_id, row_index, col_index, note_text)

                # 4단계: Google Sheets API 호출 (메모리 모니터링 포함)
                result = self._execute_note_api_with_monitoring(sheet_id, requests, cell_address, process)

                # 5단계: 완료 처리
                elapsed_time = time.time() - start_time
                action = "삭제" if not note_text else "저장"
                note_preview = note_text[:self.NOTE_PREVIEW_LENGTH] + '...' if note_text and len(note_text) > self.NOTE_PREVIEW_LENGTH else (note_text or 'N/A')

                final_memory = process.memory_info().rss / 1024 / 1024
                total_memory_change = final_memory - initial_memory

                logger.info(f"[MEMO_SAVE_SUCCESS] {cell_address}: {note_preview}")
                logger.info(f"[MEMO_SAVE_PERF] 소요시간: {elapsed_time:.2f}초, 메모리 변화: {total_memory_change:+.1f}MB")

                # 메모리 크래시 방지: API 응답 객체 명시적 정리
                try:
                    del result
                    import gc
                    gc.collect()
                    logger.debug(f"[MEMO_SAVE_CLEANUP] API 응답 객체 정리 완료, 가비지 컬렉션 실행")
                except Exception as cleanup_error:
                    logger.debug(f"[MEMO_SAVE_CLEANUP] 정리 중 경고: {cleanup_error}")

                return True

            except Exception as e:
                elapsed_time = time.time() - start_time
                final_memory = process.memory_info().rss / 1024 / 1024
                memory_change = final_memory - initial_memory

                self._log_note_operation_error(e, cell_address, elapsed_time, memory_change, process)
                return False

    def get_cell_note(self, sheet_id, sheet_name, cell_address):
        """
        특정 셀의 노트(댓글) 조회

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            cell_address: 셀 주소 (예: 'T5')

        Returns:
            str: 노트 내용 (없으면 None)
        """
        # 그 셀 하나만 노트 필드로 조회 (2026-10-15) — 예전엔 열 전체를 includeGridData 로 읽어
        #   (값·서식 포함, 약 1.3초) 수금 인입·반환 기록이 느렸다. 실패하면 아래 열 전체 방식으로.
        try:
            with self._lock:
                result = self._execute_with_retry(
                    lambda: self.service.spreadsheets().get(
                        spreadsheetId=sheet_id, ranges=[f"'{sheet_name}'!{cell_address}"],
                        includeGridData=True, fields='sheets.data.rowData.values.note'),
                    f"get_cell_note({cell_address})",
                )
            for sh in (result or {}).get('sheets', []) or []:
                for data in sh.get('data', []) or []:
                    for rd in data.get('rowData', []) or []:
                        for cv in rd.get('values', []) or []:
                            if cv.get('note'):
                                return cv['note']
            return None
        except Exception as e:
            logger.warning(f"셀 노트 단건 조회 실패 — 열 전체로 재시도 ({cell_address}): {e}")
        try:
            col_letter = ''.join(filter(str.isalpha, cell_address))

            # 해당 컬럼의 모든 노트 가져오기
            notes = self.get_cell_notes(sheet_id, sheet_name, [col_letter])

            # 행 번호 추출
            row_number = int(''.join(filter(str.isdigit, cell_address)))

            # 해당 행의 노트 반환
            if row_number in notes and col_letter in notes[row_number]:
                return notes[row_number][col_letter]

            return None

        except Exception as e:
            logger.warning(f"셀 노트 조회 실패 ({cell_address}): {e}")
            return None

    def get_cell_note_checked(self, sheet_id, sheet_name, cell_address):
        """get_cell_note 와 같지만 읽지 못하면 NoteReadError — 메모가 없으면 None.

        열 전체로 다시 읽는 대체 경로(get_cell_notes)는 실패해도 빈 dict 를 돌려줘 '없음'과 구분이 안 되므로
        쓰지 않는다. 직접 쓰지 말고 read_note_for_append 로 부를 것."""
        try:
            with self._lock:
                result = self._execute_with_retry(
                    lambda: self.service.spreadsheets().get(
                        spreadsheetId=sheet_id, ranges=[f"'{sheet_name}'!{cell_address}"],
                        includeGridData=True, fields='sheets.data.rowData.values.note'),
                    f"get_cell_note_checked({cell_address})",
                )
        except Exception as e:
            logger.warning(f"셀 노트 조회 실패 — 덧붙여 쓰기 중단 ({cell_address}): {e}")
            raise NoteReadError(f"{cell_address} 메모를 읽지 못함: {e}") from e
        if not isinstance(result, dict):
            raise NoteReadError(f"{cell_address} 메모 응답 이상: {type(result).__name__}")
        for sh in result.get('sheets', []) or []:
            for data in sh.get('data', []) or []:
                for rd in data.get('rowData', []) or []:
                    for cv in rd.get('values', []) or []:
                        if cv.get('note'):
                            return cv['note']
        return None



    def _execute_row_update(self, sheet_id, sheet_name, row_number, row_values):
        """행 데이터 업데이트 실행

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호 (1부터 시작)
            row_values: 행 데이터 리스트

        Returns:
            int: 업데이트된 셀 수
        """
        range_name = f'{sheet_name}!A{row_number}:{self.get_last_column_letter()}{row_number}'  # 마지막 열까지 (잘림 방지)
        body = {'values': [sheet_row_safe(row_values)]}  # 수식 방지 (2026-11-13 보안 점검 2차)

        row_result = self._execute_with_retry(
            lambda: self.service.spreadsheets().values().update(
                spreadsheetId=sheet_id,
                range=range_name,
                valueInputOption='USER_ENTERED',
                body=body
            ),
            f"update_row_batch(row={row_number})"
        )

        updated_cells = row_result.get('updatedCells', 0)
        logger.info(f"[BATCH_UPDATE] 행 업데이트 완료: {row_number}행, {updated_cells}셀")

        return updated_cells


    def _build_cell_notes_batch_requests(self, cell_notes, numeric_sheet_id):
        """셀 노트 배치 업데이트 요청 리스트 생성

        Args:
            cell_notes: 셀 노트 딕셔너리 {cell_address: note_text}
            numeric_sheet_id: 시트의 숫자 ID

        Returns:
            list: batchUpdate 요청 리스트
        """
        batch_requests = []

        for cell_address, note_text in cell_notes.items():
            # 셀 주소 파싱
            col_letter = ''.join(filter(str.isalpha, cell_address))
            row_num = int(''.join(filter(str.isdigit, cell_address)))
            col_index = self._column_letter_to_number(col_letter)
            row_index = row_num - 1  # 0-based

            # 메모 업데이트 요청 생성
            batch_requests.append({
                'repeatCell': {
                    'range': {
                        'sheetId': numeric_sheet_id,
                        'startRowIndex': row_index,
                        'endRowIndex': row_index + 1,
                        'startColumnIndex': col_index,
                        'endColumnIndex': col_index + 1
                    },
                    'cell': {
                        'note': note_text if note_text else None
                    },
                    'fields': 'note'
                }
            })

        return batch_requests


    def _execute_cell_notes_batch(self, sheet_id, batch_requests):
        """셀 노트 배치 업데이트 실행

        Args:
            sheet_id: 구글 시트 ID
            batch_requests: batchUpdate 요청 리스트

        Returns:
            int: 업데이트된 메모 수
        """
        if not batch_requests:
            return 0

        body = {'requests': batch_requests}
        self._execute_with_retry(
            lambda: self.service.spreadsheets().batchUpdate(
                spreadsheetId=sheet_id,
                body=body
            ),
            f"update_notes_batch({len(batch_requests)} notes)"
        )

        notes_count = len(batch_requests)
        logger.info(f"[BATCH_UPDATE] 메모 업데이트 완료: {notes_count}개 메모")

        return notes_count


    def _log_batch_update_summary(self, row_number, notes_updated, api_calls, elapsed_time):
        """배치 업데이트 완료 요약 로그

        Args:
            row_number: 업데이트된 행 번호
            notes_updated: 업데이트된 메모 수
            api_calls: 총 API 호출 수
            elapsed_time: 소요 시간 (초)
        """
        logger.info(
            f"[BATCH_UPDATE] 완료: 행 {row_number} + {notes_updated}개 메모, "
            f"API 호출 {api_calls}회, 소요시간 {elapsed_time:.2f}초"
        )


    # ============================================
    # 메인 함수 (Refactored Main Function)
    # ============================================

    def update_row_with_notes_batch(self, sheet_id, sheet_name, row_number, row_values, cell_notes=None):
        """
        행 데이터와 여러 셀 노트를 Batch로 업데이트 (통합편집 최적화)

        Args:
            sheet_id: 구글 시트 ID
            sheet_name: 시트 이름
            row_number: 행 번호 (1부터 시작)
            row_values: 행 데이터 리스트 (39개 컬럼)
            cell_notes: 셀 노트 딕셔너리 {cell_address: note_text}
                       예: {'T5': '메모1', 'U5': '메모2', 'V5': None}

        Returns:
            dict: {
                'row_updated': bool,
                'notes_updated': int,
                'total_api_calls': int
            }

        Example:
            manager.update_row_with_notes_batch(
                sheet_id='abc123',
                sheet_name='공사 현황',
                row_number=5,
                row_values=['G0001-IT', '강성환', ...],
                cell_notes={'T5': '계약금 메모', 'U5': '중도금 메모', 'V5': None}
            )
        """
        import time
        start_time = time.time()
        api_calls = 0

        try:
            # 1. 행 데이터 업데이트
            self._execute_row_update(sheet_id, sheet_name, row_number, row_values)
            api_calls += 1

            # 2. 셀 노트 Batch 업데이트
            notes_updated = 0
            if cell_notes:
                # 시트 ID 조회
                numeric_sheet_id = self.get_sheet_id_by_name(sheet_id, sheet_name)

                # Batch 요청 생성
                batch_requests = self._build_cell_notes_batch_requests(cell_notes, numeric_sheet_id)

                # Batch 실행
                notes_updated = self._execute_cell_notes_batch(sheet_id, batch_requests)
                if batch_requests:
                    api_calls += 1

            # 3. 완료 로그 및 결과 반환
            elapsed_time = time.time() - start_time
            self._log_batch_update_summary(row_number, notes_updated, api_calls, elapsed_time)

            return {
                'row_updated': True,
                'notes_updated': notes_updated,
                'total_api_calls': api_calls
            }

        except Exception as e:
            logger.error(f"[BATCH_UPDATE] 실패: {str(e)}")
            raise



    def clear_row_cache(self):
        """프로젝트 코드 → 행번호 캐시 초기화"""
        self._row_cache.clear()
        logger.debug("[ROW_CACHE] 캐시 초기화")

def test_google_sheets_connection():
    """구글 시트 연결 테스트 함수"""
    from dotenv import load_dotenv
    load_dotenv()
    
    sheet_id = os.getenv('GOOGLE_SHEET_ID')
    if not sheet_id:
        print("GOOGLE_SHEET_ID가 .env 파일에 설정되지 않았습니다.")
        return
    
    try:
        manager = GoogleSheetsManager()
        if manager.validate_connection(sheet_id):
            print("[SUCCESS] 구글 시트 연결 성공!")
            
            # 샘플 데이터 가져오기
            df = manager.get_sheet_data(sheet_id)
            print(f"[STATS] 데이터 크기: {df.shape}")
            print(f"[INFO] 컬럼 수: {len(df.columns)}")
        else:
            print("[ERROR] 구글 시트 연결 실패")
    except Exception as e:
        print(f"[ERROR] 오류 발생: {str(e)}")

if __name__ == "__main__":
    test_google_sheets_connection()
