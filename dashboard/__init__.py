"""
Flask Dashboard Application Factory
모든 환경에서 사용되는 중앙 애플리케이션 팩토리
"""

import os
import sys
import logging
from flask import Flask

# Windows CP949 콘솔 인코딩으로 인한 로그 traceback 방지 (2026-07-22):
# 이모지 (⚠️, —, ⏳ 등) 를 로그로 출력할 때 UnicodeEncodeError → traceback 폭주.
# 서비스 동작에는 영향 없지만 stderr 잡음. sys.stdout/stderr 를 UTF-8 로 강제 재구성.
# Python 3.7+ reconfigure() 필요. errors='replace' 로 안 매핑되는 문자도 안전.
if sys.stdout and hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
if sys.stderr and hasattr(sys.stderr, 'reconfigure'):
    try:
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
from flask_compress import Compress
from werkzeug.middleware.proxy_fix import ProxyFix

# 설정 시스템 가져오기
from dashboard.config import get_config

# 유틸리티 및 서비스 초기화
from dashboard.utils.logging_config import setup_logging, get_logger

# 환경 검증 및 초기화
from dashboard.utils.env_validator import validate_dashboard_env
from dashboard.utils.frontend_helpers import init_frontend_helpers
from dashboard.utils.background_prefetch import init_background_prefetch
from dashboard.utils.api_usage_monitor import setup_api_alerts

logger = get_logger(__name__)

# SocketIO 설정 상수
SOCKETIO_MAX_HTTP_BUFFER_SIZE = 10 * 1024 * 1024  # 10MB - 대용량 데이터 처리
SOCKETIO_PING_TIMEOUT = 10  # 10초 후 응답 없으면 연결 종료
SOCKETIO_PING_INTERVAL = 5  # 5초마다 ping 체크


def _engineio_log_filter(record) -> bool:
    """engineio.server 로그 거름 — 브라우저 쪽 끊김이 남기는 정상 소음.

    - 'Invalid session': 재시작 직후 옛 세션으로 재접속(자동 재연결) → 버림 (2026-10-28 4차, 3일 50건).
    - 'Session is disconnected': 이미 끊긴 세션으로 신호가 옴(탭 여러 개 닫기·절전 복귀 등) →
      WARNING 으로 낮춤. 프로세스마다 첫 1건이 ERROR 로 찍혀 Sentry·관리자 알림이 갔음 (2026-11-10).
      필터는 Sentry 의 callHandlers 앞에서 돌므로 낮춘 단계가 그대로 적용됨.
    """
    msg = record.getMessage()
    if 'Invalid session' in msg:
        return False
    if 'Session is disconnected' in msg and record.levelno > logging.WARNING:
        record.levelno, record.levelname = logging.WARNING, 'WARNING'
    return True

def create_app(config_name=None, config_overrides=None, enable_socketio=True):
    """
    Flask 앱 팩토리 함수

    다양한 환경(run_server.py, 테스트, WSGI 서버)에서
    앱 인스턴스를 생성할 수 있도록 표준화된 팩토리

    Args:
        config_name: 환경 설정 이름 ('development', 'production', 'testing')
        config_overrides: 추가 설정 딕셔너리
        enable_socketio: SocketIO 사용 여부 (기본값: True)

    Returns:
        tuple: (Flask 앱 인스턴스, SocketIO 인스턴스 또는 None)
    """

    # Waitress queue depth warning 억제 (2026-07-08)
    # SocketIO polling long-poll이 스레드 점유하는 특성상 depth 50~100 정상.
    # 매 요청마다 warning이 로그 스팸 유발하므로 ERROR 이상만 표시.
    logging.getLogger('waitress.queue').setLevel(logging.ERROR)

    # Sentry 에러 모니터링 (SENTRY_DSN 환경변수 있을 때만 활성화)  # noqa: E501
    # DSN 없으면 no-op이라 안전. 사용자가 나중에 sentry.io 프로젝트 만들고 .env에
    # SENTRY_DSN=https://... 추가하면 즉시 활성. 무료 티어 월 5K 이벤트.
    _sentry_dsn = os.getenv('SENTRY_DSN', '').strip()
    if _sentry_dsn:
        try:
            import sentry_sdk
            from sentry_sdk.integrations.flask import FlaskIntegration
            from sentry_sdk.integrations.logging import LoggingIntegration
            # default_integrations=False: 자동 등록 통합 중 하나가 Windows에서 SIGUSR1
            # 참조로 초기화 실패 유발 → 명시 통합만 사용.
            # PII 필터 (2026-07-08): send_default_pii=False로도 LoggingIntegration의
            # extra{user_email,user_id} 및 request headers가 함께 전송될 수 있음.
            # before_send로 이벤트 직전에 민감 필드 제거.
            def _sentry_scrub_pii(event, hint):
                try:
                    # 무해한 SocketIO polling 경고 무시 (2026-07-08)
                    # engineio가 만료된 세션 polling 요청 받으면 매번 로그. 라이브러리 자체가
                    # "further occurrences will be logged with level INFO"로 강등하는 알려진 무해 경고.
                    # 20명 사용 시 하루 수백 건 예상 → Slack 알림 스팸 방지.
                    msg = ''
                    if event.get('logentry'):
                        msg = event['logentry'].get('message') or ''
                    if not msg:
                        msg = event.get('message') or ''
                    if isinstance(msg, str) and 'Invalid session' in msg and 'engineio' not in msg.lower():
                        # engineio 관련 Invalid session은 무시
                        return None
                    # 로딩 모달을 사용자가 먼저 닫아 views.update 가 not_found — 무해 (2026-10-12)
                    if isinstance(msg, str) and 'views.update' in msg and "'not_found'" in msg:
                        return None
                    # KeyError('Session is disconnected') 예외도 같은 계열
                    exc_type = ''
                    for entry in (event.get('exception', {}).get('values') or []):
                        exc_type = entry.get('type', '')
                        exc_msg = entry.get('value', '')
                        if exc_type == 'KeyError' and 'Session is disconnected' in exc_msg:
                            return None

                    if 'user' in event:
                        for k in ['email', 'ip_address', 'username']:
                            event['user'].pop(k, None)
                    for section in ('extra', 'contexts'):
                        data = event.get(section) or {}
                        for k in list(data.keys()):
                            if any(x in k.lower() for x in ['email', 'user_id', 'password', 'token', 'secret', 'ssn']):
                                data.pop(k, None)
                    req = event.get('request') or {}
                    headers = req.get('headers') or {}
                    for h in ['Authorization', 'Cookie', 'X-CSRF-Token', 'X-Session-ID']:
                        headers.pop(h, None)
                    # 구글 리드 양식 웹훅 본문의 키 (2026-12-01) — sentry 는 JSON 본문을 request.data 에 싣고
                    #   기본 가림 목록에 'google_key' 가 없음. 고객 이름·전화(user_column_data)도 함께 뺌
                    data = req.get('data')
                    if isinstance(data, dict):
                        for k in ('google_key', 'user_column_data'):
                            data.pop(k, None)
                    elif isinstance(data, str) and ('google_key' in data or 'user_column_data' in data):
                        req['data'] = '[가림]'
                except Exception:
                    pass  # scrubber 자체 실패는 이벤트 전송 안 막음
                return event

            sentry_sdk.init(
                dsn=_sentry_dsn,
                default_integrations=False,
                integrations=[
                    FlaskIntegration(),
                    LoggingIntegration(level=logging.INFO, event_level=logging.ERROR),
                ],
                environment=os.getenv('FLASK_ENV', 'production'),
                traces_sample_rate=float(os.getenv('SENTRY_TRACES_SAMPLE_RATE', '0.1')),
                send_default_pii=False,
                before_send=_sentry_scrub_pii,
                release=os.getenv('APP_VERSION', 'unknown'),
            )
            logger.info(f"Sentry 에러 모니터링 활성화 (환경={os.getenv('FLASK_ENV', 'production')})")
        except Exception as e:
            logger.warning(f"Sentry 초기화 실패 (무시하고 계속): {e}")

    # Flask 앱 인스턴스 생성
    app = Flask(__name__)

    # Caddy 리버스 프록시 뒤에서 외부 URL(https + pm.itg-aircon.com)을 올바르게 인식
    # — X-Forwarded-Proto / X-Forwarded-Host / X-Forwarded-For 헤더 처리
    # — url_for(_external=True) 가 https://pm.itg-aircon.com/... 으로 생성되도록
    app.wsgi_app = ProxyFix(
        app.wsgi_app, x_for=1, x_proto=1, x_host=1, x_port=1
    )

    # 1. 로깅 시스템 초기화
    setup_logging()
    logger.info("Flask 앱 팩토리 초기화 시작")

    # 1-1. 큐레이션 에러 슬랙 알림 (ERROR/CRITICAL → 관리자 DM).
    # setup_logging() 직후 부착해야 root 핸들러가 유지됨. 실패해도 앱 진행.
    try:
        from dashboard.utils.error_slack_alerter import install_error_slack_alerter
        install_error_slack_alerter()
    except Exception as _alert_exc:
        logger.warning(f"에러 슬랙 알림 초기화 실패 (무시): {_alert_exc}")

    # 2. 환경 변수 검증 및 설정 로딩
    config_class = get_config(config_name)
    strict_env_validation = getattr(config_class, 'STRICT_ENV_VALIDATION', True)

    try:
        env_result = validate_dashboard_env(strict=strict_env_validation)

        if env_result.get('warnings'):
            for warning in env_result['warnings']:
                logger.warning(f"[ENV WARNING] {warning}")

        if strict_env_validation and not env_result.get('valid', True):
            missing = ", ".join(env_result.get('errors', []))
            raise RuntimeError(f"필수 환경변수가 설정되지 않았습니다: {missing}")

        logger.info("환경변수 검증 완료")
    except Exception as e:
        logger.error(f"환경변수 검증 실패: {e}")
        raise

    # 3. 환경별 설정 적용
    app.config.from_object(config_class)
    config_class.init_app(app)

    logger.info(f"환경 설정 적용: {config_class.__name__}")

    # 4. 추가 설정 오버라이드 적용
    if config_overrides:
        app.config.update(config_overrides)
        logger.info(f"추가 설정 오버라이드 적용: {list(config_overrides.keys())}")

    # 4-1. Flask-Compress 초기화 (gzip 압축)
    try:
        compress = Compress(app)
        app.config['COMPRESS_MIMETYPES'] = [
            'application/json',
            'text/html',
            'text/css',
            'text/javascript',
            'application/javascript'
        ]
        app.config['COMPRESS_MIN_SIZE'] = 500  # 500바이트 이상만 압축
        app.config['COMPRESS_LEVEL'] = 6  # 압축 레벨 (1-9, 기본값 6)
        logger.info("Flask-Compress 초기화 완료 (JSON/HTML/CSS/JS gzip 압축 활성화)")
    except Exception as e:
        logger.error(f"Flask-Compress 초기화 실패: {e}")
        logger.warning("압축 없이 계속 진행")

    # 4-2. Flask-Session 초기화 (Redis 세션 저장소 + Graceful Fallback)
    try:
        from flask_session import Session
        from dashboard.utils.redis_client import get_redis_client

        # Redis 클라이언트 가져오기
        redis_client = get_redis_client()

        # Redis 연결 확인
        if redis_client.ping():
            # ⚠️ 중요: Flask-Session은 pickle 직렬화를 사용하므로 decode_responses=False 연결 필요
            app.config['SESSION_REDIS'] = redis_client.redis_binary
            app.config['SESSION_TYPE'] = 'redis'
            logger.info("Flask-Session 초기화 완료 (Redis 세션 저장소, 멀티 워커 지원)")
            logger.info("  - 바이너리 연결 사용 (pickle 직렬화 지원)")
        else:
            # Redis 실패 시 filesystem fallback
            app.config['SESSION_TYPE'] = 'filesystem'
            logger.warning("Redis 연결 실패 - filesystem 세션으로 폴백")
            logger.warning("  ⚠️ 멀티 워커 환경에서는 세션 공유 불가")

        # Flask-Session 초기화
        Session(app)

    except Exception as e:
        logger.error(f"Flask-Session 초기화 실패: {e}")
        # 최종 폴백: filesystem
        app.config['SESSION_TYPE'] = 'filesystem'
        logger.warning("기본 세션 저장소(filesystem)로 폴백")

    # 5. 데이터베이스 초기화 (통합)
    # 사용자 DB와 감사 로그가 instance/users.db로 통합됨
    # dashboard/utils/user_database.py에서 자동 초기화됨
    try:
        from dashboard.utils.user_database import get_user_database
        get_user_database()  # 싱글톤 초기화 (테이블 생성 포함)
        logger.info("통합 데이터베이스 시스템 초기화 완료 (instance/users.db)")
    except Exception as e:
        logger.error(f"데이터베이스 초기화 실패: {e}")
        raise

    # 6. 프론트엔드 헬퍼 서비스 초기화
    try:
        init_frontend_helpers(app)
        logger.info("프론트엔드 헬퍼 시스템 초기화 완료")
    except Exception as e:
        logger.error(f"프론트엔드 헬퍼 초기화 실패: {e}")
        raise

    # 7. API 사용량 모니터 시스템
    try:
        from dashboard.utils.api_usage_monitor import setup_api_monitoring

        # API 모니터링 시스템 설정 (스케줄러 포함)
        setup_api_monitoring(
            auto_start_scheduler=app.config.get('API_MONITORING_ENABLED', True),
            check_interval=app.config.get('API_CHECK_INTERVAL', 300),    # 5분
            report_interval=app.config.get('API_REPORT_INTERVAL', 3600)  # 1시간
        )
        logger.info("API 사용량 모니터링 시스템 초기화 완료")
    except Exception as e:
        logger.error(f"API 사용량 모니터링 시스템 초기화 실패: {e}")
        # 필수 시스템이 아니므로 앱 시작 차단하지 않음
        logger.warning("API 사용량 모니터 없이 계속 진행")

    # 7-2. Google Calendar 역방향 동기화 스케줄러
    try:
        from dashboard.services.calendar_sync_scheduler import start_calendar_sync_scheduler

        # Calendar 동기화 스케줄러 시작 (5분마다 삭제된 이벤트 확인)
        if app.config.get('CALENDAR_SYNC_ENABLED', True):
            start_calendar_sync_scheduler()
            logger.info("Google Calendar 역방향 동기화 스케줄러 초기화 완료")
        else:
            logger.info("CALENDAR_SYNC_ENABLED=False - Calendar 동기화 비활성화")
    except Exception as e:
        logger.error(f"Calendar 동기화 스케줄러 초기화 실패: {e}")
        # 필수 시스템이 아니므로 앱 시작 차단하지 않음
        logger.warning("Calendar 동기화 스케줄러 없이 계속 진행")

    # 7-3. 캐시 무효화 Pub/Sub 구독자 시작 (멀티 워커 캐시 일관성)
    try:
        from dashboard.utils.cache_invalidation import get_cache_invalidation_service

        # Pub/Sub 구독자 시작 (백그라운드 스레드)
        invalidation_service = get_cache_invalidation_service()
        invalidation_service.start_subscriber()
        logger.info("캐시 무효화 Pub/Sub 구독자 시작 (멀티 워커 캐시 일관성 보장)")
    except Exception as e:
        logger.error(f"캐시 무효화 Pub/Sub 초기화 실패: {e}")
        logger.warning("캐시 무효화 Pub/Sub 없이 계속 진행 - 멀티 워커 일관성 제한적")

    # 7-4. 캐시 프리로더 초기화 (Cold Start 제거)
    try:
        from dashboard.utils.cache_preloader import (
            get_cache_preloader,
            register_default_preload_tasks
        )

        # 프리로더 인스턴스 생성 (4분 갱신 주기 - TTL 5분과 조화)
        preloader = get_cache_preloader(refresh_interval=240)

        # 기본 프리로드 작업 등록
        register_default_preload_tasks(preloader)

        # 앱 시작 시 즉시 캐시 워밍
        preloader.warmup_cache()

        # 주기적 갱신 시작
        if app.config.get('CACHE_PRELOADER_ENABLED', True):
            preloader.start_periodic_refresh()
            logger.info("캐시 프리로더 초기화 완료 (4분 주기 자동 갱신 - TTL 만료 전 갱신)")
        else:
            logger.info("CACHE_PRELOADER_ENABLED=False - 주기적 갱신 비활성화")

    except Exception as e:
        logger.error(f"캐시 프리로더 초기화 실패: {e}")
        logger.warning("캐시 프리로더 없이 계속 진행 - Cold Start 가능")

    # 7-1. 보안 미들웨어 초기화 (CSRF, Rate Limiting, XSS 방어)
    try:
        from dashboard.utils.security_middleware import init_security_middleware

        init_security_middleware(app, app.config['SECRET_KEY'])
        logger.info("보안 미들웨어 초기화 완료 (CSRF, Rate Limiting, XSS 방어 활성화)")
    except Exception as e:
        logger.error(f"보안 미들웨어 초기화 실패: {e}")
        logger.warning("보안 미들웨어 없이 계속 진행 - 보안 취약점 존재")

    # 8. 백그라운드 서비스 초기화 (Flask 2.2+ 호환)
    _background_services_initialized = False

    @app.before_request
    def initialize_background_services():
        """앱 첫 요청 시에만 백그라운드 서비스 초기화 (한 번만 실행)"""
        nonlocal _background_services_initialized
        if not _background_services_initialized:
            try:
                # BACKGROUND_PREFETCH_ENABLED 설정 확인
                if app.config.get('BACKGROUND_PREFETCH_ENABLED', True):
                    logger.info("백그라운드 프리페치 시스템 초기화 중...")
                    init_background_prefetch()
                    logger.info("백그라운드 프리페치 시스템 초기화 완료")
                else:
                    logger.info("BACKGROUND_PREFETCH_ENABLED=False - 백그라운드 프리페치 비활성화")

                # 2026-07-09 Sheet write-behind 큐 워커 시작 (핸들러는 blueprints 에서 등록)
                try:
                    from dashboard.services.sheet_write_queue import start_worker as _start_qw
                    # blueprints 로드 후 핸들러 등록되도록 지연 임포트
                    import dashboard.blueprints.projects  # noqa: F401 — 핸들러 등록 트리거
                    import dashboard.services.personal_cost_tabs  # noqa: F401 — personal_cost_push 핸들러
                    import dashboard.services.purchase_check  # noqa: F401 — purchase_cost_push 핸들러(매입 확인 11-30)
                    _start_qw()
                    logger.info("Sheet write-behind 큐 워커 시작 완료")
                except Exception as _exc:
                    logger.error(f"Sheet write-behind 큐 워커 시작 실패: {_exc}")

                _background_services_initialized = True
            except Exception as e:
                logger.error(f"백그라운드 서비스 초기화 실패: {e}")

    # 9. 프로세스 종료 시 정리 작업 (프리패처는 프로세스 수명과 함께)
    import atexit
    import signal
    import sys

    def cleanup_background_services():
        """프로세스 종료 시에만 백그라운드 서비스 정리"""
        try:
            from dashboard.utils.background_prefetch import stop_background_prefetch
            stop_background_prefetch()
            logger.info("백그라운드 프리페치 시스템이 정상적으로 종료되었습니다.")
        except Exception as e:
            logger.debug(f"백그라운드 프리페치 정리 중 오류: {e}")

        try:
            from dashboard.utils.api_usage_monitor import stop_api_monitoring_scheduler
            stop_api_monitoring_scheduler()
            logger.info("API 모니터링 스케줄러가 정상적으로 종료되었습니다.")
        except Exception as e:
            logger.debug(f"API 모니터링 스케줄러 정리 중 오류: {e}")

        try:
            from dashboard.services.calendar_sync_scheduler import stop_calendar_sync_scheduler
            stop_calendar_sync_scheduler()
            logger.info("Calendar 동기화 스케줄러가 정상적으로 종료되었습니다.")
        except Exception as e:
            logger.debug(f"Calendar 동기화 스케줄러 정리 중 오류: {e}")

        try:
            from dashboard.utils.cache_invalidation import get_cache_invalidation_service
            invalidation_service = get_cache_invalidation_service()
            invalidation_service.stop_subscriber()
            logger.info("캐시 무효화 Pub/Sub 구독자가 정상적으로 종료되었습니다.")
        except Exception as e:
            logger.debug(f"캐시 무효화 Pub/Sub 정리 중 오류: {e}")

        try:
            from dashboard.utils.cache_preloader import get_cache_preloader
            preloader = get_cache_preloader()
            preloader.stop_periodic_refresh()
            logger.info("캐시 프리로더가 정상적으로 종료되었습니다.")
        except Exception as e:
            logger.debug(f"캐시 프리로더 정리 중 오류: {e}")

    # 프로세스 종료 시에만 정리
    atexit.register(cleanup_background_services)

    # 시그널 핸들러로 명시적 종료 처리 (메인 스레드에서만 실행)
    try:
        def signal_handler(signum, frame):
            logger.info(f"시그널 {signum} 수신, 백그라운드 서비스 정리 중...")
            cleanup_background_services()
            sys.exit(0)

        signal.signal(signal.SIGTERM, signal_handler)
        if hasattr(signal, 'SIGINT'):
            signal.signal(signal.SIGINT, signal_handler)
    except ValueError as e:
        # 멀티스레딩 환경에서는 시그널 핸들러 등록 불가
        logger.warning(f"시그널 핸들러 등록 실패: {e}")
        logger.info("atexit 핸들러로만 정리 작업 수행")

    # 10. 블루프린트 등록 (기존 구조 사용)
    try:
        from dashboard.blueprints.projects import projects_bp
        from dashboard.blueprints.monitoring import monitoring_bp
        from dashboard.blueprints.auth import auth_bp
        from dashboard.blueprints.main import main_bp
        from dashboard.blueprints.admin import admin_bp
        from dashboard.blueprints.users import users_bp
        from dashboard.blueprints.analytics import analytics_bp
        from dashboard.blueprints.stats import stats_bp
        from dashboard.blueprints.data_management import data_management_bp
        from dashboard.blueprints.locks import locks_bp
        from dashboard.blueprints.folders import folders_bp
        from dashboard.blueprints.metadata import metadata_bp
        from dashboard.blueprints.leads import leads_bp, leads_api_bp
        from dashboard.blueprints.as_mgmt import as_bp
        from dashboard.blueprints.invoice_mgmt import invoice_bp
        from dashboard.blueprints.project_nudge import project_nudge_bp
        from dashboard.blueprints.case_posts import case_posts_bp
        from dashboard.blueprints.collected_report import collected_report_bp
        from dashboard.blueprints.groupware import groupware_bp
        from dashboard.blueprints.hr import hr_bp
        from dashboard.blueprints.gw_approval import gw_approval_bp
        from dashboard.blueprints.gw_bids import gw_bids_bp
        from dashboard.blueprints.gw_checks import gw_checks_bp
        from dashboard.blueprints.gw_purchases import gw_purchases_bp
        from dashboard.blueprints.gw_estimates import gw_estimates_bp
        from dashboard.blueprints.gw_vehicles import gw_vehicles_bp
        from dashboard.blueprints.gw_satoff import gw_satoff_bp
        from dashboard.blueprints.gw_notices import gw_notices_bp
        from dashboard.blueprints.gw_finance import gw_finance_bp
        from dashboard.blueprints.gw_schedule import gw_schedule_bp
        from dashboard.blueprints.gw_schedule_more import gw_schedule_more_bp
        from dashboard.blueprints.admin_sequence import sequence_bp
        from dashboard.blueprints.constructors import constructors_bp
        from dashboard.blueprints.slack_bot import slack_bp
        from dashboard.blueprints.channeltalk import channeltalk_bp
        from dashboard.blueprints.google_leadform import google_leadform_bp
        from dashboard.blueprints.sms_inbound import sms_bp
        from dashboard.blueprints.kakao_inbound import kakao_bp
        from dashboard.blueprints.call_track import call_track_bp
        from dashboard.blueprints.public_info import public_info_bp
        from dashboard.blueprints.secom_inbound import secom_bp
        from dashboard.api.v1.auth import auth_bp as auth_api_bp

        # 기본 블루프린트들 등록
        app.register_blueprint(main_bp)
        app.register_blueprint(auth_bp)
        app.register_blueprint(projects_bp)
        app.register_blueprint(leads_bp)
        app.register_blueprint(leads_api_bp)  # 리드 상태 변경 API /api/leads/... (CSRF 경로 규칙)
        app.register_blueprint(as_bp)  # A/S 관리 (PM 대시보드 A/S 모드)
        app.register_blueprint(invoice_bp)  # 세금계산서·사업자등록증 (PM 대시보드)
        app.register_blueprint(project_nudge_bp)  # 공사 담당자에게 알리기 — 관리자 버튼 → 담당자 DM (12-04)
        app.register_blueprint(case_posts_bp)  # 시공사례 사진·작업지시서 접수 → 아침 자동 초안
        app.register_blueprint(collected_report_bp)  # 월별 수금 완료 정산 화면·엑셀 (에어테이블 대체)
        app.register_blueprint(groupware_bp)  # 그룹웨어 새 틀(시범 명단만) — 틀 고르기·시범 명단 API
        app.register_blueprint(hr_bp)  # 그룹웨어 인사 — 내 정보·구성원(인사카드)·그룹웨어 설정
        app.register_blueprint(gw_approval_bp)  # 그룹웨어 결재함·플렉스 보관함(슬랙 전자결재와 같은 장부)
        app.register_blueprint(gw_bids_bp)  # 그룹웨어 입찰 공고(나라장터, 11-18)
        app.register_blueprint(gw_checks_bp)  # 그룹웨어 확인할 공사(견적·캘린더 대조, 11-29)
        app.register_blueprint(gw_purchases_bp)  # 그룹웨어 매입 확인(이카운트 매입 → 원가, 11-30)
        app.register_blueprint(gw_estimates_bp)  # 그룹웨어 견적 단가표(견적서 0단계, 12-02) — 관리자만
        app.register_blueprint(gw_vehicles_bp)  # 그룹웨어 차량 운행(U+커넥트 운행일지, 11-20)
        app.register_blueprint(gw_satoff_bp)  # 그룹웨어 토요일 휴무(기술영업 격주휴무, 11-20)
        app.register_blueprint(gw_notices_bp)  # 그룹웨어 공지사항·개발 노트(11-25)
        app.register_blueprint(gw_finance_bp)  # 그룹웨어 재무 > 입출금(11-26, 관리자만)
        app.register_blueprint(gw_schedule_bp)  # 그룹웨어 일정(구글 캘린더 '일정공유' 읽기, 11-29)
        app.register_blueprint(gw_schedule_more_bp)  # 일정 > 방문 일정·입찰 일정(개발 중 안내, 11-30)
        app.register_blueprint(monitoring_bp)
        app.register_blueprint(admin_bp)
        app.register_blueprint(users_bp)
        app.register_blueprint(analytics_bp)
        app.register_blueprint(stats_bp)
        app.register_blueprint(data_management_bp)
        app.register_blueprint(locks_bp)
        app.register_blueprint(folders_bp)
        app.register_blueprint(metadata_bp)
        app.register_blueprint(sequence_bp)
        app.register_blueprint(constructors_bp)
        app.register_blueprint(slack_bp)  # Slack 봇 webhook
        app.register_blueprint(channeltalk_bp)  # 채널톡 ↔ 슬랙 webhook
        app.register_blueprint(google_leadform_bp)  # 구글 Ads 리드 양식 웹훅 → 리드 자동 등록 (12-01)
        app.register_blueprint(sms_bp)  # 은행 입금 SMS 인입 webhook (폰 포워딩 → 슬랙)
        app.register_blueprint(kakao_bp)  # 카톡 봇 폰 → 업무 단톡방 글을 방별 슬랙 채널로 (12-03)
        app.register_blueprint(call_track_bp)  # 홈페이지 전화 버튼 클릭 측정 (아임웹 비콘)
        app.register_blueprint(public_info_bp)  # 회사 정보 공개 페이지 /company·/llms.txt (AI 검색용, 로그인 없음)
        app.register_blueprint(secom_bp)  # 세콤매니저(근태) REST 전송 받기 — 같은 PC만
        app.register_blueprint(auth_api_bp)  # API v1 인증 엔드포인트

        # 시공자 초기 시드 (테이블이 비어있을 때만)
        try:
            from dashboard.utils.user_database import get_constructor_repository
            seeded = get_constructor_repository().seed_initial_data()
            if seeded > 0:
                logger.info(f"시공자 마스터 초기 시드 완료: {seeded}명 추가")
        except Exception as seed_err:
            logger.warning(f"시공자 초기 시드 실패 (무시): {seed_err}")

        logger.info("블루프린트 등록 완료 (main, auth, projects, leads, monitoring, admin, users, analytics, stats, data_management, locks, folders, metadata, admin_sequence, constructors, auth_api)")
    except Exception as e:
        logger.error(f"블루프린트 등록 실패: {e}")
        # 블루프린트는 필수가 아니므로 앱 시작을 차단하지 않음
        logger.warning("블루프린트 없이 계속 진행")

    # 백그라운드 sync 스케줄러 (당근 시트 → 메인 시트 + 슬랙 알림)
    try:
        # start_dashboard.py가 use_reloader=False 강제 → reloader 자식/부모 분기 불필요.
        # 과거 가드(if not app.debug or is_reloader_child)는 DEBUG=True + reloader off 조합에서
        # 무조건 스킵되어 스케줄러 자체가 뜨지 않던 잠재 버그. start_scheduler()는 자체 idempotent.
        from dashboard.services.sync_scheduler import start_scheduler
        start_scheduler()
    except Exception as sched_err:
        logger.warning(f"스케줄러 시작 실패 (무시): {sched_err}")

    # FUTURE: 미래 확장 블루프린트들 (계획 중)
    # register_auth_blueprint(app)         # 인증 & 권한
    # register_projects_blueprint(app)     # 프로젝트 관리
    # register_analytics_blueprint(app)    # 데이터 분석 & 리포트
    # register_realtime_blueprint(app)     # 실시간 업데이트
    # register_collaboration_blueprint(app)# 협업 도구 & 댓글
    # register_admin_blueprint(app)        # 관리자 패널
    # register_data_blueprint(app)         # 데이터 관리
    # register_audit_blueprint(app)        # 감사 & 로깅
    # register_dev_blueprint(app)          # 개발 & 디버깅

    # 10. Manifest 상태 로깅 (템플릿 헬퍼는 init_frontend_helpers에서 처리)
    from .utils.frontend_helpers import asset_manager

    # 앱 기동 시 manifest 유무 검사 및 로깅
    try:
        manifest = asset_manager._load_manifest()
        if manifest:
            logger.info(f"Vite manifest 파일 발견: {len(manifest)}개 에셋 로드 가능")
            logger.info("모던 빌드 시스템이 활성화되었습니다")
        else:
            logger.warning("Vite manifest 파일이 없습니다 - 레거시 폴백 모드로 동작")
            logger.warning("npm run build를 실행하여 모던 에셋을 생성하세요")
    except Exception as e:
        logger.error(f"Manifest 파일 확인 중 오류: {e}")
        logger.warning("레거시 폴백 모드로 동작합니다")

    # 템플릿 헬퍼 함수들은 init_frontend_helpers()에서 통합 관리됨 (중복 제거 완료)

    # 11. SocketIO 초기화 (선택적)
    socketio_instance = None
    if enable_socketio:
        try:
            from flask_socketio import SocketIO
            from dashboard.utils.redis_client import get_redis_client

            # Redis URL 구성 (멀티 워커 지원)
            redis_host = os.getenv('REDIS_HOST', 'localhost')
            redis_port = int(os.getenv('REDIS_PORT', 6379))
            redis_db = int(os.getenv('REDIS_DB', 0))
            redis_url = f'redis://{redis_host}:{redis_port}/{redis_db}'
            # 비밀번호(2026-10-29~) — 접속 주소에만 넣고 로그엔 비밀번호 없는 주소(redis_url)를 남김
            _redis_pw = (os.getenv('REDIS_PASSWORD') or '').strip()
            from urllib.parse import quote as _quote
            mq_url = (f'redis://:{_quote(_redis_pw, safe="")}@{redis_host}:{redis_port}/{redis_db}'
                      if _redis_pw else redis_url)

            # 긴급 조치: eventlet 메모리 크래시 방지 (SIGSEGV 해결)
            # threading 모드로 강제 설정하여 안정성 확보
            # eventlet의 greenlet 메모리 관리 버그를 우회
            from dashboard.utils.allowed_origins import allowed_origins as _allowed_origins
            socketio_instance = SocketIO(
                app,
                # 이 사이트 주소만 — '*' 는 같은-사이트 다른 주소가 직원 쿠키로 실시간 방송을 읽을 수 있었음
                #   (2026-11-13 보안 점검). 라이브러리 기본값(None)은 Caddy 뒤라 공개 주소를 못 알아봐 전부 거절했음
                #   → 공개 주소를 명시 (utils/allowed_origins.py, .env ALLOWED_ORIGINS).
                cors_allowed_origins=_allowed_origins(),
                ping_timeout=SOCKETIO_PING_TIMEOUT,
                ping_interval=SOCKETIO_PING_INTERVAL,
                async_mode='threading',  # threading 모드로 강제 (메모리 크래시 방지)
                max_http_buffer_size=SOCKETIO_MAX_HTTP_BUFFER_SIZE,
                message_queue=mq_url,  # Redis Pub/Sub for multi-worker support
                engineio_logger=False,  # 로그 부하 감소
                logger=False,           # 로그 부하 감소
                transports=['polling']  # WebSocket 비활성화 (개발 환경 Werkzeug 호환성)
            )
            logger.info(f"SocketIO 초기화 완료 (async_mode={socketio_instance.async_mode}, message_queue={redis_url}, ping_timeout={SOCKETIO_PING_TIMEOUT}s, ping_interval={SOCKETIO_PING_INTERVAL}s)")
            logger.info("SocketIO Redis Pub/Sub 활성화 (멀티 워커 간 실시간 이벤트 브로드캐스트)")
            # 브라우저 쪽 끊김이 남기는 정상 소음('Invalid session' 버림·'Session is disconnected' WARNING) —
            #   ERROR 로 찍혀 진짜 오류를 가리고 Sentry 알림이 갔음 (2026-10-28 4차, 2026-11-10).
            logging.getLogger('engineio.server').addFilter(_engineio_log_filter)

            # 로그인한 사람만 실시간 연결 — 공사 취소·재개·잠금 이벤트가 시트 행(금액·사업자·주소·연락처)과
            #   직원 이메일을 모든 접속자에게 보내는데 접속 확인이 없어 누구나 받아볼 수 있었음 (2026-10-29 점검)
            @socketio_instance.on('connect')
            def _socket_connect_auth(auth=None):
                from flask import session as _ss
                _u = _ss.get('user') or {}
                if not _u.get('email'):
                    return False
                # 2026-11-13 보안 점검: 이메일만 보면 현장 직원 링크 세션·시간 초과·퇴사·비활성 세션도
                #   공사 행(연락처·주소·금액) 방송을 받았다. 현장 세션은 막고, HTTP 화면과 같은 세션 검사를 한다.
                #   (소켓 처리는 before_request 를 안 거쳐 그룹웨어 문지기도 안 돈다)
                if _u.get('gw_field'):
                    return False
                try:
                    from dashboard.auth import _validate_session
                    if _validate_session() is not None:
                        return False
                except Exception as _e:
                    logger.warning(f"[SOCKET] 연결 세션 검사 실패 → 거부: {_e}")
                    return False
                # 연결 뒤에도 5분마다 세션 재확인 (2026-11-13 보안 점검 2차, utils/socket_session_guard.py)
                try:
                    from flask import request as _rq
                    from dashboard.utils import socket_session_guard as _sg
                    _sg.register(_rq.sid, _u.get('email'), _ss.get('login_time'), _ss.get('session_id'))
                except Exception as _e:
                    logger.warning(f"[SOCKET] 연결 기록 실패(무시): {_e}")

            @socketio_instance.on('disconnect')
            def _socket_disconnect_untrack(*_a):
                try:
                    from flask import request as _rq
                    from dashboard.utils import socket_session_guard as _sg
                    _sg.unregister(_rq.sid)
                except Exception:
                    pass

            if not app.config.get('TESTING'):
                try:
                    from dashboard.utils import socket_session_guard as _sg
                    _sg.start(socketio_instance)
                except Exception as _e:
                    logger.warning(f"[SOCKET] 세션 재확인 시작 실패: {_e}")

            # 전역 socketio 변수에 할당 (블루프린트에서 import 가능)
            global socketio
            socketio = socketio_instance
            logger.info("SocketIO 인스턴스를 전역으로 export 완료")
        except ImportError:
            logger.warning("flask_socketio 모듈이 없어 SocketIO 사용 불가")
        except Exception as e:
            logger.error(f"SocketIO 초기화 실패: {e}")

    logger.info("Flask 앱 팩토리 초기화 완료")
    return app, socketio_instance

# 편의 함수들
def create_dev_app():
    """개발 환경 앱 생성"""
    return create_app('development')

def create_test_app():
    """테스트 환경 앱 생성 (SocketIO 비활성화)"""
    return create_app('testing', enable_socketio=False)

def create_prod_app():
    """프로덕션 환경 앱 생성"""
    return create_app('production')

# 전역 호환성 유지 인스턴스 (레거시)
# LEGACY: 전역 호환성 유지 (미래 블루프린트 분리 후 제거 예정)
app = None
socketio = None  # SocketIO 인스턴스 (블루프린트에서 import 가능)

def get_app():
    """앱 인스턴스 반환 (전역 호환성, SocketIO 없이)"""
    global app
    if app is None:
        app, _ = create_app(enable_socketio=False)  # 레거시 호환성을 위해 SocketIO 비활성화
    return app
