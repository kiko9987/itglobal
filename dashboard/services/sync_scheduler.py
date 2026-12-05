"""
APScheduler 백그라운드 폴링 스케줄러

- 당근 자동 연동 시트: KARROT_SYNC_INTERVAL_MIN 분 주기로 sync_karrot()
- 향후: Gmail 폴링, 기타 채널 추가
"""

import os
import time
from datetime import datetime, timedelta
from typing import Optional

from apscheduler.schedulers.background import BackgroundScheduler

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

_scheduler: Optional[BackgroundScheduler] = None

# 관리자 알림 dedup (스팸 방지) — {key: last_sent_ts}
_admin_alert_last_sent: dict = {}
_ADMIN_ALERT_COOLDOWN_SEC = 30 * 60  # 같은 알림 30분 1회만


def _notify_admin(key: str, text: str) -> None:
    """슬랙 DM으로 운영 알림 발송 (Redis 다운, sync 실패 등).
    같은 key는 30분 cooldown — 스팸 방지.
    (2026-10-13 이메일 발송 제거: 도메인 위임에 gmail.send 권한이 없어 한 번도 안 갔음.
     사장님 결정 — 슬랙 DM 으로 충분.)
    """
    now = time.time()
    last = _admin_alert_last_sent.get(key, 0)
    if now - last < _ADMIN_ALERT_COOLDOWN_SEC:
        return
    _admin_alert_last_sent[key] = now

    # 1) 슬랙 DM
    target = os.getenv('SLACK_ADMIN_CHANNEL', '').strip()
    token = os.getenv('SLACK_BOT_TOKEN', '').strip()
    if target and token:
        try:
            import json
            import urllib.request
            req = urllib.request.Request(
                'https://slack.com/api/chat.postMessage',
                data=json.dumps({'channel': target, 'text': text}).encode('utf-8'),
                headers={
                    'Authorization': f'Bearer {token}',
                    'Content-Type': 'application/json; charset=utf-8',
                },
            )
            with urllib.request.urlopen(req, timeout=5) as r:
                pass
        except Exception as exc:
            logger.warning(f'[NOTIFY] 슬랙 DM 발송 실패: {exc}')
    else:
        logger.warning(f'[NOTIFY] SLACK_ADMIN_CHANNEL 미설정 — slack skip')


def _notify_admin_bg(key: str, text: str) -> None:
    """스케줄러 이벤트 리스너용 — 리스너는 스케줄러 스레드에서 돌아 슬랙 호출(최대 5초)로 막지 않게 별도 스레드."""
    import threading
    threading.Thread(target=_notify_admin, args=(key, text), daemon=True).start()


# ── 예약 작업 감시 (2026-10-30 3묶음) ──────────────────────────────
#   작업 함수가 예외를 삼키고 WARNING 만 남기거나, 작업이 멈춰 다음 회차가 계속 건너뛰어져도(max_instances)
#   아무도 몰랐다. 리스너로 마지막 완료 시각·연속 건너뜀을 모으고, 5분마다 오래 안 돈 작업을 알린다.
_job_last_done: dict = {}        # job_id → 마지막 실행 종료 시각
_job_skip_streak: dict = {}      # job_id → 이전 실행이 안 끝나 건너뛴 연속 횟수
_fail_streaks: dict = {}         # 작업 내부 실패 연속 횟수 (_fail_streak)
_scheduler_started_at = 0.0
_SKIP_ALERT_STREAK = 3           # 연속 건너뜀 알림 최소 횟수 (주기×횟수가 2분도 넘어야 — _on_job_event)
_STALE_MIN_SEC = 15 * 60


def _on_job_event(event) -> None:
    from apscheduler.events import EVENT_JOB_MAX_INSTANCES, EVENT_JOB_MISSED
    jid = getattr(event, 'job_id', '')
    try:
        if event.code == EVENT_JOB_MAX_INSTANCES:
            n = _job_skip_streak[jid] = _job_skip_streak.get(jid, 0) + 1
            job = _scheduler.get_job(jid) if _scheduler is not None else None
            iv = getattr(getattr(job, 'trigger', None), 'interval', None)
            # 최소 3회 + 2분 넘게 막혔을 때만 — 10초 주기 작업은 구글 지연 한 번(최대 60초)에도 여러 번 건너뛴다
            need = max(_SKIP_ALERT_STREAK, -(-120 // int(iv.total_seconds())) if iv else 0)
            if n >= need:
                _notify_admin_bg(f'job_stuck_{jid}',
                                 f':warning: 예약 작업 `{jid}` 이 이전 실행이 안 끝나 {n}회 연속 건너뜀 — '
                                 f'멈춰 있을 수 있어요. 계속되면 서버 재시작 필요.')
        elif event.code == EVENT_JOB_MISSED:
            from apscheduler.triggers.cron import CronTrigger
            job = _scheduler.get_job(jid) if _scheduler is not None else None
            if job is not None and isinstance(job.trigger, CronTrigger):
                _notify_admin_bg(f'job_missed_{jid}',
                                 f':warning: 정해진 시각 작업 `{jid}` 이 제시간에 실행되지 못해 건너뛰었어요 '
                                 f'(예정 {getattr(event, "scheduled_run_time", "")}).')
        else:
            _job_skip_streak.pop(jid, None)
            _job_last_done[jid] = time.time()
    except Exception as exc:
        logger.warning(f'[SCHED] 작업 이벤트 처리 실패 ({jid}): {exc}')


def _stale_interval_jobs(now: float) -> list:
    """주기 작업 중 주기의 3배(최소 15분) 넘게 한 번도 끝나지 않은 것 [(job_id, 지난 분)]."""
    out = []
    for job in (_scheduler.get_jobs() if _scheduler is not None else []):
        iv = getattr(job.trigger, 'interval', None)
        if iv is None:
            continue
        limit = max(3 * iv.total_seconds(), _STALE_MIN_SEC)
        last = _job_last_done.get(job.id, _scheduler_started_at)
        if last and now - last > limit:
            out.append((job.id, int((now - last) // 60)))
    return out


def _fail_streak(key: str, failed: bool, text: str, threshold: int = 3) -> None:
    """작업 내부 실패(예외를 삼키고 WARNING 만 남기는 작업)가 threshold 번 이어지면 관리자 알림."""
    if not failed:
        _fail_streaks.pop(key, None)
        return
    n = _fail_streaks[key] = _fail_streaks.get(key, 0) + 1
    if n >= threshold:
        _notify_admin(f'fail_streak_{key}', f':warning: {text} — {n}번 연속 실패')


def _safe_ops_watch():
    """5분마다: 오래 안 돈 주기 작업, 시트 쓰기 대기열(워커 생존·가장 오래 기다린 op)."""
    try:
        now = time.time()
        stale = _stale_interval_jobs(now)
        if stale:
            _notify_admin('jobs_stale',
                          ':warning: 예약 작업이 오래 실행되지 않았어요 — '
                          + ', '.join(f'`{j}` {m}분' for j, m in stale))
        from dashboard.services import sheet_write_queue as q
        if not q.worker_alive():
            _notify_admin('sheet_queue_worker_dead',
                          ':rotating_light: 시트 쓰기 워커가 멈췄어요 — 관리 사이트 편집이 시트에 안 써져요. 서버 재시작 필요.')
        age = q.oldest_pending_age()
        if age > 600:
            st = q.get_stats()
            _notify_admin('sheet_queue_stale',
                          f':warning: 시트 쓰기 대기열이 {int(age // 60)}분째 줄지 않아요 '
                          f'(대기 {st.get("pending")}건·처리 중 {st.get("processing")}건) — 구글 시트 지연 또는 워커 멈춤.')
    except Exception as exc:
        logger.warning(f'[SCHED] 운영 감시 실패: {exc}')
    # 카톡 봇 폰 살아 있음 신호(12-03) — 위 점검이 실패해도 따로 돈다
    try:
        from dashboard.services.kakao_bridge import heartbeat_alerts
        from dashboard.utils.redis_client import get_redis_client
        for key, text in heartbeat_alerts(get_redis_client().redis):
            _notify_admin(key, text)
        # 슬랙 → 카톡 보내기: 폰이 가져가고 소식 없는 작업은 '갔는지 모름'으로, 오래 기다리는 작업은 알림
        import time as _kk_time
        from dashboard.services import kakao_send as _ks
        _kk_r = get_redis_client().redis
        _ks.expire_stale(_kk_r, _kk_time.time())
        for key, text in _ks.watch_alerts(_kk_r, _kk_time.time()):
            _notify_admin(key, text)
        _fail_streak('kakao_watch', False, '')
    except Exception as exc:
        logger.warning(f'[SCHED] 카톡 봇 폰 감시 실패: {exc}')
        _fail_streak('kakao_watch', True, '카톡 봇 폰 감시')


_WIPE_CHECK_EVERY_SEC = 20
_wipe_checked_at = 0.0


def _check_redis_wiped() -> None:
    """Redis 가 살아 있는데 비어 있는지(PING 으론 모름) — 세대 표시로 감지해 DB 사본을 되채우고 관리자에게 알림.
    (2026-11-16 상태 머신 점검 묶음 D) 수금 폴러는 비면 조용히 기준값만 다시 잡고, 공사 카드 리컨사일러는 대상이
    0 이 되어 멈추고, 유령 코드 점검도 0건이 되는데 아무도 몰랐다. 20초에 한 번만."""
    global _wipe_checked_at
    now = time.time()
    if now - _wipe_checked_at < _WIPE_CHECK_EVERY_SEC:
        return
    _wipe_checked_at = now
    try:
        from dashboard.utils import durable_kv
        from dashboard.utils.redis_client import get_redis_client
        res = durable_kv.check_and_restore(get_redis_client().redis)
    except Exception as exc:
        logger.warning(f'[SCHED] Redis 비움 점검 실패: {exc}')
        return
    if res and res.get('wiped'):
        _notify_admin(
            'redis_wiped',
            f":rotating_light: *Redis 가 비워졌어요* (재시작·flush 추정). 입금 인입·계산서 요청·금액 요청 "
            f"{res.get('restored', 0)}건은 DB 사본으로 되채웠어요.\n"
            "확인할 것: ① 그사이 들어온 입금의 #수금_관리 카드 누락(수금 폴러는 기준값을 새로 잡음) "
            "② 공사확정 카드 연결(project_card_msg) — 없으면 리컨사일러·유령 코드 점검이 멈춤 "
            "③ 방문·리드 카드 연결. Redis AOF 설정도 확인해 주세요."
        )


def _redis_healthy() -> bool:
    """Redis ping 체크 — 죽었으면 모든 sync 작업 skip (폭주 방지 circuit breaker).
    Redis가 죽으면 dedup 키 조회 실패 → 모든 리드를 신규로 인식 → 슬랙 메시지 폭주.
    Redis 다운 시 관리자 슬랙 DM 알림 (30분 1회).
    """
    try:
        from dashboard.utils.redis_client import get_redis_client
        ok = get_redis_client().ping()
        if not ok:
            _notify_admin(
                'redis_down',
                ':rotating_light: *Redis 다운* — 모든 sync 작업 정지됨. '
                'Docker container 상태 확인 필요 (`docker ps | grep redis`).'
            )
        else:
            _check_redis_wiped()
        return ok
    except Exception as exc:
        logger.error(f'[SCHED] Redis 헬스체크 실패: {exc}')
        _notify_admin(
            'redis_down',
            f':rotating_light: *Redis 헬스체크 실패* — `{exc}`. '
            f'모든 sync 작업 정지됨. Docker를 확인해 주세요.'
        )
        return False


def start_scheduler():
    """앱 시작 시 1회 호출. Flask debug reload 시 이중 시작 방지."""
    global _scheduler
    if _scheduler is not None:
        logger.debug('[SCHED] 이미 시작됨 - 무시')
        return

    if os.getenv('SLACK_BOT_ENABLED', 'false').lower() != 'true':
        logger.info('[SCHED] SLACK_BOT_ENABLED=false - 스케줄러 비활성화')
        return

    if not os.getenv('KARROT_AUTO_SHEET_ID', '').strip():
        logger.info('[SCHED] KARROT_AUTO_SHEET_ID 미설정 - 스케줄러 비활성화')
        return

    _scheduler = BackgroundScheduler(
        timezone='Asia/Seoul',
        job_defaults={'coalesce': True, 'max_instances': 1, 'misfire_grace_time': 60},
    )

    # 당근 시트 동기화
    karrot_interval = int(os.getenv('KARROT_SYNC_INTERVAL_MIN', '2'))
    _scheduler.add_job(
        _safe_karrot_sync,
        'interval',
        minutes=karrot_interval,
        id='karrot_sync',
    )
    jobs = [f'당근 {karrot_interval}분']

    # 홈페이지 메일 동기화 (HOMEPAGE_MAIL_USER 설정된 경우만)
    if os.getenv('HOMEPAGE_MAIL_USER', '').strip():
        homepage_interval = int(os.getenv('HOMEPAGE_MAIL_SYNC_INTERVAL_MIN', '2'))
        _scheduler.add_job(
            _safe_homepage_sync,
            'interval',
            minutes=homepage_interval,
            id='homepage_mail_sync',
        )
        jobs.append(f'홈페이지 메일 {homepage_interval}분')

    # 채널톡 미배정 알림 체크 (1분 주기 — 5분 경과한 미응답 채팅 찾기)
    if os.getenv('CHANNELTALK_ACCESS_KEY', '').strip():
        _scheduler.add_job(
            _safe_channeltalk_pending_check,
            'interval',
            minutes=1,
            id='channeltalk_pending_check',
        )
        jobs.append('채널톡 미배정 알림 1분')

    # 슬랙 워크플로우 → 메인 시트 직접 추가 전화 lead 보정 (10초 주기 — 사용자 체감 즉시)
    _scheduler.add_job(
        _safe_workflow_phone_sync,
        'interval',
        seconds=10,
        id='workflow_phone_sync',
    )
    jobs.append('워크플로 전화 lead 10초')

    # 스케줄 근무 선택 완료 알림(11-25) — 매일 09:20 확인, .env SAT_OFF_REMIND_DAY 일에만 다음 달 미완료자에게 DM(비면 끔)
    _scheduler.add_job(_safe_satoff_remind, 'cron', hour=9, minute=20, id='satoff_done_remind', replace_existing=True)
    jobs.append('스케줄 근무 선택 완료 알림 09:20')

    # 리드 캐시 미리 채우기(11-25) — 위 보정이 10초마다 시트 전체를 읽어 캐시가 늘 새것이었는데, 이제 번호 매길 행이
    #   있을 때만 읽으므로 캐시(1분)가 비면 화면 요청이 시트를 직접 읽게 된다. 만료가 가까우면 뒤에서 새로 채운다
    _scheduler.add_job(_safe_leads_cache_warm, 'interval', seconds=20, id='leads_cache_warm', replace_existing=True)
    jobs.append('리드 캐시 미리 채우기(만료 25초 전)')

    # 수금 관리 알림 — 공사 현황 시트 U/V/W 입금 메모 변경 감지 (30초 주기)
    if os.getenv('SLACK_PAYMENT_BOT_TOKEN', '').strip():
        _scheduler.add_job(
            _safe_payment_sync,
            'interval',
            seconds=30,
            id='payment_sync',
        )
        jobs.append('수금 관리 30초')

        # 입금 반환(환불) 짝짓기 — 서버 보관 출금 문자 ↔ 시트 입금, 조건 맞으면 #입금_관리 후보 카드
        #   (2026-10-08 R4163-TH). 환불 뒤에 현금 기록이 들어오는 순서도 있어 주기 재평가.
        if os.getenv('SLACK_PAYMENT_INTAKE_CHANNEL', '').strip():
            _scheduler.add_job(
                _safe_refund_match_scan,
                'interval',
                minutes=10,
                id='refund_match_scan',
                next_run_time=_stagger(7.25),
                replace_existing=True,
            )
            jobs.append('입금 반환 짝짓기 10분')

        # 매니저 실수 감지 일일 요약 — 매일 오전 9시 (평일만, 매니저 출근 시각)
        # 2026-07-17 사용자 요청으로 기본 disable. 활성 원하면 env
        # PAYMENT_ALERT_DAILY_ENABLED=true 로 재활성.
        if os.getenv('PAYMENT_ALERT_DAILY_ENABLED', '').strip().lower() in ('1', 'true', 'yes', 'on'):
            _scheduler.add_job(
                _safe_payment_alert_daily,
                'cron',
                day_of_week='mon-fri',
                hour=9, minute=0,
                id='payment_alert_daily',
            )
            jobs.append('수금 매니저 실수 요약 평일 09시')
        else:
            logger.info('[SCHED] payment_alert_daily 비활성 (PAYMENT_ALERT_DAILY_ENABLED=false)')

        # 수금봇 토큰 health check — 매 1시간 (P1-4, 2026-07-10)
        # 토큰 만료·비활성화 시 관리자 DM 알림
        _scheduler.add_job(
            _safe_payment_bot_health,
            'interval', hours=1,
            id='payment_bot_health',
        )
        jobs.append('수금봇 health check 1시간')

    # 미발송 슬랙 알림 재발송 (SSL 에러 등으로 누락된 lead 자동 복구) — 5분 주기
    _scheduler.add_job(
        _safe_retry_pending_slack,
        'interval',
        minutes=5,
        id='retry_pending_slack',
        next_run_time=_stagger(0.75),
    )
    jobs.append('미발송 슬랙 재발송 5분')

    # 미발송 방문 카드 재발송 (전화WF sync SSL 안전망) — 5분 주기
    _scheduler.add_job(
        _safe_retry_pending_visit_notice,
        'interval',
        minutes=5,
        id='retry_pending_visit_notice',
        next_run_time=_stagger(1.75),
    )
    jobs.append('미발송 방문 카드 재발송 5분')

    # 방문 사진 배치 복구 (hang·재시작으로 중단된 업로드의 남은 사진 재저장) — 5분 주기
    _scheduler.add_job(
        _safe_recover_photo_batches,
        'interval',
        minutes=5,
        id='recover_photo_batches',
        next_run_time=_stagger(2.75),
    )
    jobs.append('방문 사진 배치 복구 5분')

    # 방문 캔버스1 정기 재생성 (이벤트 훅 누락·write-behind 레이스 안전망) — 10분 주기.
    # 캔버스1 방문 누락은 업무상 치명적인데 캔버스1은 등록·완료·확정 이벤트에서만
    # 재생성 → 훅 누락/레이스로 빠지면 다음 이벤트까지 영구 stale (L-03565 계기).
    # 주기 재생성으로 최대 10분 내 자가 치유. rebuild_canvas 는 env 없으면 no-op.
    _scheduler.add_job(
        _safe_rebuild_visit_canvas,
        'interval',
        minutes=10,
        id='rebuild_visit_canvas',
        next_run_time=_stagger(5.25),
    )
    jobs.append('방문 캔버스1 정기 재생성 10분')

    # 시트 직접수정 감지 → 공사확정 카드 반영+로그 (PM 미경유 편집 안전망) — 10분 주기.
    #   경영지원이 PM 안 거치고 시트를 직접 고치면 카드가 stale → 주기 대조로 자가 치유.
    _scheduler.add_job(
        _safe_reconcile_project_cards,
        'interval',
        minutes=10,
        id='reconcile_project_cards',
        next_run_time=_stagger(2.25),
    )
    jobs.append('프로젝트 카드 리컨사일 10분')

    # 2026-11-10 개인 원가 탭 ↔ 메인 — SB 는 원가 4칸만, 나머지(보기 칸·새 줄·순익)는 서버가. 5분 주기.
    if os.getenv('PERSONAL_COST_TAB_SYNC_ENABLED', '1').strip().lower() not in ('0', 'false', 'no'):
        _scheduler.add_job(
            _safe_personal_cost_tab_sync,
            'interval',
            minutes=5,
            id='personal_cost_tab_sync',
            next_run_time=_stagger(3.25),
            replace_existing=True,
        )
        jobs.append('개인 원가 탭 동기화 5분')

    # 고아 리드 감지 (시트에 있는데 슬랙 카드 흔적 없음 = Flask 재시작 등으로 발송 유실)
    # — 5분 주기, pending 큐에도 없는 케이스가 대상
    _scheduler.add_job(
        _safe_recover_orphan_leads,
        'interval',
        minutes=5,
        id='recover_orphan_leads',
        next_run_time=_stagger(3.75),
    )
    jobs.append('고아 리드 재발송 5분')

    # SSL 인증서 만료 체크 — 매일 09시 (Caddy 자동 갱신 실패 안전망)
    if os.getenv('SLACK_PUBLIC_HOST', '').strip():
        _scheduler.add_job(
            _safe_cert_expiry_check,
            'cron',
            hour=9, minute=0,
            id='cert_expiry_check',
        )
        # Flask 시작 시 1회 즉시 체크 — 재시작 직후 만료 임박 즉시 감지
        import threading as _th
        _th.Timer(30, _safe_cert_expiry_check).start()
        jobs.append('SSL 인증서 체크 매일 09시 + 시작 30초 후 1회')

    # 2026-07-09 매일 새벽 03:15 자동 백업 (users.db + Redis)
    _scheduler.add_job(
        _safe_daily_backup,
        'cron',
        hour=3, minute=15,
        id='daily_backup',
        replace_existing=True,
    )
    jobs.append('일 백업 매일 03:15')

    # 2026-09-11 정합성/불변식 점검 — 하루 2회. "조용히 틀린 값"(유령 코드·
    # 고아 수금완료·금액 이상치) 자동 감지 → 관리자 슬랙. dedup 하루 1회. 발송 채널 있을 때만.
    if os.getenv('INVARIANT_CHECKS_ENABLED', '1').strip().lower() not in ('0', 'false', 'no') \
            and (os.getenv('INVARIANT_ALERT_CHANNEL', '').strip() or os.getenv('SLACK_ADMIN_CHANNEL', '').strip()):
        # 2026-10-07 출퇴근 08~17시 → 출근 전 07:50·퇴근 전 16:30 (기존 08:30·18:30).
        _scheduler.add_job(
            _safe_invariant_checks,
            'cron',
            hour=7, minute=50,
            id='invariant_checks_daily',
            replace_existing=True,
        )
        _scheduler.add_job(
            _safe_invariant_checks,
            'cron',
            hour=16, minute=30,
            id='invariant_checks_evening',
            replace_existing=True,
        )
        jobs.append('정합성 점검 매일 07:50·16:30')

    # 2026-10-27 방문 일정 ↔ 캔버스1 누락 점검 — 평일 16:00(일정확정 전), 문제 있을 때만
    #   사장님 DM. 공휴일은 작업 안에서 skip. 일정확정 직후 점검은 /일정확정 핸들러에서.
    if os.getenv('VISIT_CANVAS_AUDIT_ENABLED', '1').strip().lower() not in ('0', 'false', 'no') \
            and (os.getenv('VISIT_AUDIT_ALERT_CHANNEL', '').strip() or os.getenv('SLACK_ADMIN_CHANNEL', '').strip()):
        _scheduler.add_job(
            _safe_visit_canvas_audit,
            'cron',
            day_of_week='mon-fri', hour=16, minute=0,
            id='visit_canvas_audit_daily',
            replace_existing=True,
        )
        jobs.append('방문 일정↔캔버스1 점검 평일 16:00')

    # 2026-11-22 실제 운전자 묻기 — 그날 확정한 차량 배정의 탄 사람들에게 저녁 18:30 슬랙 DM(월~토).
    #   누가 운전할지는 출발할 때 동행자끼리 정해서 배정 때 고르지 않는다(부장님). 확정 안 한 날은 안 보냄.
    if os.getenv('VEHICLE_DRIVER_ASK_ENABLED', '1').strip().lower() not in ('0', 'false', 'no'):
        _scheduler.add_job(
            _safe_vehicle_driver_ask,
            'cron',
            day_of_week='mon-sat', hour=18, minute=30,
            id='vehicle_driver_ask_daily',
            replace_existing=True,
        )
        jobs.append('차량 실제 운전자 묻기 월~토 18:30')

    # 2026-11-24 운행 종료 감지(services/vehicle_trip_watch) — U+ 차량 상태를 10분마다 받아 15시 뒤 45분 넘게 선 차의
    #   탄 사람에게 운전자 확인 DM, 다음 날 아침 09:10 답 없는 차 한 번 더. U+ 키가 없거나 END_ASK_ON=False 면 쉼/기록만.
    if os.getenv('VEHICLE_TRIP_WATCH_ENABLED', '1').strip().lower() not in ('0', 'false', 'no'):
        _scheduler.add_job(
            _safe_vehicle_trip_poll,
            'cron',
            day_of_week='mon-sat', hour='14-21', minute='*/10',
            id='vehicle_trip_poll',
            replace_existing=True,
        )
        _scheduler.add_job(
            _safe_vehicle_trip_morning,
            'cron',
            day_of_week='mon-sat', hour=9, minute=10,
            id='vehicle_trip_morning',
            replace_existing=True,
        )
        jobs.append('차량 운행 종료 감지 월~토 14~22시 10분마다 + 아침 09:10 다시 묻기')

    # 2026-11-24 U+커넥트 기능 옮기기(services/vehicle_api_sync) — 키가 없으면 모두 바로 쉰다.
    #   새벽 03:40 운행 기록(어제부터 3일), 07:30 단말 상태, 30분마다 차량 상태(06~23시), 08:40 경영지원 차량 알림.
    if os.getenv('VEHICLE_API_SYNC_ENABLED', '1').strip().lower() not in ('0', 'false', 'no'):
        _scheduler.add_job(_safe_vehicle_api_trips, 'cron', hour=3, minute=40,
                           id='vehicle_api_trips', replace_existing=True)
        _scheduler.add_job(_safe_vehicle_api_devices, 'cron', hour=7, minute=30,
                           id='vehicle_api_devices', replace_existing=True)
        _scheduler.add_job(_safe_vehicle_api_state, 'cron', hour='6-23', minute='5,35',
                           id='vehicle_api_state', replace_existing=True)
        _scheduler.add_job(_safe_vehicle_alerts, 'cron', hour=8, minute=40,
                           id='vehicle_alerts', replace_existing=True)
        jobs.append('U+ 운행 기록 03:40·단말 07:30·차량 상태 30분마다·차량 알림 08:40')

    # 2026-11-25 방문 일정 DM 은 차량 배정을 확정할 때 차와 함께 한 통 — 16:30(월~토)에 차량 배정을 기다리는
    #   다음 근무일이 있으면 관리자에게 알림만(services/visit_plan.remind_held). 12-01 부장님: 직원 DM 자동 발송은 없앰.
    from dashboard.services.visit_plan import REMIND_AT as _vp_auto
    _scheduler.add_job(_safe_visit_plan_dm_auto, 'cron', day_of_week='mon-sat', hour=_vp_auto[0], minute=_vp_auto[1],
                       id='visit_plan_dm_auto', replace_existing=True)
    jobs.append('방문 일정 차량 배정 기다림 알림(관리자) 월~토 %02d:%02d' % _vp_auto)

    # 2026-07-23 매일 아침 부재중/미완료 리마인드 (온라인 문의 채널) — 출근 직후.
    #   2026-10-07 출퇴근 08~17시 변경으로 09:00 → 08:10.
    _scheduler.add_job(
        _safe_absent_remind_daily,
        'cron',
        hour=8, minute=10,
        id='absent_remind_daily',
        replace_existing=True,
    )
    jobs.append('부재중 리마인드 매일 08:10')

    # 2026-07-28 미처리 정산 핀 리마인드 — #영업_관리 (세금계산서 관리 알림 봇).
    #   2026-10-07 출퇴근 08~17시 변경으로 13:00·16:00 (기존 14:00·17:00) → 같은 날 경영지원(SB)
    #   건의로 10:00·15:30 (오전=밤사이·아침 입금 모인 뒤 하루 처리 여유, 오후=퇴근 1시간 반 전 정리).
    # 경영지원이 고정한 입금내역·세금계산서(미처리) 요약. pins:read 필요.
    if os.getenv('SLACK_INVOICE_BOT_TOKEN', '').strip() and os.getenv('SLACK_INVOICE_CHANNEL_ID', '').strip():
        _scheduler.add_job(
            _safe_pin_remind_daily,
            'cron',
            hour=10, minute=0,
            id='pin_remind_daily',
            replace_existing=True,
        )
        jobs.append('정산 핀 리마인드 매일 10:00')
        # 2026-08-18 오후 재확인 — 하루 처리 후 남은 미처리 다시 리마인드 (동일 내용).
        _scheduler.add_job(
            _safe_pin_remind_daily,
            'cron',
            hour=15, minute=30,
            id='pin_remind_evening',
            replace_existing=True,
        )
        jobs.append('정산 핀 리마인드 매일 15:30')
    # 2026-11-01 전자결재 — 매달 첫 영업일 09:00 #전자_결재에 법인카드 지출결의서 안내(매일 부르고 날짜 판정은 함수가)
    if os.getenv('SLACK_EAPPROVAL_BOT_TOKEN', '').strip() and os.getenv('SLACK_EAPPROVAL_CHANNEL', '').strip():
        _scheduler.add_job(
            _safe_cardexp_remind,
            'cron',
            day='1-7', hour=9, minute=0,
            id='eap_cardexp_remind',
            replace_existing=True,
        )
        jobs.append('법인카드 지출결의 안내 매달 첫 영업일 09:00')
        # 2026-11-11 결재 리마인드 — 사람마다 '내 차례 목록' DM 한 통(영업일만, 판정은 함수가)
        for _kind, _h, _m in (('morning', 10, 0), ('approve', 14, 0), ('transfer', 15, 30)):
            _scheduler.add_job(
                _safe_eap_remind,
                'cron',
                hour=_h, minute=_m,
                args=[_kind],
                id=f'eap_remind_{_kind}',
                replace_existing=True,
            )
        jobs.append('전자결재 리마인드 10:00·14:00(승인)·15:30(이체)')
        # 2026-11-11 멈췄던 제출 이어서 처리 + 빠진 DM 채우기 — 5분마다, 재시작 1분 뒤 첫 실행
        from datetime import datetime as _dt, timedelta as _td
        _scheduler.add_job(
            _safe_eap_recover,
            'interval',
            minutes=5,
            next_run_time=_dt.now() + _td(minutes=1),
            id='eap_recover',
            replace_existing=True,
        )
        jobs.append('전자결재 멈춘 제출 복구 5분')
    # 2026-11-30 재시작 중 누른 슬랙 버튼 이어서 처리 — 대기 수신기(tools/slack_standby.py)가 받아 둔 것을 15초마다
    from datetime import datetime as _dt2, timedelta as _td2
    _scheduler.add_job(_safe_standby_replay, 'interval', seconds=15, next_run_time=_dt2.now() + _td2(seconds=10),
                       id='slack_standby_replay', replace_existing=True)
    jobs.append('재시작 중 누른 버튼 이어서 처리 15초')
    # 2026-12-05 재시작 의뢰함 — 사용자 계정(Claude 셸)이 남긴 쪽지를 서버가 받아 요청 기록 저장 + 승인 카드 발송.
    #   쪽지는 카드만 띄울 수 있고, 승인은 승인자 버튼·재시작은 SYSTEM 워치독만 한다.
    _scheduler.add_job(_safe_restart_inbox, 'interval', seconds=15, next_run_time=_dt2.now() + _td2(seconds=20),
                       id='restart_request_inbox', replace_existing=True)
    jobs.append('재시작 의뢰 쪽지 받기 15초')
    # 2026-11-05 휴가 — 입사일 기준 연차 자동 발생(입사 한 달마다·기념일). 휴가 봇이 있을 때만,
    #   실제로 넣는 건 LEAVE_ENABLED 뒤(run_accrual) — 플렉스를 쓰는 동안 장부·DM 이 따로 놀지 않게
    if os.getenv('SLACK_LEAVE_BOT_TOKEN', '').strip():
        _scheduler.add_job(
            _safe_leave_accrual,
            'cron',
            hour=7, minute=30,
            id='leave_accrual_daily',
            replace_existing=True,
        )
        jobs.append('연차 자동 발생 매일 07:30')
        # 연차 사용 촉진(11-18) — 연차가 생긴 뒤(07:30)에 본다. 주말에도 돈다(법 기간 10일은 달력 날짜)
        _scheduler.add_job(
            _safe_leave_promotion,
            'cron',
            hour=8, minute=10,
            id='leave_promotion_daily',
            replace_existing=True,
        )
        jobs.append('연차 사용 촉진 매일 08:10')
        # 휴가 승인 카드 빠진 것 다시 보내기(11-24 조용한 실패 점검) — 슬랙이 실패하면 신청이 승인 대기로 멈췄음
        _scheduler.add_job(_safe_leave_card_check, 'interval', minutes=10, id='leave_card_check',
                           replace_existing=True)
        jobs.append('휴가 승인 카드 빠진 것 다시 보내기 10분')
    # 2026-11-26 자금일보 자동 초안(services/fund_daily) — 07:00(SB 08:00 출근 전) 전 영업일 시트를 만든다.
    #   .env FUND_DAILY_MODE copy(사본 폴더에 'N 자동' 시트로 시험) / live(SB 파일에 직접) — 없거나 off 면 안 돎
    if (os.getenv('FUND_DAILY_MODE') or 'off').strip().lower() in ('copy', 'live'):
        # 07:00 에 서버가 재시작 중이면 기본(60초)으로는 그날을 로그 없이 건너뛰었음 — 2시간 안이면 뒤늦게라도 돎(11-29 점검)
        _scheduler.add_job(_safe_fund_daily, 'cron', day_of_week='mon-sat', hour=7, minute=0, id='fund_daily',
                           misfire_grace_time=7200, coalesce=True, replace_existing=True)
        jobs.append('자금일보 자동 초안 07:00')
    # 2026-11-28 이카운트 밤 자동 대조(services/ecount_recon) — 자정에 이카운트 회계거래조회를 읽어 공사 현황·장부와 맞춤
    #   (이카운트 = 시트일 때만 장부 맞춤, ③ 대조 매출·매입, 지난밤 알린 건 자동 완료). 아침 07:50 경영지원(SB) DM.
    #   .env ECOUNT_RECON_ENABLED=true(밤 대조) · ECOUNT_RECON_DM_ENABLED=true(아침 DM) — 부장님 승인 뒤에 켬
    if os.getenv('ECOUNT_RECON_ENABLED', '').strip().lower() in ('1', 'true', 'yes'):
        # 주말엔 안 돌림(11-28 부장님) — 화~토 00:10 = 월~금 밤. 금요일 밤(토 00:10) 대조를 월요일 아침 DM 이 씀
        _scheduler.add_job(_safe_ecount_recon, 'cron', day_of_week='tue-sat', hour=0, minute=10, id='ecount_recon_nightly',
                           misfire_grace_time=3600, replace_existing=True)
        jobs.append('이카운트 밤 대조 화~토 00:10')
        # 대조 도중 재시작되면 끊긴 채 07:50 DM 이 '쉬어요'로 나갔음(12-03 00:14) — 켜지고 2분 뒤 한 번 이어서(조건은 안에서)
        _scheduler.add_job(_safe_ecount_recon_resume, 'date', run_date=datetime.now() + timedelta(minutes=2),
                           id='ecount_recon_resume', misfire_grace_time=600, replace_existing=True)
        if os.getenv('ECOUNT_RECON_DM_ENABLED', '').strip().lower() in ('1', 'true', 'yes'):
            _scheduler.add_job(_safe_ecount_recon_dm, 'cron', day_of_week='mon-fri', hour=7, minute=50,
                               id='ecount_recon_dm', replace_existing=True)
            jobs.append('이카운트 대조 경영지원 DM 07:50')
        # 2026-11-30 매입 확인(services/purchase_check) — 밤 대조가 읽은 매입을 공사별로 점검·원가 칸(그룹웨어 /purchases).
        #   확인할 공사(01:40, 견적 원가 칸)를 읽은 뒤 02:30. 원가 쓰기는 .env PURCHASE_CHECK_WRITE=true 일 때만.
        if os.getenv('PURCHASE_CHECK_ENABLED', '').strip().lower() in ('1', 'true', 'yes'):
            _scheduler.add_job(_safe_purchase_check, 'cron', day_of_week='tue-sat', hour=2, minute=30, id='purchase_check',
                               misfire_grace_time=3600, coalesce=True, replace_existing=True)
            _scheduler.add_job(_safe_purchase_sb_digest, 'cron', day_of_week='mon-fri', hour=9, minute=10,
                               id='purchase_sb_digest', replace_existing=True)
            _scheduler.add_job(_safe_purchase_monthly_dm, 'cron', day='5-7', hour=9, minute=0, id='purchase_monthly_dm',
                               misfire_grace_time=7200, coalesce=True, replace_existing=True)
            jobs.append('매입 확인 화~토 02:30 · 경영지원 09:10 · 매달 5~7일 매니저 알림(한 번)')
    # 2026-11-26 차량 유류비·하이패스 ← SB 법인카드 월 지출결의서(services/vehicle_card_costs). 매일 아침 한 번 읽어
    #   차량 관리 비용에 넣음(SB 가 청구서 나온 뒤 채우는 파일이라 하루 한 번이면 충분)
    _scheduler.add_job(_safe_vehicle_card_costs, 'cron', day_of_week='mon-sat', hour=7, minute=20, id='vehicle_card_costs',
                       replace_existing=True)
    jobs.append('차량 유류·통행료(법인카드 지출결의서) 07:20')
    # 2026-11-25 휴가·토요 휴무 → 구글 공유 캘린더(services/leave_calendar). .env GW_LEAVE_CALENDAR_ID 가 있을 때만 10분마다 맞춤
    if os.getenv('GW_LEAVE_CALENDAR_ID', '').strip():
        _scheduler.add_job(_safe_leave_calendar_sync, 'interval', minutes=10, id='leave_calendar_sync',
                           next_run_time=datetime.now() + timedelta(minutes=1), replace_existing=True)
        jobs.append('휴가·토요 휴무 구글 캘린더 10분')
    # 2026-11-20 입사·퇴사 할 일(플렉스 「할 일」 대체) — 인사카드 맞추기 + 평일 기한 다가온 일 경영지원 DM
    if os.getenv('SLACK_EAPPROVAL_BOT_TOKEN', '').strip():
        _scheduler.add_job(_safe_hr_tasks, 'cron', hour=9, minute=0, id='hr_tasks_daily', replace_existing=True)
        jobs.append('입사·퇴사 할 일 매일 09:00')
    # 2026-11-06 시공팀 출퇴근 — 세콤 ERP 내보내기(매시 5분 C:\S1) 파일을 10분마다 장부로.
    #   누락 묻기(매일 08:30 본인 DM)·월말 정산(매달 1일 09:10 경영지원 DM)은 ATTENDANCE_ENABLED 뒤에만
    _scheduler.add_job(
        _safe_attendance_ingest,
        'interval', minutes=10,
        id='attendance_ingest',
        replace_existing=True,
    )
    jobs.append('세콤 출퇴근 파일 읽기 10분마다')
    if os.getenv('SLACK_LEAVE_BOT_TOKEN', '').strip() and \
            os.getenv('ATTENDANCE_ENABLED', '').strip().lower() in ('1', 'true', 'yes'):
        _scheduler.add_job(_safe_attendance_ask, 'cron', hour=8, minute=30,
                           id='attendance_ask_missing', replace_existing=True)
        _scheduler.add_job(_safe_attendance_monthly, 'cron', day=1, hour=9, minute=10,
                           id='attendance_monthly', replace_existing=True)
        jobs.append('시공팀 출퇴근 누락 묻기 매일 08:30 · 월말 정산 매달 1일 09:10')
    if os.getenv('SLACK_EAPPROVAL_BOT_TOKEN', '').strip() and os.getenv('SLACK_EAPPROVAL_CHANNEL', '').strip():
        # 2026-09-29 재활성 (사장님 승인): 경영지원(SB)이 수동으로 올리던 '수금완료 세금계산서
        #   미발행'을 자동화. 주간=① 수금완료·미발행(즉시 발행 대상, 짧고 급함),
        #   월간=① + ② 부분입금·미발행(계산서 마감 정리). 대상 0건이면 자동 skip.
        #   ※ 112건 미수금 리포트(send_weekly_collection_remind)는 계속 보류(데이터 정리 후 재활성).
        _scheduler.add_job(
            _safe_weekly_urgent_invoice_remind,
            'cron',
            day_of_week='mon', hour=8, minute=10,  # 2026-10-07 09:00→08:10 (출근 08시)
            id='weekly_urgent_invoice_remind',
            replace_existing=True,
        )
        jobs.append('수금완료 미발행 리마인드 매주 월 08:10')
        # 마감(10일) 이틀 전 8일 08:10(2026-10-07 출근 08시로 09→08:10), 8일이 주말·공휴일이면 직전 영업일 — 1~8일 매일 호출하고
        # 발송일 판정은 send_monthly_invoice_remind 가 한다 (2026-10-05 10일→8일).
        _scheduler.add_job(
            _safe_monthly_invoice_remind,
            'cron',
            day='1-8', hour=8, minute=10,
            id='monthly_invoice_remind',
            replace_existing=True,
        )
        jobs.append('계산서 마감 리마인드 매월 8일(직전 영업일) 08:10')

    # 2026-07-28 거래처 탭 국세청 상태 갱신. NTS_SERVICE_KEY 있을 때만.
    if os.getenv('NTS_SERVICE_KEY', '').strip():
        # 주간 풀갱신 (매주 월 04:00) — 기존 거래처 폐업/휴업 상태 변경 감지.
        _scheduler.add_job(
            _safe_partner_status_refresh,
            'cron',
            day_of_week='mon', hour=4, minute=0,
            id='partner_status_refresh',
            replace_existing=True,
        )
        jobs.append('거래처 상태 주간갱신 월 04:00')
        # 데일리 증분 (매일 07:00) — 신규 추가 거래처(J 빈 행)만 채움.
        _scheduler.add_job(
            _safe_partner_status_fill_new,
            'cron',
            hour=7, minute=0,
            id='partner_status_fill_new',
            replace_existing=True,
        )
        jobs.append('거래처 신규 증분 매일 07:00')

    # 2026-11-18 나라장터 입찰 공고 — 하루 세 번 모으고, 평일 08:30 새 공고 있을 때만 부장님 DM 한 통.
    #   G2B_SERVICE_KEY 있을 때만. 화면은 그룹웨어 /bids.
    if os.getenv('G2B_SERVICE_KEY', '').strip():
        _scheduler.add_job(
            _safe_g2b_collect,
            'cron',
            hour='7,12,16', minute=20,
            id='g2b_collect',
            replace_existing=True,
        )
        _scheduler.add_job(
            _safe_g2b_digest,
            'cron',
            hour=8, minute=30,
            id='g2b_morning_digest',
            replace_existing=True,
        )
        import threading as _th_g2b
        _th_g2b.Timer(120, _safe_g2b_bootstrap).start()
        jobs.append('나라장터 공고 모으기 07:20·12:20·16:20 + 평일 08:30 새 공고 DM')

    # 2026-11-29 일정 화면 미리 받기 — 4분마다 지난달~다다음달 일정공유를 새로 받아 둔다(화면을 연 사람이 구글을 기다리지 않게).
    _scheduler.add_job(
        _safe_schedule_warm,
        'interval',
        minutes=4,
        id='schedule_warm',
        next_run_time=_stagger(1.25),
        replace_existing=True,
    )
    jobs.append('일정 미리 받기 4분')

    # 2026-11-29 확인할 공사 — 밤마다 시트·견적 폴더·일정공유 캘린더를 다시 맞춰 본다(그룹웨어 /checks).
    #   결과가 아직 없으면(처음 배포) 시작 5분 뒤 한 번.
    _scheduler.add_job(
        _safe_project_checks,
        'cron',
        hour=1, minute=40,
        id='project_checks',
        misfire_grace_time=3600, coalesce=True,     # 01:40 에 재시작이 겹쳐도 1시간 안이면 돎(11-29)
        replace_existing=True,
    )
    import threading as _th_pc
    _th_pc.Timer(300, _safe_project_checks_bootstrap).start()
    jobs.append('공사 대조 다시 맞추기 01:40')

    # 2026-10-22 거래처 탭 캐시 10분마다 — 새 줄이 다음 날 아침까지 반영 안 되던 문제.
    #   (원래 07:00 국세청 증분에 묶여 있었음. 캐시는 시트 읽기뿐이라 국세청 키와 무관하게 등록.)
    _scheduler.add_job(
        _safe_partner_cache_rebuild,
        'interval',
        minutes=10,
        id='partner_cache_rebuild',
        next_run_time=_stagger(9.25),
        replace_existing=True,
    )
    jobs.append('거래처 캐시 재구성 10분마다')

    # 2026-09-02 사업자등록증 상태 캐시 워밍 — PM '첫 조회' 지연 제거 (Redis 영구캐시 + 워머).
    #   미캐시 비취소 프로젝트만 계산·저장(화면 밖 백그라운드). 이미 캐시된 건은 즉시 skip.
    _scheduler.add_job(
        _safe_warm_license_states,
        'interval',
        hours=6,
        id='warm_license_states',
        replace_existing=True,
    )
    # Flask 시작 60초 후 1회 즉시 워밍 (재시작 직후에도 캐시 채워둠 → 첫 조회 즉시)
    import threading as _th_warm
    _th_warm.Timer(60, _safe_warm_license_states).start()
    jobs.append('등록증 상태 캐시 워밍 6시간 + 시작 60초 후 1회')

    # 2026-10-30 예약 작업·시트 쓰기 대기열 감시 — 5분마다
    _scheduler.add_job(
        _safe_ops_watch,
        'interval',
        minutes=5,
        id='ops_watch',
        next_run_time=_stagger(4.25),
        replace_existing=True,
    )
    jobs.append('예약 작업·시트 쓰기 감시 5분')

    from apscheduler.events import (
        EVENT_JOB_ERROR, EVENT_JOB_EXECUTED, EVENT_JOB_MAX_INSTANCES, EVENT_JOB_MISSED,
    )
    global _scheduler_started_at
    _scheduler_started_at = time.time()
    _scheduler.add_listener(
        _on_job_event,
        EVENT_JOB_EXECUTED | EVENT_JOB_ERROR | EVENT_JOB_MAX_INSTANCES | EVENT_JOB_MISSED,
    )
    _scheduler.start()
    logger.info(f'[SCHED] 백그라운드 스케줄러 시작 ({" / ".join(jobs)} 주기)')


def stop_scheduler():
    global _scheduler
    if _scheduler is not None:
        try:
            _scheduler.shutdown(wait=False)
        except Exception:
            pass
        _scheduler = None
        logger.info('[SCHED] 스케줄러 정지')


def _is_transient_error(exc: Exception) -> bool:
    """일시 에러 (SSL/timeout/connection) 판정 — 다음 폴링에 자동 재시도되므로 알림 불필요."""
    s = str(exc).lower()
    return (
        'ssl' in s or 'wrong_version' in s or 'decryption_failed' in s
        or 'timeout' in s or 'connection' in s or 'bad_record_mac' in s
        or 'eof' in s or 'unreachable' in s or 'reset' in s
    )


def _safe_karrot_sync():
    """예외가 스케줄러를 중단시키지 않도록 wrapper"""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 당근 sync skip (폭주 방지)')
        return
    try:
        from dashboard.services.lead_sync import sync_karrot
        sync_karrot()
    except Exception as exc:
        logger.error(f'[SCHED] 당근 sync 실행 실패: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('karrot_sync_fail',
                          f':warning: 당근 sync 실패 — `{exc}`. 로그 확인 필요.')


def _safe_satoff_remind():
    try:
        from dashboard.services import sat_off
        sat_off.remind_not_done()
    except Exception as exc:
        logger.error(f'[SCHED] 스케줄 근무 선택 완료 알림 실패: {exc}', exc_info=True)


def _safe_leads_cache_warm():
    """리드 캐시(online_leads_sheet_data, 1분)가 25초 안에 끝나거나 없으면 시트에서 새로 채운다."""
    if not _redis_healthy():
        return
    try:
        from dashboard.utils.smart_cache_manager import get_smart_cache
        ms = get_smart_cache().redis.redis.pttl('cache:online_leads_sheet_data')
        if ms is not None and int(ms) > 25000:
            return
        from dashboard.services.lead_service import load_leads_data
        load_leads_data(force_refresh=True)
    except Exception as exc:
        logger.warning(f'[SCHED] 리드 캐시 미리 채우기 실패: {exc}')


def _safe_workflow_phone_sync():
    """슬랙 워크플로우가 메인 시트에 직접 추가한 전화 lead 보정.

    PHONE_WORKFLOW_SYNC_ENABLED=true 일 때만 활성화.
    기본 disable — 슬랙 도입 전 매니저가 시트 수동 입력할 때 자동 발번/카드 방지.
    Apps Script onEdit이 대신 lead_no 발번.
    """
    if os.getenv('PHONE_WORKFLOW_SYNC_ENABLED', 'false').lower() != 'true':
        return
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 워크플로 전화 lead 보정 skip')
        return
    try:
        from dashboard.services.lead_sync import sync_workflow_phone_leads
        sync_workflow_phone_leads()
    except Exception as exc:
        logger.error(f'[SCHED] 워크플로 전화 lead 보정 실패: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('workflow_phone_fail',
                          f':warning: 전화 lead 보정 실패 — `{exc}`.')


def _stagger(minutes: float):
    """첫 실행 시각을 부팅 뒤 N분으로 — 같은 주기 작업이 같은 순간에 몰리지 않게 (2026-10-28 4차).

    10분 주기 작업 넷(공사 카드 점검·방문 캔버스·반환 짝짓기·거래처 캐시)이 매번 같은 초에 시작해,
    그때마다 30초 주기 입금 폴러가 30~70초 걸려 다음 회차를 건너뛰었다(3일 400회, 정확히 10분 간격).
    2026-10-30: 2.5·5·7.5·9분은 30초의 배수라 여전히 입금 폴러와 같은 초에 시작했다(반환 짝짓기와 겹쳐
    10분마다 건너뜀 47회/9시간). 무거운 10분 작업은 x.25분 — 입금 폴러 회차 사이(15초 뒤)에 시작."""
    return datetime.now() + timedelta(minutes=minutes)


def _safe_rebuild_visit_canvas():
    """방문 일정 캔버스1 정기 재생성 안전망 (2026-08-06).

    캔버스1은 방문 등록·완료·확정 이벤트 훅에서만 재생성돼, 훅 누락이나
    write-behind(시트 반영 지연) 레이스로 방문이 빠지면 다음 이벤트까지 stale.
    방문 누락은 업무상 치명적이라 10분 주기로 강제 재생성해 자가 치유.
    rebuild_canvas 는 SLACK_VISIT_CANVAS_ID/토큰 없으면 자체적으로 no-op.
    """
    try:
        from dashboard.services.visit_canvas_sync import rebuild_canvas
        res = rebuild_canvas()
        # 연속 실패 수 — 3번(30분) 넘게 실패하면 관리자 알림 (2026-10-28 5차: canvases.edit 가 ok=false 를
        #   돌려주는 실패(토큰·권한·캔버스 삭제)는 예외가 아니라 WARNING 만 남아 캔버스가 며칠 멈춰도 몰랐음)
        _streak_key = 'canvas_rebuild_fail_streak'
        try:
            from dashboard.utils.redis_client import get_redis_client
            _rc = get_redis_client().redis
        except Exception:
            _rc = None
        if not res.get('ok') and res.get('reason'):
            logger.warning(f"[SCHED] 캔버스1 정기 재생성 skip/실패: {res.get('reason')}")
            _reason = str(res.get('reason'))
            if _rc is not None and 'env' not in _reason and '미설정' not in _reason:
                try:
                    n = _rc.incr(_streak_key)
                    _rc.expire(_streak_key, 6 * 3600)
                    if n >= 3:
                        _notify_admin('rebuild_canvas_fail',
                                      f':warning: 방문 캔버스1이 {n}번 연속 갱신되지 않았어요 — `{_reason[:150]}`')
                except Exception:
                    pass
        elif _rc is not None:
            try:
                _rc.delete(_streak_key)
            except Exception:
                pass
    except Exception as exc:
        logger.error(f'[SCHED] 캔버스1 정기 재생성 예외: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('rebuild_canvas_fail',
                          f':warning: 방문 캔버스1 정기 재생성 실패 — `{exc}`.')


def _safe_retry_pending_slack():
    """미발송 슬랙 알림 자동 재발송 (SSL 에러 등으로 누락된 lead 복구)"""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — pending slack 재발송 skip')
        return
    try:
        from dashboard.services.lead_sync import retry_pending_slack_notifications
        retry_pending_slack_notifications()
    except Exception as exc:
        logger.error(f'[SCHED] 미발송 슬랙 재발송 실패: {exc}', exc_info=True)
        if _is_transient_error(exc):
            return
        _notify_admin('retry_pending_fail',
                      f':warning: 미발송 슬랙 재발송 실패 — `{exc}`.')


def _safe_retry_pending_visit_notice():
    """미발송 방문 카드 자동 재발송 (전화WF sync SSL 에러 등 복구)"""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — pending visit notice 재발송 skip')
        return
    try:
        from dashboard.services.lead_sync import retry_pending_visit_notices
        retry_pending_visit_notices()
    except Exception as exc:
        logger.error(f'[SCHED] 미발송 방문 카드 재발송 실패: {exc}', exc_info=True)
        if _is_transient_error(exc):
            return
        _notify_admin('retry_visit_fail',
                      f':warning: 미발송 방문 카드 재발송 실패 — `{exc}`.')


def _safe_recover_photo_batches():
    """중단된 방문 사진 배치(photo_batch:*)의 남은 파일 재저장 — hang·재시작 안전망"""
    if not _redis_healthy():
        return
    try:
        from dashboard.blueprints.slack_bot import _recover_photo_batches
        _recover_photo_batches()
    except Exception as exc:
        logger.error(f'[SCHED] 방문 사진 배치 복구 실패: {exc}', exc_info=True)


def _safe_reconcile_project_cards():
    """시트 직접수정 감지 → 공사확정 카드 반영+로그 (경영지원 PM 미경유 편집 안전망)"""
    if not _redis_healthy():
        return
    try:
        from dashboard.services.project_reconcile import reconcile_project_cards
        reconcile_project_cards()
    except Exception as exc:
        logger.error(f'[SCHED] 프로젝트 카드 리컨사일 실패: {exc}', exc_info=True)


def _safe_personal_cost_tab_sync():
    """개인 원가 탭(박용구·박정우) ↔ 메인 원가 양방향 + 보기 칸·새 공사 줄 자동 (2026-11-10)."""
    if not _redis_healthy():
        return
    failed = False
    try:
        from dashboard.services.personal_cost_tabs import run_sync
        run_sync()
    except Exception as exc:
        failed = True
        if _is_transient_error(exc):
            logger.warning(f'[SCHED] 개인 원가 탭 동기화 일시 실패: {exc}')
        else:
            logger.error(f'[SCHED] 개인 원가 탭 동기화 실패: {exc}', exc_info=True)
    _fail_streak('personal_cost_tab', failed, '개인 원가 탭(박용구·박정우) 동기화')


def _safe_recover_orphan_leads():
    """시트에 등록됐지만 슬랙 카드 흔적 없는 고아 리드 자동 재발송.

    Flask 재시작 등으로 시트 append 후 pending 큐 등록 전에 프로세스가 죽어
    retry_pending_slack도 못 잡는 케이스 대응.
    """
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 고아 리드 재발송 skip')
        return
    try:
        from dashboard.services.lead_sync import recover_orphan_lead_notifications
        recover_orphan_lead_notifications()
    except Exception as exc:
        logger.error(f'[SCHED] 고아 리드 재발송 실패: {exc}', exc_info=True)
        if _is_transient_error(exc):
            return
        _notify_admin('recover_orphan_fail',
                      f':warning: 고아 리드 재발송 실패 — `{exc}`.')


def _safe_refund_match_scan():
    """출금 문자 ↔ 기록된 입금 반환 짝짓기 → 조건 충족 시 #입금_관리 후보 카드 (10분)."""
    if not _redis_healthy():
        return
    try:
        from dashboard.services.refund_match import scan_and_propose
        r = scan_and_propose()
        if r.get('proposed'):
            logger.info(f'[SCHED] 입금 반환 짝짓기: {r}')
        _fail_streak('refund_match', False, '')
    except Exception as exc:
        logger.warning(f'[SCHED] 입금 반환 짝짓기 실패: {exc}')
        _fail_streak('refund_match', True, f'입금 반환 짝짓기(10분) 실패 `{str(exc)[:150]}` — 반환 후보 카드가 안 떠요')


def _safe_payment_sync():
    """공사 현황 시트 U/V/W 입금 메모 변경 감지 → #수금_관리 채널 발송"""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 수금 sync skip')
        return
    try:
        from dashboard.services.payment_sync import sync_payments
        sync_payments()
    except Exception as exc:
        logger.error(f'[SCHED] 수금 알림 sync 실패: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('payment_sync_fail',
                          f':warning: 수금 알림 sync 실패 — `{exc}`.')


def _safe_payment_bot_health():
    """수금봇 토큰 health check — 매 1시간 (P1-4, 2026-07-10).

    auth.test 실패 시 관리자 DM 알림. 봇 토큰 만료·비활성화 즉시 감지.
    """
    token = os.getenv('SLACK_PAYMENT_BOT_TOKEN', '').strip()
    if not token:
        return
    try:
        from slack_sdk import WebClient
        from dashboard.blueprints.slack_bot import _verify_bot_token
        client = WebClient(token=token)
        ok = _verify_bot_token(client, '수금봇')
        if not ok:
            _notify_admin('payment_bot_health_fail',
                          ':warning: 수금봇 토큰 검증 실패 — 토큰 회전 필요 (`SLACK_PAYMENT_BOT_TOKEN`)')
    except Exception as exc:
        logger.warning(f'[SCHED] 수금봇 health check 예외: {exc}')


def _safe_payment_alert_daily():
    """매일 오전 9시 (평일) — 매니저 실수 전체 스캔 + 일일 요약 채널 발송 (2026-07-10)."""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 수금 매니저 요약 skip')
        return
    try:
        from dashboard.services.payment_alert_daily import run_daily_scan_and_summary
        run_daily_scan_and_summary()
    except Exception as exc:
        logger.error(f'[SCHED] 수금 매니저 요약 실패: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('payment_alert_daily_fail',
                          f':warning: 수금 매니저 실수 요약 실패 — `{exc}`.')


def _safe_payment_daily_report():
    """매일 18시 — 일일 요약 + 미수금 30일 경과 리포트 #수금_관리 채널 발송"""
    try:
        import os
        from slack_sdk import WebClient
        from dashboard.services.payment_sync import (
            daily_payment_summary, build_overdue_message,
        )
        token = os.getenv('SLACK_PAYMENT_BOT_TOKEN', '').strip()
        channel = os.getenv('SLACK_PAYMENT_CHANNEL', '').strip()
        if not token or not channel:
            return
        slack = WebClient(token=token)
        summary = daily_payment_summary()
        if summary:
            slack.chat_postMessage(channel=channel, text=summary)
        overdue = build_overdue_message(days=30)
        if overdue:
            slack.chat_postMessage(channel=channel, text=overdue)
    except Exception as exc:
        logger.error(f'[SCHED] 수금 일일 리포트 실패: {exc}', exc_info=True)


def _safe_homepage_sync():
    """예외가 스케줄러를 중단시키지 않도록 wrapper"""
    if not _redis_healthy():
        logger.warning('[SCHED] Redis 다운 — 홈페이지 메일 sync skip')
        return
    try:
        from dashboard.services.homepage_mail_sync import sync_homepage_email
        sync_homepage_email()
    except Exception as exc:
        logger.error(f'[SCHED] 홈페이지 메일 sync 실행 실패: {exc}', exc_info=True)
        if not _is_transient_error(exc):
            _notify_admin('homepage_sync_fail',
                          f':warning: 홈페이지 메일 sync 실패 — `{exc}`.')


def _safe_channeltalk_pending_check():
    """5분 경과한 미배정 채팅에 @here 알림 발송 (1분 주기)"""
    try:
        import time
        import json
        import urllib.request
        from dashboard.services import channeltalk_threads as _t

        channel = os.getenv('SLACK_CHANNELTALK_CHANNEL', '').strip()
        token = os.getenv('SLACK_BOT_TOKEN', '').strip()
        if not channel or not token:
            return

        threshold_sec = int(os.getenv('CHANNELTALK_REMIND_AFTER_MIN', '5')) * 60
        now = int(time.time())

        for entry in _t.list_pending():
            if entry.get('reminded'):
                continue
            elapsed = now - int(entry.get('created_at', 0))
            if elapsed < threshold_sec:
                continue

            # 알림 발송
            thread_ts = entry.get('thread_ts')
            chat_id = entry.get('chat_id')
            if not thread_ts:
                continue

            # 메시지 존재 확인 — 카드가 삭제됐으면 알림 skip + pending 제거
            try:
                check_req = urllib.request.Request(
                    f'https://slack.com/api/conversations.replies'
                    f'?channel={channel}&ts={thread_ts}&limit=1',
                    headers={'Authorization': f'Bearer {token}'},
                )
                with urllib.request.urlopen(check_req, timeout=5) as r:
                    check_resp = json.loads(r.read())
                if not check_resp.get('ok') or not check_resp.get('messages'):
                    logger.info(
                        f'[SCHED] 채널톡 카드 삭제됨 — 미응답 알림 skip (chat_id={chat_id})'
                    )
                    _t.remove_pending(chat_id)
                    continue
            except Exception as exc:
                logger.warning(f'[SCHED] 메시지 존재 확인 실패: {exc}')
                # 확인 실패 시에도 알림은 발송 (보수적)

            text = (
                f':alarm_clock: <!here> *고객이 {elapsed // 60}분째 답변을 기다리고 있어요*\n'
                f'_이 thread에서 답변 부탁드려요._'
            )
            try:
                req = urllib.request.Request(
                    'https://slack.com/api/chat.postMessage',
                    data=json.dumps({
                        'channel': channel,
                        'thread_ts': thread_ts,
                        'text': text,
                        'reply_broadcast': False,  # thread에만 — 메인 채널 중복 노출 방지
                    }).encode('utf-8'),
                    headers={
                        'Authorization': f'Bearer {token}',
                        'Content-Type': 'application/json; charset=utf-8',
                    },
                )
                with urllib.request.urlopen(req, timeout=5) as r:
                    resp = json.loads(r.read())
                if resp.get('ok'):
                    _t.mark_reminded(chat_id)
                    logger.info(f'[SCHED] 채널톡 미배정 알림 발송 (chat_id={chat_id}, {elapsed // 60}분 경과)')
                else:
                    logger.warning(f'[SCHED] 미배정 알림 발송 실패: {resp.get("error")}')
            except Exception as exc:
                logger.warning(f'[SCHED] 미배정 알림 예외: {exc}')
    except Exception as exc:
        logger.error(f'[SCHED] 채널톡 미배정 체크 실패: {exc}', exc_info=True)


def _safe_absent_remind_daily():
    """어제 미처리 문의 리마인드 카드 발송 (매일 아침 9시)."""
    try:
        from dashboard.services.absent_remind import send_daily_remind
        result = send_daily_remind()
        logger.info(f'[SCHED] 부재중 리마인드 실행 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 부재중 리마인드 실패: {exc}', exc_info=True)


def _safe_pin_remind_daily():
    """미처리 정산 핀 리마인드 발송 (매일 10:00·15:30 #영업_관리)."""
    try:
        from dashboard.services.pin_remind import send_pin_remind
        result = send_pin_remind()
        logger.info(f'[SCHED] 정산 핀 리마인드 실행 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 정산 핀 리마인드 실패: {exc}', exc_info=True)
    # 2026-10-30 이어서 경영지원(SB) 개인 DM — 금액 반영 대기 + 이카운트 매출전표 목록 (이카운트엔 안 보냄)
    #   사용자 지시로 기본 꺼짐 — .env SETTLEMENT_TODO_DM_ENABLED=true 로 켤 때까지 재시작해도 안 보냄
    if os.getenv('SETTLEMENT_TODO_DM_ENABLED', '').strip().lower() not in ('1', 'true', 'yes', 'on'):
        return
    try:
        from dashboard.services.ecount_sales import send_todo_dm
        result = send_todo_dm()
        logger.info(f'[SCHED] 경영지원 DM 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 경영지원 DM 실패: {exc}', exc_info=True)


def _safe_eap_recover():
    """전자결재 — 서버가 멈춰 끝나지 않은 제출을 이어서 처리, 진행 중 결재의 빠진 DM 채우기(11-11)."""
    try:
        from dashboard.blueprints.slack_eapproval import recover_jobs
        recover_jobs()
    except Exception as exc:
        logger.error(f'[SCHED] 전자결재 제출 복구 실패: {exc}', exc_info=True)


def _safe_standby_replay():
    """재시작 중 대기 수신기가 받아 둔 슬랙 버튼 누름 — 전자결재 승인은 이어서 처리, 나머지는 '다시 눌러 주세요'(11-30)."""
    try:
        from dashboard.services.slack_standby_replay import replay_inbox
        replay_inbox()
    except Exception as exc:
        logger.error(f'[SCHED] 재시작 중 누른 버튼 이어서 처리 실패: {exc}', exc_info=True)


def _safe_restart_inbox():
    """재시작 의뢰 쪽지(instance/restart_inbox) → 요청 기록 + 승인자 DM 카드(12-05). 카드 버튼은 메인봇이 받으므로 메인봇으로."""
    try:
        from dashboard.services.restart_request import process_inbox

        def _client():
            from slack_sdk import WebClient
            token = os.getenv('SLACK_BOT_TOKEN', '').strip()
            if not token:
                raise RuntimeError('SLACK_BOT_TOKEN 미설정')
            return WebClient(token=token)

        process_inbox(_client)
    except Exception as exc:
        logger.error(f'[SCHED] 재시작 의뢰 쪽지 처리 실패: {exc}', exc_info=True)


def _eap_test_mode_weekday_alert(today=None) -> bool:
    """평일인데 주말 시험 모드(EAPPROVAL_EXECUTOR_DM_IDS)가 켜져 있으면 관리자 알림 — 사람이 되돌리는 걸 잊으면
    경영지원에게 이체 요청 DM 이 안 갔다(2026-11-16 상태 머신 점검 H). 알렸으면 True."""
    from datetime import date as _date
    today = today or _date.today()
    if today.weekday() >= 5:
        return False
    try:
        from dashboard.services.e_approval import weekend_test_ids
        if not weekend_test_ids():
            return False
    except Exception:
        return False
    _notify_admin('eap_test_mode', ':warning: *전자결재 주말 시험 모드가 평일에 켜져 있어요* — 이체 요청 DM 이 '
                  '경영지원이 아니라 시험자에게만 가요. `.env` 의 `EAPPROVAL_EXECUTOR_DM_IDS` 를 지우고 재시작해 주세요.')
    logger.error('[SCHED] 전자결재 주말 시험 모드가 평일에 켜져 있음', extra={'force_alert': True})
    return True


def _safe_eap_remind(kind: str):
    """전자결재 리마인드(11-11) — 승인·최종 승인·수정 요청·이체 대기가 머물러 있으면 차례인 사람에게 DM."""
    if kind == 'morning':
        _eap_test_mode_weekday_alert()
    try:
        from dashboard.blueprints.slack_eapproval import post_reminders
        post_reminders(kind)
    except Exception as exc:
        logger.error(f'[SCHED] 전자결재 리마인드({kind}) 실패: {exc}', exc_info=True)


def _safe_cardexp_remind():
    """법인카드 지출결의서 안내 (매달 첫 영업일 09:00 #전자_결재). 첫 영업일이 아니면 아무것도 안 함."""
    try:
        from dashboard.blueprints.slack_eapproval import post_cardexp_reminder
        ts = post_cardexp_reminder()
        if ts:
            logger.info(f'[SCHED] 법인카드 지출결의 안내 게시: ts={ts}')
    except Exception as exc:
        logger.error(f'[SCHED] 법인카드 지출결의 안내 실패: {exc}', exc_info=True)


def _safe_leave_accrual():
    """연차 자동 발생 (매일 07:30) — 새로 생긴 연차만 넣고 본인 DM."""
    try:
        from dashboard.blueprints.slack_leave import run_accrual
        n = run_accrual()
        if n:
            logger.info(f'[SCHED] 연차 자동 발생 {n}줄')
    except Exception as exc:
        logger.error(f'[SCHED] 연차 자동 발생 실패: {exc}', exc_info=True)


FUND_DAILY_RETRY_WAITS = (120, 300)     # 드라이브가 잠깐 흔들린 것이면 2분·5분 뒤 다시(SB 08:00 출근 전)


def _safe_fund_daily():
    import time as _time
    from dashboard.services import fund_daily
    for attempt in range(len(FUND_DAILY_RETRY_WAITS) + 1):
        try:
            res = fund_daily.run()
        except Exception as exc:
            if attempt < len(FUND_DAILY_RETRY_WAITS):
                logger.warning(f'[SCHED] 자금일보 자동 초안 실패({attempt + 1}번째) — {FUND_DAILY_RETRY_WAITS[attempt]}초 뒤 다시: {exc}')
                _time.sleep(FUND_DAILY_RETRY_WAITS[attempt])
                continue
            # 예전엔 꼭 알림이 없어 드라이브 502·503 같은 글자에 '일시 오류'로 걸러져 버려졌음(11-29 점검)
            logger.error(f'[SCHED] 자금일보 자동 초안 실패({attempt + 1}번 시도) — 초안 없음: {exc}', exc_info=True,
                         extra={'force_alert': True})
            return
        if res.get('status') not in ('made', 'exists', 'off'):
            logger.error(f"[SCHED] 자금일보 자동 초안을 못 만듦: {res}", extra={'force_alert': True})
        elif res.get('caught_up'):
            logger.error(f"[SCHED] 자금일보 — 지난 실행이 빠져 {', '.join(res['caught_up'])} 시트도 함께 만듦(확인 필요)",
                         extra={'force_alert': True})
        return


def _safe_ecount_recon():
    try:
        from dashboard.services import ecount_recon
        ecount_recon.run_nightly()          # 실패는 안에서 force_alert 로 알림
    except Exception as exc:
        logger.error(f'[SCHED] 이카운트 밤 대조 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_ecount_recon_resume():
    try:
        from dashboard.services import ecount_recon
        res = ecount_recon.resume_after_restart()
        if res.get('resumed'):
            logger.info(f"[SCHED] 이카운트 밤 대조 이어서: {'성공' if res.get('ok') else '실패'} ({res.get('read_file') or '새로 읽음'})")
    except Exception as exc:
        logger.error(f'[SCHED] 이카운트 밤 대조 이어서 하기 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_purchase_check():
    try:
        from dashboard.services import purchase_check
        res = purchase_check.run()
        if not res.get('ok') and res.get('why') != 'running':
            logger.error(f'[SCHED] 매입 확인 못 돌림 — 화면은 지난 결과: {res}', extra={'force_alert': True})
    except Exception as exc:
        logger.error(f'[SCHED] 매입 확인 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_purchase_sb_digest():
    try:
        from dashboard.services import purchase_check
        res = purchase_check.send_sb_digest()
        if not res.get('ok'):
            logger.error(f'[SCHED] 매입 확인 경영지원 DM 못 보냄: {res}', extra={'force_alert': True})
    except Exception as exc:
        logger.error(f'[SCHED] 매입 확인 경영지원 DM 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_purchase_monthly_dm():
    try:
        from dashboard.services import purchase_check
        res = purchase_check.send_monthly_dm()
        if not res.get('ok'):
            logger.error(f'[SCHED] 매입 확인 매니저 알림 일부 못 보냄: {res}', extra={'force_alert': True})
    except Exception as exc:
        logger.error(f'[SCHED] 매입 확인 매니저 알림 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_ecount_recon_dm():
    try:
        from dashboard.services import ecount_recon
        res = ecount_recon.send_morning_dm()
        if not res.get('ok'):
            logger.error(f'[SCHED] 이카운트 대조 아침 DM 못 보냄: {res}', extra={'force_alert': True})
    except Exception as exc:
        logger.error(f'[SCHED] 이카운트 대조 아침 DM 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_vehicle_card_costs():
    try:
        from dashboard.services import vehicle_card_costs
        res = vehicle_card_costs.run()
        # 파일 없음·0줄 읽힘을 조용히 넘기지 않는다 — 달이 바뀌고 며칠 지나도 파일이 없으면 꼭 알림(11-29 점검)
        if res.get('status') != 'ok':
            if res.get('overdue'):
                logger.error(f'[SCHED] 차량 유류·통행료: 법인카드 지출결의서를 못 찾음 {res} — 파일 이름·위치가 바뀌었는지 확인',
                             extra={'force_alert': True})
            else:
                logger.warning(f'[SCHED] 차량 유류·통행료: 법인카드 지출결의서를 아직 못 찾음 {res}')
        elif not res.get('rows'):
            logger.warning(f'[SCHED] 차량 유류·통행료: 법인카드 지출결의서에서 읽은 줄이 0개 — 시트 모양이 바뀌었는지 확인 {res}')
    except Exception as exc:
        logger.error(f'[SCHED] 차량 유류·통행료 읽기 실패: {exc}', exc_info=True)


def _safe_leave_calendar_sync():
    try:
        from dashboard.services import leave_calendar
        leave_calendar.sync()
    except Exception as exc:
        logger.error(f'[SCHED] 휴가 캘린더 맞추기 실패: {exc}', exc_info=True)


def _safe_leave_card_check():
    """휴가 승인 카드 빠진 것 다시 보내기 (10분마다)."""
    try:
        from dashboard.blueprints.slack_leave import resend_missing_cards
        n = resend_missing_cards()
        if n:
            logger.info(f'[SCHED] 휴가 승인 카드 다시 보냄 {n}장')
    except Exception as exc:
        logger.error(f'[SCHED] 휴가 승인 카드 점검 실패: {exc}', exc_info=True)


def _safe_leave_promotion():
    """연차 사용 촉진 (매일 08:10) — 촉구 보내기·계획 기한 알림·지정 필요 경영지원 알림."""
    try:
        from dashboard.blueprints.slack_leave import run_promotion
        run_promotion()
    except Exception as exc:
        logger.error(f'[SCHED] 연차 사용 촉진 실패: {exc}', exc_info=True)


def _safe_hr_tasks():
    """입사·퇴사 할 일 (매일 09:00) — 새 할 일 DM + 평일 기한 알림."""
    try:
        from dashboard.blueprints.slack_hr_tasks import run_daily
        run_daily()
    except Exception as exc:
        logger.error(f'[SCHED] 입사·퇴사 할 일 실패: {exc}', exc_info=True)
    # 지운 서류의 파일이 남은 것 다시 지우기(11-24 조용한 실패 점검) — 남으면 hr 쪽이 ERROR
    try:
        from dashboard.services.hr import retry_undeleted_files
        retry_undeleted_files(alert=True)
    except Exception as exc:
        logger.error(f'[SCHED] 못 지운 서류 파일 다시 지우기 실패: {type(exc).__name__}', exc_info=True)


def _safe_attendance_ingest():
    """세콤 출퇴근 파일 → 장부 (10분마다, 새 줄만)."""
    try:
        from dashboard.services.attendance import ingest_dir
        n = ingest_dir()
        if n:
            logger.info(f'[SCHED] 세콤 출퇴근 {n}줄 새로 읽음')
    except Exception as exc:
        logger.error(f'[SCHED] 세콤 출퇴근 읽기 실패: {exc}', exc_info=True)


def _safe_attendance_ask():
    """시공팀 출퇴근 누락 묻기 (매일 08:30) — 세콤이 덜 찍힌 날 본인 DM."""
    try:
        from dashboard.blueprints.slack_attendance import run_ask_missing
        n = run_ask_missing()
        if n:
            logger.info(f'[SCHED] 출퇴근 누락 묻기 {n}명')
    except Exception as exc:
        logger.error(f'[SCHED] 출퇴근 누락 묻기 실패: {exc}', exc_info=True)


def _safe_attendance_monthly():
    """시공팀 조출·연장 월말 정산 (매달 1일 09:10) — 경영지원 DM."""
    try:
        from dashboard.blueprints.slack_attendance import run_monthly
        run_monthly()
    except Exception as exc:
        logger.error(f'[SCHED] 출퇴근 월말 정산 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_weekly_urgent_invoice_remind():
    """수금완료·미발행(즉시 발행 대상, ①) 주간 리마인드 (매주 월 09시 #영업_관리).
    경영지원(SB) 수동 게시 대체. 대상 0건이면 발송 skip."""
    try:
        from dashboard.services.invoice_collection_remind import send_weekly_urgent_invoice_remind
        result = send_weekly_urgent_invoice_remind()
        logger.info(f'[SCHED] 수금완료 미발행 주간 리마인드 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 수금완료 미발행 주간 리마인드 실패: {exc}', exc_info=True)


def _safe_monthly_invoice_remind():
    """세금계산서 마감 월간 리마인드 (매월 8일 또는 직전 영업일 09시 #영업_관리, 마감 10일)
    — ① 수금완료·미발행 + ② 부분입금·미발행."""
    try:
        from dashboard.services.invoice_collection_remind import send_monthly_invoice_remind
        result = send_monthly_invoice_remind()
        logger.info(f'[SCHED] 계산서 마감 월간 리마인드 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 계산서 마감 월간 리마인드 실패: {exc}', exc_info=True)


def _safe_vehicle_driver_ask():
    """그날 차량 배정(확정한 날)의 실제 운전자를 탄 사람들에게 묻는다(월~토 18:30)."""
    try:
        from dashboard.services.vehicle_driver import send_asks
        result = send_asks()
        logger.info(f'[SCHED] 차량 운전자 묻기: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 차량 운전자 묻기 실패: {exc}', exc_info=True)


def _safe_vehicle_trip_poll():
    """U+ 차량 상태로 운행 종료 감지(10분마다) — 키가 없으면 바로 쉰다. 일이 있을 때만 로그."""
    try:
        from dashboard.services.vehicle_trip_watch import poll
        result = poll()
        if result.get('ended') or result.get('error'):
            logger.info(f'[SCHED] 차량 운행 종료 감지: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 차량 운행 종료 감지 실패: {exc}', exc_info=True)


# 같은 작업이 연속으로 실패한 횟수 — 일시 오류 한 번으로 매번 울리지 않게, 2번 연속이면 force_alert(11-24 조용한 실패 점검)
_vehicle_api_fails: dict = {}
VEHICLE_API_ALERT_STREAK = 2


def _vehicle_api_problem(result) -> str:
    """작업 결과의 error/errors 를 한 줄로(없으면 '')."""
    if not isinstance(result, dict):
        return ''
    parts = []
    if result.get('error'):
        parts.append(str(result['error']))
    if result.get('errors'):
        parts.append('; '.join(str(e) for e in result['errors']))
    return ' / '.join(parts)[:400]


def _safe_vehicle_api_run(name: str, fn_name: str):
    """U+ 작업 실행 — 결과에 error/errors 가 있어도 INFO 로만 남던 것을 ERROR 로(11-24 조용한 실패 점검)."""
    try:
        from dashboard.services import vehicle_api_sync as vas
        result = getattr(vas, fn_name)()
    except Exception as exc:
        n = _vehicle_api_fails[fn_name] = _vehicle_api_fails.get(fn_name, 0) + 1
        logger.error(f'[SCHED] {name} 실패({n}회 연속): {exc}', exc_info=True,
                     force_alert=n >= VEHICLE_API_ALERT_STREAK)
        return
    problem = _vehicle_api_problem(result)
    if problem:
        n = _vehicle_api_fails[fn_name] = _vehicle_api_fails.get(fn_name, 0) + 1
        force = n >= VEHICLE_API_ALERT_STREAK or bool(isinstance(result, dict) and result.get('urgent'))
        days = f" · 오류 남은 날 {result['error_days']}일" if isinstance(result, dict) and result.get('error_days') else ''
        # get_logger(RequestContextLogger) 는 extra={'force_alert': True} 를 기록 속성으로 못 붙여서 키워드로 넘김
        logger.error(f'[SCHED] {name} 실패({n}회 연속){days}: {problem}', force_alert=force)
        return
    _vehicle_api_fails.pop(fn_name, None)
    if isinstance(result, dict) and result.get('notes'):
        logger.warning(f"[SCHED] {name}: {'; '.join(map(str, result['notes']))[:400]}")
    if not (isinstance(result, dict) and (result.get('skipped') or result.get('cached'))):
        logger.info(f'[SCHED] {name}: {result}')


def _safe_vehicle_api_trips():
    _safe_vehicle_api_run('U+ 운행 기록', 'sync_recent')


def _safe_vehicle_api_devices():
    _safe_vehicle_api_run('U+ 단말 상태', 'check_devices')


def _safe_vehicle_api_state():
    _safe_vehicle_api_run('U+ 차량 상태', 'refresh_state')


def _safe_vehicle_alerts():
    _safe_vehicle_api_run('차량 알림', 'send_alerts')


def _safe_vehicle_trip_morning():
    """어제 운전자 답이 없는 차 — 한 번 더 묻기(월~토 09:10)."""
    try:
        from dashboard.services.vehicle_trip_watch import remind_morning
        result = remind_morning()
        if not result.get('skipped'):
            logger.info(f'[SCHED] 어제 운전자 다시 묻기: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 어제 운전자 다시 묻기 실패: {exc}', exc_info=True)


def _safe_visit_plan_dm_auto():
    """다음 근무일 방문 일정 DM 이 아직 차량 배정을 기다리면 관리자에게 알림(월~토 16:30). 직원 DM 은 보내지 않음."""
    try:
        from dashboard.services.visit_plan import remind_held
        result = remind_held()
        if result:
            logger.info(f'[SCHED] 방문 일정 차량 배정 기다림 알림: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 방문 일정 차량 배정 기다림 알림 실패: {exc}', exc_info=True, extra={'force_alert': True})


def _safe_visit_canvas_audit():
    """방문 일정 ↔ 캔버스1 누락 점검 (평일 16:00). 문제 있을 때만 사장님 DM."""
    try:
        from dashboard.services.visit_canvas_audit import run_daily_canvas1_audit
        result = run_daily_canvas1_audit()
        logger.info(f'[SCHED] 방문 일정↔캔버스1 점검 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 방문 일정↔캔버스1 점검 실패: {exc}', exc_info=True)


def _safe_invariant_checks():
    """정합성/불변식 점검 실행 (하루 2회). 신규 위반만 관리자 슬랙."""
    try:
        from dashboard.services.invariant_checks import run_invariant_checks
        result = run_invariant_checks()
        logger.info(f'[SCHED] 정합성 점검 결과: {result}')
    except Exception as exc:
        logger.error(f'[SCHED] 정합성 점검 실패: {exc}', exc_info=True)


def _safe_partner_status_refresh():
    """거래처 탭 국세청 사업자등록 상태 주기 갱신 (주 1회). 폐업/휴업 최신화.

    조회 0건(키 미설정/API 실패)이면 refresh_partner_status 내부 가드로
    시트 쓰기 skip → 기존 값 보존.
    """
    try:
        from dashboard.services.partner_status_sync import refresh_partner_status
        result = refresh_partner_status(dry_run=False)
        s = result.get('summary', {})
        if result.get('skipped_write'):
            logger.warning('[SCHED] 거래처 상태 갱신 — 조회 0건으로 쓰기 skip (기존 보존)')
        else:
            logger.info(
                f"[SCHED] 거래처 상태 갱신 완료 — 계속 {s.get('계속사업자')}, "
                f"휴업 {s.get('휴업자')}, 폐업 {s.get('폐업자')}, 조회안됨 {s.get('조회안됨')}"
            )
    except Exception as exc:
        logger.error(f'[SCHED] 거래처 상태 갱신 실패: {exc}', exc_info=True)


# 나라장터 오류 글은 _safe_err 로 — requests 오류가 인증키 든 주소를 통째로 담는다(11-18)
def _safe_g2b_collect():
    from dashboard.services import g2b_bids
    try:
        g2b_bids.collect(days=2)
    except Exception as e:
        logger.error(f'[SCHED] 나라장터 공고 모으기 실패: {g2b_bids._safe_err(e)}')
    _safe_g2b_notice()


def _safe_g2b_digest():
    from dashboard.services import g2b_bids
    try:
        g2b_bids.collect(days=2)          # 07:20 이후 올라온 것까지 담아서
        _safe_g2b_notice()                # 방금 들어온 공고도 공고문(신용등급 기준)을 읽고 나서 알림(12-04)
        r = g2b_bids.send_morning_digest()
        logger.info(f'[SCHED] 나라장터 아침 알림 — {r}')
    except Exception as e:
        logger.error(f'[SCHED] 나라장터 아침 알림 실패: {g2b_bids._safe_err(e)}')


def _safe_schedule_warm():
    from dashboard.services import gw_schedule
    try:
        if gw_schedule.calendar_id():
            gw_schedule.warm()
    except Exception as e:
        logger.warning(f'[SCHED] 일정 미리 받기 실패: {type(e).__name__}: {str(e)[:200]}')
    try:                    # 일정 창 공사 정보 — 공사 목록도 미리(11-30, 누를 때 0.25초 기다리지 않게)
        from dashboard.services import project_checks
        project_checks.cached_records(refresh=True)
    except Exception as e:
        logger.warning(f'[SCHED] 일정용 공사 목록 미리 받기 실패: {type(e).__name__}: {str(e)[:200]}')


def _safe_project_checks():
    from dashboard.services import project_checks
    try:
        project_checks.run()
    except Exception as e:      # 밤 한 번 도는 작업 — 묻히지 않게 꼭 알림(11-29)
        logger.error(f'[SCHED] 확인할 공사 다시 맞추기 실패 — 화면은 지난 결과: {e}', exc_info=True,
                     extra={'force_alert': True})


def _safe_project_checks_bootstrap():
    """시작 5분 뒤 — 결과가 없거나 26시간 넘게 지났으면(밤 작업을 놓침) 한 번 맞춘다(11-29 넓힘)."""
    from dashboard.services import project_checks
    try:
        if not project_checks.has_result() or project_checks.result_age_hours() > 26:
            project_checks.run()
    except Exception as e:      # 예전엔 WARNING — 화면은 '처음 맞춰 보는 중'이 01:40 까지 계속(11-29)
        logger.error(f'[SCHED] 확인할 공사 첫 맞추기 실패: {e}', exc_info=True, extra={'force_alert': True})


def _safe_g2b_bootstrap():
    from dashboard.services import g2b_bids
    try:
        g2b_bids.maybe_bootstrap()
    except Exception as e:
        logger.warning(f'[SCHED] 나라장터 첫 채우기 실패: {g2b_bids._safe_err(e)}')
    _safe_g2b_notice()


def _safe_g2b_notice():
    """입찰 가능한 공고의 첨부 공고문 읽기(11-20) — 실패해도 모으기·알림엔 영향 없음."""
    from dashboard.services import g2b_bids, g2b_notice
    try:
        g2b_notice.run_pending()
    except Exception as e:
        logger.warning(f'[SCHED] 입찰 공고문 읽기 실패: {g2b_bids._safe_err(e)}')


def _safe_partner_status_fill_new():
    """신규 추가 거래처 J/K 증분 채움 (매일). J가 빈 행만 조회·기록.

    주간 풀갱신(_safe_partner_status_refresh)은 상태 변경 감지용으로 별도 유지.
    """
    try:
        from dashboard.services.partner_status_sync import (
            refresh_partner_status, rebuild_partner_caches,
        )
        result = refresh_partner_status(dry_run=False, only_blank=True)
        if not result.get('no_blank'):
            s = result.get('summary', {})
            logger.info(
                f"[SCHED] 거래처 신규 증분 채움 — {result.get('total_rows')}행 "
                f"(계속 {s.get('계속사업자', 0)}, 휴업 {s.get('휴업자', 0)}, "
                f"폐업 {s.get('폐업자', 0)}, 조회안됨 {s.get('조회안됨', 0)})"
            )
        # 거래처 캐시(상호→이메일, 번호→상호) 매일 재구성
        rebuild_partner_caches()
    except Exception as exc:
        logger.error(f'[SCHED] 거래처 신규 증분/캐시 실패: {exc}', exc_info=True)


def _safe_partner_cache_rebuild():
    """거래처 탭 캐시만 다시 만들기 (10분마다, 시트 읽기 1회 — 쓰기 없음).

    거래처 탭 새 줄이 다음 날 07:00 까지 계산서 창·발행 가능 판정에 안 잡히던 문제 (2026-10-22).
    국세청 상태(J/K) 증분은 매일 07:00 그대로 — 입력 중인 줄을 조회해 '조회안됨'으로 굳히지 않게.
    """
    try:
        from dashboard.services.partner_status_sync import rebuild_partner_caches
        rebuild_partner_caches()
        _fail_streak('partner_cache', False, '')
    except Exception as exc:
        logger.warning(f'[SCHED] 거래처 캐시 재구성 실패 (다음 주기 재시도): {exc}')
        _fail_streak('partner_cache', True, f'거래처 탭 캐시(10분) 재구성 실패 `{str(exc)[:150]}` — 계산서 창 거래처가 옛 정보')


def _safe_warm_license_states():
    """사업자등록증 상태 캐시 워밍 (백그라운드, 2026-09-02).

    PM 아코디언 '사업자등록증' 상태 조회는 Drive 폴더 조회(~1초)가 필요해 첫 조회가 느리다.
    Redis 영구캐시(30일) + 이 워머로 미리 채워 사용자 첫 조회도 즉시 응답되게 한다.
    캐시된 건은 즉시 skip(Drive 호출 X), 비취소·미캐시 건만 계산. 화면 밖 백그라운드 처리.
    """
    try:
        from dashboard.services.business_license_handler import warm_license_states
        warm_license_states()
    except Exception as exc:
        logger.error(f'[SCHED] 등록증 상태 캐시 워밍 실패: {exc}', exc_info=True)


def _safe_daily_backup():
    """매일 자동 백업 — users.db + Redis dump.rdb + 비밀값, 그리고 잠가서 구글 공유 드라이브로 외부 복사."""
    try:
        import sys as _sys, subprocess as _sp
        from pathlib import Path as _P
        script = _P(__file__).resolve().parent.parent.parent / 'scripts' / 'backup_daily.py'
        if not script.exists():
            logger.warning('[BACKUP] 스크립트 파일 없음')
            return
        result = _sp.run(
            [_sys.executable, '-X', 'utf8', str(script)],
            capture_output=True, text=True, timeout=600,   # 외부 백업 업로드·재시도 포함 (2026-10-30)
        )
        # result.stdout/stderr None 가능 (Windows 서비스 컨텍스트에서 capture 실패 케이스)
        _out = (result.stdout or '').strip()
        _err = (result.stderr or '').strip()
        if result.returncode == 0:
            logger.info(f'[BACKUP] 완료:\n{_out}' if _out else '[BACKUP] 완료 (stdout 없음)')
        else:
            logger.error(f'[BACKUP] 실패 (exit={result.returncode}):\n{_err}')
            _notify_admin(
                'daily_backup_fail',
                f':warning: 일 백업 실패 (exit={result.returncode})\n```{(_err or "(stderr 없음)")[:1000]}```',
            )
    except Exception as exc:
        logger.error(f'[BACKUP] 예외: {exc}', exc_info=True)


def _cert_alert_days(cert: dict) -> int:
    """알림 기준 남은 날 = 유효기간의 1/5 (최소 3일).

    2026-10-30: 예전엔 30일 고정 — Caddy 가 90일 인증서를 '30일 남았을 때' 갱신하니 정상인데도 갱신 직전마다
    알림이 떴다. 기간이 짧은 인증서(Let's Encrypt 45일 전환)도 같은 비율로: 90일→18일, 45일→9일."""
    from datetime import datetime as _dt
    try:
        nb = _dt.strptime(cert['notBefore'], '%b %d %H:%M:%S %Y %Z')
        na = _dt.strptime(cert['notAfter'], '%b %d %H:%M:%S %Y %Z')
        return max(3, (na - nb).days // 5)
    except Exception:
        return 18


def _safe_cert_expiry_check():
    """SLACK_PUBLIC_HOST 도메인의 SSL 인증서 만료일 체크.
    유효기간 1/5 이하로 남으면 관리자 알림 (Caddy 자동 갱신 실패 대비).
    """
    host = os.getenv('SLACK_PUBLIC_HOST', '').strip()
    if not host:
        return
    try:
        import socket
        import ssl
        from datetime import datetime as _dt
        ctx = ssl.create_default_context()
        with socket.create_connection((host, 443), timeout=10) as sock:
            with ctx.wrap_socket(sock, server_hostname=host) as ssock:
                cert = ssock.getpeercert()
        not_after = cert.get('notAfter')
        if not not_after:
            return
        # 'Jun 30 09:00:00 2026 GMT' 양식
        expiry = _dt.strptime(not_after, '%b %d %H:%M:%S %Y %Z')
        days_left = (expiry - _dt.utcnow()).days
        if days_left <= _cert_alert_days(cert):
            _notify_admin(
                f'cert_expiry_{host}',
                f':warning: *SSL 인증서 만료 임박* — `{host}` 인증서가 *{days_left}일* 후 만료. '
                f'Caddy 는 유효기간이 1/3 남으면 자동 갱신하는데 아직 안 됐어요 → '
                f'Caddy 로그(C:\\Users\\SECOM\\caddy\\service_stderr.log)·재시작 점검.'
            )
        else:
            logger.debug(f'[SCHED] SSL 인증서 만료까지 {days_left}일 ({host})')
    except Exception as exc:
        logger.warning(f'[SCHED] 인증서 만료 체크 실패: {exc}')

