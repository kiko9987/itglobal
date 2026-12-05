"""시트 직접수정 감지 리컨사일러 (2026-09-10).

경영지원(샛별) 등이 PM을 안 거치고 구글 시트를 직접 수정하면 공사확정 카드가 stale.
PM 편집 경로(projects.py)는 notify_project_field_changes 로 카드 재렌더+댓글 로그가 되지만,
시트 직접수정은 훅이 없어 누락된다. 이 폴러가 주기적으로 시트 vs 스냅샷을 대조해
직접수정을 감지 → 기존 notify_project_field_changes(카드 재렌더 + '[코드 데이터 수정 알림]'
댓글) 를 재활용해 반영한다.

PM 편집 중복 방지: PM 편집 시 projects.py 가 project_pm_edit:{code} 마커(15분)를 세팅 →
폴러는 그 건은 조용히 스냅샷만 맞추고 재발송하지 않는다(write-behind 지연 레이스도 차단).

안전장치(payment_sync 패턴): 첫 감지=베이스라인만 무발송, 한 폴링에 변경 과다면 재베이스라인만.
대상=공사확정 카드 매핑(project_card_msg:{code})이 살아있는 프로젝트만.
"""
import os

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
from dashboard.services.project_state import spec_cancelled as _spec_cancelled

_SNAP_PREFIX = 'card_field_snap:'
_SNAP_TTL = 60 * 60 * 24 * 180        # 180일 (카드 매핑 TTL과 정렬)
_MUTEX_KEY = 'project_reconcile:running'
_MUTEX_TTL = 300
_PM_MARK_PREFIX = 'project_pm_edit:'  # PM 편집 최근 마커 (projects.py 가 세팅)
_SYS_MARK_PREFIX = 'project_sys_edit:'  # 시스템 자동기록 마커(값=편집자 라벨). 있으면 그 라벨로 표기.
_MAX_PER_TICK = 30                    # 이 이상 변경 = 비정상(시트 대량수정 등) → 재베이스라인만
# 리컨사일러 감시 제외 필드 — 공사확정 카드에 표시 안 되고 전용 채널(#수금_관리)이 담당.
#   계산서(Y)는 유지: 미발행→'잔금 - 발행완료' 변화로 발행 완료를 인지할 수 있어 유용.
#   수금 3단계·수금날짜는 매 입금마다 바뀌어 노이즈 → 리컨사일러에서만 제외(PM편집 _NOTIFY_FIELDS는 유지).
_RECONCILE_EXCLUDE = {'계약금', '중도금', '잔금', '수금 날짜'}


def _dec(v):
    return v.decode() if isinstance(v, bytes) else v


def store_field_snapshot(rc, code: str, data: dict, fields) -> None:
    """프로젝트의 _NOTIFY_FIELDS 원본값을 Redis 해시 스냅샷으로 저장(카드가 반영하는 최신 상태)."""
    snap = {f: str(data.get(f) if data.get(f) is not None else '') for f in fields}
    try:
        rc.delete(_SNAP_PREFIX + code)
        if snap:
            rc.hset(_SNAP_PREFIX + code, mapping=snap)
        rc.expire(_SNAP_PREFIX + code, _SNAP_TTL)
    except Exception as exc:
        logger.debug(f'[RECONCILE] 스냅샷 저장 실패 ({code}): {exc}')


def sync_snapshot_fields(code: str, values: dict) -> None:
    """이미 알림을 보낸 변경을 스냅샷에도 반영 — 리컨사일러가 같은 변경을 '시트 직접수정'으로
    다시 감지해 댓글을 또 달지 않게 (2026-10-06).

    계기: R4029-JK 9/30 17:02 PM 편집 → 서버 재시작(17:09)으로 리컨사일러 10분 주기가 리셋돼
    첫 점검이 17:19 → PM 편집 15분 마커(17:17 만료)가 이미 지나 같은 변경에 '(시트 직접수정)'
    중복 댓글. 마커(시간)에만 기대지 않고 알림 경로가 기준값을 직접 맞춘다.
    스냅샷이 아직 없으면(첫 감지 전) 건드리지 않음 — 베이스라인은 리컨사일러가 시트에서 잡는다.
    """
    if not code or not values:
        return
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
        key = _SNAP_PREFIX + code
        if not rc.exists(key):
            return
        rc.hset(key, mapping={f: ('' if v is None else str(v)) for f, v in values.items()})
    except Exception as exc:
        logger.debug(f'[RECONCILE] 스냅샷 동기화 실패 ({code}): {exc}')


def _save_sheet_cancel_snapshot(code: str, prev: dict, cur: dict) -> None:
    """시트에서 직접 취소한 공사도 취소 전 값을 남긴다 — 버튼 취소와 같은 스냅샷(2026-11-16 상태 머신 점검 A4).

    예전엔 이 경로가 스냅샷을 안 남겨, 나중에 [공사 재개]하면 공사 확정일이 오늘로 덮이고 총액은 0 으로 남았다.
    경영지원 관행(총액 0 + 특이사항 '공사 취소')이면 총액은 취소 전 기준값(prev)에서 가져온다. 이미 있으면 그대로."""
    try:
        from dashboard.services import cancel_snapshot
        if cancel_snapshot.load_raw(code):
            return
        def _pick(f):
            v = str(cur.get(f) if cur.get(f) is not None else '').strip()
            return v if v not in ('', '0', 'nan') else str(prev.get(f, '') or '').strip()
        cancel_snapshot.save(code, {
            'confirmed_date': _pick('공사 확정'),
            'payment_confirmed': cancel_snapshot.payment_confirmed(cur.get('수금 확인')),
            'total_1': _pick('총액 1'),
        }, by='시트정리')
        logger.info(f'[RECONCILE] 시트 공사취소 스냅샷 저장: {code}')
    except Exception as exc:
        logger.warning(f'[RECONCILE] 시트 공사취소 스냅샷 실패 ({code}): {exc}')


def reconcile_project_cards() -> dict:
    """공사확정 카드 있는 프로젝트의 시트 직접수정 감지 → 카드 반영 + 로그. 스케줄러 진입점."""
    result = {'checked': 0, 'reflected': 0, 'baseline': 0}
    try:
        from dashboard.utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception as exc:
        logger.warning(f'[RECONCILE] Redis 불가: {exc}')
        return result

    # 동시 실행 방지
    try:
        if not rc.set(_MUTEX_KEY, '1', nx=True, ex=_MUTEX_TTL):
            return result
    except Exception:
        pass

    try:
        from dashboard.services.project_service import get_project_records
        from dashboard.services.project_slack_notifier import (
            _NOTIFY_FIELDS, _fmt_field, notify_project_field_changes,
        )
        watch = _NOTIFY_FIELDS - _RECONCILE_EXCLUDE   # 카드 표시 정보 + 계산서 (수금 3단계·수금날짜 제외)

        # 카드 매핑 살아있는 코드 집합
        live = set()
        try:
            for k in rc.scan_iter(match='project_card_msg:*', count=500):
                ks = _dec(k)
                live.add(ks.split(':', 1)[1])
        except Exception as exc:
            logger.warning(f'[RECONCILE] 카드 매핑 스캔 실패: {exc}')
            return result
        if not live:
            return result

        recs = get_project_records(force_refresh=True) or []
        # 감시 칸이 통째로 없으면(열을 넣거나 이름을 바꾼 직후 읽은 데이터) 비교하지 않는다 — 없는 칸을 ''로 보면
        #   리드가 붙은 카드마다 'Lead No 지워짐'으로 잡혀 댓글이 나가거나 기준값이 빈 값으로 덮인다(2026-12-05).
        if recs:
            absent = sorted(f for f in watch if f not in recs[0])
            if absent:
                # 읽기는 탭 전체라 잠깐 빠질 일은 없다 — 빠졌다면 머리글 이름이 바뀐 것: 관리자가 알아야 함(에러 알림)
                logger.error(f'[RECONCILE] 감시 칸이 공사 현황에 없음 {absent[:4]} — 머리글 이름이 바뀐 듯, 카드 대조 멈춤')
                try:
                    from dashboard.utils.google_sheets import invalidate_main_column_mapping
                    invalidate_main_column_mapping()
                except Exception:
                    pass
                return result
        drift = []
        for r in recs:
            code = str(r.get('프로젝트 코드', '')).strip()
            if not code or code not in live:
                continue
            result['checked'] += 1
            cur = {f: str(r.get(f) if r.get(f) is not None else '') for f in watch}
            try:
                prev_raw = rc.hgetall(_SNAP_PREFIX + code)
            except Exception:
                prev_raw = {}
            prev = {_dec(kk): _dec(vv) for kk, vv in (prev_raw or {}).items()}

            if not prev:
                store_field_snapshot(rc, code, r, watch)  # 첫 감지 = 베이스라인
                result['baseline'] += 1
                continue

            # 감시 필드가 새로 생긴 경우(예: 2026-10-22 거래처명) 스냅샷에 없는 필드는 지금 값을
            # 조용히 기준값으로 — 없으면 '' → 현재값 변화로 보여 카드 수백 장에 댓글이 쏟아진다.
            missing = {f: cur.get(f, '') for f in watch if f not in prev}
            if missing:
                try:
                    rc.hset(_SNAP_PREFIX + code, mapping=missing)
                except Exception as exc:
                    logger.debug(f'[RECONCILE] 새 필드 기준값 저장 실패 ({code}): {exc}')
                prev.update(missing)

            diffs = [f for f in watch
                     if _fmt_field(f, prev.get(f, '')) != _fmt_field(f, cur.get(f, ''))]
            if not diffs:
                continue

            # PM 편집 최근 마커 → 조용히 스냅샷만 (중복 발송 방지)
            try:
                pm_recent = rc.get(_PM_MARK_PREFIX + code)
            except Exception:
                pm_recent = None
            if pm_recent:
                store_field_snapshot(rc, code, r, watch)
                continue

            # 시스템 자동기록 마커면 그 라벨(예: '시스템 자동기록(계산서)'), 아니면 사람 직접수정
            try:
                _sysm = rc.get(_SYS_MARK_PREFIX + code)
            except Exception:
                _sysm = None
            sys_label = _dec(_sysm) if _sysm else '시트 직접수정'
            drift.append((code, r, prev, diffs, sys_label))

        if not drift:
            return result

        # 안전장치 — 한 폴링에 변경 과다면 발송 없이 재베이스라인만
        if len(drift) > _MAX_PER_TICK:
            logger.warning(
                f'[RECONCILE] 변경 과다({len(drift)}) — 재베이스라인만, 발송 skip')
            for code, r, prev, diffs, _sl in drift:
                store_field_snapshot(rc, code, r, watch)
            return result

        for code, r, prev, diffs, sys_label in drift:
            field_changes = [
                {'field_name': f,
                 'old_value': prev.get(f, ''),
                 'new_value': str(r.get(f) if r.get(f) is not None else '')}
                for f in diffs
            ]
            # 시트에서 직접 '공사 취소' 정리(총액 0 등)한 건도 카드에 반영 — 버튼 안 눌러도.
            #   특이사항이 '공사 취소'로 바뀜=취소, 벗어남=재개. 취소/재개는 카드 회색↔복원+댓글
            #   전담 처리(일반 필드 댓글·금액 DM 대신). 2026-09-15.
            _spec_prev = str(prev.get('수금 관련 특이사항', '') or '')
            _spec_cur = str(r.get('수금 관련 특이사항') or '')
            _to_cancel = _spec_cancelled(_spec_cur) and not _spec_cancelled(_spec_prev)
            _from_cancel = _spec_cancelled(_spec_prev) and not _spec_cancelled(_spec_cur)
            try:
                if _to_cancel:
                    _save_sheet_cancel_snapshot(code, prev, r)
                    from dashboard.blueprints.slack_bot import apply_project_cancel_to_slack
                    # 시트 직접 정리=경영지원 본인이 인지 → 샛별 DM skip(send_dm=False).
                    apply_project_cancel_to_slack(code, r, '시트정리', send_dm=False)
                    logger.info(f'[RECONCILE] 시트 공사취소 감지 → 카드 취소 반영: {code}')
                elif _from_cancel:
                    from dashboard.blueprints.slack_bot import apply_project_uncancel_to_slack
                    apply_project_uncancel_to_slack(code, r, '시트정리', notify=False)
                    logger.info(f'[RECONCILE] 시트 취소되돌림 감지 → 카드 복원: {code}')
                else:
                    notify_project_field_changes(code, field_changes, latest_data=r,
                                                 editor=sys_label)
                    logger.info(f'[RECONCILE] 시트 직접수정 감지 → 카드 반영+로그: {code} {diffs}')
                result['reflected'] += 1
            except Exception as exc:
                logger.warning(f'[RECONCILE] 처리 실패 ({code}): {exc}')
            # 공사 금액(총액1·부가세) 시트 직접 변경 = 샛별 우회 → 경영지원 별도 DM.
            #   단, 취소/재개(총액 0 정리 등)면 금액수정 아님 → skip.
            if not (_to_cancel or _from_cancel):
                try:
                    from dashboard.services.project_slack_notifier import (
                        notify_amount_edit_to_settlement)
                    notify_amount_edit_to_settlement(
                        code, field_changes, editor_label=sys_label, latest_data=r)
                except Exception as exc:
                    logger.warning(f'[RECONCILE] 경영지원 금액 DM 오류 ({code}): {exc}')
            # 현장 주소·유입 구분 시트 직접 변경 → 경영지원(SB) 알림만 (2026-11-09, 이카운트 반영용)
            try:
                from dashboard.services.project_slack_notifier import notify_info_edit_to_settlement
                notify_info_edit_to_settlement(
                    code, field_changes, editor_label=sys_label, latest_data=r)
            except Exception as exc:
                logger.warning(f'[RECONCILE] 경영지원 정보 DM 오류 ({code}): {exc}')
            # notify 성공/실패와 무관하게 스냅샷 갱신 (반복 발송 방지)
            store_field_snapshot(rc, code, r, watch)

        return result
    finally:
        try:
            rc.delete(_MUTEX_KEY)
        except Exception:
            pass
