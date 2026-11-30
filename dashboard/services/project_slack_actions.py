"""공사 확정 카드 슬랙 액션 실행자 (내용 수정 / 공사 취소).

- Flask HTTP 라우트를 우회하고 내부 헬퍼를 직접 호출한다.
- 슬랙 이벤트는 이미 signing_secret 로 검증됐으므로 별도 로그인 세션이 필요 없다.
- 관리 사이트의 편집·취소 API와 동일한 시트 write / 캐시 무효화 / 감사 로그 / 슬랙 답글
  경로를 재사용해 UX·데이터가 일관되도록 한다.
"""
from __future__ import annotations

import os
import re
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
from dashboard.services.project_state import spec_cancelled as _spec_cancelled


# ─────────────────────────────────────────────────────────────
# 헬퍼 (공통)
# ─────────────────────────────────────────────────────────────
def _load_project(code: str) -> Optional[Dict[str, Any]]:
    from dashboard.services.project_service import get_project_records
    records = get_project_records() or []
    return next(
        (r for r in records if (r.get('프로젝트 코드') or '').strip() == code),
        None,
    )


def _get_sheet_context() -> Tuple[Any, str, str]:
    from dashboard.services.project_service import get_sheets_manager
    manager = get_sheets_manager()
    sheet_id = os.getenv('GOOGLE_SHEET_ID')
    sheet_name = os.getenv('GOOGLE_SHEET_NAME', '공사 현황')
    if not sheet_id:
        raise RuntimeError('GOOGLE_SHEET_ID 미설정')
    return manager, sheet_id, sheet_name


def _find_row_number(manager, sheet_id: str, sheet_name: str, code: str) -> Optional[int]:
    """A열 프로젝트 코드로 행 번호 조회. 관리 사이트 _find_project_and_row 와 동등."""
    try:
        return manager.find_row_by_project_code(sheet_id, code, f'{sheet_name}!A:A')
    except Exception as exc:
        logger.warning(f'[SLACK/action] 행 번호 조회 실패 ({code}): {exc}')
        return None


def _audit_log(**kwargs) -> None:
    """audit_repo.log_action 얇은 래퍼. 예외는 삼킴."""
    try:
        from dashboard.utils.user_database import get_audit_repository
        get_audit_repository().log_action(**kwargs)
    except Exception as exc:
        logger.warning(f'[SLACK/action] 감사 로그 실패: {exc}')


def _queue_bg_color(sheet_id: str, sheet_name: str, row_number: int, color_type: str, tag: str = '',
                    code: str = '') -> None:
    """행 배경색 갱신을 큐로 위임 (write-behind). code 를 주면 쓰기 직전에 그 행이 그 공사인지 확인(11-16)."""
    try:
        from dashboard.services.sheet_write_queue import enqueue
        enqueue('sheet_bg_color', {
            'sheet_id': sheet_id, 'sheet_name': sheet_name,
            'row_number': row_number, 'color_type': color_type,
            'tag': tag, 'expect_code': code,
        })
    except Exception as exc:
        logger.warning(f'[SLACK/action] bg_color enqueue 실패 ({tag}): {exc}')


def _queue_batch_write(sheet_id: str, updates: list, tag: str, code: str = '', sheet_name: str = '',
                       row_number: Optional[int] = None) -> None:
    """batch_update_cells 을 큐로 위임 (write-behind).
    공사 행 쓰기면 code·sheet_name·row_number 를 준다 — 쓰기 직전 행 확인 + _version +1 (2026-11-16 점검)."""
    from dashboard.services.sheet_write_queue import enqueue
    payload = {'sheet_id': sheet_id, 'updates': updates, 'tag': tag}
    if code and sheet_name and row_number:
        payload.update(expect_code=code, sheet_name=sheet_name, row_number=int(row_number), bump_version=True)
    enqueue('sheet_batch_write', payload)


# ─────────────────────────────────────────────────────────────
# 공사 취소
# ─────────────────────────────────────────────────────────────
def perform_cancel(code: str, by_display_name: str, reason: str = '') -> Dict[str, Any]:
    """관리 사이트 [공사 취소] 버튼과 동일 효과 (취소 상태 즉시 반영).

    수금 관련 특이사항='공사 취소'(+사유), 수금 확인=FALSE, 공사 확정=''.
    2026-09-16 설계: **취소 상태는 즉시**, **매출(총액 1)=0 은 경영지원(황샛별) ✅ 후**
    별도 적용(apply_cancel_zero_total). 재개 시 원복 위해 총액 1 원본을 스냅샷에 보존.
    reason(취소 사유)은 특이사항 병기 + 감사로그. 감사 로그·캐시 무효화까지 처리.
    """
    project = _load_project(code)
    if not project:
        return {'ok': False, 'reason': 'not_found'}

    if _spec_cancelled(project.get('수금 관련 특이사항', '') or ''):
        return {'ok': False, 'reason': 'already_cancelled', 'project': project}

    manager, sheet_id, sheet_name = _get_sheet_context()
    row_number = _find_row_number(manager, sheet_id, sheet_name, code)
    if not row_number:
        return {'ok': False, 'reason': 'row_not_found'}

    # 되돌리기 시 원본 복원용 스냅샷. 공사 확정일 + 수금 확인 + 총액 1 보존
    # (취소가 세 컬럼을 덮어쓰기 때문). Redis + 감사 기록(cancel_snapshot).
    from dashboard.services import cancel_snapshot
    cancel_snapshot.save(code, {
        'confirmed_date': str(project.get('공사 확정', '') or '').strip(),
        'payment_confirmed': cancel_snapshot.payment_confirmed(project.get('수금 확인')),
        'total_1': project.get('총액 1', ''),
    }, by=f'slack:{by_display_name}')

    _reason = (reason or '').strip()
    _spec = f'공사 취소 (사유: {_reason})' if _reason else '공사 취소'

    # 관리 사이트 _prepare_cancel_updates 와 동일 — 컬럼 레터는 get_field_to_letter()로 파생(시프트 자동 정정)
    # 취소 상태만 즉시 반영 — 총액 1(매출) 0 처리는 샛별 ✅ 후 apply_cancel_zero_total 에서.
    col = manager.get_field_to_letter()
    updates = [
        {'range': f"{sheet_name}!{col['수금 관련 특이사항']}{row_number}", 'values': [[_spec]]},
        {'range': f"{sheet_name}!{col['수금 확인']}{row_number}", 'values': [['FALSE']]},
        {'range': f"{sheet_name}!{col['공사 확정']}{row_number}", 'values': [['']]},
    ]

    # 2026-07-09 write-behind: 시트 write 를 큐로 위임
    _queue_batch_write(sheet_id, updates, tag=f'slack_cancel:{code}', code=code, sheet_name=sheet_name,
                       row_number=row_number)

    # 캐시 부분 갱신 (실패 시 전체 무효화 fallback)
    try:
        from dashboard.services.project_service import (
            update_project_in_cache,
            invalidate_project_cache,
        )
        cache_updated = update_project_in_cache(code, {
            '수금 관련 특이사항': _spec,
            '수금 확인': False,
            '공사 확정': '',
        })
        if not cache_updated:
            invalidate_project_cache(code)
    except Exception as exc:
        logger.warning(f'[SLACK/취소] 캐시 갱신 실패 ({code}): {exc}')

    # 감사 로그 (관리 사이트 _log_project_status_change 와 동일 스키마)
    _audit_log(
        user_email=f'slack:{by_display_name}',
        action='CANCEL_PROJECT',
        details=(f'프로젝트 공사 취소: {code} (수금확인=FALSE, 공사확정일 초기화)'
                 + (f' 사유: {_reason[:200]}' if _reason else '')),
        project_code=code,
        field_name='수금 관련 특이사항',
        old_value=project.get('수금 관련 특이사항', '-') or '-',
        new_value=_spec,
        ip_address='slack-bot',
    )

    # 행 배경색 → 진한 회색 (관리 사이트와 동일 UX)
    _queue_bg_color(sheet_id, sheet_name, row_number, 'dark_grey', tag=f'slack_cancel_bg:{code}', code=code)

    logger.info(f'[SLACK/취소] 완료(상태): {code} by slack:{by_display_name}')
    return {
        'ok': True,
        'project': project,  # 취소 전 스냅샷 (카드 UI 재렌더링용)
    }


def apply_cancel_zero_total(code: str, by_display_name: str) -> Dict[str, Any]:
    """공사 취소건의 매출(총액 1)을 0 처리 — 경영지원(황샛별) ✅ 후 호출 (2026-09-16).

    취소 상태(특이사항='공사 취소')일 때만 적용(재개됐으면 skip). 원본 총액은 취소
    스냅샷(project_cancel_snapshot)에 보존되어 재개 시 복원. 이미 0이면 no-op.
    """
    project = _load_project(code)
    if not project:
        return {'ok': False, 'reason': 'not_found'}
    if not _spec_cancelled(project.get('수금 관련 특이사항', '') or ''):
        return {'ok': False, 'reason': 'not_cancelled'}  # 재개됨 등 → 0 처리 안 함
    cur = project.get('총액 1', '')
    try:
        cur_int = int(float(str(cur).replace(',', '').replace('₩', '').strip() or 0))
    except (ValueError, TypeError):
        cur_int = 0
    if cur_int == 0:
        return {'ok': True, 'already_zero': True, 'project': project}

    manager, sheet_id, sheet_name = _get_sheet_context()
    row_number = _find_row_number(manager, sheet_id, sheet_name, code)
    if not row_number:
        return {'ok': False, 'reason': 'row_not_found'}

    # 스냅샷에 원본 총액 보강 (perform_cancel 이 저장했지만 방어적으로 없으면 채움)
    try:
        import json as _json
        from dashboard.services import cancel_snapshot
        sv = cancel_snapshot.load_raw(code) or ''
        snap_d = _json.loads(sv) if sv.strip().startswith('{') else {}
        if 'total_1' not in snap_d:
            snap_d['total_1'] = cur
            cancel_snapshot.save(code, snap_d, by=f'slack:{by_display_name}')
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] 스냅샷 보강 실패 ({code}): {exc}')

    col = manager.get_field_to_letter()
    _queue_batch_write(sheet_id, [
        {'range': f"{sheet_name}!{col['총액 1']}{row_number}", 'values': [[0]]},
    ], tag=f'cancel_zero_total:{code}', code=code, sheet_name=sheet_name, row_number=row_number)
    # 리컨사일러 기준값도 0 으로 — 안 하면 취소 2시간 마커가 지난 뒤 ✅ 를 누르면 '시트 직접수정'으로 잡혀 승인자
    #   전원에게 '경영지원을 거치지 않은 금액 변경' DM 이 갔다(실제론 경영지원 본인의 ✅, 2026-11-16 점검 A5)
    try:
        from dashboard.services.project_reconcile import sync_snapshot_fields
        sync_snapshot_fields(code, {'총액 1': 0})
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] 리컨사일러 기준값 맞춤 실패 ({code}): {exc}')
    try:
        from dashboard.services.project_service import (
            update_project_in_cache, invalidate_project_cache)
        if not update_project_in_cache(code, {'총액 1': 0}):
            invalidate_project_cache(code)
    except Exception as exc:
        logger.warning(f'[SLACK/취소매출0] 캐시 갱신 실패 ({code}): {exc}')
    _audit_log(
        user_email=f'slack:{by_display_name}', action='CANCEL_ZERO_TOTAL',
        details=f'공사 취소 매출 0원 반영: {code} (총액1 {cur_int:,}→0)',
        project_code=code, field_name='총액 1',
        old_value=str(cur), new_value='0', ip_address='slack-bot',
    )
    logger.info(f'[SLACK/취소매출0] 총액1=0 반영: {code} by {by_display_name}')
    return {'ok': True, 'project': project, 'before_total_1': cur_int}


def perform_uncancel(code: str, by_display_name: str, reason: str = '') -> Dict[str, Any]:
    """공사 취소 되돌리기 (관리 사이트 [공사 재개] 와 동일).

    반환 project = 재개 뒤 값(총액 1·공사 확정 복원 반영), before_total = 재개 전 총액 1.
    예전엔 {'ok': True} 만 돌려줘 슬랙 재개 알림이 '사업자명 : -' 처럼 비어 나갔다(2026-10-30 R4181-JSH).
    """
    project = _load_project(code)
    if not project:
        return {'ok': False, 'reason': 'not_found'}

    if not _spec_cancelled(project.get('수금 관련 특이사항', '') or ''):
        return {'ok': False, 'reason': 'already_active', 'project': project}

    manager, sheet_id, sheet_name = _get_sheet_context()
    row_number = _find_row_number(manager, sheet_id, sheet_name, code)
    if not row_number:
        return {'ok': False, 'reason': 'row_not_found'}

    # 취소 시 저장해둔 원본 공사 확정일 + 수금 확인 복원. 스냅샷 없으면 fallback
    # (관리 사이트에서 취소한 케이스거나 스냅샷 TTL 만료 or 옛 스냅샷 문자열 형태).
    import json as _json
    restore_date = datetime.now().strftime('%Y-%m-%d')
    restore_payment = None  # None 이면 수금 확인 컬럼 미터치 (기존 값 유지)
    restore_total_1 = None  # None 이면 총액 1 미터치 (옛 스냅샷 등)
    try:
        from dashboard.services import cancel_snapshot
        snap = cancel_snapshot.load_raw(code)
        if snap:
            snap_val = snap.strip()
            if snap_val.startswith('{'):
                # 새 JSON 형태
                try:
                    parsed = _json.loads(snap_val)
                    d = str(parsed.get('confirmed_date', '') or '').strip()
                    if d:
                        restore_date = d
                    if 'payment_confirmed' in parsed:
                        restore_payment = bool(parsed['payment_confirmed'])
                    if 'total_1' in parsed:
                        restore_total_1 = parsed['total_1']
                except Exception:
                    pass
            elif snap_val:
                # 구 문자열 형태 (공사 확정일만)
                restore_date = snap_val
    except Exception as exc:
        logger.warning(f'[SLACK/재개] 스냅샷 조회 실패 ({code}): {exc}')

    col = manager.get_field_to_letter()  # 컬럼 레터 파생 (시프트 자동 정정)
    updates = [
        {'range': f"{sheet_name}!{col['수금 관련 특이사항']}{row_number}", 'values': [['']]},
        {'range': f"{sheet_name}!{col['공사 확정']}{row_number}", 'values': [[restore_date]]},
    ]
    if restore_payment is not None:
        updates.append({
            'range': f"{sheet_name}!{col['수금 확인']}{row_number}",
            'values': [['TRUE' if restore_payment else 'FALSE']],
        })
    if restore_total_1 is not None:
        updates.append({
            'range': f"{sheet_name}!{col['총액 1']}{row_number}",
            'values': [[restore_total_1]],  # 취소 시 0으로 만든 매출 원복
        })
    _queue_batch_write(sheet_id, updates, tag=f'slack_uncancel:{code}', code=code, sheet_name=sheet_name,
                       row_number=row_number)

    # 스냅샷 정리 (복원 성공 시 삭제)
    from dashboard.services import cancel_snapshot
    cancel_snapshot.delete(code)

    try:
        from dashboard.services.project_service import (
            update_project_in_cache,
            invalidate_project_cache,
        )
        cache_payload = {
            '수금 관련 특이사항': '',
            '공사 확정': restore_date,
        }
        if restore_payment is not None:
            cache_payload['수금 확인'] = restore_payment
        if restore_total_1 is not None:
            cache_payload['총액 1'] = restore_total_1
        cache_updated = update_project_in_cache(code, cache_payload)
        if not cache_updated:
            invalidate_project_cache(code)
    except Exception as exc:
        logger.warning(f'[SLACK/재개] 캐시 갱신 실패 ({code}): {exc}')

    _audit_log(
        user_email=f'slack:{by_display_name}',
        action='RESUME_PROJECT',
        details=f'프로젝트 공사 재개: {code}' + (f' (사유: {reason.strip()})' if (reason or '').strip() else ''),
        project_code=code,
        field_name='수금 관련 특이사항',
        old_value='공사 취소',
        new_value='',
        ip_address='slack-bot',
    )

    # 행 배경색 → 흰색 복원
    _queue_bg_color(sheet_id, sheet_name, row_number, 'normal', tag=f'slack_uncancel_bg:{code}', code=code)

    logger.info(f'[SLACK/재개] 완료: {code} by slack:{by_display_name}')
    after = dict(project, **{'수금 관련 특이사항': '', '공사 확정': restore_date})
    if restore_payment is not None:
        after['수금 확인'] = restore_payment
    if restore_total_1 is not None:
        after['총액 1'] = restore_total_1
    # 캘린더 — 관리 사이트 재개와 같게: 취소 때 지운 자동 일정은 되살리고, 없으면 새로 만들거나 손 일정을 잇는다
    #   (11-30 점검 — 슬랙으로 되돌리면 일정이 영영 안 생겼음)
    try:
        from dashboard.services import auto_calendar
        if auto_calendar.enabled():
            back = [d['event_id'] for d in auto_calendar.deleted_on_cancel(code) if d.get('checked')]
            auto_calendar.resume_bg(dict(after, **{'프로젝트 코드': code}), back, f'slack:{by_display_name}')
    except Exception as exc:
        logger.error(f'[SLACK/재개] 캘린더 처리 시작 실패 ({code}): {type(exc).__name__}: {exc}', extra={'force_alert': True})
    return {'ok': True, 'project': after, 'before_total': project.get('총액 1')}


# ─────────────────────────────────────────────────────────────
# 내용 수정
# ─────────────────────────────────────────────────────────────
EDITABLE_FIELDS = [
    '거래처명',
    '공사 내용', '도급 구분', '시공자',
    '총액 1', '부가세',
    '공사 시작', '공사 종료',
]

# 시트 컬럼 매핑 (2026-07 시프트 반영). 관리 사이트 update_project 와 동일 매핑.
# 정확한 컬럼 letter는 get_column_mapping()에서 조회하므로 여기서 하드코드하지 않음.


def perform_edit(
    code: str,
    updates: Dict[str, Any],
    reason: str,
    by_display_name: str,
) -> Dict[str, Any]:
    """관리 사이트 PUT /api/projects/<code> 와 동일 효과.

    updates: 편집할 필드 dict (편집 가능 필드만). 예: {'총액 1': 15000000, '공사 종료': '2026-08-10'}.
    reason: 필수 수정 사유 (감사 로그와 스레드 답글에 포함).
    """
    if not reason or not reason.strip():
        return {'ok': False, 'reason': 'reason_required'}

    project = _load_project(code)
    if not project:
        return {'ok': False, 'reason': 'not_found'}
    # 취소된 공사는 슬랙 수정으로 고치지 않음 (PM 은 관리자만 허용). 2026-11-16 점검 A7
    from dashboard.services.project_state import spec_cancelled
    if spec_cancelled(project.get('수금 관련 특이사항')):
        return {'ok': False, 'reason': 'already_cancelled'}

    manager, sheet_id, sheet_name = _get_sheet_context()
    row_number = _find_row_number(manager, sheet_id, sheet_name, code)
    if not row_number:
        return {'ok': False, 'reason': 'row_not_found'}

    # 컬럼 매핑 조회 후 변경 field 만 batch update로 씀
    column_mapping = manager.get_column_mapping()  # {'A': '프로젝트 코드', ...}
    field_to_col = {name: letter for letter, name in column_mapping.items()}

    batch = []
    field_changes = []
    for field, new_value in updates.items():
        if field not in EDITABLE_FIELDS:
            continue
        col = field_to_col.get(field)
        if not col:
            logger.warning(f'[SLACK/편집] 컬럼 매핑 없음: {field}')
            continue
        old_value = project.get(field, '')
        # bool은 시트에 대문자 TRUE/FALSE로 (관리 사이트 관례)
        if isinstance(new_value, bool):
            sheet_value = 'TRUE' if new_value else 'FALSE'
        elif new_value is None:
            sheet_value = ''
        else:
            sheet_value = str(new_value)
        batch.append({
            'range': f'{sheet_name}!{col}{row_number}',
            'values': [[sheet_value]],
        })
        field_changes.append({
            'field_name': field,
            'old_value': old_value,
            'new_value': new_value,
        })

    if not batch:
        return {'ok': False, 'reason': 'no_changes'}

    _queue_batch_write(sheet_id, batch, tag=f'slack_edit:{code}', code=code, sheet_name=sheet_name,
                       row_number=row_number)

    # 캐시 부분 갱신
    try:
        from dashboard.services.project_service import (
            update_project_in_cache,
            invalidate_project_cache,
        )
        cache_updated = update_project_in_cache(code, {
            fc['field_name']: fc['new_value'] for fc in field_changes
        })
        if not cache_updated:
            invalidate_project_cache(code)
    except Exception as exc:
        logger.warning(f'[SLACK/편집] 캐시 갱신 실패 ({code}): {exc}')

    # 감사 로그 — 필드별 개별 기록 + 수정 사유 별도 로그.
    for fc in field_changes:
        _audit_log(
            user_email=f'slack:{by_display_name}',
            action='UPDATE_PROJECT',
            details=f'프로젝트 필드 수정: {code}.{fc["field_name"]} (사유: {reason.strip()[:200]})',
            project_code=code,
            field_name=fc['field_name'],
            old_value=str(fc['old_value']) if fc['old_value'] not in (None, '') else '-',
            new_value=str(fc['new_value']) if fc['new_value'] not in (None, '') else '-',
            ip_address='slack-bot',
        )

    # 스레드 답글 + 원본 카드 재렌더링 (기존 로직 재사용)
    try:
        from dashboard.services.project_slack_notifier import notify_project_field_changes
        # 편집 후 최신 데이터 스냅샷
        latest = dict(project)
        for fc in field_changes:
            latest[fc['field_name']] = fc['new_value']
        # 수정 사유를 field_changes 앞에 삽입해 답글에 표시
        annotated_changes = [
            {'field_name': '수정 사유', 'old_value': '', 'new_value': reason.strip()},
        ] + field_changes
        notify_project_field_changes(code, annotated_changes, latest_data=latest)
    except Exception as exc:
        logger.warning(f'[SLACK/편집] 알림 발송 실패 ({code}): {exc}')

    logger.info(
        f'[SLACK/편집] 완료: {code} by slack:{by_display_name} '
        f'({len(field_changes)}개 필드, 사유="{reason.strip()[:40]}")'
    )
    return {'ok': True, 'field_changes': field_changes}
