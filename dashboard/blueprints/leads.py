"""
고객 리드 관리 블루프린트
리드 생성, 조회, 수정, 상태 변경 API 제공
"""

import logging
import re
from flask import Blueprint, render_template, redirect, url_for, request, session, jsonify

from ..auth import login_required, get_user_role, editor_required
from ..services.lead_service import (
    get_lead_records,
    get_lead_by_no,
    create_lead,
    update_lead,
    update_lead_status,
    invalidate_leads_cache,
    search_leads_by_customer
)
from ..utils.logging_config import get_logger
from ..api.responses import APIResponse, APIErrorCode

logger = get_logger(__name__)

# 블루프린트 생성
leads_bp = Blueprint('leads', __name__, url_prefix='/leads')


@leads_bp.route('/')
@login_required
def index():
    """
    리드 관리 메인 페이지
    """
    try:
        user_email = session.get('user', {}).get('email', 'Unknown')
        user_role = get_user_role()
        # '내 리드만 보기' 신원 — 프로젝트 페이지 '내 프로젝트만 보기'와 같은 출처(세션 실명)
        user_display_name = str(session.get('user', {}).get('name', '') or '').strip()

        return render_template(
            'leads.html',
            user_email=user_email,
            user_role=user_role,
            user_display_name=user_display_name,
        )

    except Exception as exc:
        logger.error(f"[LEADS] 페이지 로드 실패: {exc}", exc_info=True)
        return redirect('/projects')


def _attach_lead_progress(leads):
    """리드 레코드에 파생 필드 부착 (원본 캐시 dict 는 건드리지 않고 복사본 반환).

    - _project_code: 공사현황 'Lead No'(AO열)로 연결된 프로젝트 코드 (여러 건이면 콤마)
    - _folder_id:    방문 사진 폴더 ID — 시트 P열 우선, 없으면 Redis visit_folder:{lead}
    """
    out = [dict(r) for r in leads]

    lead_to_codes = {}
    try:
        from ..services.project_service import load_data as _load_project_df
        pdf = _load_project_df()
        if pdf is not None and 'Lead No' in pdf.columns and '프로젝트 코드' in pdf.columns:
            for ln, code in zip(pdf['Lead No'].astype(str).str.strip(),
                                pdf['프로젝트 코드'].astype(str).str.strip()):
                if ln.startswith('L-') and code and code != 'nan':
                    lead_to_codes.setdefault(ln, []).append(code)
    except Exception as exc:
        logger.warning(f"[LEADS] 연결 프로젝트 조회 실패: {exc}")

    missing_folder = []
    for r in out:
        ln = str(r.get('리드 No') or '').strip()
        r['_project_code'] = ', '.join(lead_to_codes.get(ln, []))
        fid = str(r.get('폴더 ID') or '').strip()
        r['_folder_id'] = '' if fid in ('', '-') else fid
        if not r['_folder_id'] and ln:
            missing_folder.append(r)

    if missing_folder:
        try:
            from ..utils.redis_client import get_redis_client
            rc = get_redis_client().redis
            keys = [f"visit_folder:{str(r.get('리드 No')).strip()}" for r in missing_folder]
            for r, v in zip(missing_folder, rc.mget(keys)):
                if v:
                    r['_folder_id'] = v.decode('utf-8') if isinstance(v, bytes) else str(v)
        except Exception as exc:
            logger.warning(f"[LEADS] 방문 폴더 Redis 조회 실패: {exc}")

    return out


@leads_bp.route('/api/list', methods=['GET'])
@login_required
def api_list_leads():
    """리드 목록 조회 API.

    기본적으로 플랫폼='기타' (ETC-xxxxxx 리드번호) 는 제외. 사후관리/A/S/
    수금 등 리드가 아닌 사이드 항목이라 매니저 UX 오염 방지.
    ?include_etc=true 로 명시 요청 시 포함.

    Returns:
        {"success": true, "leads": [...], "count": 123}
    """
    try:
        force_refresh = request.args.get('force_refresh', 'false').lower() == 'true'
        include_etc = request.args.get('include_etc', 'false').lower() == 'true'

        if force_refresh:
            invalidate_leads_cache()

        leads = get_lead_records()

        # 시나리오 D (2026-07-15): 기타 방문 (ETC-xxxxxx) 필터
        if not include_etc:
            leads = [
                r for r in leads
                if str(r.get('플랫폼', '') or '').strip() != '기타'
            ]

        # 리드 페이지 '진행' 표시용 파생 필드 (_ 접두 = 시트 컬럼 아님)
        leads = _attach_lead_progress(leads)

        return APIResponse.success(
            data={'leads': leads, 'count': len(leads)}
        )

    except Exception as exc:
        logger.error(f"[API] 리드 목록 조회 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 목록 조회 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


@leads_bp.route('/api/create', methods=['POST'])
@editor_required
def api_create_lead():
    """
    새 리드 생성 API (온라인 문의 현황 15열 구조)

    Request Body:
        {
            "상담 시간": "2026.05.26 10:30",  # 비우면 현재 시각 자동
            "플랫폼": "홈페이지",              # 홈페이지/전화 등
            "상태": "유선 상담",               # 미지정 시 '유선 상담'
            "방문 예정일": "2026-06-01",
            "고객 연락처": "010-1234-5678",
            "이메일": "...",
            "고객명": "홍길동",
            "방문 주소": "서울시 강남구...",
            "상담 내용": "...",
            "키워드": "...",
            "온라인 상담자": "...",
            "영업 담당자": "조성헌",
            "마지막 연락일": "",
            "피드백": ""
        }

    옛 키 별칭(거래처→플랫폼, 담당자→영업 담당자, 연락처→고객 연락처, 비고→피드백)도 허용.

    Returns:
        {
            "success": true,
            "lead_no": "L-00042",
            "message": "리드 L-00042가 생성되었습니다"
        }
    """
    try:
        data = request.get_json()

        if not data:
            return APIResponse.error(
                message='요청 데이터가 없습니다',
                error_code=APIErrorCode.BAD_REQUEST,
                status_code=400
            )

        # 리드 생성
        result = create_lead(data)

        if not result['success']:
            return APIResponse.error(
                message=result['message'],
                error_code=APIErrorCode.VALIDATION_FAILED,
                status_code=400
            )

        return APIResponse.created(
            data={'lead_no': result['lead_no']},
            message=result['message']
        )

    except Exception as exc:
        logger.error(f"[API] 리드 생성 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 생성 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


def _normalize_pm_lead_updates(data):
    """PM 리드 수정값을 슬랙 등록 경로와 같은 규격으로 정규화.

    - 방문 예정일: 단일 ISO 날짜는 ' prefix (USER_ENTERED 가 날짜 시리얼로 바꾸는 것 방지,
      slack_helpers._format_date_for_sheet 와 동일). 범위("~")·'-' 는 그대로.
    - 고객 연락처: normalize_phone (하이픈 없는 010… 입력 시 앞 0 탈락 방지).
    - 방문 주소: normalize_input_address (방문 모달/PM 공용, verified 일 때만 정정).

    Returns: (시트에 쓸 dict, 화면 반영용 saved dict, 주소 정규화 note|None)
    """
    out = dict(data)
    saved = {}
    addr_note = None

    vd = out.get('방문 예정일')
    if isinstance(vd, str):
        vd = vd.strip().lstrip("'")
        saved['방문 예정일'] = vd
        if vd and vd != '-':
            from .slack_helpers import _format_date_for_sheet
            vd = _format_date_for_sheet(vd)
        out['방문 예정일'] = vd

    ph = out.get('고객 연락처')
    if isinstance(ph, str) and ph.strip() and ph.strip() != '-':
        from ..services.lead_helpers import normalize_phone
        ph = normalize_phone(ph) or ph.strip()
        out['고객 연락처'] = ph
        saved['고객 연락처'] = ph

    addr = out.get('방문 주소')
    if isinstance(addr, str) and addr.strip() and addr.strip() != '-':
        try:
            from ..services.address_resolver import normalize_input_address
            r = normalize_input_address(addr)
            out['방문 주소'] = r.get('address') or addr.strip()
            addr_note = {
                'kind': r.get('kind') or 'failed',
                'changed': bool(r.get('changed')),
                'region_changed': bool(r.get('region_changed')),
                'original': addr.strip(),
            }
        except Exception as exc:
            logger.warning(f"[LEADS] PM 주소 정규화 실패 (원문 저장): {exc}")
            out['방문 주소'] = addr.strip()
        # 읽기 경로(load_leads_data)가 영문을 대문자화하므로 화면도 동일하게
        saved['방문 주소'] = out['방문 주소'].upper()

    return out, saved, addr_note


def _after_pm_visit_change(lead_no: str, new_status, date_changed: bool) -> None:
    """PM 에서 '방문 예약'으로 바꾸거나 방문일을 고쳤을 때 — 슬랙 재예약과 같게 캔버스1에 다시 올림 (2026-10-28 5차).

    완료 표시(Redis)가 남거나 상담 내용(K)의 마지막 회차가 '방문 완료'면 캔버스1 에서 계속 빠졌음. 완료 표시를 지우고,
    다시 예약이면 K 에 '방문 예약' 회차 줄을 붙인 뒤 캔버스를 다시 만든다."""
    if new_status != '방문 예약' and not date_changed:
        return
    try:
        from dashboard.blueprints.slack_bot import _clear_visit_completion
        _clear_visit_completion(lead_no)
    except Exception as exc:
        logger.warning(f'[LEADS] {lead_no} 완료 표시 해제 실패: {exc}')
    if new_status == '방문 예약':
        try:
            from datetime import datetime as _dt
            from flask import session
            from dashboard.services.lead_helpers import consult_visit_done
            from dashboard.services.lead_service import get_lead_by_no
            lead = get_lead_by_no(lead_no) or {}
            cur = str(lead.get('상담 내용', '') or '').strip()
            if consult_visit_done(cur):
                ini = ((session.get('user') or {}).get('email', '') or 'PM').split('@')[0].upper()
                mark = f"[{_dt.now().strftime('%m.%d %H:%M')} {ini} · 방문 예약]"
                update_lead(lead_no, {'상담 내용': f'{cur} ─── {mark}' if cur and cur != '-' else mark})
        except Exception as exc:
            logger.warning(f'[LEADS] {lead_no} 재예약 회차 기록 실패: {exc}')
    try:
        from dashboard.services.visit_canvas_sync import rebuild_canvas_async
        rebuild_canvas_async()
    except Exception as exc:
        logger.debug(f'[LEADS] 캔버스 재생성 실패: {exc}')


@leads_bp.route('/api/update/<lead_no>', methods=['PUT'])
@editor_required
def api_update_lead(lead_no):
    """
    리드 정보 업데이트 API

    Args:
        lead_no: 리드 번호 (예: L0042)

    Request Body:
        {
            "방문 주소": "서울시 서초구...",
            "상담 내용": "추가 상담 내용",
            "비고": "재연락 필요"
        }

    Returns:
        {
            "success": true,
            "message": "리드 L0042가 업데이트되었습니다"
        }
    """
    try:
        data = request.get_json()

        if not data:
            return APIResponse.error(
                message='업데이트할 데이터가 없습니다',
                error_code=APIErrorCode.BAD_REQUEST,
                status_code=400
            )

        # PM 입력값을 슬랙 등록 경로와 같은 규격으로 정규화 (날짜 escape·전화·주소)
        data, saved, addr_note = _normalize_pm_lead_updates(data)

        # 리드 업데이트
        result = update_lead(lead_no, data)

        if not result['success']:
            return APIResponse.error(
                message=result['message'],
                error_code=APIErrorCode.NOT_FOUND,
                status_code=404
            )
        _after_pm_visit_change(lead_no, data.get('상태'), '방문 예정일' in data)

        return APIResponse.updated(
            data={'saved': saved, 'addr_note': addr_note},
            message=result['message']
        )

    except Exception as exc:
        logger.error(f"[API] 리드 업데이트 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 업데이트 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


@leads_bp.route('/api/status/<lead_no>', methods=['PATCH'])
@editor_required
def api_update_lead_status(lead_no):
    """
    리드 상태 변경 API (빠른 업데이트)

    Args:
        lead_no: 리드 번호

    Request Body:
        {
            "status": "견적 제출"
        }

    Returns:
        {
            "success": true,
            "message": "상태가 업데이트되었습니다"
        }
    """
    try:
        data = request.get_json()

        if not data or 'status' not in data:
            return APIResponse.error(
                message='상태 값이 필요합니다',
                error_code=APIErrorCode.MISSING_PARAMETER,
                status_code=400
            )

        new_status = data['status']

        # 유효한 상태 값 검증 (온라인 문의 현황 시트 기준)
        valid_statuses = [
            '상담 대기', '유선 상담', '부재중',
            '방문 예약', '방문 대기', '방문 완료', '방문 취소',
            '견적 제출', '문의 드랍',
            '공사 확정', '공사 취소', '공사 드랍',
        ]
        if new_status not in valid_statuses:
            return APIResponse.error(
                message=f'유효하지 않은 상태값입니다: {new_status}',
                error_code=APIErrorCode.INVALID_PARAMETER,
                status_code=400
            )

        # 상태 업데이트
        result = update_lead_status(lead_no, new_status)

        if not result['success']:
            return APIResponse.error(
                message=result['message'],
                error_code=APIErrorCode.NOT_FOUND,
                status_code=404
            )
        _after_pm_visit_change(lead_no, new_status, False)

        return APIResponse.updated(
            message=result['message']
        )

    except Exception as exc:
        logger.error(f"[API] 리드 상태 업데이트 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='상태 업데이트 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


@leads_bp.route('/api/search', methods=['GET'])
@login_required
def api_search_leads():
    """
    고객명/연락처로 리드 검색 API (프로젝트 등록 시 자동완성용)

    Query Params:
        - customer_name: 고객명 (필수)
        - phone: 연락처 (선택)

    Returns:
        {
            "success": true,
            "leads": [...],
            "count": 3
        }
    """
    try:
        customer_name = request.args.get('customer_name', '').strip()

        if not customer_name:
            return APIResponse.error(
                message='고객명이 필요합니다',
                error_code=APIErrorCode.MISSING_PARAMETER,
                status_code=400
            )

        phone = request.args.get('phone', '').strip()

        # 리드 검색
        results = search_leads_by_customer(customer_name, phone if phone else None)

        return APIResponse.success(
            data={
                'leads': results,
                'count': len(results)
            }
        )

    except Exception as exc:
        logger.error(f"[API] 리드 검색 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 검색 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


@leads_bp.route('/api/search-for-project', methods=['GET'])
@login_required
def api_search_leads_for_project():
    """새 프로젝트 등록 모달의 '리드 불러오기' 자동완성용.

    필터:
      - 기본: 로그인 사용자의 담당 리드만 (영업 담당자 = user_alias_map[email])
        · 리드 No 정확 매칭(score 100)은 담당자 무관 항상 노출 (트러스트: 정확한 ID 안다는 뜻)
        · Admin 은 자동으로 담당자 필터 우회 (전체 관리·테스트)
        · ?all=1 으로도 담당자 필터 우회
      - 빈 검색어: 상태 = '방문 예약' / '견적 제출' 최근 리드만 (현재 파이프라인)
        · 이미 공사가 붙은 리드는 빼서 기본 목록을 미등록 건만 남김
      - 검색어 있음: 상태 무관 전체 리드에서 매칭 (몇 달 전 문의 재개 케이스 지원)
        · 단 '문의 드랍' 리드는 뺀다 — 리드 번호를 끝까지 쳤을 때만 보여 줌 (2026-12-03 부장님).
          드랍 고객이 다시 연락하면 슬랙 [✏️ 재상담]으로 상태부터 바뀌므로 드랍 상태로 견적·공사를
          만들 일이 거의 없는데, 주소만 겹친 드랍 건이 결과에 섞였음. 뺀 건수는 hidden_dropped 로 알려 줌.
        · 이미 공사가 붙은 리드도 보여 주되 점수를 깎아 뒤로 밀고 linked_codes 를 담음
          (2026-11-16: 입찰이 2건으로 쪼개진 롯데홈쇼핑 L-04421 처럼 리드 하나에 공사가
           여럿 붙는 정상 경우가 있는데, 전부 빼 버려서 번호를 그대로 쳐도 안 나왔음.
           중복 등록 방지는 프론트 확인 창으로 옮김 — leadProjectLoader.applyLead)

    Query Params:
      - q: 검색어 (lead_no / 이름 / 연락처 / 주소, 빈값이면 최근 30건)
      - limit: 최대 반환 개수 (기본 30, 최대 50)
      - all: '1' 이면 담당자 필터 우회 (전체 팀 리드 검색)

    Returns:
      {
        "success": true,
        "leads": [
          {
            "lead_no": "L-03095", "name": "홍길동", "phone": "010-...",
            "email": "...", "address": "...", "platform": "홈페이지",
            "inquiry": "..." (인입 원본), "consultation": "..." (매니저 상담),
            "linked_codes": ["R4295-JW"]  # 이 리드에 이미 붙은 공사 (없으면 키 없음)
          },
          ...
        ]
      }
    """
    import re as _re
    from datetime import date as _date

    def _visit_date_passed(v):
        """방문 예정일이 오늘 이전(=이미 방문했을 시점)인지. YYYY-MM-DD/./ 포맷 지원, 그 외/빈값=False."""
        s = str(v or '').strip()
        m = _re.match(r'^(\d{4})[-./](\d{1,2})[-./](\d{1,2})', s)
        if not m:
            return False
        try:
            return _date(int(m.group(1)), int(m.group(2)), int(m.group(3))) <= _date.today()
        except Exception:
            return False

    try:
        q = (request.args.get('q') or '').strip().lower()
        q_digits = _re.sub(r'\D', '', q)
        show_all = (request.args.get('all') or '').strip() == '1'
        try:
            limit = int(request.args.get('limit', 30))
        except Exception:
            limit = 30
        limit = max(1, min(limit, 50))

        # Admin 사용자는 담당자 필터 우회 (테스트·전체 관리 편의)
        if get_user_role() == 'Admin':
            show_all = True

        # 로그인 사용자의 영업 담당자 alias 조회 (user_alias_map)
        user_alias = ''
        if not show_all:
            try:
                from ..services.project_service import get_project_config
                cfg = get_project_config() or {}
                alias_map = cfg.get('user_alias_map') or {}
                user_email = (session.get('user') or {}).get('email', '')
                user_alias = str(alias_map.get(user_email, '') or '').strip()
                # user_alias_map 미등록 매니저는 세션 실명으로 폴백.
                # '내 프로젝트만 보기'(user_display_name = session['user']['name'])와
                # 동일한 신원 출처로 통일 — alias_map(4명만 등록) 구멍 방어.
                if not user_alias:
                    user_alias = str((session.get('user') or {}).get('name', '') or '').strip()
            except Exception as exc:
                logger.warning(f"[API] user_alias 조회 실패: {exc}")

        linked_map = _lead_no_project_codes()

        # 리드 목록 필터 + 매칭
        all_leads = get_lead_records() or []
        # 빈 query 기본 노출은 현재 파이프라인만 (스크롤 폭탄 방지)
        # 세척·A/S 등 다른 상태는 검색어로 조회 (고객명/리드 No/연락처)
        PIPELINE_STATUSES = {'방문 예약', '견적 제출'}
        # 리드 번호를 끝까지 친 검색어인지 — 'L-01883'·'01883'·'1883' 모두 L-01883 의 번호(1883)로 읽음.
        # ('04' 처럼 번호 일부만 친 것은 아님: 드랍 건 예외는 번호를 아는 경우로만 좁힘)
        _q_lead_m = _re.fullmatch(r'(?:l-?)?0*(\d+)', q.replace(' ', ''))
        q_lead_num = int(_q_lead_m.group(1)) if _q_lead_m else None
        hidden_dropped = 0
        matched = []
        for lead in all_leads:
            lead_no = str(lead.get('리드 No') or '').strip()
            if not lead_no.startswith('L-'):
                continue
            status = str(lead.get('상태') or '').strip()

            # 이미 공사가 붙은 리드 — 공사 코드로 확인(AO열), 코드가 안 적혔으면 상태로 확인.
            # 빈 검색어 기본 목록에서는 빼고(미등록 건만 보여 줌), 검색어로 찾을 때는
            # 점수를 깎아 뒤에 보여 준다 (리드 하나에 공사 여러 건 = 입찰 분리 등 정상 경우).
            linked_codes = linked_map.get(lead_no) or []
            already_linked = bool(linked_codes) or status == '공사 확정'
            if already_linked and not q:
                continue

            # 빈 query 기본 목록 (2026-09-03 재정의): 실제 방문한 현장만.
            #   - 견적 제출: 전부 포함 (파이프라인 진행 건)
            #   - 방문 완료: 전부 포함 (방문완료 버튼→상태 자동기록, 날짜 무관 확정 신호)
            #   - 방문 예약: 방문 예정일이 오늘 이전(=이미 방문했을 건)만. (방문완료 상태
            #     기록 전 과거분·미기록 건 폴백. 미래 예정일·예정일 없는 방문 예약은 제외.)
            #   - 그 외 상태(유선 상담·상담 대기·방문 대기 등)는 검색어로만 조회.
            if not q:
                if status == '견적 제출':
                    pass
                elif status == '방문 완료':
                    pass
                elif status == '방문 예약' and _visit_date_passed(lead.get('방문 예정일')):
                    pass
                else:
                    continue

            name = str(lead.get('고객명') or '').strip()
            phone = str(lead.get('고객 연락처') or '').strip()
            phone_digits = _re.sub(r'\D', '', phone)
            address = str(lead.get('방문 주소') or '').strip()

            # 점수 매칭 — query 있으면 상태 무관 전체 검색 (몇 달 전 리드 재개 지원)
            # 현재 파이프라인 상태(방문 예약/견적 제출)에 소폭 가점을 줘서 상단 노출
            score = 0
            pipeline_bonus = 5 if status in PIPELINE_STATUSES else 0
            is_exact_lead_no = False
            if not q:
                score = 1
            elif q.upper() in lead_no.upper():
                score = 100 + pipeline_bonus
                is_exact_lead_no = True
            elif q in name.lower():
                score = 90 + pipeline_bonus
            elif q_digits and q_digits in phone_digits:
                score = 80 + pipeline_bonus
            elif q in address.lower():
                score = 50 + pipeline_bonus

            if score <= 0:
                continue

            # 이미 공사가 붙은 리드는 미등록 건 뒤로 (점수는 1 아래로 내리지 않음 — 위 가드와 구분)
            if already_linked:
                score = max(1, score - 40)

            # 담당자 필터 — 리드 No 정확 매칭이면 담당자 무관 노출 (트러스트: 사용자가 ID 안다는 뜻)
            # 플랫폼별 owner 컬럼 (2026-07 규칙):
            #   거래처/기타/소개: 온라인 상담자(카드 생성자) 기준
            #   온라인(그 외): 영업 담당자(List 배정 = 실제 방문자) 기준
            # 사수·신입 동반 방문 케이스: "권태훈,강정권" 형태 다중 이름 지원.
            if user_alias and not is_exact_lead_no:
                lead_platform_val = str(lead.get('플랫폼') or '').strip()
                if lead_platform_val in ('거래처', '기타', '소개'):
                    owner_raw = str(lead.get('온라인 상담자') or '').strip()
                else:
                    owner_raw = str(lead.get('영업 담당자') or '').strip()
                owners = {p.strip() for p in re.split(r'[,/·&.\s]+', owner_raw) if p.strip()}
                if user_alias not in owners:
                    continue

            try:
                sort_key = int(lead_no.split('-')[1])
            except Exception:
                sort_key = 0

            # '문의 드랍' 리드는 검색 결과에서 뺀다 — 리드 번호를 끝까지 쳤을 때만 예외 (2026-12-03).
            # 표기 흔들림('문의드랍')도 같은 상태로 본다. 빈 상태·다른 상태는 그대로 둔다.
            # (담당자 필터 뒤에서 세서, 뺀 건수는 원래 이 사람에게 보였을 건만 셈)
            if q and _re.sub(r'\s+', '', status) == '문의드랍':
                if not (sort_key > 0 and q_lead_num == sort_key):
                    hidden_dropped += 1
                    continue
            matched.append({
                'score': score,
                'sort_key': sort_key,
                'linked_codes': linked_codes,
                'lead_no': lead_no,
                'name': name,
                'phone': phone,
                'email': str(lead.get('이메일') or '').strip(),
                'address': address,
                'platform': str(lead.get('플랫폼') or '').strip(),
                'status': status,
                'inquiry': str(lead.get('문의 내용') or lead.get('상담 내용') or '').strip(),
                'consultation': str(lead.get('상담 내용') or lead.get('피드백') or '').strip(),
                'folder_id_sheet': str(lead.get('폴더 ID') or '').strip(),  # 시트 P열 값
            })

        # 정렬 — 점수 내림, 최신 lead_no 우선
        matched.sort(key=lambda x: (-x['score'], -x['sort_key']))
        result = [
            {k: v for k, v in m.items()
             if k not in ('score', 'sort_key') and not (k == 'linked_codes' and not v)}
            for m in matched[:limit]
        ]

        _attach_folder_links(result)
        return APIResponse.success(data={'leads': result, 'count': len(result),
                                         'hidden_dropped': hidden_dropped})

    except Exception as exc:
        logger.error(f"[API] 프로젝트용 리드 검색 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 검색 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )


def _registered_lead_nos() -> set:
    """이미 프로젝트에 등록된 lead_no (수동 입력 대조에서 제외).

    2026-09-20 성능: get_project_records()(전체 dict 변환+날짜처리 ~277ms)는
      무겁고 실제 필요한 건 'Lead No' 컬럼뿐 → 프로젝트 DataFrame에서 벡터 추출(~72ms).
    """
    return set(_lead_no_project_codes().keys())


def _lead_no_project_codes() -> dict:
    """lead_no → 그 리드에 붙은 공사 코드 목록 (방문 현장 불러오기 배지용, 2026-11-16).

    리드 하나에 공사가 여러 건 붙을 수 있다(입찰이 2건으로 쪼개진 경우 등). 코드를 함께
    돌려줘서 검색 결과에 '이미 연결됨 · R4295-JW' 로 보여 주고, 고를 때 한 번 확인하게 한다.
    코드 컬럼 이름은 시트에 따라 '프로젝트 코드'·'코드' 둘 다 있어 양쪽을 본다.
    """
    out: dict = {}
    try:
        from ..services.project_service import load_data as _load_project_df
        _pdf = _load_project_df()
        if _pdf is None or 'Lead No' not in _pdf.columns:
            return out
        code_col = next((c for c in ('프로젝트 코드', '코드') if c in _pdf.columns), None)
        _ln = _pdf['Lead No'].astype(str).str.strip()
        _codes = _pdf[code_col].astype(str).str.strip() if code_col else None
        for idx, lead_no in _ln.items():
            if not lead_no.startswith('L-'):
                continue
            code = str(_codes.get(idx) or '').strip() if _codes is not None else ''
            bucket = out.setdefault(lead_no, [])
            if code and code.lower() not in ('nan', 'none') and code not in bucket:
                bucket.append(code)
    except Exception as exc:
        logger.warning(f"[API] 프로젝트 lead_no 조회 실패: {exc}")
    return out


def _attach_folder_links(items: list) -> None:
    """방문 사진 폴더 ID — 시트 P열(folder_id_sheet) 우선, 없으면 Redis fallback.
    (사진 업로드된 리드만 값 채워짐)"""
    try:
        from ..utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        rc = None
    for item in items:
        folder_id = item.pop('folder_id_sheet', '') or ''
        if not folder_id and rc is not None:
            try:
                cached = rc.get(f"visit_folder:{item['lead_no']}")
                if cached:
                    folder_id = cached.decode('utf-8') if isinstance(cached, bytes) else cached
            except Exception:
                pass
        if folder_id:
            item['folder_id'] = folder_id
            item['folder_link'] = f"https://drive.google.com/drive/folders/{folder_id}"


@leads_bp.route('/api/match-for-project', methods=['GET'])
@login_required
def api_match_leads_for_project():
    """새 프로젝트 수동 입력 중 연락처·주소와 맞는 최근 방문 리드 (2026-11-06).

    Query: phone, address, inflow(입력한 유입 구분 — 거래처면 연락처로는 안 맞춤)
    응답 leads 항목은 search-for-project 와 같은 모양 + match('연락처'·'주소'·'연락처·주소') + visit_date.
    담당자 무관 — 다른 매니저가 방문한 리드도 알려 줌 (놓치는 건 방지가 목적).
    """
    from ..services.lead_project_match import match_visited_leads
    try:
        matched = match_visited_leads(
            get_lead_records() or [], _registered_lead_nos(),
            phone=request.args.get('phone', ''), address=request.args.get('address', ''),
            inflow=request.args.get('inflow', ''))
        result = [{
            'lead_no': str(l.get('리드 No') or '').strip(),
            'name': str(l.get('고객명') or '').strip(),
            'phone': str(l.get('고객 연락처') or '').strip(),
            'email': str(l.get('이메일') or '').strip(),
            'address': str(l.get('방문 주소') or '').strip(),
            'platform': str(l.get('플랫폼') or '').strip(),
            'status': str(l.get('상태') or '').strip(),
            'manager': str(l.get('영업 담당자') or '').strip(),
            'match': l['_match'],
            'visit_date': l['_visit_date'],
            'folder_id_sheet': str(l.get('폴더 ID') or '').strip(),
        } for l in matched]
        _attach_folder_links(result)
        return APIResponse.success(data={'leads': result, 'count': len(result)})
    except Exception as exc:
        logger.error(f"[API] 수동 입력 리드 대조 실패: {exc}", exc_info=True)
        return APIResponse.error(message='리드 대조 중 오류가 발생했습니다',
                                 error_code=APIErrorCode.INTERNAL_ERROR, status_code=500)


@login_required
def api_match_leads_dismiss():
    """대조 알림에서 [다른 현장입니다] — 누가 어느 리드를 아니라고 했는지 감사 로그에 남김."""
    data = request.get_json(silent=True) or {}
    lead_nos = [str(x).strip() for x in (data.get('lead_nos') or []) if str(x).strip()][:10]
    if not lead_nos:
        return APIResponse.error(message='리드 번호가 없습니다',
                                 error_code=APIErrorCode.MISSING_PARAMETER, status_code=400)
    user_email = (session.get('user') or {}).get('email', 'unknown')
    detail = (f"새 프로젝트 수동 입력 중 대조된 리드 {', '.join(lead_nos)}를 '다른 현장'으로 표시 "
              f"(입력 연락처 {str(data.get('phone') or '')[:20]} · 주소 {str(data.get('address') or '')[:80]})")
    logger.info(f"[LEAD_MATCH] {user_email}: {detail}")
    try:
        from ..utils.user_database import get_audit_repository
        get_audit_repository().log_action(user_email=user_email, action='LEAD_MATCH_DISMISS',
                                          details=detail, field_name='Lead No',
                                          old_value=', '.join(lead_nos))
    except Exception as exc:
        logger.warning(f"[LEAD_MATCH] 감사 로그 실패: {exc}")
    return APIResponse.success(data={'ok': True})


@leads_bp.route('/api/<lead_no>/slack-links', methods=['GET'])
@login_required
def api_lead_slack_links(lead_no):
    """리드 아코디언 '슬랙 바로가기' — 온라인 문의 카드·방문 카드 permalink (아코디언 열 때 lazy 조회).

    카드 위치는 Redis 'channel|ts': lead_card_msg:{lead}(온라인 문의, TTL 없음) /
    visit_notice_msg:{lead}(방문 카드, 180일). permalink 는 불변이라 30일 캐시.
    카카오톡·채널톡 리드는 lead_card_msg 를 저장하지 않아 문의 카드 링크가 없을 수 있음.
    """
    import os
    lead_no = (lead_no or '').strip()
    out = {'inquiry': '', 'visit': ''}
    try:
        from ..utils.redis_client import get_redis_client
        rc = get_redis_client().redis
    except Exception:
        return APIResponse.success(data=out)

    def _s(v):
        return v.decode('utf-8') if isinstance(v, bytes) else (v or '')

    sources = (
        ('inquiry', f'lead_card_msg:{lead_no}', ('SLACK_BOT_TOKEN', 'SLACK_VISIT_BOT_TOKEN')),
        ('visit', f'visit_notice_msg:{lead_no}', ('SLACK_VISIT_BOT_TOKEN', 'SLACK_BOT_TOKEN')),
    )
    for kind, key, token_envs in sources:
        try:
            loc = _s(rc.get(key))
            if '|' not in loc:
                continue
            ch, ts = loc.split('|', 1)
            cache_key = f'lead_permalink:{ch}:{ts}'
            cached = _s(rc.get(cache_key))
            if cached:
                out[kind] = cached
                continue
            from slack_sdk import WebClient
            for env in token_envs:
                tok = os.getenv(env, '').strip()
                if not tok:
                    continue
                try:
                    link = WebClient(token=tok).chat_getPermalink(channel=ch, message_ts=ts).get('permalink', '')
                except Exception:
                    link = ''
                if link:
                    out[kind] = link
                    rc.set(cache_key, link, ex=60 * 60 * 24 * 30)
                    break
        except Exception as exc:
            logger.warning(f"[LEADS] 슬랙 링크 조회 실패 ({lead_no}/{kind}): {exc}")

    return APIResponse.success(data=out)


@leads_bp.route('/api/<lead_no>', methods=['GET'])
@login_required
def api_get_lead(lead_no):
    """
    단일 리드 조회 API

    Args:
        lead_no: 리드 번호

    Returns:
        {
            "success": true,
            "lead": {...}
        }
    """
    try:
        lead = get_lead_by_no(lead_no)

        if not lead:
            return APIResponse.not_found(
                resource=f'리드 {lead_no}'
            )

        return APIResponse.success(
            data={'lead': lead}
        )

    except Exception as exc:
        logger.error(f"[API] 리드 조회 실패: {exc}", exc_info=True)
        return APIResponse.error(
            message='리드 조회 중 오류가 발생했습니다',
            error_code=APIErrorCode.INTERNAL_ERROR,
            status_code=500
        )

# 상태를 바꾸는 리드 API 를 /api/leads/... 에도 연결 (2026-10-28 4차). 보안 미들웨어는 /api/ 로 시작하는
#   주소만 세션 확인으로 통과시키고 나머지는 CSRF 토큰을 요구해, /leads/api/create·update·status 를 화면에서
#   부르면 403 이 났다(지금은 부르는 곳이 없음). 리드 편집(리드 재설계 ②)을 붙일 땐 아래 주소를 쓸 것.
leads_api_bp = Blueprint('leads_api', __name__, url_prefix='/api/leads')
leads_api_bp.add_url_rule('/create', view_func=api_create_lead, methods=['POST'])
leads_api_bp.add_url_rule('/update/<lead_no>', view_func=api_update_lead, methods=['PUT'])
leads_api_bp.add_url_rule('/status/<lead_no>', view_func=api_update_lead_status, methods=['PATCH'])
leads_api_bp.add_url_rule('/match-for-project/dismiss', view_func=api_match_leads_dismiss, methods=['POST'])
