"""
Authentication Blueprint
사용자 인증 관련 라우트들을 관리하는 블루프린트
"""

import os
import uuid
from datetime import datetime
from flask import Blueprint, render_template, redirect, url_for, session, request, jsonify
from dashboard.utils.logging_config import get_logger
from dashboard.utils.error_helpers import generate_error_id

# 인증 시스템 import
from dashboard.auth import user_manager, login_required, admin_required, get_user_role
from dashboard.google_oauth import get_google_oauth, is_oauth_configured, OAuthCodeExpired
from dashboard.utils.google_calendar import (
    create_flow as create_calendar_flow,
    save_credentials as save_calendar_credentials,
    CalendarConfigurationError,
)

logger = get_logger(__name__)

# 블루프린트 생성
auth_bp = Blueprint('auth', __name__)

@auth_bp.route('/login')
def login_page():
    """로그인 페이지 (Google OAuth 전용)"""
    from dashboard.auth import safe_next, HOME_AFTER_LOGIN
    nxt = safe_next(request.args.get('next'))
    if 'user' in session:
        return redirect(nxt or HOME_AFTER_LOGIN)
    if nxt:
        session['login_next'] = nxt      # 로그인을 마치면 이 화면으로(11-30 부장님)

    # OAuth가 설정되지 않은 경우 오류 표시
    oauth_enabled = is_oauth_configured()
    if not oauth_enabled:
        logger.error("Google OAuth가 설정되지 않았습니다.")

    return render_template('login.html', oauth_enabled=oauth_enabled, login_next=nxt)


def _callback_uri() -> str:
    """구글 로그인 복귀 주소 — 들어온 주소(pm·gw)에 맞는 것(2026-11-19 gw.itg-aircon.com 추가).

    GOOGLE_OAUTH_REDIRECT_URIS(구글 콘솔에 등록한 목록) 중 지금 요청 host 와 같은 것을 쓴다. 로그인 시작과 복귀가
    같은 주소여야 세션(oauth_state)이 이어진다 — gw 에서 시작했는데 pm 으로 돌아가면 상태 불일치로 실패.
    목록에 없으면 예전처럼 GOOGLE_OAUTH_DEFAULT_REDIRECT_URI, 그것도 없으면 url_for."""
    host = (request.host or '').lower()
    for u in os.getenv('GOOGLE_OAUTH_REDIRECT_URIS', '').split(','):
        u = u.strip()
        if u and u.split('://', 1)[-1].split('/', 1)[0].lower() == host:
            return u
    return os.getenv('GOOGLE_OAUTH_DEFAULT_REDIRECT_URI', '').strip() or url_for('auth.google_callback', _external=True)


@auth_bp.route('/auth/google')
def google_login():
    """구글 OAuth 로그인 시작"""
    try:
        if not is_oauth_configured():
            return redirect(url_for('auth.login_page', message='oauth_not_configured'))

        # 화면이 기억해 둔 원래 주소(로그인 화면 스크립트가 붙여 줌, 11-30)
        from dashboard.auth import safe_next
        nxt = safe_next(request.args.get('next'))
        if nxt:
            session['login_next'] = nxt

        # 2026-07-08 진단: 실제 전송되는 redirect_uri를 로그로 확인 + .env override
        # 2026-11-19: pm·gw 두 주소 — 들어온 주소에 맞는 복귀 주소(_callback_uri)
        _url_for = url_for('auth.google_callback', _external=True)
        _effective = _callback_uri()
        logger.info(f"[OAuth] google_login: url_for={_url_for!r} effective={_effective!r}")

        authorization_url, state = get_google_oauth().get_authorization_url(
            redirect_uri=_effective
        )

        if not authorization_url:
            return redirect(url_for('auth.login_page', message='oauth_error'))

        session['oauth_state'] = state
        return redirect(authorization_url)

    except Exception as e:
        error_id = generate_error_id()
        logger.error(f"[{error_id}] Google OAuth 시작 오류: {str(e)}", exc_info=True)
        return redirect(url_for('auth.login_page', message='oauth_error'))

@auth_bp.route('/auth/callback')
def google_callback():
    """구글 OAuth 콜백"""
    try:
        if not is_oauth_configured():
            return redirect(url_for('auth.login_page', message='oauth_not_configured'))

        # 상태 검증
        state = request.args.get('state')
        # 둘 다 없을 때(None == None) 통과하던 빈틈 — 로그인 시작 없이 온 콜백은 거부 (2026-10-29 점검)
        if not state or state != session.get('oauth_state'):
            logger.warning("OAuth state 불일치")
            return redirect(url_for('auth.login_page', message='oauth_error'))

        # 에러 체크
        error = request.args.get('error')
        if error:
            logger.warning(f"OAuth 에러: {error}")
            return redirect(url_for('auth.login_page', message='oauth_cancelled'))

        # 인증 코드 가져오기
        code = request.args.get('code')
        if not code:
            return redirect(url_for('auth.login_page', message='oauth_error'))

        # 사용자 정보 가져오기 (credentials도 함께)
        # 2026-07-08: callback 시점에도 .env override 사용 (ProxyFix가 https 인식 못 하는 케이스 대비)
        _url_for = url_for('auth.google_callback', _external=True)
        _effective = _callback_uri()
        logger.info(f"[OAuth] callback: url_for={_url_for!r} effective={_effective!r}")

        try:
            user_info, credentials = get_google_oauth().get_user_info(
                code, state,
                redirect_uri=_effective
            )
        except OAuthCodeExpired:
            # 코드가 이미 쓰였거나 만료됨 → 로그인 화면으로만 보낸다(안내 문구 없음).
            # 로그인 화면은 이미 로그인돼 있으면 목록으로 넘긴다.
            # 세션은 건드리지 않는다: 브라우저가 같은 콜백을 0.3초 사이 두 번 보내면
            # (11-12 21:18 yg) 한쪽은 성공·한쪽은 이 오류인데, 여기서 세션을 바꾸면
            # 이 응답의 쿠키가 방금 로그인된 쿠키를 덮어 로그아웃될 수 있다.
            return redirect(url_for('auth.login_page'))

        if not user_info:
            return redirect(url_for('auth.login_page', message='domain_not_allowed'))

        # 사용자 인증 및 자동 등록
        user = user_manager.authenticate_google_user(user_info)
        if not user:
            return redirect(url_for('auth.login_page', message='login_failed'))

        # 돌아갈 화면은 세션을 비우기 전에 꺼내 둔다(11-30)
        from dashboard.auth import safe_next, HOME_AFTER_LOGIN
        back_to = safe_next(session.get('login_next')) or HOME_AFTER_LOGIN

        # 세션 생성 - 최소 정보만 저장 (보안). 로그인 전 세션 값은 비우고 새로 시작(세션 고정 방지, 2026-10-29)
        session.clear()
        session['user'] = {
            'email': user['email'],
            'name': user['name'],
            'permission_level': user.get('permission_level', 'viewer'),
            'is_active': user.get('is_active', True),
            'auth_method': user.get('auth_method', 'google'),
            'picture': user.get('picture', '')
            # password_hash는 저장하지 않음
        }
        session['login_time'] = datetime.now().isoformat()
        session['session_id'] = str(uuid.uuid4())  # CSRF 토큰 생성을 위한 세션 ID
        session.permanent = True
        from dashboard.auth import rotate_session_id
        rotate_session_id()   # 세션 ID 새로 발급 (2026-11-13)

        # 세션 타임아웃 설정 (프론트엔드와 동기화)
        session_timeout_hours = int(os.getenv('SESSION_TIMEOUT_HOURS', 4))
        session['session_timeout_minutes'] = session_timeout_hours * 60

        # OAuth state 정리
        session.pop('oauth_state', None)

        # 로그인할 때 캘린더 토큰을 저장하지 않는다 (2026-11-13 보안 점검).
        #   예전엔 누가 로그인하든 그 직원 토큰이 회사 공용 캘린더 토큰을 덮어써, 캘린더를 못 보는 계정이면
        #   동기화가 일정을 '삭제됨'으로 읽고 공사 시작·종료일을 지울 수 있었다.
        #   캘린더 연결은 관리자가 /auth/google/calendar 로 따로 한다.

        logger.info(f"Google OAuth 로그인 성공: {user['email']} → {back_to}")
        return redirect(back_to)

    except Exception as e:
        error_id = generate_error_id()
        logger.error(f"[{error_id}] Google OAuth 콜백 오류: {str(e)}", exc_info=True)
        return redirect(url_for('auth.login_page', message='oauth_error'))

@auth_bp.route('/logout')
def logout():
    """로그아웃 처리"""
    try:   # 이 세션이 연 실시간 연결도 바로 끊기(2026-11-15 5차 점검 #5 — 다른 탭 연장으로 살아남던 것)
        from dashboard.utils import socket_session_guard as _sg
        _sg.revoke_session(session.get('session_id'))
    except Exception as _e:
        logger.debug(f"실시간 연결 끊기 실패(무시): {_e}")
    session.clear()
    return redirect(url_for('auth.login_page', message='logout_success'))


@auth_bp.route('/api/auth/ping', methods=['POST'])
@login_required
def refresh_session():
    """세션 연장 전용 API - 사용자 활동 시 login_time 갱신"""
    try:
        session['login_time'] = datetime.now().isoformat()
        session.modified = True
        logger.debug(f"세션 연장: {session.get('user', {}).get('email', 'unknown')}")
        try:   # 이 세션이 연 실시간 연결도 같이 연장(11-15 — 4시간 지나면 세션이 살아 있어도 끊기던 것).
            #   같은 메일의 다른 세션 연결은 건드리지 않는다(5차 점검 #5 — 로그아웃한 탭 연결이 살아남음)
            from dashboard.utils import socket_session_guard as _sg
            _sg.touch((session.get('user') or {}).get('email'), session['login_time'],
                      session.get('session_id'))
        except Exception as _e:
            logger.debug(f"실시간 연결 연장 실패(무시): {_e}")

        # 세션 타임아웃 정보를 프론트엔드에 전달
        session_timeout_minutes = session.get('session_timeout_minutes')
        if not session_timeout_minutes:
            # 세션에 없으면 환경변수에서 계산
            session_timeout_hours = int(os.getenv('SESSION_TIMEOUT_HOURS', 4))
            session_timeout_minutes = session_timeout_hours * 60
            session['session_timeout_minutes'] = session_timeout_minutes
            session.modified = True

        return jsonify({
            'success': True,
            'message': '세션이 연장되었습니다',
            'session_timeout_minutes': session_timeout_minutes
        })
    except Exception as e:
        error_id = generate_error_id()
        logger.error(f"[{error_id}] 세션 연장 실패: {str(e)}", exc_info=True)
        return jsonify({
            'success': False,
            'error': '세션을 연장할 수 없습니다',
            'error_id': error_id
        }), 500


@auth_bp.route('/auth/google/calendar')
@admin_required   # 회사 공용 캘린더 토큰을 바꾸는 연결 — 관리자만 (2026-11-13)
def google_calendar_auth():
    """Google Calendar OAuth 시작"""
    try:
        flow = create_calendar_flow(
            redirect_uri=url_for('auth.google_calendar_callback', _external=True)
        )
    except CalendarConfigurationError as exc:
        logger.error(f"[Calendar OAuth] 설정 오류: {exc}")
        return redirect(url_for('projects.project_list', message='calendar_config_error'))

    authorization_url, state = flow.authorization_url(
        access_type='offline',
        include_granted_scopes='true',
        prompt='consent'
    )
    # state 값을 세션에 저장 (CSRF 방지)
    session['calendar_oauth_state'] = state
    session.modified = True  # 세션 변경 강제 저장
    return redirect(authorization_url)


@auth_bp.route('/auth/google/calendar/callback')
@admin_required   # 회사 공용 캘린더 토큰을 바꾸는 연결 — 관리자만 (2026-11-13)
def google_calendar_callback():
    """Google Calendar OAuth 콜백"""
    error = request.args.get('error')
    if error:
        logger.warning(f"[Calendar OAuth] 사용자가 접근을 거부했습니다: {error}")
        return redirect(url_for('projects.project_list', message='calendar_oauth_cancelled'))

    state = request.args.get('state')
    stored_state = session.get('calendar_oauth_state')

    # state 검증 (CSRF 방지)
    if not state or state != stored_state:
        logger.warning(f"[Calendar OAuth] state 불일치 - 받은 값: {state}, 저장된 값: {stored_state}")
        return redirect(url_for('projects.project_list', message='calendar_oauth_state_error'))

    # 사용된 state는 제거
    session.pop('calendar_oauth_state', None)

    code = request.args.get('code')
    if not code:
        logger.warning("[Calendar OAuth] code 파라미터 없음")
        return redirect(url_for('projects.project_list', message='calendar_oauth_error'))

    try:
        flow = create_calendar_flow(
            redirect_uri=url_for('auth.google_calendar_callback', _external=True),
            state=state,
        )
        flow.fetch_token(authorization_response=request.url)
        save_calendar_credentials(flow.credentials)
        session.modified = True

        user_email = session.get('user', {}).get('email', 'unknown')
        logger.info(f"[Calendar OAuth] 캘린더 연동 완료: {user_email}")
        return redirect(url_for('projects.project_list', message='calendar_linked'))

    except CalendarConfigurationError as exc:
        logger.error(f"[Calendar OAuth] 설정 오류: {exc}")
        return redirect(url_for('projects.project_list', message='calendar_config_error'))
    except Exception as exc:
        logger.error(f"[Calendar OAuth] 토큰 발급 실패: {exc}")
        return redirect(url_for('projects.project_list', message='calendar_oauth_error'))
