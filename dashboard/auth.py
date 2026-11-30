"""
사용자 인증 시스템
SQLite 기반 사용자 관리 (파일 경쟁 상태 해결, 보안 강화)
Google OAuth 전용 인증 시스템
"""

import json
import os
from datetime import datetime, timedelta
from functools import wraps
from flask import session, request, redirect, url_for, jsonify
from .utils.user_database import get_user_database
from .utils.logging_config import get_logger

logger = get_logger(__name__)

class UserManager:
    def __init__(self, users_file='users.json'):
        # 통합된 데이터베이스 시스템 사용 (instance/users.db)
        self.db = get_user_database()
        self.legacy_users_file = os.path.join(os.path.dirname(__file__), users_file)
        self._migrate_if_needed()

    def _migrate_if_needed(self):
        """기존 JSON 파일이 있으면 SQLite로 마이그레이션"""
        if os.path.exists(self.legacy_users_file):
            success, message = self.db.migrate_from_json(self.legacy_users_file)
            if success:
                print(f"[MIGRATION] {message}")
                # 마이그레이션 성공 시 JSON 파일을 백업으로 이동
                backup_file = self.legacy_users_file + '.backup'
                if not os.path.exists(backup_file):
                    try:
                        os.rename(self.legacy_users_file, backup_file)
                        print(f"[MIGRATION] JSON 파일을 {backup_file}로 백업했습니다.")
                    except Exception as e:
                        print(f"[MIGRATION] 백업 실패: {e}")
            else:
                print(f"[MIGRATION ERROR] {message}")

    # Google OAuth 전용: 비밀번호 기반 인증 제거됨
    # authenticate_user() 메서드 삭제 - Google OAuth만 사용

    def authenticate_google_user(self, google_user_info):
        """구글 OAuth 사용자 인증 및 자동 등록 (SQLite 기반)"""
        return self.db.authenticate_google_user(google_user_info)

    def get_user_by_email(self, email):
        """이메일로 사용자 정보 가져오기 (SQLite 기반)"""
        return self.db.get_user_by_email(email)

    def get_all_users(self):
        """모든 사용자 정보 가져오기 (SQLite 기반)"""
        return self.db.get_all_users()

    # Google OAuth 전용: 비밀번호 기반 사용자 생성 제거됨
    # create_user() 메서드 삭제 - Google OAuth로 자동 등록만 사용

    def update_user_permission(self, email, permission_level):
        """사용자 권한 업데이트 (SQLite 기반)"""
        return self.db.update_user_permission(email, permission_level)

    def toggle_user_status(self, email, is_active):
        """사용자 활성화/비활성화 (SQLite 기반)"""
        return self.db.toggle_user_status(email, is_active)

    def delete_user(self, email):
        """사용자 삭제 (SQLite 기반)"""
        return self.db.delete_user(email)

# 전역 사용자 매니저 인스턴스
user_manager = UserManager()

SESSION_DAY_RESET_HOUR = 4   # 하루 로그인이 끝나는 시각(새벽 4시) — 밤늦게 일해도 자정에 끊기지 않게


def session_workday(t: datetime):
    """로그인 '하루' — 새벽 4시 전은 전날로 친다."""
    return (t - timedelta(hours=SESSION_DAY_RESET_HOUR)).date()


HOME_AFTER_LOGIN = '/home'      # 돌아갈 주소가 없을 때 — 예전 PM 시절의 /projects 대신 그룹웨어 홈(11-30 부장님)
_NO_RETURN = ('/auth/', '/api/', '/static/', '/slack/', '/gw/device/')


def safe_next(raw) -> str:
    """로그인 뒤 돌아갈 주소 — 우리 사이트 안의 화면 주소만(다른 사이트로 보내는 주소·로그인 화면 자체는 버림)."""
    s = (raw or '').strip()
    if not s.startswith('/') or s.startswith('//') or '\\' in s or any(c in s for c in '\r\n\t'):
        return ''
    path = s.split('?', 1)[0].split('#', 1)[0]
    if path in ('/', '/login', '/logout') or path.startswith(_NO_RETURN):
        return ''
    return s[:500]


def _to_login(message: str):
    """로그인 화면으로 — 화면(GET)을 열다 끊긴 거면 그 주소를 next 로 넘겨 로그인 뒤 그 화면으로 돌아오게(11-30 부장님
    '끊겼다 다시 들어가면 항상 프로젝트 화면')."""
    nxt = safe_next(request.full_path.rstrip('?')) if request.method == 'GET' else ''
    return redirect(url_for('auth.login_page', message=message, **({'next': nxt} if nxt else {})))


def _validate_session(require_admin=False):
    """세션 검증 공통 로직"""
    if 'user' not in session:
        if request.is_json:
            return jsonify({'error': '로그인이 필요합니다.', 'redirect': '/login'}), 401
        return _to_login('access_denied')
    
    # 세션 유효성 검사
    user = session['user']
    if not user.get('email') or not user.get('name'):
        session.clear()
        if request.is_json:
            return jsonify({'error': '세션이 만료되었습니다.', 'redirect': '/login'}), 401
        return _to_login('session_expired')
    
    # 로그인 시간 기반 세션 검증
    SESSION_TIMEOUT_HOURS = int(os.getenv('SESSION_TIMEOUT_HOURS', 4))  # 기본 4시간 (보안 권장)
    login_time_str = session.get('login_time')
    if login_time_str:
        try:
            login_time = datetime.fromisoformat(login_time_str)
            if datetime.now() - login_time > timedelta(hours=SESSION_TIMEOUT_HOURS):
                session.clear()
                if request.is_json:
                    return jsonify({'error': '세션이 만료되었습니다.', 'redirect': '/login'}), 401
                return _to_login('session_expired')
            # 하루 한 번 로그인(2026-11-29 부장님): 화면이 열려 있으면 30분마다 연장(ping)해 4시간에 안 걸리고,
            #   대신 새벽 4시가 지나면 그날 로그인은 끝난다. 현장 휴대폰 세션은 기기 열쇠로 다시 열려서 제외.
            if not user.get('gw_field'):
                login_at_str = session.get('login_at')
                if not login_at_str:
                    session['login_at'] = login_at_str = login_time_str   # 첫 요청 = 로그인 직후(로그인 때 세션을 비움)
                if session_workday(datetime.fromisoformat(login_at_str)) != session_workday(datetime.now()):
                    session.clear()
                    if request.is_json:
                        return jsonify({'error': '세션이 만료되었습니다.', 'redirect': '/login'}), 401
                    return _to_login('session_expired')
        except (ValueError, TypeError) as e:
            # 잘못된 날짜 형식으로 세션 무효화
            logger.warning(f"세션 시간 파싱 실패: {e}")
            session.clear()
            if request.is_json:
                return jsonify({'error': '세션이 만료되었습니다.', 'redirect': '/login'}), 401
            return _to_login('session_expired')

    # 현장·미화 직원 슬랙 링크 세션(2026-11-10): 사용자 표(users)에 계정이 없고 인사카드로 확인한다.
    # permission_level='field' 라 관리자·편집자 검사는 아래에서 그대로 막히고, 그룹웨어 문지기가 경로도 막는다.
    if user.get('gw_field'):
        try:
            from dashboard.services.gw_login import field_session_valid
            ok = field_session_valid(user)
        except Exception as e:
            logger.warning(f"현장 세션 확인 실패 → 종료: {e}")
            ok = False
        if not ok:
            session.clear()
            if request.is_json:
                return jsonify({'error': '세션이 만료되었습니다.', 'redirect': '/login'}), 401
            return _to_login('session_expired')
        if require_admin:
            if request.is_json:
                return jsonify({'error': '관리자 권한이 필요합니다.'}), 403
            return redirect('/hr/me')
        return None

    # 실시간 DB 확인: 사용자 상태 및 권한 검증
    try:
        db = get_user_database()
        current_user = db.get_user_by_email(user.get('email'))

        # 사용자가 DB에서 삭제됨
        if not current_user:
            session.clear()
            if request.is_json:
                return jsonify({'error': '사용자 계정을 찾을 수 없습니다.', 'redirect': '/login'}), 401
            return _to_login('user_deleted')

        # 사용자가 비활성화됨
        if not current_user.get('is_active', True):
            session.clear()
            if request.is_json:
                return jsonify({'error': '계정이 비활성화되었습니다.', 'redirect': '/login'}), 401
            return _to_login('account_disabled')

        # 사용자가 퇴사 처리됨
        if current_user.get('is_resigned', False):
            session.clear()
            if request.is_json:
                return jsonify({'error': '퇴사 처리된 계정입니다.', 'redirect': '/login'}), 401
            return _to_login('account_resigned')

        # 세션 무효화 타임스탬프 확인 (권한/상태 변경 시 모든 세션 강제 종료)
        session_invalidate_after = current_user.get('session_invalidate_after')
        if session_invalidate_after and login_time_str:
            try:
                # SQLite timestamp를 datetime으로 변환
                invalidate_time = datetime.fromisoformat(session_invalidate_after.replace(' ', 'T'))
                login_time = datetime.fromisoformat(login_time_str)

                # 로그인 시간이 무효화 시점보다 이전이면 세션 종료
                if login_time < invalidate_time:
                    session.clear()
                    if request.is_json:
                        return jsonify({'error': '권한이 변경되어 다시 로그인해야 합니다.', 'redirect': '/login'}), 401
                    return _to_login('session_invalidated')
            except Exception as e:
                import logging
                logging.warning(f"세션 무효화 타임스탬프 비교 실패: {e}")

        # 세션의 권한 정보를 DB와 동기화 (권한 변경 즉시 반영)
        db_permission = current_user.get('permission_level', 'viewer')
        if session['user'].get('permission_level') != db_permission:
            session['user']['permission_level'] = db_permission
            session.modified = True  # nested dict 변경 시 필수!

    except Exception as e:
        # DB 조회 실패 시 경고 로그만 남기고 계속 진행 (DB 장애 시 전체 서비스 중단 방지)
        import logging
        logging.warning(f"세션 검증 중 DB 조회 실패: {e}")

    # 관리자 권한 검사
    permission_level = session['user'].get('permission_level', '')
    if require_admin and permission_level not in ['admin', 'super_admin']:
        if request.is_json:
            return jsonify({'error': '관리자 권한이 필요합니다.'}), 403
        return redirect(url_for('projects.project_list'))
    
    return None

def rotate_session_id():
    """로그인 직후 세션 ID 를 새로 발급 (세션 고정 방지, 2026-11-13 보안 점검).

    session.clear() 만으로는 Flask-Session 이 같은 ID 를 계속 써서, 로그인 전 받아 둔 쿠키를
    심어 두면 로그인 후 그 쿠키가 직원 세션이 될 수 있었다. 값을 다 넣은 뒤 불러야 한다
    (빈 세션이면 regenerate 가 아무것도 안 함)."""
    try:
        from flask import current_app
        si = current_app.session_interface
        if hasattr(si, 'regenerate') and getattr(session, 'sid', None):
            si.regenerate(session)
    except Exception as e:
        logger.warning(f"세션 ID 재발급 실패(로그인은 계속): {e}")


def login_required(f):
    """로그인 필수 데코레이터"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        validation_result = _validate_session()
        if validation_result:
            return validation_result
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    """관리자 권한 필수 데코레이터"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        validation_result = _validate_session(require_admin=True)
        if validation_result:
            return validation_result
        return f(*args, **kwargs)
    return decorated_function

def editor_required(f):
    """편집자 이상 권한 필수 데코레이터 (editor, admin, super_admin)"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        # 먼저 기본 세션 검증 수행 (로그인, 만료, 활성화 상태 등)
        validation_result = _validate_session(require_admin=False)
        if validation_result:
            return validation_result

        # 세션 검증 통과 후 추가로 편집 권한 검사
        permission = session['user'].get('permission_level', 'viewer')
        if permission not in ['editor', 'admin', 'super_admin']:
            if request.is_json:
                return jsonify({'error': '편집 권한이 필요합니다.'}), 403
            return redirect(url_for('projects.project_list'))

        return f(*args, **kwargs)
    return decorated_function

def get_user_role():
    """사용자 역할 결정 (DB 기반)"""
    if 'user' not in session:
        return 'viewer'

    user = session['user']
    permission = user.get('permission_level', 'viewer')

    # DB 권한만 사용 (user_permissions.json 제거됨)
    # super_admin도 프론트엔드에서는 Admin으로 표시
    if permission in ['admin', 'super_admin']:
        return 'Admin'
    elif permission == 'editor':
        return 'Editor'
    else:
        return 'Viewer'