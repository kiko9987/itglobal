"""
메인 블루프린트
루트 라우트와 기본 페이지들
"""

from flask import Blueprint, redirect, url_for, render_template, session, jsonify, send_from_directory, current_app
import os

main_bp = Blueprint('main', __name__)


@main_bp.route('/favicon.ico')
def favicon():
    """루트 /favicon.ico 요청을 static/favicon.ico로 서빙 (2026-07-08 부하 테스트에서 404 60건 발견).
    브라우저가 자동으로 /favicon.ico 요청하지만 라우트 없으면 404 로그 스팸 유발."""
    static_dir = os.path.join(current_app.root_path, 'static')
    return send_from_directory(static_dir, 'favicon.ico', mimetype='image/vnd.microsoft.icon')


@main_bp.route('/')
def dashboard():
    """메인 페이지 - 로그인 상태에 따라 리다이렉트"""
    # 로그인 상태 확인
    if 'user' in session:
        return redirect('/home')          # 예전 PM 시절엔 프로젝트 목록, 그룹웨어는 홈(11-30 부장님)
    else:
        return redirect(url_for('auth.login_page'))


@main_bp.route('/health')
def health():
    """
    간단한 Liveness Probe
    프로세스가 살아있는지만 확인 (빠른 응답)
    """
    return jsonify({'status': 'ok'}), 200


@main_bp.route('/test-vite')
def test_vite():
    """Vite 개발 서버 테스트 페이지"""
    from ..utils.frontend_helpers import asset_manager

    # Vite 개발 서버 상태 확인
    try:
        from ..app import is_vite_dev_server_running, get_vite_dev_port
        is_dev_mode = is_vite_dev_server_running()
        vite_port = get_vite_dev_port()
    except ImportError:
        is_dev_mode = False
        vite_port = 5173

    js_url = asset_manager.get_js_bundle('project-list')
    css_url = asset_manager.get_css_bundle('main')

    return f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Vite 테스트</title>
        <meta charset="utf-8">
        {f'<link rel="stylesheet" href="{css_url}">' if css_url else ''}
    </head>
    <body>
        <h1>Vite 개발 서버 상태 테스트</h1>
        <ul>
            <li>개발 모드: {'Yes' if is_dev_mode else 'No'}</li>
            <li>Vite 포트: {vite_port}</li>
            <li>CSS URL: {css_url or 'None'}</li>
            <li>JS URL: {js_url or 'None'}</li>
        </ul>
        {f'<script type="module" src="{js_url}"></script>' if js_url else ''}
    </body>
    </html>
    """



