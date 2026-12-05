"""그룹웨어 새 틀(2026-11-10) — 시범 명단·전체 켜기·메뉴·화면 틀 고르기."""
import pytest
from flask import Flask, render_template_string, session

from dashboard.services import groupware as gw


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(gw, '_db', lambda: d)
    monkeypatch.setattr(gw, '_table_ready', False)
    gw._invalidate()
    yield d
    gw._invalidate()


def test_everyone_uses_new_layout():
    """정식 오픈이 끝나(11-29 부장님) 시범 명단·전체 켜기·「예전 화면」을 뺐다 — 로그인한 사람은 모두 새 화면."""
    assert gw.can_use('kiko@itg-aircon.com') and gw.can_use('someone@itg-aircon.com')
    assert not gw.can_use('')


def test_build_nav_active_and_admin_only():
    nav = gw.build_nav('/leads', 'editor')
    assert [a['label'] for a in nav['areas']] == ['홈', '일정', '공지', '결재', '영업', '휴가', '인사', '차량']   # 관리·재무는 관리자만(재무 11-25), 차량 = 실시간 위치(전 직원, 11-24), 공지(11-25), 일정(11-29)
    assert '재무' in [a['label'] for a in gw.build_nav('/leads', 'admin')['areas']]
    assert nav['areas'][4]['active'] and not nav['areas'][5]['active']
    labels = [i['label'] for i in nav['items']]
    assert labels == ['프로젝트', '고객 리드', '입찰 공고', '매출 통계', '공사 대조']            # 시공사례는 관리자만
    assert [i['label'] for i in nav['items'] if i['active']] == ['고객 리드']
    # 매입 확인은 공사 대조 탭으로만 들어감 — 그 화면에서도 공사 대조 메뉴가 켜짐(12-01 부장님)
    assert [i['label'] for i in gw.build_nav('/purchases', 'editor')['items'] if i['active']] == ['공사 대조']

    nav = gw.build_nav('/settlement/collected', 'super_admin')
    assert nav['areas'][5]['active'] and [i['label'] for i in nav['items']] == ['수금 정산', '입출금', '이카운트 업로드']
    assert [i['label'] for i in gw.build_nav('/finance/bank', 'super_admin')['items'] if i['active']] == ['입출금']
    assert [i['label'] for i in gw.build_nav('/finance/ecount', 'super_admin')['items'] if i['active']] == ['이카운트 업로드']
    assert not any(a['label'] == '재무' for a in gw.build_nav('/home', 'editor')['areas'])   # 재무는 관리자만
    ap = gw.build_nav('/approval', 'editor')   # 플렉스 보관함 메뉴는 없앰(12-04) — 결재함 하나
    assert ap['areas'][3]['active'] and [(i['label'], i['active']) for i in ap['items']] == [('결재함', True)]
    assert '시공 사례' in [i['label'] for i in gw.build_nav('/projects', 'admin')['items']]

    hr_nav = gw.build_nav('/hr/me', 'editor')
    assert [i['label'] for i in hr_nav['items']] == ['내 정보', '연말정산']     # 구성원·연말정산 현황은 HR 관리자만
    hr_nav = gw.build_nav('/hr/people', 'editor', is_hr_admin=True)
    assert [i['label'] for i in hr_nav['items'] if i['active']] == ['구성원']
    admin_nav = gw.build_nav('/gw/admin', 'admin')
    assert [a['label'] for a in admin_nav['areas'] if a['bottom']] == ['관리'] and admin_nav['areas'][-1]['active']

    # 펼친 왼쪽 줄용 하위 메뉴(children) — 권한대로 거르고, 지금 화면만 켜짐
    hr_area = next(a for a in gw.build_nav('/leave/team', 'editor', leave_all=True)['areas'] if a['key'] == 'leave')
    assert [(c['label'], c['active']) for c in hr_area['children']] == [('내 휴가', False), ('전사 휴가 관리', True)]
    # 일반 직원(전사 휴가 보기 권한 없음·기술영업 아님) — 휴가 메뉴는 '내 휴가'만. 쉬는 날은 관리자만(11-25 부장님)
    staff_area = next(a for a in gw.build_nav('/leave', 'editor')['areas'] if a['key'] == 'leave')
    assert [c['label'] for c in staff_area['children']] == ['내 휴가']
    sales_area = next(a for a in gw.build_nav('/leave', 'editor', sat_off=True)['areas'] if a['key'] == 'leave')
    assert [c['label'] for c in sales_area['children']] == ['내 휴가', '스케줄 근무']    # 기술영업은 스케줄 근무까지
    admin_area = next(a for a in gw.build_nav('/leave', 'admin')['areas'] if a['key'] == 'leave')
    assert '쉬는 날' in [c['label'] for c in admin_area['children']]
    sales = next(a for a in gw.build_nav('/home', 'editor')['areas'] if a['key'] == 'sales')
    assert [c['label'] for c in sales['children']] == ['프로젝트', '고객 리드', '입찰 공고', '매출 통계', '공사 대조'] and not sales['active']
    assert not any(c['active'] for c in sales['children'])

    nav = gw.build_nav('/admin/cache-monitor', 'admin')        # 메뉴에 없는 화면
    assert nav['items'] == [] and not any(a['active'] for a in nav['areas'])
    assert gw.build_nav('/projectsX', 'admin')['items'] == []   # 앞부분만 같은 주소는 아님


def _app():
    from dashboard.blueprints.groupware import groupware_bp
    app = Flask('t')
    app.secret_key = 't'
    app.register_blueprint(groupware_bp)
    return app


def test_context_processor_picks_layout():
    app = _app()
    tpl = "{{ gw_layout }}|{{ gw_can_switch|default(False) }}|{{ (gw_nav['items']|map(attribute='label')|join(',')) if gw_layout else '' }}"
    with app.test_request_context('/projects'):
        session['user'] = {'email': 'someone@itg-aircon.com', 'permission_level': 'admin'}
        assert render_template_string(tpl) == 'True|False|프로젝트,고객 리드,방문 배정,입찰 공고,시공 사례,매출 통계,공사 대조,견적서,견적 단가표'
    with app.test_request_context('/projects'):
        session['user'] = {'email': 'kiko@itg-aircon.com', 'permission_level': 'super_admin'}
        session['gw_off'] = True                         # 옛 세션에 남은 값은 무시
        assert render_template_string(tpl).startswith('True|False|')


def test_layout_switch_and_pilot_api_gone():
    app = _app()
    rules = {r.rule for r in app.url_map.iter_rules()}
    assert '/api/gw/layout' not in rules and '/api/gw/pilots' not in rules


def test_new_layout_renders_with_file_versioned_assets(db, tmp_path):
    """새 틀 화면이 실제로 그려지고, 그룹웨어 CSS·JS 주소에 파일 시각 버전이 붙는다(재시작 없이 반영, 11-10)."""
    import os
    import re
    from flask import session, render_template
    from dashboard.blueprints.groupware import groupware_bp
    from dashboard.utils import frontend_helpers as fh
    root = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard')
    app = Flask('t', template_folder=os.path.join(root, 'templates'), static_folder=os.path.join(root, 'static'))
    app.secret_key = 't'
    fh.init_frontend_helpers(app)
    app.register_blueprint(groupware_bp)
    with app.test_request_context('/hr/me'):
        session['user'] = {'email': 'kiko@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
        html = render_template('gw/hr_me.html', person_id=None, fields=[])
    assert 'class="gw-shell"' in html and 'gwRail' in html
    # 왼쪽 줄(당근식, 11-10): 하위 메뉴가 여럿인 인사는 펴진 묶음, 하나뿐인 홈은 바로 가는 링크
    assert 'gw-nav-group active open' in html and 'aria-controls="gwSub-hr"' in html
    assert re.search(r'gw-nav-subitem active" href="/hr/me" aria-current="page"', html)
    assert 'aria-controls="gwSub-home"' not in html and '<a class="gw-nav-area" href="/home"' in html
    # 빠른 찾기(11-10): 사무실 직원은 프로젝트·리드까지, 스크립트는 파일 시각 버전
    assert 'id="gwFindBtn"' in html and 'data-scope="all"' in html and '/static/js/gw-search.js?v=' in html
    assert re.search(r'<link rel="icon" type="image/x-icon" href="/static/favicon\.ico\?v=\d+">', html)   # 파비콘(11-10)
    css = re.search(r'/static/css/gw-pages\.css\?v=(\d+)', html)
    shell = re.search(r'/static/js/groupware-shell\.js\?v=(\d+)', html)
    assert css and shell and int(css.group(1)) == int(os.path.getmtime(os.path.join(root, 'static', 'css', 'gw-pages.css')))


def test_project_filters_chip_labels_only_in_new_layout():
    """프로젝트 필터(당근식 칩, 11-10): 새 화면은 첫 칸이 필터 이름, 예전 화면은 그대로 '전체'."""
    import os
    from jinja2 import Environment, FileSystemLoader
    root = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard', 'templates')
    env = Environment(loader=FileSystemLoader(root))
    tpl = env.get_template('components/project_filters.html')
    old, new = tpl.render(gw_layout=False), tpl.render(gw_layout=True)
    assert '>담당자</option>' not in old and old.count('<option value="">전체</option>') == 8
    assert '<option value="">전체</option>' not in new
    for label in ('내부 사업자', '담당자', '유입 구분', '거래처·사업자명', '상태', '세금계산서', '수금 상태', '데이터'):
        assert f'<option value="">{label}</option>' in new
    assert 'placeholder="검색..."' in old and 'placeholder="코드·현장·고객 검색"' in new


def test_favicon_links_and_templates_parse():
    """파비콘(11-10): 공통 틀·로그인 화면 템플릿이 문법 오류 없이 읽히고, 아이콘 주소가 gw_asset 으로 제대로 들어감.
    (넣을 때 {{ }} 가 { } 로 줄고 \' 가 섞여 운영 로그인 화면 주소가 깨졌던 것 재발 방지)"""
    import os
    import re
    from jinja2 import Environment, FileSystemLoader
    root = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard', 'templates')
    env = Environment(loader=FileSystemLoader(root))
    for name in ('modern_base.html', 'login.html'):
        src = open(os.path.join(root, name), encoding='utf-8').read()
        env.parse(src)                                   # 문법 오류면 여기서 실패
        links = re.findall(r'<link rel="(?:icon|apple-touch-icon)"[^>]*>', src)
        base = [l for l in links if 'page_icon(' not in l]         # 일정·프로젝트 화면 아이콘(page_icon, 11-29)은 따로
        assert len(base) == 4, name
        for l in base:
            assert re.search(r'''href="\{\{ gw_asset\('(favicon\.ico|images/(favicon-32|favicon-192|apple-touch-icon)\.png)'\) \}\}"''', l), l
        assert len(links) - len(base) == (3 if name == 'modern_base.html' else 0), name
    static = os.path.join(root, '..', 'static')
    for f in ('favicon.ico', 'images/favicon-32.png', 'images/favicon-192.png', 'images/apple-touch-icon.png'):
        assert os.path.getsize(os.path.join(static, f)) > 500, f        # 0바이트 파비콘이었던 것


# ── 11-29 조용한 실패 점검 — 메뉴 판단·틀 고르기 실패는 로그 ERROR ────────
class _Log:
    def __init__(self):
        self.calls = []

    def __getattr__(self, level):
        return lambda msg, *a, **k: self.calls.append((level, str(msg)))


def _boom(*a, **k):
    raise RuntimeError('db locked')


def test_menu_decision_failure_logs_error(monkeypatch):
    import dashboard.blueprints.groupware as gbp
    from dashboard.blueprints import gw_satoff
    from dashboard.services import uplus_api
    from dashboard.services import visit_plan
    log = _Log()
    monkeypatch.setattr(gbp, 'logger', log)
    monkeypatch.setattr(gw_satoff, 'can_view_email', _boom)
    monkeypatch.setattr(visit_plan, 'can_view', _boom)
    assert gbp._sat_off_menu('a@itg-aircon.com') is False
    assert gbp._planner_menu('a@itg-aircon.com', 'viewer') is False
    assert [lv for lv, _ in log.calls] == ['error', 'error']
    glog = _Log()
    monkeypatch.setattr(gw, 'logger', glog)
    monkeypatch.setattr(uplus_api, 'enabled', _boom)
    assert gw._uplus_on() is False and glog.calls[0][0] == 'error'


def test_layout_pick_failure_logs_error(monkeypatch):
    import dashboard.blueprints.groupware as gbp
    log = _Log()
    monkeypatch.setattr(gbp, 'logger', log)
    monkeypatch.setattr(gw, 'build_nav', _boom)
    app = _app()
    with app.test_request_context('/projects'):
        session['user'] = {'email': 'someone@itg-aircon.com', 'permission_level': 'admin'}
        assert render_template_string('{{ gw_layout }}') == 'False'
    assert log.calls and log.calls[-1][0] == 'error' and '틀 고르기 실패' in log.calls[-1][1]


def test_schedule_area_has_three_kinds():
    """일정 = 공사·방문·입찰(11-30 부장님) — 가장 길게 맞는 메뉴 하나만 켜짐. 방문 일정은 영업 > 방문 배정과 같은 사람에게만(12-05)."""
    from dashboard.services.groupware import build_nav
    area = [a for a in build_nav('/schedule', 'editor')['areas'] if a['key'] == 'schedule'][0]
    assert [c['label'] for c in area['children']] == ['공사 일정', '입찰 일정']     # 방문 배정을 못 보는 사람(시공·미화 등)
    for path, on in (('/schedule', '공사 일정'), ('/schedule/visits', '방문 일정'), ('/schedule/bids', '입찰 일정')):
        area = [a for a in build_nav(path, 'editor', planner=True)['areas'] if a['key'] == 'schedule'][0]
        assert [c['label'] for c in area['children']] == ['공사 일정', '방문 일정', '입찰 일정']
        assert [c['label'] for c in area['children'] if c['active']] == [on]
