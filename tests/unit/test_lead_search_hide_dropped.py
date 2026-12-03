# -*- coding: utf-8 -*-
"""리드 찾기에서 '문의 드랍' 리드 빼기 (2026-12-03).

새 견적 창 '리드 찾기'·새 프로젝트 '리드 불러오기'가 함께 쓰는 /leads/api/search-for-project.
'에스엘'로 찾으면 주소(에스엘프라자)만 겹친 드랍 건이 섞여 나왔음 → 검색어가 있어도 드랍 건은
빼고, 리드 번호를 끝까지 쳤을 때만 보여 준다. 드랍이 아닌 건의 점수·순서는 그대로.
"""
from unittest.mock import patch

import pandas as pd
import pytest
from flask import Flask

from dashboard.blueprints import leads as leads_mod


def _lead(no, name, status, phone='010-1111-2222', addr='영등포구 양평로21길 10', owner='박정우',
          visit='2026-11-03'):
    return {'리드 No': no, '고객명': name, '상태': status, '고객 연락처': phone,
            '방문 주소': addr, '플랫폼': '메일', '방문 예정일': visit,
            '영업 담당자': owner, '문의 내용': '', '상담 내용': '', '폴더 ID': ''}


LEADS = [
    _lead('L-01883', '김드랍', '문의 드랍', phone='010-5555-7777', addr='에스엘프라자 3층'),
    _lead('L-01884', '박띄움', '문의드랍', phone='010-5555-8888', addr='에스엘프라자 5층'),   # 띄어쓰기 흔들림
    _lead('L-04010', '에스엘 상사', '견적 제출', addr='구로구 디지털로 1'),
    _lead('L-04020', '이유선', '유선 상담', addr='에스엘프라자 1층'),
    _lead('L-04030', '최빈칸', '', addr='에스엘프라자 2층'),                                 # 상태 빈칸
    _lead('L-04040', '정방문', '방문 완료', addr='강서구 공항대로 2'),
    _lead('L-04050', '한예약', '방문 예약', addr='마포구 월드컵로 3', visit='2099-01-01'),
]

PROJECTS = pd.DataFrame([{'프로젝트 코드': 'G1234-YM', 'Lead No': ''}])


@pytest.fixture
def client():
    app = Flask(__name__)
    app.secret_key = 'test'
    app.register_blueprint(leads_mod.leads_bp)
    with patch.object(leads_mod, 'get_lead_records', return_value=LEADS), \
         patch.object(leads_mod, 'get_user_role', return_value='Admin'), \
         patch.object(leads_mod, '_attach_folder_links', lambda items: None), \
         patch('dashboard.auth._validate_session', return_value=None), \
         patch('dashboard.services.project_service.load_data', return_value=PROJECTS):
        c = app.test_client()
        with c.session_transaction() as s:
            s['user'] = {'email': 'kiko@itg-aircon.com', 'name': '고광일'}
        yield c


def _search(c, q=''):
    r = c.get('/leads/api/search-for-project', query_string={'q': q, 'all': '1'})
    assert r.status_code == 200
    return r.get_json().get('data') or {}


def _nos(c, q=''):
    return [l['lead_no'] for l in _search(c, q).get('leads') or []]


def test_address_match_hides_dropped(client):
    """주소만 겹친 드랍 건(띄어쓰기 흔들림 포함)은 빠지고, 빈 상태·다른 상태 건은 남는다."""
    d = _search(client, '에스엘')
    assert [l['lead_no'] for l in d['leads']] == ['L-04010', 'L-04030', 'L-04020']
    assert d['hidden_dropped'] == 2


def test_name_and_phone_match_hide_dropped(client):
    assert _nos(client, '김드랍') == []
    assert _search(client, '김드랍')['hidden_dropped'] == 1
    assert _nos(client, '010-5555') == []


@pytest.mark.parametrize('q', ['L-01883', 'l-01883', '01883', '1883'])
def test_full_lead_no_shows_dropped(client, q):
    """리드 번호를 끝까지 치면 드랍 건도 나온다."""
    d = _search(client, q)
    assert [l['lead_no'] for l in d['leads']] == ['L-01883']
    assert d['leads'][0]['status'] == '문의 드랍'
    assert d['hidden_dropped'] == 0


def test_partial_lead_no_still_hides_dropped(client):
    """'188' 처럼 번호 일부만 치면 드랍 건 둘 다 빠진다 (드랍이 아닌 건은 일부 번호로도 그대로 나옴)."""
    assert _nos(client, '188') == []
    assert _search(client, '188')['hidden_dropped'] == 2
    assert _nos(client, '040') == ['L-04050', 'L-04010', 'L-04040', 'L-04030', 'L-04020']


def test_non_dropped_order_unchanged(client):
    """드랍이 아닌 건은 점수·순서 그대로 — 이름(90+5) > 주소(50, 최신 번호 먼저)."""
    assert _nos(client, '에스엘') == ['L-04010', 'L-04030', 'L-04020']


def test_default_list_unchanged(client):
    """빈 검색어 기본 목록은 그대로 (견적 제출·방문 완료·지난 방문 예약만, 드랍은 원래 없음)."""
    d = _search(client, '')
    assert [l['lead_no'] for l in d['leads']] == ['L-04040', 'L-04010']
    assert d['hidden_dropped'] == 0


def test_owner_filter_counts_only_visible_drops(client):
    """담당자 필터를 쓰면 남의 드랍 건은 셈에도 넣지 않는다. 번호를 끝까지 치면 담당 무관하게 나옴."""
    others = [dict(l, **{'영업 담당자': '남담당'}) if l['리드 No'] == 'L-01884' else l for l in LEADS]
    with patch.object(leads_mod, 'get_lead_records', return_value=others), \
         patch.object(leads_mod, 'get_user_role', return_value='User'), \
         patch('dashboard.services.project_service.get_project_config',
               return_value={'user_alias_map': {'kiko@itg-aircon.com': '박정우'}}):
        r = client.get('/leads/api/search-for-project', query_string={'q': '에스엘프라자'})
        d = r.get_json()['data']
        assert d['hidden_dropped'] == 1
        r = client.get('/leads/api/search-for-project', query_string={'q': 'L-01884'})
        assert [l['lead_no'] for l in r.get_json()['data']['leads']] == ['L-01884']
