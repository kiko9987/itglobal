# -*- coding: utf-8 -*-
"""홈페이지 폼 유입경로(UTM) 숨은 필드 파싱·영속화 회귀 테스트 (2026-10-02).

배경: 당근 '앱/웹사이트 전환' 캠페인(소재 A/B/C) 리드를 시트에서 구분하려고 아임웹 폼에
숨은 단답 필드 '유입경로'를 추가하고 바디 JS 가 URL utm 값을 "source/campaign/content"
로 채움. 파서는 ①필드 없는 옛 메일 하위호환 ②값이 문의 내용에 섞이지 않음
③빈 값(라벨만 남음) 안전 ④[세척] 마커와 공존 ⑤카드에선 마커 떼고 제목 괄호에 '당근 A' 표기.
"""
import sys
sys.path.insert(0, '.')

import pytest

from dashboard.services import homepage_mail_sync as h
from dashboard.services.lead_helpers import (
    normalize_inflow, split_inflow_marker, format_inflow_short, format_inflow_detail,
)
from dashboard.services.lead_sync import build_inquiry_blocks, _is_clean_lead


HEAD = (
    '상업용 냉난방기 · 시스템에어컨 전문 | (주)아이티글로벌\r\n'
    '새 입력폼 응답이 접수되었습니다.\r\n등록자 비회원\r\n등록위치 온라인 문의\r\n'
    '등록시각 2026-10-02 10:30\r\n응답\r\n\r\n개인정보 수집동의\r\n동의\r\n'
    '이름 or 상호\r\n클로드테스트\r\n연락처\r\n01000000000\r\n'
    '이메일 [견적 수신용]\r\n시공 장소\r\n상가 / 상업시설 / 의료시설\r\n'
    '필요한 기기 종류를 선택해 주세요. [복수 선택 가능]\r\n스탠드\r\n'
    '무료 방문 견적 받으실 주소를 입력해 주세요.\r\n(03971)\r\n'
    '서울 마포구 월드컵로 114 (성산동)\r\n1층\r\n'
    '문의 내용 [장문 가능]\r\n테스트 문의입니다.\r\n둘째 줄.\r\n'
)
TAIL = '\r\n입력폼 관리하기 <https://itg-aircon.com/admin/contents/form>\r\n© 끝\r\n'


def _mail(*hidden: str) -> str:
    return HEAD + ''.join(hidden) + TAIL


@pytest.fixture(autouse=True)
def _no_kakao(monkeypatch):
    monkeypatch.setattr(h, 'resolve_address', lambda text, addr, lvl: (addr or '', 'verified'))


# ── 파서 ──────────────────────────────────────────────

def test_old_mail_without_inflow_field_unchanged():
    p = h.parse_mail_body(_mail('문의유형\r\n설치\r\n'))
    assert p['inflow'] == ''
    assert p['inquiry_type'] == '설치'
    assert p['details'] == '테스트 문의입니다.\r\n둘째 줄.'


@pytest.mark.parametrize('hidden', [
    ('문의유형\r\n설치\r\n', '유입경로\r\ndaangn/web_install/A\r\n'),   # 문의유형 뒤
    ('유입경로\r\ndaangn/web_install/A\r\n', '문의유형\r\n설치\r\n'),   # 문의유형 앞
    ('유입경로\r\ndaangn/web_install/A\r\n',),                         # 문의유형 없음
])
def test_inflow_parsed_and_not_mixed_into_details(hidden):
    p = h.parse_mail_body(_mail(*hidden))
    assert p['inflow'] == 'daangn/web_install/A'
    assert '유입경로' not in p['details'] and 'daangn' not in p['details']
    assert p['details'] == '테스트 문의입니다.\r\n둘째 줄.'


@pytest.mark.parametrize('hidden', [
    ('문의유형\r\n설치\r\n', '유입경로\r\n'),                 # 빈 값, 끝
    ('유입경로\r\n', '문의유형\r\n설치\r\n'),                 # 빈 값 → 바로 다음 라벨
])
def test_empty_inflow_is_blank_and_type_still_parsed(hidden):
    p = h.parse_mail_body(_mail(*hidden))
    assert p['inflow'] == ''
    assert p['inquiry_type'] == '설치'
    assert p['details'] == '테스트 문의입니다.\r\n둘째 줄.'


def test_empty_inquiry_type_does_not_swallow_next_label():
    p = h.parse_mail_body(_mail('문의유형\r\n', '유입경로\r\ndaangn//B\r\n'))
    assert p['inquiry_type'] == ''
    assert p['inflow'] == 'daangn//B'


def test_word_inside_details_is_not_a_label():
    body = HEAD.replace('둘째 줄.', '유입경로 궁금하시면 연락주세요') + '문의유형\r\n설치\r\n' + TAIL
    p = h.parse_mail_body(body)
    assert p['inflow'] == ''
    assert '유입경로 궁금하시면' in p['details']


# ── 정규화 ────────────────────────────────────────────

@pytest.mark.parametrize('raw,expected', [
    ('daangn/web_install/A', '당근/web_install/A'),
    ('Karrot/web_install/C', '당근/web_install/C'),
    ('daangn//A', '당근/-/A'),
    ('naver//', '네이버'),
    ('newsite/x', 'newsite/x'),
    ('', ''),
    (' / / ', ''),
    ('daangn/<script>]\n/A', '당근/script/A'),
    ('a' * 80, 'a' * 30),
])
def test_normalize_inflow(raw, expected):
    assert normalize_inflow(raw) == expected


def test_short_label():
    assert format_inflow_short('당근/web_install/A') == '당근 A'
    assert format_inflow_short('당근/-/B') == '당근 B'
    assert format_inflow_short('당근/web_install') == '당근 web_install'
    assert format_inflow_short('네이버') == '네이버'
    assert format_inflow_short('') == ''


# ── AI 검색 유입 (ChatGPT 링크는 utm_source=chatgpt.com) ──

@pytest.mark.parametrize('raw,expected', [
    ('chatgpt.com', 'ChatGPT 검색'),
    ('ChatGPT.com', 'ChatGPT 검색'),
    ('perplexity.ai', 'Perplexity'),
    ('gemini.google.com', 'Gemini'),
    ('claude.ai', 'Claude'),
])
def test_normalize_inflow_ai_sources(raw, expected):
    assert normalize_inflow(raw) == expected


def test_ai_source_label_for_old_marker():
    # 별칭 추가 전에 원값으로 저장된 마커(L-04289 '[유입:chatgpt.com]')도 카드엔 서비스명으로
    from dashboard.services.lead_helpers import format_inflow_source
    assert format_inflow_source('chatgpt.com') == 'ChatGPT 검색'
    assert format_inflow_short('chatgpt.com') == 'ChatGPT 검색'
    assert format_inflow_source('ChatGPT') == 'ChatGPT 검색'   # 10/27 이전 마커 '[유입:ChatGPT]'
    assert format_inflow_source('네이버/천장형에어컨/천장형에어컨설치업체') == '네이버'
    assert format_inflow_source('newsite') == 'newsite'


def test_to_lead_marker_chatgpt():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\nchatgpt.com\r\n')))
    assert lead['문의 내용'].startswith('[유입:ChatGPT 검색]\n')
    assert lead['_meta_inflow'] == 'ChatGPT 검색'


# ── to_lead 영속화 ────────────────────────────────────

def test_to_lead_marker_install():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\ndaangn/web_install/A\r\n')))
    assert lead['문의 내용'].startswith('[유입:당근/web_install/A]\n테스트 문의입니다.')
    assert lead['_meta_inflow'] == '당근/web_install/A'
    assert not _is_clean_lead(lead)


def test_to_lead_marker_coexists_with_clean():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n세척\r\n', '유입경로\r\ndaangn/web_clean/B\r\n')))
    assert lead['문의 내용'].startswith('[세척]\n[유입:당근/web_clean/B]\n테스트')
    assert _is_clean_lead(lead)
    assert _is_clean_lead({'문의 내용': lead['문의 내용']})   # 시트 재렌더 경로


def test_install_form_with_cleaning_device_notifies_clean_channel():
    # L-04396: 설치 폼(문의유형=설치)에서 기기 '분해 세척' 선택 → 카드는 설치 라벨, #세척_관리 알림은 보냄
    from dashboard.services.lead_sync import _wants_cleaning
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n')))
    assert not _wants_cleaning(lead)
    lead['_meta_device'] = '천장형, 스탠드, 분해 세척'
    assert not _is_clean_lead(lead)
    assert _wants_cleaning(lead)


def test_text_only_lead_cleaning_words():
    # L-04461: 당근 문의 "냉난방기 청소" → 문의유형 없는 리드도 세척으로 (2026-11-04)
    for text in ('냉난방기 청소', '에어컨 세척', '[유입:당근/web_install/A]\n시스템에어컨 청소',
                 '청소 견적 부탁드립니다', '천장형 4대 세척 원해요', '에어컨 청소해주세요'):
        assert _is_clean_lead({'문의 내용': text}), text
    for text in ('세척 방법 문의', '세척도 궁금', '천장형 설치 견적', '에어컨 청소기 설치',
                 '설치 후 바닥 청소까지 해주시는지 궁금하고 실외기 위치도 상담 원합니다'):
        assert not _is_clean_lead({'문의 내용': text}), text
    # 홈페이지 설치 폼은 내용에 청소가 있어도 설치로 확정
    assert not _is_clean_lead({'_meta_inquiry_type': '설치', '문의 내용': '냉난방기 청소'})


def test_chatgpt_ad_ids_show_ad_name():
    from dashboard.services.lead_helpers import format_inflow_detail
    # 홈페이지 스니펫이 30자로 자른 ID 도 앞부분 일치로 찾음, 서버 재시작 전 원값(chatgpt_ads)도 동일
    for src in ('ChatGPT 광고', 'chatgpt_ads'):
        assert format_inflow_detail(f'{src}/cmpn_7ad5b17f5904819187a476d19/ad_ec5f6668cd5c819081ec96d8389') == (
            '광고 소재', '수도권 상업용 냉난방기 · 시스템에어컨 설치')
    assert format_inflow_detail('ChatGPT 광고/cmpn_7ad5b17f5904819187a476d19/ad_zzzzzzzzzzzz') == (
        '광고 소재', '아이티글로벌 GPT 광고')
    assert format_inflow_detail('ChatGPT 광고/cmpn_unknown123456/ad_unknown123456') == (
        '광고 소재', 'ChatGPT 광고 (이름 미등록)')
    assert format_inflow_detail('ChatGPT') is None


def test_to_lead_no_inflow_no_marker():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n')))
    assert '[유입:' not in lead['문의 내용']
    assert lead['_meta_inflow'] == ''


def test_split_marker_roundtrip():
    assert split_inflow_marker('[세척]\n[유입:당근/web_install/A]\n견적 문의') == (
        '당근/web_install/A', '[세척]\n견적 문의')
    assert split_inflow_marker('그냥 문의') == ('', '그냥 문의')


# ── 카드 ──────────────────────────────────────────────

def _section(lead):
    blocks, _ = build_inquiry_blocks(lead, 'L-09999', source='홈페이지')
    return next(b['text']['text'] for b in blocks if b.get('type') == 'section')


@pytest.mark.parametrize('itype', ['설치', '세척'])
def test_card_shows_inflow_line_and_hides_marker(itype):
    lead = h.to_lead(h.parse_mail_body(_mail(f'문의유형\r\n{itype}\r\n', '유입경로\r\ndaangn/web_install/A\r\n')))
    text = _section(lead)
    assert '*새 문의 접수 알림 - 온라인 (홈페이지 · 당근)*' in text   # 제목엔 채널만
    assert '>*광고 소재* : 홈피A 신품중고 비교 (읍면동)\n' in text      # 소재는 문의시간 아래 줄(당근 화면 이름)
    assert text.index('*문의시간*') < text.index('*광고 소재*') < text.index('*이름 / 상호*')
    assert '[유입:' not in text and '[세척]' not in text
    assert '테스트 문의입니다.' in text
    # 시트에서 읽어 재렌더(메타 없음)해도 동일
    lead2 = {k: v for k, v in lead.items() if not k.startswith('_meta')}
    text2 = _section(lead2)
    assert '온라인 (홈페이지 · 당근)' in text2 and '*광고 소재* : 홈피A 신품중고 비교 (읍면동)' in text2 and '[유입:' not in text2


def test_card_without_inflow_has_no_line():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n')))
    t = _section(lead)
    assert '*새 문의 접수 알림 - 온라인 (홈페이지)*' in t
    assert '검색 키워드' not in t and '광고 소재' not in t


# ── 테스트 제출 skip (시트·슬랙 없이 라벨만) ───────────────

def test_is_test_submission_requires_both_name_and_phone():
    assert h.is_test_submission({'고객명': '클로드테스트', '고객 연락처': '010-0000-0000'})
    assert not h.is_test_submission({'고객명': '홍길동', '고객 연락처': '010-0000-0000'})
    assert not h.is_test_submission({'고객명': '클로드테스트', '고객 연락처': '010-1234-5678'})


def test_sync_skips_test_submission_without_sheet_or_slack(monkeypatch):
    import base64
    import pandas as pd
    import dashboard.services.lead_sync as ls

    body = _mail('문의유형\r\n설치\r\n', '유입경로\r\ndaangn/web_install/A\r\n')
    data = base64.urlsafe_b64encode(body.encode('utf-8')).decode().rstrip('=')
    msg = {'payload': {'mimeType': 'text/plain', 'body': {'data': data}}}

    class _Req:
        def __init__(self, v): self.v = v

    class _Msgs:
        def list(self, **k): return _Req({'messages': [{'id': 'm1'}]})
        def get(self, **k): return _Req(msg)

    class _Svc:
        def users(self): return self
        def messages(self): return _Msgs()

    calls = {'append': 0, 'slack': 0, 'marked': []}
    monkeypatch.setattr(h, '_get_gmail_service', lambda: _Svc())
    monkeypatch.setattr(h, '_get_or_create_label', lambda s, n: 'L1')
    monkeypatch.setattr(h, '_gmail_execute', lambda req, what='': req.v)
    monkeypatch.setattr(h, 'load_leads_data', lambda force_refresh=False: pd.DataFrame())
    monkeypatch.setattr(ls, '_get_existing_phone_lookup', lambda df: {})
    monkeypatch.setattr(ls, '_append_leads_to_main',
                        lambda leads: calls.__setitem__('append', calls['append'] + 1) or [])
    monkeypatch.setattr(ls, '_send_slack_notifications',
                        lambda *a, **k: calls.__setitem__('slack', calls['slack'] + 1) or set())
    monkeypatch.setattr(h, '_mark_processed',
                        lambda s, mid, lid: calls['marked'].append(mid) or True)

    h.sync_homepage_email()
    assert calls['append'] == 0 and calls['slack'] == 0
    assert calls['marked'] == ['m1']   # 재처리 루프 방지


# ── 네이버 자동추적·구글 gclid 유입 (2026-10-04 스니펫 확장) ──

@pytest.mark.parametrize('raw,marker,short', [
    ('naver/천장형에어컨/천장형 에어컨 설치업체', '네이버/천장형에어컨/천장형에어컨설치업체', '네이버 천장형에어컨설치업체'),
    ('naver//시스템에어컨 견적', '네이버/-/시스템에어컨견적', '네이버 시스템에어컨견적'),   # 확장검색(등록키워드 없음)
    ('naver/냉난방기', '네이버/냉난방기', '네이버 냉난방기'),
    ('google', '구글', '구글'),
    # 2026-10-06 소재 ID(n_ad) 4번째 칸 — 카드 표기는 그대로
    ('naver/냉난방기설치/냉난방기 설치업체/nad-a001-01-000000593496019',
     '네이버/냉난방기설치/냉난방기설치업체/nad-a001-01-000000593496019', '네이버 냉난방기설치업체'),
    ('naver/냉난방기설치//nad-a001-01-000000593496019',
     '네이버/냉난방기설치/-/nad-a001-01-000000593496019', '네이버 냉난방기설치'),
    ('google/냉난방기 설치', '구글/냉난방기설치', '구글 냉난방기설치'),
])
def test_naver_google_inflow(raw, marker, short):
    assert normalize_inflow(raw) == marker
    assert format_inflow_short(marker) == short


def test_naver_inflow_end_to_end_card():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\nnaver/천장형에어컨/천장형 에어컨 설치\r\n')))
    assert lead['문의 내용'].startswith('[유입:네이버/천장형에어컨/천장형에어컨설치]\n')
    t = _section(lead)
    assert '온라인 (홈페이지 · 네이버)*' in t
    assert '>*검색 키워드* : 천장형에어컨설치\n' in t


@pytest.mark.parametrize('marker,expected', [
    ('네이버/홍대사무실스탠드냉난방기/홍대사무실스탠드냉난방기', ('검색 키워드', '홍대사무실스탠드냉난방기')),
    ('네이버/-/시스템에어컨견적', ('검색 키워드', '시스템에어컨견적')),    # 확장검색
    ('네이버/냉난방기', ('검색 키워드', '냉난방기')),                    # 검색어 없으면 등록 키워드
    ('네이버', None),
    ('당근/web_install/A', ('광고 소재', '홈피A 신품중고 비교 (읍면동)')),
    ('구글', None),
    ('구글/냉난방기설치', ('검색 키워드', '냉난방기설치')),
    ('네이버/냉난방기설치/냉난방기설치업체/nad-a001-01-000000593496019', ('검색 키워드', '냉난방기설치업체')),
    ('네이버/냉난방기설치/-/nad-a001-01-000000593496019', ('검색 키워드', '냉난방기설치')),
    ('', None),
])
def test_inflow_detail_line(marker, expected):
    assert format_inflow_detail(marker) == expected


def test_google_card_has_channel_only():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\ngoogle\r\n')))
    t = _section(lead)
    assert '온라인 (홈페이지 · 구글)*' in t and '검색 키워드' not in t


def test_naver_ad_id_kept_in_marker_but_not_on_card():
    """소재 ID 는 시트 마커에만 남고(소재별 문의 집계용) 카드엔 노출 안 됨."""
    lead = h.to_lead(h.parse_mail_body(_mail(
        '문의유형\r\n설치\r\n', '유입경로\r\nnaver/냉난방기설치/냉난방기 설치업체/nad-a001-01-000000593496019\r\n')))
    assert lead['문의 내용'].startswith('[유입:네이버/냉난방기설치/냉난방기설치업체/nad-a001-01-000000593496019]\n')
    t = _section(lead)
    assert '>*검색 키워드* : 냉난방기설치업체\n' in t and 'nad-' not in t


# ── 광고 표시 없는 방문 — 이전 사이트 도메인 / direct (2026-10-27 L-04391 계기) ──

@pytest.mark.parametrize('raw,marker,channel', [
    ('ref/m.search.naver.com', 'ref/m.search.naver.com', '네이버 검색'),
    ('ref/search.naver.com', 'ref/search.naver.com', '네이버 검색'),
    ('ref/m.ad.search.naver.com', 'ref/m.ad.search.naver.com', '네이버 검색'),
    ('ref/m.blog.naver.com', 'ref/m.blog.naver.com', '네이버 블로그'),
    ('ref/m.place.naver.com', 'ref/m.place.naver.com', '네이버 지도'),
    ('ref/www.google.com', 'ref/www.google.com', '구글 검색'),
    ('ref/www.google.co.kr', 'ref/www.google.co.kr', '구글 검색'),
    ('ref/m.search.daum.net', 'ref/m.search.daum.net', '다음 검색'),
    ('ref/chatgpt.com', 'ref/chatgpt.com', 'ChatGPT 검색'),
    ('ref/ratingintent.com', 'ref/ratingintent.com', 'ratingintent.com'),
    ('ref/www.somewhere.co.kr', 'ref/www.somewhere.co.kr', 'somewhere.co.kr'),
    ('direct', 'direct', '직접 방문 등'),
])
def test_referrer_inflow(raw, marker, channel):
    from dashboard.services.lead_helpers import format_inflow_source
    assert normalize_inflow(raw) == marker
    assert format_inflow_source(marker) == channel
    assert format_inflow_short(marker) == channel
    assert format_inflow_detail(marker) is None     # 광고 소재 줄 없음


def test_lookalike_domain_is_not_google_search():
    from dashboard.services.lead_helpers import referrer_label
    assert referrer_label('evil-google.com') == 'evil-google.com'


def test_referrer_card_title():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\nref/m.search.naver.com\r\n')))
    assert lead['문의 내용'].startswith('[유입:ref/m.search.naver.com]\n')
    t = _section(lead)
    assert '온라인 (홈페이지 · 네이버 검색)*' in t and '광고 소재' not in t and '[유입' not in t


def test_direct_card_title():
    lead = h.to_lead(h.parse_mail_body(_mail('문의유형\r\n설치\r\n', '유입경로\r\ndirect\r\n')))
    t = _section(lead)
    assert '온라인 (홈페이지 · 직접 방문 등)*' in t


# ── 문의 내용 빈 칸 (2026-12-01 선택 칸 전환) ──────────────
# 아임웹은 빈 칸도 라벨 줄은 남기고 값 줄만 뺀다 → 숨은 칸 글자가 문의 내용으로 밀려 들어가면 안 됨.

EMPTY_HEAD = HEAD.replace('테스트 문의입니다.\r\n둘째 줄.\r\n', '')


def _empty_mail(*hidden: str, head: str = EMPTY_HEAD) -> str:
    return head + ''.join(hidden) + TAIL


@pytest.mark.parametrize('hidden', [
    ('문의유형\r\n설치\r\n', '유입경로\r\n', 'gclid\r\n'),
    ('문의유형\r\n설치\r\n',),
    ('유입경로\r\n', '문의유형\r\n설치\r\n'),
    ('gclid\r\n',),
    (),                                     # 숨은 칸 없음 → 바로 '입력폼 관리하기'
])
def test_empty_details_without_inflow(hidden):
    p = h.parse_mail_body(_empty_mail(*hidden))
    assert p['details'] == ''
    assert p['inflow'] == ''
    lead = h.to_lead(p)
    assert lead['문의 내용'] == ''
    assert '문의유형' not in lead['문의 내용'] and '입력폼' not in lead['문의 내용']
    t = _section(lead)
    assert '>*문의 내용* : \n>-' in t
    assert '문의유형' not in t and '입력폼 관리하기' not in t


def test_empty_details_with_inflow_keeps_marker():
    p = h.parse_mail_body(_empty_mail(
        '문의유형\r\n설치\r\n', '유입경로\r\ngoogle/search/A\r\n', 'gclid\r\nCj0KCQ_abc-123\r\n'))
    assert p['details'] == ''
    assert p['inquiry_type'] == '설치'
    assert p['inflow'] == 'google/search/A'
    assert p['gclid'] == 'Cj0KCQ_abc-123'
    lead = h.to_lead(p)
    assert lead['문의 내용'] == '[유입:구글/search/A]'     # 마커만 — 유입 분류 유지
    assert lead['_meta_inflow'] == '구글/search/A'
    assert lead['gclid'] == 'Cj0KCQ_abc-123'
    t = _section(lead)
    assert '온라인 (홈페이지 · 구글)*' in t
    assert '>*문의 내용* : \n>-' in t and '[유입' not in t and '문의유형' not in t
    # 시트에서 읽어 재렌더(메타 없음)해도 동일
    t2 = _section({k: v for k, v in lead.items() if not k.startswith('_meta')})
    assert '온라인 (홈페이지 · 구글)*' in t2 and '>*문의 내용* : \n>-' in t2


def test_empty_details_cleaning_keeps_marker_order():
    lead = h.to_lead(h.parse_mail_body(_empty_mail('문의유형\r\n세척\r\n', '유입경로\r\ndaangn/web_clean/B\r\n')))
    assert lead['문의 내용'] == '[세척]\n[유입:당근/web_clean/B]'
    assert _is_clean_lead(lead)


def test_empty_device_and_details():
    head = EMPTY_HEAD.replace(
        '필요한 기기 종류를 선택해 주세요. [복수 선택 가능]\r\n스탠드\r\n',
        '필요한 기기 종류를 선택해 주세요. [복수 선택 가능]\r\n')
    p = h.parse_mail_body(_empty_mail('문의유형\r\n설치\r\n', '유입경로\r\nnaver/냉난방기\r\n', 'gclid\r\n', head=head))
    assert p['device'] == ''
    assert p['details'] == ''
    assert p['place'] == '상가 / 상업시설 / 의료시설'
    assert p['address_block'].endswith('1층')
    assert p['name'] == '클로드테스트'
    lead = h.to_lead(p)
    assert lead['_meta_device'] == '-'
    assert lead['방문 주소'] == '서울 마포구 월드컵로 114 (성산동) 1층'
    assert lead['문의 내용'] == '[유입:네이버/냉난방기]'
    assert h.is_test_submission(lead)


@pytest.mark.parametrize('text', [
    '문의유형은 설치입니다.\r\n천장형 2대',
    '유입경로 궁금하시면 연락주세요',
    'gclid 가 뭔가요?',
])
def test_details_starting_with_label_word_kept(text):
    body = HEAD.replace('테스트 문의입니다.\r\n둘째 줄.', text) + '문의유형\r\n설치\r\n' + TAIL
    p = h.parse_mail_body(body)
    assert p['details'] == text
