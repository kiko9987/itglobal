"""확인할 공사(2026-11-29) — 견적·캘린더 대조 규칙, 물을 것 만들기, '맞아요' 기록과 화면 API."""
import json
from datetime import date

import pytest
from flask import Blueprint, Flask

from dashboard.services import project_checks as pc

TODAY = date(2026, 11, 29)


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(pc, '_db', lambda: d)
    monkeypatch.setattr(pc, '_table_ready', False)
    monkeypatch.setattr(pc, 'MIN_SHEET_ROWS', 1)          # 시험 공사는 몇 줄뿐(운영 하한 1000줄은 따로 시험)
    import dashboard.services.lead_service as ls
    monkeypatch.setattr(ls, 'get_lead_records', lambda *a, **k: LEADS)   # 진짜 리드 시트를 읽지 않게
    monkeypatch.setattr(pc, '_lead_cache', {'at': 0.0, 'v': None, 'busy': False})   # 시험마다 리드 묵혀 두기 비움
    LEADS.clear()
    return d


LEADS = []


def _rec(code, start='', end='', what='', crew='-', addr='', amount=None, folder='', client='', version='3', spec=''):
    return {'프로젝트 코드': code, '공사 시작': start, '공사 종료': end, '공사 내용': what, '시공자': crew, '현장 주소': addr,
            '총액 1': amount, '견적서 및 계약서 폴더 경로': folder, '거래처명': client, '사업자명': '', '_version': version,
            '수금 관련 특이사항': spec}


def _ev(title, start, end=None, owner='', id_=None):
    return {'id': id_ or title[:20], 'title': title, 'start': start, 'end': end or start, 'owner': owner}


# ── 글자 규칙 ──
def test_feats_counts_indoor_units_only():
    assert pc.feats('LG 멀티 10마력 1대 + 실내기 6대 신규설치')['units'] == 6
    assert pc.feats('기존LG스탠드 40평 2대 철거후 2대 설치')['units'] == 2
    assert pc.feats('총 30대 배관 및 제품설치')['units'] == 30
    f = pc.feats('삼성 천장형 냉난방기 23평 1대')
    assert f['brand'] == {'삼성'} and f['py'] == {'23'} and f['units'] == 1


def test_rooms_ranges_lists_and_plus():
    assert pc.rooms('오남프라자 501~504호') == {501, 502, 503, 504}
    assert pc.rooms('LG 오남프라자 507,508호 7대') == {507, 508}
    assert pc.rooms('오남프라자 307호+505 8대') == {307, 505}
    assert pc.rooms('LG 145 4대') == set()


def test_crew_text_names_and_unnamed_team():
    assert pc.crew_text(['아이티(3) (학현,상흔,태현) 302호']) == '김태현, 남상흔, 김학현'
    assert pc.crew_text(['JW 아이티(6) 306호']) == '아이티'
    assert pc.crew_text(['JW 김경국 301호', 'JW 아이티(준연,학현) 마무리']) == '김경국, 김준연, 김학현'
    assert pc.crew_text(['MW 김석호 강남 세척']) == ''                  # 별칭 없음 — 이름으로만(12-02 부장님)
    assert pc.crew_set('MW 아이티(남소장님 + 태현)(0.5) 강남') == {'아이티'}    # 예전엔 남진열로 잘못 셌음


def test_place_words_drop_product_and_people():
    w = pc.place_words('JW 아이티(5) 인천 LG 오남프라자 311호 스터디카페 공사')
    assert '오남프라자' in w and '인천' in w
    assert not ({'LG', '아이티', '공사', 'JW'} & w)
    assert '양천구' in pc.place_words('아이티 2 : 양천구 삼성 주거용 3마력')       # '천'(천장형 줄임)이 지명을 깨지 않게


def test_josa_dates_and_names():
    assert pc._ro('10/27') == '로' and pc._ro('김경국') == '으로' and pc._ro('아이티') == '로' and pc._ro('남진열') == '로'
    assert pc._ieyo('23평') == '이에요' and pc._ieyo('6대') == '예요' and pc._ieyo('10/10') == '이에요'


# ── 캘린더 대조 → 물을 것 ──
def test_same_client_other_region_goes_to_right_site():
    # 11-30 G4340-YG — 해빛디자인(같은 거래처) 공사가 강남·성북에 있을 때 '해빛 강남 …' 일정은 강남 공사로
    gang = _rec('G4224-YG', '2026-10-28', '2026-10-28', '삼성 천장형 설치 공사', '정건우', '강남구 선릉로112길 13 1층 2층')
    seong = _rec('G4340-YG', '2026-12-03', '2026-12-29', '삼성 5마력 1대 설치공사', '아이티', '성북구 솔샘로25길 28 정릉풍림아이원')
    for r in (gang, seong):
        r['거래처명'] = '해빛디자인'
    ev = {'id': 'e1', 'title': '정건우 : 해빛 강남 1층 2층 삼성 제품 설치마무리', 'start': '2026-12-04', 'end': '2026-12-04', 'owner': 'YG'}
    projects = [pc._proj(gang, '2026-10-28', '2026-10-28'), pc._proj(seong, '2026-12-03', '2026-12-29')]
    by_code, _ = pc.match_events(projects, [ev], {})
    assert 'G4340-YG' not in by_code


def test_num_nan_is_empty():
    # 11-30 — 옛 공사의 빈 금액 칸이 NaN 으로 와서 window_projects 가 멈췄음
    assert pc._num(float('nan')) is None and pc._num(1234.4) == 1234 and pc._num('1,200원') == 1200


def test_match_rows_keep_shared_and_guess():
    # 11-30 부장님 '제대로 다 찾아 연결' — 짝지은 결과를 (일정, 공사) 줄로. 한 일정 여러 공사·둘째 판(추정) 표시
    rows = pc.match_rows({'G1-TH': [{'id': 'e1', 'start': '2026-12-01', 'end': '2026-12-01', 'title': 'a', 'why': ['현장'], 'shared': True}],
                          'G2-TH': [{'id': 'e1', 'start': '2026-12-01', 'end': '2026-12-01', 'title': 'a', 'why': ['현장'], 'shared': True},
                                    {'id': 'e2', 'start': '2026-12-02', 'title': 'b', 'why': ['날짜'], 'second': True},
                                    {'id': '', 'start': '2026-12-03', 'title': 'c'}]})
    got = {(r['event_id'], r['code']): (r['shared'], r['guess']) for r in rows}
    assert got == {('e1', 'G1-TH'): (1, 0), ('e1', 'G2-TH'): (1, 0), ('e2', 'G2-TH'): (0, 1)}


def _build(records, events, est=None, links=None):
    projects = pc.window_projects(records, TODAY)
    return pc.build(projects, events, est or {}, TODAY, links)


def test_date_shift_asks_calendar_day():
    out = _build([_rec('G4178-MW', '2026-10-28', '2026-10-28', 'LG 천장형 냉난방기 40평 2대 설치 공사', '이경택', '용인 기흥구 예현로 41')],
                 [_ev('MW 이경택 용인 LG 천장형 냉난방기 40평 2대 설치', '2026-10-27', owner='MW')])
    it = [i for i in out['items'] if i['kind'] == 'date'][0]
    assert it['q'] == '캘린더는 10/27이에요' and it['ask'] == '공사한 날이 10/27인가요?'
    assert it['action'] == {'type': 'set', 'fields': {'공사 시작': '2026-10-27', '공사 종료': '2026-10-27'}}
    assert it['pri'] == '10/27로 바꾸기' and it['owner'] == 'MW' and it['version'] == '3'


def test_nodate_rooms_fill_dates_and_crew():
    recs = [_rec('G4100-JW', '2026-10-01', '2026-10-01', 'LG 스탠드', '이경택', '김포 걸포로 1'),   # 창 안 가장 낮은 코드보다 큰 날짜 없는 공사만 본다
            _rec('G4144-JW', what='LG 8마력 5대', addr='인천 부평구 부영로189번길 51 오남프라자 301호'),
            _rec('G4145-JW', addr='인천 부평구 부영로189번길 51 오남프라자 302호'),
            _rec('G4153-JW', '2026-10-10', '2026-10-10', crew='정건우', addr='인천 부평구 부영로189번길 51 오남프라자 310호')]
    evs = [_ev('JW 김경국 인천 LG 오남프라자 301호 8마력 5대 설치 공사 건', '2026-10-10', owner='JW'),
           _ev('JW 아이티(3) (학현,상흔,태현) 인천 LG 오남프라자 302호 2대', '2026-10-09', owner='JW'),
           _ev('JW 정건우 인천 LG 오남프라자 310호 3대', '2026-10-10', owner='JW')]
    out = _build(recs, evs)
    by = {(i['code'], i['kind']): i for i in out['items']}
    assert by[('G4144-JW', 'date')]['action']['fields'] == {'공사 시작': '2026-10-10', '공사 종료': '2026-10-10'}
    assert by[('G4144-JW', 'crew')]['action']['fields'] == {'시공자': '김경국'}
    assert by[('G4145-JW', 'crew')]['action']['fields'] == {'시공자': '김태현, 남상흔, 김학현'}
    assert ('G4153-JW', 'date') not in by and ('G4153-JW', 'crew') not in by        # 310호 일정·시공팀 맞음
    assert not out['loose']


def test_explicit_initial_limits_owner_and_far_weak_match_is_not_asked():
    recs = [_rec('G4141-MJ', '2026-10-02', '2026-10-02', '삼성 천장형 4way 2대 세척', '김석홍', '강남구 봉은사로49길 26', client='해빛디자인'),
            _rec('G4224-YG', '2026-10-28', '2026-11-18', '천장형 6대 설치공사', '정건우', '강남구 선릉로112길 13', client='해빛디자인')]
    evs = [_ev('아이티 2(0.4)(종연,학현) : 해빛 서울숲 현장 제품 설치 마무리', '2026-10-07', owner='YG')]
    out = _build(recs, evs)
    assert not [i for i in out['items'] if i['code'] == 'G4141-MJ' and i['kind'] in ('date', 'crew')]


def test_wider_period_and_no_calendar_and_team_extra():
    recs = [_rec('G4234-MW', '2026-11-05', '2026-11-25', 'LG 주거용 멀티 냉방기 4대 설치 공사', '이경택', '관악구 서림3길 69-46'),
            _rec('G4193-MW', '2026-10-20', '2026-10-20', 'LG 스탠드 냉난방기 30평 1대 설치', '이경택', '서초구 사임당로8길 13'),
            _rec('R4287-JW', '2026-11-20', '2026-11-20', 'LG 싱글 80평 2대', '아이티', '안산 단원구 어딘가로 1')]
    evs = [_ev('MW 이경택 관악구  LG주거용 멀티 4대 선배관', '2026-11-05', owner='MW'),
           _ev('MW 이경택 관악구 주거용 제품 마무리', '2026-12-03', owner='MW'),
           _ev('JW 이경택 안산 LG 싱글 80평 2대 설치 공사 건', '2026-11-20', owner='JW')]
    by = {(i['code'], i['kind']): i for i in _build(recs, evs)['items']}
    assert by[('G4234-MW', 'date')]['action']['fields'] == {'공사 종료': '2026-12-03'}
    assert by[('G4193-MW', 'cal')]['action'] == {'type': 'schedule', 'date': '2026-10-20'}
    assert by[('R4287-JW', 'crew')]['action']['fields'] == {'시공자': '아이티, 이경택'}


def test_cancelled_skipped_and_future_without_event_not_asked():
    recs = [_rec('G4175-MW', '2026-10-19', '2026-10-19', '삼성 스탠드', '이경택', '관악구 봉천로', spec='공사 취소'),
            _rec('G4400-MW', '2026-12-10', '2026-12-10', 'LG 스탠드', '이경택', '관악구 봉천로')]
    assert not _build(recs, [])['items']


def test_loose_events_only_recent_new_work_and_links(db):
    recs = [_rec('G4232-YG', '2026-11-04', '2026-12-04', '주거용 천장형 4대 설치공사 LG', '-', '수원 장안구 이목로 24', client='해빛디자인')]
    evs = [_ev('JW 아이티3 (종연,상흔,학현) LG 벽걸이 반포1 대치2 설치공사', '2026-11-27', owner='JW', id_='e1'),
           _ev('MJ 노성현 : 수원 LG 멀티 제품 설치 마무리', '2026-11-20', owner='MJ', id_='e2'),     # 마무리 — 묻지 않음
           _ev('JW 아이티 반포 설치공사', '2026-09-01', owner='JW', id_='e3')]                       # 30일 밖
    out = _build(recs, evs)
    assert [x['id'] for x in out['loose']] == ['e1']
    out2 = _build(recs, evs, links={'e1': 'G4232-YG'})                                             # 직원이 연결
    assert not out2['loose']


# ── 견적 ──
def test_estimate_diff_suggests_quote_title():
    p = pc.window_projects([_rec('R4104-SD', '2026-10-20', '2026-10-20', '컨버터블 18평 설치', addr='마포구 양화로6길')], TODAY)[0]
    it = pc.est_items(p, {'status': 'ok', 'how': 'amount', 'file': 'x.xlsx', 'total': 2500000,
                          'title': 'LG 천장형 컨버터블 냉난방기 설치 공사 건 (23평형 1대)', 'qf': {'brand': ['LG'], 'py': ['23'], 'units': 1}})[0]
    assert it['q'] == '견적은 23평이에요' and it['qs'] == '시트 18평'
    assert it['action'] == {'type': 'edit', 'field': '공사 내용', 'value': 'LG 천장형 컨버터블 냉난방기 설치 공사 (23평형 1대)'}


def test_pick_quote_final_file_then_amount():
    """12-01 — '공사확정·최종' 견적이 먼저, 없을 때만 합계가 총액과 같은 견적."""
    a = ({'name': '견적 1차.xlsx'}, {'total': 5_000_000})
    b = ({'name': '견적 최종.xlsx'}, {'total': 4_800_000})
    head = ({'name': '견적 최종.xlsx'}, {'title': '종류', 'total': None})
    assert pc.pick_quote([a, b], 5_000_500) == (b, 'flag')                # 총액이 1차와 같아도 최종이 먼저
    assert pc.pick_quote([a, head, b], 4_000_000) == (b, 'flag')          # 합계 없는 머리 줄은 건너뜀
    assert pc.pick_quote([a], 5_000_500) == (a, 'amount')
    assert pc.pick_quote([a], 4_000_000) == (None, '')


def test_pick_quote_final_file_with_many_quotes_is_loose():
    """12-01 G4319·G4303 — '최종' 파일에 견적이 여러 장·빈 양식이 섞임. 어느 것인지 모르면 금액을 묻지 않는다."""
    tpl = ({'name': '최종.xlsx'}, {'title': 'LG 000 냉난방기 설치 공사 건 (00평형 0대)', 'total': 2_781_000})
    q4 = ({'name': '최종.xlsx'}, {'title': 'LG 멀티-V 시스템 천장형 냉난방기 설치 공사 건 (4대)', 'total': 16_503_000})
    q9 = ({'name': '최종.xlsx'}, {'title': 'LG 멀티-V 시스템 천장형 냉난방기 설치 공사 건 (9대)', 'total': 43_839_000})
    other = ({'name': '1차.xlsx'}, {'title': 'LG 설치 공사 건', 'total': 17_000_000})
    assert pc.pick_quote([tpl, q4, q9], 17_000_000) == (tpl, 'flag_loose')
    assert pc.pick_quote([tpl, q4, q9, other], 17_000_000) == (other, 'amount')     # 확정이 애매하면 총액이 맞는 것
    assert pc.pick_quote([tpl, q4], 17_000_000) == (q4, 'flag')                     # 빈 양식은 빼고 한 장
    p = pc.window_projects([_rec('G4319-YG', '2026-11-24', '2026-11-24', 'lg 10마력 2대 + 실내기 4대', amount=17_000_000)], TODAY)[0]
    assert not pc.est_items(p, {'status': 'ok', 'how': 'flag_loose', 'total': 2_781_000, 'title': tpl[1]['title'],
                                'qf': {'brand': ['LG'], 'py': [], 'units': None}})


def test_flag_on_pdf_marks_same_name_xlsx():
    """12-01 G4083-YG — '공사확정'을 PDF 에만 붙인 폴더. 같은 이름의 엑셀을 확정 견적으로 본다."""
    xs = [{'id': 'x1', 'name': 'YG 부천 903호 (삼성 4대) 26.07.31.xlsx'}, {'id': 'x2', 'name': 'YG 부천 903호 (lg 4대) 26.08.07.xlsx'}]
    pc.mark_flagged(xs, [{'id': 'p1', 'name': 'YG 부천 903호 (삼성 4대) 26.07.31 (공사확정).pdf'}])
    assert [x['flag'] for x in xs] == [True, False]
    a = ({'name': xs[0]['name'], 'flag': True}, {'title': '삼성 주거용 천장형 냉방기 설치 공사 건 (4대)', 'total': 5_500_000})
    b = ({'name': xs[1]['name'], 'flag': False}, {'title': 'LG 주거용 천장형 냉방기 설치 공사 건 (4대)', 'total': 5_900_000})
    assert pc.pick_quote([b, a], 5_900_000) == (a, 'flag')


def test_flag_quote_amount_differs_asks_amount_not_content():
    """확정 견적 합계가 시트 총액과 다르면 '공사 내용을 고칠까요?' 대신 금액 확인(바로 고치는 버튼 없음)."""
    p = pc.window_projects([_rec('G4083-YG', '2026-10-13', '2026-11-02', '삼성 주거용 단배관 5마력 실외기 + 실내기 4대 설치 공사',
                                 amount=5_900_000, folder='a' * 25)], TODAY)[0]
    est = {'status': 'ok', 'how': 'flag', 'file': 'x (공사확정).xlsx', 'title': '삼성 주거용 천장형 냉방기 설치 공사 건 (4대)',
           'total': 5_500_000, 'qf': {'brand': ['삼성'], 'py': [], 'units': 4}}
    it = pc.est_items(p, est)[0]
    assert it['q'] == '확정 견적은 5,500,000원이에요' and it['qs'] == '시트 총액 5,900,000원'
    assert it['action'] == {'type': 'project'} and it['keep'] == '시트 총액이 맞아요'
    assert not pc.est_items(p, dict(est, total=5_900_000))                # 금액·내용 같으면 묻지 않음
    assert not pc.est_items(p, dict(est, how='amount', total=5_500_000))  # 총액으로 고른 견적은 금액을 묻지 않음


def test_check_estimate_reads_flag_pdf_and_skips_outside_search(db, monkeypatch):
    """폴더 목록에서 '공사확정' PDF 를 모으고, 확정 견적이 있으면 폴더 밖 주소 찾기는 하지 않는다."""
    X = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

    class Files:
        def list(self, **k):
            return type('R', (), {'execute': lambda self, num_retries=0: {'files': [
                {'id': 'x1', 'name': '부천 903호 (삼성 4대) 26.07.31.xlsx', 'mimeType': X, 'modifiedTime': 't1'},
                {'id': 'x2', 'name': '부천 903호 (lg 4대) 26.08.07.xlsx', 'mimeType': X, 'modifiedTime': 't2'},
                {'id': 'p1', 'name': '부천 903호 (삼성 4대) 26.07.31 (공사확정).pdf', 'mimeType': 'application/pdf', 'modifiedTime': 't3'}]}})()

        def get_media(self, fileId, **k):
            return type('R', (), {'execute': lambda self, num_retries=0: fileId.encode()})()
    svc = type('S', (), {'files': lambda self: Files()})()
    Q = {'x1': [{'title': '삼성 주거용 천장형 냉방기 설치 공사 건 (4대)', 'total': 5_500_000}],
         'x2': [{'title': 'LG 주거용 천장형 냉방기 설치 공사 건 (4대)', 'total': 5_900_000}]}
    import openpyxl
    monkeypatch.setattr(openpyxl, 'load_workbook', lambda f, **k: f.getvalue().decode())
    monkeypatch.setattr(pc, 'quotes_in', lambda wb: Q[wb])
    searched = []
    monkeypatch.setattr(pc, '_shared_drive', lambda svc, f: 'd')
    monkeypatch.setattr(pc, '_search_xlsx', lambda *a, **k: searched.append(1) or [])
    p = {'code': 'G4083-YG', 'folder': 'f1', 'amount': 5_900_000, 'addr': '부천 원미구 평천로 679'}
    r = pc.check_estimate(p, svc)
    assert r['status'] == 'ok' and r['how'] == 'flag' and r['total'] == 5_500_000 and '삼성' in r['file']


def test_noamt_and_nofile_items():
    p = pc.window_projects([_rec('G4200-MW', '2026-10-22', '2026-11-21', 'LG 멀티-V', amount=53_000_000, folder='a' * 25)], TODAY)[0]
    it = pc.est_items(p, {'status': 'noamt', 'n': 2})[0]
    assert it['q'] == '총액과 같은 견적이 없어요' and '53,000,000원' in it['qs'] and it['action'] == {'type': 'folder'}
    assert pc.est_items(p, {'status': 'nofile', 'why': 'no_folder'})[0]['action'] == {'type': 'project'}


# ── 저장된 결과 → 화면 ──
def _store(db_unused, items, loose=()):
    pc._kv_set('result', json.dumps({'items': items, 'loose': list(loose), 'at': '2026-11-29 01:40:00'}, ensure_ascii=False))


def test_open_items_hides_kept_changed_and_cancelled(db):
    recs = [_rec('G4178-MW', '2026-10-28', '2026-10-28', 'LG 천장형 40평 2대', '이경택', '용인 기흥구 예현로 41')]
    out = _build(recs, [_ev('MW 이경택 용인 LG 천장형 40평 2대 설치', '2026-10-27', owner='MW')])
    _store(db, out['items'])
    shown = pc.open_items(recs)
    assert shown['ready'] and [i['kind'] for i in shown['items']] == ['date']
    it = shown['items'][0]
    pc.mark(it['key'], it['fp'], 'keep', '박민우')                                    # '시트 날짜가 맞아요'
    assert not pc.open_items(recs)['items']
    pc.unmark(it['key'])                                                                 # 되돌리기
    assert pc.open_items(recs)['items']
    moved = [dict(recs[0], **{'공사 시작': '2026-10-27', '공사 종료': '2026-10-27', '_version': '4'})]
    assert not pc.open_items(moved)['items']                                             # 이미 고침
    assert not pc.open_items([dict(recs[0], **{'수금 관련 특이사항': '공사 취소'})])['items']


def test_mark_validates(db):
    with pytest.raises(ValueError):
        pc.mark('ev|x', 'abc', 'link', '나', link_code='nope')
    with pytest.raises(ValueError):
        pc.mark('G1-MW|date', 'abc', 'delete', '나')
    pc.mark('ev|x', 'abc', 'link', '나', link_code='G4232-YG')
    assert pc._marks()['ev|x']['link'] == 'G4232-YG'


def test_unrelated_event_hidden_and_listed(db):
    """'공사와 관계없음'으로 만든 일정(11-30) — 제목·날짜가 바뀌어도 '캘린더에만 있는 일정'에 안 뜨고, 짝짓기에서 빠지는 목록에 든다."""
    recs = [_rec('G4178-MW', '2026-10-28', '2026-10-28', 'LG 천장형 40평 2대', '이경택', '용인 기흥구 예현로 41')]
    loose = [{'key': 'ev|evnone01', 'id': 'evnone01', 'title': '사무실 교육', 'start': '2026-10-27', 'end': '2026-10-27', 'fp': 'changed'},
             {'key': 'ev|evother1', 'id': 'evother1', 'title': '어딘가 설치', 'start': '2026-10-27', 'end': '2026-10-27', 'fp': 'x'}]
    _store(db, [], loose)
    pc.mark('ev|evnone01', 'old', 'none', '나')
    assert [x['id'] for x in pc.open_items(recs)['loose']] == ['evother1']
    assert pc.unrelated_events() == {'evnone01'}
    with pytest.raises(ValueError):
        pc.mark('G4178-MW|date', 'abc', 'none', '나')        # 공사 줄에는 못 씀
    pc.unmark('ev|evnone01')
    assert pc.unrelated_events() == set()


def test_alone_rule_skips_other_region_and_other_crew():
    """12-01 G4114-SJ — 같은 담당의 유일한 공사라도 다른 지역(마포)·다른 시공팀(남진열) 일정은 묶지 않는다."""
    recs = [_rec('G4114-SJ', '2026-11-02', '2026-11-20', 'LG멀티12마력1대 실5대 설치공사', '정건우', '성남 분당구 판교공원로2길 65')]
    evs = [_ev('SJ 정건우 판교 LG멀티 12마력 1대+실3대 신규설치', '2026-11-02', '2026-11-03', owner='SJ', id_='evpangyo1'),
           _ev('SJ 남진열 마포그레이스 LG 싱글 스40평 2대 제품마무리', '2026-11-05', owner='SJ', id_='evmapo001')]
    projects = pc.window_projects(recs, TODAY)
    by_code, loose = pc.match_events(projects, [dict(e) for e in evs], {})
    ids = {e['id'] for e in by_code.get('G4114-SJ', [])}
    assert 'evpangyo1' in ids and 'evmapo001' not in ids
    assert 'evmapo001' in {x['id'] for x in loose}



def _pairs(recs, evs, links=None, extra=None):
    projects = pc.window_projects(recs, TODAY)
    pool = projects + list(extra or [])
    by_code, loose = pc.match_events(pool, [dict(e) for e in evs], links or {})
    return {c: sorted(e['id'] for e in es) for c, es in by_code.items()}, loose


def test_generic_word_not_site_name():
    """12-01 R4112-SJ — '배관90M 전후'의 '전후'가 현장 이름으로 읽혀 18일 떨어진 양주 일정이 영등포 공사에 묶였음."""
    recs = [_rec('R4112-SJ', '2026-10-02', '2026-10-03', 'LG 멀티 8마력 실2대 신규설치 배관65M 전후', '정건우', '영등포구 당산로 1'),
            _rec('R4500-SJ', '2026-09-15', '2026-09-15', 'LG 천장형 30평 2대', '-', '양주 옥정동 1')]
    evs = [_ev('SJ 정건우 양주 LG 천30평 2대 신규설치 배관90M 전후', '2026-09-15', owner='SJ', id_='yangju01')]
    by, _ = _pairs(recs, evs)
    assert 'yangju01' not in by.get('R4112-SJ', [])


def test_same_crew_other_region_not_sure():
    """12-01 R4276-MJ — 시공팀만 같고 제목의 지역(수원)이 공사 주소(시흥)와 다르면 그 공사 일정으로 보지 않는다."""
    recs = [_rec('R4276-MJ', '2026-11-12', '2026-11-12', 'LG 싱글 40평 1대', '남진열', '시흥 정왕동 1')]
    evs = [_ev('MJ 남진열 : 수원 엘지 싱글 40평 제품자리 수정작업', '2026-11-20', owner='MJ', id_='suwon01')]
    by, _ = _pairs(recs, evs)
    assert 'suwon01' not in by.get('R4276-MJ', [])


def test_same_day_crew_and_initial_wins_over_loose_region():
    """같은 날·같은 시공팀·제목 이니셜이 맞으면 지역을 다르게 적어도 그 공사('종로(주교동)' ↔ 중구 주소)."""
    recs = [_rec('G4316-JW', '2026-11-23', '2026-11-23', '중고 천장형 2대', '김재광', '중구 청계천로 196')]
    evs = [_ev('JW 김재광 종로(주교동) 중고 25평 15평 천장형 선배관', '2026-11-23', owner='JW', id_='jongno01')]
    by, _ = _pairs(recs, evs)
    assert by.get('G4316-JW') == ['jongno01']


def test_region_word_by_address_token_not_substring():
    """'서구'가 '강서구'에, 도로 이름 '양천로'가 '양천'에 맞던 것 — 지역은 주소 낱말로 비교(일산 → 일산서구는 맞음)."""
    m = pc.Matcher(pc.window_projects([_rec('A1-YG', '2026-11-20', '2026-11-20', 'x', '-', '강서구 양천로73길 6'),
                                       _rec('A4-YG', '2026-11-20', '2026-11-20', 'x', '-', '양천구 목동로 7'),
                                       _rec('A2-YG', '2026-11-20', '2026-11-20', 'x', '-', '고양 일산서구 대화로 1'),
                                       _rec('A3-YG', '2026-11-20', '2026-11-20', 'x', '-', '인천 서구 원당대로 1')], TODAY))
    p1, p4, p2, p3 = m.projects
    assert m.has('강서구', p1) and not m.has('서구', p1) and not m.has('양천', p1)
    assert m.has('일산', p2) and m.has('서구', p3)
    assert m.road_like('양천구', p1)                   # 도로 이름 앞부분은 엇갈림으로도 보지 않음


def test_tie_not_decided_by_sheet_order():
    """같은 점수 두 공사(제목에 장소가 없음) — 시트 순서로 고르지 않고 묻는다."""
    recs = [_rec('G4257-MW', '2026-11-06', '2026-12-10', 'LG 멀티V 4마력', '최태식', '동작구 동작대로 89'),
            _rec('G4265-MW', '2026-11-14', '2026-11-14', 'LG 멀티V 4마력', '최태식', '광명 오리로 870')]
    evs = [_ev('MW 최태식 LG-멀티V 4마력 2대 설치', '2026-11-14', owner='MW', id_='tie01')]
    by, loose = _pairs(recs, evs)
    assert not any('tie01' in v for v in by.values())
    assert [x['id'] for x in loose] == ['tie01'] and not loose[0]['guess']


def test_two_sites_named_in_one_title_both_linked():
    """'MW 이경택 관악구 서초' — 그날 두 현장, 제목에 둘 다 적힘 → 두 공사 모두."""
    recs = [_rec('G4192-MW', '2026-10-20', '2026-10-20', 'LG 스탠드', '이경택', '관악구 봉천로 408-1'),
            _rec('G4193-MW', '2026-10-20', '2026-10-20', 'LG 스탠드', '이경택', '서초구 사임당로8길 13')]
    by, _ = _pairs(recs, [_ev('MW 이경택 관악구 서초', '2026-10-20', owner='MW', id_='two01')])
    assert by.get('G4192-MW') == ['two01'] and by.get('G4193-MW') == ['two01']


def test_same_client_other_apartment_not_double_linked():
    """12-01 성실한 — 같은 거래처의 다른 아파트 두 공사. 거래처 이름만 같으면 같은 현장이 아니고, 공사 첫날·마지막 날로 가른다."""
    recs = [_rec('G4309-YG', '2026-12-07', '2026-12-28', '삼성 주거용 멀티 4마력 + 실내기 3대', '아이티', '강서구 양천로73길 6 염창현대', client='디자인성실한'),
            _rec('G4332-YG', '2026-11-26', '2026-12-14', '삼성 주거용 3마력 2대', '김종연, 아이티', '양천구 목동로29길 7 동원로데오', client='디자인성실한')]
    evs = [_ev('아이티 3 (미정) : 삼성 양천구 주거용 멀티 선배관 (성실한)', '2026-12-07', id_='s1207'),
           _ev('아이티 2(미정) : 양천구 삼성 주거용 3마력 + 실내기 2대 제품설치 (성실한)', '2026-12-14', id_='s1214'),
           _ev('아이티 3 (미정) : 삼성 양천구 주거용 멀티 제품 설치 마무리 (성실한)', '2026-12-28', id_='s1228')]
    by, _ = _pairs(recs, evs)
    assert by.get('G4309-YG') == ['s1207', 's1228'] and by.get('G4332-YG') == ['s1214']


def test_payment_day_not_work():
    """12-01 G4083-YG — '고척동 모델하우스 결재일'은 공사 일정이 아님."""
    recs = [_rec('G4083-YG', '2026-10-13', '2026-11-02', '삼성 멀티', '아이티', '부천 원미구 평천로 679')]
    by, loose = _pairs(recs, [_ev('고척동 모델하우스 결재일', '2026-10-27', id_='pay01')])
    assert not by and not loose


def test_landmark_is_region_not_site():
    """랜드마크(판교·잠실)는 지역 — 현장 이름처럼 '확실' 근거가 되지 않음."""
    recs = [_rec('B1-SJ', '2026-11-02', '2026-11-02', 'LG 천장형', '-', '성남 분당구 판교역로 1')]
    m = pc.Matcher(pc.window_projects(recs, TODAY))
    t = '판교 마무리'
    e = {'id': 'x', 'start': '2026-11-20', 'end': '2026-11-20', 'title': t, 'owner': '', 'explicit': '',
         'f': pc.feats(t), 'crew': set(), 'words': pc.place_words(t), 'rooms': set()}
    c = m.score(e, m.projects[0])
    assert '현장' not in c['why'] and not c['strong']


def test_product_kind_breaks_same_day_same_region_tie():
    """12-01 김포 — 같은 날 김포 두 공사, 천장형·벽걸이 일정은 천장형·벽걸이 공사로(스탠드 공사 아님)."""
    recs = [_rec('R4216-YG', '2026-10-30', '2026-10-30', '천장형 40평 1대 + 벽걸이 7평 1대', '-', '김포 김포한강10로133번길 107'),
            _rec('R4229-MJ', '2026-10-30', '2026-10-30', 'LG 스탠드 23평 2대', '김준연, 박정일', '김포 김포한강4로420번길 30')]
    by, _ = _pairs(recs, [_ev('아이티 2 (종연,상흔): 김포 천장형 1 벽걸이1 대 설치공사', '2026-10-30', id_='gimpo01')])
    assert by == {'R4216-YG': ['gimpo01']}


def test_district_word_not_hidden_by_not_new():
    """'수정구'의 '수정'이 마무리·수정 작업으로 읽혀 '캘린더에만 있는 일정'에서 빠지던 것, 지명이 지워지던 것."""
    assert '수정구' in pc.place_words('JW 아이티 성남 수정구 설치')
    out = _build([], [_ev('JW 아이티 성남 수정구 천장형 설치', '2026-11-27', owner='JW', id_='sj01')])
    assert [x['id'] for x in out['loose']] == ['sj01']


def test_auto_event_not_used_for_crew_question():
    """자동 일정 제목은 만들 때의 시공자 — 시트를 고친 뒤 옛 이름으로 바꾸자고 묻지 않는다."""
    recs = [_rec('G4500-MW', '2026-11-20', '2026-11-20', 'LG 스탠드 1대', '최태식', '관악구 봉천로 1')]
    evs = [_ev('MW 이경택 관악구 LG 스탠드 1대 설치', '2026-11-20', owner='MW', id_='auto01')]
    with_auto = pc.build(pc.window_projects(recs, TODAY), [dict(e) for e in evs], {}, TODAY, {'auto01': 'G4500-MW'},
                         auto_ids={'auto01'})
    assert not [i for i in with_auto['items'] if i['kind'] == 'crew']
    plain = pc.build(pc.window_projects(recs, TODAY), [dict(e) for e in evs], {}, TODAY, {'auto01': 'G4500-MW'})
    assert [i for i in plain['items'] if i['kind'] == 'crew']


def test_extra_projects_compete_but_are_not_asked():
    """창보다 앞에 시작한 공사(extra)도 짝짓기 경쟁엔 들어 — 그 일정이 창 안 공사에 잘못 붙지 않고, extra 공사는 묻지 않는다."""
    recs = [_rec('G4600-JW', '2026-11-25', '2026-11-25', 'LG 스탠드', '아이티', '용인 기흥구 동백8로 9')]
    old = pc.window_projects([_rec('G4100-JW', '2026-09-01', '2026-11-26', 'LG 스탠드', '아이티', '용인 기흥구 동백2로 11 어은목마을')],
                             TODAY, back=200)
    evs = [_ev('JW 아이티 용인 어은목마을 마무리', '2026-11-26', owner='JW', id_='old01')]
    out = pc.build(pc.window_projects(recs, TODAY), [dict(e) for e in evs], {}, TODAY, {}, extra=old)
    assert all(i['code'] != 'G4100-JW' for i in out['items'])
    assert not [i for i in out['items'] if i['code'] == 'G4600-JW' and i['kind'] == 'date']


def test_open_items_empty_end_not_treated_as_changed(db):
    """12-01 — 시트 '공사 종료'가 비어 있으면 밤 결과(종료=시작)와 다르다고 보여 질문이 모두 숨겨졌음."""
    recs = [_rec('G4178-MW', '2026-10-28', '', 'LG 천장형 40평 2대', '이경택', '용인 기흥구 예현로 41')]
    out = _build(recs, [_ev('MW 이경택 용인 LG 천장형 40평 2대 설치', '2026-10-27', owner='MW')])
    assert out['items']
    _store(db, out['items'])
    assert pc.open_items(recs)['items']


def test_projects_for_event_skips_guess():
    """둘째 판 짐작은 '이 일정의 공사'로 보이지 않음."""
    recs = [_rec('G4316-JW', '2026-11-23', '2026-11-23', '천장형', '김재광', '중구 청계천로 196')]
    ev = {'id': 'g1', 'title': '김재광 마감일정', 'start': '2026-11-25', 'end': '2026-11-25', 'owner': ''}
    by, loose = _pairs(recs, [ev])
    assert by.get('G4316-JW') == ['g1']                               # 짝짓기는 둘째 판으로 붙음
    assert pc.projects_for_event(ev, recs) == []                      # 일정 창에서는 확실한 공사로 안 보임


def test_widen_shows_events_inside_period_too():
    """12-01 R4075-SD — 기간 밖 줄만 보여 '하루로 옮긴 것'처럼 보였음. 기간 안 일정(9/30 설치)도 같이 보여 준다."""
    recs = [_rec('R4075-SD', '2026-09-30', '2026-09-30', '싱글 30평 중고 제품 설치', '김경국', '송파구 백제고분로11길 6 삼풍빌딩')]
    evs = [_ev('SD 김경국 송파 LG 중고 천2대 제품설치', '2026-09-30', owner='SD', id_='in1'),
           _ev('SD 김경국 송파 중고 제품마무리', '2026-10-01', owner='SD', id_='out1')]
    it = next(i for i in _build(recs, evs)['items'] if i['kind'] == 'date')
    labels = [r[0] for r in it['cmp']]
    assert labels == ['시트', '기간 안', '기간 밖'] and '제품설치' in it['cmp'][1][1] and '마무리' in it['cmp'][2][1]
    # 이유도 날짜로(12-01 부장님 — 이유를 같이 알려야 오해 안 함)
    assert it['why'].startswith('시트 공사일은 9/30이에요. 캘린더에는 기간 안 9/30 일정 말고도 기간 밖 10/1 일정이 있어서, 모두 담으면 9/30~10/1이에요.')


def test_date_reasons_say_which_days():
    """옮기기·채우기 질문도 어느 날 일정 때문인지 적는다."""
    recs = [_rec('R4106-SJ', '2026-09-28', '2026-09-29', '삼성 멀티', '정건우', '구로구 경인로65길 44 보미프라자')]
    it = next(i for i in _build(recs, [_ev('SJ 정건우 구로 보미프라자 제품설치', '2026-10-02', owner='SJ')])['items'] if i['kind'] == 'date')
    assert it['why'] == '시트 공사 기간은 9/28~9/29이에요. 그 안에는 캘린더 일정이 없고, 3일 떨어진 10/2에만 있어요. 공사 날짜를 옮긴 거면 10/2로 바꿔 주세요.'
    recs = [_rec('G4400-YG', '2026-11-10', '2026-11-10', '삼성 벽걸이', '-', '부천 원미구 평천로 1'),      # 날짜 빈 공사는 그 무렵 번호만 창에 듦
            _rec('G4500-MW', '', '', 'LG 스탠드', '이경택', '관악구 봉천로 1 하늘빌딩')]
    evs = [_ev('MW 이경택 하늘빌딩 선배관', '2026-11-20', owner='MW', id_='a'), _ev('MW 이경택 하늘빌딩 마무리', '2026-11-22', owner='MW', id_='b')]
    it = next(i for i in _build(recs, evs)['items'] if i['kind'] == 'date' and i['code'] == 'G4500-MW')
    assert it['why'] == '시트에 공사 날짜가 없는데, 캘린더에 이 공사 일정이 11/20·11/22에 있어요. 첫 일정부터 마지막 일정까지 11/20~11/22로 채우자는 거예요.'


# ── 화면 API ──
@pytest.fixture
def client(db, monkeypatch):
    from dashboard.blueprints.gw_checks import gw_checks_bp
    from dashboard.services import gw_schedule
    app = Flask('t')
    app.secret_key = 't'
    app.register_blueprint(gw_checks_bp)
    a = Blueprint('auth', __name__)
    a.add_url_rule('/login', 'login_page', lambda: 'login')
    app.register_blueprint(a)
    monkeypatch.setattr(gw_schedule, 'my_initial', lambda name, names=None: {'박민우': 'MW'}.get(name, ''))
    import dashboard.auth as auth
    monkeypatch.setattr(auth, '_validate_session', lambda *a, **k: None)          # 사용자 DB 계정 확인은 auth 시험이 맡음
    recs = [_rec('G4178-MW', '2026-10-28', '2026-10-28', 'LG 천장형 40평 2대', '이경택', '용인 기흥구 예현로 41')]
    import dashboard.services.project_service as ps
    monkeypatch.setattr(ps, 'get_project_records', lambda *a, **k: recs)
    _store(db, _build(recs, [_ev('MW 이경택 용인 LG 천장형 40평 2대 설치', '2026-10-27', owner='MW')])['items'])
    return app.test_client()


def test_api_list_mark_and_admin_run(client, monkeypatch):
    with client.session_transaction() as s:
        s['user'] = {'email': 'mw@itg-aircon.com', 'name': '박민우', 'permission_level': 'editor'}
    r = client.get('/api/checks')
    assert r.status_code == 200, (r.status_code, r.headers.get('Location'), r.data[:200])
    j = r.get_json()
    assert j['success'] and j['me'] == 'MW' and j['can_edit'] and not j['admin'] and len(j['items']) == 1
    it = j['items'][0]
    assert client.post('/api/checks/mark', json={'key': it['key'], 'fp': it['fp'], 'choice': 'keep'}).get_json()['success']
    assert client.get('/api/checks').get_json()['items'] == []
    assert client.post('/api/checks/mark', json={'key': it['key'], 'fp': it['fp'], 'choice': 'zap'}).status_code == 400
    r = client.post('/api/checks/mark', json={'key': 'ev|e1', 'fp': 'abc', 'choice': 'link', 'link_code': 'G9999-MW'})
    assert r.status_code == 400 and '찾지 못했어요' in r.get_json()['message']           # 없는 공사 코드로는 연결 안 됨
    assert client.post('/api/checks/mark', json={'key': 'ev|e1', 'fp': 'abc', 'choice': 'link',
                                                 'link_code': 'g4178-mw'}).get_json()['success']
    assert client.post('/api/checks/run').status_code == 403                             # 관리자만
    ran = []
    monkeypatch.setattr(pc, 'run', lambda *a, **k: ran.append(1))
    with client.session_transaction() as s:
        s['user'] = {'email': 'kiko@itg-aircon.com', 'name': '고광일', 'permission_level': 'super_admin'}
    assert client.post('/api/checks/run').get_json()['success']


def test_nav_has_checks_menu():
    from dashboard.services import groupware as gw
    nav = gw.build_nav('/checks', 'editor')
    sales = next(a for a in nav['areas'] if a['key'] == 'sales')
    assert any(i['href'] == '/checks' and i['active'] for i in sales['children'])


# ── 11-29 조용한 실패 점검 ─────────────────────────────────────────────

def test_run_keeps_last_result_when_sheet_read_fails(db, monkeypatch):
    """시트를 못 읽어 대체 파일(2줄)이 오면 '모두 맞아요'로 덮지 않고 지난 결과를 지킨 채 실패로 남긴다."""
    import dashboard.services.project_service as ps
    monkeypatch.setattr(pc, 'MIN_SHEET_ROWS', 1000)
    pc._kv_set('result', json.dumps({'items': [{'key': 'K'}], 'loose': [], 'at': '2026-11-28 01:40:00'}))
    monkeypatch.setattr(ps, 'get_project_records', lambda *a, **k: [_rec('G1-AA'), _rec('G2-BB')])
    with pytest.raises(pc.ChecksUnavailable):
        pc.run(date(2026, 11, 29))
    assert json.loads(pc._kv_get('result'))['items'] == [{'key': 'K'}]
    assert '2줄' in pc.last_error()['message']
    with pytest.raises(pc.ChecksUnavailable):                            # 화면도 '모두 맞아요' 대신 못 불러옴
        pc.open_items()


def test_estimate_download_failure_not_saved(db):
    class Files:
        def list(self, **k):
            return type('R', (), {'execute': lambda self, num_retries=0: {'files': [
                {'id': 'x1', 'name': '견적.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                 'modifiedTime': 't1'}]}})()

        def get_media(self, **k):
            def boom(num_retries=0):
                raise RuntimeError('HttpError 503')
            return type('R', (), {'execute': lambda self, num_retries=0: boom()})()
    svc = type('S', (), {'files': lambda self: Files()})()
    p = {'code': 'G1-AA', 'folder': 'f1', 'amount': 1000}
    r = pc.check_estimate(p, svc)
    assert r['status'] == 'skip' and r['failed'] == 1
    with pc._conn() as conn:                                              # '견적 엑셀이 없어요'로 굳지 않음
        assert conn.execute('SELECT 1 FROM project_check_est WHERE code=?', ('G1-AA',)).fetchone() is None


def test_quote_title_split_cells_does_not_crash():
    """'견적'·'명'이 다른 칸에 나뉜 견적서 — 예전엔 StopIteration 으로 밤 작업 전체가 멈췄음."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(['견적', '명', ':', '가나 냉난방기 설치'])
    ws.append(['품명', '규격', '수량', '단가', '금액'])
    pc.quotes_in(wb)                                                     # 예외 없이


def test_linked_event_outside_window_stays_visible(db):
    """범위 밖 공사에 이은 일정은 붙지 않으니 '캘린더에만 있는 일정'에 남겨 둔다(예전엔 숨어 사라졌음)."""
    recs = [_rec('G4178-MW', '2026-10-28', '2026-10-28', 'LG 천장형 40평 2대', '이경택', '용인 기흥구 예현로 41')]
    projects = pc.window_projects(recs, date(2026, 11, 1))
    ev = _ev('부산 해운대 상가 벽걸이 1대 설치', '2026-11-02', id_='e9')
    out = pc.build(projects, [ev], {}, date(2026, 11, 1), {'e9': 'G1000-AA'})
    x = next(l for l in out['loose'] if l['id'] == 'e9')
    assert x['link_out'] == 'G1000-AA'
    pc._kv_set('result', json.dumps(dict(out, at='2026-11-01 01:40:00'), ensure_ascii=False))
    pc.mark(x['key'], x['fp'], 'link', '박민우', link_code='G1000-AA')
    assert any(l['id'] == 'e9' for l in pc.open_items(recs)['loose'])


def test_admin_run_says_already_running(client, monkeypatch):
    with client.session_transaction() as s:
        s['user'] = {'email': 'boss@example.com', 'name': '관리자', 'permission_level': 'super_admin'}
    monkeypatch.setattr(pc, 'running', lambda: True)
    r = client.post('/api/checks/run')
    assert r.status_code == 409 and '이미' in r.get_json()['message']


def test_link_code_check_failure_blocks(client, monkeypatch):
    import dashboard.services.project_service as ps

    def boom(*a, **k):
        raise RuntimeError('502')
    monkeypatch.setattr(ps, 'get_project_records', boom)
    with client.session_transaction() as s:
        s['user'] = {'email': 'staff@example.com', 'name': '박민우', 'permission_level': 'editor'}
    r = client.post('/api/checks/mark', json={'key': 'ev|e1', 'fp': 'abc', 'choice': 'link', 'link_code': 'G4178-MW'})
    assert r.status_code == 503


# ── 폴더 밖 견적 찾기·회사 주소(11-29) ──
def test_addr_key_and_match_ignore_spaces_and_longer_numbers():
    k = pc.addr_key('강남구 도산대로67길 7 파크빌딩 4층')
    assert k == ('도산대로67길', '7')
    assert pc.addr_match('거래처 (YM) 강남구 도산대로 67길 7 ,4F 청담유니크클리닉.xlsx', k)
    assert not pc.addr_match('강남구 도산대로67길 72 다른빌딩.xlsx', k)
    assert not pc.addr_match('강남구 도산대로67길 7-1 다른빌딩.xlsx', k)
    assert pc.addr_key('김포 걸포로 134-84') == ('걸포로', '134-84')


def test_company_address_used_sales_skipped(db):
    p = pc.window_projects([_rec('G4208-MJ', '2026-11-03', '2026-11-03', 'LG 10마력 실외기 + 실내기 3대 중고 판매', '-',
                                 '김포 걸포로 134-84')], TODAY)[0]
    assert pc.check_estimate(p, svc=None) == {'status': 'skip', 'why': 'company'}
    assert pc.cal_items(p, [], TODAY) == []


# ── 리드 연결 (11-29 사후 점검과 같은 규칙, 화면을 열 때마다 새로 맞춤) ──
def _lead_case():
    from datetime import date as _d, timedelta
    conf = (_d.today() - timedelta(days=5)).isoformat()
    visit = (_d.today() - timedelta(days=12)).strftime('%Y.%m.%d')
    rec = dict(_rec('G4400-YG', conf, conf, 'LG 천장형 2대', '-', '서울 강남구 테헤란로 123 3층'),
               **{'공사 확정': conf, 'Lead No': '', '발주처 연락처': '010-1234-5678', '사업자명': '한빛상사', '유입 구분': '홈페이지'})
    lead = {'리드 No': 'L-04500', '상태': '방문 완료', '방문 예정일': visit, '상담 시간': '', '고객 연락처': '01012345678',
            '방문 주소': '강남구 테헤란로 123', '고객명': '한빛상사', '플랫폼': '홈페이지', '영업 담당자': 'YG'}
    return rec, lead


def test_lead_item_asks_and_links(db):
    rec, lead = _lead_case()
    LEADS.append(lead)
    _store(db, [])
    items = pc.open_items([rec])['items']
    assert [i['kind'] for i in items] == ['lead']
    it = items[0]
    assert it['owner'] == 'YG' and it['lead'] == 'L-04500' and it['action'] == {'type': 'set', 'fields': {'Lead No': 'L-04500'}}
    assert it['q'] == '리드 번호가 비어 있어요' and '연락처·주소·이름이 이 방문 리드와 같아요' in it['why']
    assert it['keep'] == '다른 현장이에요' and it['sheet'] == {'Lead No': ''}
    # 연결하고 나면(리드 번호가 들어가면) 바로 사라짐
    assert pc.open_items([dict(rec, **{'Lead No': 'L-04500'})])['items'] == []


def test_lead_item_other_site_hides_and_feeds_postcheck(db):
    from dashboard.services import lead_link_postcheck as lp
    rec, lead = _lead_case()
    LEADS.append(lead)
    _store(db, [])
    it = pc.open_items([rec])['items'][0]
    with pytest.raises(ValueError):
        pc.mark(it['key'], it['fp'], 'keep', '나')                                     # 어느 리드인지 없으면 안 받음
    pc.mark(it['key'], it['fp'], 'keep', '나', link_code='L-04500')                      # '다른 현장이에요'
    assert pc.open_items([rec])['items'] == []
    assert 'L-04500' in lp.load_dismissed(db.db_path)                                    # 사후 점검 DM 에서도 빠짐
    pc.unmark(it['key'])                                                                 # 되돌리기
    assert 'L-04500' not in lp.load_dismissed(db.db_path)
    assert pc.open_items([rec])['items']


def test_lead_items_skip_when_leads_unreadable(db):
    rec, _ = _lead_case()
    _store(db, [])
    assert pc.open_items([rec])['items'] == []                                           # 리드 0건 = 못 읽음 → 묻지 않음


def test_projects_for_event_finds_sure_project_only(monkeypatch):
    monkeypatch.setattr(pc, '_marks', lambda: {})
    recs = [{'프로젝트 코드': 'G4311-TH', '현장 주소': '경기 용인시 기흥구 시험로 1 A53호', '공사 내용': '급기 덕트 설치',
             '시공자': '우성덕트', '공사 시작': '2026-12-03', '공사 종료': '2026-12-14', '거래처명': '시험상사'},
            {'프로젝트 코드': 'G4312-MJ', '현장 주소': '경기 의정부시 시험로 2', '공사 내용': '삼성 스탠드 2대 설치',
             '시공자': '이경택', '공사 시작': '2026-11-29', '공사 종료': ''}]
    got = pc.projects_for_event({'id': 'x', 'title': 'TH 우성덕트 용인 A53,A54호 급기 설치', 'start': '2026-12-03',
                                 'end': '2026-12-14', 'owner': 'TH'}, recs)
    assert [c for c, _ in got] == ['G4311-TH']
    assert pc.projects_for_event({'id': 'y', 'title': '고척동 모델하우스 결재일', 'start': '2026-12-03', 'owner': 'YG'}, recs) == []
    assert pc.projects_for_event({'id': 'z', 'title': 'x', 'start': ''}, recs) == []


def test_py_one_apart_is_same_machine():
    # 30평·31평 — 제조사마다 표기만 조금 다른 같은 기계(11-30 부장님)
    assert pc.compare_est({'brand': set(), 'py': {'30'}, 'units': None}, {'brand': set(), 'py': {'31'}, 'units': None}) == []
    assert pc.compare_est({'brand': set(), 'py': {'18'}, 'units': None}, {'brand': set(), 'py': {'23'}, 'units': None}) == ['평형']


def test_crew_question_says_who_and_when():
    """시공자 질문 — 어느 날 일정에 누가 적혀 있는지 이유로, 빈칸이면 '비워 두기', 근거 이름은 hl(12-01 부장님)."""
    recs = [_rec('G4500-MW', '2026-11-20', '2026-11-20', 'LG 스탠드 1대', '-', '관악구 봉천로 1')]
    evs = [_ev('MW 남진열 : 관악구 : 스탠드 선배관 작업', '2026-11-20', owner='MW', id_='e1')]
    it = next(i for i in pc.build(pc.window_projects(recs, TODAY), evs, {}, TODAY, {'e1': 'G4500-MW'})['items'] if i['kind'] == 'crew')
    assert it['why'].startswith('시트 시공자 칸이 비어 있는데, 11/20 캘린더 일정 제목에 시공팀이 남진열로 적혀 있어요. 시공자 칸은 시공팀 정산에 써요.')
    assert it['why'].endswith(' 캘린더 일정은 이것 하나예요. 다른 공정을 맡은 시공팀이 있으면 ‘다른 시공자로 고치기’에서 같이 적어 주세요.')
    assert it['keep'] == '비워 두기' and it['hl'] == ['남진열']
    # 시트에 다른 팀 — '시트가 맞아요', 일정 두 개면 하나뿐이라는 말 없음
    recs = [_rec('G4500-MW', '2026-11-20', '2026-11-21', 'LG 스탠드 1대', '이경택', '관악구 봉천로 1')]
    evs = [_ev('MW 남진열 관악구 선배관', '2026-11-20', owner='MW', id_='e1'), _ev('MW 남진열 관악구 마무리', '2026-11-21', owner='MW', id_='e2')]
    it = next(i for i in pc.build(pc.window_projects(recs, TODAY), evs, {}, TODAY, {'e1': 'G4500-MW', 'e2': 'G4500-MW'})['items'] if i['kind'] == 'crew')
    assert it['why'] == '시트 시공자는 이경택인데, 11/20·11/21 캘린더 일정 제목에는 시공팀이 남진열로 적혀 있어요. 시공자 칸은 시공팀 정산에 써요.'
    assert it['keep'] == '시트가 맞아요'


def test_leads_for_checks_keeps_and_refreshes_in_background(monkeypatch):
    """공사 대조가 리드 5천여 행을 매번 새로 읽어 느렸음(12-01) — 5분 안은 그대로, 오래되면 들고 있는 것을 바로 쓰고 뒤에서 받음."""
    import time
    import dashboard.services.lead_service as ls
    calls = []
    monkeypatch.setattr(ls, 'get_lead_records', lambda *a, **k: calls.append(1) or [{'리드 No': f'L-{len(calls)}'}])
    monkeypatch.setattr(pc, '_lead_cache', {'at': 0.0, 'v': None, 'busy': False})
    assert pc._leads_for_checks() == [{'리드 No': 'L-1'}] and len(calls) == 1      # 처음 — 기다려서 받음
    assert pc._leads_for_checks() == [{'리드 No': 'L-1'}] and len(calls) == 1      # 5분 안 — 다시 안 읽음
    pc._lead_cache['at'] = time.monotonic() - pc._LEAD_TTL - 1
    assert pc._leads_for_checks() == [{'리드 No': 'L-1'}]                          # 오래됨 — 들고 있던 것을 바로
    for _ in range(50):
        if len(calls) == 2 and not pc._lead_cache['busy']:
            break
        time.sleep(0.02)
    assert len(calls) == 2 and pc._leads_for_checks() == [{'리드 No': 'L-2'}]      # 뒤에서 새로 받음
    monkeypatch.setattr(ls, 'get_lead_records', lambda *a, **k: [])
    pc._lead_cache['at'] = 0.0
    assert pc._leads_for_checks() == [{'리드 No': 'L-2'}]                          # 30분 넘었는데 못 읽으면 들고 있던 것
