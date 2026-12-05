"""공고문 실적 '참가 조건' → 분류 반영(2026-12-05, 부장님: 실적 신고 전이라 납품 실적이 조건이면 못 들어감).

실적이 참가 자격으로 적힌 공고만 '입찰 불가능'. 적격심사 '평가 항목'(배점)으로 나오는 실적은 점수일 뿐이라 막지 않는다.
시공·설치 실적만 조건이면 민간 실적으로 될 수도 있어 막지 않고 '실적 조건 확인 필요'로 표시. 문구는 12-05 운영 공고문 실측."""
import pytest

from dashboard.services import g2b_bids as g
from dashboard.services import g2b_notice as n
from test_g2b_bids import MECH, _fake_api, _item, db  # noqa: F401  (db 픽스처 재사용)

# 실측 — 참가 조건(축산 ICT 물품 공고 2건)
GOODS_REQ = ('○ 입찰공고일 기준 최근 3년 이내에 가금(산란계·육계) 사육시설에 환기설비, 냉난방설비 또는 환경제어설비를 '
             '단일 계약으로 금1억9천만원(부가가치세 포함) 이상 납품·설치한 실적이 있는 자 '
             '(「지방자치단체를 당사자로 하는 계약에 관한 법률 시행령」 제20조제1항에 따른 실적 제한)')
LIMITED = '계약방법 · 제한경쟁(납품실적·물품분류 제한), 총액'
# 실측 — 참가 조건이지만 시공·설치 실적(공사 공고 2건)
BUILD_REQ = '나. 공고일 기준 최근 3년 이내 상업. 업무용 빌딩 또는 공장의 냉난방기 (수냉식 에어컨 포함) 설치, 교체 단일 실적 2천만원 이상 보유 업체'
BUILD_REQ2 = ('- 마. 공고일 기준 최근 2년간 3억원 이상의 (2024년 11월부터 입찰 공고일까지) 대학 및 교육연구 시설, 관공서에 '
              '냉난방기 교체 및 설치공사 실적이 있는 업체(실적확인가능서류 제출)')
# 실측 — 적격심사 평가 항목(물품 적격심사 공고 대부분)
EVAL_LINES = '\n'.join([
    '* 이행실적 심사기준',
    '▸ 심사항목: 입찰공고일 기준 최근 5년 이내 이행실적(실적누계금액)(소기업 또는 소상공인, 창업기업은 최근 7년 이내)',
    '▸ 평가요소: 실적금액[이행실적(부가가치세 포함)/추정가격]',
    '▸ ‘전기히트펌프’ 또는 ‘히트펌프용실내기’를 납품한 실적으로 물품이행실적 증명서상에 동등이상의 물품에 대한 내용이 확인되어야 합니다.',
    '※ 실적에 대한 입증책임은 적격심사 대상자에게 있고 실적 확인이 어려운 경우에는 그 실적을 평가에서 제외합니다.',
    '◦ 본 계약은 물품 계약이므로 물품납품이행능력 심사분야에서 물품계약의 납품 실적만 인정되며, 공사계약의 물품 납품실적은 인정되지 않습니다.',
    '1) 계약목적물과 동등이상 물품 (30점) · 전기히트펌프 · 실적금액 [이행실적(부가세제외)/추정가격]',
])
NOT_APPLIED = '○ 지역 제한, 업종 제한, 납품실적 제한 및 공동수급은 적용하지 아니함'


def _perf(text):
    return n.flags_of(text)


def _seed(monkeypatch, *nos, **kw):
    items = [_item(no, ntceSpecFileNm1='★ 공고문.hwpx', **kw) for no in nos]
    _fake_api(monkeypatch, items, {no: (['경기도'], [[MECH]]) for no in nos})
    g.collect(days=7)
    g.save_profile({'credit_grade': 'B+', 'licenses': MECH}, 't')


def _rules(no):
    import json
    with g._conn() as conn:
        cat, ex = conn.execute('SELECT category, excl_rules FROM g2b_bids WHERE bid_no=?', (no,)).fetchone()
    return cat, json.loads(ex)


# ── 조건 문구와 평가 항목 문구 가르기 ──
def test_goods_requirement_blocks():
    for text in (GOODS_REQ, LIMITED, '3. 입찰참가자격\n' + LIMITED + '\n' + GOODS_REQ + '\n' + EVAL_LINES):
        fl = _perf(text)
        assert n.perf_verdict(fl) == 'block', text[:30]
        req = [f for f in fl if f['key'] == 'perf_req'][0]
        assert req['level'] == 'warn' and req['lines'] and all('평가' not in ln for ln in req['lines'])
        assert not [f for f in fl if f['key'] == 'perf']   # 조건 줄이 있으면 '실적 관련 문구'(평가 항목 줄)는 겹쳐 보이지 않게


def test_evaluation_items_never_block():
    fl = _perf(EVAL_LINES)
    assert n.perf_verdict(fl) == ''                        # 실적이 없으면 점수가 낮을 뿐 참가는 됨
    assert [f['label'] for f in fl if f['key'] == 'perf'] == ['실적 관련 문구']   # '실적 조건'이라 부르지 않음
    assert n.perf_verdict(_perf('이행실적이 있는 자는 평가 시 가산합니다.')) == ''


def test_not_applied_wording_is_not_a_requirement():
    assert n.perf_verdict(_perf(NOT_APPLIED)) == ''
    assert n.perf_verdict(_perf('납품실적 제한은 없음')) == ''


def test_build_only_requirement_asks_a_person():
    assert n.perf_verdict(_perf(BUILD_REQ)) == 'check'     # 민간 공사 세금계산서로 될 수도 → 막지 않고 확인 필요
    assert n.perf_verdict(_perf(BUILD_REQ2)) == 'check'
    assert n.perf_verdict(_perf(BUILD_REQ + '\n' + GOODS_REQ)) == 'block'   # 납품 실적 조건이 하나라도 있으면 불가


def test_verdict_reapplies_rules_to_saved_lines():
    assert n.perf_verdict(None) == '' and n.perf_verdict([]) == ''
    assert n.perf_verdict([{'key': 'perf_req', 'line': GOODS_REQ}]) == 'block'          # lines 없는 저장분도
    assert n.perf_verdict([{'key': 'perf_req', 'lines': ['이행실적 심사기준 배점 30점']}]) == ''   # 지금 규칙에 안 맞는 줄은 무시
    assert n.perf_verdict([{'key': 'perf', 'line': GOODS_REQ}]) == ''                   # 다른 칸은 보지 않음


# ── 제외 규칙(규칙별 코드) — 분류와 섞지 않는다(12-05 부장님: 규칙 목록 + 체크박스) ──
DELIVERY = {'code': 'delivery_record', 'why': '납품 실적이 참가 조건 — 공고문 기준'}


def test_rules_are_kept_per_code_not_merged_into_category():
    args = (_item(), ['경기도'], [[MECH]], [MECH], [])
    req = [{'key': 'perf_req', 'lines': [GOODS_REQ]}]
    c = g.classify(*args, req, 'B+')
    assert c['category'] == g.ELIGIBLE and c['reason'] == '' and c['rules'] == [DELIVERY]
    assert g.classify(*args, req, '')['rules'] == [DELIVERY]                      # 등급을 몰라도 실적 조건은 따짐
    assert g.classify(*args, [{'key': 'perf_req', 'lines': [BUILD_REQ]}], 'B+')['rules'] == []
    c = g.classify(_item(arsltCmptYn='Y'), ['경기도'], [[MECH]], [MECH], [], req, 'B+')
    assert c['reason'] == '실적제한 있음' and c['rules'] == []                     # 공사 API 실적제한과 겹쳐 쓰지 않음
    c = g.classify(*args, req + [{'key': 'credit', 'line': '신용평가등급 BB0 이상'}], 'B+')
    assert [x['code'] for x in c['rules']] == ['credit_rating', 'delivery_record']   # 두 규칙을 따로
    assert [code for code, _ in g.EXCL_RULES] == ['credit_rating', 'delivery_record']


def test_goods_api_document_date_is_delivery_rule_even_unread():
    it = _item(arsltApplDocRcptDt='2026-12-09 10:00:00', bidNtceNm='냉난방기 구매 및 설치')
    it['_kind'] = '물품'
    c = g.classify(it, ['경기도'], [[MECH]], [MECH], [])
    assert c['category'] == g.ELIGIBLE and c['rules'] == [
        {'code': 'delivery_record', 'why': '납품 실적 제한 — 나라장터 공고 정보 기준'}]
    assert g.hard_reason(it) == ''
    it['_kind'] = '공사'
    assert g.classify(it, ['경기도'], [[MECH]], [MECH], [])['rules'] == []


def test_reading_notice_moves_bid_and_unread_stays_marked(db, monkeypatch):
    _seed(monkeypatch, 'N1', 'N2', 'N3', 'N4')
    n._save('N1', 'ok', '', 'f', {'flags': _perf(GOODS_REQ)})
    n._save('N2', 'ok', '', 'f', {'flags': _perf(EVAL_LINES)})
    n._save('N3', 'ok', '', 'f', {'flags': _perf(BUILD_REQ)})
    # N4 = 아직 못 읽음
    assert _rules('N1') == (g.ELIGIBLE, [DELIVERY])
    blocked = g.list_bids(g.BLOCKED)['items']                                   # 기본값(모두 켬) = 불가 탭에 사유와 함께
    assert [x['bid_no'] for x in blocked] == ['N1']
    assert blocked[0]['rules'] == [{**DELIVERY, 'label': '납품 실적 조건'}]
    assert blocked[0]['notice']['perf'] == 'block' and blocked[0]['notice']['flags'][0]['ok'] is False
    state = {x['bid_no']: x['notice_state'] for x in g.list_bids()['items']}
    assert state == {'N2': 'ok', 'N3': 'check', 'N4': 'pending'}
    j = g.list_bids()
    assert j['rules'] == [{'code': 'credit_rating', 'label': '신용등급 미달', 'count': 0, 'on': True},
                          {'code': 'delivery_record', 'label': '납품 실적 조건', 'count': 1, 'on': True}]
    assert j['counts']['eligible'] == 3 and j['counts']['blocked'] == 1
    # 납품 실적 규칙만 끄면 N1 이 입찰 가능 쪽으로(판정은 그대로), 신용등급 규칙만 켜 둠
    off = g.list_bids(hide=['credit_rating'])
    assert sorted(x['bid_no'] for x in off['items']) == ['N1', 'N2', 'N3', 'N4']
    assert off['counts'] == {'eligible': 4, 'blocked': 0, 'license_only': 0}
    assert [r['on'] for r in off['rules']] == [True, False]
    assert g.list_bids(hide=['모르는규칙'])['counts']['eligible'] == 4            # 모르는 코드는 무시
    n3 = [x for x in j['items'] if x['bid_no'] == 'N3'][0]
    assert n3['notice']['perf'] == 'check' and n3['notice']['flags'][0]['ok'] is None


def test_digest_names_what_to_check(db, monkeypatch):
    sent = []
    monkeypatch.setattr(g, '_post_slack', lambda ch, text: sent.append(text) or True)
    _seed(monkeypatch, 'N1', 'N2')
    n._save('N1', 'ok', '', 'f', {'flags': _perf(GOODS_REQ)})                   # 불가 → 알림에서 빠짐
    n._save('N2', 'ok', '', 'f', {'flags': _perf(BUILD_REQ)})
    r = g.send_morning_digest(force=True)
    assert r['sent'] is True and r['eligible'] == 1
    assert '실적 조건 확인 필요 — 참가 자격에 시공·설치 실적 조건이 있어요' in sent[0]
    assert '신용평가등급 확인 필요' not in sent[0]


def test_digest_line_for_both_checks():
    line = g._unread_line({'_notice': 'check', '_check': ['신용평가등급', '실적 조건']})
    assert '신용평가등급·실적 조건 확인 필요' in line
    assert '신용평가등급 확인 필요' in g._unread_line({'_notice': 'check'})       # 옛 값(까닭 없음)은 지금처럼


def test_old_readings_get_read_again_for_the_new_rule():
    assert n.PARSER_VER >= 3    # 12-04 판(2)으로 읽은 마감 전 공고문은 run_pending 이 다시 읽어 실적 조건을 찾는다


def test_old_parser_reading_is_not_shown_as_checked(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': []})
    assert g.list_bids()['items'][0]['notice_state'] == 'ok'
    with g._conn() as conn:
        conn.execute('UPDATE g2b_notice SET ver=2')                              # 12-04 판으로 읽어 둔 것
    it = g.list_bids()['items'][0]
    assert it['notice_state'] == 'pending' and it['notice']['stale'] is True     # 다시 읽기 전엔 '확인 전'


def test_rule_hit_bids_stay_out_of_dm_and_home_until_reread_clears(db, monkeypatch):
    sent = []
    monkeypatch.setattr(g, '_post_slack', lambda ch, text: sent.append(text) or True)
    _seed(monkeypatch, 'N1', 'N2')
    n._save('N1', 'ok', '', 'f', {'flags': _perf(GOODS_REQ)})
    assert g.home_summary()[0] == 1                                               # 홈 건수도 기본값(모두 켬) 기준
    assert g.send_morning_digest(force=True)['eligible'] == 1
    with g._conn() as conn:
        assert conn.execute("SELECT notified_at FROM g2b_bids WHERE bid_no='N1'").fetchone()[0] == ''   # 알렸다고 표시 안 함
    n._save('N1', 'fail', '다시 읽기 실패')                                          # 다시 읽기 실패로는 풀리지 않음
    assert _rules('N1')[1] == [DELIVERY] and g.home_summary()[0] == 1
    n._save('N1', 'ok', '', 'f', {'flags': []})                                     # 공고문을 다시 읽어 조건이 없어지면 그때 처음 알림
    assert g.send_morning_digest(force=True)['eligible'] == 1 and len(sent) == 2


# ── 이미 읽은 공고문을 다시 읽다 실패해도 옛 내용(규칙)을 지우지 않는다(12-06 검수) ──
def _old_ok(monkeypatch, flags):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', '공고문.hwpx', {'flags': flags, 'sections': [{'title': '참가자격', 'lines': ['x']}]})
    with g._conn() as conn:
        conn.execute('UPDATE g2b_notice SET ver=2')                              # 옛 판으로 읽어 둔 것 → 다시 읽기 대상


CREDIT_LOW = [{'key': 'credit', 'level': 'warn', 'label': '신용평가등급 기준', 'line': '신용평가등급 BB0 이상'}]


@pytest.mark.parametrize('how', ['download', 'convert', 'no_section'])
@pytest.mark.parametrize('flags,code', [(None, 'delivery_record'), (CREDIT_LOW, 'credit_rating')])
def test_failed_reread_keeps_old_reading_and_rules(db, monkeypatch, how, flags, code):
    from dashboard.services import doc_viewer
    _old_ok(monkeypatch, flags if flags is not None else _perf(GOODS_REQ))
    assert [r['code'] for r in _rules('N1')[1]] == [code]
    if how == 'download':
        def boom(url):
            raise RuntimeError('파일을 받지 못했어요(응답 500).')
        monkeypatch.setattr(n, '_download', boom)
    else:
        monkeypatch.setattr(n, '_download', lambda url: b'data')
        if how == 'convert':
            def bad(data, ext):
                raise doc_viewer.DocConvertError('깨진 파일')
            monkeypatch.setattr(doc_viewer, 'convert_to_markdown', bad)
        else:
            monkeypatch.setattr(doc_viewer, 'convert_to_markdown', lambda data, ext: '관계없는 글')
    v = n.read_notice('N1')
    assert v['status'] == 'ok' and v['reread_error'] and v['flags']              # 전에 읽은 내용 + 실패 사유
    with g._conn() as conn:
        st, fl, ver = conn.execute('SELECT status, flags, ver FROM g2b_notice WHERE bid_no=?', ('N1',)).fetchone()
    assert st == 'ok' and fl != '[]' and ver == 2                                 # 덮지 않음(다음에 다시 읽기 대상 유지)
    assert [r['code'] for r in _rules('N1')[1]] == [code]
    assert g.list_bids()['counts']['eligible'] == 0 and g.home_summary()[0] == 0  # 입찰 가능·홈 건수에 섞이지 않음


def test_failed_reread_is_not_retried_every_run(db, monkeypatch):
    _old_ok(monkeypatch, _perf(GOODS_REQ))
    calls = []

    def boom(url):
        calls.append(url)
        raise RuntimeError('파일을 받지 못했어요(응답 500).')
    monkeypatch.setattr(n, '_download', boom)
    monkeypatch.setattr(n, '_reread_failed', {})
    n.run_pending()
    n.run_pending()
    assert len(calls) == 1                                                        # 하루 안에는 다시 받지 않음


def test_first_read_failure_still_saved_as_fail(db, monkeypatch):
    _seed(monkeypatch, 'N1')

    def boom(url):
        raise RuntimeError('파일을 받지 못했어요(응답 500).')
    monkeypatch.setattr(n, '_download', boom)
    v = n.read_notice('N1')
    assert v['status'] == 'fail' and 'reread_error' not in v                     # 처음 읽는 공고는 그대로 실패로 저장


def test_cut_long_line_and_tricky_wording():
    long = '가' * 330 + ' 납품실적이 있는 자'
    fl = n.flags_of(long)
    assert n.perf_verdict(fl) == 'block' and '납품실적이 있는 자' in fl[0]['line']   # 앞에서 잘라 조건이 사라지지 않게
    for t in ('1. 신용평가등급 BB- 이상 2. 납품실적이 있는 자', '지역제한 없음 · 납품실적이 있는 업체', '납품한 실적이 1건 이상인 자'):
        assert n.perf_verdict(n.flags_of(t)) == 'block', t
    for t in ('실적제한을 하지 않습니다', '실적제한 여부 · 아니오', '실적제한 · 미적용',
              '실적제한 경쟁입찰에 참가하려는 자는 실적증명서를 제출'):   # 부정·입찰유의서 일반 안내
        assert n.perf_verdict(n.flags_of(t)) == '', t
    for t in ('시공실적이 있는 자로서 계약이행 능력', '공사 시공실적이 있는 자 (공급가액 기준)', '실적을 보유하고 있는 업체'):
        assert n.perf_verdict(n.flags_of(t)) == 'check', t


def test_list_api_takes_rules_turned_off(db, monkeypatch):
    """화면은 끈 규칙(off=)을 보낸다 — 새로 생긴 규칙은 기본으로 켜지게. 값이 없으면 모두 켬."""
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': _perf(GOODS_REQ)})
    from flask import Flask
    from dashboard.blueprints import gw_bids as bp
    view = bp.api_list
    while hasattr(view, '__wrapped__'):
        view = view.__wrapped__
    app = Flask(__name__)
    for qs, eligible, blocked in (('', 0, 1), ('off=', 0, 1), ('off=delivery_record', 1, 0),
                                  ('off=delivery_record,credit_rating', 1, 0), ('hide=', 1, 0), ('hide=delivery_record', 0, 1)):
        with app.test_request_context('/api/bids?' + qs):
            j = view().get_json()
        assert (j['counts']['eligible'], j['counts']['blocked']) == (eligible, blocked), qs
