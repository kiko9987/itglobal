"""공고문 신용등급 기준 → 분류 반영(2026-12-04, SB 문의).

공고문에 적힌 'OO 이상' 기준이 우리 등급보다 높으면 '입찰 불가능'으로, 공고문을 못 읽은 공고는
'입찰 가능'에 두되 '공고문 확인 전'으로 보이게. 아침 DM 도 같은 분류를 따른다."""
from dashboard.services import g2b_bids as g
from dashboard.services import g2b_notice as n
from test_g2b_bids import MECH, _fake_api, _item, db  # noqa: F401  (db 픽스처 재사용)

CREDIT_LOW = [{'key': 'credit', 'level': 'warn', 'label': '신용평가등급 기준', 'line': '마. 기업신용평가등급확인서 1부.(BB0 이상)'}]


def _seed(monkeypatch, *nos, grade='B+', **kw):
    items = [_item(no, ntceSpecFileNm1='★ 공고문.hwpx', **kw) for no in nos]
    _fake_api(monkeypatch, items, {no: (['경기도'], [[MECH]]) for no in nos})
    g.collect(days=7)
    g.save_profile({'credit_grade': grade, 'licenses': MECH}, 't')


def _cat(no):
    """(기본값 = 모든 제외 규칙을 켠 화면에서의 분류, 사유). 12-05 부터 공고문 사유는 excl_rules 에 따로 있다."""
    import json
    with g._conn() as conn:
        cat, reason, ex = conn.execute('SELECT category, reason, excl_rules FROM g2b_bids WHERE bid_no=?', (no,)).fetchone()
    whys = [x['why'] for x in json.loads(ex)]
    return (g.OTHER if cat == g.ELIGIBLE and whys else cat), ' · '.join(x for x in [reason] + whys if x)


# ── 등급 읽기 ──
def test_grade_with_quotes_and_brackets_is_read():
    assert n.credit_check("신용평가등급이 'BB-' 이상인 업체", 'B+') is False      # 12-04 실측 — 따옴표 때문에 못 읽던 줄
    assert n.credit_check('기업신용평가등급(공공기관용)은“BB0”이상이어야 한다.', 'B+') is False
    assert n.credit_check('확인서 1부.(BB0 이상)', 'BB0') is True
    assert n.credit_check('KSB 이상의 규격', 'B+') is None                        # 영문 낱말 끝의 B 는 등급이 아님


def test_several_grades_in_one_line_need_all_to_agree():
    line = '회사채 BB+ 이상 또는 기업신용평가 B0 이상'
    assert n.credit_check(line, 'B+') is None            # 하나는 넘고 하나는 못 넘음 → 판단 안 함
    assert n.credit_check(line, 'B-') is False
    assert n.credit_check(line, 'BBB0') is True
    assert n.credit_block([{'key': 'credit', 'line': line}], 'B+') == ''
    assert n.credit_block([{'key': 'credit', 'line': line}], 'B-') == '신용평가등급 B0 이상(우리 B-)'


def test_score_table_row_never_blocks():
    flags = [{'key': 'credit', 'line': '신용평가등급 A- 이상 · 30.0점'}]
    assert n.credit_block(flags, 'B+') == ''             # 배점표는 점수일 뿐 참가 기준이 아님
    assert n.credit_block(CREDIT_LOW, 'B+') == '신용평가등급 BB0 이상(우리 B+)'
    assert n.credit_block(CREDIT_LOW, 'BB0') == '' and n.credit_block(CREDIT_LOW, '') == ''
    assert n.credit_block(None, 'B+') == '' and n.credit_block([{'key': 'perf', 'line': 'BB0 이상'}], 'B+') == ''


def test_classify_adds_credit_reason_only_with_flags_and_grade():
    args = (_item(), ['경기도'], [[MECH]], [MECH], [])
    assert g.classify(*args)['rules'] == []
    assert g.classify(*args, CREDIT_LOW, '')['rules'] == []                     # 우리 등급을 모르면 막지 않음
    c = g.classify(*args, CREDIT_LOW, 'B+')                                        # 12-05: 분류는 그대로, 규칙 코드로 따로
    assert c['category'] == g.ELIGIBLE and c['reason'] == ''
    assert c['rules'] == [{'code': 'credit_rating', 'why': '신용평가등급 BB0 이상(우리 B+) — 공고문 기준'}]
    c = g.classify(_item(arsltCmptYn='Y'), ['경기도'], [[MECH]], [MECH], [], CREDIT_LOW, 'B+')
    assert c['reason'] == '실적제한 있음' and [x['code'] for x in c['rules']] == ['credit_rating']


# ── 공고문을 읽으면 분류가 바뀐다 ──
def test_reading_notice_moves_bid_to_blocked_with_reason(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    assert _cat('N1')[0] == g.ELIGIBLE
    assert g.list_bids()['items'][0]['notice_state'] == 'pending'               # 아직 안 읽음 = 확인 전
    n._save('N1', 'ok', '', '공고문.hwpx', {'flags': CREDIT_LOW, 'sections': []})
    assert _cat('N1') == (g.OTHER, '신용평가등급 BB0 이상(우리 B+) — 공고문 기준')
    assert g.list_bids()['items'] == []
    blocked = g.list_bids(g.BLOCKED)['items']                                    # 숨기지 않고 사유와 함께 계속 보임
    assert [x['bid_no'] for x in blocked] == ['N1'] and 'BB0 이상' in blocked[0]['rules'][0]['why']
    assert [x['bid_no'] for x in g.list_bids(hide=[])['items']] == ['N1']         # 규칙을 끄면 입찰 가능 쪽에(사유 그대로)
    assert g.list_bids(g.BLOCKED, hide=[])['items'] == []
    v = g.get_view('N1')
    assert v['rules'][0]['code'] == 'credit_rating' and v['notice']['flags'][0]['ok'] is False and v['notice_state'] == 'ok'
    assert g.get_view('없음') is None


def test_unread_or_failed_notice_stays_eligible_but_marked(db, monkeypatch):
    _seed(monkeypatch, 'N1', 'N2', 'N3')
    n._save('N1', 'fail', '공고문을 받지 못했어요.')
    n._save('N2', 'none', '첨부 중 공고문을 찾지 못했어요.')
    n._save('N3', 'ok', '', '공고문.hwpx', {'flags': [], 'sections': []})
    state = {x['bid_no']: (x['category'], x['notice_state']) for x in g.list_bids()['items']}
    assert state == {'N1': (g.ELIGIBLE, 'fail'), 'N2': (g.ELIGIBLE, 'none'), 'N3': (g.ELIGIBLE, 'ok')}


def test_notice_state_by_source_and_files():
    assert g.notice_state('나라장터', None) == 'pending'
    assert g.notice_state('나라장터', None, has_files=False) == 'none'          # 첨부가 없으면 자동으로 읽을 일이 없음
    assert g.notice_state('', 'ok') == 'ok' and g.notice_state('나라장터', 'fail') == 'fail'
    assert g.notice_state('공동주택', None) == 'na' and g.notice_state('누리장터', 'fail') == 'na'


def test_failed_reread_keeps_earlier_reading(db, monkeypatch):
    # 12-06 검수로 바꿈: 다시 읽기 실패로 읽어 둔 신용등급 기준을 지우면 미달 공고가 '입찰 가능'·알림에 섞인다
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW, 'sections': []})
    assert _cat('N1')[0] == g.OTHER
    v = n._save('N1', 'fail', '공고문을 받지 못했어요.')
    assert v['status'] == 'ok' and v['reread_error'] == '공고문을 받지 못했어요.'
    assert _cat('N1')[0] == g.OTHER
    assert g.list_bids(g.BLOCKED)['items'][0]['notice_state'] == 'ok'


def test_grade_change_reclassifies_with_saved_notice(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW, 'sections': []})
    assert _cat('N1')[0] == g.OTHER
    g.save_profile({'credit_grade': 'BB0', 'licenses': MECH}, 't')               # 등급이 오르면 다시 입찰 가능
    assert _cat('N1') == (g.ELIGIBLE, '')
    g.save_profile({'credit_grade': 'B+', 'licenses': MECH}, 't')
    assert g.reclassify() == 0 and _cat('N1')[0] == g.OTHER                      # 재시작 때 다시 분류해도 그대로


def test_correction_notice_drops_old_reading(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW, 'sections': []})
    _fake_api(monkeypatch, [_item('N1', ord_='001', ntceSpecFileNm1='★ 정정공고문.hwpx')], {'N1': (['경기도'], [[MECH]])})
    assert g.collect()['changed'] == 1
    it = g.list_bids()['items'][0]                                               # 정정공고 = 공고문이 바뀌었을 수 있음
    assert it['category'] == g.ELIGIBLE and it['notice'] is None and it['notice_state'] == 'pending'
    calls = []
    monkeypatch.setattr(n, 'read_notice', lambda no: calls.append(no) or n._save(no, 'ok', '', 'f', {'flags': CREDIT_LOW}))
    assert n.run_pending() == 1 and calls == ['N1']                              # 모으기 뒤 자동으로 다시 읽고 다시 분류
    assert _cat('N1')[0] == g.OTHER


def test_reclassify_failure_after_reading_is_alerted(db, monkeypatch, caplog):
    _seed(monkeypatch, 'N1')

    def boom(nos=None):
        raise RuntimeError('db locked')
    monkeypatch.setattr(g, 'reclassify', boom)
    with caplog.at_level('ERROR'):
        v = n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW})
    assert v['status'] == 'ok'                                                    # 읽은 결과는 그대로 돌려줌
    rec = [r for r in caplog.records if '다시 분류 실패' in r.getMessage()]
    assert rec and getattr(rec[0], 'force_alert', False) is True                  # 탭이 그대로면 통과처럼 보임 → 알림


def test_broken_flags_json_does_not_stop_reclassify(db, monkeypatch):
    _seed(monkeypatch, 'N1', 'N2')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW})
    n._save('N2', 'ok', '', 'f', {'flags': CREDIT_LOW})
    with g._conn() as conn:
        conn.execute("UPDATE g2b_notice SET flags='{깨짐' WHERE bid_no='N1'")
        conn.execute("UPDATE g2b_bids SET category='eligible', reason=''")
    assert g.reclassify() == 1
    assert _cat('N1')[0] == g.ELIGIBLE and _cat('N2')[0] == g.OTHER


# ── 아침 DM ──
def test_digest_follows_notice_classification_and_never_repeats(db, monkeypatch):
    sent = []
    monkeypatch.setattr(g, '_post_slack', lambda ch, text: sent.append(text) or True)
    _seed(monkeypatch, 'N1', 'N2', 'N3')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW})                          # 등급 미달 → 알림에서 빠짐
    n._save('N2', 'ok', '', 'f', {'flags': []})                                  # 읽음·문제 없음
    with g._conn() as conn:                                                      # N3 = 아직 안 읽음
        conn.execute("UPDATE g2b_bids SET title='확인전 냉난방' WHERE bid_no='N3'")
        conn.execute("UPDATE g2b_bids SET title='읽은 냉난방' WHERE bid_no='N2'")
        conn.execute("UPDATE g2b_bids SET title='미달 냉난방' WHERE bid_no='N1'")
    r = g.send_morning_digest(force=True)
    assert r['sent'] is True and r['eligible'] == 2
    text = sent[0]
    assert '미달 냉난방' not in text and '읽은 냉난방' in text and '확인전 냉난방' in text
    assert text.count('공고문 확인 전') == 1                                      # 못 읽은 공고에만
    after = text.split('확인전 냉난방')[1]
    assert '공고문을 아직 읽지 않았어요' in after.split('•')[0]
    # 이미 알린 공고는 뒤에 분류가 오가도 다시 알리지 않는다
    n._save('N3', 'ok', '', 'f', {'flags': CREDIT_LOW})
    n._save('N3', 'ok', '', 'f', {'flags': []})                                  # 다시 읽어 기준이 없어짐 → 다시 가능
    assert _cat('N3')[0] == g.ELIGIBLE
    assert g.send_morning_digest(force=True)['sent'] is False and len(sent) == 1
    # 한 번도 알리지 않은 공고가 등급이 올라 가능해지면 그때 처음 알림
    g.save_profile({'credit_grade': 'BB0', 'licenses': MECH}, 't')
    r = g.send_morning_digest(force=True)
    assert r['eligible'] == 1 and '미달 냉난방' in sent[1] and len(sent) == 2


def test_digest_job_reads_notices_before_sending(monkeypatch):
    from dashboard.services import sync_scheduler as s
    order = []
    monkeypatch.setattr(g, 'collect', lambda days=2: order.append('collect'))
    monkeypatch.setattr(n, 'run_pending', lambda limit=40: order.append('notice') or 0)
    monkeypatch.setattr(g, 'send_morning_digest', lambda: order.append('digest') or {})
    s._safe_g2b_digest()
    assert order == ['collect', 'notice', 'digest']


# ── 화면 API ──
def test_notice_api_returns_new_category(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    from flask import Flask
    from dashboard.blueprints import gw_bids as bp
    monkeypatch.setattr(n, 'read_notice', lambda no: n._save(no, 'ok', '', 'f', {'flags': CREDIT_LOW}))
    app = Flask(__name__)
    with app.test_request_context(json={}):
        view = bp.api_notice
        while hasattr(view, '__wrapped__'):   # 로그인·그룹웨어 문지기를 벗기고 화면 함수만
            view = view.__wrapped__
        resp = view('N1')
    j = resp.get_json()
    assert j['success'] and j['notice']['status'] == 'ok'
    assert j['item']['rules'][0]['code'] == 'credit_rating' and 'BB0 이상' in j['item']['rules'][0]['why']


# ── 조용한 실패 점검 반영(12-04): '읽었다'와 '등급 기준을 판정했다'는 다르다 ──
def _credit(text):
    return [f for f in n.flags_of(text) if f['key'] == 'credit']


def test_dash_variants_and_below_wording_are_read():
    for line in ('신용평가등급 BB－ 이상', '신용평가등급 BB– 이상', '신용평가등급 BB− 이상'):
        assert n.credit_check(line, 'B+') is False, line
    assert n.credit_check('신용평가등급 BB0 미만인 자는 참가할 수 없음', 'B+') is False
    assert n.credit_check('신용평가등급 BB0 미만인 자는 참가할 수 없음', 'BB0') is True
    assert n.credit_check('신용평가등급 B- 미만은 감점', 'B+') is None            # 참가를 막는 말이 아니면 판정 안 함


def test_score_row_first_does_not_hide_real_requirement():
    flags = _credit('경영상태 신용평가등급 A- 이상 30.0점\n입찰참가자격: 기업신용평가등급 BB0 이상인 업체')
    assert 'BB0 이상인 업체' in flags[0]['line'] and len(flags[0]['lines']) == 2
    assert n.credit_block(flags, 'B+') == '신용평가등급 BB0 이상(우리 B+)'
    flags = _credit('회사채 BB+ 이상 또는 기업신용평가 B0 이상 신용평가등급\n신용평가등급 BB0 이상 필수')
    assert n.credit_verdict(flags, 'B+')[0] == 'check'                            # 줄마다 답이 달라 사람이 확인
    assert n.credit_verdict(flags, 'B-')[0] == 'block' and n.credit_verdict(flags, 'BBB0')[0] == 'pass'


def test_verdict_states():
    assert n.credit_verdict(_credit('신용평가등급 확인서를 나라장터에 전송하여야 합니다.'), 'B+') == ('', '')   # 일반 안내뿐
    assert n.credit_verdict(_credit('신용평가등급 A- 이상 30.0점'), 'B+') == ('', '')                          # 배점표뿐
    assert n.credit_verdict(_credit('신용평가등급 BB0 이하인 경우 별도 심사'), 'B+')[0] == 'check'            # 기준은 있는데 못 읽음
    assert n.credit_verdict(_credit('신용평가등급 BB0 이상'), '')[0] == 'check'                               # 우리 등급을 모름
    assert n.credit_verdict(CREDIT_LOW, 'B+') == ('block', 'BB0')                                              # lines 없는 옛 저장분도


def test_long_table_line_keeps_the_grade():
    line = '신용평가등급 ' + '가' * 400 + ' BB0 이상인 자'
    flags = _credit(line)
    assert len(flags[0]['line']) <= 325 and n.credit_block(flags, 'B+') == '신용평가등급 BB0 이상(우리 B+)'


def test_unjudged_credit_line_is_marked_not_shown_as_checked(db, monkeypatch):
    sent = []
    monkeypatch.setattr(g, '_post_slack', lambda ch, text: sent.append(text) or True)
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': _credit('신용평가등급 BB0 이하인 경우 별도 심사')})
    it = g.list_bids()['items'][0]
    assert it['category'] == g.ELIGIBLE and it['notice_state'] == 'check' and it['notice']['flags'][0]['ok'] is None
    assert g.send_morning_digest(force=True)['sent'] and '신용평가등급 확인 필요' in sent[0]


def test_old_parser_readings_are_read_again(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': []})
    assert n.run_pending() == 0                                                   # 지금 규칙으로 읽은 건 다시 안 읽음
    with g._conn() as conn:
        conn.execute("UPDATE g2b_notice SET ver=0")                               # 옛 규칙으로 읽어 둔 것
    calls = []
    monkeypatch.setattr(n, 'read_notice', lambda no: calls.append(no) or n._save(no, 'ok', '', 'f', {'flags': CREDIT_LOW}))
    assert n.run_pending() == 1 and calls == ['N1'] and _cat('N1')[0] == g.OTHER
    assert n.run_pending() == 0


def test_ver_column_added_to_old_notice_table(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    with d._get_connection() as conn:
        conn.execute(n.DDL.replace(",\n    ver INTEGER NOT NULL DEFAULT 0        -- 읽은 규칙 판(PARSER_VER). 옛 표에는 g2b_bids._conn 이 칸을 더한다", ''))
        assert 'ver' not in {r[1] for r in conn.execute('PRAGMA table_info(g2b_notice)')}
        conn.execute("INSERT INTO g2b_notice (bid_no, status) VALUES ('OLD', 'ok')")
        conn.commit()
    monkeypatch.setattr(g, '_db', lambda: d)
    monkeypatch.setattr(g, '_table_ready', False)
    with g._conn() as conn:
        assert conn.execute("SELECT ver FROM g2b_notice WHERE bid_no='OLD'").fetchone()[0] == 0


def test_correction_during_download_is_not_saved_as_read(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    from dashboard.services import doc_viewer

    def download(url):   # 받는 사이 정정공고가 저장됨
        with g._conn() as conn:
            conn.execute("UPDATE g2b_bids SET bid_ord='001' WHERE bid_no='N1'")
        return b'data'
    monkeypatch.setattr(n, '_download', download)
    monkeypatch.setattr(doc_viewer, 'convert_to_markdown', lambda data, ext: '3. 입찰참가자격\n신용평가등급 BB0 이상인 업체')
    v = n.read_notice('N1')
    assert v['status'] == 'fail' and '정정' in v['message']
    assert g.list_bids()['items'][0]['notice'] is None                            # 저장 안 됨 → 다음에 다시 읽음


def test_profile_read_failure_does_not_unblock(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    n._save('N1', 'ok', '', 'f', {'flags': CREDIT_LOW})
    assert _cat('N1')[0] == g.OTHER
    real = g._conn
    monkeypatch.setattr(g, '_profile_cache', {'at': 0.0, 'val': None})

    class Boom:
        def __enter__(self):
            raise RuntimeError('database is locked')

        def __exit__(self, *a):
            return False
    monkeypatch.setattr(g, '_conn', lambda: Boom())
    assert g.get_profile().get('_error') is True and g._profile_cache['val'] is None   # 못 읽은 기본값은 기억 안 함
    import pytest
    with pytest.raises(RuntimeError):
        g.reclassify()
    monkeypatch.setattr(g, '_conn', real)
    assert _cat('N1')[0] == g.OTHER and g.get_profile()['credit_grade'] == 'B+'


def test_list_tells_screen_the_notice_rule_is_on(db, monkeypatch):
    _seed(monkeypatch, 'N1')
    assert g.list_bids()['notice_rule'] is True
