"""매입 확인(11-30) — 판정 규칙·거래처 칸·견적 원가 칸 읽기. DB·시트·슬랙 없이 순수 함수만."""
import json
from datetime import date

import pytest

from dashboard.services import purchase_check as pc
from dashboard.services.project_checks import quote_cost, quotes_in, _cost_total, _cost_won

VMAP = [(pc.norm_partner(k), f) for k, f in pc.DEFAULT_VENDOR_FIELDS]
TODAY = date(2026, 11, 30)


def ln(partner, s, d='2026-11-10', site='', slip='1'):
    return {'id': f'{d}{slip}|{partner}|{s}', 'date': d, 'slip': f'{d} -{slip}', 'code': 'G4000-YG', 'site': site,
            'partner': partner, 's': s, 'v': s // 10, 'typ': '매입전표 I'}


def rec(**kw):
    base = {'프로젝트 코드': 'G4000-YG', '공사 확정': '2026-11-01', '현장 주소': '강남구 논현로 1', '총액 1': '₩10,000,000',
            '제품대': '', '도급비': '', '자재비': '', '기타비': '', '수금 관련 특이사항': ''}
    base.update(kw)
    return base


def judge(r, lines, est=None, ours=None):
    return pc.judge('G4000-YG', r, lines, VMAP, est, ours or {}, TODAY, {})


def kinds(j):
    return [f['kind'] for f in j['flags']]


# ── 거래처 ──
def test_vendor_fields():
    assert pc.field_of('（주）삼한공조시스템', VMAP) == '제품대'
    assert pc.field_of('엘림공조', VMAP) == '제품대'
    assert pc.field_of('정성시스템/노성현', VMAP) == '도급비'
    assert pc.field_of('지급운반비', VMAP) == '기타비'
    assert pc.field_of('큐플레이스', VMAP) == '기타비'           # 공사 소개 수수료(12-01 부장님)
    assert pc.field_of('알만에이엠 용산점', VMAP) is None      # 애매한 거래처는 경영지원이 정함
    assert pc.short_partner('（주）삼한공조시스템') == '삼한'
    assert pc.short_partner('정성시스템/노성현') == '정성'


def test_num_formula_cell_is_not_zero():
    assert pc.num('₩2,245,454') == 2245454
    assert pc.num('') == 0
    with pytest.raises(ValueError):
        pc.num('=IFERROR(VLOOKUP($A3827, ...), "")')


# ── 판정 ──
def test_clean_project_writes_blank_fields():
    j = judge(rec(), [ln('엘림공조', 3000000), ln('정성시스템', 800000, slip='2')])
    assert j['flags'] == []
    assert j['writes'] == {'제품대': 3000000, '도급비': 800000}


def test_human_value_is_not_overwritten_but_asked():
    j = judge(rec(제품대='₩2,900,000'), [ln('엘림공조', 3000000)])
    assert 'sheet' in kinds(j)
    assert j['writes'] == {}


def test_our_value_is_updated_with_new_purchase():
    j = judge(rec(제품대='₩2,000,000'), [ln('엘림공조', 2000000), ln('엘림공조', 1000000, slip='2')],
              ours={('G4000-YG', '제품대'): 2000000})
    assert 'sheet' not in kinds(j)
    assert j['writes'] == {'제품대': 3000000}


def test_formula_cell_is_left_alone():
    j = judge(rec(제품대='=VLOOKUP($A10, x, 28, FALSE)'), [ln('엘림공조', 3000000)])
    assert j['writes'] == {} and 'sheet' not in kinds(j)


def test_same_amount_twice_only_for_product_vendors():
    j = judge(rec(), [ln('엘림공조', 500000, slip='1'), ln('엘림공조', 500000, slip='2')])
    assert 'dup' in kinds(j)
    j2 = judge(rec(), [ln('서울크레인', 300000, slip='1'), ln('서울크레인', 300000, slip='2'), ln('엘림공조', 900000, slip='3')])
    assert 'dup' not in kinds(j2)       # 크레인 두 번은 겹침이 아님(11-30 미리 돌려 보기)


def test_full_return_pair_is_fine_partial_return_is_asked():
    full = judge(rec(), [ln('엘림공조', 1410000, slip='1'), ln('엘림공조', -1410000, slip='2'), ln('엘림공조', 1300000, slip='3')])
    assert 'dup' not in kinds(full)
    part = judge(rec(), [ln('（주）삼한공조시스템', 3043045, slip='1'), ln('（주）삼한공조시스템', -3006682, slip='2')])
    assert 'dup' in kinds(part)


def test_two_brands():
    j = judge(rec(), [ln('엘림공조', 1000000), ln('(주)일산캐리어', 900000, slip='2')])
    assert 'brand' in kinds(j)


def test_estimate_gap():
    j = judge(rec(), [ln('엘림공조', 2532727)], est={'cost': {'제품대': 2265123}})
    assert 'est' in kinds(j)
    ok = judge(rec(), [ln('엘림공조', 2283305)], est={'cost': {'제품대': 2265123}})
    assert 'est' not in kinds(ok)


def test_margin():
    j = judge(rec(**{'총액 1': '₩1,000,000'}), [ln('엘림공조', 980000)])
    assert 'margin' in kinds(j)


def test_canceled_and_unconfirmed():
    c = judge(rec(**{'공사 확정': '', '수금 관련 특이사항': '고객 취소'}), [ln('엘림공조', 1000000)])
    assert kinds(c)[0] == 'cancel'
    old = judge(rec(**{'공사 확정': ''}), [ln('엘림공조', 1000000, d='2026-10-01')])
    assert 'noconf' in kinds(old)
    new = judge(rec(**{'공사 확정': ''}), [ln('엘림공조', 1000000, d='2026-11-20')])
    assert 'noconf' not in kinds(new)


def test_unknown_vendor_is_admin_only_and_not_written():
    j = judge(rec(), [ln('알만에이엠 용산점', 120000), ln('엘림공조', 1000000, slip='2')])
    assert 'vendor' in kinds(j)
    assert 'vendor' in pc.ADMIN_ONLY
    assert j['writes'] == {'제품대': 1000000}


def test_negative_only_field_is_not_written():
    j = judge(rec(), [ln('고철', -168000)])
    assert j['writes'] == {}


def test_unconfirmed_due():
    assert pc.unconfirmed_due('2026-10-15', TODAY)
    assert not pc.unconfirmed_due('2026-11-01', TODAY)
    assert not pc.unconfirmed_due('', TODAY)


def test_code_re_skips_internal_codes():
    assert pc.CODE_RE.match('G4083-YG') and pc.CODE_RE.match('R4296-JSH')
    assert not pc.CODE_RE.match('000') and not pc.CODE_RE.match('프로젝트1')


# ── 견적 오른쪽 원가 칸 ──
def test_quote_cost_header():
    head = [None] * 60
    head[52] = '매입/도급\n단가(만원)'
    head[53] = '제품대\n합계(만원)'
    head[54] = '자재비\n합계(만원)'
    head[55] = '도급비\n합계(만원)'
    assert quote_cost(head) == {'제품대': 53, '자재비': 54, '도급비': 55}
    jk = [None] * 60
    jk[53], jk[54], jk[55] = '제품합계', '도급합계', '총합'
    assert quote_cost(jk) == {'제품대': 53, '도급비': 54}
    assert quote_cost(['품명', '제품'] + [None] * 10) == {}      # 왼쪽 표 칸은 원가 칸이 아님


def test_cost_total_and_won():
    assert _cost_total([86.57, 54.04, 72.11, 212.72]) == 212.72    # 맨 끝이 합계 줄
    assert _cost_total([86.57, 54.04]) == pytest.approx(140.61)
    assert _cost_won(86.57) == 865700
    assert _cost_won(2183305) == 2183305


class _WS:
    def __init__(self, title, rows):
        self.title, self._rows = title, rows

    def iter_rows(self, **kw):
        return iter(self._rows)


class _WB:
    def __init__(self, sheets):
        self.worksheets = sheets


def _row(**cols):
    r = [None] * 60
    for k, v in cols.items():
        r[int(k[1:])] = v
    return tuple(r)


def test_quotes_in_reads_right_side_costs():
    rows = [
        _row(c1='견 적 명', c9='삼성 주거 멀티'),
        _row(c5='번 호', c9='품   명', c22='규   격', c27='수 량', c52='매입/도급\n단가(만원)', c53='제품대\n합계(만원)',
             c54='자재비\n합계(만원)', c55='도급비\n합계(만원)'),
        _row(c5=1, c9='DVM 실외기', c22='AJ040MXHNBC1', c27=1, c52=86.57, c53=86.57),
        _row(c5=2, c9='DVM 공사비', c22='인건비/외', c27=3, c52=25, c55=75),
        _row(c27='합  계 / Total', c40=4200000, c53=86.57, c54=0, c55=75),
    ]
    q = quotes_in(_WB([_WS('3)거실1+방2', rows)]))
    assert q and q[0]['cost'] == {'제품대': 865700, '도급비': 750000}


def test_quotes_in_without_cost_columns():
    rows = [
        _row(c1='견 적 명', c9='LG 스탠드'),
        _row(c5='번 호', c9='품   명', c27='수 량'),
        _row(c5=1, c9='스탠드', c27=1),
        _row(c27='합  계', c40=3000000),
    ]
    q = quotes_in(_WB([_WS('1안', rows)]))
    assert q and q[0]['cost'] == {}


# ── 밤 작업(임시 DB·가짜 시트·가짜 대기열) ──
@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(pc, '_db', lambda: d)
    monkeypatch.setattr(pc, '_table_ready', False)
    monkeypatch.setattr(pc, 'MIN_SHEET_ROWS', 1)
    import dashboard.services.project_checks as pchk
    monkeypatch.setattr(pchk, 'est_costs', lambda: {})
    return d


def _read(rows):
    return {'ok': True, 'started': '2026-11-29T15:10:00Z',
            'buy': {'rows': [dict({'typ': '매입전표 I', 'v': 0}, **r) for r in rows]}}


def _setup(monkeypatch, recs, rows, write=True):
    monkeypatch.setattr(pc, 'latest_read', lambda: (_read(rows), '11/30 00:10'))
    monkeypatch.setattr(pc, '_records', lambda: recs)
    monkeypatch.setenv('PURCHASE_CHECK_WRITE', 'true' if write else '')
    monkeypatch.setenv('GOOGLE_SHEET_ID', 'sid')
    import dashboard.utils.google_sheets as gs
    monkeypatch.setattr(gs, 'main_sheet_name', lambda: '공사 현황')
    sent = []
    import dashboard.services.sheet_write_queue as q
    monkeypatch.setattr(q, 'enqueue', lambda op, payload, meta=None: sent.append((op, payload)) or 'id')
    return sent


def test_run_writes_clean_and_waits_on_flagged(db, monkeypatch):
    recs = [rec(**{'프로젝트 코드': 'G4000-YG'}), rec(**{'프로젝트 코드': 'G4001-YG'}), rec(**{'프로젝트 코드': 'G4002-YG', '공사 확정': ''})]
    rows = [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 3000000},
            {'d': '2026/11/10 -2', 'code': 'G4001-YG', 'partner': '엘림공조', 's': 500000},
            {'d': '2026/11/11 -3', 'code': 'G4001-YG', 'partner': '엘림공조', 's': 500000},      # 같은 금액 두 번 → 묻기
            {'d': '2026/11/12 -4', 'code': 'G4002-YG', 'partner': '엘림공조', 's': 900000},      # 확정 전 → 쓰지 않음
            {'d': '2026/11/12 -5', 'code': '000', 'partner': '엘림공조', 's': 900000},           # 내부 코드는 무시
            {'d': '2026/10/01 -6', 'code': 'G4003-YG', 'partner': '엘림공조', 's': 100}]         # 기간 밖
    sent = _setup(monkeypatch, recs, rows)
    res = pc.run(today=TODAY)
    assert res['ok'] and res['items'] == 3
    assert len(sent) == 1
    op, payload = sent[0]
    assert op == pc.QUEUE_OP
    assert payload['items'] == [{'code': 'G4000-YG', 'fields': {'제품대': 3000000}, 'expect': {'제품대': 0}}]
    v = pc.view('YG', False, False)
    st = {i['code']: i['state'] for i in v['items']}
    assert st == {'G4000-YG': 'ok', 'G4001-YG': 'ask', 'G4002-YG': 'ok'}


def test_yes_mark_writes_next_night_and_is_not_asked_again(db, monkeypatch):
    recs = [rec(**{'프로젝트 코드': 'G4001-YG'})]
    rows = [{'d': '2026/11/10 -2', 'code': 'G4001-YG', 'partner': '엘림공조', 's': 500000},
            {'d': '2026/11/11 -3', 'code': 'G4001-YG', 'partner': '엘림공조', 's': 500000}]
    sent = _setup(monkeypatch, recs, rows)
    pc.run(today=TODAY)
    assert sent == []
    it = pc.result()['items'][0]
    pc.mark('G4001-YG', it['fp'], 'yes', '홍길동')
    pc.run(today=TODAY)
    assert sent and sent[-1][1]['items'][0]['fields'] == {'제품대': 1000000}
    # 원가가 들어가 시트 값이 바뀌어도 지문은 같아 다시 묻지 않음
    recs[0]['제품대'] = '₩1,000,000'
    pc.run(today=TODAY)
    v = pc.view('YG', False, False)
    assert v['items'][0]['state'] == 'ok'


def test_write_off_keeps_screen_only(db, monkeypatch):
    sent = _setup(monkeypatch, [rec()], [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 3000000}],
                  write=False)
    res = pc.run(today=TODAY)
    assert res['writes'] == 1 and res['applied'] == 0 and sent == []


def test_too_many_writes_blocks_all(db, monkeypatch):
    recs = [rec(**{'프로젝트 코드': f'G40{i:02d}-YG'}) for i in range(5)]
    rows = [{'d': f'2026/11/10 -{i}', 'code': f'G40{i:02d}-YG', 'partner': '엘림공조', 's': 1000 * (i + 1)} for i in range(5)]
    sent = _setup(monkeypatch, recs, rows)
    monkeypatch.setenv('PURCHASE_CHECK_MAX_WRITES', '3')
    res = pc.run(today=TODAY)
    assert res['applied'] == 0 and sent == []


def test_mark_rejects_stale_fp_and_bad_link(db, monkeypatch):
    _setup(monkeypatch, [rec()], [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 3000000}])
    pc.run(today=TODAY)
    with pytest.raises(ValueError):
        pc.mark('G4000-YG', 'old', 'yes', '홍길동')
    fp = pc.result()['items'][0]['fp']
    with pytest.raises(ValueError):
        pc.mark('G4000-YG', fp, 'link', '홍길동', link_code='bad')
    with pytest.raises(ValueError):
        pc.mark('G4000-YG', fp, 'link', '홍길동', link_code='G9999-ZZ', known_codes={'G4000-YG'})


def test_unavailable_keeps_last_result(db, monkeypatch):
    _setup(monkeypatch, [rec()], [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 3000000}])
    pc.run(today=TODAY)
    monkeypatch.setattr(pc, 'latest_read', lambda: (None, '이카운트 읽기가 오래됐어요'))
    res = pc.run(today=TODAY)
    assert not res['ok']
    v = pc.view('YG', False, False)
    assert v['ready'] and v['items'] and v['error'].get('msg')


# ── 점검 반영(11-30) ──
def test_num_rejects_error_and_text_cells():
    for v in ('#REF!', '#N/A', '확인중'):
        with pytest.raises(ValueError):
            pc.num(v)


def test_cleared_when_purchase_moved_away():
    j = judge(rec(제품대='₩3,000,000'), [ln('정성시스템', 800000)], ours={('G4000-YG', '제품대'): 3000000})
    assert j['writes'] == {'제품대': 0, '도급비': 800000}


def test_apply_only_seen_fields_and_values():
    item = {'flags': [{'kind': 'sheet'}], 'conf': '2026-11-01', 'fp': 'f', 'state': 'ok',
            'writes': {}, 'put': {'제품대': 3000000, '도급비': 900000}, 'sheet': {'제품대': 2900000, '도급비': 700000},
            'differ': {'제품대': [2900000, 3000000], '도급비': [700000, 900000]}}
    seen = json.dumps({'제품대': [2900000, 3000000]})
    mode, w = pc.decide_writes(item, {'fp': 'f', 'choice': 'apply', 'seen': seen}, TODAY, True)
    assert (mode, w) == ('confirm', {'제품대': 3000000})          # 도급비는 보여 주지 않았으니 그대로
    item['sheet']['제품대'] = 2950000                              # 답한 뒤 사람이 또 고침 → 덮지 않음
    assert pc.decide_writes(item, {'fp': 'f', 'choice': 'apply', 'seen': seen}, TODAY, True) == ('', {})


def test_no_auto_write_when_estimates_unreadable():
    item = {'flags': [], 'conf': '2026-11-01', 'fp': 'f', 'state': 'ok', 'writes': {'제품대': 100}, 'sheet': {}}
    assert pc.decide_writes(item, None, TODAY, False) == ('', {})
    assert pc.decide_writes(item, None, TODAY, True) == ('auto', {'제품대': 100})


def test_unconfirmed_fills_blank_only():
    item = {'flags': [{'kind': 'dup'}], 'conf': '2026-10-01', 'fp': 'f', 'state': 'ask',
            'writes': {'제품대': 100, '도급비': 50}, 'sheet': {'제품대': 0, '도급비': 0}}
    assert pc.decide_writes(item, None, TODAY, True) == ('unconfirmed', {'제품대': 100, '도급비': 50})
    item['conf'] = '2026-11-20'
    assert pc.decide_writes(item, None, TODAY, True) == ('', {})


def test_cost_won_units():
    assert _cost_won(86.57, True) == 865700
    assert _cost_won(95000, None) == 95000
    assert _cost_won(307.27, None) == 3072700


def test_unmark_blocked_after_sent_to_sb(db, monkeypatch):
    _setup(monkeypatch, [rec()], [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 500000},
                                  {'d': '2026/11/11 -2', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 500000}])
    pc.run(today=TODAY)
    fp = pc.result()['items'][0]['fp']
    pc.mark('G4000-YG', fp, 'no', '홍길동', memo='<!here> 한 대는 다른 현장')
    posted = []

    class C:
        def chat_postMessage(self, **kw):
            posted.append(kw)
    import dashboard.services.pin_remind as pr
    monkeypatch.setattr(pr, 'open_todo_dm', lambda: (C(), 'D1'))
    assert pc.send_sb_digest()['sent'] == 1
    assert '&lt;!here&gt;' in posted[0]['text']
    with pytest.raises(pc.AlreadySent):
        pc.unmark('G4000-YG')
    assert pc.send_sb_digest()['sent'] == 0          # 같은 건을 또 보내지 않음


def test_digest_chunks(db, monkeypatch):
    monkeypatch.setattr(pc, 'SLACK_BLOCK_MAX', 120)
    with pc._conn() as conn:
        for i in range(5):
            conn.execute("INSERT INTO purchase_marks (code, fp, choice, memo, by_name, at, sent) VALUES (?, 'f', 'no', ?, '홍', '', 0)",
                         (f'G40{i:02d}-YG', '메모' * 20))
    posted = []

    class C:
        def chat_postMessage(self, **kw):
            posted.append(kw)
    import dashboard.services.pin_remind as pr
    monkeypatch.setattr(pr, 'open_todo_dm', lambda: (C(), 'D1'))
    assert pc.send_sb_digest()['sent'] == 5
    assert len(posted) > 1


def test_view_reasks_after_unmark(db, monkeypatch):
    _setup(monkeypatch, [rec()], [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 500000},
                                  {'d': '2026/11/11 -2', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 500000}])
    pc.run(today=TODAY)
    fp = pc.result()['items'][0]['fp']
    pc.mark('G4000-YG', fp, 'no', '홍길동')
    pc.run(today=TODAY)
    pc.unmark('G4000-YG')
    assert pc.view('YG', False, False)['items'][0]['state'] == 'ask'


def test_handler_states(db, monkeypatch):
    calls = []

    def fake_write(payload):
        calls.append(1)
        return {'G4000-YG': 'done', 'G4001-YG': 'skipped:그사이 시트 값이 바뀜'}
    monkeypatch.setattr(pc, '_write_items', fake_write)
    import dashboard.services.project_service as ps
    monkeypatch.setattr(ps, 'invalidate_project_cache', lambda *a, **k: None)
    with pc._conn() as conn:
        ids = [conn.execute("INSERT INTO purchase_cost_log (code, field, after, at) VALUES (?, '제품대', 1, ?)", (c, pc._now())).lastrowid
               for c in ('G4000-YG', 'G4001-YG')]
    from dashboard.services.sheet_write_queue import _registry
    _registry[pc.QUEUE_OP]({'log_ids': ids})
    rows = {r['code']: r['state'] for r in pc.recent_writes()}
    assert rows == {'G4000-YG': 'done', 'G4001-YG': 'skipped'}

    def boom(payload):
        raise RuntimeError('x')
    monkeypatch.setattr(pc, '_write_items', boom)
    with pytest.raises(RuntimeError):
        _registry[pc.QUEUE_OP]({'log_ids': ids[:1]})
    assert {r['code']: r['state'] for r in pc.recent_writes()}['G4000-YG'] == 'failed'


def test_today_and_future_dated_lines_wait(db, monkeypatch):
    """엘림은 발주를 미리 넣고 전표를 그 자리에서 고친다 — 오늘 이후 날짜 줄은 날짜가 지난 뒤에 맞춘다(12-01 SB)."""
    recs = [rec(**{'프로젝트 코드': 'G4000-YG'}), rec(**{'프로젝트 코드': 'G4001-YG'})]
    t = TODAY.strftime('%Y/%m/%d')
    rows = [{'d': '2026/11/10 -1', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 3000000},
            {'d': f'{t} -2', 'code': 'G4000-YG', 'partner': '엘림공조', 's': 700000},             # 오늘 날짜 → 아직
            {'d': '2099/01/01 -3', 'code': 'G4001-YG', 'partner': '엘림공조', 's': 900000}]     # 미래 발주 → 아직
    sent = _setup(monkeypatch, recs, rows)
    res = pc.run(today=TODAY)
    assert res['ok'] and res['items'] == 1
    assert sent[0][1]['items'] == [{'code': 'G4000-YG', 'fields': {'제품대': 3000000}, 'expect': {'제품대': 0}}]


# ── 잘못 적은 코드(12-01 부장님 — 거래처·이카운트가 코드를 잘못 적으면 진짜 담당은 '내 공사'에서 못 봄) ──
def test_orphan_code_shown_to_similar_project_owner(db, monkeypatch):
    """시트에 없는 R4296-JSH → 같은 번호 R4296-JK 담당(JK)에게도 보이고, JK 는 잇기만 할 수 있다."""
    recs = [rec(**{'프로젝트 코드': 'R4296-JK', '현장 주소': '용인 보니타스퀘어'})]
    _setup(monkeypatch, recs, [{'d': '2026/11/10 -1', 'code': 'R4296-JSH', 'partner': '엘림공조', 's': 2000000}])
    assert pc.run(today=TODAY)['ok']
    it = pc.view('JK', False, False)['items']
    assert [(i['code'], i['watch'], i['cands_code']) for i in it] == [('R4296-JSH', True, ['R4296-JK'])]
    assert pc.view('JSH', False, False)['items'][0]['watch'] is False
    assert pc.view('ZZ', False, False)['items'] == []
    assert pc.can_answer('R4296-JSH', 'JK') == 'watch' and pc.can_answer('R4296-JSH', 'JSH') == 'owner'
    assert pc.can_answer('R4296-JSH', 'ZZ') == ''


def _missing_setup(monkeypatch, rows, est=3000000, start='2026-11-05', **kw):
    import dashboard.services.project_checks as pchk
    monkeypatch.setattr(pchk, 'est_costs', lambda: {'G4100-YG': {'cost': {'제품대': est}}})
    recs = [rec(**dict({'프로젝트 코드': 'G4100-YG', '공사 시작': start}, **kw)),
            rec(**{'프로젝트 코드': 'G4200-MJ', '현장 주소': '마포구 독막로 3'})]
    return _setup(monkeypatch, recs, rows)


def test_missing_product_purchase_asked_after_next_month_10th(db, monkeypatch):
    rows = [{'d': '2026/11/03 -1', 'code': 'G4101-ZZ', 'partner': '엘림공조', 's': 2900000},     # 시트에 없는 코드
            {'d': '2026/11/04 -2', 'code': 'G4100-YG', 'partner': '아이티(시공)', 's': 800000}]   # 도급만 들어옴
    _missing_setup(monkeypatch, rows)
    pc.run(today=date(2026, 12, 9))                    # 다음 달 10일 전 — 묻지 않음
    assert not [i for i in pc.view('YG', False, False)['items'] if any(f['kind'] == 'missing' for f in i['flags'])]
    pc.run(today=date(2026, 12, 11))
    it = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    assert 'missing' in [f['kind'] for f in it['flags']] and it['state'] == 'ask'
    assert [(c['code'], c['s'], c['why']) for c in it['cands']] == [('G4101-ZZ', 2900000, '시트에 없는 코드')]


def test_missing_not_asked_when_sheet_has_product_cost_or_no_estimate(db, monkeypatch):
    _missing_setup(monkeypatch, [], **{'제품대': '2,500,000'})
    pc.run(today=date(2026, 12, 11))
    assert pc.view('YG', False, False)['items'] == []
    _missing_setup(monkeypatch, [], est=0)
    pc.run(today=date(2026, 12, 11))
    assert pc.view('YG', False, False)['items'] == []
    _missing_setup(monkeypatch, [], start='2026-10-20')      # 처음 범위(11-01) 전에 시작한 공사는 묻지 않음
    pc.run(today=date(2026, 12, 11))
    assert pc.view('YG', False, False)['items'] == []


def test_claim_moves_line_and_answers_stay_separate(db, monkeypatch):
    rows = [{'d': '2026/11/03 -1', 'code': 'G4101-ZZ', 'partner': '엘림공조', 's': 2900000},
            {'d': '2026/11/04 -2', 'code': 'G4100-YG', 'partner': '아이티(시공)', 's': 800000}]
    _missing_setup(monkeypatch, rows)
    pc.run(today=date(2026, 12, 11))
    it = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    pc.mark('G4100-YG', it['fp'], 'yes', '영규')                      # 도급 질문 답(다른 표)
    with pytest.raises(ValueError):
        pc.mark_missing('G4100-YG', 'claim', '영규', line_ids=['없는 줄'])
    pc.mark_missing('G4100-YG', 'claim', '영규', line_ids=[it['cands'][0]['id']])
    v = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    assert v['state'] == 'ok' and v['miss']['choice'] == 'claim' and v['mark']['choice'] == 'yes'   # 두 답이 서로 안 덮음
    pc.run(today=date(2026, 12, 12))                                   # 밤 — 고른 줄이 이 공사로 옮겨 옴
    codes = {i['code']: i for i in pc.view('YG', False, False)['items']}
    assert 'G4101-ZZ' not in {i['code'] for i in pc.view('ZZ', False, False)['items']}
    assert codes['G4100-YG']['put'].get('제품대') == 2900000
    assert 'missing' not in [f['kind'] for f in codes['G4100-YG']['flags']]


def test_missing_none_and_unmark(db, monkeypatch):
    _missing_setup(monkeypatch, [{'d': '2026/11/03 -1', 'code': 'G4101-ZZ', 'partner': '엘림공조', 's': 2900000}])
    pc.run(today=date(2026, 12, 11))
    it = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    pc.mark_missing('G4100-YG', 'claim', '영규', line_ids=[it['cands'][0]['id']])
    assert len(pc._links()) == 1
    pc.unmark_missing('G4100-YG')                                      # 되돌리면 이은 줄도 풀림
    assert pc._links() == {}
    pc.mark_missing('G4100-YG', 'none', '영규')
    pc.run(today=date(2026, 12, 12))
    assert 'G4100-YG' not in {i['code'] for i in pc.view('YG', False, False)['items']}


def test_rejected_purchase_becomes_candidate(db, monkeypatch):
    """남의 공사(G4200-MJ)로 잘못 들어간 매입 — MJ 가 [아니에요] 하면 진짜 담당(YG)의 후보로 보인다."""
    rows = [{'d': '2026/11/03 -1', 'code': 'G4200-MJ', 'partner': '삼한공조', 's': 3100000}]
    _missing_setup(monkeypatch, rows)
    pc.run(today=date(2026, 12, 11))
    mj = next(i for i in pc.view('MJ', False, False)['items'] if i['code'] == 'G4200-MJ')
    pc.mark('G4200-MJ', mj['fp'], 'no', '민정', memo='우리 현장 것 아님')
    pc.run(today=date(2026, 12, 12))
    yg = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    assert [(c['code'], c['why']) for c in yg['cands']] == [('G4200-MJ', '담당이 아니라고 한 매입')]


def test_missing_due():
    assert not pc.missing_due('2026-11-05', date(2026, 12, 9)) and pc.missing_due('2026-11-05', date(2026, 12, 10))
    assert pc.missing_due('2026-12-20', date(2027, 1, 10)) and not pc.missing_due('x', date(2027, 1, 10))


# ── 조용한 실패 점검 반영(12-01) ──
def test_claim_is_reasked_when_its_link_is_gone(db, monkeypatch):
    """[아니에요] 한 담당이 되돌려도, 진짜 담당이 '제품 매입' 답으로 이은 줄은 남는다. 이은 줄이 풀리면 다시 묻는다."""
    rows = [{'d': '2026/11/03 -1', 'code': 'G4200-MJ', 'partner': '삼한공조', 's': 3100000}]
    _missing_setup(monkeypatch, rows)
    pc.run(today=date(2026, 12, 11))
    mj = next(i for i in pc.view('MJ', False, False)['items'] if i['code'] == 'G4200-MJ')
    pc.mark('G4200-MJ', mj['fp'], 'no', '민정')
    pc.run(today=date(2026, 12, 12))
    yg = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    pc.mark_missing('G4100-YG', 'claim', '영규', line_ids=[yg['cands'][0]['id']])
    with pytest.raises(ValueError):                                     # 안 보낸 답이 있으면 덮지 않음
        pc.mark_missing('G4100-YG', 'none', '샛별')
    pc.unmark('G4200-MJ')                                              # MJ 가 자기 답을 되돌려도
    assert list(pc._links().values()) == [('G4100-YG', 'G4200-MJ')]     # YG 가 이은 줄은 그대로
    with pc._conn() as conn:                                           # 누가 줄을 지우면
        conn.execute('DELETE FROM purchase_links')
    v = next(i for i in pc.view('YG', False, False)['items'] if i['code'] == 'G4100-YG')
    assert v['state'] == 'ask' and v['miss'] is None                   # '이었어요'로 남지 않고 다시 묻는다


def test_canceled_project_lines_are_candidates_and_watched(db, monkeypatch):
    """코드를 다시 매기며 옛 코드를 취소로 남긴 경우 — 옛 코드 매입이 새 공사의 후보, 새 공사 담당에게도 보임."""
    import dashboard.services.project_checks as pchk
    monkeypatch.setattr(pchk, 'est_costs', lambda: {'R4296-JK': {'cost': {'제품대': 4000000}}})
    recs = [rec(**{'프로젝트 코드': 'R4296-JSH', '공사 확정': '', '수금 관련 특이사항': '취소'}),
            rec(**{'프로젝트 코드': 'R4296-JK', '공사 시작': '2026-11-05'})]
    _setup(monkeypatch, recs, [{'d': '2026/11/04 -1', 'code': 'R4296-JSH', 'partner': '엘림공조', 's': 3900000}])
    pc.run(today=date(2026, 12, 11))
    jk = {i['code']: i for i in pc.view('JK', False, False)['items']}
    assert jk['R4296-JSH']['watch'] and jk['R4296-JSH']['cands_code'] == ['R4296-JK']
    assert [(c['code'], c['why']) for c in jk['R4296-JK']['cands']] == [('R4296-JSH', '취소된 공사')]


def test_watcher_cannot_overwrite_owner_answer(db, monkeypatch):
    recs = [rec(**{'프로젝트 코드': 'R4296-JK'})]
    _setup(monkeypatch, recs, [{'d': '2026/11/10 -1', 'code': 'R4296-JSH', 'partner': '엘림공조', 's': 2000000}])
    pc.run(today=TODAY)
    it = pc.view('JSH', False, False)['items'][0]
    pc.mark('R4296-JSH', it['fp'], 'no', '정수')
    with pytest.raises(ValueError):
        pc.mark('R4296-JSH', it['fp'], 'link', '재경', link_code='R4296-JK')


def test_missing_uses_confirm_date_when_start_blank_and_counts_skips(db, monkeypatch):
    _missing_setup(monkeypatch, [], start='', **{'공사 확정': '2026-11-03'})
    pc.run(today=date(2026, 12, 11))
    assert [i['code'] for i in pc.view('YG', False, False)['items']] == ['G4100-YG']
    _missing_setup(monkeypatch, [], est=0)
    pc.run(today=date(2026, 12, 11))
    assert pc.result()['missing_skip']['견적 원가 칸 없음'] == 2      # G4100(견적 0)·G4200(견적 없음, 시작일 대신 확정일)
