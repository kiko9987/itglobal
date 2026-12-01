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
