# -*- coding: utf-8 -*-
"""[부담자 설정] 부가세 포함 입력 (2026-12-04 — '부가세 포함 천만원'은 공급가액이 딱 떨어지지 않는다).

칸 금액은 늘 받을 돈(부가세 포함). 포함으로 넣으면 넣은 값 그대로 저장하고, 공급가액 = 반올림, 세액 = 받을 돈 − 공급가액.
합계 점검(share_check)은 받을 돈 합이 저장 뒤 총액 2 와 정확히 같으면 별도 합 비교를 건너뛴다 — 창(JS shareCheck)·
저장 경고·밤 정합성 점검(split_problems)이 같은 판정을 쓴다. 금액·이름은 모두 지어낸 값.
"""
import json
import os
import random
import shutil
import subprocess

import pytest

from dashboard.services import payer_split as ps
from dashboard.services.project_service import _calculate_total2

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
JS = os.path.join(ROOT, 'dashboard', 'src', 'js', 'utils', 'payerSplit.js')


def _rec(t1, cells, t2=None, vat=True):
    rec = {'프로젝트 코드': 'G9001-XX', '총액 1': t1, '부가세': vat,
           '계약금': 0, '중도금': 0, '잔금': 0,
           '계약금 부담자': '-', '중도금 부담자': '-', '잔금 부담자': '-'}
    for stage, cell in cells.items():
        rec[f'{stage} 부담자'] = cell
    payers = list(ps.stage_payers(rec).values())
    rec['총액 2'] = ps.expected_total2(rec, payers) if t2 is None else t2
    rec['사업자명'] = ps.split_biz_value(ps.stage_payers(rec))
    return rec


def _p(amount, vat_free=False, method='계산서'):
    return {'amount': amount, 'vat_free': vat_free, 'method': '현금' if vat_free else method}


# ── 공급가액·세액 ─────────────────────────────────────────────
def test_ten_million_gross_parts():
    assert ps.payer_vat_parts(10_000_000) == (9_090_909, 909_091)
    assert ps.payer_vat_parts('10,000,000') == (9_090_909, 909_091)
    assert ps.payer_vat_parts(10_000_000, vat_free=True) == (10_000_000, 0)   # 현금 · 부가세 없음 = 환산 없음
    assert ps.payer_vat_parts(10_000_000, ratio=1.0) == (10_000_000, 0)       # 부가세 없는 공사
    # payer_supply(계산서 요청 창의 남은 공급가 계산에 쓰임)와 같은 공급가액
    assert ps.payer_supply(_p(10_000_000), 1.1) == 9_090_909


def test_parts_always_sum_to_gross():
    rnd = random.Random(20261204)
    for _ in range(3000):
        g = rnd.randint(1_000, 300_000_000)
        supply, vat = ps.payer_vat_parts(g)
        assert supply + vat == g and vat >= 0


def test_total1_9090909_gives_exact_ten_million():
    """총액 1 을 9,090,909 로 넣으면 총액 2 = 9,999,999 → 끝자리 9원 보정으로 정확히 10,000,000."""
    assert _calculate_total2(9_090_909.0, True) == 10_000_000
    rec = {'총액 1': 9_090_909, '부가세': True}
    assert ps.expected_total2(rec, []) == 10_000_000
    assert ps.expected_total2(dict(rec, 부가세=False), []) == 9_090_909


# ── 합계 점검 ────────────────────────────────────────────────
def test_gross_input_two_and_three_payers_no_false_warning():
    """포함 금액으로 총액 2 를 딱 맞춰 나누면(사람별 공급가는 1원씩 반올림) 경고가 없어야 한다."""
    rec = _rec(9_090_909, {})
    assert rec['총액 2'] == 10_000_000
    for shares in ([6_000_000, 4_000_000], [3_333_333, 3_333_333, 3_333_334], [10_000_000],
                   [1_234_567, 8_765_433], [5_000_001, 2_499_999, 2_500_000]):
        payers = [_p(a) for a in shares]
        assert ps.share_check(payers, rec) == '', shares
        assert ps.share_check(payers, rec, 'gross') == '', shares


def test_exact_gross_never_warns_even_single_payer_with_end_digit_fix():
    """부담자 1명 + 총액 2 끝자리 보정: 별도 합이 총액 1 과 2원 어긋나도(허용 1원) 받을 돈 합이 총액 2 와 같으면 통과."""
    t1 = 29    # 29 + 2 = 31 → 끝자리 1 보정 → 30. 30/1.1 = 27 (총액 1 과 2 차이)
    assert _calculate_total2(float(t1), True) == 30
    rec = {'총액 1': t1, '총액 2': 30, '부가세': True}
    assert ps.share_check([_p(30)], rec) == ''
    # 실제 크기 금액으로 전수: 총액 1 무작위 × 1~3명, 포함 금액 합 = 총액 2 → 늘 통과
    rnd = random.Random(7)
    for _ in range(4000):
        t1 = rnd.randint(100_000, 90_000_000)
        t2 = int(_calculate_total2(float(t1), True))
        n = rnd.randint(1, 3)
        cuts = sorted(rnd.randint(1_000, t2 - 1_000) for _ in range(n - 1))
        shares = [b - a for a, b in zip([0] + cuts, cuts + [t2])]
        if min(shares) <= 0:
            continue
        rec = {'총액 1': t1, '총액 2': t2, '부가세': True}
        assert ps.share_check([_p(a) for a in shares], rec) == '', (t1, shares)


def test_gross_basis_message_and_supply_basis_message():
    rec = _rec(9_090_909, {})
    payers = [_p(6_000_000), _p(3_000_000)]           # 100만 모자람
    m_gross = ps.share_check(payers, rec, 'gross')
    assert m_gross == '부담액 합계(VAT 포함) 9,000,000원이 공사 총액(총액2: 10,000,000원)과 +1,000,000원 다릅니다.'
    m_supply = ps.share_check(payers, rec)
    assert m_supply.startswith('부담액 합계(VAT 별도) 8,181,818원') and '총액1' in m_supply
    assert bool(m_gross) == bool(m_supply)


def test_gross_basis_requires_exact_total():
    """VAT 포함으로 넣을 땐 1~3원 모자라도 경고 — 사람별 공급가 반올림이 부족분을 감추지 않게(12-04 점검).
    기본(별도) 판정은 예전처럼 느슨해서 밤 정합성 점검이 저장 때 통과한 값을 잡는 일은 없다."""
    rec = _rec(9_090_909, {})
    for shares in ([5_000_000, 4_999_999], [3_333_333, 3_333_333, 3_333_331], [9_999_998], [5_000_000, 5_000_001]):
        payers = [_p(a) for a in shares]
        assert ps.share_check(payers, rec, 'gross').startswith('부담액 합계(VAT 포함)'), shares
    assert ps.share_check([_p(5_000_000), _p(4_999_999)], rec) == ''      # 기본 판정은 반올림 허용 그대로


def test_supply_input_rule_unchanged():
    """별도로 넣던 방식(받을 돈 = 별도 금액 × 1.1 반올림)은 예전과 같은 판정."""
    rec = _rec(20_000_000, {})
    ok = [_p(round(12_345_678 * 1.1)), _p(round(7_654_322 * 1.1))]
    assert ps.share_check(ok, rec) == ''
    bad = [_p(round(12_345_678 * 1.1)), _p(round(7_000_000 * 1.1))]
    assert '(VAT 별도)' in ps.share_check(bad, rec)
    # 총액 2 만 따로 고쳐진 공사 — 받을 돈 합이 저장 뒤 총액 2 와 같아도 시트 총액 2 와 다르면 알린다
    rec2 = dict(rec, **{'총액 2': 21_500_000})
    assert ps.share_check([_p(11_000_000), _p(11_000_000)], rec2).startswith('부담액 합계(받을 돈) 22,000,000원')


def test_vat_free_row_mixed_with_gross_input():
    """'현금 · 부가세 없음' 600만 + 포함 금액으로 넣은 나머지 — 부가세 없는 몫은 환산 없이 그대로."""
    t1 = 16_000_000
    want = int(_calculate_total2(float(t1), True, 6_000_000))     # 6,000,000 + 11,000,000
    assert want == 17_000_000
    payers = [_p(6_000_000, vat_free=True), _p(11_000_000)]
    rec = {'총액 1': t1, '총액 2': 17_600_000, '부가세': True}     # 시트 총액 2 는 저장 전 옛 값
    assert ps.expected_total2(rec, payers) == want
    assert ps.share_check(payers, rec, 'gross') == ''
    assert ps.payer_vat_parts(6_000_000, vat_free=True) == (6_000_000, 0)
    short = [_p(6_000_000, vat_free=True), _p(10_000_000)]
    assert '총액2: 17,000,000원' in ps.share_check(short, rec, 'gross')


def test_no_vat_project_ignores_basis():
    rec = {'총액 1': 10_000_000, '총액 2': 10_000_000, '부가세': False}
    assert ps.share_check([_p(4_000_000), _p(6_000_000)], rec, 'gross') == ''
    assert ps.share_check([_p(4_000_000), _p(5_000_000)], rec, 'gross').startswith('부담액 합계 9,000,000원')


def test_plan_payers_gross_saved_as_is_and_night_check_agrees():
    """포함으로 넣은 10,000,000 은 칸에 그대로 적히고, 저장을 통과한 값은 밤 정합성 점검에도 걸리지 않는다."""
    base = _rec(9_090_909, {})
    rows = [{'role': '본점', 'name': '가나상사', 'amount': '6000000', 'method': '계산서'},
            {'role': '지점', 'name': '다라상사', 'amount': '4000000', 'method': '계산서'}]
    plan, errs, warns = ps.plan_payers(rows, base, 'gross')
    assert not errs and warns == []
    assert ps.format_payer_cell(plan['계약금']) == '본점 · 가나상사 · 6,000,000 · 계산서'
    assert ps.format_payer_cell(plan['잔금']) == '지점 · 다라상사 · 4,000,000 · 계산서'
    saved = _rec(9_090_909, {s: ps.format_payer_cell(p) for s, p in plan.items()})
    assert not any('부담액 합계' in x for x in ps.split_problems(saved))
    # 틀린 합은 저장 경고(포함 기준 문구)와 밤 점검(기본 문구)이 함께 잡는다
    rows[1]['amount'] = '3000000'
    plan2, errs2, warns2 = ps.plan_payers(rows, base, 'gross')
    assert not errs2 and len(warns2) == 1 and '(VAT 포함)' in warns2[0]
    saved2 = _rec(9_090_909, {s: ps.format_payer_cell(p) for s, p in plan2.items()}, t2=10_000_000)
    assert any('부담액 합계' in x for x in ps.split_problems(saved2))
    # basis 를 안 주거나 모르는 값이면 예전 문구
    assert '(VAT 별도)' in ps.plan_payers(rows, base)[2][0]
    assert '(VAT 별도)' in ps.plan_payers(rows, base, 'zzz')[2][0]


def test_api_passes_basis(monkeypatch):
    from flask import Flask
    from dashboard.blueprints import invoice_mgmt as im
    app = Flask(__name__)
    app.secret_key = 't'
    base = _rec(9_090_909, {})
    seen = {}
    monkeypatch.setattr(im, '_payer_rec_from_sheet', lambda code: dict(base))
    real = ps.plan_payers

    def spy(rows, rec, basis='supply'):
        seen['basis'] = basis
        return real(rows, rec, basis)
    monkeypatch.setattr(ps, 'plan_payers', spy)
    monkeypatch.setattr(ps, 'save_payers', lambda code, plan: (_ for _ in ()).throw(AssertionError('저장하면 안 됨')))
    monkeypatch.setattr(ps, 'normalize_payer_names', lambda plan: plan)
    rows = [{'role': '본점', 'name': '가나상사', 'amount': '6000000'},
            {'role': '지점', 'name': '다라상사', 'amount': '3000000'}]
    view = im.api_payers_save
    view = getattr(view, '__wrapped__', view)
    for body, want_basis, word in (({'payers': rows, 'basis': 'gross'}, 'gross', 'VAT 포함'),
                                   ({'payers': rows}, 'supply', 'VAT 별도'),
                                   ({'payers': rows, 'basis': 'x'}, 'supply', 'VAT 별도')):
        with app.test_request_context('/api/invoice/payers/G9001-XX', method='POST', json=body):
            resp = view('G9001-XX')
        resp, status = resp if isinstance(resp, tuple) else (resp, resp.status_code)
        text = json.dumps(resp.get_json(), ensure_ascii=False)
        assert status == 409 and 'PAYER_TOTAL_CHECK' in text, (body, text)
        assert seen['basis'] == want_basis and word in text, (body, text)


# ── JS 미러(utils/payerSplit.js) — 창이 쓰는 규칙이 서버와 같은가 ─────────────────
_NODE = r'''
import { pathToFileURL } from 'node:url';
const m = await import(pathToFileURL(process.argv[2]).href);
const cases = JSON.parse(process.argv[3]);
const out = { check: [], parts: [], trips: [] };
for (const c of cases.check) {
  const r = m.shareCheck(c.payers.map((p) => ({ amount: p.amount, vatFree: p.vat_free })),
    { total1: c.t1, total2: c.t2, vatSep: c.vat, basis: c.basis });
  out.check.push({ ok: r.ok, kind: r.kind, want: r.want, supply: r.supply, gross: r.gross });
}
for (const g of cases.parts) { const p = m.payerVatParts(g, true, false); out.parts.push([p.supply, p.vat]); }
// 전환 왕복: (가) 포함으로 넣음 → 별도 → 포함, (나) 별도로 넣음 → 포함 → 별도, (다) 저장된 줄(짝 있음) 왕복
for (const t of cases.trips) {
  let st = { basis: t.basis, value: t.value, pairGross: t.pairGross || 0,
    pairSupply: t.pairSupply == null ? '' : t.pairSupply, vatFree: !!t.vatFree };
  const g0 = m.payerRowGross(st, true);
  const seen = [st.value];
  let cur = t.basis;
  for (let i = 0; i < 4; i += 1) {
    const to = cur === 'gross' ? 'supply' : 'gross';
    const nx = m.payerRowSwitch(st, to, true);
    st = { ...st, basis: to, value: nx.value, pairGross: nx.pairGross, pairSupply: nx.pairSupply == null ? '' : nx.pairSupply };
    cur = to;
    seen.push(st.value);
  }
  out.trips.push({ g0, gEnd: m.payerRowGross(st, true), seen });
}
console.log(JSON.stringify(out));
'''


@pytest.fixture(scope='module')
def js(tmp_path_factory):
    node = shutil.which('node')
    if not node:
        pytest.skip('node 없음')
    rnd = random.Random(1204)
    check = []
    for _ in range(600):
        t1 = rnd.randint(100_000, 60_000_000)
        vat = rnd.random() < 0.85
        n = rnd.randint(1, 3)
        vf_i = rnd.randrange(n) if vat and rnd.random() < 0.25 else -1
        payers = [{'amount': 0, 'vat_free': i == vf_i} for i in range(n)]
        mode = rnd.choice(['gross_exact', 'supply_exact', 'off_small', 'off_big'])
        vf_amt = rnd.randint(100_000, max(100_001, t1 // 2)) if vf_i >= 0 else 0
        if vf_i >= 0:
            payers[vf_i]['amount'] = vf_amt
        rest = [p for p in payers if not p['vat_free']]
        t2 = int(_calculate_total2(float(t1), vat, vf_amt if vat else 0))
        if rest:
            if mode == 'supply_exact' and vat:
                pool = t1 - vf_amt
                cuts = sorted(rnd.randint(1, pool) for _ in range(len(rest) - 1))
                for p, (a, b) in zip(rest, zip([0] + cuts, cuts + [pool])):
                    p['amount'] = int(round((b - a) * 1.1))
            else:
                pool = t2 - vf_amt
                cuts = sorted(rnd.randint(1, pool) for _ in range(len(rest) - 1))
                for p, (a, b) in zip(rest, zip([0] + cuts, cuts + [pool])):
                    p['amount'] = b - a
                if mode == 'off_small':
                    rest[0]['amount'] += rnd.choice([-4, -3, -2, -1, 1, 2, 3, 4])
                elif mode == 'off_big':
                    rest[0]['amount'] += rnd.choice([-1, 1]) * rnd.randint(5, 900_000)
        sheet_t2 = t2 if rnd.random() < 0.9 else t2 + rnd.choice([-50_000, 7, 300_000])
        check.append({'t1': t1, 't2': sheet_t2, 'vat': vat, 'payers': payers,
                      'basis': rnd.choice(['supply', 'gross'])})
    parts = [10_000_000, 1_000_005, 11, 5, 999_999] + [rnd.randint(1_000, 99_999_999) for _ in range(300)]
    trips = [{'basis': 'gross', 'value': 10_000_000}, {'basis': 'gross', 'value': 1_000_005},
             {'basis': 'gross', 'value': 6_000_000, 'vatFree': True},
             {'basis': 'supply', 'value': 9_090_909},
             # 저장된 줄: 받을 돈 10,000,000(별도 9,090,909 로 보임) — 손 안 대고 왕복
             {'basis': 'supply', 'value': 9_090_909, 'pairGross': 10_000_000, 'pairSupply': 9_090_909},
             {'basis': 'supply', 'value': 0}]
    trips += [{'basis': rnd.choice(['gross', 'supply']), 'value': rnd.randint(1_000, 99_999_999)} for _ in range(300)]
    cases = {'check': check, 'parts': parts, 'trips': trips}
    script = tmp_path_factory.mktemp('payerjs') / 'run.mjs'
    script.write_text(_NODE, encoding='utf-8')
    arg = tmp_path_factory.mktemp('payerjs_in') / 'cases.json'
    arg.write_text(json.dumps(cases), encoding='utf-8')
    # 명령줄 길이 제한을 피하려고 파일로 넘긴다
    runner = _NODE.replace('JSON.parse(process.argv[3])',
                           "JSON.parse((await import('node:fs')).readFileSync(process.argv[3], 'utf8'))")
    script.write_text(runner, encoding='utf-8')
    res = subprocess.run([node, str(script), JS, str(arg)], capture_output=True, text=True, encoding='utf-8')
    assert res.returncode == 0, res.stderr
    return cases, json.loads(res.stdout)


def test_js_share_check_matches_python(js):
    cases, out = js
    kinds = set()
    for c, r in zip(cases['check'], out['check']):
        rec = {'총액 1': c['t1'], '총액 2': c['t2'], '부가세': c['vat']}
        payers = [dict(p, method='현금' if p['vat_free'] else '계산서') for p in c['payers']]
        msg = ps.share_check(payers, rec, c['basis'])
        assert r['ok'] == (msg == ''), (c, r, msg)
        if c['basis'] == 'supply':      # 포함 기준은 같거나 더 엄격
            assert not msg or ps.share_check(payers, rec, 'gross')
        if c['vat']:
            assert r['want'] == ps.expected_total2(rec, payers), c
            assert r['supply'] == sum(ps.payer_supply(p, 1.1) for p in payers), c
        want_kind = ('' if not msg else 'supply' if ('(VAT 별도)' in msg or '(VAT 포함)' in msg)
                     else 'total2' if '(받을 돈)' in msg else 'flat')
        assert r['kind'] == want_kind, (c, r, msg)
        kinds.add(r['kind'])
    assert kinds == {'', 'supply', 'total2', 'flat'}      # 네 갈래가 모두 시험됨


def test_js_vat_parts_match_python(js):
    cases, out = js
    for g, got in zip(cases['parts'], out['parts']):
        assert tuple(got) == ps.payer_vat_parts(g), g
        assert sum(got) == g
    assert out['parts'][0] == [9_090_909, 909_091]


def test_js_basis_switch_round_trip_keeps_money(js):
    """입력 기준을 몇 번을 바꿔도 받을 돈은 1원도 안 바뀌고, 같은 기준으로 돌아오면 금액 칸 숫자도 처음 그대로."""
    cases, out = js
    for t, r in zip(cases['trips'], out['trips']):
        assert r['gEnd'] == r['g0'], (t, r)
        assert r['seen'][0] == r['seen'][2] == r['seen'][4], (t, r)
        assert r['seen'][1] == r['seen'][3], (t, r)
    assert out['trips'][0]['seen'][:2] == [10_000_000, 9_090_909]     # 포함 → 별도
    assert out['trips'][2]['seen'][:2] == [6_000_000, 6_000_000]      # 현금 · 부가세 없음 = 환산 없음
    assert out['trips'][4]['seen'][:2] == [9_090_909, 10_000_000] and out['trips'][4]['g0'] == 10_000_000
    assert out['trips'][5]['seen'] == [0, 0, 0, 0, 0]                 # 빈 줄은 빈 줄
