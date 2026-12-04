# -*- coding: utf-8 -*-
"""수금 칸 값 ≠ 메모 입금 합 정합성 점검 (2026-11-16 상태 머신 점검)."""
import sys

sys.path.insert(0, '.')

import pytest

from dashboard.services import invariant_checks as ic
from dashboard.services.payment_note_sum import cell_note_mismatch, note_amount_total

F2L = {'계약금': 'V', '중도금': 'W', '잔금': 'X'}


@pytest.mark.parametrize('note,expect', [
    ('하나,11/05, 04:43\n255******31304\n입금3,573,029원\n신한14322878\n카드 실결제 3,625,600원\n수수료 52,571원', 3625600),
    ('2026/08/19 09:23\n입금 3,595,000원\n다모아백화점\n출금 -1,529,000원 (2대 반품 환불, 순액 2,066,000)', 2066000),
    ('2026/09/04\n입금 3,000,000원\n라은정\n· 통합 3,800,000원 분할\n\n하나,09/08, 15:00\n255******31304\n출금3,000,000원\n'
     '라은정\n\n2026/09/08\n입금 3,000,000원\n라은정', 3000000),
    ('일시 04/30, 08:45\n입금 1,805,549원\n계좌번호 255******31304', 1805549),
    ('하나,10/28, 14:33\n입금500,000원\n심민경\n\n하나,11/03, 14:59\n출금500,000원\n심민경', 0),
    ('입금일: \n입금자: ', None),                                            # 옛 빈 틀
    ('⚠ 입금 지정 이상징후 이력 입금 9,999원\n2026/11/01\n입금 100,000원', 100000),
    ('◆ 부담자 A\n2026/11/01\n입금 100,000원\n\n2026-11-02 R>G 매출이동 (하나 → 기업 법인 간 이체 · 처리 SB)', 100000),
    ('', None), (None, None),
])
def test_note_amount_total(note, expect):
    assert note_amount_total(note) == expect


def test_cell_note_mismatch():
    assert cell_note_mismatch(3625600, '입금3,573,029원\n카드 실결제 3,625,600원') is None
    assert cell_note_mismatch('₩3,000,000', '입금 2,000,000원') == 2000000
    assert cell_note_mismatch(0, '입금일: ') is None


@pytest.mark.parametrize('value, expect', [
    (4730000.0, 4730000), ('4730000.0', 4730000), (4730000, 4730000),     # 캐시의 소수 꼴(12-04 G4123-MJ)
    ('4,730,000', 4730000), ('4,730,000원', 4730000), ('₩3,000,000', 3000000), (' 1 000 ', 1000),
    ('', 0), (None, 0), ('-', 0), ('-150,000', -150000), (-150000.0, -150000),
    (float('nan'), 0), ('3,000,000원(카드)', None), ('발행', None), (True, None),
])
def test_cell_amount(value, expect):
    from dashboard.services.payment_note_sum import cell_amount
    assert cell_amount(value) == expect


@pytest.mark.parametrize('value', [4730000.0, '4730000.0', '4,730,000', '4,730,000원', 4730000])
def test_same_amount_in_any_shape_is_not_a_mismatch(value):
    assert cell_note_mismatch(value, '2026/09/21 22:47\n입금 4,730,000원\n장명') is None


def test_real_difference_still_reported_and_unreadable_cell_is_skipped():
    assert cell_note_mismatch(4730000.0, '입금 4,000,000원') == 4000000
    assert cell_note_mismatch('', '입금 100,000원') == 100000                # 빈칸인데 메모에 입금 — 진짜 어긋남
    assert cell_note_mismatch('3,000,000원(카드)', '입금 100,000원') is None    # 금액으로 못 읽으면 비교하지 않음


def _rows(v, note, code='G4300-JW'):
    return [(4301, code, {'계약금': (v, note), '중도금': ('', ''), '잔금': ('', '')})]


def test_mismatch_rows_and_check_only_new():
    m = ic.note_sum_mismatches(_rows(1000000, '입금 500,000원'), F2L)
    assert len(m) == 1 and m[0][1] == 'G4300-JW' and 'V4301' in m[0][2] and '500,000' in m[0][2]
    ctx = {'note_sum_mismatches': m, 'known_note_sum': set()}
    assert [v['title'] for v in ic.check_note_sum(ctx)] == ['G4300-JW']
    ctx['known_note_sum'] = {m[0][0]}
    assert ic.check_note_sum(ctx) == []
    assert ic.check_note_sum in ic.INVARIANTS


class _RC:
    def __init__(self):
        self.sets = {}

    def exists(self, k):
        return k in self.sets

    def sadd(self, k, *v):
        self.sets.setdefault(k, set()).update(v)

    def smembers(self, k):
        return self.sets.get(k, set())

    def scan_iter(self, *a, **k):
        return iter(())


def _ctx(monkeypatch, reads, rc):
    import dashboard.utils.redis_client as rcm
    import dashboard.services.project_service as ps
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': rc})())
    monkeypatch.setattr(ps, 'get_project_records', lambda *a, **k: [])
    monkeypatch.setattr(ic, '_read_sheet_cells', lambda: [])
    monkeypatch.setattr(ic, '_read_sheet_formulas', lambda: [])
    monkeypatch.setattr(ic, 'main_field_to_letter', lambda: F2L, raising=False)
    import dashboard.utils.google_sheets as gs
    monkeypatch.setattr(gs, 'main_field_to_letter', lambda: F2L)
    it = iter(reads)
    monkeypatch.setattr(ic, '_read_stage_cells_with_notes', lambda: next(it))
    monkeypatch.setattr(ic.time, 'sleep', lambda s: None)
    return ic.build_context()


def test_first_run_seeds_known(monkeypatch):
    rc = _RC()
    ctx = _ctx(monkeypatch, [_rows(1000000, '입금 500,000원')], rc)
    assert ic.check_note_sum(ctx) == []                                  # 처음 있던 건 기준
    assert any(k.startswith('notesum:') for k in rc.sets[ic._NOTE_KNOWN_KEY])


def test_new_mismatch_rechecked(monkeypatch):
    rc = _RC()
    rc.sets[ic._NOTE_KNOWN_KEY] = {'__seeded__'}
    # 첫 읽기엔 어긋남, 다시 읽으니 맞음(입금 기록 도중) → 알림 없음
    ctx = _ctx(monkeypatch, [_rows(1000000, '입금 500,000원'), _rows(1000000, '입금 1,000,000원')], rc)
    assert ic.check_note_sum(ctx) == []
    # 다시 읽어도 그대로 → 알림
    ctx = _ctx(monkeypatch, [_rows(1000000, '입금 500,000원'), _rows(1000000, '입금 500,000원')], rc)
    assert len(ic.check_note_sum(ctx)) == 1


if __name__ == '__main__':
    sys.exit(pytest.main([__file__, '-v']))


def test_unreadable_cell_is_logged_and_skipped(caplog):
    import logging
    from dashboard.services.payment_note_sum import cell_unreadable
    assert cell_unreadable('미정', '입금 100,000원') and not cell_unreadable('', '입금 100,000원')
    assert not cell_unreadable('미정', '입금일: ')                     # 메모에 금액이 없으면 비교 대상 아님
    with caplog.at_level(logging.WARNING):
        assert ic.note_sum_mismatches(_rows('미정', '입금 100,000원'), f2l=F2L) == []
    assert any('읽지 못해' in r.getMessage() and 'G4300-JW' in r.getMessage() for r in caplog.records)


# ── 한 번 입금이 여러 공사 몫 (2026-12-05 가 안) ──
LB = '2025/09/01 12:49\n입금 5,500,000원\n리드브릿\n452***38801011\n기업'      # 운영 사례 꼴(값은 예시)


def _cells(*items):
    """(행, 코드, 단계, 값, 메모) → note_sum_mismatches 입력."""
    rows = {}
    for row, code, stage, v, note in items:
        r = rows.setdefault(code, [row, code, {'계약금': ('', ''), '중도금': ('', ''), '잔금': ('', '')}])
        r[2][stage] = (v, note)
    return [tuple(r) for r in rows.values()]


def test_one_deposit_split_over_two_projects_is_ok():
    rows = _cells((2640, 'G2639-JW', '잔금', 4950000, LB), (2688, 'G2687-JW', '잔금', 550000.0, LB))
    assert ic.note_sum_mismatches(rows, F2L) == []


def test_split_that_does_not_add_up_is_still_reported_with_the_other_project():
    rows = _cells((2640, 'G2639-JW', '잔금', 4950000, LB), (2688, 'G2687-JW', '잔금', 500000, LB))
    m = ic.note_sum_mismatches(rows, F2L)
    assert {x[1] for x in m} == {'G2639-JW', 'G2687-JW'}
    msg = dict((x[1], x[2]) for x in m)['G2687-JW']
    assert '500,000원 ≠ 메모 합 5,500,000원' in msg and '같은 입금: G2639-JW 잔금' in msg


def test_plus_minus_one_won():
    rows = _cells((1, 'G1-A', '잔금', 4950001, LB), (2, 'G2-A', '잔금', 550000, LB))
    assert ic.note_sum_mismatches(rows, F2L) == []
    rows = _cells((1, 'G1-A', '잔금', 4950002, LB), (2, 'G2-A', '잔금', 550000, LB))
    assert len(ic.note_sum_mismatches(rows, F2L)) == 2


def test_cell_with_own_deposit_plus_shared_deposit():
    own = '2025/08/01 10:00\n입금 1,000,000원\n리드브릿'
    rows = _cells((1, 'G2639-JW', '잔금', 5950000, own + '\n\n' + LB), (2, 'G2687-JW', '잔금', 550000, LB))
    assert ic.note_sum_mismatches(rows, F2L) == []
    # 자기 입금 몫이 빠진 값이면 걸린다
    rows = _cells((1, 'G2639-JW', '잔금', 4950000, own + '\n\n' + LB), (2, 'G2687-JW', '잔금', 550000, LB))
    assert {x[1] for x in ic.note_sum_mismatches(rows, F2L)} == {'G2639-JW', 'G2687-JW'}


def test_three_projects_and_different_stages():
    six = '2025/10/02 09:15\n입금 6,000,000원\n(주)묶음상사\n452***38801011\n기업'
    rows = _cells((1, 'G1-A', '중도금', 3000000, six), (2, 'G2-A', '잔금', 2000000, six), (3, 'G3-A', '계약금', 1000000, six))
    assert ic.note_sum_mismatches(rows, F2L) == []
    # 한 공사의 두 단계 칸에 나눠 적힌 경우
    rows = _cells((1, 'G1-A', '중도금', 3000000, six), (1, 'G1-A', '잔금', 3000000, six))
    assert ic.note_sum_mismatches(rows, F2L) == []


def test_zero_share_is_not_accepted():
    # 입금 문자만 엉뚱한 공사에 붙고 칸 값은 0 — 합은 맞아도 맞음으로 넘기지 않는다
    rows = _cells((1, 'G1-A', '잔금', 5500000, LB), (2, 'G2-A', '잔금', 0, LB))
    assert [x[1] for x in ic.note_sum_mismatches(rows, F2L)] == ['G2-A']


def test_only_identical_blocks_with_time_are_grouped():
    no_time = '입금 5,500,000원\n리드브릿'
    rows = _cells((1, 'G1-A', '잔금', 4950000, no_time), (2, 'G2-A', '잔금', 550000, no_time))
    assert len(ic.note_sum_mismatches(rows, F2L)) == 2                  # 시각 없는 블록은 묶지 않음
    other = LB.replace('452***38801011', '452***38801099')
    rows = _cells((1, 'G1-A', '잔금', 4950000, LB), (2, 'G2-A', '잔금', 550000, other))
    assert len(ic.note_sum_mismatches(rows, F2L)) == 2                  # 글이 조금이라도 다르면 다른 입금
    spaced = '  2025/09/01 12:49 \n입금 5,500,000원\n\t리드브릿\n452***38801011\n기업  '
    rows = _cells((1, 'G1-A', '잔금', 4950000, LB), (2, 'G2-A', '잔금', 550000, spaced))
    assert ic.note_sum_mismatches(rows, F2L) == []                      # 줄 앞뒤 공백만 다른 것은 같은 입금


def test_unreadable_value_in_group_is_not_accepted():
    from dashboard.services.payment_note_sum import SharedDepositIndex
    idx = SharedDepositIndex([('G1-A', '잔금', 4950000, LB), ('G2-A', '잔금', '미정', LB)])
    ok, others = idx.resolve('G1-A', '잔금')
    assert ok is False and others == [('G2-A', '잔금')]


def test_index_failure_falls_back_to_single_cell(monkeypatch):
    import dashboard.services.payment_note_sum as pns

    class Boom:
        def __init__(self, *a, **k):
            raise RuntimeError('boom')
    monkeypatch.setattr(pns, 'SharedDepositIndex', Boom)
    rows = _cells((1, 'G2639-JW', '잔금', 4950000, LB), (2, 'G2687-JW', '잔금', 550000, LB))
    assert len(ic.note_sum_mismatches(rows, F2L)) == 2                  # 풀어 주지 못할 뿐 숨기지 않는다


def test_note_amount_total_unchanged_by_refactor():
    assert note_amount_total(LB) == 5500000
    assert note_amount_total('2025/08/01 10:00\n입금 1,000,000원\n\n' + LB) == 6500000


def test_same_deposit_twice_in_one_cell_is_not_accepted():
    rows = _cells((1, 'G1-A', '잔금', 9900000, LB + '\n\n' + LB), (2, 'G2-A', '잔금', 1100000, LB))
    assert len(ic.note_sum_mismatches(rows, F2L)) == 2


def test_duplicate_code_rows_are_not_grouped():
    from dashboard.services.payment_note_sum import SharedDepositIndex
    idx = SharedDepositIndex([('G1-A', '잔금', 100, LB), ('G1-A', '잔금', 4950000, LB), ('G2-A', '잔금', 550000, LB)])
    assert idx.resolve('G1-A', '잔금')[0] is False and idx.resolve('G2-A', '잔금')[0] is False


def test_resolve_error_reports_that_cell_only(monkeypatch, caplog):
    import logging
    import dashboard.services.payment_note_sum as pns
    monkeypatch.setattr(pns.SharedDepositIndex, 'resolve', lambda self, c, s: (_ for _ in ()).throw(ValueError('x')))
    rows = _cells((1, 'G2639-JW', '잔금', 4950000, LB), (2, 'G2687-JW', '잔금', 550000, LB),
                  (3, 'G3000-JW', '잔금', 100, '2025/01/01 10:00\n입금 200원'))
    with caplog.at_level(logging.WARNING):
        m = ic.note_sum_mismatches(rows, F2L)
    assert {x[1] for x in m} == {'G2639-JW', 'G2687-JW', 'G3000-JW'}     # 점검 전체를 잃지 않음
    assert any('판정 실패' in r.getMessage() for r in caplog.records)
