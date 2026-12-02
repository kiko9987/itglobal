"""견적 단가표 넣기 스크립트(12-02) — 엑셀 줄 해석. 엑셀·DB 없이 가짜 줄로만."""
import importlib.util
import os
import sqlite3

import pytest

_P = os.path.join(os.path.dirname(__file__), '..', '..', 'scripts', 'est_price_import.py')
_spec = importlib.util.spec_from_file_location('est_price_import', _P)
imp = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(imp)

HEAD3 = [('열1',), ('10월 추가할인적용',), ('대분류',)]


def test_parse_elim_brackets_phase_material():
    rows = HEAD3 + [
        ('싱글원형', '냉난방', '화이트', '31평', 'TW1100Y9SR [삼상]', 3873100, 2540000, None),
        ('PAC 기획 (재고상시보유)', '냉방', '미포함', '25평', 'PQ0900T2SF', 1858000, 1200000, '노란색강조'),
        ('싱글 일반', '냉방', '1WAY (무광)', '6평', None, None, None, None),       # 모델 없는 줄은 건너뜀
        ('싱글 일반', '냉방', '1WAY (무광)', '8평', 'TQ0322U2S', '-', 'x', None),   # 숫자 아님 → 빈 칸 + 경고
    ]
    warn = []
    out = imp.parse_elim(rows, warn)
    assert len(out) == 3
    a, b, c = out
    assert a['model'] == 'TW1100Y9SR' and a['model_raw'] == 'TW1100Y9SR [삼상]' and a['phase'] == '3상'
    assert a['direction'] == '원형' and a['pyeong'] == 31 and a['buy_vat_included'] == 1
    assert b['material'] == '미포함' and b['note'] == '노란색강조'
    assert c['list_price'] is None and c['buy_price'] is None and c['direction'] == '1Way'
    assert len(warn) == 1 and '최종판매가' in warn[0]


def test_parse_samhan_skips_footer_and_splits_phase():
    rows = HEAD3 + [
        ('360 CST UV신형 Wifi내장', '28', '3', 'AC100CS6PHH1SY', '3상', 2190000, '2.5', '20', '9/15', None),
        ('무풍벽걸이 냉난방', '7', '1', 'AR60F07C11WS', 'R32', 1150000, '실내전원', None, '6/12', '무풍'),
        ('전국1등 스타파트너 (주)삼한공조시스템',),
    ]
    out = imp.parse_samhan(rows, [])
    assert len(out) == 2
    assert out[0]['phase'] == '3상' and out[0]['direction'] == '원형' and out[0]['list_price'] is None
    assert out[0]['buy_price'] == 2190000 and out[0]['pipe_spec'] == '9/15' and out[0]['breaker'] == '20'
    assert out[1]['phase'] == '' and out[1]['subkind'] == 'R32' and out[1]['power_cable'] == '실내전원'


def test_parse_carrier_blocks_and_vat_unknown():
    r = [None] * 18
    r[0:6] = ['벽걸이 인버터 냉방기 R32', '6', 'DARB-0061GAWSD(1) 26년', 496000, 450000, 46000]
    r[7:13] = ['중대형 인버터 냉난방', '30(24)', 'DAMQ-1102KAWSX(삼상)', 1700000, '-', '-']
    r[14:18] = ['천장형 옵션', '-', '유선리모컨', 50000]
    out = imp.parse_carrier([('t',), ('b',), ('h',), tuple(r)], [])
    assert [(o['model'], o['material'], o['buy_price'], o['category']) for o in out] == [
        ('DARB-0061GAWSD', '포함', 496000, 'single'), ('DARB-0061GAWSD', '미포함', 450000, 'single'),
        ('DAMQ-1102KAWSX', '포함', 1700000, 'single'), ('유선리모컨', '', 50000, 'accessory')]
    assert all(o['buy_vat_included'] is None for o in out)      # VAT 표기가 없어 원가는 모름
    assert out[2]['phase'] == '3상' and out[0]['note'] == '자재비 46000'


def test_parse_b_split_single_multi():
    head = (None, '병합', '품명', '구분1', '구분2', '구분3', '구분4', '구분5', '평형', '모델명', '출하가', 'MULTI 능력')
    rows = [head,
            (None, 'x', '스탠드_냉방기 (4등급)', 'SINGLE', '스탠드_냉방기', '(4등급)', '단상', '일반', '23_(4등급)',
             'AP083CSPDBC1S', 1130000, None),
            (None, 'x', '벽걸이', 'SINGLE', '벽걸이_냉난방기', '(3등급)', '2.5SQ', '일반', '11_(3등급)', 'AR11C9180HZS', 990000, None),
            (None, 'x', '_4WAY ', 'MULTI실내기', '_4WAY', None, '-', '일반', '블랙 23', ' AM083BN4DBH1', 1083500, 8300),
            (None, 'x', 'DVM_ECO ', 'MULTI실외기', 'DVM_ECO', None, '3상', '일반', '4 (3상)', 'AM040BXMDHH1', 2750000, 11000),
            (None, '/', ' ', None, None, None, None, None, None, None, None, None)]
    single, multi, seen = imp.parse_b(rows, [])
    assert [(s['model'], s['buy_price'], s['list_price'], s['phase'], s['power_cable']) for s in single] == [
        ('AP083CSPDBC1S', 1130000, None, '단상', ''), ('AR11C9180HZS', 990000, None, '', '2.5SQ')]
    assert [(m['category'], m['model'], m['list_price'], m['buy_price'], m['multi_capacity_w']) for m in multi] == [
        ('multi_in', 'AM083BN4DBH1', 1083500, None, 8300), ('multi_out', 'AM040BXMDHH1', 2750000, None, 11000)]
    assert multi[0]['direction'] == '4Way' and multi[1]['pyeong'] is None      # 실외기 '4 (3상)' 은 마력이라 평 아님


def test_parse_table23_and_labor():
    t23 = [('종류', '구분', '견적명', '병합', '설치비'),
           ('천장형_냉난방기', '4Way / 28_(단상)', '40평형', '천장형_냉난방기/4Way / 28_(단상)', 380000),
           (None, None, None, '/', None)]
    out = imp.parse_table23(t23, [])
    assert len(out) == 1 and out[0]['pyeong_from'] == 28 and out[0]['status'] == 'candidate'
    assert out[0]['source_key'] == 'b-t23:천장형_냉난방기/4Way / 28_(단상)'
    blank = [()] * 6
    sheets = {t: blank + [(None, None, '배관', 12, None, 'm', 22000, 0, None),
                          (None, None, '장비임대료', None, None, None, None, 0, '현장사용시 별도')] for t in imp.est.LABOR_TRADES}
    lab = imp.parse_labor(sheets, [])
    assert len(lab) == 12 and lab[0]['code'] == '천싱-001' and lab[0]['spec'] == '12'
    assert lab[1]['price'] is None                                   # 빈 단가는 0 이 아니라 빈 칸
    assert len({x['source_key'] for x in lab}) == 12


def test_appendix_b_all_candidates_unique_keys():
    rows = imp.sale_rates_appendix_b()
    assert len(rows) == len(imp.APPENDIX_B) == 20
    assert all(r['status'] == 'candidate' for r in rows)
    assert len({r['source_key'] for r in rows}) == 20


def test_apply_refuses_prod_without_flag(monkeypatch, tmp_path):
    monkeypatch.setattr(imp, 'build', lambda *a: ([({'title': 'x'}, [{}])], [{}], [{}], []))
    monkeypatch.setattr(imp, 'report', lambda *a, **k: None)
    p = tmp_path / 'users.db'
    sqlite3.connect(p).close()
    monkeypatch.setattr(imp, 'PROD_DB', os.path.normcase(os.path.abspath(str(p))))
    with pytest.raises(SystemExit) as e:
        imp.main(['--db', str(p), '--apply'])
    assert '부장님' in str(e.value)
    assert not list(tmp_path.glob('*.before_est_import_*'))        # 백업도 만들지 않음(아무것도 안 함)


@pytest.mark.parametrize('built, why', [
    (([({'title': 'LG 엘림'}, [])], [{}], [{}], []), '줄 0개 판'),
    (([({'title': 'x'}, [{}])], [{}], [{}], ['장 없음: 싱글기준']), '장 없음'),
    (([({'title': 'x'}, [{}])], [], [{}], []), '판매 기준가 0개'),
])
def test_apply_refuses_missing_sheet_or_empty_book(monkeypatch, tmp_path, built, why):
    """빈 판은 한 번 들어가면 다시 돌려도 채워지지 않는다 — 장이 없거나 빈 묶음이 있으면 아예 넣지 않는다."""
    monkeypatch.setattr(imp, 'build', lambda *a: built)
    monkeypatch.setattr(imp, 'report', lambda *a, **k: None)
    p = tmp_path / 'copy.db'
    sqlite3.connect(p).close()
    with pytest.raises(SystemExit) as e:
        imp.main(['--db', str(p), '--apply'])
    assert why in str(e.value)
    assert not list(tmp_path.glob('*.before_est_import_*'))
