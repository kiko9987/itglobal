"""차량 유류비·하이패스 ← SB 법인카드 월 지출결의서(2026-11-26). 이름·카드 번호는 모두 가짜."""
import openpyxl
import pytest

from dashboard.services import groupware as gw
from dashboard.services import hr
from dashboard.services import vehicle_assign as va
from dashboard.services import vehicle_card_costs as vcc
from dashboard.services import vehicle_manage as vm


@pytest.fixture
def db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    d = UserDatabase(db_path=str(tmp_path / 'users.db'))
    for mod in (gw, va, vm, hr):
        monkeypatch.setattr(mod, '_db', lambda: d)
        monkeypatch.setattr(mod, '_table_ready', False)
    gw._invalidate()
    yield d


def _book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        ws.append([None, '2026년 법인카드 지출결의서'])
        ws.append([None, '종류', 'NO', '카드번호', '차량번호', '차량종류', '사용액'])
        for r in rows:
            ws.append([None] + list(r))
    wb.save(path)
    return str(path)


SHEET_10 = [
    ('유류비', 1, '1111', '231허6854', '레이', 392000),
    (None, 2, '2222', '박민우', None, 416000),             # 사람 이름 = MW 스파크
    (None, 3, '3333', '81루 4904', '포터', 317162),          # 끝 4자리 오타도
    (None, 4, '4444', '퇴사자갑', None, 50000),              # 차를 모르는 카드 → '미지정'으로(1년 통계용)
    (None, 6, '6666', '254누 2593', 'GV80', 485800),         # 판 차 → 그 번호로
    (None, 5, '5555', '03모8021', '쏘렌토', 0),              # 0원은 건너뜀
    ('유류비 합계', None, None, None, None, 1175162),
    ('하이패스', 1, 'B000001', '231허 6854', '레이', 56650),
    (None, 2, 'B000002', '143고9687', '카니발', 600),
    ('하이패스 합계', None, None, None, None, 57250),
    ('종류', 'NO', '카드번호', '부서', '사용자', '사용액'),
    ('개인지급', 1, '9999', '시공팀', '가나다', 1161811),     # 차량 아님 — 읽지 않음
]


def test_parse_and_save_monthly_rows(db, tmp_path):
    path = _book(tmp_path / '2026년 법인카드 월 지출결의서(SB).xlsx', {'2610': SHEET_10, '메모': []})
    res = vcc.run(path=path)
    assert res['status'] == 'ok' and res['added'] == 7 and res['changed'] == 0
    assert [(u['label'], u['plate']) for u in res['unmatched']] == [('퇴사자갑', '미지정'), ('254누 2593 GV80', '254누2593')]
    rows = {(r['plate'], r['kind']): r for r in vm.costs(limit=50)}
    assert rows[('231허6854', '유류')]['amount'] == 392000 and rows[('231허6854', '유류')]['day'] == '2026-10-31'
    assert rows[('231허6854', '유류')]['item'] == '10월 유류비 (월 합계)' and rows[('231허6854', '유류')]['source'] == 'card'
    assert rows[('53우1783', '유류')]['amount'] == 416000
    assert rows[('817루4904', '유류')]['amount'] == 317162
    assert rows[('231허6854', '통행료')]['amount'] == 56650 and rows[('143고9687', '통행료')]['amount'] == 600
    assert not any(r['plate'] == '03모8021' for r in vm.costs(limit=50))
    assert rows[('미지정', '유류')]['item'] == '10월 유류비 (월 합계) · 퇴사자갑 카드'
    assert rows[('254누2593', '유류')]['amount'] == 485800


def test_overview_lists_sold_and_unassigned_below(db, tmp_path):
    vcc.run(path=_book(tmp_path / 'a.xlsx', {'2610': SHEET_10}))
    ov = vm.overview(today=__import__('datetime').date(2026, 11, 26))
    assert [o['plate'] for o in ov['others']] == ['254누2593', '미지정']          # 미지정은 맨 아래
    assert ov['others'][0]['label'].startswith('GV80') and ov['others'][1]['cost_year'] == 50000
    assert ov['year_total'] == sum(r['amount'] for r in vm.costs(limit=50))     # 합계에도 들어감


def test_rerun_updates_changed_amount_only(db, tmp_path):
    path = _book(tmp_path / 'a.xlsx', {'2610': SHEET_10})
    vcc.run(path=path)
    changed = [list(r) for r in SHEET_10]
    changed[0][5] = 400000                                   # SB 가 금액을 고침
    path2 = _book(tmp_path / 'b.xlsx', {'2610': changed})
    res = vcc.run(path=path2)
    assert res['added'] == 0 and res['changed'] == 1
    r = [x for x in vm.costs(limit=50) if x['plate'] == '231허6854' and x['kind'] == '유류']
    assert len(r) == 1 and r[0]['amount'] == 400000


def test_month_of_sheet_names():
    assert vcc._month_of('2602').isoformat() == '2026-02-28'
    assert vcc._month_of('2412').isoformat() == '2024-12-31'
    assert vcc._month_of('메모') is None and vcc._month_of('2613') is None


# ── 11-29 조용한 실패 점검 ─────────────────────────────────────────────
class _Log:
    def __init__(self):
        self.calls = []

    def __getattr__(self, level):
        return lambda msg, *a, **k: self.calls.append((level, str(msg), k.get('extra')))


def test_rerun_marks_rows_gone_from_sheet(db, tmp_path):
    """SB 가 차 번호를 고치거나 줄을 지우면 옛 줄이 남아 두 번 잡히던 것 — 그 달 다시 읽을 때 0원 + '빠짐' 표시."""
    vcc.run(path=_book(tmp_path / 'a.xlsx', {'2610': SHEET_10}))
    before = sum(r['amount'] for r in vm.costs(limit=50))
    changed = [list(r) for r in SHEET_10]
    changed[2][3] = '231허 6854'                       # 포터 카드 줄의 차를 레이로 고침
    del changed[1]                                      # 박민우 줄 지움
    res = vcc.run(path=_book(tmp_path / 'b.xlsx', {'2610': changed}))
    assert res['gone'] == 2 and res['added'] == 1
    rows = vm.costs(limit=50)
    old = [r for r in rows if r['plate'] in ('817루4904', '53우1783')]
    assert len(old) == 2 and all(r['amount'] == 0 and r['item'].endswith(vcc.GONE_MARK) for r in old)
    assert sum(r['amount'] for r in rows) == before - 416000          # 두 번 안 잡힘
    # 시트에 다시 생기면 금액·내용이 돌아옴
    vcc.run(path=_book(tmp_path / 'c.xlsx', {'2610': SHEET_10}))
    mw = next(r for r in vm.costs(limit=50) if r['plate'] == '53우1783')
    assert mw['amount'] == 416000 and vcc.GONE_MARK not in mw['item']
    assert sum(r['amount'] for r in vm.costs(limit=50)) == before


def test_rerun_keeps_other_months_and_empty_sheet(db, tmp_path):
    vcc.run(path=_book(tmp_path / 'a.xlsx', {'2609': SHEET_10, '2610': SHEET_10}))
    n = sum(r['amount'] for r in vm.costs(limit=50))
    # 9월 시트가 없는 파일 → 9월은 그대로, 10월 시트가 비어 있음 → 지우지 않음(비우는 중일 수 있음)
    res = vcc.run(path=_book(tmp_path / 'b.xlsx', {'2610': []}))
    assert res['gone'] == 0 and res['rows'] == 0 and sum(r['amount'] for r in vm.costs(limit=50)) == n


def test_text_amount_logged_not_silently_dropped(db, tmp_path, monkeypatch):
    log = _Log()
    monkeypatch.setattr(vcc, 'logger', log)
    vcc.run(path=_book(tmp_path / 'a.xlsx', {'2610': SHEET_10}))
    rows = [list(r) for r in SHEET_10]
    rows[0][5] = '392,000'                               # 금액 칸이 글자
    res = vcc.run(path=_book(tmp_path / 'b.xlsx', {'2610': rows}))
    assert len(res['bad']) == 1 and res['bad'][0]['value'] == '392,000' and res['bad'][0]['sheet'] == '2610'
    assert any(lv == 'warning' and '글자라 못 읽은 줄 1개' in m for lv, m, _ in log.calls)
    ray = next(r for r in vm.costs(limit=50) if r['plate'] == '231허6854' and r['kind'] == '유류')
    assert ray['amount'] == 392000 and res['gone'] == 0                  # 못 읽은 줄은 '빠짐'으로 두지 않음


class _Files:
    def __init__(self, names):
        self.names = names

    def files(self):
        return self

    def list(self, **kw):
        return self

    def execute(self):
        return {'files': [{'id': str(i), 'name': n, 'modifiedTime': t} for i, (n, t) in enumerate(self.names)]}


def test_year_files_skips_copies():
    svc = _Files([('2026년 법인카드 월 지출결의서(SB).xlsx', '2026-11-01'),
                  ('2026년 법인카드 월 지출결의서(SB) 사본.xlsx', '2026-11-20'),
                  ('2026년 법인카드 월 지출결의서(SB) - 복사본.xlsx', '2026-11-21'),
                  ('2025년 법인카드 월 지출결의서(SB).xlsx', '2025-12-01')])
    assert [f['name'] for f in vcc._year_files(svc, 'f', [2026])] == ['2026년 법인카드 월 지출결의서(SB).xlsx']
    assert len(vcc._year_files(svc, 'f', [2025, 2026])) == 2
    only_copy = _Files([('2026년 법인카드 월 지출결의서 사본.xlsx', '2026-11-20')])
    assert len(vcc._year_files(only_copy, 'f', [2026])) == 1      # 사본뿐이면 그거라도


def test_scheduler_alerts_no_file_and_zero_rows(monkeypatch):
    from dashboard.services import sync_scheduler as ss
    log = _Log()
    monkeypatch.setattr(ss, 'logger', log)
    monkeypatch.setattr(vcc, 'run', lambda: {'status': 'no_file', 'years': [2026], 'overdue': True})
    ss._safe_vehicle_card_costs()
    assert log.calls[-1][0] == 'error' and log.calls[-1][2] == {'force_alert': True}
    monkeypatch.setattr(vcc, 'run', lambda: {'status': 'no_file', 'years': [2026], 'overdue': False})
    ss._safe_vehicle_card_costs()
    assert log.calls[-1][0] == 'warning'
    monkeypatch.setattr(vcc, 'run', lambda: {'status': 'ok', 'rows': 0, 'added': 0, 'changed': 0})
    ss._safe_vehicle_card_costs()
    assert log.calls[-1][0] == 'warning' and '0개' in log.calls[-1][1]
    n = len(log.calls)
    monkeypatch.setattr(vcc, 'run', lambda: {'status': 'ok', 'rows': 5, 'added': 0, 'changed': 0})
    ss._safe_vehicle_card_costs()
    assert len(log.calls) == n


def test_no_file_overdue_after_grace(monkeypatch):
    from datetime import date
    from dashboard.services import fund_daily as fd
    monkeypatch.setattr(vcc, '_folder', lambda svc: 'f')
    monkeypatch.setattr(vcc, '_year_files', lambda svc, folder, years: [])
    monkeypatch.setattr(fd, '_drive', lambda: object())
    monkeypatch.setattr(vm, '_fleet', lambda: [])
    assert vcc.run(today=date(2026, 12, 3))['overdue'] is False
    assert vcc.run(today=date(2026, 12, 8))['overdue'] is True
