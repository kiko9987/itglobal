# -*- coding: utf-8 -*-
"""공사 현황 열 지도를 헤더에서 읽기 (2026-10-22 거래처명 열 추가 준비).

① 헤더 읽기: 지금 헤더면 예전 고정 배치와 똑같은 지도, 중복·필수 헤더 누락이면 쓰지 않음,
   읽기 실패면 마지막 지도(Redis) → 기본 배치.
② 열이 끼어든 배치(D 뒤 '거래처명')를 흉내 내 — 새 공사 수식·행 폭·버전 칸·입금 메모 열·수금 폴러 기준값·
   반환 후보·정합성 문구가 모두 새 위치를 따라가는지.
"""
import json
import sys

sys.path.insert(0, '.')

import pytest

import dashboard.utils.google_sheets as gs

def _old_layout(with_partner=True):
    """12-05 열 추가 전 배치 — 기본 배치(48열)에서 거꾸로: '견적 No'→'Airtable Record ID', 계약서·원가 확정 뺌."""
    fields = []
    for _, f in sorted(gs._STATIC_COLUMN_MAPPING.items(), key=lambda kv: gs.column_index(kv[0])):
        if f in ('계약서', '원가 확정') or (f == '거래처명' and not with_partner):
            continue
        fields.append('Airtable Record ID' if f == '견적 No' else f)
    return {gs.column_letter(i): f for i, f in enumerate(fields)}


# CURRENT = 거래처명 삽입 전 45열 배치, _shifted() = D 뒤에 거래처명을 넣은 배치(= 10-22~12-05 실제 46열)
CURRENT = _old_layout(with_partner=False)


def _shifted():
    """D(유입 구분) 뒤에 '거래처명' — E 부터 한 칸씩 밀린 배치."""
    fields = [CURRENT[l] for l in sorted(CURRENT, key=gs.column_index)]
    fields.insert(4, '거래처명')
    return {gs.column_letter(i): f for i, f in enumerate(fields)}


def _cols_added(layout):
    """12-05 부장님 배치 바꾸기 흉내 — AR 'Airtable Record ID' 이름을 '견적 No'로, 그 오른쪽에 '계약서'·'원가 확정'."""
    fields = [layout[l] for l in sorted(layout, key=gs.column_index)]
    i = fields.index('Airtable Record ID')
    fields[i] = '견적 No'
    fields[i + 1:i + 1] = ['계약서', '원가 확정']
    return {gs.column_letter(j): f for j, f in enumerate(fields)}


def test_static_layout_is_the_48_column_sheet():
    # 헤더를 못 읽을 때 쓰는 기본 배치 = 12-05 열 추가 뒤 시트 (A:AV)
    assert _shifted() == _old_layout(with_partner=True) and len(_shifted()) == 46
    assert gs._STATIC_COLUMN_MAPPING == _cols_added(_shifted()) and len(gs._STATIC_COLUMN_MAPPING) == 48
    s = gs._STATIC_COLUMN_MAPPING
    assert (s['AQ'], s['AR'], s['AS'], s['AT'], s['AU'], s['AV']) == \
        ('공사 확정', '견적 No', '계약서', '원가 확정', 'Lead No', '_version')


class _Svc:
    def __init__(self, header=None, fail=False):
        self.header, self.fail, self.calls = header, fail, 0

    def spreadsheets(self):
        svc = self

        class _S:
            def values(self):
                class _V:
                    def get(self, spreadsheetId, range):
                        svc.calls += 1
                        if svc.fail:
                            raise RuntimeError('HttpError 503')
                        return type('E', (), {'execute': lambda _s: {'values': [svc.header]}})()
                return _V()
        return _S()


class _R:
    def __init__(self):
        self.d = {}

    def get(self, k):
        return self.d.get(k)

    def set(self, k, v, **kw):
        self.d[k] = v


@pytest.fixture
def live(monkeypatch):
    """pytest 중에도 헤더 읽기 경로를 켬 + 캐시 초기화 + 가짜 Redis."""
    monkeypatch.setenv('SHEET_HEADER_MAP_FORCE', '1')
    monkeypatch.setenv('GOOGLE_SHEET_ID', 'SID')
    monkeypatch.setenv('GOOGLE_SHEET_NAME', '공사 현황')
    gs._header_map_cache.update(at=0.0, map=None)
    r = _R()
    import dashboard.utils.redis_client as rcm
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': r})())
    yield r
    gs._header_map_cache.update(at=0.0, map=None)


def _header(mapping):
    return [mapping[l] for l in sorted(mapping, key=gs.column_index)]


def test_current_header_equals_old_fixed_layout(live):
    m = gs.main_column_mapping(_Svc(_header(CURRENT)))
    assert m == CURRENT
    assert json.loads(live.d['sheet_header_map:SID:공사 현황']) == CURRENT   # 마지막 지도 저장


def test_cache_one_read_per_minute(live):
    svc = _Svc(_header(CURRENT))
    for _ in range(5):
        gs.main_column_mapping(svc)
    assert svc.calls == 1


def test_refresh_in_progress_returns_last_map_without_waiting(live):
    gs.main_column_mapping(_Svc(_header(CURRENT)))
    gs._header_map_cache['at'] = 0.0                 # 다시 읽을 때가 됐는데
    svc = _Svc(_header(_shifted()))
    gs._header_map_lock.acquire()                    # 다른 스레드가 읽는 중
    try:
        assert gs.main_column_mapping(svc) == CURRENT and svc.calls == 0
    finally:
        gs._header_map_lock.release()
    assert gs.main_column_mapping(svc) == _shifted() and svc.calls == 1


def test_bad_headers_rejected(live):
    dup = _header(CURRENT) + ['계약금']
    assert gs._read_header_mapping(_Svc(dup)) is None
    missing = [h for h in _header(CURRENT) if h != '_version']
    assert gs._read_header_mapping(_Svc(missing)) is None


def test_read_failure_uses_last_good_then_static(live):
    live.d['sheet_header_map:SID:공사 현황'] = json.dumps(_shifted(), ensure_ascii=False)
    assert gs.main_column_mapping(_Svc(fail=True)) == _shifted()        # 마지막 지도
    gs._header_map_cache.update(at=0.0, map=None)
    live.d.clear()
    assert gs.main_column_mapping(_Svc(fail=True)) == gs._STATIC_COLUMN_MAPPING   # 기본 배치


def test_pytest_default_is_static(monkeypatch):
    monkeypatch.delenv('SHEET_HEADER_MAP_FORCE', raising=False)
    assert gs.main_column_mapping() == gs._STATIC_COLUMN_MAPPING


# ── 열이 끼어든 배치 흉내 ──
@pytest.fixture
def shifted(monkeypatch):
    m = _shifted()
    monkeypatch.setattr(gs, 'main_column_mapping', lambda service=None: dict(m))
    return m


def test_shifted_letters(shifted):
    f2l = gs.main_field_to_letter()
    assert (f2l['거래처명'], f2l['사업자명'], f2l['총액 1'], f2l['계약금'], f2l['잔금 부담자'], f2l['_version']) \
        == ('E', 'F', 'S', 'V', 'AO', 'AT')
    from dashboard.constants import payment_field_column
    assert [payment_field_column(f) for f in ('계약금', '중도금', '잔금', '계산서')] == ['V', 'W', 'X', 'Z']


def test_shifted_new_row(shifted):
    from dashboard.blueprints import projects as P

    class M:
        def get_column_mapping(self):
            return dict(shifted)

        def get_field_to_letter(self):
            return {f: l for l, f in shifted.items()}

    f = P._new_row_formulas(M().get_field_to_letter(), 10)
    assert f['총액 2'].startswith('=IF(T10=TRUE, S10+FLOOR(S10*0.1,1)')
    assert f['미수금'] == '=IF(ABS($U10-$V10-$W10-$X10)<2, 0, $U10-$V10-$W10-$X10)'
    assert f['순익'] == '=S10-(AF10+AG10+AH10+AI10)'
    assert f['마진율'] == '=IF(OR(S10=0, AJ10=0), 0, AJ10/S10)'
    vals = P._build_row_values({'거래처명': '디자인성실한', '사업자명': '코나솔루션', 'Lead No': 'L-1'}, M(), 10)
    assert len(vals) == 46
    assert (vals[4], vals[5], vals[44], vals[45]) == ('디자인성실한', '코나솔루션', 'L-1', '0')


def test_current_new_row_formulas_unchanged():
    # 지금 배치에서 만든 수식은 예전에 박아 둔 수식과 글자 하나 다르지 않다
    from dashboard.blueprints import projects as P
    f2l = {f: l for l, f in CURRENT.items()}
    r = 4300
    old = {
        '총액 2': f'=IF(S{r}=TRUE, R{r}+FLOOR(R{r}*0.1,1) + IF(MOD(R{r}+FLOOR(R{r}*0.1,1), 10)=1, -1, IF(MOD(R{r}+FLOOR(R{r}*0.1,1), 10)=9, 1, 0)), R{r})',
        '미수금': f'=IF(ABS($T{r}-$U{r}-$V{r}-$W{r})<2, 0, $T{r}-$U{r}-$V{r}-$W{r})',
        '순익': f'=R{r}-(AE{r}+AF{r}+AG{r}+AH{r})',
        '마진율': f'=IF(OR(R{r}=0, AI{r}=0), 0, AI{r}/R{r})',
    }
    assert P._new_row_formulas(f2l, r) == old


def test_shifted_payment_baseline_and_card(shifted):
    from dashboard.services import payment_sync as ps
    I = gs.main_field_to_index()
    vals = [''] * 46
    vals[I['계약금']], vals[I['중도금']], vals[I['잔금']] = 1000, 2000, 3000
    vals[I['미수금']], vals[I['수금 확인']] = 500, True
    vals[I['현장 주소']], vals[I['총액 2']], vals[I['계산서']] = '서울 어딘가', 6500, '미발행'
    b = ps.row_baseline_mapping(vals, ['', '', ''])
    assert (b['u'], b['v'], b['w'], b['x'], b['aa']) == (1000, 2000, 3000, 500, 'true')
    c = ps._card_fields(vals, I)
    assert (c['address'], c['total_t'], c['invoice'], c['unpaid']) == ('서울 어딘가', 6500, '미발행', 500)
    assert ps._sheet_col('계약금') == 'V' and ps._poll_width(I) == I['수금 확인'] + 1 == 31


def test_shifted_refund_candidates_read_new_positions(shifted):
    from dashboard.services import refund_match as rm
    I = gs.main_field_to_index()
    vals = [''] * 46
    vals[0] = 'G4100-XX'
    vals[I['총액 2']], vals[I['계약금']], vals[I['잔금']] = 1000000, 600000, 500000
    payers = rm._row_payers(vals, 600000, 0, 500000)
    assert payers == {}
    vals[I['계약금 부담자']] = '임대인 · 홍길동 · 600,000 · 계산서'
    vals[I['잔금 부담자']] = '임차인 · 김철수 · 400,000 · 계산서'
    assert set(rm._row_payers(vals, 600000, 0, 500000)) == {'계약금', '잔금'}


def test_shifted_invariant_message_letter(shifted):
    from dashboard.services import invariant_checks as ic
    out = ic.sheet_cell_anomalies([(10, 'G1', {'순익': '#REF!'})])
    assert '순익(AJ10)' in out[0][2]


def test_shifted_manager_ranges(shifted, monkeypatch):
    m = object.__new__(gs.GoogleSheetsManager)
    assert m.get_last_column_letter() == 'AT'
    assert m.get_field_to_index()['_version'] == 45
    assert m.get_field_column_mapping()['거래처명'] == 'E'


# ── 2026-12-05 견적 No(이름 바꿈) + 계약서·원가 확정(삽입) — 부장님 순서 ──
# 배포·재시작 뒤 열을 넣기 전까지는 옛 46열 시트 → 같은 코드가 두 배치 모두에서 맞게 돌아야 한다.
L46 = _shifted()
L48 = _cols_added(L46)


class _M:
    """헤더 지도를 그대로 돌려주는 가짜 매니저 (쓰기는 기록만)."""

    def __init__(self, layout):
        self.layout, self.batch, self.service = dict(layout), None, None

    def get_column_mapping(self):
        return gs.main_column_mapping()

    def get_field_to_letter(self):
        return {f: l for l, f in gs.main_column_mapping().items()}

    def batch_update_cells(self, sheet_id, updates):
        self.batch = updates


@pytest.fixture(params=['46', '48'])
def layout(request, monkeypatch):
    m = L46 if request.param == '46' else L48
    monkeypatch.setattr(gs, 'main_column_mapping', lambda service=None: dict(m))
    monkeypatch.setattr(gs, 'fresh_main_column_mapping', lambda service=None: dict(m))
    return m


def test_cols_added_moves_only_right_of_aq():
    # 바뀌는 건 AR 부터 — 수금·계산서·원가·공사 확정 칸은 그대로라 수금 폴러·리컨사일러가 읽는 칸은 안 움직임
    for l in L46:
        if gs.column_index(l) <= gs.column_index('AQ'):
            assert L48[l] == L46[l]
    f46 = {f: l for l, f in L46.items()}
    f48 = {f: l for l, f in L48.items()}
    assert (f46['Lead No'], f46['_version']) == ('AS', 'AT')
    assert (f48['Lead No'], f48['_version'], f48['견적 No'], f48['계약서'], f48['원가 확정']) == \
        ('AU', 'AV', 'AR', 'AS', 'AT')
    from dashboard.services import payment_sync as ps
    assert all(f46[f] == f48[f] for f in ps._POLL_FIELDS)


def test_header_change_is_logged_and_followed(live, caplog):
    assert gs.main_column_mapping(_Svc(_header(L46))) == L46
    gs._header_map_cache['at'] = 0.0
    with caplog.at_level('WARNING'):
        assert gs.main_column_mapping(_Svc(_header(L48))) == L48
    assert any('공사 현황 열 배치가 바뀜' in r.getMessage() for r in caplog.records)
    assert json.loads(live.d['sheet_header_map:SID:공사 현황']) == L48


def test_fresh_mapping_skips_cache(live):
    gs.main_column_mapping(_Svc(_header(L46)))              # 캐시 = 46열 (1분 안)
    assert gs.main_column_mapping(_Svc(_header(L48))) == L46   # 캐시를 그대로 씀
    svc = _Svc(_header(L48))
    assert gs.fresh_main_column_mapping(svc) == L48 and svc.calls == 1   # 쓰기 직전엔 지금 헤더
    assert gs.main_column_mapping(_Svc(fail=True)) == L48   # 캐시도 새 배치로 맞춰짐


def test_fresh_mapping_read_failure_uses_current_map(live):
    gs.main_column_mapping(_Svc(_header(L46)))
    assert gs.fresh_main_column_mapping(_Svc(fail=True)) == L46


def test_renamed_header_is_not_a_required_header(live):
    # '견적 No'·'계약서'·'원가 확정' 은 필수 헤더가 아니다 — 이름을 바꾸는 중간 상태(AR 만 바꿈, 삽입 전)도 받아들임
    mid = dict(L46)
    mid['AR'] = '견적 No'
    assert gs._read_header_mapping(_Svc(_header(mid))) == mid


def test_new_row_values_both_layouts(layout):
    from dashboard.blueprints import projects as P
    f2l = {f: l for l, f in layout.items()}
    vals = P._build_row_values({'Lead No': 'L-1', '사업자명': '코나솔루션'}, _M(layout), 10)
    assert len(vals) == len(layout)
    I = {f: gs.column_index(l) for f, l in f2l.items()}
    assert (vals[I['Lead No']], vals[I['_version']], vals[I['사업자명']]) == ('L-1', '0', '코나솔루션')
    if '원가 확정' in I:   # 새 칸은 빈 값 — 체크박스 칸에 빈 값을 쓰면 체크 안 된 상자로 보임
        assert vals[I['원가 확정']] == vals[I['계약서']] == vals[I['견적 No']] == ''
    f = P._new_row_formulas(f2l, 10)
    assert f['순익'] == '=S10-(AF10+AG10+AH10+AI10)'     # 수식 칸은 두 배치에서 같음


def test_manager_last_column_both_layouts(layout, monkeypatch):
    m = object.__new__(gs.GoogleSheetsManager)
    assert m.get_last_column_letter() == ('AT' if len(layout) == 46 else 'AV')
    assert m.get_field_to_index()['_version'] == len(layout) - 1
    import dashboard.services.project_service as ps
    monkeypatch.setitem(ps.PROJECT_CONFIG, 'sheet_range', '공사 현황!A1:AV5000')
    # 읽기 범위는 행만 — 열 지도(1분 캐시)가 옛 배치여도 시트의 모든 열을 받는다
    assert ps._project_sheet_range(m) == '공사 현황!1:5000'
    monkeypatch.setitem(ps.PROJECT_CONFIG, 'sheet_range', '공사 현황!A:AV')
    assert ps._project_sheet_range(m) == '공사 현황'


def test_reconcile_skips_when_watched_column_missing(monkeypatch):
    # 열을 넣은 직후 읽은 데이터에 Lead No 칸이 없으면 비교하지 않음 — 카드 댓글·빈 기준값 없음
    from dashboard.services import project_reconcile as pr
    import dashboard.services.project_service as ps

    class _RC:
        def __init__(self):
            self.h = {'card_field_snap:G1-AA': {'Lead No': 'L-1'}}
            self.writes = []

        def set(self, *a, **k):
            return True

        def delete(self, *a):
            pass

        def scan_iter(self, match=None, count=None):
            return iter(['project_card_msg:G1-AA'])

        def hgetall(self, k):
            return dict(self.h.get(k, {}))

        def hset(self, *a, **k):
            self.writes.append((a, k))

        def get(self, k):
            return None
    rc = _RC()
    import dashboard.utils.redis_client as rcm
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': rc})())
    rec = {'프로젝트 코드': 'G1-AA', '견적 No': '', '계약서': '', '원가 확정': ''}   # Lead No 칸 없음
    monkeypatch.setattr(ps, 'get_project_records', lambda **k: [rec])
    sent = []
    import dashboard.services.project_slack_notifier as psn
    monkeypatch.setattr(psn, 'notify_project_field_changes', lambda *a, **k: sent.append(a))
    out = pr.reconcile_project_cards()
    assert out['checked'] == 0 and sent == [] and rc.writes == []


def test_queued_cells_written_to_new_columns_after_insert(monkeypatch):
    # 46열 때 넣은 PM 저장(버전=AT, 리드=AS)이 열을 넣은 뒤에 쓰여도 → 새 위치(AV·AU)에 씀
    from dashboard.blueprints import projects as P
    f2i46 = {f: gs.column_index(l) for l, f in L46.items()}
    vals = [''] * 46
    vals[f2i46['Lead No']], vals[f2i46['_version']] = 'L-04500', '7'
    cells = P._changed_cells([{'field_name': 'Lead No', 'old_value': '', 'new_value': 'L-04500'}], f2i46, vals)
    assert cells == [{'col': 'AS', 'field': 'Lead No', 'value': 'L-04500'},
                     {'col': 'AT', 'field': '_version', 'value': '7'}]
    m = _M(L48)
    import dashboard.services.project_service as ps
    monkeypatch.setattr(ps, 'get_sheets_manager', lambda: m)
    monkeypatch.setattr(gs, 'main_column_mapping', lambda service=None: dict(L48))
    monkeypatch.setattr(gs, 'fresh_main_column_mapping', lambda service=None: dict(L48))
    P._handle_project_update_sheet({'sheet_id': 'SID', 'sheet_name': '공사 현황', 'row_number': 4300,
                                    'cells': cells, 'field_changes': [], 'project_code': 'G4300-YG'})
    assert m.batch == [{'range': '공사 현황!AU4300', 'values': [['L-04500']]},
                       {'range': '공사 현황!AV4300', 'values': [['7']]}]


def test_queued_cell_for_missing_header_is_not_written(monkeypatch):
    from dashboard.blueprints import projects as P
    with pytest.raises(RuntimeError):
        P._cells_to_updates('공사 현황', 5, [{'col': 'AR', 'field': 'Airtable Record ID', 'value': 'rec1'}],
                            {f: l for l, f in L48.items()})


def test_legacy_cells_without_field_keep_letter():
    from dashboard.blueprints import projects as P
    assert P._cells_to_updates('공사 현황', 5, [{'col': 'AT', 'value': '3'}], {}) == \
        [{'range': '공사 현황!AT5', 'values': [['3']]}]


def test_bump_version_reads_current_header(monkeypatch):
    # 슬랙 취소·재개·수정이 올리는 버전 칸도 쓰기 직전 헤더 기준 (캐시가 46열이어도 AV)
    from dashboard.blueprints import projects as P
    m = _M(L48)
    m.get_cell_value = lambda sid, sn, rng: '4' if rng == 'AV9' else ''
    state = {'map': dict(L46)}
    monkeypatch.setattr(gs, 'main_column_mapping', lambda service=None: dict(state['map']))

    def fresh(service=None):
        state['map'] = dict(L48)
        return dict(L48)
    monkeypatch.setattr(gs, 'fresh_main_column_mapping', fresh)
    import dashboard.services.project_service as ps
    monkeypatch.setattr(ps, 'update_project_in_cache', lambda *a, **k: True)
    assert P._bump_version_update(m, 'SID', '공사 현황', 9, 'G1-AA') == \
        [{'range': '공사 현황!AV9', 'values': [['5']]}]

