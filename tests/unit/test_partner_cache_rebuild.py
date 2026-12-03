# -*- coding: utf-8 -*-
"""거래처 탭 캐시 10분 재구성 (2026-10-22 — 원래 매일 07:00 이라 새 줄이 다음 날 반영).

- 지우기+쓰기를 한 트랜잭션(pipeline)으로 → 재구성 중 조회가 빈 캐시를 만나지 않음.
- 새로 들어온 상호의 공사는 '등록증 없음' 판정 캐시를 비워 바로 계산서 요청 가능.
- 처음 만들 때(빈 캐시)는 전부 새 상호라 판정 캐시를 건드리지 않음.
"""
import sys

sys.path.insert(0, '.')

import pytest

import dashboard.services.partner_status_sync as ps


class _Pipe:
    def __init__(self, r):
        self.r, self.ops = r, []

    def delete(self, k):
        self.ops.append(('delete', k))

    def hset(self, k, mapping):
        self.ops.append(('hset', k, dict(mapping)))

    def sadd(self, k, *v):
        self.ops.append(('sadd', k, set(v)))

    def execute(self):
        self.r.executed.append(list(self.ops))
        for op in self.ops:
            if op[0] == 'delete':
                self.r.data.pop(op[1], None)
            elif op[0] == 'hset':
                self.r.data.setdefault(op[1], {}).update(op[2])
            else:
                self.r.data.setdefault(op[1], set()).update(op[2])


class _R:
    def __init__(self, names=()):
        self.data = {ps._NAME_SET_KEY: set(names)} if names else {}
        self.executed = []

    def smembers(self, k):
        return set(self.data.get(k) or ())

    def pipeline(self, transaction=True):
        assert transaction
        return _Pipe(self)


ROWS = [
    ['등록번호', '상호', '대표자', '주소', '업태', '종목', '이메일'],
    ['105-86-00001', '주식회사 기존상사', '김', '서울', '도매', '기계', 'old@x.com'],
    ['566-87-02004', '주식회사 디자인애드올', '박종찬', '서울 강남', '전문디자인업', '인테리어', 'ahalldesign@naver.com'],
]


@pytest.fixture
def env(monkeypatch):
    class _Vals:
        def get(self, **k):
            return type('E', (), {'execute': lambda self: {'values': ROWS}})()

    svc = type('S', (), {'spreadsheets': lambda self: type('SS', (), {'values': lambda self: _Vals()})()})()
    monkeypatch.setattr(ps, '_sheet', lambda: (type('M', (), {'service': svc})(), 'SID'))
    import dashboard.services.project_service as psv
    monkeypatch.setattr(psv, 'get_project_records', lambda: [
        {'프로젝트 코드': 'G4058-YG', '사업자명': '주식회사 디자인애드올'},
        {'프로젝트 코드': 'R1-X', '사업자명': '주식회사 기존상사'},
        {'프로젝트 코드': 'R2-X', '사업자명': '-'},
    ])
    import dashboard.services.business_license_handler as blh
    cleared = []
    monkeypatch.setattr(blh, 'invalidate_license_state', lambda code: cleared.append(code))
    import dashboard.utils.redis_client as rcm
    holder = {}

    def _use(names=()):
        holder['r'] = _R(names)
        monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': holder['r']})())
        return holder['r']
    return _use, cleared


def test_new_partner_clears_license_verdict(env):
    use, cleared = env
    r = use(names={ps._norm_name('주식회사 기존상사'), ps._norm_name('상호')})
    res = ps.rebuild_partner_caches()
    assert res['added'] == 1 and cleared == ['G4058-YG']          # 새로 넣은 줄의 공사만
    key = ps._norm_name('주식회사 디자인애드올')
    assert key in r.data[ps._NAME_SET_KEY]
    assert r.data[ps._EMAIL_CACHE_KEY][key] == 'ahalldesign@naver.com'


def test_rebuild_is_one_transaction(env):
    use, _ = env
    r = use(names={ps._norm_name('주식회사 기존상사')})
    ps.rebuild_partner_caches()
    assert len(r.executed) == 1                                  # 지우기·쓰기 모두 한 번의 EXEC
    kinds = [op[0] for op in r.executed[0]]
    assert kinds.count('delete') == 5 and 'sadd' in kinds


def test_first_build_does_not_clear_all(env):
    use, cleared = env
    use()                                                        # 빈 캐시(첫 구성·Redis 초기화)
    res = ps.rebuild_partner_caches()
    assert res['added'] == 0 and cleared == []


def test_placeholder_rows_are_not_partners(env, monkeypatch):
    """탭 맨 위 등록번호 없는 '당근'·'온라인' 줄이 '거래처 탭에 있음 = 발행 가능'으로 판정되던 문제 (10-23)."""
    rows = ROWS + [['', '당근'], ['', '온라인'], ['', '중고판매'], ['216-11-12674', '한', '황유미']]
    monkeypatch.setattr(ps, '_sheet', lambda: (type('M', (), {'service': type('S', (), {
        'spreadsheets': lambda self: type('SS', (), {'values': lambda self: type('V', (), {
            'get': lambda self, **k: type('E', (), {'execute': lambda self: {'values': rows}})()})()})()})()})(), 'SID'))
    use, _ = env
    r = use()
    ps.rebuild_partner_caches()
    names = r.data[ps._NAME_SET_KEY]
    assert '당근' not in names and '온라인' not in names and '중고판매' not in names
    assert '한' in names                                          # 한 글자 실제 상호(일식집)는 거래처


def test_no_change_no_clear(env):
    use, cleared = env
    names = {ps._norm_name(x[1]) for x in ROWS}
    use(names=names)
    assert ps.rebuild_partner_caches()['added'] == 0 and cleared == []


def test_rebuild_builds_status_map_with_short_name(env, monkeypatch):
    """리드 등록 창 폐업 확인용 — 탭 J열 상태를 정규화 상호·법인 표기 뺀 상호 두 키로 (12-03)."""
    import json as _json
    rows = [ROWS[0] + ['', '', '상태'],
            ROWS[1] + ['', '', '계속사업자'],
            ['566-87-02004', '주식회사 디자인애드올', '박', '서울', '', '', 'a@x.com', '', '', '폐업자 (2025-01-01)']]
    monkeypatch.setattr(ps, '_sheet', lambda: (type('M', (), {'service': type('S', (), {
        'spreadsheets': lambda self: type('SS', (), {'values': lambda self: type('V', (), {
            'get': lambda self, **k: type('E', (), {'execute': lambda self: {'values': rows}})()})()})()})()})(), 'SID'))
    use, _ = env
    r = use()
    ps.rebuild_partner_caches()
    smap = r.data[ps._STATUS_MAP_KEY]
    for key in (ps._norm_name('주식회사 디자인애드올'), ps._norm_name('디자인애드올')):
        assert _json.loads(smap[key])[0]['status'].startswith('폐업')
