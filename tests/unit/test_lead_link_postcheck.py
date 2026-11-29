"""공사-리드 연결 사후 점검 (11-29)."""
from datetime import date

from dashboard.services import invariant_checks as ic
from dashboard.services import lead_link_postcheck as lp

TODAY = date(2026, 11, 29)


def _proj(code, conf='2026-11-20', lead='', phone='010-1234-5678', addr='서울 강남구 테헤란로 123 3층',
          biz='한빛상사', inflow='홈페이지', spec=''):
    return {'프로젝트 코드': code, '공사 확정': conf, 'Lead No': lead, '발주처 연락처': phone, '현장 주소': addr,
            '사업자명': biz, '유입 구분': inflow, '수금 관련 특이사항': spec}


def _lead(no, status='방문 완료', visit='2026.11.10', phone='01012345678', addr='강남구 테헤란로 123',
          name='한빛상사', plat='홈페이지'):
    return {'리드 No': no, '상태': status, '방문 예정일': visit, '상담 시간': '', '고객 연락처': phone,
            '방문 주소': addr, '고객명': name, '플랫폼': plat, '영업 담당자': 'YG'}


def _missing(records, leads, **kw):
    return lp.missing_lead_links(records, leads, today=TODAY, **kw)


def test_finds_unlinked_project_with_two_signals():
    out = _missing([_proj('G1')], [_lead('L-1')])
    assert [(r['프로젝트 코드'], l['리드 No'], how) for r, l, how in out] == [('G1', 'L-1', ['연락처', '주소', '이름'])]


def test_one_signal_is_not_enough():
    out = _missing([_proj('G1', biz='다른곳', phone='010-9999-0000')], [_lead('L-1')])
    assert out == []


def test_partner_inflow_ignores_phone():
    # 거래처 건은 담당자 번호가 여러 현장에 걸쳐 연락처를 근거로 안 씀 → 주소 하나만 남음
    out = _missing([_proj('G1', biz='다른곳', inflow='거래처')], [_lead('L-1')])
    assert out == []


def test_skips_linked_old_cancelled_and_dismissed():
    leads = [_lead('L-1')]
    assert _missing([_proj('G1', lead='L-9'), _proj('G2', lead='L-1')], leads) == []      # 이미 번호 있음·리드 붙음
    assert _missing([_proj('G1', conf='2026-09-01')], leads) == []                          # 최근 30일 밖
    assert _missing([_proj('G1', spec='공사 취소')], leads, is_cancelled=lambda r: '취소' in r['수금 관련 특이사항']) == []
    assert _missing([_proj('G1')], leads, dismissed={'L-1'}) == []                          # '다른 현장입니다'


def test_lead_date_must_fit_before_confirmation():
    assert _missing([_proj('G1')], [_lead('L-1', visit='2026.11.25')]) == []                # 확정 3일 넘게 뒤
    assert _missing([_proj('G1')], [_lead('L-1', visit='2026.06.01')]) == []                # 120일 넘게 전
    assert _missing([_proj('G1')], [_lead('L-1', status='상담 중')]) == []                  # 방문 안 함


def test_ambiguous_candidates_are_skipped():
    # 한 공사에 후보 둘 → 안 알림
    assert _missing([_proj('G1')], [_lead('L-1'), _lead('L-2')]) == []
    # 한 리드가 두 공사에 맞음 → 안 알림
    assert _missing([_proj('G1'), _proj('G2')], [_lead('L-1')]) == []


def test_orphan_confirmed_leads():
    leads = [_lead('L-1', status='공사 확정', visit='2026.11.10'),
             _lead('L-2', status='공사 확정', visit='2026.11.27'),     # 방금 확정 — 등록 기다림
             _lead('L-3', status='공사 확정', visit='2026.05.01'),     # 90일 넘음 — 옛 건
             _lead('L-4', status='공사 확정', visit='2026.11.01'),     # 공사에 붙음
             _lead('L-5', status='방문 완료', visit='2026.11.01')]
    out = lp.orphan_confirmed_leads([_proj('G1', lead='L-4')], leads, today=TODAY)
    assert [l['리드 No'] for l, _ in out] == ['L-1']
    assert lp.orphan_confirmed_leads([], leads[:1], skip={'L-1'}, today=TODAY) == []


def test_dismissed_lead_nos():
    assert lp.dismissed_lead_nos(['L-01, L-02', None, 'L-03']) == {'L-01', 'L-02', 'L-03'}


def test_invariant_messages_and_ttl():
    ctx = {'lead_link_missing': [(_proj('G1'), _lead('L-1'), ['연락처', '주소'])],
           'lead_dates': {'L-1': date(2026, 11, 10)},
           'lead_confirmed_orphans': [(_lead('L-2', status='공사 확정'), date(2026, 11, 3))]}
    a = ic.check_lead_link_missing(ctx)
    assert a[0]['title'] == 'G1' and 'L-1(11/10 방문·홈페이지)와 연락처·주소 같음' in a[0]['detail']
    assert a[0]['ttl'] == 14 * 86400
    b = ic.check_lead_confirmed_orphan(ctx)
    assert b[0]['title'] == 'L-2' and '11/3 방문 · YG' in b[0]['detail']
    assert ic.check_lead_link_missing({}) == [] and ic.check_lead_confirmed_orphan({}) == []
