"""전자결재 엔진 (2026-10-30) — 장부·상태 전환·권한·계좌 기억·카드, 슬랙 흐름(가짜 클라이언트)."""
import json

import pytest

from dashboard.services import e_approval as ea

KIKO, SB, JW, YG, MGR = 'U04UL2ZLJAX', 'U0BHC2JV7U5', 'U051ENK8AAY', 'U050XNG5VBR', 'UMGR'


@pytest.fixture(autouse=True)
def _no_final_by_default(monkeypatch):
    """예전 2단계 결재선 테스트는 최종 승인(11-09) 없이 — 최종 승인은 test_final_* 에서 켠다."""
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'false')


def test_parse_amount_sheet_float():
    # 시트 '총액 1' 이 420000.0 으로 오면 숫자만 남겨 4200000(10배)이 되던 것(11-09 R4251-TH)
    assert ea.parse_amount(420000.0) == 420000
    assert ea.parse_amount('420000.0') == 420000
    assert ea.parse_amount('₩420,000.00원') == 420000
    assert ea.parse_amount('533,500원') == 533500
    assert ea.parse_amount(None) == 0 and ea.parse_amount('') == 0 and ea.parse_amount(True) == 0


@pytest.fixture
def tmp_db(tmp_path, monkeypatch):
    from dashboard.utils.user_database import UserDatabase
    db = UserDatabase(db_path=str(tmp_path / 'users.db'))
    monkeypatch.setattr(ea, '_db', lambda: db)
    monkeypatch.setattr(ea, '_table_ready', False)
    # 계산서 현장 지정 장부도 임시 DB로 — 안 그러면 작업 폴더 instance/users.db 에 시험 줄이 남는다(11-05)
    from dashboard.services import purchase_invoice_assign as pinv
    monkeypatch.setattr(pinv, '_db', lambda: db)
    monkeypatch.setattr(pinv, '_table_ready', False)
    monkeypatch.setattr(ea, '_suffix_map', lambda: {'강성환': 'SH', '황샛별': 'SB', '박정우': 'JW', '박용구': 'YG'})
    for k in ('EAPPROVAL_APPROVER_IDS', 'EAPPROVAL_EXECUTOR_DM_IDS',
              'SLACK_SETTLEMENT_CHECKER_ID', 'SLACK_SETTLEMENT_CHECKER_EMAIL'):
        monkeypatch.delenv(k, raising=False)
    return db


FIELDS = {'project_code': 'G4049-JW', 'cost_category': '기타비:운반비', 'content': 'FCU 부품',
          'evidence': '전자계산서', 'grn': 'G', 'partner': '(주)강원포장', 'payee_name': '김강원',
          'bank': '신한', 'account': '110-511-825643', 'amount': 533500, 'urgency': '일반', 'memo': ''}


# ── 역할 ────────────────────────────────────────────────────────────
def test_roles_default(tmp_db):
    assert ea.approver_ids() == (KIKO,)
    assert ea.executor_ids() == (SB, KIKO, JW, YG)
    assert ea.executor_dm_ids() == (SB,)


def test_roles_env_override(tmp_db, monkeypatch):
    monkeypatch.setenv('EAPPROVAL_EXECUTOR_DM_IDS', f'{KIKO},{JW}')
    assert ea.executor_dm_ids() == (KIKO, JW)


# ── 생성·전환 ───────────────────────────────────────────────────────
def test_create_by_manager_waits_for_approval(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    assert row['status'] == ea.PENDING and row['amount'] == 533500
    assert [s['result'] for s in ea.steps(row['id'])] == ['requested']


def test_create_by_approver_skips_approval(tmp_db):
    row = ea.create(ea.FORM_FUND, KIKO, '고광일', FIELDS)
    assert row['status'] == ea.APPROVED
    assert [s['result'] for s in ea.steps(row['id'])] == ['requested', 'auto']
    assert '요청자가 승인자' in ea.step_line(row, ea.steps(row['id']))


def test_full_flow_and_double_click_guard(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    assert ea.transition(row['id'], 'transfer', SB, '황샛별') is None          # 승인 전 이체 불가
    a = ea.transition(row['id'], 'approve', KIKO, '고광일')
    assert a['status'] == ea.APPROVED
    assert ea.transition(row['id'], 'approve', KIKO, '고광일') is None         # 두 번 눌러도 한 번
    d = ea.transition(row['id'], 'transfer', SB, '황샛별')
    assert d['status'] == ea.DONE
    assert ea.transition(row['id'], 'transfer', JW, '박정우') is None          # 다른 사람이 또 눌러도 한 번
    assert ea.transition(row['id'], 'cancel', MGR, '박정우') is None           # 끝난 건 취소 불가
    line = ea.step_line(d, ea.steps(row['id']))
    assert '경영지원 (KiKO) 승인' in line and '경영지원 (SB) 이체' in line and '고광일' not in line


def test_reject_and_cancel(tmp_db):
    r1 = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    rej = ea.transition(r1['id'], 'reject', KIKO, '고광일', '금액 확인 필요')
    assert rej['status'] == ea.REJECTED
    assert '반려 사유 : 금액 확인 필요' in ea.card_text(rej, ea.steps(r1['id']), 'G4049-JW')
    r2 = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    ea.transition(r2['id'], 'approve', KIKO, '고광일')
    assert ea.transition(r2['id'], 'cancel', MGR, '박정우')['status'] == ea.CANCELLED


def test_permissions(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    assert ea.can_act('approve', row, KIKO) and not ea.can_act('approve', row, SB)
    assert not ea.can_act('reject', row, SB)                     # 승인 대기 중 반려는 승인자만
    assert ea.can_act('cancel', row, MGR) and ea.can_act('cancel', row, KIKO)
    assert not ea.can_act('cancel', row, JW)
    row = ea.transition(row['id'], 'approve', KIKO, '고광일')
    for u in (SB, KIKO, JW, YG):
        assert ea.can_act('transfer', row, u)
    assert not ea.can_act('transfer', row, MGR)
    assert ea.can_act('reject', row, SB)                         # 이체 대기 중엔 이체 담당도 반려 가능


# ── 계산서 글 연결 ──────────────────────────────────────────────────
def test_find_unlinked_match_and_link(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    m = ea.find_unlinked_match('G', 533500, '강원포장 ')          # (주)·공백 무시
    assert m and m['id'] == row['id']
    assert ea.find_unlinked_match('R', 533500, '강원포장') is None
    assert ea.find_unlinked_match('G', 533000, '강원포장') is None
    ea.link_origin(row['id'], 'CINV', '111.1')
    assert ea.find_unlinked_match('G', 533500, '강원포장') is None
    assert ea.find_by_origin('CINV', '111.1')['id'] == row['id']


def test_find_unlinked_match_ambiguous_returns_none(tmp_db):
    ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    ea.create(ea.FORM_FUND, MGR, '강성환', FIELDS)
    assert ea.find_unlinked_match('G', 533500, '강원포장') is None


def test_rejected_not_matched(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    ea.transition(row['id'], 'reject', KIKO, '고광일', 'x')
    assert ea.find_unlinked_match('G', 533500, '강원포장') is None


# ── 계좌 기억·입력 ──────────────────────────────────────────────────
def test_payee_memory(tmp_db):
    assert ea.lookup_payee('강원포장') is None
    ea.remember_payee('㈜강원포장', '김강원', '신한', '110-1')
    assert ea.lookup_payee('주식회사 강원포장')['account'] == '110-1'
    ea.remember_payee('강원포장', '김강원', '국민', '220-2')
    assert ea.lookup_payee('강원포장')['bank'] == '국민'


def test_parse_and_validate():
    assert ea.parse_amount('533,500원') == 533500 and ea.parse_amount('') == 0
    assert ea.normalize_account(' 110-511 825643 ') == '110-511825643'
    assert ea.grn_from_code('R4120-YM') == 'R' and ea.grn_from_code('프로젝트0') == ''
    assert ea.validate_transfer('윤정민', '신한', '110-511-825643') == {}
    assert set(ea.validate_transfer('', '', '12')) == {'payee_name', 'bank', 'account'}


def _new_view(**over):
    vals = {
        'project': {ea.A_PROJECT: {'selected_option': {'value': over.get('project', 'G4049-JW')}}},
        'evidence': {'evidence': {'selected_option': {'value': '수기계산서'}}},
        'cost': {'cost': {'selected_option': {'value': '기타비:운반비'}}},
        'content': {'content': {'value': '운반'}},
        'partner': {ea.A_PARTNER: {'selected_option': {'value': over.get('partner', '강원포장')}}},
        'amount': {'amount': {'value': over.get('amount', '150,000')}},
        'grn': {'grn': {'selected_option': ({'value': over.get('grn', 'G')} if over.get('grn', 'G') else None)}},
        'payee_name': {'payee_name': {'value': over.get('payee_name', '')}},
        'bank': {'bank': {'value': over.get('bank', '')}},
        'account': {'account': {'value': over.get('account', '')}},
        'urgency': {'urgency': {'selected_option': {'value': '긴급'}}},
        'memo': {'memo': {'value': None}},
    }
    return {'private_metadata': json.dumps({'project': over.get('fixed', '')}), 'state': {'values': vals}}


def test_new_request_uses_remembered_account(tmp_db):
    ea.remember_payee('강원포장', '김강원', '신한', '110-511-825643')
    f = ea.read_new_request(_new_view())
    assert ea.complete_new_request(f) == {}
    assert f['grn'] == 'G' and f['amount'] == 150000 and f['account'] == '110-511-825643'
    assert f['urgency'] == '긴급' and f['evidence'] == '수기계산서'


def test_new_request_errors(tmp_db):
    f = ea.read_new_request(_new_view(partner='처음거래처', amount='abc'))
    errs = ea.complete_new_request(f)
    assert set(errs) == {'amount', 'account'}
    f = ea.read_new_request(_new_view(project='프로젝트0', grn='', payee_name='a', bank='b', account='1234-5678'))
    assert set(ea.complete_new_request(f)) == {'grn'}
    f = ea.read_new_request(_new_view(grn='', payee_name='a', bank='b', account='1234-5678'))
    assert set(ea.complete_new_request(f)) == {'grn'}   # G 공사여도 사업자 구분은 직접 골라야(11-01)
    f = ea.read_new_request(_new_view(project='프로젝트0', grn='N', payee_name='a', bank='b', account='1234-5678'))
    assert ea.complete_new_request(f) == {}


def test_fixed_project_from_metadata(tmp_db):
    grn = next(b for b in ea.new_request_view({}, 'R4120-YM')['blocks'] if b.get('block_id') == 'grn')
    assert grn['element']['initial_option']['value'] == 'R' and not grn.get('optional')
    v = _new_view(fixed='R4120-YM', grn='R', payee_name='a', bank='b', account='1234-5678')
    del v['state']['values']['project']
    f = ea.read_new_request(v)
    assert f['project_code'] == 'R4120-YM' and ea.complete_new_request(f) == {} and f['grn'] == 'R'


def test_partner_options_known_and_new(tmp_db):
    ea.remember_payee('(주)강원포장', '김강원', '신한', '110-511-825643')
    def vals(q):
        r = ea.partner_options(q)
        opts = r.get('options') or [o for g in r.get('option_groups', []) for o in g['options']]
        return [o['value'] for o in opts]
    assert vals('') == ['(주)강원포장']
    assert vals('강원') == ['(주)강원포장', 'new:강원']           # (주) 빼고 비교, 아는 곳 먼저
    assert vals('강원포장') == ['(주)강원포장']                   # 같은 곳이면 '새 거래처' 안 띄움
    assert vals('대성크레인') == ['new:대성크레인']               # 처음 보는 곳은 입력 그대로
    assert ea.partner_from_value('new:대성크레인') == '대성크레인'


def test_prefilled_account_shows_note_and_new_block_ids(tmp_db):
    """거래처를 고르면 예전 계좌를 창에 채우고 '한 번 더 확인' 안내(11-01)."""
    payee = {'payee_name': '김강원', 'bank': '신한', 'account': '110-511-825643'}
    v = ea.new_request_view({'partner': '강원포장', 'payee': payee, 'pv': 2})
    txt = json.dumps(v['blocks'], ensure_ascii=False)
    assert ea.PAYEE_SAVED_NOTE in txt
    acc = next(b for b in v['blocks'] if b.get('block_id') == 'account_2')
    assert acc['element']['initial_value'] == '110-511-825643'
    v2 = ea.new_request_view({'partner': '대성크레인', 'payee': None, 'pv': 3})
    assert ea.PAYEE_SAVED_NOTE not in json.dumps(v2['blocks'], ensure_ascii=False)
    assert '처음 보내는 거래처' in json.dumps(v2['blocks'], ensure_ascii=False)
    # 접미사 붙은 칸도 읽고, 기억한 계좌 그대로면 카드에 표시
    ea.remember_payee('강원포장', '김강원', '신한', '110-511-825643')
    view = _new_view()
    st = view['state']['values']
    for k in ('payee_name', 'bank', 'account'):
        st[f'{k}_2'] = {k: {'value': payee[k]}}
        del st[k]
    f = ea.read_new_request(view)
    assert f['account'] == '110-511-825643' and ea.complete_new_request(f) == {}
    row = ea.create(ea.FORM_FUND, MGR, '강성환', f)
    assert '예전 계좌 자동 채움' in ea.card_text(row, ea.steps(row['id']), 'G4049-JW')


def test_new_request_view_fixed_hides_project_select():
    view = ea.new_request_view({'project': 'G4049-JW'}, 'G4049-JW', 'G4049-JW')
    assert 'project' not in {b.get('block_id') for b in view['blocks']}
    view = ea.new_request_view({})
    assert 'project' in {b.get('block_id') for b in view['blocks']}


# ── 카드 ────────────────────────────────────────────────────────────
def test_buttons_by_status_and_role(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    ids = lambda r, role='all': [b['action_id'] for b in ea.buttons(r, role)]  # noqa: E731
    assert ids(row) == [ea.A_APPROVE, ea.A_REJECT, ea.A_REVISE, ea.A_EDIT, ea.A_CANCEL]
    assert ids(row, 'approver') == [ea.A_APPROVE, ea.A_REJECT]
    assert ids(row, 'requester') == [ea.A_EDIT, ea.A_CANCEL]
    assert ids(row, 'executor') == []
    row = ea.transition(row['id'], 'approve', KIKO, '고광일')
    # 승인 뒤(이체 대기)엔 요청자 취소 없음 — 경영지원이 은행에서 보내는 중일 수 있다(11-06 검수). 반려로
    assert ids(row) == [ea.A_TRANSFER, ea.A_SITE, ea.A_REVISE]       # [📍 현장 바꾸기] 경영지원(11-17)
    assert ids(row, 'executor') == [ea.A_TRANSFER, ea.A_SITE]
    assert not ea.can_act('cancel', row, MGR) and ea.can_act('cancel', row, KIKO)
    task = ea.create(ea.forms.FORM_CORPDOCS, MGR, '박정우', {'project_code': '', 'amount': 0})
    assert task['status'] == ea.APPROVED and ea.can_act('cancel', task, MGR)   # 업무요청형은 처리 전까지 취소
    row = ea.transition(row['id'], 'transfer', SB, '황샛별')
    assert ids(row) == []
    done = ea.card_blocks(row, ea.steps(row['id']), 'G4049-JW')
    assert [b['type'] for b in done] == ['section', 'context']  # 끝나면 버튼·안내 없이 아래 여백만
    assert done[0]['text']['text'].startswith('⠀\n')


def test_card_blocks_spacing(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    types = [b['type'] for b in ea.card_blocks(row, ea.steps(row['id']), 'G4049-JW')]
    # 위 여백(본문 첫 줄) · 본문 · 여백 · 버튼 · 안내 · 아래 여백
    assert types == ['section', 'context', 'actions', 'context', 'context']


def test_card_text(tmp_db):
    row = ea.create(ea.FORM_FUND, MGR, '박정우', dict(FIELDS, urgency='긴급'))
    t = ea.card_text(row, ea.steps(row['id']), 'G4049-JW · 광명 양지로 21', 6500000)
    assert f'자금집행 #{row["id"]}' in t and '승인 대기' in t and '긴급' in t
    # 온라인 리드 카드 모양(11-06) — 둘째 줄에 얼마·어디로, 구분선, '*항목* : 값'
    lines = t.split('\n')
    # 셋째 줄 = 사업자(통장)·프로젝트 코드 굵게(11-09 SB)
    # 금액·통장 묶음 위아래 빈 줄(11-09 예시 D)
    assert lines[1] == '>' and lines[2] == '>💰 *533,500원* → *(주)강원포장*'
    assert lines[3] == '>🏦 *G · 글로벌 통장*   📍 *G4049-JW*' and lines[4] == '>' and lines[5] == '>' + ea.CARD_SEP
    assert '>*공사 총액* : 6,500,000원 (VAT 별도)' in lines and '>*분류* : 기타비 · 운반비' in lines
    assert '>*계좌* : 신한 110-511-825643 · 예금주 김강원' in lines and '>*내용* : FCU 부품' in lines
    assert all(ln.startswith('>') for ln in lines)
    done = ea.transition(row['id'], 'approve', KIKO, '고광일')
    done = ea.transition(done['id'], 'transfer', SB, '황샛별')
    d = ea.card_text(done, ea.steps(done['id']), 'G4049-JW · 광명 양지로 21', 6500000)
    # 끝나면 온라인 리드 '상담 완료'처럼 — 처리 결과 줄 + 원래 내용은 회색 코드 박스(11-06 KiKO)
    # 긴급이었던 건은 끝난 뒤에도 표시(11-09 SB)
    assert d.startswith(f'🟢 *자금집행 #{row["id"]} · 이체 완료* · 🚨 긴급\n⠀\n처리자 : 경영지원 (SB)\n처리 시간 :')
    assert d.count('```') == 2 and '533,500원 → (주)강원포장' in d and '*' not in d.split('```')[1]
    assert 'G · 글로벌 통장' in d.split('```')[1]


# ── 슬랙 흐름 (가짜 클라이언트) ─────────────────────────────────────
class _Fake:
    def __init__(self):
        self.calls = []
        self.n = 0

    def __getattr__(self, name):
        def _call(**kw):
            self.calls.append((name, kw))
            if name == 'conversations_open':
                return {'channel': {'id': 'D-' + kw['users']}}
            if name == 'chat_postMessage':
                self.n += 1
                return {'ts': f'{self.n}.0'}
            if name == 'chat_getPermalink':
                return {'permalink': 'https://x/p'}
            return {}
        return _call

    def of(self, name):
        return [kw for n, kw in self.calls if n == name]


@pytest.fixture
def se(tmp_db, monkeypatch):
    from dashboard.blueprints import slack_eapproval as se
    fake, inv = _Fake(), _Fake()
    monkeypatch.setenv('SLACK_EAPPROVAL_CHANNEL', 'CEAP')
    monkeypatch.setenv('SLACK_EAPPROVAL_BOT_TOKEN', 'xoxb-test')
    monkeypatch.setattr(se, 'eap_client', lambda: fake)
    monkeypatch.setattr(se, '_invoice_client', lambda: inv)
    names = {KIKO: '고광일', SB: '황샛별', JW: '박정우', YG: '박용구', MGR: '강성환'}
    monkeypatch.setattr(se, '_name', lambda uid: names.get(uid, uid))
    monkeypatch.setattr(se, '_project_rec', lambda code: {'현장 주소': '광명 양지로 21', '총액 1': '6,500,000'}
                        if code == 'G4049-JW' else None)
    se._fake, se._inv = fake, inv
    return se


def test_start_posts_card_pins_and_dms(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    f = se._fake
    card = f.of('chat_postMessage')[0]
    assert card['channel'] == 'CEAP' and '광명 양지로 21' in card['blocks'][0]['text']['text']
    assert f.of('pins_add')[0]['channel'] == 'CEAP'
    refs = ea.dm_refs(row)
    assert {(r['user'], r['role']) for r in refs} == {(KIKO, 'approver')}       # 신청자 시작 DM 없음
    assert not [kw for kw in f.of('chat_postMessage') if kw['channel'] == 'D-' + MGR]
    assert row['card_ts'] == '1.0'


def test_approve_then_transfer_flow(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('transfer', row['id'], SB).startswith('이미 처리된 결재')  # 승인 전 이체 불가
    assert se.apply_action('approve', row['id'], SB) == '승인은 KiKO·JW·YG만 할 수 있어요.'
    assert se.apply_action('approve', row['id'], KIKO) is None
    row = ea.get(row['id'])
    assert row['status'] == ea.APPROVED
    assert (SB, 'executor') in {(r['user'], r['role']) for r in ea.dm_refs(row)}   # 이체 담당 DM
    assert se.apply_action('approve', row['id'], KIKO).startswith('이미 처리된 결재')
    assert se.apply_action('transfer', row['id'], MGR) == '이체 완료는 경영지원 담당만 누를 수 있어요.'
    assert se.apply_action('transfer', row['id'], JW) is None                       # 대리 이체
    row = ea.get(row['id'])
    assert row['status'] == ea.DONE
    f = se._fake
    assert not any(kw.get('reply_broadcast') for kw in f.of('chat_postMessage'))    # 스레드에만(11-06 KiKO — 채널엔 안 올림)
    assert f.of('pins_remove')[-1]['timestamp'] == row['card_ts']
    updated = {kw['ts'] for kw in f.of('chat_update')}
    assert row['card_ts'] in updated and all(r['ts'] in updated for r in ea.dm_refs(row))


def test_final_flow_kiko_then_jw_or_yg(se, monkeypatch):
    # 11-09 결재선: 요청 → ① KiKO 승인 → ② JW·YG 중 한 명 최종 승인 → ③ 경영지원 이체
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('approve', row['id'], KIKO) is None
    row = ea.get(row['id'])
    assert row['status'] == ea.FINAL
    refs = {(r['user'], r['role']) for r in ea.dm_refs(row)}
    assert {(JW, 'final'), (YG, 'final')} <= refs and (SB, 'executor') not in refs   # 아직 이체 DM 없음
    assert se.apply_action('transfer', row['id'], SB).startswith('이미 처리된 결재')     # 최종 승인 전 이체 불가
    assert se.apply_action('final', row['id'], SB).startswith('최종 승인은 JW·YG만')
    line = ea.step_line(row, ea.steps(row['id']))
    assert '경영지원 (KiKO) 승인' in line and '⏳ JW·YG 최종 승인' in line and '⏸ 이체' in line
    btns = [b['action_id'] for b in ea.buttons(row)]
    assert ea.A_FINAL in btns and ea.A_REJECT in btns and ea.A_REVISE in btns and ea.A_CANCEL in btns
    assert se.apply_action('final', row['id'], YG) is None
    row = ea.get(row['id'])
    assert row['status'] == ea.APPROVED and (SB, 'executor') in {(r['user'], r['role']) for r in ea.dm_refs(row)}
    assert se.apply_action('final', row['id'], JW).startswith('이미 처리된 결재')        # 한 명만
    assert '✅ YG 최종 승인' in ea.step_line(row, ea.steps(row['id']))
    assert any('✅ YG 최종 승인' in kw.get('text', '') for kw in se._fake.of('chat_postMessage'))
    assert se.apply_action('transfer', row['id'], SB) is None and ea.get(row['id'])['status'] == ea.DONE


def test_final_reject_and_self_requests(se, monkeypatch):
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    row = se.process_new_submit(MGR, dict(FIELDS))
    se.apply_action('approve', row['id'], KIKO)
    assert se.apply_action('reject', row['id'], JW, '이유가 없어요') is None
    row = ea.get(row['id'])
    assert row['status'] == ea.REJECTED and '❌ JW 반려' in ea.step_line(row, ea.steps(row['id']))
    assert '처리자 : JW' in ea.card_text(row, ea.steps(row['id']), 'x')
    # KiKO 본인 요청 → ① 자동, 최종 승인 대기
    k = ea.create(ea.FORM_FUND, KIKO, '고광일', dict(FIELDS))
    assert k['status'] == ea.FINAL
    # JW 본인 요청 → ① 없이 바로 최종 승인(11-09 KiKO) — 이체 대기
    j = ea.create(ea.FORM_FUND, JW, '박정우', dict(FIELDS))
    assert j['status'] == ea.APPROVED
    line = ea.step_line(j, ea.steps(j['id']))
    assert '✅ 최종 승인 (JW 본인 요청)' in line and '⏳ 이체' in line and 'KiKO' not in line
    # 최종 승인을 끄면 JW 본인 요청도 예전처럼 ① 승인 대기
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'false')
    assert ea.create(ea.FORM_FUND, JW, '박정우', dict(FIELDS))['status'] == ea.PENDING
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    # 업무요청형은 그대로(승인 없이 처리 대기)
    from dashboard.services import e_approval_forms as forms
    assert not ea.needs_final(forms.FORM_CONTRACT) and ea.needs_final(forms.FORM_EXPENSE)
    # 최종 승인 대기 중엔 요청자도 취소 가능
    m = se.process_new_submit(MGR, dict(FIELDS))
    se.apply_action('approve', m['id'], KIKO)
    assert ea.requester_can_cancel(ea.get(m['id'])) and se.apply_action('cancel', m['id'], MGR) is None


def test_first_step_kiko_or_jw_yg(se, monkeypatch):
    # 11-09 KiKO 휴가일 수 있어 ① 은 KiKO·JW·YG 누구나. JW·YG 가 누르면 최종 승인까지 한 번에
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert {(r['user'], r['role']) for r in ea.dm_refs(row)} == {(KIKO, 'approver'), (JW, 'final'), (YG, 'final')}
    assert ea.A_APPROVE in [b['action_id'] for b in ea.buttons(row, 'final')]
    assert '⏳ KiKO·JW·YG 승인' in ea.step_line(row, ea.steps(row['id']))
    assert 'KiKO·JW·YG 중 한 분' in ea.dm_intro(row, 'final')
    assert se.apply_action('approve', row['id'], JW) is None
    row = ea.get(row['id'])
    assert row['status'] == ea.APPROVED and (SB, 'executor') in {(r['user'], r['role']) for r in ea.dm_refs(row)}
    line = ea.step_line(row, ea.steps(row['id']))
    assert line.startswith('결재: ✅ JW 최종 승인') and '겸' not in line and '경영지원 (JW)' not in line
    assert '⏳ 이체' in line
    assert any(kw.get('text', '') == '✅ JW 최종 승인' for kw in se._fake.of('chat_postMessage'))
    # KiKO 가 ① → JW·YG 는 새 DM 대신 처음 DM 스레드에 알림(DM 한 통만)
    m = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('approve', m['id'], KIKO) is None
    m = ea.get(m['id'])
    assert m['status'] == ea.FINAL and sum(r['user'] == JW for r in ea.dm_refs(m)) == 1
    finals = [r for r in ea.dm_refs(m) if r['role'] == 'final']
    assert ea.A_FINAL in [b['action_id'] for b in ea.buttons(m, 'final')]
    pings = [kw for kw in se._fake.of('chat_postMessage') if '최종 승인 차례' in kw.get('text', '')]
    assert {kw.get('thread_ts') for kw in pings} == {r['ts'] for r in finals}
    # JW 본인 요청 — 바로 이체 대기, DM 은 이체 담당에게만
    j = se.process_new_submit(JW, dict(FIELDS))
    assert j['status'] == ea.APPROVED
    assert {r['role'] for r in ea.dm_refs(j)} <= {'executor', 'notice'}
    # ① 단계 반려도 JW·YG 가능
    r = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('reject', r['id'], YG, '이유 없음') is None
    assert '❌ YG 반려' in ea.step_line(ea.get(r['id']), ea.steps(r['id']))


def test_review_1111_fixes(se):
    # ① G/R 불일치 — 한 번 묻고, 같은 창에서 다시 내면 통과
    assert ea.grn_mismatch('R4226-YM', 'G').startswith('이 프로젝트(R4226-YM)는 R(글로벌그룹) 프로젝트인데 G(글로벌)')
    assert ea.grn_mismatch('R4226-YM', 'R') == '' and ea.grn_mismatch('공통비', 'G') == ''
    assert ea.grn_mismatch('G4049-JW', 'N') == ''
    se._GRN_WARNED.clear()
    assert se._grn_warn_once('V1', 'R4226-YM', 'G') is True
    assert se._grn_warn_once('V1', 'R4226-YM', 'G') is False
    assert se._grn_warn_once('V2', 'R4226-YM', 'G') is True
    # ② 계좌는 이체 완료 때 기억
    f = dict(FIELDS, partner='새거래처', payee_name='홍', bank='신한', account='110-222-333444')
    row = se.process_new_submit(MGR, f)
    assert ea.lookup_payee('새거래처') is None
    se.apply_action('approve', row['id'], KIKO)
    assert se.apply_action('transfer', row['id'], SB) is None
    assert ea.lookup_payee('새거래처')['account'] == '110-222-333444'
    # 은행이 다르면 '예전 계좌' 표시 안 함
    g = dict(partner='새거래처', bank='국민', account='110-222-333444')
    ea.mark_payee_saved(g)
    assert not (g.get('extra') or {}).get('payee_saved')
    # ③ 계산서 글 금액 오타는 양식으로 보지 않음
    from dashboard.services import purchase_invoice_assign as pinv
    assert pinv.parse_invoice_post('11/11 G 533,5000원 강원포장') is None
    assert pinv.parse_invoice_post('11/11 G 533,500원 강원포장')['amount'] == 533500
    # ④ 버튼엔 수정 회차 — 옛 버튼(회차 다름)은 처리 안 함
    m = se.process_new_submit(MGR, dict(FIELDS))
    btn = next(b for b in ea.buttons(m) if b['action_id'] == ea.A_APPROVE)
    assert ea.parse_button_value(btn['value']) == (m['id'], 0) and ea.parse_button_value('7') == (7, None)
    se.apply_action('revise', m['id'], KIKO, '금액 확인')
    ea.resubmit(m['id'], MGR, '강성환', {'amount': 123000})
    assert ea.revision(m['id']) == 1
    new_btn = next(b for b in ea.buttons(ea.get(m['id'])) if b['action_id'] == ea.A_APPROVE)
    assert new_btn['value'] == f"{m['id']}:1" != btn['value']


def test_reminders(se, monkeypatch):
    from datetime import datetime
    import dashboard.utils.redis_client as rc

    class _NoRedis:   # 같은 회차 중복 방지 키가 테스트 Redis 에 남아 두 번째 실행부터 0통이 되던 것 — Redis 없이
        @property
        def redis(self):
            raise RuntimeError('no redis in test')
    monkeypatch.setattr(rc, 'get_redis_client', lambda: _NoRedis())
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    p = se.process_new_submit(MGR, dict(FIELDS))                      # 승인 대기
    f = se.process_new_submit(MGR, dict(FIELDS)); se.apply_action('approve', f['id'], KIKO)   # 최종 승인 대기
    a = se.process_new_submit(MGR, dict(FIELDS)); se.apply_action('approve', a['id'], JW)     # 이체 대기
    r = se.process_new_submit(MGR, dict(FIELDS)); se.apply_action('revise', r['id'], KIKO, '확인')  # 수정 요청
    fresh = se.process_new_submit(MGR, dict(FIELDS))                  # 방금 올라온 건 — 안 보냄

    def age(aid, at):
        with ea._db()._get_connection() as conn:
            conn.execute('UPDATE approvals SET updated_at=? WHERE id=?', (at, aid))
            conn.commit()
    for x in (p, f, a):
        age(x['id'], '2026-11-11 08:00:00')
    age(r['id'], '2026-11-10 09:00:00')
    age(fresh['id'], '2026-11-11 09:50:00')
    now = datetime(2026, 11, 11, 10, 0)
    t = se.remind_targets('morning', ea.open_rows(), now)
    ids = {u: sorted(x[0]['id'] for x in v) for u, v in t.items()}
    assert ids[KIKO] == [p['id']]                    # ① 대기는 KiKO 만(2시간 — JW·YG 는 아직)
    assert ids[JW] == [f['id']] and ids[YG] == [f['id']]
    assert ids[MGR] == [r['id']]                     # 수정 요청 하루 넘음 → 요청자
    assert SB not in ids                             # 이체 대기는 오후 15:30 회차
    assert {u: [x[0]['id'] for x in v] for u, v in se.remind_targets('transfer', ea.open_rows(), now).items()} \
        == {SB: [a['id']]}
    assert se.remind_targets('approve', ea.open_rows(), now).get(MGR) is None   # 오후 회차엔 수정 요청 안 보냄
    # 보내기 — 사람마다 한 통, 주말엔 안 보냄
    n = len(se._fake.of('chat_postMessage'))
    assert se.post_reminders('morning', now) == 4
    sent = se._fake.of('chat_postMessage')[n:]
    body = [kw['blocks'][0]['text']['text'] for kw in sent]
    assert len(sent) == 4 and any('처리할 결재가 1건' in b and '2시간째' in b for b in body)
    assert any('보완 요청을 받은 결재가 1건' in b for b in body)
    assert all(kw['blocks'][-1]['type'] == 'context' and b.startswith('⠀\n') for kw, b in zip(sent, body))
    assert se.post_reminders('morning', datetime(2026, 11, 14, 10, 0)) == 0   # 토요일
    monkeypatch.setenv('EAPPROVAL_REMIND_ENABLED', 'false')
    assert se.post_reminders('approve', datetime(2026, 11, 11, 14, 0)) == 0


def test_reject_notifies_requester_and_origin(se):
    from dashboard.services import purchase_invoice_assign as pinv  # noqa: F401
    row = se.start_from_invoice(MGR, '강성환', 'CINV', '111.1',
                                {'date_md': '10/29', 'grn': 'G', 'amount': 533500, 'partner': '강원포장'},
                                'G4049-JW', '기타비:운반비', '', '전자계산서', '김강원', '신한', '110-511-825643', '일반')
    # 계좌는 이체 완료 때만 기억(11-11) — 반려될 결재의 계좌가 남지 않게
    assert row['origin_ts'] == '111.1' and ea.lookup_payee('강원포장') is None
    assert se.apply_action('reject', row['id'], KIKO, '견적 다시') is None
    assert ea.get(row['id'])['status'] == ea.REJECTED
    dms = [kw for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + MGR]
    assert any('견적 다시' in kw.get('text', '') for kw in dms)
    assert any('반려' in kw['text'] and kw['thread_ts'] == '111.1' for kw in se._inv.of('chat_postMessage'))


def test_approver_request_goes_straight_to_executor(se):
    row = se.process_new_submit(KIKO, dict(FIELDS))
    assert row['status'] == ea.APPROVED
    assert {(r['user'], r['role']) for r in ea.dm_refs(row)} == {(SB, 'executor')}


def test_card_post_failure_cancels(se, monkeypatch):
    def boom(**kw):
        raise RuntimeError('channel_not_found')
    monkeypatch.setattr(se._fake, 'chat_postMessage', boom, raising=False)
    with pytest.raises(RuntimeError):
        se.process_new_submit(MGR, dict(FIELDS))
    rows = [ea.get(i) for i in range(1, 3) if ea.get(i)]
    assert rows and rows[0]['status'] == ea.CANCELLED


def test_handle_new_submit_validation_errors(se):
    acks = []
    se.handle_new_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}},
                         _new_view(partner='처음거래처'))
    assert acks[0]['response_action'] == 'errors' and 'account' in acks[0]['errors']
    view = _new_view(partner='처음거래처')                      # 계좌 칸이 account_1 로 바뀐 화면
    st = view['state']['values']
    st['account_1'] = st.pop('account')
    acks.clear()
    se.handle_new_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}}, view)
    assert 'account_1' in acks[0]['errors'] and 'account' not in acks[0]['errors']


# ── 비품 신청 (11-01) ───────────────────────────────────────────────
def _supply_view(**over):
    vals = {'item': 'A4 용지 박스', 'link': 'https://www.coupang.com/vp/products/1', 'qty': '2',
            'unit_price': '25,000', 'amount': '', 'reason': '용지 소진', 'memo': ''}
    grn = over.pop('grn', 'G')
    vals.update(over)
    state = {k: {k: {'value': v}} for k, v in vals.items()}
    state['grn'] = {'grn': {'selected_option': {'value': grn} if grn else None}}
    return {'state': {'values': state}, 'private_metadata': '{}'}


def test_supply_request_fills_amount_and_common_project(tmp_db):
    f = ea.read_supply_request(_supply_view())
    assert ea.complete_supply_request(f) == {}
    assert f['amount'] == 50000 and f['project_code'] == '공통비'   # 11-20 공통비 고정
    assert f['extra'] == {'link': 'https://www.coupang.com/vp/products/1', 'qty': 2, 'unit_price': 25000,
                          'reason': '용지 소진'}
    f2 = ea.read_supply_request(_supply_view(amount='53,000'))      # 배송비 포함 직접 입력
    ea.complete_supply_request(f2)
    assert f2['amount'] == 53000


def test_supply_request_errors(tmp_db):
    f = ea.read_supply_request(_supply_view(item='', link='쿠팡', qty='0', unit_price='', reason='', grn=''))
    assert set(ea.complete_supply_request(f)) == {'item', 'link', 'qty', 'unit_price', 'reason'}
    # 사업자 구분 칸 없음 — 어느 통장인지는 경영지원 판단(11-05)
    assert 'grn' not in {b.get('block_id') for b in ea.supply_request_view({})['blocks']}


def test_supply_card_and_buttons(tmp_db):
    f = ea.read_supply_request(_supply_view())
    ea.complete_supply_request(f)
    row = ea.create(ea.FORM_SUPPLY, KIKO, '고광일', f)
    assert ea.extra(row)['qty'] == 2 and ea.status_label(row) == ('🔵', '구매 대기')
    t = ea.card_text(row, ea.steps(row['id']), '프로젝트 0 · 회사 재고')
    assert f'비품 신청 #{row["id"]}' in t and 'A4 용지 박스 × 2개' in t and '*단가* : 25,000원 × 2개' in t
    assert '상품 보기' in t and '*사유* : 용지 소진' in t and '계좌' not in t and '⏳ 구매' in t
    assert '사업자 구분' not in t and not row['grn']
    btn = ea.buttons(row, 'executor')[0]
    assert btn['text']['text'] == '🛒 구매 완료' and btn['action_id'] == ea.A_PURCHASE   # 11-27 실제 금액 창
    assert '구매하고 카드에서 [구매 완료]' in ea.dm_intro(row, 'executor')
    row = ea.create(ea.FORM_SUPPLY, KIKO, '고광일', {**f, 'memo': '배송 메시지에 직접 수령'})
    t = ea.card_text(row, ea.steps(row['id']), '프로젝트 0 · 회사 재고')
    assert '*구매 요청사항* : 배송 메시지에 직접 수령' in t and '비고' not in t
    blocks = {b['block_id']: b for b in ea.supply_request_view({})['blocks'] if b.get('block_id')}
    assert not blocks['reason']['element']['multiline'] and blocks['memo']['label']['text'] == '구매 요청사항'


def test_extra_column_added_to_existing_table(tmp_db):
    with tmp_db._get_connection() as conn:          # 10-30 배포 때 만든(extra 없는) 표
        conn.execute('CREATE TABLE approvals (id INTEGER PRIMARY KEY AUTOINCREMENT, form TEXT NOT NULL, '
                     'status TEXT NOT NULL, requester_id TEXT, requester_name TEXT, project_code TEXT, '
                     'cost_category TEXT, content TEXT, evidence TEXT, grn TEXT, partner TEXT, payee_name TEXT, '
                     'bank TEXT, account TEXT, amount INTEGER NOT NULL DEFAULT 0, urgency TEXT, memo TEXT, '
                     'origin_channel TEXT, origin_ts TEXT, card_channel TEXT, card_ts TEXT, '
                     "dm_refs TEXT NOT NULL DEFAULT '[]', created_at TIMESTAMP, updated_at TIMESTAMP)")
        conn.commit()
    row = ea.create(ea.FORM_FUND, MGR, '박정우', FIELDS)
    assert ea.extra(row) == {}


def test_supply_flow_purchase_done(se):
    f = ea.read_supply_request(_supply_view())
    ea.complete_supply_request(f)
    row = se.process_supply_submit(MGR, f)
    assert row['status'] == ea.PENDING and row['project_code'] == '공통비'
    assert se.apply_action('approve', row['id'], KIKO) is None
    assert se.apply_action('transfer', row['id'], MGR) == '구매 완료는 경영지원 담당만 누를 수 있어요.'
    assert se.apply_action('transfer', row['id'], SB) is None
    assert ea.get(row['id'])['status'] == ea.DONE
    msgs = se._fake.of('chat_postMessage')
    assert any('구매 완료' in kw.get('text', '') and not kw.get('reply_broadcast') for kw in msgs)
    assert any('구매가 끝났어요' in kw.get('text', '') and kw['channel'] == 'D-' + MGR for kw in msgs)
    assert not se._inv.of('chat_postMessage')                     # 계산서 글 없음


def _approved_supply(se):
    f = ea.read_supply_request(_supply_view(qty='2', unit_price='95,000'))
    ea.complete_supply_request(f)
    row = se.process_supply_submit(MGR, f)
    assert se.apply_action('approve', row['id'], KIKO) is None
    if ea.get(row['id'])['status'] == ea.FINAL:
        assert se.apply_action('final', row['id'], YG) is None
    row = ea.get(row['id'])
    assert row['status'] == ea.APPROVED and row['amount'] == 190000
    return row


def test_purchase_done_with_discounted_amount(se):
    """11-27 KiKO #100 — 최종 승인 뒤 할인으로 덜 냈다. 보완 요청 없이 [🛒 구매 완료] 창에서 실제 금액으로 끝낸다."""
    row = _approved_supply(se)
    ids = [b['action_id'] for b in ea.buttons(row)]
    assert ea.A_PURCHASE in ids and ea.A_TRANSFER not in ids
    v = ea.purchase_view(row, ea.revision(row['id']))
    sub = {'state': {'values': {'paid': {'paid': {'value': '200,000'}}, 'pmemo': {'pmemo': {'value': ''}}}},
           'private_metadata': v['private_metadata']}
    assert '요청 금액(190,000원)보다 많아요' in ea.read_purchase_view(sub)[1]['paid']
    sub['state']['values'] = {'paid': {'paid': {'value': '180,600'}}, 'pmemo': {'pmemo': {'value': '배송 예정 12월 1일'}}}
    f, errs = ea.read_purchase_view(sub)
    assert errs == {} and f['paid'] == 180600
    assert se.process_purchase(MGR, f['aid'], f['paid'], f['memo'], f['rev']) == '구매 완료는 경영지원 담당만 누를 수 있어요.'
    assert se.process_purchase(SB, f['aid'], f['paid'], f['memo'], f['rev']) is None
    done = ea.get(row['id'])
    assert done['status'] == ea.DONE and done['amount'] == 180600
    x = ea.extra(done)
    assert x['requested_amount'] == 190000 and x['purchase_memo'] == '배송 예정 12월 1일'
    text = ea.card_text(done, ea.steps(done['id']), '공통비')
    assert '180,600원 (요청 190,000원 · 할인 9,400원)' in text and '배송 예정 12월 1일' in text
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == done['card_ts']]
    assert any('🛒 실제 결제 180,600원' in t for t in logs)


def test_supply_revise_cheaper_keeps_approval(se):
    """11-27 KiKO — 비품도 같은 상품이고 금액이 같거나 줄면 다시 올려도 받은 승인 그대로."""
    row = _approved_supply(se)
    assert se.apply_action('revise', row['id'], SB, '할인 포함 180,600원으로') is None
    f = ea.read_supply_request(dict(_supply_view(qty='2', unit_price='95,000', amount='180,600'),
                                    private_metadata=json.dumps({'edit': row['id']})))
    assert ea.complete_supply_request(f) == {}
    new = se.process_supply_submit(SB, f)                     # 어드민(SB)이 요청자 대신
    assert new['status'] == ea.APPROVED and new['amount'] == 180600
    assert ea.extra(new)['requested_amount'] == 190000         # 할인 정보가 카드에(11-27 #100)
    assert '180,600원 (요청 190,000원 · 할인 9,400원)' in ea.card_text(new, ea.steps(new['id']), '공통비')
    v = ea.purchase_view(new, ea.revision(new['id']))           # 구매 완료 때 그대로 끝내도 할인 정보 유지
    se.process_purchase(SB, new['id'], 180600, '', json.loads(v['private_metadata'])['rev'])
    done = ea.get(new['id'])
    assert done['status'] == ea.DONE and ea.extra(done)['requested_amount'] == 190000
    assert '실제 결제' in ea.card_text(done, ea.steps(done['id']), '공통비')
    row2 = _approved_supply(se)                               # 다른 상품(품명)으로 바꾸면 처음부터
    assert se.apply_action('revise', row2['id'], SB, 'x') is None
    g = ea.read_supply_request(dict(_supply_view(item='B4 용지', qty='2', unit_price='95,000'),
                                    private_metadata=json.dumps({'edit': row2['id']})))
    ea.complete_supply_request(g)
    assert se.process_supply_submit(MGR, g)['status'] == ea.PENDING


def test_handle_supply_submit_validation(se):
    acks = []
    se.handle_supply_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}}, _supply_view(link='없음'))
    assert acks[0]['response_action'] == 'errors' and 'link' in acks[0]['errors']


def test_supply_login_only_link_and_no_unfurl(se):
    """11-11 #15: 마이페이지 주소를 넣어 다른 사람은 로그인 화면만 — 한 번 확인. 카드 아래 링크 미리보기도 끔."""
    assert ea.login_only_link('https://www.diaryon.co.kr/myshop/index.html')
    assert ea.login_only_link('https://shop.example.com/order/cart.php?x=1')
    assert not ea.login_only_link('https://www.coupang.com/vp/products/1')
    assert not ea.login_only_link('https://smartstore.naver.com/abc/products/123')
    assert not ea.login_only_link('https://x.kr/product/order-made-diary/12') and not ea.login_only_link('쿠팡')
    view = dict(_supply_view(link='https://www.diaryon.co.kr/myshop/index.html'), id='V-LINK')
    acks = []
    se.handle_supply_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}}, view)
    assert acks[0]['response_action'] == 'errors' and '로그인 화면' in acks[0]['errors']['link']
    se.handle_supply_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}}, view)   # 맞다고 다시 내면 통과
    assert acks[1] == {}
    row = se.process_new_submit(MGR, dict(FIELDS))
    posted = [kw for kw in se._fake.of('chat_postMessage') if kw.get('blocks')]
    assert posted and all(kw.get('unfurl_links') is False and kw.get('unfurl_media') is False for kw in posted)
    se.refresh(row)
    assert all(kw.get('attachments') == [] for kw in se._fake.of('chat_update'))


def test_dm_is_notice_with_card_link_no_buttons(se):
    """DM 은 알림+카드 링크만, 버튼은 채널 카드에만(11-01)."""
    row = se.process_new_submit(MGR, dict(FIELDS))
    f = se._fake
    card, dms = f.of('chat_postMessage')[0], f.of('chat_postMessage')[1:]
    assert any(b['type'] == 'actions' for b in card['blocks'])                     # 카드엔 승인·반려
    appr = next(kw for kw in dms if kw['channel'] == 'D-' + KIKO)
    assert not any(b['type'] == 'actions' for b in appr['blocks'])
    txt = json.dumps(appr['blocks'], ensure_ascii=False)
    assert '승인을 요청했어요' in txt and 'https://x/p' in txt and '533,500원' in txt
    se.apply_action('approve', row['id'], KIKO)
    upd = [kw for kw in f.of('chat_update') if kw['channel'] == 'D-' + KIKO][-1]   # 처리 뒤 상태로 바뀜
    assert '이체 대기' in json.dumps(upd['blocks'], ensure_ascii=False)


def test_shortcuts_registered_and_match_manifest():
    """입력창 [/] 바로가기 — 핸들러 등록과 manifest callback_id 가 같아야 슬랙에서 열린다."""
    import os
    import yaml
    from dashboard.blueprints import slack_eapproval as se

    class _App:
        def __init__(self):
            self.shortcuts = []

        def shortcut(self, cid):
            self.shortcuts.append(cid)
            return lambda f: f

        def __getattr__(self, name):          # action/view/command/options — 데코레이터만 흉내
            return lambda *a, **k: (lambda f: f)

    app = _App()
    se.register_eapproval_handlers(app)
    assert set(app.shortcuts) == {ea.SC_HUB}
    path = os.path.join(os.path.dirname(__file__), '..', '..', 'docs', 'slack_eapproval_manifest.yml')
    with open(path, encoding='utf-8') as fh:
        man = yaml.safe_load(fh)
    assert {s['callback_id'] for s in man['features']['shortcuts']} == {ea.SC_HUB}


def test_hub_view_is_menu_without_submit():
    v = ea.hub_view()
    assert v['blocks'] == ea.hub_blocks()
    assert 'submit' not in v                      # 고르면 입력 창이 위에 쌓인다
    # 고르기 칸 없이 양식마다 버튼 — action_id 는 블록 안에서 겹치지 않고, 메뉴 양식이 빠짐없이
    acts = [e for b in v['blocks'] if b['type'] == 'actions' for e in b['elements']]
    assert all(e['type'] == 'button' for e in acts)
    ids = [e['action_id'] for e in acts]
    assert len(ids) == len(set(ids))
    assert {e['value'] for e in acts if e['action_id'].startswith(ea.A_FORM_OPEN)} == \
        {o['value'] for o in ea.forms.menu_options()}
    import re
    pat = re.compile(rf'^{ea.A_FORM_OPEN}(_.+)?$')
    assert all(pat.match(i) for i in ids if i.startswith(ea.A_FORM_OPEN)) and pat.match(ea.A_FORM_OPEN)
    assert not pat.match(ea.A_FORM_PICK)


class _ViewClient:
    def __init__(self):
        self.calls = []

    def views_open(self, **kw):
        self.calls.append(('open', None))
        return {'view': {'id': 'V-new'}}

    def views_update(self, **kw):
        self.calls.append(('update', kw['view_id']))

    def views_push(self, **kw):
        self.calls.append(('push', kw.get('trigger_id') or kw.get('interactivity_pointer')))
        return {'view': {'id': 'V-pushed'}}


def test_hub_buttons_push_over_menu(monkeypatch):
    """메뉴 창 안에서 누르면 그 위에 쌓는다([취소] → 메뉴로). 채널 메뉴 메시지면 새 창."""
    from dashboard.blueprints import slack_eapproval as se
    monkeypatch.setattr(se.threading, 'Thread', lambda target, daemon=True, args=(): type('T', (), {'start': lambda s: None})())
    in_view = {'container': {'type': 'view'}, 'view': {'id': 'V-hub', 'type': 'modal'}, 'trigger_id': 'T1'}
    in_msg = {'container': {'type': 'message'}, 'channel': {'id': 'C1'}, 'trigger_id': 'T2'}
    assert se._hub_view_id(in_view) == 'V-hub' and se._hub_view_id(in_msg) == ''
    assert se._push_kw(in_view) == {'trigger_id': 'T1'} and se._push_kw(in_msg) is None

    c = _ViewClient()
    se.open_new_modal(c, 'T', 'U1', origin='shortcut', push={'trigger_id': 'T1'})
    se.open_form_modal(c, 'T', 'U1', ea.forms.menu_options()[0]['value'], push={'trigger_id': 'T1'})
    assert c.calls == [('push', 'T1'), ('push', 'T1')]

    c = _ViewClient()
    se.open_new_modal(c, 'T', 'U1', origin='menu')
    assert c.calls == [('open', None)]


def test_home_tab_opens_new_modal_not_update(monkeypatch):
    """홈 탭 버튼은 container=view 지만 모달이 아니라 홈을 바꾸면 안 된다 — 새 창으로."""
    from dashboard.blueprints import slack_eapproval as se
    home = {'container': {'type': 'view'}, 'view': {'id': 'V-home', 'type': 'home'}}
    assert se._hub_view_id(home) == '' and se._from_home(home)
    assert ea.home_view()['type'] == 'home' and ea.home_view()['blocks'] == ea.hub_blocks()

    published = []

    class _C:
        def views_publish(self, **kw):
            published.append(kw)

    se.reset_home(_C(), {'user': {'id': 'U1'}})
    acts = [b for b in published[0]['view']['blocks'] if b['type'] == 'actions'][0]
    assert published[0]['user_id'] == 'U1' and acts['block_id'].startswith('eap_sel_')


def test_workflow_step_opens_hub_and_completes(monkeypatch):
    """워크플로 단계 「전자결재 열기」 — 단계 토큰·pointer 로 메뉴 창을 열고 단계를 끝낸다. manifest 키도 같아야."""
    import os
    import yaml
    from dashboard.blueprints import slack_eapproval as se
    fns, opened, done = {}, [], []

    class _App:
        def function(self, cid):
            return lambda f: fns.setdefault(cid, f)

        def __getattr__(self, name):
            return lambda *a, **k: (lambda f: f)

    class _WC:
        def __init__(self, token):
            self.token = token

        def views_open(self, **kw):
            opened.append((self.token, kw['interactivity_pointer'], kw['view']['title']['text']))

    import slack_sdk
    monkeypatch.setattr(slack_sdk, 'WebClient', _WC)
    se.register_eapproval_handlers(_App())
    import dashboard.blueprints.slack_bot as sb
    monkeypatch.setattr(sb, '_STAFF_CACHE', {})
    monkeypatch.setattr(sb, '_settlement_checker_ids', lambda: ())
    from dashboard.services import hr
    monkeypatch.setattr(hr, 'find_by_slack', lambda uid: {'U_STAFF': {'access': 'staff'},
                                                         'U_FIELD': {'access': 'field'}}.get(uid))
    fns[ea.FN_OPEN_MENU](body={'event': {'bot_access_token': 'xwfp-1'}},
                         inputs={'interactivity': {'interactivity_pointer': 'P1', 'interactor': {'id': 'U_STAFF'}}},
                         fail=lambda error: done.append(error))
    # 창을 연 직후엔 단계를 끝내지 않는다 — 끝내면 슬랙이 창 버튼을 막는다
    assert opened == [('xwfp-1', 'P1', '전자결재')] and done == []
    # 사무실 직원이 아니면 안내 창만 열고 단계를 끝낸다(5차 점검)
    fns[ea.FN_OPEN_MENU](body={'event': {'bot_access_token': 'xwfp-1'}},
                         inputs={'interactivity': {'interactivity_pointer': 'P2', 'interactor': {'id': 'U_FIELD'}}},
                         fail=lambda error: done.append(error))
    assert opened[-1] == ('xwfp-1', 'P2', '사무실 직원 전용') and len(done) == 1
    assert ea.hub_view().get('notify_on_close') is True
    path = os.path.join(os.path.dirname(__file__), '..', '..', 'docs', 'slack_eapproval_manifest.yml')
    with open(path, encoding='utf-8') as fh:
        man = yaml.safe_load(fh)
    assert ea.FN_OPEN_MENU in man['functions']


def test_step_completes_on_close_and_successful_submit(monkeypatch):
    """워크플로 창: 닫힘·오류 없는 제출이면 단계 끝냄, 오류 ack·일반 창이면 안 끝냄."""
    from dashboard.blueprints import slack_eapproval as se
    done = []
    monkeypatch.setattr(se.threading, 'Thread', lambda target, daemon=True, args=(): type('T', (), {'start': lambda s: target()})())

    class _WC:
        def __init__(self, token):
            pass

        def functions_completeSuccess(self, function_execution_id, outputs):
            done.append(function_execution_id)

    import slack_sdk
    monkeypatch.setattr(slack_sdk, 'WebClient', _WC)
    fbody = {'function_data': {'execution_id': 'Fx1'}, 'bot_access_token': 'xwfp-1'}
    se._ack_completing_step(lambda **k: None, fbody)(response_action='errors', errors={'a': 'b'})
    assert done == []
    se._ack_completing_step(lambda **k: None, fbody)()
    assert done == ['Fx1']
    se._complete_step({'view': {'id': 'V'}})              # 채널 메뉴로 연 일반 창
    assert done == ['Fx1']


def test_workflow_view_buttons_work_without_trigger_id(monkeypatch):
    """워크플로로 연 창의 버튼 요청엔 trigger_id 가 없다(interactivity_pointer 만) — 그 pointer 로 쌓는다."""
    from dashboard.blueprints import slack_eapproval as se
    monkeypatch.setattr(se.threading, 'Thread', lambda target, daemon=True, args=(): type('T', (), {'start': lambda s: None})())
    acts = {}

    class _App:
        def action(self, aid):
            return lambda f: acts.setdefault(aid, f)

        def __getattr__(self, name):
            return lambda *a, **k: (lambda f: f)

    se.register_eapproval_handlers(_App())
    body = {'container': {'type': 'view'}, 'view': {'id': 'V-wf', 'type': 'modal'}, 'user': {'id': 'U1'},
            'interactivity': {'interactivity_pointer': 'P9'},
            'actions': [{'selected_option': {'value': ea.forms.menu_options()[0]['value']}}]}
    c = _ViewClient()
    acts[ea.A_NEW](ack=lambda: None, body=body, client=c)
    acts[ea.A_NEW_SUPPLY](ack=lambda: None, body=body, client=c)
    acts[ea.A_FORM_PICK](ack=lambda: None, body=body, client=c)
    assert c.calls == [('push', 'P9')] * 3


def test_stacked_view_cancel_keeps_step_and_submit_clears():
    """쌓인 창 [취소] → 메뉴로(단계 유지). 전부 닫힘·맨 아래 창 닫힘이면 끝냄. 쌓인 창 제출은 clear."""
    from dashboard.blueprints import slack_eapproval as se
    done, acks = [], []
    orig = se._complete_step
    se._complete_step = lambda body: done.append(body.get('tag'))
    try:
        closed = {}

        class _App:
            def view_closed(self, cid):
                return lambda f: closed.setdefault('h', f)

            def __getattr__(self, name):
                return lambda *a, **k: (lambda f: f)

        se.register_eapproval_handlers(_App())
        h = closed['h']
        h(ack=lambda: None, body={'tag': 'back', 'view': {'previous_view_id': 'V-hub'}, 'is_cleared': False})
        h(ack=lambda: None, body={'tag': 'x', 'view': {'previous_view_id': 'V-hub'}, 'is_cleared': True})
        h(ack=lambda: None, body={'tag': 'root', 'view': {'previous_view_id': None}})
        assert done == ['x', 'root']

        se._ack_completing_step(lambda **k: acks.append(k), {'view': {'previous_view_id': 'V-hub'}})()
        se._ack_completing_step(lambda **k: acks.append(k), {'view': {}})()
        assert acks == [{'response_action': 'clear'}, {}]
    finally:
        se._complete_step = orig


def test_bank_is_select_and_old_names_map():
    """은행은 고르기 칸 — 예전 직접 입력값(29가지)은 항목으로 맞춰 미리 채우고, 애매하면 비운다(11-05)."""
    nb = forms.normalize_bank
    assert nb('국민') == nb('KB국민은행') == nb('국민은행') == 'KB국민은행'
    assert nb('신한은핸') == '신한은행' and nb('IBK기업은행') == nb('기업') == 'IBK기업은행'
    assert nb('농협은행') == nb('농협') == '농협' and nb('sc제일은행') == nb('한국스탠다드차타드은행 SC') == 'SC제일은행'
    assert nb('새마을 금고') == '새마을금고' and nb('정보통신부우체국') == '우체국'
    assert nb('신한은행(농협)') == '' and nb('') == '' and nb('모르는은행') == ''
    el = next(b for b in ea.transfer_input_blocks({'bank': '국민'}) if b['block_id'] == 'bank')['element']
    assert el['type'] == 'static_select' and el['initial_option']['value'] == 'KB국민은행'
    el = next(b for b in ea.transfer_input_blocks({'bank': '신한은행(농협)'}) if b['block_id'] == 'bank')['element']
    assert 'initial_option' not in el
    vals = {'bank_3': {'bank': {'type': 'static_select', 'selected_option': {'value': '농협'}}}}
    assert ea.field_value(vals, 'bank') == '농협'                        # 다시 채운 칸(bank_N)도
    f = next(x for x in forms.get(forms.FORM_EXPENSE).fields if x.key == 'bank')
    assert f.kind == 'select' and f.options == forms.BANKS


def test_contract_form_has_section_dividers():
    """계약서 창은 칸이 많아 묶음마다 구분선·제목 — 대금·인수·발송·보증보험, 비고 앞은 구분선만(11-05)."""
    blocks = forms.form_view(forms.FORM_CONTRACT, {'form': forms.FORM_CONTRACT})['blocks']
    titles = [b['text']['text'] for b in blocks if b['type'] == 'section' and b['text']['text'].startswith('*')]
    assert titles == ['*💰 대금*', '*📦 인수·납기*', '*✉️ 계약서 발송*', '*🛡️ 보증 조건 (계약서 기재)*']
    assert sum(b['type'] == 'divider' for b in blocks) == 5
    ids = [b.get('block_id') for b in blocks if b['type'] == 'input']
    assert ids.index('total') < ids.index('deposit')                 # 총액 → 나눠 받는 금액 순
    # 구분선이 있어도 읽기는 그대로(입력 칸만 읽음)
    assert 'section' not in {f.kind for f in forms.get(forms.FORM_CONTRACT).fields}


def test_insurance_fills_rate_years_from_contract(monkeypatch):
    """보증보험 신청 — 이 현장 계약서에 적은 보증금율·기간을 채운다. 계약서 보증이 하나면 종류도(11-05)."""
    from dashboard.blueprints import slack_eapproval as se
    terms = {'하자보증': ('3', '2'), '계약보증': ('10', '1')}
    monkeypatch.setattr(se, 'contract_terms', lambda code: dict(terms) if code == 'G1' else {})
    v = {'kind': '하자보증'}
    se.fill_insurance_from_contract(v, 'G1')
    assert v['rate'] == '3' and v['years'] == '2'
    v = {'kind': '하자보증', 'rate': '5'}                       # 직접 넣은 값은 그대로
    se.fill_insurance_from_contract(v, 'G1')
    assert v['rate'] == '5' and v['years'] == '2'
    v = {'kind': '계약보증', 'rate': '3', 'years': '2'}        # 종류를 바꿔 고르면 그 종류 값으로
    se.fill_insurance_from_contract(v, 'G1', override=True)
    assert (v['rate'], v['years']) == ('10', '1')
    v = {}
    se.fill_insurance_from_contract(v, 'G1')                     # 둘이면 종류는 고르게 둔다
    assert v == {}
    terms.pop('계약보증')
    se.fill_insurance_from_contract(v, 'G1')                     # 하나면 종류까지
    assert v == {'kind': '하자보증', 'rate': '3', 'years': '2'}
    v = {'kind': '하자보증'}
    se.fill_insurance_from_contract(v, 'X')                      # 계약서 없음 → 그대로
    assert v == {'kind': '하자보증'}
    ins = forms.get(forms.FORM_INSURANCE)
    assert next(f for f in ins.fields if f.key == 'kind').dispatch
    titles = [b['text']['text'] for b in forms.form_view(forms.FORM_CONTRACT, {})['blocks']
              if b['type'] == 'section']
    assert '*🛡️ 보증 조건 (계약서 기재)*' in titles


def test_my_requests_view_splits_long_text():
    text = '\n'.join(f'• 줄 {i} ' + '가' * 100 for i in range(80))
    v = ea.my_requests_view(text)
    secs = [b for b in v['blocks'] if b['type'] == 'section']
    assert len(secs) > 1 and all(len(b['text']['text']) <= 3000 for b in secs)
    assert v['blocks'][-1]['elements'][0]['action_id'] == ea.A_HUB_BACK


def test_invoice_pick_blocks_duplicate_of_prepaid_request(tmp_db):
    """계산서 없이 먼저 올린 같은 건(G·금액·거래처)이 있으면 계산서를 골라 또 올리지 못한다(두 번 이체 방지, 11-06)."""
    first = ea.create(ea.FORM_FUND, MGR, '박정우', dict(FIELDS))
    f = dict(FIELDS, origin_channel='CINV', origin_ts='111.1')
    errs = ea.complete_new_request(f)
    assert '같은 건' in errs.get('invoice', '')
    f2 = dict(FIELDS, origin_channel='CINV', origin_ts='111.1', _edit=first['id'])   # 자기 자신 수정은 통과
    assert 'invoice' not in ea.complete_new_request(f2)


def test_amount_with_man_unit_rejected(tmp_db):
    """'35만원'이 35원으로 들어가던 것 — 숫자·쉼표·원만(11-06)."""
    assert ea.bad_amount('35만원') and ea.bad_amount('1.5') and not ea.bad_amount('350,000원')
    assert 'amount' in ea.complete_new_request(dict(FIELDS, _bad=ea.amount_errors({'amount': '35만원'})))
    errs = forms.validate(forms.FORM_CONTRACT, {'project': 'G1', 'total': '1,000만', 'receiver': 'a',
                                                'receiver_phone': '1', 'send': '이메일', 'contact': 'a@b.c'})
    assert '35만' in errs.get('total', '')


def test_expense_transfer_confirm_hides_account(tmp_db):
    """[💸 이체 완료] 확인 창은 채널 카드에 실려 누구나 열 수 있다 — 개인 계좌 빼기(11-06)."""
    row = ea.create(forms.FORM_EXPENSE, MGR, '박정우', {
        'project_code': 'G1', 'amount': 50000,
        'extra': {'f': {'bank': '국민', 'account': '123-45-6789', 'amount': '50000'}}})
    row = ea.transition(row['id'], 'approve', KIKO, '고광일')
    btn = next(b for b in ea.buttons(row) if b['action_id'] == ea.A_TRANSFER)
    assert '123-45-6789' not in json.dumps(btn, ensure_ascii=False) and '50,000원' in btn['confirm']['text']['text']


def test_confirm_text_capped_at_300():
    assert len(ea._confirm('t', 'x' * 400, 'ok')['text']['text']) == 298


def test_invoice_read_from_screen_when_meta_missing():
    """계산서를 고른 뒤 창 갱신이 실패해도 화면에 보이는 계산서로 올린다(11-06)."""
    opt = ea.invoice_option({'ch': 'CINV', 'ts': '111.1', 'parsed': {'grn': 'G', 'amount': 533500, 'partner': '강원포장'}})
    view = {'private_metadata': json.dumps({}), 'state': {'values': {
        'invoice': {ea.A_INVOICE: {'selected_option': opt}}, 'amount': {'amount': {'value': '1'}}}}}
    f = ea.read_new_request(view)
    assert f['origin_ts'] == '111.1' and f['amount'] == 533500 and not f.get('_bad')


def test_n_account_goes_to_yg_jw_and_sb_gets_notice(tmp_db, monkeypatch):
    """G·R 통장 = SB, N통장 = YG·JW 에게 이체 요청 + SB 에게 알림만(11-06 KiKO)."""
    monkeypatch.delenv('EAPPROVAL_EXECUTOR_DM_IDS', raising=False)
    from dashboard.services.settlement_checkers import checker_ids
    sb = checker_ids()[0]
    g = ea.create(ea.FORM_FUND, MGR, '박정우', dict(FIELDS))
    n = ea.create(ea.FORM_FUND, MGR, '박정우', dict(FIELDS, grn='N'))
    assert ea.executor_dm_ids(g) == (sb,) and ea.notice_ids(g) == ()
    assert ea.executor_dm_ids(n) == (YG, JW) and ea.notice_ids(n) == (sb,)
    n = ea.transition(n['id'], 'approve', KIKO, '고광일')
    assert 'N통장 건이라 YG·JW님에게 이체 요청' in ea.dm_intro(n, 'notice')
    # 두 분 다 받으니 중복 이체 주의(11-11) — G·R 이체 요청엔 없음
    assert '⚠️ N통장 건이라 YG·JW 두 분께 같이 갔어요' in ea.dm_intro(n, 'executor')
    assert '⚠️' not in ea.dm_intro(ea.transition(g['id'], 'approve', KIKO, '고광일'), 'executor')
    exp = ea.create(forms.FORM_EXPENSE, MGR, '박정우', {'project_code': 'G1', 'amount': 1000, 'grn': 'N'})
    assert ea.executor_dm_ids(exp) == (sb,)            # 개인경비는 사업자 구분 없이 경영지원
    assert ea.executor_dm_ids() == (sb,)               # 증명서 등 결재 없는 곳
    monkeypatch.setenv('EAPPROVAL_EXECUTOR_DM_IDS', KIKO)   # 시험 모드면 통장과 관계없이 그 사람만
    assert ea.executor_dm_ids(n) == (KIKO,) and ea.notice_ids(n) == ()


def test_common_cost_categories_only_for_common_site(tmp_db):
    """공통비 전용 분류(사무 집기 등) — 현장이 「공통비」일 때만(11-06)."""
    from dashboard.services import purchase_invoice_assign as pinv
    assert pinv.cost_label('공통비:집기비품') == '공통비 · 사무 집기·비품'
    assert pinv.cost_project_error('공통비:집기비품', '공통비') == ''
    assert pinv.cost_project_error('공통비:집기비품', 'G4049-JW')
    assert pinv.cost_project_error('기타비:기타', '공통비')                  # 공통비엔 공통비 분류만(11-20 #66)
    assert pinv.cost_project_error('', '공통비') == ''
    ok = dict(FIELDS, project_code='공통비', cost_category='공통비:집기비품')
    assert 'cost' not in ea.complete_new_request(ok)
    assert 'cost' in ea.complete_new_request(dict(FIELDS, cost_category='공통비:집기비품'))
    errs = forms.validate(forms.FORM_EXPENSE, {'use_date': '2026-11-06', 'project': 'G4049-JW',
                                               'cost': '공통비 · 사무 집기·비품', 'amount': '10000',
                                               'bank': 'KB국민은행', 'account': '12345678901', 'reason': 'x'})
    assert 'cost' in errs


def test_form_cards_simulation_fixes():
    """11-06 양식별 카드 시뮬레이션에서 찾은 것 — 보증 단위·계약서 둘째 줄·법인카드 가린 번호·개인경비 중복."""
    ins = forms.card_lines(forms.FORM_INSURANCE, {'kind': '계약보증', 'rate': '10', 'years': '1'})
    assert '보증금율: 10%' in ins and '보증 기간: 1년' in ins
    assert forms.summary(forms.FORM_CONTRACT, {'deposit': '3432000', 'balance': '8008000'}) == \
        '계약금 3,432,000원 · 잔금 8,008,000원'
    assert not any('본인 계좌' in ln for ln in forms.card_lines(forms.FORM_EXPENSE, {'amount': '15000'}))
    row = {'id': 9, 'form': forms.FORM_CARDEXP, 'status': ea.DONE, 'amount': 0, 'requester_name': '박민우',
           'created_at': '2026-11-06 10:00:00',
           'extra': json.dumps({'f': {'card_no': '4518-****-****-1234', 'start': '2026-10-01', 'end': '2026-10-31'}})}
    t = ea.card_text(row, [{'step': 'transfer', 'result': 'done', 'actor_name': '황샛별',
                            'at': '2026-11-06 14:00:00', 'reason': None}], '현장 무관')
    assert '카드번호 : 4518-****-****-1234' in t


def test_corpdocs_pickup_needs_no_address():
    base = {'grn': 'G (글로벌)', 'docs': ['인감증명서'], 'reason': '입찰'}
    assert forms.validate(forms.FORM_CORPDOCS, dict(base, receive='직접 수령')) == {}
    assert 'dest' in forms.validate(forms.FORM_CORPDOCS, dict(base, receive='등기'))


def test_menu_has_both_buttons():
    els = ea.menu_blocks()[1]['elements']
    assert [e['action_id'] for e in els] == [ea.A_NEW, ea.A_NEW_SUPPLY, ea.A_FORM_PICK, 'cert_open', ea.A_MY_REQUESTS]
    assert {o['value'] for o in els[2]['options']} == set(ea.forms.FORMS)
    text = ea.menu_blocks()[0]['text']['text']
    assert '회사 재고 자재 포함) → 💸 자금집행' in text and '사무용 비품 → 🛒 비품 신청' in text


def test_my_requests_open_and_recent_closed(se):
    """[📂 내 요청] — 내 것만, 진행 중 + 최근 끝난 것, 누른 사람에게만(11-03)."""
    a = se.process_new_submit(MGR, dict(FIELDS))
    b = se.process_new_submit(MGR, dict(FIELDS))
    se.process_new_submit(JW, dict(FIELDS))                       # 남의 요청은 안 보임
    se.apply_action('reject', b['id'], KIKO, '금액 확인')
    opened, closed = ea.my_requests(MGR)
    assert [r['id'] for r in opened] == [a['id']] and [r['id'] for r in closed] == [b['id']]
    se.post_my_requests(se._fake, {'user': {'id': MGR}, 'channel': {'id': 'CEAP'}}, MGR)
    eph = se._fake.of('chat_postEphemeral')[-1]
    assert eph['user'] == MGR and eph['channel'] == 'CEAP'
    t = eph['text']
    assert f'자금집행 #{a["id"]}' in t and '승인 대기' in t and '진행 중 (1건)' in t
    assert f'자금집행 #{b["id"]}' in t and '반려' in t and '<https://x/p|카드 보기>' in t
    assert '진행 중인 요청이 없어요.' in ea.my_requests_text([], [], {})


# ── 나머지 양식 (11-01) ─────────────────────────────────────────────
from dashboard.services import e_approval_forms as forms  # noqa: E402


def _form_state(form_key, vals, meta=None, pv=1):
    """form_view 가 만든 block_id 그대로 state 를 꾸민다."""
    view = forms.form_view(form_key, {'pv': pv, **(meta or {})})
    st = {}
    for b in view['blocks']:
        if b.get('type') != 'input':
            continue
        el, bid = b['element'], b['block_id']
        keys = [f.key for f in forms.FORMS[form_key].fields]
        key = bid if bid in keys else bid.rsplit('_', 1)[0]      # 'total_2' → 'total', 'deposit_date' 그대로
        v = vals.get(key)
        if el['type'] == 'external_select':
            st[bid] = {el['action_id']: {'selected_option': {'value': v} if v else None}}
        elif el['type'] == 'datepicker':
            st[bid] = {el['action_id']: {'selected_date': v}}
        elif el['type'] == 'static_select':
            st[bid] = {el['action_id']: {'selected_option': {'value': v} if v else None}}
        elif el['type'] == 'multi_static_select':
            st[bid] = {el['action_id']: {'selected_options': [{'value': x} for x in (v or [])]}}
        else:
            st[bid] = {el['action_id']: {'value': v}}
    return {'private_metadata': view['private_metadata'], 'state': {'values': st}}


CONTRACT = {'project': 'G4237-MJ', 'total': '11440000', 'receiver': '윤명림', 'receiver_phone': '010-4312-1990',
            'send': '대면', 'contact': '010-4312-1990', 'deposit': '5720000', 'deposit_date': '2026-10-30',
            'balance': '5720000', 'delivery': '2026-11-20'}


def test_contract_form_prefill_read_validate_and_task_flow(tmp_db):
    rec = {'총액 2': '11440000.0', '발주처 담당자': '윤명림', '발주처 연락처': '010-4312-1990', '발주처 이메일': '-'}
    pre = forms.prefill(forms.get(forms.FORM_CONTRACT), rec)
    assert pre == {'total': '11440000', 'receiver': '윤명림', 'receiver_phone': '010-4312-1990'}   # '-' 는 비움
    key, vals = forms.read_form(_form_state(forms.FORM_CONTRACT, CONTRACT))
    assert key == forms.FORM_CONTRACT and vals['total'] == '11440000' and vals['deposit_date'] == '2026-10-30'
    assert forms.validate(key, vals) == {}
    assert set(forms.validate(key, {**vals, 'send': '', 'receiver': ''})) == {'send', 'receiver'}
    row = ea.create(key, MGR, '강성환', {'project_code': 'G4237-MJ', 'amount': forms.amount_of(key, vals),
                                       'grn': 'G', 'extra': {'f': vals, 'title': forms.doc_title(key, vals, '강성환')}})
    assert row['status'] == ea.APPROVED and ea.title(row).startswith('G계약서 작성 요청 #')   # 승인 없이 바로 처리 대기
    assert ea.status_label(row) == ('🔵', '처리 대기')
    labels = [b['text']['text'] for b in ea.buttons(row, 'all')]
    assert labels == ['✅ 처리 완료', '반려', '🔁 보완 요청', '✏️ 수정하기', '✖️ 취소하기']
    t = ea.card_text(row, ea.steps(row['id']), 'G4237-MJ · 마포구 양화로 45')
    assert '*인수자명* : 윤명림' in t and '*총 금액* : 11,440,000원' in t and '⏳ 경영지원 처리' in t
    assert ea.can_act('reject', row, SB) and ea.can_act('transfer', row, SB) and not ea.can_act('transfer', row, MGR)
    done = ea.transition(row['id'], 'transfer', SB, '황샛별')
    assert ea.status_label(done) == ('🟢', '처리 완료')
    assert '✅ 경영지원 (SB) 처리' in ea.step_line(done, ea.steps(row['id']))


def test_cardpay_fee_and_validation():
    vals = {'project': 'R4120-YM', 'card_co': '신한', 'card_no': '1234-5678-9012-3456', 'expiry': '08/29',
            'sales': '1,000,000', 'fee': '30,000', 'total': '1,030,000', 'installment': '3개월'}
    inst = next(f for f in forms.get(forms.FORM_CARDPAY).fields if f.key == 'installment')
    assert inst.kind == 'select' and inst.options[0] == '일시불' and inst.options[-1] == '12개월'
    assert forms.validate(forms.FORM_CARDPAY, vals) == {}
    assert forms.amount_of(forms.FORM_CARDPAY, vals) == 1030000
    assert forms.doc_title(forms.FORM_CARDPAY, vals, 'x') == 'R카드결제 요청'
    assert any('결제 요청 금액: 1,030,000원' in l for l in forms.card_lines(forms.FORM_CARDPAY, vals))
    bad = forms.validate(forms.FORM_CARDPAY, {**vals, 'card_no': '1234', 'expiry': '2029-08'})
    assert set(bad) == {'card_no', 'expiry'}
    # 수수료는 3% 고정 아님 — 0(회사·고객 부담)·1.5% 도 되고, 합계는 검수(11-05)
    assert forms.validate(forms.FORM_CARDPAY, {**vals, 'fee': '0', 'total': '1,000,000'}) == {}
    assert forms.validate(forms.FORM_CARDPAY, {**vals, 'fee': '15000', 'total': '1015000'}) == {}
    assert set(forms.validate(forms.FORM_CARDPAY, {**vals, 'total': '1,000,000'})) == {'total'}
    assert set(forms.validate(forms.FORM_CARDPAY, {**vals, 'fee': ''})) == {'fee'}


def test_contract_delivery_required():
    """납기 및 제품인도 기간은 필수(11-16 SB 요청)."""
    vals = {k: v for k, v in CONTRACT.items() if k != 'delivery'}
    assert 'delivery' in forms.validate(forms.FORM_CONTRACT, vals)
    blk = next(b for b in forms.form_view(forms.FORM_CONTRACT, {})['blocks'] if b.get('block_id') == 'delivery')
    assert blk['optional'] is False


def test_contract_parts_must_add_up():
    """계약금+중도금+잔금 합 = 총 금액 검수 — 나눠 받는 금액을 안 넣었으면 검사 안 함(11-05)."""
    base = {'project': 'G4049-JW', 'total': '10,000,000', 'receiver': 'a', 'receiver_phone': '010', 'delivery': '2026-11-20',
            'send': '이메일', 'contact': 'a@b'}
    assert forms.validate(forms.FORM_CONTRACT, base) == {}
    ok = {**base, 'deposit': '3,000,000', 'balance': '7,000,000'}
    assert forms.validate(forms.FORM_CONTRACT, ok) == {}
    bad = forms.validate(forms.FORM_CONTRACT, {**ok, 'balance': '6,000,000'})
    assert set(bad) == {'total'} and '9,000,000원' in bad['total']


def test_expense_reason_last_and_fine_category():
    keys = [f.key for f in forms.get(forms.FORM_EXPENSE).fields]
    assert keys[-1] == 'reason'
    from dashboard.services.purchase_invoice_assign import COST_CATEGORIES
    assert ('기타비:과태료', '기타비 · 과태료') in COST_CATEGORIES


def test_corpdocs_and_insurance_rules():
    v = {'grn': 'G (글로벌)', 'docs': ['인감증명서', '기타'], 'reason': '입찰', 'due': '2026-11-10',
         'receive': '등기', 'dest': '김포시 …'}
    assert set(forms.validate(forms.FORM_CORPDOCS, v)) == {'other'}
    assert forms.grn_of(forms.FORM_CORPDOCS, v) == 'G'
    year = next(f for f in forms.get(forms.FORM_CORPDOCS).fields if f.key == 'year')
    assert forms._field_options(forms.get(forms.FORM_CORPDOCS), year)[0] == f'{__import__("datetime").date.today().year}년'
    ins = {'kind': '하자보증', 'project': 'G4178-MW', 'total': '9130000', 'rate': '3', 'start': '2026-10-28',
           'years': '3', 'send': '이메일', 'email': ''}
    assert set(forms.validate(forms.FORM_INSURANCE, ins)) == {'email'}


def test_cardexp_prefill_title_and_memory(tmp_db):
    from datetime import date
    pre = forms.prefill(forms.get(forms.FORM_CARDEXP), None, {'card': '4518-1111-2222-3333'}, today=date(2026, 11, 2))
    assert pre == {'card_no': '4518-1111-2222-3333', 'start': '2026-10-01', 'end': '2026-10-31'}
    assert forms.doc_title(forms.FORM_CARDEXP, pre, '박민우') == '2026년 10월 법인카드지출결의서_박민우 매니저'
    ea.remember_personal('card', MGR, '강성환', '', '4518-1111-2222-3333')
    ea.remember_personal('staff', MGR, '강성환', '국민', '123-45-6789')
    assert ea.personal_memory(MGR) == {'card': '4518-1111-2222-3333', 'bank': '국민', 'account': '123-45-6789'}
    assert ea.known_partners() == []                                  # 본인 기억은 거래처 목록에 안 나옴


def test_expense_spend_flow_hides_account_on_card(se):
    vals = {'use_date': '2026-10-31', 'project': 'G4049-JW', 'cost': '기타비 · 운반비', 'amount': '35000',
            'reason': '현장 주차비', 'bank': '국민', 'account': '123-45-6789'}
    # 사업자 구분 칸 없음 — 경영지원이 판단(11-05, 플렉스도 없었음)
    assert 'grn' not in {f.key for f in forms.get(forms.FORM_EXPENSE).fields}
    assert forms.validate(forms.FORM_EXPENSE, vals) == {}
    row = se.process_form_submit(MGR, forms.FORM_EXPENSE, vals)
    assert row['status'] == ea.PENDING and row['cost_category'] == '기타비:운반비' and row['amount'] == 35000
    card = se._fake.of('chat_postMessage')[0]
    txt = json.dumps(card['blocks'], ensure_ascii=False)
    assert '123-45-6789' not in txt and '본인 계좌 (경영지원 DM에서 확인)' in txt
    assert ea.personal_memory(MGR)['account'] == '123-45-6789'
    assert se.apply_action('approve', row['id'], KIKO) is None
    ex_dm = [kw for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + SB][-1]
    assert '123-45-6789' in json.dumps(ex_dm['blocks'], ensure_ascii=False)   # 경영지원 DM 에만 계좌
    assert se.apply_action('transfer', row['id'], SB) is None
    assert any('개인경비 35,000원' in kw.get('text', '') for kw in se._fake.of('chat_postMessage'))


def test_task_form_submit_goes_straight_to_executor(se):
    row = se.process_form_submit(MGR, forms.FORM_CONTRACT, dict(CONTRACT))
    assert row['status'] == ea.APPROVED
    assert {(r['user'], r['role']) for r in ea.dm_refs(row)} == {(SB, 'executor')}
    dm = [kw for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + SB][0]
    assert '처리하고 카드에서 [처리 완료]' in json.dumps(dm['blocks'], ensure_ascii=False)
    assert se.apply_action('transfer', row['id'], JW) is None
    msgs = se._fake.of('chat_postMessage')
    assert any('경영지원 (JW) 처리 완료' in kw.get('text', '') and not kw.get('reply_broadcast') for kw in msgs)
    assert any('처리가 끝났어요' in kw.get('text', '') and kw['channel'] == 'D-' + MGR for kw in msgs)


def test_form_submit_errors_use_real_block_ids(se):
    acks = []
    view = _form_state(forms.FORM_CONTRACT, {**CONTRACT, 'total': ''}, pv=2)
    se.handle_form_submit(lambda **kw: acks.append(kw), {'user': {'id': MGR}}, view)
    assert acks[0]['response_action'] == 'errors' and 'total_2' in acks[0]['errors']


def test_cardexp_reminder_first_business_day_once(se, monkeypatch):
    from datetime import date

    class _R:
        def __init__(self):
            self.d = {}

        def set(self, k, v, nx=False, ex=None):
            if nx and k in self.d:
                return None
            self.d[k] = v
            return True
    rc = type('RC', (), {'redis': _R()})()
    from dashboard.utils import redis_client
    monkeypatch.setattr(redis_client, 'get_redis_client', lambda: rc)
    assert se.post_cardexp_reminder(date(2026, 12, 2)) is None        # 12/1(화)이 첫 영업일
    assert se.post_cardexp_reminder(date(2026, 12, 1))                # 보냄
    assert se.post_cardexp_reminder(date(2026, 12, 1)) is None        # 같은 달 두 번 안 보냄
    post = se._fake.of('chat_postMessage')[-1]
    assert '11월 법인카드 지출결의서' in post['blocks'][0]['text']['text']
    assert next(b for b in post['blocks'] if b['type'] == 'actions')['elements'][0]['value'] == forms.FORM_CARDEXP
    assert post['blocks'][-1]['elements'][0]['text'] == '⠀'          # 다른 카드와 같은 아래 여백(11-06)


def test_form_views_are_valid_shape():
    for k in forms.FORMS:
        v = forms.form_view(k, {'pv': 1})
        ids = [b.get('block_id') for b in v['blocks'] if b.get('block_id')]
        assert len(ids) == len(set(ids)) and len(v['blocks']) <= 100 and len(v['title']['text']) <= 24
        for b in v['blocks']:
            el = b.get('element') or {}
            if el.get('type') in ('static_select', 'multi_static_select'):
                assert 0 < len(el['options']) <= 100
            if 'placeholder' in el:
                assert el['placeholder']['text']


def test_contract_guarantees_show_fields_validate_and_card(tmp_db):
    """계약서 「보증보험」 고르면 그 보증의 보증금율·기간 칸이 생기고 필수가 된다(11-01)."""
    ids0 = [b.get('block_id') for b in forms.form_view(forms.FORM_CONTRACT, {})['blocks']]
    assert 'guarantees' in ids0 and not any(i and i.startswith('g_defect') for i in ids0)
    v = forms.form_view(forms.FORM_CONTRACT, {}, {'guarantees': ['하자보증']})
    ids = [b.get('block_id') for b in v['blocks']]
    assert 'g_defect_rate' in ids and 'g_defect_years' in ids and 'g_contract_rate' not in ids
    assert next(b for b in v['blocks'] if b.get('block_id') == 'guarantees')['dispatch_action'] is True
    vals = {**CONTRACT, 'guarantees': ['하자보증', '계약보증'], 'g_defect_rate': '3', 'g_defect_years': '2'}
    assert set(forms.validate(forms.FORM_CONTRACT, vals)) == {'g_contract_rate', 'g_contract_years'}
    vals.update(g_contract_rate='10', g_contract_years='1')
    assert forms.validate(forms.FORM_CONTRACT, vals) == {}
    assert forms.guarantee_summary(vals) == '하자보증 3% · 2년, 계약보증 10% · 1년'
    lines = forms.card_lines(forms.FORM_CONTRACT, vals)
    assert '보증 조건: 하자보증 3% · 2년, 계약보증 10% · 1년' in lines and not any('보증금율' in l for l in lines)


def test_insurance_contract_note(se, monkeypatch):
    monkeypatch.setattr(se, '_flex_contract_codes', lambda: {'R4100-YM'})
    assert '계약서 작성 요청이 아직 없어요' in se.contract_note('G4237-MJ')
    assert 'Flex로 올린 계약서' in se.contract_note('R4100-YM')
    vals = {**CONTRACT, 'guarantees': ['하자보증'], 'g_defect_rate': '3', 'g_defect_years': '2'}
    row = se.process_form_submit(MGR, forms.FORM_CONTRACT, vals)
    note = se.contract_note('G4237-MJ')
    assert ea.title(row) in note and '하자보증 3% · 2년' in note
    v = forms.form_view(forms.FORM_INSURANCE, {'project': 'G4237-MJ', 'extra_note': note})
    assert note in json.dumps(v['blocks'], ensure_ascii=False)


def test_contract_note_shorter_when_project_fixed():
    menu = forms.form_view(forms.FORM_CONTRACT, {})['blocks'][0]['elements'][0]['text']
    assert '프로젝트를 고르면' in menu
    card = forms.form_view(forms.FORM_CONTRACT, {'project': 'G4239-YM', 'extra_note': '✅ 사업자등록증 있음'})
    first = card['blocks'][0]
    assert first['type'] == 'context' and first['elements'][0]['text'] == '✅ 사업자등록증 있음'   # 고정 문구 없음


def test_license_note_follows_invoice_rules(se, monkeypatch):
    """계약서 창 등록증 안내 = 세금계산서 요청과 같은 판정(공사 폴더 > 같은 사업자 > 거래처 탭)."""
    import dashboard.services.business_license_handler as blh
    import dashboard.services.partner_status_sync as pss
    monkeypatch.setattr(se, '_project_rec', lambda code: {'사업자명': '주식회사 엠제이디앤엠'} if code != 'P-' else {'사업자명': '-'})
    states = {'own': {'exists': True, 'source': 'own', 'view_url': 'https://d/f'},
              'partner': {'exists': True, 'source': 'partner', 'view_url': None},
              'none': {'exists': False, 'source': None, 'view_url': None}}
    monkeypatch.setattr(pss, 'get_partner_info', lambda biz: {'bno': '123-45-67890'})
    for k, want in (('own', '✅ 사업자등록증 있음'), ('partner', '거래처 탭에 등록된 거래처'), ('none', '⚠️')):
        monkeypatch.setattr(blh, 'get_license_state', lambda code, k=k: states[k])
        assert want in se.license_note('G4239-YM')
    assert '123-45-67890' in (monkeypatch.setattr(blh, 'get_license_state', lambda c: states['partner'])
                              or se.license_note('G4239-YM'))
    assert '사업자명이 없어요' in se.license_note('P-')


def test_edit_view_loads_folder_docs_and_license_note(se, monkeypatch):
    """보완 요청 → [✏️ 수정하기] 창에도 공사 폴더 서류·등록증 안내(11-17 KiKO). 미리 고르지는 않음(두 번 붙음 방지)."""
    calls = []
    monkeypatch.setattr(se, 'folder_docs', lambda code, precheck=False: calls.append(precheck) or
                        [{'id': 'P2', 'name': '최종 견적.pdf', 'note': '', 'checked': precheck}])
    monkeypatch.setattr(se, '_form_notes', lambda form, code: '✅ 사업자등록증 있음')
    row = {'id': 7, 'form': forms.FORM_CONTRACT, 'project_code': 'G4049-JW',
           'extra': json.dumps({'f': dict(CONTRACT, project='G4049-JW')}, ensure_ascii=False)}
    view = se.edit_view(row)
    txt = json.dumps(view, ensure_ascii=False)
    assert '최종 견적.pdf' in txt and '✅ 사업자등록증 있음' in txt and calls == [False]
    blk = next(b for b in view['blocks'] if b.get('block_id') == forms.FOLDER_DOCS_BLOCK)
    assert 'initial_options' not in blk['element']
    assert json.loads(view['private_metadata'])['edit'] == 7
    ea.kv_set('docs_posted:7', json.dumps(['P2']))
    assert '이미 붙어 있음' in json.dumps(se.edit_view(row), ensure_ascii=False)


def test_contract_needs_project_folder(se, monkeypatch):
    """11-18 G4279-JW — 공사 폴더가 휴지통이라 서류 칸이 조용히 비었다. 계약서는 막고, 다른 양식은 안내만."""
    import dashboard.services.business_license_handler as blh
    st = {'v': ('trashed', 'F1')}
    monkeypatch.setattr(blh, 'project_folder_status', lambda code: st['v'])
    monkeypatch.setattr(se, 'license_missing', lambda code, customer='': '')
    monkeypatch.setattr(se, 'license_note', lambda code: '')
    monkeypatch.setattr(se, 'contract_note', lambda code: '')
    vals = dict(CONTRACT, project='G4049-JW')
    view = {'state': {'values': {}}, 'private_metadata': '{}'}
    monkeypatch.setattr(forms, 'read_form', lambda v: (forms.FORM_CONTRACT, dict(vals)))
    monkeypatch.setattr(se, 'is_configured', lambda: True)
    monkeypatch.setattr(ea, 'field_block_id', lambda values, k: k)
    assert '휴지통' in se.validate_form_submit(view)[2]['project']
    note = se._form_notes(forms.FORM_CONTRACT, 'G4049-JW')
    assert '휴지통' in note and '폴더가 정리돼야 계약서 요청을 올릴 수 있어요' in note
    assert '휴지통' in se._form_notes(forms.FORM_INSURANCE, 'G4049-JW')       # 보증보험은 안내만
    st['v'] = ('none', None)
    assert '지정돼 있지 않아요' in se.validate_form_submit(view)[2]['project']
    st['v'] = ('unknown', 'F1')                                           # 드라이브 조회 실패 — 막지 않음
    assert se.validate_form_submit(view)[2] == {}
    st['v'] = ('ok', 'F1')
    assert se.validate_form_submit(view)[2] == {} and se._form_notes(forms.FORM_CONTRACT, 'G4049-JW') == ''
    assert se.folder_problem('프로젝트0') == ''


def test_invariant_project_folders(monkeypatch):
    from datetime import date
    from dashboard.services import invariant_checks as ic
    recs = [{'프로젝트 코드': 'G4279-JW', '공사 시작': '2026-11-20', '미수금': '0'},
            {'프로젝트 코드': 'G0323-YG', '공사 시작': '2023-01-01', '미수금': '500000'},     # 오래된 미수금 — 제외
            {'프로젝트 코드': 'R4200-TH', '공사 시작': '2026-03-01', '미수금': '100000'},     # 1년 안 미수금
            {'프로젝트 코드': 'G4100-JW', '공사 시작': '2026-11-01', '수금 관련 특이사항': '공사 취소'},
            {'프로젝트 코드': '프로젝트0', '공사 시작': '2026-11-01'}]
    assert ic.folder_targets(recs, today=date(2026, 11, 18)) == ['G4279-JW', 'R4200-TH']
    vios = ic.check_project_folders({'folder_problems': [('G4279-JW', 'trashed'), ('R4200-TH', 'none')]})
    assert [(v['title'], v['check']) for v in vios] == [('G4279-JW', 'project_folder'), ('R4200-TH', 'project_folder')]
    assert '휴지통' in vios[0]['detail']


def test_contract_blocked_without_license(se, monkeypatch):
    """계약서 요청 — 사업자명 있는데 등록증 없으면 제출을 막고 공사 카드 스레드로 돌려보낸다(11-17 KiKO).
    거래처 탭만 있음·조회 실패는 통과. 사업자명 없음은 막고 고객 구분(개인·발급 전)을 고른 것만 통과,
    사업자명은 있는데 등록증이 없으면 '발급 전'만 통과(12-01 SB·부장님)."""
    import dashboard.services.business_license_handler as blh
    import dashboard.services.project_slack_notifier as psn
    recs = {'G4049-JW': {'사업자명': '주식회사 엠제이디앤엠'}, 'P-': {'사업자명': '-'}}
    monkeypatch.setattr(se, '_project_rec', lambda code: recs.get(code))
    monkeypatch.setattr(se, 'folder_problem', lambda code: '')          # 공사 폴더는 정상(폴더 검사는 따로)
    monkeypatch.setattr(psn, '_project_card_permalink', lambda code: 'https://s/card')
    state = {'v': {'exists': False, 'source': None, 'view_url': None}}
    monkeypatch.setattr(blh, 'get_license_state', lambda code, **k: state['v'])
    vals = dict(CONTRACT, project='G4049-JW')
    view = {'state': {'values': {}}, 'private_metadata': '{}'}
    monkeypatch.setattr(forms, 'read_form', lambda v: (forms.FORM_CONTRACT, dict(vals)))
    monkeypatch.setattr(se, 'is_configured', lambda: True)
    monkeypatch.setattr(ea, 'field_block_id', lambda values, k: k)
    _, _, errs = se.validate_form_submit(view)
    assert '사업자등록증이 없어요' in errs['project'] and '공사 카드 스레드' in errs['project']
    assert forms.PRE_LICENSE in errs['project'] and forms.PRE_LICENSE in se.license_note('G4049-JW')
    vals['personal'] = forms.PERSONAL_CUSTOMER                         # 사업자명 있는데 개인 고객 → 그래도 막음
    assert '사업자등록증이 없어요' in se.validate_form_submit(view)[2]['project']
    vals['personal'] = forms.PRE_LICENSE                               # 발급 전 → 통과
    assert se.validate_form_submit(view)[2] == {}
    vals.pop('personal')
    assert '<https://s/card|G4049-JW 공사 카드 스레드>' in se.license_note('G4049-JW')
    state['v'] = {'exists': True, 'source': 'partner', 'view_url': None}
    assert se.validate_form_submit(view)[2] == {}
    state['v'] = {'exists': False, 'source': None, 'view_url': None}
    vals['project'] = 'P-'
    err = se.validate_form_submit(view)[2]['project']                 # 사업자명 없음 → 막음
    assert '사업자명이 없어요' in err and '고객 구분' in err
    assert '⚠️' in se.license_note('P-') and '고객 구분' in se.license_note('P-')
    for pick in (forms.PERSONAL_CUSTOMER, forms.PRE_LICENSE):
        vals['personal'] = pick
        assert se.validate_form_submit(view)[2] == {}                 # 개인 고객·발급 전을 고르면 통과
    vals['personal'] = [forms.PERSONAL_CUSTOMER, forms.PRE_LICENSE]
    assert se.validate_form_submit(view)[2]['personal'] == '하나만 골라 주세요.'
    vals.pop('personal')
    vals['project'] = 'G9999-XX'
    assert se.validate_form_submit(view)[2] == {}                     # 공사를 못 찾으면 막지 않음
    vals['project'] = 'G4049-JW'
    monkeypatch.setattr(blh, 'get_license_state', lambda code, **k: (_ for _ in ()).throw(RuntimeError('drive')))
    assert se.validate_form_submit(view)[2] == {}                     # 조회 실패면 막지 않음


def test_reset_select_changes_only_that_block_id(se):
    """고른 뒤 칸을 처음 상태로 — 그 actions 블록 block_id 만 바뀌고 나머지는 그대로(11-01)."""
    blocks = [{'type': 'section', 'block_id': 's1', 'text': {'type': 'mrkdwn', 'text': '카드'}},
              {'type': 'actions', 'block_id': 'a1', 'elements': [{'type': 'static_select', 'action_id': 'x'}]}]
    body = {'message': {'ts': '9.9', 'text': '[공사 확정] G4239-YM', 'blocks': json.loads(json.dumps(blocks))},
            'channel': {'id': 'CPROJ'}, 'actions': [{'block_id': 'a1'}]}
    c = _Fake()
    se.reset_select(c, body)
    (kw,) = c.of('chat_update')
    assert kw['channel'] == 'CPROJ' and kw['ts'] == '9.9' and kw['text'] == '[공사 확정] G4239-YM'
    assert kw['blocks'][0] == blocks[0] and kw['blocks'][1]['block_id'] != 'a1'
    assert kw['blocks'][1]['elements'] == blocks[1]['elements']


def test_project_card_select_options():
    from dashboard.services.project_slack_notifier import _eapproval_buttons
    import dashboard.blueprints.slack_eapproval as se_mod
    orig = se_mod.is_configured
    se_mod.is_configured = lambda: True
    try:
        (el,) = _eapproval_buttons('G4049-JW')
    finally:
        se_mod.is_configured = orig
    assert el['type'] == 'static_select' and el['action_id'] == ea.A_PROJECT_FORM_PICK
    assert [o['value'] for o in el['options']] == ['contract|G4049-JW', 'insurance|G4049-JW', 'cardpay|G4049-JW',
                                                   'waste|G4049-JW']


def test_hub_groups_all_forms_max6():
    # 한 묶음에 6개를 넘으면 슬랙이 [더 보기]로 접는다(11-09) — 양식은 빠짐없이 한 번씩
    from dashboard.services import e_approval_forms as forms
    acts = [b for b in ea.hub_blocks() if b['type'] == 'actions']
    assert all(len(a['elements']) <= 6 for a in acts)
    vals = [e.get('value') for a in acts for e in a['elements'] if e.get('value')]
    assert sorted(vals) == sorted(k for k, f in forms.FORMS.items() if f.menu)


def test_waste_form():
    from dashboard.services import e_approval_forms as forms
    W = forms.FORM_WASTE
    assert W in forms.TASK_FORMS and forms.prefill(forms.FORMS[W], None)['date']   # 처리 일자 = 오늘
    ok = {'project': 'G4246-TH', 'date': '2026-11-09', 'weight': '265', 'unit': '1200', 'amount': '318000',
          'receive': '통장 입금'}
    assert forms.validate(W, ok) == {}
    assert '318,000원' in forms.validate(W, dict(ok, amount='300000'))['amount']   # 무게×단가와 다름
    assert forms.validate(W, dict(ok, unit='', amount='150000')) == {}             # 한 번에 받은 건 단가 없이
    assert forms.summary(W, ok) == '고철 265kg × 1,200원' and forms.amount_of(W, ok) == 318000
    row = {'id': 7, 'form': W, 'status': ea.APPROVED, 'amount': 318000, 'grn': 'G', 'project_code': 'G4246-TH',
           'requester_name': '강태호', 'created_at': '2026-11-09 10:00:00', 'extra': json.dumps({'f': ok})}
    t = ea.card_text(row, [], 'G4246-TH · 현장')
    assert '💰 *318,000원* · 고철 265kg × 1,200원' in t and '📍 *G4246-TH*' in t and '*받은 방법* : 통장 입금' in t


def test_partner_options_grouped_and_sorted(tmp_db, monkeypatch):
    """빈 클릭=최근 15곳 + 나머지 가나다순, 입력=그 글자로 시작하는 곳 먼저(11-01)."""
    recent = [f'최근{i:02d}' for i in range(15)]
    monkeypatch.setattr(ea, 'known_partners', lambda: recent + ['하나상사', '(주)가람', '나비엔'])
    groups = ea.partner_options('')['option_groups']
    assert [g['label']['text'] for g in groups] == ['최근 거래한 곳', '가나다순']
    assert [o['value'] for o in groups[0]['options']] == recent
    assert [o['value'] for o in groups[1]['options']] == ['(주)가람', '나비엔', '하나상사']
    monkeypatch.setattr(ea, 'known_partners', lambda: ['서울나비', '나비엔하우징', '가나비'])
    assert [o['value'] for o in ea.partner_options('나비')['options']] == ['나비엔하우징', '가나비', '서울나비', 'new:나비']


def test_grn_required_hidden_only_when_invoice_has_it(tmp_db):
    """사업자 구분은 필수 — 계산서 글에 G/R 이 있을 때만 칸을 숨긴다(11-01)."""
    bids = lambda v: {b.get('block_id'): b for b in v['blocks']}   # noqa: E731
    g = bids(ea.new_request_view({}))['grn']
    assert not g.get('optional') and 'initial_option' not in g['element']
    inv = {'ch': 'C1', 'ts': '1.0', 'parsed': {'grn': 'G', 'amount': 1000, 'partner': '강원포장'}}
    assert 'grn' not in bids(ea.new_request_view({'inv': inv}))
    inv['parsed']['grn'] = ''
    assert 'grn' in bids(ea.new_request_view({'inv': inv}))


def test_evidence_default_only_with_invoice_post(tmp_db):
    """증빙 기본값은 계산서 글을 골랐을 때만 — 선입금에도 '전자계산서'가 남아
    증빙은 계산서인데 스레드엔 계산서가 없는 카드가 됐다(2026-11-17 #45)."""
    bids = lambda v: {b.get('block_id'): b for b in v['blocks']}   # noqa: E731
    e = bids(ea.new_request_view({}))['evidence']
    assert 'initial_option' not in e['element'] and not e.get('optional')
    assert e['element']['placeholder']['text'] == '증빙 종류 고르기'
    inv = {'ch': 'C1', 'ts': '1.0', 'parsed': {'grn': 'G', 'amount': 1000, 'partner': '강원포장'}}
    e = bids(ea.new_request_view({'inv': inv}))['evidence']
    assert e['element']['initial_option']['value'] == '전자계산서'
    # 법인 간 이체는 증빙이 없다 — 비워도 넘어가고 제출 때 채워진다
    for meta in ({'move_manual': True}, {'move_opts': []}):
        e = bids(ea.new_request_view(meta))['evidence']
        assert e.get('optional') and 'initial_option' not in e['element']
    f = {'cost_category': ea.COST_MOVE, 'project_code': 'R4292-SJ', 'evidence': None}
    ea.apply_move_fields(f, {})
    assert f['evidence'] == ea.EVIDENCE_MOVE


# ── 수정 요청 → 수정하기 · 첨부 (11-05) ─────────────────────────────
def _state_from_view(view: dict, override: dict = None) -> dict:
    """창의 처음 값(initial_*)을 제출 state 로 — 사용자가 손대지 않고 일부만 고친 것처럼."""
    st = {}
    for b in view['blocks']:
        if b.get('type') != 'input':
            continue
        el = b['element']
        aid = el.get('action_id')
        if 'initial_value' in el:
            v = {'value': el['initial_value']}
        elif 'initial_option' in el:
            v = {'selected_option': el['initial_option']}
        elif 'initial_options' in el:
            v = {'selected_options': el['initial_options']}
        elif 'initial_date' in el:
            v = {'selected_date': el['initial_date']}
        else:
            v = {}
        st[b['block_id']] = {aid: v}
    for bid, v in (override or {}).items():
        aid = next(iter(st[bid])) if bid in st else bid
        st[bid] = {aid: v}
    return {'state': {'values': st}, 'private_metadata': view['private_metadata']}


def test_revise_then_edit_fund_same_card(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    card_ts = row['card_ts']
    assert se.apply_action('revise', row['id'], MGR, '계좌 확인') == '보완 요청은 승인자·경영지원만 할 수 있어요.'
    assert se.apply_action('revise', row['id'], SB, '계좌번호가 계산서와 달라요') is None
    row = ea.get(row['id'])
    assert row['status'] == ea.REVISE and ea.status_label(row) == ('🟠', '보완 요청')
    dm = [m for m in se._fake.of('chat_postMessage') if m['channel'] == 'D-' + MGR][-1]
    assert ea.A_EDIT in json.dumps(dm['blocks']) and '계좌번호가 계산서와 달라요' in json.dumps(dm['blocks'], ensure_ascii=False)
    assert ea.can_act('edit', row, SB) and ea.can_act('edit', row, MGR) and not ea.can_act('edit', row, 'UOTHER')   # 11-26 어드민
    text = ea.card_text(row, ea.steps(row['id']), 'G4049-JW')
    assert '🔁 경영지원 (SB) 보완 요청' in text
    # 수정 창 — 올린 값이 채워져 있다
    v = se.edit_view(row)
    assert v['title']['text'] == '자금집행 요청 수정' and v['submit']['text'] == '다시 올리기'
    sub = _state_from_view(v, {'amount': {'value': '550000'}, 'account': {'value': '110-511-000000'}})
    f, errs = se.validate_new_submit(sub)
    assert errs == {} and f['_edit'] == row['id'] and f['content'] == 'FCU 부품' and f['project_code'] == 'G4049-JW'
    new = se.process_new_submit(MGR, f)
    assert new['id'] == row['id'] and new['card_ts'] == card_ts and new['status'] == ea.PENDING
    assert new['amount'] == 550000 and new['account'] == '110-511-000000'
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == card_ts]
    assert any(t.startswith('✏️') and '수정해서 다시 올림\n' in t and '• *금액* 533,500 → 550,000' in t for t in logs)
    # 다시 올린 뒤엔 승인 기록이 새로 — 승인 대기로 보이고, 승인하면 이체 대기
    assert '⏳ 경영지원 (KiKO) 승인' in ea.step_line(new, ea.steps(new['id']))
    assert se.apply_action('approve', new['id'], KIKO) is None and ea.get(new['id'])['status'] == ea.APPROVED


def _approved_then_revised(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('approve', row['id'], KIKO) is None
    if ea.get(row['id'])['status'] == ea.FINAL:
        assert se.apply_action('final', row['id'], YG) is None
    assert ea.get(row['id'])['status'] == ea.APPROVED
    assert se.apply_action('revise', row['id'], KIKO, '분류 확인') is None
    return ea.get(row['id'])


def _edit(se, row, override):
    f, errs = se.validate_new_submit(_state_from_view(se.edit_view(row), override))
    assert errs == {}
    return se.process_new_submit(MGR, f)


def test_revise_keeps_approval_when_only_books_or_cheaper(se):
    """11-20 KiKO — 최종 승인 뒤 보완 요청: 분류·내용만 고치거나 금액이 줄면 대표님 재결재 없이 이체 대기로."""
    row = _approved_then_revised(se)
    rev = ea.revision(row['id'])
    new = _edit(se, row, {'amount': {'value': '500000'}, 'content': {'value': 'FCU 부품 (수량 줄임)'}})
    assert new['status'] == ea.APPROVED and new['amount'] == 500000
    assert ea.revision(row['id']) == rev + 1                       # 옛 버튼은 막힌다
    assert ea.step_line(new, ea.steps(new['id'])).startswith('결재: ✅')   # 받은 승인이 카드에 그대로
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == new['card_ts']]
    assert any('받은 승인 그대로예요' in t for t in logs)
    assert ea.last_revise(ea.steps(new['id'])) is None


@pytest.mark.parametrize('override', [
    {'amount': {'value': '600000'}},                                  # 금액이 늘면
    {'account': {'value': '110-511-000000'}},                         # 받는 계좌가 바뀌면
])
def test_revise_restarts_approval_when_more_money_or_new_payee(se, override):
    row = _approved_then_revised(se)
    new = _edit(se, row, override)
    assert new['status'] == ea.PENDING


def test_keeps_approvals_rule():
    old = {'form': ea.FORM_FUND}
    assert ea.keeps_approvals(old, {'project_code': ('프로젝트0', '공통비'), 'cost_category': ('기타비:기타', '공통비:운영')})
    assert ea.keeps_approvals(old, {'amount': (4466000, 2305050)})
    assert not ea.keeps_approvals(old, {'amount': (100, 101)})
    assert not ea.keeps_approvals(old, {'amount': (4466000, 2305050), 'partner': ('알만', '유엠테크')})
    assert not ea.keeps_approvals(old, {'grn': ('G', 'R')})
    assert ea.keeps_approvals({'form': 'supply'}, {'memo': ('a', 'b'), 'amount': (190000, 180600)})   # 11-27
    assert not ea.keeps_approvals({'form': 'supply'}, {'link': ('a', 'b')})                            # 다른 상품


def test_revise_task_form_and_resubmit_back_to_processing(se):
    from dashboard.services import e_approval_forms as forms
    vals = {'grn': 'G (글로벌)', 'project': '', 'docs': ['인감증명서'], 'year': '', 'other': '',
            'reason': '입찰 제출용', 'cert_memo': '', 'due': '2026-11-10', 'receive': '이메일', 'dest': 'a@b.c'}
    row = se.process_form_submit(MGR, forms.FORM_CORPDOCS, dict(vals))
    assert row['status'] == ea.APPROVED
    assert se.apply_action('revise', row['id'], KIKO, '제출처를 적어 주세요') is None
    v = se.edit_view(ea.get(row['id']))
    assert v['title']['text'].endswith('수정') and 'attach' in [b.get('block_id') for b in v['blocks']]
    sub = _state_from_view(v, {'reason': {'value': '조달청 입찰 제출용'}})
    key, vals2, errs = se.validate_form_submit(sub)
    assert errs == {} and vals2['_edit'] == row['id']
    new = se.process_form_submit(MGR, key, vals2)
    assert new['status'] == ea.APPROVED and ea.extra(new)['f']['reason'] == '조달청 입찰 제출용'
    assert ea.title(new) == ea.title(row)   # 현장·사업자가 그대로면 결재 이름도 그대로


def test_supply_edit_prefill(se):
    f = {'content': 'A4 용지', 'link': 'https://x.y/1', 'qty': 2, 'unit_price': 25000, 'amount': 0,
         'reason': '소진', 'memo': ''}
    errs = ea.complete_supply_request(f)
    assert errs == {}
    row = se.process_supply_submit(MGR, f)
    se.apply_action('revise', row['id'], SB, '수량 확인')
    v = se.edit_view(ea.get(row['id']))
    init = {b['block_id']: b['element'].get('initial_value') for b in v['blocks'] if b.get('type') == 'input'}
    assert init['item'] == 'A4 용지' and init['qty'] == '2' and init['link'] == 'https://x.y/1'
    f2 = ea.read_supply_request(_state_from_view(v, {'qty': {'value': '3'}}))
    assert f2['_edit'] == row['id'] and ea.complete_supply_request(f2) == {}
    new = se.process_supply_submit(MGR, f2)
    assert new['amount'] == 75000 and ea.extra(new)['qty'] == 3


def test_attach_block_everywhere_and_read():
    from dashboard.services import e_approval_forms as forms
    assert 'attach' in [b.get('block_id') for b in ea.new_request_view({})['blocks']]
    assert 'attach' in [b.get('block_id') for b in ea.supply_request_view({})['blocks']]
    for k in forms.FORMS:
        assert forms.form_view(k, {'form': k})['blocks'][-1]['element']['type'] == 'file_input'
    view = {'state': {'values': {'attach': {'attach': {'type': 'file_input', 'files': [
        {'id': 'F1', 'name': '계산서.pdf', 'url_private_download': 'https://files/1'}]}}}}}
    assert forms.read_attachments(view) == [{'id': 'F1', 'name': '계산서.pdf', 'url': 'https://files/1'}]


def test_post_files_to_card_thread(se, monkeypatch):
    row = se.process_new_submit(MGR, dict(FIELDS))
    monkeypatch.setattr(se, '_download', lambda url: b'PDF' if url.endswith('ok') else None)
    n = se.post_files(row, [{'name': 'a.pdf', 'url': 'https://f/ok'}, {'name': 'b.pdf', 'url': 'https://f/x'}], '강성환')
    up = se._fake.of('files_upload_v2')
    assert n == 1 and up[0]['thread_ts'] == row['card_ts'] and up[0]['file_uploads'][0]['filename'] == 'a.pdf'
    warn = [m['text'] for m in se._fake.of('chat_postMessage') if '옮기지 못했어요' in (m.get('text') or '')]
    assert warn and 'b.pdf' in warn[0]


class _FakeDrive:
    def __init__(self, files):
        self._files = files

    def files(self):
        return self

    def list(self, **kw):
        self.kw = kw
        return self

    def execute(self):
        return {'files': self._files}


def test_folder_docs_final_first_and_license(se, monkeypatch):
    from dashboard.services import business_license_handler as bl
    files = [  # 드라이브는 최근 고친 순으로 준다
        {'id': 'D1', 'name': '-최종- 에어컨 도면 26.11.04.pdf', 'modifiedTime': '2026-11-05T00:00:00Z'},
        {'id': 'X1', 'name': '(MJ) 송파 26.10.30.xlsx', 'modifiedTime': '2026-10-30T01:00:00Z'},
        {'id': 'P3', 'name': '(MJ) 송파 26.10.30.pdf', 'modifiedTime': '2026-10-30T00:00:00Z'},
        {'id': 'P2', 'name': '(MJ) 송파 26.10.29 -최종 견적-.pdf', 'modifiedTime': '2026-10-29T00:00:00Z'},
        {'id': 'P1', 'name': '-공사확정- 송파 26.10.27.pdf', 'modifiedTime': '2026-10-27T00:00:00Z'},
        {'id': 'L1', 'name': '사업자등록증.pdf', 'modifiedTime': '2026-10-01T00:00:00Z'},
    ]
    monkeypatch.setattr(bl, '_project_folder_id_for', lambda code, fresh=False: 'FOLDER')
    monkeypatch.setattr(bl, '_get_drive', lambda: _FakeDrive(files))
    monkeypatch.setattr(bl, 'get_license_state', lambda code, use_cache=True: {'view_url': 'https://d/lic', 'source': 'own'})
    docs = se.folder_docs('G4049-JW', precheck=True)
    # 등록증 · 확정/최종 견적 · 확정/최종 도면 · 나머지 (엑셀·등록증 파일 제외). G4257-MW 처럼 최종 도면이 더 최근이어도
    assert [d['id'] for d in docs] == ['lic', 'P2', 'P1', 'D1', 'P3']
    assert [d['checked'] for d in docs] == [True, True, False, False, False]   # 확정·최종 견적서 하나만 미리 고름
    assert [d['checked'] for d in se.folder_docs('G4049-JW')] == [False] * 5


def test_folder_docs_block_carry_and_post(se):
    from dashboard.services import e_approval_forms as forms
    docs = [{'id': 'lic', 'name': '사업자등록증', 'note': '이 공사 폴더', 'checked': True},
            {'id': 'P2', 'name': '최종 견적.pdf', 'note': '2026-10-29', 'checked': False}]
    v = forms.form_view(forms.FORM_CONTRACT, {'form': forms.FORM_CONTRACT}, {'_docs': docs})
    blk = next(b for b in v['blocks'] if b.get('block_id') == 'folder_docs')
    assert [o['value'] for o in blk['element']['initial_options']] == ['lic']
    # 보증 고르기로 다시 그려도 지금 고른 것(P2 로 바꿈) 그대로
    view = {'blocks': v['blocks'], 'state': {'values': {'folder_docs': {'folder_docs': {
        'selected_options': [blk['element']['options'][1]]}}}}}
    kept = forms.carry_folder_docs(view)
    assert [o['value'] for o in kept['element']['initial_options']] == ['P2']
    assert forms.read_folder_docs(view) == [{'id': 'P2', 'name': '최종 견적.pdf'}]
    from dashboard.services import business_license_handler as bl
    row = se.process_new_submit(MGR, dict(FIELDS))
    import pytest as _pt
    picked = [{'id': 'lic', 'name': '사업자등록증'}, {'id': 'P2', 'name': '최종 견적.pdf'}]
    with _pt.MonkeyPatch.context() as mp:
        mp.setattr(bl, '_project_folder_id_for', lambda code, fresh=False: 'FOLDER123')
        mp.setattr(bl, 'get_license_state', lambda code, **k: {'view_url': 'https://drive.google.com/file/d/LIC9/view'})
        got = []

        def fake_file(code, d):
            got.append(d['id'])
            return None if d['id'] == 'lic' else {'content': b'PDF', 'filename': d['name'], 'title': d['name']}
        mp.setattr(se, '_folder_doc_file', fake_file)
        se.post_folder_docs(row, picked)
    up = se._fake.of('files_upload_v2')[-1]
    # 실제 파일을 카드 스레드에(11-09) + 맨 위 글은 탐색기로 여는 폴더 링크, 못 받은 건 이름만
    assert up['thread_ts'] == row['card_ts'] and [f['filename'] for f in up['file_uploads']] == ['최종 견적.pdf']
    assert '<itgfolder://FOLDER123|탐색기에서 열기>' in up['initial_comment']
    assert '사업자등록증 — 못 붙였어요' in up['initial_comment'] and got == ['lic', 'P2']
    assert se.posted_doc_ids(row) == {'P2'}                            # 붙인 것만 기록(못 받은 등록증은 아님)
    # 보완 요청 뒤 다시 올려도 이미 붙인 파일은 또 안 붙인다(11-17 #48 등록증·견적서 두 번)
    n = len(se._fake.of('files_upload_v2'))
    with _pt.MonkeyPatch.context() as mp:
        mp.setattr(bl, '_project_folder_id_for', lambda code, fresh=False: 'FOLDER123')
        mp.setattr(se, '_folder_doc_file', lambda code, d: {'content': b'X', 'filename': d['name'], 'title': d['name']})
        se.post_folder_docs(row, [{'id': 'P2', 'name': '최종 견적.pdf'}])
        assert len(se._fake.of('files_upload_v2')) == n
        se.post_folder_docs(row, picked)                                # 등록증만 새로
    assert [f['filename'] for f in se._fake.of('files_upload_v2')[-1]['file_uploads']] == ['사업자등록증']
    # 하나도 못 받으면 예전처럼 폴더 링크 + 이름
    with _pt.MonkeyPatch.context() as mp:
        mp.setattr(bl, '_project_folder_id_for', lambda code, fresh=False: 'FOLDER123')
        mp.setattr(se, '_folder_doc_file', lambda code, d: None)
        se.post_folder_docs(row, [{'id': 'P3', 'name': '도면.pdf'}])
    msg = se._fake.of('chat_postMessage')[-1]
    assert '<itgfolder://FOLDER123|탐색기에서 열기>' in msg['text'] and '• 도면.pdf' in msg['text']


def test_same_file_from_folder_and_attach_posted_once(se, monkeypatch):
    """11-18 #58 — 같은 견적서·고유번호증을 「공사 폴더 서류」와 「첨부 파일」 두 칸에서 골라 두 번씩 붙었다."""
    from dashboard.services import business_license_handler as bl
    row = se.process_new_submit(MGR, dict(FIELDS))
    monkeypatch.setattr(bl, '_project_folder_id_for', lambda code, fresh=False: 'F1')
    monkeypatch.setattr(se, '_folder_doc_file', lambda code, d: {'content': b'P', 'filename': d['name'], 'title': d['name']})
    monkeypatch.setattr(se, '_download', lambda url: b'X')
    runs = []
    monkeypatch.setattr(se.threading, 'Thread', lambda target, daemon=True: type('T', (), {'start': lambda s: runs.append(target())})())
    n = len(se._fake.of('files_upload_v2'))
    se._post_docs_and_files_bg(row, [{'id': 'P2', 'name': '내역서 26.11.11.pdf'}],
                               [{'name': '내역서 26.11.11.pdf', 'url': 'u1'}, {'name': '고유번호증.pdf', 'url': 'u2'}], '박정우')
    ups = se._fake.of('files_upload_v2')[n:]
    assert [[f['filename'] for f in u['file_uploads']] for u in ups] == [['내역서 26.11.11.pdf'], ['고유번호증.pdf']]
    se._post_docs_and_files_bg(row, [{'id': 'P9', 'name': '내역서 26.11.11.pdf'}],      # 다시 올려도(다른 ID·같은 이름)
                               [{'name': '고유번호증.pdf', 'url': 'u3'}], '박정우')
    assert len(se._fake.of('files_upload_v2')) == n + 2


def test_same_name_new_content_is_attached(se, monkeypatch):
    """11-20 #63 — 업체를 바꿔 고친 「구매요청_배관.pptx」가 예전 첨부와 이름이 같다고 빠졌다. 내용이 같을 때만 건너뛴다."""
    row = se.process_new_submit(MGR, dict(FIELDS))
    monkeypatch.setattr(se.threading, 'Thread', lambda target, daemon=True: type('T', (), {'start': lambda s: target()})())
    data = {'u1': b'OLD', 'u2': b'NEW', 'u3': b'NEW'}
    monkeypatch.setattr(se, '_download', lambda url: data[url])
    n = len(se._fake.of('files_upload_v2'))
    se._post_docs_and_files_bg(row, [], [{'name': '구매요청_배관.pptx', 'url': 'u1'}], '강정권')
    se._post_docs_and_files_bg(row, [], [{'name': '구매요청_배관.pptx', 'url': 'u2'}], '강정권')   # 고친 판
    se._post_docs_and_files_bg(row, [], [{'name': '구매요청 배관 (1).pptx', 'url': 'u3'}], '강정권')   # 같은 내용
    assert len(se._fake.of('files_upload_v2')) == n + 2


def test_change_log_keeps_long_text_short():
    """11-20 #63 — 비고(여러 줄)를 고치면 앞뒤 전문이 스레드에 그대로 찍혀 어지러웠다."""
    from dashboard.blueprints import slack_eapproval as se_mod
    t = se_mod._changes_text('fund', {'amount': (4466000, 2305050),
                                      'memo': ('[창고]\n발포페어 10 roll', '[창고]\n발포페어 5 roll'),
                                      'partner': ('알만에이엠/온라인몰', '유엠테크')})
    assert '4,466,000 → 2,305,050' in t and '알만에이엠/온라인몰 → 유엠테크' in t
    assert '고침 (카드 참고)' in t and '\n' not in t


def test_invoice_preview_on_card_and_dm(se, monkeypatch):
    """11-20 KiKO — 자금집행 카드·DM 에 계산서 미리보기(공개 링크 없이 slack_file). PDF 는 안내 한 줄."""
    monkeypatch.setattr(se, '_PREVIEW_WAIT_SEC', 0)
    monkeypatch.setattr(se, '_download', lambda url: b'IMG')
    row = se.process_new_submit(MGR, dict(FIELDS))
    se._fake.files_upload_v2 = lambda **kw: (se._fake.calls.append(('files_upload_v2', kw)) or
                                             {'files': [{'id': 'FPDF', 'name': 'a.pdf'}, {'id': 'FIMG', 'name': '계산서.png'}]})
    se.post_files(row, [{'name': 'a.pdf', 'url': 'u1'}, {'name': '계산서.png', 'url': 'u2'}], '',
                  label='📄 계산서 (#영업_관리 계산서 글에서)')
    row = ea.get(row['id'])
    assert ea.extra(row)['inv_preview'] == {'id': 'FIMG', 'kind': 'image', 'name': '계산서.png', 'label': '계산서'}
    card = se.render(row, 'all')[1]
    img = [b for b in card if b.get('type') == 'image']
    assert img == [{'type': 'image', 'slack_file': {'id': 'FIMG'}, 'alt_text': '계산서 미리보기'}]
    assert 'image_url' not in json.dumps(card)                          # 공개 링크 안 씀
    assert not any(b.get('type') == 'image' for b in se.render(row, 'approver')[1])   # DM 엔 없음(원본 카드에서 봄)
    assert not any(b.get('type') == 'image' for b in se.render(row, 'all', preview=False)[1])
    # 창 첨부는 이미 미리보기가 있으면 안 바꿈
    se._fake.files_upload_v2 = lambda **kw: {'files': [{'id': 'FX', 'name': 'x.png'}]}
    se.post_files(row, [{'name': 'x.png', 'url': 'u3'}], '박정우')
    assert ea.extra(ea.get(row['id']))['inv_preview']['id'] == 'FIMG'
    assert ea.preview_blocks(dict(row, extra=json.dumps({'inv_preview': {'kind': 'pdf', 'name': 'a.pdf', 'id': 'F'}})))[0]['type'] == 'context'
    assert ea.preview_blocks(dict(row, status=ea.DONE)) == []           # 끝난 카드엔 없음


def test_preview_rejected_redraws_without_image(se, monkeypatch):
    row = se.process_new_submit(MGR, dict(FIELDS))
    ea.set_extra(row['id'], inv_preview={'id': 'FBAD', 'kind': 'image', 'name': 'a.png', 'label': '계산서'})
    row = ea.get(row['id'])
    sent = []

    def upd(**kw):
        if any(b.get('type') == 'image' for b in kw['blocks']):
            raise RuntimeError('invalid_blocks')
        sent.append(kw)
        return {'ok': True}
    monkeypatch.setattr(se, 'eap_client', lambda: type('C', (), {'chat_update': staticmethod(upd),
                                                                 'pins_remove': staticmethod(lambda **k: None),
                                                                 'chat_getPermalink': staticmethod(lambda **k: {})})())
    assert se.refresh(row) is False and sent                            # 미리보기 빼고 그렸고, 나중에 다시 그리게 False


def test_folder_doc_file_reads_drive(monkeypatch):
    from dashboard.blueprints import slack_eapproval as se2
    from dashboard.services import business_license_handler as bl

    class _Req:
        def __init__(self, v): self.v = v
        def execute(self): return self.v

    class _Files:
        def get(self, fileId, **k):
            return _Req({'name': f'{fileId}.pdf', 'size': '10' if fileId != 'BIG' else str(60 * 1024 * 1024)})

    class _Drive:
        def files(self): return _Files()
    monkeypatch.setattr(bl, '_get_drive', lambda: _Drive())
    monkeypatch.setattr(bl, '_download_drive_file', lambda drive, fid: b'X' + fid.encode())
    monkeypatch.setattr(bl, 'get_license_state', lambda code, **k: {'view_url': 'https://drive.google.com/file/d/LIC9/view'})
    assert se2._folder_doc_file('G1', {'id': 'lic', 'name': '사업자등록증'})['content'] == b'XLIC9'
    assert se2._folder_doc_file('G1', {'id': 'P2', 'name': 'x'})['filename'] == 'P2.pdf'
    assert se2._folder_doc_file('G1', {'id': 'BIG', 'name': 'big'}) is None   # 50MB 넘으면 이름만


def test_invoice_pick_shows_photo_note():
    inv = {'ch': 'C1', 'ts': '1.0', 'parsed': {'grn': 'G', 'amount': 1000, 'partner': '강원포장'}}
    txt = lambda v: json.dumps(v['blocks'], ensure_ascii=False)  # noqa: E731
    v = ea.new_request_view({'inv': inv, 'inv_files': ['image.png'], 'inv_link': 'https://s/p'})
    assert '계산서 파일(image.png)은 요청하면 결재 카드 스레드에 자동으로 붙어요' in txt(v) and 'https://s/p' in txt(v)
    assert '붙은 파일이 없어요' in txt(ea.new_request_view({'inv': inv}))
    assert '처음 올릴 때' in txt(ea.new_request_view({'inv': inv, 'edit': 3}))


def test_invoice_photo_copied_to_card(se, monkeypatch):
    # 계산서 글 현장 지정(Redis)까지는 안 가게 결재만 만들어 시작
    row = se.start(ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS, origin_channel='CINV', origin_ts='9.0')))
    se._inv.conversations_history = lambda **kw: {'messages': [
        {'ts': '9.0', 'files': [{'name': 'image.png', 'url_private_download': 'https://f/inv'}]}]}
    monkeypatch.setattr(se, '_download', lambda url: b'IMG')
    assert se.post_invoice_files(row) == 1
    up = se._fake.of('files_upload_v2')[-1]
    assert up['thread_ts'] == row['card_ts'] and up['initial_comment'].startswith('📄 계산서')


def test_review_fixes_1105(se):
    """11-05 점검 보완 — 계좌 가림·재승인 알림·계산서 고정·예전 계좌 표시·긴 카드·수정 중 후보."""
    from dashboard.services import e_approval_forms as forms
    # 개인경비 계좌는 바뀐 칸 기록에 값이 안 나온다
    txt = se._changes_text(forms.FORM_EXPENSE, {'bank': ('신한은행', '국민은행'), 'account': ('110-1', '220-2'),
                                                 'amount': (1000, 2000), 'project_code': ('G1', 'G2')})
    assert '220-2' not in txt and '계좌번호 바뀜' in txt and '청구 금액 1000 → 2000' in txt.replace(',', '')
    assert '현장 G1' not in txt                                   # 양식은 장부 칸 중복 기록 안 함
    # 이체 DM 을 받은 경영지원 — 수정해서 다시 올라와 재승인되면 다시 알림
    row = se.process_new_submit(MGR, dict(FIELDS))
    se.apply_action('approve', row['id'], KIKO)
    se.apply_action('revise', row['id'], SB, '금액 확인')
    se.process_new_submit(MGR, dict(se.validate_new_submit(_state_from_view(se.edit_view(ea.get(row['id']))))[0]))
    n0 = len(se._fake.of('chat_postMessage'))
    se.apply_action('approve', row['id'], KIKO)
    notes = [m for m in se._fake.of('chat_postMessage')[n0:] if m['channel'] == 'D-' + SB]
    assert notes and '다시 올라온' in notes[0]['text']
    # 계산서로 올린 결재는 수정 창에서 계산서·현장을 바꿀 수 없다
    inv = {'ch': 'C1', 'ts': '1.0', 'parsed': {'grn': 'G', 'amount': 1000, 'partner': '강원포장'}}
    v = ea.new_request_view({'inv': inv, 'edit': 9}, 'G4049-JW', 'G4049-JW · 광명')
    bids = [b.get('block_id') for b in v['blocks']]
    assert 'invoice' not in bids and 'project' not in bids and '바꿀 수 없어요' in json.dumps(v, ensure_ascii=False)
    # 긴 비고도 카드는 3,000자 안
    long = ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS, memo='가' * 3500))
    assert len(ea.card_blocks(long, ea.steps(long['id']), 'G4049-JW')[0]['text']['text']) <= 3000
    # 수정 요청 중인 결재도 계산서 자동 연결 후보
    r2 = ea.create(ea.FORM_FUND, KIKO, '고광일', dict(FIELDS, amount=777000))
    ea.transition(r2['id'], 'revise', SB, '황샛별', 'x')
    assert ea.find_unlinked_match('G', 777000, FIELDS['partner'])['id'] == r2['id']


def test_edit_resets_payee_saved_mark(se):
    ea.remember_payee(FIELDS['partner'], FIELDS['payee_name'], FIELDS['bank'], FIELDS['account'])
    f = dict(FIELDS)
    assert ea.complete_new_request(f) == {} and f['extra']['payee_saved']
    row = se.process_new_submit(MGR, f)
    se.apply_action('revise', row['id'], SB, '계좌 틀림')
    f2, errs = se.validate_new_submit(_state_from_view(se.edit_view(ea.get(row['id'])),
                                                       {'account': {'value': '333-333-333333'}}))
    assert errs == {}
    new = se.process_new_submit(MGR, f2)
    assert new['account'] == '333-333-333333' and not ea.extra(new).get('payee_saved')


def test_invoice_linked_edit_can_fix_grn(se):
    # 11-11 점검: 계산서로 올린 결재는 수정 창에 사업자 칸이 없어 '사업자 확인' 수정 요청을 못 고쳤다
    row = se.start(ea.create(ea.FORM_FUND, MGR, '강성환',
                             dict(FIELDS, project_code='R4226-YM', grn='G', origin_channel='CINV', origin_ts='9.0')))
    se.apply_action('revise', row['id'], SB, '사업자 확인')
    v = se.edit_view(ea.get(row['id']))
    grn = next(b for b in v['blocks'] if b.get('block_id') == 'grn')
    assert grn['element']['initial_option']['value'] == 'G'           # 올린 값이 미리 골라짐
    f, errs = se.validate_new_submit(_state_from_view(v, {'grn': {'selected_option': {'value': 'R'}}}))
    assert errs == {} and f['grn'] == 'R'
    assert se.process_new_submit(MGR, f)['grn'] == 'R'


def test_invoice_linked_edit_can_change_project_and_syncs_invoice_post(se, monkeypatch):
    # 11-17 #49: 프로젝트0 으로 올린 계산서 결재를 실제 현장으로 못 바꿨다 → 고칠 수 있고, 계산서 글 지정도 같이
    synced = []
    monkeypatch.setattr(se, '_sync_invoice_assignment', lambda row, uid, name, parsed=None: synced.append(row['project_code']))
    row = se.start(ea.create(ea.FORM_FUND, SB, '황샛별',
                             dict(FIELDS, project_code='프로젝트0', grn='G', origin_channel='CINV', origin_ts='9.0')))
    v = se.edit_view(ea.get(row['id']))
    proj = next(b for b in v['blocks'] if b.get('block_id') == 'project')
    assert proj['element']['initial_option']['value'] == '프로젝트0'
    f, errs = se.validate_new_submit(_state_from_view(v, {'project': {'selected_option': {'value': 'G4303-YG'}}}))
    assert errs == {} and f['project_code'] == 'G4303-YG'
    assert se.process_new_submit(SB, f)['project_code'] == 'G4303-YG' and synced == ['G4303-YG']
    f2, _ = se.validate_new_submit(_state_from_view(se.edit_view(ea.get(row['id'])), {'memo': {'value': '메모만'}}))
    se.process_new_submit(SB, f2)
    assert synced == ['G4303-YG']                                       # 현장·분류 그대로면 계산서 글은 안 건드림


def test_site_change_after_final_approval(se, monkeypatch):
    # 11-17 #49: 최종 승인 뒤 [수정하기]가 없어 프로젝트0 → 실제 현장을 못 바꿨다 → 경영지원 [📍 현장 바꾸기]
    synced = []
    monkeypatch.setattr(se, '_sync_invoice_assignment', lambda row, uid, name, parsed=None: synced.append(row['project_code']))
    monkeypatch.setattr(ea, 'executor_ids', lambda: (SB,))
    row = se.start(ea.create(ea.FORM_FUND, SB, '황샛별',
                             dict(FIELDS, project_code='프로젝트0', cost_category='자재비', origin_channel='CINV', origin_ts='9.0')))
    assert not any(b['action_id'] == ea.A_SITE for b in ea.buttons(row))      # 승인 전엔 [수정하기]로
    with ea._db()._get_connection() as conn:
        conn.execute('UPDATE approvals SET status=? WHERE id=?', (ea.APPROVED, row['id']))
        conn.commit()
    row = ea.get(row['id'])
    assert any(b['action_id'] == ea.A_SITE for b in ea.buttons(row))
    v = ea.site_view(row, '프로젝트 0 · 회사 재고')
    proj = next(b for b in v['blocks'] if b.get('block_id') == 'project')
    assert proj['element']['initial_option']['value'] == '프로젝트0'
    assert se.process_site_change(MGR, row['id'], 'G4303-YG', '자재비') is None   # 경영지원만
    new = se.process_site_change(SB, row['id'], 'G4303-YG', '자재비')
    assert new['project_code'] == 'G4303-YG' and new['status'] == ea.APPROVED and new['amount'] == row['amount']
    assert synced == ['G4303-YG']
    logs = [kw['text'] for kw in se._fake.of('chat_postMessage') if kw.get('thread_ts') == row['card_ts']]
    assert any('프로젝트 변경 — 프로젝트 프로젝트0 → G4303-YG' in t for t in logs)
    view = {'state': {'values': {'project': {ea.A_PROJECT: {'selected_option': {'value': 'G1'}}},
                                 'cost': {'cost': {'selected_option': {'value': '제품대'}}}}}}
    assert ea.read_site_view(view) == ('G1', '제품대')
    ea.transition(row['id'], 'transfer', SB, '황샛별')
    assert ea.change_site(row['id'], 'G1', '자재비') is None                  # 이체 끝나면 못 바꿈


def test_admin_can_edit_others_and_cannot_approve_own_money_edit(se, monkeypatch):
    """11-26 KiKO — KiKO·SB·JW·YG 는 남의 결재도 [✏️ 수정하기]. 금액·받는 곳을 고친 사람은 그 회차를 승인 못 한다."""
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    row = se.process_new_submit(MGR, dict(FIELDS))
    for u in (KIKO, SB, JW, YG):
        assert ea.can_act('edit', row, u)
    assert ea.resubmit(row['id'], 'UOTHER', '남', {'amount': 1}) is None
    # SB 가 분류만 고침 — 요청자 대신 기록, 요청자에게 알림, 승인자는 그대로 승인 가능
    f, errs = se.validate_new_submit(_state_from_view(se.edit_view(row), {'content': {'value': 'FCU 부품 교체'}}))
    assert errs == {}
    new = se.process_new_submit(SB, f)
    assert new['status'] == ea.PENDING and new['content'] == 'FCU 부품 교체' and new['requester_id'] == MGR
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == new['card_ts']]
    assert any('수정 (요청자 대신)' in t for t in logs)
    assert any(m['channel'] == 'D-' + MGR and '고쳤어요' in m.get('text', '') for m in se._fake.of('chat_postMessage'))
    # KiKO 가 계좌를 고침 → KiKO 는 승인 못 하고 JW 는 한다
    f, errs = se.validate_new_submit(_state_from_view(se.edit_view(ea.get(row['id'])), {'account': {'value': '110-511-000000'}}))
    assert errs == {}
    se.process_new_submit(KIKO, f)
    assert ea.edited_by(ea.get(row['id'])) == KIKO
    assert se.apply_action('approve', row['id'], KIKO) == '금액이나 받는 곳을 직접 고친 결재는 다른 승인자가 승인해요.'
    assert se.apply_action('approve', row['id'], JW) is None


def test_requester_self_edit_before_approval(se, monkeypatch):
    """11-11 KiKO: 올리고 나서 실수를 알아도 고칠 길이 없었다 — 최종 승인 전엔 요청자가 [✏️ 수정하기]."""
    monkeypatch.setenv('EAPPROVAL_FINAL_ENABLED', 'true')
    row = se.process_new_submit(MGR, dict(FIELDS))
    card_ts = row['card_ts']
    btns = [(b['action_id'], b['text']['text']) for b in ea.buttons(row)]
    assert (ea.A_EDIT, '✏️ 수정하기') in btns and ea.A_REVISE in [a for a, _ in btns]
    assert ea.can_act('edit', row, MGR) and not ea.can_act('edit', row, 'UOTHER')
    assert se.open_edit_modal(se._fake, 'T', row['id'], 'UOTHER') == '요청한 사람과 경영지원만 고칠 수 있어요.'
    # ① 승인 뒤(최종 승인 대기)에 고침 → 승인 처음부터
    old_rev = ea.revision(row['id'])
    se.apply_action('approve', row['id'], KIKO)
    row = ea.get(row['id'])
    assert row['status'] == ea.FINAL and ea.can_act('edit', row, MGR)
    sub = _state_from_view(se.edit_view(row), {'amount': {'value': '550000'}})
    f, errs = se.validate_new_submit(sub)
    assert errs == {}
    new = se.process_new_submit(MGR, f)
    assert new['id'] == row['id'] and new['card_ts'] == card_ts and new['status'] == ea.PENDING
    assert new['amount'] == 550000 and ea.revision(row['id']) == old_rev + 1   # 열어 둔 옛 [승인] 버튼은 거부
    logs = [m['text'] for m in se._fake.of('chat_postMessage') if m.get('thread_ts') == card_ts]
    assert any('직접 고침 (승인은 처음부터 다시 받아요)' in t and '550,000' in t for t in logs)
    assert '⏳' in ea.step_line(new, ea.steps(new['id']))
    # 바뀐 게 없으면 승인 단계 그대로
    se.apply_action('approve', new['id'], KIKO)
    same, errs = se.validate_new_submit(_state_from_view(se.edit_view(ea.get(new['id'])), {}))
    assert errs == {}
    assert se.process_new_submit(MGR, same)['status'] == ea.FINAL and ea.get(new['id'])['status'] == ea.FINAL
    # 최종 승인 끝(이체 대기) → 직접 못 고침
    se.apply_action('final', new['id'], YG)
    done = ea.get(new['id'])
    assert done['status'] == ea.APPROVED and not ea.can_act('edit', done, MGR)
    assert ea.A_EDIT not in [b['action_id'] for b in ea.buttons(done)]
    assert se.open_edit_modal(se._fake, 'T', done['id'], MGR).startswith('승인이 끝나 이제 직접 고칠 수 없어요')
    assert ea.resubmit(done['id'], MGR, '강성환', {'amount': 1}) is None


def test_job_recovery_after_crash(se):
    """11-11 점검: 제출(ack) 뒤 서버가 꺼지면 요청이 사라졌다 — 기록을 남기고 재시작 뒤 이어서 처리."""
    from datetime import datetime, timedelta

    def age(jid, minutes):
        at = (datetime.now() - timedelta(minutes=minutes)).strftime('%Y-%m-%d %H:%M:%S')
        with ea._db()._get_connection() as conn:
            conn.execute('UPDATE approval_jobs SET updated_at=? WHERE id=?', (at, jid))
            conn.commit()
    # ① 정상 처리 — 결재에 기록 id, 기록은 done
    jid = ea.job_add('fund', MGR, dict(FIELDS))
    row = se._run_job(jid, 'fund', MGR, dict(FIELDS))
    assert ea.extra(row)['job'] == jid and ea.job_get(jid)['status'] == ea.JOB_DONE
    assert se._run_job(jid, 'fund', MGR, dict(FIELDS)) is None          # 두 번 처리 안 함
    # ② 기록만 남기고 멈춤(처리 전) → 이어서 처리 + 요청자에게 알림
    j2 = ea.job_add('supply', MGR, {'content': '줄자', 'amount': 20300, 'project_code': '프로젝트0',
                                    'extra': {'qty': 1, 'unit_price': 20300}})
    age(j2, 5)
    assert se.recover_jobs() == 0                                        # 10분 안 됐으면 기다림
    age(j2, 15)
    n0 = len(se._fake.of('chat_postMessage'))
    assert se.recover_jobs() == 1
    made = ea.find_by_job(j2)
    assert made and made['form'] == ea.FORM_SUPPLY and made['card_ts'] and ea.job_get(j2)['status'] == ea.JOB_DONE
    assert any('늦어졌던' in kw.get('text', '') for kw in se._fake.of('chat_postMessage')[n0:])
    # ③ 결재는 만들었는데 카드 전에 멈춤 → 새로 만들지 않고 카드만
    j3 = ea.job_add('fund', MGR, dict(FIELDS))
    half = ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS, _job=j3))
    assert ea.job_claim(j3)                                              # '처리 중'에서 멈춤
    age(j3, 15)
    assert se.recover_jobs() == 1
    assert ea.find_by_job(j3)['id'] == half['id'] and ea.get(half['id'])['card_ts']
    # ④ 양식 제출도 같은 방식
    j4 = ea.job_add('form', MGR, {'form_key': forms_key(), 'vals': _corpdocs_vals()})
    age(j4, 15)
    assert se.recover_jobs() == 1 and ea.find_by_job(j4)['form'] == forms_key()


def forms_key():
    from dashboard.services import e_approval_forms as forms
    return forms.FORM_CORPDOCS


def _corpdocs_vals():
    return {'grn': 'G (글로벌)', 'project': '', 'docs': ['법인등기부등본'], 'reason': '입찰', 'receive': '직접 수령'}


def test_reconcile_sends_missing_dm(se):
    """승인 뒤 이체 DM 이 슬랙 장애로 안 갔으면 5분 복구가 채운다(방금 바뀐 건 기다림)."""
    from datetime import datetime, timedelta
    row = se.process_new_submit(MGR, dict(FIELDS))
    ea.transition(row['id'], 'approve', KIKO, '고광일')                  # DM 없이 상태만 바뀐 것처럼
    assert (SB, 'executor') not in {(r['user'], r['role']) for r in ea.dm_refs(ea.get(row['id']))}
    se.recover_jobs()
    assert (SB, 'executor') not in {(r['user'], r['role']) for r in ea.dm_refs(ea.get(row['id']))}   # 2분 안
    se.recover_jobs(datetime.now() + timedelta(minutes=3))
    assert (SB, 'executor') in {(r['user'], r['role']) for r in ea.dm_refs(ea.get(row['id']))}
    n = len(ea.dm_refs(ea.get(row['id'])))
    se.recover_jobs(datetime.now() + timedelta(minutes=8))
    assert len(ea.dm_refs(ea.get(row['id']))) == n                      # 두 번 보내지 않음


def test_reconcile_reposts_deleted_card_and_menu(se, monkeypatch):
    """11-16 — #23·#24 채널 카드가 지워져 최종 승인 버튼 없이 사흘 멈췄다. 5분 점검이 다시 올리고 DM 링크도 새 카드로."""
    from datetime import datetime, timedelta
    f = se._fake
    row = se.process_new_submit(MGR, dict(FIELDS))
    old_ts = row['card_ts']
    menu_ts = se.post_menu()
    assert ea.kv_get('menu_ts') == menu_ts
    later = datetime.now() + timedelta(minutes=3)
    se.recover_jobs(later)                                               # 다 남아 있으면 아무것도 안 함
    assert ea.get(row['id'])['card_ts'] == old_ts and ea.kv_get('menu_ts') == menu_ts

    gone = {old_ts, menu_ts}
    real = f.__getattr__

    def getattr_(name):
        if name == 'chat_getPermalink':
            def _p(**kw):
                f.calls.append((name, kw))
                if kw['message_ts'] in gone:
                    raise RuntimeError("The server responded with: {'ok': False, 'error': 'message_not_found'}")
                return {'permalink': 'https://x/new'}
            return _p
        return real(name)
    monkeypatch.setattr(type(f), '__getattr__', lambda self, name: getattr_(name))
    alerts = []
    monkeypatch.setattr(se.logger, 'error', lambda msg, *a, **k: alerts.append((msg, k.get('extra'))))
    n_pins = len(f.of('pins_add'))
    se.recover_jobs(later)
    new = ea.get(row['id'])
    assert new['card_ts'] != old_ts and new['status'] == ea.PENDING
    assert len(f.of('pins_add')) == n_pins + 2                          # 새 카드 + 새 메뉴 고정
    assert any('♻️' in (kw.get('text') or '') and kw.get('thread_ts') == new['card_ts'] for kw in f.of('chat_postMessage'))
    assert any(kw['ts'] == r['ts'] for r in ea.dm_refs(new) for kw in f.of('chat_update'))   # DM 링크 새로
    assert ea.kv_get('menu_ts') not in ('', menu_ts)
    assert len(alerts) == 2 and all(e == {'force_alert': True} for _, e in alerts)


def test_reconcile_ignores_other_slack_errors(se, monkeypatch):
    """슬랙 장애·속도 제한으로 못 읽은 건 지워진 게 아니다 — 다시 올리지 않는다."""
    from datetime import datetime, timedelta
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert se._message_gone(se._fake, 'C', '1.0') is False

    class _Err:
        def chat_getPermalink(self, **kw):
            raise RuntimeError('ratelimited')
    assert se._message_gone(_Err(), 'C', '1.0') is False
    se.recover_jobs(datetime.now() + timedelta(minutes=3))
    assert ea.get(row['id'])['card_ts'] == row['card_ts']


def test_closed_dm_without_card_has_no_todo_line(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    open_dm = ea.dm_blocks(ea.get(row['id']), 'approver', 'G4049-JW', '')
    assert any('카드에서 처리해 주세요' in str(b) for b in open_dm)
    se.apply_action('cancel', row['id'], MGR)
    closed = ea.dm_blocks(ea.get(row['id']), 'approver', 'G4049-JW', '')
    assert not any('처리해 주세요' in str(b) for b in closed) and len(closed) == len(open_dm) - 1


def test_manifest_has_file_scopes():
    import os
    path = os.path.join(os.path.dirname(__file__), '..', '..', 'docs', 'slack_eapproval_manifest.yml')
    text = open(path, encoding='utf-8').read()
    assert '- files:read' in text and '- files:write' in text


# ── 11-14 보안 점검 3차: 승인이 승인자가 본 수정 회차에 묶인다 ─────────────────
def test_transition_bound_to_seen_revision(se):
    m = se.process_new_submit(MGR, dict(FIELDS))
    aid = m['id']
    seen = ea.revision(aid)   # 승인자가 카드를 본 회차 0
    # 승인자가 보는 사이 요청자가 계좌를 고쳐 다시 올림 → 상태는 그대로 '승인 대기'
    new, changed = ea.resubmit(aid, MGR, '강성환', {'account': '999-999-999999'})
    assert new['status'] == ea.PENDING and 'account' in changed and ea.revision(aid) == 1
    # 예전 회차로 누른 승인은 상태 조건만으론 통과하던 것 — 이제 같은 UPDATE 조건에서 막힌다
    assert ea.transition(aid, 'approve', KIKO, '고광일', expected_rev=seen) is None
    assert ea.get(aid)['status'] == ea.PENDING
    assert not [s for s in ea.steps(aid) if s['step'] == 'approve']
    # 슬랙 버튼·결재함 공용 함수도 '내용이 수정됐어요' 안내 + 카드를 바뀐 내용으로
    n_upd = len(se._fake.of('chat_update'))
    assert se.apply_action('approve', aid, KIKO, expected_rev=seen) == se.STALE_MSG
    assert len(se._fake.of('chat_update')) > n_upd
    # 바뀐 회차로 다시 누르면 승인
    assert se.apply_action('approve', aid, KIKO, expected_rev=1) is None
    assert ea.get(aid)['status'] == ea.APPROVED


def test_transfer_bound_to_revision(se):
    # 이체 대기에서 회차가 다르면 이체 완료도 안 된다(처리형 양식은 승인 뒤에도 고칠 수 있어서)
    m = se.process_new_submit(MGR, dict(FIELDS))
    aid = m['id']
    assert se.apply_action('approve', aid, KIKO, expected_rev=0) is None
    assert ea.transition(aid, 'transfer', SB, '황샛별', expected_rev=5) is None
    assert ea.get(aid)['status'] == ea.APPROVED
    assert ea.transition(aid, 'transfer', SB, '황샛별', expected_rev=0)['status'] == ea.DONE


def test_old_button_without_revision_still_works(se):
    # 11-11 이전 버튼 값('12') 은 회차가 없다 — 예전처럼 상태만 보고 처리
    m = se.process_new_submit(MGR, dict(FIELDS))
    assert se.apply_action('approve', m['id'], KIKO) is None


def test_resubmit_only_by_requester(se):
    m = se.process_new_submit(MGR, dict(FIELDS))
    assert ea.resubmit(m['id'], 'UOTHER', '남', {'account': '999-999-999999'}) is None   # 요청자·어드민 아님
    assert ea.get(m['id'])['account'] == FIELDS['account'] and ea.revision(m['id']) == 0
    assert ea.resubmit(m['id'], MGR, '강성환', {'account': '999-999-999999'})[0]['account'] == '999-999-999999'


def test_slack_button_passes_revision_to_apply(se, monkeypatch):
    # 버튼 핸들러가 미리 확인만 하지 않고 본 회차를 승인 처리까지 넘긴다
    import threading
    got = []
    monkeypatch.setattr(se, 'apply_action', lambda a, aid, uid, reason='', expected_rev=None:
                        got.append((a, aid, uid, expected_rev)) or None)

    class _T:
        def __init__(self, target, daemon=None):
            self.t = target

        def start(self):
            self.t()
    monkeypatch.setattr(threading, 'Thread', _T)
    handlers = {}

    class _App:   # 버튼(action)만 모으고 나머지 등록은 흘려보낸다
        def action(self, aid):
            return lambda f: handlers.setdefault(aid, f) or f

        def __getattr__(self, _name):
            return lambda *_a, **_k: (lambda f: f)
    se.register_eapproval_handlers(_App())
    body = {'actions': [{'value': '12:3'}], 'user': {'id': KIKO}}
    handlers[ea.A_APPROVE](lambda *a, **k: None, body, se._fake)
    assert got == [('approve', 12, KIKO, 3)]


# ── 상태 머신 점검 묶음 C (2026-11-16) ──────────────────────────────────

def _fund_with_origin(ch='CINV', ts='111.222', **over):
    return ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS, origin_channel=ch, origin_ts=ts, **over))


def test_same_invoice_blocked_even_when_latest_is_rejected(tmp_db):
    """같은 계산서 글: 가장 최근 결재가 반려여도 그 앞의 이체 완료 결재를 본다 + 저장 순간에도 한 번 더."""
    a = _fund_with_origin()
    ea.transition(a['id'], 'approve', KIKO, '고광일')
    ea.transition(a['id'], 'transfer', SB, '황샛별')
    b = ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS))          # 계산서 없이 올린 뒤 반려된 결재를
    ea.transition(b['id'], 'reject', KIKO, '고광일', '중복')
    with ea._db()._get_connection() as conn:                          # 같은 계산서 글에 묶어 '가장 최근'으로
        conn.execute("UPDATE approvals SET origin_channel='CINV', origin_ts='111.222' WHERE id=?", (b['id'],))
        conn.commit()
    assert ea.find_by_origin('CINV', '111.222')['id'] == b['id']       # 예전 검사는 이것만 봐서 통과했다
    assert ea.find_live_by_origin('CINV', '111.222')['id'] == a['id']
    assert ea.find_live_by_origin('CINV', '111.222', exclude_id=a['id']) is None
    with pytest.raises(ea.DuplicateOriginError):                      # 창 검사를 둘 다 통과한 동시 제출도
        _fund_with_origin()
    assert ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS))['id']   # 계산서 없는 결재는 그대로


def test_duplicate_origin_job_tells_requester_not_to_resubmit(se, monkeypatch):
    first = _fund_with_origin()

    def _dispatch(kind, uid, payload):
        raise ea.DuplicateOriginError(ea.get(first['id']))
    monkeypatch.setattr(se, '_job_dispatch', _dispatch)
    assert se._run_job('', 'new', MGR, {}) is None
    msgs = [kw['text'] for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + MGR]
    assert msgs and '이미 있어' in msgs[-1] and ea.title(first) in msgs[-1]


def test_job_failure_after_approval_saved_does_not_ask_resubmit(se, monkeypatch):
    """결재는 저장됐는데 카드 게시 중 멈춤 — '다시 올려 주세요' 대신 기다려 달라고, 제출 기록은 복구 대상으로 남김."""
    jid = ea.job_add('new', MGR, dict(FIELDS))

    def _dispatch(kind, uid, payload):
        ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS, _job=jid))
        raise RuntimeError('chat_postMessage 시간 초과')
    monkeypatch.setattr(se, '_job_dispatch', _dispatch)
    assert se._run_job(jid, 'new', MGR, dict(FIELDS)) is None
    msgs = [kw['text'] for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + MGR]
    assert '새로 올리지 마세요' in msgs[-1] and '다시 해 주세요' not in msgs[-1]
    assert ea.job_get(jid)['status'] == ea.JOB_RUNNING                 # recover_jobs 가 이어서 카드를 올림


def test_job_failure_before_save_still_asks_retry(se, monkeypatch):
    jid = ea.job_add('new', MGR, dict(FIELDS))

    def _dispatch(kind, uid, payload):
        raise RuntimeError('DB 잠김')
    monkeypatch.setattr(se, '_job_dispatch', _dispatch)
    se._run_job(jid, 'new', MGR, dict(FIELDS))
    msgs = [kw['text'] for kw in se._fake.of('chat_postMessage') if kw['channel'] == 'D-' + MGR]
    assert '잠시 뒤 다시 해 주세요' in msgs[-1] and ea.job_get(jid)['status'] == ea.JOB_FAILED


def test_web_and_server_only_offer_card_buttons(se):
    """이체 대기 자금집행: 슬랙 카드엔 [요청 취소]·[반려]가 없다 — 결재함·서버도 같게(웹에만 있던 출구 닫기)."""
    from dashboard.services import gw_approval as ga
    row = se.process_new_submit(MGR, dict(FIELDS))
    se.apply_action('approve', row['id'], KIKO)
    row = ea.get(row['id'])
    assert row['status'] == ea.APPROVED
    assert ea.offered_actions(row) == {'transfer', 'revise'}
    assert {a['key'] for a in ga.actions_for(row, {'slack_id': KIKO})} == {'transfer', 'revise'}
    assert 'reject' not in {a['key'] for a in ga.actions_for(row, {'slack_id': SB})}
    assert se.apply_action('cancel', row['id'], KIKO).startswith('지금 단계에서는 할 수 없는 처리예요')
    assert se.apply_action('reject', row['id'], SB, '사유').startswith('지금 단계에서는 할 수 없는 처리예요')
    assert ea.get(row['id'])['status'] == ea.APPROVED
    # 승인 전엔 요청 취소 단추가 카드에 있으니 그대로 된다
    p = se.process_new_submit(MGR, dict(FIELDS, amount=700000))
    assert 'cancel' in ea.offered_actions(ea.get(p['id']))
    assert se.apply_action('cancel', p['id'], KIKO) is None


def test_task_form_reject_still_offered(se):
    task = ea.forms.TASK_FORMS[0]
    row = ea.create(task, MGR, '강성환', dict(FIELDS))
    assert row['status'] == ea.APPROVED and 'reject' in ea.offered_actions(row)


def test_transition_expected_status_closes_race(tmp_db):
    """요청자 취소 권한은 승인 전 상태에서만 — 확인과 처리 사이에 상태가 바뀌면 처리하지 않는다."""
    row = ea.create(ea.FORM_FUND, MGR, '강성환', dict(FIELDS))
    ea.transition(row['id'], 'approve', KIKO, '고광일')                  # 그 사이 승인됨(PENDING → APPROVED)
    assert ea.transition(row['id'], 'cancel', MGR, '강성환', expected_status=ea.PENDING) is None
    assert ea.get(row['id'])['status'] == ea.APPROVED
    assert ea.transition(row['id'], 'cancel', KIKO, '고광일')['status'] == ea.CANCELLED   # 조건 없으면 예전대로


def test_failed_card_update_is_redrawn_later(se):
    from datetime import datetime, timedelta
    row = se.process_new_submit(MGR, dict(FIELDS))
    assert ea.drawn(row['id']) == ea.drawn_sig(row)                       # 게시하며 그린 상태 기록

    def _boom(**kw):
        raise RuntimeError('slack 500')
    se._fake.chat_update = _boom                                          # 승인 직후 카드 갱신 실패
    assert se.apply_action('approve', row['id'], KIKO) is None
    row = ea.get(row['id'])
    assert ea.drawn(row['id']) != ea.drawn_sig(row)                       # 카드는 아직 '승인 대기'
    del se._fake.chat_update
    later = datetime.now() + timedelta(minutes=5)
    n = len(se._fake.of('chat_update'))
    assert se._redraw_stale(later) == 1
    assert row['card_ts'] in {kw['ts'] for kw in se._fake.of('chat_update')[n:]}   # 채널 카드(+DM) 다시 그림
    assert se._redraw_stale(later) == 0                                   # 맞춰진 뒤엔 다시 안 그림


def test_already_processed_click_redraws_card(se):
    row = se.process_new_submit(MGR, dict(FIELDS))
    se.apply_action('approve', row['id'], KIKO)
    n = len(se._fake.of('chat_update'))
    assert se.apply_action('approve', row['id'], KIKO).startswith('이미 처리된 결재')
    assert len(se._fake.of('chat_update')) > n                            # 옛 카드 → 지금 상태로 다시 그림


def test_final_turn_dm_points_to_card_link():
    import inspect
    from dashboard.blueprints import slack_eapproval as se_mod
    src = inspect.getsource(se_mod.apply_action)
    assert '위 메시지에서 [최종 승인]' not in src and '[👉 결재 카드 열기]에서 [최종 승인]' in src


def _standby_rec(action_id, value, uid, path='/slack/eapproval-events', age=30, url='https://hooks.slack/x'):
    from urllib.parse import urlencode
    p = {'type': 'block_actions', 'user': {'id': uid}, 'response_url': url, 'container': {'type': 'message'},
         'actions': [{'action_id': action_id, 'value': value}]}
    return {'path': path, 'received_at': 1000.0 - age, 'body': urlencode({'payload': json.dumps(p)})}


def test_standby_replay_approve_after_restart(se, monkeypatch, tmp_path):
    """11-30 부장님 — 재시작 중 누른 [승인]은 서버가 켜지면 이어서 처리, 누른 사람에게만 알림."""
    from dashboard.services import slack_standby_replay as rp
    sent = []
    monkeypatch.setattr(rp, '_respond', lambda url, text: sent.append((url, text)) or True)
    row = se.process_new_submit(MGR, dict(FIELDS))
    rv = f"{row['id']}:{ea.revision(row['id'])}"
    inbox = tmp_path / 'inbox'
    inbox.mkdir()
    (inbox / '1-a.json').write_text(json.dumps(_standby_rec(ea.A_APPROVE, rv, KIKO)), encoding='utf-8')
    (inbox / '2-b.json').write_text(json.dumps(_standby_rec(ea.A_APPROVE, rv, KIKO)), encoding='utf-8')   # 두 번 누름
    assert rp.replay_inbox(tmp_path, now=1000.0) == 2
    assert ea.get(row['id'])['status'] == ea.APPROVED
    assert sent[0][1] == f"✅ 서버가 다시 켜지는 동안 누르신 #{row['id']} 승인을 이어서 처리했어요."
    assert sent[1][1].startswith(f"🔒 서버가 다시 켜지는 동안 누르신 #{row['id']} 승인은 처리하지 못했어요 — 이미 처리된 결재")
    assert not list(inbox.glob('*.json')) and len(list((tmp_path / 'done').glob('*.json'))) == 2


def test_standby_replay_limits(se, monkeypatch):
    from dashboard.services import slack_standby_replay as rp
    sent = []
    monkeypatch.setattr(rp, '_respond', lambda url, text: sent.append(text) or True)
    row = se.process_new_submit(MGR, dict(FIELDS))
    rv = f"{row['id']}:{ea.revision(row['id'])}"
    assert rp.handle_record(_standby_rec(ea.A_APPROVE, rv, KIKO, age=11 * 60), now=1000.0).startswith('notice')
    assert ea.get(row['id'])['status'] == ea.PENDING and sent[-1] == rp.MSG_RETRY   # 10분 넘으면 다시 누르게
    assert rp.handle_record(_standby_rec(ea.A_REJECT, str(row['id']), KIKO), now=1000.0).startswith('notice')
    assert rp.handle_record(_standby_rec('lead_done', '1', KIKO, path='/slack/events'), now=1000.0).startswith('notice')
    assert ea.get(row['id'])['status'] == ea.PENDING                                  # 창 여는 버튼·다른 봇은 처리 안 함
    assert rp.handle_record(_standby_rec(ea.A_APPROVE, rv, KIKO, age=40 * 60), now=1000.0).startswith('too old')
    old_rv = f"{row['id']}:{ea.revision(row['id']) + 1}"                              # 그 사이 고친 결재
    rp.handle_record(_standby_rec(ea.A_APPROVE, old_rv, KIKO), now=1000.0)
    assert ea.get(row['id'])['status'] == ea.PENDING and '처리하지 못했어요' in sent[-1]


def test_standby_receiver_signature_and_filter(tmp_path):
    import hashlib
    import hmac
    import importlib.util
    import os as _os
    from urllib.parse import urlencode
    spec = importlib.util.spec_from_file_location(
        'slack_standby', _os.path.join(_os.path.dirname(__file__), '..', '..', 'tools', 'slack_standby.py'))
    sb = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(sb)
    body = urlencode({'payload': json.dumps({'type': 'block_actions', 'container': {'type': 'message'},
                                             'response_url': 'https://h', 'actions': []})}).encode()
    ts = '1000'
    sig = 'v0=' + hmac.new(b'sec', b'v0:1000:' + body, hashlib.sha256).hexdigest()
    assert sb.signature_ok(['x', 'sec'], body, ts, sig, now=1100)
    assert not sb.signature_ok(['sec'], body, ts, sig, now=1400)          # 5분 지남
    assert not sb.signature_ok(['sec'], body + b'x', ts, sig, now=1100)
    assert sb.block_actions_payload(body)
    modal = urlencode({'payload': json.dumps({'type': 'block_actions', 'container': {'type': 'view'}})}).encode()
    sub = urlencode({'payload': json.dumps({'type': 'view_submission'})}).encode()
    assert sb.block_actions_payload(modal) is None and sb.block_actions_payload(sub) is None
    assert sb.block_actions_payload(b'{"type":"event_callback"}') is None
    f = sb.save('/slack/eapproval-events', body, inbox=tmp_path)
    assert json.loads(f.read_text(encoding='utf-8'))['path'] == '/slack/eapproval-events'


def test_contract_personal_check_round_trip():
    """'개인 고객' 체크 칸 — 창에 체크 상자, 고르면 값이 남고 카드에 보임, 안 고르면 빈 값·카드에 없음(12-01)."""
    f = next(x for x in forms.FORMS[forms.FORM_CONTRACT].fields if x.key == 'personal')
    view = forms.form_view(forms.FORM_CONTRACT, {}, {'personal': forms.PERSONAL_CUSTOMER})
    blk = next(b for b in view['blocks'] if b.get('block_id', '').startswith('personal'))
    assert blk['element']['type'] == 'checkboxes' and blk['optional'] is True
    assert [o['value'] for o in blk['element']['options']] == [forms.PERSONAL_CUSTOMER, forms.PRE_LICENSE]
    assert [o['value'] for o in blk['element']['initial_options']] == [forms.PERSONAL_CUSTOMER]
    both = {blk['block_id']: {'personal': {'selected_options': [{'value': forms.PERSONAL_CUSTOMER},
                                                                 {'value': forms.PRE_LICENSE}]}}}
    assert forms._state_value(both, f) == [forms.PERSONAL_CUSTOMER, forms.PRE_LICENSE]
    picked = {blk['block_id']: {'personal': {'selected_options': [{'value': forms.PERSONAL_CUSTOMER}]}}}
    assert forms._state_value(picked, f) == forms.PERSONAL_CUSTOMER
    assert forms._state_value({blk['block_id']: {'personal': {'selected_options': []}}}, f) == ''
    assert '고객 구분: 개인 고객 (사업자 없음)' in forms.card_lines(forms.FORM_CONTRACT, dict(CONTRACT, personal=forms.PERSONAL_CUSTOMER))
    assert not any('고객 구분' in x for x in forms.card_lines(forms.FORM_CONTRACT, dict(CONTRACT)))
    assert 'initial_options' not in forms.form_view(forms.FORM_CONTRACT, {}, {})['blocks'][
        [i for i, b in enumerate(forms.form_view(forms.FORM_CONTRACT, {}, {})['blocks'])
         if b.get('block_id', '').startswith('personal')][0]]['element']
