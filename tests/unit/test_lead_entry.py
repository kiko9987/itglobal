"""리드 등록 창(워크플로 단계 → 우리 창) — 2026-12-03. 슬랙·시트·Redis 는 전부 가짜(운영에 닿지 않음)."""
import json
import os
import time

import pandas as pd
import pytest

from dashboard.services import lead_entry as le


class FakeRedis:
    def __init__(self, fail=False):
        self.d, self.fail = {}, fail

    def set(self, k, v, nx=False, ex=None):
        if self.fail:
            raise ConnectionError('redis down')
        if nx and k in self.d:
            return None
        self.d[k] = v
        return True

    def get(self, k):
        if self.fail:
            raise ConnectionError('redis down')
        return self.d.get(k)

    def delete(self, k):
        if self.fail:
            raise ConnectionError('redis down')
        return 1 if self.d.pop(k, None) is not None else 0

    def scan_iter(self, match='*', count=None):
        import fnmatch
        return [k for k in list(self.d) if fnmatch.fnmatch(k, match)]


@pytest.fixture(autouse=True)
def _no_staff_db(monkeypatch):
    monkeypatch.setattr(le, 'staff_names', lambda: ['고광일', '박정우'])


# ── 검사 ──────────────────────────────────────────────────────────────
@pytest.mark.parametrize('name', ['홍길동 오후 1시', '오전10시 김사장', '김철수 2시반', '이영희 13:30', '박 3시쯤',
                                  '최사장 1시'])
def test_name_with_time_is_caught(name):
    assert le.name_has_time(name)


@pytest.mark.parametrize('name', ['홍길동', '24시 편의점', '3시공 인테리어', '세븐일레븐 12호점', '', 'A동 101호'])
def test_name_without_time_passes(name):
    assert not le.name_has_time(name)


def test_validate_rules():
    ok = {'name': '홍길동', 'phone': '010-1234-5678'}
    assert le.validate('phone', ok) == {}
    assert le.B_NAME in le.validate('phone', {**ok, 'name': '홍길동 오후 1시'})
    assert "상담 내용" in le.validate('phone', {**ok, 'name': '홍길동 오후 1시'})[le.B_NAME]
    assert le.B_PHONE in le.validate('phone', {**ok, 'phone': '010-12ab'})
    assert le.B_PHONE in le.validate('phone', {**ok, 'phone': '12345'})
    assert le.validate('phone', {**ok, 'phone': '1588-1234'}) == {}     # 대표번호
    assert le.validate('phone', {'name': '홍길동', 'phone': ''})[le.B_PHONE] == '연락처를 적어 주세요.'
    assert le.validate('visit', {'name': '홍길동', 'phone': '', 'start': '2026-12-05'}) == {}  # 기타 방문은 연락처 없을 수 있음
    assert le.B_NAME in le.validate('visit', {'name': '', 'phone': ''})  # 둘 다 비면 보정이 영원히 건너뜀
    assert le.B_END in le.validate('visit', {'name': 'a', 'start': '2026-12-05', 'end': '2026-12-04'})
    assert le.B_START in le.validate('visit', {'name': 'a', 'end': '2026-12-04'})


# ── 창 ────────────────────────────────────────────────────────────────
def _state(view, vals):
    """entry_view 의 칸에 값 넣은 view_submission view."""
    keymap = {le.B_STATUS: 'status', le.B_KIND: 'kind', le.B_NAME: 'name', le.B_PHONE: 'phone', le.B_EMAIL: 'email',
              le.B_ADDR: 'addr', le.B_START: 'start', le.B_END: 'end', le.B_CONSULT: 'consult',
              le.B_KEYWORD: 'keyword', le.B_SELF: 'self', le.B_ASSIGNEE: 'assignee', le.B_DEDUP: 'dedup',
              le.B_ADDRPICK: 'addrpick', le.B_TIME: 'time',
              le.B_PARTNER: 'partner'}
    st = {}
    for b in view['blocks']:
        if b.get('type') != 'input':
            continue
        key = keymap[b['block_id'].split(':')[0]]
        v = vals.get(key)
        t = b['element']['type']
        if t == 'plain_text_input':
            st[b['block_id']] = {b['element']['action_id']: {'type': t, 'value': v}}
        elif t == 'datepicker':
            st[b['block_id']] = {b['element']['action_id']: {'type': t, 'selected_date': v}}
        elif t == 'timepicker':
            st[b['block_id']] = {b['element']['action_id']: {'type': t, 'selected_time': v}}
        else:
            st[b['block_id']] = {b['element']['action_id']: {'type': t, 'selected_option': {'value': v} if v else None}}
    return {**view, 'id': 'V1', 'state': {'values': st}}


def test_views_shape_and_roundtrip():
    for kind in ('phone', 'visit'):
        v = le.entry_view(kind)
        assert v['callback_id'] == le.KINDS[kind] and v['notify_on_close'] is True
        assert len(v['title']['text']) <= 24 and json.loads(v['private_metadata'])['kind'] == kind
        ids = [b.get('block_id') for b in v['blocks']]
        assert len(ids) == len(set(ids))
        assert le.B_DEDUP not in ids
    ph = le.entry_view('phone', {'status': '방문 예약'})
    assert le.B_STATUS in str(ph) and le.B_SELF not in str(ph)
    vi = le.entry_view('visit')
    assert le.B_KIND in str(vi) and le.B_EMAIL not in str(vi)
    vals = {'status': '방문 예약', 'name': '홍길동', 'phone': '010-1234-5678', 'addr': '강남대로 213\n방문 전 연락',
            'start': '2026-12-05', 'assignee': '박정우'}
    got = le.read_values(_state(ph, vals))
    for k, val in vals.items():
        assert got[k] == val
    assert got['end'] == '' and got['dedup'] == ''


def test_redraw_keeps_values_and_asks():
    vals = {'status': '유선 상담', 'name': '홍길동', 'phone': '010-1234-5678', 'consult': '오후 1시 통화'}
    v = le.entry_view('phone', vals, {'dedup': {'lead_no': 'L-04670', 'name': '김씨', 'address': '검단 발산로 5'},
                                      'addr_warn': True})
    s = json.dumps(v, ensure_ascii=False)
    assert 'L-04670(김씨, 방문 주소: 검단 발산로 5)이 같은 번호로 있어요. 이어서 적을까요?' in s
    assert le.B_DEDUP in s and '지도에서 찾지 못했어요' in s
    assert f'{le.B_DEDUP}:L-04670' in s                      # 후보마다 칸 id 가 달라 옛 선택이 남지 않음
    names = {b['block_id']: b for b in v['blocks'] if b.get('type') == 'input'}
    assert names[le.B_NAME]['element']['initial_value'] == '홍길동'
    assert names[le.B_CONSULT]['element']['initial_value'] == '오후 1시 통화'
    assert names[le.B_STATUS]['element']['initial_option']['value'] == '유선 상담'


# ── 제출 ──────────────────────────────────────────────────────────────
class Acks:
    def __init__(self):
        self.calls = []

    def __call__(self, *a, **k):
        self.calls.append(k)


def _submit(monkeypatch, kind, vals, meta=None, checks=None, rc=None, uid='U1'):
    from dashboard.blueprints import slack_lead_entry as sle
    done, started = [], []
    monkeypatch.setattr(sle, '_complete', lambda body: done.append(1))
    monkeypatch.setattr(sle, '_staff_denied', lambda uid: None if uid == 'U1' else ':lock: 사무실 직원만 쓸 수 있어요.')
    view = _state(le.entry_view(kind, vals, meta), vals)   # 창에 보인 칸 = 그 값으로 그린 칸(업그레이드 1)
    ack = Acks()
    r = sle.handle_submit(ack, {'user': {'id': uid}}, view, client=None, rc=rc or FakeRedis(),
                          start=lambda *a, **k: started.append((a, k)),
                          checks=checks or (lambda kind, vals, meta: {'addr_level': None, 'candidate': None}))
    return r, ack.calls, done, started


def test_submit_requires_staff(monkeypatch):
    """방문 일정 봇엔 앱 전체 문지기가 없어 제출에서 직원 확인 — 아니면 잠금 창, 행 안 붙임."""
    r, acks, done, started = _submit(monkeypatch, 'visit', {'kind': '기타', 'name': '알만'}, uid='U_FIELD')
    assert r == 'denied' and acks[0]['view']['title']['text'] == '사무실 직원 전용' and not started


def test_submit_errors_keep_modal_open(monkeypatch):
    r, acks, done, started = _submit(monkeypatch, 'phone', {'status': '유선 상담', 'name': '홍길동 오후 1시',
                                                            'phone': '010-1234-5678'})
    assert r == 'errors' and acks[0]['response_action'] == 'errors' and le.B_NAME in acks[0]['errors']
    assert not done and not started


def test_submit_asks_same_number_then_merges(monkeypatch):
    cand = {'lead_no': 'L-04670', 'name': '김씨', 'address': '검단 발산로 5', 'phone': '01012345678'}
    vals = {'status': '방문 예약', 'name': '홍길동', 'phone': '010-1234-5678', 'addr': '인천 서구 발산로 5',
            'start': '2026-12-05'}
    r, acks, done, started = _submit(monkeypatch, 'phone', vals,
                                     checks=lambda k, v, m: {'addr_level': 'verified', 'candidate': cand})
    assert r == 'ask' and acks[0]['response_action'] == 'update' and not started and not done
    meta = json.loads(acks[0]['view']['private_metadata'])
    assert meta['dedup'] == cand
    # 다시 그린 창에서 '이어서 적기'를 고르고 제출 → 닫히고 백그라운드 시작, 고른 리드 번호가 넘어감
    r, acks, done, started = _submit(monkeypatch, 'phone', {**vals, 'dedup': le.DEDUP_MERGE}, meta=meta,
                                     checks=lambda k, v, m: {'addr_level': 'verified', 'candidate': None})
    assert r == 'ok' and done == [] and acks[0]['response_action'] == 'update'   # 단계는 결과 창 뒤에 끝냄
    assert json.loads(acks[0]['view']['private_metadata'])['done'] == 1     # '등록하는 중' 창(업그레이드 6)
    args, kw = started[0]
    assert args[0] == 'phone' and args[1]['dedup'] == 'merge' and args[1]['dedup_target'] == 'L-04670'
    assert callable(kw['dm']) and callable(kw['registrant_fn'])
    from dashboard.blueprints import slack_lead_entry as sle
    monkeypatch.setattr(sle, 'card_link', lambda *a, **k: '')
    kw['on_done']({'ok': True, 'lead_no': 'L-04670', 'merged': True})   # 결과 창(토큰 없으면 경고) → 단계 끝
    assert done == [1]


def test_phone_changed_after_ask_drops_old_candidate(monkeypatch):
    """같은 번호 질문 뒤 연락처를 고치면 옛 후보(다른 고객 리드)에 합치지 않고 다시 조회."""
    meta = {'dedup': {'lead_no': 'L-04800', 'name': '홍길동', 'address': '', 'phone': '01011112222'}}
    vals = {'status': '유선 상담', 'name': '김철수', 'phone': '010-2222-3333', 'dedup': le.DEDUP_MERGE}
    seen = []

    def checks(k, v, m):
        seen.append(m.get('dedup'))
        return {'addr_level': None, 'candidate': None}
    r, acks, _, started = _submit(monkeypatch, 'phone', vals, meta=meta, checks=checks)
    assert seen == [None] and r == 'ok'
    assert started[0][0][1]['dedup'] == '' and 'dedup_target' not in started[0][0][1]
    # 새 번호에도 후보가 있으면 새 후보로 다시 묻는다(옛 선택은 새 칸 id 라 남지 않음)
    new = {'lead_no': 'L-04900', 'name': '김씨', 'address': '', 'phone': '01022223333'}
    r, acks, _, started = _submit(monkeypatch, 'phone', vals, meta=meta,
                                  checks=lambda k, v, m: {'addr_level': None, 'candidate': new})
    assert r == 'ask' and json.loads(acks[0]['view']['private_metadata'])['dedup']['lead_no'] == 'L-04900'
    assert f'{le.B_DEDUP}:L-04900' in json.dumps(acks[0]['view'])


def test_submit_unknown_address_warns_once(monkeypatch):
    vals = {'kind': '거래처', 'partner': '알만', 'name': '알만', 'addr': '없는로 99999', 'start': '2026-12-05'}
    r, acks, _, started = _submit(monkeypatch, 'visit', vals, checks=lambda k, v, m: {'addr_level': 'raw',
                                                                                      'candidate': None})
    assert r == 'ask' and not started
    meta = json.loads(acks[0]['view']['private_metadata'])
    assert meta['addr_ok'] == le.addr_key('없는로 99999') and meta['addr_warn']
    # 같은 주소로 다시 → run_checks 가 주소를 다시 보지 않음 → 통과(원본 주소 그대로 넘어감)
    seen = []

    def checks(k, v, m):
        seen.append(m.get('addr_ok') == le.addr_key(v['addr']))
        return {'addr_level': None, 'candidate': None}
    r, acks, done, started = _submit(monkeypatch, 'visit', vals, meta=meta, checks=checks)
    assert r == 'ok' and seen == [True] and started[0][0][1]['addr'] == '없는로 99999'


def test_submit_twice_appends_once(monkeypatch):
    rc = FakeRedis()
    vals = {'status': '유선 상담', 'name': '홍길동', 'phone': '010-1234-5678'}
    r1, _, _, s1 = _submit(monkeypatch, 'phone', vals, rc=rc)
    assert 'lead_entry_pending:V1' in rc.d                  # 창을 닫기 전에 입력을 남김
    r2, acks2, _, s2 = _submit(monkeypatch, 'phone', vals, rc=rc)
    assert (r1, r2) == ('ok', 'dup') and len(s1) == 1 and s2 == [] and acks2[0]['response_action'] == 'update'
    # Redis 가 안 되면 막지 않고 진행(보정의 같은 번호 중복 방어가 남음)
    r3, _, _, s3 = _submit(monkeypatch, 'phone', vals, rc=FakeRedis(fail=True))
    assert r3 == 'ok' and len(s3) == 1


def test_run_checks_timeout_does_not_block(monkeypatch):
    monkeypatch.setattr(le, 'resolve_addr_level', lambda a: time.sleep(1.0) or ('x', 'verified'))
    monkeypatch.setattr(le, 'find_merge_candidate', lambda p: {'lead_no': 'L-1'})
    t0 = time.monotonic()
    res = le.run_checks('phone', {'addr': '강남대로 1', 'phone': '010-1234-5678'}, {}, timeout=0.2)
    assert time.monotonic() - t0 < 0.8
    assert res['addr_level'] is None and res['candidate'] == {'lead_no': 'L-1'}
    # 카카오 오류도 막지 않음
    monkeypatch.setattr(le, 'resolve_addr_level', lambda a: (_ for _ in ()).throw(RuntimeError('kakao 500')))
    assert le.run_checks('visit', {'addr': '강남대로 1'}, {})['addr_level'] is None
    # 이미 고른 번호·확인한 주소는 다시 보지 않음
    called = []
    monkeypatch.setattr(le, 'find_merge_candidate', lambda p: called.append(p))
    le.run_checks('phone', {'addr': 'a', 'phone': '010'}, {'dedup': {'lead_no': 'L-1'}, 'addr_ok': le.addr_key('a')})
    assert called == []


def test_find_merge_candidate_same_rules_as_sync():
    now = pd.Timestamp.now().strftime('%Y.%m.%d. %H:%M')
    df = pd.DataFrame([
        {'리드 No': 'L-00001', '상담 시간': now, '고객 연락처': '010-1111-2222', '상태': '방문 예약',
         '고객명': '김씨', '방문 주소': '강남대로 1', '상담 내용': ''},
        {'리드 No': 'L-00002', '상담 시간': now, '고객 연락처': '010-3333-4444', '상태': '공사 확정',
         '고객명': '이씨', '방문 주소': '', '상담 내용': ''},
    ])
    assert le.find_merge_candidate('01011112222', df)['lead_no'] == 'L-00001'
    assert le.find_merge_candidate('010-3333-4444', df) is None      # 공사 확정엔 합치지 않음
    assert le.find_merge_candidate('010-9999-9999', df) is None


# ── 창 열기(워크플로 단계) ─────────────────────────────────────────────
class _WC:
    opened, boom = [], False

    def __init__(self, token):
        self.token = token

    def views_open(self, **kw):
        if _WC.boom:
            raise RuntimeError('invalid_interactivity_pointer')
        _WC.opened.append((self.token, kw['interactivity_pointer'], kw['view']['title']['text']))


def test_open_step(monkeypatch):
    from dashboard.blueprints import slack_lead_entry as sle
    monkeypatch.setattr(sle, '_staff_denied', lambda uid: None if uid == 'U_STAFF' else ':lock: 사무실 직원만')
    _WC.opened, _WC.boom = [], False
    fails = []
    body = {'event': {'bot_access_token': 'xwfp-1'}}
    inp = lambda uid: {'interactivity': {'interactivity_pointer': 'P', 'interactor': {'id': uid}}}
    assert sle.open_step('phone', body, inp('U_STAFF'), lambda error: fails.append(error), _WC)
    assert _WC.opened == [('xwfp-1', 'P', '전화 문의 등록')] and fails == []   # 열고 나서 단계를 끝내지 않음
    assert not sle.open_step('visit', body, inp('U_FIELD'), lambda error: fails.append(error), _WC)
    assert _WC.opened[-1][2] == '사무실 직원 전용' and len(fails) == 1
    _WC.boom = True                                                          # 포인터 만료 등 — 누른 사람이 알게
    assert not sle.open_step('phone', body, inp('U_STAFF'), lambda error: fails.append(error), _WC)
    assert '다시 눌러 주세요' in fails[-1]


def test_open_step_token_revoked_is_warning(monkeypatch, caplog):
    """단계 토큰이 이미 취소됐으면 에러 알림 대신 경고 — 실패 알리기도 같은 토큰이라 부르지 않음."""
    import logging
    from dashboard.blueprints import slack_lead_entry as sle
    monkeypatch.setattr(sle, '_staff_denied', lambda uid: None)

    class _Revoked(_WC):
        def views_open(self, **kw):
            raise RuntimeError("The server responded with: {'ok': False, 'error': 'token_revoked'}")

    fails = []
    body = {'event': {'bot_access_token': 'xwfp-1'}}
    inp = {'interactivity': {'interactivity_pointer': 'P', 'interactor': {'id': 'U_STAFF'}}}
    with caplog.at_level(logging.WARNING):
        assert not sle.open_step('visit', body, inp, lambda error: fails.append(error), _Revoked)
    assert fails == []
    assert not [r for r in caplog.records if r.levelno >= logging.ERROR]
    assert any('토큰이 이미 취소됨' in r.getMessage() for r in caplog.records)


def test_handlers_and_manifest():
    """B안(12-03): 전화 단계는 메인 봇, 방문 단계는 방문 일정 봇 — 각 앱엔 자기 단계만."""
    from pathlib import Path
    import yaml
    from slack_bolt import App
    from dashboard.blueprints import slack_lead_entry as sle
    main = App(token='xoxb-test', signing_secret='s', token_verification_enabled=False)
    visit = App(token='xoxb-test2', signing_secret='s', token_verification_enabled=False)
    sle.register_lead_entry_handlers(main, kinds=('phone',))
    sle.register_lead_entry_handlers(visit, kinds=('visit',))
    sle._complete({'no': 'function_data'})                 # 워크플로 창이 아니면 조용히 아무것도 안 함
    assert len(main._listeners) == 6 and len(visit._listeners) == 7   # 상담 유형(전화)·방문 유형·거래처 검색(방문)·담당자·방문일
    man = yaml.safe_load((Path(__file__).resolve().parents[2] / 'docs' / 'slack_lead_entry_manifest.yml')
                         .read_text(encoding='utf-8'))
    assert list(man['온라인 문의 알림 봇']['functions']) == [le.FN_PHONE]
    assert list(man['방문 일정 알림 봇']['functions']) == [le.FN_VISIT]
    assert man['온라인 문의 알림 봇']['settings']['event_subscriptions']['request_url'].endswith('/slack/events')
    assert man['방문 일정 알림 봇']['settings']['event_subscriptions']['request_url'].endswith('/slack/visit-events')
    assert sle._TOKEN_ENV == {'phone': 'SLACK_BOT_TOKEN', 'visit': 'SLACK_VISIT_BOT_TOKEN'}


def test_slack_bot_has_no_separate_lead_entry_app():
    from pathlib import Path
    src = (Path(__file__).resolve().parents[2] / 'dashboard' / 'blueprints' / 'slack_bot.py').read_text(encoding='utf-8')
    assert 'SLACK_LEAD_ENTRY_BOT_TOKEN' not in src and '/lead-entry-events' not in src
    assert "register_lead_entry_handlers(_slack_app, kinds=('phone',))" in src
    assert "register_lead_entry_handlers(_visit_slack_app, kinds=('visit',))" in src


# ── 백그라운드: 시트 행·실패 안내·보정 ────────────────────────────────
def test_build_row_matches_workflow_shape():
    from datetime import datetime
    from dashboard.services.lead_service import LEAD_COLUMN_ORDER
    row = le.build_row('phone', {'status': '방문 예약', 'name': '홍길동', 'phone': '01012345678',
                                 'addr': '강남대로213\n방문 전 연락', 'start': '2026-12-05', 'end': '2026-12-06',
                                 'assignee': '박정우'}, '고광일', datetime(2026, 12, 3, 14, 5))
    assert row['리드 No'] == '' and row['플랫폼'] == '전화' and row['상태'] == '방문 예약'
    assert row['상담 시간'] == '2026.12.03. 14:05' and row['방문 예정일'] == '2026-12-05~2026-12-06'
    assert row['고객 연락처'] == '010-1234-5678' and row['방문 주소'] == '강남대로213\n방문 전 연락'  # 원본 그대로
    assert row['온라인 상담자'] == '고광일' and row['영업 담당자'] == '박정우' and row['문의 내용'] == '-'
    assert set(row) <= set(LEAD_COLUMN_ORDER)
    v = le.build_row('visit', {'kind': '기타', 'name': '알만', 'start': '2026-12-05', 'end': '2026-12-05',
                               'self': '본인 방문 필수'}, '고광일')
    assert v['플랫폼'] == '기타' and v['상태'] == '방문 예약' and v['방문 예정일'] == '2026-12-05'
    assert v['본인 방문 여부'] == '본인 방문 필수' and v['고객 연락처'] == ''


def test_register_entry_append_fails_keeps_original(monkeypatch):
    calls, dms, slept = [], [], []
    monkeypatch.setattr(le, 'append_row', lambda row: calls.append(row) or (_ for _ in ()).throw(TimeoutError('503')))
    monkeypatch.setattr(le, 'row_already_there', lambda row: False)
    monkeypatch.setattr(le, 'run_sync_now', lambda: pytest.fail('행이 없으면 보정을 부르지 않음'))
    rc = FakeRedis()
    vals = {'status': '방문 예약', 'name': '홍길동', 'phone': '010-1234-5678', 'addr': '경기도 부천시 오정동 810-1 4층'}
    le.save_pending(rc, 'V9', 'phone', vals, 'U1')
    ok = le.register_entry('phone', vals, 'U1', 'V9', dm=lambda u, t: dms.append((u, t)), rc=rc,
                           sleep=slept.append, registrant_fn=lambda u: '고광일')
    assert ok is False and len(calls) == 2 and slept == [2] and 'lead_entry_pending:V9' not in rc.d
    assert dms and dms[0][0] == 'U1' and '경기도 부천시 오정동 810-1 4층' in dms[0][1]
    saved = json.loads(rc.d['lead_entry_failed:V9'])
    assert saved['vals']['addr'] == vals['addr'] and saved['registrant'] == '고광일'


def test_register_entry_success_saves_intent_and_syncs(monkeypatch):
    rows, synced = [], []
    monkeypatch.setattr(le, 'append_row', rows.append)
    monkeypatch.setattr(le, 'run_sync_now', lambda: synced.append(1) or {'processed': 1})
    rc = FakeRedis()
    vals = {'status': '유선 상담', 'name': '홍길동', 'phone': '010-1234-5678', 'dedup': 'new', 'dedup_target': 'L-1'}
    le.save_pending(rc, 'V1', 'phone', vals, 'U1')
    assert le.register_entry('phone', vals, 'U1', 'V1', rc=rc, sleep=lambda s: None,
                             registrant_fn=lambda u: '고광일')
    assert rows[0]['온라인 상담자'] == '고광일' and 'lead_entry_pending:V1' not in rc.d
    key = le.intent_key('010-1234-5678', rows[0]['상담 시간'])
    assert json.loads(rc.d[key]) == {'choice': 'new', 'target': 'L-1'} and synced == [1]
    # 보정이 읽어도 지우지 않음(행 처리 실패 뒤 다시 잡을 때도 선택 유지)
    assert le.read_intent(rc, '01012345678', rows[0]['상담 시간'])['choice'] == 'new' and key in rc.d
    assert le.read_intent(FakeRedis(fail=True), '010', 'x') is None


def test_register_entry_ambiguous_failure_not_appended_twice(monkeypatch):
    """첫 append 가 응답만 실패하고 실제로는 붙었으면 다시 붙이지 않는다(방문 요청은 중복 방어가 없음)."""
    calls = []
    monkeypatch.setattr(le, 'append_row', lambda row: calls.append(1) or (_ for _ in ()).throw(TimeoutError('502')))
    monkeypatch.setattr(le, 'row_already_there', lambda row: True)
    monkeypatch.setattr(le, 'run_sync_now', lambda: {'processed': 1})
    assert le.register_entry('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만'}, 'U1', 'V2', rc=FakeRedis(),
                             sleep=lambda s: None)
    assert calls == [1]


def test_register_entry_never_raises(monkeypatch):
    dms = []
    monkeypatch.setattr(le, 'build_row', lambda *a: (_ for _ in ()).throw(ImportError('boom')))
    rc = FakeRedis()
    assert le.register_entry('phone', {'name': '홍길동', 'phone': '010-1234-5678'}, 'U1', 'V3', rc=rc,
                             dm=lambda u, t: dms.append(t)) is False
    assert 'lead_entry_failed:V3' in rc.d and '010-1234-5678' in dms[0]


def test_recover_stale_pending_dms_once():
    rc, dms = FakeRedis(), []
    le.save_pending(rc, 'VOLD', 'visit', {'kind': '기타', 'name': '알만', 'addr': '고양 덕양구 중앙로 118'}, 'U7')
    le.save_pending(rc, 'VNEW', 'phone', {'name': '홍길동'}, 'U8')
    old = json.loads(rc.d['lead_entry_pending:VOLD'])
    old['ts'] -= 600
    rc.d['lead_entry_pending:VOLD'] = json.dumps(old)
    assert le.recover_stale_pending(rc, lambda u, t: dms.append((u, t))) == 1
    assert dms[0][0] == 'U7' and '고양 덕양구 중앙로 118' in dms[0][1] and '다시 시작' in dms[0][1]
    assert 'lead_entry_pending:VOLD' not in rc.d and 'lead_entry_failed:VOLD' in rc.d
    assert 'lead_entry_pending:VNEW' in rc.d                 # 방금 것(처리 중)은 건드리지 않음
    assert le.recover_stale_pending(rc, lambda u, t: dms.append((u, t))) == 0


def test_run_sync_now_guards_and_retry(monkeypatch):
    from dashboard.services import lead_sync, sync_scheduler
    monkeypatch.setattr(lead_sync, 'sync_workflow_phone_leads', lambda: pytest.fail('부르면 안 됨'))
    monkeypatch.delenv('PHONE_WORKFLOW_SYNC_ENABLED', raising=False)
    assert le.run_sync_now(retry_wait=0) == {'skipped': 'disabled'}
    monkeypatch.setenv('PHONE_WORKFLOW_SYNC_ENABLED', 'true')
    monkeypatch.setattr(sync_scheduler, '_redis_healthy', lambda: False)
    assert le.run_sync_now(retry_wait=0) == {'skipped': 'redis_down'}   # 락·원자 발번 없이 돌지 않음
    monkeypatch.setattr(sync_scheduler, '_redis_healthy', lambda: True)
    seq = [{'skipped_locked': True}, {'processed': 1}]
    monkeypatch.setattr(lead_sync, 'sync_workflow_phone_leads', lambda: seq.pop(0))
    assert le.run_sync_now(retry_wait=0) == {'processed': 1}


# ── 보정 쪽: 매니저 선택 얹기 ──────────────────────────────────────────
def _df():
    return pd.DataFrame([
        {'리드 No': 'L-00010', '상태': '방문 예약', '상담 내용': '', '고객 연락처': '010-1234-5678'},
        {'리드 No': 'L-00011', '상태': '공사 확정', '상담 내용': '', '고객 연락처': '010-1234-5678'},
        {'리드 No': 'L-00012', '상태': '유선 상담', '상담 내용': '', '고객 연락처': '01012345678'},
        {'리드 No': 'L-00013', '상태': '유선 상담', '상담 내용': '', '고객 연락처': '010-9999-0000'},
    ])


P = '010-1234-5678'


def test_apply_entry_intent():
    from dashboard.services.lead_sync import _apply_entry_intent
    conflict = {'existing_lead_no': 'L-00010'}
    auto = ('L-00010', 2)
    assert _apply_entry_intent({'choice': 'new'}, auto, conflict, _df(), P) == (None, None)
    # 주소가 달라 자동으로는 안 합치던 것도, 매니저가 보고 고르면 합침
    assert _apply_entry_intent({'choice': 'merge', 'target': 'L-00012'}, None, conflict, _df(), P) == \
        (('L-00012', 4), None)
    # 그사이 공사 확정 → 새 리드로
    assert _apply_entry_intent({'choice': 'merge', 'target': 'L-00011'}, auto, None, _df(), P) == (None, None)
    # 시트에 없으면 자동 판단 그대로
    assert _apply_entry_intent({'choice': 'merge', 'target': 'L-99999'}, auto, conflict, _df(), P) == \
        (auto, conflict)
    assert _apply_entry_intent({'choice': '??'}, auto, conflict, _df(), P) == (auto, conflict)
    # 고른 리드 번호가 이 행 번호와 다르면(질문 뒤 번호를 고친 경우 등) 합치지 않고 자동 판단
    assert _apply_entry_intent({'choice': 'merge', 'target': 'L-00013'}, auto, conflict, _df(), P) == \
        (auto, conflict)


def test_pop_entry_intent_normalizes_time(monkeypatch):
    from dashboard.services import lead_sync
    rc = FakeRedis()
    le.save_intent(rc, '010-1234-5678', '2026.12.03. 14:05', 'merge', 'L-1')

    class _RC:
        redis = rc
    import dashboard.utils.redis_client as rcm
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: _RC)
    assert lead_sync._pop_entry_intent('01012345678', '2026.12.03. 14:05') == {'choice': 'merge', 'target': 'L-1'}
    assert lead_sync._pop_entry_intent('01012345678', '') is None
    assert lead_sync._pop_entry_intent('01099999999', '2026.12.03. 14:05') is None


# ── 업그레이드 1: 상태에 따라 칸 바뀜 (12-03 부장님, D4 '필수') ─────────────────
def _block_ids(v):
    return [b.get('block_id') for b in v['blocks']]


def test_fields_follow_status():
    first = _block_ids(le.entry_view('phone'))                       # 고르기 전: 주소만
    assert le.B_ADDR in first and le.B_START not in first and le.B_ASSIGNEE not in first
    st = next(b for b in le.entry_view('phone')['blocks'] if b.get('block_id') == le.B_STATUS)
    assert st['dispatch_action'] is True
    visit = le.entry_view('phone', {'status': '방문 예약'})
    start = next(b for b in visit['blocks'] if b.get('block_id') == le.B_START)
    assert start['optional'] is False and le.B_END in _block_ids(visit)
    gone = _block_ids(le.entry_view('phone', {'status': '부재중'}))
    assert le.B_ADDR not in gone and le.B_START not in gone
    # 적어 둔 칸은 상태를 바꿔도 남는다(감춘 칸 글은 저장 안 되므로)
    kept = _block_ids(le.entry_view('phone', {'status': '부재중', 'addr': '강남대로 213'}))
    assert le.B_ADDR in kept and le.B_START not in kept
    # 방문 요청 창은 늘 방문 예약 — 방문일 필수
    vs = next(b for b in le.entry_view('visit')['blocks'] if b.get('block_id') == le.B_START)
    assert vs['optional'] is False


def test_visit_date_blocks_only_for_visit():
    ok = {'name': '홍길동', 'phone': '010-1234-5678'}
    assert le.validate('phone', {**ok, 'status': '방문 예약'})[le.B_START] == '방문 예약이면 방문일을 골라 주세요.'
    assert le.validate('phone', {**ok, 'status': '방문 예약', 'start': '2026-12-05'}) == {}
    assert le.validate('phone', {**ok, 'status': '견적 요청'}) == {}
    assert le.B_START in le.validate('visit', {'name': '알만'})


def test_status_pick_redraws(monkeypatch):
    from dashboard.blueprints import slack_lead_entry as sle
    calls = []

    class C:
        def views_update(self, **k):
            calls.append(k)
    view = _state(le.entry_view('phone'), {'name': '홍길동', 'phone': '010-1234-5678'})
    view['hash'] = 'h1'
    body = {'view': view, 'actions': [{'selected_option': {'value': '방문 예약'}}]}
    assert sle.redraw(body, C(), {'status': sle._picked_value(body)})
    assert calls[0]['view_id'] == 'V1' and calls[0]['hash'] == 'h1'
    ids = _block_ids(calls[0]['view'])
    assert le.B_START in ids and le.B_ASSIGNEE in ids or not le.staff_names()
    assert le.B_START in ids

    class Bad:
        def views_update(self, **k):
            raise RuntimeError('hash_conflict')
    assert sle.redraw(body, Bad()) is False                          # 실패해도 예외 없이 — 창은 그대로


# ── 업그레이드 3: 이어서 적을 때 지난 기록 ─────────────────────────────────────
def test_merge_candidate_shows_past_record():
    now = pd.Timestamp.now().strftime('%Y.%m.%d. %H:%M')
    df = pd.DataFrame([{'리드 No': 'L-00001', '상담 시간': now, '고객 연락처': '010-1111-2222', '상태': '견적 요청',
                        '고객명': '김씨', '방문 주소': '강남대로 1',
                        '상담 내용': '12/01 통화\n\n천장형 2대 견적 원함\n-'}])
    c = le.find_merge_candidate('01011112222', df)
    assert c['status'] == '견적 요청' and c['last'] == '천장형 2대 견적 원함'
    s = json.dumps(le.entry_view('phone', {'status': '유선 상담'}, {'dedup': c}), ensure_ascii=False)
    assert '상태: 견적 요청 · 마지막 상담: 천장형 2대 견적 원함' in s
    assert le.last_consult_line('가' * 100).endswith('…') and len(le.last_consult_line('가' * 100)) == 80
    assert le.last_consult_line('') == '' and le.last_consult_line('-') == ''
    # 옛 후보(지난 기록 없음)로 다시 그려도 깨지지 않음
    old = {'lead_no': 'L-1', 'name': '', 'address': '', 'phone': '1'}
    assert '마지막 상담' not in json.dumps(le.entry_view('phone', {}, {'dedup': old}), ensure_ascii=False)


# ── 업그레이드 2: 주소를 제출 전에 확인 ─────────────────────────────────────────
def test_address_candidates_query_and_dedup(monkeypatch):
    from dashboard.services import address_resolver as ar
    seen = []

    def fake(q):
        seen.append(q)
        return (('인천광역시 서구 발산로 5 (불로동)', '', ''), ('인천광역시 서구 발산로 5 (불로동)', '', 'x'),
                ('인천광역시 서구 발산로5번길 8 (불로동)', '', ''))
    monkeypatch.setattr(ar, '_juso_search_cached', fake)
    got = le.address_candidates('인천 서구 발산로 5 상가 2층\n방문 전 연락')
    assert seen == ['인천 서구 발산로 5']
    assert got == ['인천광역시 서구 발산로 5 (불로동)', '인천광역시 서구 발산로5번길 8 (불로동)']
    assert le.address_candidates('검단 신도시 어딘가') == []          # 도로명 번지 없으면 묻지 않음


def test_apply_addr_pick_keeps_detail_and_notes():
    meta = {'addr_cands': ['인천광역시 서구 발산로 5 (불로동)', '인천광역시 서구 발산로5번길 8 (불로동)']}
    v = {'addr': '서구 발산로 5 (불로동) 상가 2층\n방문 전 연락', 'addrpick': 'c0'}
    assert le.apply_addr_pick(v, meta)
    assert v['addr'] == '인천 서구 발산로 5 상가 2층\n방문 전 연락' and 'addrpick' not in v   # 시트 표기(축약)로
    raw = {'addr': '서구 발산로 5', 'addrpick': le.ADDR_RAW}
    assert le.apply_addr_pick(raw, meta) is False and raw['addr'] == '서구 발산로 5'   # 적은 대로
    assert le.apply_addr_pick({'addr': 'x', 'addrpick': 'c9'}, meta) is False


def test_submit_address_candidates_flow(monkeypatch):
    cands = ['인천광역시 서구 발산로 5 (불로동)', '부산광역시 강서구 발산로 5 (대저동)']
    vals = {'kind': '거래처', 'partner': '알만', 'name': '알만', 'addr': '발산로 5 2층', 'start': '2026-12-05'}
    r, acks, _, started = _submit(monkeypatch, 'visit', vals,
                                  checks=lambda k, v, m: {'addr_level': 'verified', 'candidate': None,
                                                          'addr_cands': cands})
    assert r == 'ask' and not started
    view = acks[0]['view']
    meta = json.loads(view['private_metadata'])
    assert meta['addr_cands'] == cands and meta['addr_for'] == le.addr_key('발산로 5 2층')
    s = json.dumps(view, ensure_ascii=False)
    assert '주소 후보가 여럿이에요' in s and '적은 대로 저장' in s
    # 둘째 후보를 골라 등록 → 번지 뒤 '2층' 유지, 다시 묻지 않음
    r, acks, _, started = _submit(monkeypatch, 'visit', {**vals, 'addrpick': 'c1'}, meta=meta,
                                  checks=lambda k, v, m: {'addr_level': None, 'candidate': None, 'addr_cands': None})
    assert r == 'ok' and started[0][0][1]['addr'] == '부산 강서구 발산로 5 2층'
    assert 'addrpick' not in started[0][0][1]


def test_submit_address_single_candidate_rules(monkeypatch):
    one = ['서울특별시 강남구 강남대로 213 (도곡동)']
    vals = {'kind': '거래처', 'partner': '알만', 'name': '알만', 'addr': '강남대로 213', 'start': '2026-12-05'}
    # 지도에서 찾았고 후보도 하나 → 묻지 않음
    r, *_ = _submit(monkeypatch, 'visit', vals,
                    checks=lambda k, v, m: {'addr_level': 'verified', 'candidate': None, 'addr_cands': one})
    assert r == 'ok'
    # 지도에선 못 찾았는데 도로명주소엔 하나 → '이 주소가 맞나요?'
    r, acks, *_ = _submit(monkeypatch, 'visit', vals,
                          checks=lambda k, v, m: {'addr_level': 'raw', 'candidate': None, 'addr_cands': one})
    assert r == 'ask' and '이 주소가 맞나요?' in json.dumps(acks[0]['view'], ensure_ascii=False)
    # 주소를 고친 뒤 다시 누르면 옛 후보를 버리고 새로 확인
    meta = json.loads(acks[0]['view']['private_metadata'])
    r, *_ = _submit(monkeypatch, 'visit', {**vals, 'addr': '강남대로 215'}, meta=meta,
                    checks=lambda k, v, m: {'addr_level': 'verified', 'candidate': None, 'addr_cands': None})
    assert r == 'ok'


def test_picked_address_redraws_with_new_block_id():
    v = le.entry_view('visit', {'addr': '바뀐 주소'}, {'addr_rev': 'abcd1234'})
    ids = [b.get('block_id') for b in v['blocks']]
    assert f'{le.B_ADDR}:abcd1234' in ids and le.B_ADDR not in ids
    st = {'values': {f'{le.B_ADDR}:abcd1234': {'v': {'type': 'plain_text_input', 'value': '바뀐 주소'}}}}
    assert le.read_values({'state': st})['addr'] == '바뀐 주소'


# ── 업그레이드 4: 담당자 그날 일정 (알리기만) ────────────────────────────────────
def test_booked_visits_counts_ranges_and_names():
    from datetime import date
    df = pd.DataFrame([
        {'상태': '방문 예약', '영업 담당자': '박정우', '방문 예정일': '2026-12-05'},
        {'상태': '방문 예약', '영업 담당자': '@박용구,박정우', '방문 예정일': '2026-12-04~06'},
        {'상태': '방문 예약', '영업 담당자': '박용구', '방문 예정일': '2026-12-05'},
        {'상태': '방문 완료', '영업 담당자': '박정우', '방문 예정일': '2026-12-05'},
        {'상태': '방문 예약', '영업 담당자': '박정우', '방문 예정일': ''},
    ])
    assert le.booked_visits('박정우', date(2026, 12, 5), df) == 2
    assert le.booked_visits('박정우', date(2026, 12, 7), df) == 0
    with pytest.raises(RuntimeError):
        le.booked_visits('박정우', date(2026, 12, 5), pd.DataFrame())


def test_assignee_day_note(monkeypatch):
    monkeypatch.setattr(le, 'leave_on', lambda n, d: '연차')
    monkeypatch.setattr(le, 'booked_visits', lambda n, d: 2)
    assert le.assignee_day_note('박정우', '2026-12-04') == '박정우 12/4(금): :palm_tree: 휴가 연차 · 방문 예약 2건'
    monkeypatch.setattr(le, 'leave_on', lambda n, d: '')
    monkeypatch.setattr(le, 'booked_visits', lambda n, d: 0)
    assert le.assignee_day_note('박정우', '2026-12-04') == '박정우 12/4(금): 잡힌 방문 없음'

    def boom(n, d):
        raise RuntimeError('시트 오류')
    monkeypatch.setattr(le, 'leave_on', boom)
    monkeypatch.setattr(le, 'booked_visits', boom)
    assert le.assignee_day_note('박정우', '2026-12-04') == ''          # 둘 다 실패 → 알림만 빠짐
    assert le.assignee_day_note('', '2026-12-04') == '' and le.assignee_day_note('박정우', '') == ''


def test_leave_on_uses_holding_requests(monkeypatch):
    from datetime import date
    from dashboard.services import leave as lv
    monkeypatch.setattr(lv, 'overlaps', lambda n, s, e: [{'ltype': 'annual', 'sub': '', 'status': lv.WAIT_1}])
    monkeypatch.setattr(lv, 'type_label', lambda t, s='': '연차')
    assert le.leave_on('박정우', date(2026, 12, 4)) == '연차(신청 중)'
    monkeypatch.setattr(lv, 'overlaps', lambda n, s, e: [])
    assert le.leave_on('박정우', date(2026, 12, 4)) == ''


def test_assignee_pick_shows_note(monkeypatch):
    from slack_bolt import App
    from dashboard.blueprints import slack_lead_entry as sle
    monkeypatch.setattr(le, 'staff_names', lambda: ['박정우', '박용구'])
    monkeypatch.setattr(le, 'assignee_day_note', lambda n, d: f'{n} {d}: 방문 예약 1건' if n and d else '')
    v = le.entry_view('visit', {'start': '2026-12-05'})
    ids = {b.get('block_id'): b for b in v['blocks']}
    assert ids[le.B_ASSIGNEE]['dispatch_action'] is True and ids[le.B_START]['dispatch_action'] is True
    calls = []

    class C:
        def views_update(self, **k):
            calls.append(k)
    view = _state(v, {'start': '2026-12-05'})
    body = {'view': view, 'actions': [{'selected_option': {'value': '박정우'}}]}
    app = App(token='xoxb-test', signing_secret='s', token_verification_enabled=False)
    sle.register_lead_entry_handlers(app, kinds=('visit',))
    # 등록된 담당자 핸들러를 직접 찾아 부른다
    fn = next(lis.ack_function for lis in app._listeners if lis.ack_function.__name__ == 'handle_assignee_pick')
    fn(ack=lambda: None, body=body, client=C())
    s = json.dumps(calls[0]['view'], ensure_ascii=False)
    assert '박정우 2026-12-05: 방문 예약 1건' in s
    assert json.loads(calls[0]['view']['private_metadata'])['sched'] == '박정우 2026-12-05: 방문 예약 1건'


# ── 업그레이드 6: 등록 결과를 창에서 바로 ──────────────────────────────────────
def test_assigned_lead_no(monkeypatch):
    row = {'상담 시간': 't', '고객 연락처': '010', '고객명': 'a', '온라인 상담자': 'b'}
    assert le.assigned_lead_no(row, {'dedup': 'merge', 'dedup_target': 'L-04670'}) == 'L-04670'
    seq = iter([None, {'리드 No': ''}, {'리드 No': 'L-04900'}])
    monkeypatch.setattr(le, 'find_row', lambda r: next(seq))
    waits = []
    assert le.assigned_lead_no(row, {'dedup': 'new'}, sleep=waits.append) == 'L-04900' and len(waits) == 2

    def boom(r):
        raise RuntimeError('502')
    monkeypatch.setattr(le, 'find_row', boom)
    assert le.assigned_lead_no(row, {}, sleep=lambda s: None) == ''        # 못 찾으면 '' — 창은 카드 안내


def test_result_view_texts():
    ok = json.dumps(le.result_view('phone', {'ok': True, 'lead_no': 'L-04900'}, 'https://x/p1'), ensure_ascii=False)
    assert 'L-04900로 등록했어요.' in ok and '<https://x/p1|카드 보기>' in ok
    mg = json.dumps(le.result_view('phone', {'ok': True, 'lead_no': 'L-04670', 'merged': True}), ensure_ascii=False)
    assert 'L-04670에 이어서 적었어요.' in mg and '카드 보기' not in mg
    nn = json.dumps(le.result_view('visit', {'ok': True, 'lead_no': ''}), ensure_ascii=False)
    assert '#방문_일정 카드에서 확인해 주세요' in nn
    bad = json.dumps(le.result_view('visit', {'ok': False, 'vals_text': le.failure_dm_text('visit', {'name': '알만'})}),
                     ensure_ascii=False)
    assert '아래 내용으로 다시 등록해 주세요' in bad and '• 고객명: 알만' in bad      # DM 이 실패해도 창에 내용이 남음
    for v in (le.progress_view('phone'), le.result_view('visit', {'ok': True})):
        assert 'submit' not in v and json.loads(v['private_metadata'])['done'] == 1


def test_register_entry_reports_result(monkeypatch):
    monkeypatch.setattr(le, 'append_row', lambda row: None)
    monkeypatch.setattr(le, 'run_sync_now', lambda: {'processed': 1})
    monkeypatch.setattr(le, 'assigned_lead_no', lambda row, vals, sleep=None: 'L-04901')
    got = []
    assert le.register_entry('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만', 'start': '2026-12-05'}, 'U1', 'V3',
                             rc=FakeRedis(), sleep=lambda s: None, on_done=got.append)
    assert {k: got[0][k] for k in ('ok', 'lead_no', 'merged', 'appended')} == \
        {'ok': True, 'lead_no': 'L-04901', 'merged': False, 'appended': True}
    # 시트 저장 실패도 창에 알림
    monkeypatch.setattr(le, 'append_row', lambda row: (_ for _ in ()).throw(TimeoutError('502')))
    monkeypatch.setattr(le, 'row_already_there', lambda row: False)
    got.clear()
    assert not le.register_entry('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만'}, 'U1', 'V4', rc=FakeRedis(),
                                 sleep=lambda s: None, on_done=got.append, dm=lambda u, t: None)
    assert got[0]['ok'] is False
    # 결과 알림이 터져도 등록 결과는 그대로
    monkeypatch.setattr(le, 'append_row', lambda row: None)
    assert le.register_entry('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만'}, 'U1', 'V5', rc=FakeRedis(),
                             sleep=lambda s: None, on_done=lambda r: 1 / 0)


def test_show_result_and_card_link(monkeypatch):
    from dashboard.blueprints import slack_lead_entry as sle
    calls = []

    class C:
        def views_update(self, **k):
            calls.append(k)
    sle.show_result('phone', 'V9', rc=FakeRedis(), link_fn=lambda k, ln, rc: 'https://x/p',
                    client=C())({'ok': True, 'lead_no': 'L-1', 'merged': False})
    assert calls[0]['view_id'] == 'V9' and '<https://x/p|카드 보기>' in json.dumps(calls[0]['view'], ensure_ascii=False)

    class Gone:
        def views_update(self, **k):
            raise RuntimeError('not_found')
    sle.show_result('visit', 'V9', client=Gone(), link_fn=lambda *a: '')({'ok': True, 'lead_no': ''})  # 예외 없음
    # 카드 위치가 아직 없으면 기다렸다가 '' — 번호만
    waits = []
    assert sle.card_link('visit', 'L-1', rc=FakeRedis(), wait=2, sleep=waits.append) == '' and len(waits) == 2
    rc = FakeRedis()
    rc.set('visit_notice_msg:L-2', 'C1|1.2')

    class WC:
        def __init__(self, token):
            pass

        def chat_getPermalink(self, channel, message_ts):
            return {'permalink': f'https://s/{channel}/{message_ts}'}
    import slack_sdk
    monkeypatch.setattr(slack_sdk, 'WebClient', WC)
    monkeypatch.setenv('SLACK_VISIT_BOT_TOKEN', 'xoxb-v')
    assert sle.card_link('visit', 'L-2', rc=rc, wait=0) == 'https://s/C1/1.2'


def test_closed_after_submit_does_not_complete_again(monkeypatch):
    from slack_bolt import App
    from dashboard.blueprints import slack_lead_entry as sle
    done = []
    monkeypatch.setattr(sle, '_complete', lambda body: done.append(1))
    app = App(token='xoxb-test', signing_secret='s', token_verification_enabled=False)
    sle.register_lead_entry_handlers(app, kinds=('visit',))
    fn = next(lis.ack_function for lis in app._listeners if lis.ack_function.__name__ == 'handle_lead_entry_closed')
    fn(ack=lambda: None, body={'view': le.result_view('visit', {'ok': True})})
    assert done == []
    fn(ack=lambda: None, body={'view': le.entry_view('visit')})
    assert done == [1]


# ── 방문 시각 칸 (12-03 부장님 "네, 넣어 줘") ─────────────────────────────────
def test_visit_time_field():
    ids = lambda v: [b.get('block_id') for b in v['blocks']]           # noqa: E731
    assert le.B_TIME in ids(le.entry_view('visit'))                      # 방문 요청 창은 늘
    assert le.B_TIME in ids(le.entry_view('phone', {'status': '방문 예약'}))
    assert le.B_TIME not in ids(le.entry_view('phone', {'status': '유선 상담'}))
    tb = next(b for b in le.entry_view('visit', {'time': '14:00'})['blocks'] if b['block_id'] == le.B_TIME)
    assert tb['optional'] is True and tb['element']['initial_time'] == '14:00'
    v = _state(le.entry_view('visit'), {'time': '09:30', 'start': '2026-12-05'})
    assert le.read_values(v)['time'] == '09:30'


def test_visit_time_goes_into_consult():
    row = le.build_row('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만', 'time': '14:00', 'consult': '2층 회의실'}, '고광일')
    assert row['상담 내용'] == '방문 시각 14:00\n2층 회의실'
    assert le.build_row('visit', {'kind': '거래처', 'time': '14:00'}, 'a')['상담 내용'] == '방문 시각 14:00'
    assert le.build_row('visit', {'kind': '거래처', 'consult': '메모'}, 'a')['상담 내용'] == '메모'   # 비우면 안 붙임
    assert '• 방문 시각: 14:00' in le.failure_dm_text('visit', {'time': '14:00'})


def test_name_time_message_points_to_time_field():
    assert le.validate('visit', {'name': '알만 오후 2시', 'start': '2026-12-05'})[le.B_NAME] == \
        "시각은 '방문 시각' 칸에서 골라 주세요."
    assert le.validate('phone', {'name': '홍길동 오후 1시', 'phone': '010-1234-5678', 'status': '유선 상담'})[le.B_NAME] == \
        "시각은 '상담 내용'에 적어 주세요."


# ── 조용한 실패 점검 반영 ──────────────────────────────────────────────────
def test_meta_json_never_cut_into_broken_json():
    meta = {'kind': 'phone', 'dedup': {'lead_no': 'L-1', 'name': '가' * 2000, 'address': '나' * 500, 'last': '다' * 80,
                                       'phone': '1'}, 'addr_cands': ['라' * 100] * 5, 'sched': '마' * 100}
    out = le.meta_json(meta)
    m = json.loads(out)                                                   # 깨지지 않음
    assert len(out) <= le.META_MAX and m['kind'] == 'phone' and m['dedup']['lead_no'] == 'L-1'
    assert json.loads(le.meta_json({'kind': 'visit'})) == {'kind': 'visit'}


def test_staff_list_failure_keeps_picked_assignee(monkeypatch):
    monkeypatch.setattr(le, 'staff_names', lambda: [])
    v = le.entry_view('visit', {'assignee': '박정우'})
    b = next(x for x in v['blocks'] if x.get('block_id') == le.B_ASSIGNEE)
    assert b['element']['initial_option']['value'] == '박정우'
    assert le.B_ASSIGNEE not in [x.get('block_id') for x in le.entry_view('visit')['blocks']]


def test_end_only_keeps_start_visible():
    ids = [b.get('block_id') for b in le.entry_view('phone', {'status': '유선 상담', 'end': '2026-12-06'})['blocks']]
    assert le.B_START in ids and le.B_END in ids


def test_error_on_hidden_field_redraws_instead(monkeypatch):
    """상태를 '방문 예약'으로 골랐는데 다시 그리기가 안 돼 방문일 칸이 없는 창 → 칸을 보이게 다시 그림."""
    from dashboard.blueprints import slack_lead_entry as sle
    monkeypatch.setattr(sle, '_staff_denied', lambda uid: None)
    stale = _state(le.entry_view('phone'), {'status': '방문 예약', 'name': '홍길동', 'phone': '010-1234-5678'})
    ack = Acks()
    r = sle.handle_submit(ack, {'user': {'id': 'U1'}}, stale, rc=FakeRedis(), start=lambda *a, **k: None,
                          checks=lambda *a: {})
    assert r == 'errors' and ack.calls[0]['response_action'] == 'update'
    assert le.B_START in [b.get('block_id') for b in ack.calls[0]['view']['blocks']]


def test_candidates_fall_back_to_building_name_on_same_road(monkeypatch):
    # 12-03 L-04761: '하늘별빛로 83' 은 없는 번지 — 적은 건물명으로 같은 도로의 86 을 후보로
    from dashboard.services import address_resolver as ar
    hal = ('인천광역시 영종구 하늘별빛로 86 (중산동, 인천 영종하늘도시 한라비발디아파트)', 'j', 'b')
    other = ('경기도 화성시 동탄구 다른로 5 (영종한라비발디)', 'j', 'b')
    seen = []

    def fake(q):
        seen.append(q)
        return (hal, other) if q == '영종한라비발디' else ()
    monkeypatch.setattr(ar, '_juso_search_cached', fake)
    assert le.address_candidates('인천 중구 하늘별빛로 83 영종한라비발디 아파트') == [hal[0]]   # 다른 도로는 뺌
    assert seen == ['인천 중구 하늘별빛로 83', '영종한라비발디']                        # '아파트'는 안 찾음
    seen.clear()
    assert le.address_candidates('하늘별빛로 83 2층') == [] and seen == ['하늘별빛로 83']   # 건물명 없으면 그대로


def test_addr_pick_other_number_keeps_only_floor_and_unit():
    meta = {'addr_cands': ['인천광역시 영종구 하늘별빛로 86 (중산동, 인천 영종하늘도시 한라비발디아파트)']}
    v = {'addr': '인천 중구 하늘별빛로 83 영종한라비발디 아파트 101동 302호\n경비실 연락', 'addrpick': 'c0'}
    assert le.apply_addr_pick(v, meta)
    assert v['addr'] == '인천 영종구 하늘별빛로 86 인천 영종하늘도시 한라비발디아파트 101동 302호\n경비실 연락'


def test_addr_pick_stores_short_form_like_sheet():
    # 12-03 L-04761: 유선 상담은 보정이 주소를 다듬지 않아 고른 풀네임이 시트에 그대로 남았다
    meta = {'addr_cands': ['서울특별시 중구 세종대로 110 (태평로1가)']}
    v = {'addr': '서울 중구 세종대로 110', 'addrpick': 'c0'}
    assert le.apply_addr_pick(v, meta) and v['addr'] == '중구 세종대로 110'


def test_addr_pick_keeps_text_written_before_road():
    meta = {'addr_cands': ['충청남도 천안시 서북구 불당대로 123 (불당동)']}
    v = {'addr': 'OO상가 1층 불당대로 123', 'addrpick': 'c0'}
    assert le.apply_addr_pick(v, meta) and v['addr'] == '충남 천안 서북구 불당대로 123 OO상가 1층'
    v = {'addr': '천안 서북구 불당대로 123 2층', 'addrpick': 'c0'}
    assert le.apply_addr_pick(v, meta) and v['addr'] == '충남 천안 서북구 불당대로 123 2층'


def test_address_candidates_transient_is_logged(monkeypatch, caplog):
    from dashboard.services import address_resolver as ar

    def boom(q):
        raise ar._JusoTransientError()
    monkeypatch.setattr(ar, '_juso_search_cached', boom)
    import logging
    with caplog.at_level(logging.WARNING):
        assert le.address_candidates('강남대로 213') == []
    assert '일시 장애' in caplog.text


def test_merge_text_only_when_sure(monkeypatch):
    monkeypatch.setattr(le, 'append_row', lambda row: None)
    monkeypatch.setattr(le, 'run_sync_now', lambda: {'skipped': 'redis_down'})
    monkeypatch.setattr(le, 'assigned_lead_no', lambda row, vals, sleep=None: vals.get('dedup_target', '') if vals.get('dedup') else '')
    got = []
    vals = {'status': '유선 상담', 'name': '홍길동', 'phone': '010-1234-5678', 'dedup': 'merge', 'dedup_target': 'L-4'}
    le.register_entry('phone', vals, 'U1', 'V6', rc=FakeRedis(), sleep=lambda s: None, on_done=got.append)
    assert got[0]['merged'] is False and got[0]['lead_no'] == ''            # 보정이 안 돌았으면 '이어서 적었어요' 안 함
    monkeypatch.setattr(le, 'run_sync_now', lambda: {'processed': 1})
    got.clear()
    le.register_entry('phone', vals, 'U1', 'V7', rc=FakeRedis(), sleep=lambda s: None, on_done=got.append)
    assert got[0]['merged'] is True and got[0]['lead_no'] == 'L-4'


def test_exception_after_append_is_not_reported_as_failure(monkeypatch):
    monkeypatch.setattr(le, 'append_row', lambda row: None)
    monkeypatch.setattr(le, '_drop_pending', lambda rc, v: 1 / 0)
    dms, got = [], []
    assert le.register_entry('visit', {'kind': '거래처', 'partner': '알만', 'name': '알만'}, 'U1', 'V8', rc=FakeRedis(),
                             sleep=lambda s: None, dm=lambda u, t: dms.append(t), on_done=got.append)
    assert dms == [] and got[0]['ok'] is True


def test_show_result_falls_back_and_completes(monkeypatch):
    from dashboard.blueprints import slack_lead_entry as sle

    class E(Exception):
        def __init__(self, err):
            self.response = {'error': err}
    calls, done = [], []

    class StepClient:
        def views_update(self, **k):
            raise E('token_expired')

    class BotClient:
        def __init__(self, token):
            pass

        def views_update(self, **k):
            calls.append(k)
    import slack_sdk
    monkeypatch.setattr(slack_sdk, 'WebClient', BotClient)
    monkeypatch.setenv('SLACK_BOT_TOKEN', 'xoxb-x')
    sle.show_result('phone', 'V1', client=StepClient(), link_fn=lambda *a: '',
                    complete=lambda: done.append(1))({'ok': True, 'lead_no': 'L-1'})
    assert len(calls) == 1 and done == [1]


# ── 업그레이드 5 가안: 거래처 고르기 (12-03 부장님 "새 프로젝트 등록하는 것처럼 자동완성") ──────────
_PN = ['리더스디자인그룹', '위메이드', '메이드바이디자인', '박진영 병원', '에스엘원']


def test_partner_field_only_for_partner_kind():
    ids = lambda v: [b.get('block_id') for b in v['blocks']]           # noqa: E731
    pv = le.entry_view('visit', {'kind': '거래처'})
    assert le.B_PARTNER in ids(pv)
    pb = next(b for b in pv['blocks'] if b.get('block_id') == le.B_PARTNER)
    assert pb['element']['type'] == 'external_select' and pb['element']['action_id'] == le.A_PARTNER
    assert pb['optional'] is False
    nb = next(b for b in pv['blocks'] if b.get('block_id') == le.B_NAME)
    assert nb['label']['text'] == '담당자·현장'
    assert le.B_PARTNER not in ids(le.entry_view('visit', {'kind': '소개'}))
    assert le.B_PARTNER not in ids(le.entry_view('phone'))
    kb = next(b for b in le.entry_view('visit')['blocks'] if b.get('block_id') == le.B_KIND)
    assert kb['dispatch_action'] is True
    # 고른 거래처는 다시 그려도 남음
    pv2 = le.entry_view('visit', {'kind': '거래처', 'partner': '리더스디자인그룹'})
    pb2 = next(b for b in pv2['blocks'] if b.get('block_id') == le.B_PARTNER)
    assert pb2['element']['initial_option']['value'] == '리더스디자인그룹'
    got = le.read_values(_state(pv2, {'kind': '거래처', 'partner': '리더스디자인그룹', 'name': '강부장님'}))
    assert got['partner'] == '리더스디자인그룹' and got['name'] == '강부장님'


def test_partner_options_like_new_project():
    texts = lambda q: [o['text']['text'] for o in le.partner_options(q, _PN)]   # noqa: E731
    assert texts('디자인') == ['리더스디자인그룹', '메이드바이디자인', '새 거래처로 추가: 디자인']
    assert texts('리더스 디자인') == ['리더스디자인그룹', '새 거래처로 추가: 리더스 디자인']   # 띄어쓰기 빼고 찾기
    assert texts('리더스디자인그룹') == ['리더스디자인그룹']              # 똑같은 이름 있으면 새로 추가 안 보임
    assert texts('새로운인테리어') == ['새 거래처로 추가: 새로운인테리어']
    assert texts('메이드')[:2] == ['메이드바이디자인', '위메이드']                # 앞이 맞는 것 먼저
    assert le.partner_options('', _PN) == []
    new = le.partner_options('새로운인테리어', _PN)[-1]
    assert new['value'] == '새로운인테리어'


def test_partner_options_survive_list_failure(monkeypatch):
    def boom():
        raise RuntimeError('시트 오류')
    monkeypatch.setattr(le, 'partner_names', boom)
    assert [o['value'] for o in le.partner_options('새로운인테리어')] == ['새로운인테리어']   # 이름은 늘 넣을 수 있음


def test_partner_required_and_customer_name():
    assert le.B_PARTNER in le.validate('visit', {'kind': '거래처', 'name': '강부장', 'start': '2026-12-05'})
    assert le.validate('visit', {'kind': '거래처', 'partner': '리더스디자인그룹', 'start': '2026-12-05'}) == {}
    assert le.validate('visit', {'kind': '소개', 'name': '홍길동', 'start': '2026-12-05'}) == {}
    row = le.build_row('visit', {'kind': '거래처', 'partner': '리더스디자인그룹', 'name': '강부장님'}, 'a')
    assert row['고객명'] == '리더스디자인그룹 강부장님'
    assert le.build_row('visit', {'kind': '거래처', 'partner': '리더스디자인그룹'}, 'a')['고객명'] == '리더스디자인그룹'
    assert le.build_row('visit', {'kind': '거래처', 'partner': '메이드', 'name': '메이드 김실장'}, 'a')['고객명'] == '메이드 김실장'
    assert '• 거래처: 리더스디자인그룹' in le.failure_dm_text('visit', {'partner': '리더스디자인그룹'})


def test_partner_names_merges_records_and_tab(monkeypatch):
    import json as _json
    from dashboard.services import project_service, partner_status_sync
    from dashboard.utils import redis_client
    monkeypatch.setattr(le, '_PARTNER_CACHE', {'at': 0.0, 'names': []})
    monkeypatch.setattr(project_service, 'get_project_records',
                        lambda **k: [{'거래처명': '리더스디자인그룹'}, {'거래처명': '리더스디자인그룹'}, {'거래처명': '온라인'}])

    class R:
        def hgetall(self, key):
            assert key == partner_status_sync._INFO_MAP_KEY
            return {'a': _json.dumps({'name': '주식회사 리더스디자인그룹'}), 'b': _json.dumps({'name': '(주)칼만'})}

    class C:
        redis = R()
    monkeypatch.setattr(redis_client, 'get_redis_client', lambda: C())
    assert le.partner_names() == ['리더스디자인그룹', '칼만']          # 부르는 이름 먼저, 탭은 법인 표기 빼고·겹치면 한 번


def test_closed_partner_warns_once(monkeypatch):
    vals = {'kind': '거래처', 'partner': '폐업상사', 'name': '김대표', 'start': '2026-12-05'}
    r, acks, _, started = _submit(monkeypatch, 'visit', vals,
                                  checks=lambda k, v, m: {'addr_level': None, 'candidate': None, 'partner_flag': '폐업'})
    assert r == 'ask' and not started
    assert '거래처 탭에서 폐업로 나오는 사업자' in json.dumps(acks[0]['view'], ensure_ascii=False)
    meta = json.loads(acks[0]['view']['private_metadata'])
    assert meta['pflag_ok'] == le.addr_key('폐업상사')
    r, *_ = _submit(monkeypatch, 'visit', vals, meta=meta,
                    checks=lambda k, v, m: {'addr_level': None, 'candidate': None, 'partner_flag': None})
    assert r == 'ok'
    # run_checks: 같은 거래처면 다시 조회하지 않음
    called = []
    monkeypatch.setattr(le, 'partner_flag', lambda n: called.append(n) or '')
    monkeypatch.setattr(le, 'resolve_addr_level', lambda a: ('', ''))
    le.run_checks('visit', vals, {'pflag_ok': le.addr_key('폐업상사')})
    assert called == []
    assert le.run_checks('visit', vals, {})['partner_flag'] == '' and called == ['폐업상사']


# ── 12-03 운영 시험 뒤 — 폐업 확인은 캐시로, 창에서 물은 주소는 카드 뒤 확인 메시지 건너뜀 ──────────
def test_partner_flag_reads_cache_not_sheet(monkeypatch):
    import dashboard.services.partner_status_sync as ps
    monkeypatch.setattr(ps, 'lookup_partner_status_by_name',
                        lambda n: (_ for _ in ()).throw(AssertionError('시트를 읽으면 안 됨')))
    monkeypatch.setattr(ps, 'lookup_partner_status_cached', lambda n: {'label': '폐업', 'ambiguous': False})
    assert le.partner_flag('폐업상사') == '폐업'
    monkeypatch.setattr(ps, 'lookup_partner_status_cached', lambda n: {'label': '휴업', 'ambiguous': True})
    assert le.partner_flag('같은이름') == ''          # 같은 상호가 여럿이고 일부만이면 알리지 않음


def test_status_cache_lookup_by_short_name(monkeypatch):
    import json as _json
    import dashboard.services.partner_status_sync as ps
    import dashboard.utils.redis_client as rcm
    data = {ps._norm_name('디자인애드올'): _json.dumps([{'bno': '1', 'status': '폐업자 (2025-01-01)'}])}

    class R:
        def hget(self, k, f):
            assert k == ps._STATUS_MAP_KEY
            return data.get(f)
    monkeypatch.setattr(rcm, 'get_redis_client', lambda: type('C', (), {'redis': R()})())
    hit = ps.lookup_partner_status_cached('디자인 애드올')
    assert hit and hit['label'] == '폐업'
    assert ps.lookup_partner_status_cached('없는상사') is None


def test_addr_asked_marker_is_one_shot():
    rc = FakeRedis()
    le.mark_addr_asked(rc, '천안시  서북구 불당동')
    assert le.take_addr_asked('천안시 서북구 불당동', rc=rc) is True     # 띄어쓰기 달라도 같은 주소
    assert le.take_addr_asked('천안시 서북구 불당동', rc=rc) is False    # 한 번만
    assert le.take_addr_asked('아무 주소', rc=FakeRedis(fail=True)) is False   # Redis 가 안 되면 메시지는 보냄
    le.mark_addr_asked(FakeRedis(fail=True), '주소')                     # 표시 실패도 예외 없이


def test_submit_marks_address_asked_only_when_window_asked(monkeypatch):
    vals = {'kind': '거래처', 'partner': '알만', 'name': '알만', 'addr': '없는로 99999', 'start': '2026-12-05'}
    rc = FakeRedis()
    r, acks, _, _ = _submit(monkeypatch, 'visit', vals, rc=rc,
                            checks=lambda k, v, m: {'addr_level': 'raw', 'candidate': None})
    meta = json.loads(acks[0]['view']['private_metadata'])
    r, _, _, started = _submit(monkeypatch, 'visit', vals, meta=meta, rc=rc,
                               checks=lambda k, v, m: {'addr_level': None, 'candidate': None})
    assert r == 'ok' and le.take_addr_asked('없는로 99999', rc=rc)
    # 창이 묻지 못함(주소 확인 시간 초과 → addr_level None) → 표시 없음 → 기존 메시지 그대로
    rc2 = FakeRedis()
    r, _, _, _ = _submit(monkeypatch, 'visit', dict(vals, addr='다른로 1'), rc=rc2,
                         checks=lambda k, v, m: {'addr_level': None, 'candidate': None})
    assert r == 'ok' and not le.take_addr_asked('다른로 1', rc=rc2)


def _ephemeral_sent(monkeypatch, addr_note, asked):
    from dashboard.blueprints import slack_bot as sb
    import dashboard.services.lead_entry as lem
    monkeypatch.setattr(lem, 'take_addr_asked', lambda a, rc=None: asked)
    sent = []
    client = type('C', (), {'chat_postEphemeral': lambda self, **k: sent.append(k['text'])})()
    sb._post_addr_note_ephemeral(client, visit_channel='C1', lead_no='L-1', user_id='U1', user_name='',
                                 addr_note=addr_note)
    return sent


def test_addr_ephemeral_skipped_when_window_asked(monkeypatch):
    failed = {'kind': 'failed', 'original': '천안시 서북구 불당동', 'normalized': ''}
    assert _ephemeral_sent(monkeypatch, failed, asked=True) == []
    assert len(_ephemeral_sent(monkeypatch, failed, asked=False)) == 1          # 창이 묻지 못했으면 지금처럼
    # 시/구가 바뀌는 정정은 오방문 위험 — 창에서 물었어도 보낸다
    region = {'kind': 'normalized', 'original': 'a', 'normalized': 'b', 'region_warn': True}
    assert len(_ephemeral_sent(monkeypatch, region, asked=True)) == 1
    # 옮긴 특이사항 안내는 남긴다(주소 확인 문구 없이)
    moved = dict(failed, moved_notes='방문 전 연락')
    out = _ephemeral_sent(monkeypatch, moved, asked=True)
    assert len(out) == 1 and '인식하지 못했습니다' not in out[0] and '방문 전 연락' in out[0]
