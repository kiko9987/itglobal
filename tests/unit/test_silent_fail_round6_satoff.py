# -*- coding: utf-8 -*-
"""11-29 조용한 실패 점검 3차 — 스케줄 근무(토요휴무) 알림.

④ '알림 못 보냄' 표시가 메모·선택 완료 같은 알림 없는 기록에 덮이지 않음(알림이 따르는 처리가 오면 지난 일)
⑤ 확정된 달에 관리자 본인 '꼭 쉬어야 해요' 메모로 이름이 들어가면 직접 수정과 같은 알림
⑦ 선택 완료 안내 일부 실패 — ERROR 에 못 받은 이름, 결과 failed, 화면 기록
⑧ 돌려보내기 알림 일부 실패 — ERROR·화면 기록에 못 받은 이름
슬랙은 가짜 클라이언트. 이름은 모두 가짜."""
import inspect
import logging
from datetime import date

import pytest

from dashboard.services import sat_off as so
from test_sat_off import A, B, CO, DEC, JW, S5, S12, TODAY, _confirm, slack  # noqa: F401  (slack = 픽스처)


def _errors(caplog, needle=''):
    return [r for r in caplog.records if r.levelno >= logging.ERROR and needle in r.getMessage()]


def _no_dm_to(slack, monkeypatch, uid):
    real = slack.conversations_open

    def co(users):
        if users == uid:
            raise RuntimeError('user_not_found')
        return real(users)
    monkeypatch.setattr(slack, 'conversations_open', co)


def test_notify_fail_survives_memo_and_done(slack, monkeypatch):
    so.toggle(S5, '영업가', True, A, '영업가', TODAY)
    so.submit(DEC, CO, '빈대리', TODAY)
    real = slack.chat_postMessage
    monkeypatch.setattr(slack, 'chat_postMessage', lambda channel, text='', blocks=None: (_ for _ in ()).throw(RuntimeError('x')))
    so.notify('submit', DEC, '빈대리')
    assert '결재 요청' in so.notify_fail(DEC)
    monkeypatch.setattr(slack, 'chat_postMessage', real)
    so.write_memo(S12, '영업나', so.MEMO_CANT, '현장', B, '영업나', TODAY)      # 알림 없는 기록 — 덮지 않음
    assert '결재 요청' in so.notify_fail(DEC)
    assert '결재 요청' in so.view(DEC, CO, '빈대리', TODAY)['notify_fail']
    so.decide(DEC, True, JW, '박정우')                                        # 알림이 따르는 처리 — 지난 일
    so.notify('approve', DEC, '박정우')
    assert so.notify_fail(DEC) == ''


def test_notify_fail_survives_done_but_not_direct_edit(slack, monkeypatch):
    with so.lv._conn() as conn:
        so._log(conn, '슬랙 알림', so.NOTIFY_FAIL, DEC, '슬랙 알림을 못 보냈어요(x). 직접 알려 주세요.')
    so.mark_done(DEC, A, '영업가', True, TODAY)
    so.toggle(S5, '영업가', True, A, '영업가', TODAY)                         # 작성 중인 달 고르기 — 알림 없음
    assert so.notify_fail(DEC).startswith('슬랙 알림을 못 보냈어요(x)')
    assert not so._notifies('memo', '') and so._notifies('toggle', '12/5(토) 영업가 넣음 (확정 뒤 직접 수정)')


def test_memo_in_confirmed_month_by_admin_notifies(slack, monkeypatch):
    from flask import Flask, session
    from dashboard.blueprints import gw_satoff as so_bp
    so.toggle(S5, '영업나', True, B, '영업나', TODAY)
    _confirm()
    slack.posts.clear()
    view = inspect.unwrap(so_bp.api_memo)
    monkeypatch.setattr(so_bp, '_who', lambda: ('영업가', A, ''))
    app = Flask(__name__)
    app.secret_key = 'x'
    with app.test_request_context(json={'day': '2026-12-12', 'kind': 'must', 'reason': '가족 행사'}):
        session['user'] = {'email': 'boss@example.com', 'permission_level': 'admin'}
        j = view().get_json()
    assert j['success'] and j['picked'] and 'direct' not in j
    assert so.picks(DEC)['2026-12-12'] == ['영업가']
    assert any(p['ch'] == 'C-ANNOUNCE' and '12/12(토) 영업가 휴무' in p['text'] for p in slack.posts)
    assert not slack.to(A)                                                     # 본인이 고친 거라 본인 DM 은 없음
    # 작성 중인 달 메모는 알림 없음
    r = so.write_memo(date(2027, 1, 9), '영업나', so.MEMO_MUST, '여행', B, '영업나', TODAY)
    assert r['picked'] and r['direct'] is None


def test_remind_partial_failure_names(slack, monkeypatch, caplog):
    monkeypatch.setenv('SAT_OFF_REMIND_DAY', '20')
    so.mark_done(DEC, A, '영업가', True, TODAY)
    _no_dm_to(slack, monkeypatch, B)
    caplog.set_level(logging.INFO)
    r = so.remind_not_done(date(2026, 11, 20))
    assert r['failed'] == ['영업나'] and r['sent'] == 2
    errs = _errors(caplog, '선택 완료 알림을 못 받은 사람')
    assert errs and '영업나' in errs[0].getMessage() and getattr(errs[0], 'force_alert', False) is True
    assert '영업나' in so.notify_fail(DEC)


def test_return_partial_failure_names(slack, monkeypatch, caplog):
    so.toggle(S5, '영업가', True, A, '영업가', TODAY)
    so.submit(DEC, CO, '빈대리', TODAY)
    so.decide(DEC, False, JW, '박정우', '12일 현장 겹침')
    _no_dm_to(slack, monkeypatch, B)
    so.notify('return', DEC, '박정우', note='12일 현장 겹침')
    assert any('돌려보냈어요' in t for t in slack.to(A)) and any('돌려보냈어요' in t for t in slack.to(CO))
    errs = _errors(caplog, '돌려보냄 알림을 못 받은 사람')
    assert errs and '영업나' in errs[0].getMessage() and getattr(errs[0], 'force_alert', False) is True
    msg = so.notify_fail(DEC)
    assert '돌려보냄' in msg and '영업나' in msg


def test_dm_some_partial_without_names_stays_quiet(caplog):
    """이름을 안 넘긴 알림(결재 요청 등)은 예전처럼 — 한 명이라도 받으면 ERROR 없음."""
    class Half:
        def conversations_open(self, users):
            if users == 'U1':
                raise RuntimeError('no')
            return {'channel': {'id': 'D' + users}}

        def chat_postMessage(self, **k):
            return {'ok': True}
    so._dm_some(Half(), ['U1', 'U2'], 'x', DEC, '결재 요청')
    assert not _errors(caplog)
    so._dm_some(Half(), ['U1', 'U2'], 'x', DEC, '돌려보냄', names={'U1': '가'})
    assert _errors(caplog, '못 받은 사람') and '가' in _errors(caplog, '못 받은 사람')[0].getMessage()
