# -*- coding: utf-8 -*-
"""방문 일정 카드 — '본인 방문 필수'를 한 번만(등록자 줄에만) 보이기 (2026-12-03 부장님).

방문 예약 + 본인 방문 필수로 등록하면 상담 내용 앞에 ':man-raising-hand: 본인 방문 필수(YG) — '
를 붙여 시트에 저장한다(캔버스·List용). 카드는 등록자 줄에도 꼬리표를 달아 두 번 보였다.
카드 표시에서만 상담 내용 앞 꼬리표를 떼고, 저장 글은 그대로 둔다.
"""
import sys
sys.path.insert(0, '.')

import pytest
import dashboard.blueprints.slack_bot as sb


def _body(consultation, self_visit_by='YG', initial='YG'):
    body, _ = sb._build_visit_notice_blocks(
        lead_no='L-TEST', category_display='온라인(당근)', initial=initial,
        visit_date='2026-12-05', name='홍길동', contact='010-0000-0000',
        visit_address='서울 중구 세종대로 110', consultation=consultation,
        self_visit_by=self_visit_by,
    )
    return body


def _consult_lines(body):
    lines = body.split('\n')
    if '>상담 내용 :' not in lines:
        return []
    i = lines.index('>상담 내용 :')
    return lines[i + 1:-1]          # 마지막은 구분선


def test_tagged_card_shows_self_visit_once():
    body = _body(':man-raising-hand: 본인 방문 필수(YG) — 오후 1시 이후 방문 희망')
    assert body.count('본인 방문 필수') == 1
    assert '>등록자 : YG (:man-raising-hand: *본인 방문 필수*)' in body
    assert _consult_lines(body) == ['>오후 1시 이후 방문 희망']


def test_untagged_card_keeps_text_as_is():
    text = ':man-raising-hand: 본인 방문 필수(YG) — 오후 1시 이후 방문 희망'
    body = _body(text, self_visit_by='')
    assert _consult_lines(body) == [f'>{text}']
    assert body.count('본인 방문 필수') == 1


@pytest.mark.parametrize('prefix', [
    ':raising_hand: 본인 방문 필수(YG)',
    '🙋‍♂️ 본인 방문 필수(YG)',
    '🙋 본인 방문 필수(YG)',
    '🙋‍♂ 본인 방문 필수(YG)',
])
def test_old_and_unicode_emoji_forms(prefix):
    body = _body(f'{prefix} — 실외기 위치 확인')
    assert body.count('본인 방문 필수') == 1
    assert _consult_lines(body) == ['>실외기 위치 확인']


def test_prefix_only_consultation_drops_section():
    body = _body(':man-raising-hand: 본인 방문 필수(YG)')
    assert '>상담 내용 :' not in body
    assert body.count('본인 방문 필수') == 1


def test_prefix_then_newline():
    body = _body(':man-raising-hand: 본인 방문 필수(YG)\n천장형 2대\n주차 가능')
    assert _consult_lines(body) == ['>천장형 2대', '>주차 가능']


def test_reconsult_latest_entry_prefix_stripped():
    k = ('[11.20 14:00 JW · 유선] 첫 상담 ─── '
         '[12.03 10:00 YG · 방문 예약] :man-raising-hand: 본인 방문 필수(YG) — 재방문 요청')
    body = _body(k)
    assert _consult_lines(body) == ['>재방문 요청']


def test_other_person_initial_kept():
    # 꼬리표 이니셜이 카드 등록자와 다르면 누가 가야 하는지가 꼬리표에만 있으므로 남긴다
    text = ':man-raising-hand: 본인 방문 필수(SD) — 오전 방문'
    body = _body(text, initial='YG')
    assert _consult_lines(body) == [f'>{text}']


def test_text_without_prefix_unchanged():
    body = _body('본인 방문 필수 아님, 아무나 가능 — 오후')
    assert _consult_lines(body) == ['>본인 방문 필수 아님, 아무나 가능 — 오후']


@pytest.mark.parametrize('text', ['', ':man-raising-hand:', '🙋 오후 방문', '- 메모'])
def test_helper_never_loses_text_on_mismatch(text):
    assert sb._strip_self_visit_prefix_for_card(text, 'YG') == text


def test_helper_placeholder_initials():
    assert sb._strip_self_visit_prefix_for_card(':man-raising-hand: 본인 방문 필수(-) — 내용', 'YG') == '내용'
    assert sb._strip_self_visit_prefix_for_card(':man-raising-hand: 본인 방문 필수 — 내용', '-') == '내용'
    assert sb._strip_self_visit_prefix_for_card(':man-raising-hand: 본인 방문 필수(yg) — 내용', 'YG') == '내용'
