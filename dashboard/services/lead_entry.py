"""리드 등록 창 — 워크플로 양식 대신 우리 창(2026-12-03 부장님 결정).

#온라인_문의 「전화문의 등록하기」·#방문_일정 「거래처 (기타) 방문요청 등록」 워크플로 버튼은 채널에 그대로
두고, 워크플로 안의 '양식'·'스프레드시트에 추가' 단계만 이 앱의 사용자 지정 단계로 바꾼다.
설계: docs/designs/lead-entry-modal-design-2026-12-03.md

이 모듈은 슬랙을 모른다(창 모양·검사·시트 행·의도 키). 슬랙 핸들러는 blueprints/slack_lead_entry.py.

1단계는 시트 임시 행 경로를 재사용한다 — 창은 지금 양식과 같은 모양의 행(리드 No 빈칸)을 붙이고 곧바로
lead_sync.sync_workflow_phone_leads 를 부른다. 발번·합치기·주소 변환·카드·캔버스1 은 전부 그 보정이 한다.
"""
from __future__ import annotations

import hashlib
import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
_LOG = '[리드 등록]'

# 워크플로 단계 키 — docs/slack_lead_entry_manifest.yml functions 와 같게
FN_PHONE = 'lead_entry_phone'
FN_VISIT = 'lead_entry_visit'
CB_PHONE = 'lead_entry_phone_submit'
CB_VISIT = 'lead_entry_visit_submit'
KINDS = {'phone': CB_PHONE, 'visit': CB_VISIT}

# 칸 block_id (action_id 는 모두 'v')
B_STATUS, B_KIND, B_NAME, B_PHONE, B_EMAIL = 'le_status', 'le_kind', 'le_name', 'le_phone', 'le_email'
B_ADDR, B_START, B_END, B_CONSULT, B_KEYWORD = 'le_addr', 'le_start', 'le_end', 'le_consult', 'le_keyword'
B_SELF, B_ASSIGNEE, B_DEDUP = 'le_self', 'le_assignee', 'le_dedup'
B_PARTNER = 'le_partner'         # 거래처 고르기(방문 요청·거래처) — 새 프로젝트 창 거래처명처럼 검색해 고르고 없으면 새로
A_PARTNER = 'le_partner_q'       # 목록 검색(external_select) action_id — 방문 일정 봇 options 핸들러가 받음
B_TIME = 'le_time'               # 방문 시각 — 시트 칸 없음, 상담 내용 첫 줄 '방문 시각 14:00' (12-03 부장님)
B_ADDRPICK = 'le_addrpick'      # 주소 후보 고르기 — block_id 는 le_addrpick:{addr_key} (주소를 고치면 선택이 남지 않게)
ADDR_RAW = 'raw'
A = 'v'

# 지금 양식의 선택지(코드·매니저 가이드 근거). 화면을 받으면 이름·순서만 맞춘다(설계 D2).
PHONE_STATUSES = ['유선 상담', '방문 예약', '견적 요청', '견적 제출', '부재중', '문의 드랍']
VISIT_KINDS = ['거래처', '소개', '기타']
SELF_VISIT = ['본인 방문 필수', '아무나 방문 가능']
DEDUP_MERGE, DEDUP_NEW = 'merge', 'new'

CHECK_TIMEOUT = 1.5          # 제출 3초 안 — 주소 변환·리드 조회를 함께 돌리고 이 시간에 끊는다
INTENT_TTL = 6 * 60 * 60   # 시트 장애로 보정이 밀려도 선택이 남게
SUBMIT_TTL = 60 * 60
FAILED_TTL = 7 * 24 * 60 * 60
PENDING_TTL = 7 * 24 * 60 * 60
PENDING_STALE_SEC = 120     # 창을 닫고 이만큼 지나도 시트에 못 붙인 것 = 재시작 등으로 끊김
OK_ADDR_LEVELS = ('verified', 'jibun_poi')


# ── 검사 ────────────────────────────────────────────────────────────────
_TIME_RES = (
    re.compile(r'(오전|오후|아침|저녁|점심|낮|밤)\s*\d{1,2}\s*시'),
    # 1~12시 + 분/반/쯤/경/에/까지/이후/이전/끝 — '24시 편의점'·'3시공' 은 시각 아님
    re.compile(r'(?<!\d)(?:[1-9]|1[0-2])\s*시\s*(?:\d{1,2}\s*분|반|쯤|경|에|까지|이후|이전|$)'),
    re.compile(r'(?<!\d)(?:[01]?\d|2[0-3]):[0-5]\d(?!\d)'),
)


def name_has_time(name: str) -> bool:
    """고객명에 시각이 섞였나 (2026-12 L-04740 '오후 1시')."""
    s = (name or '').strip()
    return bool(s) and any(r.search(s) for r in _TIME_RES)


def phone_error(phone: str) -> Optional[str]:
    """연락처 형식 — 비었으면 None(필수 여부는 호출자가). 이상하면 안내 문구."""
    from dashboard.services.lead_helpers import _PHONE_ONLY_RE, is_valid_phone
    p = (phone or '').strip()
    if not p:
        return None
    digits = re.sub(r'\D', '', p)
    if not _PHONE_ONLY_RE.match(p) or (not is_valid_phone(p) and not re.fullmatch(r'1[568]\d{6}', digits)):
        return '연락처는 010-1234-5678 처럼 숫자로 적어 주세요.'
    return None


def validate(kind: str, vals: Dict[str, str]) -> Dict[str, str]:
    """제출 전 검사 — {block_id: 안내}. 빈 dict 면 통과."""
    errs: Dict[str, str] = {}
    name, phone = vals.get('name', ''), vals.get('phone', '')
    if name_has_time(name):
        errs[B_NAME] = ("시각은 '방문 시각' 칸에서 골라 주세요." if needs_visit_date(kind, vals)
                        else "시각은 '상담 내용'에 적어 주세요.")
    perr = phone_error(phone)
    if perr:
        errs[B_PHONE] = perr
    elif kind == 'phone' and not phone:
        errs[B_PHONE] = '연락처를 적어 주세요.'
    if kind == 'visit' and vals.get('kind') == '거래처' and not vals.get('partner'):
        errs[B_PARTNER] = "거래처를 골라 주세요. 목록에 없으면 맨 아래 '새 거래처로 추가'를 고르면 돼요."
    if not name and not phone and not vals.get('partner') and B_PHONE not in errs:
        errs[B_NAME] = '고객명이나 연락처 중 하나는 적어 주세요.'
    start, end = vals.get('start', ''), vals.get('end', '')
    if start and end and end < start:
        errs[B_END] = '종료일이 시작일보다 앞이에요.'
    if end and not start:
        errs[B_START] = '시작일을 골라 주세요.'
    if needs_visit_date(kind, vals) and not start:
        errs[B_START] = '방문 예약이면 방문일을 골라 주세요.'
    return errs


# ── 상태에 따라 보이는 칸 (업그레이드 1, 12-03 부장님 D4 '필수') ──────────────
VISIT_STATUS = '방문 예약'
NO_VISIT_STATUSES = ('부재중', '문의 드랍')     # 방문 칸(주소 포함)을 감춘다


def needs_visit_date(kind: str, vals: Dict[str, str]) -> bool:
    """방문일이 꼭 있어야 하나 — 방문 요청 창은 늘 '방문 예약', 전화 문의는 상담 유형이 '방문 예약'일 때."""
    return kind == 'visit' or (vals or {}).get('status') == VISIT_STATUS


def shown_fields(kind: str, vals: Dict[str, str]) -> set:
    """보일 방문 칸 {'addr','start','end','time','assignee'}.
    전화 문의: 방문 예약 → 다 / 부재중·문의 드랍 → 없음 / 그 밖(고르기 전 포함) → 주소만.
    값이 들어 있는 칸은 상태를 바꿔도 감추지 않는다 — 감춘 칸의 글은 저장되지 않으므로 말없이 사라지지 않게."""
    vals = vals or {}
    every = {'addr', 'start', 'end', 'time', 'assignee'}
    if needs_visit_date(kind, vals):
        out = set(every)
    elif vals.get('status') in NO_VISIT_STATUSES:
        out = set()
    else:
        out = {'addr'}
    out |= {f for f in every if vals.get(f)}
    if 'end' in out:
        out.add('start')      # 종료일만 남고 시작일이 숨으면 '시작일을 골라 주세요' 를 달 칸이 없다
    return out


def customer_name(kind: str, vals: Dict[str, str]) -> str:
    """시트 고객명 — 거래처를 골랐으면 '거래처 담당자·현장'(시트 칸은 지금처럼 한 칸)."""
    name = (vals.get('name', '') or '').strip()
    pt = (vals.get('partner', '') or '').strip() if kind == 'visit' else ''
    if pt and name and not _pnorm(name).startswith(_pnorm(pt)):
        return f'{pt} {name}'
    return pt if pt and not name else name


def consult_with_time(vals: Dict[str, str]) -> str:
    """상담 내용 — 방문 시각을 골랐으면 첫 줄에 '방문 시각 14:00'. 시트에 시각 칸이 없어 상담 내용에 둔다
    (상담 내용에서 시각을 읽는 곳은 없음 — 회차 형식은 합칠 때 보정이 앞에 붙인다)."""
    consult = (vals.get('consult', '') or '').strip()
    t = vals.get('time', '') or ''
    if not re.fullmatch(r'\d{2}:\d{2}', t):
        return consult
    return f'방문 시각 {t}' + (chr(10) + consult if consult else '')


def addr_key(addr: str) -> str:
    return hashlib.sha1(re.sub(r'\s+', ' ', (addr or '').strip()).encode('utf-8')).hexdigest()[:16]


# ── 창 ──────────────────────────────────────────────────────────────────
def _plain(t: str) -> dict:
    return {'type': 'plain_text', 'text': t}


def _opt(t: str, v: Optional[str] = None) -> dict:
    return {'text': _plain(t[:75]), 'value': (v if v is not None else t)[:150]}


def staff_names() -> List[str]:
    """방문 담당자 고르기 — users.db 이름(캔버스 이니셜 지도와 같은 출처)."""
    try:
        from dashboard.services.visit_canvas_sync import _get_initial_map
        return sorted(_get_initial_map().keys())[:100]
    except Exception as exc:
        logger.warning(f'{_LOG} 직원 목록 실패: {exc}')
        return []


def _input(block_id: str, label: str, element: dict, optional: bool = False, hint: str = '') -> dict:
    b = {'type': 'input', 'block_id': block_id, 'label': _plain(label), 'element': element,
         'optional': optional}
    if hint:
        b['hint'] = _plain(hint)
    return b


def _text(init: str = '', multiline: bool = False, placeholder: str = '', max_len: int = 0) -> dict:
    e = {'type': 'plain_text_input', 'action_id': A, 'multiline': multiline}
    if init:
        e['initial_value'] = init
    if placeholder:
        e['placeholder'] = _plain(placeholder)
    if max_len:
        e['max_length'] = max_len
    return e


def _select(options: List[str], init: str = '', placeholder: str = '고르기') -> dict:
    e = {'type': 'static_select', 'action_id': A, 'placeholder': _plain(placeholder),
         'options': [_opt(o) for o in options]}
    if init in options:
        e['initial_option'] = _opt(init)
    return e


def _date(init: str = '') -> dict:
    e = {'type': 'datepicker', 'action_id': A}
    if re.fullmatch(r'\d{4}-\d{2}-\d{2}', init or ''):
        e['initial_date'] = init
    return e


def _radio(options: List[Tuple[str, str]], init: str = '') -> dict:
    opts = [_opt(t, v) for t, v in options]
    e = {'type': 'radio_buttons', 'action_id': A, 'options': opts}
    for o in opts:
        if o['value'] == init:
            e['initial_option'] = o
    return e


def entry_view(kind: str, vals: Optional[Dict[str, str]] = None, meta: Optional[dict] = None) -> dict:
    """전화 문의 등록·방문 요청 등록 창. vals·meta 가 있으면 다시 그리기(같은 번호 묻기·주소 안내)."""
    vals, meta = vals or {}, dict(meta or {})
    meta['kind'] = kind
    blocks: List[dict] = []
    if kind == 'phone':
        title = '전화 문의 등록'
        st = _input(B_STATUS, '상담 유형', _select(PHONE_STATUSES, vals.get('status', '')))
        st['dispatch_action'] = True       # 고르면 바로 칸을 다시 그린다(blueprints/slack_lead_entry.handle_status_pick)
        blocks.append(st)
    else:
        title = '방문 요청 등록'
        kb = _input(B_KIND, '방문 유형', _select(VISIT_KINDS, vals.get('kind', '')))
        kb['dispatch_action'] = True       # 거래처면 거래처 고르기 칸을 보인다
        blocks.append(kb)
    is_partner = kind == 'visit' and (vals.get('kind') == '거래처' or bool(vals.get('partner')))
    if is_partner:   # 업그레이드 5 (12-03 부장님 가안) — 새 프로젝트 창 거래처명처럼 검색해 고르기, 없으면 새로
        el = {'type': 'external_select', 'action_id': A_PARTNER, 'min_query_length': 1,
              'placeholder': _plain('거래처 이름 일부를 적어 찾기')}
        if vals.get('partner'):
            el['initial_option'] = _opt(vals['partner'])
        blocks.append(_input(B_PARTNER, '거래처', el, optional=False,
                             hint="목록에 없으면 맨 아래 '새 거래처로 추가'를 골라 주세요."))
        if meta.get('pflag'):
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': _esc(
                f":warning: 거래처 탭에서 {meta['pflag']}로 나오는 사업자예요. 맞으면 [등록]을 한 번 더 눌러 주세요.")}]})
    blocks.append(_input(B_NAME, '담당자·현장' if is_partner else ('고객명' if kind == 'phone' else '고객명(상호)'),
                         _text(vals.get('name', ''), max_len=100), optional=True,
                         hint='예: 강부장님, 영종도점' if is_partner else ''))
    blocks.append(_input(B_PHONE, '연락처', _text(vals.get('phone', ''), placeholder='010-1234-5678', max_len=40),
                         optional=(kind != 'phone')))
    dedup = meta.get('dedup')
    if dedup:
        addr = dedup.get('address') or '주소 없음'
        who = f"{dedup.get('lead_no')}({dedup.get('name') or '이름 없음'}, 방문 주소: {addr})"
        blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text':
                       f':information_source: {_esc(who)}이 같은 번호로 있어요. 이어서 적을까요?'}]})
        past = [f"상태: {dedup['status']}" if dedup.get('status') else '',
                f"마지막 상담: {dedup['last']}" if dedup.get('last') else '']
        past = [p for p in past if p]
        if past:      # 업그레이드 3 — 같은 고객인지 판단하게 지난 기록 한 줄
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text':
                           _esc(' · '.join(past))}]})
        blocks.append(_input(f"{B_DEDUP}:{dedup.get('lead_no')}", '같은 번호 리드', _radio(
            [(f"{dedup.get('lead_no')}에 이어서 적기", DEDUP_MERGE), ('새 리드로 등록', DEDUP_NEW)],
            vals.get('dedup', ''))))
    if kind == 'phone':
        blocks.append(_input(B_EMAIL, '이메일', _text(vals.get('email', ''), max_len=100), optional=True))
    shown = shown_fields(kind, vals)
    if 'addr' in shown:
        # 슬랙은 같은 block_id 면 사람이 적은 글을 그대로 두고 initial_value 를 무시한다 →
        # 후보를 골라 주소를 바꿨으면(addr_rev) 칸 id 를 바꿔 바뀐 주소가 보이게
        bid_addr = f"{B_ADDR}:{meta['addr_rev']}" if meta.get('addr_rev') else B_ADDR
        blocks.append(_input(bid_addr, '방문 주소', _text(vals.get('addr', ''), multiline=True, max_len=500),
                             optional=True, hint='둘째 줄부터는 특이사항으로 옮겨 적어요.'))
        cands = meta.get('addr_cands') or []
        if cands:     # 업그레이드 2 — 도로명주소 후보 확인. 안 고르면 적은 대로(막지 않음)
            ask = '이 주소가 맞나요?' if len(cands) == 1 else '주소 후보가 여럿이에요. 맞는 주소를 골라 주세요.'
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': f':round_pushpin: {ask}'}]})
            opts = [(_cand_label(c), f'c{i}') for i, c in enumerate(cands)] + [('적은 대로 저장', ADDR_RAW)]
            blocks.append(_input(f"{B_ADDRPICK}:{meta.get('addr_for', '')}", '도로명주소', _radio(opts, vals.get('addrpick', '')),
                                 optional=True, hint='고르지 않으면 적은 주소 그대로 저장해요.'))
        elif meta.get('addr_warn'):
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text':
                           ':warning: 주소를 지도에서 찾지 못했어요. 맞으면 [등록]을 한 번 더 눌러 주세요. '
                           '적은 주소는 그대로 저장해요.'}]})
    if 'start' in shown:
        sb = _input(B_START, '방문 시작일', _date(vals.get('start', '')), optional=not needs_visit_date(kind, vals))
        sb['dispatch_action'] = True     # 고르면 담당자 그날 일정 알림(업그레이드 4)
        blocks.append(sb)
    if 'end' in shown:
        blocks.append(_input(B_END, '방문 종료일', _date(vals.get('end', '')), optional=True,
                             hint='하루만 방문하면 비워 두세요.'))
    if 'time' in shown:
        tp = {'type': 'timepicker', 'action_id': A, 'placeholder': _plain('시각 고르기')}
        if re.fullmatch(r'\d{2}:\d{2}', vals.get('time', '') or ''):
            tp['initial_time'] = vals['time']
        blocks.append(_input(B_TIME, '방문 시각', tp, optional=True, hint='정해지지 않았으면 비워 두세요.'))
    blocks.append(_input(B_CONSULT, '상담 내용', _text(vals.get('consult', ''), multiline=True, max_len=2000),
                         optional=True, hint='요청 사항은 여기에 적어 주세요.'))
    blocks.append(_input(B_KEYWORD, '키워드', _text(vals.get('keyword', ''), max_len=100), optional=True))
    if kind == 'visit':
        blocks.append(_input(B_SELF, '본인 방문 여부', _radio([(o, o) for o in SELF_VISIT], vals.get('self', '')),
                             optional=True))
    staff = staff_names() if 'assignee' in shown else []
    if not staff and vals.get('assignee'):
        logger.warning(f'{_LOG} 직원 목록을 못 읽음 — 고른 담당자({vals["assignee"]})만 남겨 둠')
        staff = [vals['assignee']]       # 값 있는 칸은 말없이 사라지지 않게
    if staff:
        asg = _input(B_ASSIGNEE, '방문 담당자', _select(staff, vals.get('assignee', ''), '직원 고르기'), optional=True)
        asg['dispatch_action'] = True    # 고르면 그날 일정 알림(업그레이드 4)
        blocks.append(asg)
        if meta.get('sched'):
            blocks.append({'type': 'context', 'elements': [{'type': 'mrkdwn', 'text': _esc(meta['sched'])}]})
    return {
        'type': 'modal', 'callback_id': KINDS[kind], 'notify_on_close': True,
        'title': _plain(title), 'submit': _plain('등록'), 'close': _plain('취소'),
        'private_metadata': meta_json(meta),
        'blocks': blocks,
    }


# ── 등록 결과 창 (업그레이드 6) ─────────────────────────────────────────────
_CARD_CHANNEL = {'phone': '#온라인_문의', 'visit': '#방문_일정'}


def _note_view(kind: str, text: str, done: bool) -> dict:
    title = '전화 문의 등록' if kind == 'phone' else '방문 요청 등록'
    return {
        'type': 'modal', 'callback_id': KINDS[kind], 'notify_on_close': True,
        'title': _plain(title), 'close': _plain('닫기'),
        # done: 단계는 제출 때 이미 끝냈다 — 닫힘에서 다시 끝내지 않게
        'private_metadata': json.dumps({'kind': kind, 'done': 1, 'final': int(done)}),
        'blocks': [{'type': 'section', 'text': {'type': 'mrkdwn', 'text': text}}],
    }


def progress_view(kind: str) -> dict:
    return _note_view(kind, ':hourglass_flowing_sand: 등록하는 중이에요. 창을 닫아도 등록은 이어서 돼요.', False)


def result_view(kind: str, res: Dict[str, Any], link: str = '') -> dict:
    """제출 뒤 결과 — 번호·카드 바로가기. 번호를 못 찾았으면 카드에서 확인하라고."""
    if not res.get('ok'):
        # DM 이 실패했을 수도 있어 적은 내용을 창에 직접 보여 준다(입력 창은 이미 바뀌어 남아 있지 않음)
        body = (res.get('vals_text') or '').split(chr(10), 1)
        text = ':warning: 시트에 저장하지 못했어요. 아래 내용으로 다시 등록해 주세요.'
        if len(body) > 1 and body[1].strip():
            text += chr(10) + body[1].strip()[:2500]
    elif res.get('lead_no'):
        ln = _esc(res['lead_no'])
        text = (f':white_check_mark: {ln}에 이어서 적었어요.' if res.get('merged')
                else f':white_check_mark: {ln}로 등록했어요.')
        if link:
            text += chr(10) + f'<{link}|카드 보기>'
    else:
        text = (':white_check_mark: 등록했어요. 리드 번호는 잠시 뒤 '
                f'{_CARD_CHANNEL[kind]} 카드에서 확인해 주세요.')
    return _note_view(kind, text, True)


META_MAX = 2900     # 슬랙 private_metadata 3000자 — 문자열을 자르면 JSON 이 깨져 제출이 영영 막힌다


def meta_json(meta: dict) -> str:
    """길면 덜 중요한 것부터 줄인다(지난 기록·일정 알림 → 후보 수 → 같은 번호 리드 글). 그래도 길면 ERROR."""
    m = json.loads(json.dumps(meta, ensure_ascii=False))
    out = json.dumps(m, ensure_ascii=False)
    steps = (
        lambda: (m.get('dedup') or {}).pop('last', None),
        lambda: m.pop('sched', None),
        lambda: m.__setitem__('addr_cands', (m.get('addr_cands') or [])[:3]) if m.get('addr_cands') else None,
        lambda: m.get('dedup') and m['dedup'].update(name=str(m['dedup'].get('name', ''))[:40],
                                                     address=str(m['dedup'].get('address', ''))[:60]),
    )
    for step in steps:
        if len(out) <= META_MAX:
            break
        step()
        out = json.dumps(m, ensure_ascii=False)
    if len(out) > META_MAX:
        logger.error(f'{_LOG} 창 메타데이터가 너무 김({len(out)}자) — 같은 번호·후보 안내를 뺌')
        for k in ('addr_cands', 'dedup', 'sched'):
            m.pop(k, None)
        out = json.dumps(m, ensure_ascii=False)
    return out


def _esc(s: str) -> str:
    return str(s or '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def read_values(view: dict) -> Dict[str, str]:
    """창 state → {status, kind, name, phone, email, addr, start, end, consult, keyword, self, assignee, dedup}."""
    st = ((view or {}).get('state') or {}).get('values') or {}
    keys = {B_PARTNER: 'partner', B_STATUS: 'status', B_KIND: 'kind', B_NAME: 'name', B_PHONE: 'phone', B_EMAIL: 'email',
            B_ADDR: 'addr', B_START: 'start', B_END: 'end', B_CONSULT: 'consult', B_KEYWORD: 'keyword',
            B_SELF: 'self', B_ASSIGNEE: 'assignee', B_DEDUP: 'dedup', B_TIME: 'time'}
    for bid in list(st):          # 같은 번호 칸은 후보마다 block_id 가 다르다(le_dedup:L-xxxxx)
        if bid.startswith(B_DEDUP + ':'):
            keys[bid] = 'dedup'
        elif bid.startswith(B_ADDRPICK + ':'):
            keys[bid] = 'addrpick'
        elif bid.startswith(B_ADDR + ':'):    # 후보를 골라 주소를 바꾼 뒤엔 칸 id 가 바뀐다(아래 entry_view)
            keys[bid] = 'addr'

    out: Dict[str, str] = {'dedup': ''}
    for bid, key in keys.items():
        blk = st.get(bid) or {}
        el = blk.get(A) or blk.get(A_PARTNER) or {}
        v = el.get('value')
        if v is None and el.get('selected_option'):
            v = el['selected_option'].get('value')
        if v is None:
            v = el.get('selected_date')
        if v is None:
            v = el.get('selected_time')
        if key in ('dedup', 'addrpick') and not v:
            continue
        out[key] = (v or '').strip() if isinstance(v, str) else ''
    return out


def phone_digits(phone: str) -> str:
    return re.sub(r'[^0-9]', '', phone or '')


# ── 미리 확인(주소 변환·같은 번호) ───────────────────────────────────────
def resolve_addr_level(addr: str) -> Tuple[str, str]:
    """(변환 결과, 레벨). 보정과 같은 resolve_address. 첫 줄만(둘째 줄부터는 특이사항)."""
    first = next((ln.strip() for ln in re.split(r'\r?\n', addr or '') if ln.strip()), '')
    if not first:
        return '', ''
    from dashboard.services import address_resolver as _ar
    from dashboard.services import lead_helpers as _lh
    rx = _lh.extract_korean_address(first)
    norm, level = _ar.resolve_address(first, rx[0] if rx else None, rx[1] if rx else '')
    return norm or '', level or ''


def find_merge_candidate(phone: str, main_df=None) -> Optional[dict]:
    """보정이 자동으로 합칠 기존 리드 — 같은 번호·90일 안·방문 완료/공사 확정 아님 (lead_sync 와 같은 기준)."""
    from dashboard.services.lead_helpers import consult_visit_done
    from dashboard.services.lead_sync import _find_existing_lead_by_phone
    if main_df is None:
        from dashboard.services.lead_service import load_leads_data
        main_df = load_leads_data()            # 캐시 — 제출 3초 안이라 강제 새로 읽기 안 함
    if main_df is None or getattr(main_df, 'empty', True) or not phone:
        return None
    hit = _find_existing_lead_by_phone(main_df, phone, within_days=90)
    if not hit:
        return None
    lead_no, sheet_row = hit
    r = main_df.loc[sheet_row - 2]
    status = str(r.get('상태', '') or '').strip()
    if status in ('공사 확정', '방문 완료') or consult_visit_done(r.get('상담 내용')):
        return None
    return {'lead_no': lead_no, 'name': str(r.get('고객명', '') or '').strip(),
            'address': str(r.get('방문 주소', '') or '').strip()[:120],
            'status': status[:20], 'last': last_consult_line(r.get('상담 내용')),   # 업그레이드 3 — 지난 기록
            'phone': phone_digits(phone)}     # 물은 뒤 번호를 고치면 다시 조회하려고


def last_consult_line(text, limit: int = 80) -> str:
    """상담 내용 마지막 줄(빈 줄·'-' 빼고). 길면 자름."""
    lines = [ln.strip() for ln in str(text or '').splitlines() if ln.strip() and ln.strip() != '-']
    if not lines:
        return ''
    ln = lines[-1]
    return ln if len(ln) <= limit else ln[:limit - 1] + '…'


def _first_line(addr: str) -> str:
    return next((ln.strip() for ln in (addr or '').splitlines() if ln.strip()), '')


def address_candidates(addr: str, limit: int = 5) -> List[str]:
    """행안부 도로명주소 후보 (업그레이드 2). 검색어 = 첫 줄의 '앞부분 + 도로명 번지'(시·구를 적었으면 그 안에서만).
    도로명 번지가 없으면 [] — 묻지 않는다. 일시 장애는 _juso_search 가 () 로 돌려준다(묻지 않음)."""
    from dashboard.services import address_resolver as _ar
    first = _first_line(addr)
    m = _ar._ROAD_PATTERN.search(first)
    if not m:
        return []
    out: List[str] = []
    try:
        found = _ar._juso_search_cached(first[:m.end()].strip()[:80])
        if not found:
            found = _building_fallback(first, m)
    except _ar._JusoTransientError:
        logger.warning(f'{_LOG} 도로명주소 검색 일시 장애 — 후보 묻기 건너뜀')
        return []
    if not found and not _ar._juso_key():
        logger.warning(f'{_LOG} 도로명주소 키(JUSO_CONFM_KEY) 없음 — 후보 묻기 건너뜀')
    for road, _jibun, _bd in found:
        road = (road or '').strip()
        if road and road not in out:
            out.append(road)
    return out[:limit]


_BLD_GENERIC = {'아파트', '빌딩', '상가', '오피스텔', '타워', '건물', '단지', '지하', '근처', '앞'}


def _building_fallback(first: str, m) -> tuple:
    """번지로 못 찾으면 번지 뒤에 적은 건물명으로 다시 찾고, 같은 도로명인 것만 후보로 (12-03 L-04761:
    '하늘별빛로 83 영종한라비발디 아파트' — 83 은 없는 번지, 한라비발디는 86). 숫자 든 말(층·호)과
    '아파트' 같은 일반 낱말은 건물명으로 쓰지 않는다. 일시 장애는 호출부가 받는다."""
    from dashboard.services import address_resolver as _ar
    road_name = re.sub(r'\s+\d+(?:-\d+)?$', '', m.group(1)).replace(' ', '')
    words = [w for w in re.split(r'[\s,()/]+', first[m.end():])
             if len(w) >= 3 and not re.search(r'\d', w) and w not in _BLD_GENERIC]
    for w in words[:2]:
        hits = tuple(r for r in _ar._juso_search_cached(w[:40])
                     if road_name and road_name in (r[0] or '').replace(' ', ''))
        if hits:
            logger.info(f'{_LOG} 번지로 못 찾아 건물명 "{w}"로 후보 찾음 ({len(hits)}건)')
            return hits
    return ()


def _cand_label(road: str) -> str:
    try:
        from dashboard.services.address_resolver import normalize_display
        return normalize_display(road) or road
    except Exception:
        return road


def apply_addr_pick(vals: Dict[str, str], meta: dict) -> bool:
    """고른 후보로 첫 줄의 '앞부분 + 도로명 번지'를 바꾼다. 번지 뒤(건물명·층·호)와 둘째 줄부터(특이사항)는
    적은 그대로 둔다. 한 줄로 두는 까닭: 합치기 경로(_normalize_merged_visit_address)는 여러 줄 주소를
    변환하지 않아 '적은 주소:' 같은 줄을 붙이면 풀네임이 시트에 남는다. 후보는 normalize_display 로 줄여 넣는다.
    적은 원래 줄은 로그에 남긴다. 바꿨으면 True."""
    pick = vals.pop('addrpick', '') or ''
    cands = meta.get('addr_cands') or []
    if not re.fullmatch(r'c\d', pick) or int(pick[1:]) >= len(cands):
        return False
    road = cands[int(pick[1:])].strip()
    lines = (vals.get('addr') or '').splitlines()
    idx = next((i for i, ln in enumerate(lines) if ln.strip()), None)
    if idx is None or not road:
        return False
    first = lines[idx].strip()
    from dashboard.services import address_resolver as _ar
    m = _ar._ROAD_PATTERN.search(first)
    tail = first[m.end():].strip() if m else ''
    if '(' in road:                       # 후보에 법정동 괄호가 있으면 적은 쪽 맨 앞 괄호는 겹치므로 뺀다
        tail = re.sub(r'^\([^)]*\)\s*', '', tail)
    _no = lambda s: (re.search(r'(\d+(?:-\d+)?)\s*$', s) or [None, ''])[1]
    cm = _ar._ROAD_PATTERN.search(road)
    if m and cm and _no(m.group(1)) != _no(cm.group(1)):
        # 적은 번지와 다른 후보(건물명으로 찾은 후보 등) — 적은 건물명은 후보의 공식 건물명과 겹치거나
        # 틀린 것이므로 층·호처럼 숫자 든 말만 남긴다 (12-03 L-04761)
        tail = ' '.join(w for w in tail.split() if re.search(r'\d', w))
    # 도로명 앞에 적은 글 — 시·구·동처럼 후보에 이미 든 낱말은 빼고, 아닌 것('OO상가 1층')은 뒤에 남긴다
    head = first[:m.start()].strip() if m else ''
    keep = [t for t in head.split()
            if re.sub(r'(특별시|광역시|특별자치시|특별자치도|시|도|군|구|읍|면|동)$', '', t) not in road]
    # 후보(행안부 풀네임)는 시트 표기 규칙대로 줄여 넣는다 — 보정은 '방문 예약'만 주소를 다시 다듬으므로
    # 유선 상담 등은 고른 값이 그대로 시트에 남는다(12-03 L-04761 '서울특별시 … (태평로1가)').
    new_first = ' '.join(x for x in (_cand_label(road), tail, ' '.join(keep)) if x).strip()
    if new_first.replace(' ', '') == first.replace(' ', ''):
        return False
    lines[idx] = new_first
    vals['addr'] = chr(10).join(lines).strip()
    logger.info(f'{_LOG} 주소 후보 고름: "{first}" → "{new_first}"')
    return True


# ── 담당자 그날 일정 (업그레이드 4) — 알리기만, 막지 않음 ──────────────────────
def _names_in(cell) -> List[str]:
    return [n for n in re.split(r'[,/·\s@]+', str(cell or '')) if n]


def booked_visits(name: str, day, main_df=None) -> int:
    """그날 그 담당자에게 잡힌 방문 — 리드 캐시의 상태 '방문 예약' + 방문 예정일(범위 포함) + 영업 담당자."""
    from dashboard.services.visit_assignment_sync import _parse_visit_date_end, _parse_visit_date_start
    if main_df is None:
        from dashboard.services.lead_service import load_leads_data
        main_df = load_leads_data()
    if main_df is None or getattr(main_df, 'empty', True):
        raise RuntimeError('리드 데이터 없음')
    n = 0
    for _, r in main_df.iterrows():
        if str(r.get('상태', '') or '').strip() != VISIT_STATUS or name not in _names_in(r.get('영업 담당자')):
            continue
        st = _parse_visit_date_start(r.get('방문 예정일'))
        en = _parse_visit_date_end(r.get('방문 예정일')) or st
        if st and st <= day <= en:
            n += 1
    return n


def leave_on(name: str, day) -> str:
    """그날 휴가 — '연차'·'연차(신청 중)' 또는 ''."""
    from dashboard.services import leave as lv
    rows = lv.overlaps(name, day, day)
    if not rows:
        return ''
    r = rows[0]
    label = lv.type_label(r.get('ltype', ''), r.get('sub', '') or '')
    return label if r.get('status') == lv.APPROVED else f'{label}(신청 중)'


def assignee_day_note(name: str, day_str: str, timeout: float = CHECK_TIMEOUT) -> str:
    """'박정우 12/5(금): 휴가(연차) · 방문 예약 2건'. 조회가 늦거나 실패한 것은 빼고, 둘 다 안 되면 ''.
    실패는 경고 로그(조용히 삼키지 않음)."""
    if not name or not re.fullmatch(r'\d{4}-\d{2}-\d{2}', day_str or ''):
        return ''
    day = datetime.strptime(day_str, '%Y-%m-%d').date()
    futs = {'leave': _SCHED_POOL.submit(leave_on, name, day), 'visits': _SCHED_POOL.submit(booked_visits, name, day)}
    deadline = time.monotonic() + timeout
    got: Dict[str, Any] = {}
    for key, fut in futs.items():
        try:
            got[key] = fut.result(timeout=max(0.0, deadline - time.monotonic()))
        except Exception as exc:
            logger.warning(f'{_LOG} 담당자 일정({key}) 건너뜀 ({name} {day_str}): {type(exc).__name__}: {exc}')
    parts = []
    if got.get('leave'):
        parts.append(f":palm_tree: 휴가 {got['leave']}")
    if 'visits' in got:
        parts.append(f"방문 예약 {got['visits']}건" if got['visits'] else '잡힌 방문 없음')
    if not parts:
        return ''
    wd = '월화수목금토일'[day.weekday()]
    return f"{name} {day.month}/{day.day}({wd}): " + ' · '.join(parts)


# ── 거래처 고르기 (업그레이드 5, 12-03 부장님 가안: "새 프로젝트 등록하는 것처럼 자동완성") ─────────────
# 방문 요청이 '거래처'면 거래처 칸(목록 검색)과 담당자·현장 칸을 따로 받고, 시트 고객명엔 지금처럼 한 칸에 합쳐 쓴다.
# 12-03 대조(최근 거래처 요청 300건): 거래처 탭과 같음 78·거래처+담당자 23·없음 179 — 첫 요청 땐 탭에 없는
# 새 거래처가 많아 '새 거래처로 추가'를 늘 둔다.
_PARTNER_CACHE: Dict[str, Any] = {'at': 0.0, 'names': []}


def _pnorm(x: str) -> str:
    return re.sub(r'\s+', '', str(x or '')).lower()


def partner_names() -> List[str]:
    """거래처 고르기 목록 — 공사 기록의 거래처명(매니저가 부르는 이름, 공사 많은 순) 다음에 거래처 탭 상호
    (계산서만 끊은 곳, 법인 표기 뺀 이름). 겹치면 한 번만. 5분 캐시. 둘 다 못 읽으면 경고하고 [].
    (12-03 대조: 공사 기록 2,210 중 2,067 이 탭에 있음, 탭에만 있는 곳은 계산서 발행처)"""
    if time.time() - _PARTNER_CACHE['at'] < 300 and _PARTNER_CACHE['names']:
        return _PARTNER_CACHE['names']
    from dashboard.services.partner_names import is_partner_name, known_partner_names, short_name
    names: List[str] = []
    try:
        from dashboard.services.project_service import get_project_records
        names = known_partner_names(get_project_records(stale_ok=True) or [])
    except Exception as exc:
        logger.warning(f'{_LOG} 공사 기록 거래처명 읽기 실패: {exc}')
    try:
        import json as _json
        from dashboard.services.partner_status_sync import _INFO_MAP_KEY
        from dashboard.utils.redis_client import get_redis_client
        seen = {_pnorm(n) for n in names}
        for v in (get_redis_client().redis.hgetall(_INFO_MAP_KEY) or {}).values():
            try:
                nm = short_name(_json.loads(v.decode() if isinstance(v, bytes) else v).get('name', ''))
            except Exception:
                continue
            if nm and is_partner_name(nm) and _pnorm(nm) not in seen:
                seen.add(_pnorm(nm))
                names.append(nm)
    except Exception as exc:
        logger.warning(f'{_LOG} 거래처 탭 상호 읽기 실패: {exc}')
    if names:
        _PARTNER_CACHE.update(at=time.time(), names=names)
    else:
        logger.warning(f'{_LOG} 거래처 목록이 비었음 — 새 거래처로만 고를 수 있음')
    return names


def partner_options(query: str, names: Optional[List[str]] = None, limit: int = 99) -> List[dict]:
    """거래처 고르기 목록 — 새 프로젝트 창 거래처명·/공사확정 거래처명과 같은 규칙: 띄어쓰기 빼고 부분 검색,
    똑같은 이름이 없으면 맨 아래 '새 거래처로 추가: (적은 이름)'(맨 위면 습관대로 눌러 잘린 이름이 생김).
    목록을 못 읽어도 '새 거래처로 추가'는 늘 돌려준다 — 이름을 못 넣는 일이 없게."""
    from dashboard.services.partner_names import is_partner_name, short_name
    q = (query or '').strip()
    if not q:
        return []
    try:
        names = names if names is not None else partner_names()
    except Exception as exc:
        logger.warning(f'{_LOG} 거래처 목록 읽기 실패 — 새 거래처로만: {exc}')
        names = []
    qn = _pnorm(q)
    hits = [n for n in names if qn in _pnorm(n)]
    matched = ([n for n in hits if _pnorm(n).startswith(qn)] + [n for n in hits if not _pnorm(n).startswith(qn)])[:limit]   # 앞이 맞는 것 먼저
    out = [_opt(n[:75], n[:75]) for n in matched]
    new = short_name(q)[:75]
    if new and is_partner_name(new) and _pnorm(new) not in {_pnorm(n) for n in matched}:
        out.append(_opt(f'새 거래처로 추가: {new}'[:75], new))
    return out[:100]


def partner_flag(name: str) -> str:
    """거래처 탭(국세청 상태)에서 폐업·휴업이면 '폐업'·'휴업', 아니면 ''. 알리기만.
    10분마다 다시 만드는 Redis 캐시만 본다 — 시트를 통째로 읽으면 제출 시간(1.5초)을 늘 넘었다(12-03)."""
    from dashboard.services.partner_status_sync import lookup_partner_status_cached
    hit = lookup_partner_status_cached(name)
    if not hit or hit.get('ambiguous'):
        return ''
    return hit.get('label', '') or ''


_POOL = ThreadPoolExecutor(max_workers=8, thread_name_prefix='lead-entry-check')
# 담당자 일정 알림은 따로 — 빠르게 여러 번 골라도 제출 때 같은 번호 확인이 밀리지 않게
_SCHED_POOL = ThreadPoolExecutor(max_workers=2, thread_name_prefix='lead-entry-sched')


def run_checks(kind: str, vals: Dict[str, str], meta: dict,
               timeout: float = CHECK_TIMEOUT) -> Dict[str, Any]:
    """주소 변환·같은 번호 조회를 함께 돌리고 timeout 에 끊는다. 늦거나 실패한 것은 None(=묻지 않음·막지 않음).

    반환: {'addr_level': str|None, 'candidate': dict|None, 'addr_cands': list|None}
    """
    out: Dict[str, Any] = {'addr_level': None, 'candidate': None, 'addr_cands': None, 'partner_flag': None}
    futs = {}
    addr = vals.get('addr', '')
    if addr and meta.get('addr_ok') != addr_key(addr):
        futs['addr'] = _POOL.submit(resolve_addr_level, addr)
        futs['cands'] = _POOL.submit(address_candidates, addr)
    if kind == 'phone' and vals.get('phone') and not meta.get('dedup'):   # 번호를 고치면 호출자가 dedup 을 지움
        futs['cand'] = _POOL.submit(find_merge_candidate, vals['phone'])
    pt = vals.get('partner', '')
    if kind == 'visit' and pt and meta.get('pflag_ok') != addr_key(pt):
        futs['pflag'] = _POOL.submit(partner_flag, pt)
    deadline = time.monotonic() + timeout
    for key, fut in futs.items():
        try:
            res = fut.result(timeout=max(0.0, deadline - time.monotonic()))
        except Exception as exc:     # 시간 초과·카카오 오류·시트 오류 — 막지 않는다(보정이 지금처럼 처리)
            logger.warning(f'{_LOG} 미리 확인({key}) 건너뜀: {type(exc).__name__}: {exc}')
            continue
        if key == 'addr':
            out['addr_level'] = res[1]
        elif key == 'cands':
            out['addr_cands'] = res
        elif key == 'pflag':
            out['partner_flag'] = res
        else:
            out['candidate'] = res
    return out


# ── 시트 행·의도 키 ─────────────────────────────────────────────────────
def build_row(kind: str, vals: Dict[str, str], registrant: str, now: Optional[datetime] = None) -> Dict[str, str]:
    """지금 양식이 '스프레드시트에 추가'로 쓰던 것과 같은 모양의 행 — 리드 No 는 비워 보정이 발번."""
    from dashboard.services.lead_helpers import tidy_phone_for_sheet
    now = now or datetime.now()
    start, end = vals.get('start', ''), vals.get('end', '')
    visit_date = f'{start}~{end}' if start and end and end != start else start
    phone = vals.get('phone', '')
    return {
        '리드 No': '',
        '상담 시간': now.strftime('%Y.%m.%d. %H:%M'),
        '플랫폼': '전화' if kind == 'phone' else vals.get('kind', ''),
        '상태': vals.get('status', '') if kind == 'phone' else '방문 예약',
        '방문 예정일': visit_date,
        '고객 연락처': tidy_phone_for_sheet(phone) if phone else '',
        '이메일': vals.get('email', ''),
        '고객명': customer_name(kind, vals),
        '방문 주소': vals.get('addr', ''),          # 원본 그대로 — 변환·원본/변환 두 줄은 보정이 한다
        '문의 내용': '-' if kind == 'phone' else '',
        '상담 내용': consult_with_time(vals),
        '키워드': vals.get('keyword', ''),
        '온라인 상담자': registrant,
        '영업 담당자': vals.get('assignee', ''),
        '본인 방문 여부': vals.get('self', ''),
    }


def intent_key(phone: str, consult_time: str) -> str:
    return f"lead_entry_intent:{re.sub(r'[^0-9]', '', phone or '')}:{consult_time}"


def save_intent(rc, phone: str, consult_time: str, choice: str, target: str) -> bool:
    try:
        rc.set(intent_key(phone, consult_time), json.dumps({'choice': choice, 'target': target}), ex=INTENT_TTL)
        return True
    except Exception as exc:
        # '새 리드로'가 사라지면 보정이 기존 리드에 자동으로 합친다 — 관리자가 알게 ERROR
        logger.error(f'{_LOG} 같은 번호 선택({choice}→{target or "-"}) 저장 실패 — 보정이 자동으로 정함 '
                     f'(번호 {phone_digits(phone)[-4:]}): {exc}')
        return False


def read_intent(rc, phone: str, consult_time: str) -> Optional[dict]:
    """보정이 그 행을 처리할 때 읽는다. 없거나 Redis 실패면 None(지금 동작 그대로).

    지우지 않는다 — 그 행 처리가 중간에 실패해 다음 보정이 다시 잡아도 매니저 선택이 남아 있게(6시간 뒤 만료).
    키에 번호와 상담 시간(분)이 같이 있어 다른 행에 걸리지 않는다."""
    if rc is None or not phone or not consult_time:
        return None
    key = intent_key(phone, consult_time)
    try:
        raw = rc.get(key)
        if not raw:
            return None
        data = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
        return data if data.get('choice') in (DEDUP_MERGE, DEDUP_NEW) else None
    except Exception as exc:
        logger.warning(f'{_LOG} 같은 번호 선택 읽기 실패 — 자동으로 정함: {exc}')
        return None


def claim_submit(rc, view_id: str) -> bool:
    """같은 제출 두 번(슬랙 재전송·두 번 누름) 막기. Redis 가 안 되면 True(진행 — 보정의 중복 방어가 남음)."""
    if rc is None or not view_id:
        return True
    try:
        return bool(rc.set(f'lead_entry_submit:{view_id}', '1', nx=True, ex=SUBMIT_TTL))
    except Exception as exc:
        logger.warning(f'{_LOG} 중복 제출 확인 실패 — 진행: {exc}')
        return True


# 창에서 이미 주소를 물었으면(후보를 고름·'적은 대로'로 다시 누름) 보정이 카드 뒤에 보내는 '나에게만 표시'
# 주소 확인 메시지를 한 번 건너뛴다(12-03 운영 시험: 같은 안내가 두 번). 창이 묻지 못했으면(시간 초과·조회 실패)
# 표시가 없어 지금처럼 나간다. 옛 양식으로 들어온 행도 표시가 없어 그대로.
ADDR_ASKED_TTL = 30 * 60


def _addr_asked_key(addr: str) -> str:
    return f'lead_entry_addr_asked:{addr_key(addr)}'


def mark_addr_asked(rc, addr: str) -> None:
    if rc is None or not (addr or '').strip():
        return
    try:
        rc.set(_addr_asked_key(addr), '1', ex=ADDR_ASKED_TTL)
    except Exception as exc:
        logger.warning(f'{_LOG} 주소 물음 표시 실패 — 주소 확인 메시지가 한 번 더 갈 수 있음: {exc}')


def take_addr_asked(addr: str, rc=None) -> bool:
    """창에서 이 주소를 이미 물었나 — 한 번 쓰면 지운다. Redis 가 안 되면 False(메시지는 지금처럼 나감)."""
    if not (addr or '').strip():
        return False
    try:
        if rc is None:
            from dashboard.utils.redis_client import get_redis_client
            rc = get_redis_client().redis
        return bool(rc.delete(_addr_asked_key(addr)))
    except Exception as exc:
        logger.warning(f'{_LOG} 주소 물음 표시 읽기 실패 — 메시지 보냄: {exc}')
        return False


def append_row(row: Dict[str, str]) -> None:
    """시트 끝에 행 하나 — 실패하면 예외. lead_sync._append_leads_to_main_locked 와 같은 append 방식."""
    from dashboard.services.lead_helpers import sheet_safe_row
    from dashboard.services.lead_service import (
        LEAD_COLUMN_ORDER, LEAD_SHEET_LAST_COL, _get_sheet_config, get_sheets_manager,
    )
    cfg = _get_sheet_config()
    if not cfg:
        raise RuntimeError('ONLINE_LEADS_SHEET_ID 미설정')
    mgr = get_sheets_manager()
    res = mgr.service.spreadsheets().values().append(
        spreadsheetId=cfg['sheet_id'], range=f"'{cfg['sheet_name']}'!A1:{LEAD_SHEET_LAST_COL}1",
        valueInputOption='USER_ENTERED', insertDataOption='INSERT_ROWS',
        body={'values': [sheet_safe_row([row.get(c, '') for c in LEAD_COLUMN_ORDER])]},
    ).execute()
    upd = (res or {}).get('updates') or {}
    if not upd.get('updatedRange') or upd.get('updatedRows', 0) < 1:
        raise RuntimeError(f'시트 append 응답 이상: {res!r}')


def failure_dm_text(kind: str, vals: Dict[str, str]) -> str:
    """시트 쓰기가 끝내 실패했을 때 등록자에게 — 적은 내용 전체(원본을 버리지 않는다)."""
    title = '전화 문의' if kind == 'phone' else '방문 요청'
    lines = [f':warning: {title} 등록을 저장하지 못했어요. 아래 내용으로 다시 등록해 주세요.', '']
    labels = [('status', '상담 유형'), ('kind', '방문 유형'), ('partner', '거래처'), ('name', '고객명'), ('phone', '연락처'),
              ('email', '이메일'), ('addr', '방문 주소'), ('start', '방문 시작일'), ('end', '방문 종료일'),
              ('time', '방문 시각'), ('consult', '상담 내용'), ('keyword', '키워드'), ('self', '본인 방문 여부'), ('assignee', '방문 담당자')]
    for key, label in labels:
        if vals.get(key):
            lines.append(f'• {label}: {_esc(vals[key])}')
    return '\n'.join(lines)


def find_row(row: Dict[str, str]) -> Optional[Dict[str, str]]:
    """시트 끝 60행에서 같은 상담 시간·연락처 숫자·고객명·등록자 행 → {'리드 No': …}. 없으면 None.
    읽기 실패는 예외 그대로(호출자가 정함)."""
    from dashboard.services.lead_service import LEAD_COLUMN_MAPPING, _get_sheet_config, get_sheets_manager
    cfg = _get_sheet_config()
    mgr = get_sheets_manager()
    res = mgr.service.spreadsheets().values().get(
        spreadsheetId=cfg['sheet_id'], range=f"'{cfg['sheet_name']}'!A:M",
        valueRenderOption='FORMATTED_VALUE').execute()
    col = {k: ord(v) - ord('A') for k, v in LEAD_COLUMN_MAPPING.items() if len(v) == 1 and v <= 'M'}

    def cell(r, k):
        i = col[k]
        return str(r[i]).strip() if i < len(r) else ''
    want = (row['상담 시간'], phone_digits(row['고객 연락처']), row['고객명'].strip(), row['온라인 상담자'].strip())
    for r in reversed(((res or {}).get('values') or [])[-60:]):
        if (cell(r, '상담 시간'), phone_digits(cell(r, '고객 연락처')), cell(r, '고객명'),
                cell(r, '온라인 상담자')) == want:
            return {'리드 No': cell(r, '리드 No')}
    return None


def row_already_there(row: Dict[str, str]) -> bool:
    """append 응답이 애매하게 실패(502·시간 초과)했는데 사실은 붙었는지 — 다시 붙이기 전에 확인.

    같은 상담 시간·연락처 숫자·고객명·등록자이고 리드 No 가 빈(또는 이미 발번된) 행이 있으면 붙은 것으로 본다.
    읽기 실패면 False(다시 붙임 — 전화는 보정의 같은 번호 방어가 남음)."""
    try:
        return find_row(row) is not None
    except Exception as exc:
        logger.warning(f'{_LOG} 붙었는지 확인 실패 — 다시 붙임: {exc}')
        return False


def assigned_lead_no(row: Dict[str, str], vals: Dict[str, str], sleep=time.sleep, tries: int = 3,
                     wait: float = 3.0) -> str:
    """등록 결과 번호 (업그레이드 6). '이어서 적기'면 고른 리드, 아니면 보정이 발번한 그 행의 리드 No.
    보정이 아직 안 돌았으면(락·꺼짐) 잠깐 기다려 다시 본다. 그래도 없으면 ''(보정이 같은 번호에 스스로
    합쳐 행이 사라진 경우 포함 — 창엔 '카드에서 확인'으로)."""
    if vals.get('dedup') == DEDUP_MERGE and vals.get('dedup_target'):
        return vals['dedup_target']
    for i in range(tries):
        try:
            hit = find_row(row)
        except Exception as exc:
            logger.warning(f'{_LOG} 등록 번호 확인 실패({i + 1}/{tries}): {exc}')
            hit = None
        ln = (hit or {}).get('리드 No', '')
        if re.fullmatch(r'L-\d+', ln or ''):
            return ln
        if i < tries - 1:
            sleep(wait)
    return ''


def run_sync_now(retry_wait: float = 3.0) -> Dict[str, Any]:
    """보정 바로 부르기 — 스케줄러와 같은 안전장치(설정 꺼짐·Redis 다운이면 안 부름: 락·원자 발번이 없어
    같은 L번호가 날 수 있음). 다른 보정이 락을 잡고 있으면 retry_wait 뒤 한 번 더. 그래도 안 되면 10초 주기가 줍는다."""
    import os
    if os.getenv('PHONE_WORKFLOW_SYNC_ENABLED', 'false').lower() != 'true':
        logger.warning(f'{_LOG} PHONE_WORKFLOW_SYNC_ENABLED 꺼짐 — 보정을 바로 부르지 않음(행은 시트에 있음)')
        return {'skipped': 'disabled'}
    from dashboard.services.sync_scheduler import _redis_healthy
    if not _redis_healthy():
        logger.error(f'{_LOG} Redis 다운 — 보정을 바로 부르지 않음(복구 뒤 10초 주기가 처리)')
        return {'skipped': 'redis_down'}
    from dashboard.services.lead_sync import sync_workflow_phone_leads
    res = sync_workflow_phone_leads() or {}
    if res.get('skipped_locked'):
        time.sleep(retry_wait)
        res = sync_workflow_phone_leads() or {}
    return res


def _pending_key(view_id: str) -> str:
    return f'lead_entry_pending:{view_id}'


def save_pending(rc, view_id: str, kind: str, vals: Dict[str, str], uid: str) -> bool:
    """창을 닫기 전에 입력 전체를 남김 — 시트에 붙이기 전에 서버가 재시작돼도 원본이 남게."""
    if rc is None or not view_id:
        return False
    try:
        rc.set(_pending_key(view_id), json.dumps(
            {'kind': kind, 'vals': vals, 'uid': uid, 'ts': time.time()}, ensure_ascii=False), ex=PENDING_TTL)
        return True
    except Exception as exc:
        logger.warning(f'{_LOG} 입력 임시 보관 실패 ({view_id}) — 계속: {exc}')
        return False


def _drop_pending(rc, view_id: str) -> None:
    if rc is None:
        return
    try:
        rc.delete(_pending_key(view_id))
    except Exception as exc:
        logger.warning(f'{_LOG} 임시 보관 지우기 실패 ({view_id}): {exc}')


def _keep_failed(rc, view_id: str, payload: dict) -> None:
    if rc is None:
        logger.error(f'{_LOG} 실패 내용(보관할 곳 없음, {view_id}): {payload!r}')
        return
    try:
        rc.set(f'lead_entry_failed:{view_id}', json.dumps(payload, ensure_ascii=False), ex=FAILED_TTL)
    except Exception as exc:
        logger.error(f'{_LOG} 실패 내용 보관도 실패 ({view_id}): {exc} — 입력: {payload!r}')
    _drop_pending(rc, view_id)


def register_entry(kind: str, vals: Dict[str, str], uid: str, view_id: str,
                   dm=None, rc=None, sleep=time.sleep, registrant_fn=None, on_done=None) -> bool:
    """창을 닫은 뒤(백그라운드) — 의도 키 → 시트 행 → 보정. 시트 쓰기 실패면 Redis 보관 + 등록자 DM + ERROR.

    dm: callable(uid, text) — 등록자에게 DM. registrant_fn: callable(uid) → 등록자 이름(M열).
    on_done: callable({'ok': bool, 'lead_no': str, 'merged': bool}) — 창에 결과 보여 주기(업그레이드 6).
    반환: 시트에 행을 붙였나. 어떤 예외도 밖으로 내보내지 않는다(스레드에서 사라지지 않게 ERROR 로).
    """
    result = {'ok': False, 'lead_no': '', 'merged': False, 'appended': False,
              'vals_text': failure_dm_text(kind, vals)}
    try:
        # 번호 찾기(시트 읽기)는 결과를 보여 줄 곳이 있을 때만
        ok = _register_entry(kind, vals, uid, view_id, dm, rc, sleep, registrant_fn, result,
                             want_no=on_done is not None)
        result['ok'] = ok
        return ok
    except Exception as exc:
        if result.get('appended'):
            # 행은 이미 붙었다 — '저장 실패'로 알리면 직원이 다시 등록해 중복이 생긴다
            logger.error(f'{_LOG} 행을 붙인 뒤 처리 예외 ({kind}, {view_id}) — 등록은 됨, 보정 10초 주기가 이어 처리: '
                         f'{exc}', exc_info=True)
            result['ok'] = True
            return True
        logger.error(f'{_LOG} 등록 처리 예외 ({kind}, {uid}, {view_id}) — 입력 보관·DM 시도: {exc}', exc_info=True)
        _keep_failed(rc, view_id, {'kind': kind, 'vals': vals, 'uid': uid, 'error': str(exc)})
        if dm is not None:
            try:
                dm(uid, failure_dm_text(kind, vals))
            except Exception as exc2:
                logger.error(f'{_LOG} 실패 안내 DM 도 실패 ({uid}, {view_id}): {exc2}')
        return False
    finally:
        if on_done is not None:
            try:
                on_done(result)
            except Exception as exc:
                logger.warning(f'{_LOG} 등록 결과 창 알림 실패 ({view_id}): {exc}')


def _register_entry(kind, vals, uid, view_id, dm, rc, sleep, registrant_fn, result=None, want_no=False) -> bool:
    result = result if result is not None else {}
    registrant = ''
    if registrant_fn is not None:
        try:
            registrant = registrant_fn(uid) or ''
        except Exception as exc:
            logger.warning(f'{_LOG} 등록자 이름 조회 예외 ({uid}): {exc}')
    if not registrant:
        lvl = 'error' if '본인 방문 필수' in vals.get('self', '') else 'warning'
        getattr(logger, lvl)(f'{_LOG} 등록자 이름을 못 찾음 ({uid}) — 온라인 상담자 칸이 \'-\'로 들어감'
                             + (" · '본인 방문 필수' 담당자 자동 지정 안 됨" if lvl == 'error' else ''))
    row = build_row(kind, vals, registrant)
    if kind == 'phone' and vals.get('dedup'):
        if rc is None:
            logger.error(f'{_LOG} Redis 없음 — 같은 번호 선택({vals["dedup"]})을 넘기지 못함, 보정이 자동으로 정함')
        else:
            result['intent_saved'] = save_intent(rc, vals.get('phone', ''), row['상담 시간'], vals['dedup'],
                                                 vals.get('dedup_target', ''))
    last_exc = None
    for attempt in range(2):
        try:
            if attempt and row_already_there(row):
                logger.warning(f'{_LOG} 첫 시도 응답은 실패였지만 행은 붙어 있음 — 다시 붙이지 않음 ({view_id})')
            else:
                append_row(row)
            last_exc = None
            break
        except Exception as exc:
            last_exc = exc
            logger.warning(f'{_LOG} 시트 행 붙이기 실패({attempt + 1}/2, {view_id}): {exc}')
            if attempt == 0:
                sleep(2)
    if last_exc is not None:
        logger.error(f'{_LOG} 시트 저장 실패 — 입력은 lead_entry_failed:{view_id} 에 보관, 등록자에게 DM '
                     f'({kind}, {uid}): {last_exc}')
        _keep_failed(rc, view_id, {'kind': kind, 'vals': vals, 'registrant': registrant, 'uid': uid,
                                   'at': datetime.now().isoformat(timespec='seconds')})
        if dm is not None:
            try:
                dm(uid, failure_dm_text(kind, vals))
            except Exception as exc:
                logger.error(f'{_LOG} 실패 안내 DM 도 실패 ({uid}, {view_id}): {exc}')
        return False
    result['appended'] = True
    _drop_pending(rc, view_id)
    logger.info(f"{_LOG} 시트 행 추가 ({row['플랫폼']}/{row['상태']}, 등록자 {registrant or '-'}, {view_id})")
    synced = False
    try:
        res = run_sync_now()
        synced = not (res or {}).get('skipped')
        logger.info(f'{_LOG} 보정 바로 실행: {res}')
    except Exception as exc:
        logger.error(f'{_LOG} 보정 바로 실행 실패 — 10초 주기가 처리: {exc}', exc_info=True)
    if want_no:
        # '이어서 적었어요'는 선택이 저장됐고 보정이 실제로 돌았을 때만 — 아니면 번호를 시트에서 찾는다
        sure_merge = (vals.get('dedup') == DEDUP_MERGE and bool(vals.get('dedup_target'))
                      and result.get('intent_saved') and synced)
        result['merged'] = bool(sure_merge)
        result['lead_no'] = assigned_lead_no(row, vals if sure_merge else {**vals, 'dedup': ''}, sleep=sleep)
        if not result['lead_no']:
            logger.info(f'{_LOG} 등록 번호를 아직 못 찾음 — 창엔 카드에서 확인하라고 안내 ({view_id})')
    return True


def stale_pending_text(kind: str, vals: Dict[str, str]) -> str:
    title = '전화 문의' if kind == 'phone' else '방문 요청'
    body = failure_dm_text(kind, vals).split('\n', 1)[1]
    return (f':warning: 서버가 다시 시작되는 사이에 {title} 등록이 끊겼을 수 있어요. '
            f'카드가 올라오지 않았으면 아래 내용으로 다시 등록해 주세요.\n{body}')


def recover_stale_pending(rc, dm, now: Optional[float] = None) -> int:
    """창은 닫혔는데 시트에 못 붙인 채 남은 입력(재시작으로 스레드가 끊김) — 등록자에게 내용 DM + 실패 보관.

    다시 붙이지는 않는다: 붙인 직후·보관 지우기 전에 끊겼으면 두 번 등록된다. 매니저가 카드를 보고 판단."""
    if rc is None:
        return 0
    now = now or time.time()
    n = 0
    try:
        keys = list(rc.scan_iter(match='lead_entry_pending:*', count=200))
    except Exception as exc:
        logger.warning(f'{_LOG} 끊긴 등록 찾기 실패: {exc}')
        return 0
    for key in keys:
        k = key.decode() if isinstance(key, bytes) else key
        try:
            raw = rc.get(k)
            if not raw:
                continue
            data = json.loads(raw.decode() if isinstance(raw, bytes) else raw)
            if now - float(data.get('ts') or 0) < PENDING_STALE_SEC:
                continue
            view_id = k.split(':', 1)[1]
            logger.error(f'{_LOG} 재시작으로 끊긴 등록 ({view_id}, {data.get("uid")}) — 등록자에게 내용 DM')
            _keep_failed(rc, view_id, data)
            if dm is not None:
                dm(data.get('uid', ''), stale_pending_text(data.get('kind', 'phone'), data.get('vals') or {}))
            n += 1
        except Exception as exc:
            logger.error(f'{_LOG} 끊긴 등록 처리 실패 ({k}): {exc}')
    return n


def start_background(*args, **kwargs) -> threading.Thread:
    t = threading.Thread(target=register_entry, args=args, kwargs=kwargs, daemon=True)
    t.start()
    return t
