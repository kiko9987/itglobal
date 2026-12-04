"""리드 등록 창 — 워크플로 사용자 지정 단계 「전화 문의 등록 열기」·「방문 요청 등록 열기」 (2026-12-03).

창 모양·검사·시트 행은 services/lead_entry.py. 이 파일은 슬랙 쪽(단계 → 창 열기, 제출 검사, 닫힘)만.
12-03 부장님 결정(B안): 새 앱을 만들지 않고 버튼이 있는 채널의 기존 봇에 붙인다 —
  전화 문의 → 온라인 문의 알림 봇(메인, /slack/events), 방문 요청 → 방문 일정 알림 봇(/slack/visit-events).
  각 앱 설정에 넣을 부분: docs/slack_lead_entry_manifest.yml

제출 3초 안 순서: 칸 검사(errors) → 주소 변환·같은 번호 조회를 함께 1.8초까지(늦으면 막지 않음)
→ 같은 번호면 묻고, 주소를 못 찾으면 한 번 알림(update) → 같은 제출 두 번 막기 → '등록하는 중' 창
→ 백그라운드로 시트 행·보정 → 결과 창(번호·카드) → 단계 끝내기.
"""
from __future__ import annotations

import json
import os
import re
import threading

from dashboard.services import lead_entry as le
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)
_LOG = '[SLACK/리드 등록]'

_FN_KIND = {le.FN_PHONE: 'phone', le.FN_VISIT: 'visit'}
_OPEN_FAIL = '창을 열지 못했어요. 잠시 뒤 다시 눌러 주세요.'


def _redis():
    try:
        from dashboard.utils.redis_client import get_redis_client
        return get_redis_client().redis
    except Exception as exc:
        logger.warning(f'{_LOG} Redis 연결 실패: {exc}')
        return None


def _registrant(uid: str) -> str:
    """등록자(M열) — 누른 사람의 인사카드 이름. '@' 없는 실명."""
    try:
        from dashboard.services import hr
        p = hr.find_by_slack(uid)
        return (p or {}).get('name', '') or ''
    except Exception as exc:
        logger.warning(f'{_LOG} 등록자 이름 조회 실패 ({uid}): {exc}')
        return ''


def _staff_denied(uid: str):
    from dashboard.blueprints.slack_bot import _slack_staff_denied
    return _slack_staff_denied(uid, '리드 등록')


def open_step(kind: str, body: dict, inputs: dict, fail, web_client_cls=None) -> bool:
    """워크플로 단계 → 창 열기. 여기서 단계를 끝내지 않는다(끝내면 슬랙이 창 제출을 막음) —
    닫힘(view_closed)·제출 성공 때 끝낸다. 실패하면 fail() 로 누른 사람이 알게."""
    if web_client_cls is None:
        from slack_sdk import WebClient as web_client_cls
    inter = (inputs or {}).get('interactivity') or {}
    pointer = inter.get('interactivity_pointer', '')
    uid = (inter.get('interactor') or {}).get('id', '')
    token = (body.get('event') or {}).get('bot_access_token', '')
    try:
        client = web_client_cls(token=token)
        deny = _staff_denied(uid)
        if deny:
            from dashboard.blueprints.slack_bot import _locked_modal
            client.views_open(interactivity_pointer=pointer, view=_locked_modal(deny))
            # 직원 확인 자체가 실패한 경우('직원 확인에 실패했어요')도 그 문구 그대로 — 권한 없음으로 가리지 않게
            fail(error=re.sub(r'^:[a-z_]+:\s*', '', deny))
            return False
        client.views_open(interactivity_pointer=pointer, view=le.entry_view(kind))
        logger.info(f'{_LOG} 창 열림 ({kind}, {uid})')
        return True
    except Exception as exc:
        if 'token_revoked' in str(exc):
            # 슬랙이 그 실행의 단계 토큰을 이미 거둬 감(연달아 누름 등) — 다시 누르면 열린다.
            # 실패 알리기도 같은 토큰이라 안 되므로 경고만 남김 (12-04 14:30 한 번, 2초 뒤 다시 눌러 등록됨)
            logger.warning(f'{_LOG} 창 열기 못 함 — 단계 토큰이 이미 취소됨 ({kind}, {uid})')
            return False
        logger.error(f'{_LOG} 워크플로 단계 창 열기 실패 ({kind}, {uid}): {exc}', exc_info=True)
        try:
            fail(error=_OPEN_FAIL)
        except Exception as exc2:
            logger.error(f'{_LOG} 단계 실패 알리기도 실패: {exc2}')
        return False


def _complete(body) -> None:
    """워크플로 단계 끝내기 — 실패해도 등록엔 영향 없음(실행이 열린 채 남을 뿐)."""
    try:
        from dashboard.blueprints.slack_eapproval import _complete_step
        _complete_step(body)
    except Exception as exc:
        logger.warning(f'{_LOG} 워크플로 단계 끝내기 실패: {exc}')


# 단계를 맡은 봇 — 실패 안내 DM 도 그 봇 토큰으로(창 제출의 client 는 단계 전용 토큰이라 단계가 끝나면 못 씀)
_TOKEN_ENV = {'phone': 'SLACK_BOT_TOKEN', 'visit': 'SLACK_VISIT_BOT_TOKEN'}


def _dm_with(token_env: str):
    def _send(to: str, text: str) -> None:
        _dm(to, text, token_env)
    return _send


def _dm(to: str, text: str, token_env: str = 'SLACK_BOT_TOKEN') -> None:
    """등록자 DM — 그 단계를 맡은 봇의 자체 토큰으로."""
    from slack_sdk import WebClient
    token = os.getenv(token_env, '').strip()
    if not token or not to:
        raise RuntimeError(f'{token_env} 또는 받는 사람 없음')
    wc = WebClient(token=token)
    ch = wc.conversations_open(users=to)['channel']['id']
    wc.chat_postMessage(channel=ch, text=text)


# 등록 결과 카드 — 전화 문의는 #온라인_문의 카드, 방문 요청은 #방문_일정 카드 (PM 슬랙 바로가기와 같은 키)
_CARD_KEYS = {'phone': ('lead_card_msg', 'visit_notice_msg'), 'visit': ('visit_notice_msg',)}


def _s(v) -> str:
    return v.decode('utf-8') if isinstance(v, bytes) else (v or '')


def card_link(kind: str, lead_no: str, rc=None, wait: float = 8.0, sleep=None) -> str:
    """카드 바로가기 — 보정이 카드를 올리며 남긴 'channel|ts' 를 잠깐 기다려 permalink 로. 못 찾으면 ''."""
    import time
    sleep = sleep or time.sleep
    rc = rc if rc is not None else _redis()
    if rc is None or not lead_no:
        return ''
    loc = ''
    for i in range(int(wait) + 1):
        for prefix in _CARD_KEYS[kind]:
            try:
                loc = _s(rc.get(f'{prefix}:{lead_no}'))
            except Exception as exc:
                logger.warning(f'{_LOG} 카드 위치 조회 실패 ({lead_no}): {exc}')
                return ''
            if '|' in loc:
                break
        if '|' in loc:
            break
        if i < int(wait):
            sleep(1)
    if '|' not in loc:
        logger.info(f'{_LOG} 카드 위치를 아직 못 찾음 ({lead_no}) — 번호만 보여 줌')
        return ''
    ch, ts = loc.split('|', 1)
    from slack_sdk import WebClient
    for env in (_TOKEN_ENV[kind], *[e for e in _TOKEN_ENV.values() if e != _TOKEN_ENV[kind]]):
        tok = os.getenv(env, '').strip()
        if not tok:
            continue
        try:
            link = WebClient(token=tok).chat_getPermalink(channel=ch, message_ts=ts).get('permalink', '')
        except Exception as exc:
            logger.info(f'{_LOG} 카드 바로가기 실패 ({env}, {lead_no}): {exc}')
            link = ''
        if link:
            return link
    return ''


_VIEW_GONE = ('not_found', 'view_not_found', 'invalid_view_id')


def _slack_error(exc) -> str:
    try:
        return str(exc.response.get('error', '') or '')
    except Exception:
        return ''


def show_result(kind: str, view_id: str, rc=None, link_fn=None, client=None, complete=None):
    """등록이 끝나면 창을 결과로 바꾸고 단계를 끝내는 on_done.

    단계를 결과 뒤에 끝내는 까닭: 단계로 연 창은 단계 토큰이 살아 있을 때 확실히 바꿀 수 있다(끝나면 토큰이
    사라짐). 먼저 단계 토큰(client)으로, 안 되면 그 봇 토큰으로. 창을 닫았으면 정보 로그, 그 밖의 실패는 경고."""
    def _done(res: dict) -> None:
        try:
            link = ''
            if res.get('ok') and res.get('lead_no'):
                try:
                    link = (link_fn or card_link)(kind, res['lead_no'], rc)
                except Exception as exc:
                    logger.warning(f'{_LOG} 카드 바로가기 실패 ({res.get("lead_no")}): {exc}')
            view = le.result_view(kind, res, link)
            clients = [c for c in (client,) if c is not None]
            tok = os.getenv(_TOKEN_ENV[kind], '').strip()
            if tok:
                from slack_sdk import WebClient
                clients.append(WebClient(token=tok))
            last = None
            for wc in clients:
                try:
                    wc.views_update(view_id=view_id, view=view)
                    last = None
                    break
                except Exception as exc:
                    last = exc
                    if _slack_error(exc) in _VIEW_GONE:
                        break
            if last is not None:
                if _slack_error(last) in _VIEW_GONE:
                    logger.info(f'{_LOG} 결과 창 바꾸기 못 함 — 창을 닫음 ({view_id})')
                else:
                    logger.warning(f'{_LOG} 결과 창 바꾸기 실패 ({view_id}): {last}')
            elif not clients:
                logger.warning(f'{_LOG} 결과 창을 바꿀 토큰 없음 ({_TOKEN_ENV[kind]})')
        finally:
            if complete is not None:
                complete()
    return _done


def recover_on_boot(delay: float = 90.0) -> None:
    """부팅 뒤 — 재시작으로 끊긴 등록(창은 닫혔는데 시트에 못 붙임)을 등록자에게 알림."""
    def _bg():
        import time
        time.sleep(delay)
        try:
            n = le.recover_stale_pending(_redis(), _dm_with('SLACK_BOT_TOKEN'))
            if n:
                logger.error(f'{_LOG} 재시작으로 끊긴 등록 {n}건 — 등록자에게 DM')
        except Exception as exc:
            logger.error(f'{_LOG} 끊긴 등록 점검 실패: {exc}', exc_info=True)
    threading.Thread(target=_bg, daemon=True, name='lead-entry-recover').start()


def handle_submit(ack, body, view, client=None, rc=None, start=None, checks=None, dm=None) -> str:
    """제출 처리. 반환값은 시험용 결과 이름(denied·errors·ask·dup·ok)."""
    meta = json.loads((view or {}).get('private_metadata') or '{}')
    kind = meta.get('kind') if meta.get('kind') in le.KINDS else 'phone'
    vals = le.read_values(view)
    uid = (body.get('user') or {}).get('id', '')

    # 방문 일정 봇엔 앱 전체 문지기가 없다(방문 카드 버튼은 현장 직원도 누름) — 이 창 제출만 직원 확인
    deny = _staff_denied(uid)
    if deny:
        from dashboard.blueprints.slack_bot import _locked_modal
        ack(response_action='update', view=_locked_modal(deny))
        return 'denied'

    # 같은 번호를 물은 뒤 연락처를 고쳤으면 옛 후보·선택을 버리고 다시 조회 — 다른 고객 리드에 합치지 않게
    if meta.get('dedup') and meta['dedup'].get('phone') != le.phone_digits(vals.get('phone', '')):
        logger.info(f"{_LOG} 같은 번호 질문 뒤 연락처 바뀜 — {meta['dedup'].get('lead_no')} 후보 버리고 다시 조회")
        meta.pop('dedup', None)
        vals['dedup'] = ''

    errs = le.validate(kind, vals)
    if errs:
        shown = {str(b.get('block_id', '')).split(':')[0] for b in (view or {}).get('blocks') or []}
        if all(k in shown for k in errs):
            ack(response_action='errors', errors=errs)
        else:
            # 안내를 달 칸이 창에 없음(다시 그리기가 늦었거나 실패) — 칸을 보이게 다시 그린다. 다시 누르면 안내가 붙음
            logger.warning(f'{_LOG} 안내할 칸이 창에 없음 {sorted(set(errs) - shown)} — 다시 그림')
            ack(response_action='update', view=le.entry_view(kind, vals, meta))
        return 'errors'

    # 주소 후보를 물은 뒤 — 같은 주소면 고른 것을 적용(안 골랐으면 적은 대로), 주소를 고쳤으면 다시 확인
    if meta.get('addr_cands'):
        if meta.get('addr_for') == le.addr_key(vals.get('addr', '')):
            if le.apply_addr_pick(vals, meta):
                meta['addr_rev'] = le.addr_key(vals['addr'])[:8]   # 다시 그릴 때 바뀐 주소가 보이게
            meta['addr_ok'] = le.addr_key(vals.get('addr', ''))      # 고른 주소·적은 주소는 다시 묻지 않음
        meta.pop('addr_cands', None)
        meta.pop('addr_for', None)
    vals.pop('addrpick', None)

    res = (checks or le.run_checks)(kind, vals, meta)
    ask = False
    cand = res.get('candidate')
    if cand and not meta.get('dedup'):
        meta['dedup'] = cand
        ask = True
    pflag = res.get('partner_flag')
    if pflag is not None and vals.get('partner'):
        meta['pflag_ok'] = le.addr_key(vals['partner'])          # 한 번만 알린다(맞으면 다시 누르면 통과)
        if pflag:
            meta['pflag'] = pflag
            ask = True
            logger.info(f"{_LOG} 거래처 {pflag} 알림 ({vals['partner']})")
        else:
            meta.pop('pflag', None)
    lvl = res.get('addr_level')
    acands = res.get('addr_cands') or []
    if vals.get('addr') and acands and (len(acands) >= 2 or lvl not in le.OK_ADDR_LEVELS):
        # 후보가 여럿이거나 지도(카카오)로 못 찾았는데 도로명주소에 있으면 — 창에서 고르게(업그레이드 2)
        meta['addr_cands'] = acands
        meta['addr_for'] = le.addr_key(vals['addr'])
        meta.pop('addr_warn', None)
        ask = True
    elif lvl is not None and lvl not in le.OK_ADDR_LEVELS and vals.get('addr'):
        meta['addr_ok'] = le.addr_key(vals['addr'])      # 같은 주소로 다시 누르면 통과
        meta['addr_warn'] = True
        ask = True
    elif lvl is not None:
        meta.pop('addr_warn', None)
    if ask:
        ack(response_action='update', view=le.entry_view(kind, vals, meta))
        logger.info(f"{_LOG} 다시 묻기 ({kind}, 같은 번호={bool(cand)}, 주소={lvl})")
        return 'ask'

    rc = rc if rc is not None else _redis()
    view_id = (view or {}).get('id', '')
    if not le.claim_submit(rc, view_id):
        logger.warning(f'{_LOG} 같은 제출 두 번 — 행을 붙이지 않음 ({view_id}, {uid})')
        ack(response_action='update', view=le.progress_view(kind))   # 첫 제출의 결과 창 바꾸기가 이어지게
        return 'dup'

    if meta.get('dedup') and vals.get('dedup'):
        vals['dedup_target'] = meta['dedup'].get('lead_no', '')
    if vals.get('addr') and meta.get('addr_ok') == le.addr_key(vals['addr']):
        le.mark_addr_asked(rc, vals['addr'])           # 창에서 이미 물음 — 카드 뒤 주소 확인 메시지는 건너뜀
    le.save_pending(rc, view_id, kind, vals, uid)      # 창을 바꾸기 전에 — 재시작돼도 원본이 남게
    ack(response_action='update', view=le.progress_view(kind))   # '등록하는 중' → 끝나면 번호·카드(업그레이드 6)
    # 백그라운드 먼저(단계 끝내기가 실패해도 등록은 진행). 등록자 이름 조회도 백그라운드에서(3초 안 줄이기)
    (start or le.start_background)(kind, vals, uid, view_id, dm=dm or _dm_with(_TOKEN_ENV[kind]), rc=rc,
                                   registrant_fn=_registrant,
                                   on_done=show_result(kind, view_id, rc=rc, client=client,
                                                       complete=lambda: _complete(body)))
    return 'ok'


def redraw(body, client, picked: dict | None = None, with_meta=None) -> bool:
    """창 안에서 고른 값에 맞춰 다시 그리기(views.update). 실패해도 창은 그대로 쓸 수 있다 — 칸만 안 바뀜.
    picked: {값 이름: 값} — 방금 고른 값(상태 값에 아직 안 들어온 경우 대비)."""
    view = body.get('view') or {}
    try:
        meta = json.loads(view.get('private_metadata') or '{}')
        kind = meta.get('kind') if meta.get('kind') in le.KINDS else 'phone'
        vals = le.read_values(view)
        vals.update({k: v for k, v in (picked or {}).items() if v is not None})
        if with_meta:
            with_meta(vals, meta)
        client.views_update(view_id=view.get('id', ''), hash=view.get('hash'),
                            view=le.entry_view(kind, vals, meta))
        return True
    except Exception as exc:
        # hash_conflict(두 번 빨리 고름)도 여기 — 다음 고르기에서 다시 맞춰진다
        logger.warning(f'{_LOG} 창 다시 그리기 실패 ({view.get("id", "")}): {exc}')
        return False


def _picked_value(body) -> str:
    act = ((body.get('actions') or [{}])[0]) or {}
    return ((act.get('selected_option') or {}).get('value')
            or act.get('selected_date') or act.get('value') or '')


def _warm_partners() -> None:
    """첫 검색이 3초를 넘지 않게 거래처 목록을 미리 읽어 둔다."""
    try:
        le.partner_names()
    except Exception as exc:
        logger.warning(f'{_LOG} 거래처 목록 미리 읽기 실패: {exc}')


def register_lead_entry_handlers(app, kinds=('phone', 'visit')) -> None:
    """kinds 의 단계만 이 앱에 붙인다 — 메인 봇은 ('phone',), 방문 일정 봇은 ('visit',)."""
    cbs = '|'.join(le.KINDS[k] for k in kinds)
    for fn_key, kind in _FN_KIND.items():
        if kind not in kinds:
            continue

        def _make(k):
            def _step(body, inputs, fail):
                open_step(k, body, inputs, fail)
            _step.__name__ = f'lead_entry_open_{k}'
            return _step
        app.function(fn_key)(_make(kind))

    if 'phone' in kinds:
        @app.action({'block_id': le.B_STATUS, 'action_id': le.A})
        def handle_status_pick(ack, body, client):
            """상담 유형을 고르면 방문 칸을 보이거나 감춤 (업그레이드 1)."""
            ack()
            redraw(body, client, {'status': _picked_value(body)})

    if 'visit' in kinds:
        @app.action({'block_id': le.B_KIND, 'action_id': le.A})
        def handle_kind_pick(ack, body, client):
            """방문 유형이 거래처면 거래처 고르기 칸을 보인다 (업그레이드 5)."""
            ack()
            redraw(body, client, {'kind': _picked_value(body)})

        @app.options(le.A_PARTNER)
        def handle_partner_options(ack, body):
            """거래처 검색 — 3초 안. 목록을 못 읽어도 '새 거래처로 추가'는 돌려준다."""
            try:
                ack(options=le.partner_options(body.get('value') or ''))
            except Exception as exc:
                logger.warning(f'{_LOG} 거래처 검색 실패: {exc}', exc_info=True)
                ack(options=[])

        threading.Thread(target=_warm_partners, daemon=True, name='lead-entry-partners').start()

    def _sched(vals, meta):
        note = le.assignee_day_note(vals.get('assignee', ''), vals.get('start', ''))
        if note:
            meta['sched'] = note
        else:
            meta.pop('sched', None)

    @app.action({'block_id': le.B_ASSIGNEE, 'action_id': le.A})
    def handle_assignee_pick(ack, body, client):
        """담당자를 고르면 그날 휴가·잡힌 방문 건수를 칸 아래에(업그레이드 4, 알리기만)."""
        ack()
        redraw(body, client, {'assignee': _picked_value(body)}, with_meta=_sched)

    @app.action({'block_id': le.B_START, 'action_id': le.A})
    def handle_start_pick(ack, body, client):
        ack()
        redraw(body, client, {'start': _picked_value(body)}, with_meta=_sched)

    @app.view(re.compile(f'^({cbs})$'))
    def handle_lead_entry_submit(ack, body, view, client):
        acked = []

        def _ack(*a, **k):
            acked.append(1)
            return ack(*a, **k)
        try:
            handle_submit(_ack, body, view, client=client)
        except Exception as exc:
            logger.error(f'{_LOG} 제출 처리 실패: {exc}', exc_info=True)
            if not acked:   # 아직 답 전이면 창에 남겨 다시 누를 수 있게(입력은 창에 그대로)
                ack(response_action='errors', errors={le.B_NAME: '등록 중 문제가 생겼어요. 잠시 뒤 다시 눌러 주세요.'})

    @app.view_closed(re.compile(f'^({cbs})$'))
    def handle_lead_entry_closed(ack, body):
        ack()
        try:
            done = json.loads(((body.get('view') or {}).get('private_metadata')) or '{}').get('done')
        except Exception:
            done = False
        if not done:          # 등록 중·결과 창은 제출 때 이미 단계를 끝냈다
            _complete(body)
