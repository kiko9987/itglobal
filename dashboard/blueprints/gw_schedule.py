"""그룹웨어 「일정」 화면(2026-11-29). 규칙은 services/gw_schedule.py.
사무실 직원만 — 현장·미화 세션은 groupware 문지기가 이 경로를 열어 두지 않는다(제목에 고객 현장명이 들어 있음).
"""
from datetime import date

from flask import Blueprint, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import _is_admin, _is_field, _me, _my_person, gw_page
from dashboard.services import gw_schedule as sc
from dashboard.services.project_state import is_cancelled
from dashboard.utils.logging_config import get_logger
import re

_FOLDER_ID = re.compile(r'^[A-Za-z0-9_-]{20,}$')    # itgfolder.js FOLDER_ID_RE 와 같게

logger = get_logger(__name__)

gw_schedule_bp = Blueprint('gw_schedule', __name__)


def _my_name() -> str:
    p = _my_person() or {}
    return (p.get('name') or (session.get('user') or {}).get('name') or '').strip()


def _my_emails() -> list:
    """내 메일들 — 회사 메일(구글 계정) 먼저, 그다음 로그인 메일. 새 일정은 이 순서로 첫 회사 계정에 만든다."""
    p = _my_person() or {}
    out = []
    for e in (p.get('work_email'), p.get('login_email'), _me()):
        e = (e or '').strip().lower()
        if e and e not in out:
            out.append(e)
    return out


def _day(v, default: date) -> date:
    if not v:
        return default
    try:
        return date.fromisoformat(str(v)[:10])
    except ValueError:
        raise ValueError('날짜는 YYYY-MM-DD 로 적어 주세요.')


@gw_schedule_bp.route('/schedule')
@gw_page
def page_schedule():
    if _is_field():
        return redirect('/leave')
    return render_template('gw/schedule.html', schedule_on=sc.enabled())


@gw_schedule_bp.route('/api/schedule', methods=['GET'])
@gw_page
def api_schedule():
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    today = date.today()
    try:
        start = _day(request.args.get('start'), today.replace(day=1))
        end = _day(request.args.get('end'), start)
        data = sc.range_view(start, end, _my_name(), force=request.args.get('force') == '1',
                             my_emails=_my_emails(), admin=_is_admin())
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[일정] 화면 자료 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.'}), 500
    # form: 만들기 창의 공사 칸·작업량을 이 서버가 받는다는 표시 — 재시작 전 서버엔 없어서 화면이 그 칸을 숨긴다(11-30)
    return jsonify({'success': True, **data, 'form': 4})   # 3 = 고른 공사의 일정 알림(/projects/<code>/events), 4 = 일정 창 시간대(작업량 저장이 half 를 받음, 12-05)


@gw_schedule_bp.route('/api/schedule/ver', methods=['GET'])
@gw_page
def api_schedule_ver():
    """일정이 저장됐나만 묻는 가벼운 물음 — 화면이 20초마다 물어 바뀌었으면 새로 받는다(구글은 읽지 않음).
    다른 사람의 저장·공사 등록 자동 일정이 5분 기다리지 않고 보이게(12-02 부장님 R4345-SJ)."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    return jsonify({'success': True, 'ver': sc.write_ver()})


@gw_schedule_bp.route('/api/home/schedule', methods=['GET'])
@gw_page
def api_home_schedule():
    """홈 '오늘 현장 일정' 칸."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 칸이에요.'}), 403
    try:
        return jsonify({'success': True, **sc.today_view(_my_name())})
    except Exception as e:
        logger.error(f'[일정] 홈 칸 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '오늘 일정을 불러오지 못했어요.'}), 500


# ── 만들기·고치기·지우기(11-29 부장님 '내 일정 + 관리자') — 권한 판단은 services 에서 구글 원본으로 ──
def _write(action: str, event_id: str = ''):
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    body = request.get_json(silent=True) or {}
    who = dict(actor=_me(), my_emails=_my_emails(), me=sc.my_initial(_my_name()), admin=_is_admin(),
               ip=request.remote_addr or '')
    # 작업량(11-30 부장님 '수동 일정 만들기에도 공수') — 고른 때만 온다. 제목의 작업량 자리만 바꾸거나 끝에 붙임(자동 일정과 같은 규칙)
    wl = None
    if action in ('create', 'edit') and 'workload' in body:
        from dashboard.services import auto_calendar as ac
        wl = ac.wl_norm(body.get('workload'))
        if wl is None:
            return jsonify({'success': False, 'message': '작업량을 다시 골라 주세요.'}), 400
        body['title'] = ac.with_workload(str(body.get('title') or ''), wl)
    # 공사 칸(11-30) — 만들기는 고른 공사, 고치기는 바꿨을 때만 'project' 가 온다('' = 빼기). 일정 저장 전에 코드를 확인
    proj = None
    if action in ('create', 'edit') and 'project' in body:
        proj = str(body.get('project') or '').strip()[:20]
        try:
            rec_ok = not proj or _project_rec(proj)
        except Exception as e:      # 공사 목록 자체를 못 읽음 — '공사를 찾지 못했어요'로 보이지 않게(11-30 점검)
            logger.error(f'[일정] 공사 확인 실패 {proj}: {type(e).__name__}: {e}')
            return jsonify({'success': False, 'message': '공사 목록을 불러오지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
        if not rec_ok:
            return jsonify({'success': False, 'message': f'{proj} 공사를 찾지 못했어요. 공사를 다시 골라 주세요.'}), 400
    # 공사 정보 네 줄은 메모 칸이 아니라 저장할 때 구글 설명에만 붙인다(11-30 부장님 — 만들기 창이 어수선).
    #   화면 메모 칸엔 직원 메모만 오므로, 이어진 공사가 있으면 그 네 줄을 다시 붙이고 공사를 뺐으면 뗀다
    if action in ('create', 'edit'):
        try:
            _attach_memo(action, event_id, body, proj)
        except Exception as e:      # 구글 설명의 공사 정보 줄은 services.update_event 가 지킴(11-30 점검)
            logger.warning(f'[일정] 공사 정보 붙이기 실패(구글의 공사 정보 줄은 그대로): {type(e).__name__}: {e}')
    try:
        if action == 'create':
            ev = sc.create_event(body, **who)
        elif action == 'edit':
            # drop_project = 공사 칸을 비움('project': '') — 이때만 구글 설명의 공사 정보 줄을 뗀다(11-30 점검)
            ev = sc.update_event(event_id, body, str(body.get('expect') or ''), **who,
                                 expect_sig=str(body.get('expect_sig') or '')[:3000], drop_project=proj == '')
        else:
            ev = sc.delete_event(event_id, str(body.get('expect') or ''), **who,
                                 expect_sig=str(body.get('expect_sig') or '')[:3000])
    except sc.ScheduleError as e:
        return jsonify({'success': False, 'message': str(e)}), e.status
    except Exception as e:
        logger.error(f'[일정] {action} 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    if action in ('create', 'edit') and ev:
        # 시공팀(crew)도 붙여 보냄 — 없으면 방금 넣은 팀장님이 다음 새로 고침까지 '대기'로 남고 겹침 경고·시공팀 거르기도 놓침(11-30 점검)
        ev = sc.with_crews([ev])[0][0]
    out = {'success': True, 'event': ev}
    if action == 'delete':
        # 지운 일정의 공사 연결도 '지워짐'으로 — 남아 있으면 이력에 잠깐 남아 보이고 자동 일정이 다시 안 만들어짐(11-30 실사용 시험)
        try:
            from dashboard.services import auto_calendar as ac
            ln = ac.link_by_event(event_id)
            if ln and ln['state'] == 'live':
                ac._update_link(event_id, state='deleted', reason='일정 화면에서 지움')
        except Exception as e:      # 이력에 남아 보이고 자동 일정이 안 만들어짐 — 경고가 아니라 오류로(밤 점검이 고침, 11-30 점검)
            logger.error(f'[일정] 지운 일정 연결 정리 실패 {event_id}: {type(e).__name__}: {e}', exc_info=True)
    if action == 'create' and ev and ev.get('id') and str(body.get('project_mode') or '') == 'none':
        # 공사와 관계없는 일정(11-30 부장님) — '캘린더에만 있는 일정' 질문·공사 짝짓기에서 뺀다. 못 적으면 질문에 한 번 뜰 뿐
        try:
            from dashboard.services import project_checks as pc
            pc.mark('ev|' + ev['id'], pc._fp(ev.get('title', ''), ev.get('start', ''), ev.get('end', '')), 'none', _me())
        except Exception as e:
            logger.error(f'[일정] 관계없는 일정 표시 실패 {ev.get("id")}: {type(e).__name__}: {e}', exc_info=True)
    if proj and ev and ev.get('id'):
        try:                          # 관계없음으로 만든 일정에 나중에 공사를 이으면 그 표시는 지움
            from dashboard.services import project_checks as pc
            if ev['id'] in pc.unrelated_events():
                pc.unmark('ev|' + ev['id'])
        except Exception as e:
            logger.warning(f'[일정] 관계없음 표시 지우기 실패 {ev.get("id")}: {type(e).__name__}: {e}')
    if proj is not None and ev:
        # 일정은 이미 저장됨 — 연결만 실패하면 그 사실을 알려 다시 잇게(조용히 넘기지 않음)
        from dashboard.services import auto_calendar as ac
        try:
            if proj:
                ac.staff_link(proj, ev, _me())
            elif action == 'edit':
                ac.staff_unlink(ev.get('id') or event_id, _me())
            out['project'] = proj
        except ValueError as e:
            out['link_error'] = str(e)
        except Exception as e:
            logger.error(f'[일정] 공사 연결 실패 {proj}: {type(e).__name__}: {e}', exc_info=True)
            out['link_error'] = '일정은 저장했는데 공사와 잇지 못했어요. 일정을 고쳐 공사를 다시 골라 주세요.'
    if action == 'edit' and ev and ev.get('id') and proj is None:
        try:
            from dashboard.services import auto_calendar as ac
            ln = ac.link_by_event(ev['id'])
            if ln and ln['state'] == 'live' and ln['origin'] != 'auto':      # 자동 일정은 '사람이 고침' 판단에 옛 값이 필요
                ac._update_link(ev['id'], written_title=ev.get('title', ''), written_start=ev.get('start', ''),
                                written_end=ev.get('end', ''), written_updated=ev.get('updated', ''))
        except Exception as e:      # 이력의 날짜·제목이 옛 값으로 남음 — 오류로(11-30 점검)
            logger.error(f'[일정] 고친 일정 연결 표 맞추기 실패 {event_id}: {type(e).__name__}: {e}', exc_info=True)
    if wl is not None and ev and ev.get('id'):
        # 공사와 이어진 일정이면 연결 표의 작업량도 같게(일정 창 작업량 버튼이 이 값을 보여 줌)
        try:
            from dashboard.services import auto_calendar as ac
            ln = ac.link_by_event(ev['id'])
            if ln and ln['state'] == 'live':
                ac._update_link(ev['id'], workload=wl)
        except Exception as e:      # 일정 창 작업량 버튼이 옛 값을 보임 — 오류로(11-30 점검)
            logger.error(f'[일정] 작업량 연결 표 반영 실패 {ev.get("id")}: {type(e).__name__}: {e}', exc_info=True)
    return jsonify(out)


def _attach_memo(action: str, event_id: str, body: dict, proj) -> None:
    from dashboard.services import auto_calendar as ac
    desc = str(body.get('desc') or '')
    code, auto = proj or '', False
    if proj is None and action == 'edit':
        ln = ac.link_by_event(event_id)
        if ln and ln['state'] == 'live':
            code, auto = ln['code'], ln['origin'] == 'auto'
    rec = _project_rec(code) if code else None
    if rec:
        body['desc'] = ac.with_memo(desc, rec, auto=auto)
    elif proj == '':
        body['desc'] = ac.strip_memo(desc)


def _project_rec(code: str):
    """공사 하나 — 받아 둔 목록에 없으면(방금 등록한 공사) 한 번 새로 읽는다."""
    from dashboard.services import project_checks as pc
    for refresh in (False, True):
        for r in pc.cached_records(refresh=refresh) or []:
            if str(r.get('프로젝트 코드') or '').strip() == code:
                return r
    return None


@gw_schedule_bp.route('/api/schedule/projects', methods=['GET'])
@gw_page
def api_schedule_projects():
    """일정 만들기·고치기 창의 '공사' 칸 — 코드·현장 주소·공사 내용·거래처·고객으로 찾기(11-30 부장님).
    최대 8개, 코드가 맞는 것 먼저 그다음 최근 공사. 금액은 보내지 않는다."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    q = re.sub(r'\s+', '', (request.args.get('q') or '')).lower()[:40]
    if not q:
        return jsonify({'success': True, 'projects': []})
    from dashboard.services import project_checks as pc
    from dashboard.services import auto_calendar as ac
    hits = []
    try:
        for refresh in (False, True):            # 받아 둔 목록에 없으면(방금 등록) 한 번 새로 읽기
            hits = find_projects(pc.cached_records(refresh=refresh) or [], q)
            if hits:
                break
    except pc.ChecksUnavailable as e:            # 목록을 못 읽음 — '찾은 공사 없음'으로 보이지 않게(11-30 점검)
        return jsonify({'success': False, 'message': str(e)}), 503
    out = []
    for r in hits[:8]:
        g = lambda k: '' if str(r.get(k) or '').strip() in ('', '-') else str(r.get(k)).strip()
        code = g('프로젝트 코드')
        out.append({'code': code, 'initial': code.split('-')[-1] if '-' in code else '',
                    'addr': g('현장 주소'), 'what': g('공사 내용'), 'client': g('거래처명') or g('사업자명'),
                    'contact': g('발주처 담당자'), 'start': g('공사 시작')[:10], 'end': g('공사 종료')[:10],
                    'cancel': is_cancelled(r),
                    # 제목 채우기 — 자동 일정과 같은 규칙에서 이니셜만 뺀 것(이니셜은 '담당' 칸이 붙임)
                    'text': ac.build_title('', g('시공자'), '', g('현장 주소'), g('공사 내용')),
                    'memo': ac.event_memo(r),       # 메모 칸 — 자동 일정과 같은 네 줄(11-30 부장님)
                    # 시공팀·할 일 칸 — 자동 일정 제목과 같은 조각(지역은 화면이 장소 주소에서 뽑음)
                    'crew': ac.crew_title(g('시공자')), 'todo': ac.work_text(g('공사 내용'))})
    return jsonify({'success': True, 'projects': out})


@gw_schedule_bp.route('/api/schedule/projects/<code>/events', methods=['GET'])
@gw_page
def api_project_events(code):
    """공사 칸에서 고른 공사에 이미 이어진 일정(11-30 부장님 '메인 일정이 이미 있다고 알려 주기').
    연결 표의 일정 중 캘린더에 아직 있는 것만(구글에서 지운 일정은 빼고). 캘린더를 못 읽으면 연결 표 그대로."""
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    from dashboard.services import auto_calendar as ac
    code = (code or '').strip()[:20]
    try:
        lns = ac.links(code)
    except Exception as e:
        # 빈 목록으로 답하면 '메인 일정이 이미 있어요' 알림이 사라져 메인 일정이 두 개 생김 — 못 읽었다고 알림(11-30 점검)
        logger.error(f'[일정] 공사 일정 읽기 실패 {code}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False,
                        'message': '이 공사에 이어진 일정을 확인하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 503
    # 점검으로 이은 일정(11-30 부장님) — 연결 기록에 없는 것만 더함. 못 읽으면 연결 기록만(알림 남김)
    try:
        from dashboard.services import project_checks as pc
        have = {ln['event_id'] for ln in lns}
        for m in pc.matches_for_code(code):
            if m['event_id'] in have:
                continue
            have.add(m['event_id'])
            lns.append({'event_id': m['event_id'], 'origin': 'checked', 'written_title': m['title'],
                        'written_start': m['start'], 'written_end': m['end'], 'updated_at': m['at'], 'created_at': m['at']})
    except Exception as e:
        logger.error(f'[일정] 점검으로 이은 일정 읽기 실패 {code}: {type(e).__name__}: {e}', exc_info=True)
    out = []
    from datetime import datetime, timedelta
    fresh = (datetime.now() - timedelta(minutes=15)).strftime('%Y-%m-%d %H:%M:%S')
    for ln in lns:
        ev = {'id': ln['event_id'], 'origin': ln['origin'], 'title': ln['written_title'],
              'start': ln['written_start'], 'end': ln['written_end'] or ln['written_start']}
        try:
            d0, d1 = date.fromisoformat(ev['start'][:10]), date.fromisoformat(ev['end'][:10])
            g = sc.google_events(d0, d1, stale_ok=True)
            now = None if g.get('error') else next((x for x in g['events'] if x.get('id') == ev['id']), None)
            if now is None and not g.get('error'):
                # 받아 둔 자료에 없음 — ①방금(15분 안) 이은 일정은 구글이 일정공유로 옮기는 중일 수 있어 그대로
                #   ②그 밖은 날짜를 옮겼을 수 있어 구글에 직접 물어봄 → 정말 없으면(지워짐) 뺌 (11-30 실사용 시험에서 찾음)
                if (ln.get('updated_at') or ln.get('created_at') or '') < fresh:
                    now = ac._get(ev['id'])
                    if now is None:
                        continue
            if now:
                ev.update(title=now.get('title', ev['title']), start=now.get('start', ev['start']), end=now.get('end', ev['end']))
        except (ValueError, TypeError):
            pass
        except Exception as e:
            logger.warning(f'[일정] 공사 일정 확인 실패 {code}: {type(e).__name__}: {e}')
        out.append(ev)
    out.sort(key=lambda e: (e['origin'] != 'auto', e['start']))
    # 공정 분리 공사의 공정(11-30) — 일정이 없는 공정(날짜 미정·지워짐)을 칸이 보여 주게
    try:
        stages = ac.stages_of(code) or []
    except Exception as e:
        logger.error(f'[일정] 공정 읽기 실패 {code}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': True, 'events': out, 'stages': [], 'stages_error': True})
    live = {e['id'] for e in out}
    st = [{'k': s.get('k'), 'stage': s.get('stage', ''), 'date': s.get('date', ''),
           'event_id': s.get('event_id', '') if s.get('event_id') in live else ''} for s in stages]
    return jsonify({'success': True, 'events': out, 'stages': st})


@gw_schedule_bp.route('/api/schedule/projects/<code>/stages/<key>', methods=['POST'])
@gw_page
def api_stage_set(code, key):
    """공사 일정 칸 — 날짜 미정 공정에 날짜를 넣으면 그날 하루 일정을 만든다 / {drop: true} 면 그 공정을 뺀다."""
    from dashboard.services import auto_calendar as ac
    if _is_field() or not _can_write():
        return jsonify({'success': False, 'message': '편집 권한이 있는 직원만 할 수 있어요.'}), 403
    code, key = (code or '').strip()[:20], (key or '').strip()[:16]
    b = request.get_json(silent=True) or {}
    try:
        if b.get('drop'):
            ac.drop_stage(code, key, _me())
            return jsonify({'success': True})
        rec = _project_rec(code)
        if not rec:
            return jsonify({'success': False, 'message': '공사를 찾지 못했어요.'}), 404
        r = ac.set_stage_date(code, key, str(b.get('date') or ''), rec, _me())
        if r.get('did') == 'off':
            return jsonify({'success': True, **r, 'message': '날짜를 적었어요. 캘린더 자동 반영이 꺼져 있어 일정은 만들지 않았어요.'})
        return jsonify({'success': True, **r, 'message': '일정을 만들었어요'})
    except (ValueError, LookupError) as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except ac.StageRecordError as e:
        return jsonify({'success': False, 'message': str(e)}), 500
    except Exception as e:
        logger.error(f'[일정] 공정 날짜 넣기 실패 {code} {key}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '구글 캘린더에 일정을 넣지 못했어요. 잠시 뒤 다시 해 주세요.'}), 502


def find_projects(records: list, q: str) -> list:
    """q(공백 없앤 소문자)가 코드 앞부분이면 먼저, 그다음 코드·주소·내용·거래처·고객에 들어 있는 것. 같은 묶음은 최근 공사 먼저."""
    flat = lambda v: re.sub(r'\s+', '', str(v or '')).lower()
    scored = []
    for r in records:
        code = flat(r.get('프로젝트 코드'))
        if not code:
            continue
        if code.startswith(q):
            rank = 0
        elif q in code or any(q in flat(r.get(k)) for k in ('현장 주소', '공사 내용', '거래처명', '사업자명', '발주처 담당자')):
            rank = 1
        else:
            continue
        scored.append((rank, str(r.get('공사 시작') or '')[:10], r))
    scored.sort(key=lambda x: x[1], reverse=True)      # 최근 먼저(날짜 없는 공사는 뒤로)
    scored.sort(key=lambda x: x[0])                     # 그다음 코드가 맞는 것 먼저(안정 정렬)
    return [r for _, _, r in scored]


# ── 공사 ↔ 캘린더 일정 연결(자동 일정 A안, 11-29) — PM 확인 창·일정 화면·확인할 공사가 쓴다 ──
def _can_write() -> bool:
    return (session.get('user') or {}).get('permission_level') in ('editor', 'admin', 'super_admin')


@gw_schedule_bp.route('/api/schedule/links', methods=['GET'])
@gw_page
def api_links():
    """공사에 이어진 일정 — 확인 창에 보여 줄 지금 모습·자동/직접·사람이 고쳤나·기본 체크, 취소 때 지운 일정."""
    from dashboard.services import auto_calendar as ac
    code = (request.args.get('code') or '').strip()[:20]
    if not code:
        return jsonify({'success': False, 'message': '공사 코드가 필요해요.'}), 400
    if not ac.enabled():
        return jsonify({'success': True, 'enabled': False, 'links': [], 'deleted': []})
    try:
        # 구글 일시 실패면 view_links 가 올린다(지워짐으로 바꾸지 않음) → 502 로 확인 창에 '불러오지 못했어요'(11-30 점검)
        return jsonify({'success': True, 'enabled': True, 'links': ac.view_links(code), 'deleted': ac.deleted_on_cancel(code),
                        'split': ac.stages_of(code) is not None})
    except Exception as e:
        logger.error(f'[자동 일정] 연결 읽기 실패 {code}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '캘린더 일정을 불러오지 못했어요. 잠시 뒤 다시 해 주세요.'}), 502


@gw_schedule_bp.route('/api/schedule/links/by-event', methods=['GET'])
@gw_page
def api_link_by_event():
    """일정 화면 — 이 일정이 어느 공사와 이어졌나(자동 일정이면 작업량 바꾸기) + 그 공사 정보(11-30 부장님).
    공사는 ① 자동 일정 연결 표 ② '확인할 공사'에서 직원이 이어 준 것 ③ 제목으로 확실히 찾은 것 순.
    금액은 보내지 않는다(일정 화면은 시공팀·전 직원이 봄)."""
    from dashboard.services import auto_calendar as ac
    eid = (request.args.get('id') or '').strip()[:200]
    ln = ac.link_by_event(eid) if eid and ac.enabled() else None
    if ln and ln['state'] != 'live':
        ln = None
    link = None
    if ln:
        # 작업량 — 연결 표에 고른 값이 없으면(손 일정 등) 제목에 적힌 숫자를 보여 준다
        wl = ac.wl_norm(ln['workload']) or ac.parse_workload(ln['written_title'])
        link = {'code': ln['code'], 'origin': ln['origin'], 'workload': wl}
    projects = []
    unrelated = False
    if not link:
        try:
            from dashboard.services import project_checks as pc
            unrelated = eid in pc.unrelated_events()
        except Exception as e:
            logger.warning(f'[일정] 관계없는 일정 확인 실패 {eid}: {type(e).__name__}: {e}')
    try:
        projects = [] if unrelated else _event_projects(eid, link)
    except Exception as e:
        logger.warning(f'[일정] 일정 → 공사 찾기 실패: {type(e).__name__}: {e}')
    return jsonify({'success': True, 'link': link, 'projects': projects, 'unrelated': unrelated})


def _event_projects(eid: str, link) -> list:
    from dashboard.services import project_checks as pc
    records = pc.cached_records()
    found = []
    if link:
        found.append((link['code'], {'auto': 'auto', 'staff': 'staff'}.get(link['origin'], 'manual')))
    try:                       # 밤 점검이 짝지은 공사(11-30) — 일정 하나에 여러 공사일 수 있음
        for m in pc.matches_for_event(eid):
            if m.get('guess'):
                continue                       # 밤 점검의 짐작(둘째 판)은 이어진 공사로 보이지 않음(12-01 점검)
            if all(m['code'] != c for c, _ in found):
                found.append((m['code'], 'checked'))
    except Exception as e:
        logger.error(f'[일정] 점검으로 이은 공사 읽기 실패 {eid}: {type(e).__name__}: {e}', exc_info=True)
    a = request.args
    ev = {'id': eid, 'title': (a.get('title') or '')[:300], 'start': (a.get('start') or '')[:10],
          'end': (a.get('end') or '')[:10], 'owner': (a.get('owner') or '')[:5]}
    if ev['title'] and ev['start']:
        for code, why in pc.projects_for_event(ev, records):
            if all(code != c for c, _ in found):
                found.append((code, 'staff' if '직원 연결' in why else 'match'))
    by = {str(r.get('프로젝트 코드') or ''): r for r in records}
    out = []
    for code, how in found[:3]:
        r = by.get(code)
        if not r:
            continue
        g = lambda k: '' if str(r.get(k) or '').strip() in ('', '-') else str(r.get(k)).strip()
        folder = g('견적서 및 계약서 폴더 경로')
        # 옛 캘린더 연동(2025-10 매니저 요청)과 같은 칸 — 코드·공사 내용·고객명·연락처·현장 + 기간(11-30 부장님)
        out.append({'code': code, 'how': how, 'contact': g('발주처 담당자'), 'phone': g('발주처 연락처'),
                    'client': g('거래처명') or g('사업자명'), 'addr': g('현장 주소'),
                    'what': g('공사 내용'), 'start': g('공사 시작')[:10], 'end': g('공사 종료')[:10],
                    'cancel': is_cancelled(r),
                    # 문서 폴더(11-30 부장님) — 드라이브 폴더 ID 만(옛 경로 문자열은 안 보냄). 볼 수 있는지는 드라이브 공유 권한이 정함
                    'folder': folder if _FOLDER_ID.match(folder) else ''})
    return out


@gw_schedule_bp.route('/api/schedule/events/<event_id>/order', methods=['POST'])
@gw_page
def api_event_order(event_id):
    """일정 발주 표시(12-04 부장님) — 사무실 직원 누구나(다른 사람이 '아직 발주 안 했어요'를 짚어 줄 수 있게).
    body: state('done'|'todo'|'' 지움), expect(화면이 보던 상태 — 그사이 바뀌었으면 409 와 지금 표시), title(기록용)."""
    from dashboard.services import schedule_orders as so
    if _is_field():
        return jsonify({'success': False, 'message': '볼 수 없는 화면이에요.'}), 403
    b = request.get_json(silent=True) or {}
    exp = b.get('expect')
    try:
        r = so.set_state(event_id, str(b.get('state') or ''), _my_name(), _me(),
                         title=str(b.get('title') or '')[:200], expect=None if exp is None else str(exp))
    except so.ConflictError as e:
        return jsonify({'success': False, 'message': str(e), 'order': e.current}), 409
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[일정 발주] 표시 저장 실패({event_id}): {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '발주 표시를 저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True, 'order': r})


@gw_schedule_bp.route('/api/schedule/links/workload', methods=['POST'])
@gw_page
def api_link_workload():
    from dashboard.services import auto_calendar as ac
    if not _can_write():
        return jsonify({'success': False, 'message': '편집 권한이 있는 직원만 바꿀 수 있어요.'}), 403
    b = request.get_json(silent=True) or {}
    try:
        half = b.get('half') if 'half' in b else None       # 시간대(12-05) — 온 때만, 글자가 아니면 아래에서 '다시 골라 주세요'
        r = ac.set_workload(str(b.get('code') or ''), str(b.get('event_id') or ''), str(b.get('workload') or ''), _me(),
                            half=half if half is None or isinstance(half, str) else '?')
    except (ValueError, LookupError, PermissionError) as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[자동 일정] 작업량 바꾸기 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '구글 캘린더에 저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 502
    return jsonify({'success': True, **r})


@gw_schedule_bp.route('/api/schedule/links/restore', methods=['POST'])
@gw_page
def api_link_restore():
    """되돌리기 — 방금 지운 일정을 같은 날짜·제목으로 다시 만든다."""
    from dashboard.services import auto_calendar as ac
    if not _can_write():
        return jsonify({'success': False, 'message': '편집 권한이 있는 직원만 할 수 있어요.'}), 403
    b = request.get_json(silent=True) or {}
    ids = [str(x) for x in (b.get('event_ids') or []) if isinstance(x, str)][:20]
    try:
        made = ac.restore(str(b.get('code') or ''), ids, _me())
    except Exception as e:
        logger.error(f'[자동 일정] 되돌리기 실패: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '되돌리지 못했어요. 일정 화면에서 다시 넣어 주세요.'}), 502
    return jsonify({'success': True, 'restored': len(made)})


def _record(code: str):
    from dashboard.services.project_service import get_project_records
    return next((r for r in get_project_records() or [] if str(r.get('프로젝트 코드') or '').strip() == code), None)


@gw_schedule_bp.route('/api/schedule/links/act', methods=['POST'])
@gw_page
def api_link_act():
    """'확인할 공사'의 캘린더 질문 버튼 — follow(시트 날짜로 옮기기)·remove(지우기)·ensure(다시 넣기·따로 새로 만들기)·link(이 일정에 잇기)."""
    from dashboard.services import auto_calendar as ac
    if not _can_write():
        return jsonify({'success': False, 'message': '편집 권한이 있는 직원만 할 수 있어요.'}), 403
    if not ac.enabled():
        return jsonify({'success': False, 'message': '캘린더 자동 반영이 꺼져 있어요.'}), 409
    b = request.get_json(silent=True) or {}
    what, code = str(b.get('what') or ''), str(b.get('code') or '').strip()[:20]
    ids = [str(x) for x in (b.get('event_ids') or []) if isinstance(x, str)][:20]
    rec = _record(code)
    if not rec:
        return jsonify({'success': False, 'message': '공사를 찾지 못했어요.'}), 404
    try:
        if what == 'follow':
            return jsonify({'success': True, 'done': ac.follow_sheet(code, ids, rec, _me())})
        if what == 'remove':
            return jsonify({'success': True, 'done': ac.remove(code, ids, _me(), reason='공사 취소' if is_cancelled(rec) else '날짜 지움')})
        if what == 'ensure':
            # 실패 기록은 잘 됐을 때만 지운다 — 먼저 지우면 이번에도 실패할 때 '확인할 공사' 줄이 아주 사라졌음(11-30 점검).
            #   만듦·이음은 ensure 가 지우고, 애매함은 ensure 가 'ambiguous' 로 바꿔 적는다
            r = ac.ensure(rec, _me(), force=bool(b.get('force')))
            did = r.get('did')
            if did == 'failed':
                return jsonify({'success': False, 'message': '이번에도 넣지 못했어요. 잠시 뒤 다시 해 주세요.'}), 502
            if did == 'partial':           # 공정 분리 — 일부 공정만 들어감. 줄이 닫히지 않게 실패로(11-30 점검)
                return jsonify({'success': False, 'message': f"공정 일정 {r.get('failed', 0)}개는 넣지 못했어요. "
                                                             '잠시 뒤 다시 해 주세요.'}), 502
            if did in ('exists', 'skip'):
                ac._clear_fail(code)
            msg = {'created': '캘린더에 일정을 넣었어요',
                   'linked': '캘린더에 있던 일정을 이 공사와 이었어요',
                   'exists': '캘린더에 이미 이 공사 일정이 있어요. 달력에서 날짜를 확인해 주세요',
                   'ambiguous': '이 공사로 보이는 일정이 있어 새로 넣지 않았어요. 목록에서 맞는 일정을 골라 주세요',
                   'skip': f"캘린더에 넣지 않는 공사예요({r.get('why', '')})"}.get(did, '')
            return jsonify({'success': True, **r, **({'message': msg} if msg else {})})
        if what == 'link':
            ac.link_manual(code, str(b.get('event_id') or ''), _me())
            return jsonify({'success': True})
    except (ValueError, LookupError, PermissionError) as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[자동 일정] 확인할 공사 동작 실패 {what} {code}: {type(e).__name__}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '구글 캘린더에 저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 502
    return jsonify({'success': False, 'message': '알 수 없는 동작이에요.'}), 400


@gw_schedule_bp.route('/api/schedule/events', methods=['POST'])
@gw_page
def api_schedule_create():
    return _write('create')


@gw_schedule_bp.route('/api/schedule/events/<event_id>/edit', methods=['POST'])
@gw_page
def api_schedule_edit(event_id):
    return _write('edit', event_id)


@gw_schedule_bp.route('/api/schedule/events/<event_id>/delete', methods=['POST'])
@gw_page
def api_schedule_delete(event_id):
    return _write('delete', event_id)
