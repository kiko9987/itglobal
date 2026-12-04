"""그룹웨어 결재함 화면과 API (2026-11-10). 규칙은 services/gw_approval.py.
플렉스 옛 문서는 결재함 목록에 섞여 나온다(12-04) — 옛 보관함 주소(/approval/archive)는 결재함으로 넘긴다.

현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
"""
from flask import Blueprint, Response, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import gw_page
from dashboard.services import gw_approval as ga
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_approval_bp = Blueprint('gw_approval', __name__)


def _v() -> dict:
    return ga.viewer(((session.get('user') or {}).get('email') or '').lower())


def _filters() -> dict:
    a = request.args
    return {'box': a.get('box', 'todo'), 'q': a.get('q', '').strip()[:60], 'form': a.get('form', '')[:80],
            'status': a.get('status', ''), 'date_from': a.get('from', '')[:10], 'date_to': a.get('to', '')[:10]}


PAGE_SIZE = 100   # 한 번에 보내는 줄 수 — 플렉스 옛 문서까지 1,400건을 넘어 [더 보기]로 나눈다(12-04)


def _int_arg(name: str, default: int, lo: int, hi: int) -> int:
    try:
        return min(hi, max(lo, int(request.args.get(name) or default)))
    except ValueError:
        return default


# ── 화면 ──────────────────────────────────────────────────────────────
@gw_approval_bp.route('/approval')
@gw_page
def page_box():
    return render_template('gw/approval.html')


@gw_approval_bp.route('/approval/archive')
@gw_page
def page_archive():
    # 옛 '플렉스 보관함' 주소(즐겨찾기) → 결재함에서 플렉스 문서만 고른 화면으로(12-04).
    # '전체'는 결재선·인사 관리자만 있으므로 그 밖의 사람은 '내가 올린 결재'로.
    # 옛 틀(gw/approval_archive.html)은 재시작 전 옛 서버가 아직 쓰므로 파일은 남겨 둠 — 재시작 뒤 지울 것
    box = 'all' if _v()['see_all'] else 'mine'
    return redirect(f'/approval?box={box}&form=flex%3A*')


# ── 결재함 API ────────────────────────────────────────────────────────
@gw_approval_bp.route('/api/approval/list', methods=['GET'])
@gw_page
def api_list():
    if 'limit' not in request.args:
        # 재시작 전부터 열려 있던 화면(옛 스크립트)은 limit 을 안 보내고 [더 보기]·플렉스 줄도 모른다 —
        # 100건에서 말없이 잘리지 않게 예전처럼 슬랙 결재만 전부 보낸다(12-04 점검)
        return jsonify({'success': True, **ga.list_docs(_v(), flex=False, **_filters())})
    return jsonify({'success': True, **ga.list_docs(_v(), offset=_int_arg('offset', 0, 0, 10 ** 6),
                                                    limit=_int_arg('limit', PAGE_SIZE, 1, 200), **_filters())})


@gw_approval_bp.route('/api/approval/<int:aid>', methods=['GET'])
@gw_page
def api_detail(aid):
    d = ga.detail(aid, _v())
    if not d:
        return jsonify({'success': False, 'message': '볼 수 없는 결재입니다.'}), 404
    return jsonify({'success': True, 'doc': d})


@gw_approval_bp.route('/api/approval/<int:aid>/act', methods=['POST'])
@gw_page
def api_act(aid):
    body = request.get_json(silent=True) or {}
    v = _v()
    raw_rev = body.get('rev')
    rev = raw_rev if isinstance(raw_rev, int) and not isinstance(raw_rev, bool) and raw_rev >= 0 else None
    try:
        msg = ga.act(aid, str(body.get('action') or ''), v, str(body.get('reason') or ''), rev)
    except Exception as e:
        logger.error(f'[GW결재] 처리 실패 #{aid} {body.get("action")}: {e}', exc_info=True, extra={'force_alert': True})
        return jsonify({'success': False, 'message': '처리 중 오류가 났어요. 잠시 뒤 다시 눌러 주세요.'}), 500
    if msg:
        from dashboard.blueprints.slack_eapproval import STALE_MSG
        return jsonify({'success': False, 'message': msg, 'stale': msg == STALE_MSG}), 409
    logger.info(f'[GW결재] #{aid} {body.get("action")} by {v["email"]}')
    return jsonify({'success': True, 'doc': ga.detail(aid, v)})


@gw_approval_bp.route('/api/approval/export.xlsx', methods=['GET'])
@gw_page
def api_export():
    f = _filters()
    data = ga.export_xlsx(_v(), **f)
    name = f'결재함_{f["box"]}.xlsx'
    from urllib.parse import quote
    return Response(data, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    headers={'Content-Disposition': f"attachment; filename*=UTF-8''{quote(name)}",
                             'Cache-Control': 'no-store'})


# ── 플렉스 옛 문서 상세(읽기 전용 — 처리 API 는 없다) ──────────────────
@gw_approval_bp.route('/api/approval/archive/<doc_no>', methods=['GET'])
@gw_page
def api_archive_detail(doc_no):
    d = ga.archive_detail(doc_no, _v())
    if not d:
        return jsonify({'success': False, 'message': '볼 수 없는 문서입니다.'}), 404
    return jsonify({'success': True, 'doc': d})
