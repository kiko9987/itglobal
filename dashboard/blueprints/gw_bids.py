"""그룹웨어 「입찰 공고」 — 나라장터 공고 목록과 검토 표시 (2026-11-18). 규칙은 services/g2b_bids.py.

현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
상태 바꾸는 API 는 /api/ 로 시작해야 보안 미들웨어를 통과한다.
"""
from flask import Blueprint, jsonify, render_template, request, session

from dashboard.blueprints.hr import gw_page
from dashboard.services import g2b_bids
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_bids_bp = Blueprint('gw_bids', __name__)


def _me() -> str:
    u = session.get('user') or {}
    return (u.get('name') or u.get('email') or '').strip()


@gw_bids_bp.route('/bids')
@gw_page
def page_bids():
    return render_template('gw/bids.html')


@gw_bids_bp.route('/api/bids', methods=['GET'])
@gw_page
def api_list():
    a = request.args
    try:
        data = g2b_bids.list_bids(tab=a.get('tab', g2b_bids.ELIGIBLE), include_closed=a.get('closed') == '1',
                                  q=a.get('q', '').strip()[:40], hide=_hide_arg())
    except Exception as e:
        logger.error(f'[입찰공고] 목록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '공고를 불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'}), 500
    return jsonify({'success': True, **data})


def _hide_arg():
    """켠 제외 규칙(12-05). off=끈 규칙(쉼표, 화면이 보냄 — 새로 생긴 규칙은 기본으로 켜짐) 또는 hide=켠 규칙.
    둘 다 없으면 None = 모두 켬."""
    a = request.args
    if 'off' in a:
        off = {x for x in a.get('off', '').split(',') if x}
        return [c for c, _ in g2b_bids.EXCL_RULES if c not in off]
    if 'hide' in a:
        return [x for x in a.get('hide', '').split(',') if x][:10]
    return None


def _is_admin() -> bool:
    return (session.get('user') or {}).get('permission_level') in ('admin', 'super_admin')


# ── 우리 회사 정보(11-20) — 보기는 누구나, 고치기는 관리자 ──
@gw_bids_bp.route('/api/bids/profile', methods=['GET'])
@gw_page
def api_profile():
    p = {k: v for k, v in g2b_bids.get_profile().items() if not k.startswith('_')}
    return jsonify({'success': True, 'profile': p, 'grades': list(g2b_bids.CREDIT_GRADES), 'can_edit': _is_admin()})


@gw_bids_bp.route('/api/bids/profile', methods=['POST'])
@gw_page
def api_profile_save():
    if not _is_admin():
        return jsonify({'success': False, 'message': '우리 회사 정보는 관리자만 고칠 수 있어요.'}), 403
    try:
        p = g2b_bids.save_profile(request.get_json(silent=True) or {}, _me())
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except Exception as e:
        logger.error(f'[입찰공고] 회사 정보 저장 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    return jsonify({'success': True, 'profile': {k: v for k, v in p.items() if not k.startswith('_')}})


# ── 공고문 읽기(11-20) — 자동으로 안 읽은 공고(입찰 불가능 탭 등)를 상세에서 바로 ──
@gw_bids_bp.route('/api/bids/<bid_no>/notice', methods=['POST'])
@gw_page
def api_notice(bid_no):
    from dashboard.services import g2b_notice
    try:
        v = g2b_notice.read_notice(bid_no[:40])
    except LookupError as e:
        return jsonify({'success': False, 'message': str(e)}), 404
    except Exception as e:
        logger.error(f'[입찰공고] 공고문 읽기 실패 {bid_no}: {g2b_bids._safe_err(e)}')
        return jsonify({'success': False, 'message': '공고문을 읽지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    try:   # 공고문의 신용등급 기준에 따라 분류가 바뀌었을 수 있어 그 공고의 새 값도 함께(12-04)
        item = g2b_bids.get_view(bid_no[:40], _hide_arg())   # 화면에서 켠 제외 규칙(목록과 같은 뜻, 12-05)
    except Exception as e:
        logger.error(f'[입찰공고] 공고문 읽은 뒤 공고 다시 읽기 실패 {bid_no}: {g2b_bids._safe_err(e)}')
        item = None
    return jsonify({'success': True, 'notice': v, 'item': item})


@gw_bids_bp.route('/api/bids/<bid_no>/mark', methods=['POST'])
@gw_page
def api_mark(bid_no):
    body = request.get_json(silent=True) or {}
    try:
        item = g2b_bids.set_mark(bid_no[:40], str(body.get('mark') or ''), _me())
    except ValueError as e:
        return jsonify({'success': False, 'message': str(e)}), 400
    except LookupError as e:
        return jsonify({'success': False, 'message': str(e)}), 404
    except Exception as e:
        logger.error(f'[입찰공고] 표시 실패 {bid_no}: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'}), 500
    logger.info(f'[입찰공고] {bid_no} 표시={item["mark"] or "(없음)"} by {_me()}')
    return jsonify({'success': True, 'item': item})
