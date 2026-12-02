"""그룹웨어 「견적 단가표」 (견적서 0단계, 2026-12-02) — 제품 단가표·판매 기준가·도급비 항목을 보고 고친다.
규칙은 services/estimates.py, 설계 docs/designs/gw-estimate-design-2026-12-02.md.

0단계는 관리자만(원가·매입가가 보이는 화면). 누가 고치고 '사용 시작'을 누르는지는 estimates.can_edit_prices·
can_activate_books 한 곳에서 정한다. 상태 바꾸는 API 는 /api/ 로 시작해야 보안 미들웨어를 통과한다.
현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
"""
from flask import Blueprint, jsonify, redirect, render_template, request, session

from dashboard.blueprints.hr import BUG_ERRORS, gw_page
from dashboard.services import estimates as est
from dashboard.utils.logging_config import get_logger

logger = get_logger(__name__)

gw_estimates_bp = Blueprint('gw_estimates', __name__)

_NO_ACCESS = '관리자만 볼 수 있는 화면이에요.'
_SAVE_FAIL = '저장하지 못했어요. 잠시 뒤 다시 해 주세요.'
_LOAD_FAIL = '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요.'


def _user() -> dict:
    return session.get('user') or {}


def _actor() -> str:
    u = _user()
    return (u.get('name') or u.get('email') or '').strip()


def _deny():
    return jsonify({'success': False, 'message': _NO_ACCESS}), 403


def _err(e: Exception, what: str):
    """서비스 오류 → 화면 글. 코드 버그(KeyError 등)는 400/404 로 숨기지 않고 500 + 로그(11-24 점검 규칙)."""
    if isinstance(e, BUG_ERRORS):
        logger.error(f'[견적 단가표] {what} 실패(코드 오류): {e}', exc_info=True)
        return jsonify({'success': False, 'message': _SAVE_FAIL}), 500
    if isinstance(e, est.StaleVersion):
        return jsonify({'success': False, 'message': str(e), 'stale': True}), 409
    if isinstance(e, LookupError):
        return jsonify({'success': False, 'message': str(e) or '찾지 못했어요.'}), 404
    if isinstance(e, est.PriceError):     # 화면에 보여 줄 입력·상태 오류만 400 — 다른 ValueError 는 코드 오류로 500
        return jsonify({'success': False, 'message': str(e)}), 400
    logger.error(f'[견적 단가표] {what} 실패: {e}', exc_info=True)
    return jsonify({'success': False, 'message': _SAVE_FAIL}), 500


def _body() -> dict:
    b = request.get_json(silent=True)
    return b if isinstance(b, dict) else {}


@gw_estimates_bp.route('/estimates/prices')
@gw_page
def page_prices():
    if not est.can_edit_prices(_user()):
        return redirect('/home')
    return render_template('gw/estimate_prices.html')


@gw_estimates_bp.route('/api/estimates/prices/meta', methods=['GET'])
@gw_page
def api_meta():
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        books = est.list_books()
    except Exception as e:
        logger.error(f'[견적 단가표] 판 목록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, 'books': books, 'can_activate': est.can_activate_books(_user()),
                    'default_discount_pct': est.DEFAULT_DISCOUNT_PCT, 'categories': est.CATEGORIES,
                    'rate_status': est.RATE_STATUS, 'trades': list(est.LABOR_TRADES)})


@gw_estimates_bp.route('/api/estimates/prices/books/<int:book_id>', methods=['GET'])
@gw_page
def api_book(book_id: int):
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        data = est.get_book(book_id)
    except LookupError as e:
        return jsonify({'success': False, 'message': str(e)}), 404
    except Exception as e:
        logger.error(f'[견적 단가표] 판 {book_id} 읽기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, **data})


@gw_estimates_bp.route('/api/estimates/prices/books/<int:book_id>/edit', methods=['POST'])
@gw_page
def api_book_edit(book_id: int):
    if not est.can_edit_prices(_user()):
        return _deny()
    b = _body()
    try:
        n = est.update_book(book_id, b.get('changes') or {}, b.get('version'), _actor())
    except Exception as e:
        return _err(e, f'판 {book_id} 고치기')
    return jsonify({'success': True, 'changed': n})


@gw_estimates_bp.route('/api/estimates/prices/books/<int:book_id>/copy', methods=['POST'])
@gw_page
def api_book_copy(book_id: int):
    if not est.can_edit_prices(_user()):
        return _deny()
    b = _body()
    try:
        nid = est.copy_book(book_id, _actor(), title=str(b.get('title') or ''), base_month=str(b.get('base_month') or ''))
    except Exception as e:
        return _err(e, f'판 {book_id} 복사')
    return jsonify({'success': True, 'book_id': nid})


@gw_estimates_bp.route('/api/estimates/prices/books/<int:book_id>/activate', methods=['POST'])
@gw_page
def api_book_activate(book_id: int):
    if not est.can_activate_books(_user()):
        return jsonify({'success': False, 'message': '사용 시작은 정해진 사람만 누를 수 있어요.'}), 403
    try:
        r = est.activate_book(book_id, _actor())
    except Exception as e:
        return _err(e, f'판 {book_id} 사용 시작')
    return jsonify({'success': True, **r})


def _edit(fn, row_id: int, what: str):
    if not est.can_edit_prices(_user()):
        return _deny()
    b = _body()
    if not isinstance(b.get('changes'), dict):
        return jsonify({'success': False, 'message': '잘못된 요청이에요.'}), 400
    try:
        n = fn(row_id, b['changes'], b.get('version'), _actor())
    except Exception as e:
        return _err(e, f'{what} {row_id} 고치기')
    return jsonify({'success': True, 'changed': n})


@gw_estimates_bp.route('/api/estimates/prices/items/<int:item_id>/edit', methods=['POST'])
@gw_page
def api_item_edit(item_id: int):
    return _edit(est.update_item, item_id, '제품 줄')


@gw_estimates_bp.route('/api/estimates/prices/rates', methods=['GET'])
@gw_page
def api_rates():
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        rows = est.list_sale_rates()
    except Exception as e:
        logger.error(f'[견적 단가표] 판매 기준가 읽기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, 'rows': rows})


@gw_estimates_bp.route('/api/estimates/prices/rates/<int:rate_id>/edit', methods=['POST'])
@gw_page
def api_rate_edit(rate_id: int):
    return _edit(est.update_sale_rate, rate_id, '판매 기준가')


@gw_estimates_bp.route('/api/estimates/prices/labor', methods=['GET'])
@gw_page
def api_labor():
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        rows = est.list_labor()
    except Exception as e:
        logger.error(f'[견적 단가표] 도급비 읽기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, 'rows': rows})


@gw_estimates_bp.route('/api/estimates/prices/labor/<int:labor_id>/edit', methods=['POST'])
@gw_page
def api_labor_edit(labor_id: int):
    return _edit(est.update_labor_item, labor_id, '도급비')


_LOG_TABLES = ('est_price_book', 'est_price_item', 'est_sale_rate', 'est_labor_item')


@gw_estimates_bp.route('/api/estimates/prices/log', methods=['GET'])
@gw_page
def api_log():
    if not est.can_edit_prices(_user()):
        return _deny()
    tbl = request.args.get('tbl', '')
    if tbl and tbl not in _LOG_TABLES:
        return jsonify({'success': False, 'message': '잘못된 요청이에요.'}), 400
    row = request.args.get('row', type=int)
    try:
        rows = est.recent_log(tbl, row, limit=300 if not tbl else 100)
    except Exception as e:
        logger.error(f'[견적 단가표] 기록 읽기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, 'rows': rows})
