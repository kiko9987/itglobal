"""그룹웨어 「견적 단가표」 (견적서 0단계, 2026-12-02) — 제품 단가표·판매 기준가·도급비 항목을 보고 고친다.
규칙은 services/estimates.py, 설계 docs/designs/gw-estimate-design-2026-12-02.md.

0단계는 관리자만(원가·매입가가 보이는 화면). 누가 고치고 '사용 시작'을 누르는지는 estimates.can_edit_prices·
can_activate_books 한 곳에서 정한다. 상태 바꾸는 API 는 /api/ 로 시작해야 보안 미들웨어를 통과한다.
현장 세션은 groupware 문지기가 이 경로를 막는다(_FIELD_PAGES·_FIELD_API 에 없음).
"""
from flask import Blueprint, jsonify, redirect, render_template, request, send_file, session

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
                    'rate_status': est.RATE_STATUS, 'trades': list(est.LABOR_TRADES), 'rate_confirm': False})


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


@gw_estimates_bp.route('/api/estimates/prices/rates/confirm', methods=['POST'])
@gw_page
def api_rates_confirm():
    """없앤 길(12-03 후보·확정 상태 없앰). 재시작 전에 열어 둔 탭의 옛 [모두 확정] 버튼이 불러도 조용히 깨지지 않게
    아무것도 바꾸지 않고 안내만 돌려준다(옛 JS 는 message 를 그대로 띄운다)."""
    return jsonify({'success': False, 'gone': True,
                    'message': '판매 기준가는 이제 확정할 필요가 없어요. 새로 고치면 바뀐 화면이 보여요.'}), 410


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


# ── 모델별 단가(12-03 다시 잡기, 시안 s4) — 모델 한 줄 표 · 받은 기록 · 최근 받은 자료 · 받은 단가 넣기 ──
from dashboard.services import est_products as ep  # noqa: E402


@gw_estimates_bp.route('/api/estimates/prices/products', methods=['GET'])
@gw_page
def api_products():
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        with est._conn() as conn:
            ready = ep.products_ready(conn)
            rows = ep.list_products(conn) if ready else []
            brands = ep.brands(conn) if ready else []
        sources = ep.recent_sources(8) if ready else []
    except Exception as e:
        logger.error(f'[견적 단가] 모델 목록 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, 'ready': ready, 'rows': rows, 'brands': brands, 'sources': sources,
                    'categories': est.CATEGORIES, 'tiers': ep.TIERS, 'source_kinds': ep.SOURCE_KINDS,
                    'add_kinds': list(ep.ADD_KINDS), 'default_vendor': ep.DEFAULT_VENDOR})


@gw_estimates_bp.route('/api/estimates/prices/products/<int:product_id>', methods=['GET'])
@gw_page
def api_product_detail(product_id: int):
    if not est.can_edit_prices(_user()):
        return _deny()
    try:
        data = ep.product_detail(product_id)
    except LookupError as e:
        return jsonify({'success': False, 'message': str(e)}), 404
    except Exception as e:
        logger.error(f'[견적 단가] 모델 {product_id} 기록 읽기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    return jsonify({'success': True, **data})


@gw_estimates_bp.route('/api/estimates/prices/received', methods=['POST'])
@gw_page
def api_received_add():
    """[+ 받은 단가 넣기] — 손 입력·달별 단가표 한 건. 같은 client_token 은 한 번만(두 번 눌러도 이중으로 안 들어감)."""
    if not est.can_edit_prices(_user()):
        return _deny()
    b = _body()
    try:
        r = ep.add_received(b.get('source') if isinstance(b.get('source'), dict) else {}, b.get('rows'), _actor())
    except Exception as e:
        return _err(e, '받은 단가 넣기')
    return jsonify({'success': True, **r})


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


# ══ 견적서(1단계, 12-03) — 목록 /estimates · 편집 /estimates/<번호>. 규칙은 services/est_quotes.py ══
# 관리자 + 기술영업 인원(12-04, est_quotes.can_use 한 곳 — 인사카드 부서). 견적 한 건은 담당 본인·만든 사람·관리자만(can_open).
from dashboard.services import est_quotes as eq  # noqa: E402

_NO_EST = '견적서는 관리자와 기술영업 담당자만 쓸 수 있어요.'
_NOT_MINE = '담당자와 관리자만 볼 수 있는 견적이에요.'


def _me() -> str:
    try:
        from dashboard.services.gw_schedule import my_initial
        return my_initial(_user().get('name') or '')
    except Exception as e:
        logger.error(f'[견적서] 내 이니셜 찾기 실패: {e}', exc_info=True)
        return ''


def _is_admin() -> bool:
    return _user().get('permission_level') in ('admin', 'super_admin')


def _est_err(e: Exception, what: str):
    if isinstance(e, BUG_ERRORS):
        logger.error(f'[견적서] {what} 실패(코드 오류): {e}', exc_info=True)
        return jsonify({'success': False, 'message': _SAVE_FAIL}), 500
    if isinstance(e, est.StaleVersion):
        return jsonify({'success': False, 'message': str(e), 'stale': True}), 409
    if isinstance(e, LookupError):
        return jsonify({'success': False, 'message': str(e) or '찾지 못했어요.'}), 404
    if isinstance(e, est.PriceError):
        return jsonify({'success': False, 'message': str(e)}), 400
    logger.error(f'[견적서] {what} 실패: {e}', exc_info=True)
    return jsonify({'success': False, 'message': _SAVE_FAIL}), 500


def _guard(est_no: str):
    """견적 한 건 접근 — 통과하면 None, 아니면 (응답, 코드)."""
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    try:
        row = eq.row_access(est_no)
    except BUG_ERRORS as e:  # KeyError 도 LookupError — 코드 결함을 '없는 견적'(404)으로 숨기지 않게 먼저 잡는다
        logger.error(f'[견적서] {est_no} 권한 확인 실패(코드): {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    except LookupError as e:
        return jsonify({'success': False, 'message': str(e)}), 404
    except Exception as e:
        logger.error(f'[견적서] {est_no} 권한 확인 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': _LOAD_FAIL}), 500
    if not eq.can_open(_user(), row, _me()):
        return jsonify({'success': False, 'message': _NOT_MINE}), 403
    return None


@gw_estimates_bp.route('/estimates')
@gw_page
def page_estimates():
    if not eq.can_use(_user()):
        return redirect('/home')
    return render_template('gw/estimates.html', is_admin=_is_admin())


@gw_estimates_bp.route('/estimates/<est_no>')
@gw_page
def page_estimate(est_no: str):
    if not eq.can_use(_user()) or not eq.EST_NO_RE.match(est_no or ''):
        return redirect('/estimates')
    return render_template('gw/estimate_edit.html', est_no=est_no, is_admin=_is_admin())


@gw_estimates_bp.route('/api/estimates/list', methods=['GET'])
@gw_page
def api_est_list():
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    a = request.args
    see_all = a.get('who') == 'all' and _is_admin()
    try:
        data = eq.list_estimates(None if see_all else _me(), _user().get('email') or '', status=a.get('status', ''),
                                 date_from=a.get('from', ''), date_to=a.get('to', ''), q=a.get('q', ''))
    except Exception as e:
        return _est_err(e, '목록')
    return jsonify({'success': True, 'me': _me(), 'is_admin': _is_admin(), 'status': eq.STATUS, **data})


@gw_estimates_bp.route('/api/estimates/create', methods=['POST'])
@gw_page
def api_est_create():
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    b = _body()
    me = _me()
    if not me and not _is_admin():
        return jsonify({'success': False, 'message': '직원 명단에서 내 이름을 찾지 못해 담당을 정할 수 없어요. 관리자에게 말해 주세요.'}), 400
    try:
        r = eq.create(_user(), me, b, b.get('client_token'))
    except Exception as e:
        return _est_err(e, '새 견적')
    return jsonify({'success': True, **r})


@gw_estimates_bp.route('/api/estimates/meta', methods=['GET'])
@gw_page
def api_est_meta():
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    try:
        m = eq.editor_meta()
    except Exception as e:
        return _est_err(e, '편집 기본값')
    return jsonify({'success': True, **m})


@gw_estimates_bp.route('/api/estimates/catalog', methods=['GET'])
@gw_page
def api_est_catalog():
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    try:
        c = eq.catalog_for(request.args.get('brand', ''), request.args.get('tier', 'normal'))
    except Exception as e:
        return _est_err(e, '제품 목록')
    return jsonify({'success': True, **c})


@gw_estimates_bp.route('/api/estimates/multi-catalog', methods=['GET'])
@gw_page
def api_est_multi_catalog():
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    try:
        c = eq.multi_catalog_for(request.args.get('brand', ''))
    except Exception as e:
        return _est_err(e, '멀티 모델 목록')
    return jsonify({'success': True, **c})


@gw_estimates_bp.route('/api/estimates/seal/<ent>', methods=['GET'])
@gw_page
def api_est_seal(ent: str):
    """공급 법인 도장 그림(미리 보기·그림 복사용). 견적서를 쓸 수 있는 사람만 — static 주소로 내보내지 않는다."""
    if not eq.can_use(_user()):
        return jsonify({'success': False, 'message': _NO_EST}), 403
    path, problem = eq.seal_file(ent)
    if problem:
        return jsonify({'success': False, 'message': problem}), 404
    try:
        resp = send_file(path, mimetype='image/png', max_age=0)
    except OSError as e:
        logger.error(f'[견적서] {ent} 도장 그림 보내기 실패: {e}', exc_info=True)
        return jsonify({'success': False, 'message': '도장 그림 파일을 읽지 못했어요'}), 500
    resp.headers['Cache-Control'] = 'private, no-store'
    return resp


@gw_estimates_bp.route('/api/estimates/<est_no>', methods=['GET'])
@gw_page
def api_est_get(est_no: str):
    g = _guard(est_no)
    if g:
        return g
    try:
        d = eq.get(est_no)
    except Exception as e:
        return _est_err(e, f'{est_no} 읽기')
    return jsonify({'success': True, **d})


def _opt_call(est_no: str, what: str, fn):
    g = _guard(est_no)
    if g:
        return g
    b = _body()
    try:
        r = fn(b)
    except Exception as e:
        return _est_err(e, f'{est_no} {what}')
    return jsonify({'success': True, 'result': r})


@gw_estimates_bp.route('/api/estimates/<est_no>/calc', methods=['POST'])
@gw_page
def api_est_calc(est_no: str):
    return _opt_call(est_no, '계산', lambda b: eq.preview(est_no, b.get('option')))


def _codes(raw) -> list:
    """안에 이미 있는 줄 코드 — 겹친 값을 먼저 빼고 자른다(겹친 코드로 50개가 차면 뒤 코드가 잘려 기본 줄이 두 번 들어감)."""
    out = list(dict.fromkeys(str(x) for x in (raw if isinstance(raw, list) else [])))
    return out[:200]


@gw_estimates_bp.route('/api/estimates/<est_no>/add-product', methods=['POST'])
@gw_page
def api_est_add_product(est_no: str):
    return _opt_call(est_no, '제품 넣기', lambda b: eq.add_product(
        est_no, b.get('item_id'), b.get('qty'), b.get('discount_pct'), _codes(b.get('existing')),
        tier=str(b.get('tier') or 'normal')))


@gw_estimates_bp.route('/api/estimates/<est_no>/add-multi', methods=['POST'])
@gw_page
def api_est_add_multi(est_no: str):
    return _opt_call(est_no, '멀티 넣기', lambda b: eq.add_multi(
        est_no, b.get('rows'), _codes(b.get('existing')),
        b.get('lines') if isinstance(b.get('lines'), list) else []))


@gw_estimates_bp.route('/api/estimates/<est_no>/pick-model', methods=['POST'])
@gw_page
def api_est_pick_model(est_no: str):
    return _opt_call(est_no, '모델 고르기', lambda b: eq.pick_model(est_no, b.get('item_id'), b.get('qty'), b.get('discount_pct'),
                                                                 price_id=b.get('price_id'), tier=str(b.get('tier') or 'normal')))


@gw_estimates_bp.route('/api/estimates/<est_no>/suggest-labor', methods=['POST'])
@gw_page
def api_est_suggest_labor(est_no: str):
    return _opt_call(est_no, '도급 줄 제안', lambda b: eq.suggest_labor(est_no, b.get('option')))


@gw_estimates_bp.route('/api/estimates/<est_no>/switch-brand', methods=['POST'])
@gw_page
def api_est_switch_brand(est_no: str):
    return _opt_call(est_no, '브랜드 바꾸기', lambda b: eq.brand_switch(est_no, b.get('option'), str(b.get('brand') or '')))


@gw_estimates_bp.route('/api/estimates/<est_no>/delete', methods=['POST'])
@gw_page
def api_est_delete(est_no: str):
    """견적 지우기 — 견적을 열 수 있는 사람(담당 본인·만든 사람·관리자, _guard)만. 초안만·버전이 맞을 때만(서비스에서)."""
    g = _guard(est_no)
    if g:
        return g
    try:
        d = eq.delete(est_no, _body().get('version'), _user())
    except Exception as e:
        return _est_err(e, f'{est_no} 지우기')
    return jsonify({'success': True, **d})


@gw_estimates_bp.route('/api/estimates/<est_no>/save', methods=['POST'])
@gw_page
def api_est_save(est_no: str):
    g = _guard(est_no)
    if g:
        return g
    try:
        d = eq.save(est_no, _body(), _user(), _me())
    except Exception as e:
        return _est_err(e, f'{est_no} 저장')
    return jsonify({'success': True, **d})
