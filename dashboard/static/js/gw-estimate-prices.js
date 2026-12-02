/* 그룹웨어 견적 단가표 (견적서 0단계, 2026-12-02) — 제품 단가표·판매 기준가·도급비 항목·고친 기록.
   규칙은 services/estimates.py. 서버에서 온 글자는 모두 esc() 로만 넣는다. 오른쪽 창은 차량 관리(gw-vehicle-manage.js)와 같은 틀.
   칸·거르기 줄은 여기서 그린다(템플릿은 재시작 뒤에야 바뀌어서 — 자리가 없으면 만들고 건너뛴다). */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  if (!$('epPage') || !$('epRows')) return;

  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  function api(url, init) {
    init = init || {};
    init.credentials = 'same-origin';
    init.headers = Object.assign({ 'Accept': 'application/json' }, init.headers || {});
    var method = init.method || 'GET';
    return fetch(url, init).then(function (r) {
      var isJson = (r.headers.get('content-type') || '').indexOf('application/json') !== -1;
      if (r.status === 401 || r.redirected || (r.ok && !isJson)) throw new Error(SESSION_ENDED);
      return (isJson ? r.json() : Promise.reject()).catch(function () { return null; }).then(function (j) {
        if (!j || !r.ok || j.success === false) {
          var e = new Error((j && j.message) || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
          e.stale = !!(j && j.stale);
          throw e;
        }
        return j;
      });
    });
  }
  function post(url, body) {
    return api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  }
  function msg(text, kind) {
    var el = $('epMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text ? ' ' + (kind || 'info') : '');
    el.textContent = text || '';
  }
  function won(n) { return n == null || n === '' ? '' : Number(n).toLocaleString('ko-KR'); }
  function store(k, v) { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) { /* 저장 안 돼도 화면은 돈다 */ } }
  function load(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
  function uniq(arr) {
    var seen = {}, out = [];
    arr.forEach(function (x) { if (x !== '' && x != null && !seen[x]) { seen[x] = 1; out.push(x); } });
    return out;
  }
  function norm(s) { return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ''); }

  var S = {
    tab: 'items', meta: null, bookId: null, book: null, items: [], rates: null, labor: null, log: null,
    f: { items: { cat: '', kind: '', py: '', q: '' }, rates: { st: '', code: '', q: '' }, labor: { trade: '', q: '' }, log: { q: '' } }
  };
  var STATUS_BADGE = { draft: 'gw-badge-wait', active: 'gw-badge-active', retired: 'gw-badge-flex' };
  var RATE_BADGE = { candidate: 'gw-badge-wait', confirmed: 'gw-badge-active', retired: 'gw-badge-flex' };
  var TBL_LABEL = { est_price_book: '판', est_price_item: '제품', est_sale_rate: '판매 기준가', est_labor_item: '도급비' };
  var ACTION_LABEL = { edit: '고침', copy: '판 복사', activate: '사용 시작', retire: '지난 판으로', 'import': '처음 넣기' };
  // 고친 기록의 칸 이름 — 오른쪽 창의 칸 이름과 같게(영어 칸 이름이 화면에 나오지 않게)
  var FIELD_LABEL = {
    est_price_book: { title: '판 이름', base_month: '기준 달', default_discount_pct: '기본 할인율(%)', note: '메모', status: '상태' },
    est_price_item: { category: '구분', model: '모델', kind: '종류', subkind: '세부', mode: '냉방·냉난방', direction: '방향', grade: '등급',
      phase: '전기', material: '자재', pyeong_label: '평형', pyeong: '평형', multi_capacity_w: '멀티 능력(W)', list_price: '출하가',
      buy_price: '거래처 판매가', buy_vat_included: '거래처 판매가 VAT', pipe_spec: '배관', power_cable: '전원선', breaker: '차단기',
      active: '쓰기', note: '비고' },
    est_sale_rate: { status: '상태', price: '판매 단가', name: '항목', unit: '단위', kind_filter: '적용 종류', spec: '규격·조건',
      valid_from: '적용 시작일', note: '근거·메모', cost_vat_incl: '매입 원가(VAT 포함)' },
    est_labor_item: { price: '도급 단가', unit: '단위', name: '품명', spec: '규격', active: '쓰기', remark: '비고' }
  };
  function fieldLabel(x) { return x.field ? ((FIELD_LABEL[x.tbl] || {})[x.field] || x.field) : ''; }

  // ── 머리·거르기 줄 그리기 ──
  function head(cells) {
    $('epHead').innerHTML = '<tr>' + cells.map(function (c) {
      return '<th scope="col"' + (c[1] ? ' class="' + c[1] + '"' : '') + '>' + c[0] + '</th>';
    }).join('') + '</tr>';
    return cells.length;
  }
  function sel(id, label, all, opts, cur) {
    return '<select class="gw-chip-select" id="' + id + '" aria-label="' + esc(label) + '"><option value="">' + esc(all) + '</option>' +
      opts.map(function (o) {
        var v = Array.isArray(o) ? o[0] : o, t = Array.isArray(o) ? o[1] : o;
        return '<option value="' + esc(v) + '"' + (String(v) === String(cur) ? ' selected' : '') + '>' + esc(t) + '</option>';
      }).join('') + '</select>';
  }
  function search(id, ph, label, cur) {
    return '<input type="search" class="gw-chip-search" id="' + id + '" name="q" autocomplete="off" spellcheck="false" placeholder="' +
      esc(ph) + '" aria-label="' + esc(label) + '" value="' + esc(cur) + '">';
  }
  function stat(k, v, unit, warn) {
    return '<div class="gw-stat' + (warn ? ' gw-ep-warn' : '') + '"><div class="k">' + esc(k) + '</div><div class="v">' + esc(v) +
      (unit ? '<small> ' + esc(unit) + '</small>' : '') + '</div></div>';
  }
  function count(n, total) {
    var el = $('epCount');
    if (el) el.textContent = n === total ? total + '줄' : total + '줄 중 ' + n + '줄';
  }
  function empty(cols, text) { $('epRows').innerHTML = '<tr><td colspan="' + cols + '" class="gw-empty">' + esc(text) + '</td></tr>'; }

  // ── 제품 단가표 ──
  function bookLabel(b) {
    return b.brand + ' · ' + b.vendor + ' · ' + (b.base_month || '기준 달 없음') + ' · ' + b.title + ' (' + b.status_label + ')';
  }
  function renderBookBar() {
    var bar = $('epBook');
    if (!bar) return;
    var books = S.meta.books || [];
    bar.hidden = false;
    if (!books.length) { bar.innerHTML = '<p class="text-muted mb-0">아직 넣은 단가표가 없어요.</p>'; return; }
    var b = S.book;
    var can = S.meta.can_activate && b && b.status !== 'active';
    // 판 고르기는 버튼 줄(12-03 부장님: 고르기 칸 안에 숨어 있어 멀티 판을 못 찾으심). 싱글·멀티 표시를 앞에 붙인다.
    var picks = books.map(function (x) {
      var on = String(x.id) === String(S.bookId);
      return '<button type="button" class="gw-ep-bookbtn' + (on ? ' on' : '') + '" data-book="' + x.id + '" aria-pressed="' + on + '">' +
        '<span class="gw-ep-scope gw-ep-scope-' + esc(x.scope) + '">' + esc(x.scope_label) + '</span>' +
        '<span class="gw-ep-bookbtn-t">' + esc(x.brand + ' ' + (x.base_month ? Number(x.base_month.slice(5, 7)) + '월' : '')) + '</span>' +
        '<span class="gw-ep-bookbtn-s">' + esc(x.vendor + ' · ' + x.status_label) + '</span></button>';
    }).join('');
    bar.innerHTML =
      '<div class="gw-ep-book-row">' +
        '<div class="gw-ep-bookbtns" role="group" aria-label="단가표 판 고르기">' + picks + '</div>' +
        '<div class="gw-ep-book-actions">' +
          '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="book-edit"' + (b ? '' : ' disabled') + '>판 정보 고치기</button>' +
          '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="book-copy"' + (b ? '' : ' disabled') + '>판 복사</button>' +
          (S.meta.can_activate ? '<button type="button" class="btn btn-sm btn-primary" data-act="book-activate"' + (can ? '' : ' disabled') + '>사용 시작</button>' : '') +
        '</div>' +
      '</div>' +
      (b ? '<p class="gw-ep-book-info"><span class="gw-badge ' + (STATUS_BADGE[b.status] || '') + '">' + esc(b.status_label) + '</span> ' +
        esc(b.scope_label) + ' · 기본 할인율 ' + esc(b.discount_pct) + '%' +
        (b.activated_at ? ' · 사용 시작 ' + esc(b.activated_at.slice(0, 16)) + ' ' + esc(b.activated_by) : '') +
        (b.copied_from ? ' · 판 ' + esc(b.copied_from) + '에서 복사' : '') +
        '<br><span class="text-muted">출처: ' + esc(b.source_file || '-') + (b.source_sheet ? ' · ' + esc(b.source_sheet) + ' 장' : '') + '</span>' +
        (b.note ? '<br><span class="text-muted">' + esc(b.note) + '</span>' : '') + '</p>' : '');
  }
  // 휴대폰: 찾기 + [필터 n] 만 보이고 누르면 고르기 칸이 펼쳐짐(넓은 화면에선 CSS 가 버튼을 숨김, 결재함과 같은 틀)
  function moreBtn(f) {
    var n = Object.keys(f).filter(function (k) { return k !== 'q' && f[k]; }).length;
    var open = $('epFilters').classList.contains('open');
    return '<button type="button" class="gw-chip-more' + (n ? ' on' : '') + '" id="epFMore" aria-expanded="' + open + '" aria-controls="epFilters">' +
      '<i class="fas fa-sliders-h me-1" aria-hidden="true"></i>필터' + (n ? '<b class="gw-chip-more-n">' + n + '</b>' : '') + '</button>';
  }
  function itemRows() {
    var f = S.f.items, q = norm(f.q);
    return S.items.filter(function (it) {
      if (f.cat && it.category !== f.cat) return false;
      if (f.kind && it.kind !== f.kind) return false;
      if (f.py && String(it.pyeong) !== f.py) return false;
      if (q && norm([it.model, it.model_raw, it.kind, it.subkind, it.mode, it.note].join(' ')).indexOf(q) === -1) return false;
      return true;
    });
  }
  function priceCell(v, why) {
    if (v == null) return '<td class="num"><span class="gw-ep-none">' + esc(why || '비어 있음') + '</span></td>';
    return '<td class="num">' + won(v) + '</td>';
  }
  function renderItems() {
    renderBookBar();
    var b = S.book;
    var cols = head([['구분', ''], ['종류', ''], ['세부', ''], ['평형', 'c'], ['전기', 'c'], ['모델', ''],
      ['출하가', 'num'], ['거래처 판매가', 'num'], ['판매 단가' + (b ? '<span class="gw-ep-th-sub">할인 ' + esc(b.discount_pct) + '%</span>' : ''), 'num'],
      ['원가<span class="gw-ep-th-sub">÷ 1.1</span>', 'num']]);
    if (!b) { $('epStats').innerHTML = ''; $('epFilters').innerHTML = ''; empty(cols, (S.meta.books || []).length ? '판을 골라 주세요.' : '아직 넣은 단가표가 없어요.'); return; }
    var f = S.f.items;
    var noBuy = S.items.filter(function (i) { return i.active && i.buy_price == null; }).length;
    $('epStats').innerHTML = stat('줄', S.items.length, '줄') + stat('거래처 판매가가 빈 줄', noBuy, '줄', noBuy > 0) +
      stat('기준 달', b.base_month || '-', '') + stat('기본 할인율', b.discount_pct, '%');
    var cats = uniq(S.items.map(function (i) { return i.category; })).map(function (c) { return [c, S.meta.categories[c] || c]; });
    var kinds = uniq(S.items.filter(function (i) { return !f.cat || i.category === f.cat; }).map(function (i) { return i.kind; }));
    var pys = uniq(S.items.filter(function (i) { return (!f.cat || i.category === f.cat) && (!f.kind || i.kind === f.kind); })
      .map(function (i) { return i.pyeong == null ? '' : String(i.pyeong); })).sort(function (a, c) { return a - c; });
    $('epFilters').innerHTML = moreBtn(f) + sel('epFCat', '구분', '구분 전체', cats, f.cat) + sel('epFKind', '종류', '종류 전체', kinds, f.kind) +
      sel('epFPy', '평형', '평형 전체', pys.map(function (p) { return [p, p + '평']; }), f.py) +
      search('epFQ', '모델·종류 찾기…', '모델이나 종류로 찾기', f.q) +
      '<button type="button" class="gw-chip-reset" id="epFReset">거르기 풀기</button><span class="gw-ap-count" id="epCount" aria-live="polite"></span>';
    var rows = itemRows();
    count(rows.length, S.items.length);
    if (!rows.length) { empty(cols, '조건에 맞는 줄이 없어요.'); return; }
    $('epRows').innerHTML = rows.map(function (it) {
      var costWhy = it.buy_price == null ? '모름' : (it.buy_vat_included == null ? 'VAT 모름' : '모름');
      return '<tr tabindex="0" role="button" data-id="' + it.id + '"' + (it.active ? '' : ' class="gw-ep-off"') +
        ' aria-label="' + esc(it.model + ' 고치기') + '">' +
        '<td>' + esc(it.category_label) + '</td><td>' + esc(it.kind) + '</td><td>' + esc([it.subkind, it.mode].filter(Boolean).join(' · ')) + '</td>' +
        '<td class="c">' + esc(it.pyeong_label) + '</td><td class="c">' + esc(it.phase) + '</td>' +
        '<td class="gw-ep-model">' + esc(it.model) + (it.active ? '' : ' <span class="gw-badge gw-badge-flex">쓰지 않음</span>') + '</td>' +
        priceCell(it.list_price, '-') + priceCell(it.buy_price) +
        (it.category === 'single' ? priceCell(it.sale, '모름') : '<td class="num"><span class="gw-ep-none" title="멀티 판매 단가 규칙은 아직 정하지 않았어요">정하지 않음</span></td>') +
        priceCell(it.cost, costWhy) + '</tr>';
    }).join('');
  }
  function loadBook(id) {
    S.bookId = id ? Number(id) : null;
    S.book = null; S.items = [];
    if (!S.bookId) { renderItems(); return Promise.resolve(); }
    store('gw.ep.book', String(S.bookId));
    empty(10, '불러오는 중…');
    return api('/api/estimates/prices/books/' + S.bookId).then(function (j) {
      S.book = j.book; S.items = j.items;
      if (S.tab === 'items') renderItems();
    });
  }
  function loadMeta() {
    return api('/api/estimates/prices/meta').then(function (j) {
      S.meta = j;
      var ids = (j.books || []).map(function (b) { return b.id; });
      var want = S.bookId || Number(load('gw.ep.book'));
      if (ids.indexOf(want) === -1) {
        var act = (j.books || []).filter(function (b) { return b.status === 'active'; })[0];
        want = act ? act.id : (ids[0] || null);
      }
      return loadBook(want);
    });
  }

  // ── 판매 기준가 ──
  function renderRates() {
    var bar = $('epBook'); if (bar) bar.hidden = true;
    var cols = head([['상태', 'c'], ['항목', ''], ['적용 종류', ''], ['규격·조건', ''], ['단위', 'c'], ['판매 단가', 'num'], ['근거·출처', '']]);
    var all = S.rates || [], f = S.f.rates, q = norm(f.q);
    var by = { candidate: 0, confirmed: 0, retired: 0 };
    all.forEach(function (r) { by[r.status] = (by[r.status] || 0) + 1; });
    $('epStats').innerHTML = stat('후보(미확정)', by.candidate, '개', by.candidate > 0) + stat('확정', by.confirmed, '개') + stat('안 씀', by.retired, '개');
    $('epFilters').innerHTML = moreBtn(f) + sel('epFSt', '상태', '상태 전체', Object.keys(S.meta.rate_status).map(function (k) { return [k, S.meta.rate_status[k]]; }), f.st) +
      sel('epFCode', '종류', '종류 전체', rateKinds(all), f.code) +
      search('epFQ', '항목·규격 찾기…', '항목이나 규격으로 찾기', f.q) +
      '<button type="button" class="gw-chip-reset" id="epFReset">거르기 풀기</button><span class="gw-ap-count" id="epCount" aria-live="polite"></span>';
    var rows = all.filter(function (r) {
      return (!f.st || r.status === f.st) && (!f.code || r.item_code === f.code) &&
        (!q || norm([r.name, r.spec, r.kind_filter, r.note].join(' ')).indexOf(q) !== -1);
    });
    count(rows.length, all.length);
    confirmBar(rows, f.code);
    if (!rows.length) { empty(cols, all.length ? '조건에 맞는 항목이 없어요.' : '아직 넣은 판매 기준가가 없어요.'); return; }
    $('epRows').innerHTML = rows.map(function (r) {
      return '<tr tabindex="0" role="button" data-id="' + r.id + '" aria-label="' + esc(r.name + ' ' + r.spec + ' 고치기') + '">' +
        '<td class="c"><span class="gw-badge ' + (RATE_BADGE[r.status] || '') + '">' + esc(r.status_label) + '</span></td>' +
        '<td>' + esc(r.name) + '</td><td>' + esc(r.kind_filter) + '</td><td>' + esc(r.spec) + '</td><td class="c">' + esc(r.unit) + '</td>' +
        priceCell(r.price) + '<td class="gw-ep-why">' + esc(r.note || r.source) + '</td></tr>';
    }).join('');
  }

  // 종류(item_code) 고르기 — 이름은 그 종류 줄의 항목 이름들
  function rateKinds(all) {
    var names = {};
    all.forEach(function (r) { (names[r.item_code] = names[r.item_code] || []).push(r.name); });
    return Object.keys(names).map(function (k) { return [k, uniq(names[k]).join(' · ')]; });
  }
  function kindName(code) {
    var k = rateKinds(S.rates || []).filter(function (x) { return x[0] === code; })[0];
    return k ? k[1] : code;
  }
  // 종류별 확정(12-03 부장님 "종류별로 확정") — 종류를 고른 뒤에만 눌린다(보지 않은 종류가 한꺼번에 확정되지 않게).
  // 표에 남은 그 종류 후보 줄만 확정. 거르기 줄 바로 아래에 JS 가 자리를 만든다(템플릿은 재시작 전까지 옛것).
  // 확정할 줄 = 표에 남은 그 종류 후보 중 판매 단가가 있는 줄(단가가 빈 후보는 서버도 건너뛰므로 처음부터 빼고 따로 센다)
  function confirmable(rows, code) {
    var c = rows.filter(function (r) { return r.status === 'candidate' && r.item_code === code; });
    return { ok: c.filter(function (r) { return r.price != null; }), noPrice: c.filter(function (r) { return r.price == null; }).length };
  }
  function confirmBar(rows, code) {
    var box = $('epConfirm');
    if (!box) {
      box = document.createElement('div');
      box.id = 'epConfirm'; box.className = 'gw-ep-confirm';
      var fl = $('epFilters');
      if (!fl || !fl.parentNode) return;
      fl.parentNode.insertBefore(box, fl.nextSibling);
    }
    if (!S.rateCodeOk) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    var c = code ? confirmable(rows, code) : { ok: [], noPrice: 0 };
    var searched = !!norm(S.f.rates.q);
    var can = !!code && c.ok.length > 0 && !S.confirming;
    var why = !code ? '종류를 먼저 고르면 그 종류 후보를 한 번에 확정할 수 있어요.'
      : S.confirming ? '확정하는 중이에요…'
      : !c.ok.length ? '이 종류에는 확정할 후보가 없어요.' + (c.noPrice ? ' 판매 단가가 빈 후보 ' + c.noPrice + '줄은 단가를 넣은 뒤 확정해 주세요.' : '')
      : (searched ? '찾기에 걸린 줄만 확정해요.' : '') + (c.noPrice ? ' 판매 단가가 빈 ' + c.noPrice + '줄은 빼요.' : '');
    box.innerHTML = '<button type="button" class="btn btn-sm btn-primary" id="epConfirmBtn"' + (can ? '' : ' disabled') + '>' +
        (code ? esc(kindName(code)) + (searched ? ' 찾은 후보 확정' : ' 모두 확정') + (c.ok.length ? ' (' + c.ok.length + '줄)' : '') : '이 종류 모두 확정') +
      '</button>' + (why ? '<span class="gw-ep-confirm-why">' + esc(why.trim()) + '</span>' : '');
  }
  function visibleRates() {
    var f = S.f.rates, q = norm(f.q);
    return (S.rates || []).filter(function (r) {
      return (!f.st || r.status === f.st) && (!f.code || r.item_code === f.code) &&
        (!q || norm([r.name, r.spec, r.kind_filter, r.note].join(' ')).indexOf(q) !== -1);
    });
  }
  function confirmKind() {
    var code = S.f.rates.code;
    if (!code || S.confirming) return;
    var c = confirmable(visibleRates(), code);
    if (!c.ok.length) return;
    var name = kindName(code), searched = !!norm(S.f.rates.q);
    if (!window.confirm(name + (searched ? ' 찾기에 걸린' : '') + ' 후보 ' + c.ok.length + '줄을 확정할까요?\n\n' +
        '앞으로 넣는 견적 줄부터 \'후보\' 표시가 붙지 않아요. 이미 쓴 견적은 그대로예요.\n' +
        '이미 확정했거나 안 쓰는 줄' + (c.noPrice ? ', 판매 단가가 빈 줄' : '') + '은 그대로 둬요.')) return;
    S.confirming = true;
    render();
    var done = function (j) {                       // 서버 확정은 끝남 — 아래에서 무엇이 실패해도 '확정 못 함'으로 보이지 않게
      var n = (j.confirmed || []).length, sk = j.skipped || [];
      return !sk.length ? name + ' ' + n + '줄을 확정했어요.'
        : name + ' ' + n + '줄을 확정했고 ' + sk.length + '줄은 못 했어요(' + uniq(sk.map(function (x) { return x.why; })).join(', ') + ').';
    };
    post('/api/estimates/prices/rates/confirm', { item_code: code, rows: c.ok.map(function (r) { return { id: r.id, version: r.version }; }) })
      .then(function (j) {
        var text = done(j), bad = (j.skipped || []).length > 0;
        // 새 목록을 다 받은 뒤에 바꾼다 — 받는 동안·실패해도 옛 목록이 그대로 보이게
        return api('/api/estimates/prices/rates').then(function (r2) {
          S.rates = r2.rows;
          S.confirming = false;
          render();
          msg(text, bad ? 'err' : 'ok');
        }, function (e2) {
          S.confirming = false;
          render();
          msg(text + ' 다만 목록을 다시 불러오지 못해 표는 확정 전 모습이에요. 새로 고쳐 주세요. (' + e2.message + ')', 'err');
        });
      }, function (e) {
        S.confirming = false;
        render();
        msg(name + ' 확정을 하지 못했어요. ' + e.message, 'err');
      });
  }
  $('epPage').addEventListener('click', function (ev) {
    if (ev.target.id === 'epConfirmBtn') confirmKind();
  });

  // ── 도급비 ──
  function renderLabor() {
    var bar = $('epBook'); if (bar) bar.hidden = true;
    var cols = head([['공종', 'c'], ['품명', ''], ['규격', ''], ['단위', 'c'], ['도급 단가', 'num'], ['비고', '']]);
    var all = S.labor || [], f = S.f.labor, q = norm(f.q);
    var ver = uniq(all.map(function (r) { return r.source_version; })).join(', ');
    var none = all.filter(function (r) { return r.price == null; }).length;
    $('epStats').innerHTML = stat('항목', all.length, '줄') + stat('단가가 빈 항목', none, '줄', none > 0) + stat('양식 판', ver || '-', '');
    $('epFilters').innerHTML = moreBtn(f) + sel('epFTrade', '공종', '공종 전체', S.meta.trades, f.trade) +
      search('epFQ', '품명·규격 찾기…', '품명이나 규격으로 찾기', f.q) +
      '<button type="button" class="gw-chip-reset" id="epFReset">거르기 풀기</button><span class="gw-ap-count" id="epCount" aria-live="polite"></span>';
    var rows = all.filter(function (r) {
      return (!f.trade || r.trade === f.trade) && (!q || norm([r.name, r.spec, r.remark].join(' ')).indexOf(q) !== -1);
    });
    count(rows.length, all.length);
    if (!rows.length) { empty(cols, all.length ? '조건에 맞는 항목이 없어요.' : '아직 넣은 도급비 항목이 없어요.'); return; }
    $('epRows').innerHTML = rows.map(function (r) {
      return '<tr tabindex="0" role="button" data-id="' + r.id + '"' + (r.active ? '' : ' class="gw-ep-off"') + ' aria-label="' + esc(r.name + ' 고치기') + '">' +
        '<td class="c">' + esc(r.trade) + '</td><td>' + esc(r.name) + (r.active ? '' : ' <span class="gw-badge gw-badge-flex">쓰지 않음</span>') + '</td>' +
        '<td>' + esc(r.spec) + '</td><td class="c">' + esc(r.unit) + '</td>' + priceCell(r.price) + '<td>' + esc(r.remark) + '</td></tr>';
    }).join('');
  }

  // ── 고친 기록 ──
  function logText(x) {
    return (TBL_LABEL[x.tbl] || x.tbl) + ' ' + (x.row_id || '') + ' · ' + (ACTION_LABEL[x.action] || x.action);
  }
  function renderLog() {
    var bar = $('epBook'); if (bar) bar.hidden = true;
    var cols = head([['때', 'c'], ['누가', 'c'], ['무엇', ''], ['칸', ''], ['전', ''], ['뒤', '']]);
    var all = S.log || [], q = norm(S.f.log.q);
    $('epStats').innerHTML = '';
    $('epFilters').innerHTML = search('epFQ', '누가·칸 찾기…', '누가나 칸으로 찾기', S.f.log.q) + '<span class="gw-ap-count" id="epCount" aria-live="polite"></span>';
    var rows = all.filter(function (x) { return !q || norm([x.actor, fieldLabel(x), x.before, x.after, logText(x)].join(' ')).indexOf(q) !== -1; });
    count(rows.length, all.length);
    $('epTable').classList.remove('gw-table-click');
    if (!rows.length) { empty(cols, all.length ? '조건에 맞는 기록이 없어요.' : '아직 기록이 없어요.'); return; }
    $('epRows').innerHTML = rows.map(function (x) {
      return '<tr><td class="c gw-ep-when">' + esc((x.at || '').slice(0, 16)) + '</td><td class="c">' + esc(x.actor) + '</td><td>' + esc(logText(x)) + '</td>' +
        '<td>' + esc(fieldLabel(x)) + '</td><td class="gw-ep-val">' + esc(x.before) + '</td><td class="gw-ep-val">' + esc(x.after) + '</td></tr>';
    }).join('');
  }

  // ── 탭 ──
  var FOOT = {
    items: '판매 단가 = 거래처 판매가 × (1 − 할인율), 천 원 올림. 원가 = 거래처 판매가 ÷ 1.1. 거래처 판매가가 비었거나 VAT 포함 여부를 모르면 원가는 계산하지 않아요(0으로 두지 않음). 초안 판만 고칠 수 있어요. 사용 중인 판을 고치려면 [판 복사]로 새 판을 만들어 고친 뒤 [사용 시작]을 눌러 주세요.',
    rates: '최근 견적에서 가장 흔한 값과 B 양식 설치비 표를 후보로 넣었어요. 확정한 값만 견적에 써요.',
    labor: '최신 도급비 양식(26.10.29)의 공종 장 항목이에요. 단가가 빈 항목(장비임대료 등)은 견적에서 직접 적어요.',
    log: '단가표·판매 기준가·도급비를 누가 언제 고쳤는지 보여요(최근 300건).'
  };
  function render() {
    $('epTable').classList.toggle('gw-table-click', S.tab !== 'log');
    var foot = $('epFoot'); if (foot) foot.textContent = FOOT[S.tab];
    var cb = $('epConfirm'); if (cb && S.tab !== 'rates') cb.hidden = true;
    if (S.tab === 'items') renderItems();
    else if (S.tab === 'rates') renderRates();
    else if (S.tab === 'labor') renderLabor();
    else renderLog();
  }
  function ensure(tab) {
    if (tab === 'rates' && !S.rates) return api('/api/estimates/prices/rates').then(function (j) {
      S.rates = j.rows;
      // 재시작 전 서버(확정 경로가 없음)면 확정 버튼을 그리지 않는다 — 새 서버는 meta 에 rate_confirm 을 준다
      S.rateCodeOk = !!(S.meta && S.meta.rate_confirm) && S.rates.every(function (r) { return r.item_code && r.version != null; });
    });
    if (tab === 'labor' && !S.labor) return api('/api/estimates/prices/labor').then(function (j) { S.labor = j.rows; });
    if (tab === 'log') return api('/api/estimates/prices/log').then(function (j) { S.log = j.rows; });
    return Promise.resolve();
  }
  function setTab(tab, focus) {
    S.tab = tab;
    Array.prototype.forEach.call($('epTabs').querySelectorAll('[role=tab]'), function (b) {
      var on = b.getAttribute('data-tab') === tab;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
      b.tabIndex = on ? 0 : -1;
      if (on) { $('epPane').setAttribute('aria-labelledby', b.id); if (focus) b.focus(); }
    });
    store('gw.ep.tab', tab);
    msg('');
    $('epStats').innerHTML = ''; $('epFilters').innerHTML = '';
    empty(6, '불러오는 중…');
    return ensure(tab).then(render).catch(function (e) { empty(6, e.message); });
  }

  // ── 오른쪽 창 ──
  var box = $('epDrawer'), opener = null, cur = null;
  function openDrawer(title) {
    box.hidden = false;
    document.body.classList.add('gw-drawer-open');
    $('epDrawerTitle').textContent = title;
    $('epDrawerTitle').focus();
  }
  function closeDrawer() {
    box.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    cur = null;
    if (opener && document.contains(opener)) opener.focus();
  }
  function trapTab(e) {
    if (e.key !== 'Tab' || box.hidden) return;
    var panel = box.querySelector('.gw-drawer-panel');
    var items = Array.prototype.filter.call(
      panel.querySelectorAll('a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'),
      function (el) { return el.offsetParent !== null; });
    if (!items.length) return;
    var first = items[0], last = items[items.length - 1], c = document.activeElement;
    if (!panel.contains(c)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (c === first || c === $('epDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && c === last) { e.preventDefault(); first.focus(); }
  }
  function dmsg(text, kind) {
    var el = $('epDMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text ? ' ' + (kind || 'info') : '');
    el.textContent = text || '';
    if (text && el.scrollIntoView) el.scrollIntoView({ block: 'nearest' });
  }
  // 칸: [이름, 화면 이름, 종류(text·won·vat·bool·choice·date·month·pct·area), 고를 것]
  function field(f, v, ro) {
    var name = f[0], label = f[1], kind = f[2], wide = kind === 'area' ? ' class="wide"' : '';
    var dis = ro ? ' disabled' : '';
    var input;
    if (kind === 'won' || kind === 'won_signed' || kind === 'pct') {
      input = '<input type="text" inputmode="' + (kind === 'pct' ? 'decimal' : 'numeric') + '" class="form-control form-control-sm" data-num name="' + name +
        '" autocomplete="off" value="' + esc(kind === 'pct' ? (v == null ? '' : v) : won(v)) + '"' + dis + '>';
    } else if (kind === 'vat') {
      var vv = v == null ? '' : String(v);
      input = '<select class="form-select form-select-sm" name="' + name + '"' + dis + '>' +
        [['1', 'VAT 포함'], ['0', 'VAT 별도'], ['', '모름']].map(function (o) {
          return '<option value="' + o[0] + '"' + (o[0] === vv ? ' selected' : '') + '>' + o[1] + '</option>';
        }).join('') + '</select>';
    } else if (kind === 'bool') {
      input = '<select class="form-select form-select-sm" name="' + name + '"' + dis + '>' +
        '<option value="1"' + (v ? ' selected' : '') + '>씀</option><option value="0"' + (v ? '' : ' selected') + '>쓰지 않음</option></select>';
    } else if (kind === 'choice') {
      input = '<select class="form-select form-select-sm" name="' + name + '"' + dis + '>' + f[3].map(function (o) {
        return '<option value="' + esc(o[0]) + '"' + (String(o[0]) === String(v) ? ' selected' : '') + '>' + esc(o[1]) + '</option>';
      }).join('') + '</select>';
    } else if (kind === 'area') {
      input = '<textarea class="form-control form-control-sm" rows="2" name="' + name + '" maxlength="200"' + dis + '>' + esc(v) + '</textarea>';
    } else {
      input = '<input type="' + (kind === 'date' ? 'date' : 'text') + '" class="form-control form-control-sm" name="' + name +
        '" autocomplete="off" maxlength="200"' + (kind === 'month' ? ' placeholder="2026-12" pattern="\\d{4}-\\d{2}"' : '') +
        ' value="' + esc(v) + '"' + dis + '>';
    }
    return '<label' + wide + '>' + esc(label) + input + '</label>';
  }
  function form(id, fields, row, ro, submitText) {
    return '<form class="gw-vm-form gw-ep-form" id="' + id + '">' + fields.map(function (f) { return field(f, row[f[0]], ro); }).join('') +
      (ro ? '' : '<div class="gw-ep-form-actions"><button type="submit" class="btn btn-sm btn-primary">' + esc(submitText || '저장') + '</button>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-close>닫기</button></div>') + '</form>';
  }
  function changes(formEl, row) {
    var out = {};
    Array.prototype.forEach.call(formEl.elements, function (el) {
      if (!el.name) return;
      var before = row[el.name], v = el.value;
      var b = before == null ? '' : String(before);
      if (el.hasAttribute('data-num')) { v = v.replace(/,/g, '').trim(); b = b.replace(/,/g, ''); }
      if (el.name === 'buy_vat_included' || el.name === 'active') b = before == null ? '' : String(Number(before));
      if (v !== b) out[el.name] = v;
    });
    return out;
  }
  function historyBox(tbl, id) {
    var el = $('epHist');
    if (!el) return;
    api('/api/estimates/prices/log?tbl=' + tbl + '&row=' + id).then(function (j) {
      el.innerHTML = j.rows.length ? '<ul class="gw-ep-hist">' + j.rows.slice(0, 20).map(function (x) {
        return '<li><span class="gw-ep-when">' + esc((x.at || '').slice(0, 16)) + '</span> ' + esc(x.actor) + ' · ' +
          esc(ACTION_LABEL[x.action] || x.action) + (x.field ? ' ' + esc(fieldLabel(x)) + ': ' + esc(x.before == null ? '(빈 칸)' : x.before) + ' → ' + esc(x.after == null ? '(빈 칸)' : x.after) : '') + '</li>';
      }).join('') + '</ul>' : '<p class="text-muted small mb-0">고친 기록이 없어요.</p>';
    }).catch(function (e) { el.innerHTML = '<p class="text-danger small mb-0">' + esc(e.message) + '</p>'; });
  }
  function shell(inner, tbl, id) {
    return '<div class="gw-vh-msg" id="epDMsg" role="status" aria-live="polite"></div>' + inner +
      (tbl ? '<section class="gw-vm-sec"><h3>고친 기록</h3><div id="epHist"><p class="text-muted small mb-0">불러오는 중…</p></div></section>' : '');
  }

  var ITEM_FIELDS = function () {
    return [['category', '구분', 'choice', Object.keys(S.meta.categories).map(function (k) { return [k, S.meta.categories[k]]; })],
      ['model', '모델', 'text'], ['kind', '종류', 'text'], ['subkind', '세부', 'text'], ['mode', '냉방·냉난방', 'text'],
      ['direction', '방향', 'text'], ['grade', '등급', 'text'], ['phase', '전기', 'text'], ['material', '자재', 'text'],
      ['pyeong_label', '평형', 'text'], ['multi_capacity_w', '멀티 능력(W)', 'won'], ['list_price', '출하가', 'won'],
      ['buy_price', '거래처 판매가', 'won'], ['buy_vat_included', '거래처 판매가 VAT', 'vat'], ['pipe_spec', '배관', 'text'],
      ['power_cable', '전원선', 'text'], ['breaker', '차단기', 'text'], ['active', '쓰기', 'bool'], ['note', '비고', 'area']];
  };
  var RATE_FIELDS = function () {
    return [['status', '상태', 'choice', Object.keys(S.meta.rate_status).map(function (k) { return [k, S.meta.rate_status[k]]; })],
      ['price', '판매 단가', 'won'], ['name', '항목', 'text'], ['unit', '단위', 'text'], ['kind_filter', '적용 종류', 'text'],
      ['spec', '규격·조건', 'text'], ['valid_from', '적용 시작일', 'date'], ['cost_vat_incl', '매입 원가(VAT 포함, 받침대 같은 자재)', 'won'],
      ['note', '근거·메모', 'area']];
  };
  var LABOR_FIELDS = [['price', '도급 단가', 'won_signed'], ['unit', '단위', 'text'], ['name', '품명', 'text'], ['spec', '규격', 'text'],
    ['active', '쓰기', 'bool'], ['remark', '비고', 'area']];

  function openItem(id) {
    var it = S.items.filter(function (x) { return x.id === id; })[0];
    if (!it) return;
    var ro = S.book.status !== 'draft';
    cur = { kind: 'item', row: it };
    openDrawer(it.model || '제품');
    var calc = '<p class="gw-ep-calc">판매 단가 <b>' + (it.category === 'single' ? (it.sale == null ? '모름' : won(it.sale) + '원') : '정하지 않음') +
      '</b> · 원가 <b>' + (it.cost == null ? '모름' : won(it.cost) + '원') + '</b></p>';
    var note = ro ? '<p class="gw-vh-msg info">' + esc(S.book.status_label) + '인 판은 고칠 수 없어요. [판 복사]로 새 판을 만들어 고친 뒤 [사용 시작]을 눌러 주세요.</p>' : '';
    $('epDrawerBody').innerHTML = shell(note + calc + form('epFormItem', ITEM_FIELDS(), it, ro), 'est_price_item', it.id);
    historyBox('est_price_item', it.id);
  }
  function openRate(id) {
    var r = (S.rates || []).filter(function (x) { return x.id === id; })[0];
    if (!r) return;
    cur = { kind: 'rate', row: r };
    openDrawer(r.name + (r.spec ? ' · ' + r.spec : ''));
    $('epDrawerBody').innerHTML = shell('<p class="text-muted small">출처: ' + esc(r.source || '-') + '</p>' + form('epFormRate', RATE_FIELDS(), r, false), 'est_sale_rate', r.id);
    historyBox('est_sale_rate', r.id);
  }
  function openLabor(id) {
    var r = (S.labor || []).filter(function (x) { return x.id === id; })[0];
    if (!r) return;
    cur = { kind: 'labor', row: r };
    openDrawer(r.trade + ' · ' + r.name);
    $('epDrawerBody').innerHTML = shell('<p class="text-muted small">' + esc(r.code) + ' · 양식 ' + esc(r.source_version) + '</p>' +
      form('epFormLabor', LABOR_FIELDS, r, false), 'est_labor_item', r.id);
    historyBox('est_labor_item', r.id);
  }
  function openBookEdit() {
    var b = S.book;
    cur = { kind: 'book', row: b };
    openDrawer('판 정보 고치기');
    var ro = b.status !== 'draft';
    var fields = ro ? [['note', '메모', 'area']] : [['title', '판 이름', 'text'], ['base_month', '기준 달', 'month'],
      ['default_discount_pct', '기본 할인율(%)', 'pct'], ['note', '메모', 'area']];
    $('epDrawerBody').innerHTML = shell((ro ? '<p class="gw-vh-msg info">' + esc(b.status_label) + '인 판은 메모만 바꿀 수 있어요.</p>' : '') +
      form('epFormBook', fields, b, false), 'est_price_book', b.id);
    historyBox('est_price_book', b.id);
  }
  function openBookCopy() {
    var b = S.book;
    cur = { kind: 'copy', row: b };
    openDrawer('판 복사');
    $('epDrawerBody').innerHTML = shell('<p class="small">' + esc(bookLabel(b)) + '의 줄 ' + S.items.length + '개를 새 초안으로 옮겨요. 고친 뒤 [사용 시작]을 누르면 지금 쓰는 판 대신 쓰여요.</p>' +
      form('epFormCopy', [['title', '새 판 이름', 'text'], ['base_month', '기준 달', 'month']],
        { title: b.title + ' (복사)', base_month: b.base_month }, false, '복사'), '', 0);
  }
  function activate() {
    var b = S.book;
    if (!b || !window.confirm(bookLabel(b) + '\n\n이 판으로 사용을 시작할까요? 같은 브랜드·거래처의 지금 쓰는 판은 지난 판이 돼요.')) return;
    msg('');
    post('/api/estimates/prices/books/' + b.id + '/activate', {}).then(function (j) {
      var ok = '사용을 시작했어요.' + (j.retired && j.retired.length ? ' 지난 판으로 바뀐 판: ' + j.retired.length + '개' : '');
      msg(ok, 'ok');
      return loadMeta().catch(function () { msg(ok + ' 다만 표를 다시 불러오지 못했어요. 새로 고쳐 주세요.', 'err'); });
    }, function (e) { msg(e.message, 'err'); });
  }

  box.addEventListener('submit', function (e) {
    e.preventDefault();
    if (!cur) return;
    var f = e.target, btn = f.querySelector('button[type=submit]');
    var url, body, after, done = '저장했어요.';
    if (cur.kind === 'copy') {
      var d = changes(f, {});
      url = '/api/estimates/prices/books/' + cur.row.id + '/copy';
      body = { title: d.title || '', base_month: d.base_month || '' };
      after = function (j) { return loadMeta().then(function () { return loadBook(j.book_id); }).then(function () { renderItems(); msg('새 초안을 만들었어요. 고친 뒤 [사용 시작]을 눌러 주세요.', 'ok'); }); };
    } else {
      var ch = changes(f, cur.row);
      if (!Object.keys(ch).length) { dmsg('바뀐 칸이 없어요.', 'info'); return; }
      body = { changes: ch, version: cur.row.version };
      if (cur.kind === 'item') { url = '/api/estimates/prices/items/' + cur.row.id + '/edit'; after = function () { return loadBook(S.bookId); }; }
      else if (cur.kind === 'rate') { url = '/api/estimates/prices/rates/' + cur.row.id + '/edit'; after = function () { S.rates = null; return ensure('rates').then(render); }; }
      else if (cur.kind === 'labor') { url = '/api/estimates/prices/labor/' + cur.row.id + '/edit'; after = function () { S.labor = null; return ensure('labor').then(render); }; }
      else if (cur.kind === 'book') { url = '/api/estimates/prices/books/' + cur.row.id + '/edit'; after = function () { return loadMeta(); }; }
    }
    btn.disabled = true;
    var isCopy = cur.kind === 'copy';
    post(url, body).then(function (j) {
      // 저장은 이미 됐다 — 결과를 먼저 알리고, 표 다시 불러오기가 실패해도 저장 실패처럼 보이지 않게 따로 알린다
      closeDrawer();
      if (!isCopy) msg(done, 'ok');
      return after(j).catch(function () {
        msg((isCopy ? '새 초안을 만들었어요.' : done) + ' 다만 표를 다시 불러오지 못했어요. 새로 고쳐 주세요.', 'err');
      });
    }, function (err) {
      if (err.stale && !isCopy) {
        // 다른 사람이 먼저 고침 — 표를 새 값으로 불러와야 다시 열었을 때 같은 충돌이 되풀이되지 않는다
        closeDrawer();
        msg(err.message + ' 표를 새 값으로 다시 불러왔어요. 다시 열어 고쳐 주세요.', 'err');
        return after().catch(function () { msg(err.message + ' 새로 고쳐 주세요.', 'err'); });
      }
      dmsg(err.message, 'err'); btn.disabled = false;
    });
  });
  box.addEventListener('click', function (ev) {
    if (ev.target.closest('[data-close]')) closeDrawer();
  });
  document.addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape' && !box.hidden) closeDrawer();
    trapTab(ev);
  });

  // ── 표·거르기·탭 사건 ──
  function openRow(tr) {
    var id = Number(tr.getAttribute('data-id'));
    opener = tr;
    if (S.tab === 'items') openItem(id);
    else if (S.tab === 'rates') openRate(id);
    else if (S.tab === 'labor') openLabor(id);
  }
  $('epRows').addEventListener('click', function (ev) {
    var tr = ev.target.closest('tr[data-id]');
    if (tr) openRow(tr);
  });
  $('epRows').addEventListener('keydown', function (ev) {
    var tr = ev.target.closest('tr[data-id]');
    if (tr && (ev.key === 'Enter' || ev.key === ' ')) { ev.preventDefault(); openRow(tr); }
  });
  var FMAP = { epFCat: 'cat', epFKind: 'kind', epFPy: 'py', epFSt: 'st', epFCode: 'code', epFTrade: 'trade', epFQ: 'q' };
  function onFilter(ev) {
    var key = FMAP[ev.target.id];
    if (!key) return;
    var f = S.f[S.tab];
    f[key] = ev.target.value;
    if (S.tab === 'items' && key === 'cat') { f.kind = ''; f.py = ''; }
    if (S.tab === 'items' && key === 'kind') f.py = '';
    var keepFocus = ev.target.id === 'epFQ', pos = ev.target.selectionStart;
    render();
    if (keepFocus && $('epFQ')) { $('epFQ').focus(); try { $('epFQ').setSelectionRange(pos, pos); } catch (e) { /* type=search 일부 브라우저 */ } }
  }
  $('epFilters').addEventListener('change', function (ev) { if (ev.target.id !== 'epFQ') onFilter(ev); });
  $('epFilters').addEventListener('input', function (ev) { if (ev.target.id === 'epFQ') onFilter(ev); });
  $('epFilters').addEventListener('click', function (ev) {
    var more = ev.target.closest('#epFMore');
    if (more) {
      var open = !$('epFilters').classList.contains('open');
      $('epFilters').classList.toggle('open', open);
      more.setAttribute('aria-expanded', open ? 'true' : 'false');
      return;
    }
    if (ev.target.id !== 'epFReset') return;
    var f = S.f[S.tab];
    Object.keys(f).forEach(function (k) { f[k] = ''; });
    render();
  });
  var bookBar = $('epBook');
  if (bookBar) {
    bookBar.addEventListener('change', function (ev) {
      if (ev.target.id === 'epBookSel') { S.f.items = { cat: '', kind: '', py: '', q: '' }; loadBook(ev.target.value).catch(function (e) { msg(e.message, 'err'); }); }
    });
    bookBar.addEventListener('click', function (ev) {
      var pk = ev.target.closest('[data-book]');
      if (pk) {
        if (String(pk.getAttribute('data-book')) !== String(S.bookId)) {
          S.f.items = { cat: '', kind: '', py: '', q: '' };
          loadBook(pk.getAttribute('data-book')).catch(function (e) { msg(e.message, 'err'); });
        }
        return;
      }
      var b = ev.target.closest('[data-act]');
      if (!b || !S.book) return;
      opener = b;
      var act = b.getAttribute('data-act');
      if (act === 'book-edit') openBookEdit();
      else if (act === 'book-copy') openBookCopy();
      else if (act === 'book-activate') activate();
    });
  }
  $('epTabs').addEventListener('click', function (ev) {
    var b = ev.target.closest('[role=tab]');
    if (b) setTab(b.getAttribute('data-tab'));
  });
  $('epTabs').addEventListener('keydown', function (ev) {
    if (ev.key !== 'ArrowRight' && ev.key !== 'ArrowLeft') return;
    var tabs = Array.prototype.slice.call($('epTabs').querySelectorAll('[role=tab]'));
    var i = tabs.findIndex(function (t) { return t.getAttribute('data-tab') === S.tab; });
    var n = tabs[(i + (ev.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length];
    ev.preventDefault();
    setTab(n.getAttribute('data-tab'), true);
  });

  loadMeta().then(function () {
    var t = load('gw.ep.tab');
    return setTab(['items', 'rates', 'labor', 'log'].indexOf(t) !== -1 ? t : 'items');
  }).catch(function (e) { msg(e.message, 'err'); empty(6, e.message); });
})();
