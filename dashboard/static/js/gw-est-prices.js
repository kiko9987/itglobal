/* 그룹웨어 견적 단가(12-03 다시 잡기, 시안 s4) — 제품 단가(모델 한 줄 표 + 받은 기록 + 받은 단가 넣기) · 판매 기준가 · 도급비.
   규칙은 services/est_products.py(모델 단가)·services/estimates.py(판매 기준가·도급비). 서버에서 온 글자는 모두 esc() 로만 넣는다.
   판매 기준가·도급비 탭은 옛 화면(gw-estimate-prices.js)과 같은 API·같은 동작 — 판(단가표)과 '고친 기록' 탭만 없앴다. */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  if (!$('pxPage') || !$('pxRows')) return;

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
    }, function () {
      throw new Error(method === 'GET' ? '서버에 닿지 못했어요. 인터넷 연결을 확인한 뒤 새로 고쳐 주세요.'
        : '서버에 닿지 못했어요. 저장됐는지 새로 고쳐 확인해 주세요.');
    });
  }
  function post(url, body) {
    return api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  }
  function msg(text, kind) {
    var el = $('pxMsg');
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
  function md(d) { var m = /^\d{4}-(\d{2})-(\d{2})/.exec(d || ''); return m ? m[1] + '-' + m[2] : (d || ''); }
  function today() {
    var d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function daysAgo(d) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(d || '');
    if (!m) return Infinity;
    return Math.floor((Date.now() - new Date(+m[1], +m[2] - 1, +m[3]).getTime()) / 86400000);
  }
  var STALE_DAYS = 31;

  var S = {
    tab: 'products', meta: null,
    prod: null,          // {ready, rows, brands, sources, categories, tiers, ...}
    sel: null,           // 고른 모델 id
    detail: null,
    rates: null, labor: null,
    f: { products: { brand: '', cat: '', q: '', stale: false }, rates: { st: '', code: '', q: '' }, labor: { trade: '', q: '' } }
  };

  // ══ 제품 단가 ══════════════════════════════════════════════════════
  function kindText(p) {
    var k = [p.kind, p.subkind].filter(Boolean).join(' ');
    return k + (p.mode ? ' · ' + p.mode : '');
  }
  function modelHtml(p) {
    return esc(p.model) + (p.variant ? '<span class="gw-px-var">' + esc(p.variant) + '</span>' : '');
  }
  function vatNote(v) {
    return v === 0 ? '<small class="gw-px-vat">VAT 별도</small>' : v == null ? '<small class="gw-px-vat">VAT ?</small>' : '';
  }
  function recvCard(g) {
    var title = g.kind === 'quote_photo' ? g.vendor + ' 견적 사진 ' + g.count + '장' : (g.title || g.vendor + ' ' + g.kind_label);
    var st, todo = false;
    if (g.pending) { st = '확인 전 ' + g.pending + '줄'; todo = true; }
    else if (g.vat_unknown) { st = 'VAT 포함 여부 모름 ' + g.vat_unknown + '줄'; todo = true; }
    else if (g.kind === 'monthly' && daysAgo(g.received_on) > STALE_DAYS) st = '한 달 지남 · 새 표 물어보기';
    else st = /스크립트/.test(g.created_by || '') ? '예전 단가표에서 옮김' : (g.created_by ? g.created_by + ' 넣음' : g.kind_label);
    return '<div class="gw-px-rcard"><b>' + esc(title) + '</b><span class="gw-px-rmeta">' + esc(md(g.received_on)) + ' · ' +
      esc(g.prices) + '줄</span><span class="gw-px-rst' + (todo ? ' todo' : '') + '">' + esc(st) + '</span></div>';
  }
  var RECV_FIRST = 4;
  function renderRecv() {
    var box = $('pxRecv');
    if (!box) return;
    var src = (S.prod && S.prod.sources) || [];
    box.hidden = !src.length;
    // 한 줄에 RECV_FIRST 건만(시안 '최근 몇 건만 한눈에') — 나머지는 [더 보기]로 펼침. 가로 스크롤 없음(12-03 총괄 검수)
    var more = src.length - RECV_FIRST, open = S.recvOpen && more > 0;
    box.innerHTML = src.slice(0, open ? src.length : RECV_FIRST).map(recvCard).join('') +
      (more > 0 ? '<button type="button" class="gw-px-rmore" data-act="recv-more" aria-expanded="' + open + '">' +
        (open ? '접기' : '더 보기 ' + more + '건') + '</button>' : '');
  }
  function prodRows() {
    var f = S.f.products, q = norm(f.q);
    return (S.prod.rows || []).filter(function (p) {
      if (f.brand && p.brand !== f.brand) return false;
      if (f.cat && p.category !== f.cat) return false;
      if (f.stale && daysAgo(p.last_received) <= STALE_DAYS) return false;
      if (q && norm([p.model, p.variant, p.model_raw, p.kind, p.subkind, p.mode, p.pyeong_label, p.note].join(' ')).indexOf(q) === -1) return false;
      return true;
    });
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
  function renderProdFilters() {
    var f = S.f.products, rows = S.prod.rows || [];
    var cats = uniq(rows.filter(function (p) { return !f.brand || p.brand === f.brand; }).map(function (p) { return p.category; }))
      .map(function (c) { return [c, S.prod.categories[c] || c]; });
    $('pxFilters').innerHTML = sel('pxFBrand', '브랜드', '브랜드 전체', S.prod.brands || [], f.brand) +
      sel('pxFCat', '구분', '구분 전체', cats, f.cat) +
      search('pxFQ', '모델·종류 찾기…', '모델이나 종류로 찾기', f.q) +
      '<label class="gw-px-chk"><input type="checkbox" id="pxFStale"' + (f.stale ? ' checked' : '') + '> 한 달 넘게 안 받은 것만</label>' +
      '<span class="gw-ap-count" id="pxCount" aria-live="polite"></span>';
  }
  function renderProdRows() {
    var rows = prodRows(), all = (S.prod.rows || []).length;
    var cnt = $('pxCount');
    if (cnt) cnt.textContent = rows.length === all ? all + '개' : all + '개 중 ' + rows.length + '개';
    if (!rows.length) {
      $('pxRows').innerHTML = '<tr><td colspan="9" class="gw-empty">' + (all ? '조건에 맞는 모델이 없어요.' : '아직 받은 단가가 없어요.') + '</td></tr>';
      return;
    }
    $('pxRows').innerHTML = rows.map(function (p) {
      var on = p.id === S.sel;
      var cls = [on ? 'sel' : '', p.active ? '' : 'gw-ep-off'].filter(Boolean).join(' ');
      var times = p.n_prices + (p.n_pending ? '<small class="gw-px-vat">확인 전 ' + p.n_pending + '</small>' : '');
      var stale = daysAgo(p.last_received) > STALE_DAYS;
      return '<tr tabindex="0" role="button" data-id="' + p.id + '"' + (cls ? ' class="' + cls + '"' : '') + ' aria-pressed="' + on + '"' +
        ' aria-label="' + esc(p.model + (p.variant ? ' ' + p.variant : '') + ' 받은 기록 보기') + '">' +
        '<td class="c">' + esc(p.brand) + '</td><td class="c">' + esc(p.category_label) + '</td>' +
        '<td class="gw-px-mdl">' + modelHtml(p) + (p.active ? '' : ' <span class="gw-px-var">쓰지 않음</span>') + '</td>' +
        '<td>' + esc(kindText(p)) + '</td><td class="c">' + esc(p.pyeong_label) + '</td>' +
        (p.normal == null ? '<td class="num muted">—</td>' : '<td class="num">' + won(p.normal) + vatNote(p.normal_vat) + '</td>') +
        (p.volume == null ? '<td class="num muted">—</td>' : '<td class="num">' + won(p.volume) + '</td>') +
        '<td class="c' + (stale ? ' gw-px-old' : '') + '">' + esc(p.last_received ? md(p.last_received) : '—') + '</td>' +
        '<td class="c">' + times + '</td></tr>';
    }).join('');
  }
  function sideEmpty() {
    var rows = (S.prod && S.prod.rows) || [];
    var noNormal = rows.filter(function (p) { return p.active && p.normal == null; }).length;
    var pend = rows.reduce(function (a, p) { return a + (p.n_pending || 0); }, 0);
    var stale = rows.filter(function (p) { return p.active && daysAgo(p.last_received) > STALE_DAYS; }).length;
    $('pxSide').innerHTML = '<h2 id="pxSideH" class="gw-px-sh">받은 기록</h2>' +
      '<p class="gw-px-hint">표에서 모델을 누르면 그 모델이 언제 어디서 얼마로 들어왔는지 보여요.</p>' +
      '<dl class="gw-px-sum">' +
        '<div><dt>모델</dt><dd>' + rows.length + '개</dd></div>' +
        '<div><dt>일반가가 없는 모델</dt><dd>' + noNormal + '개</dd></div>' +
        '<div><dt>확인 전 단가</dt><dd>' + pend + '줄</dd></div>' +
        '<div><dt>한 달 넘게 안 받은 모델</dt><dd>' + stale + '개</dd></div>' +
      '</dl>';
  }
  function histItem(r, normal) {
    var src = r.source_label || '';
    var sub = [];
    if (r.source_title && r.source_kind !== 'quote_photo' && r.source_title !== r.vendor + ' ' + src) sub.push(r.source_title);
    if (r.source_total) sub.push('견적 합계 ' + (r.source_total / 10000).toLocaleString('ko-KR', { maximumFractionDigits: 1 }) + '만');
    if (r.qty) sub.push(Number(r.qty) + '대');
    if (r.est_no) sub.push('견적 ' + r.est_no);
    if (r.file_ref) sub.push(String(r.file_ref).split(/[\/]/).pop());
    var tier = r.tier_label;
    if (r.tier === 'volume' && normal && normal.tier === 'normal' && normal.price) tier += ' (' + (r.price / normal.price * 100).toFixed(1) + '%)';
    var flags = [];
    if (r.status !== 'confirmed') flags.push(r.status_label);
    if (r.vat === 0) flags.push('VAT 별도'); else if (r.vat == null) flags.push('VAT ?');
    if (r.in_use) flags.push('지금 씀');
    return '<li' + (r.status !== 'confirmed' ? ' class="pend"' : '') + '><span class="d">' + esc(md(r.received_on)) + '</span>' +
      '<span class="s">' + esc(r.vendor + ' ' + src) + (sub.length ? '<small>' + esc(sub.join(' · ')) + '</small>' : '') +
      (r.note && r.note !== (S.detail && S.detail.product.pyeong_label) ? '<small>' + esc(r.note) + '</small>' : '') + '</span>' +
      '<span class="v">' + won(r.price) + '<small>' + esc(tier) + (flags.length ? ' · ' + esc(flags.join(' · ')) : '') + '</small></span></li>';
  }
  function renderSide() {
    var d = S.detail;
    if (!d) { sideEmpty(); return; }
    var p = d.product, n = d.normal, v = d.volume;
    var sub = [p.brand, kindText(p), p.pyeong_label, p.category_label].filter(Boolean).join(' · ');
    var nBox = n && n.tier === 'normal'
      ? '<b>' + won(n.price) + '원</b><span>' + esc(n.vendor + ' · ' + md(n.received_on)) + (n.vat === 0 ? ' · VAT 별도' : n.vat == null ? ' · VAT ?' : '') + '</span>'
      : '<b class="muted">없음</b><span>' + (n ? '물량 할인가만 받았어요' : '확인한 값이 없어요') + '</span>';
    var vBox = v && v.tier === 'volume'
      ? '<b>' + won(v.price) + '원</b><span>' + esc(v.vendor + ' · ' + md(v.received_on)) + '</span>'
      : '<b class="muted">—</b><span>받은 적 없음</span>';
    var hist = d.history || [];
    $('pxSide').innerHTML =
      '<div class="gw-px-sidehead"><h2 id="pxSideH" class="gw-px-sh" tabindex="-1">' + modelHtml(p) + '</h2>' +
      '<button type="button" class="gw-ex-link" data-act="side-close">닫기</button></div>' +
      '<p class="gw-px-sidesub">' + esc(sub) + '</p>' +
      '<div class="gw-px-now"><div><small>일반가 (지금 견적에 쓰는 값)</small>' + nBox + '</div>' +
      '<div><small>물량 할인가 (큰 건)</small>' + vBox + '</div></div>' +
      '<h3 class="gw-px-h3">받은 기록 <span class="muted">' + hist.length + '번</span></h3>' +
      (hist.length ? '<ul class="gw-px-hist">' + hist.map(function (r) { return histItem(r, n); }).join('') + '</ul>'
        : '<p class="gw-px-hint">받은 기록이 없어요.</p>') +
      '<p class="gw-vh-foot">물량 할인은 같은 모델 일반가보다 3~5% 낮고 견적 합계가 큰 쪽이에요. \'확인 전\' 값은 견적 기본값에 쓰지 않아요.</p>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-for">이 모델 받은 단가 넣기</button>';
  }
  var detailSeq = 0;
  function pick(id, focusSide) {
    S.sel = id;
    var my = ++detailSeq;
    renderProdRows();
    $('pxSide').innerHTML = '<p class="gw-px-hint">불러오는 중…</p>';
    return api('/api/estimates/prices/products/' + id).then(function (j) {
      if (my !== detailSeq) return;
      S.detail = j;
      renderSide();
      if (focusSide && $('pxSideH')) $('pxSideH').focus();
    }).catch(function (e) {
      if (my !== detailSeq) return;
      S.detail = null;
      $('pxSide').innerHTML = '<p class="gw-px-err">' + esc(e.message) + '</p>';
    });
  }
  function unpick() {
    detailSeq++;
    var was = S.sel;
    S.sel = null; S.detail = null;
    renderProdRows(); sideEmpty();
    var tr = was != null && $('pxRows').querySelector('tr[data-id="' + was + '"]');
    if (tr) tr.focus();
  }
  function renderProducts() {
    $('pxProd').hidden = false; $('pxOther').hidden = true;
    var add = $('pxAddBtn');
    if (!S.prod) return;
    if (!S.prod.ready) {
      if (add) add.hidden = true;
      $('pxRecv').hidden = true;
      $('pxFilters').innerHTML = '';
      $('pxRows').innerHTML = '<tr><td colspan="9" class="gw-empty">단가를 모델별 표로 옮기기 전이에요. 옮기면 여기에 모델마다 한 줄씩 보여요.</td></tr>';
      $('pxSide').innerHTML = '';
      return;
    }
    if (add) add.hidden = false;
    renderRecv();
    renderProdFilters();
    renderProdRows();
    if (S.detail && S.detail.product && S.detail.product.id === S.sel) renderSide(); else sideEmpty();
  }
  function loadProducts() {
    return api('/api/estimates/prices/products').then(function (j) {
      (j.rows || []).forEach(function (p, i) { p._i = i; });
      var CAT = { single: 0, multi_out: 1, multi_in: 2, accessory: 3, other: 4 }, BR = { 'LG': 0, '삼성': 1, '캐리어': 2 };
      (j.rows || []).sort(function (a, b) {      // 브랜드 → 싱글·실외기·실내기·부속 → 서버 순서(평형·모델)
        return ((BR[a.brand] == null ? 9 : BR[a.brand]) - (BR[b.brand] == null ? 9 : BR[b.brand])) ||
          ((CAT[a.category] == null ? 9 : CAT[a.category]) - (CAT[b.category] == null ? 9 : CAT[b.category])) || (a._i - b._i);
      });
      S.prod = j;
      var ids = (j.rows || []).map(function (p) { return p.id; });
      if (S.sel != null && ids.indexOf(S.sel) === -1) { S.sel = null; S.detail = null; }
    });
  }

  // ── 받은 단가 넣기(오른쪽 넓은 창) ──
  var ADD = null;   // {token, rows:[{k, text, tier, price, vat, note, cat, kind, py}], brand}
  var rowSeq = 0;
  function productIndex(brand) {
    var map = {};
    (S.prod.rows || []).forEach(function (p) {
      if (p.brand !== brand) return;
      map[p.model + (p.variant ? ' · ' + p.variant : '')] = p;
    });
    return map;
  }
  function newRow(text) { return { k: ++rowSeq, text: text || '', tier: 'normal', price: '', vat: '1', note: '', cat: '', kind: '', py: '' }; }
  function openAdd(prefill) {
    var brands = S.prod.brands || [];
    var brand = prefill ? prefill.brand : (S.f.products.brand || brands[0] || '');
    ADD = {
      token: 'rx' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10),
      kind: 'manual', brand: brand, vendor: (S.prod.default_vendor || {})[brand] || '', received_on: today(),
      title: '', file_ref: '',
      rows: [newRow(prefill ? prefill.model + (prefill.variant ? ' · ' + prefill.variant : '') : '')]
    };
    openDrawer('받은 단가 넣기', true);
    renderAdd();
    var first = $('pxDrawerBody').querySelector('[data-r="text"]');
    if (first && !prefill) first.focus();
    else { var pr = $('pxDrawerBody').querySelector('[data-r="price"]'); if (pr) pr.focus(); }
  }
  function addRowHtml(r, idx) {
    var p = idx[r.text];
    var known = !!p;
    var hint = !r.text ? '' : known
      ? '<span class="gw-px-known">' + esc([p.category_label, kindText(p), p.pyeong_label].filter(Boolean).join(' · ')) +
        (p.normal != null ? ' · 지금 일반가 ' + won(p.normal) : '') + '</span>'
      : '<span class="gw-px-new">새 모델이에요 — 아래 구분을 골라 주세요</span>';
    var cats = S.prod.categories || {};
    var extra = r.text && !known
      ? '<tr class="gw-px-newrow" data-k="' + r.k + '"><td></td><td colspan="5"><div class="gw-px-newf">' +
        '<label>구분<select class="form-select form-select-sm" data-r="cat"><option value="">고르기</option>' +
          Object.keys(cats).map(function (c) { return '<option value="' + esc(c) + '"' + (r.cat === c ? ' selected' : '') + '>' + esc(cats[c]) + '</option>'; }).join('') +
        '</select></label>' +
        '<label>종류<input type="text" class="form-control form-control-sm" data-r="kind" maxlength="60" autocomplete="off" value="' + esc(r.kind) + '" placeholder="예: 천장형 4WAY"></label>' +
        '<label>평형·마력<input type="text" class="form-control form-control-sm" data-r="py" maxlength="20" autocomplete="off" value="' + esc(r.py) + '" placeholder="예: 18평, 4HP"></label>' +
        '</div></td></tr>'
      : '';
    return '<tr data-k="' + r.k + '">' +
      '<td><input type="text" class="form-control form-control-sm" data-r="text" list="pxModels" autocomplete="off" spellcheck="false" maxlength="100" aria-label="모델" value="' + esc(r.text) + '">' + hint + '</td>' +
      '<td><select class="form-select form-select-sm" data-r="tier" aria-label="단가 구분">' +
        [['normal', '일반'], ['volume', '물량 할인']].map(function (o) { return '<option value="' + o[0] + '"' + (r.tier === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') +
      '</select></td>' +
      '<td><input type="text" inputmode="numeric" class="form-control form-control-sm gw-px-numin" data-r="price" autocomplete="off" aria-label="받은 단가" value="' + esc(r.price === '' ? '' : won(r.price)) + '"></td>' +
      '<td><select class="form-select form-select-sm" data-r="vat" aria-label="VAT">' +
        [['1', 'VAT 포함'], ['0', 'VAT 별도'], ['', '모름']].map(function (o) { return '<option value="' + o[0] + '"' + (r.vat === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') +
      '</select></td>' +
      '<td><input type="text" class="form-control form-control-sm" data-r="note" maxlength="300" autocomplete="off" aria-label="메모" value="' + esc(r.note) + '"></td>' +
      '<td class="c"><button type="button" class="gw-px-x" data-act="drop-row" aria-label="이 줄 빼기"' + (ADD.rows.length > 1 ? '' : ' disabled') + '>×</button></td>' +
      '</tr>' + extra;
  }
  function renderAdd() {
    if (!ADD) return;
    var idx = productIndex(ADD.brand);
    var brands = S.prod.brands || [];
    var kinds = S.prod.source_kinds || {};
    var opts = Object.keys(idx).sort().map(function (k) { return '<option value="' + esc(k) + '"></option>'; }).join('');
    $('pxDrawerBody').innerHTML =
      '<div class="gw-vh-msg" id="pxDMsg" role="status" aria-live="polite"></div>' +
      '<form id="pxAddForm" class="gw-px-addform" novalidate>' +
        '<div class="gw-px-srcf">' +
          '<fieldset class="gw-px-kind"><legend>자료</legend>' + (S.prod.add_kinds || ['manual', 'monthly']).map(function (k) {
            return '<label><input type="radio" name="kind" value="' + esc(k) + '"' + (ADD.kind === k ? ' checked' : '') + '> ' + esc(kinds[k] || k) + '</label>';
          }).join('') + '</fieldset>' +
          '<label>브랜드<select class="form-select form-select-sm" name="brand">' + brands.map(function (b) {
            return '<option' + (b === ADD.brand ? ' selected' : '') + '>' + esc(b) + '</option>';
          }).join('') + '</select></label>' +
          '<label>거래처<input type="text" class="form-control form-control-sm" name="vendor" maxlength="40" autocomplete="off" value="' + esc(ADD.vendor) + '"></label>' +
          '<label>받은 날<input type="date" class="form-control form-control-sm" name="received_on" value="' + esc(ADD.received_on) + '"></label>' +
          '<label class="wide">자료 이름 <small>비우면 \'거래처 + 자료\'</small><input type="text" class="form-control form-control-sm" name="title" maxlength="80" autocomplete="off" value="' + esc(ADD.title) + '" placeholder="예: 엘림 12월 단가표"></label>' +
          '<label class="wide">사진·파일 이름 <small>나중에 찾을 수 있게</small><input type="text" class="form-control form-control-sm" name="file_ref" maxlength="120" autocomplete="off" value="' + esc(ADD.file_ref) + '"></label>' +
        '</div>' +
        '<datalist id="pxModels">' + opts + '</datalist>' +
        '<table class="gw-px-addt"><thead><tr><th scope="col">모델</th><th scope="col">구분</th><th scope="col">받은 단가</th><th scope="col">VAT</th><th scope="col">메모</th><th scope="col"><span class="visually-hidden">빼기</span></th></tr></thead>' +
        '<tbody id="pxAddRows">' + ADD.rows.map(function (r) { return addRowHtml(r, idx); }).join('') + '</tbody></table>' +
        '<button type="button" class="gw-ex-link" data-act="add-row">+ 줄 더하기</button>' +
        '<div class="gw-ep-form-actions"><button type="submit" class="btn btn-sm btn-primary" id="pxAddSubmit">넣기</button>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-close>닫기</button></div>' +
        '<p class="gw-vh-foot">넣은 값은 지난 값 위에 덮어쓰지 않고 날짜별로 쌓여요. 견적에는 받은 날이 가장 최근인 값을 쓰고, 이미 쓴 견적 금액은 그대로예요.</p>' +
      '</form>';
  }
  function addRowByK(k) { return ADD && ADD.rows.filter(function (r) { return r.k === k; })[0]; }
  function onAddInput(ev) {
    if (!ADD) return;
    var t = ev.target, f = t.getAttribute('data-r');
    if (t.name === 'vendor' || t.name === 'received_on' || t.name === 'title' || t.name === 'file_ref') { ADD[t.name] = t.value; return; }
    if (t.name === 'kind') { ADD.kind = t.value; return; }
    if (t.name === 'brand') {
      var had = ADD.vendor, dv = S.prod.default_vendor || {};
      if (!had || had === dv[ADD.brand]) ADD.vendor = dv[t.value] || '';
      ADD.brand = t.value;
      renderAdd();
      var b = $('pxDrawerBody').querySelector('[name=brand]'); if (b) b.focus();
      return;
    }
    if (!f) return;
    var tr = t.closest('tr[data-k]'), r = tr && addRowByK(Number(tr.getAttribute('data-k')));
    if (!r) return;
    if (f === 'price') { r.price = t.value.replace(/[^\d]/g, ''); if (ev.type === 'change' && r.price) t.value = won(r.price); }
    else r[f] = t.value;
    // 모델 칸은 맞는 모델을 찾았는지(새 모델 칸)가 바뀔 때만 다시 그림 — 쓰는 중에 칸이 다시 그려지면 글자가 끊긴다
    if (f === 'text' && ev.type === 'change') {
      r.text = t.value.trim();
      renderAdd();
      var nx = $('pxDrawerBody').querySelector('tr[data-k="' + r.k + '"] [data-r="price"]');
      if (nx) nx.focus();
    }
  }
  function dmsg(text, kind) {
    var el = $('pxDMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text ? ' ' + (kind || 'info') : '');
    el.textContent = text || '';
    if (text && el.scrollIntoView) el.scrollIntoView({ block: 'nearest' });
  }
  function addPayload() {
    var idx = productIndex(ADD.brand), out = [];
    var used = ADD.rows.filter(function (r) { return r.text || r.price; });
    if (!used.length) return { err: '모델과 받은 단가를 한 줄 이상 적어 주세요.' };
    for (var i = 0; i < used.length; i++) {
      var r = used[i], n = i + 1;
      if (!r.text) return { err: n + '번째 줄: 모델을 적어 주세요.' };
      if (!r.price || Number(r.price) <= 0) return { err: n + '번째 줄: 받은 단가를 적어 주세요.' };
      var row = { price: Number(r.price), vat: r.vat, tier: r.tier, note: r.note };
      var p = idx[r.text];
      if (p) row.product_id = p.id;
      else {
        if (!r.cat) return { err: n + '번째 줄(' + r.text + '): 새 모델의 구분을 골라 주세요.' };
        var parts = r.text.split(' · ');
        row.new_product = { model: parts[0], variant: parts.slice(1).join(' · '), category: r.cat, kind: r.kind, pyeong_label: r.py };
      }
      out.push(row);
    }
    return { rows: out };
  }
  var adding = false;
  function submitAdd() {
    if (!ADD || adding) return;
    var pl = addPayload();
    if (pl.err) { dmsg(pl.err, 'err'); return; }
    if (!ADD.vendor.trim()) { dmsg('거래처를 적어 주세요.', 'err'); return; }
    if (!ADD.received_on) { dmsg('받은 날을 적어 주세요.', 'err'); return; }
    var btn = $('pxAddSubmit');
    adding = true; if (btn) btn.disabled = true;
    dmsg('넣는 중이에요…', 'info');
    var focusId = pl.rows[0].product_id;
    post('/api/estimates/prices/received', {
      source: { client_token: ADD.token, kind: ADD.kind, brand: ADD.brand, vendor: ADD.vendor.trim(), received_on: ADD.received_on,
        title: ADD.title.trim(), file_ref: ADD.file_ref.trim() },
      rows: pl.rows
    }).then(function (j) {
      adding = false;
      ADD = null;
      closeDrawer();
      var text = j.duplicate ? '[넣기]가 두 번 눌려 한 번만 넣었어요.'
        : j.prices + '줄 넣었어요' + (j.products_new ? '(새 모델 ' + j.products_new + '개)' : '') + '.';
      msg(text, 'ok');
      return loadProducts().then(function () {
        renderProducts();
        if (focusId) return pick(focusId);
      }).catch(function (e) { msg(text + ' 다만 표를 다시 불러오지 못했어요. 새로 고쳐 주세요. (' + e.message + ')', 'err'); });
    }, function (e) {
      adding = false; if (btn) btn.disabled = false;
      dmsg(e.message, 'err');
    });
  }

  // ══ 판매 기준가 · 도급비(옛 화면과 같은 API) ═════════════════════════
  function head(cells) {
    $('pxOHead').innerHTML = '<tr>' + cells.map(function (c) {
      return '<th scope="col"' + (c[1] ? ' class="' + c[1] + '"' : '') + '>' + c[0] + '</th>';
    }).join('') + '</tr>';
    return cells.length;
  }
  function stat(k, v, unit, warn) {
    return '<div class="gw-stat' + (warn ? ' gw-ep-warn' : '') + '"><div class="k">' + esc(k) + '</div><div class="v">' + esc(v) +
      (unit ? '<small> ' + esc(unit) + '</small>' : '') + '</div></div>';
  }
  function ocount(n, total) {
    var el = $('pxOCount');
    if (el) el.textContent = n === total ? total + '줄' : total + '줄 중 ' + n + '줄';
  }
  function oempty(cols, text) { $('pxORows').innerHTML = '<tr><td colspan="' + cols + '" class="gw-empty">' + esc(text) + '</td></tr>'; }
  function priceCell(v, why) {
    if (v == null) return '<td class="num"><span class="gw-ep-none">' + esc(why || '비어 있음') + '</span></td>';
    return '<td class="num">' + won(v) + '</td>';
  }
  var RATE_BADGE = { candidate: 'gw-badge-wait', confirmed: 'gw-badge-active', retired: 'gw-badge-flex' };
  function rateKinds(all) {
    var names = {};
    all.forEach(function (r) { (names[r.item_code] = names[r.item_code] || []).push(r.name); });
    return Object.keys(names).map(function (k) { return [k, uniq(names[k]).join(' · ')]; });
  }
  function kindName(code) {
    var k = rateKinds(S.rates || []).filter(function (x) { return x[0] === code; })[0];
    return k ? k[1] : code;
  }
  function visibleRates() {
    var f = S.f.rates, q = norm(f.q);
    return (S.rates || []).filter(function (r) {
      return (!f.st || r.status === f.st) && (!f.code || r.item_code === f.code) &&
        (!q || norm([r.name, r.spec, r.kind_filter, r.note].join(' ')).indexOf(q) !== -1);
    });
  }
  function confirmable(rows, code) {
    var c = rows.filter(function (r) { return r.status === 'candidate' && r.item_code === code; });
    return { ok: c.filter(function (r) { return r.price != null; }), noPrice: c.filter(function (r) { return r.price == null; }).length };
  }
  function confirmBar(rows, code) {
    var box = $('pxConfirm');
    if (!box) return;
    var hasCand = (S.rates || []).some(function (r) { return r.status === 'candidate'; });
    if (!S.rateCodeOk || !hasCand) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    var c = code ? confirmable(rows, code) : { ok: [], noPrice: 0 };
    var searched = !!norm(S.f.rates.q);
    var can = !!code && c.ok.length > 0 && !S.confirming;
    var why = !code ? '종류를 먼저 고르면 그 종류 후보를 한 번에 확정할 수 있어요.'
      : S.confirming ? '확정하는 중이에요…'
      : !c.ok.length ? '이 종류에는 확정할 후보가 없어요.' + (c.noPrice ? ' 판매 단가가 빈 후보 ' + c.noPrice + '줄은 단가를 넣은 뒤 확정해 주세요.' : '')
      : (searched ? '찾기에 걸린 줄만 확정해요.' : '') + (c.noPrice ? ' 판매 단가가 빈 ' + c.noPrice + '줄은 빼요.' : '');
    box.innerHTML = '<button type="button" class="btn btn-sm btn-primary" id="pxConfirmBtn"' + (can ? '' : ' disabled') + '>' +
        (code ? esc(kindName(code)) + (searched ? ' 찾은 후보 확정' : ' 모두 확정') + (c.ok.length ? ' (' + c.ok.length + '줄)' : '') : '이 종류 모두 확정') +
      '</button>' + (why ? '<span class="gw-ep-confirm-why">' + esc(why.trim()) + '</span>' : '');
  }
  function confirmKind() {
    var code = S.f.rates.code;
    if (!code || S.confirming) return;
    var c = confirmable(visibleRates(), code);
    if (!c.ok.length) return;
    var name = kindName(code), searched = !!norm(S.f.rates.q);
    if (!window.confirm(name + (searched ? ' 찾기에 걸린' : '') + ' 후보 ' + c.ok.length + '줄을 확정할까요?\n\n' +
        '이미 확정했거나 안 쓰는 줄' + (c.noPrice ? ', 판매 단가가 빈 줄' : '') + '은 그대로 둬요.')) return;
    S.confirming = true;
    render();
    post('/api/estimates/prices/rates/confirm', { item_code: code, rows: c.ok.map(function (r) { return { id: r.id, version: r.version }; }) })
      .then(function (j) {
        var n = (j.confirmed || []).length, sk = j.skipped || [];
        var text = !sk.length ? name + ' ' + n + '줄을 확정했어요.'
          : name + ' ' + n + '줄을 확정했고 ' + sk.length + '줄은 못 했어요(' + uniq(sk.map(function (x) { return x.why; })).join(', ') + ').';
        return api('/api/estimates/prices/rates').then(function (r2) {
          S.rates = r2.rows; S.confirming = false; render(); msg(text, sk.length ? 'err' : 'ok');
        }, function (e2) {
          S.confirming = false; render();
          msg(text + ' 다만 목록을 다시 불러오지 못해 표는 확정 전 모습이에요. 새로 고쳐 주세요. (' + e2.message + ')', 'err');
        });
      }, function (e) {
        S.confirming = false; render();
        msg(name + ' 확정을 하지 못했어요. ' + e.message, 'err');
      });
  }
  function moreBtn(f) {
    var n = Object.keys(f).filter(function (k) { return k !== 'q' && f[k]; }).length;
    var open = $('pxOFilters').classList.contains('open');
    return '<button type="button" class="gw-chip-more' + (n ? ' on' : '') + '" id="pxFMore" aria-expanded="' + open + '" aria-controls="pxOFilters">' +
      '<i class="fas fa-sliders-h me-1" aria-hidden="true"></i>필터' + (n ? '<b class="gw-chip-more-n">' + n + '</b>' : '') + '</button>';
  }
  function renderRates() {
    var cols = head([['상태', 'c'], ['항목', ''], ['적용 종류', ''], ['규격·조건', ''], ['단위', 'c'], ['판매 단가', 'num'], ['근거·출처', '']]);
    var all = S.rates || [], f = S.f.rates;
    var by = { candidate: 0, confirmed: 0, retired: 0 };
    all.forEach(function (r) { by[r.status] = (by[r.status] || 0) + 1; });
    $('pxStats').innerHTML = stat('후보(미확정)', by.candidate, '개', by.candidate > 0) + stat('확정', by.confirmed, '개') + stat('안 씀', by.retired, '개');
    $('pxOFilters').innerHTML = moreBtn(f) + sel('pxFSt', '상태', '상태 전체', Object.keys(S.meta.rate_status).map(function (k) { return [k, S.meta.rate_status[k]]; }), f.st) +
      sel('pxFCode', '종류', '종류 전체', rateKinds(all), f.code) +
      search('pxFOQ', '항목·규격 찾기…', '항목이나 규격으로 찾기', f.q) +
      '<button type="button" class="gw-chip-reset" id="pxFReset">거르기 풀기</button><span class="gw-ap-count" id="pxOCount" aria-live="polite"></span>';
    var rows = visibleRates();
    ocount(rows.length, all.length);
    confirmBar(rows, f.code);
    if (!rows.length) { oempty(cols, all.length ? '조건에 맞는 항목이 없어요.' : '아직 넣은 판매 기준가가 없어요.'); return; }
    $('pxORows').innerHTML = rows.map(function (r) {
      return '<tr tabindex="0" role="button" data-id="' + r.id + '" aria-label="' + esc(r.name + ' ' + r.spec + ' 고치기') + '">' +
        '<td class="c"><span class="gw-badge ' + (RATE_BADGE[r.status] || '') + '">' + esc(r.status_label) + '</span></td>' +
        '<td>' + esc(r.name) + '</td><td>' + esc(r.kind_filter) + '</td><td>' + esc(r.spec) + '</td><td class="c">' + esc(r.unit) + '</td>' +
        priceCell(r.price) + '<td class="gw-ep-why">' + esc(r.note || r.source) + '</td></tr>';
    }).join('');
  }
  function renderLabor() {
    var cols = head([['공종', 'c'], ['품명', ''], ['규격', ''], ['단위', 'c'], ['도급 단가', 'num'], ['비고', '']]);
    var all = S.labor || [], f = S.f.labor, q = norm(f.q);
    var ver = uniq(all.map(function (r) { return r.source_version; })).join(', ');
    var none = all.filter(function (r) { return r.price == null; }).length;
    $('pxStats').innerHTML = stat('항목', all.length, '줄') + stat('단가가 빈 항목', none, '줄', none > 0) + stat('양식 판', ver || '-', '');
    $('pxOFilters').innerHTML = moreBtn(f) + sel('pxFTrade', '공종', '공종 전체', S.meta.trades, f.trade) +
      search('pxFOQ', '품명·규격 찾기…', '품명이나 규격으로 찾기', f.q) +
      '<button type="button" class="gw-chip-reset" id="pxFReset">거르기 풀기</button><span class="gw-ap-count" id="pxOCount" aria-live="polite"></span>';
    $('pxConfirm').hidden = true;
    var rows = all.filter(function (r) {
      return (!f.trade || r.trade === f.trade) && (!q || norm([r.name, r.spec, r.remark].join(' ')).indexOf(q) !== -1);
    });
    ocount(rows.length, all.length);
    if (!rows.length) { oempty(cols, all.length ? '조건에 맞는 항목이 없어요.' : '아직 넣은 도급비 항목이 없어요.'); return; }
    $('pxORows').innerHTML = rows.map(function (r) {
      return '<tr tabindex="0" role="button" data-id="' + r.id + '"' + (r.active ? '' : ' class="gw-ep-off"') + ' aria-label="' + esc(r.name + ' 고치기') + '">' +
        '<td class="c">' + esc(r.trade) + '</td><td>' + esc(r.name) + (r.active ? '' : ' <span class="gw-badge gw-badge-flex">쓰지 않음</span>') + '</td>' +
        '<td>' + esc(r.spec) + '</td><td class="c">' + esc(r.unit) + '</td>' + priceCell(r.price) + '<td>' + esc(r.remark) + '</td></tr>';
    }).join('');
  }

  // ── 오른쪽 창(판매 기준가·도급비 고치기, 받은 단가 넣기) ──
  var box = $('pxDrawer'), opener = null, cur = null;
  function openDrawer(title, wide) {
    box.hidden = false;
    $('pxPanel').classList.toggle('gw-vh-panel', !!wide);
    document.body.classList.add('gw-drawer-open');
    $('pxDrawerTitle').textContent = title;
    $('pxDrawerTitle').focus();
  }
  function closeDrawer() {
    if (ADD && !adding) {
      var typed = ADD.rows.some(function (r) { return r.text || r.price; });
      if (typed && !window.confirm('적은 단가를 넣지 않고 닫을까요?')) return;
    }
    box.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    cur = null; ADD = null;
    if (opener && document.contains(opener)) opener.focus();
  }
  function trapTab(e) {
    if (e.key !== 'Tab' || box.hidden) return;
    var panel = $('pxPanel');
    var items = Array.prototype.filter.call(
      panel.querySelectorAll('a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'),
      function (el) { return el.offsetParent !== null; });
    if (!items.length) return;
    var first = items[0], last = items[items.length - 1], c = document.activeElement;
    if (!panel.contains(c)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (c === first || c === $('pxDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && c === last) { e.preventDefault(); first.focus(); }
  }
  var FIELD_LABEL = {
    est_sale_rate: { status: '상태', price: '판매 단가', name: '항목', unit: '단위', kind_filter: '적용 종류', spec: '규격·조건',
      valid_from: '적용 시작일', note: '근거·메모', cost_vat_incl: '매입 원가(VAT 포함)' },
    est_labor_item: { price: '도급 단가', unit: '단위', name: '품명', spec: '규격', active: '쓰기', remark: '비고' }
  };
  var ACTION_LABEL = { edit: '고침', 'import': '처음 넣기', confirm: '확정' };
  function field(f, v) {
    var name = f[0], label = f[1], kind = f[2], wide = kind === 'area' ? ' class="wide"' : '';
    var input;
    if (kind === 'won' || kind === 'won_signed') {
      input = '<input type="text" inputmode="numeric" class="form-control form-control-sm" data-num name="' + name + '" autocomplete="off" value="' + esc(won(v)) + '">';
    } else if (kind === 'bool') {
      input = '<select class="form-select form-select-sm" name="' + name + '"><option value="1"' + (v ? ' selected' : '') + '>씀</option><option value="0"' + (v ? '' : ' selected') + '>쓰지 않음</option></select>';
    } else if (kind === 'choice') {
      input = '<select class="form-select form-select-sm" name="' + name + '">' + f[3].map(function (o) {
        return '<option value="' + esc(o[0]) + '"' + (String(o[0]) === String(v) ? ' selected' : '') + '>' + esc(o[1]) + '</option>';
      }).join('') + '</select>';
    } else if (kind === 'area') {
      input = '<textarea class="form-control form-control-sm" rows="2" name="' + name + '" maxlength="200">' + esc(v) + '</textarea>';
    } else {
      input = '<input type="' + (kind === 'date' ? 'date' : 'text') + '" class="form-control form-control-sm" name="' + name + '" autocomplete="off" maxlength="200" value="' + esc(v) + '">';
    }
    return '<label' + wide + '>' + esc(label) + input + '</label>';
  }
  function form(id, fields, row) {
    return '<form class="gw-vm-form gw-ep-form" id="' + id + '">' + fields.map(function (f) { return field(f, row[f[0]]); }).join('') +
      '<div class="gw-ep-form-actions"><button type="submit" class="btn btn-sm btn-primary">저장</button>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-close>닫기</button></div></form>';
  }
  function changes(formEl, row) {
    var out = {};
    Array.prototype.forEach.call(formEl.elements, function (el) {
      if (!el.name) return;
      var before = row[el.name], v = el.value;
      var b = before == null ? '' : String(before);
      if (el.hasAttribute('data-num')) { v = v.replace(/,/g, '').trim(); b = b.replace(/,/g, ''); }
      if (el.name === 'active') b = before == null ? '' : String(Number(before));
      if (v !== b) out[el.name] = v;
    });
    return out;
  }
  function historyBox(tbl, id) {
    var el = $('pxHist');
    if (!el) return;
    api('/api/estimates/prices/log?tbl=' + tbl + '&row=' + id).then(function (j) {
      var lab = FIELD_LABEL[tbl] || {};
      el.innerHTML = j.rows.length ? '<ul class="gw-ep-hist">' + j.rows.slice(0, 20).map(function (x) {
        return '<li><span class="gw-ep-when">' + esc((x.at || '').slice(0, 16)) + '</span> ' + esc(x.actor) + ' · ' +
          esc(ACTION_LABEL[x.action] || x.action) + (x.field ? ' ' + esc(lab[x.field] || x.field) + ': ' + esc(x.before == null ? '(빈 칸)' : x.before) + ' → ' + esc(x.after == null ? '(빈 칸)' : x.after) : '') + '</li>';
      }).join('') + '</ul>' : '<p class="text-muted small mb-0">고친 기록이 없어요.</p>';
    }).catch(function (e) { el.innerHTML = '<p class="gw-px-err small mb-0">' + esc(e.message) + '</p>'; });
  }
  function shell(inner) {
    return '<div class="gw-vh-msg" id="pxDMsg" role="status" aria-live="polite"></div>' + inner +
      '<section class="gw-vm-sec"><h3>고친 기록</h3><div id="pxHist"><p class="text-muted small mb-0">불러오는 중…</p></div></section>';
  }
  var RATE_FIELDS = function () {
    return [['status', '상태', 'choice', Object.keys(S.meta.rate_status).map(function (k) { return [k, S.meta.rate_status[k]]; })],
      ['price', '판매 단가', 'won'], ['name', '항목', 'text'], ['unit', '단위', 'text'], ['kind_filter', '적용 종류', 'text'],
      ['spec', '규격·조건', 'text'], ['valid_from', '적용 시작일', 'date'], ['cost_vat_incl', '매입 원가(VAT 포함, 받침대 같은 자재)', 'won'],
      ['note', '근거·메모', 'area']];
  };
  var LABOR_FIELDS = [['price', '도급 단가', 'won_signed'], ['unit', '단위', 'text'], ['name', '품명', 'text'], ['spec', '규격', 'text'],
    ['active', '쓰기', 'bool'], ['remark', '비고', 'area']];
  function openRate(id) {
    var r = (S.rates || []).filter(function (x) { return x.id === id; })[0];
    if (!r) return;
    cur = { kind: 'rate', row: r };
    openDrawer(r.name + (r.spec ? ' · ' + r.spec : ''));
    $('pxDrawerBody').innerHTML = shell('<p class="text-muted small">출처: ' + esc(r.source || '-') + '</p>' + form('pxFormRate', RATE_FIELDS(), r));
    historyBox('est_sale_rate', r.id);
  }
  function openLabor(id) {
    var r = (S.labor || []).filter(function (x) { return x.id === id; })[0];
    if (!r) return;
    cur = { kind: 'labor', row: r };
    openDrawer(r.trade + ' · ' + r.name);
    $('pxDrawerBody').innerHTML = shell('<p class="text-muted small">' + esc(r.code) + ' · 양식 ' + esc(r.source_version) + '</p>' + form('pxFormLabor', LABOR_FIELDS, r));
    historyBox('est_labor_item', r.id);
  }
  box.addEventListener('submit', function (e) {
    e.preventDefault();
    if (e.target.id === 'pxAddForm') { submitAdd(); return; }
    if (!cur) return;
    var f = e.target, btn = f.querySelector('button[type=submit]');
    var ch = changes(f, cur.row);
    if (!Object.keys(ch).length) { dmsg('바뀐 칸이 없어요.', 'info'); return; }
    var kind = cur.kind;
    var url = '/api/estimates/prices/' + (kind === 'rate' ? 'rates/' : 'labor/') + cur.row.id + '/edit';
    var after = function () {
      if (kind === 'rate') { S.rates = null; return ensure('rates').then(render); }
      S.labor = null; return ensure('labor').then(render);
    };
    btn.disabled = true;
    post(url, { changes: ch, version: cur.row.version }).then(function () {
      closeDrawer();
      msg('저장했어요.', 'ok');
      return after().catch(function () { msg('저장했어요. 다만 표를 다시 불러오지 못했어요. 새로 고쳐 주세요.', 'err'); });
    }, function (err) {
      if (err.stale) {
        closeDrawer();
        msg(err.message + ' 표를 새 값으로 다시 불러왔어요. 다시 열어 고쳐 주세요.', 'err');
        return after().catch(function () { msg(err.message + ' 새로 고쳐 주세요.', 'err'); });
      }
      dmsg(err.message, 'err'); btn.disabled = false;
    });
  });
  box.addEventListener('click', function (ev) {
    if (ev.target.closest('[data-close]')) { closeDrawer(); return; }
    var a = ev.target.closest('[data-act]');
    if (!a || !ADD) return;
    var act = a.getAttribute('data-act');
    if (act === 'add-row') {
      ADD.rows.push(newRow(''));
      renderAdd();
      var ins = $('pxDrawerBody').querySelectorAll('[data-r="text"]');
      if (ins.length) ins[ins.length - 1].focus();
    } else if (act === 'drop-row') {
      var tr = a.closest('tr[data-k]'), k = tr && Number(tr.getAttribute('data-k'));
      if (ADD.rows.length > 1) { ADD.rows = ADD.rows.filter(function (r) { return r.k !== k; }); renderAdd(); }
      var fi = $('pxDrawerBody').querySelector('[data-act="add-row"]'); if (fi) fi.focus();
    }
  });
  box.addEventListener('input', onAddInput);
  box.addEventListener('change', onAddInput);
  document.addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape' && !box.hidden) { closeDrawer(); return; }
    if (ev.key === 'Escape' && box.hidden && S.tab === 'products' && S.sel != null && $('pxSide').contains(document.activeElement)) unpick();
    trapTab(ev);
  });

  // ── 탭 ──
  var FOOT = {
    rates: '확정한 값만 견적에 써요. 견적 화면에는 \'후보\' 표시를 띄우지 않아요.',
    labor: '최신 도급비 양식의 공종 장 항목이에요. 단가가 빈 항목(장비임대료 등)은 견적에서 직접 적어요.'
  };
  function render() {
    if (S.tab === 'products') { renderProducts(); return; }
    $('pxProd').hidden = true; $('pxOther').hidden = false;
    var add = $('pxAddBtn'); if (add) add.hidden = true;
    $('pxFoot').textContent = FOOT[S.tab] || '';
    if (S.tab === 'rates') renderRates(); else renderLabor();
  }
  function ensure(tab) {
    if (tab === 'products' && !S.prod) return loadProducts();
    if (tab === 'rates' && !S.rates) return api('/api/estimates/prices/rates').then(function (j) {
      S.rates = j.rows;
      S.rateCodeOk = !!(S.meta && S.meta.rate_confirm) && S.rates.every(function (r) { return r.item_code && r.version != null; });
    });
    if (tab === 'labor' && !S.labor) return api('/api/estimates/prices/labor').then(function (j) { S.labor = j.rows; });
    return Promise.resolve();
  }
  function setTab(tab, focus) {
    S.tab = tab;
    Array.prototype.forEach.call($('pxTabs').querySelectorAll('[role=tab]'), function (b) {
      var on = b.getAttribute('data-tab') === tab;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
      b.tabIndex = on ? 0 : -1;
      if (on) { $('pxPane').setAttribute('aria-labelledby', b.id); if (focus) b.focus(); }
    });
    store('gw.px.tab', tab);
    msg('');
    if (tab === 'products') { $('pxProd').hidden = false; $('pxOther').hidden = true; }
    else { $('pxProd').hidden = true; $('pxOther').hidden = false; $('pxStats').innerHTML = ''; $('pxOFilters').innerHTML = ''; oempty(6, '불러오는 중…'); }
    return ensure(tab).then(render).catch(function (e) {
      if (tab === 'products') $('pxRows').innerHTML = '<tr><td colspan="9" class="gw-empty">' + esc(e.message) + '</td></tr>';
      else oempty(6, e.message);
    });
  }

  // ── 사건 ──
  var recvBox = $('pxRecv');
  if (recvBox) recvBox.addEventListener('click', function (ev) {
    if (!ev.target.closest('[data-act="recv-more"]')) return;
    S.recvOpen = !S.recvOpen;
    renderRecv();
    var b = recvBox.querySelector('[data-act="recv-more"]');
    if (b) b.focus();
  });
  $('pxRows').addEventListener('click', function (ev) {
    var tr = ev.target.closest('tr[data-id]');
    if (tr) { var id = Number(tr.getAttribute('data-id')); if (id === S.sel) unpick(); else pick(id); }
  });
  $('pxRows').addEventListener('keydown', function (ev) {
    var tr = ev.target.closest('tr[data-id]');
    if (!tr) return;
    if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); pick(Number(tr.getAttribute('data-id')), true); }
    else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault();
      var n = ev.key === 'ArrowDown' ? tr.nextElementSibling : tr.previousElementSibling;
      if (n && n.hasAttribute('data-id')) n.focus();
    }
  });
  $('pxSide').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    if (a.getAttribute('data-act') === 'side-close') unpick();
    else if (a.getAttribute('data-act') === 'add-for' && S.detail) { opener = a; openAdd(S.detail.product); }
  });
  var PF = { pxFBrand: 'brand', pxFCat: 'cat', pxFQ: 'q' };
  function onProdFilter(ev) {
    var t = ev.target, f = S.f.products;
    if (t.id === 'pxFStale') f.stale = t.checked;
    else if (PF[t.id]) { f[PF[t.id]] = t.value; if (t.id === 'pxFBrand') f.cat = ''; }
    else return;
    if (t.id === 'pxFQ') { renderProdRows(); return; }      // 찾기 칸은 다시 그리지 않음(쓰는 중 글자 유지)
    renderProdFilters(); renderProdRows();
    var again = $(t.id); if (again) again.focus();
  }
  $('pxFilters').addEventListener('change', function (ev) { if (ev.target.id !== 'pxFQ') onProdFilter(ev); });
  $('pxFilters').addEventListener('input', function (ev) { if (ev.target.id === 'pxFQ') onProdFilter(ev); });
  var OF = { pxFSt: 'st', pxFCode: 'code', pxFTrade: 'trade', pxFOQ: 'q' };
  function onOFilter(ev) {
    var key = OF[ev.target.id];
    if (!key) return;
    S.f[S.tab][key] = ev.target.value;
    var keep = ev.target.id === 'pxFOQ', pos = ev.target.selectionStart, id = ev.target.id;
    render();
    var el = $(id);
    if (el) { el.focus(); if (keep) { try { el.setSelectionRange(pos, pos); } catch (e) { /* type=search 일부 브라우저 */ } } }
  }
  $('pxOFilters').addEventListener('change', function (ev) { if (ev.target.id !== 'pxFOQ') onOFilter(ev); });
  $('pxOFilters').addEventListener('input', function (ev) { if (ev.target.id === 'pxFOQ') onOFilter(ev); });
  $('pxOFilters').addEventListener('click', function (ev) {
    var more = ev.target.closest('#pxFMore');
    if (more) {
      var open = !$('pxOFilters').classList.contains('open');
      $('pxOFilters').classList.toggle('open', open);
      more.setAttribute('aria-expanded', open ? 'true' : 'false');
      return;
    }
    if (ev.target.id !== 'pxFReset') return;
    var f = S.f[S.tab];
    Object.keys(f).forEach(function (k) { f[k] = ''; });
    render();
  });
  $('pxConfirm').addEventListener('click', function (ev) { if (ev.target.id === 'pxConfirmBtn') confirmKind(); });
  function openORow(tr) {
    opener = tr;
    var id = Number(tr.getAttribute('data-id'));
    if (S.tab === 'rates') openRate(id); else if (S.tab === 'labor') openLabor(id);
  }
  $('pxORows').addEventListener('click', function (ev) { var tr = ev.target.closest('tr[data-id]'); if (tr) openORow(tr); });
  $('pxORows').addEventListener('keydown', function (ev) {
    var tr = ev.target.closest('tr[data-id]');
    if (tr && (ev.key === 'Enter' || ev.key === ' ')) { ev.preventDefault(); openORow(tr); }
  });
  var addBtn = $('pxAddBtn');
  if (addBtn) addBtn.addEventListener('click', function () { if (S.prod && S.prod.ready) { opener = addBtn; openAdd(null); } });
  $('pxTabs').addEventListener('click', function (ev) {
    var b = ev.target.closest('[role=tab]');
    if (b) setTab(b.getAttribute('data-tab'));
  });
  $('pxTabs').addEventListener('keydown', function (ev) {
    if (ev.key !== 'ArrowRight' && ev.key !== 'ArrowLeft') return;
    var tabs = Array.prototype.slice.call($('pxTabs').querySelectorAll('[role=tab]'));
    var i = tabs.findIndex(function (t) { return t.getAttribute('data-tab') === S.tab; });
    var n = tabs[(i + (ev.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length];
    ev.preventDefault();
    setTab(n.getAttribute('data-tab'), true);
  });

  api('/api/estimates/prices/meta').then(function (j) {
    S.meta = j;
    var t = load('gw.px.tab');
    return setTab(['products', 'rates', 'labor'].indexOf(t) !== -1 ? t : 'products');
  }).catch(function (e) { msg(e.message, 'err'); $('pxRows').innerHTML = '<tr><td colspan="9" class="gw-empty">' + esc(e.message) + '</td></tr>'; });
})();
