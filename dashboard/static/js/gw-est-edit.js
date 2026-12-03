/* 그룹웨어 견적 편집(12-03 다시 잡기, 시안 s1~s3, 구조안 docs/designs/gw-estimate-redesign-2026-12-03.md 3장).
   위: 기기(브랜드·종류·제품군·평형·대수) → 아래: 견적서 줄(자동, 묶음 머리 줄로 나눔) / 오른쪽: 합계 → 접힌 원가·마진 → 확인할 것.
   멀티: 거래처 견적 사진의 모델·수량·받은 단가만 넣는다(판매 단가·공사 줄은 서버가 계산).
   계산은 서버(services/est_quotes.py calc_option)가 한다 — 이 화면은 고친 값을 /calc 로 보내 받은 금액만 넣는다.
   저장은 견적 한 건 전부를 [저장]으로 한 번에(_version 이 다르면 409 → 새로 고치라고 알림). 서버에서 온 글자는 모두 esc() 로만 넣는다.
   옛 화면 JS(gw-estimate-edit.js)는 재시작 전 템플릿이 쓰므로 그대로 둔다. */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  var page = $('exPage');
  if (!page || !$('exLines')) return;
  var EST_NO = page.getAttribute('data-est-no');
  var ADMIN = page.getAttribute('data-admin') === '1';
  var URL_BASE = '/api/estimates/' + encodeURIComponent(EST_NO);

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
          e.gone = r.status === 404;
          throw e;
        }
        return j;
      });
    });
  }
  function post(url, body) {
    return api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  }
  function msg(text, kind, html) {
    var el = $('exMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text || html ? ' ' + (kind || 'info') : '');
    if (html) el.innerHTML = html; else el.textContent = text || '';
  }
  function won(n) { return n == null || n === '' ? '' : Number(n).toLocaleString('ko-KR'); }
  function num(v) {            // 화면 칸 → 숫자(빈 칸은 null). 쉼표·'원' 허용, 틀리면 NaN
    var s = String(v == null ? '' : v).replace(/[,원\s]/g, '');
    if (s === '' || s === '-') return null;
    var n = Number(s);
    return isFinite(n) ? n : NaN;
  }
  function key(p) { return (p || 'n') + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
  function clone(x) { return JSON.parse(JSON.stringify(x)); }
  function uniq(arr) {
    var seen = {}, out = [];
    arr.forEach(function (x) { if (x !== '' && x != null && !seen[x]) { seen[x] = 1; out.push(x); } });
    return out;
  }
  function pyText(p) { return p == null || p === '' ? '' : (Number(p) === Math.floor(p) ? Math.floor(p) : p) + '평'; }
  function qtyText(q) { return q == null ? '' : String(Number(q) === Math.floor(q) ? Math.floor(q) : q); }
  function md(d) { var m = /^\d{4}-(\d{2})-(\d{2})/.exec(d || ''); return m ? m[1] + '-' + m[2] : (d || ''); }
  var X_ICON = '<svg viewBox="0 0 14 14" aria-hidden="true"><path d="M2 2l10 10M12 2L2 12"/></svg>';

  var COSTK = { product: '제품대', labor: '도급비', material: '자재비', other: '기타비', none: '원가 없음' };
  var MATERIAL_CODES = ['base', 'multi_material', 'branch', 'remote'];
  var SHARED = ['electric', 'air_guide', 'equip'];                 // 안에 한 번만 넣는 줄
  var MULTI_WORK = ['multi_labor', 'multi_material', 'branch', 'nitrogen', 'protect'];
  var MULTI_ROLE = { multi_out: '실외기', multi_in: '실내기' };
  var FALLBACK = { normal_missing: '일반가가 없어 물량 할인가', no_volume: '물량 할인가가 없어 일반가' };
  var COST_OPEN_KEY = 'gwEstCostOpen';

  var S = { est: null, opts: [], cur: 0, version: null, meta: null, cat: {}, mcat: {}, dirty: false, saving: false,
    deleting: false, calcSeq: 0, calcTimer: null, events: [], deleteBlock: '', formMissing: [], savedAt: '',
    addLineOpen: false, discOpen: false, laborAddOpen: false, drawer: null };
  var laborById = {};

  function opt() { return S.opts[S.cur]; }
  function lineByKey(k) { return (opt().lines || []).filter(function (l) { return l.key === k; })[0]; }
  function laborByKey(k) { return (opt().labor || []).filter(function (w) { return w.key === k; })[0]; }
  function isSingle(l) { return l.kind === 'product' && l.source_type !== 'received' && l.source_type !== 'manual'; }
  function isReceived(l) { return l.source_type === 'received'; }
  function singles(o) { return (o.lines || []).filter(isSingle); }
  function receivedLines(o) { return (o.lines || []).filter(isReceived); }

  function setDirty(on) {
    S.dirty = on;
    var d = $('exDirty');
    if (d) {
      d.textContent = on ? '저장하지 않은 내용이 있어요' : (S.savedAt ? S.savedAt + ' 저장됨' : '');
      d.classList.toggle('on', on);
    }
    var b = $('exSave');
    if (b) b.disabled = !on || S.saving;
  }
  window.addEventListener('beforeunload', function (e) {
    if (S.dirty) { e.preventDefault(); e.returnValue = ''; }
  });
  function savedLabel(at) {      // 'YYYY-MM-DD HH:MM:SS' → 오늘이면 'HH:MM', 아니면 'MM-DD'
    var m = /^(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2})/.exec(at || '');
    if (!m) return '';
    var t = new Date(), today = t.getFullYear() + '-' + ('0' + (t.getMonth() + 1)).slice(-2) + '-' + ('0' + t.getDate()).slice(-2);
    return m[1] === today ? m[2] : md(m[1]);
  }

  // ── 머리: 견적명·고객 한 줄·안 탭 ─────────────────────────────
  function renderHead() {
    var o = opt(), e = S.est;
    $('exTitle').textContent = o ? (o.title || '냉난방기 설치 공사의 건') : '견적';
    document.title = EST_NO + ' ' + (e.customer || '') + ' - 견적서';
    var parts = ['<span><b>' + esc(e.customer || '고객 이름 없음') + '</b>' + (e.contact ? ' ' + esc(e.contact) : '') + '</span>'];
    if (e.site_address) parts.push('<span>' + esc(e.site_address) + '</span>');
    if (e.lead_no) parts.push('<span>리드 ' + esc(e.lead_no) + '</span>');
    parts.push('<span>담당 ' + esc(e.owner_initial || '-') + '</span>');
    if (e.status_label) parts.push('<span>' + esc(e.status_label) + '</span>');
    parts.push('<button type="button" class="gw-ex-link" data-act="info">고객 정보 고치기</button>');
    $('exWho').innerHTML = parts.join('');
  }
  $('exWho').addEventListener('click', function (ev) {
    if (ev.target.closest('[data-act="info"]')) openInfo(ev.target);
  });

  function renderTabs() {
    var tabs = S.opts.map(function (o, i) {
      var on = i === S.cur, multi = receivedLines(o).length > 0;
      return '<button type="button" class="gw-ex-opt" role="tab" data-opt="' + i + '" aria-selected="' + on + '" tabindex="' + (on ? 0 : -1) + '">' +
        '<b>' + esc(o.label || (i + 1) + '안') + '</b><small>' + esc((o.brand || '브랜드 없음') + (multi ? ' 멀티' : '')) +
        (o.totals && o.totals.total ? ' · ' + won(o.totals.total) + '원' : '') + '</small></button>';
    }).join('');
    $('exOpts').innerHTML = '<div role="tablist" aria-label="안" style="display:contents">' + tabs + '</div>' +
      '<button type="button" class="gw-ex-addopt" data-act="copy"' + (S.opts.length >= 10 ? ' disabled' : '') +
      ' title="지금 안을 복사해 새 안을 만들어요">+ 안 더하기</button>';
  }
  $('exOpts').addEventListener('click', function (ev) {
    var t = ev.target.closest('[data-opt]');
    if (t) { S.cur = Number(t.getAttribute('data-opt')); closeDrawer(); renderAll(); focusTab(); return; }
    if (ev.target.closest('[data-act="copy"]')) copyOption();
  });
  $('exOpts').addEventListener('keydown', function (ev) {
    if (!ev.target.closest('[data-opt]') || (ev.key !== 'ArrowRight' && ev.key !== 'ArrowLeft')) return;
    ev.preventDefault();
    var n = S.opts.length;
    S.cur = (S.cur + (ev.key === 'ArrowRight' ? 1 : n - 1)) % n;
    closeDrawer(); renderAll(); focusTab();
  });
  function focusTab() { var t = $('exOpts').querySelector('[data-opt="' + S.cur + '"]'); if (t) t.focus(); }
  function copyOption() {
    if (S.opts.length >= 10) return;
    var c = payload(opt());
    c.id = null;
    c.label = (S.opts.length + 1) + '안';
    c.lines.forEach(function (l) { l.id = null; });
    c.labor.forEach(function (w) { w.id = null; });
    c.totals = opt().totals;
    S.opts.push(c);
    S.cur = S.opts.length - 1;
    setDirty(true);
    renderAll();
    msg(c.label + '을 만들었어요. 다른 브랜드로 보려면 오른쪽 위 ⋯ 메뉴에서 고르세요.', 'ok');
  }

  // ── ⋯ 메뉴 ─────────────────────────────────────────────────────
  function menuItems() {
    var o = opt(), out = [];
    if (singles(o).length) {
      (S.meta.brands || []).filter(function (b) { return b !== o.brand; }).forEach(function (b) {
        out.push('<button type="button" role="menuitem" data-menu="switch" data-brand="' + esc(b) + '">' + esc(b) + '(으)로 이 안 다시 계산' +
          '<small>같은 종류·평형 모델로 바꿔요</small></button>');
      });
    }
    if (S.opts.length > 1) out.push('<button type="button" role="menuitem" data-menu="delopt">' + esc(o.label || '이 안') + ' 지우기</button>');
    if (out.length) out.push('<hr>');
    out.push('<button type="button" role="menuitem" data-menu="info">고객·견적 정보</button>');
    out.push('<button type="button" role="menuitem" data-menu="events">기록 보기</button>');
    out.push('<hr>');
    out.push('<button type="button" role="menuitem" data-menu="delete"' + (S.deleteBlock ? ' disabled' : '') + '>견적 지우기' +
      '<small>' + esc(S.deleteBlock || '작성 중인 견적만 · 지운 번호는 다시 쓰지 않아요') + '</small></button>');
    return out.join('');
  }
  function openMenu() {
    var m = $('exMenu');
    m.innerHTML = menuItems();
    m.setAttribute('role', 'menu');
    m.hidden = false;
    $('exMenuBtn').setAttribute('aria-expanded', 'true');
    var f = m.querySelector('button:not([disabled])');
    if (f) f.focus();
  }
  function closeMenu(focusBtn) {
    var m = $('exMenu');
    if (m.hidden) return;
    m.hidden = true;
    $('exMenuBtn').setAttribute('aria-expanded', 'false');
    if (focusBtn) $('exMenuBtn').focus();
  }
  $('exMenuBtn').addEventListener('click', function () { if ($('exMenu').hidden) openMenu(); else closeMenu(true); });
  document.addEventListener('click', function (ev) { if (!ev.target.closest('.gw-ex-menu')) closeMenu(false); });
  $('exMenu').addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape') { ev.preventDefault(); closeMenu(true); return; }
    if (ev.key !== 'ArrowDown' && ev.key !== 'ArrowUp') return;
    ev.preventDefault();
    var items = Array.prototype.slice.call($('exMenu').querySelectorAll('button:not([disabled])'));
    var i = items.indexOf(document.activeElement);
    var n = items[(i + (ev.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length];
    if (n) n.focus();
  });
  $('exMenu').addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-menu]');
    if (!b || b.disabled) return;
    var act = b.getAttribute('data-menu');
    closeMenu(false);
    if (act === 'switch') switchBrand(b.getAttribute('data-brand'));
    else if (act === 'delopt') deleteOption();
    else if (act === 'info') openInfo($('exMenuBtn'));
    else if (act === 'events') openInfo($('exMenuBtn'), true);
    else if (act === 'delete') deleteEstimate();
  });
  function deleteOption() {
    if (S.opts.length < 2) return;
    if (!window.confirm((opt().label || '이 안') + '을 지울까요? 저장해야 지워져요.')) return;
    S.opts.splice(S.cur, 1);
    S.opts.forEach(function (o, i) { if (/^\d+안$/.test(o.label || '')) o.label = (i + 1) + '안'; });
    S.cur = Math.max(0, S.cur - 1);
    setDirty(true);
    renderAll();
  }
  function switchBrand(brand) {
    if (!window.confirm((opt().label || '이 안') + '의 제품을 ' + brand + ' 같은 종류·평형 모델로 바꿀까요?')) return;
    var idx = S.cur, keep = opt();
    msg(brand + ' 모델로 바꾸는 중이에요…', 'info');
    post(URL_BASE + '/switch-brand', { option: payload(keep), brand: brand }).then(function (j) {
      if (S.opts[idx] !== keep) { msg('그사이 안이 바뀌어 브랜드 바꾸기를 넣지 않았어요. 다시 해 주세요.', 'warn'); return; }
      var o = j.result;
      o.id = keep.id; o.label = keep.label; o.multi_source = keep.multi_source || {};
      S.opts[idx] = o;
      S.cur = idx;
      S.calcSeq++;
      setDirty(true);
      renderAll();
      var miss = o.lines.filter(function (l) { return l.needs_pick; }).length;
      msg(brand + ' 모델로 바꿨어요.' + (miss ? ' 맞는 모델이 없는 기기가 ' + miss + '개 있어요 — 기기에서 모델을 골라 주세요.' : ''), miss ? 'err' : 'ok');
    }).catch(function (e) { msg(e.message, 'err'); });
  }

  // ── 기기(싱글) ─────────────────────────────────────────────────
  function loadCat(brand) {
    if (!brand) return Promise.resolve(null);
    if (S.cat[brand]) return Promise.resolve(S.cat[brand]);
    return api('/api/estimates/catalog?brand=' + encodeURIComponent(brand)).then(function (j) { S.cat[brand] = j; return j; });
  }
  function selOf(o, l) {             // 기기 줄의 고르는 중 값(없으면 지금 줄의 값)
    o._sel = o._sel || {};
    if (o._sel[l.key]) return o._sel[l.key];
    var pk = l.product_key || {};
    return { brand: pk.brand || o.brand || '', group: pk.group || '', line: pk.line || '', py: pk.pyeong != null ? String(pk.pyeong) : '',
      item: l.needs_pick ? '' : String(l.source_id || '') };
  }
  function candidates(sel) {
    var c = S.cat[sel.brand];
    if (!c) return [];
    return c.items.filter(function (i) {
      return (!sel.group || i.group === sel.group) && (!sel.line || i.line === sel.line) && (sel.py === '' || String(i.pyeong) === String(sel.py));
    });
  }
  function selBox(f, label, ph, opts, cur, dis) {
    return '<select class="form-select" data-f="' + f + '" aria-label="' + esc(label) + '"' + (dis ? ' disabled' : '') + '>' +
      (cur === '' || cur == null ? '<option value="">' + esc(ph) + '</option>' : '') + opts.map(function (o) {
        var v = Array.isArray(o) ? o[0] : o, t = Array.isArray(o) ? o[1] : o;
        return '<option value="' + esc(v) + '"' + (String(v) === String(cur) ? ' selected' : '') + '>' + esc(t) + '</option>';
      }).join('') + '</select>';
  }
  function devRow(o, l, draft) {
    var k = draft ? draft.dk : l.key;
    var sel = draft || selOf(o, l);
    var c = S.cat[sel.brand], all = c ? c.items : [];
    var groups = uniq(all.map(function (i) { return i.group; }));
    var lines = uniq(all.filter(function (i) { return !sel.group || i.group === sel.group; }).map(function (i) { return i.line; }));
    var pys = uniq(all.filter(function (i) { return (!sel.group || i.group === sel.group) && (!sel.line || i.line === sel.line); })
      .map(function (i) { return i.pyeong; })).sort(function (a, b) { return a - b; });
    // 지금 값이 목록에 없으면(옛 단가표 줄·꺼진 모델) 그대로 보이게 앞에 둔다
    if (sel.group && groups.indexOf(sel.group) === -1) groups.unshift(sel.group);
    if (sel.line && lines.indexOf(sel.line) === -1) lines.unshift(sel.line);
    if (sel.py !== '' && !pys.some(function (p) { return String(p) === String(sel.py); })) pys.unshift(sel.py);
    var brands = (S.meta.brands || []).slice();
    if (sel.brand && brands.indexOf(sel.brand) === -1) brands.unshift(sel.brand);
    var editing = draft || (o._sel && o._sel[l.key]);
    var model;
    if (editing || (l && l.needs_pick)) {
      var cands = sel.group && sel.line && sel.py !== '' ? candidates(sel) : [];
      if (!c) model = '<span class="muted">' + (sel.brand ? '불러오는 중…' : '브랜드를 골라 주세요') + '</span>';
      else if (!c.items.length) model = '<span class="gw-ex-fallback">' + esc(sel.brand) + ' 단가가 아직 없어요</span>';
      else if (cands.length > 1) {
        model = selBox('item', '모델', '모델 고르기(' + cands.length + '개)', cands.map(function (i) {
          return [i.id, i.model + (i.variant ? ' ' + i.variant : '') + (i.phase ? ' · ' + i.phase : '') + ' · ' + won(i.vendor_price) + '원'];
        }), sel.item);
      } else if (cands.length === 1) {
        model = modelText(cands[0].model, cands[0].variant, cands[0].vendor_price, cands[0].vendor, cands[0].received_md, cands[0].price_fallback);
        if (l && l.needs_pick) model += ' <button type="button" class="gw-ex-link" data-act="pick-one" data-item="' + cands[0].id + '">이 모델로</button>';
      }
      else model = '<span class="muted">' + (l && l.needs_pick ? '모델을 골라 주세요' : '종류·제품군·평형을 골라 주세요') + '</span>';
    } else {
      var pk = l.product_key || {};
      model = l.source_type === 'price_item'
        ? '<b>' + esc(l.spec) + '</b><br>' + won(l.vendor_price) + '원 · 옛 단가표 값'
        : modelText(l.spec, pk.variant, l.vendor_price, pk.vendor, md(pk.received_on), pk.price_fallback);
      if (l.newer) {
        model += '<span class="gw-ex-newer">새 단가 ' + won(l.newer.price) + '원 · ' + esc(md(l.newer.received_on)) +
          ' <button type="button" class="gw-ex-link" data-act="newer">새 단가로</button></span>';
      }
    }
    var qty = draft ? draft.qty : qtyText(l.qty);
    var nm = (sel.group || '기기') + ' ' + pyText(sel.py);
    return '<div class="gw-ex-dev' + (draft ? ' is-draft' : '') + '" data-k="' + esc(k) + '"' + (draft ? ' data-draft="1"' : '') + '>' +
      selBox('brand', '브랜드', '브랜드', brands, sel.brand) +
      selBox('group', '종류', '종류', groups, sel.group, !c) +
      selBox('line', '제품군', '제품군 고르기', lines, sel.line, !sel.group) +
      selBox('py', '평형', '평형', pys.map(function (p) { return [p, pyText(p)]; }), sel.py, !sel.line) +
      '<span class="gw-ex-model">' + model + '</span>' +
      '<span class="gw-ex-step"><button type="button" data-act="minus" aria-label="' + esc(nm) + ' 1대 줄이기">−</button>' +
        '<input data-f="qty" value="' + esc(qty) + '" inputmode="numeric" aria-label="' + esc(nm) + ' 대수"><span>대</span></span>' +
      '<button type="button" class="gw-ex-x" data-act="' + (draft ? 'drop-draft' : 'del-dev') + '" aria-label="' +
        esc(draft ? '고르던 기기 빼기' : nm + ' 빼기(설치·배관 줄도 함께)') + '">' + X_ICON + '</button></div>';
  }
  function modelText(model, variant, price, vendor, recv, fb) {
    return '<b>' + esc(model) + '</b>' + (variant ? ' <span class="muted">' + esc(variant) + '</span>' : '') + '<br>' +
      (price == null ? '<span class="gw-ex-fallback">받은 단가 없음</span>' : won(price) + '원') +
      (vendor || recv ? ' · ' + esc((vendor || '') + (recv ? ' ' + recv : '')) : '') +
      (fb && FALLBACK[fb] ? '<span class="gw-ex-fallback">' + esc(FALLBACK[fb]) + '</span>' : '');
  }
  function renderDev() {
    var o = opt(), box = $('exDev');
    o._dev = o._dev || [];
    var rows = singles(o);
    var n = rows.reduce(function (s, l) { return s + (Number(l.qty) || 0); }, 0);
    var kinds = uniq(rows.map(function (l) { return (l.product_key || {}).group; })).length;
    var sub = rows.length ? qtyText(n) + '대' + (kinds > 1 ? ' · ' + kinds + '종류' : '') : '브랜드·종류·평형·대수만 고르면 견적서 줄이 다 채워져요';
    var hasMulti = receivedLines(o).length > 0;
    if (!rows.length && !o._dev.length && hasMulti) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    var html = '<div class="gw-ex-sh"><h2 id="exDevH">기기</h2><p>' + esc(sub) + '</p></div>';
    if (S.meta.products_ready === false) {
      html += '<p class="gw-ex-empty">모델별 단가를 아직 옮기지 않아 기기를 고를 수 없어요. 옮긴 뒤 새로 고쳐 주세요.</p>';
    } else {
      if (rows.length || o._dev.length) {
        html += '<div class="gw-ex-dev gw-ex-devh" aria-hidden="true"><span>브랜드</span><span>종류</span><span>제품군</span><span>평형</span>' +
          '<span>모델 · 받은 단가</span><span>대수</span><span></span></div>';
      }
      html += rows.map(function (l) { return devRow(o, l, null); }).join('') +
        o._dev.map(function (d) { return devRow(o, null, d); }).join('');
      if (!rows.length && !o._dev.length) html += '<p class="gw-ex-empty">아직 기기가 없어요.</p>';
    }
    html += '<div class="gw-ex-adddev"><button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-dev"' +
      (S.meta.products_ready === false ? ' disabled' : '') + '>+ 기기 더하기</button>' +
      (hasMulti || o._multiOn ? '' : '<button type="button" class="gw-ex-addopt" data-act="multi-on">+ 멀티(거래처 견적 사진으로)</button>') + '</div>';
    box.innerHTML = html;
  }
  function ensureCats() {
    var o = opt(), want = {};
    singles(o).forEach(function (l) { var b = (l.product_key || {}).brand || o.brand; if (b) want[b] = 1; });
    Object.keys(o._sel || {}).forEach(function (k) { if (o._sel[k].brand) want[o._sel[k].brand] = 1; });
    (o._dev || []).forEach(function (d) { if (d.brand) want[d.brand] = 1; });
    var need = Object.keys(want).filter(function (b) { return !S.cat[b]; });
    if (!need.length) return;
    Promise.all(need.map(loadCat)).then(function () { renderDev(); }).catch(function (e) { msg(e.message, 'err'); });
  }
  function devTarget(ev) {
    var row = ev.target.closest('.gw-ex-dev[data-k]');
    if (!row) return null;
    var k = row.getAttribute('data-k'), o = opt();
    if (row.getAttribute('data-draft')) {
      var d = (o._dev || []).filter(function (x) { return x.dk === k; })[0];
      return d ? { draft: d, sel: d, k: k } : null;
    }
    var l = lineByKey(k);
    if (!l) return null;
    o._sel = o._sel || {};
    return { line: l, k: k, sel: o._sel[k] || null };
  }
  $('exDev').addEventListener('change', function (ev) {
    var f = ev.target.getAttribute('data-f'), t = devTarget(ev);
    if (!t || !f || f === 'qty') return;
    var o = opt(), v = ev.target.value;
    var sel = t.sel || (o._sel[t.k] = clone(selOf(o, t.line)));
    if (f === 'brand') { sel.brand = v; sel.group = sel.line = sel.py = sel.item = ''; }
    else if (f === 'group') { sel.group = v; sel.line = sel.py = sel.item = ''; }
    else if (f === 'line') { sel.line = v; sel.py = sel.item = ''; }
    else if (f === 'py') { sel.py = v; sel.item = ''; }
    else if (f === 'item') { sel.item = v; }
    else return;
    if (f === 'brand') {
      renderDev();
      loadCat(sel.brand).then(function () { renderDev(); focusDev(t.k, 'group'); }).catch(function (e) { msg(e.message, 'err'); });
      return;
    }
    var cands = sel.group && sel.line && sel.py !== '' ? candidates(sel) : [];
    if (cands.length === 1) sel.item = String(cands[0].id);
    if (sel.item) { applySel(t, sel); return; }
    renderDev();
    focusDev(t.k, { group: 'line', line: 'py', py: 'item' }[f] || f);
  });
  function focusDev(k, f) {
    var n = $('exDev').querySelector('.gw-ex-dev[data-k="' + CSS.escape(k) + '"] [data-f="' + f + '"]');
    if (n && !n.disabled) n.focus();
  }
  $('exDev').addEventListener('input', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'qty') return;
    var t = devTarget(ev);
    if (!t) return;
    if (t.draft) { t.draft.qty = ev.target.value; return; }
    setDevQty(t.line, ev.target);
  });
  function setDevQty(l, input) {
    var q = num(input.value);
    if (q == null) return;                           // 지우는 중 — 다른 값을 적을 때까지 기다림
    if (isNaN(q) || q < 1 || q > 999) {
      input.setAttribute('aria-invalid', 'true');
      msg('대수는 1~999 숫자로 적어 주세요. 기기를 빼려면 오른쪽 ×를 눌러 주세요.', 'err');
      return;
    }
    input.removeAttribute('aria-invalid');
    l.qty = q;
    afterChange(false);
  }
  // 기기 줄 하나 더하기 — 기기 칸의 [+ 기기 더하기]와, 멀티만 있는 안의 멀티 칸 [+ 싱글 기기 더하기](12-03 총괄: 멀티+싱글 섞기)가 같이 쓴다
  function addDev(o) {
    var b = o.brand || multiBrand(o) || (S.meta.brands || [])[0] || '';
    var d = { dk: key('d'), brand: b, group: '', line: '', py: '', item: '', qty: '1' };
    o._dev = (o._dev || []).concat([d]);
    renderDev();
    loadCat(b).then(function () { if (opt() === o) { renderDev(); focusDev(d.dk, 'group'); } }).catch(function (e) { msg(e.message, 'err'); });
  }
  $('exDev').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var act = a.getAttribute('data-act'), o = opt();
    if (act === 'add-dev') { addDev(o); return; }
    if (act === 'multi-on') { o._multiOn = true; renderDev(); renderMulti(); var f = $('exMulti').querySelector('input'); if (f) f.focus(); return; }
    var t = devTarget(ev);
    if (!t) return;
    if (act === 'drop-draft') { o._dev = o._dev.filter(function (x) { return x !== t.draft; }); renderDev(); return; }
    if (act === 'del-dev') { removeLine(t.k); return; }
    if (act === 'newer') { useNewer(t.line, a); return; }
    if (act === 'pick-one') { a.disabled = true; pickModel(t.line, Number(a.getAttribute('data-item')), null, '모델을 넣었어요.'); return; }
    if (act === 'minus' || act === 'plus') {
      var inp = a.parentNode.querySelector('[data-f="qty"]');
      var q = Math.max(1, (num(inp.value) || 1) - 1);
      inp.value = q;
      if (t.draft) t.draft.qty = String(q); else setDevQty(t.line, inp);
    }
  });
  // 대수 칸에 + 버튼을 두지 않는 대신 ↑↓ 키로 1씩(시안은 − 만 보임 — 늘리는 일은 숫자로 적는 경우가 많음)
  $('exDev').addEventListener('keydown', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'qty' || (ev.key !== 'ArrowUp' && ev.key !== 'ArrowDown')) return;
    ev.preventDefault();
    var t = devTarget(ev);
    if (!t) return;
    var q = Math.max(1, Math.min(999, (num(ev.target.value) || 1) + (ev.key === 'ArrowUp' ? 1 : -1)));
    ev.target.value = q;
    if (t.draft) t.draft.qty = String(q); else setDevQty(t.line, ev.target);
  });
  function existingCodes(o, skip) {
    return o.lines.filter(function (l) { return !skip || skip.indexOf(l.key) === -1; })
      .map(function (l) { return l.item_code; })
      .filter(function (c, i, a) { return c && a.indexOf(c) === i; });   // 겹친 코드는 한 번만(서버가 개수를 자름)
  }
  function applySel(t, sel) {
    var o = opt(), idx = S.cur, itemId = Number(sel.item);
    if (t.draft) {                                   // 새 기기 → 제품 + 기본 줄 묶음
      var q = num(t.draft.qty);
      if (q == null || isNaN(q) || q < 1) { msg('대수를 1 이상 숫자로 적어 주세요.', 'err'); renderDev(); return; }
      busyDev(true);
      post(URL_BASE + '/add-product', { item_id: itemId, qty: q, discount_pct: o.discount_pct, existing: existingCodes(o) }).then(function (j) {
        busyDev(false);
        if (S.opts[idx] !== o) return;
        if (!singles(o).length && !o.brand) o.brand = sel.brand;
        else if (!singles(o).length) o.brand = sel.brand;
        o.lines = o.lines.concat(j.result.lines);
        o.labor = o.labor.concat(j.result.labor);
        o._dev = o._dev.filter(function (x) { return x !== t.draft; });
        afterChange(true);
        msg('기기와 기본 줄을 넣었어요. 배관(대당 15m)·전기·에어가이드는 현장과 다르면 고쳐 주세요.', 'ok');
      }).catch(function (e) { busyDev(false); msg(e.message, 'err'); renderDev(); });
      return;
    }
    var l = t.line;
    if (String(l.source_id) === String(itemId) && !l.needs_pick) { delete o._sel[t.k]; renderDev(); return; }
    if (l.needs_pick) {                              // 브랜드 바꾼 뒤 모델만 비어 있던 줄 — 묶음 줄은 그대로 두고 제품 줄만
      pickModel(l, itemId, null, '모델을 넣었어요.');
      return;
    }
    replaceBundle(l, itemId, sel);
  }
  function busyDev(on) {
    var b = $('exDev');
    if (on) b.setAttribute('aria-busy', 'true'); else b.removeAttribute('aria-busy');
  }
  function pickModel(l, itemId, priceId, okText) {
    var o = opt(), idx = S.cur, k = l.key;
    busyDev(true);
    return post(URL_BASE + '/pick-model', { item_id: itemId, qty: l.qty || 1, discount_pct: o.discount_pct, price_id: priceId })
      .then(function (j) {
        busyDev(false);
        if (S.opts[idx] !== o || !lineByKey(k)) return;
        var nl = j.result;
        nl.key = k; nl.id = l.id;
        o.lines = o.lines.map(function (x) { return x.key === k ? nl : x; });
        if (o._sel) delete o._sel[k];
        afterChange(true);
        msg(okText, 'ok');
      }).catch(function (e) { busyDev(false); msg(e.message, 'err'); });
  }
  function useNewer(l, btn) {
    if (!l.newer) return;
    btn.disabled = true;
    pickModel(l, l.source_id, l.newer.price_id, '새 단가 ' + won(l.newer.price) + '원으로 바꿨어요. 판매 단가도 다시 계산했어요.');
  }
  // 종류·평형이 바뀌면 설치비·받침대·도급이 달라진다 — 그 기기의 묶음을 빼고 새로 넣는다(손으로 고친 배관 m 은 옮겨 둠)
  function replaceBundle(l, itemId, sel) {
    var o = opt(), idx = S.cur, k = l.key;
    var fol = o.lines.filter(function (x) { return x.follow_key === k; });
    var dk = [k].concat(fol.map(function (x) { return x.key; }));
    var pipe = fol.filter(function (x) { return x.item_code === 'pipe' && x.qty_manual; })[0];
    busyDev(true);
    post(URL_BASE + '/add-product', { item_id: itemId, qty: l.qty || 1, discount_pct: o.discount_pct, existing: existingCodes(o, dk) })
      .then(function (j) {
        busyDev(false);
        if (S.opts[idx] !== o || !lineByKey(k)) return;
        var nl = j.result.lines, np = nl.filter(function (x) { return x.kind === 'product'; })[0];
        if (pipe && np) {
          nl.forEach(function (x) {
            if (x.item_code === 'pipe' && x.follow_key === np.key) { x.qty = pipe.qty; x.qty_manual = true; x.remark = pipe.remark; }
          });
        }
        var at = o.lines.indexOf(l);
        var rest = o.lines.filter(function (x) { return dk.indexOf(x.key) === -1; });
        var before = o.lines.slice(0, at).filter(function (x) { return dk.indexOf(x.key) === -1; }).length;
        o.lines = rest.slice(0, before).concat(nl, rest.slice(before));
        o.labor = o.labor.filter(function (w) { return !(dk.indexOf(w.from_line_key) !== -1 && w.rule); }).concat(j.result.labor);
        if (singles(o).length === 1) o.brand = sel.brand;
        delete o._sel[k];
        afterChange(true);
        msg('기기를 바꾸고 설치·배관·받침대 줄과 도급을 새로 넣었어요' + (pipe ? '(고친 배관 ' + qtyText(pipe.qty) + 'm 은 그대로)' : '') + '.', 'ok');
      }).catch(function (e) { busyDev(false); msg(e.message, 'err'); renderDev(); });
  }

  // ── 줄 지우기(제품이면 묶음 줄·이어진 도급도) ──────────────────
  function removeLine(k) {
    var o = opt(), me = lineByKey(k);
    if (!me) return;
    var dk = [k].concat(o.lines.filter(function (l) { return l.follow_key === k; }).map(function (l) { return l.key; }));
    var shared = [];
    if (isSingle(me) && !o.lines.some(function (l) { return isSingle(l) && l.key !== k; })) {
      o.lines.forEach(function (l) {          // 마지막 기기 — 안에 한 번만 넣은 줄도(멀티가 남아 있으면 전기공사는 둠)
        if (l.follow_key || SHARED.indexOf(l.item_code) === -1) return;
        if (l.item_code === 'electric' && receivedLines(o).length) return;
        shared.push(l.key);
      });
    }
    if (isReceived(me) && !o.lines.some(function (l) { return isReceived(l) && l.key !== k; })) {
      o.lines.forEach(function (l) {          // 마지막 멀티 줄 — 멀티 공사 줄도(싱글이 없으면 전기공사도)
        if (MULTI_WORK.indexOf(l.item_code) !== -1 || (l.item_code === 'electric' && !singles(o).length && !l.follow_key)) shared.push(l.key);
      });
    }
    if (shared.length) {
      var names = o.lines.filter(function (l) { return shared.indexOf(l.key) !== -1; }).map(function (l) { return l.name || '줄'; });
      if (!window.confirm('마지막 ' + (isReceived(me) ? '멀티 줄' : '기기') + '이에요. 함께 넣은 ' + names.join('·') +
          ' 줄도 같이 지울까요? 이어진 도급 줄도 빠져요.')) return;
      dk = dk.concat(shared);
    }
    o.lines = o.lines.filter(function (l) { return dk.indexOf(l.key) === -1; });
    var gone = o.labor.filter(function (w) { return dk.indexOf(w.from_line_key) !== -1 && w.rule; }).length;
    o.labor = o.labor.filter(function (w) { return !(dk.indexOf(w.from_line_key) !== -1 && w.rule); });
    if (o._sel) delete o._sel[k];
    if (S.drawer && S.drawer.type === 'line' && dk.indexOf(S.drawer.key) !== -1) closeDrawer();
    afterChange(true);
    var left = o.labor.filter(function (w) { return dk.indexOf(w.from_line_key) !== -1; }).length;
    var parts = [];
    if (dk.length > 1) parts.push('함께 넣은 줄 ' + (dk.length - 1) + '개');
    if (gone) parts.push('이어진 도급 줄 ' + gone + '개');
    var t = (me.name || '줄') + ' 줄을 뺐어요' + (parts.length ? '(' + parts.join('·') + '도)' : '') + '.';
    if (left) t += ' 직접 이은 도급 줄 ' + left + '개는 남겨 뒀어요 — 필요 없으면 원가·마진에서 지워 주세요.';
    msg(t, left ? 'err' : 'info');
  }

  // ── 멀티(거래처 견적 사진) ─────────────────────────────────────
  function multiBrand(o) { return o.brand || (S.meta.brands || [])[0] || ''; }
  function loadMcat(brand) {
    if (!brand) return Promise.resolve(null);
    if (S.mcat[brand]) return Promise.resolve(S.mcat[brand]);
    return api('/api/estimates/multi-catalog?brand=' + encodeURIComponent(brand)).then(function (j) { S.mcat[brand] = j; return j; });
  }
  function mItemLabel(i) { return i.model + (i.variant ? ' (' + i.variant + ')' : ''); }
  function findMitem(brand, text) {
    var c = S.mcat[brand], t = String(text || '').trim().toUpperCase();
    if (!c || !t) return null;
    return c.items.filter(function (i) { return mItemLabel(i).toUpperCase() === t; })[0] ||
      c.items.filter(function (i) { return i.model.toUpperCase() === t; })[0] || null;
  }
  function photoSum(o) {
    return receivedLines(o).reduce(function (s, l) { return s + (Number(l.vendor_price) || 0) * (Number(l.qty) || 0); }, 0);
  }
  function photoCheck(o) {
    var src = o.multi_source || {}, sum = photoSum(o), qt = num(src.quote_total);
    if (!receivedLines(o).length) return '';
    if (qt == null || isNaN(qt)) return '<span>넣은 줄 합 ' + won(sum) + '원(VAT 포함)</span>';
    if (Math.round(qt) === Math.round(sum)) return '<span>사진 합계 ' + won(qt) + '원과 넣은 줄 합이 같아요</span>';
    return '<span class="gw-ex-photocheck bad">사진 합계 ' + won(qt) + '원 · 넣은 줄 합 ' + won(sum) + '원 — ' + won(Math.abs(qt - sum)) + '원 차이</span>';
  }
  function renderMulti() {
    var o = opt(), box = $('exMulti'), rec = receivedLines(o);
    if (!rec.length && !o._multiOn) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    o.multi_source = o.multi_source || {};
    o._mrows = o._mrows || [];
    if (!rec.length && !o._mrows.length) o._mrows.push({ mk: key('r'), text: '', qty: '1', price: '' });
    var src = o.multi_source, brand = multiBrand(o);
    if (!src.vendor && (S.meta.default_vendor || {})[brand]) src.vendor = S.meta.default_vendor[brand];
    var c = S.mcat[brand];
    var vendors = uniq(Object.keys(S.meta.default_vendor || {}).map(function (b) { return S.meta.default_vendor[b]; }));
    var photo = '<div class="gw-ex-photo"><h3>거래처 견적 사진</h3>' +
      (rec.length ? '<span>브랜드 ' + esc(brand) + '</span>'
        : '<label>브랜드' + selBox('mbrand', '멀티 브랜드', '브랜드', S.meta.brands || [], brand).replace('class="form-select"', 'class="form-select form-select-sm"') + '</label>') +
      '<label>거래처<input class="form-control" data-m="vendor" list="exVendors" value="' + esc(src.vendor || '') + '" maxlength="40" autocomplete="off"></label>' +
      '<datalist id="exVendors">' + vendors.map(function (v) { return '<option value="' + esc(v) + '">'; }).join('') + '</datalist>' +
      '<label>견적 날짜<input type="date" class="form-control" data-m="received_on" value="' + esc(src.received_on || '') + '"></label>' +
      '<label>사진 합계(VAT 포함)<input class="form-control num" data-m="quote_total" inputmode="numeric" value="' +
        esc(src.quote_total == null || src.quote_total === '' ? '' : won(num(src.quote_total))) + '" placeholder="사진 맨 아래 합계"></label>' +
      '<label>유효 기한<input type="date" class="form-control" data-m="valid_until" value="' + esc(src.valid_until || '') + '"></label>' +
      '<label>사진 이름<input class="form-control" data-m="file_ref" value="' + esc(src.file_ref || '') + '" maxlength="200" placeholder="예: 엘림_멀티견적_20261203_9" autocomplete="off"></label>' +
      '<small class="muted">사진 파일은 올리지 않고 이름만 적어 둬요. 받은 단가는 저장할 때 모델별 단가 이력에도 쌓여요.</small></div>';
    var rows = rec.map(function (l) {
      var pk = l.product_key || {}, cmp = l.compare || null;
      var role = MULTI_ROLE[pk.category] || l.name;
      return '<tr data-k="' + esc(l.key) + '"><td>' + esc(role) + '</td>' +
        '<td><b>' + esc(l.spec) + '</b>' + (l.remark ? ' <span class="muted">' + esc(l.remark) + '</span>' : '') + '</td>' +
        '<td><input class="form-control num" data-f="qty" inputmode="decimal" value="' + esc(qtyText(l.qty)) + '" aria-label="' + esc(l.spec + ' 수량') + '"></td>' +
        '<td><input class="form-control num" data-f="vendor_price" inputmode="numeric" value="' + esc(won(l.vendor_price)) + '" aria-label="' + esc(l.spec + ' 받은 단가(VAT 포함)') + '"></td>' +
        '<td>' + (cmp ? '<span class="gw-ex-cmp ' + esc(cmp.kind) + '">' + esc(cmp.text) + '</span>' : '') + '</td>' +
        '<td><button type="button" class="gw-ex-x" data-act="del-rec" aria-label="' + esc(l.spec + ' 줄 빼기') + '">' + X_ICON + '</button></td></tr>';
    }).join('');
    var drafts = o._mrows.map(function (r) {
      var it = findMitem(brand, r.text);
      return '<tr data-mk="' + esc(r.mk) + '"><td>' + esc(it ? (MULTI_ROLE[it.category] || it.name) : '—') + '</td>' +
        '<td><input class="form-control" data-d="text" list="exMcat" value="' + esc(r.text) + '" placeholder="모델 찾기" autocomplete="off" spellcheck="false" aria-label="모델">' +
          (it && it.hp_label ? '<small class="muted">' + esc(it.hp_label) + '</small>' : '') + '</td>' +
        '<td><input class="form-control num" data-d="qty" inputmode="decimal" value="' + esc(r.qty) + '" aria-label="수량"></td>' +
        '<td><input class="form-control num" data-d="price" inputmode="numeric" value="' + esc(r.price) + '" aria-label="받은 단가(VAT 포함)"' +
          (it && it.last_price ? ' placeholder="지난 ' + esc(won(it.last_price)) + '"' : ' placeholder="사진의 단가"') + '></td>' +
        '<td><span class="gw-ex-cmp none">' + (it ? (it.last_price ? '지난 값 ' + esc(md(it.last_on)) : '처음 받는 모델') : '') + '</span></td>' +
        '<td><button type="button" class="gw-ex-x" data-act="drop-mrow" aria-label="이 사진 줄 빼기">' + X_ICON + '</button></td></tr>';
    }).join('');
    box.innerHTML = '<div class="gw-ex-sh"><h2 id="exMultiH">기기 · 멀티</h2><p>거래처 견적 사진을 보고 모델·수량·받은 단가만 넣어요</p>' +
        (!rec.length ? '<span class="r"><button type="button" class="gw-ex-link" data-act="multi-off">멀티 닫기</button></span>' : '') + '</div>' +
      '<div class="gw-ex-mrow">' + photo + '<div><div class="gw-ex-tablewrap"><table class="gw-ex-v"><caption class="visually-hidden">거래처 견적 줄</caption>' +
        '<thead><tr><th scope="col">구분</th><th scope="col">모델</th><th scope="col" class="gw-ex-c-q">수량</th>' +
        '<th scope="col" class="gw-ex-c-p">받은 단가<small>VAT 포함</small></th><th scope="col">지난 값과 견줌</th><th scope="col" class="gw-ex-c-x"><span class="visually-hidden">빼기</span></th></tr></thead>' +
        '<tbody>' + rows + drafts + '</tbody></table></div>' +
        '<datalist id="exMcat">' + (c ? c.items.map(function (i) {
          return '<option value="' + esc(mItemLabel(i)) + '">' + esc([MULTI_ROLE[i.category] || i.name, i.hp_label, i.kind].filter(Boolean).join(' · ')) + '</option>';
        }).join('') : '') + '</datalist>' +
        '<div class="gw-ex-qfoot"><button type="button" class="gw-ex-link" data-act="add-mrow">+ 사진 줄 더하기</button>' +
          ($('exDev').hidden && S.meta.products_ready !== false ? '<button type="button" class="gw-ex-link" data-act="add-single">+ 싱글 기기 더하기</button>' : '') +
          (o._mrows.length ? '<button type="button" class="btn btn-sm btn-primary" data-act="put-multi">사진 줄 ' + o._mrows.length + '개 넣기</button>' : '') +
          '<span class="r" id="exPhotoCheck">' + photoCheck(o) + '</span></div>' +
        (!c ? '<p class="gw-ex-empty">' + esc(brand) + ' 멀티 모델을 불러오는 중…</p>' : (!c.items.length ? '<p class="gw-ex-empty">' + esc(brand) + ' 멀티 모델이 아직 없어요.</p>' : '')) +
      '</div></div>';
    if (!c) loadMcat(brand).then(function () { if (opt() === o) renderMulti(); }).catch(function (e) { msg(e.message, 'err'); });
  }
  $('exMulti').addEventListener('input', function (ev) {
    var o = opt(), t = ev.target, m = t.getAttribute('data-m');
    if (m) {
      o.multi_source = o.multi_source || {};
      if (m === 'quote_total') {
        var q = num(t.value);
        if (q != null && (isNaN(q) || q < 0)) { t.setAttribute('aria-invalid', 'true'); msg('사진 합계는 숫자로 적어 주세요.', 'err'); return; }
        t.removeAttribute('aria-invalid');
        o.multi_source.quote_total = q;
        var pc = $('exPhotoCheck');
        if (pc) pc.innerHTML = photoCheck(o);
      } else o.multi_source[m] = t.value;
      setDirty(true);
      renderCheck();
      return;
    }
    var d = t.getAttribute('data-d');
    if (d) {
      var mr = t.closest('tr[data-mk]'), r = (o._mrows || []).filter(function (x) { return x.mk === mr.getAttribute('data-mk'); })[0];
      if (r) r[d] = t.value;
      return;
    }
    var f = t.getAttribute('data-f'), tr = t.closest('tr[data-k]');
    if (!f || !tr) return;
    var l = lineByKey(tr.getAttribute('data-k'));
    if (!l) return;
    var v = num(t.value);
    if (v == null) return;
    if (isNaN(v) || v <= 0) {
      t.setAttribute('aria-invalid', 'true');
      msg((f === 'qty' ? '수량' : '받은 단가') + '은(는) 0보다 큰 숫자로 적어 주세요.', 'err');
      return;
    }
    t.removeAttribute('aria-invalid');
    l[f] = v;
    if (f === 'vendor_price') { l.compare = { kind: 'none', text: '저장하면 지난 값과 다시 견줘요' }; var cc = tr.querySelector('.gw-ex-cmp'); if (cc) { cc.className = 'gw-ex-cmp none'; cc.textContent = l.compare.text; } }
    var pc2 = $('exPhotoCheck');
    if (pc2) pc2.innerHTML = photoCheck(o);
    afterChange(false);
  });
  $('exMulti').addEventListener('change', function (ev) {
    var o = opt(), t = ev.target;
    if (t.getAttribute('data-f') === 'mbrand') {
      o.brand = t.value;
      o.multi_source = o.multi_source || {};
      o.multi_source.vendor = (S.meta.default_vendor || {})[t.value] || '';
      setDirty(true);
      renderMulti(); renderTabs();
      return;
    }
    if (t.getAttribute('data-d') === 'text') {        // 모델을 고르면 구분·지난 값을 채워 보인다
      var mk = t.closest('tr[data-mk]').getAttribute('data-mk');
      renderMulti();
      var n = $('exMulti').querySelector('tr[data-mk="' + CSS.escape(mk) + '"] [data-d="qty"]');
      if (n) n.focus();
    }
  });
  $('exMulti').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var o = opt(), act = a.getAttribute('data-act');
    if (act === 'add-single') { addDev(o); renderMulti(); return; }
    if (act === 'add-mrow') {
      var r = { mk: key('r'), text: '', qty: '1', price: '' };
      o._mrows = (o._mrows || []).concat([r]);
      renderMulti();
      var n = $('exMulti').querySelector('tr[data-mk="' + CSS.escape(r.mk) + '"] [data-d="text"]');
      if (n) n.focus();
    } else if (act === 'drop-mrow') {
      var mk = a.closest('tr[data-mk]').getAttribute('data-mk');
      o._mrows = o._mrows.filter(function (x) { return x.mk !== mk; });
      renderMulti();
    } else if (act === 'multi-off') {
      o._multiOn = false; o._mrows = [];
      renderMulti(); renderDev();
    } else if (act === 'del-rec') {
      removeLine(a.closest('tr[data-k]').getAttribute('data-k'));
    } else if (act === 'put-multi') putMulti(a);
  });
  function putMulti(btn) {
    var o = opt(), idx = S.cur, brand = multiBrand(o), rows = [], bad = '';
    (o._mrows || []).forEach(function (r, i) {
      if (bad) return;
      var it = findMitem(brand, r.text), q = num(r.qty), p = num(r.price);
      if (!it) bad = (i + 1) + '번째 사진 줄: 목록에서 모델을 골라 주세요(' + brand + ' 멀티 모델).';
      else if (q == null || isNaN(q) || q <= 0) bad = it.model + ': 수량을 1 이상으로 적어 주세요.';
      else if (p == null || isNaN(p) || p <= 0) bad = it.model + ': 사진의 받은 단가를 넣어 주세요.';
      else rows.push({ product_id: it.id, qty: q, price: p, vat: 1 });
    });
    if (bad) { msg(bad, 'err'); return; }
    if (!rows.length) return;
    btn.disabled = true;
    post(URL_BASE + '/add-multi', { rows: rows, existing: existingCodes(o), lines: payload(o).lines }).then(function (j) {
      if (S.opts[idx] !== o) return;
      if (!o.brand) o.brand = brand;
      o.lines = o.lines.concat(j.result.lines);
      o.labor = o.labor.concat(j.result.labor);
      o._mrows = [];
      afterChange(true);
      msg('사진 줄 ' + rows.length + '개를 넣었어요' + (j.result.lines.length > rows.length ? '(멀티 공사 줄도 함께)' : '') +
        '. 공사 줄 수량은 실내기 대수를 따라가요.', 'ok');
    }).catch(function (e) { btn.disabled = false; msg(e.message, 'err'); });
  }

  // ── 견적서 줄(묶음 머리 줄) ───────────────────────────────────
  function autoQty(o, l) {             // 따라가기 규칙으로 나올 수량(손으로 고친 줄을 되돌릴 때 기준)
    if (l.qty_rule === 'indoor' || l.qty_rule === 'branch') {
      var n = o.lines.filter(function (x) { return isReceived(x) && (x.product_key || {}).category === 'multi_in'; })
        .reduce(function (s, x) { return s + (Number(x.qty) || 0); }, 0);
      return l.qty_rule === 'indoor' ? n : Math.max(0, n - 1);
    }
    var src = l.follow_key ? lineByKey(l.follow_key) : null;
    if (!src) return null;
    return (Number(src.qty) || 0) * (l.qty_rule === 'pipe15' ? 15 : 1);
  }
  function touched(o, l) {
    var marks = [];
    if (l.price_overridden && l.base_price != null) marks.push({ what: 'price', text: '고침 · 기준 ' + won(l.base_price) + '원' });
    if (l.qty_manual && l.qty_rule) {
      var a = autoQty(o, l);
      if (a != null && a !== Number(l.qty)) marks.push({ what: 'qty', text: '고침 · 기준 ' + qtyText(a) + (l.unit || '') });
    }
    return marks;
  }
  function groupInfo(o) {
    var gi = {}, prodKeys = {}, hasSingle = singles(o).length > 0, hasMulti = receivedLines(o).length > 0;
    singles(o).forEach(function (p) {
      var pk = p.product_key || {};
      prodKeys[p.key] = 1;
      gi[p.key] = { id: p.key, label: [pk.group, pk.direction, pyText(pk.pyeong)].filter(Boolean).join(' ') + ' × ' + qtyText(p.qty) + '대' };
    });
    var rec = receivedLines(o);
    var outs = rec.filter(function (l) { return (l.product_key || {}).category === 'multi_out'; })
      .map(function (l) { return (l.product_key || {}).hp ? qtyText(l.product_key.hp) + 'HP' : l.spec; });
    var ins = rec.filter(function (l) { return (l.product_key || {}).category === 'multi_in'; })
      .reduce(function (s, l) { return s + (Number(l.qty) || 0); }, 0);
    var mg = { id: 'multi', label: '멀티' + (outs.length ? ' 실외기 ' + outs.join('·') : '') + (ins ? ' + 실내기 ' + qtyText(ins) + '대' : '') };
    var work = { id: 'mwork', label: '공사', sub: '실내기 대수를 따라가요', common: true };
    var common = { id: 'common', label: '공통', sub: '안마다 한 번', common: true };
    var added = { id: 'added', label: '더한 줄', sub: '기준가에서·직접 넣은 줄', common: true };
    var out = {};
    o.lines.forEach(function (l) {
      if (gi[l.key]) out[l.key] = gi[l.key];
      else if (l.follow_key && prodKeys[l.follow_key]) out[l.key] = gi[l.follow_key];
      else if (isReceived(l)) out[l.key] = mg;
      else if (MULTI_WORK.indexOf(l.item_code) !== -1 || (l.item_code === 'electric' && hasMulti && !hasSingle)) out[l.key] = work;
      else if (SHARED.indexOf(l.item_code) !== -1) out[l.key] = common;
      else out[l.key] = added;
    });
    return out;
  }
  function inlineQty(l) { return l.item_code === 'pipe' || l.item_code === 'branch'; }
  function lineRow(o, l) {
    var marks = touched(o, l);
    var nm = esc(l.name || (l.source_type === 'manual' ? '(품명 없음)' : '')) +
      marks.map(function (m) {
        return '<span class="gw-ex-tmark">' + esc(m.text) + ' <button type="button" class="gw-ex-link" data-act="revert" data-what="' + m.what + '">되돌리기</button></span>';
      }).join('');
    var qty = inlineQty(l)
      ? '<input class="gw-ex-qin' + (l.qty_manual ? ' own' : '') + '" data-f="qty" inputmode="decimal" value="' + esc(qtyText(l.qty)) + '" aria-label="' +
        esc((l.name || '줄') + ' 수량(' + (l.unit || '') + ')') + '">'
      : esc(qtyText(l.qty));
    var price = l.needs_pick ? '<span class="gw-ex-unk">모델 필요</span>'
      : (l.unit_price == null ? '<span class="gw-ex-unk">단가 필요</span>' : won(l.unit_price));
    var need = l.needs_pick || l.unit_price == null;
    return '<tr class="gw-ex-row' + (need ? ' gw-ex-need' : '') + '" data-k="' + esc(l.key) + '" tabindex="0" title="눌러서 이 줄 고치기">' +
      '<td' + (marks.length ? ' class="gw-ex-touched"' : '') + '>' + nm + '</td><td>' + esc(l.spec) + '</td>' +
      '<td class="c">' + qty + '</td><td class="c">' + esc(l.unit) + '</td>' +
      '<td class="num">' + price + '</td><td class="num" data-amt>' + won(l.amount) + '</td>' +
      '<td class="muted">' + esc(l.remark) + '</td></tr>';
  }
  function renderLines() {
    var o = opt(), g = groupInfo(o), prev = null, html = '';
    var nTouched = o.lines.filter(function (l) { return touched(o, l).length; }).length;
    if (!nTouched) o._touchedOnly = false;
    o.lines.forEach(function (l) {
      if (o._touchedOnly && !touched(o, l).length) return;
      var gr = g[l.key];
      if (gr && (!prev || prev.id !== gr.id)) {
        html += '<tr class="gw-ex-grp' + (gr.common ? ' common' : '') + '"><td colspan="7">' + esc(gr.label) +
          (gr.sub ? '<span>' + esc(gr.sub) + '</span>' : '') + '</td></tr>';
      }
      prev = gr;
      html += lineRow(o, l);
    });
    $('exLines').innerHTML = html || '<tr><td colspan="7" class="gw-empty">' +
      (receivedLines(o).length || o._multiOn ? '사진 줄을 넣으면 견적서 줄이 채워져요.' : '위 기기에서 브랜드·종류·평형을 고르면 견적서 줄이 채워져요.') + '</td></tr>';
    var multi = receivedLines(o).length > 0;
    $('exLinesHead').innerHTML = '<h2 id="exLinesH">견적서 줄</h2><p>' +
      (nTouched ? '고친 줄 ' + nTouched : (multi ? '제품 판매 단가는 받은 단가에서 계산 · 공사 줄은 기준가'
        : '고객에게 나가는 그대로예요. 수량·단가를 고치면 그 줄에만 표시가 남아요')) + '</p>' +
      (nTouched ? '<span class="r"><button type="button" class="gw-ex-link" data-act="touched-only" aria-pressed="' + !!o._touchedOnly + '">' +
        (o._touchedOnly ? '모든 줄 보기' : '고친 줄만 보기') + '</button></span>' : '');
    renderLinesFoot();
    renderNotes();
  }
  function renderLinesFoot() {
    var o = opt(), multi = receivedLines(o).length > 0;
    var rates = (S.meta.rates || []).filter(function (r) { return r.price != null; });
    var add = S.addLineOpen
      ? '<div class="gw-ex-addline"><label>기준가에서<select class="form-select form-select-sm" id="exAddRate"><option value="">기준가 줄 고르기</option>' +
          rates.map(function (r) {
            return '<option value="' + r.id + '">' + esc(r.name + (r.spec ? ' · ' + r.spec : '') + ' · ' + won(r.price) + '원/' + r.unit) + '</option>';
          }).join('') + '</select></label>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-rate">기준가 줄 넣기</button>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-manual">직접 줄 넣기</button>' +
        '<button type="button" class="gw-ex-link" data-act="add-close">닫기</button></div>'
      : '<button type="button" class="gw-ex-link" data-act="add-open">+ 줄 더하기(기준가에서·직접)</button>' +
        (o.lines.length ? '<span class="r">배관 m처럼 현장마다 다른 칸만 바로 고쳐요. 다른 칸은 줄을 눌러 고쳐요</span>' : '');
    var ms = S.meta.multi_sale || {};
    $('exLinesFoot').innerHTML = add +
      (multi && S.meta.multi_sale_draft ? '<p class="gw-ex-footnote" style="width:100%">멀티 판매 단가 규칙은 아직 가안이에요: 실외기 받은 단가 × ' +
        esc(ms.multi_out) + ', 실내기·부속 × ' + esc(ms.multi_in) + ', 천 원 올림. 고치려면 줄을 눌러 단가를 바꿔 주세요.</p>' : '');
  }
  function renderNotes() {
    var t = opt().totals || {}, inc = t.incomplete || [], parts = [];
    if (t.amount_text) parts.push('<dt>견적서 금액 칸</dt><dd>' + (inc.length ? '덜 된 줄이 있어 아직 쓸 수 없어요' : esc(t.amount_text)) + '</dd>');
    if (t.notes && t.notes[1]) parts.push('<dt>견적서 안내 문구</dt><dd>' + esc(t.notes[1]) + (t.notes[1] === '전기 공사 포함' ? ' <span class="muted">(전기공사 줄을 지우면 미포함)</span>' : '') + '</dd>');
    $('exFormNotes').innerHTML = opt().lines.length ? parts.join('') : '';
  }
  function renderLinesKeepFocus() {
    var a = document.activeElement, tr = a && a.closest && a.closest('#exLines tr[data-k]');
    var k = tr && tr.getAttribute('data-k'), f = a && a.getAttribute && a.getAttribute('data-f');
    var s = null, e = null;
    try { s = a.selectionStart; e = a.selectionEnd; } catch (x) { s = null; }
    renderLines();
    if (!k) return;
    var row = $('exLines').querySelector('tr[data-k="' + CSS.escape(k) + '"]');
    var n = row && (f ? row.querySelector('[data-f="' + f + '"]') : row);
    if (!n) return;
    n.focus();
    if (s != null && n.setSelectionRange) { try { n.setSelectionRange(s, e); } catch (x) { /* 선택 불가 칸 */ } }
  }
  $('exLines').addEventListener('input', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'qty') return;
    var l = lineByKey(ev.target.closest('tr[data-k]').getAttribute('data-k'));
    if (!l) return;
    setLineQty(opt(), l, ev.target);
  });
  function setLineQty(o, l, input) {
    var q = num(input.value);
    if (q != null && (isNaN(q) || q < 0)) { input.setAttribute('aria-invalid', 'true'); msg('수량은 0 이상 숫자로 적어 주세요.', 'err'); return false; }
    input.removeAttribute('aria-invalid');
    l.qty = q == null ? 0 : q;
    if (l.qty_rule) {
      var a = autoQty(o, l);
      l.qty_manual = !(a != null && l.qty === a);   // 기준과 같게 적으면 다시 따라가기
      input.classList.toggle('own', l.qty_manual);
    }
    afterChange(false);
    return true;
  }
  $('exLines').addEventListener('click', function (ev) {
    var tr = ev.target.closest('tr[data-k]');
    if (!tr) return;
    var l = lineByKey(tr.getAttribute('data-k'));
    if (!l) return;
    var a = ev.target.closest('[data-act="revert"]');
    if (a) { revert(l, a.getAttribute('data-what')); return; }
    if (ev.target.closest('input, button, a')) return;
    openLine(l.key, tr);
  });
  $('exLines').addEventListener('keydown', function (ev) {
    if (ev.key !== 'Enter' && ev.key !== ' ') return;
    var tr = ev.target.closest('tr[data-k]');
    if (!tr || ev.target !== tr) return;
    ev.preventDefault();
    openLine(tr.getAttribute('data-k'), tr);
  });
  function revert(l, what) {
    if (what === 'price') { l.unit_price = l.base_price; l.price_overridden = false; }
    else { l.qty_manual = false; var a = autoQty(opt(), l); if (a != null) l.qty = a; }
    afterChange(true);
    msg((l.name || '줄') + ' ' + (what === 'price' ? '단가' : '수량') + '를 기준으로 되돌렸어요.', 'ok');
  }
  $('exLinesHead').addEventListener('click', function (ev) {
    if (!ev.target.closest('[data-act="touched-only"]')) return;
    opt()._touchedOnly = !opt()._touchedOnly;
    renderLines();
    var b = $('exLinesHead').querySelector('[data-act="touched-only"]');
    if (b) b.focus();
  });
  $('exLinesFoot').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var o = opt(), act = a.getAttribute('data-act');
    if (act === 'add-open' || act === 'add-close') {
      S.addLineOpen = act === 'add-open';
      renderLinesFoot();
      var f = S.addLineOpen ? $('exAddRate') : $('exLinesFoot').querySelector('[data-act="add-open"]');
      if (f) f.focus();
    } else if (act === 'add-manual') {
      var nl = { id: null, key: key('m'), kind: 'other', item_code: '', name: '', spec: '', qty: 1, unit: '식', unit_price: null,
        base_price: null, price_overridden: false, amount: 0, cost_kind: 'other', cost_unit: null, cost_manual: false,
        source_type: 'manual', source_id: null, rate_candidate: false, vendor_price: null, vendor_vat: null, product_key: null,
        needs_pick: false, remark: '' };
      o.lines.push(nl);
      afterChange(true);
      openLine(nl.key, a);
    } else if (act === 'add-rate') {
      var id = Number(($('exAddRate') || {}).value);
      var r = (S.meta.rates || []).filter(function (x) { return x.id === id; })[0];
      if (!r) { msg('넣을 기준가 줄을 골라 주세요.', 'err'); return; }
      var mat = MATERIAL_CODES.indexOf(r.item_code) !== -1;
      o.lines.push({ id: null, key: key('r'), kind: mat ? 'material' : 'install', item_code: r.item_code, name: r.name, spec: r.spec,
        qty: 1, unit: r.unit, unit_price: r.price, base_price: r.price, price_overridden: false, amount: 0,
        cost_kind: mat ? 'material' : 'labor', cost_unit: null, cost_manual: false, source_type: 'sale_rate', source_id: r.id,
        rate_candidate: r.candidate, vendor_price: null, vendor_vat: null, product_key: null, needs_pick: false, remark: '' });
      afterChange(true);
      msg(r.name + ' 줄을 넣었어요. 수량은 줄을 눌러 고쳐 주세요.', 'ok');
    }
  });

  // ── 오른쪽: 합계 ───────────────────────────────────────────────
  function totDl(t) {
    return (t.discount_amount ? '<div><dt>줄 금액 합</dt><dd>' + won(t.gross) + '원</dd></div><div><dt>합계 할인</dt><dd>−' + won(t.discount_amount) + '원</dd></div>' : '') +
      '<div><dt>공급가</dt><dd>' + won(t.supply) + '원</dd></div><div><dt>부가세</dt><dd>' + won(t.vat) + '원</dd></div>' +
      '<div class="big"><dt>합계</dt><dd>' + won(t.total) + '원</dd></div>';
  }
  function renderTot() {
    var o = opt(), t = o.totals || {};
    var discOn = S.discOpen || !!o.discount_amount;
    $('exTot').innerHTML = '<div class="gw-ex-sh"><h2 id="exTotH">합계</h2></div><dl id="exTotDl">' + totDl(t) + '</dl>' +
      '<div class="gw-ex-disc">' +
        (singles(o).length ? '<label for="exDisc">제품 할인율</label><input class="form-control pct" id="exDisc" inputmode="decimal" value="' + esc(o.discount_pct) + '">%' : '') +
        (discOn ? '' : '<button type="button" class="gw-ex-link" data-act="disc-open">합계 할인 넣기</button>') +
        (discOn ? '<div class="gw-ex-discbox"><input class="form-control" id="exDiscLabel" value="' + esc(o.discount_label || '') + '" maxlength="40" placeholder="할인" aria-label="합계 할인 이름">' +
          '<input class="form-control amt" id="exDiscAmt" inputmode="numeric" value="' + esc(o.discount_amount ? won(o.discount_amount) : '') + '" placeholder="0" aria-label="합계 할인(원)"></div>' : '') +
      '</div><p class="gw-ex-warn" id="exDiscWarn"' + (t.discount_warn ? '' : ' hidden') + '>제품 할인율이 ' + esc(S.meta.discount_warn_pct) + '%보다 커요. 맞는지 봐 주세요.</p>';
  }
  function patchTot() {
    var t = opt().totals || {}, dl = $('exTotDl');
    if (dl) dl.innerHTML = totDl(t);
    $('exTot').classList.remove('busy');
    var w = $('exDiscWarn');
    if (w) w.hidden = !t.discount_warn;
  }
  $('exTot').addEventListener('click', function (ev) {
    if (!ev.target.closest('[data-act="disc-open"]')) return;
    S.discOpen = true;
    renderTot();
    $('exDiscAmt').focus();
  });
  $('exTot').addEventListener('input', function (ev) {
    var o = opt(), id = ev.target.id;
    if (id === 'exDiscLabel') { o.discount_label = ev.target.value; setDirty(true); return; }
    if (id === 'exDisc') {
      var d = num(ev.target.value);
      if (d == null || isNaN(d) || d < 0 || d >= 100) { ev.target.setAttribute('aria-invalid', 'true'); msg('할인율은 0 이상 100 미만 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      o.discount_pct = d;
    } else if (id === 'exDiscAmt') {
      var a = num(ev.target.value);
      if (a != null && (isNaN(a) || a < 0)) { ev.target.setAttribute('aria-invalid', 'true'); msg('합계 할인은 0 이상 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      o.discount_amount = a || 0;
    } else return;
    afterChange(false);
  });

  // ── 오른쪽: 원가·마진(접힘, 펼친 상태 기억) ───────────────────
  try { if (window.localStorage.getItem(COST_OPEN_KEY) === '1') $('exCost').open = true; } catch (e) { /* 저장소 막힘 — 접힌 채로 */ }
  $('exCost').addEventListener('toggle', function () {
    try { window.localStorage.setItem(COST_OPEN_KEY, $('exCost').open ? '1' : '0'); } catch (e) { /* 기억 못 해도 화면은 됨 */ }
  });
  function renderMargin() {
    var t = opt().totals || {}, mg = $('exCostSum').querySelector('.gw-ex-mg');
    var n = (t.unknown || []).length + (t.incomplete || []).length;
    if (t.margin_amount == null) {
      mg.className = 'gw-ex-mg unk';
      mg.innerHTML = '모름<small>' + (n ? n + '줄 확인' : '계산 안 함') + '</small>';
    } else {
      mg.className = 'gw-ex-mg' + (t.margin_warn ? ' low' : '');
      mg.innerHTML = esc(t.margin_pct) + '%<small>' + won(t.margin_amount) + '원</small>';
    }
  }
  function costDl(t) {
    return '<div><dt>제품대</dt><dd>' + won(t.cost_product) + '원</dd></div>' +
      '<div><dt>자재비</dt><dd>' + won(t.cost_material) + '원</dd></div>' +
      '<div><dt>도급비</dt><dd>' + won(t.cost_labor) + '원</dd></div>' +
      '<div><dt>기타비</dt><dd>' + won(t.cost_other) + '원</dd></div>' +
      '<div class="sum"><dt>원가 합</dt><dd>' + (t.margin_amount == null ? '— <span class="muted">(빈 원가 있음)</span>' : won(t.cost_total) + '원') + '</dd></div>' +
      '<div><dt>공급가</dt><dd>' + won(t.supply) + '원</dd></div>' +
      '<div><dt>마진</dt><dd>' + (t.margin_amount == null ? '<span class="gw-ex-unk">모름</span>' : won(t.margin_amount) + '원 · ' + esc(t.margin_pct) + '%') + '</dd></div>';
  }
  function laborBase(w) {
    var it = w.labor_item_id ? laborById[w.labor_item_id] : null;
    return it && it.price != null ? it.price : null;
  }
  function laborRow(w) {
    var alts = (w.alt_ids || []).filter(function (id) { return laborById[id]; });
    var nm = alts.length > 1
      ? '<select class="form-select" data-f="alt" aria-label="' + esc((w.name || '도급') + ' 항목 바꾸기') + '">' + alts.map(function (id) {
          var it = laborById[id];
          return '<option value="' + id + '"' + (id === w.labor_item_id ? ' selected' : '') + '>' +
            esc(it.name + ' ' + (it.spec || '') + ' · ' + won(it.price) + '원' + (it.remark ? ' · ' + it.remark : '')) + '</option>';
        }).join('') + '</select>'
      : esc(w.name || '항목 없음') + (w.spec ? ' ' + esc(w.spec) : '');
    var src = w.from_line_key ? lineByKey(w.from_line_key) : null;
    // 설명은 한 줄(어느 줄 몫인지)만 — 조건(마력·대수)과 계산식은 마우스를 올리면, 확인할 말(note)은 '맞는지 봐 주세요'로(12-03 총괄 검수)
    var sub = src ? src.name + ' 몫' : '따로 넣은 도급';
    var tip = [w.labor_remark, w.rule === 'pipe' ? '배관 m − 15m × 대수' : ''].filter(Boolean).join(' · ');
    var base = laborBase(w);
    var own = w.price_manual && base != null
      ? '<small class="own">고침 · 기준 ' + won(base) + '원 <button type="button" class="gw-ex-link" data-act="base-price">되돌리기</button></small>' : '';
    return '<div class="gw-ex-lab" data-k="' + esc(w.key) + '"><span class="nm">' + nm + own + '</span><small class="sub"' + (tip ? ' title="' + esc(tip) + '"' : '') + '>' + esc(sub) + '</small>' +
      '<input class="form-control' + (w.qty_manual ? ' own' : '') + '" data-f="qty" inputmode="decimal" value="' + esc(qtyText(w.qty)) + '" aria-label="' + esc((w.name || '도급') + ' 수량') + '">' +
      '<input class="form-control' + (w.price_manual ? ' own' : '') + '" data-f="unit_price" inputmode="numeric" value="' + esc(w.unit_price == null ? '' : won(w.unit_price)) +
        '" placeholder="단가" aria-label="' + esc((w.name || '도급') + ' 도급 단가(이 견적에만)') + '">' +
      '<button type="button" class="gw-ex-x" data-act="del" aria-label="' + esc((w.name || '도급 줄') + ' 빼기') + '">' + X_ICON + '</button></div>';
  }
  // 15m 안쪽이라 0m 인 배관 도급 줄은 숨긴다(배관 m 가 늘면 저절로 수량이 생겨 다시 보임). 손으로 고친 줄은 그대로 보임
  function laborShown(w) { return !(w.rule === 'pipe' && !w.qty_manual && !w.price_manual && !(Number(w.qty) > 0)); }
  function renderCost() {
    var o = opt(), t = o.totals || {};
    renderMargin();
    var linkable = o.lines.filter(function (l) { return l.cost_kind === 'labor' && l.item_code !== 'drain'; });
    var add = S.laborAddOpen
      ? '<div class="gw-ex-ladd"><label>도급 항목(철거·도비·앵글·타공 등)<select class="form-select form-select-sm" id="exLaborPick"><option value="">도급비 목록에서 고르기</option>' +
          (S.meta.labor || []).map(function (it) {
            return '<option value="' + it.id + '">' + esc(it.name + (it.spec ? ' ' + it.spec : '') + ' · ' + (it.price == null ? '단가 없음' : won(it.price) + '원') +
              '/' + (it.unit || '') + (it.remark ? ' · ' + it.remark : '')) + '</option>';
          }).join('') + '</select></label>' +
        '<label>어느 견적서 줄 몫<select class="form-select form-select-sm" id="exLaborLink"><option value="">따로(견적서 줄 없음)</option>' +
          linkable.map(function (l) { return '<option value="' + esc(l.key) + '">' + esc(l.name + (l.spec ? ' ' + l.spec : '')) + '</option>'; }).join('') + '</select></label>' +
        '<div><button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-labor">도급 줄 넣기</button> ' +
        '<button type="button" class="gw-ex-link" data-act="labor-close">닫기</button></div></div>' : '';
    $('exCostBody').innerHTML = '<dl id="exCostDl">' + costDl(t) + '</dl>' +
      '<h3>도급 줄 <button type="button" class="gw-ex-link" data-act="suggest">다시 제안</button>' +
        '<button type="button" class="gw-ex-link" data-act="labor-open">+ 도급 줄</button></h3>' +
      '<div id="exLaborList">' + (o.labor.length ? o.labor.filter(laborShown).map(laborRow).join('')
        : '<p class="gw-ex-lempty">아직 도급 줄이 없어요. 기기를 넣으면 표준설치·배관 도급이 함께 들어가요.</p>') + '</div>' + add +
      (t.margin_warn ? '<p class="gw-ex-warn">마진율이 ' + esc(S.meta.margin_warn_pct) + '%보다 낮아요.</p>' : '');
  }
  function patchCost() {
    var o = opt(), t = o.totals || {};
    renderMargin();
    var re = o.laborRepicked;
    delete o.laborRepicked;
    if (re) msg('기기가 바뀌어 도급 줄을 ' + re + '(으)로 바꿨어요.', 'ok');
    var box = $('exCostBody');
    if (re || !box.contains(document.activeElement)) { renderCost(); return; }
    var dl = $('exCostDl');
    if (dl) dl.innerHTML = costDl(t);
    o.labor.forEach(function (w) {
      var row = box.querySelector('.gw-ex-lab[data-k="' + CSS.escape(w.key) + '"]');
      if (!row) return;
      var q = row.querySelector('[data-f="qty"]');
      if (q && document.activeElement !== q) q.value = qtyText(w.qty);
      var p = row.querySelector('[data-f="unit_price"]');
      if (p && document.activeElement !== p && p.getAttribute('aria-invalid') !== 'true') p.value = w.unit_price == null ? '' : won(w.unit_price);
    });
  }
  $('exCostBody').addEventListener('input', function (ev) {
    var row = ev.target.closest('.gw-ex-lab[data-k]'), f = ev.target.getAttribute('data-f');
    if (!row || !f || f === 'alt') return;
    var w = laborByKey(row.getAttribute('data-k'));
    if (!w) return;
    if (f === 'qty') {
      var q = num(ev.target.value);
      if (q != null && (isNaN(q) || q < 0)) { ev.target.setAttribute('aria-invalid', 'true'); msg('도급 수량은 0 이상 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      w.qty = q == null ? 0 : q;
      w.qty_manual = true;
      ev.target.classList.add('own');
    } else if (f === 'unit_price') {
      var p = num(ev.target.value), b = laborBase(w);
      var bad = p != null && isNaN(p) ? '도급 단가를 숫자로 적어 주세요.'
        : b != null && p == null ? '도급 단가를 넣어 주세요. 기준 단가로 돌리려면 [되돌리기]를 눌러 주세요.'
        : b != null && p <= 0 ? '도급 단가는 0원보다 커야 해요. 이 도급을 빼려면 ×를 눌러 주세요.' : '';
      if (bad) { ev.target.setAttribute('aria-invalid', 'true'); msg(bad, 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      w.unit_price = p;
      var was = !!w.price_manual;
      w.price_manual = b != null && p !== b;
      ev.target.classList.toggle('own', w.price_manual);
      if (was !== w.price_manual) patchLaborOwn(w);
    } else return;
    afterChange(false);
  });
  function patchLaborOwn(w) {
    var row = $('exCostBody').querySelector('.gw-ex-lab[data-k="' + CSS.escape(w.key) + '"]');
    if (!row) return;
    var old = row.querySelector('small.own');
    if (old) old.remove();
    var base = laborBase(w);
    if (w.price_manual && base != null) {
      row.querySelector('.nm').insertAdjacentHTML('beforeend', '<small class="own">고침 · 기준 ' + won(base) +
        '원 <button type="button" class="gw-ex-link" data-act="base-price">되돌리기</button></small>');
    }
  }
  $('exCostBody').addEventListener('change', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'alt') return;
    var w = laborByKey(ev.target.closest('.gw-ex-lab').getAttribute('data-k'));
    var it = laborById[Number(ev.target.value)];
    if (!w || !it) return;
    var hadOwn = w.price_manual && w.unit_price != null ? w.unit_price : null;
    w.labor_item_id = Number(ev.target.value);
    w.name = it.name; w.spec = it.spec || ''; w.unit = it.unit || ''; w.labor_remark = it.remark || ''; w.unit_price = it.price;
    w.item_manual = true; w.price_manual = false;
    w.rule = w.rule === 'pipe' ? 'pipe' : (/15m/.test((it.remark || '').replace(/\s/g, '')) ? 'install15' : 'per_line');
    if (hadOwn != null) msg('항목을 바꿔 고친 단가 ' + won(hadOwn) + '원 대신 ' + (it.price == null ? '새 항목 단가' : '기준 ' + won(it.price) + '원') + '을 넣었어요.', 'ok');
    afterChange(true);
  });
  $('exCostBody').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var o = opt(), act = a.getAttribute('data-act');
    if (act === 'base-price') {
      var bw = laborByKey(a.closest('.gw-ex-lab').getAttribute('data-k')), bp = bw ? laborBase(bw) : null;
      if (bp == null) return;
      bw.unit_price = bp; bw.price_manual = false;
      afterChange(true);
      msg((bw.name || '도급') + ' 단가를 기준 ' + won(bp) + '원으로 되돌렸어요.', 'ok');
    } else if (act === 'del') {
      var k = a.closest('.gw-ex-lab').getAttribute('data-k');
      o.labor = o.labor.filter(function (w) { return w.key !== k; });
      afterChange(true);
    } else if (act === 'labor-open' || act === 'labor-close') {
      S.laborAddOpen = act === 'labor-open';
      renderCost();
      var f = S.laborAddOpen ? $('exLaborPick') : $('exCostBody').querySelector('[data-act="labor-open"]');
      if (f) f.focus();
    } else if (act === 'add-labor') {
      var id = Number(($('exLaborPick') || {}).value), it = laborById[id];
      if (!it) { msg('넣을 도급 항목을 골라 주세요.', 'err'); return; }
      o.labor.push({ id: null, key: key('w'), labor_item_id: id, name: it.name, spec: it.spec || '', unit: it.unit || '',
        labor_remark: it.remark || '', qty: 1, unit_price: it.price, amount: null, from_line_key: ($('exLaborLink') || {}).value || '',
        rule: '', qty_manual: true, alt_ids: [], note: '', price_manual: false, item_manual: true });
      S.laborAddOpen = false;
      afterChange(true);
    } else if (act === 'suggest') suggestLabor(a);
  });
  function suggestLabor(btn) {
    var o = opt(), idx = S.cur;
    var mine = function (w) { return w.rule && (w.price_manual || w.item_manual); };
    var slot = function (w) { return w.from_line_key + '|' + (w.rule === 'pipe' ? 'pipe' : 'inst'); };
    var auto = o.labor.filter(function (w) { return w.rule && !mine(w); });
    var kept = o.labor.filter(mine);
    if (auto.length && !window.confirm('견적서 줄을 따르는 도급 줄 ' + auto.length + '개를 새 제안으로 바꿀까요?' +
        (kept.length ? ' 고친 도급 줄 ' + kept.length + '개와' : '') + ' 직접 넣은 도급 줄은 그대로 둬요.')) return;
    btn.disabled = true;
    post(URL_BASE + '/suggest-labor', { option: payload(o) }).then(function (j) {
      if (S.opts[idx] !== o) return;
      kept = o.labor.filter(mine);
      var taken = {};
      kept.forEach(function (w) { taken[slot(w)] = 1; });
      o.labor = o.labor.filter(function (w) { return !w.rule || mine(w); })
        .concat((j.result || []).filter(function (w) { return !taken[slot(w)]; }));
      afterChange(true);
      msg('도급 줄을 다시 넣었어요' + (kept.length ? '(고친 ' + kept.length + '줄은 그대로)' : '') + '. 철거·도비·앵글·타공 같은 항목은 현장에 맞게 더해 주세요.', 'ok');
    }).catch(function (e) { btn.disabled = false; msg(e.message, 'err'); });
  }

  // ── 오른쪽: 확인할 것(원가를 접어도 보임) ─────────────────────
  function lineForText(o, text) {
    var best = null;
    o.lines.forEach(function (l) {
      var nm = l.name || '';
      if (nm && text.indexOf(nm) === 0 && (!best || nm.length > best.name.length)) best = l;
    });
    return best;
  }
  function renderCheck() {
    var o = opt(), t = o.totals || {}, box = $('exCheck');
    var inc = (t.incomplete || []).slice(), unk = (t.unknown || []).slice();
    // 맞는지만 보면 되는 줄('가까운 평형 값을 넣었어요' 등) — 비고(고객 견적서) 대신 여기. [맞아요]를 누르면 사라짐
    var chk = o.lines.filter(function (l) { return l.check_note; });
    var chkW = o.labor.filter(function (w) { return w.note && laborShown(w); });
    var src = o.multi_source || {};
    if (receivedLines(o).length && (!(src.vendor || '').trim() || !src.received_on)) inc.unshift('멀티: 거래처 견적 사진의 거래처·견적 날짜를 넣어 주세요(저장에 필요)');
    (S.formMissing || []).forEach(function (x) { if (!/: 덜 된 줄/.test(x)) inc.push('견적서 칸: ' + x); });
    function li(x) {
      var l = lineForText(o, x);
      var btn = l ? ' <button type="button" class="gw-ex-link" data-line="' + esc(l.key) + '">고치기</button>'
        : (/^도급 /.test(x) ? ' <button type="button" class="gw-ex-link" data-open-cost="1">원가에서 보기</button>'
          : (/^견적서 칸/.test(x) ? ' <button type="button" class="gw-ex-link" data-info="' + (/입금 계좌/.test(x) ? 'bank' : '1') + '">넣기</button>' : ''));
      return '<li>' + esc(x) + btn + '</li>';
    }
    function ck(l) {
      var label = [l.name, l.spec].filter(Boolean).join(' ') || '이름 없는 줄';
      return '<li>' + esc(label + ': ' + l.check_note) + ' <button type="button" class="gw-ex-link" data-line="' + esc(l.key) + '">고치기</button>' +
        ' <button type="button" class="gw-ex-link" data-ack="' + esc(l.key) + '" aria-label="' + esc(label + ' 맞아요(목록에서 빼기)') + '">맞아요</button></li>';
    }
    function ckW(w) {
      return '<li>' + esc('도급 ' + [w.name, w.spec].filter(Boolean).join(' ') + ': ' + w.note) +
        ' <button type="button" class="gw-ex-link" data-open-cost="1">원가에서 보기</button>' +
        ' <button type="button" class="gw-ex-link" data-ack-w="' + esc(w.key) + '" aria-label="' + esc('도급 ' + (w.name || '') + ' 맞아요(목록에서 빼기)') + '">맞아요</button></li>';
    }
    var hadFocus = box.contains(document.activeElement);     // [맞아요]를 누른 뒤 다시 그려도 포커스가 '확인할 것' 안에 남게
    if (!inc.length && !unk.length && !chk.length && !chkW.length) { box.hidden = true; box.innerHTML = ''; if (hadFocus) $('exSave').focus(); return; }
    box.hidden = false;
    var first = true;
    function h2(text) { var r = '<h2' + (first ? ' id="exCheckH" tabindex="-1"' : '') + '>' + text + '</h2>'; first = false; return r; }
    box.innerHTML = (inc.length ? h2('견적서를 내려면 ' + inc.length + '가지를 채워 주세요') + '<ol>' + inc.map(li).join('') + '</ol>' : '') +
      (unk.length ? h2('마진을 내려면 ' + unk.length + '가지를 채워 주세요') + '<ol>' + unk.map(li).join('') + '</ol>' : '') +
      (chk.length + chkW.length ? h2('맞는지 봐 주세요 ' + (chk.length + chkW.length) + '가지') + '<ol>' + chk.map(ck).join('') + chkW.map(ckW).join('') + '</ol>' : '');
    if (hadFocus) { var hf = $('exCheckH'); if (hf) hf.focus(); }
  }
  $('exCheck').addEventListener('click', function (ev) {
    var b = ev.target.closest('button');
    if (!b) return;
    if (b.getAttribute('data-line')) openLine(b.getAttribute('data-line'), b);
    else if (b.getAttribute('data-ack-w')) {
      var aw = opt().labor.filter(function (w) { return w.key === b.getAttribute('data-ack-w'); })[0];
      if (aw) { aw.note = ''; afterChange(false); renderCheck(); renderCost(); var hw = $('exCheckH'); if (hw) hw.focus(); }
    }
    else if (b.getAttribute('data-ack')) {
      var al = lineByKey(b.getAttribute('data-ack'));
      if (al) { al.check_note = ''; afterChange(false); renderCheck(); var h = $('exCheckH'); if (h) h.focus(); }
    }
    else if (b.getAttribute('data-open-cost')) { $('exCost').open = true; $('exCost').scrollIntoView({ block: 'nearest' }); var f = $('exCostBody').querySelector('input'); if (f) f.focus(); }
    else if (b.getAttribute('data-info')) {
      openInfo(b);
      if (b.getAttribute('data-info') === 'bank') { var bf = $('exDrawerBody').querySelector('[data-f="bank_override"]'); if (bf) bf.focus(); }
    }
  });

  // ── 오른쪽 창(줄 고치기·고객 정보·미리 보기) ──────────────────
  var drawer = $('exDrawer'), opener = null;
  function openDrawer(kind, title, html, wide, from) {
    opener = from || document.activeElement;
    drawer.querySelector('.gw-drawer-panel').classList.toggle('gw-vh-panel', !!wide);
    $('exDrawerH').textContent = title;
    $('exDrawerBody').innerHTML = html;
    drawer.hidden = false;
    document.body.classList.add('gw-drawer-open');
    S.drawer = kind;
    $('exDrawerH').focus();
  }
  function closeDrawer() {
    if (drawer.hidden) return;
    drawer.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    S.drawer = null;
    if (opener && document.contains(opener)) opener.focus();
  }
  drawer.addEventListener('click', function (ev) { if (ev.target.closest('[data-close]')) closeDrawer(); });
  document.addEventListener('keydown', function (ev) {
    if (drawer.hidden) return;
    if (ev.key === 'Escape') { ev.preventDefault(); closeDrawer(); return; }
    if (ev.key !== 'Tab') return;
    var panel = drawer.querySelector('.gw-drawer-panel');
    var items = Array.prototype.filter.call(
      panel.querySelectorAll('a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea, [tabindex]:not([tabindex="-1"])'),
      function (el) { return el.offsetParent !== null; });
    if (!items.length) return;
    var first = items[0], last = items[items.length - 1], c = document.activeElement;
    if (!panel.contains(c)) { ev.preventDefault(); first.focus(); return; }
    if (ev.shiftKey && (c === first || c === $('exDrawerH'))) { ev.preventDefault(); last.focus(); }
    else if (!ev.shiftKey && c === last) { ev.preventDefault(); first.focus(); }
  });
  function fld(label, f, val, attrs, wide) {
    return '<label' + (wide ? ' class="wide"' : '') + '>' + esc(label) + '<input class="form-control form-control-sm" data-f="' + f + '" value="' +
      esc(val == null ? '' : val) + '" autocomplete="off" ' + (attrs || '') + '></label>';
  }
  function ro(label, val, wide) { return '<label' + (wide ? ' class="wide"' : '') + '>' + esc(label) + '<span class="ro">' + val + '</span></label>'; }

  // 줄 고치기
  function lineForm(l) {
    var o = opt(), manual = l.source_type === 'manual';
    var single = isSingle(l), rec = isReceived(l), pk = l.product_key || {};
    var h = '<div class="gw-ex-form">';
    h += manual ? fld('품명', 'name', l.name, 'maxlength="200"', true) + fld('규격', 'spec', l.spec, 'maxlength="200"') + fld('단위', 'unit', l.unit, 'maxlength="20"')
      : ro('품명', esc(l.name), true) + ro('규격', esc(l.spec)) + ro('단위', esc(l.unit));
    if (single || rec) {
      h += ro('수량', esc(qtyText(l.qty)) + ' ' + esc(l.unit) + ' <span class="hint">' + (single ? '· 위 기기에서 바꿔요' : '· 위 사진 줄에서 바꿔요') + '</span>');
      h += ro('받은 단가', l.vendor_price == null ? '<span class="gw-ex-unk">없음</span>'
        : won(l.vendor_price) + '원 ' + (l.vendor_vat === 0 ? '(VAT 별도)' : l.vendor_vat == null ? '(VAT 모름)' : '(VAT 포함)') +
          (pk.vendor || pk.received_on ? ' <span class="hint">' + esc((pk.vendor || '') + ' ' + md(pk.received_on)) + '</span>' : ''));
    } else {
      var a = l.qty_rule ? autoQty(o, l) : null;
      h += fld('수량', 'qty', qtyText(l.qty), 'inputmode="decimal"') +
        (a != null ? '<p class="hint wide">' + (l.qty_manual ? '<span class="own">고친 수량 — 기준 ' + qtyText(a) + esc(l.unit || '') + '</span>'
          : '따라가는 수량이에요(' + (l.qty_rule === 'pipe15' ? '기기 대수 × 15m' : l.qty_rule === 'branch' ? '실내기 대수 − 1' : l.qty_rule === 'indoor' ? '실내기 대수' : '기기 대수') + '). 고치면 그 값으로 둬요.') + '</p>' : '');
    }
    h += fld('단가(원)', 'unit_price', l.unit_price == null ? '' : won(l.unit_price), 'inputmode="numeric"' + (l.needs_pick ? ' disabled' : '')) +
      '<label>금액<span class="ro" data-amt>' + won(l.amount) + '원</span></label>';
    if (l.price_overridden && l.base_price != null) h += '<p class="own wide">고친 단가 — 기준 ' + won(l.base_price) + '원 <button type="button" class="gw-ex-link" data-act="base">기준 단가로</button></p>';
    else if (rec) h += '<p class="hint wide">판매 단가는 받은 단가로 계산해요(가안 규칙). 바꾸면 이 줄에 고침 표시가 남아요.</p>';
    if (l.kind !== 'product') {
      h += '<label>원가 구분<select class="form-select form-select-sm" data-f="cost_kind">' +
        ['labor', 'material', 'other', 'none'].map(function (k) { return '<option value="' + k + '"' + (l.cost_kind === k ? ' selected' : '') + '>' + COSTK[k] + '</option>'; }).join('') +
        '</select></label>' +
        (l.cost_kind === 'material' || l.cost_kind === 'other' ? fld('원가 단가(원)', 'cost_unit', l.cost_unit == null ? '' : won(l.cost_unit), 'inputmode="numeric" placeholder="모르면 비워 두기"')
          : '<label>원가<span class="ro hint">' + (l.cost_kind === 'labor' ? '원가·마진의 도급 줄로 잡아요' : '원가 없음') + '</span></label>');
    } else {
      h += ro('원가(대당)', l.cost_unit == null ? '<span class="gw-ex-unk">모름</span>' : won(l.cost_unit) + '원');
    }
    h += fld('비고(고객에게 보임)', 'remark', l.remark, 'maxlength="200"', true) + '</div>';
    h += '<div class="gw-ex-dacts">' + (single ? '<span class="hint">기기를 빼려면 위 기기 줄의 ×를 눌러 주세요.</span>'
      : '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="del-line">이 줄 지우기</button>') +
      '<button type="button" class="btn btn-sm btn-primary r" data-close>닫기</button></div>';
    return h;
  }
  function openLine(k, from) {
    var l = lineByKey(k);
    if (!l) return;
    openDrawer({ type: 'line', key: k }, (l.name || '새 줄') + ' 고치기', lineForm(l), false, from);
    var f = $('exDrawerBody').querySelector('input[data-f="name"]');
    if (f && !l.name) f.focus();
  }
  function drawerLine() { return S.drawer && S.drawer.type === 'line' ? lineByKey(S.drawer.key) : null; }
  $('exDrawerBody').addEventListener('input', function (ev) {
    var l = drawerLine(), f = ev.target.getAttribute('data-f');
    if (S.drawer && S.drawer.type === 'info') return infoInput(ev);
    if (!l || !f) return;
    var t = ev.target;
    if (f === 'qty') { if (!setLineQty(opt(), l, t)) return; renderLinesKeepFocus(); return; }
    if (f === 'unit_price') {
      var p = num(t.value);
      if (p != null && isNaN(p)) { t.setAttribute('aria-invalid', 'true'); msg('단가를 숫자로 적어 주세요.', 'err'); return; }
      t.removeAttribute('aria-invalid');
      l.unit_price = p;
      l.price_overridden = l.source_type !== 'manual' && p !== l.base_price;
    } else if (f === 'cost_unit') {
      var cu = num(t.value);
      if (cu != null && (isNaN(cu) || cu < 0)) { t.setAttribute('aria-invalid', 'true'); msg('원가는 0 이상 숫자로 적어 주세요.', 'err'); return; }
      t.removeAttribute('aria-invalid');
      l.cost_unit = cu; l.cost_manual = true;
    } else if (f === 'name' || f === 'spec' || f === 'unit' || f === 'remark') {
      l[f] = t.value;
      if (f === 'name') $('exDrawerH').textContent = (l.name || '새 줄') + ' 고치기';
      setDirty(true);
      renderLinesKeepFocus();
      return;
    } else return;
    afterChange(false);
  });
  $('exDrawerBody').addEventListener('change', function (ev) {
    if (S.drawer && S.drawer.type === 'info') return infoChange(ev);
    var l = drawerLine();
    if (!l || ev.target.getAttribute('data-f') !== 'cost_kind') return;
    l.cost_kind = ev.target.value;
    if (l.cost_kind !== 'material' && l.cost_kind !== 'other') { l.cost_unit = null; l.cost_manual = false; }
    afterChange(true);
    refreshLineDrawer('cost_kind');
  });
  $('exDrawerBody').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var act = a.getAttribute('data-act');
    if (act === 'delete-est') { deleteEstimate(); return; }
    if (act === 'auto-title') { opt().title_manual = false; afterChange(true); openInfo(opener); return; }
    if (act === 'bank-auto') { S.est.bank_override = ''; setDirty(true); bankCheck(); openInfo(opener); var bf = $('exDrawerBody').querySelector('[data-f="bank_override"]'); if (bf) bf.focus(); return; }
    var l = drawerLine();
    if (!l) return;
    if (act === 'base') { l.unit_price = l.base_price; l.price_overridden = false; afterChange(true); refreshLineDrawer('unit_price'); }
    else if (act === 'del-line') {
      var k = l.key;
      closeDrawer();
      if (l.source_type === 'manual' || window.confirm('‘' + (l.name || '이 줄') + '’ 줄을 지울까요? 저장해야 지워져요.')) removeLine(k);
    }
  });
  function refreshLineDrawer(focusF) {
    var l = drawerLine();
    if (!l) return;
    $('exDrawerBody').innerHTML = lineForm(l);
    var n = $('exDrawerBody').querySelector('[data-f="' + focusF + '"]');
    if (n) n.focus();
  }
  function patchDrawer() {
    if (!S.drawer) return;
    if (S.drawer.type === 'preview') { $('exDrawerBody').innerHTML = previewHtml(); return; }
    var l = drawerLine();
    if (!l) { if (S.drawer.type === 'line') closeDrawer(); return; }
    var a = $('exDrawerBody').querySelector('[data-amt]');
    if (a) a.textContent = won(l.amount) + '원';
    var p = $('exDrawerBody').querySelector('[data-f="unit_price"]');
    if (p && document.activeElement !== p) p.value = l.unit_price == null ? '' : won(l.unit_price);
  }

  // 고객·견적 정보
  function staffSelect(e) {
    var list = (S.meta.staff || []).slice(), cur = (e.staff_name || '') + '|' + (e.staff_phone || '');
    if (e.staff_name && !list.some(function (s) { return s.name + '|' + s.phone === cur; })) list.unshift({ name: e.staff_name, phone: e.staff_phone });
    return '<label>견적서 담당자 연락처<select class="form-select form-select-sm" data-f="staff">' + (e.staff_name ? '' : '<option value="">고르기</option>') +
      list.map(function (s) {
        var v = s.name + '|' + s.phone;
        return '<option value="' + esc(v) + '"' + (v === cur ? ' selected' : '') + '>' + esc(s.name + ' · ' + s.phone) + '</option>';
      }).join('') + '</select></label>';
  }
  // 공급 법인(12-03 총괄): 견적서 머리(상호·대표·사업자번호·주소)와 입금 계좌가 함께 바뀐다. 비면 견적서 기본(G)
  function entOf(e) { return (e || S.est).supplier_entity || S.meta.form_entity || 'G'; }
  function supplierOf(e) { var all = (e || S.est).supplier_all || {}; return all[entOf(e)] || (e || S.est).supplier || null; }
  function entitySelect(e) {
    var ents = S.meta.entities || [];
    if (!ents.length) return '';
    var cur = entOf(e);
    return '<label>공급 법인(견적서 머리·입금 계좌)<select class="form-select form-select-sm" data-f="supplier_entity">' +
      ents.map(function (x) { return '<option value="' + esc(x[0]) + '"' + (x[0] === cur ? ' selected' : '') + '>' + esc(x[1]) + '</option>'; }).join('') +
      '</select></label>';
  }
  // 입금 계좌(12-03): 비우면 공급자 법인 계좌가 자동으로(서버 bank_info). 손으로 바꾸면 '고침 · 기준 …' 표시
  function bankState() {
    var b = S.est.bank || (S.est.bank = { auto: '', manual: '', problem: '', text: '' });
    b.manual = String(S.est.bank_override || '').trim();
    b.text = b.manual || b.auto || '';
    return b;
  }
  function bankFld() {
    var b = bankState();
    var mark = b.manual ? ' <span class="own">고침' + (b.auto ? ' · 기준 ' + esc(b.auto) : '') + '</span> <button type="button" class="gw-ex-link" data-act="bank-auto">되돌리기</button>'
      : (b.auto ? ' <span class="hint">(법인 계좌 자동)</span>' : '');
    return '<label class="wide">입금 계좌' + mark +
      '<input class="form-control form-control-sm" data-f="bank_override" value="' + esc(b.manual) + '" maxlength="80" autocomplete="off" spellcheck="false"' +
      ' placeholder="' + esc(b.auto || '법인 계좌를 읽지 못했어요 — 은행 계좌번호 예금주를 적어 주세요') + '">' +
      '<span class="hint">' + (b.auto ? '비워 두면 칸에 흐리게 보이는 법인 계좌가 들어가요. 관공서 건은 하도급지킴이 계좌를 적어 주세요.'
        : esc('자동으로 넣지 못했어요' + (b.problem ? '(' + b.problem + ')' : '') + '. 직접 적거나 관리자에게 알려 주세요.')) + '</span></label>';
  }
  function bankCheck() {
    var b = bankState();
    S.formMissing = (S.formMissing || []).filter(function (x) { return !/^입금 계좌/.test(x); });
    if (!b.text) S.formMissing.push('입금 계좌를 자동으로 넣지 못했어요' + (b.problem ? '(' + b.problem + ')' : '') + ' — 계좌를 적어 주세요');
    renderCheck();
  }
  var ACTION = { create: '만듦', save: '저장', delete: '지움' };
  function infoHtml() {
    var e = S.est, o = opt(), manual = (S.meta.manual_status || []).indexOf(e.status) !== -1;
    var st = manual ? '<label>상태<select class="form-select form-select-sm" data-f="status">' + S.meta.manual_status.map(function (k) {
      return '<option value="' + k + '"' + (k === e.status ? ' selected' : '') + '>' + esc(S.meta.status[k]) + '</option>';
    }).join('') + '</select></label>' : ro('상태', esc(e.status_label));
    var ev = S.events || [];
    return '<div class="gw-ex-form">' +
        fld('고객(수신 업체)', 'customer', e.customer, 'maxlength="200"', true) +
        fld('연락처', 'contact', e.contact, 'maxlength="40" inputmode="tel"') +
        fld('수신자(견적서에 ○○님)', 'attn', e.attn, 'maxlength="40" placeholder="예: 김과장"') +
        fld('현장 주소', 'site_address', e.site_address, 'maxlength="200"', true) +
        fld('리드 번호', 'lead_no', e.lead_no, 'maxlength="20" placeholder="L-04321" spellcheck="false"') +
        (ADMIN ? fld('담당', 'owner_initial', e.owner_initial, 'maxlength="8" spellcheck="false"') : ro('담당', esc(e.owner_initial || '-'))) +
        staffSelect(e) + st + entitySelect(e) + bankFld() +
        '<label class="wide">견적명 · ' + esc(o.label || '이 안') + (o.title_manual ? ' <span class="own">직접 적음</span> <button type="button" class="gw-ex-link" data-act="auto-title">자동으로</button>' : ' <span class="hint">(자동)</span>') +
          '<input class="form-control form-control-sm" data-f="title" value="' + esc(o.title) + '" maxlength="200"></label>' +
        '<label class="wide">메모(고객에게 안 보임)<input class="form-control form-control-sm" data-f="memo" value="' + esc(e.memo) + '" maxlength="1000" autocomplete="off"></label>' +
      '</div><p class="gw-ex-delwhy">고친 내용은 [저장]을 눌러야 남아요.</p>' +
      '<section class="gw-ex-dsec" id="exEvents"><h3>기록</h3>' + (ev.length ? '<ul class="gw-ex-ev">' + ev.slice(0, 12).map(function (x) {
        var d = x.detail || {}, extra = '';
        if (x.action === 'save' && d.options) extra = d.options.map(function (q) { return q.label + ' ' + won(q.total) + '원'; }).join(' · ');
        return '<li><time>' + esc((x.at || '').slice(5, 16)) + '</time>' + esc(x.actor) + ' · ' + esc(ACTION[x.action] || x.action) +
          (extra ? '<br><small class="muted">' + esc(extra) + '</small>' : '') + '</li>';
      }).join('') + '</ul>' : '<p class="muted">기록이 없어요.</p>') + '</section>' +
      '<section class="gw-ex-dsec"><h3>견적 지우기</h3>' + (S.deleteBlock ? '<p class="gw-ex-delwhy">' + esc(S.deleteBlock) + '</p>'
        : '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="delete-est" id="exDelete">견적 지우기</button>' +
          '<p class="gw-ex-delwhy">목록에서 사라지고, 지운 번호는 다시 쓰지 않아요.</p>') + '</section>';
  }
  function openInfo(from, toEvents) {
    openDrawer({ type: 'info' }, '고객·견적 정보', infoHtml(), false, from);
    if (toEvents) { var ev = $('exEvents'); if (ev) ev.scrollIntoView({ block: 'start' }); }
  }
  var INFO_F = { customer: 1, contact: 1, attn: 1, site_address: 1, lead_no: 1, owner_initial: 1, memo: 1 };
  function infoInput(ev) {
    var f = ev.target.getAttribute('data-f');
    if (INFO_F[f]) { S.est[f] = ev.target.value; setDirty(true); renderHead(); return; }
    if (f === 'bank_override') {
      var had = !!bankState().manual;
      S.est.bank_override = ev.target.value; setDirty(true); bankCheck();
      if (had !== !!bankState().manual) {           // 고침 표시가 생기거나 없어질 때만 칸 머리를 다시 그림(쓰는 중 칸은 그대로)
        var lab = ev.target.closest('label'), pos = ev.target.selectionStart;
        if (lab) { var tmp = document.createElement('div'); tmp.innerHTML = bankFld(); lab.replaceWith(tmp.firstChild);
          var nf = $('exDrawerBody').querySelector('[data-f="bank_override"]'); if (nf) { nf.focus(); try { nf.setSelectionRange(pos, pos); } catch (x) { /* 무시 */ } } }
      }
      return;
    }
    if (f === 'title') { var o = opt(); o.title = ev.target.value; o.title_manual = true; $('exTitle').textContent = o.title; setDirty(true); }
  }
  function infoChange(ev) {
    var f = ev.target.getAttribute('data-f');
    if (f === 'status') { S.est.status = ev.target.value; S.est.status_label = S.meta.status[ev.target.value] || ''; setDirty(true); renderHead(); }
    else if (f === 'supplier_entity') {
      S.est.supplier_entity = ev.target.value;
      var ba = (S.est.bank_all || {})[ev.target.value];
      if (ba) S.est.bank = { auto: ba.auto || '', problem: ba.problem || '', manual: '', text: '' };
      setDirty(true);
      var bi = $('exDrawerBody').querySelector('[data-f="bank_override"]'), bl = bi && bi.closest('label');
      if (bl) { var tmpb = document.createElement('div'); tmpb.innerHTML = bankFld(); bl.replaceWith(tmpb.firstChild); }
      bankCheck();
    }
    else if (f === 'staff') {
      var v = ev.target.value, i = v.indexOf('|');
      S.est.staff_name = i === -1 ? '' : v.slice(0, i);
      S.est.staff_phone = i === -1 ? '' : v.slice(i + 1);
      setDirty(true);
    }
  }

  // 견적서 미리 보기(고객에게 나가는 줄·금액 그대로)
  function previewHtml() {
    var o = opt(), e = S.est, t = o.totals || {}, rows = '';
    o.lines.forEach(function (l, i) {
      rows += '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(l.name) + '</td><td>' + esc(l.spec) + '</td><td class="c">' + esc(qtyText(l.qty)) +
        '</td><td class="c">' + esc(l.unit) + '</td><td class="num">' + won(l.unit_price) + '</td><td class="num">' + won(l.amount) + '</td><td>' + esc(l.remark) + '</td></tr>';
    });
    // 할인 줄은 0원이어도 둔다(부장님 양식 그대로). 0은 양식의 회계 서식처럼 '-'로 — '-0'이 찍히지 않게.
    var disc = Number(o.discount_amount) || 0, discTxt = disc ? won(-disc) : '-';
    rows += '<tr><td class="c">' + (o.lines.length + 1) + '</td><td>' + esc(o.discount_label || '할인') + '</td><td>NEGO</td><td class="c">1</td><td class="c">식</td>' +
      '<td class="num">' + discTxt + '</td><td class="num">' + discTxt + '</td><td>현장 확인 후 협의</td></tr>';
    var inc = t.incomplete || [];
    return '<div class="gw-ex-pv"><h3>견 적 서</h3><dl class="meta">' +
        '<dt>수신</dt><dd>' + esc(e.customer || '(고객 없음)') + (e.attn ? ' ' + esc(e.attn) + '님' : '') + '</dd>' +
        '<dt>현장</dt><dd>' + esc(e.site_address || '-') + '</dd><dt>견적명</dt><dd>' + esc(o.title) + '</dd>' +
        '<dt>합계 금액</dt><dd>' + (inc.length ? '<span class="gw-ex-unk">덜 된 줄이 있어요</span>' : esc(t.amount_text || '')) + '</dd>' +
        '<dt>담당자</dt><dd>' + esc((e.staff_name || '-') + (e.staff_phone ? ' / ' + e.staff_phone : '')) + '</dd>' +
        (supplierOf(e) ? '<dt>공급자</dt><dd>' + esc([supplierOf(e).name, supplierOf(e).biz_no ? '사업자번호 ' + supplierOf(e).biz_no : '',
          supplierOf(e).ceo ? '대표 ' + supplierOf(e).ceo : ''].filter(Boolean).join(' · ')) + '</dd>' : '') +
        '<dt>입금 계좌</dt><dd>' + (bankState().text ? esc(bankState().text) : '<span class="gw-ex-unk">확인할 것 — 입금 계좌</span>') + '</dd></dl>' +
      '<div class="gw-ex-tablewrap"><table><thead><tr><th scope="col">번호</th><th scope="col">품명</th><th scope="col">규격</th><th scope="col">수량</th><th scope="col">단위</th>' +
        '<th scope="col">단가</th><th scope="col">금액</th><th scope="col">비고</th></tr></thead><tbody>' + rows + '</tbody>' +
        '<tfoot><tr><td colspan="6">공급가</td><td class="num">' + won(t.supply) + '</td><td></td></tr>' +
        '<tr><td colspan="6">부가세</td><td class="num">' + won(t.vat) + '</td><td></td></tr>' +
        '<tr><td colspan="6">합계</td><td class="num">' + won(t.total) + '</td><td></td></tr></tfoot></table></div>' +
      (t.notes && t.notes.length ? '<ol class="notes">' + t.notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') + '</ol>' : '') +
      '<p class="gw-ex-delwhy">고객에게 나가는 줄과 금액 그대로예요. 회사 머리·도장은 내보낼 때 붙어요.' + (S.dirty ? ' 아직 저장하지 않은 값이에요.' : '') + '</p></div>';
  }
  $('exPreviewBtn').addEventListener('click', function (ev) {
    openDrawer({ type: 'preview' }, '견적서 미리 보기 · ' + (opt().label || ''), previewHtml(), true, ev.currentTarget);
  });

  // ── 견적 지우기 ────────────────────────────────────────────────
  function deleteEstimate() {
    if (S.saving) { msg('저장하는 중이에요. 끝난 뒤 다시 눌러 주세요.', 'info'); return; }
    if (S.deleting) return;
    if (S.deleteBlock) { msg(S.deleteBlock, 'err'); return; }
    if (S.dirty) { msg('고친 내용이 있어요. 먼저 저장한 뒤 지워 주세요(저장하지 않으려면 새로 고친 뒤 지워 주세요).', 'err'); return; }
    var e = S.est || {};
    if (!window.confirm(e.est_no + ' 견적을 지울까요?\n\n고객: ' + (e.customer || '(없음)') + '\n안 ' + S.opts.length + '개와 줄이 모두 목록에서 사라져요.' +
        '\n지운 견적은 되돌릴 수 없어요.')) return;
    S.deleting = true;
    var b = $('exDelete');
    if (b) { b.disabled = true; b.textContent = '지우는 중…'; }
    post(URL_BASE + '/delete', { version: S.version }).then(function () {
      S.dirty = false;
      window.location.href = '/estimates?deleted=' + encodeURIComponent(EST_NO);
    }).catch(function (err) {
      S.deleting = false;
      if (b && document.contains(b)) { b.disabled = false; b.textContent = '견적 지우기'; }
      if (err.stale) msg('', 'err', esc(err.message) + ' <button type="button" class="gw-ex-link" id="exReload">새로 고치기(지금 고친 내용은 사라져요)</button>');
      else msg(err.message, 'err');
    });
  }

  // ── 다시 계산(서버) ────────────────────────────────────────────
  var LOCAL = ['totals', '_sel', '_dev', '_mrows', '_multiOn', '_touchedOnly', 'reordered', 'laborRepicked'];
  function payload(o) {
    var p = {};
    Object.keys(o).forEach(function (k) { if (LOCAL.indexOf(k) === -1) p[k] = o[k]; });
    p = clone(p);
    p.lines.forEach(function (l) { delete l.compare; delete l.newer; });
    return p;
  }
  function afterChange(structural) {
    setDirty(true);
    if (structural) { renderDev(); renderMulti(); renderLinesKeepFocus(); renderCost(); renderTot(); renderTabs(); }
    scheduleCalc();
  }
  function scheduleCalc() {
    S.calcSeq++;                     // 이미 나간 계산 응답이 그 뒤에 고친 값을 옛 값으로 덮지 않게
    clearTimeout(S.calcTimer);
    S.calcTimer = setTimeout(runCalc, 250);
  }
  function runCalc() {
    var seq = S.calcSeq, idx = S.cur, o = S.opts[idx];
    $('exTot').classList.add('busy');
    return post(URL_BASE + '/calc', { option: payload(o) }).then(function (j) {
      if (seq !== S.calcSeq || S.opts[idx] !== o) return;
      merge(o, j.result);
      if (idx !== S.cur) return;
      delete o.reordered;
      renderLinesKeepFocus();
      patchTot(); patchCost(); renderCheck(); renderTabs(); patchDrawer();
      if (!$('exDev').contains(document.activeElement)) renderDev();
      var pc = $('exPhotoCheck');
      if (pc) pc.innerHTML = photoCheck(o);
      $('exTitle').textContent = o.title;
      var m = $('exMsg');
      if (m && m.classList.contains('err') && !document.querySelector('#exPage [aria-invalid="true"]')) msg('');
    }).catch(function (e) {
      if (seq !== S.calcSeq) return;
      $('exTot').classList.remove('busy');
      msg('다시 계산하지 못했어요: ' + e.message + ' 합계가 맞지 않을 수 있어요.', 'err');
    });
  }
  function merge(o, r) {
    var byL = {}, byW = {};
    (r.lines || []).forEach(function (l) { byL[l.key] = l; });
    (r.labor || []).forEach(function (w) { byW[w.key] = w; });
    o.lines.forEach(function (l) {
      var x = byL[l.key];
      if (!x) return;
      l.amount = x.amount; l.base_price = x.base_price; l.price_overridden = x.price_overridden;
      if (!x.price_overridden) l.unit_price = x.unit_price;
      if (l.kind === 'product' || !l.cost_manual) l.cost_unit = x.cost_unit;
      if (l.qty_rule && !l.qty_manual) l.qty = x.qty;
      if (l.item_code === 'pipe' && (!l.remark || /^\s*\d+(\.\d+)?\s*m 기준\s*$/.test(l.remark))) l.remark = x.remark;
      // 서버가 옛 비고의 내부 말을 '확인할 것'으로 옮겼거나(비고도 함께 바뀜), 단가를 직접 넣어 안내가 끝났을 때
      if ((x.check_note || '') !== (l.check_note || '')) {
        if (x.check_note && (x.remark || '') !== (l.remark || '')) l.remark = x.remark;
        l.check_note = x.check_note || '';
      }
      if (x.compare && !(l.compare && l.compare.kind === 'none')) l.compare = x.compare;
    });
    var order = (r.lines || []).map(function (x) { return x.key; });
    var same = order.length === o.lines.length && o.lines.every(function (l) { return byL[l.key]; });
    if (same && order.join('\u0001') !== o.lines.map(function (l) { return l.key; }).join('\u0001')) {
      var byKey = {};
      o.lines.forEach(function (l) { byKey[l.key] = l; });
      o.lines = order.map(function (k) { return byKey[k]; });
    }
    o.labor.forEach(function (w) {
      var x = byW[w.key];
      if (!x) return;
      w.amount = x.amount;
      if (!w.price_manual) w.unit_price = x.unit_price;
      else if (x.price_manual === false && x.unit_price === w.unit_price) w.price_manual = false;
      if (x.note === '' && w.note) w.note = '';            // 서버가 항목을 다시 골라 안내가 끝남(서버는 지우기만 함)
      if (!w.qty_manual) w.qty = x.qty;
      if (!w.item_manual && !w.price_manual && x.labor_item_id !== w.labor_item_id) {
        ['labor_item_id', 'name', 'spec', 'unit', 'labor_remark', 'alt_ids', 'rule'].forEach(function (k) { w[k] = x[k]; });
        w.unit_price = x.unit_price;
        o.laborRepicked = (o.laborRepicked ? o.laborRepicked + ', ' : '') + (w.name || '도급') + (w.spec ? ' ' + w.spec : '');
      }
    });
    o.totals = r.totals;
    o.discount_pct = r.discount_pct;
    if (!o.title_manual) o.title = r.title;
  }

  // ── 저장 ───────────────────────────────────────────────────────
  var LOCK_IDS = ['exOpts', 'exDev', 'exMulti', 'exLinesHead', 'exLines', 'exLinesFoot', 'exTot', 'exCostBody', 'exDrawerBody', 'exMenuBtn'];
  function lock(on) {
    LOCK_IDS.forEach(function (id) {
      var el = $(id);
      if (!el) return;
      if (on) el.setAttribute('inert', ''); else el.removeAttribute('inert');
    });
  }
  function save() {
    if (S.saving || !S.dirty) return;
    if (document.querySelector('#exPage [aria-invalid="true"]')) { msg('빨간 테두리 칸을 먼저 고쳐 주세요.', 'err'); return; }
    var pend = S.opts.filter(function (o) { return (o._mrows || []).some(function (r) { return (r.text || '').trim() || (r.price || '').trim(); }); });
    if (pend.length && !window.confirm('아직 넣지 않은 사진 줄이 있어요(' + pend.map(function (o) { return o.label; }).join('·') + '). 그 줄은 빼고 저장할까요?')) return;
    S.saving = true;
    clearTimeout(S.calcTimer);
    S.calcSeq++;
    lock(true);
    var b = $('exSave');
    b.disabled = true; b.textContent = '저장 중…';
    var e = S.est;
    post(URL_BASE + '/save', {
      version: S.version,
      estimate: { customer: e.customer, contact: e.contact, site_address: e.site_address, lead_no: e.lead_no, memo: e.memo,
        status: e.status, owner_initial: e.owner_initial, attn: e.attn, staff_name: e.staff_name, staff_phone: e.staff_phone,
        bank_override: String(e.bank_override || '').trim(), supplier_entity: e.supplier_entity || '' },
      options: S.opts.map(payload)
    }).then(function (j) {
      S.saving = false;
      lock(false);
      b.textContent = '저장';
      var keepOpen = S.drawer && S.drawer.type === 'info';
      apply(j);
      var now = new Date();
      S.savedAt = ('0' + now.getHours()).slice(-2) + ':' + ('0' + now.getMinutes()).slice(-2);
      setDirty(false);
      renderAll();
      if (S.drawer && !keepOpen) closeDrawer();
      else if (keepOpen) $('exDrawerBody').innerHTML = infoHtml();
      msg('저장했어요.', 'ok');
    }).catch(function (err) {
      S.saving = false;
      lock(false);
      b.textContent = '저장';
      setDirty(true);
      scheduleCalc();                   // 저장 시작 때 멈춘 계산을 다시 — 합계가 화면 줄과 어긋난 채 남지 않게
      if (err.stale) msg('', 'err', esc(err.message) + ' <button type="button" class="gw-ex-link" id="exReload">새로 고치기(지금 고친 내용은 사라져요)</button>');
      else if (err.gone) msg('', 'err', esc(err.message) + ' 저장하지 못했어요. <a href="/estimates">목록으로 가기</a>');
      else msg(err.message + ' 고친 내용은 화면에 그대로 있어요.', 'err');
    });
  }
  $('exSave').addEventListener('click', save);
  document.addEventListener('keydown', function (ev) {
    if ((ev.ctrlKey || ev.metaKey) && (ev.key === 's' || ev.key === 'S')) { ev.preventDefault(); save(); }
  });
  $('exMsg').addEventListener('click', function (ev) {
    if (ev.target.id === 'exReload') { S.dirty = false; window.location.reload(); }
  });

  function apply(j) {
    S.est = j.estimate;
    S.version = j.estimate._version;
    S.opts = j.options;
    S.events = j.events || [];
    S.deleteBlock = j.delete_block || '';
    S.formMissing = j.form_missing || [];
    if (S.cur >= S.opts.length) S.cur = 0;
  }
  function renderAll() {
    renderHead(); renderTabs(); renderDev(); renderMulti(); renderLines(); renderTot(); renderCost(); renderCheck();
    ensureCats();
  }

  Promise.all([api(URL_BASE), api('/api/estimates/meta')]).then(function (rs) {
    S.meta = rs[1];
    (S.meta.labor || []).forEach(function (it) {
      laborById[it.id] = it;
      (it.also || []).forEach(function (id) { laborById[id] = it; });
    });
    apply(rs[0]);
    S.savedAt = savedLabel(S.est.updated_at || '');
    renderAll();
    setDirty(false);
    $('exPreviewBtn').disabled = false;
  }).catch(function (e) {
    $('exTitle').textContent = '견적을 열 수 없어요';
    msg(e.message, 'err');
    $('exLines').innerHTML = '<tr><td colspan="7" class="gw-empty">' + esc(e.message) + '</td></tr>';
  });
})();
