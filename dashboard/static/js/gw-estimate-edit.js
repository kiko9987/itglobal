/* 그룹웨어 견적 입력 (견적서 1단계, 2026-12-03, 설계 4-2) — 제품 고르기 → 기본 줄 묶음 → 수량만 고침 → 할인 → 원가·마진.
   계산은 서버(services/est_quotes.py calc_option)가 한다. 이 화면은 고친 값을 /calc 로 보내 받은 금액만 칸에 넣는다(돈 계산을
   두 곳에서 하지 않음). 저장은 견적 한 건 전부를 [저장]으로 한 번에(_version 이 다르면 409 → 새로 고치라고 알림).
   서버에서 온 글자는 모두 esc() 로만 넣는다. */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  var page = $('eqPage');
  if (!page || !$('eqLines')) return;
  var EST_NO = page.getAttribute('data-est-no');
  var ADMIN = page.getAttribute('data-admin') === '1';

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
          e.gone = r.status === 404;               // 없는 견적·다른 사람이 지운 견적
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
    var el = $('eqMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text || html ? ' ' + (kind || 'info') : '');
    if (html) el.innerHTML = html; else el.textContent = text || '';
  }
  function won(n) { return n == null || n === '' ? '' : Number(n).toLocaleString('ko-KR'); }
  function num(v) {            // 화면 칸 → 숫자(빈 칸은 null). 쉼표·'원' 허용
    var s = String(v == null ? '' : v).replace(/[,원\s]/g, '');
    if (s === '' || s === '-') return null;
    var n = Number(s);
    return isFinite(n) ? n : NaN;
  }
  function key(p) { return (p || 'n') + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
  function clone(x) { return JSON.parse(JSON.stringify(x)); }

  var KIND = { product: '제품', install: '시공', material: '자재', other: '기타' };
  var COSTK = { product: '제품대', labor: '도급비', material: '자재비', other: '기타비', none: '원가 없음' };
  var CODE_ORDER = ['install', 'drain', 'pipe', 'base', 'electric', 'air_guide'];   // B 양식 순서(서버 order_lines 가 최종)
  var MATERIAL_CODES = ['base', 'multi_material', 'branch', 'remote'];
  var S = { est: null, opts: [], cur: 0, version: null, meta: null, cat: {}, dirty: false, saving: false,
    calcSeq: 0, calcTimer: null, events: [],
    pick: { brand: '', group: '', line: '', py: '', item: '', qty: '1', replaceKey: null } };
  var laborById = {};

  function opt() { return S.opts[S.cur]; }
  function lineByKey(k) { return (opt().lines || []).filter(function (l) { return l.key === k; })[0]; }
  function laborByKey(k) { return (opt().labor || []).filter(function (w) { return w.key === k; })[0]; }

  function setDirty(on) {
    S.dirty = on;
    var d = $('eqDirty');
    if (d) d.textContent = on ? '저장하지 않은 내용이 있어요' : '';
    var b = $('eqSave');
    if (b) b.disabled = !on || S.saving;
  }
  window.addEventListener('beforeunload', function (e) {
    if (S.dirty) { e.preventDefault(); e.returnValue = ''; }
  });

  // ── 머리: 견적명·단가표 기준·고객 칸 ──
  function renderTitle() {
    var o = opt();
    $('eqTitle').textContent = o ? (o.title || '냉난방기 설치 공사의 건') : '견적';
    document.title = EST_NO + ' ' + (S.est.customer || '') + ' - 견적서';
    $('eqBasis').innerHTML = '단가표 기준: ' + (S.meta.basis || []).map(function (b) {
      return esc(b.brand + ' ' + b.month) + (b.draft ? ' <span class="gw-badge gw-badge-wait">초안 단가표</span>' : '');
    }).join(' · ');
  }
  function field(id, label, val, attrs) {
    return '<label class="gw-eq-f"><span>' + esc(label) + '</span><input class="form-control form-control-sm" id="' + id + '" value="' +
      esc(val) + '" autocomplete="off" ' + (attrs || '') + '></label>';
  }
  function renderHead() {
    var e = S.est, manual = (S.meta.manual_status || []).indexOf(e.status) !== -1;
    var st = manual
      ? '<label class="gw-eq-f gw-eq-f-s"><span>상태</span><select class="form-select form-select-sm" id="eqStatus">' +
          S.meta.manual_status.map(function (k) {
            return '<option value="' + k + '"' + (k === e.status ? ' selected' : '') + '>' + esc(S.meta.status[k]) + '</option>';
          }).join('') + '</select></label>'
      : '<div class="gw-eq-f gw-eq-f-s"><span>상태</span><b>' + esc(e.status_label) + '</b></div>';
    $('eqHeadForm').innerHTML =
      field('eqCust', '고객', e.customer, 'maxlength="200"') + field('eqContact', '연락처', e.contact, 'maxlength="40" inputmode="tel"') +
      field('eqAddr', '현장 주소', e.site_address, 'maxlength="200"') +
      field('eqAttn', '수신자(견적서에 ○○님)', e.attn, 'maxlength="40" placeholder="예: 김과장"') +
      staffField(e) +
      field('eqLead', '리드 번호', e.lead_no, 'maxlength="20" placeholder="L-04321" spellcheck="false"') +
      (ADMIN ? field('eqOwner', '담당', e.owner_initial, 'maxlength="8" spellcheck="false"')
        : '<div class="gw-eq-f gw-eq-f-s"><span>담당</span><b>' + esc(e.owner_initial || '-') + '</b></div>') + st +
      '<label class="gw-eq-f gw-eq-f-memo"><span>메모(고객에게 안 보임)</span><input class="form-control form-control-sm" id="eqMemo" value="' +
        esc(e.memo) + '" maxlength="1000" autocomplete="off"></label>';
  }
  // 견적서 꼬리 '담 당 자 : 이름 / 전화'(B 양식) — 인사카드 재직자 + 대표번호에서 고른다. 목록에 없는 옛 값은 그대로 보여 준다.
  function staffField(e) {
    var list = (S.meta.staff || []).slice(), cur = (e.staff_name || '') + '|' + (e.staff_phone || '');
    if (e.staff_name && !list.some(function (s) { return s.name + '|' + s.phone === cur; })) list.unshift({ name: e.staff_name, phone: e.staff_phone });
    return '<label class="gw-eq-f"><span>견적서 담당자 연락처</span><select class="form-select form-select-sm" id="eqStaff">' +
      (e.staff_name ? '' : '<option value="">고르기</option>') +
      list.map(function (s) {
        var v = s.name + '|' + s.phone;
        return '<option value="' + esc(v) + '"' + (v === cur ? ' selected' : '') + '>' + esc(s.name + ' · ' + s.phone) + '</option>';
      }).join('') + '</select></label>';
  }
  var HEAD_FIELDS = { eqCust: 'customer', eqContact: 'contact', eqAddr: 'site_address', eqLead: 'lead_no', eqOwner: 'owner_initial',
    eqMemo: 'memo', eqStatus: 'status', eqAttn: 'attn' };
  $('eqHeadForm').addEventListener('input', function (ev) {
    var f = HEAD_FIELDS[ev.target.id];
    if (!f) return;
    S.est[f] = ev.target.value;
    setDirty(true);
  });
  $('eqHeadForm').addEventListener('change', function (ev) {
    if (ev.target.id === 'eqStatus') { S.est.status = ev.target.value; setDirty(true); }
    if (ev.target.id === 'eqStaff') {
      var v = ev.target.value, i = v.indexOf('|');
      S.est.staff_name = i === -1 ? '' : v.slice(0, i);
      S.est.staff_phone = i === -1 ? '' : v.slice(i + 1);
      setDirty(true);
    }
  });

  // ── 안 탭 ──
  function renderTabs() {
    var tabs = S.opts.map(function (o, i) {
      var on = i === S.cur;
      return '<button type="button" class="gw-eq-tab' + (on ? ' on' : '') + '" data-opt="' + i + '" aria-pressed="' + on + '">' +
        '<b>' + esc(o.label || (i + 1) + '안') + '</b><span>' + esc(o.brand || '') + ' · ' +
        (o.totals ? won(o.totals.total) + '원' : '') + '</span></button>';
    }).join('');
    var brands = (S.meta.brands || []).filter(function (b) { return b !== opt().brand; });
    $('eqOptTabs').innerHTML = '<div class="gw-eq-tabs" role="group" aria-label="안 고르기">' + tabs + '</div>' +
      '<div class="gw-eq-tabacts">' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="copy"' + (S.opts.length >= 10 ? ' disabled' : '') + '>이 안 복사</button>' +
        (brands.length ? '<label class="gw-eq-switch">브랜드 바꿔 다시 계산 <select class="gw-chip-select" id="eqSwitch" aria-label="이 안의 브랜드 바꾸기">' +
          '<option value="">브랜드 고르기</option>' + brands.map(function (b) { return '<option>' + esc(b) + '</option>'; }).join('') + '</select></label>' : '') +
        (S.opts.length > 1 ? '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="delopt">이 안 지우기</button>' : '') +
      '</div>';
  }
  $('eqOptTabs').addEventListener('click', function (ev) {
    var t = ev.target.closest('[data-opt]');
    if (t) { S.cur = Number(t.getAttribute('data-opt')); S.pick.replaceKey = null; renderAll(); return; }
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var act = a.getAttribute('data-act');
    if (act === 'copy') {
      var c = clone(opt());
      c.id = null;
      c.label = (S.opts.length + 1) + '안';
      c.lines.forEach(function (l) { l.id = null; });
      c.labor.forEach(function (w) { w.id = null; });
      S.opts.push(c);
      S.cur = S.opts.length - 1;
      setDirty(true);
      renderAll();
      msg(c.label + '을 만들었어요. 브랜드를 바꾸려면 [브랜드 바꿔 다시 계산]에서 골라 주세요.', 'ok');
    } else if (act === 'delopt') {
      if (!window.confirm((opt().label || '이 안') + '을 지울까요? 저장해야 지워져요.')) return;
      S.opts.splice(S.cur, 1);
      S.opts.forEach(function (o, i) { if (/^\d+안$/.test(o.label || '')) o.label = (i + 1) + '안'; });
      S.cur = Math.max(0, S.cur - 1);
      setDirty(true);
      renderAll();
    }
  });
  $('eqOptTabs').addEventListener('change', function (ev) {
    if (ev.target.id !== 'eqSwitch' || !ev.target.value) return;
    var brand = ev.target.value;
    if (!window.confirm((opt().label || '이 안') + '의 제품을 ' + brand + ' 같은 종류·평형 모델로 바꿀까요?')) { ev.target.value = ''; return; }
    ev.target.disabled = true;
    var idx = S.cur, keep = opt();               // 응답을 기다리는 동안 다른 안을 눌러도 보낸 그 안에만 넣는다
    post('/api/estimates/' + encodeURIComponent(EST_NO) + '/switch-brand', { option: payload(keep), brand: brand }).then(function (j) {
      if (S.opts[idx] !== keep) { msg('그사이 안이 바뀌어 브랜드 바꾸기를 넣지 않았어요. 다시 해 주세요.', 'warn'); renderTabs(); return; }
      var o = j.result;
      o.id = keep.id; o.label = keep.label;
      S.opts[idx] = o;
      S.cur = idx;
      S.calcSeq++;
      setDirty(true);
      renderAll();
      var miss = o.lines.filter(function (l) { return l.needs_pick; }).length;
      msg(brand + ' 모델로 바꿨어요. 비고에 \'모델 확인\'이 붙은 줄을 봐 주세요.' + (miss ? ' 맞는 모델이 없는 줄이 ' + miss + '개 있어요.' : ''), miss ? 'warn' : 'ok');
    }).catch(function (e) { msg(e.message, 'err'); ev.target.disabled = false; ev.target.value = ''; });
  });

  // ── 제품 고르기: 브랜드 → 종류 → 제품군 → 평형 → (모델) → 대수 ──
  function loadCat(brand) {
    if (S.cat[brand]) return Promise.resolve(S.cat[brand]);
    return api('/api/estimates/catalog?brand=' + encodeURIComponent(brand)).then(function (j) { S.cat[brand] = j; return j; });
  }
  function uniq(arr) {
    var seen = {}, out = [];
    arr.forEach(function (x) { if (x !== '' && x != null && !seen[x]) { seen[x] = 1; out.push(x); } });
    return out;
  }
  function selBox(id, label, ph, opts, cur, dis) {
    return '<label class="gw-eq-pf"><span>' + esc(label) + '</span><select class="form-select form-select-sm" id="' + id + '"' + (dis ? ' disabled' : '') + '>' +
      '<option value="">' + esc(ph) + '</option>' + opts.map(function (o) {
        var v = Array.isArray(o) ? o[0] : o, t = Array.isArray(o) ? o[1] : o;
        return '<option value="' + esc(v) + '"' + (String(v) === String(cur) ? ' selected' : '') + '>' + esc(t) + '</option>';
      }).join('') + '</select></label>';
  }
  function pyText(p) { return (Number(p) === Math.floor(p) ? Math.floor(p) : p) + '평'; }
  function candidates() {
    var P = S.pick, c = S.cat[P.brand];
    if (!c) return [];
    return c.items.filter(function (i) {
      return (!P.group || i.group === P.group) && (!P.line || i.line === P.line) && (P.py === '' || String(i.pyeong) === String(P.py));
    });
  }
  function renderPick() {
    var P = S.pick, box = $('eqPick');
    var brands = (S.meta.basis || []).map(function (b) {
      var on = b.brand === P.brand;
      return '<button type="button" class="gw-eq-brand' + (on ? ' on' : '') + '" data-brand="' + esc(b.brand) + '" aria-pressed="' + on + '">' +
        esc(b.brand) + ' <small>' + esc(b.month) + (b.draft ? ' 초안' : '') + '</small></button>';
    }).join('');
    var c = S.cat[P.brand];
    var html = '';
    if (P.replaceKey) {
      var rl = lineByKey(P.replaceKey);
      html += '<p class="gw-eq-replace">\'' + esc(rl ? rl.name : '') + '\' 줄의 모델을 고르는 중이에요. ' +
        '<button type="button" class="btn btn-link btn-sm p-0" data-act="pick-cancel">그만 고르기</button></p>';
    }
    html += '<div class="gw-eq-pickrow"><div class="gw-eq-brands" role="group" aria-label="브랜드">' + brands + '</div>';
    if (!c) {
      html += '<span class="text-muted">' + (P.brand ? '불러오는 중…' : '브랜드를 골라 주세요.') + '</span></div>';
      box.innerHTML = html;
      return;
    }
    if (!c.book) { box.innerHTML = html + '<span class="text-muted">' + esc(P.brand) + ' 단가표가 없어요.</span></div>'; return; }
    var all = c.items;
    var groups = uniq(all.map(function (i) { return i.group; }));
    var lines = uniq(all.filter(function (i) { return !P.group || i.group === P.group; }).map(function (i) { return i.line; }));
    var pys = uniq(all.filter(function (i) { return (!P.group || i.group === P.group) && (!P.line || i.line === P.line); })
      .map(function (i) { return i.pyeong; })).sort(function (a, b) { return a - b; });
    var cands = P.group && P.line && P.py !== '' ? candidates() : [];
    var models = cands.map(function (i) {
      return [i.id, i.model + (i.phase ? ' · ' + i.phase : '') + ' · ' + won(i.vendor_price) + '원' + (i.vat_known ? '' : ' (VAT 모름)')];
    });
    if (cands.length === 1) P.item = String(cands[0].id);
    else if (!cands.some(function (i) { return String(i.id) === String(P.item); })) P.item = '';
    html += selBox('eqPGroup', '종류', '종류 고르기', groups, P.group) +
      selBox('eqPLine', '제품군', '제품군 고르기', lines, P.line, !P.group) +
      selBox('eqPPy', '평형', '평형', pys.map(function (p) { return [p, pyText(p)]; }), P.py, !P.line) +
      (cands.length > 1 ? selBox('eqPItem', '모델', '모델 고르기(' + cands.length + '개)', models, P.item) :
        '<div class="gw-eq-pf"><span>모델</span><b class="gw-eq-model">' + (cands.length === 1 ? esc(models[0][1]) : '-') + '</b></div>') +
      (P.replaceKey ? '' : '<label class="gw-eq-pf gw-eq-pf-qty"><span>대수</span><input class="form-control form-control-sm" id="eqPQty" inputmode="numeric" value="' + esc(P.qty) + '"></label>') +
      '<button type="button" class="btn btn-sm btn-primary gw-eq-addbtn" data-act="add-product"' + (P.item ? '' : ' disabled') + '>' +
        (P.replaceKey ? '이 모델로' : '넣기') + '</button></div>' +
      '<p class="gw-eq-pickhelp">' + esc(c.book.title) + (c.book.draft ? ' · 초안 단가표' : '') + ' · 제품을 넣으면 설치·드레인·받침대·배관·전기·에어가이드·장비사용료 줄이 함께 들어가요.</p>';
    box.innerHTML = html;
  }
  $('eqPick').addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-brand]');
    if (b) {
      var P = S.pick;
      P.brand = b.getAttribute('data-brand'); P.group = P.line = P.py = P.item = '';
      renderPick();
      loadCat(P.brand).then(renderPick).catch(function (e) { msg(e.message, 'err'); });
      return;
    }
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    if (a.getAttribute('data-act') === 'pick-cancel') { S.pick.replaceKey = null; renderPick(); return; }
    if (a.getAttribute('data-act') === 'add-product') addProduct(a);
  });
  $('eqPick').addEventListener('change', function (ev) {
    var P = S.pick, id = ev.target.id, v = ev.target.value;
    if (id === 'eqPGroup') { P.group = v; P.line = P.py = P.item = ''; }
    else if (id === 'eqPLine') { P.line = v; P.py = P.item = ''; }
    else if (id === 'eqPPy') { P.py = v; P.item = ''; }
    else if (id === 'eqPItem') { P.item = v; }
    else return;
    renderPick();
    var nx = { eqPGroup: 'eqPLine', eqPLine: 'eqPPy', eqPPy: 'eqPItem' }[id];
    if (nx && $(nx) && !$(nx).disabled) $(nx).focus();
  });
  $('eqPick').addEventListener('input', function (ev) { if (ev.target.id === 'eqPQty') S.pick.qty = ev.target.value; });

  function sortLines(lines) {
    function rank(l) {
      if (l.kind === 'product') return 0;
      var i = CODE_ORDER.indexOf(l.item_code);
      if (i !== -1) return 1 + i;
      if (l.item_code === 'equip') return 50;
      return l.source_type === 'manual' ? 60 : 40;
    }
    return lines.map(function (l, i) { return [rank(l), i, l]; })
      .sort(function (a, b) { return a[0] - b[0] || a[1] - b[1]; }).map(function (x) { return x[2]; });
  }
  function addProduct(btn) {
    var P = S.pick, o = opt();
    var qty = num(P.qty);
    if (!P.replaceKey && (qty == null || isNaN(qty) || qty <= 0)) { msg('대수를 1 이상 숫자로 적어 주세요.', 'err'); return; }
    btn.disabled = true;
    if (P.replaceKey) {
      var old = lineByKey(P.replaceKey);
      post('/api/estimates/' + encodeURIComponent(EST_NO) + '/pick-model',
        { item_id: Number(P.item), qty: old ? old.qty : 1, discount_pct: o.discount_pct }).then(function (j) {
        var nl = j.result;
        nl.key = P.replaceKey;
        o.lines = o.lines.map(function (l) { return l.key === P.replaceKey ? nl : l; });
        P.replaceKey = null;
        afterChange(true);
        msg('모델을 넣었어요.', 'ok');
      }).catch(function (e) { msg(e.message, 'err'); btn.disabled = false; });
      return;
    }
    var codes = o.lines.map(function (l) { return l.item_code; }).filter(Boolean);
    post('/api/estimates/' + encodeURIComponent(EST_NO) + '/add-product',
      { item_id: Number(P.item), qty: qty, discount_pct: o.discount_pct, existing: codes }).then(function (j) {
      if (!o.lines.some(function (l) { return l.kind === 'product'; })) o.brand = P.brand;
      o.lines = sortLines(o.lines.concat(j.result.lines));
      o.labor = o.labor.concat(j.result.labor);
      P.qty = '1';
      afterChange(true);
      msg('제품과 기본 줄을 넣었어요. 배관(대당 15m)·전기·에어가이드는 현장과 다르면 고쳐 주세요.', 'ok');
    }).catch(function (e) { msg(e.message, 'err'); btn.disabled = false; });
  }

  // ── 품목 줄 ──
  function costCell(l) {
    var selc = '<select class="gw-eq-ck" data-f="cost_kind" aria-label="원가 구분">' +
      ['labor', 'material', 'other', 'none'].map(function (k) {
        return '<option value="' + k + '"' + (l.cost_kind === k ? ' selected' : '') + '>' + COSTK[k] + '</option>';
      }).join('') + '</select>';
    if (l.kind === 'product' && (l.source_type === 'price_item' || l.source_type === 'product')) {
      return '<td class="num gw-eq-costc">' + (l.cost_unit == null ? '<span class="gw-eq-unknown">모름</span>' : won(l.cost_unit)) + '</td>';
    }
    if (l.kind === 'product') return '<td class="num gw-eq-costc"><span class="text-muted">-</span></td>';
    var inp = (l.cost_kind === 'material' || l.cost_kind === 'other')
      ? '<input class="gw-eq-in num" data-f="cost_unit" inputmode="numeric" value="' + esc(l.cost_unit == null ? '' : won(l.cost_unit)) +
        '" placeholder="원가" aria-label="' + esc((l.name || '줄') + ' 원가 단가') + '">' : '';
    return '<td class="gw-eq-costc">' + selc + inp + '</td>';
  }
  function priceMarks(l) {
    var m = '';
    if (l.rate_candidate) m += '<span class="gw-eq-mark gw-eq-mark-cand" title="판매 기준가가 아직 후보예요(확정 전)">후보</span>';
    if (l.price_overridden) m += '<span class="gw-eq-mark gw-eq-mark-own" title="기준 ' + esc(won(l.base_price)) + '원">직접 고침</span>';
    return m;
  }
  // 세트 색 — 기존 엑셀 싱글 양식처럼 제품 묶음(제품·설치·드레인·배관·받침대)마다 다른 연한 색, 안에 한 번만 넣는 줄
  // (전기공사·에어가이드·장비사용료)은 회색 묶음(12-03 부장님 "여기서도 구분이 필요"). 직접 넣은 줄은 색 없음.
  var setOf = {};
  function lineSets(o) {
    setOf = {};
    var n = 0, prodSet = {};
    o.lines.forEach(function (l) {
      if (l.kind === 'product') { prodSet[l.key] = 'gw-eq-set' + (n % 4); n++; }
    });
    o.lines.forEach(function (l, i) {
      var own = prodSet[l.key] || prodSet[l.follow_key];
      var cls = own || (!l.follow_key && ['electric', 'air_guide', 'equip'].indexOf(l.item_code) !== -1 ? 'gw-eq-setc' : '');
      if (!cls) return;
      var prev = i > 0 ? o.lines[i - 1] : null;
      var prevCls = prev ? (prodSet[prev.key] || prodSet[prev.follow_key] ||
        (!prev.follow_key && ['electric', 'air_guide', 'equip'].indexOf(prev.item_code) !== -1 ? 'gw-eq-setc' : '')) : '';
      setOf[l.key] = cls + (prevCls !== cls ? ' gw-eq-sethead' : '');
    });
  }
  function lineRow(l) {
    var manual = l.source_type === 'manual' && !l.needs_pick;
    var nm = manual
      ? '<input class="gw-eq-in" data-f="name" value="' + esc(l.name) + '" maxlength="200" aria-label="품명" placeholder="품명">'
      : esc(l.name);
    var sp = manual
      ? '<input class="gw-eq-in" data-f="spec" value="' + esc(l.spec) + '" maxlength="200" aria-label="규격" placeholder="규격">'
      : (l.needs_pick ? '<button type="button" class="btn btn-sm btn-outline-secondary gw-eq-needpick" data-act="pick">모델 고르기 필요</button>' : esc(l.spec));
    var un = manual ? '<input class="gw-eq-in c" data-f="unit" value="' + esc(l.unit) + '" maxlength="20" aria-label="단위">' : esc(l.unit);
    var hint = l.item_code === 'pipe' && !(l.qty > 0) ? ' gw-eq-need' : '';
    var follows = !!(l.follow_key && l.qty_rule);
    var qtip = follows ? (l.qty_manual ? '손으로 고친 수량이에요 — 제품 대수를 따라가지 않아요'
      : (l.qty_rule === 'pipe15' ? '제품 대수 × 15m 로 따라가요. 고치면 그 값으로 둬요' : '제품 대수를 따라가요. 고치면 그 값으로 둬요')) : '';
    var rc = ((setOf[l.key] || '') + (l.needs_pick ? ' gw-eq-rowpick' : '')).trim();
    return '<tr data-k="' + esc(l.key) + '"' + (rc ? ' class="' + rc + '"' : '') + '>' +
      '<td class="c"><span class="gw-eq-kind gw-eq-kind-' + esc(l.kind) + '">' + esc(KIND[l.kind] || l.kind) + '</span></td>' +
      '<td>' + nm + '</td><td>' + sp + '</td>' +
      '<td class="num"><input class="gw-eq-in num' + hint + (follows && l.qty_manual ? ' gw-eq-own' : '') + '" data-f="qty" inputmode="decimal" value="' +
        esc(l.qty) + '" aria-label="' + esc((l.name || '줄') + ' 수량') + '"' + (qtip ? ' title="' + esc(qtip) + '"' : '') + '></td>' +
      '<td class="c">' + un + '</td>' +
      '<td class="num gw-eq-pricec"><input class="gw-eq-in num' + (l.price_overridden ? ' gw-eq-own' : '') + '" data-f="unit_price" inputmode="numeric" value="' +
        esc(l.unit_price == null ? '' : won(l.unit_price)) + '" placeholder="단가" aria-label="' + esc((l.name || '줄') + ' 단가') + '"' +
        (l.needs_pick ? ' disabled' : '') + '>' + priceMarks(l) + '</td>' +
      '<td class="num gw-eq-amt" data-amt>' + won(l.amount) + '</td>' +
      costCell(l) +
      '<td><input class="gw-eq-in" data-f="remark" value="' + esc(l.remark) + '" title="' + esc(l.remark) + '" maxlength="200" aria-label="비고"></td>' +
      '<td class="c"><button type="button" class="gw-eq-del" data-act="del" aria-label="' +
        esc((l.name || '줄') + (l.kind === 'product' ? ' 지우기(함께 넣은 줄도)' : ' 지우기')) + '"' +
        (l.kind === 'product' ? ' title="제품과 함께 넣은 설치·드레인·배관·받침대 줄도 같이 지워요"' : '') + '>×</button></td></tr>';
  }
  // 서버 순서로 줄을 다시 그릴 때 입력 중이던 칸(줄 키·칸·커서)을 되살린다 — 치던 글자가 사라지지 않게
  function renderLinesKeepFocus() {
    var a = document.activeElement, tr = a && a.closest && a.closest('#eqLines tr[data-k]');
    var k = tr && tr.getAttribute('data-k'), f = a && a.getAttribute && a.getAttribute('data-f');
    var s = null, e = null;
    try { s = a.selectionStart; e = a.selectionEnd; } catch (x) { s = null; }
    renderLines();
    if (!k || !f) return;
    var n = $('eqLines').querySelector('tr[data-k="' + CSS.escape(k) + '"] [data-f="' + f + '"]');
    if (!n) return;
    n.focus();
    if (s != null && n.setSelectionRange) { try { n.setSelectionRange(s, e); } catch (x) { /* 숫자 칸 등 선택 불가 */ } }
  }
  function renderLines() {
    var o = opt();
    lineSets(o);
    $('eqLines').innerHTML = o.lines.length ? o.lines.map(lineRow).join('')
      : '<tr><td colspan="10" class="gw-empty">위에서 브랜드·종류·평형을 골라 제품을 넣어 주세요.</td></tr>';
    var rates = (S.meta.rates || []).filter(function (r) { return r.price != null; });
    $('eqAddRow').innerHTML =
      '<label class="gw-eq-pf"><span>기준가 줄</span><select class="form-select form-select-sm" id="eqAddRate"><option value="">기준가에서 고르기</option>' +
        rates.map(function (r) {
          return '<option value="' + r.id + '">' + esc(r.name + (r.spec ? ' · ' + r.spec : '') + ' · ' + won(r.price) + '원/' + r.unit + (r.candidate ? ' (후보)' : '')) + '</option>';
        }).join('') + '</select></label>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-rate">기준가 줄 넣기</button>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-manual">직접 줄 넣기</button>';
  }
  function patchLines() {
    opt().lines.forEach(function (l) {
      var tr = $('eqLines').querySelector('tr[data-k="' + CSS.escape(l.key) + '"]');
      if (!tr) return;
      var a = tr.querySelector('[data-amt]');
      if (a) a.textContent = won(l.amount);
      var qi = tr.querySelector('[data-f="qty"]');
      if (qi && document.activeElement !== qi && String(l.qty) !== qi.value && num(qi.value) !== l.qty) qi.value = l.qty;
      var ri = tr.querySelector('[data-f="remark"]');
      if (ri && document.activeElement !== ri && ri.value !== (l.remark || '')) { ri.value = l.remark || ''; ri.title = l.remark || ''; }
      var pc = tr.querySelector('.gw-eq-pricec');
      var pin = pc && pc.querySelector('input');
      if (pin && document.activeElement !== pin) pin.value = l.unit_price == null ? '' : won(l.unit_price);
      if (pin) pin.classList.toggle('gw-eq-own', !!l.price_overridden);
      if (pc) Array.prototype.forEach.call(pc.querySelectorAll('.gw-eq-mark'), function (m) { m.remove(); });
      if (pc) pc.insertAdjacentHTML('beforeend', priceMarks(l));
      if (l.kind === 'product' && (l.source_type === 'price_item' || l.source_type === 'product')) {
        var cc = tr.querySelector('.gw-eq-costc');
        if (cc) cc.innerHTML = l.cost_unit == null ? '<span class="gw-eq-unknown">모름</span>' : won(l.cost_unit);
      }
    });
  }
  function readNum(input, label) {
    var n = num(input.value);
    if (n != null && (isNaN(n) || n < 0)) {
      input.setAttribute('aria-invalid', 'true');
      msg(label + '은(는) 0 이상 숫자로 적어 주세요.', 'err');
      return undefined;
    }
    input.removeAttribute('aria-invalid');
    return n;
  }
  $('eqLines').addEventListener('input', function (ev) {
    var tr = ev.target.closest('tr[data-k]'), f = ev.target.getAttribute('data-f');
    if (!tr || !f) return;
    var l = lineByKey(tr.getAttribute('data-k'));
    if (!l) return;
    if (f === 'qty') {
      var q = readNum(ev.target, '수량');
      if (q === undefined) return;
      l.qty = q == null ? 0 : q;
      if (l.follow_key && l.qty_rule) {
        // 제품 대수에서 나오는 값과 같게 적으면 다시 '따라가기'로 — 실수로 건드린 칸을 되돌릴 수 있게
        var src = lineByKey(l.follow_key), auto = src ? (Number(src.qty) || 0) * (l.qty_rule === 'pipe15' ? 15 : 1) : null;
        l.qty_manual = !(auto != null && l.qty === auto);
        ev.target.classList.toggle('gw-eq-own', l.qty_manual);
        ev.target.title = l.qty_manual ? '손으로 고친 수량이에요 — 제품 대수를 따라가지 않아요(따라가게 하려면 ' + auto + ' 로 적어 주세요)'
          : '제품 대수를 따라가요. 고치면 그 값으로 둬요';
      }
    } else if (f === 'unit_price') {
      var p = num(ev.target.value);
      if (p != null && isNaN(p)) { ev.target.setAttribute('aria-invalid', 'true'); msg('단가를 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      l.unit_price = p;
      l.price_overridden = l.source_type !== 'manual' && p !== l.base_price;
    } else if (f === 'cost_unit') {
      var cu = readNum(ev.target, '원가');
      if (cu === undefined) return;
      l.cost_unit = cu;
      l.cost_manual = true;
    } else if (f === 'name' || f === 'spec' || f === 'unit' || f === 'remark') {
      l[f] = ev.target.value;
      setDirty(true);
      return;
    } else return;
    afterChange(false);
  });
  $('eqLines').addEventListener('change', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'cost_kind') return;
    var l = lineByKey(ev.target.closest('tr').getAttribute('data-k'));
    l.cost_kind = ev.target.value;
    if (l.cost_kind !== 'material' && l.cost_kind !== 'other') { l.cost_unit = null; l.cost_manual = false; }
    afterChange(true);
  });
  $('eqLines').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var k = a.closest('tr').getAttribute('data-k'), o = opt();
    if (a.getAttribute('data-act') === 'del') {
      // 제품 줄을 지우면 그 묶음(설치·드레인·배관·받침대 — 제품 대수를 따르던 줄)도 함께 — B 양식 한 묶음
      var dk = [k].concat(o.lines.filter(function (l) { return l.follow_key === k; }).map(function (l) { return l.key; }));
      // 마지막 제품이면 안에 한 번만 넣은 줄(전기공사·에어가이드·장비사용료)도 함께 — 제품 없이 남으면 의미 없는 줄(12-03 부장님 "세트로 지워지게")
      var me = lineByKey(k);
      var lastProd = me && me.kind === 'product' &&
        !o.lines.some(function (l) { return l.kind === 'product' && l.key !== k; });
      if (lastProd) {
        o.lines.forEach(function (l) {
          if (!l.follow_key && ['electric', 'air_guide', 'equip'].indexOf(l.item_code) !== -1) dk.push(l.key);
        });
      }
      if (dk.length > 1) {
        var names = o.lines.filter(function (l) { return dk.indexOf(l.key) !== -1 && l.key !== k; })
          .map(function (l) { return l.name || '줄'; });
        if (!window.confirm((me && me.name ? '‘' + me.name + '’ 줄' : '이 줄') + '과 함께 넣은 줄 ' + names.length + '개(' +
            names.join('·') + ')도 같이 지울까요? 이어진 도급 줄도 빠져요.')) return;
      }
      o.lines = o.lines.filter(function (l) { return dk.indexOf(l.key) === -1; });
      // 이 줄들을 따르던 도급 줄(설치·배관)도 함께 뺀다 — 남기면 판매 줄 없이 원가만 남는다
      var gone = o.labor.filter(function (w) { return dk.indexOf(w.from_line_key) !== -1 && w.rule; }).length;
      o.labor = o.labor.filter(function (w) { return !(dk.indexOf(w.from_line_key) !== -1 && w.rule); });
      afterChange(true);
      var parts = [];
      if (dk.length > 1) parts.push('제품 묶음 줄 ' + (dk.length - 1) + '개');
      if (gone) parts.push('이어진 도급 줄 ' + gone + '개');
      // 직접 골라 이은 도급 줄은 지우지 않고 알린다(판매 줄 없이 원가만 남음)
      var left = o.labor.filter(function (w) { return dk.indexOf(w.from_line_key) !== -1; }).length;
      var t = parts.length ? parts.join('와 ') + '도 함께 뺐어요.' : '';
      if (left) t += (t ? ' ' : '') + '직접 이은 도급 줄 ' + left + '개는 남겨 뒀어요 — 필요 없으면 오른쪽 도급 줄에서 지워 주세요.';
      if (t) msg(t, left ? 'warn' : 'info');
    } else if (a.getAttribute('data-act') === 'pick') {
      var l = lineByKey(k), pk = l.product_key || {};
      S.pick.replaceKey = k;
      S.pick.brand = pk.brand || opt().brand;
      S.pick.group = pk.group || ''; S.pick.line = ''; S.pick.py = pk.pyeong != null ? String(pk.pyeong) : ''; S.pick.item = '';
      loadCat(S.pick.brand).then(function () { renderPick(); $('eqPick').scrollIntoView({ block: 'nearest' }); })
        .catch(function (e) { msg(e.message, 'err'); });
    }
  });
  $('eqAddRow').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var o = opt();
    if (a.getAttribute('data-act') === 'add-manual') {
      o.lines.push({ id: null, key: key('m'), kind: 'other', item_code: '', name: '', spec: '', qty: 1, unit: '식', unit_price: null,
        base_price: null, price_overridden: false, amount: 0, cost_kind: 'other', cost_unit: null, cost_manual: false,
        source_type: 'manual', source_id: null, rate_candidate: false, vendor_price: null, vendor_vat: null, product_key: null,
        needs_pick: false, remark: '' });
      afterChange(true);
      var rows = $('eqLines').querySelectorAll('tr[data-k]');
      var inp = rows.length && rows[rows.length - 1].querySelector('[data-f="name"]');
      if (inp) inp.focus();
    } else if (a.getAttribute('data-act') === 'add-rate') {
      var id = Number(($('eqAddRate') || {}).value);
      var r = (S.meta.rates || []).filter(function (x) { return x.id === id; })[0];
      if (!r) { msg('넣을 기준가 줄을 골라 주세요.', 'err'); return; }
      var mat = MATERIAL_CODES.indexOf(r.item_code) !== -1;
      o.lines.push({ id: null, key: key('r'), kind: mat ? 'material' : 'install', item_code: r.item_code, name: r.name, spec: r.spec,
        qty: 1, unit: r.unit, unit_price: r.price, base_price: r.price, price_overridden: false, amount: 0,
        cost_kind: mat ? 'material' : 'labor', cost_unit: null, cost_manual: false, source_type: 'sale_rate', source_id: r.id,
        rate_candidate: r.candidate, vendor_price: null, vendor_vat: null, product_key: null, needs_pick: false, remark: '' });
      afterChange(true);
    }
  });

  // ── 할인·합계 ──
  function renderSum() {
    var o = opt(), t = o.totals || {};
    $('eqSum').innerHTML =
      '<div class="gw-eq-sumrow">' +
        '<label class="gw-eq-f gw-eq-f-title"><span>견적명' + (o.title_manual ? ' (직접 적음 · <button type="button" class="btn btn-link btn-sm p-0" data-act="auto-title">자동으로</button>)' : ' (자동)') + '</span>' +
          '<input class="form-control form-control-sm" id="eqOptTitle" value="' + esc(o.title) + '" maxlength="200"></label>' +
        '<label class="gw-eq-f gw-eq-f-s"><span>제품 할인율(%)</span><input class="form-control form-control-sm num" id="eqDisc" inputmode="decimal" value="' + esc(o.discount_pct) + '"></label>' +
        '<label class="gw-eq-f"><span>합계 할인 이름</span><input class="form-control form-control-sm" id="eqDiscLabel" value="' + esc(o.discount_label || '') + '" maxlength="40" placeholder="할인"></label>' +
        '<label class="gw-eq-f gw-eq-f-s"><span>합계 할인(원)</span><input class="form-control form-control-sm num" id="eqDiscAmt" inputmode="numeric" value="' + esc(o.discount_amount ? won(o.discount_amount) : '') + '" placeholder="0"></label>' +
      '</div>' +
      (t.discount_warn ? '<p class="gw-eq-warn">제품 할인율이 ' + esc(S.meta.discount_warn_pct) + '%보다 커요. 맞는지 봐 주세요.</p>' : '') +
      '<dl class="gw-eq-totals" id="eqTotals">' + totalsHtml(t) + '</dl>';
  }
  function totalsHtml(t) {
    var inc = (t.incomplete || []);
    return '<div><dt>줄 금액 합</dt><dd>' + won(t.gross) + '원</dd></div>' +
      (t.discount_amount ? '<div><dt>합계 할인</dt><dd>−' + won(t.discount_amount) + '원</dd></div>' : '') +
      '<div><dt>공급가</dt><dd>' + won(t.supply) + '원</dd></div><div><dt>부가세</dt><dd>' + won(t.vat) + '원</dd></div>' +
      '<div class="gw-eq-total"><dt>합계</dt><dd>' + won(t.total) + '원</dd></div>' +
      (t.amount_text ? '<div class="gw-eq-amttext"><dt>견적서 금액 칸</dt><dd>' +
        (inc.length ? '덜 된 줄이 있어 아직 쓸 수 없어요' : esc(t.amount_text)) + '</dd></div>' : '') +
      // 견적서 꼬리 문구는 전기공사 줄을 따른다(서버 form_notes) — 인테리어에서 전기를 하면 줄을 지우면 '미포함'
      (t.notes && t.notes[1] ? '<div class="gw-eq-amttext"><dt>견적서 안내 문구</dt><dd>' + esc(t.notes[1]) +
        (t.notes[1] === '전기 공사 포함' ? ' (전기공사 줄을 지우면 미포함)' : '') + '</dd></div>' : '') +
      (inc.length ? '<div class="gw-eq-inc"><dt>덜 된 줄</dt><dd><ul>' + inc.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul></dd></div>' : '');
  }
  $('eqSum').addEventListener('input', function (ev) {
    var o = opt(), id = ev.target.id;
    if (id === 'eqOptTitle') { o.title = ev.target.value; o.title_manual = true; $('eqTitle').textContent = o.title; setDirty(true); return; }
    if (id === 'eqDiscLabel') { o.discount_label = ev.target.value; setDirty(true); return; }
    if (id === 'eqDisc') {
      var d = num(ev.target.value);
      if (d == null || isNaN(d) || d < 0 || d >= 100) { ev.target.setAttribute('aria-invalid', 'true'); msg('할인율은 0 이상 100 미만 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      o.discount_pct = d;
    } else if (id === 'eqDiscAmt') {
      var a = num(ev.target.value);
      if (a != null && (isNaN(a) || a < 0)) { ev.target.setAttribute('aria-invalid', 'true'); msg('합계 할인은 0 이상 숫자로 적어 주세요.', 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      o.discount_amount = a || 0;
    } else return;
    afterChange(false);
  });
  $('eqSum').addEventListener('click', function (ev) {
    if (!ev.target.closest('[data-act="auto-title"]')) return;
    opt().title_manual = false;
    afterChange(true);
  });

  // ── 오른쪽: 원가·마진 ──
  function renderCost() {
    var t = opt().totals || {};
    var unknown = t.unknown || [];
    var margin = t.margin_amount == null
      ? '<div class="gw-eq-margin gw-eq-margin-na"><dt>마진</dt><dd>계산 안 함</dd></div>'
      : '<div class="gw-eq-margin' + (t.margin_warn ? ' gw-eq-margin-low' : '') + '"><dt>마진</dt><dd>' + won(t.margin_amount) + '원 <b>' + esc(t.margin_pct) + '%</b></dd></div>';
    $('eqCost').innerHTML = '<h2 class="gw-eq-h">원가와 마진</h2>' +
      '<dl class="gw-eq-costs">' +
        '<div><dt>제품대</dt><dd>' + won(t.cost_product) + '원</dd></div>' +
        '<div><dt>자재비</dt><dd>' + won(t.cost_material) + '원</dd></div>' +
        '<div><dt>도급비</dt><dd>' + won(t.cost_labor) + '원</dd></div>' +
        '<div><dt>기타비</dt><dd>' + won(t.cost_other) + '원</dd></div>' +
        '<div class="gw-eq-csum"><dt>원가 합</dt><dd>' + won(t.cost_total) + '원</dd></div>' +
        '<div><dt>공급가</dt><dd>' + won(t.supply) + '원</dd></div>' + margin +
      '</dl>' +
      (t.margin_warn ? '<p class="gw-eq-warn">마진율이 ' + esc(S.meta.margin_warn_pct) + '%보다 낮아요.</p>' : '') +
      (unknown.length ? '<div class="gw-eq-why"><p>원가를 다 알 수 없어 마진을 비워 뒀어요.</p><ul>' +
        unknown.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul></div>' : '');
  }

  // ── 오른쪽: 도급 줄 ──
  function laborRow(w) {
    var alts = (w.alt_ids || []).filter(function (id) { return laborById[id]; });
    var nm = esc(w.name || '항목 없음') + (w.spec ? ' <span class="text-muted">' + esc(w.spec) + '</span>' : '');
    if (alts.length > 1) {
      nm = '<select class="gw-eq-ck gw-eq-alt" data-f="alt" aria-label="도급 항목 바꾸기">' + alts.map(function (id) {
        var it = laborById[id];
        return '<option value="' + id + '"' + (id === w.labor_item_id ? ' selected' : '') + '>' +
          esc(it.name + ' ' + (it.spec || '') + ' · ' + won(it.price) + '원' + (it.remark ? ' · ' + it.remark : '')) + '</option>';
      }).join('') + '</select>';
    }
    var src = w.from_line_key ? lineByKey(w.from_line_key) : null;
    var link = src ? '<small class="gw-eq-link">' + esc(src.name) + ' 몫' + (w.rule === 'pipe' ? ' · 배관 m − 15m × 설치 대수' : '') + '</small>' : '';
    // 도급 단가는 기준 단가로 들어가고, 더(또는 덜) 줘야 하면 고친다 — 이 견적에만(도급비 기준표는 그대로, 12-03 부장님)
    var base = laborBase(w);
    var priceIn = !S.laborManualOk && base != null ? won(w.unit_price)       // 재시작 전 서버는 고친 단가를 버리므로 칸을 열지 않음
      : '<input class="gw-eq-in num' + (w.price_manual ? ' gw-eq-own' : '') + '" data-f="unit_price" inputmode="numeric" value="' +
      esc(w.unit_price == null ? '' : won(w.unit_price)) + '" placeholder="단가" aria-label="' + esc((w.name || '도급') + ' 도급 단가') + '"' +
      (w.price_manual && base != null ? ' title="직접 고친 단가 — 기준 ' + won(base) + '원"' : '') + '>';
    var own = w.price_manual && base != null
      ? '<small class="gw-eq-lown">직접 고침 · 기준 ' + won(base) + '원 <button type="button" class="btn btn-link btn-sm p-0" data-act="base-price">기준 단가로</button></small>'
      : '';
    return '<li data-k="' + esc(w.key) + '"><div class="gw-eq-lname">' + nm + link +
        (w.labor_remark ? '<small class="text-muted">' + esc(w.labor_remark) + '</small>' : '') +
        (w.note ? '<small class="gw-eq-note">' + esc(w.note) + '</small>' : '') + own + '</div>' +
      '<div class="gw-eq-lnums"><label>수량<input class="gw-eq-in num' + (w.qty_manual ? ' gw-eq-own' : '') + '" data-f="qty" inputmode="decimal" value="' + esc(w.qty) + '"' +
        (w.qty_manual ? ' title="손으로 바꾼 수량 — 판매 줄을 따라가지 않아요"' : '') + '></label>' +
        '<span class="gw-eq-lp">× ' + priceIn + '</span><b data-amt>' + (w.amount == null ? '모름' : won(w.amount)) + '</b>' +
        '<button type="button" class="gw-eq-del" data-act="del" aria-label="' + esc((w.name || '도급 줄') + ' 빼기') + '">×</button></div></li>';
  }
  function laborBase(w) {                 // 도급비 기준표의 단가(항목이 없거나 단가가 빈 항목은 null)
    var it = w.labor_item_id ? laborById[w.labor_item_id] : null;
    return it && it.price != null ? it.price : null;
  }
  function renderLabor() {
    var o = opt();
    var opts = (S.meta.labor || []).map(function (it) {
      return '<option value="' + it.id + '">' + esc(it.name + (it.spec ? ' ' + it.spec : '') + ' · ' + (it.price == null ? '단가 없음' : won(it.price) + '원') +
        '/' + (it.unit || '') + (it.remark ? ' · ' + it.remark : '') + ' [' + it.trades.join('·') + ']') + '</option>';
    }).join('');
    var linkable = o.lines.filter(function (l) { return l.cost_kind === 'labor' && l.item_code !== 'drain'; });
    var linked = {};
    o.labor.forEach(function (w) { if (w.from_line_key) linked[w.from_line_key] = 1; });
    var firstOpen = linkable.filter(function (l) { return !linked[l.key] && l.qty > 0; })[0];
    $('eqLabor').innerHTML = '<div class="gw-eq-hrow"><h2 class="gw-eq-h">도급 줄 <small>원가 · 고객에게 안 보임</small></h2>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="suggest">도급 줄 제안 받기</button></div>' +
      (o.labor.length ? '<ul class="gw-eq-llist">' + o.labor.map(laborRow).join('') + '</ul>'
        : '<p class="text-muted gw-eq-lempty">아직 도급 줄이 없어요. 제품을 넣으면 표준설치·배관 도급이 함께 들어가요.</p>') +
      '<div class="gw-eq-ladd">' +
        '<label class="gw-eq-pf"><span>추가 항목(철거·도비·앵글·타공 등)</span><select class="form-select form-select-sm" id="eqLaborPick"><option value="">도급비 목록에서 고르기</option>' + opts + '</select></label>' +
        '<label class="gw-eq-pf"><span>어느 판매 줄 몫</span><select class="form-select form-select-sm" id="eqLaborLink"><option value="">따로(판매 줄 없음)</option>' +
          linkable.map(function (l) {
            return '<option value="' + esc(l.key) + '"' + (firstOpen && firstOpen.key === l.key ? ' selected' : '') + '>' + esc(l.name + (l.spec ? ' ' + l.spec : '')) + '</option>';
          }).join('') + '</select></label>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="add-labor">도급 줄 넣기</button>' +
      '</div>';
  }
  function patchLabor() {
    var box = $('eqLabor');
    var re = opt().laborRepicked;
    delete opt().laborRepicked;
    if (re) msg('설치 대수가 바뀌어 표준설치 도급을 ' + re + '(으)로 바꿨어요.', 'ok');
    if (re || !box.contains(document.activeElement)) { renderLabor(); return; }
    opt().labor.forEach(function (w) {
      var li = box.querySelector('li[data-k="' + CSS.escape(w.key) + '"]');
      if (!li) return;
      var a = li.querySelector('[data-amt]');
      if (a) a.textContent = w.amount == null ? '모름' : won(w.amount);
      var q = li.querySelector('[data-f="qty"]');
      if (q && document.activeElement !== q) q.value = w.qty;
      var pi = li.querySelector('[data-f="unit_price"]');
      if (pi && document.activeElement !== pi && pi.getAttribute('aria-invalid') !== 'true') pi.value = w.unit_price == null ? '' : won(w.unit_price);
    });
  }
  $('eqLabor').addEventListener('input', function (ev) {
    var li = ev.target.closest('li[data-k]'), f = ev.target.getAttribute('data-f');
    if (!li || !f) return;
    var w = laborByKey(li.getAttribute('data-k'));
    if (f === 'qty') {
      var q = readNum(ev.target, '도급 수량');
      if (q === undefined) return;
      w.qty = q == null ? 0 : q;
      w.qty_manual = true;
      ev.target.classList.add('gw-eq-own');
    } else if (f === 'unit_price') {
      var p = num(ev.target.value);
      var b = laborBase(w);
      // 틀린 칸은 빨간 테두리(aria-invalid) — 저장 버튼이 막고, 이전 단가가 말없이 저장되지 않게
      var bad = p != null && isNaN(p) ? '도급 단가를 숫자로 적어 주세요.'
        : b != null && p == null ? '도급 단가를 넣어 주세요. 기준 단가로 되돌리려면 [기준 단가로]를 눌러 주세요.'
        : b != null && p <= 0 ? '도급 단가는 0원보다 커야 해요. 이 도급을 빼려면 줄을 지워 주세요.' : '';
      if (bad) { ev.target.setAttribute('aria-invalid', 'true'); msg(bad, 'err'); return; }
      ev.target.removeAttribute('aria-invalid');
      w.unit_price = p;
      var was = !!w.price_manual;
      w.price_manual = b != null && p !== b;
      ev.target.classList.toggle('gw-eq-own', w.price_manual);
      if (was !== w.price_manual) { afterChange(false); patchLaborOwn(w); return; }
    } else return;
    afterChange(false);
  });
  function patchLaborOwn(w) {             // '직접 고침' 줄만 다시 그린다(입력 칸 초점은 그대로)
    var li = $('eqLabor').querySelector('li[data-k="' + CSS.escape(w.key) + '"]');
    if (!li) return;
    var old = li.querySelector('.gw-eq-lown');
    if (old) old.remove();
    var base = laborBase(w);
    if (w.price_manual && base != null) {
      var s = document.createElement('small');
      s.className = 'gw-eq-lown';
      s.innerHTML = '직접 고침 · 기준 ' + won(base) + '원 <button type="button" class="btn btn-link btn-sm p-0" data-act="base-price">기준 단가로</button>';
      li.querySelector('.gw-eq-lname').appendChild(s);
    }
  }
  $('eqLabor').addEventListener('change', function (ev) {
    if (ev.target.getAttribute('data-f') !== 'alt') return;
    var w = laborByKey(ev.target.closest('li').getAttribute('data-k'));
    var it = laborById[Number(ev.target.value)];
    if (!it) return;
    w.labor_item_id = Number(ev.target.value);
    var hadOwn = w.price_manual && w.unit_price != null ? w.unit_price : null;
    w.name = it.name; w.spec = it.spec || ''; w.unit = it.unit || ''; w.labor_remark = it.remark || ''; w.unit_price = it.price;
    w.item_manual = true; w.price_manual = false;
    if (hadOwn != null) msg('항목을 바꿔 직접 고친 단가 ' + won(hadOwn) + '원 대신 ' + (it.price == null ? '새 항목 단가' : '기준 ' + won(it.price) + '원') + '을 넣었어요.', 'ok');
    w.rule = /15m/.test((it.remark || '').replace(/\s/g, '')) && w.rule !== 'pipe' ? 'install15' : (w.rule === 'pipe' ? 'pipe' : 'per_line');
    afterChange(true);
  });
  $('eqLabor').addEventListener('click', function (ev) {
    var a = ev.target.closest('[data-act]');
    if (!a) return;
    var o = opt(), act = a.getAttribute('data-act');
    if (act === 'base-price') {
      var bw = laborByKey(a.closest('li').getAttribute('data-k'));
      var bp = laborBase(bw);
      if (bp == null) return;
      bw.unit_price = bp; bw.price_manual = false;
      afterChange(true);
      msg((bw.name || '도급') + ' 단가를 기준 ' + won(bp) + '원으로 되돌렸어요.', 'ok');
      return;
    }
    if (act === 'del') {
      var k = a.closest('li').getAttribute('data-k');
      o.labor = o.labor.filter(function (w) { return w.key !== k; });
      afterChange(true);
    } else if (act === 'add-labor') {
      var id = Number(($('eqLaborPick') || {}).value);
      var it = laborById[id];
      if (!it) { msg('넣을 도급 항목을 골라 주세요.', 'err'); return; }
      var lk = ($('eqLaborLink') || {}).value || '';
      o.labor.push({ id: null, key: key('w'), labor_item_id: id, name: it.name, spec: it.spec || '', unit: it.unit || '',
        labor_remark: it.remark || '', qty: 1, unit_price: it.price, amount: null, from_line_key: lk, rule: '', qty_manual: true,
        alt_ids: [], note: '', price_manual: false, item_manual: true });
      afterChange(true);
    } else if (act === 'suggest') {
      // 단가를 직접 고쳤거나 항목을 직접 고른 줄은 그대로 둔다 — 같은 판매 줄·같은 몫(설치/배관)의 새 제안은 넣지 않음
      var mine = function (w) { return w.rule && (w.price_manual || w.item_manual); };
      var slot = function (w) { return w.from_line_key + '|' + (w.rule === 'pipe' ? 'pipe' : 'inst'); };
      var auto = o.labor.filter(function (w) { return w.rule && !mine(w); });
      var kept = o.labor.filter(mine);
      if (auto.length && !window.confirm('판매 줄을 따르는 도급 줄 ' + auto.length + '개를 새 제안으로 바꿀까요?' +
          (kept.length ? ' 직접 고친 도급 줄 ' + kept.length + '개와' : '') + ' 직접 넣은 도급 줄은 그대로 둬요.')) return;
      a.disabled = true;
      post('/api/estimates/' + encodeURIComponent(EST_NO) + '/suggest-labor', { option: payload(o) }).then(function (j) {
        // 기다리는 동안 단가를 고치거나 되돌렸을 수 있다 — 남길 줄·막을 자리는 응답이 온 지금 다시 센다(같은 자리 두 줄 방지)
        kept = o.labor.filter(mine);
        var taken = {};
        kept.forEach(function (w) { taken[slot(w)] = 1; });
        o.labor = o.labor.filter(function (w) { return !w.rule || mine(w); })
          .concat((j.result || []).filter(function (w) { return !taken[slot(w)]; }));
        afterChange(true);
        msg('도급 줄을 다시 넣었어요' + (kept.length ? '(직접 고친 ' + kept.length + '줄은 그대로)' : '') +
          '. 철거·도비·앵글·타공 같은 추가 항목은 현장에 맞게 넣어 주세요.', 'ok');
      }).catch(function (e) { msg(e.message, 'err'); a.disabled = false; });
    }
  });

  // ── 기록 ──
  var ACTION = { create: '만듦', save: '저장' };
  function renderEvents() {
    var ev = S.events || [];
    $('eqEvents').innerHTML = '<h2 class="gw-eq-h">기록</h2>' + (ev.length ? '<ul class="gw-eq-ev">' + ev.slice(0, 8).map(function (x) {
      var d = x.detail || {}, extra = '';
      if (x.action === 'save' && d.options) extra = d.options.map(function (o) { return o.label + ' ' + won(o.total) + '원'; }).join(' · ');
      return '<li><span>' + esc((x.at || '').slice(5, 16).replace('-', '.')) + '</span> ' + esc(x.actor) + ' · ' + esc(ACTION[x.action] || x.action) +
        (extra ? '<br><small class="text-muted">' + esc(extra) + '</small>' : '') + '</li>';
    }).join('') + '</ul>' : '<p class="text-muted">기록이 없어요.</p>') + deleteBox();
  }
  // 견적 지우기 — 작성 중이고 아무 데도 쓰이지 않은 견적만(서버 delete_block_reason 이 다시 판단). 지운 번호는 다시 쓰지 않는다.
  function deleteBox() {
    if (S.deleteBlock == null) return '';
    var why = S.deleteBlock;
    return '<div class="gw-eq-delbox">' + (why
      ? '<p class="text-muted gw-eq-delwhy">' + esc(why) + '</p>'
      : '<button type="button" class="btn btn-sm btn-outline-danger" id="eqDelete">견적 지우기</button>' +
        '<p class="text-muted gw-eq-delwhy">목록에서 사라지고, 지운 번호는 다시 쓰지 않아요.</p>') + '</div>';
  }
  function deleteEstimate() {
    if (S.saving) { msg('저장하는 중이에요. 끝난 뒤 다시 눌러 주세요.', 'info'); return; }
    if (S.deleting) return;                         // 버튼이 '지우는 중…'으로 잠겨 있음
    if (S.dirty) {                                  // 저장 안 한 상태(예: '취소'로 바꿈)를 보고 판단하지 않게 — 먼저 저장
      msg('고친 내용이 있어요. 먼저 저장한 뒤 지워 주세요(저장하지 않으려면 새로 고친 뒤 지워 주세요).', 'err');
      return;
    }
    var e = S.est || {}, n = S.opts.length;
    var text = e.est_no + ' 견적을 지울까요?\n\n고객: ' + (e.customer || '(없음)') + '\n안 ' + n + '개와 줄이 모두 목록에서 사라져요.' +
      '\n지운 견적은 되돌릴 수 없어요.';
    if (!window.confirm(text)) return;
    S.deleting = true;
    var b = $('eqDelete');
    if (b) { b.disabled = true; b.textContent = '지우는 중…'; }
    post('/api/estimates/' + encodeURIComponent(EST_NO) + '/delete', { version: S.version }).then(function () {
      S.dirty = false;                              // 떠날 때 '저장 안 함' 경고를 띄우지 않게
      window.location.href = '/estimates?deleted=' + encodeURIComponent(EST_NO);
    }).catch(function (err) {
      S.deleting = false;
      if (b && document.contains(b)) { b.disabled = false; b.textContent = '견적 지우기'; }
      if (err.stale) {
        msg('', 'err', esc(err.message) + ' <button type="button" class="btn btn-link btn-sm p-0" id="eqReload">새로 고치기(지금 고친 내용은 사라져요)</button>');
      } else {
        msg(err.message, 'err');
      }
    });
  }
  $('eqEvents').addEventListener('click', function (ev) {
    if (ev.target.id === 'eqDelete') deleteEstimate();
  });

  // ── 다시 계산(서버) ──
  function payload(o) {
    var p = clone(o);
    delete p.totals;
    return p;
  }
  function afterChange(structural) {
    setDirty(true);
    if (structural) { renderLines(); renderLabor(); }
    scheduleCalc();
  }
  function scheduleCalc() {
    // 고칠 때마다 번호를 올린다 — 이미 나간 계산 응답이 그 뒤에 고친 값을 옛 값으로 덮지 않게(12-03 점검)
    S.calcSeq++;
    clearTimeout(S.calcTimer);
    S.calcTimer = setTimeout(runCalc, 250);
  }
  function runCalc() {
    var seq = S.calcSeq, idx = S.cur, o = S.opts[idx];
    var t = $('eqTotals');
    if (t) t.classList.add('gw-eq-busy');
    return post('/api/estimates/' + encodeURIComponent(EST_NO) + '/calc', { option: payload(o) }).then(function (j) {
      if (seq !== S.calcSeq || S.opts[idx] !== o) return;
      merge(o, j.result);
      if (idx !== S.cur) return;
      if (o.reordered) { delete o.reordered; renderLinesKeepFocus(); } else patchLines();
      patchLabor(); renderSum(); renderCost(); renderTabs();
      $('eqTitle').textContent = o.title;
      var m = $('eqMsg');
      if (m && m.classList.contains('err') && !document.querySelector('[aria-invalid="true"]')) msg('');
    }).catch(function (e) {
      if (seq !== S.calcSeq) return;
      if (t) t.classList.remove('gw-eq-busy');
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
      l.amount = x.amount; l.base_price = x.base_price; l.price_overridden = x.price_overridden; l.rate_candidate = x.rate_candidate;
      if (!x.price_overridden) l.unit_price = x.unit_price;
      if (l.kind === 'product' || !l.cost_manual) l.cost_unit = x.cost_unit;
      // 제품 대수를 따르는 묶음 줄 수량·배관 비고('Nm 기준')는 서버 계산 값으로(손으로 고친 줄은 서버도 그대로 돌려줌)
      if (l.follow_key && l.qty_rule && !l.qty_manual) l.qty = x.qty;
      // 비고는 비었거나 'Nm 기준' 모양일 때만(담당자가 적는 중인 비고를 늦게 온 응답이 덮지 않게)
      if (l.item_code === 'pipe' && (!l.remark || /^\s*\d+(\.\d+)?\s*m 기준\s*$/.test(l.remark))) l.remark = x.remark;
    });
    // 줄 순서는 서버(order_lines, B 양식)를 따른다 — 키가 모두 같을 때만
    var order = (r.lines || []).map(function (x) { return x.key; });
    var same = order.length === o.lines.length && o.lines.every(function (l) { return byL[l.key]; });
    o.reordered = false;
    if (same && order.join('\u0001') !== o.lines.map(function (l) { return l.key; }).join('\u0001')) {
      var byKey = {};
      o.lines.forEach(function (l) { byKey[l.key] = l; });
      o.lines = order.map(function (k) { return byKey[k]; });
      o.reordered = true;
    }
    o.labor.forEach(function (w) {
      var x = byW[w.key];
      if (!x) return;
      w.amount = x.amount;
      if (!w.price_manual) w.unit_price = x.unit_price;     // 담당자가 고치는 중인 단가를 늦게 온 응답이 덮지 않게
      else if (x.price_manual === false && x.unit_price === w.unit_price) w.price_manual = false;   // 기준과 같아져 서버가 풀었음
      if (!w.qty_manual) w.qty = x.qty;
      // 설치 대수가 바뀌어 서버가 표준설치 항목을 바꿨으면((1대) 당일 ↔ (3대)) 그대로 받고 알린다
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

  // ── 저장 ──
  function lock(on) {
    ['eqHeadForm', 'eqOptTabs', 'eqPick', 'eqLines', 'eqAddRow', 'eqSum', 'eqLabor'].forEach(function (id) {
      var el = $(id);
      if (!el) return;
      if (on) el.setAttribute('inert', ''); else el.removeAttribute('inert');
      el.classList.toggle('gw-eq-locked', on);
    });
  }
  function save() {
    if (S.saving || !S.dirty) return;
    if (document.querySelector('#eqPage [aria-invalid="true"]')) { msg('빨간 테두리 칸을 먼저 고쳐 주세요.', 'err'); return; }
    S.saving = true;
    clearTimeout(S.calcTimer);
    S.calcSeq++;                                   // 나가 있는 계산 응답은 버림
    lock(true);                                    // 저장 중에 고친 것이 응답으로 덮여 사라지지 않게 잠깐 잠근다
    var b = $('eqSave');
    b.disabled = true; b.textContent = '저장 중…';
    var e = S.est;
    post('/api/estimates/' + encodeURIComponent(EST_NO) + '/save', {
      version: S.version,
      estimate: { customer: e.customer, contact: e.contact, site_address: e.site_address, lead_no: e.lead_no, memo: e.memo,
        status: e.status, owner_initial: e.owner_initial, attn: e.attn, staff_name: e.staff_name, staff_phone: e.staff_phone },
      options: S.opts.map(payload)
    }).then(function (j) {
      S.saving = false;
      lock(false);
      b.textContent = '저장';
      apply(j);
      setDirty(false);
      renderAll();
      msg('저장했어요.', 'ok');
    }).catch(function (err) {
      S.saving = false;
      lock(false);
      b.textContent = '저장';
      setDirty(true);
      if (err.stale) {
        msg('', 'err', esc(err.message) + ' <button type="button" class="btn btn-link btn-sm p-0" id="eqReload">새로 고치기(지금 고친 내용은 사라져요)</button>');
      } else if (err.gone) {
        msg('', 'err', esc(err.message) + ' 저장하지 못했어요. <a href="/estimates">목록으로 가기</a>');
      } else {
        msg(err.message + ' 고친 내용은 화면에 그대로 있어요.', 'err');
      }
    });
  }
  $('eqSave').addEventListener('click', save);
  document.addEventListener('keydown', function (ev) {
    if ((ev.ctrlKey || ev.metaKey) && (ev.key === 's' || ev.key === 'S')) { ev.preventDefault(); save(); }
  });
  $('eqMsg').addEventListener('click', function (ev) {
    if (ev.target.id === 'eqReload') { S.dirty = false; window.location.reload(); }
  });

  function apply(j) {
    S.est = j.estimate;
    S.version = j.estimate._version;
    S.opts = j.options;
    S.events = j.events || [];
    S.deleteBlock = 'delete_block' in j ? (j.delete_block || '') : null;   // null = 재시작 전 서버(지우기 없음)
    S.laborManualOk = !!j.labor_manual;    // false = 재시작 전 서버(도급 단가 직접 고침을 저장하지 못함)
    if (S.cur >= S.opts.length) S.cur = 0;
  }
  function renderAll() {
    renderTitle(); renderHead(); renderTabs(); renderPick(); renderLines(); renderSum(); renderCost(); renderLabor(); renderEvents();
  }

  Promise.all([api('/api/estimates/' + encodeURIComponent(EST_NO)), api('/api/estimates/meta')]).then(function (rs) {
    S.meta = rs[1];
    (S.meta.labor || []).forEach(function (it) {
      laborById[it.id] = it;
      (it.also || []).forEach(function (id) { laborById[id] = it; });
    });
    apply(rs[0]);
    S.pick.brand = opt().brand || (S.meta.brands || [])[0] || '';
    renderAll();
    $('eqSave').disabled = true;
    if (S.pick.brand) loadCat(S.pick.brand).then(renderPick).catch(function (e) { msg(e.message, 'err'); });
  }).catch(function (e) {
    $('eqTitle').textContent = '견적을 열 수 없어요';
    msg(e.message, 'err');
    $('eqLines').innerHTML = '<tr><td colspan="10" class="gw-empty">' + esc(e.message) + '</td></tr>';
  });
})();
