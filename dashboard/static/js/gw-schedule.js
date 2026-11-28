/* 그룹웨어 「일정」(11-29) — 구글 캘린더 '일정공유' + 휴가·쉬는 날·토요 휴무를 한 달력에.
 * 틀은 구글 캘린더(달 보기 막대·주 보기·왼쪽 작은 달력·담당자 고르기), 모양은 그룹웨어 1안.
 * 만들기·고치기는 구글에서 — 여기선 읽기만. 서버가 5분마다 구글을 다시 읽는다. */
(function () {
  'use strict';

  var page = document.getElementById('scPage');
  if (!page) return;

  var WD = ['월', '화', '수', '목', '금', '토', '일'];
  var WD_SUN = ['일', '월', '화', '수', '목', '금', '토'];
  var PREF_KEY = 'gw.schedule.v1';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function iso(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function parse(s) { var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  function addDays(d, n) { var x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() + n); return x; }
  function monday(d) { return addDays(d, -((d.getDay() + 6) % 7)); }
  function diffDays(a, b) { return Math.round((parse(b) - parse(a)) / 86400000); }
  function md(s) { var d = parse(s); return (d.getMonth() + 1) + '월 ' + d.getDate() + '일'; }
  function mdw(s) { var d = parse(s); return md(s) + '(' + WD_SUN[d.getDay()] + ')'; }
  function shortMd(s) { var d = parse(s); return (d.getMonth() + 1) + '/' + d.getDate(); }
  function ymd(d) { return d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()); }
  function hm(t) { return t ? t.replace(/^0/, '') : ''; }
  function isPhone() { return window.matchMedia('(max-width: 767.98px)').matches; }

  // ── 상태 ─────────────────────────────────────────────
  var todayIso = iso(new Date());
  var pref = loadPref();
  var url = new URL(location.href);
  var state = {
    view: url.searchParams.get('view') || pref.view || (isPhone() ? 'week' : 'month'),
    cur: url.searchParams.get('date') ? parse(url.searchParams.get('date')) : new Date(),
    layers: pref.layers || { field: true, leave: true, sat: true },
    hidden: pref.hidden || [],          // 숨긴 담당자 — 새 담당자는 기본으로 보이게 '숨긴 것'을 기억
    onlyMe: !!pref.onlyMe,              // [내 일정만] — 달을 넘겨도 계속(숨긴 목록과 따로)
    q: ''
  };
  if (state.view !== 'month' && state.view !== 'week') state.view = 'month';
  if (isNaN(state.cur)) state.cur = new Date();
  var data = null;        // 마지막으로 받은 범위 자료
  var seq = 0;
  var mini = null;        // 작은 달력이 보여 주는 달(첫날)
  var pendingEv = url.searchParams.get('ev') || '';

  function loadPref() {
    try { return JSON.parse(localStorage.getItem(PREF_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function savePref() {
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify({ view: state.view, layers: state.layers, hidden: state.hidden, onlyMe: state.onlyMe }));
    } catch (e) { /* 저장 못 해도 화면은 그대로 */ }
  }

  function range() {
    if (state.view === 'week') {
      var a = monday(state.cur);
      return { start: a, end: addDays(a, 6) };
    }
    var first = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1);
    var last = new Date(state.cur.getFullYear(), state.cur.getMonth() + 1, 0);
    var s = monday(first);
    var e = addDays(monday(last), 6);
    return { start: s, end: e };
  }

  // ── 불러오기 ─────────────────────────────────────────
  // 로그인이 끝나 로그인 화면(200 HTML)으로 돌려보내졌거나 401 이면 멈춘다(홈 gw-home.js 와 같은 판정)
  function api(u) {
    return fetch(u, { credentials: 'same-origin' }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) {
        throw new Error('로그인이 끝났어요. 새로 고친 뒤 다시 열어 주세요.');
      }
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (!r.ok || j.success === false) throw new Error(j.message || '일정을 불러오지 못했어요. (' + r.status + ')');
        if (!Array.isArray(j.events) || !Array.isArray(j.leave)) throw new Error('일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.');
        return j;
      });
    });
  }

  function load(force) {
    var r = range();
    var my = ++seq;
    var cal = $('scCal');
    cal.classList.add('is-loading');
    cal.setAttribute('aria-busy', 'true');
    renderTitle();
    syncUrl();
    api('/api/schedule?start=' + iso(r.start) + '&end=' + iso(r.end) + (force ? '&force=1' : '')).then(function (j) {
      if (my !== seq) return;          // 빨리 넘기면 늦게 온 앞 화면 자료가 지금 화면을 덮지 않게
      data = j;
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      renderAll();
      if (pendingEv) {           // 홈 '오늘 현장 일정'에서 누른 일정은 바로 엶 — 필터에 걸려 있어도 원본에서 찾아 엶
        var id = pendingEv;
        pendingEv = '';
        var ev = data.events.filter(function (e) { return e.id === id; })[0];
        if (ev) openEvent(ev, null, !findItem('e:' + id));
      }
    }).catch(function (e) {
      if (my !== seq) return;
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      data = null;
      showAlert('');
      $('scFoot').innerHTML = '';
      cal.innerHTML = '<div class="gw-empty" role="alert">' + esc(e.message) +
        ' <button type="button" class="btn btn-link btn-sm gw-sc-retry" data-retry>다시 불러오기</button></div>';
    });
  }

  function syncUrl() {
    if (!history.replaceState) return;
    var u = new URL(location.href);
    u.searchParams.set('view', state.view);
    u.searchParams.set('date', iso(state.cur));
    u.searchParams.delete('ev');
    history.replaceState({}, '', u);
  }

  // ── 거르기 ───────────────────────────────────────────
  function norm(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }

  function visibleEvents() {
    if (!data || !state.layers.field) return [];
    var q = norm(state.q);
    return data.events.filter(function (e) {
      if (state.onlyMe && data.me) { if (e.owner !== data.me) return false; }
      else if (state.hidden.indexOf(e.owner || '-') >= 0) return false;
      if (q && norm(e.title + ' ' + e.owner + ' ' + (e.owner_name || '')).indexOf(q) < 0) return false;
      return true;
    });
  }
  function visibleLeave() {
    if (!data || !state.layers.leave) return [];
    var q = norm(state.q);
    return data.leave.filter(function (l) { return !q || norm(l.name + ' ' + l.what).indexOf(q) >= 0; });
  }
  function visibleSat() {
    if (!data || !state.layers.sat) return [];
    var q = norm(state.q);
    return data.sat_off.filter(function (s) { return !q || norm(s.names.join(' ')).indexOf(q) >= 0; });
  }
  function holidayMap() {
    var m = {};
    (data ? data.holidays : []).forEach(function (h) { m[h.day] = h.name; });
    return m;
  }

  // 달력에 놓을 것 하나로 — {kind, start, end, ref}
  function items() {
    var out = [];
    visibleEvents().forEach(function (e) { out.push({ kind: e.owner && e.owner === data.me ? 'mine' : 'field', start: e.start, end: e.end, ev: e }); });
    visibleLeave().forEach(function (l) { out.push({ kind: 'leave', start: l.start, end: l.end, lv: l }); });
    visibleSat().forEach(function (s) { out.push({ kind: 'sat', start: s.day, end: s.day, sat: s }); });
    var order = { mine: 0, field: 0, leave: 1, sat: 2 };
    out.sort(function (a, b) {
      return a.start < b.start ? -1 : a.start > b.start ? 1 :
        (diffDays(b.start, b.end) - diffDays(a.start, a.end)) ||
        (order[a.kind] - order[b.kind]) ||
        ((a.ev && b.ev) ? ((a.ev.all_day === b.ev.all_day ? 0 : a.ev.all_day ? -1 : 1) || (a.ev.time < b.ev.time ? -1 : a.ev.time > b.ev.time ? 1 : 0)) : 0) ||
        (label(a) < label(b) ? -1 : label(a) > label(b) ? 1 : 0);
    });
    return out;
  }
  function label(it) {
    if (it.ev) return it.ev.title;
    if (it.lv) return it.lv.name + ' ' + it.lv.what;
    return '토요 휴무 ' + it.sat.names.length + '명';
  }
  function onDay(list, di) { return list.filter(function (it) { return it.start <= di && di <= it.end; }); }

  // 막대 안 글자 — 이니셜은 굵게(구글에서 쓰던 제목 그대로), 시간 일정은 시각 먼저.
  // 서버(gw_schedule._INITIAL_RE)와 같은 규칙: '(오전)MW…'·'TH아이티…'도 앞의 이니셜을 이니셜로 봄
  var INITIAL_RE = /^(\(?(?:오전|오후)?\)?)([A-Za-z]{2,3})(?=[\s:(아]|$)/;
  function evText(e) {
    var t = e.title;
    var head = '';
    var m = INITIAL_RE.exec(t);
    if (e.owner && m && m[2].toUpperCase() === e.owner) {
      head = esc(m[1]) + '<b>' + esc(m[2]) + '</b>';
      t = t.slice(m[0].length);
    } else if (e.owner) {
      head = '<b>' + esc(e.owner) + '</b> ';
    }
    return (e.all_day ? '' : '<span class="gw-sc-time">' + esc(hm(e.time)) + '</span> ') + head + esc(t);
  }
  function itemHtml(it) {
    if (it.ev) return evText(it.ev);
    if (it.lv) return '<i class="fas fa-umbrella-beach" aria-hidden="true"></i> <b>' + esc(it.lv.name) + '</b> ' + esc(it.lv.what);
    return '토요 휴무 ' + it.sat.names.length + '명';
  }
  function itemAria(it) {
    if (it.ev) {
      var span = it.ev.start === it.ev.end ? md(it.ev.start) : md(it.ev.start) + '부터 ' + md(it.ev.end) + '까지';
      return it.ev.title + ', ' + span + (it.ev.all_day ? '' : ' ' + hm(it.ev.time)) + (it.kind === 'mine' ? ', 내 일정' : '');
    }
    if (it.lv) return '휴가 ' + it.lv.name + ' ' + it.lv.what + ', ' + (it.lv.start === it.lv.end ? md(it.lv.start) : md(it.lv.start) + '부터 ' + md(it.lv.end) + '까지');
    return '토요 휴무 ' + it.sat.names.join(', ');
  }
  function itemKey(it) { return it.ev ? 'e:' + it.ev.id : it.lv ? 'l:' + it.lv.id : 's:' + it.sat.day; }

  // ── 그리기 ───────────────────────────────────────────
  function renderTitle() {
    var r = range();
    var t;
    if (state.view === 'week') {
      var a = r.start, b = r.end;
      t = a.getFullYear() + '년 ' + (a.getMonth() + 1) + '월 ' + a.getDate() + '일 – ' +
        (a.getFullYear() !== b.getFullYear() ? b.getFullYear() + '년 ' : '') +
        (a.getMonth() === b.getMonth() ? '' : (b.getMonth() + 1) + '월 ') + b.getDate() + '일';
    } else {
      t = state.cur.getFullYear() + '년 ' + (state.cur.getMonth() + 1) + '월';
    }
    $('scTitle').textContent = t;
    var unit = state.view === 'week' ? '주' : '달';
    $('scPrev').setAttribute('aria-label', '이전 ' + unit);
    $('scNext').setAttribute('aria-label', '다음 ' + unit);
    Array.prototype.forEach.call(document.querySelectorAll('.gw-seg-btn[data-view]'), function (b) {
      b.setAttribute('aria-pressed', b.getAttribute('data-view') === state.view ? 'true' : 'false');
    });
  }

  // 다시 그리면 버튼이 새로 만들어져 키보드 포커스가 사라졌음 → 그리기 전 자리를 기억했다가 되돌림
  var FOCUS_ATTRS = ['data-owner', 'data-layer', 'data-mini', 'data-go', 'data-day', 'data-key', 'id'];
  function focusMark() {
    var a = document.activeElement;
    if (!a || a === document.body || !page.contains(a)) return null;
    for (var i = 0; i < FOCUS_ATTRS.length; i++) {
      var v = a.getAttribute(FOCUS_ATTRS[i]);
      if (v) return { attr: FOCUS_ATTRS[i], v: v };
    }
    return null;
  }
  function focusBack(m) {
    if (!m) return;
    var el = m.attr === 'id' ? document.getElementById(m.v)
      : page.querySelector('[' + m.attr + '="' + (window.CSS && CSS.escape ? CSS.escape(m.v) : m.v) + '"]');
    if (!el || el.hidden || el.offsetParent === null) el = $('scTitle');
    if (el === $('scTitle') && !el.hasAttribute('tabindex')) el.setAttribute('tabindex', '-1');
    try { el.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
  }

  function renderCal() {
    if (!data) return;          // 불러오기 실패 상태에선 오류 안내를 그대로 둠
    if (state.view === 'week') renderWeek(); else renderMonth();
    renderFound(items().filter(function (x) { return x.ev || x.lv; }));
  }

  function renderAll() {
    if (!data) return;
    var fm = focusMark();
    todayIso = iso(new Date());      // 밤새 열어 둔 탭도 '오늘'이 맞게
    renderTitle();
    renderAlert();
    renderSide();
    renderMini();
    renderCal();
    renderFoot();
    updateCreate();
    focusBack(fm);
  }

  function showAlert(msg) {
    var a = $('scAlert');
    a.textContent = msg || '';
    a.hidden = !msg;
  }
  function renderAlert() {
    if (!data) return;
    var msgs = [];
    if (data.error) {
      msgs.push(data.stale && data.fetched_at
        ? '구글 캘린더를 지금 읽지 못해 ' + data.fetched_at.slice(11) + '에 받아 둔 일정을 보여 드려요.'
        : data.error);
    }
    (data.notes || []).forEach(function (n) { msgs.push(n); });
    showAlert(msgs.join(' '));
  }

  function renderFoot() {
    var f = $('scFoot');
    if (!data || data.off) { f.innerHTML = ''; return; }
    f.innerHTML = '구글 캘린더 ‘아이티글로벌 일정공유’에서 5분마다 새로 받아요.' +
      (data.fetched_at ? ' 지금 보이는 일정은 ' + esc(data.fetched_at.slice(11)) + ' 기준이에요.' : '') +
      ' <button type="button" class="btn btn-link btn-sm gw-sc-refresh" id="scRefresh">지금 새로 받기</button>';
    $('scRefresh').addEventListener('click', function () { load(true); });
  }

  // ── 왼쪽: 보이는 것·담당자 ───────────────────────────
  function renderSide() {
    if (!data) return;
    var r = range();
    var inRange = function (it) { return it.end >= iso(r.start) && it.start <= iso(r.end); };
    var n = {
      field: data.events.filter(inRange).length,
      leave: data.leave.filter(inRange).length,
      sat: data.sat_off.length
    };
    Array.prototype.forEach.call(document.querySelectorAll('[data-n]'), function (s) {
      var k = s.getAttribute('data-n');
      s.textContent = n[k] ? n[k] : '';
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-layer]'), function (c) {
      c.checked = !!state.layers[c.getAttribute('data-layer')];
    });
    var box = $('scOwners');
    var owners = data.owners || [];
    if (!owners.length) {
      box.innerHTML = '<p class="gw-sc-none">이 기간엔 현장 일정이 없어요.</p>';
    } else {
      box.innerHTML = owners.map(function (o) {
        var code = o.code || '-';
        var mine = o.code && o.code === data.me;
        var on = state.onlyMe && data.me ? o.code === data.me : state.hidden.indexOf(code) < 0;
        return '<label class="gw-sc-check gw-sc-owner"><input type="checkbox" class="form-check-input" data-owner="' + esc(code) + '"' + (on ? ' checked' : '') + '>' +
          '<span class="gw-sc-code' + (mine ? ' mine' : '') + '">' + esc(o.code || '기타') + '</span>' +
          '<span class="gw-sc-oname">' + esc(o.name || (o.code ? '' : '담당 모름')) + (mine ? ' <span class="gw-sc-me">나</span>' : '') + '</span>' +
          '<span class="gw-sc-n">' + o.count + '</span></label>';
      }).join('');
    }
    var onlyMe = state.onlyMe && !!data.me;
    $('scOwnersMe').hidden = !data.me || onlyMe;
    $('scOwnersAll').hidden = !state.hidden.length && !onlyMe;
    var off = (onlyMe ? 1 : state.hidden.length) + ['field', 'leave', 'sat'].filter(function (k) { return !state.layers[k]; }).length;
    var badge = $('scFilterN');
    badge.hidden = !off;
    badge.innerHTML = off ? ' ' + off + '<span class="visually-hidden">개 걸려 있음</span>' : '';
    $('scFilterBtn').classList.toggle('on', !!off);
  }

  // ── 작은 달력(왼쪽 위) — 날짜를 누르면 그 날로 ───────
  function renderMini() {
    var box = $('scMini');
    if (!box) return;
    if (!mini || state._miniFollow !== iso(state.cur)) {
      mini = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1);
      state._miniFollow = iso(state.cur);
    }
    var r = range();
    var rs = iso(r.start), re = iso(r.end);
    var first = mini, last = new Date(mini.getFullYear(), mini.getMonth() + 1, 0);
    var s = monday(first), e = addDays(monday(last), 6);
    var hol = holidayMap();
    var h = '<div class="gw-sc-mini-head"><span class="gw-sc-mini-t">' + mini.getFullYear() + '년 ' + (mini.getMonth() + 1) + '월</span>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="-1" aria-label="작은 달력 이전 달"><i class="fas fa-chevron-left" aria-hidden="true"></i></button>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="1" aria-label="작은 달력 다음 달"><i class="fas fa-chevron-right" aria-hidden="true"></i></button></div>' +
      '<div class="gw-sc-mini-grid" role="group" aria-label="날짜 고르기">';
    WD.forEach(function (w, i) { h += '<span class="gw-sc-mini-wd' + (i >= 5 ? ' we' : '') + '" aria-hidden="true">' + w + '</span>'; });
    for (var d = s; d <= e; d = addDays(d, 1)) {
      var di = iso(d);
      var cls = 'gw-sc-mini-d' + (d.getMonth() !== mini.getMonth() ? ' out' : '') + (di === todayIso ? ' today' : '') +
        (state.view === 'week' && di >= rs && di <= re ? ' inview' : '') + (hol[di] || d.getDay() === 0 ? ' red' : '');
      h += '<button type="button" class="' + cls + '" data-go="' + di + '" aria-label="' + esc(mdw(di)) + '로 가기"' +
        (di === todayIso ? ' aria-current="date"' : '') + '>' + d.getDate() + '</button>';
    }
    box.innerHTML = h + '</div>';
  }

  // ── 달 보기 — 구글처럼 여러 날 일정은 막대 하나, 칸이 넘치면 '+N개' ──
  function lanesFor(weeks) {
    if (isPhone()) return 3;
    var cal = $('scCal');
    var docTop = cal.getBoundingClientRect().top + window.scrollY;    // 문서 기준 — 내려 본 뒤 다시 그려도 줄 수가 같게
    var avail = window.innerHeight - docTop - 56;                     // 아래 안내 줄 자리
    var head = 30;                                                    // 요일 줄
    var weekH = Math.max(112, (avail - head) / weeks);
    // 화면 높이에 맞추되 최소 5줄 — 하루 일정이 많아 3줄이면 '+7개'가 너무 많았음(조금 내려 보더라도 더 보이게)
    return Math.max(5, Math.min(10, Math.floor((weekH - 30) / 24)));
  }

  function renderMonth() {
    var cal = $('scCal');
    var r = range();
    var list = items();
    var hol = holidayMap();
    var weeks = [];
    for (var w = r.start; w <= r.end; w = addDays(w, 7)) weeks.push(w);
    var L = lanesFor(weeks.length);
    var month = state.cur.getMonth();
    var h = '<div class="gw-sc-month" style="--sc-lanes:' + L + '">';
    h += '<div class="gw-sc-wdrow" aria-hidden="true">' + WD.map(function (x, i) { return '<div class="gw-sc-wd' + (i >= 5 ? ' we' : '') + '">' + x + '</div>'; }).join('') + '</div>';
    weeks.forEach(function (ws) {
      var we = addDays(ws, 6);
      var a = iso(ws), b = iso(we);
      // 이 주에 걸친 것 → 칸(열)·길이
      var segs = list.filter(function (it) { return it.end >= a && it.start <= b; }).map(function (it) {
        var s0 = it.start < a ? a : it.start, e0 = it.end > b ? b : it.end;
        return { it: it, col: diffDays(a, s0), span: diffDays(s0, e0) + 1, contL: it.start < a, contR: it.end > b };
      });
      // 줄 배정(앞 줄부터 빈 곳에)
      var occ = [];
      segs.forEach(function (sg) {
        for (var lane = 0; ; lane++) {
          occ[lane] = occ[lane] || [0, 0, 0, 0, 0, 0, 0];
          var free = true;
          for (var c = sg.col; c < sg.col + sg.span; c++) if (occ[lane][c]) { free = false; break; }
          if (free) {
            for (var c2 = sg.col; c2 < sg.col + sg.span; c2++) occ[lane][c2] = 1;
            sg.lane = lane;
            break;
          }
        }
      });
      var used = occ.length;
      var show = used > L ? L - 1 : L;           // 넘치면 마지막 줄은 '+N개' 자리
      var more = [0, 0, 0, 0, 0, 0, 0];
      segs.forEach(function (sg) {
        if (sg.lane >= show) for (var c = sg.col; c < sg.col + sg.span; c++) more[c]++;
      });
      h += '<div class="gw-sc-week">';     // 줄 높이는 CSS(--sc-lanes·--sc-lh) — 휴대폰은 낮게
      for (var i = 0; i < 7; i++) {
        var d = addDays(ws, i), di = iso(d);
        var hn = hol[di];
        var cnt = onDay(list, di).length;
        h += '<div class="gw-sc-day' + (i === 0 ? ' c0' : '') + (i >= 5 ? ' we' : '') + (d.getMonth() !== month ? ' out' : '') + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') +
          '" style="grid-column:' + (i + 1) + '">' +
          '<button type="button" class="gw-sc-dnum" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (cnt ? ', 일정 ' + cnt + '개 보기' : ', 일정 없음')) + '"' +
          (di === todayIso ? ' aria-current="date"' : '') + '><span>' + (d.getDate() === 1 ? (d.getMonth() + 1) + '월 1일' : d.getDate()) + '</span></button>' +
          (hn ? '<span class="gw-sc-hol" title="' + esc(hn) + '">' + esc(hn) + '</span>' : '') + '</div>';
      }
      segs.forEach(function (sg) {
        if (sg.lane >= show) return;
        // 막대·'+N개'는 Tab 으로 하나씩 돌지 않게(한 달이면 100개 넘음) — 키보드는 날짜 버튼 → 그날 목록 창
        h += '<button type="button" tabindex="-1" class="gw-sc-ev ' + sg.it.kind + (sg.contL ? ' cont-l' : '') + (sg.contR ? ' cont-r' : '') +
          (sg.it.ev && !sg.it.ev.all_day ? ' timed' : '') + '" style="grid-column:' + (sg.col + 1) + ' / span ' + sg.span + ';grid-row:' + (sg.lane + 2) + '"' +
          ' data-key="' + esc(itemKey(sg.it)) + '" aria-label="' + esc(itemAria(sg.it)) + '" title="' + esc(label(sg.it)) + '">' + itemHtml(sg.it) + '</button>';
      });
      for (var j = 0; j < 7; j++) {
        if (!more[j]) continue;
        var dj = iso(addDays(ws, j));
        h += '<button type="button" tabindex="-1" class="gw-sc-more" style="grid-column:' + (j + 1) + ';grid-row:' + (show + 2) + '" data-day="' + dj + '"' +
          ' aria-label="' + esc(mdw(dj) + ' 일정 ' + more[j] + '개 더 보기') + '">+' + more[j] + '개</button>';
      }
      h += '</div>';
    });
    h += '</div>' + emptyNote(list);
    cal.innerHTML = h;
  }

  function filtered() {
    return !!(state.q || state.hidden.length || state.onlyMe || !state.layers.field || !state.layers.leave || !state.layers.sat);
  }
  function emptyNote(list) {
    if (!data || list.length || !filtered()) return '';
    return '<p class="gw-sc-empty-note">조건에 맞는 일정이 없어요.' + (state.q ? ' ' + (state.view === 'week' ? '다른 주는' : '다른 달은') + ' ‹ ›로 넘겨 찾아요.' : '') +
      ' <button type="button" class="btn btn-link btn-sm p-0" data-reset>필터 풀기</button></p>';
  }
  // 찾기 — 지금 보이는 달·주 안에서만 찾는다는 것과 건수를 알려 줌
  function renderFound(list) {
    var f = $('scFound');
    if (!f) return;
    if (!state.q) { f.textContent = ''; f.hidden = true; return; }
    f.hidden = false;
    f.textContent = '이 ' + (state.view === 'week' ? '주' : '달') + '에서 ' + list.length + '건';
  }

  // ── 주 보기 — 제목을 자르지 않고 다 보여 줌(휴대폰은 날짜별 목록) ──
  function renderWeek() {
    var cal = $('scCal');
    var r = range();
    var list = items();
    var hol = holidayMap();
    var h = '<div class="gw-sc-weekview">';
    for (var i = 0; i < 7; i++) {
      var d = addDays(r.start, i), di = iso(d);
      var hn = hol[di];
      var todays = onDay(list, di);
      var lv = todays.filter(function (x) { return x.kind === 'leave'; });
      var sat = todays.filter(function (x) { return x.kind === 'sat'; });
      var evs = todays.filter(function (x) { return x.ev; });
      h += '<div role="group" class="gw-sc-wcol' + (i >= 5 ? ' we' : '') + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') + (todays.length ? '' : ' empty') + '" aria-label="' + esc(mdw(di)) + '">' +
        '<button type="button" class="gw-sc-whead" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + ' 일정 ' + todays.length + '개 보기') + '"' + (di === todayIso ? ' aria-current="date"' : '') + '>' +
        '<span class="gw-sc-wwd">' + WD[i] + '</span><span class="gw-sc-wnum">' + d.getDate() + '</span>' +
        (hn ? '<span class="gw-sc-hol">' + esc(hn) + '</span>' : '') +
        (evs.length ? '<span class="gw-sc-wcount">' + evs.length + '건</span>' : '') + '</button>' +
        '<div class="gw-sc-wbody">';
      if (lv.length) {
        h += '<div class="gw-sc-wleave">' + lv.map(function (x) {
          return '<button type="button" class="gw-sc-ev leave" data-key="' + esc(itemKey(x)) + '" aria-label="' + esc(itemAria(x)) + '">' + itemHtml(x) + '</button>';
        }).join('') + '</div>';
      }
      evs.forEach(function (x) {
        var multi = x.ev.start !== x.ev.end;
        h += '<button type="button" class="gw-sc-card ' + x.kind + '" data-key="' + esc(itemKey(x)) + '" aria-label="' + esc(itemAria(x)) + '">' +
          '<span class="gw-sc-card-t">' + evText(x.ev) + '</span>' +
          (multi ? '<span class="gw-sc-card-s">' + esc(shortMd(x.ev.start) + ' ~ ' + shortMd(x.ev.end) + ' · ' + (diffDays(di, x.ev.end) === 0 ? '마지막 날' : (diffDays(x.ev.start, di) + 1) + '일째')) + '</span>' : '') +
          (!x.ev.all_day && x.ev.time_end ? '<span class="gw-sc-card-s">' + esc(hm(x.ev.time) + ' ~ ' + hm(x.ev.time_end)) + '</span>' : '') +
          '</button>';
      });
      sat.forEach(function (x) {
        h += '<button type="button" class="gw-sc-ev sat" data-key="' + esc(itemKey(x)) + '" aria-label="' + esc(itemAria(x)) + '">' + itemHtml(x) + '</button>';
      });
      if (!todays.length) h += '<p class="gw-sc-wnone">일정 없음</p>';
      h += '</div></div>';
    }
    h += '</div>' + emptyNote(list);
    cal.innerHTML = h;
  }

  // ── [일정 만들기] — 구글 일정 만들기 화면을 날짜·참석자(일정공유·전 직원) 채워 엶 ──
  function createUrl(dayIso) {
    var c = (data && data.create) || {};
    var d = parse(dayIso);
    var u = (c.base || 'https://calendar.google.com/calendar/render?action=TEMPLATE') +
      '&dates=' + ymd(d) + '/' + ymd(addDays(d, 1));
    if (data && data.me) u += '&text=' + encodeURIComponent(data.me + ' ');
    if (c.add) u += '&add=' + encodeURIComponent(c.add).replace(/%40/g, '@').replace(/%2C/g, ',');
    return u;
  }
  function updateCreate() {
    var r = range();
    var t = todayIso >= iso(r.start) && todayIso <= iso(r.end) ? todayIso : iso(state.view === 'week' ? r.start : new Date(state.cur.getFullYear(), state.cur.getMonth(), 1));
    $('scCreate').href = createUrl(t);
  }

  // ── 오른쪽 창 ────────────────────────────────────────
  var drawer = $('scDrawer');
  var opener = null;
  var openedKey = '';      // 창에 연 일정(닫을 때 연 버튼이 다시 그려져 없어졌으면 같은 일정 버튼으로)
  function openDrawer(title, html) {
    $('scDrawerTitle').textContent = title;
    $('scDrawerBody').innerHTML = html;
    if (drawer.hidden) {
      var a = document.activeElement;
      opener = a && a !== document.body && !drawer.contains(a) ? a : null;
    }
    drawer.hidden = false;
    document.body.classList.add('gw-drawer-open');
    $('scDrawerTitle').focus({ preventScroll: true });
  }
  function closeDrawer() {
    drawer.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    var to = opener && document.contains(opener) ? opener : null;
    if (!to && openedKey) to = page.querySelector('[data-key="' + (window.CSS && CSS.escape ? CSS.escape(openedKey) : openedKey) + '"]');
    if (!to || to.offsetParent === null) { to = $('scTitle'); if (!to.hasAttribute('tabindex')) to.setAttribute('tabindex', '-1'); }
    try { to.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
    opener = null;
    openedKey = '';
  }
  drawer.addEventListener('click', function (e) {
    if (e.target.closest('[data-close]')) { closeDrawer(); return; }
    if (e.target.closest('[data-reset]')) { resetFilters(); closeDrawer(); return; }
    var b = e.target.closest('[data-back]');
    if (b) { openDay(b.getAttribute('data-back')); return; }
    var k = e.target.closest('[data-key]');
    if (k) openItem(k.getAttribute('data-key'), drawer.getAttribute('data-day'));
  });
  document.addEventListener('keydown', function (e) {
    if (drawer.hidden) return;
    if (e.key === 'Escape') { closeDrawer(); return; }
    if (e.key !== 'Tab') return;
    var panel = drawer.querySelector('.gw-drawer-panel');
    var f = Array.prototype.filter.call(panel.querySelectorAll('a[href], button:not([disabled]), [tabindex]:not([tabindex="-1"])'),
      function (x) { return x.offsetParent !== null; });
    if (!f.length) return;
    var first = f[0], last = f[f.length - 1], cur = document.activeElement;
    if (!panel.contains(cur)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (cur === first || cur === $('scDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
  });

  function findItem(key) {
    var all = items();
    for (var i = 0; i < all.length; i++) if (itemKey(all[i]) === key) return all[i];
    return null;
  }

  function spanText(s, e) {
    if (s === e) return mdw(s);
    return mdw(s) + ' ~ ' + mdw(e) + ' · ' + (diffDays(s, e) + 1) + '일';
  }

  function backBtn(fromDay) {
    return fromDay ? '<button type="button" class="btn btn-link btn-sm gw-sc-back" data-back="' + esc(fromDay) + '"><i class="fas fa-arrow-left me-1" aria-hidden="true"></i>' + esc(mdw(fromDay)) + ' 목록</button>' : '';
  }

  // 현장 일정 창 — hiddenByFilter: 홈에서 바로 열었는데 지금 필터에 걸려 달력엔 안 보이는 일정
  function openEvent(e, fromDay, hiddenByFilter) {
    var kind = e.owner && data && e.owner === data.me ? 'mine' : 'field';
    drawer.removeAttribute('data-day');
    openedKey = 'e:' + e.id;
    var h = backBtn(fromDay) +
      (hiddenByFilter ? '<p class="gw-sc-d-filter">필터 때문에 달력에는 안 보이는 일정이에요. <button type="button" class="btn btn-link btn-sm p-0" data-reset>필터 풀기</button></p>' : '') +
      '<div class="gw-sc-d-kind ' + kind + '">' + (kind === 'mine' ? '내 현장 일정' : '현장 일정') + '</div>' +
        '<p class="gw-sc-d-title">' + esc(e.title) + '</p>' +
        '<dl class="gw-dl gw-sc-dl">' +
        '<div><dt>날짜</dt><dd>' + esc(spanText(e.start, e.end)) + '</dd></div>' +
        (e.all_day ? '' : '<div><dt>시간</dt><dd>' + esc(hm(e.time) + (e.time_end ? ' ~ ' + hm(e.time_end) : '')) + '</dd></div>') +
        '<div><dt>담당</dt><dd>' + (e.owner ? '<span class="gw-sc-code' + (kind === 'mine' ? ' mine' : '') + '">' + esc(e.owner) + '</span> ' + esc(e.owner_name || '') : '알 수 없음') + '</dd></div>' +
        (e.place ? '<div><dt>장소</dt><dd>' + esc(e.place) + '</dd></div>' : '') +
        (e.desc ? '<div><dt>메모</dt><dd class="gw-sc-desc">' + esc(e.desc) + '</dd></div>' : '') +
        '</dl>' +
        (/^https:\/\/(www\.)?google\.com\/calendar\//.test(e.link || '') ? '<a class="btn btn-primary w-100 gw-sc-open" href="' + esc(e.link) + '" target="_blank" rel="noopener">구글 캘린더에서 열기<span class="visually-hidden"> (새 창)</span></a>' : '') +
        '<p class="gw-sc-d-note">고치거나 지울 때는 구글 캘린더에서 해요. 바꾼 내용은 5분 안에 여기에도 보여요.</p>';
    openDrawer('일정', h);
  }

  function openItem(key, fromDay) {
    var it = findItem(key);
    if (!it) return;
    if (it.ev) { openEvent(it.ev, fromDay, false); return; }
    drawer.removeAttribute('data-day');
    openedKey = key;
    var h = backBtn(fromDay);
    if (it.lv) {
      var l = it.lv;
      h += '<div class="gw-sc-d-kind leave">휴가</div>' +
        '<p class="gw-sc-d-title">' + esc(l.name) + ' ' + esc(l.what) + '</p>' +
        '<dl class="gw-dl gw-sc-dl"><div><dt>날짜</dt><dd>' + esc(spanText(l.start, l.end)) + '</dd></div></dl>' +
        '<p class="gw-sc-d-note">승인된 휴가만 보여요. 휴가 신청·취소는 <a href="/leave">내 휴가</a>에서 해요.</p>';
      openDrawer('휴가', h);
    } else {
      h += '<div class="gw-sc-d-kind sat">토요 휴무</div>' +
        '<p class="gw-sc-d-title">' + esc(mdw(it.sat.day)) + '</p>' +
        '<p>' + esc(it.sat.names.join(', ')) + '</p>' +
        '<a class="gw-home-more" href="/leave/saturday?month=' + esc(it.sat.day.slice(0, 7)) + '">스케줄 근무표 보기</a>';
      openDrawer('토요 휴무', h);
    }
  }

  function openDay(di) {
    var todays = onDay(items(), di);
    var hn = holidayMap()[di];
    var evs = todays.filter(function (x) { return x.ev; });
    var lv = todays.filter(function (x) { return x.kind === 'leave'; });
    var sat = todays.filter(function (x) { return x.kind === 'sat'; });
    var h = hn ? '<p class="gw-sc-d-hol">' + esc(hn) + '</p>' : '';
    if (evs.length) {
      h += '<h3 class="gw-sc-d-sec">현장 일정 <span>' + evs.length + '</span></h3><ul class="gw-sc-dlist">' + evs.map(function (x) {
        var multi = x.ev.start !== x.ev.end;
        return '<li><button type="button" class="gw-sc-card ' + x.kind + '" data-key="' + esc(itemKey(x)) + '">' +
          '<span class="gw-sc-card-t">' + evText(x.ev) + '</span>' +
          (multi ? '<span class="gw-sc-card-s">' + esc(shortMd(x.ev.start) + ' ~ ' + shortMd(x.ev.end)) + '</span>' : '') + '</button></li>';
      }).join('') + '</ul>';
    }
    if (lv.length) {
      h += '<h3 class="gw-sc-d-sec">휴가 <span>' + lv.length + '</span></h3><ul class="gw-sc-dlist">' + lv.map(function (x) {
        return '<li><button type="button" class="gw-sc-card leave" data-key="' + esc(itemKey(x)) + '"><span class="gw-sc-card-t">' + itemHtml(x) + '</span></button></li>';
      }).join('') + '</ul>';
    }
    if (sat.length) {
      h += '<h3 class="gw-sc-d-sec">토요 휴무</h3><p class="mb-2">' + esc(sat[0].sat.names.join(', ')) + '</p>';
    }
    if (!todays.length) h += '<p class="gw-sc-none">' + (filtered() ? '조건에 맞는 일정이 없어요.' : '잡힌 일정이 없어요.') + '</p>';
    if (data && !data.off) {
      h += '<a class="btn btn-outline-secondary w-100 mt-3" href="' + esc(createUrl(di)) + '" target="_blank" rel="noopener"><i class="fas fa-plus me-1" aria-hidden="true"></i>이날 일정 만들기<span class="visually-hidden"> (구글 캘린더 새 창)</span></a>';
    }
    openDrawer(mdw(di), h);
    drawer.setAttribute('data-day', di);
  }

  // ── 누르기 ───────────────────────────────────────────
  $('scCal').addEventListener('click', function (e) {
    if (e.target.closest('[data-retry]')) { load(true); return; }
    if (e.target.closest('[data-reset]')) { resetFilters(); return; }
    var k = e.target.closest('[data-key]');
    if (k) { openItem(k.getAttribute('data-key')); return; }
    var d = e.target.closest('[data-day]');
    if (d) { openDay(d.getAttribute('data-day')); return; }
    // 달 보기 빈 칸(막대 사이)을 눌러도 그날 목록 — 구글처럼
    var cell = e.target.closest('.gw-sc-week');
    if (cell && state.view === 'month') {
      var rect = cell.getBoundingClientRect();
      var col = Math.min(6, Math.max(0, Math.floor((e.clientX - rect.left) / (rect.width / 7))));
      var btn = cell.querySelectorAll('.gw-sc-dnum')[col];
      if (btn) openDay(btn.getAttribute('data-day'));
    }
  });

  $('scMini').addEventListener('click', function (e) {
    var m = e.target.closest('[data-mini]');
    if (m) {
      mini = new Date(mini.getFullYear(), mini.getMonth() + Number(m.getAttribute('data-mini')), 1);
      renderMini();
      return;
    }
    var g = e.target.closest('[data-go]');
    if (g) { state.cur = parse(g.getAttribute('data-go')); load(); }
  });

  function move(n) {
    if (state.view === 'week') state.cur = addDays(state.cur, 7 * n);
    else {
      var t = new Date();
      var m = new Date(state.cur.getFullYear(), state.cur.getMonth() + n, 1);
      state.cur = m.getFullYear() === t.getFullYear() && m.getMonth() === t.getMonth() ? t : m;   // 그 뒤 [주]를 눌러도 오늘 주가 나오게
    }
    load();
  }
  $('scPrev').addEventListener('click', function () { move(-1); });
  $('scNext').addEventListener('click', function () { move(1); });
  $('scToday').addEventListener('click', function () { state.cur = new Date(); load(); });
  function setView(v) {
    if (v === state.view) return;
    state.view = v;
    savePref();
    load();
  }
  Array.prototype.forEach.call(document.querySelectorAll('.gw-seg-btn[data-view]'), function (b) {
    b.addEventListener('click', function () { setView(b.getAttribute('data-view')); });
  });

  $('scSide').addEventListener('change', function (e) {
    var t = e.target;
    if (t.hasAttribute('data-layer')) {
      state.layers[t.getAttribute('data-layer')] = t.checked;
    } else if (t.hasAttribute('data-owner')) {
      if (state.onlyMe && data) {      // [내 일정만]에서 하나를 바꾸면 '나만 켜진 상태'를 숨긴 목록으로 옮겨 이어 감
        state.hidden = (data.owners || []).map(function (o) { return o.code || '-'; }).filter(function (c) { return c !== data.me; });
        state.onlyMe = false;
      }
      var code = t.getAttribute('data-owner');
      state.hidden = state.hidden.filter(function (x) { return x !== code; });
      if (!t.checked) state.hidden.push(code);
    } else return;
    savePref();
    renderAll();
  });
  $('scOwnersAll').addEventListener('click', function () { state.hidden = []; state.onlyMe = false; savePref(); renderAll(); });
  $('scOwnersMe').addEventListener('click', function () {
    if (!data) return;
    state.onlyMe = true;
    state.layers.field = true;
    savePref();
    renderAll();
  });
  function resetFilters() {
    state.hidden = [];
    state.onlyMe = false;
    state.layers = { field: true, leave: true, sat: true };
    state.q = '';
    $('scSearch').value = '';
    savePref();
    renderAll();
  }

  var qTimer = null;
  $('scSearch').addEventListener('input', function () {
    clearTimeout(qTimer);
    var v = this.value;
    qTimer = setTimeout(function () { state.q = v.trim(); renderCal(); }, 120);
  });

  // 좁은 화면 — [필터]로 왼쪽 칸 열고 닫기
  $('scFilterBtn').addEventListener('click', function () {
    var open = this.getAttribute('aria-expanded') !== 'true';
    this.setAttribute('aria-expanded', open ? 'true' : 'false');
    page.classList.toggle('side-open', open);
  });

  // 단축키 — 구글 캘린더와 같게(T 오늘·M 달·W 주·←/→ 이전·다음). 입력 중·창 열림·조합 키는 무시
  document.addEventListener('keydown', function (e) {
    if (!drawer.hidden || e.ctrlKey || e.metaKey || e.altKey || e.repeat) return;
    var t = e.target;
    if (t && (t.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName))) return;
    if (t && t.closest && t.closest('#scMini, .gw-seg, #scSide')) return;   // 작은 달력·보기 버튼 위에선 화살표가 달을 넘기지 않게
    if (document.querySelector('.modal.show')) return;
    var k = e.key;
    if (k === 't' || k === 'T') { state.cur = new Date(); load(); }
    else if (k === 'm' || k === 'M') setView('month');
    else if (k === 'w' || k === 'W') setView('week');
    else if (k === 'ArrowLeft') move(-1);
    else if (k === 'ArrowRight') move(1);
    else return;
    e.preventDefault();
  });

  // 창 크기가 바뀌면 달 보기 줄 수를 다시 셈
  var rz = null;
  window.addEventListener('resize', function () {
    clearTimeout(rz);
    rz = setTimeout(function () {      // 휴대폰 주소창이 숨고 나와도 resize — 줄 수가 바뀔 때만 다시 그림
      if (!data || state.view !== 'month') return;
      var m = $('scCal').querySelector('.gw-sc-month');
      var weeks = $('scCal').querySelectorAll('.gw-sc-week').length;
      if (!m || String(lanesFor(weeks)) !== m.style.getPropertyValue('--sc-lanes').trim()) renderMonth();
    }, 150);
  });

  load();
})();
