/* 그룹웨어 「방문 일정」(12-05 부장님 — 공사·방문·입찰은 따로 보는 캘린더).
 * 틀·모양은 공사 일정(gw-schedule.js)과 같은 부품·같은 id·같은 CSS. 여기는 보기만 — 방문 날짜·담당 고치기는
 * 리드 화면·영업 > 방문 배정에서. 방문 코스는 사람(같이 가는 사람들)마다 하루 한 줄, 휴가·스케줄 휴무를 함께 보여
 * 누가 쉬는지 같이 본다. 위쪽 '날짜 확인 필요'는 달력에 놓이지 않는 방문(날짜를 못 읽음·앞뒤 바뀜·지났는데 처리 안 됨). */
(function () {
  'use strict';

  var page = document.getElementById('scPage');
  if (!page) return;

  var WD = ['일', '월', '화', '수', '목', '금', '토'];
  var PREF_KEY = 'gw.visitsched.v1';
  var LAYERS = ['visit', 'none', 'leave', 'sat'];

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
  function weekStart(d) { return addDays(d, -d.getDay()); }
  function weCls(dow) { return dow === 0 ? ' we sun' : dow === 6 ? ' we sat' : ''; }
  function diffDays(a, b) { return Math.round((parse(b) - parse(a)) / 86400000); }
  function md(s) { var d = parse(s); return (d.getMonth() + 1) + '월 ' + d.getDate() + '일'; }
  function mdw(s) { var d = parse(s); return md(s) + '(' + WD[d.getDay()] + ')'; }
  function isPhone() { return window.matchMedia('(max-width: 767.98px)').matches; }
  function norm(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }

  // ── 상태 ─────────────────────────────────────────────
  var todayIso = iso(new Date());
  var pref = loadPref();
  var url = new URL(location.href);
  var state = {
    view: url.searchParams.get('view') || pref.view || (isPhone() ? 'week' : 'month'),
    cur: url.searchParams.get('date') ? parse(url.searchParams.get('date')) : new Date(),
    layers: Object.assign({ visit: true, none: true, leave: true, sat: true }, pref.layers || {}),
    hidden: pref.hidden || [],          // 숨긴 담당자 — 새 담당자는 기본으로 보이게 '숨긴 것'을 기억
    onlyMe: !!pref.onlyMe,
    q: ''
  };
  if (state.view !== 'month' && state.view !== 'week') state.view = 'month';
  if (isNaN(state.cur)) state.cur = new Date();
  var data = null;
  var seq = 0;
  var mini = null;
  var checkOpen = false;

  function loadPref() {
    try { return JSON.parse(localStorage.getItem(PREF_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function savePref() {
    try { localStorage.setItem(PREF_KEY, JSON.stringify({ view: state.view, layers: state.layers, hidden: state.hidden, onlyMe: state.onlyMe })); }
    catch (e) { /* 저장 못 해도 화면은 그대로 */ }
  }

  function range() {
    if (state.view === 'week') { var a = weekStart(state.cur); return { start: a, end: addDays(a, 6) }; }
    var first = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1);
    var last = new Date(state.cur.getFullYear(), state.cur.getMonth() + 1, 0);
    return { start: weekStart(first), end: addDays(weekStart(last), 6) };
  }

  // ── 불러오기 ─────────────────────────────────────────
  // 실패를 '방문 없음'으로 보이지 않게 — 로그인 끝남·연결 끊김·서버 실패는 달력 자리에 까닭과 [다시 불러오기]
  var FAIL_MSG = '방문 일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.';
  var LISTS = ['courses', 'leave', 'holidays', 'sat_off', 'people', 'checks', 'failed_days', 'notes'];
  function oops(msg) { var e = new Error(msg); e.own = true; return e; }   // 우리 문구 — 나머지(그리기 중 오류)는 일반 문구로
  function api(u, lists) {
    lists = lists || LISTS;
    return fetch(u, { credentials: 'same-origin' }).catch(function () {
      throw oops('연결이 끊겼어요. 잠시 뒤 다시 열어 주세요.');
    }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) {
        throw oops('로그인이 끝났어요. 새로 고친 뒤 다시 열어 주세요.');
      }
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (!r.ok || j.success === false) throw oops(j.message || FAIL_MSG);
        // 모양이 틀린 응답을 빈 달력('방문 0')으로 그리지 않게 — 목록 칸은 모두 있어야 함
        if (lists.some(function (k) { return !Array.isArray(j[k]); })) throw oops(FAIL_MSG);
        return j;
      });
    });
  }

  var loadingTimer = 0, loadedAt = 0, quietFails = 0, refreshNote = '';
  var busy = false;   // 화면을 바꾸는 불러오기가 도는 중 — 저절로 새로 고침이 끼어 그 응답을 버리지 않게
  function load(quiet) {
    if (quiet && busy) return;
    if (!quiet) busy = true;
    var r = range();
    var my = ++seq;
    var cal = $('scCal');
    if (!quiet) {
      clearTimeout(loadingTimer);
      loadingTimer = setTimeout(function () { if (my === seq) cal.classList.add('is-loading'); }, 250);
      cal.setAttribute('aria-busy', 'true');
      renderTitle();
      syncUrl();
    }
    api('/api/schedule/visits?start=' + iso(r.start) + '&end=' + iso(r.end)).then(function (j) {
      if (my !== seq) return;          // 빨리 넘기면 늦게 온 앞 화면 자료가 지금 화면을 덮지 않게
      if (!quiet) busy = false;
      if (quiet && !refreshOk()) return;
      quietFails = 0;
      refreshNote = '';
      loadedAt = Date.now();
      data = j;
      clearTimeout(loadingTimer);
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      renderAll();
    }).catch(function (e) {
      if (my !== seq) return;
      if (!quiet) busy = false;
      if (!e || !e.own) { if (window.console) console.error('[방문 일정]', e); e = oops(FAIL_MSG); }
      if (quiet && data && data.start === iso(r.start)) {   // 저절로 새로 고침 실패 — 보던 달력은 두고, 두 번 넘으면 한 줄
        if (++quietFails >= 2) {
          var at = new Date(loadedAt);
          refreshNote = '방문 일정을 새로 불러오지 못했어요. 지금 보이는 건 ' + at.getHours() + ':' + pad(at.getMinutes()) + '에 받은 일정이에요.';
          renderAlert();
        }
        return;
      }
      clearTimeout(loadingTimer);
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      page.classList.remove('sc-booting');
      data = null;
      showAlert('');
      renderCheck();
      Array.prototype.forEach.call(document.querySelectorAll('[data-n], #scOwners .gw-sc-n'), function (s) { s.textContent = ''; });
      $('scOwners').innerHTML = '';
      cal.innerHTML = '<div class="gw-empty" role="alert">' + esc(e.message) +
        ' <button type="button" class="btn btn-link btn-sm gw-sc-retry" data-retry>다시 불러오기</button></div>';
    });
  }

  function syncUrl() {
    if (!history.replaceState) return;
    var u = new URL(location.href);
    u.searchParams.set('view', state.view);
    u.searchParams.set('date', iso(state.cur));
    history.replaceState({}, '', u);
  }

  // ── 달력에 놓을 것 ───────────────────────────────────
  function names() {
    var m = {};
    ((data && data.people) || []).forEach(function (p) { if (p.code) m[p.code] = p.name || ''; });
    return m;
  }
  function isMine(c) { return !!(data && data.me && c.members.indexOf(data.me) >= 0); }
  function courseVisible(c) {
    if (!c.members.length) return state.layers.none;
    if (!state.layers.visit) return false;
    if (state.onlyMe && data.me) return isMine(c);
    return c.members.some(function (m) { return state.hidden.indexOf(m) < 0; });
  }
  function courseText(c) {
    var nm = names();
    return c.members.map(function (m) { return m + ' ' + (nm[m] || ''); }).join(' ') + ' ' +
      c.sites.map(function (s) { return [s.lead_no, s.place, s.addr, s.cat, s.platform, s.text, s.contact].join(' '); }).join(' ');
  }
  function items() {
    if (!data) return [];
    var q = norm(state.q), out = [];
    data.courses.forEach(function (c, i) {
      if (!courseVisible(c)) return;
      if (q && norm(courseText(c)).indexOf(q) < 0) return;
      out.push({ kind: !c.members.length ? 'vnone' : isMine(c) ? 'mine' : 'visit', start: c.day, end: c.day, c: c, key: 'c:' + i });
    });
    if (state.layers.leave) data.leave.forEach(function (l) {
      if (q && norm(l.name + ' ' + l.what).indexOf(q) < 0) return;
      out.push({ kind: 'leave', start: l.start, end: l.end, lv: l, key: 'l:' + l.id });
    });
    if (state.layers.sat) data.sat_off.forEach(function (s) {
      if (q && norm(s.names.join(' ')).indexOf(q) < 0) return;
      out.push({ kind: 'sat', start: s.day, end: s.day, sat: s, key: 's:' + s.day });
    });
    // 토요 스케줄 휴무 → 휴가 → 내 코스 → 다른 코스 → 배정 전(그날 맨 아래). 줄은 먼저 놓인 막대부터 차지
    var G = { sat: 0, leave: 1, mine: 2, visit: 3, vnone: 4 };
    out.sort(function (a, b) {
      return (G[a.kind] - G[b.kind]) || (a.start < b.start ? -1 : a.start > b.start ? 1 : 0) ||
        (diffDays(b.start, b.end) - diffDays(a.start, a.end)) || (label(a) < label(b) ? -1 : label(a) > label(b) ? 1 : 0);
    });
    return out;
  }
  function onDay(list, di) { return list.filter(function (it) { return it.start <= di && di <= it.end; }); }
  var SAT_WORD = '스케줄 휴무';
  function satWho(s) { return s.full ? '전체' : s.names.join(', '); }
  function doneAll(c) { return c.sites.length && c.sites.every(function (s) { return s.done; }); }
  function label(it) {
    if (it.c) return (it.c.members.join('·') || '배정 전') + ' ' + it.c.sites.length + '곳';
    if (it.lv) return it.lv.name + ' ' + it.lv.what;
    return satWho(it.sat) + ' ' + SAT_WORD;
  }
  function firstPlace(c) {
    var p = c.sites.map(function (s) { return s.place || ''; }).filter(Boolean);
    if (!p.length) return '';
    var uniq = p.filter(function (x, i) { return p.indexOf(x) === i; });
    return uniq[0] + (uniq.length > 1 ? ' 외' : '');
  }
  function itemHtml(it) {
    if (it.c) {
      var c = it.c;
      var head = c.members.length ? '<b>' + esc(c.members.join('·')) + '</b>' : '<b>배정 전</b>';
      return (doneAll(c) ? '<i class="fas fa-circle-check gw-vs-done-i" aria-hidden="true"></i> ' : '<i class="fas fa-location-dot" aria-hidden="true"></i> ') +
        head + ' <span class="gw-vs-cnt">' + c.sites.length + '곳</span>' + (firstPlace(c) ? ' ' + esc(firstPlace(c)) : '');
    }
    if (it.lv) return '<i class="fas fa-umbrella-beach" aria-hidden="true"></i> <b>' + esc(it.lv.name) + '</b> ' + esc(it.lv.what);
    return '<i class="fas fa-calendar-check" aria-hidden="true"></i> <b>' + esc(satWho(it.sat)) + '</b> ' + SAT_WORD +
      (it.sat.full && it.sat.note ? ' ' + esc('(' + it.sat.note + ')') : '');
  }
  var STATE_WORD = { confirmed: '확정', sheet: '시트 담당자 기준', none: '배정 전' };
  function itemAria(it) {
    if (it.c) {
      var c = it.c, nm = names();
      var who = c.members.length ? c.members.map(function (m) { return nm[m] || m; }).join(', ') + ' 방문' : '배정 전 방문';
      return who + ' ' + c.sites.length + '곳, ' + md(c.day) + ', ' + STATE_WORD[c.state] + (isMine(c) ? ', 내 코스' : '') + (doneAll(c) ? ', 모두 다녀옴' : '');
    }
    if (it.lv) return '휴가 ' + it.lv.name + ' ' + it.lv.what + ', ' + (it.lv.start === it.lv.end ? md(it.lv.start) : md(it.lv.start) + '부터 ' + md(it.lv.end) + '까지');
    return (it.sat.full ? '전체 ' + SAT_WORD : SAT_WORD + ' ' + it.sat.names.join(', ')) + ', ' + md(it.sat.day);
  }
  function holidayMap() {
    var m = {};
    (data ? data.holidays : []).forEach(function (h) { m[h.day] = h.name; });
    return m;
  }
  function failedMap() {
    var m = {};
    ((data && data.failed_days) || []).forEach(function (d) { m[d] = true; });
    return m;
  }

  // ── 그리기 ───────────────────────────────────────────
  function renderTitle() {
    var r = range(), t;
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

  var FOCUS_ATTRS = ['data-owner', 'data-layer', 'data-go', 'data-day', 'data-key', 'id'];
  function focusMark() {
    var a = document.activeElement;
    if (!a || a === document.body || !page.contains(a)) return null;
    for (var i = 0; i < FOCUS_ATTRS.length; i++) { var v = a.getAttribute(FOCUS_ATTRS[i]); if (v) return { attr: FOCUS_ATTRS[i], v: v }; }
    return null;
  }
  function focusBack(m) {
    if (!m) return;
    var el = page.querySelector('[' + m.attr + '="' + (window.CSS && CSS.escape ? CSS.escape(m.v) : m.v) + '"]');
    if (el) try { el.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
  }

  function renderCal() {
    if (!data) return;
    if (state.view === 'week') renderWeek(); else renderMonth();
    var f = $('scFound');
    if (!state.q) { f.textContent = ''; f.hidden = true; }
    else { f.hidden = false; f.textContent = '이 ' + (state.view === 'week' ? '주' : '달') + '에서 ' + items().filter(function (x) { return x.c; }).length + '건'; }
  }
  function renderAll() {
    if (!data) return;
    page.classList.remove('sc-booting');
    var fm = focusMark();
    todayIso = iso(new Date());
    renderTitle();
    renderAlert();
    renderCheck();
    renderSide();
    renderMini();
    renderCal();
    focusBack(fm);
  }

  function showAlert(msg) { var a = $('scAlert'); a.textContent = msg || ''; a.hidden = !msg; }
  function renderAlert() {
    if (!data) return;
    var msgs = [];
    if (refreshNote) msgs.push(refreshNote);
    (data.notes || []).forEach(function (n) { msgs.push(n); });
    showAlert(msgs.join(' '));
  }

  // ── 날짜 확인 필요 — 달력에 놓이지 않는 방문(16시 캔버스 점검의 시트 자료 검사를 화면으로, 12-05) ──
  var CHECK_HEAD = { unread: '날짜를 못 읽음', reversed: '끝 날짜가 앞', past: '지났는데 처리 안 됨' };
  function renderCheck() {
    var box = $('vsCheck');
    if (!data) { box.hidden = true; box.innerHTML = ''; return; }
    if (!data.checks_ok) {
      box.hidden = false;
      box.className = 'gw-vs-check is-fail';
      box.innerHTML = '<p class="gw-vs-check-row" role="status"><i class="fas fa-triangle-exclamation" aria-hidden="true"></i>' +
        '날짜를 확인해야 할 방문을 찾지 못했어요. 잠시 뒤 새로 고쳐 주세요.</p>';
      return;
    }
    var list = data.checks || [];
    box.hidden = !list.length;
    if (!list.length) { box.innerHTML = ''; return; }
    box.className = 'gw-vs-check';
    var by = {};
    list.forEach(function (x) { by[x.kind] = (by[x.kind] || 0) + 1; });
    var sum = ['unread', 'reversed', 'past'].filter(function (k) { return by[k]; }).map(function (k) { return CHECK_HEAD[k] + ' ' + by[k]; }).join(' · ');
    box.innerHTML = '<div class="gw-vs-check-row">' +
      '<button type="button" class="gw-vs-check-btn" id="vsCheckBtn" aria-expanded="' + checkOpen + '" aria-controls="vsCheckList">' +
      '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i>날짜 확인 필요 <b>' + list.length + '건</b>' +
      '<i class="fas fa-chevron-down gw-vs-check-chev" aria-hidden="true"></i></button>' +
      '<span class="gw-vs-check-sum">' + esc(sum) + '</span>' +
      '<span class="gw-vs-check-help">달력에 놓이지 않는 방문이에요. 리드 화면에서 방문 날짜나 상태를 고쳐 주세요.</span></div>' +
      '<ul class="gw-vs-check-list" id="vsCheckList"' + (checkOpen ? '' : ' hidden') + '>' + list.map(function (x) {
        return '<li><a class="gw-vs-check-no" href="/leads?search=' + encodeURIComponent(x.lead_no) + '">' + esc(x.lead_no) + '</a>' +
          '<span class="gw-vs-check-k ' + esc(x.kind) + '">' + esc(CHECK_HEAD[x.kind]) + '</span>' +
          '<span class="gw-vs-check-d">' + esc(x.date ? '방문 날짜 ' + x.date : '방문 날짜 빈칸') + '</span>' +
          '<span class="gw-vs-check-n">' + esc([x.name, x.who].filter(Boolean).join(' · ')) + '</span></li>';
      }).join('') + '</ul>';
  }
  $('vsCheck').addEventListener('click', function (e) {
    var b = e.target.closest('#vsCheckBtn');
    if (!b) return;
    checkOpen = b.getAttribute('aria-expanded') !== 'true';
    b.setAttribute('aria-expanded', String(checkOpen));
    $('vsCheckList').hidden = !checkOpen;
  });

  // ── 왼쪽: 달력에 표시·담당자 ───────────────────────────
  function owners() {
    var me = data.me;
    return (data.people || []).filter(function (p) { return p.code; }).slice().sort(function (a, b) {
      var k = function (o) { return [o.code === me ? 0 : 1, o.name || o.code]; };
      var x = k(a), y = k(b);
      return x[0] - y[0] || x[1].localeCompare(y[1], 'ko');
    });
  }
  function renderSide() {
    if (!data) return;
    var n = {
      visit: data.courses.filter(function (c) { return c.members.length; }).length,
      none: data.courses.filter(function (c) { return !c.members.length; }).reduce(function (s, c) { return s + c.sites.length; }, 0),
      leave: data.leave.length,
      sat: data.sat_off.length
    };
    Array.prototype.forEach.call(document.querySelectorAll('[data-n]'), function (s) { var k = s.getAttribute('data-n'); s.textContent = n[k] ? n[k] : ''; });
    Array.prototype.forEach.call(document.querySelectorAll('[data-layer]'), function (c) { c.checked = !!state.layers[c.getAttribute('data-layer')]; });
    var list = owners(), box = $('scOwners');
    if (!list.length) box.innerHTML = '<p class="gw-sc-none">이 기간엔 방문 코스가 없어요.</p>';
    else box.innerHTML = list.map(function (o) {
      var mine = o.code === data.me;
      var on = state.onlyMe && data.me ? mine : state.hidden.indexOf(o.code) < 0;
      return '<label class="gw-sc-check gw-sc-owner' + (o.count ? '' : ' zero') + '"><input type="checkbox" class="form-check-input" data-owner="' + esc(o.code) + '"' + (on ? ' checked' : '') + '>' +
        '<span class="gw-sc-code' + (mine ? ' mine' : '') + '">' + esc(o.code) + '</span>' +
        '<span class="gw-sc-oname">' + esc(o.name) + (mine ? ' <span class="gw-sc-me">나</span>' : '') + '</span>' +
        '<span class="gw-sc-n">' + (o.count || 0) + '</span></label>';
    }).join('');
    var onlyMe = state.onlyMe && !!data.me;
    $('scOwnersMe').hidden = !data.me || onlyMe;
    var allOn = !onlyMe && list.every(function (o) { return state.hidden.indexOf(o.code) < 0; });
    $('scOwnersAll').hidden = !list.length;
    $('scOwnersAll').textContent = allOn ? '모두 해제' : '모두 선택';
    var off = (onlyMe ? 1 : state.hidden.length) + LAYERS.filter(function (k) { return !state.layers[k]; }).length;
    var badge = $('scFilterN');
    badge.hidden = !off;
    badge.innerHTML = off ? ' ' + off + '<span class="visually-hidden">개 걸려 있음</span>' : '';
    $('scFilterBtn').classList.toggle('on', !!off);
  }

  function renderMini() {
    var box = $('scMini');
    if (!box) return;
    if (!mini || state._miniFollow !== iso(state.cur)) { mini = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1); state._miniFollow = iso(state.cur); }
    var r = range(), rs = iso(r.start), re = iso(r.end);
    var last = new Date(mini.getFullYear(), mini.getMonth() + 1, 0);
    var s = weekStart(mini), e = addDays(weekStart(last), 6), hol = holidayMap();
    var h = '<div class="gw-sc-mini-head"><span class="gw-sc-mini-t">' + mini.getFullYear() + '년 ' + (mini.getMonth() + 1) + '월</span>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="-1" aria-label="작은 달력 이전 달"><i class="fas fa-chevron-left" aria-hidden="true"></i></button>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="1" aria-label="작은 달력 다음 달"><i class="fas fa-chevron-right" aria-hidden="true"></i></button></div>' +
      '<div class="gw-sc-mini-grid" role="group" aria-label="날짜 고르기">';
    WD.forEach(function (w, i) { h += '<span class="gw-sc-mini-wd' + weCls(i) + '" aria-hidden="true">' + w + '</span>'; });
    for (var d = s; d <= e; d = addDays(d, 1)) {
      var di = iso(d);
      var cls = 'gw-sc-mini-d' + (d.getMonth() !== mini.getMonth() ? ' out' : '') + (di === todayIso ? ' today' : '') +
        (state.view === 'week' && di >= rs && di <= re ? ' inview' : '') + (hol[di] || d.getDay() === 0 ? ' red' : d.getDay() === 6 ? ' blue' : '');
      h += '<button type="button" class="' + cls + '" data-go="' + di + '" aria-label="' + esc(mdw(di)) + '로 가기"' + (di === todayIso ? ' aria-current="date"' : '') + '>' + d.getDate() + '</button>';
    }
    box.innerHTML = h + '</div>';
  }

  // ── 달 보기 — 공사 일정과 같은 줄 계산(막대 26px 기준, 넘치면 '+N개') ──
  function weekHeight(weeks) {
    var cal = $('scCal');
    var docTop = cal.getBoundingClientRect().top + window.scrollY;
    return Math.max(112, Math.floor((window.innerHeight - docTop - 16 - 30) / weeks) - 1);
  }
  var LANE_MAX = 26, WEEK_FIXED = 48;
  function lanesFor(weeks) { return isPhone() ? 3 : Math.max(3, Math.min(10, Math.floor((weekHeight(weeks) - WEEK_FIXED) / LANE_MAX))); }
  function laneHeight(weeks) { return Math.max(LANE_MAX, Math.min(34, Math.floor((weekHeight(weeks) - WEEK_FIXED) / lanesFor(weeks)))); }
  function monthStyle(weeks) {
    if (isPhone()) return '--sc-lanes:3';
    return '--sc-lanes:' + lanesFor(weeks) + ';--sc-lh:' + laneHeight(weeks) + 'px;--sc-week-h:' + weekHeight(weeks) + 'px';
  }
  function dayCount(list, di) {
    return onDay(list, di).filter(function (x) { return x.c; }).reduce(function (s, x) { return s + x.c.sites.length; }, 0);
  }
  function renderMonth() {
    var cal = $('scCal'), r = range(), list = items(), hol = holidayMap(), fail = failedMap();
    var weeks = [];
    for (var w = r.start; w <= r.end; w = addDays(w, 7)) weeks.push(w);
    var L = lanesFor(weeks.length), month = state.cur.getMonth();
    var h = '<div class="gw-sc-month" style="' + monthStyle(weeks.length) + '">';
    h += '<div class="gw-sc-wdrow" aria-hidden="true">' + WD.map(function (x, i) { return '<div class="gw-sc-wd' + weCls(i) + '">' + x + '</div>'; }).join('') + '</div>';
    weeks.forEach(function (ws) {
      var a = iso(ws), b = iso(addDays(ws, 6));
      var segs = list.filter(function (it) { return it.end >= a && it.start <= b; }).map(function (it) {
        var s0 = it.start < a ? a : it.start, e0 = it.end > b ? b : it.end;
        return { it: it, col: diffDays(a, s0), span: diffDays(s0, e0) + 1, contL: it.start < a, contR: it.end > b };
      });
      var occ = [];
      segs.forEach(function (sg) {
        for (var lane = 0; ; lane++) {
          occ[lane] = occ[lane] || [0, 0, 0, 0, 0, 0, 0];
          var free = true;
          for (var c = sg.col; c < sg.col + sg.span; c++) if (occ[lane][c]) { free = false; break; }
          if (free) { for (var c2 = sg.col; c2 < sg.col + sg.span; c2++) occ[lane][c2] = 1; sg.lane = lane; break; }
        }
      });
      var more = [0, 0, 0, 0, 0, 0, 0];
      segs.forEach(function (sg) { if (sg.lane >= L) for (var c = sg.col; c < sg.col + sg.span; c++) more[c]++; });
      h += '<div class="gw-sc-week">';
      for (var i = 0; i < 7; i++) {
        var d = addDays(ws, i), di = iso(d), hn = hol[di], vn = dayCount(list, di);
        h += '<div class="gw-sc-day' + (i === 0 ? ' c0' : '') + weCls(d.getDay()) + (d.getMonth() !== month ? ' out' : '') + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') +
          '" style="grid-column:' + (i + 1) + '">' +
          '<button type="button" class="gw-sc-dnum" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (fail[di] ? ', 방문을 불러오지 못함' : vn ? ', 방문 ' + vn + '곳 보기' : ', 방문 없음')) + '"' +
          (di === todayIso ? ' aria-current="date"' : '') + '><span>' + (d.getDate() === 1 ? (d.getMonth() + 1) + '월 1일' : d.getDate()) + '</span></button>' +
          (hn ? '<span class="gw-sc-hol" title="' + esc(hn) + '">' + esc(hn) + '</span>' : '') +
          (fail[di] ? '<span class="gw-vs-fail">불러오지 못함</span>' : vn ? '<span class="gw-vs-daysum" aria-hidden="true">' + vn + '곳</span>' : '') + '</div>';
      }
      segs.forEach(function (sg) {
        if (sg.lane >= L) return;
        h += '<button type="button" tabindex="-1" class="gw-sc-ev ' + sg.it.kind + (sg.contL ? ' cont-l' : '') + (sg.contR ? ' cont-r' : '') +
          '" style="grid-column:' + (sg.col + 1) + ' / span ' + sg.span + ';grid-row:' + (sg.lane + 2) + '"' +
          ' data-key="' + esc(sg.it.key) + '" aria-label="' + esc(itemAria(sg.it)) + '" title="' + esc(label(sg.it)) + '">' + itemHtml(sg.it) + '</button>';
      });
      for (var j = 0; j < 7; j++) {
        if (!more[j]) continue;
        var dj = iso(addDays(ws, j));
        h += '<button type="button" tabindex="-1" class="gw-sc-more" style="grid-column:' + (j + 1) + ';grid-row:' + (L + 2) + '" data-day="' + dj + '"' +
          ' aria-label="' + esc(mdw(dj) + ' ' + more[j] + '개 더 보기') + '">+' + more[j] + '개</button>';
      }
      h += '</div>';
    });
    cal.innerHTML = h + '</div>' + emptyNote(list);
  }

  function filtered() {
    return !!(state.q || state.hidden.length || state.onlyMe || LAYERS.some(function (k) { return !state.layers[k]; }));
  }
  function emptyNote(list) {
    if (!data || list.length || !filtered()) return '';
    return '<p class="gw-sc-empty-note">조건에 맞는 방문이 없어요. <button type="button" class="btn btn-link btn-sm p-0" data-reset>필터 풀기</button></p>';
  }

  // ── 주 보기 — 코스 카드에 현장을 다 적음(휴대폰은 날짜별 목록) ──
  function siteLine(s, i) {
    return '<span class="gw-vs-site' + (s.done ? ' done' : '') + '"><span class="gw-vs-num" aria-hidden="true">' + (i + 1) + '</span>' +
      esc(s.place || s.addr || s.lead_no) + (s.cat ? ' <span class="gw-vs-cat">' + esc(s.cat.replace(/ 방문$/, '')) + '</span>' : '') +
      (s.done ? ' <i class="fas fa-circle-check gw-vs-done-i" aria-label="다녀옴"></i>' : '') + '</span>';
  }
  function renderWeek() {
    var cal = $('scCal'), r = range(), list = items(), hol = holidayMap(), fail = failedMap();
    var h = '<div class="gw-sc-weekview">';
    for (var i = 0; i < 7; i++) {
      var d = addDays(r.start, i), di = iso(d), hn = hol[di];
      var todays = onDay(list, di);
      var lv = todays.filter(function (x) { return x.lv; }), sat = todays.filter(function (x) { return x.sat; }), cs = todays.filter(function (x) { return x.c; });
      var vn = dayCount(list, di);
      h += '<div role="group" class="gw-sc-wcol' + weCls(d.getDay()) + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') + (todays.length ? '' : ' empty') + '" aria-label="' + esc(mdw(di)) + '">' +
        '<button type="button" class="gw-sc-whead" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (vn ? ' 방문 ' + vn + '곳 보기' : ' 방문 없음')) + '"' + (di === todayIso ? ' aria-current="date"' : '') + '>' +
        '<span class="gw-sc-wwd">' + WD[i] + '</span><span class="gw-sc-wnum">' + d.getDate() + '</span>' +
        (hn ? '<span class="gw-sc-hol">' + esc(hn) + '</span>' : '') + (vn ? '<span class="gw-sc-wcount">방문 ' + vn + '곳</span>' : '') + '</button><div class="gw-sc-wbody">';
      if (fail[di]) h += '<p class="gw-vs-fail-note">이날 방문을 불러오지 못했어요.</p>';
      if (lv.length || sat.length) {
        h += '<div class="gw-sc-wleave">' + sat.concat(lv).map(function (x) {
          return '<button type="button" class="gw-sc-ev ' + x.kind + '" data-key="' + esc(x.key) + '" aria-label="' + esc(itemAria(x)) + '">' + itemHtml(x) + '</button>';
        }).join('') + '</div>';
      }
      cs.forEach(function (x) {
        h += '<button type="button" class="gw-sc-card ' + x.kind + '" data-key="' + esc(x.key) + '" aria-label="' + esc(itemAria(x)) + '">' +
          '<span class="gw-sc-card-t">' + itemHtml(x) + '</span>' +
          '<span class="gw-vs-sites">' + x.c.sites.map(siteLine).join('') + '</span></button>';
      });
      if (!todays.length && !fail[di]) h += '<p class="gw-sc-wnone">방문 없음</p>';
      h += '</div></div>';
    }
    cal.innerHTML = h + '</div>' + emptyNote(list);
  }

  // ── 오른쪽 창 ─────────────────────────────────────────
  var drawer = $('scDrawer'), opener = null;
  function openDrawer(title, html) {
    $('scDrawerTitle').textContent = title;
    $('scDrawerBody').innerHTML = html;
    if (drawer.hidden) { var a = document.activeElement; opener = a && a !== document.body && !drawer.contains(a) ? a : null; }
    drawer.hidden = false;
    document.body.classList.add('gw-drawer-open');
    $('scDrawerTitle').focus({ preventScroll: true });
  }
  function closeDrawer() {
    drawer.hidden = true;
    drawer.removeAttribute('data-day');
    document.body.classList.remove('gw-drawer-open');
    var to = opener && document.contains(opener) && opener.offsetParent !== null ? opener : $('scTitle');
    if (!to.hasAttribute('tabindex') && to === $('scTitle')) to.setAttribute('tabindex', '-1');
    try { to.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
    opener = null;
  }
  function backBtn(fromDay) {
    return fromDay ? '<button type="button" class="btn btn-link btn-sm gw-sc-back" data-back="' + esc(fromDay) + '"><i class="fas fa-arrow-left me-1" aria-hidden="true"></i>' + esc(mdw(fromDay)) + ' 목록</button>' : '';
  }
  function findItem(key) {
    var all = items();
    for (var i = 0; i < all.length; i++) if (all[i].key === key) return all[i];
    return null;
  }
  function stateNote(c) {
    if (c.state === 'confirmed') return '영업 > 방문 배정에서 확정한 코스예요.';
    if (c.state === 'none') return '아직 담당자가 정해지지 않은 방문이에요.';
    return c.day < todayIso ? '리드 시트 영업 담당자 기준이에요.' : '아직 확정 전이에요. 리드 시트 영업 담당자 기준이에요.';
  }
  // 코스의 차(차량 배정 기록) — 차가 달라도 막대는 코스 하나, 창에 '어느 차'와 본인 차로 간 사람만(12-05 부장님)
  function carText(c) {
    if (!c.members.length) return '';
    var car = c.car;
    if (!car) return c.day < todayIso ? '차량 배정 기록이 없어요' : '아직 차량 배정 전이에요';
    var cars = car.cars.map(function (x) { return x.label; });
    if (!cars.length && car.own.length) return '본인 차';
    return cars.join(', ') || '차량 배정 기록이 없어요';
  }
  function openCourse(it, fromDay) {
    var c = it.c, nm = names(), own = (c.car && c.car.cars.length) ? c.car.own : [];
    var chip = c.state === 'confirmed' ? (c.label || '확정') : STATE_WORD[c.state];
    var h = backBtn(fromDay) +
      '<div class="gw-sc-d-kind ' + it.kind + '">' + esc(chip) + '</div>' +
      '<p class="gw-sc-d-title">' + esc(mdw(c.day)) + ' 방문 ' + c.sites.length + '곳</p>' +
      '<dl class="gw-dl gw-sc-dl">' +
      '<div><dt>가는 사람</dt><dd>' + (c.members.length ? c.members.map(function (m) {
        return '<span class="gw-vs-who"><span class="gw-sc-code' + (data.me === m ? ' mine' : '') + '">' + esc(m) + '</span> ' + esc(nm[m] || '') +
          (own.indexOf(m) >= 0 ? ' <span class="gw-vs-badge">본인 차</span>' : '') + '</span>';
      }).join('<span class="gw-vs-sep">·</span>') : '배정 전') + '</dd></div>' +
      (c.members.length ? '<div><dt>차</dt><dd>' + esc(carText(c)) + '</dd></div>' : '') +
      (c.memo ? '<div><dt>메모</dt><dd>' + esc(c.memo) + '</dd></div>' : '') + '</dl>' +
      '<p class="gw-sc-d-note gw-vs-state">' + esc(stateNote(c)) + '</p>' +
      (arriveAsk(c) ? '<p class="gw-vs-arrive" id="vsArrive" role="status">차량 기록과 맞추는 중이에요…</p>' : '') +
      '<ol class="gw-vs-dsites" id="vsSites">' + sitesHtml(c.sites, null) + '</ol>' +
      '<a class="gw-home-more gw-vs-plan-link" href="/visits/plan?day=' + esc(c.day) + '">방문 배정에서 이날 보기</a>' +
      '<p class="gw-sc-d-note">방문 날짜·담당은 리드 화면이나 영업 &gt; 방문 배정에서 고쳐요.</p>';
    openDrawer('방문', h);
    if (arriveAsk(c)) loadArrivals(c);
  }

  // ── 차량 기록으로 순서·도착 시각(12-05 부장님) — 지난 날 코스 창을 열 때 그 코스만 서버에 묻는다 ──
  // 맞춘 곳은 도착 순서로 앞에, 못 맞춘 곳은 배정 순서대로 뒤에. 시각을 지어내지 않는다(못 맞추면 비움).
  var arrCache = {};
  function arriveAsk(c) { return c.members.length > 0 && c.day < todayIso && c.sites.length > 0; }
  function sitesHtml(sites, times) {
    return sites.map(function (s, i) {
      var tags = [], at = times && times[s.lead_no];
      if (s.cat) tags.push(esc(s.cat));
      if (s.platform && s.platform !== s.cat) tags.push(esc(s.platform));
      return '<li class="' + (s.done ? 'done' : '') + '"><span class="gw-vs-num" aria-hidden="true">' + (i + 1) + '</span><div class="gw-vs-dsite">' +
        '<p class="gw-vs-dsite-h">' + (at ? '<span class="gw-vs-at">' + esc(at) + ' 도착</span> ' : '') +
        '<b>' + esc(s.place || '지역 모름') + '</b>' + (tags.length ? ' <span class="gw-vs-tags">' + tags.join(' · ') + '</span>' : '') +
        (s.done ? ' <span class="gw-vs-badge done"><i class="fas fa-circle-check" aria-hidden="true"></i>다녀옴</span>' : '') + '</p>' +
        (s.addr ? '<p class="gw-vs-dsite-a">' + esc(s.addr) + '</p>' : '') +
        (s.text ? '<p class="gw-vs-dsite-t">' + esc(s.text) + '</p>' : '') +
        '<p class="gw-vs-dsite-f"><a href="/leads?search=' + encodeURIComponent(s.lead_no) + '">' + esc(s.lead_no) + '</a>' +
        (s.span ? '<span class="gw-vs-badge">' + esc(s.span) + ' 중 하루</span>' : '') +
        (s.must ? '<span class="gw-vs-badge must">본인 방문 필수' + (s.contact ? ' · ' + esc(s.contact) : '') + '</span>' : s.contact ? '<span class="gw-vs-badge">' + esc(s.contact) + '</span>' : '') +
        '</p></div></li>';
    }).join('');
  }
  function arriveOrder(sites, times) {
    var hit = sites.filter(function (s) { return times[s.lead_no]; }), miss = sites.filter(function (s) { return !times[s.lead_no]; });
    hit.sort(function (a, b) { return times[a.lead_no] < times[b.lead_no] ? -1 : times[a.lead_no] > times[b.lead_no] ? 1 : 0; });
    return hit.concat(miss);
  }
  function showArrivals(c, j) {
    var box = $('vsArrive'), list = $('vsSites');
    if (!box || !list || box.getAttribute('data-for') !== arrKey(c)) return;     // 그새 다른 창을 열었으면 그리지 않음
    var times = (j && j.times) || {}, n = Object.keys(times).length, msg;
    if (!j || j.failMsg) msg = ((j && j.failMsg) || '도착 시각을 불러오지 못했어요.') + ' 배정 순서로 보여 드려요.';
    else if (j.state === 'future') { box.hidden = true; return; }
    else if (j.state !== 'ok') msg = j.text + ' 배정 순서로 보여 드려요.';
    else if (!n && j.geo_fail >= c.sites.length) msg = '방문지 주소로 위치를 찾지 못해 차량 기록과 맞추지 못했어요. 배정 순서로 보여 드려요.';
    else if (!n) msg = '차량 기록에서 이 방문지들과 맞는 정차를 찾지 못했어요. 배정 순서로 보여 드려요.';
    else {
      msg = '차량 기록 기준 순서예요(차가 방문지 근처에 선 시각). ' + c.sites.length + '곳 중 ' + n + '곳의 도착 시각을 맞췄어요.' +
        (n < c.sites.length ? ' 맞추지 못한 곳은 배정 순서대로 뒤에 있어요.' : '');
      list.innerHTML = sitesHtml(arriveOrder(c.sites, times), times);
    }
    if (j && j.state === 'ok') {        // 주소로 위치를 못 찾은 곳은 따로 알림(맞출 수 없었던 까닭)
      if (j.geo_error) msg += ' 주소 검색 오류로 ' + j.geo_error + '곳은 맞춰 보지 못했어요. 잠시 뒤 다시 열면 다시 찾아요.';
      else if (j.geo_fail && j.geo_fail < c.sites.length) msg += ' 주소로 위치를 찾지 못한 곳이 ' + j.geo_fail + '곳 있어요.';
    }
    if (j && Array.isArray(j.warn) && j.warn.length) msg += ' ' + j.warn.join(' ');
    box.textContent = msg;
  }
  function arrKey(c) { return c.day + '|' + c.sites[0].lead_no; }
  function loadArrivals(c) {
    var k = arrKey(c), box = $('vsArrive');
    if (box) box.setAttribute('data-for', k);
    if (arrCache[k]) { showArrivals(c, arrCache[k]); return; }
    api('/api/schedule/visits/arrivals?day=' + encodeURIComponent(c.day) + '&lead=' + encodeURIComponent(c.sites[0].lead_no), [])
      .then(function (j) {
        if (!j || typeof j.times !== 'object' || typeof j.state !== 'string') throw oops(FAIL_MSG);
        // 다시 열면 달라질 수 있는 것(오류·받기 전·경고)은 기억하지 않음
        if (['geo_error', 'pending', 'car_error', 'sync_error'].indexOf(j.state) < 0 && !j.geo_error && !(j.warn && j.warn.length)) arrCache[k] = j;
        showArrivals(c, j);
      }).catch(function (e) {
        if (window.console) console.error('[방문 일정] 도착 시각', e);
        showArrivals(c, e && e.own ? { failMsg: e.message } : null);     // 서버가 준 까닭(리드 시트 못 읽음 등)은 그대로
      });
  }
  function openItem(key, fromDay) {
    var it = findItem(key);
    if (!it) return;
    if (it.c) { openCourse(it, fromDay); return; }
    var h = backBtn(fromDay);
    if (it.lv) {
      var l = it.lv;
      h += '<div class="gw-sc-d-kind leave">휴가</div><p class="gw-sc-d-title">' + esc(l.name) + ' ' + esc(l.what) + '</p>' +
        '<dl class="gw-dl gw-sc-dl"><div><dt>날짜</dt><dd>' + esc(l.start === l.end ? mdw(l.start) : mdw(l.start) + ' ~ ' + mdw(l.end)) + '</dd></div></dl>' +
        '<p class="gw-sc-d-note">승인된 휴가만 보여요.</p>';
      openDrawer('휴가', h);
    } else {
      h += '<div class="gw-sc-d-kind sat">' + SAT_WORD + '</div><p class="gw-sc-d-title">' + esc(mdw(it.sat.day)) + (it.sat.full ? ' · 전체 휴무' : '') + '</p>' +
        (it.sat.full && it.sat.note ? '<p class="gw-sc-d-note">' + esc(it.sat.note) + '</p>' : '') + '<p>' + esc(it.sat.names.join(', ')) + '</p>';
      openDrawer(SAT_WORD, h);
    }
  }
  function openDay(di) {
    var todays = onDay(items(), di), hn = holidayMap()[di];
    var cs = todays.filter(function (x) { return x.c && x.c.members.length; }), none = todays.filter(function (x) { return x.c && !x.c.members.length; });
    var lv = todays.filter(function (x) { return x.lv; }), sat = todays.filter(function (x) { return x.sat; });
    var h = hn ? '<p class="gw-sc-d-hol">' + esc(hn) + '</p>' : '';
    if (failedMap()[di]) h += '<p class="gw-vs-fail-note">이날 방문을 불러오지 못했어요. 영업 &gt; 방문 배정에서 확인해 주세요.</p>';
    function cards(arr) {
      return '<ul class="gw-sc-dlist">' + arr.map(function (x) {
        return '<li><button type="button" class="gw-sc-card ' + x.kind + '" data-key="' + esc(x.key) + '"><span class="gw-sc-card-t">' + itemHtml(x) + '</span>' +
          '<span class="gw-vs-sites">' + x.c.sites.map(siteLine).join('') + '</span></button></li>';
      }).join('') + '</ul>';
    }
    if (cs.length) h += '<h3 class="gw-sc-d-sec">방문 코스 <span>' + cs.length + '</span></h3>' + cards(cs);
    if (none.length) h += '<h3 class="gw-sc-d-sec">배정 전 <span>' + none[0].c.sites.length + '곳</span></h3>' + cards(none);
    if (lv.length) {
      h += '<h3 class="gw-sc-d-sec">휴가 <span>' + lv.length + '</span></h3><ul class="gw-sc-dlist">' + lv.map(function (x) {
        return '<li><button type="button" class="gw-sc-card leave" data-key="' + esc(x.key) + '"><span class="gw-sc-card-t">' + itemHtml(x) + '</span></button></li>';
      }).join('') + '</ul>';
    }
    if (sat.length) h += '<h3 class="gw-sc-d-sec">' + SAT_WORD + '</h3><p class="mb-2">' + esc(sat[0].sat.names.join(', ')) + '</p>';
    if (!todays.length) h += '<p class="gw-sc-none">' + (filtered() ? '조건에 맞는 방문이 없어요.' : '잡힌 방문이 없어요.') + '</p>';
    h += '<a class="gw-home-more gw-vs-plan-link" href="/visits/plan?day=' + esc(di) + '">방문 배정에서 이날 보기</a>';
    openDrawer(mdw(di), h);
    drawer.setAttribute('data-day', di);
  }
  drawer.addEventListener('click', function (e) {
    if (e.target.closest('[data-close]')) { closeDrawer(); return; }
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
    var f = Array.prototype.filter.call(panel.querySelectorAll('a[href], button:not([disabled]), [tabindex]:not([tabindex="-1"])'), function (x) { return x.offsetParent !== null; });
    if (!f.length) return;
    var first = f[0], last = f[f.length - 1], cur = document.activeElement;
    if (!panel.contains(cur)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (cur === first || cur === $('scDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
  });

  // ── 누르기 ───────────────────────────────────────────
  $('scCal').addEventListener('click', function (e) {
    if (e.target.closest('[data-retry]')) { load(); return; }
    if (e.target.closest('[data-reset]')) { resetFilters(); return; }
    var k = e.target.closest('[data-key]');
    if (k) { openItem(k.getAttribute('data-key')); return; }
    var d = e.target.closest('[data-day]');
    if (d) { openDay(d.getAttribute('data-day')); return; }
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
    if (m) { mini = new Date(mini.getFullYear(), mini.getMonth() + Number(m.getAttribute('data-mini')), 1); renderMini(); return; }
    var g = e.target.closest('[data-go]');
    if (g) { state.cur = parse(g.getAttribute('data-go')); load(); }
  });
  function move(n) {
    if (state.view === 'week') state.cur = addDays(state.cur, 7 * n);
    else {
      var t = new Date(), m = new Date(state.cur.getFullYear(), state.cur.getMonth() + n, 1);
      state.cur = m.getFullYear() === t.getFullYear() && m.getMonth() === t.getMonth() ? t : m;
    }
    load();
  }
  $('scPrev').addEventListener('click', function () { move(-1); });
  $('scNext').addEventListener('click', function () { move(1); });
  $('scToday').addEventListener('click', function () { state.cur = new Date(); load(); });
  function setView(v) { if (v === state.view) return; state.view = v; savePref(); load(); }
  Array.prototype.forEach.call(document.querySelectorAll('.gw-seg-btn[data-view]'), function (b) {
    b.addEventListener('click', function () { setView(b.getAttribute('data-view')); });
  });
  $('scSide').addEventListener('change', function (e) {
    var t = e.target;
    if (t.hasAttribute('data-layer')) state.layers[t.getAttribute('data-layer')] = t.checked;
    else if (t.hasAttribute('data-owner')) {
      if (state.onlyMe && data) {      // [내 방문만]에서 하나를 바꾸면 '나만 켜진 상태'를 숨긴 목록으로 옮겨 이어 감
        state.hidden = owners().map(function (o) { return o.code; }).filter(function (c) { return c !== data.me; });
        state.onlyMe = false;
      }
      var code = t.getAttribute('data-owner');
      state.hidden = state.hidden.filter(function (x) { return x !== code; });
      if (!t.checked) state.hidden.push(code);
    } else return;
    savePref();
    renderAll();
  });
  $('scOwnersAll').addEventListener('click', function () {
    if (!data) return;
    var codes = owners().map(function (o) { return o.code; });
    var allOn = !state.onlyMe && codes.every(function (c) { return state.hidden.indexOf(c) < 0; });
    state.hidden = allOn ? codes : [];
    state.onlyMe = false;
    savePref(); renderAll();
  });
  $('scOwnersMe').addEventListener('click', function () {
    if (!data) return;
    state.onlyMe = true;
    state.layers.visit = true;
    savePref(); renderAll();
  });
  function resetFilters() {
    state.hidden = []; state.onlyMe = false; state.q = '';
    state.layers = { visit: true, none: true, leave: true, sat: true };
    $('scSearch').value = '';
    savePref(); renderAll();
  }
  var qTimer = null;
  $('scSearch').addEventListener('input', function () {
    clearTimeout(qTimer);
    var v = this.value;
    qTimer = setTimeout(function () { state.q = v.trim(); renderCal(); }, 120);
  });
  $('scFilterBtn').addEventListener('click', function () {
    var open = this.getAttribute('aria-expanded') !== 'true';
    this.setAttribute('aria-expanded', open ? 'true' : 'false');
    page.classList.toggle('side-open', open);
  });
  // 단축키 — 공사 일정과 같게(T 오늘·M 달·W 주·←/→). 입력 중·창 열림·조합 키는 무시
  document.addEventListener('keydown', function (e) {
    if (!drawer.hidden || e.ctrlKey || e.metaKey || e.altKey || e.repeat) return;
    var t = e.target;
    if (t && (t.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName))) return;
    if (t && t.closest && t.closest('#scMini, .gw-seg, #scSide')) return;
    var k = e.key;
    if (k === 't' || k === 'T') { state.cur = new Date(); load(); }
    else if (k === 'm' || k === 'M') setView('month');
    else if (k === 'w' || k === 'W') setView('week');
    else if (k === 'ArrowLeft') move(-1);
    else if (k === 'ArrowRight') move(1);
    else return;
    e.preventDefault();
  });
  var rz = null;
  window.addEventListener('resize', function () {
    clearTimeout(rz);
    rz = setTimeout(function () { if (data && state.view === 'month') renderMonth(); }, 150);
  });

  // 저절로 새로 고침 — 5분마다 + 창으로 돌아올 때(창을 열어 두었거나 숨은 탭이면 건너뜀)
  var REFRESH_MS = 5 * 60 * 1000;
  function refreshOk() { return !document.hidden && drawer.hidden; }
  function autoRefresh() { if (data && Date.now() - loadedAt >= REFRESH_MS && refreshOk()) load(true); }
  setInterval(autoRefresh, 60 * 1000);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) autoRefresh(); });

  page.classList.add('sc-booting');
  renderMini();
  load();
})();
