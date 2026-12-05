/* 그룹웨어 「입찰 일정」(12-05 2단계 — 공사·방문·입찰은 따로 보는 캘린더).
 * 틀·모양은 공사·방문 일정과 같은 부품·같은 id·같은 CSS. 여기는 보기만 — 표시(검토 중·참여)는 입찰 공고 화면에서만 바꾼다.
 * 막대 하나 = 공고 하나, 마감일에. 참가 등록 마감·현장설명회·개찰은 창 안에.
 * 입찰 공고 화면에서 끈 제외 규칙(이 브라우저에 저장된 'gw.bids')을 그대로 보내, 그 화면의 '입찰 가능' 탭과 같은 기준으로 고른다. */
(function () {
  'use strict';

  var page = document.getElementById('scPage');
  if (!page) return;

  var WD = ['일', '월', '화', '수', '목', '금', '토'];
  var PREF_KEY = 'gw.bidsched.v1';
  var BIDS_PREF_KEY = 'gw.bids';        // 입찰 공고 화면이 끈 제외 규칙을 적어 두는 곳(gw-bids.js)
  var LAYERS = ['join', 'review'];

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
  function full(s) { return s ? mdw(s.slice(0, 10)) + (s.length >= 16 ? ' ' + s.slice(11, 16) : '') : ''; }
  function isPhone() { return window.matchMedia('(max-width: 767.98px)').matches; }
  function norm(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }
  function safeUrl(u) {   // 나라장터·누리장터·K-apt 주소만 링크로(입찰 공고 화면과 같게)
    return /^https:\/\/((www|nuri)\.)?(g2b|k-apt)\.go\.kr\//.test(String(u || '')) ? u : '';
  }
  function won(n) {
    n = Number(n) || 0;
    if (!n) return '';
    if (n < 1000) return '비공개';
    if (n >= 100000000) {
      var eok = Math.floor(n / 100000000), man = Math.floor((n % 100000000) / 10000);
      return eok + '억' + (man ? ' ' + man.toLocaleString('ko-KR') + '만' : '') + ' 원';
    }
    return Math.floor(n / 10000).toLocaleString('ko-KR') + '만 원';
  }

  // ── 상태 ─────────────────────────────────────────────
  var todayIso = iso(new Date());
  var pref = loadPref();
  var url = new URL(location.href);
  var state = {
    view: url.searchParams.get('view') || pref.view || (isPhone() ? 'week' : 'month'),
    cur: url.searchParams.get('date') ? parse(url.searchParams.get('date')) : new Date(),
    layers: Object.assign({ join: true, review: true }, pref.layers || {}),
    q: ''
  };
  if (state.view !== 'month' && state.view !== 'week') state.view = 'month';
  if (isNaN(state.cur)) state.cur = new Date();
  var data = null;
  var seq = 0;
  var mini = null;
  var infoOpen = false;

  function loadPref() {
    try { return JSON.parse(localStorage.getItem(PREF_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function savePref() {
    try { localStorage.setItem(PREF_KEY, JSON.stringify({ view: state.view, layers: state.layers })); }
    catch (e) { /* 저장 못 해도 화면은 그대로 */ }
  }
  function offRules() {     // 입찰 공고 화면에서 끈 조건 — 저장값이 없거나 깨졌으면 모두 켬(그 화면 기본값과 같게)
    try {
      var p = JSON.parse(localStorage.getItem(BIDS_PREF_KEY) || '{}') || {};
      return Array.isArray(p.off) ? p.off.filter(function (c) { return typeof c === 'string'; }) : [];
    } catch (e) { return []; }
  }

  function range() {
    if (state.view === 'week') { var a = weekStart(state.cur); return { start: a, end: addDays(a, 6) }; }
    var first = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1);
    var last = new Date(state.cur.getFullYear(), state.cur.getMonth() + 1, 0);
    return { start: weekStart(first), end: addDays(weekStart(last), 6) };
  }

  // ── 불러오기 ─────────────────────────────────────────
  // 실패를 '공고 없음'으로 보이지 않게 — 로그인 끝남·연결 끊김·서버 실패는 달력 자리에 까닭과 [다시 불러오기]
  var FAIL_MSG = '입찰 일정을 불러오지 못했어요. 잠시 뒤 다시 열어 주세요.';
  var LISTS = ['bids', 'blocked', 'holidays', 'notes', 'rules_off'];
  function oops(msg) { var e = new Error(msg); e.own = true; return e; }
  function api(u) {
    return fetch(u, { credentials: 'same-origin' }).catch(function () {
      throw oops('연결이 끊겼어요. 잠시 뒤 다시 열어 주세요.');
    }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) {
        throw oops('로그인이 끝났어요. 새로 고친 뒤 다시 열어 주세요.');
      }
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (!r.ok || j.success === false) throw oops(j.message || FAIL_MSG);
        // 모양이 틀린 응답을 빈 달력('공고 0')으로 그리지 않게 — 목록 칸은 모두 있어야 함
        if (LISTS.some(function (k) { return !Array.isArray(j[k]); })) throw oops(FAIL_MSG);
        return j;
      });
    });
  }

  var loadingTimer = 0, loadedAt = 0, quietFails = 0, refreshNote = '';
  var busy = false;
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
    api('/api/schedule/bids?start=' + iso(r.start) + '&end=' + iso(r.end) + '&off=' + encodeURIComponent(offRules().join(','))).then(function (j) {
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
      if (!e || !e.own) { if (window.console) console.error('[입찰 일정]', e); e = oops(FAIL_MSG); }
      if (quiet && data && data.start === iso(r.start)) {   // 저절로 새로 고침 실패 — 보던 달력은 두고, 두 번 넘으면 한 줄
        if (++quietFails >= 2) {
          var at = new Date(loadedAt);
          refreshNote = '입찰 일정을 새로 불러오지 못했어요. 지금 보이는 건 ' + at.getHours() + ':' + pad(at.getMinutes()) + '에 받은 일정이에요.';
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
      renderInfo();
      Array.prototype.forEach.call(document.querySelectorAll('[data-n]'), function (s) { s.textContent = ''; });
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
  function bidText(b) { return [b.title, b.org, b.demand_org, b.bid_no, b.site_region].join(' '); }
  function items() {
    if (!data) return [];
    var q = norm(state.q), out = [];
    data.bids.forEach(function (b) {
      if (!state.layers[b.mark]) return;
      if (q && norm(bidText(b)).indexOf(q) < 0) return;
      out.push({ kind: b.mark === 'join' ? 'bidjoin' : 'bid', start: b.day, end: b.day, b: b, key: 'b:' + b.bid_no });
    });
    // 그날 안에서는 마감 시각 순, 같은 시각이면 참여 먼저
    out.sort(function (a, b) {
      return (a.start < b.start ? -1 : a.start > b.start ? 1 : 0) ||
        (a.b.close_hm < b.b.close_hm ? -1 : a.b.close_hm > b.b.close_hm ? 1 : 0) ||
        ((a.kind === 'bidjoin' ? 0 : 1) - (b.kind === 'bidjoin' ? 0 : 1)) ||
        (a.b.title < b.b.title ? -1 : a.b.title > b.b.title ? 1 : 0);
    });
    return out;
  }
  function onDay(list, di) { return list.filter(function (it) { return it.start <= di && di <= it.end; }); }
  function label(it) { return (it.b.close_hm ? it.b.close_hm + ' ' : '') + it.b.title; }
  // 막대 글자 — 앞의 '2026년 '은 빼고(좁은 칸에서 기관·공사 이름이 먼저 보이게). 창에는 공고명 그대로
  function shortTitle(t) { return String(t || '').replace(/^\s*\d{4}\s*년도?\s*/, ''); }
  function itemHtml(it) {
    var b = it.b;
    return '<i class="fas fa-gavel" aria-hidden="true"></i> ' + (b.close_hm ? '<span class="gw-bs-hm">' + esc(b.close_hm) + '</span> ' : '') + esc(shortTitle(b.title));
  }
  // 마감까지 — 오늘 마감·내일 마감·D-n·마감 지남(서버 시각 기준 지남 여부)
  function due(b) {
    if (b.closed) return { text: '마감 지남', cls: 'past' };
    var n = diffDays(todayIso, b.day);
    if (n <= 0) return { text: '오늘 마감', cls: 'soon' };
    if (n === 1) return { text: '내일 마감', cls: 'soon' };
    return { text: 'D-' + n, cls: '' };
  }
  function itemAria(it) {
    var b = it.b;
    return b.mark_label + ' 공고 ' + b.title + ', ' + md(b.day) + (b.close_hm ? ' ' + b.close_hm : '') + ' 마감, ' + due(b).text;
  }
  function holidayMap() {
    var m = {};
    (data ? data.holidays : []).forEach(function (h) { m[h.day] = h.name; });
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

  var FOCUS_ATTRS = ['data-layer', 'data-go', 'data-day', 'data-key', 'id'];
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
    else { f.hidden = false; f.textContent = '이 ' + (state.view === 'week' ? '주' : '달') + '에서 ' + items().length + '건'; }
  }
  function renderAll() {
    if (!data) return;
    page.classList.remove('sc-booting');
    var fm = focusMark();
    todayIso = iso(new Date());
    renderTitle();
    renderAlert();
    renderInfo();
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

  // ── 표시했지만 달력에 없는 공고·풀어 둔 조건 — '표시했는데 왜 안 보이지'가 되지 않게 ──
  function bidLink(no, closed, blocked) {
    return '/bids?no=' + encodeURIComponent(no) + (blocked ? '&tab=blocked' : '') + (closed ? '&closed=1' : '');
  }
  function renderInfo() {
    var box = $('bsInfo');
    if (!data) { box.hidden = true; box.innerHTML = ''; return; }
    var rows = [], bl = data.blocked || [];
    if (data.rules_off.length) {
      rows.push('<p class="gw-bs-info-row">입찰 공고 화면에서 ' + data.rules_off.map(function (x) { return '‘' + esc(x) + '’'; }).join('·') +
        ' 조건을 풀어 둬서, 그 조건에 걸린 공고도 보여요.</p>');
    }
    if (bl.length) {
      rows.push('<div class="gw-bs-info-row"><button type="button" class="gw-bs-info-btn" id="bsInfoBtn" aria-expanded="' + infoOpen + '" aria-controls="bsInfoList">' +
        '<span>표시한 공고 <b>' + bl.length + '건</b>은 입찰 불가능으로 옮겨져 달력에 올리지 않았어요</span>' +
        '<i class="fas fa-chevron-down gw-bs-info-chev" aria-hidden="true"></i></button></div>' +
        '<ul class="gw-bs-info-list" id="bsInfoList"' + (infoOpen ? '' : ' hidden') + '>' + bl.map(function (x) {
          return '<li><a href="' + esc(bidLink(x.bid_no, x.closed, true)) + '">' + esc(x.title || x.bid_no) + '</a>' +
            '<span class="gw-bs-info-k">' + esc(x.mark_label) + '</span>' +
            (x.day ? '<span class="gw-bs-info-d">' + esc(md(x.day)) + ' 마감</span>' : '') +
            (x.reason ? '<span class="gw-bs-info-r">' + esc(x.reason) + '</span>' : '') + '</li>';
        }).join('') + '</ul>');
    }
    if (data.undated) rows.push('<p class="gw-bs-info-row">마감 일시가 없는 표시 공고 ' + data.undated + '건은 달력에 놓지 못했어요. <a href="/bids">입찰 공고</a> 화면에서 확인해 주세요.</p>');
    box.hidden = !rows.length;
    box.innerHTML = rows.join('');
  }
  $('bsInfo').addEventListener('click', function (e) {
    var b = e.target.closest('#bsInfoBtn');
    if (!b) return;
    infoOpen = b.getAttribute('aria-expanded') !== 'true';
    b.setAttribute('aria-expanded', String(infoOpen));
    $('bsInfoList').hidden = !infoOpen;
  });

  // ── 왼쪽: 달력에 표시 ─────────────────────────────────
  function renderSide() {
    if (!data) return;
    var n = { join: 0, review: 0 };
    data.bids.forEach(function (b) { if (n[b.mark] != null) n[b.mark]++; });
    Array.prototype.forEach.call(document.querySelectorAll('[data-n]'), function (s) { var k = s.getAttribute('data-n'); s.textContent = n[k] ? n[k] : ''; });
    Array.prototype.forEach.call(document.querySelectorAll('[data-layer]'), function (c) { c.checked = !!state.layers[c.getAttribute('data-layer')]; });
    var off = LAYERS.filter(function (k) { return !state.layers[k]; }).length;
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
  function renderMonth() {
    var cal = $('scCal'), r = range(), list = items(), hol = holidayMap();
    var weeks = [];
    for (var w = r.start; w <= r.end; w = addDays(w, 7)) weeks.push(w);
    var L = lanesFor(weeks.length), month = state.cur.getMonth();
    var h = '<div class="gw-sc-month" style="' + monthStyle(weeks.length) + '">';
    h += '<div class="gw-sc-wdrow" aria-hidden="true">' + WD.map(function (x, i) { return '<div class="gw-sc-wd' + weCls(i) + '">' + x + '</div>'; }).join('') + '</div>';
    weeks.forEach(function (ws) {
      var a = iso(ws), b = iso(addDays(ws, 6));
      // 막대는 모두 하루짜리 — 그날 안에서 순서대로 줄을 차지
      var segs = list.filter(function (it) { return it.start >= a && it.start <= b; }).map(function (it) { return { it: it, col: diffDays(a, it.start) }; });
      var used = [0, 0, 0, 0, 0, 0, 0];
      segs.forEach(function (sg) { sg.lane = used[sg.col]++; });
      var more = [0, 0, 0, 0, 0, 0, 0];
      segs.forEach(function (sg) { if (sg.lane >= L) more[sg.col]++; });
      h += '<div class="gw-sc-week">';
      for (var i = 0; i < 7; i++) {
        var d = addDays(ws, i), di = iso(d), hn = hol[di], n = used[i];
        h += '<div class="gw-sc-day' + (i === 0 ? ' c0' : '') + weCls(d.getDay()) + (d.getMonth() !== month ? ' out' : '') + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') +
          '" style="grid-column:' + (i + 1) + '">' +
          '<button type="button" class="gw-sc-dnum" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (n ? ', 마감 공고 ' + n + '건 보기' : ', 마감 공고 없음')) + '"' +
          (di === todayIso ? ' aria-current="date"' : '') + '><span>' + (d.getDate() === 1 ? (d.getMonth() + 1) + '월 1일' : d.getDate()) + '</span></button>' +
          (hn ? '<span class="gw-sc-hol" title="' + esc(hn) + '">' + esc(hn) + '</span>' : '') +
          (n ? '<span class="gw-bs-daysum" aria-hidden="true">마감 ' + n + '</span>' : '') + '</div>';
      }
      segs.forEach(function (sg) {
        if (sg.lane >= L) return;
        h += '<button type="button" tabindex="-1" class="gw-sc-ev ' + sg.it.kind + (sg.it.b.closed ? ' gw-bs-closed' : '') +
          '" style="grid-column:' + (sg.col + 1) + ' / span 1;grid-row:' + (sg.lane + 2) + '"' +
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
    return !!(state.q || LAYERS.some(function (k) { return !state.layers[k]; }));
  }
  function emptyNote(list) {
    if (!data || list.length) return '';
    if (filtered()) return '<p class="gw-sc-empty-note">조건에 맞는 공고가 없어요. <button type="button" class="btn btn-link btn-sm p-0" data-reset>필터 풀기</button></p>';
    return '<p class="gw-sc-empty-note">이 기간에 마감인 표시 공고가 없어요. <a href="/bids">입찰 공고</a> 화면에서 \'검토 중\'이나 \'참여\'로 표시하면 마감일에 올라와요.</p>';
  }

  // ── 주 보기 — 공고 카드(휴대폰은 날짜별 목록) ──
  function cardHtml(x, withKey) {
    var b = x.b, du = due(b), extra = [];
    // 카드에는 놓치면 못 들어가는 현장설명회(아직 안 지난 것)만 — 참가 등록 마감·개찰은 창에서
    if (b.briefing_at && !passed(b.briefing_at)) extra.push('현장설명회 ' + full(b.briefing_at));
    return '<button type="button" class="gw-sc-card ' + x.kind + (b.closed ? ' gw-bs-closed' : '') + '" data-key="' + esc(x.key) + '"' +
      (withKey ? ' aria-label="' + esc(itemAria(x)) + '"' : '') + '>' +
      '<span class="gw-sc-card-t">' + itemHtml(x) + '</span>' +
      '<span class="gw-bs-card-s"><span class="gw-bs-mark ' + esc(b.mark) + '">' + esc(b.mark_label) + '</span>' +
      '<span class="gw-bs-due ' + du.cls + '">' + esc(du.text) + '</span>' + esc(b.org) + '</span>' +
      (extra.length ? '<span class="gw-bs-card-x">' + esc(extra.join(' · ')) + '</span>' : '') + '</button>';
  }
  function renderWeek() {
    var cal = $('scCal'), r = range(), list = items(), hol = holidayMap();
    var h = '<div class="gw-sc-weekview">';
    for (var i = 0; i < 7; i++) {
      var d = addDays(r.start, i), di = iso(d), hn = hol[di];
      var todays = onDay(list, di);
      h += '<div role="group" class="gw-sc-wcol' + weCls(d.getDay()) + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') + (todays.length ? '' : ' empty') + '" aria-label="' + esc(mdw(di)) + '">' +
        '<button type="button" class="gw-sc-whead" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (todays.length ? ' 마감 공고 ' + todays.length + '건 보기' : ' 마감 공고 없음')) + '"' + (di === todayIso ? ' aria-current="date"' : '') + '>' +
        '<span class="gw-sc-wwd">' + WD[i] + '</span><span class="gw-sc-wnum">' + d.getDate() + '</span>' +
        (hn ? '<span class="gw-sc-hol">' + esc(hn) + '</span>' : '') + (todays.length ? '<span class="gw-sc-wcount">마감 ' + todays.length + '</span>' : '') + '</button><div class="gw-sc-wbody">';
      todays.forEach(function (x) { h += cardHtml(x, true); });
      if (!todays.length) h += '<p class="gw-sc-wnone">마감 공고 없음</p>';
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
  function passed(s) { return !!s && s.slice(0, 16) < String(data.now || ''); }
  var SITE_WORD = { '공동주택': 'K-apt에서 보기', '누리장터': '누리장터에서 보기' };
  function openBid(it, fromDay) {
    var b = it.b, du = due(b), link = safeUrl(b.detail_url);
    function row(k, v) { return v ? '<div><dt>' + k + '</dt><dd>' + v + '</dd></div>' : ''; }
    function when(s) { return s ? esc(full(s)) + (passed(s) ? ' <span class="gw-bs-past">지났어요</span>' : '') : ''; }
    var h = backBtn(fromDay) +
      '<div class="gw-sc-d-kind ' + it.kind + '">' + esc(b.mark_label) + '</div>' +
      '<p class="gw-sc-d-title">' + esc(b.title) + '</p>' +
      '<p class="gw-bs-dline"><span class="gw-bs-due ' + du.cls + '">' + esc(du.text) + '</span>' + esc(full(b.close_at)) + ' 마감</p>' +
      '<dl class="gw-dl gw-sc-dl">' +
      row('참가 등록 마감', when(b.qual_at)) +
      row('현장설명회', b.briefing_at ? when(b.briefing_at) + (b.briefing_place ? '<br>' + esc(b.briefing_place) : '') : '') +
      row('개찰', b.open_at ? esc(full(b.open_at)) : '') +
      row('발주기관', esc(b.org)) +
      row('수요기관', b.demand_org && b.demand_org !== b.org ? esc(b.demand_org) : '') +
      row(b.source === '누리장터' ? '기준금액' : '추정가격', esc(won(b.price))) +
      row('공고 번호', '<span class="gw-bs-no">' + esc(b.bid_no) + '</span>') +
      row('표시', esc(b.mark_label + (b.mark_by ? ' · ' + b.mark_by : '') + (b.mark_at ? ' · ' + full(b.mark_at) : ''))) +
      '</dl>' +
      '<div class="gw-bs-acts"><a class="btn btn-sm btn-primary" href="' + esc(bidLink(b.bid_no, b.closed, false)) + '">입찰 공고에서 열기</a>' +
      (link ? '<a class="btn btn-sm btn-outline-secondary" href="' + esc(link) + '" target="_blank" rel="noopener">' +
        '<i class="fas fa-up-right-from-square me-1" aria-hidden="true"></i>' + (SITE_WORD[b.source] || '나라장터에서 보기') + '</a>' : '') + '</div>' +
      (b.briefing_at ? '<p class="gw-sc-d-note">현장설명회 참석이 필수인지는 공고문에서 확인해 주세요.</p>' : '') +
      '<p class="gw-sc-d-note">표시는 입찰 공고 화면에서 바꿔요.</p>';
    openDrawer('입찰', h);
  }
  function openItem(key, fromDay) {
    var it = findItem(key);
    if (it) openBid(it, fromDay);
  }
  function openDay(di) {
    var todays = onDay(items(), di), hn = holidayMap()[di];
    var h = hn ? '<p class="gw-sc-d-hol">' + esc(hn) + '</p>' : '';
    if (todays.length) {
      h += '<h3 class="gw-sc-d-sec">마감 공고 <span>' + todays.length + '</span></h3><ul class="gw-sc-dlist">' +
        todays.map(function (x) { return '<li>' + cardHtml(x, false) + '</li>'; }).join('') + '</ul>';
    } else {
      h += '<p class="gw-sc-none">' + (filtered() ? '조건에 맞는 공고가 없어요.' : '이날 마감인 표시 공고가 없어요.') + '</p>';
    }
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
    if (!t.hasAttribute('data-layer')) return;
    state.layers[t.getAttribute('data-layer')] = t.checked;
    savePref();
    renderAll();
  });
  function resetFilters() {
    state.q = '';
    state.layers = { join: true, review: true };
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

  // 저절로 새로 고침 — 5분마다 + 창으로 돌아올 때(입찰 공고 화면에서 표시를 바꾸고 돌아오면 바로 보이게)
  var REFRESH_MS = 5 * 60 * 1000;
  function refreshOk() { return !document.hidden && drawer.hidden; }
  function autoRefresh(force) { if (data && (force || Date.now() - loadedAt >= REFRESH_MS) && refreshOk()) load(true); }
  setInterval(function () { autoRefresh(false); }, 60 * 1000);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) autoRefresh(true); });
  // 다른 탭의 입찰 공고 화면에서 조건 체크를 바꾸면 바로 같은 기준으로(그 화면이 'gw.bids'에 적음)
  window.addEventListener('storage', function (e) { if (e.key === BIDS_PREF_KEY) autoRefresh(true); });

  page.classList.add('sc-booting');
  renderMini();
  load();
})();
