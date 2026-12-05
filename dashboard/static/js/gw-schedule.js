/* 그룹웨어 「일정」(11-29) — 구글 캘린더 '일정공유' + 휴가·쉬는 날·토요 휴무를 한 달력에.
 * 틀은 구글 캘린더(달 보기 막대·주 보기·왼쪽 작은 달력·담당자 고르기), 모양은 그룹웨어 1안.
 * 만들기·고치기·지우기도 여기서(11-29 부장님) — 서버가 만든 사람 이름으로 구글에 바로 반영.
 * 고치기·지우기는 만든 사람·맡은 사람·관리자만(서버가 다시 확인). 서버가 5분마다 구글을 다시 읽는다. */
(function () {
  'use strict';

  var page = document.getElementById('scPage');
  if (!page) return;

  // 주는 일요일부터(12-02 박용구 대표님 '기존 구글 캘린더가 익숙해서') — 칸 번호 i 가 곧 요일(0=일 … 6=토)
  var WD = ['일', '월', '화', '수', '목', '금', '토'];
  var WD_SUN = WD;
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
  // 내 일정(주황) — 담당(제목 이니셜·올린 사람)이 나이거나, 이어진 공사의 담당 이니셜(G4309-YG 의 YG)이 나일 때
  //   (12-04 부장님 — 민재가 대표님 공사를 대신 올리면 대표님 화면에 주황이 아니라 내 공사인지 한눈에 안 들어왔음)
  function projOwnerOf(e) {
    var me = data && data.me;
    var hit = (e && e.projects || []).filter(function (c) { return String(c).split('-')[1] === me; })[0];
    return hit ? me : '';
  }
  function isMine(e) { return !!(e && data && data.me && (e.owner === data.me || projOwnerOf(e))); }
  // 내가 대신 올린 다른 담당 공사 일정 — 올린 사람은 나인데 이어진 공사가 모두 다른 담당(12-04 부장님 '대신 등록해 준 사람도
  //   신경 써야 하니 다른 색으로'). 반환 = 그 공사 담당 이니셜, 아니면 ''
  function proxyFor(e) {
    if (!e || !data || !data.me || e.owner !== data.me || projOwnerOf(e)) return '';
    var other = (e.projects || []).map(function (c) { return String(c).split('-')[1] || ''; }).filter(function (x) { return x && x !== data.me; });
    return other[0] || '';
  }
  // 막대·카드 색 — mine(주황: 내 담당·내 공사) · proxy(보라: 내가 대신 올린 남의 공사) · field(기본)
  function evKind(e) { return proxyFor(e) ? 'proxy' : isMine(e) ? 'mine' : 'field'; }
  function weekStart(d) { return addDays(d, -d.getDay()); }
  // 주말 칸 — 일요일 빨강·토요일 파랑(12-02 박정우 대표님), 배경은 둘 다 옅게(we)
  function weCls(dow) { return dow === 0 ? ' we sun' : dow === 6 ? ' we sat' : ''; }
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
    layers: Object.assign({ field: true, leave: true, sat: true, off: true, bday: true }, pref.layers || {}),   // bday = 직원 생일(11-30)   // off = 외주 휴무·개인일정(11-30)
    hidden: pref.hidden || [],          // 숨긴 담당자 — 새 담당자는 기본으로 보이게 '숨긴 것'을 기억
    hiddenCrew: pref.hiddenCrew || [],  // 숨긴 시공팀(11-30) — '아이티'·팀장 이름·''(모름)
    who: pref.who === 'crew' ? 'crew' : 'owner',   // 왼쪽 탭 — 담당자 | 시공팀
    onlyMe: !!pref.onlyMe,              // [내 일정만] — 달을 넘겨도 계속(숨긴 목록과 따로)
    orderOnly: false,                   // [발주 완료 안 된 일정만](12-04) — 다음 주 빠진 발주 찾기용, 저장 안 함(다음에 열면 풀려 있게)
    q: ''
  };
  if (state.view !== 'month' && state.view !== 'week') state.view = 'month';
  if (isNaN(state.cur)) state.cur = new Date();
  var data = null;        // 마지막으로 받은 범위 자료
  var seq = 0;
  var mini = null;        // 작은 달력이 보여 주는 달(첫날)
  var pendingEv = url.searchParams.get('ev') || '';
  var pendingNew = url.searchParams.get('new') || '';
  var pendingEdit = !!pendingEv && url.searchParams.get('edit') === '1';   // 프로젝트 공사 일정 칸 [고치기](11-30) — 일정을 열고 고치기 창까지     // 프로젝트 화면 '공사 일정' 칸의 [일정 만들기](11-30) — 그 공사를 고른 만들기 창

  function loadPref() {
    try { return JSON.parse(localStorage.getItem(PREF_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function savePref() {
    try {
      localStorage.setItem(PREF_KEY, JSON.stringify({ view: state.view, layers: state.layers, hidden: state.hidden, hiddenCrew: state.hiddenCrew, who: state.who, onlyMe: state.onlyMe }));
    } catch (e) { /* 저장 못 해도 화면은 그대로 */ }
  }

  function range() {
    if (state.view === 'week') {
      var a = weekStart(state.cur);
      return { start: a, end: addDays(a, 6) };
    }
    var first = new Date(state.cur.getFullYear(), state.cur.getMonth(), 1);
    var last = new Date(state.cur.getFullYear(), state.cur.getMonth() + 1, 0);
    var s = weekStart(first);
    var e = addDays(weekStart(last), 6);
    return { start: s, end: e };
  }

  // ── 불러오기 ─────────────────────────────────────────
  // 로그인이 끝나 로그인 화면(200 HTML)으로 돌려보내졌거나 401 이면 멈춘다(홈 gw-home.js 와 같은 판정)
  // 연결이 끊겨 fetch 가 실패하면 브라우저 영어 문구('Failed to fetch')가 그대로 보였음 → 우리말로(11-30 점검)
  function api(u) {
    return fetch(u, { credentials: 'same-origin' }).catch(function () {
      throw new Error('연결이 끊겼어요. 잠시 뒤 다시 열어 주세요.');
    }).then(function (r) {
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

  // 만들기·고치기·지우기 — 실패하면 서버 문구 그대로(status 는 409 그사이 바뀜 판단용)
  //   연결이 끊기면 서버에 닿았는지 모름 — 저장됐을 수도 있다고 알림(만들기는 client_id 라 다시 눌러도 하나만, 11-30 점검)
  function post(u, body) {
    return fetch(u, {
      method: 'POST', credentials: 'same-origin',
      headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {})
    }).catch(function () {
      var ne = new Error('연결이 끊겨 저장됐는지 확인하지 못했어요. 달력을 새로 받아 확인한 뒤 다시 해 주세요.');
      ne.network = true;
      throw ne;
    }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) {
        throw new Error('로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.');
      }
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (!r.ok || j.success === false) {
          var er = new Error(j.message || '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')');
          er.status = r.status;
          if (j.order) er.order = j.order;     // 발주 표시 409 — 서버의 지금 표시
          throw er;
        }
        preCache = {};          // 무언가 바뀌었음 — 미리 받아 둔 공사 정보·이력은 다시 받게
        return j;
      });
    });
  }
  // 곁다리 조회(공사 정보·이력·공사 찾기) — 실패를 '없음'으로 보이지 않게 실패면 reject(11-30 점검: 예전엔
  //   r.ok ? r.json() : {} 로 실패가 '이어진 공사 없음'·'찾은 공사가 없어요'처럼 보였음). 503 등 success:false 도 실패
  function getJson(u) {
    return fetch(u, { credentials: 'same-origin' }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      if (!r.ok || r.redirected || ct.indexOf('application/json') === -1) throw new Error('lookup ' + r.status);
      return r.json();
    }).then(function (j) {
      if (!j || j.success === false) throw new Error('lookup failed');
      return j;
    });
  }
  // 일정 창의 공사 정보·이력 미리 받기(11-30 부장님 '일정 열 때마다 새로고침 되는 느낌') — 막대에 마우스를 올리면 받아 두고,
  //   누를 때 이미 받은 것이면 창을 열면서 한 번에 그림(받은 약속은 그리기 전에 풀려 깜빡이지 않음). 2분 지나면 다시 받고,
  //   고치기·작업량·연결처럼 저장하는 일을 하면(post 성공) 모두 비움. 실패는 기억하지 않음(누를 때 다시 받음)
  var preCache = {};
  var PRE_TTL = 120000;
  function cachedJson(u) {
    var c = preCache[u];
    if (c && Date.now() - c.at < PRE_TTL) return c.p;
    var p = getJson(u);
    preCache[u] = { at: Date.now(), p: p };
    p.catch(function () { if (preCache[u] && preCache[u].p === p) delete preCache[u]; });
    return p;
  }
  function linkUrl(e) {
    return '/api/schedule/links/by-event?id=' + encodeURIComponent(e.id) + '&title=' + encodeURIComponent(e.title || '') +
      '&start=' + encodeURIComponent(e.start || '') + '&end=' + encodeURIComponent(e.end || '') + '&owner=' + encodeURIComponent(e.owner || '');
  }
  function histUrl(code) { return '/api/schedule/projects/' + encodeURIComponent(code) + '/events'; }
  function prefetchEv(e) {
    if (!e || !e.id || offKind(e.title)) return;
    cachedJson(linkUrl(e)).then(function (j) {
      var code = (j.link && j.link.code) || (j.projects && j.projects[0] && j.projects[0].code);
      if (code && data && data.form >= 3) cachedJson(histUrl(code)).catch(function () {});
    }).catch(function () {});
  }
  var preKey = '';
  function onPreHover(ev) {
    var k = ev.target && ev.target.closest && ev.target.closest('[data-key]');
    if (!k) return;
    var key = k.getAttribute('data-key');
    if (key === preKey) return;
    preKey = key;
    var it = findItem(key);
    if (it && it.ev) prefetchEv(it.ev);
  }

  // 만들기 창 하나에 한 번 정하는 일정 id(구글 id 규칙: 0-9a-v 26자) — 답을 못 받고 [만들기]를 다시 눌러도 같은 id 라
  //   서버가 두 번 만들지 않음. 새 창이면 새 id(11-30 점검)
  function newClientId() {
    var abc = '0123456789abcdefghijklmnopqrstuv', out = '', buf = null;
    try { buf = new Uint8Array(26); (window.crypto || window.msCrypto).getRandomValues(buf); } catch (e) { buf = null; }
    for (var i = 0; i < 26; i++) out += abc.charAt((buf ? buf[i] : Math.floor(Math.random() * 256)) % 32);
    return out;
  }
  // 받은 시각('YYYY-MM-DD HH:MM') — 오늘이 아니면 날짜도('11/29 16:52', 11-30 점검)
  function fetchedText(fa) {
    fa = String(fa || '');
    var t = fa.slice(11, 16);
    if (!t) return '';
    return fa.slice(0, 10) === todayIso || !/^\d{4}-\d{2}-\d{2}$/.test(fa.slice(0, 10)) ? t : shortMd(fa.slice(0, 10)) + ' ' + t;
  }

  // 창을 열어 둔 사이 저절로 받은 자료 — 그리면 보던 창 뒤 달력이 바뀌어 미뤘다가 창을 닫을 때 그림(11-30 점검: 예전엔
  //   버리고 받은 시각만 새로 적어, 닫은 뒤에도 옛 작업량이 5분 넘게 보였음)
  var held = null;
  var dirty = false;       // 창에서 바꾼 것(작업량)이 있어 닫을 때 달력을 다시 그려야 함
  function flushHeld() {
    var h = held;
    held = null;
    var d = dirty;
    dirty = false;
    if (h) { data = h.j; loadedAt = h.at; quietFails = 0; refreshNote = ''; }
    if (!data || (!h && !d)) return;
    applySaved(h ? h.my : 0);
    if (h) saveSnap(range(), data);
    renderAll();
    openPending();
  }
  // 홈 '오늘 현장 일정'에서 누른 일정 — 자료가 그려진 뒤 바로 엶(남겨 둔 자료로 먼저 그릴 때도, 11-30 점검)
  function openPending() {
    if (!pendingEv || !data || !data.events) return;
    var id = pendingEv;
    var ev = data.events.filter(function (e) { return e.id === id; })[0];
    if (!ev) return;
    pendingEv = '';
    openEvent(ev, null, !findItem('e:' + id));
    if (pendingEdit) {
      pendingEdit = false;
      if (data && !data.off && ev.can_edit && !ev.recurring) openForm('edit', ev, null, null);
      else flash(ev.recurring ? '반복 일정은 구글 캘린더에서 고쳐요.' : '내가 만들었거나 맡은 일정만 고칠 수 있어요. 일정 내용은 열어 두었어요.', true);
    }
  }

  var loadingTimer = 0, pendingNormal = 0;
  var quietBusy = 0;       // 조용히 받는 중(seq) — 20초 물음이 받는 중에 또 받아 앞 받기를 버리지 않게(12-02 점검)
  function load(force, quiet) {
    var r = range();
    var my = ++seq;
    quietBusy = quiet ? my : 0;
    var cal = $('scCal');
    if (!quiet) { held = null; pendingNormal = my; }
    if (!quiet) {
      // 흐리게 하기는 0.25초 뒤에 — 받아 둔 달은 0.1초쯤이면 와서 깜빡이기만 했음(11-30 부장님 '날짜 이동할 때 로딩')
      clearTimeout(loadingTimer);
      loadingTimer = setTimeout(function () { if (my === seq) cal.classList.add('is-loading'); }, 250);
      cal.setAttribute('aria-busy', 'true');
      renderTitle();
      syncUrl();
    }
    api('/api/schedule?start=' + iso(r.start) + '&end=' + iso(r.end) + (force ? '&force=1' : '')).then(function (j) {
      if (pendingNormal === my) pendingNormal = 0;
      if (quietBusy === my) quietBusy = 0;
      if (my !== seq) return;          // 빨리 넘기면 늦게 온 앞 화면 자료가 지금 화면을 덮지 않게
      quietFails = 0;
      if (quiet && !refreshOk()) {     // 받는 사이 창을 열었으면 그리지 않고 들고 있다가 창을 닫을 때 그림(11-30 점검)
        held = { j: j, at: Date.now(), my: my };
        if (refreshNote) { refreshNote = ''; renderAlert(); }   // 새로 받기는 됐으니 '못 불러왔어요' 줄은 걷음
        return;
      }
      held = null;
      loadedAt = Date.now();
      refreshNote = '';
      data = j;
      applySaved(my);
      saveSnap(r, data);
      clearTimeout(loadingTimer);
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      renderAll();
      if (pendingEv) {           // 홈 '오늘 현장 일정'에서 누른 일정은 바로 엶 — 필터에 걸려 있어도 원본에서 찾아 엶
        openPending();
        pendingEv = '';          // 새 자료에도 없으면 더 기다리지 않음
      }
      openNewPending();
    }).catch(function (e) {
      if (pendingNormal === my) pendingNormal = 0;
      if (quietBusy === my) quietBusy = 0;
      if (my !== seq) return;
      if (quiet && data && data.start !== iso(r.start)) quiet = false;   // 보이는 자료가 이 기간 것이 아니면 실패를 그대로 알림(11-30 점검)
      if (quiet) {                     // 저절로 새로 고침이 실패하면 보던 달력을 그대로 둔다(다음 차례에 다시)
        // 두 번 넘게 잇달아 실패하면 화면에 한 줄 — 띄워 두고 보는 화면이 옛 일정인 줄 모르지 않게(11-29 점검)
        if (++quietFails >= 2 && data) {
          var at = new Date(loadedAt);
          refreshNote = '일정을 새로 불러오지 못했어요. 지금 보이는 건 ' + at.getHours() + ':' + (at.getMinutes() < 10 ? '0' : '') +
            at.getMinutes() + '에 받은 일정이에요. 잠시 뒤 새로 고쳐 주세요.';
          renderAlert();
        }
        return;
      }
      clearTimeout(loadingTimer);
      cal.classList.remove('is-loading');
      cal.removeAttribute('aria-busy');
      if ($('scPage')) $('scPage').classList.remove('sc-booting');   // 못 불러왔으면 '불러오는 중' 회색 줄도 걷음
      data = null;
      showAlert('');
      if ($('scFoot')) $('scFoot').innerHTML = '';
      if ($('scSync')) $('scSync').hidden = true;
      // 왼쪽 건수는 앞 달 것이라 지움(11-30 점검 — 못 불러온 달에 앞 달 건수가 남아 있었음)
      Array.prototype.forEach.call(document.querySelectorAll('[data-n], #scOwners .gw-sc-n'), function (s) { s.textContent = ''; });
      // 0건 표시(위쪽 판의 흐린 '0')도 앞 달 것 — 클래스를 남기면 빈 숫자칸에 '0'이 다시 보임(12-04 점검)
      Array.prototype.forEach.call(document.querySelectorAll('#scOwners .gw-sc-owner.zero'), function (l) { l.classList.remove('zero'); });
      cal.innerHTML = '<div class="gw-empty" role="alert">' + esc(e.message) +
        ' <button type="button" class="btn btn-link btn-sm gw-sc-retry" data-retry>다시 불러오기</button></div>';
    });
  }

  var SNAP_KEY = 'gw.sc.snap', SNAP_MAX_MS = 30 * 60 * 1000;
  // 계정마다 따로(같은 탭에서 로그아웃 뒤 다른 사람이 들어오면 앞사람의 '내 일정'·고칠 수 있음이 그려지던 것, 11-30 점검)
  // 메일은 쓸 때 읽음 — 이 파일은 defer 라 공용 화면이 메일을 정하기(DOMContentLoaded) 전에 돌아, 예전엔 늘 빈 값이라
  //   남겨 두기가 한 번도 안 됐음(11-30 점검 — 부장님 '뒤로 갔다 앞으로 가니 로딩')
  function snapUser() { return String(window.currentUserEmail || '').toLowerCase(); }
  function snapKey(r) { return snapUser() + '|' + iso(r.start) + '|' + iso(r.end); }
  function saveSnap(r, j) {
    var SNAP_USER = snapUser();
    if (!SNAP_USER) return;
    try {
      var all = JSON.parse(sessionStorage.getItem(SNAP_KEY) || '{}');
      Object.keys(all).forEach(function (k) { if (k.indexOf(SNAP_USER + '|') !== 0) delete all[k]; });   // 다른 계정 자료는 지움
      all[snapKey(r)] = { at: Date.now(), j: j };
      var keys = Object.keys(all).sort(function (a, b) { return all[b].at - all[a].at; });
      keys.slice(6).forEach(function (k) { delete all[k]; });              // 최근 여섯 기간만(앞뒤로 오갈 때 밀려나지 않게, 11-30)
      sessionStorage.setItem(SNAP_KEY, JSON.stringify(all));
    } catch (e) { /* 저장소를 못 쓰면 늘 하던 대로 받아서 그림 */ }
  }
  function paintSnap() {
    if (!snapUser()) return false;
    try {
      var s = JSON.parse(sessionStorage.getItem(SNAP_KEY) || '{}')[snapKey(range())];
      if (!s || !s.j || Date.now() - s.at > SNAP_MAX_MS) return false;
      data = s.j;
      loadedAt = s.at;
      applySaved();
      renderAll();
      syncUrl();
      openPending();
      openNewPending();
      return true;
    } catch (e) { return false; }
  }

  function syncUrl() {
    if (!history.replaceState) return;
    var u = new URL(location.href);
    u.searchParams.set('view', state.view);
    u.searchParams.set('date', iso(state.cur));
    u.searchParams.delete('ev');
    u.searchParams.delete('new');
    u.searchParams.delete('edit');
    history.replaceState({}, '', u);
  }

  // ── 거르기 ───────────────────────────────────────────
  function norm(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }

  function visibleEvents() {
    if (!data || (!state.layers.field && !state.layers.off)) return [];
    var q = norm(state.q);
    return data.events.filter(function (e) {
      if (!state.layers[offKind(e.title) ? 'off' : 'field']) return false;   // 외주 휴무·개인일정은 따로 켜고 끔
      if (state.orderOnly && data.orders && (!workEv(e) || orderOf(e) === 'done')) return false;   // 공사 일정만(휴무·개인일정·미팅은 발주와 무관)
      if (state.onlyMe && data.me) { if (!isMine(e)) return false; }
      else if (state.hidden.indexOf(e.owner || '-') >= 0) return false;
      if (state.hiddenCrew.length) {      // 시공팀 — 두 팀이 함께 간 일정은 한 팀이라도 켜져 있으면 보임
        var cs = e.crew && e.crew.length ? e.crew : [''];
        if (cs.every(function (c) { return state.hiddenCrew.indexOf(c) >= 0; })) return false;
      }
      if (q && norm(e.title + ' ' + e.owner + ' ' + (e.owner_name || '') + ' ' + (e.place || '')).indexOf(q) < 0) return false;   // 현장 주소도(11-30)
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
  // 직원 생일(11-30 부장님) — 날짜 줄에 이름만(인사카드 주민번호 앞자리의 월·일). 막대 줄은 차지하지 않음
  function bdayMap() {
    var m = {};
    if (!data || !data.birthdays || !state.layers.bday) return m;
    data.birthdays.forEach(function (b) { (m[b.day] = m[b.day] || []).push(b.name); });
    return m;
  }
  function bdayTag(names) {
    if (!names || !names.length) return '';
    return '<span class="gw-sc-bday" title="' + esc('생일: ' + names.join(', ')) + '"><i class="fas fa-cake-candles" aria-hidden="true"></i>' +
      esc(names[0] + (names.length > 1 ? ' 외 ' + (names.length - 1) : '')) + '</span>';
  }
  // ── 일정이 빈 외주 팀장님(11-30 영업 건의 — 외주 팀은 일정이 끊기지 않게 계속 채워 줘야 하는 관계) ──
  //   오늘부터 보이는 기간 끝까지, 월~토(12-02부터 토요일 포함)·쉬는 날 아닌 날만. 그날 걸친 일정 제목에 이름이 있으면(휴무·개인일정 포함) 빈 날 아님.
  //   거르기(담당자·시공팀 체크)와 상관없이 전체 일정으로 셈. 서버 재시작 전(watch_crews 없음)·일정을 못 받은 달은 안 셈
  //   (못 받았는데 셈하면 모두 '빈 팀'으로 보임)
  function idleMap() {
    var m = {};
    var watch = ((data && data.watch_crews) || []).slice().sort(function (a, b) { return a.localeCompare(b, 'ko'); });   // 가나다순(11-30 부장님)
    if (!watch.length || data.off || !data.events || (data.error && !data.events.length)) return m;
    var miss = data.missing || [];
    var hol = holidayMap();
    var from = todayIso > data.start ? todayIso : data.start;
    for (var d = parse(from), di = from; di <= data.end; d = addDays(d, 1), di = iso(d)) {
      // 외주 팀장님은 토요일도 셈(12-02 박정우 대표님 '외주팀 토요일도 적용') — 일요일·쉬는 날만 뺌
      if (d.getDay() === 0 || hol[di] || miss.indexOf(di.slice(0, 7)) >= 0) continue;
      var busy = {};
      data.events.forEach(function (e) {
        if (e.start <= di && di <= e.end) (e.crew || []).forEach(function (c) { busy[c] = 1; });
      });
      var free = watch.filter(function (c) { return !busy[c]; });
      if (free.length) m[di] = free;
    }
    return m;
  }
  // 대기를 세는 날인가 — idleMap·itIdleMap 과 같은 조건(오늘부터·일요일·쉬는 날·못 받은 달 뺌, 명단·일정을 받았을 때만)
  function idleCounted(di) {
    if (!data || data.off || !data.events || (data.error && !data.events.length)) return false;
    if (!((data.watch_crews || []).length || (data.our_crew || []).length)) return false;
    if (di < todayIso || di < data.start || di > data.end) return false;
    if (parse(di).getDay() === 0 || holidayMap()[di] || (data.missing || []).indexOf(di.slice(0, 7)) >= 0) return false;
    return true;
  }
  // 외주 팀장님·아이티가 모두 일정이 있는 날 — 초록 원 체크 + 초록 글자 '대기 없음'(12-02 부장님)
  function noIdleTag(di) {
    if (isPhone() || !idleCounted(di)) return '';
    return '<button type="button" tabindex="-1" class="gw-sc-idle none" data-day="' + di + '" title="외주 팀장님·아이티 모두 일정이 있어요"' +
      ' aria-label="' + esc(mdw(di) + ' 대기 인원 없음, 그날 보기') + '"><i class="fas fa-circle-check" aria-hidden="true"></i>대기 없음</button>';
  }
  function idleTag(di, names, it, bd) {
    // 대기 칩 하나에 아이티(인원)를 맨 앞에, 그다음 외주 팀장님 — '대기 아이티(3)·김경국·김재광 외 4명'(12-02 부장님:
    //   아이티 칩을 따로 두니 칸이 좁아 생일·이름이 잘림). 세 개까지, 나머지는 '외 n명'. 생일 있는 날은 하나만.
    //   아이티가 있고 칸이 좁은 화면(1920 등)은 CSS 가 둘 + '외 n명'으로(n3·m2). 전체 명단은 마우스·그날 창에서
    names = names || [];
    var itN = it && it.free.length ? it.free.length : 0;
    if ((!names.length && !itN) || isPhone()) return '';
    var list = (itN ? ['아이티(' + itN + ')'] : []).concat(names);
    var shown = bd ? 1 : 3;
    var nm = esc(list.slice(0, Math.min(shown, 2)).join('·'));
    var more = '';
    if (shown === 3 && list.length >= 3) {
      nm += itN ? '<span class="n3">' + esc('·' + list[2]) + '</span>' : esc('·' + list[2]);
      if (list.length > 3) more += '<span class="more m3">외 ' + (list.length - 3) + '명</span>';
      if (itN) more += '<span class="more m2">외 ' + (list.length - 2) + '명</span>';
    } else if (list.length > shown) {
      more = '<span class="more">외 ' + (list.length - shown) + '명</span>';
    }
    var tip = [];
    if (itN) tip.push('대기 중인 아이티: ' + it.free.map(function (p) { return p.full; }).join(', ') +
      (it.unnamed ? ' (이름 없는 아이티 일정 ' + it.unnamed + '건)' : ''));
    if (names.length) tip.push('대기 중인 팀장님: ' + names.join(', '));
    var say = [];
    if (itN) say.push('아이티 ' + itN + '명');
    if (names.length) say.push('팀장님 ' + names.length + '명');
    return '<button type="button" tabindex="-1" class="gw-sc-idle' + (itN ? ' has-it' : '') + '" data-day="' + di + '" title="' + esc(tip.join('\n')) + '"' +
      ' aria-label="' + esc(mdw(di) + ' 대기 중인 ' + say.join(', ') + ' 보기') + '">' +
      '<b>대기</b><span class="nm">' + nm + '</span>' + more + '</button>';
  }

  // ── 대기 중인 아이티(12-02 영업 건의 '아이티는 보기가 힘드네요 — 한 명만 들어가 있어도 대기 인원이 아니니') ──
  //   우리 시공팀 사람마다 본다. 그날 걸친 아이티 일정 제목에 이름(성 뺀 이름)이 있거나, 아무 일정 제목에 성까지 쓴 이름이
  //   있거나(휴무·개인일정), 그룹웨어 휴가가 있으면 일이 있는 날. 이름 없는 아이티 일정('아이티 2(미정)')은 누가 가는지 몰라
  //   따로 센다(건수·인원). 시공은 월~토 6일제라 아이티도 토요일까지(12-02 부장님), 쉬는 날·못 받은 달 규칙은 idleMap 과 같음. 대기 칩에 '아이티(n)'으로 함께(부장님)
  function itIdleMap() {
    var m = {};
    var crew = (data && data.our_crew) || [];
    if (!crew.length || data.off || !data.events || (data.error && !data.events.length)) return m;
    var miss = data.missing || [];
    var hol = holidayMap();
    var from = todayIso > data.start ? todayIso : data.start;
    for (var d = parse(from), di = from; di <= data.end; d = addDays(d, 1), di = iso(d)) {
      if (d.getDay() === 0 || hol[di] || miss.indexOf(di.slice(0, 7)) >= 0) continue;
      var busy = {}, unnamed = 0, unnamedN = 0;
      data.events.forEach(function (e) {
        if (!(e.start <= di && di <= e.end)) return;
        var t = e.title || '', it = (e.crew || []).indexOf('아이티') >= 0, hit = false;
        crew.forEach(function (p) {
          if (t.indexOf(p.full) >= 0 || (it && t.indexOf(p.short) >= 0)) { busy[p.short] = 1; hit = true; }
        });
        if (it && !hit) {
          unnamed++;
          var k = t.match(/아이티\s*\(?(\d+)\s*(?:\)|\(|인|명|\s|$)/);    // '아이티(2)'·'아이티 3인'·'아이티 2(미정)' — 작업량 0.5 는 아님
          unnamedN += k ? +k[1] : 0;
        }
      });
      (data.leave || []).forEach(function (l) {
        if (l.start <= di && di <= l.end) crew.forEach(function (p) { if (l.name === p.full) busy[p.short] = 1; });
      });
      var free = crew.filter(function (p) { return !busy[p.short]; });
      if (free.length) m[di] = { free: free, unnamed: unnamed, unnamedN: unnamedN };
    }
    return m;
  }
  // 보라색 뜻 — 템플릿은 재시작 뒤에 바뀌어서 화면이 바로 넣음(12-04)
  (function () {
    var sw = document.querySelector('.gw-sc-legend .gw-sc-sw.mine');
    var p = sw && sw.parentNode;
    if (!p || document.querySelector('.gw-sc-legend .gw-sc-sw.proxy')) return;
    var q = document.createElement('p');
    q.className = 'gw-sc-legend';
    q.innerHTML = '<span class="gw-sc-sw proxy" aria-hidden="true"></span>보라는 대신 올린 일정이에요.';
    p.parentNode.insertBefore(q, p.nextSibling);
  })();
  // 점선 설명도 세 줄 길이를 맞춤('개인 일정', 12-04 부장님) — 템플릿은 재시작 뒤에 바뀌어서 화면이 먼저 고침
  (function () {
    var sw = document.querySelector('.gw-sc-legend .gw-sc-sw.off-part');
    var p = sw && sw.parentNode;
    if (p && p.lastChild && p.lastChild.nodeType === 3) p.lastChild.nodeValue = '점선은 외주 개인 일정이에요.';
  })();

  // 찾기 칸 안내 — 템플릿은 재시작 뒤에 바뀌어서 화면이 바로 맞춤(11-30 부장님 '현장 이름으로만 찾는 거 맞아?')
  (function () {
    var s = $('scSearch');
    if (!s) return;
    s.placeholder = '현장·이름·공정 찾기';
    s.title = '일정 제목(현장·지역·공정·시공팀), 담당, 휴가자, 현장 주소에서 찾아요. 보고 있는 달(주) 안에서만 찾아요.';
  })();

  function holidayMap() {
    var m = {};
    (data ? data.holidays : []).forEach(function (h) { m[h.day] = h.name; });
    return m;
  }

  // 달력에 놓을 것 하나로 — {kind, start, end, ref}
  function items() {
    var out = [];
    // 팀장님 휴무·개인일정은 올린 사람의 '내 일정'(주황)이 아님 — 늘 휴무 모양(11-30 부장님 'SJ 가 올린 정건우 개인일정이 주황')
    visibleEvents().forEach(function (e) { var off = offKind(e.title); out.push({ kind: off ? 'field' : evKind(e), start: e.start, end: e.end, ev: e, off: off }); });
    visibleLeave().forEach(function (l) { out.push({ kind: 'leave', start: l.start, end: l.end, lv: l }); });
    visibleSat().forEach(function (s) { out.push({ kind: 'sat', start: s.day, end: s.day, sat: s }); });
    var order = { mine: 0, proxy: 0, field: 0, leave: 1, sat: 2 };
    // 토요일 스케줄 휴무는 그날 맨 위 줄, 그다음 휴가(연차 등), 그 아래 현장 일정(11-29 부장님) — 휴가가 등록 순서대로
    //   일정 사이에 끼어 있던 것. 줄은 먼저 놓인 막대부터 차지하므로 이 순서로 놓는다
    //   외주 팀장님·일용직의 '개인일정·휴무'도 사람이 못 나오는 날이라 휴가와 같은 줄 묶음으로(11-29 부장님) — 공사 일정은 그 아래
    var GROUP = { sat: 0, leave: 1 };
    function group(it) { return it.kind in GROUP ? GROUP[it.kind] : (it.off ? 1 : 2); }
    out.sort(function (a, b) {
      var sa = group(a), sb = group(b);
      if (sa !== sb) return sa - sb;
      return a.start < b.start ? -1 : a.start > b.start ? 1 :
        (diffDays(b.start, b.end) - diffDays(a.start, a.end)) ||
        (order[a.kind] - order[b.kind]) ||
        ((a.ev && b.ev) ? ((a.ev.all_day === b.ev.all_day ? 0 : a.ev.all_day ? -1 : 1) || (a.ev.time < b.ev.time ? -1 : a.ev.time > b.ev.time ? 1 : 0)) : 0) ||
        (label(a) < label(b) ? -1 : label(a) > label(b) ? 1 : 0);
    });
    return out;
  }
  // 사람이 못 나오는 날 일정 — '김경국 개인일정'·'이경택 : 개인 일정 휴무'·'김학현 : 건강검진 휴무'·'김태현 : 스케줄 휴가' 등.
  //   공사 낱말이 있으면 공사('… 설치 공사 건 (종연휴무)'), '주말 공사 휴무'처럼 '공사'만 있는 건 휴무로 본다
  var OFF_RE = /개인\s*(일정|휴무|정비|치료|사정)|휴무|스케줄\s*휴가|건강검진/;
  var WORK_RE = /설치|선배관|배관|타공|교체|철거|제품|공사\s*건|A\/S|세척/;
  function isOff(title) { return OFF_RE.test(title || '') && !WORK_RE.test(title || ''); }
  // 휴무(하루 못 나옴)와 개인일정(사정이 있는 날)은 모양을 나눈다(11-29 부장님 '그래도 구분해 줘야') — 휴무 진한 회색, 개인일정 옅은 회색 점선
  var FULL_OFF_RE = /휴무|스케줄\s*휴가|건강검진/;
  function offKind(title) { return !isOff(title) ? '' : (FULL_OFF_RE.test(title) ? 'full' : 'part'); }
  function kindCls(it) { return it.kind + (it.off ? ' off-' + it.off : ''); }
  var OFF_ICON = { full: '<i class="fas fa-user-slash gw-sc-off-i" aria-hidden="true"></i>', part: '<i class="fas fa-user-clock gw-sc-off-i" aria-hidden="true"></i>' };
  // 발주 표시(12-04 부장님) — 발주 완료는 초록 닫힌 상자, 발주 전은 주황 열린 상자(모양으로도 구분). 표시 없는 일정엔 아무것도 없음
  var ORDER_WORD = { done: '발주 완료', todo: '발주 전' };
  var ORDER_ICON = { done: 'fa-box', todo: 'fa-box-open' };
  function orderOf(e) { var o = e && e.order; return o && ORDER_WORD[o.state] ? o.state : ''; }
  // 발주는 공사 일정에만(12-04 부장님 — 거래처 미팅 같은 일정은 필터·개수·창에 안 보임). 공사가 이어졌거나 제목에 시공팀이 있는 일정 — 작업량 줄과 같은 기준
  function workEv(e) { return !!e && !offKind(e.title) && !!((e.projects && e.projects.length) || (e.crew && e.crew.length)); }
  function orderIcon(e) {
    var st = orderOf(e);
    return st && workEv(e) ? '<i class="fas ' + ORDER_ICON[st] + ' gw-sc-order-i ' + st + '" aria-hidden="true" title="' + ORDER_WORD[st] + '"></i> ' : '';
  }
  function evLead(it) { return it.off ? OFF_ICON[it.off] + ' ' : orderIcon(it.ev); }
  function label(it) {
    if (it.ev) return it.ev.title;
    if (it.lv) return it.lv.name + ' ' + it.lv.what;
    return satText(it.sat);
  }
  // 토요일 스케줄 휴무 — 구글 캘린더('📅 [이름, 이름] 스케줄 휴무', leave_calendar.py)와 같게 이름을 늘어놓는다(11-29 부장님).
  //   예전엔 '토요 휴무 3명'이라 눌러 봐야 누군지 알았음
  var SAT_WORD = '스케줄 휴무';    // 연차 '휴가'와 헷갈리지 않게(11-29 부장님)
  // 관리자가 정한 전체 휴무 토요일은 이름 대신 '전체'(11-29 부장님 — 12/26 이름이 다 들어가 잘렸음). 이름은 창에서
  function satWho(s) { return s.full ? '전체' : s.names.join(', '); }
  function satText(s) { return satWho(s) + ' ' + SAT_WORD + (s.full && s.note ? ' (' + s.note + ')' : ''); }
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
    if (it.ev) return evLead(it) + evText(it.ev);
    if (it.lv) return '<i class="fas fa-umbrella-beach" aria-hidden="true"></i> <b>' + esc(it.lv.name) + '</b> ' + esc(it.lv.what);
    return '<i class="fas fa-calendar-check" aria-hidden="true"></i> <b>' + esc(satWho(it.sat)) + '</b> ' + SAT_WORD +
      (it.sat.full && it.sat.note ? ' ' + esc('(' + it.sat.note + ')') : '');
  }
  function itemAria(it) {
    if (it.ev) {
      var span = it.ev.start === it.ev.end ? md(it.ev.start) : md(it.ev.start) + '부터 ' + md(it.ev.end) + '까지';
      return it.ev.title + ', ' + span + (it.ev.all_day ? '' : ' ' + hm(it.ev.time)) + (it.kind === 'mine' ? ', 내 일정' : it.kind === 'proxy' ? ', 내가 대신 올린 일정' : '') +
        (!it.off && orderOf(it.ev) && workEv(it.ev) ? ', ' + ORDER_WORD[orderOf(it.ev)] : '');
    }
    if (it.lv) return '휴가 ' + it.lv.name + ' ' + it.lv.what + ', ' + (it.lv.start === it.lv.end ? md(it.lv.start) : md(it.lv.start) + '부터 ' + md(it.lv.end) + '까지');
    return (it.sat.full ? '전체 ' + SAT_WORD + ', ' : SAT_WORD + ' ' + it.sat.names.join(', ') + ', ') + md(it.sat.day);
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
    if ($('scPage')) $('scPage').classList.remove('sc-booting');
    var fm = focusMark();
    todayIso = iso(new Date());      // 밤새 열어 둔 탭도 '오늘'이 맞게
    renderTitle();
    renderAlert();
    renderSide();
    renderMini();
    renderCal();
    renderWho();          // 달력을 그린 뒤 왼쪽 칸 높이가 정해짐 — 담당자·시공팀을 둘 다 펼칠지 다시 봄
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
    if (refreshNote) msgs.push(refreshNote);
    if (data.error || data.stale) {
      // 못 받은 달은 '받아 둔 일정'이 아니라 비어 있다고 따로(11-29 점검)
      //   stale 만 오고 error 가 없어도 받아 둔 일정이라고 알림, 받은 날이 오늘이 아니면 날짜도(11-30 점검)
      var miss = (data.missing || []).map(function (m) { return Number(m.slice(5, 7)) + '월'; }).join(', ');
      var fat = fetchedText(data.fetched_at);
      msgs.push(data.stale
        ? '구글 캘린더를 지금 읽지 못해 ' + (fat ? fat + '에 ' : '') + '받아 둔 일정을 보여 드려요.' +
          (miss ? ' ' + miss + ' 일정은 받지 못해 비어 있어요.' : '')
        : data.error);
    }
    (data.notes || []).forEach(function (n) { msgs.push(n); });
    showAlert(msgs.join(' '));
  }

  // 받은 시각·[새로 받기]는 달 제목 오른쪽에(11-29 부장님 — 달력 아래 줄은 화면을 내려야 보여서).
  //   자리(#scSync)는 여기서 만든다 — 템플릿을 고치면 재시작이 필요해서. 아래 줄(#scFoot)은 비워 둠
  // 서버 재시작 전(옛 템플릿: 제목 줄 따로) — 제목·[일정 만들기]를 달 이동 줄로 옮겨 새 모양과 같게
  (function mergeHead() {
    var head = document.querySelector('#scPage > .gw-page-head'), bar = document.querySelector('#scPage .gw-sc-bar');
    if (!head || !bar) return;
    var h1 = head.querySelector('h1'), mk = $('scCreate');
    if (h1) { h1.classList.add('gw-sc-h1'); bar.insertBefore(h1, bar.firstChild); }
    var br = document.createElement('span'); br.className = 'gw-sc-br'; br.setAttribute('aria-hidden', 'true');
    bar.insertBefore(br, h1 ? h1.nextSibling : bar.firstChild);
    if (mk) bar.appendChild(mk);
    head.remove();
  })();
  function syncBox() {
    var box = $('scSync');
    if (!box) {
      box = document.createElement('span');
      box.className = 'gw-sc-sync';
      box.id = 'scSync';
      $('scTitle').insertAdjacentElement('afterend', box);
      box.addEventListener('click', function (e) { if (e.target.closest('[data-sync]')) load(true); });
    }
    return box;
  }
  function renderFoot() {
    var f = $('scFoot');
    if (f) f.innerHTML = '';
    var box = syncBox();
    if (!data || data.off) { box.innerHTML = ''; box.hidden = true; return; }
    var at = fetchedText(data.fetched_at);      // 오늘 받은 게 아니면 '11/29 16:52'(11-30 점검)
    var how = '구글 캘린더 ‘아이티글로벌 일정공유’에서 5분마다 새로 받아요.';
    box.hidden = false;
    box.title = how + (at ? ' 지금 보이는 일정은 ' + at + ' 기준이에요.' : '');
    box.innerHTML = (at ? '<span class="gw-sc-sync-t">' + esc(at) + ' 기준</span>' : '') +
      '<button type="button" class="btn btn-sm gw-sc-icon gw-sc-sync-btn" data-sync aria-label="구글 캘린더에서 지금 새로 받기" title="지금 새로 받기">' +
      '<i class="fas fa-rotate-right" aria-hidden="true"></i></button>';
  }

  // ── 왼쪽: 달력에 표시·담당자 ───────────────────────────
  function renderSide() {
    if (!data) return;
    var r = range();
    var inRange = function (it) { return it.end >= iso(r.start) && it.start <= iso(r.end); };
    var n = {
      field: data.events.filter(function (e) { return inRange(e) && !offKind(e.title); }).length,
      off: data.events.filter(function (e) { return inRange(e) && offKind(e.title); }).length,
      leave: data.leave.filter(inRange).length,
      sat: data.sat_off.length,
      bday: (data.birthdays || []).filter(function (b) { return b.day >= iso(range().start) && b.day <= iso(range().end); }).length
    };
    if ($('scBdayRow')) $('scBdayRow').hidden = !data.birthdays;
    Array.prototype.forEach.call(document.querySelectorAll('[data-n]'), function (s) {
      var k = s.getAttribute('data-n');
      s.textContent = n[k] ? n[k] : '';
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-layer]'), function (c) {
      c.checked = !!state.layers[c.getAttribute('data-layer')];
    });
    var box = $('scOwners');
    // 나 먼저 → 이름 가나다순 → 기타 맨 끝(11-29 부장님) — 서버도 같은 순서지만 재시작 전 서버를 위해 여기서도
    var owners = (data.owners || []).slice().sort(function (a, b) {
      var k = function (o) { return [o.code ? 0 : 1, o.code && o.code === data.me ? 0 : 1, o.name || o.code || '']; };
      var x = k(a), y = k(b);
      return x[0] - y[0] || x[1] - y[1] || x[2].localeCompare(y[2], 'ko');
    });
    if (!owners.length) {
      box.innerHTML = '<p class="gw-sc-none">이 기간엔 현장 일정이 없어요.</p>';
    } else {
      box.innerHTML = owners.map(function (o) {
        var code = o.code || '-';
        var mine = o.code && o.code === data.me;
        var on = state.onlyMe && data.me ? o.code === data.me : state.hidden.indexOf(code) < 0;
        return '<label class="gw-sc-check gw-sc-owner' + (o.count ? '' : ' zero') + '"><input type="checkbox" class="form-check-input" data-owner="' + esc(code) + '"' + (on ? ' checked' : '') + '>' +
          '<span class="gw-sc-code' + (mine ? ' mine' : '') + '">' + esc(o.code || '기타') + '</span>' +
          '<span class="gw-sc-oname">' + esc(o.name || (o.code ? '' : '담당 모름')) + (mine ? ' <span class="gw-sc-me">나</span>' : '') + '</span>' +
          '<span class="gw-sc-n">' + (o.count || 0) + '</span></label>';     // 그 기간 일정이 없으면 흐린 0(시공팀과 같게, 12-04 부장님 — 빈칸은 '못 불러옴')
      }).join('');
    }
    renderCrews();
    var onlyMe = state.onlyMe && !!data.me;
    $('scOwnersMe').hidden = !data.me || onlyMe;
    // [모두 선택]/[모두 해제] 하나로 — 다 켜져 있으면 '모두 해제', 하나라도 꺼져 있으면 '모두 선택'(11-30 부장님)
    var ownerAllOn = !onlyMe && owners.every(function (o) { return state.hidden.indexOf(o.code || '-') < 0; });
    $('scOwnersAll').hidden = !owners.length;
    $('scOwnersAll').textContent = ownerAllOn ? '모두 해제' : '모두 선택';
    orderFilterRow();
    var off = (onlyMe ? 1 : state.hidden.length) + state.hiddenCrew.length + ['field', 'leave', 'sat', 'off'].filter(function (k) { return !state.layers[k]; }).length +
      (state.orderOnly && data.orders ? 1 : 0);
    var badge = $('scFilterN');
    badge.hidden = !off;
    badge.innerHTML = off ? ' ' + off + '<span class="visually-hidden">개 걸려 있음</span>' : '';
    $('scFilterBtn').classList.toggle('on', !!off);
  }

  // 필터 '발주 완료 안 된 일정만'·범례 닫힌/열린 상자 두 줄(12-04) — 발주 표시를 주는 서버일 때만 보임
  function orderFilterRow() {
    var row = $('scOrderRow');
    if (!row) {
      var after = $('scBdayRow') || document.querySelector('[data-layer="off"]');
      after = after && after.closest('label');
      if (!after) return;
      row = document.createElement('label');
      row.className = 'gw-sc-check';
      row.id = 'scOrderRow';
      row.innerHTML = '<input type="checkbox" class="form-check-input" id="scOrderOnly">' +
        '<i class="fas fa-box-open gw-sc-order-i todo gw-sc-order-sw" aria-hidden="true"></i>발주 완료 안 된 일정만<span class="gw-sc-n" id="scOrderN"></span>';
      after.parentNode.insertBefore(row, after.nextSibling);
      var lg = document.querySelectorAll('.gw-sc-legend');
      var last = lg[lg.length - 1];
      if (last) {
        // 범례 두 줄(12-04 부장님) — 모양으로 구분: 닫힌 상자=발주 완료, 열린 상자=발주 전
        [['fa-box', 'done', '닫힌 상자는 발주 완료예요.'], ['fa-box-open', 'todo', '열린 상자는 발주 전이에요.']].reduce(function (at, x) {
          var p = document.createElement('p');
          p.className = 'gw-sc-legend';
          p.setAttribute('data-order-legend', '');
          p.innerHTML = '<i class="fas ' + x[0] + ' gw-sc-order-i ' + x[1] + ' gw-sc-order-sw" aria-hidden="true"></i>' + x[2];
          at.parentNode.insertBefore(p, at.nextSibling);
          return p;
        }, last);
      }
    }
    var on = !!(data && data.orders);
    row.hidden = !on;
    Array.prototype.forEach.call(document.querySelectorAll('[data-order-legend]'), function (p) { p.hidden = !on; });
    $('scOrderOnly').checked = !!state.orderOnly;
    var n = on ? (data.events || []).filter(function (e) { return workEv(e) && orderOf(e) !== 'done'; }).length : 0;
    $('scOrderN').textContent = n ? n : '';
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
    var s = weekStart(first), e = addDays(weekStart(last), 6);
    var hol = holidayMap();
    var h = '<div class="gw-sc-mini-head"><span class="gw-sc-mini-t">' + mini.getFullYear() + '년 ' + (mini.getMonth() + 1) + '월</span>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="-1" aria-label="작은 달력 이전 달"><i class="fas fa-chevron-left" aria-hidden="true"></i></button>' +
      '<button type="button" class="btn btn-sm gw-sc-icon" data-mini="1" aria-label="작은 달력 다음 달"><i class="fas fa-chevron-right" aria-hidden="true"></i></button></div>' +
      '<div class="gw-sc-mini-grid" role="group" aria-label="날짜 고르기">';
    WD.forEach(function (w, i) { h += '<span class="gw-sc-mini-wd' + weCls(i) + '" aria-hidden="true">' + w + '</span>'; });
    for (var d = s; d <= e; d = addDays(d, 1)) {
      var di = iso(d);
      var cls = 'gw-sc-mini-d' + (d.getMonth() !== mini.getMonth() ? ' out' : '') + (di === todayIso ? ' today' : '') +
        (state.view === 'week' && di >= rs && di <= re ? ' inview' : '') + (hol[di] || d.getDay() === 0 ? ' red' : d.getDay() === 6 ? ' blue' : '');
      h += '<button type="button" class="' + cls + '" data-go="' + di + '" aria-label="' + esc(mdw(di)) + '로 가기"' +
        (di === todayIso ? ' aria-current="date"' : '') + '>' + d.getDate() + '</button>';
    }
    box.innerHTML = h + '</div>';
  }

  // ── 달 보기 — 구글처럼 여러 날 일정은 막대 하나, 칸이 넘치면 '+N개' ──
  // 한 주 줄 높이 — 달력이 화면 아래 끝까지 차게(11-29 부장님, 아래 안내 줄을 위로 옮긴 뒤). 휴대폰은 CSS 대로
  function weekHeight(weeks) {
    var cal = $('scCal');
    var docTop = cal.getBoundingClientRect().top + window.scrollY;    // 문서 기준 — 내려 본 뒤 다시 그려도 줄 수가 같게
    var avail = window.innerHeight - docTop - 16;                     // 아래 여백만
    var head = 30;                                                    // 요일 줄
    return Math.max(112, Math.floor((avail - head) / weeks) - 1);     // 1 = 주 사이 줄
  }
  // 스크롤 없이 한 화면에(11-29 부장님 '한 화면에 맞추기') — 넘치는 건 '+N개'(아래 20px 줄). 3줄 아래로는 안 줄임
  var LANE_MAX = 26, WEEK_FIXED = 48;      // 막대 기준 26px·글씨 13px(11-30 부장님 'PC 에서 칸이 작아 눈이 침침' — 제목 줄을 합쳐 늘어난 높이를 막대에)
  //   WEEK_FIXED = 날짜 줄 28 + '+N개' 줄 20(CSS 와 같게 — CSS 가 22 이던 때 6주 달이 넘쳐 스크롤됐음)
  // 줄 수 = 막대 26px 로 몇 줄 들어가나 — 어느 달이든 같은 기준(11-30 부장님 '6주인 달은 구글처럼' — 예전엔 6주인 달 막대를
  //   20px 로 얇게 해서 줄 수를 지켰음). 6주인 달은 하루에 보이는 줄이 줄고 나머지는 '+N개'.
  //   막대 높이 = 줄 수를 정한 뒤 남는 높이를 나눈 값 — 어느 달이든 '+N개' 아래가 비지 않게(11-30 부장님)
  function lanesFor(weeks) {
    if (isPhone()) return 3;
    return Math.max(3, Math.min(10, Math.floor((weekHeight(weeks) - WEEK_FIXED) / LANE_MAX)));
  }
  function laneHeight(weeks) {
    return Math.max(LANE_MAX, Math.min(34, Math.floor((weekHeight(weeks) - WEEK_FIXED) / lanesFor(weeks))));
  }
  function monthStyle(weeks) {
    if (isPhone()) return '--sc-lanes:3';
    return '--sc-lanes:' + lanesFor(weeks) + ';--sc-lh:' + laneHeight(weeks) + 'px;--sc-week-h:' + weekHeight(weeks) + 'px';
  }

  function renderMonth() {
    var cal = $('scCal');
    var r = range();
    var list = items();
    var hol = holidayMap(), bdays = bdayMap(), idle = idleMap(), itIdle = itIdleMap();
    var weeks = [];
    for (var w = r.start; w <= r.end; w = addDays(w, 7)) weeks.push(w);
    var L = lanesFor(weeks.length);
    var month = state.cur.getMonth();
    var h = '<div class="gw-sc-month" style="' + monthStyle(weeks.length) + '">';
    h += '<div class="gw-sc-wdrow" aria-hidden="true">' + WD.map(function (x, i) { return '<div class="gw-sc-wd' + weCls(i) + '">' + x + '</div>'; }).join('') + '</div>';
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
      var show = L;                              // '+N개'는 일정 줄 아래 따로(예전엔 넘치면 마지막 일정 줄을 차지)
      var more = [0, 0, 0, 0, 0, 0, 0];
      segs.forEach(function (sg) {
        if (sg.lane >= show) for (var c = sg.col; c < sg.col + sg.span; c++) more[c]++;
      });
      h += '<div class="gw-sc-week">';     // 줄 높이는 CSS(--sc-lanes·--sc-lh) — 휴대폰은 낮게
      for (var i = 0; i < 7; i++) {
        var d = addDays(ws, i), di = iso(d);
        var hn = hol[di], bd = bdays[di];
        var cnt = onDay(list, di).length;
        h += '<div class="gw-sc-day' + (i === 0 ? ' c0' : '') + weCls(d.getDay()) + (d.getMonth() !== month ? ' out' : '') + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') +
          '" style="grid-column:' + (i + 1) + '">' +
          '<button type="button" class="gw-sc-dnum" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + (bd ? ', 생일 ' + bd.join(', ') : '') + (cnt ? ', 일정 ' + cnt + '개 보기' : ', 일정 없음') + (idle[di] ? ', 대기 중인 팀장님 ' + idle[di].length + '명' : '') + (itIdle[di] ? ', 대기 중인 아이티 ' + itIdle[di].free.length + '명' : '')) + '"' +
          (di === todayIso ? ' aria-current="date"' : '') + '><span>' + (d.getDate() === 1 ? (d.getMonth() + 1) + '월 1일' : d.getDate()) + '</span></button>' +
          (hn ? '<span class="gw-sc-hol" title="' + esc(hn) + '">' + esc(hn) + '</span>' : '') + bdayTag(bd) + (idleTag(di, idle[di], itIdle[di], !!bd) || noIdleTag(di)) + '</div>';
      }
      segs.forEach(function (sg) {
        if (sg.lane >= show) return;
        // 막대·'+N개'는 Tab 으로 하나씩 돌지 않게(한 달이면 100개 넘음) — 키보드는 날짜 버튼 → 그날 목록 창
        h += '<button type="button" tabindex="-1" class="gw-sc-ev ' + kindCls(sg.it) + (sg.contL ? ' cont-l' : '') + (sg.contR ? ' cont-r' : '') +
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

  // 시공팀(11-30 부장님) — 아이티(우리 팀)·협력 팀장별 건수, 체크 풀면 그 팀 일정 숨김. 서버 재시작 전(crews 없음)엔 칸을 숨김
  function renderCrews() {
    var box = $('scCrews');
    renderWho();
    if (!box) return;
    var crews = (data && data.crews || []).slice().sort(function (a, b) {     // 아이티 → 가나다 → 기타(제목에 시공팀이 없거나 목록에 없는 팀, 11-30 부장님 '시공팀 모름'→'기타')
      var k = function (c) { return [c.name ? 0 : 1, c.name === '아이티' ? 0 : 1, c.name]; };
      var x = k(a), y = k(b);
      return x[0] - y[0] || x[1] - y[1] || x[2].localeCompare(y[2], 'ko');
    });
    if (!crews.length) { box.innerHTML = ''; return; }
    // 이 기간에 일정이 하나도 없는 외주 팀장님도 0건으로(가장 먼저 채워야 할 팀, 11-30 건의) + 오늘부터 빈 날 수(월~토)
    var idleN = {}, idle = idleMap();
    Object.keys(idle).forEach(function (d) { idle[d].forEach(function (n) { idleN[n] = (idleN[n] || 0) + 1; }); });
    if (!(data.missing || []).length) {      // 못 받은 달이 있으면 0건 팀장님을 더하지 않음(그 달에 일정이 있을 수 있음)
      ((data && data.watch_crews) || []).forEach(function (n) {
        if (!crews.some(function (c) { return c.name === n; })) crews.push({ name: n, count: 0 });
      });
    }
    crews.sort(function (a, b) {
      var k = function (c) { return [c.name ? 0 : 1, c.name === '아이티' ? 0 : 1, c.name]; };
      var x = k(a), y = k(b);
      return x[0] - y[0] || x[1] - y[1] || x[2].localeCompare(y[2], 'ko');
    });
    box.innerHTML = crews.map(function (c) {
      var on = state.hiddenCrew.indexOf(c.name) < 0;
      var nIdle = idleN[c.name] || 0;
      return '<label class="gw-sc-check gw-sc-owner' + (c.count ? '' : ' zero') + '"><input type="checkbox" class="form-check-input" data-crew="' + esc(c.name) + '"' + (on ? ' checked' : '') + '>' +
        '<span class="gw-sc-oname">' + esc(c.name || '기타') + '</span>' +
        (nIdle ? '<span class="gw-sc-idle-n" title="오늘부터 이 기간 끝까지 일정이 없는 날(일요일·쉬는 날 빼고)">대기 ' + nIdle + '일</span>' : '') +
        '<span class="gw-sc-n">' + c.count + '</span></label>';
    }).join('');
    var all = $('scCrewsAll');
    if (all) {
      all.hidden = false;
      all.textContent = crews.every(function (c) { return state.hiddenCrew.indexOf(c.name) < 0; }) ? '모두 해제' : '모두 선택';
    }
  }

  // 담당자 | 시공팀 탭 — 시공팀 자료가 없으면(재시작 전) 탭 없이 담당자만. 다른 탭에 거르기가 걸려 있으면 점으로 알림
  // 높이가 넉넉하면(QHD 등) 탭 없이 담당자·시공팀을 위아래로 둘 다 — 왼쪽 칸이 안에서 내려 보게 되면 탭으로(11-30 부장님).
  //   1400px 아래(왼쪽 칸이 [필터]로 여는 가로 칸)·휴대폰은 늘 탭
  function stackWho(wrap, tabs, on) {
    wrap.classList.toggle('stacked', on);
    wrap.classList.toggle('tabs-on', !on);
    tabs.hidden = on;
    ['scOwnerBox', 'scCrewBox'].forEach(function (id) {
      var p = $(id);
      if (!p) return;
      if (on) { p.hidden = false; p.removeAttribute('role'); } else p.setAttribute('role', 'tabpanel');
    });
  }
  function renderWho() {
    var tabs = $('scWhoTabs'), wrap = $('scWho');
    if (!tabs || !wrap) return;
    var has = !!(data && data.crews && data.crews.length);
    var crewHead = document.querySelector('#scCrewBox .gw-sc-group-head');      // 재시작 전 옛 템플릿엔 '시공팀' 머리가 없음
    if (crewHead && !crewHead.querySelector('.gw-sc-h-solo')) crewHead.insertAdjacentHTML('afterbegin', '<span class="gw-sc-h-solo">시공팀</span>');
    if (has && window.matchMedia('(min-width: 1400px)').matches) {
      stackWho(wrap, tabs, true);
      var side = $('scSide');
      if (!side || side.scrollHeight <= side.clientHeight + 1) return;
    }
    stackWho(wrap, tabs, false);
    var who = has ? state.who : 'owner';
    tabs.hidden = !has;
    wrap.classList.toggle('tabs-on', has);
    var marks = { owner: !!(state.hidden.length || state.onlyMe), crew: !!state.hiddenCrew.length };
    Array.prototype.forEach.call(tabs.querySelectorAll('[data-who]'), function (b) {
      var k = b.getAttribute('data-who'), on = k === who;
      b.setAttribute('aria-selected', String(on));
      b.tabIndex = on ? 0 : -1;
      b.classList.toggle('has-filter', marks[k]);
      var p = $(b.getAttribute('aria-controls'));
      if (p) p.hidden = !on;
    });
  }
  function setWho(k, focus) {
    state.who = k;
    savePref();
    renderWho();
    if (focus) { var b = document.querySelector('#scWhoTabs [data-who="' + k + '"]'); if (b) b.focus(); }
  }
  if ($('scWhoTabs')) {
    $('scWhoTabs').addEventListener('click', function (e) {
      var b = e.target.closest('[data-who]');
      if (b) setWho(b.getAttribute('data-who'), false);
    });
    $('scWhoTabs').addEventListener('keydown', function (e) {
      if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight' && e.key !== 'Home' && e.key !== 'End') return;
      e.preventDefault();
      setWho(e.key === 'Home' ? 'owner' : e.key === 'End' ? 'crew' : (state.who === 'owner' ? 'crew' : 'owner'), true);
    });
  }

  function filtered() {
    return !!(state.q || state.hidden.length || state.hiddenCrew.length || state.onlyMe || (state.orderOnly && !!(data && data.orders)) || !state.layers.field || !state.layers.leave || !state.layers.sat || !state.layers.off);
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
    var hol = holidayMap(), bdays = bdayMap();
    var h = '<div class="gw-sc-weekview">';
    for (var i = 0; i < 7; i++) {
      var d = addDays(r.start, i), di = iso(d);
      var hn = hol[di], bd = bdays[di];
      var todays = onDay(list, di);
      var lv = todays.filter(function (x) { return x.kind === 'leave'; });
      var sat = todays.filter(function (x) { return x.kind === 'sat'; });
      var evs = todays.filter(function (x) { return x.ev; });
      h += '<div role="group" class="gw-sc-wcol' + weCls(d.getDay()) + (di === todayIso ? ' today' : '') + (hn ? ' hol' : '') + (todays.length ? '' : ' empty') + '" aria-label="' + esc(mdw(di)) + '">' +
        '<button type="button" class="gw-sc-whead" data-day="' + di + '" aria-label="' + esc(mdw(di) + (hn ? ' ' + hn : '') + ' 일정 ' + todays.length + '개 보기') + '"' + (di === todayIso ? ' aria-current="date"' : '') + '>' +
        '<span class="gw-sc-wwd">' + WD[i] + '</span><span class="gw-sc-wnum">' + d.getDate() + '</span>' +
        (hn ? '<span class="gw-sc-hol">' + esc(hn) + '</span>' : '') + bdayTag(bd) +
        (evs.length ? '<span class="gw-sc-wcount">' + evs.length + '건</span>' : '') + '</button>' +
        '<div class="gw-sc-wbody">';
      if (lv.length) {
        h += '<div class="gw-sc-wleave">' + lv.map(function (x) {
          return '<button type="button" class="gw-sc-ev leave" data-key="' + esc(itemKey(x)) + '" aria-label="' + esc(itemAria(x)) + '">' + itemHtml(x) + '</button>';
        }).join('') + '</div>';
      }
      evs.forEach(function (x) {
        var multi = x.ev.start !== x.ev.end;
        h += '<button type="button" class="gw-sc-card ' + kindCls(x) + '" data-key="' + esc(itemKey(x)) + '" aria-label="' + esc(itemAria(x)) + '">' +
          '<span class="gw-sc-card-t">' + evLead(x) + evText(x.ev) + '</span>' +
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

  // ── 구글 일정 만들기 화면(반복 일정 등 여기서 못 하는 것) — 날짜·참석자 채워 엶 ──
  function createUrl(dayIso) {
    var c = (data && data.create) || {};
    var d = parse(dayIso);
    var u = (c.base || 'https://calendar.google.com/calendar/render?action=TEMPLATE') +
      '&dates=' + ymd(d) + '/' + ymd(addDays(d, 1));
    if (data && data.me) u += '&text=' + encodeURIComponent(data.me + ' ');
    if (c.add) u += '&add=' + encodeURIComponent(c.add).replace(/%40/g, '@').replace(/%2C/g, ',');
    return u;
  }
  function defaultDay() {
    var r = range();
    return todayIso >= iso(r.start) && todayIso <= iso(r.end) ? todayIso : iso(state.view === 'week' ? r.start : new Date(state.cur.getFullYear(), state.cur.getMonth(), 1));
  }
  function updateCreate() {
    $('scCreate').hidden = !data || !!data.off;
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
  // 저장·지우기를 기다리는 동안엔 창을 닫지 않음 — 닫힌 창에 실패 문구가 적혀 아무도 못 보거나, 늦게 온 성공이
  //   그사이 연 다른 창을 닫던 것(11-30 점검)
  var busy = null;         // 서버 답을 기다리는 창(form 객체)
  var busyAt = 0;
  function closeBlocked() {
    if (!busy || Date.now() - busyAt > 30000) return false;   // 30초 넘게 답이 없으면 닫게 둠(늦은 답은 위쪽 알림으로)
    var er = $('scfErr');
    if (er && drawer.contains(er)) er.textContent = busy.mode === 'delete' ? '지우는 중이에요… 끝나면 닫혀요.' : '저장하는 중이에요… 끝나면 닫혀요.';
    return true;
  }
  // 답이 왔을 때 창이 아직 그 입력 창을 보여 주는지 — 아니면 닫지 말고 위쪽 알림으로만
  function formShown(f0) {
    return !!f0 && form === f0 && !drawer.hidden && !!f0.el && drawer.contains(f0.el);
  }
  function closeDrawer() {
    if (closeBlocked()) return;
    form = null;
    drawer.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    var to = opener && document.contains(opener) ? opener : null;
    if (!to && openedKey) to = page.querySelector('[data-key="' + (window.CSS && CSS.escape ? CSS.escape(openedKey) : openedKey) + '"]');
    if (!to || to.offsetParent === null) { to = $('scTitle'); if (!to.hasAttribute('tabindex')) to.setAttribute('tabindex', '-1'); }
    try { to.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
    opener = null;
    openedKey = '';
    flushHeld();           // 창을 연 사이 받아 둔 자료·바꾼 작업량을 이제 달력에(11-30 점검)
  }
  drawer.addEventListener('click', function (e) {
    var mob = e.target.closest('[data-memo-open]');
    if (mob) { var mbx = $('scfDescBox'); if (mbx) mbx.hidden = false; if ($('scfMemoRow')) $('scfMemoRow').hidden = true; if ($('scfDesc')) $('scfDesc').focus(); return; }
    var mcb = e.target.closest('[data-memo-close]');
    if (mcb) {                                  // 접어도 적은 내용은 그대로 저장됨 — 버튼에 남아 있다고 표시
      var mbx2 = $('scfDescBox'), mo = drawer.querySelector('[data-memo-open]'), has = $('scfDesc') && $('scfDesc').value.trim();
      if (mbx2) mbx2.hidden = true;
      if ($('scfMemoRow')) $('scfMemoRow').hidden = false;
      if (mo) { mo.innerHTML = '<i class="fas fa-' + (has ? 'note-sticky' : 'plus') + ' me-1" aria-hidden="true"></i>' + (has ? '메모 보기 (적은 내용 있음)' : '메모 추가'); mo.focus(); }
      return;
    }
    var pmb = e.target.closest('[data-pmode]');
    if (pmb && form) {
      form.pmode = pmb.getAttribute('data-pmode');
      if (form.pmode !== 'pick' && form.proj && !form.auto) clearProj();     // 고른 공사는 풂
      syncPMode();
      var pe = $('scfErr');
      if (pe && /공사를 고르거나/.test(pe.textContent)) pe.textContent = '';
      if (form.pmode === 'pick' && $('scfProj')) $('scfProj').focus();
      return;
    }
    var smb = e.target.closest('[data-smode]');
    if (smb && form) { form.smode = smb.getAttribute('data-smode'); syncStageMode(); syncPreview(); return; }   // syncPreview 가 생길 제목도 그림
    var umb = e.target.closest('[data-umode]');
    if (umb && form) { form.umode = umb.getAttribute('data-umode'); syncStageMode(); syncPreview(); return; }   // 만든 기록(udone)은 그대로 — 다시 눌러도 겹쳐 만들지 않게
    var usb = e.target.closest('[data-ustage]');
    if (usb && form) {
      var uk = usb.getAttribute('data-ustage'), uv = usb.getAttribute('data-v');
      form.ustage[uk] = form.ustage[uk] === uv ? '' : uv;            // 다시 누르면 풂
      var row = usb.closest('.gw-sc-urow');
      Array.prototype.forEach.call(row.querySelectorAll('[data-ustage]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-v') === form.ustage[uk])); });
      var uin = row.querySelector('[data-ustage-in]');
      if (uin) uin.value = '';
      syncPreview();
      return;
    }
    var ecp = e.target.closest('[data-ec-pick]');
    if (ecp && form) { ecToggle(ecp.getAttribute('data-ec-pick'), ''); return; }
    var ecm = e.target.closest('[data-ec-member]');
    if (ecm && form) { ecToggle('', ecm.getAttribute('data-ec-member')); return; }
    if (e.target.closest('[data-ec-add]') && form) { ecAdd(); return; }
    var esb = e.target.closest('[data-es-stage]');
    if (esb && form) {
      var cur = esFind($('scfTitle').value), st = esb.getAttribute('data-es-stage');
      var eo = $('scfEsOther');
      if (eo && !eo.hidden) { eo.hidden = true; eo.value = ''; }
      esSet(cur && cur.s === st ? '' : st);
      form.esCustom = '';
      esRender();
      return;
    }
    if (e.target.closest('[data-es-other]') && form) {
      var oi2 = $('scfEsOther');
      if (!oi2) return;
      if (oi2.hidden) { oi2.hidden = false; oi2.value = (esFind($('scfTitle').value) || {}).s || ''; form.esCustom = oi2.value; oi2.focus(); }
      else {                                             // 다시 누르면 닫고 직접 적은 공정을 뺌
        if (form.esCustom) { var f2 = esFind($('scfTitle').value); if (f2 && f2.s === form.esCustom) esSet(''); }
        oi2.hidden = true; oi2.value = ''; form.esCustom = '';
      }
      esRender();
      return;
    }
    var cpk = e.target.closest('[data-crew-pick]');
    if (cpk && form) { toggleCrew(cpk.getAttribute('data-crew-pick')); return; }
    var mb = e.target.closest('[data-member]');
    if (mb && form) {
      mb.setAttribute('aria-pressed', String(mb.getAttribute('aria-pressed') !== 'true'));
      pickMember();
      return;
    }
    var so = e.target.closest('[data-stage-other]');
    if (so && form) {                                    // 공정 직접 입력 — 누르면 칸이 열리고, 다시 누르면 닫고 풂
      var oi = $('scfStageOther');
      var on = so.getAttribute('aria-pressed') !== 'true';
      so.setAttribute('aria-pressed', String(on));
      Array.prototype.forEach.call(drawer.querySelectorAll('[data-stage]'), function (b) { b.setAttribute('aria-pressed', 'false'); });
      if (oi) { oi.hidden = !on; if (!on) oi.value = ''; }
      form.stage = on && oi ? oi.value.replace(/\s+/g, ' ').trim() : '';
      if (on && oi) oi.focus();
      syncPreview();
      return;
    }
    var sg = e.target.closest('[data-stage]');
    if (sg && form) {
      var v = sg.getAttribute('data-stage');
      form.stage = form.stage === v ? '' : v;            // 다시 누르면 풂
      Array.prototype.forEach.call(drawer.querySelectorAll('[data-stage]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-stage') === form.stage)); });
      var ob = drawer.querySelector('[data-stage-other]'), oc = $('scfStageOther');
      if (ob) ob.setAttribute('aria-pressed', 'false');
      if (oc) { oc.hidden = true; oc.value = ''; }
      syncPreview();
      return;
    }
    var hi = e.target.closest('[data-hist]');
    if (hi && data) {
      var he = (data.events || []).filter(function (x) { return x.id === hi.getAttribute('data-hist'); })[0];
      if (he) { openEvent(he, null, false); return; }
    }
    var nx = e.target.closest('[data-next]');
    if (nx) { openNext(nx.getAttribute('data-next'), nx.getAttribute('data-next-day')); return; }
    var fw = e.target.closest('[data-fwl]');
    if (fw) { setFormWl(fw.getAttribute('data-fwl')); return; }
    var fh = e.target.closest('[data-fhalf]');
    if (fh) { setFormHalf(fh.getAttribute('data-fhalf')); return; }
    var po = e.target.closest('.gw-sc-popt');
    if (po) { pickProj(projHits[+po.getAttribute('data-pi')]); return; }
    if (e.target.closest('[data-proj-clear]')) { clearProj(); return; }
    if (e.target.closest('[data-close]')) { closeDrawer(); return; }
    if (e.target.closest('[data-reset]')) { resetFilters(); closeDrawer(); return; }
    var ob = e.target.closest('[data-order]');
    if (ob && curEv) { setOrder(curEv, ob.getAttribute('data-order')); return; }
    if (e.target.closest('[data-edit]') && curEv) { openForm('edit', curEv, null, curFrom); return; }
    if (e.target.closest('[data-del]') && curEv) { openDelete(curEv, curFrom); return; }
    if (e.target.closest('[data-del-ok]')) { doDelete(e.target.closest('[data-del-ok]')); return; }
    if (e.target.closest('[data-form-cancel]')) { cancelForm(); return; }
    var nw = e.target.closest('[data-new]');
    if (nw) { openForm('create', null, nw.getAttribute('data-new'), nw.getAttribute('data-new')); return; }
    var inw = e.target.closest('[data-idle-new]');
    if (inw) { newForCrew(drawer.getAttribute('data-day'), inw.getAttribute('data-idle-new')); return; }
    var iof = e.target.closest('[data-idle-off]');
    if (iof) { var dd = drawer.getAttribute('data-day'); openOffForm(dd, [iof.getAttribute('data-idle-off')], dd); return; }
    var fk = e.target.closest('[data-form-kind]');
    if (fk && form && form.mode === 'create') {
      if (busy) return;                      // 저장 중 — 창이 바뀌면 저장 뒤 닫히지 않았음(11-30 점검)
      var want = fk.getAttribute('data-form-kind'), cur = form.kind === 'off' ? 'off' : 'work';
      if (want !== cur) {
        var day0 = $('scfStart') ? $('scfStart').value : form.day, from0 = form.from;
        if (want === 'off') openOffForm(day0, [], from0); else openForm('create', null, day0, from0);
      }
      return;
    }
    var ow = e.target.closest('[data-off-who]');
    if (ow && form && form.kind === 'off') {
      var nm = ow.getAttribute('data-off-who'), i = form.who.indexOf(nm);
      if (i >= 0) form.who.splice(i, 1); else form.who.push(nm);
      ow.setAttribute('aria-pressed', String(i < 0));
      ow.removeAttribute('aria-invalid');
      syncOff();
      return;
    }
    var okd = e.target.closest('[data-off-kind]');
    if (okd && form && form.kind === 'off') {
      form.offKind = okd.getAttribute('data-off-kind');
      Array.prototype.forEach.call(drawer.querySelectorAll('[data-off-kind]'), function (b) { b.setAttribute('aria-pressed', String(b === okd)); });
      syncOff();
      return;
    }
    var b = e.target.closest('[data-back]');
    if (b) { openDay(b.getAttribute('data-back')); return; }
    var k = e.target.closest('[data-key]');
    if (k) openItem(k.getAttribute('data-key'), drawer.getAttribute('data-day'));
  });
  ['pointerover', 'focusin'].forEach(function (t) {
    page.addEventListener(t, onPreHover, { passive: true });
    drawer.addEventListener(t, onPreHover, { passive: true });
  });
  document.addEventListener('keydown', function (e) {
    if (drawer.hidden) return;
    if (e.key === 'Escape') { closeDrawer(); return; }
    if (e.key !== 'Tab') return;
    var panel = drawer.querySelector('.gw-drawer-panel');
    var f = Array.prototype.filter.call(panel.querySelectorAll('a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'),
      function (x) { return x.offsetParent !== null; });
    if (!f.length) return;
    var first = f[0], last = f[f.length - 1], cur = document.activeElement;
    if (!panel.contains(cur)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (cur === first || cur === $('scDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
  });

  // ── 복사 아이콘(12-04 부장님) — 일정 창의 날짜·프로젝트 코드·주소·연락처 값 끝. 모양은 PM 코드 복사(codeCopy.js)와 같음 ──
  //   누르면 아이콘이 잠깐 체크와 '복사했어요'로(알림 창 없음), 화면 낭독기에는 따로 알림. 못 했으면 느낌표와 '복사하지 못했어요'.
  //   12-05 부장님 '복사됐다고 보여줘야' — 예전엔 성공 때 글자가 없었고, 실패 글자는 공사 줄 꼬리표와 겹쳐 안 읽혔음
  var CP_SVG = '<svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">' +
    '<rect x="5.5" y="5.5" width="8" height="8" rx="1.5"/><path d="M10.5 3.5v-.5a1.5 1.5 0 0 0-1.5-1.5H4A1.5 1.5 0 0 0 2.5 3v5A1.5 1.5 0 0 0 4 9.5h.5"/></svg>';
  var CP_OK_SVG = '<svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M3 8.5l3.2 3L13 4.5"/></svg>';
  var CP_FAIL_SVG = '<svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M8 3v6.5M8 12.6v.2"/></svg>';
  // what = '날짜'·'프로젝트 코드'·'주소'·'연락처'·'장소'. 앞의 U+2060 은 아이콘만 다음 줄로 떨어지지 않게(긴 주소)
  function cpBtn(text, what, side) {         // side = 링크 옆(코드·연락처) — 줄이 flex 라 U+2060 없이 버튼만
    var t = String(text == null ? '' : text).trim();
    if (!t) return '';
    return (side ? '' : '<span class="gw-sc-cp-wj" aria-hidden="true">\u2060</span>') + '<button type="button" class="gw-sc-cp' + (side ? ' side' : '') + '" data-cp="' + esc(t) + '" data-cp-what="' + esc(what) + '" title="' + esc(what) + ' 복사" aria-label="' + esc(what) + ' 복사">' + CP_SVG + '</button>';
  }
  function telOnly(v) {                      // '031-000-5678 (관리실)' → 번호만. 번호 모양(0으로 시작·+82·15xx 대표번호)을 못 찾으면 적힌 그대로
    var m = String(v).match(/(?:\+82[\s-]?\(?0?|\(?0)\d{1,2}\)?[\s.-]?\d{3,4}[\s.-]?\d{4}|\b1[568]\d{2}[\s.-]?\d{4}\b/);
    return m ? m[0].trim() : String(v).trim();
  }
  // 클립보드 — 막히면(권한·창 포커스·http) 예전 방식으로 한 번 더, 그것도 안 되면 실패로(gw-finance-ecount.js 와 같은 길)
  function cpLegacy(text) {
    return new Promise(function (ok, fail) {
      var host = drawer.querySelector('.gw-drawer-panel') || document.body;     // 창 안에 둬야 포커스가 창 밖으로 안 나감
      var ta = document.createElement('textarea');
      ta.value = text; ta.setAttribute('readonly', ''); ta.setAttribute('aria-hidden', 'true'); ta.tabIndex = -1;
      ta.style.cssText = 'position:fixed;top:0;left:0;opacity:0;font-size:16px';
      host.appendChild(ta);
      var done = false;
      try { ta.select(); ta.setSelectionRange(0, text.length); done = document.execCommand('copy'); } catch (er) { done = false; }
      host.removeChild(ta);
      if (done) ok(); else fail(new Error('복사하지 못했어요.'));
    });
  }
  function cpWrite(text) {
    if (navigator.clipboard && navigator.clipboard.writeText && window.isSecureContext) {
      return navigator.clipboard.writeText(text).catch(function () { return cpLegacy(text); });
    }
    return cpLegacy(text);
  }
  function cpLive() {                        // 화면 낭독기용 — 템플릿에 없는 요소라 여기서 만듦(처음 알림부터 읽히게 미리)
    var live = $('scCopyLive');
    if (live) return live;
    var panel = drawer.querySelector('.gw-drawer-panel');
    if (!panel) return null;
    live = document.createElement('div');
    live.id = 'scCopyLive'; live.className = 'visually-hidden'; live.setAttribute('role', 'status'); live.setAttribute('aria-live', 'polite');
    panel.appendChild(live);
    return live;
  }
  cpLive();
  function cpSay(msg) {
    var live = cpLive();
    if (!live) return;
    live.textContent = '';
    setTimeout(function () { live.textContent = msg; }, 50);     // 같은 글을 잇달아 넣어도 다시 읽게
  }
  drawer.addEventListener('click', function (ev) {
    var b = ev.target.closest('.gw-sc-cp');
    if (!b) return;
    ev.preventDefault();
    var text = b.getAttribute('data-cp') || '', what = b.getAttribute('data-cp-what') || '';
    var show = function (ok) {
      if (!drawer.contains(b) || drawer.hidden) {       // 그사이 창이 바뀌었거나 닫힘 — 실패만 위쪽 알림 줄로(성공은 조용히)
        if (!ok && $('scAlert')) showAlert(what + '를 복사하지 못했어요. 다시 눌러 주세요.');
        return;
      }
      if (b._cpLine) { b._cpLine.remove(); b._cpLine = null; }
      b.innerHTML = (ok ? CP_OK_SVG : CP_FAIL_SVG) + '<span class="gw-sc-cp-tip" aria-hidden="true">' + (ok ? '복사했어요' : '복사하지 못했어요') + '</span>';
      b.classList.toggle('done', ok);
      b.classList.toggle('fail', !ok);
      // 글자가 창 오른쪽을 넘거나(휴대폰·긴 주소) 같은 줄 뒤 글자(취소된 공사 꼬리표 등)를 덮으면 값 아래 한 줄로.
      //   예전엔 아이콘 아래 말풍선이 다음 줄을 2초 덮었음(12-05 부장님) — 이제 자리를 차지해 아무것도 안 덮음
      var tip = b.querySelector('.gw-sc-cp-tip'), pn = drawer.querySelector('.gw-drawer-body');
      if (tip && pn) {
        var tr = tip.getBoundingClientRect(), hit = tr.right > pn.getBoundingClientRect().right - 8;
        for (var sib = b.nextElementSibling; sib && !hit; sib = sib.nextElementSibling) {
          var sr = sib.getBoundingClientRect();
          hit = sr.width > 0 && sr.left < tr.right && sr.right > tr.left && sr.top < tr.bottom && sr.bottom > tr.top;
        }
        var host = hit && (b.closest('.gw-sc-link-v') || b.closest('dd') || b.closest('.gw-sc-link-row'));
        if (host) {
          var line = document.createElement('span');
          line.className = 'gw-sc-cp-line' + (ok ? '' : ' fail');
          line.setAttribute('aria-hidden', 'true');        // 화면 낭독기는 cpSay 로 따로
          line.textContent = tip.textContent;
          tip.remove();
          host.appendChild(line);
          b._cpLine = line;
        }
      }
      cpSay(what + (ok ? '를 복사했어요.' : '를 복사하지 못했어요. 글자를 직접 골라 복사해 주세요.'));
      // 예전 방식의 입력 칸이 지워져 포커스가 빠졌을 때만 되돌림(그사이 다른 버튼으로 옮겼으면 그대로)
      var act = document.activeElement;
      try { if (!act || act === document.body || !drawer.contains(act)) b.focus({ preventScroll: true }); } catch (er) { /* 무시 */ }
      clearTimeout(b._cpTimer);
      b._cpTimer = setTimeout(function () {
        b.innerHTML = CP_SVG; b.classList.remove('done', 'fail');
        if (b._cpLine) { b._cpLine.remove(); b._cpLine = null; }
      }, ok ? 2000 : 3000);
    };
    cpWrite(text).then(function () { show(true); }, function () { show(false); });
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
  var curEv = null, curFrom = null;     // 창에 열린 일정(고치기·지우기 대상)과 돌아갈 날
  function openEvent(e, fromDay, hiddenByFilter) {
    var offK = offKind(e.title);
    var kind = offK ? 'field' : evKind(e);
    drawer.removeAttribute('data-day');
    openedKey = 'e:' + e.id;
    curEv = e;
    curFrom = fromDay || null;
    var canWrite = data && !data.off;
    var google = /^https:\/\/(www\.)?google\.com\/calendar\//.test(e.link || '');
    var acts = '';
    if (canWrite && e.can_edit && !e.recurring) {
      acts = '<div class="gw-sc-acts">' +
        '<button type="button" class="btn btn-primary" data-edit>고치기</button>' +
        '<button type="button" class="btn btn-outline-danger" data-del>지우기</button></div>' +
        (google ? '<a class="gw-sc-glink" href="' + esc(e.link) + '" target="_blank" rel="noopener">구글 캘린더에서 열기<span class="visually-hidden"> (새 창)</span></a>' : '');
    } else {
      acts = (google ? '<a class="btn btn-outline-secondary w-100 gw-sc-open" href="' + esc(e.link) + '" target="_blank" rel="noopener">구글 캘린더에서 열기<span class="visually-hidden"> (새 창)</span></a>' : '') +
        '<p class="gw-sc-d-note">' + (e.recurring ? '반복 일정은 구글 캘린더에서 고쳐요.'
          : '내가 만들었거나 맡은 일정만 고칠 수 있어요. 다른 일정은 관리자에게 부탁해 주세요.') + '</p>';
    }
    var h = backBtn(fromDay) +
      (hiddenByFilter ? '<p class="gw-sc-d-filter">필터 때문에 달력에는 안 보이는 일정이에요. <button type="button" class="btn btn-link btn-sm p-0" data-reset>필터 풀기</button></p>' : '') +
      '<div class="gw-sc-d-kind ' + kind + '">' + (offK ? (offK === 'full' ? '휴무' : '개인일정') : kind === 'mine' ? '내 현장 일정' : kind === 'proxy' ? '내가 대신 올린 현장 일정' : '현장 일정') + '</div>' +
        '<p class="gw-sc-d-title">' + esc(e.title) + '</p>' +
        '<dl class="gw-dl gw-sc-dl">' +
        '<div><dt>날짜</dt><dd>' + esc(spanText(e.start, e.end)) + cpBtn(spanText(e.start, e.end), '날짜') + '</dd></div>' +
        (e.all_day ? '' : '<div><dt>시간</dt><dd>' + esc(hm(e.time) + (e.time_end ? ' ~ ' + hm(e.time_end) : '')) + '</dd></div>') +
        (function () {
          // 공사 담당과 올린 사람이 다르면 둘 다 — 내 공사를 남이 올렸거나(A안) 내가 남의 공사를 대신 올린 경우(12-04 부장님)
          var po = projOwnerOf(e) || proxyFor(e);
          if (po && e.owner !== po) {
            var nm = ((data.owners || []).filter(function (o) { return o.code === po; })[0] || {}).name || '';
            return '<div><dt>담당</dt><dd><span class="gw-sc-code' + (po === data.me ? ' mine' : '') + '">' + esc(po) + '</span> ' + esc(nm) + ' <span class="gw-sc-opt">공사 담당</span></dd></div>' +
              '<div><dt>올린 사람</dt><dd>' + (e.owner ? '<span class="gw-sc-code' + (kind === 'proxy' ? ' proxy' : '') + '">' + esc(e.owner) + '</span> ' + esc(e.owner_name || '') : '알 수 없음') + '</dd></div>';
          }
          return '<div><dt>담당</dt><dd>' + (e.owner ? '<span class="gw-sc-code' + (kind === 'mine' ? ' mine' : '') + '">' + esc(e.owner) + '</span> ' + esc(e.owner_name || '') : '알 수 없음') + '</dd></div>';
        })() +
        (e.place ? '<div id="scPlaceRow"><dt>장소</dt><dd>' + esc(e.place) + cpBtn(e.place, '장소') + '</dd></div>' : '') +
        '</dl>' + '<div id="scLinkBox"></div>' + (workEv(e) && data && data.orders ? orderBox(e, canWrite) : '') +   // 발주는 작업량 다음 — 조작은 한곳에(12-04 부장님)
        // 메모는 공사 정보 아래(11-30 부장님 — 먼저 볼 것은 어느 공사·고객인지, 메모는 덧붙임)
        (stripMemo(e.desc) ? '<dl class="gw-dl gw-sc-dl gw-sc-dl-memo"><div><dt>메모</dt><dd class="gw-sc-desc">' + esc(stripMemo(e.desc)) + '</dd></div></dl>' : '') +
        acts + '<div id="scHistBox"></div>';
    openDrawer('일정', h);
    loadLink(e, canWrite && e.can_edit);
  }

  // 발주 표시(12-04 부장님) — 사무실 직원 누구나, 권한 제한 없음. 세 상태(표시 없음·발주 전·발주 완료)를 작업량처럼 글자 버튼으로,
  //   지금 상태는 눌린 버튼 하나로 보임. 아래 줄엔 누가 언제 바꿨는지만(버튼 이름을 되풀이하던 안내는 뺌, 12-04 운영 확인)
  var ORDER_BTN = [['', '표시 없음'], ['todo', '발주 전'], ['done', '발주 완료']];
  function orderNote(e) {
    var o = e.order, st = orderOf(e);
    if (!st) return '';
    var at = String(o.at || '');
    var when = at.length >= 16 ? (+at.slice(5, 7)) + '/' + (+at.slice(8, 10)) + ' ' + at.slice(11, 16) : '';
    if (o.source === 'order') return '발주서로 표시했어요' + (when ? ' · ' + when : '') + '.';
    return o.by || when ? (o.by ? o.by + ' 님이 ' : '') + (when ? when + '에 ' : '') + '표시했어요.' : '';
  }
  function orderBox(e, canWrite) {
    var st = orderOf(e);
    var btns = canWrite
      ? '<div class="gw-seg gw-sc-order-seg" role="group" aria-labelledby="scOrderLabel">' + ORDER_BTN.map(function (b) {
          return '<button type="button" class="gw-seg-btn" data-order="' + b[0] + '" aria-pressed="' + (st === b[0]) + '">' + b[1] + '</button>';
        }).join('') + '</div>'
      : '<span class="gw-sc-link-v">' + (st ? orderIcon(e) + ORDER_WORD[st] : '표시 없음') + '</span>';
    return '<div class="gw-sc-order" id="scOrderBox"><div class="gw-sc-link-row"><span class="gw-sc-link-k" id="scOrderLabel">발주</span>' + btns + '</div>' +
      '<p class="gw-sc-d-note" id="scOrderMsg" aria-live="polite">' + esc(orderNote(e)) + '</p></div>';
  }
  var orderBusy = {};
  function setOrder(e, k) {
    if (!e || orderBusy[e.id]) return;
    var cur = orderOf(e);
    var next = k || '';
    if (next === cur) return;                   // 이미 골라진 상태 — 작업량 버튼과 같이 아무 일 없음
    var box = $('scOrderBox');
    var btns = box ? box.querySelectorAll('[data-order]') : [];
    var paint = function () {
      var st = orderOf(e);
      Array.prototype.forEach.call(btns, function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-order') === st)); });
    };
    orderBusy[e.id] = true;
    Array.prototype.forEach.call(btns, function (b) { b.disabled = true; });
    var here = function () { return curEv === e && $('scOrderBox') === box; };    // 응답이 왔을 때 아직 이 일정 창인가
    var settle = function () {
      orderPatch[e.id] = { order: e.order || null, seq: seq };
      if (here()) dirty = true;                 // 창을 닫으면 달력 막대 아이콘도 새로
      else if (data) renderAll();               // 이미 닫았으면 바로(닫을 때 다시 그리기는 지나갔음)
    };
    post('/api/schedule/events/' + encodeURIComponent(e.id) + '/order', { state: next, expect: cur, title: e.title })
      .then(function (j) {
        e.order = j.order && j.order.state ? j.order : null;
        if (here() && $('scOrderMsg')) $('scOrderMsg').textContent = orderNote(e) || (orderOf(e) ? '' : '표시를 지웠어요.');
        settle();
      })
      .catch(function (er) {
        // 그사이 다른 사람이 바꿈(409) — 서버가 준 지금 표시로 맞추고 알림. 그 밖의 실패는 그대로 두고 알림
        if (er.order) { e.order = er.order.state ? er.order : null; settle(); }
        if (here() && $('scOrderMsg')) $('scOrderMsg').textContent = er.message + (er.order && orderNote(e) ? ' (' + orderNote(e) + ')' : '');
        else if (!here() && !er.order) flash('발주 표시를 저장하지 못했어요: ' + er.message, true);   // 창을 닫은 뒤 실패해도 알림
      })
      .then(function () {
        delete orderBusy[e.id];
        Array.prototype.forEach.call(btns, function (b) { b.disabled = false; });
        if (here()) paint();
      });
  }

  // 공사와 이어진 일정(자동 일정 A안, 11-29) — 공사 코드 링크, 작업량 바꾸기
  //   작업량(11-30 부장님): 많이 쓰는 0.3·0.5·0.7·하루는 버튼, 그 밖의 0.1~0.9 는 [다른 값]
  var WL = [['0.3', '0.3'], ['0.5', '0.5'], ['0.7', '0.7'], ['day', '하루'], ['', '없음']];
  var WL_OTHER = ['0.1', '0.2', '0.4', '0.6', '0.8', '0.9'];
  // 작업량 저장 중인 일정(12-05 부장님 '왜 이렇게 느리지?') — 누르면 바로 보이고 저장은 뒤에서. 한 일정에 저장은 한 번에 하나:
  //   서버가 구글에서 읽고 → 고치는 길이라, 두 요청이 겹치면 늦게 온 옛 응답이 새 값을 덮을 수 있음. 그래서 저장 중엔 버튼을 잠금
  var wlBusy = {};
  var wlMem = {};          // 하루로 바꾸며 뺀 오전·오후(일정 id → '오전'·'오후') — 하루가 아닌 값으로 돌아오면 다시 넣음
  var WL_NOTE = '제목의 작업량·시간대 자리만 바뀌어요. 하루는 (1일)로 붙고 시간대는 빠져요.';
  function wlOther(cur) {
    var on = WL_OTHER.indexOf(cur) >= 0;
    return '<select class="form-select form-select-sm gw-sc-wl-other' + (on ? ' on' : '') + '" data-wl-other aria-label="다른 작업량">' +
      '<option value="">다른 값</option>' + WL_OTHER.map(function (v) {
        return '<option value="' + v + '"' + (cur === v ? ' selected' : '') + '>' + v + '</option>';
      }).join('') + '</select>';
  }
  // 일정 → 공사 정보(11-30 부장님) — 자동 일정 연결·직원이 이어 준 것·제목으로 확실히 찾은 공사. 금액은 안 보임.
  //   어떻게 이어졌는지 꼬리표(자동으로 만든 일정·직원이 이어 준 공사 등)는 12-05 부장님 '보여 줄 의미 없음'으로 뺌 — 서버 how 값은 그대로
  function projCard(p) {
    var row = function (k, v, cp) { return v ? '<div class="gw-sc-link-row"><span class="gw-sc-link-k">' + k + '</span><span class="gw-sc-link-v">' + esc(v) + (cp ? cpBtn(v, cp) : '') + '</span></div>' : ''; };
    var span = p.start ? (p.end && p.end !== p.start ? md(p.start) + ' ~ ' + md(p.end) : md(p.start)) : '날짜 없음';
    // 연락처 — 휴대폰에서 누르면 바로 전화
    // 문서 폴더(11-30 부장님) — PC 는 탐색기(itgfolder://, PM 과 같음), 휴대폰은 탐색기가 없어 구글 드라이브 웹
    var folder = function (id) {
      if (!id || !/^[A-Za-z0-9_-]{20,}$/.test(id)) return '';
      var a = isPhone()
        ? '<a class="gw-sc-folder" href="https://drive.google.com/drive/folders/' + encodeURIComponent(id) + '" target="_blank" rel="noopener">구글 드라이브에서 열기</a>'
        : '<a class="gw-sc-folder" href="itgfolder://' + esc(id) + '" title="탐색기에서 열기 — PC 에 폴더 열기가 설치돼 있어야 해요">' +
          '<i class="fas fa-folder-open me-1" aria-hidden="true"></i>문서 폴더 열기</a>';
      return '<div class="gw-sc-link-row"><span class="gw-sc-link-k">폴더</span>' + a + '</div>';
    };
    var tel = function (v) {
      if (!v) return '';
      var n = String(v).replace(/[^\d+]/g, '');
      return '<div class="gw-sc-link-row"><span class="gw-sc-link-k">연락처</span>' +
        (n.length >= 8 ? '<a class="gw-sc-tel" href="tel:' + esc(n) + '">' + esc(v) + '</a>' + cpBtn(telOnly(v), '연락처', true) : '<span class="gw-sc-link-v">' + esc(v) + '</span>') + '</div>';
    };
    return '<div class="gw-sc-proj">' +
      '<div class="gw-sc-link-row"><span class="gw-sc-link-k">공사</span>' +
      '<a href="/projects?search=' + encodeURIComponent(p.code) + '&fresh=1">' + esc(p.code) + '</a>' + cpBtn(p.code, '프로젝트 코드', true) +
      (p.cancel ? '<span class="gw-sc-link-tag warn">취소된 공사</span>' : '') + '</div>' +
      row('내용', p.what) + row('고객', p.contact || p.client) + tel(p.phone) + row('현장', p.addr, '주소') + row('기간', span) + folder(p.folder) + '</div>';
  }
  function loadLink(e, canWrite) {
    cachedJson(linkUrl(e))
      .catch(function () {          // 못 읽었으면 '이어진 공사 없음'처럼 보이지 않게 한 줄(11-30 점검)
        var fb = $('scLinkBox');
        if (fb && curEv === e) fb.innerHTML = '<p class="gw-sc-d-note gw-sc-link-fail" role="status">공사 정보를 불러오지 못했어요.</p>';
        return null;
      })
      .then(function (j) {
        var box = $('scLinkBox');
        if (!box || curEv !== e || !j) return;
        var projs = j.projects || [];
        var ln = j.link;
        // 작업량(11-30 부장님 '어떤 건 뜨고 어떤 건 안 뜸') — 예전엔 공사 연결 기록이 있는 일정만. 이제 현장 일정(공사·시공팀이 보이는
        //   일정)이면 모두: 연결 기록이 있으면 그 길로, 없으면 일정 고치기와 같은 길로 제목의 작업량만 바꿈. 고칠 수 없으면 값만 글자로
        var fieldEv = !offKind(e.title) && !!(ln || projs.length || (e.crew && e.crew.length));
        var wlCur = ln ? ln.workload : titleWl(e.title);
        var wlLabel = function (w) { return w === 'day' ? '하루' : w; };
        // 시간대(오전·오후, 12-05 부장님 '오전 오후 설정하는 곳은 어딨어?' — 있는 일정의 작업량·시간대는 이 창에서만).
        //   공사와 이어진 일정은 서버가 half 를 받아야 해서 받는 서버(form 4)일 때만 보임 — 재시작 전엔 숨겨 조용히 빠지는 일 없게
        var halfOk = !!(data && data.form >= 4);
        var halfCur = halfOf(stripOwner(e.title, e.owner));
        if (!ln && !projs.length && !j.unrelated && !(fieldEv && (canWrite || wlCur))) return;
        var h = '<div class="gw-sc-link">';
        if (j.unrelated && !projs.length) h += '<div class="gw-sc-link-row"><span class="gw-sc-link-k">공사</span><span class="gw-sc-link-v">공사와 관계없는 일정</span></div>';
        if (projs.length) h += projs.map(projCard).join('');
        else if (ln) h += '<div class="gw-sc-link-row"><span class="gw-sc-link-k">공사</span>' +      // 재시작 전 서버(공사 정보 없음)
          '<a href="/projects?search=' + encodeURIComponent(ln.code) + '&fresh=1">' + esc(ln.code) + '</a>' + cpBtn(ln.code, '프로젝트 코드', true) + '</div>';
        if (fieldEv && canWrite) {
          h += '<div class="gw-sc-link-row"><span class="gw-sc-link-k" id="scWlLabel">작업량</span>' +
            '<div class="gw-seg gw-sc-wl" role="group" aria-labelledby="scWlLabel">' + WL.map(function (w) {
              return '<button type="button" class="gw-seg-btn" data-wl="' + w[0] + '" aria-pressed="' + (wlCur === w[0]) + '">' + w[1] + '</button>';
            }).join('') + '</div>' + wlOther(wlCur) + '</div>' +
            // 시간대 — 만들기 창과 같은 모양·규칙(하루면 숨김, 다시 누르면 풀림)
            '<div class="gw-sc-link-row" id="scHalfRow"' + (!halfOk || wlCur === 'day' ? ' hidden' : '') + '><span class="gw-sc-link-k" id="scHalfLabel">시간대</span>' +
            '<div class="gw-seg gw-sc-wl" role="group" aria-labelledby="scHalfLabel">' + HALVES.map(function (x) {
              return '<button type="button" class="gw-seg-btn" data-half="' + x + '" aria-pressed="' + (halfCur === x) + '">' + x + '</button>';
            }).join('') + '</div></div>' +
            '<p class="gw-sc-d-note" id="scWlMsg" aria-live="polite">' + (halfOk ? WL_NOTE : '제목의 작업량 숫자만 바뀌어요. 하루는 (1일)로 붙어요.') + '</p>';
        } else if (fieldEv && (wlCur || halfCur)) {
          h += '<div class="gw-sc-link-row"><span class="gw-sc-link-k">작업량</span><span class="gw-sc-link-v">' +
            esc([halfCur && wlCur !== 'day' ? halfCur : '', wlCur ? wlLabel(wlCur) : ''].filter(Boolean).join(' ')) + '</span></div>';
        }
        box.innerHTML = h + '</div>';
        // 장소가 공사 정보의 '현장' 주소와 같으면 위 장소 줄은 숨김(같은 주소가 두 번, 11-30 부장님)
        var pr = $('scPlaceRow'), pl = String(e.place || '').replace(/\s+/g, '');
        if (pr && pl && projs.some(function (p) { var a = String(p.addr || '').replace(/\s+/g, ''); return a && (a.indexOf(pl) === 0 || pl.indexOf(a) === 0); })) pr.hidden = true;
        loadHist(e, ln ? ln.code : (projs[0] && projs[0].code));
        if (!(fieldEv && canWrite)) return;
        // 연결 기록이 없는 일정 — 일정 고치기와 같은 길(그사이 바뀌었으면 서버가 409 로 막음). 설명은 받은 그대로 보냄.
        //   시간대를 바꿀 때만 제목의 오전·오후 자리를 화면이 먼저 바꿔 보냄(안 바꿀 땐 'SH 오전 아이티' 같은 옛 모양 그대로)
        function wlByEdit(wl, hNew) {
          var t = stripOwner(e.title, e.owner);
          return post('/api/schedule/events/' + encodeURIComponent(e.id) + '/edit', {
            title: hNew == null ? t : withHalf(t, hNew), owner: e.owner || '', start: e.start, end: e.end || e.start,
            all_day: !!e.all_day, time: e.time || '', time_end: e.time_end || '', place: e.place || '', desc: e.desc || '',
            workload: wl, expect: e.updated || '', expect_sig: contentSig(e)
          }).then(function (j2) {
            if (j2.event) { Object.assign(e, j2.event); }
            return { title: j2.event && j2.event.title };
          });
        }
        // 지금 이 일정 창의 작업량 칸 — 저장 중 창을 닫았거나 다른 일정을 열었으면 null(같은 일정을 다시 열었으면 새 칸)
        var liveBox = function () {
          var bx = $('scLinkBox');
          return !drawer.hidden && curEv && curEv.id === e.id && bx && bx.querySelector('[data-wl]') ? bx : null;
        };
        var paintWl = function (bx, w, hv, lock) {
          bx.querySelectorAll('[data-wl]').forEach(function (x) { x.setAttribute('aria-pressed', String(x.getAttribute('data-wl') === w)); });
          bx.querySelectorAll('[data-half]').forEach(function (x) { x.setAttribute('aria-pressed', String(x.getAttribute('data-half') === hv)); });
          var o = bx.querySelector('[data-wl-other]');
          if (o) { o.value = WL_OTHER.indexOf(w) >= 0 ? w : ''; o.classList.toggle('on', !!o.value); }
          var hr = bx.querySelector('#scHalfRow');
          if (hr) hr.hidden = !halfOk || w === 'day';
          bx.querySelectorAll('[data-wl], [data-wl-other], [data-half]').forEach(function (x) { x.disabled = !!lock; });
        };
        // 안내 — 실패(err)일 때만 빨간 글씨·느낌표(12-05 부장님 '회색 작은 글씨라 눈에 덜 띔'). 성공·저장 중은 회색 그대로
        var say = function (msg, err) {
          var m = liveBox() && $('scWlMsg');
          if (!m) return false;
          m.classList.toggle('is-err', !!err);
          m.innerHTML = (err ? '<i class="fas fa-circle-exclamation me-1" aria-hidden="true"></i>' : '') + esc(msg);
          return true;
        };
        // 제목을 창·달력에 — 받은 자료가 따라올 때까지 이 모습으로(keepSaved), 이 창에서 [고치기]도 이 제목 기준
        var showTitle = function (t) {
          e.title = t;
          var td = liveBox() && drawer.querySelector('.gw-sc-d-title');
          if (td) td.textContent = t;
          keepSaved(Object.assign({}, e), null);
          if (data && data.events) { applySavedEvents(); renderAll(); }
        };
        var domState = function (bx) {
          var pw = bx.querySelector('[data-wl][aria-pressed="true"]'), ob = bx.querySelector('[data-wl-other]'), ph = bx.querySelector('[data-half][aria-pressed="true"]');
          return { wl: pw ? pw.getAttribute('data-wl') : (ob && ob.value) || '', half: ph ? ph.getAttribute('data-half') : '' };
        };
        // 다시 연 같은 일정 창이면 저장이 끝날 때까지 잠근 채로
        if (wlBusy[e.id]) { paintWl(box, wlBusy[e.id].wl, wlBusy[e.id].half, true); say('저장하고 있어요.'); }
        // 작업량(wl)·시간대(hv) 바꾸기 — 둘 중 바뀐 것만. 하루로 바꾸면 오전·오후는 빼고 기억했다가, 하루가 아닌 값으로 돌아오면 다시 넣음
        function sendWl(wl, hv) {
          var bx = liveBox();
          if (!bx || wlBusy[e.id]) return;
          var cur = domState(bx);
          if (hv === undefined) hv = wl === 'day' ? '' : (cur.half || (halfOk && wlMem[e.id]) || '');
          if (!halfOk) hv = cur.half;
          if (wl === cur.wl && hv === cur.half) return;
          var hChanged = hv !== cur.half;
          var was = { wl: cur.wl, half: cur.half, title: e.title, saved: saved[e.id], lnWl: ln && ln.workload, mem: wlMem[e.id] };
          if (wl === 'day' && cur.half) wlMem[e.id] = cur.half;
          else if (hChanged || wl !== 'day') delete wlMem[e.id];
          var what = wl === cur.wl ? '시간대' : '작업량';
          wlBusy[e.id] = { wl: wl, half: hv };
          paintWl(bx, wl, hv, true);
          say('저장하고 있어요.');
          // 요청을 먼저 만듦 — wlByEdit 은 지금 제목·내용 서명(expect_sig)을 보내서, 미리 보기 제목을 먼저 넣으면 늘 409 가 남
          // 하루면 시간대 빼기를 늘 같이 — 구글 제목에만 오전·오후가 남아 있어도 '(오후1일)'이 되지 않게(12-05 점검)
          var sendHalf = hChanged || (halfOk && wl === 'day');
          var body = { code: ln && ln.code, event_id: e.id, workload: wl };
          if (sendHalf) body.half = hv;
          var req = ln ? post('/api/schedule/links/workload', body).then(function (r) {
            // 시간대를 보냈는데 서버가 'half' 를 안 돌려줌 = 재시작 전 서버(숫자만 바뀌었을 수 있음) — 저장된 척하지 않음
            if (sendHalf && !('half' in r)) {
              var ue = new Error('작업량은 바뀌었을 수 있어요. 새로 고쳐 확인한 뒤 다시 해 주세요.');
              ue.unsure = true;
              throw ue;
            }
            return r;
          }) : wlByEdit(wl, sendHalf ? hv : null);
          var pre = withWl(e.title, wl);
          if (hChanged) pre = withHalf(pre, hv);
          if (pre !== e.title) showTitle(pre);
          var done = function () { delete wlBusy[e.id]; var b2 = liveBox(); if (b2) paintWl(b2, wlCur, halfCur, false); };
          // 성공·실패 두 갈래를 따로(then(ok, fail)) — 성공 뒤 그리기에서 오류가 나도 '못 바꿨어요'로 되돌리지 않게.
          //   잠금 풀기(done)는 어느 쪽이든 먼저 — 그리기 오류로 이 일정 작업량이 새로 고칠 때까지 잠기지 않게(12-05 점검)
          req.then(function (r) {
            wlCur = wl;
            // 버튼은 서버가 실제로 만든 제목 기준(사람이 구글에서 고친 제목이면 보낸 값과 다를 수 있음)
            halfCur = ln && typeof r.half === 'string' ? r.half : r.title ? halfOf(stripOwner(r.title, e.owner)) : hv;
            if (ln) ln.workload = wl;
            done();
            say(what + (what === '시간대' ? '를' : '을') + ' 바꿨어요.');
            dirty = true;
            try { if (r.title) showTitle(r.title); }   // 서버가 만든 제목이 맞음(미리 보기와 다르면 이걸로)
            finally { load(true, true); }
          }, function (er) {
            // 되돌림 — 버튼·창 제목·달력 막대를 누르기 전 값으로, 이유는 그 자리(창을 닫았으면 위쪽 알림).
            //   그사이 다시 연 창에서 [고치기]로 제목을 바꿨으면(지금 제목이 내 미리 보기가 아님) 그건 덮지 않음
            wlCur = was.wl;
            halfCur = was.half;
            if (ln) ln.workload = was.lnWl;
            if (was.mem) wlMem[e.id] = was.mem; else delete wlMem[e.id];
            done();
            var why = er.unsure ? '시간대는 저장하지 못했어요. ' + er.message     // 옛 서버 — 작업량만 저장됐을 수 있어 '되돌렸어요'라고 하지 않음
              : what + (what === '시간대' ? '를' : '을') + ' 바꾸지 못해 원래대로 돌려 놓았어요. ' + er.message;
            if (!say(why, true)) flash(why, true);
            try {
              if (e.title === pre) e.title = was.title;
              var sv = saved[e.id];
              if (sv && sv.ev && sv.ev.title === pre) { if (was.saved) saved[e.id] = was.saved; else delete saved[e.id]; }
              var td = liveBox() && drawer.querySelector('.gw-sc-d-title');
              if (td && td.textContent === pre) td.textContent = was.title;
              if (data && data.events) {
                data.events.forEach(function (x) { if (x.id === e.id && x.title === pre) x.title = was.title; });
                renderAll();
              }
            } finally { load(true, true); }         // 연결이 끊겼으면 저장됐을 수도 있어 — 새로 받아 서버 값으로 맞춤
          });
        }
        box.addEventListener('click', function (ev) {
          var hb = ev.target.closest('[data-half]');
          if (hb) {                                  // 누른 걸 다시 누르면 풀림
            var bx = liveBox();
            if (bx) { var cs = domState(bx), x = hb.getAttribute('data-half'); sendWl(cs.wl, cs.half === x ? '' : x); }
            return;
          }
          var b = ev.target.closest('[data-wl]');
          if (!b || b.getAttribute('aria-pressed') === 'true') return;
          sendWl(b.getAttribute('data-wl'));
        });
        var other = box.querySelector('[data-wl-other]');
        if (other) other.addEventListener('change', function () { if (other.value) sendWl(other.value); });
      });
  }

  // ── 이 공사 일정 이력(11-30 부장님) — 직원이 이어 둔 일정만(제목 짐작은 틀릴 수 있어 뺌), 날짜순, 작업량 합계, [다음 일정 만들기] ──
  var STAGES = ['선배관', '제품 설치', '마무리', '철거·이전', '타공', '덕트', 'A/S·점검', '세척'];
  var STAGE_RE = [['선배관', /선배관|배관/], ['마무리', /마무리/], ['철거·이전', /철거|이전|이설/], ['타공', /타공/],
    ['덕트', /덕트|급기|환기/], ['A/S·점검', /A\/?S|점검|수리|누수|누설/], ['세척', /세척/], ['제품 설치', /제품|설치/]];
  function stageOf(t) {
    t = t || '';
    for (var j = 0; j < STAGES.length; j++) if (t.indexOf(STAGES[j]) >= 0) return STAGES[j];   // 고른 공정 낱말이 먼저('제품 설치 … 급기 팬'이 덕트로 보이던 것)
    for (var i = 0; i < STAGE_RE.length; i++) if (STAGE_RE[i][1].test(t)) return STAGE_RE[i][0];
    return '';
  }
  function wlDays(t) { var w = titleWl(t); return w === 'day' ? 1 : (w ? parseFloat(w) : 0); }
  function loadHist(e, code) {
    if (!(data && data.form >= 3) || !code) return;
    cachedJson(histUrl(code))
      .catch(function () {          // 못 읽었으면 이력이 없는 것처럼 비우지 않고 알림(11-30 점검)
        var fb = $('scHistBox');
        if (fb && curEv === e) fb.innerHTML = '<p class="gw-sc-d-note" role="status">이력을 불러오지 못했어요.</p>';
        return null;
      })
      .then(function (j) {
        var box = $('scHistBox');
        if (!box || curEv !== e || !j) return;
        var list = ((j && j.events) || []).slice().sort(function (a, b) { return a.start < b.start ? -1 : a.start > b.start ? 1 : 0; });
        if (!list.length) { box.innerHTML = ''; return; }
        var sum = 0, noWl = 0, last = '';
        list.forEach(function (x) { var d = wlDays(x.title); if (d) sum += d; else noWl++; if ((x.end || x.start) > last) last = x.end || x.start; });
        var known = {};
        (data.events || []).forEach(function (x) { known[x.id] = true; });
        var named = {};      // 공정 분리 공사 — 등록 때 적은 공정 이름이 먼저(12-04 부장님, 제목 짐작은 '이전설치'를 '철거·이전'으로 읽었음)
        ((j && j.stages) || []).forEach(function (s) { if (s.event_id && s.stage) named[s.event_id] = s.stage; });
        var items = list.map(function (x) {
          var cur = x.id === e.id, past = (x.end || x.start) < todayIso;
          var span = shortMd(x.start) + (x.end && x.end !== x.start ? '~' + shortMd(x.end) : '');
          var st = named[x.id] || stageOf(x.title);
          var inner = '<span class="gw-sc-hist-d">' + esc(span) + '</span>' + (st ? '<span class="gw-sc-hist-s">' + esc(st) + '</span>' : '') +
            '<span class="gw-sc-hist-t">' + esc(x.title) + '</span>' + (x.origin === 'auto' ? '<span class="gw-sc-link-tag">메인</span>' : '');
          return '<li class="gw-sc-hist-i' + (cur ? ' cur' : '') + (past && !cur ? ' past' : '') + '">' +
            (known[x.id] && !cur ? '<button type="button" data-hist="' + esc(x.id) + '">' + inner + '</button>'
              : '<div' + (cur ? ' aria-current="true"' : '') + '>' + inner + (cur ? '<span class="gw-sc-link-tag">지금 보는 일정</span>' : '') + '</div>') + '</li>';
        }).join('');
        var canCreate = !data.off && $('scCreate') && !$('scCreate').hidden;
        var nextDay = iso(addDays(parse(last), 1));
        box.innerHTML = '<section class="gw-sc-hist" aria-labelledby="scHistH">' +
          '<h3 class="gw-sc-hist-h" id="scHistH">' + esc(code) + ' 공사 일정 <span>' + list.length + '개' +
            (sum ? ' · 작업량 합계 ' + (Math.round(sum * 10) / 10) + '일' : '') + '</span></h3>' +
          '<ol class="gw-sc-hist-list">' + items + '</ol>' +
          (noWl && sum ? '<p class="gw-sc-d-note">작업량이 안 적힌 일정 ' + noWl + '개는 합계에서 빠졌어요.</p>' : '') +
          (canCreate ? '<button type="button" class="btn btn-outline-secondary w-100 mt-2" data-next="' + esc(code) + '" data-next-day="' + esc(nextDay) + '">' +
            '<i class="fas fa-plus me-1" aria-hidden="true"></i>다음 일정 만들기</button>' : '') + '</section>';
      });
  }
  // [다음 일정 만들기] — 같은 공사·시공팀·주소를 채운 만들기 창, 날짜는 마지막 일정 다음 날
  //   공사를 먼저 받아 온 뒤 창을 엶 — 못 받았으면 빈 창을 조용히 열지 않고 알림(11-30 점검)
  function openNext(code, day) {
    var back = curEv, backFrom = curFrom;
    var nb = drawer.querySelector('[data-next]');
    if (nb) { if (nb.disabled) return; nb.disabled = true; }
    var stillHere = function () { return !drawer.hidden && curEv === back && (!nb || drawer.contains(nb)); };
    getJson('/api/schedule/projects?q=' + encodeURIComponent(code)).then(function (j) {
      if (!stillHere()) return;      // 그사이 다른 창으로 갔으면 그만
      var p = (j.projects || []).filter(function (x) { return x.code === code; })[0];
      openForm('create', null, day, null);
      form.back = back; form.backFrom = backFrom;      // [취소]면 보던 일정 창으로
      if (p) pickProj(p);
      else if ($('scfProjHelp')) $('scfProjHelp').textContent = code + ' 공사를 찾지 못했어요. 공사 칸에서 다시 찾아 주세요.';
    }).catch(function () {
      if (!stillHere()) return;
      if (nb) nb.disabled = false;
      flash('공사 정보를 불러오지 못해 다음 일정 창을 열지 못했어요. 잠시 뒤 다시 눌러 주세요.', true);
    });
  }

  // 구글 설명의 공사 정보 네 줄(프로젝트 코드·공사 내용·고객명·연락처)·자동 일정 끝 줄은 그룹웨어 화면에선 숨김 —
  //   공사 정보 칸에 이미 나오고, 저장할 때 서버가 다시 붙임(서버 auto_calendar.strip_memo 와 같게, 11-30 부장님)
  var MEMO_KEYS = /^\s*(프로젝트 코드|공사 내용|고객명|연락처):/;
  function stripMemo(d) {
    return String(d || '').split('\n').filter(function (l) {
      return !MEMO_KEYS.test(l) && l.trim() !== '그룹웨어 공사 등록으로 자동으로 만든 일정이에요.';
    }).join('\n').trim();
  }

  // 일정 내용 표(제목·시작·끝·종일·시간·장소·직원 메모) — 서버 gw_schedule.content_sig 와 같게. 고친 시각만 다르면 막지 않게
  //   시간·장소만 바꾼 저장도 '따라왔는지' 알 수 있게 칸을 늘림(11-30 점검)
  function contentSig(e) {
    return [e.title || '', e.start || '', e.end || '', e.all_day ? '1' : '0', e.time || '', e.time_end || '', e.place || '', stripMemo(e.desc)].join('|');
  }
  // 방금 만들거나 고치거나 지운 일정 — 구글이 일정공유 캘린더로 옮기는 데 30초~1분 걸려(11-30 저장 시험), 그동안 받은
  //   자료에 없거나 옛 모습이면 화면에서만 맞춰 보여 줌. 받은 자료가 따라오거나 6분 지나면 그만
  //   (2분이면 서버가 들고 있는 옛 사본이 더 오래 남아 만든 일정이 사라졌다 다시 나타났음, 11-30 점검)
  var SAVED_MS = 6 * 60 * 1000;
  var saved = {};
  function keepSaved(ev, goneId, goneEv) {
    if (ev) saved[ev.id] = { ev: ev, at: Date.now() };
    if (goneId) saved[goneId] = { gone: true, at: Date.now(), s: goneEv && goneEv.start, e: goneEv && goneEv.end };
  }
  function applySaved(reqSeq) {
    if (!data || !data.events) return;
    applySavedEvents();
    applyOrderPatch(reqSeq);
  }
  // 발주 표시는 구글 밖(우리 DB) — 바꾼 뒤 시작한 받기(요청 번호가 더 큼)는 서버 값이 맞고, 그 전에 시작한 받기
  //   (창을 연 사이 받아 둔 자료 등)는 옛 표시라 방금 바꾼 걸로 덮음(12-04 점검: 닫으면 아이콘이 사라졌음)
  var orderPatch = {};
  function applyOrderPatch(reqSeq) {
    if (!data || !data.events) return;
    Object.keys(orderPatch).forEach(function (id) {
      var p = orderPatch[id];
      if (reqSeq && reqSeq > p.seq) { delete orderPatch[id]; return; }
      data.events.forEach(function (x) { if (x.id === id) x.order = p.order; });
    });
  }
  function applySavedEvents() {
    Object.keys(saved).forEach(function (id) {
      var s = saved[id];
      if (Date.now() - s.at > SAVED_MS) { delete saved[id]; return; }
      var i = -1;
      data.events.forEach(function (x, k) { if (x.id === id) i = k; });
      if (s.gone) {
        if (i >= 0) data.events.splice(i, 1);
        // 다른 달을 받은 자료에 없다고 걷으면, 돌아왔을 때 서버의 옛 사본에 지운 일정이 다시 보였음(11-30 점검)
        else if (!s.s || (s.s <= data.end && s.e >= data.start)) delete saved[id];
        return;
      }
      if (i < 0) { if (s.ev.start <= iso(range().end) && s.ev.end >= iso(range().start)) data.events.push(s.ev); }
      else if (contentSig(data.events[i]) !== contentSig(s.ev)) {
        var srvOrder = data.events[i].order;          // 발주 표시는 구글 사본이 아니라 받은 자료(서버 DB) 값을 따름
        data.events[i] = s.ev;
        if (srvOrder) s.ev.order = srvOrder; else delete s.ev.order;
      }
      else delete saved[id];
    });
  }
  // 우리 시공팀(아이티) 이름 버튼(11-30 부장님) — 시공팀 칸이 '아이티…'면 보임. 고르면 '아이티(인원) 이름,이름'으로 채움
  // 시공팀 칸 나누기 — 협력 팀장님(버튼 목록에 있는 이름)·직접 적은 이름·아이티 부분('아이티' 또는 '아이티(2) 태현,상흔')
  function crewPickList() { return ((data && (data.crew_pick || data.crew_names)) || []).filter(function (c) { return c !== '아이티'; }); }
  var IT_PART = /아이티(?:\(\d+\)\s+[^\s,()]+(?:,[^\s,()]+)*)?/;
  function parseCrew(v) {
    v = String(v || '');
    var m = IT_PART.exec(v), it = m ? m[0].trim() : '';
    var rest = m ? v.slice(0, m.index) + ',' + v.slice(m.index + m[0].length) : v;
    var names = crewPickList(), outs = [], extras = [];
    rest.split(/[,·+\/]/).forEach(function (t) {
      t = t.trim();
      if (!t || outs.indexOf(t) >= 0 || extras.indexOf(t) >= 0) return;          // 같은 이름 두 번은 한 번(11-30 흐름 점검)
      if (it && /^아이티/.test(t)) return;                                       // 아이티를 두 번 적은 것
      var ws = t.split(/\s+/);
      // '김재광 남진열'처럼 띄어 쓴 이름이 모두 팀장님이면 한 분씩(공사를 고르면 시공자가 이 모양으로 채워짐, 11-30)
      if (ws.length > 1 && ws.every(function (w) { return names.indexOf(w) >= 0; })) { ws.forEach(function (w) { if (outs.indexOf(w) < 0) outs.push(w); }); return; }
      (names.indexOf(t) >= 0 ? outs : extras).push(t);
    });
    return { outs: outs, extras: extras, it: it };
  }
  function composeCrew(p) { return p.outs.concat(p.extras).concat(p.it ? [p.it] : []).join(', '); }
  function toggleCrew(name) {
    var inp = $('scfCrew');
    if (!inp) return;
    var p = parseCrew(inp.value);
    if (name === '아이티') p.it = p.it ? '' : '아이티';
    else {
      var i = p.outs.indexOf(name);
      if (i >= 0) p.outs.splice(i, 1); else p.outs.push(name);
    }
    inp.value = composeCrew(p);
    syncMembers();
    syncPreview();
    checkCrew();
  }
  // 우리 시공팀(아이티) 이름 버튼(11-30 부장님) — 시공팀에 아이티가 있으면 보임. 고르면 아이티 부분만 '아이티(인원) 이름,이름'으로
  function syncMembers() {
    var box = $('scfMembers'), inp = $('scfCrew');
    var list = (data && data.our_crew) || [];
    if (!inp) return;
    var v = inp.value.trim();
    var p = parseCrew(v);
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-crew-pick]'), function (b) {
      var n = b.getAttribute('data-crew-pick');
      b.setAttribute('aria-pressed', String(n === '아이티' ? !!p.it : p.outs.indexOf(n) >= 0));
    });
    var many = $('scfCrewMany');
    if (many) many.hidden = p.outs.length + p.extras.length + (p.it ? 1 : 0) < 2;
    syncStageMode();
    if (!box) return;
    var on = !!list.length && !!p.it;
    box.hidden = !on;
    if (!on) return;
    var itNames = p.it.replace(/^아이티(\(\d+\))?/, '');
    box.innerHTML = '<span class="gw-sc-members-k">누가 가나요</span>' + list.map(function (m) {
      var sel = new RegExp('(^|[\\s,(+])' + m.short + '($|[\\s,)+])').test(itNames);
      return '<button type="button" class="gw-sc-chip" data-member="' + esc(m.short) + '" aria-pressed="' + sel + '">' + esc(m.short) + '</button>';
    }).join('');
  }
  function pickMember() {
    var picked = Array.prototype.filter.call(drawer.querySelectorAll('[data-member]'), function (b) { return b.getAttribute('aria-pressed') === 'true'; })
      .map(function (b) { return b.getAttribute('data-member'); });
    var p = parseCrew($('scfCrew').value);
    p.it = picked.length ? '아이티(' + picked.length + ') ' + picked.join(',') : '아이티';
    $('scfCrew').value = composeCrew(p);
    syncPreview();
    checkCrew();
  }
  // 시공팀 겹침·휴무 알림(11-30 점검 B) — 만들기 창의 시공팀이 그 날짜에 이미 일정이 있거나 휴무·개인일정이면 알림.
  //   지금 받아 둔 달 안에서만 봄(다른 달 날짜는 그 달로 넘기면 보임)
  function checkCrew() {
    var n = $('scfCrewNote');
    // 고치기(12-02 부장님) — 날짜·시공팀을 바꿀 때 겹쳐도 몰랐음. 시공팀은 제목 앞쪽에서 읽고, 이 일정 자신은 셈에서 뺌
    var edit = !!(form && form.mode === 'edit' && form.kind !== 'off' && $('scfEcMembers'));
    if (!n || !form || !(form.parts || edit)) return;
    var ex = edit ? ecSplit($('scfTitle') ? $('scfTitle').value : '') : null;
    var self = edit && form.ev ? form.ev.id : '';
    var typed = edit ? ex.seg : ($('scfCrew') ? $('scfCrew').value : '').trim();
    var rg0 = dateRange(), s = rg0.s, en = rg0.e;
    var names = ((data && data.crew_names) || []).concat(edit ? (form.ecExtras || []) : [])
      .filter(function (c) { return c !== '아이티' && typed.indexOf(c) >= 0; });
    var msgs = [];
    var itPart = edit ? '' : parseCrew(typed).it;
    var ours = ((data && data.our_crew) || []).filter(function (m) { return edit ? ex.mem.indexOf(m.short) >= 0 : itPart && itPart.indexOf(m.short) >= 0; });
    if (ours.length && s && data) {
      ours.forEach(function (m) {
        var lv = (data.leave || []).filter(function (l) { return l.name === m.full && l.start <= en && l.end >= s; });
        if (lv.length) msgs.push(m.short + ' 님 ' + shortMd(lv[0].start) + ' ' + (lv[0].what || '휴가') + '예요.');
        var hits = (data.events || []).filter(function (x) { return x.id !== self && x.start <= en && x.end >= s && x.title.indexOf(m.short) >= 0 && (x.crew || []).indexOf('아이티') >= 0; });
        var off = hits.filter(function (x) { return offKind(x.title); }), work = hits.filter(function (x) { return !offKind(x.title); });
        if (off.length) msgs.push(m.short + ' 님 ' + shortMd(off[0].start) + ' 휴무·개인일정이 있어요.');
        if (work.length) {
          var d = work.reduce(function (a, x) { return a + wlDays(x.title); }, 0);
          msgs.push(m.short + ' 님 이 기간에 일정 ' + work.length + '개가 이미 있어요' + (d ? '(작업량 ' + (Math.round(d * 10) / 10) + '일)' : '') + '.');
        }
      });
    }
    if (names.length && s && data && data.events) {
      names.forEach(function (c) {
        var hits = data.events.filter(function (x) {
          return x.id !== self && (x.crew || []).indexOf(c) >= 0 && x.start <= en && x.end >= s;
        });
        var off = hits.filter(function (x) { return offKind(x.title); });
        var work = hits.filter(function (x) { return !offKind(x.title); });
        if (off.length) msgs.push(c + ' 님 ' + shortMd(off[0].start) + ' 휴무·개인일정이 있어요(' + off[0].title + ').');
        if (work.length) {
          var d = work.reduce(function (a, x) { return a + wlDays(x.title); }, 0);
          msgs.push(c + ' 님 이 기간에 일정 ' + work.length + '개가 이미 있어요' + (d ? '(작업량 ' + (Math.round(d * 10) / 10) + '일)' : '') + '.');
        }
      });
    }
    n.hidden = !msgs.length;
    n.textContent = msgs.join(' ');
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
      h += '<div class="gw-sc-d-kind sat">' + SAT_WORD + '</div>' +
        '<p class="gw-sc-d-title">' + esc(mdw(it.sat.day)) + (it.sat.full ? ' · 전체 휴무' : '') + '</p>' +
        (it.sat.full && it.sat.note ? '<p class="gw-sc-d-note">' + esc(it.sat.note) + '</p>' : '') +
        '<p>' + esc(it.sat.names.join(', ')) + '</p>' +
        '<a class="gw-home-more" href="/leave/saturday?month=' + esc(it.sat.day.slice(0, 7)) + '">스케줄 근무표 보기</a>';
      openDrawer(SAT_WORD, h);
    }
  }

  // 빈 팀장님으로 그날 일정 만들기 — 시공팀 칸을 채워 둠(공사를 골라도 이 팀장님은 그대로)
  function newForCrew(di, name) {
    if (!di || !name) return;
    openForm('create', null, di, di);
    var cr = $('scfCrew');
    if (cr) { cr.value = name; syncPreview(); syncMembers(); checkCrew(); }
    else if ($('scfTitle') && !$('scfTitle').value) $('scfTitle').value = name + ' ';
  }

  function openDay(di) {
    var todays = onDay(items(), di);
    var hn = holidayMap()[di];
    var evs = todays.filter(function (x) { return x.ev; });
    var lv = todays.filter(function (x) { return x.kind === 'leave'; });
    var sat = todays.filter(function (x) { return x.kind === 'sat'; });
    var h = hn ? '<p class="gw-sc-d-hol">' + esc(hn) + '</p>' : '';
    var bdn = bdayMap()[di];
    if (bdn) h += '<p class="gw-sc-d-bday"><i class="fas fa-cake-candles" aria-hidden="true"></i>생일 · ' + esc(bdn.join(', ')) + '</p>';
    if (evs.length) {
      h += '<h3 class="gw-sc-d-sec">현장 일정 <span>' + evs.length + '</span></h3><ul class="gw-sc-dlist">' + evs.map(function (x) {
        var multi = x.ev.start !== x.ev.end;
        return '<li><button type="button" class="gw-sc-card ' + kindCls(x) + '" data-key="' + esc(itemKey(x)) + '">' +
          '<span class="gw-sc-card-t">' + evLead(x) + evText(x.ev) + '</span>' +
          (multi ? '<span class="gw-sc-card-s">' + esc(shortMd(x.ev.start) + ' ~ ' + shortMd(x.ev.end)) + '</span>' : '') + '</button></li>';
      }).join('') + '</ul>';
    }
    if (lv.length) {
      h += '<h3 class="gw-sc-d-sec">휴가 <span>' + lv.length + '</span></h3><ul class="gw-sc-dlist">' + lv.map(function (x) {
        return '<li><button type="button" class="gw-sc-card leave" data-key="' + esc(itemKey(x)) + '"><span class="gw-sc-card-t">' + itemHtml(x) + '</span></button></li>';
      }).join('') + '</ul>';
    }
    if (sat.length) {
      h += '<h3 class="gw-sc-d-sec">' + SAT_WORD + '</h3><p class="mb-2">' + esc(sat[0].sat.names.join(', ')) + '</p>';
    }
    if (!todays.length) h += '<p class="gw-sc-none">' + (filtered() ? '조건에 맞는 일정이 없어요.' : '잡힌 일정이 없어요.') + '</p>';
    var idleNames = idleMap()[di];
    if (!(idleNames && idleNames.length) && !itIdleMap()[di] && idleCounted(di)) {
      h += '<p class="gw-sc-noidle"><i class="fas fa-circle-check" aria-hidden="true"></i>대기 인원 없음 — 외주 팀장님·아이티 모두 일정이 있어요.</p>';
    }
    if (idleNames && idleNames.length) {
      h += '<h3 class="gw-sc-d-sec">대기 중인 팀장님 <span>' + idleNames.length + '</span></h3><ul class="gw-sc-idle-list">' + idleNames.map(function (n) {
        return '<li><span>' + esc(n) + '</span>' + (data && !data.off
          ? '<span class="gw-sc-idle-acts"><button type="button" class="btn btn-outline-secondary btn-sm" data-idle-new="' + esc(n) + '" aria-label="' + esc(n + ' 팀장님 일정 만들기') + '">' +
            '<i class="fas fa-plus me-1" aria-hidden="true"></i>일정 만들기</button>' +
            '<button type="button" class="btn btn-outline-secondary btn-sm" data-idle-off="' + esc(n) + '" aria-label="' + esc(n + ' 팀장님 휴무·개인일정 등록') + '">휴무</button></span>' : '') + '</li>';
      }).join('') + '</ul>';
    }
    var itx = itIdleMap()[di];
    if (itx && itx.free.length) {
      h += '<h3 class="gw-sc-d-sec">대기 중인 아이티 <span>' + itx.free.length + '</span></h3>' +
        (itx.unnamed ? '<p class="gw-sc-it-note">이름 없는 아이티 일정이 ' + itx.unnamed + '건' + (itx.unnamedN ? '(' + itx.unnamedN + '명)' : '') +
          ' 있어요. 이 중 누가 가는지 정해지면 일정 제목에 이름을 적어 주세요.</p>' : '') +
        '<ul class="gw-sc-idle-list">' + itx.free.map(function (p) {
          return '<li><span>' + esc(p.full) + '</span>' + (data && !data.off
            ? '<span class="gw-sc-idle-acts"><button type="button" class="btn btn-outline-secondary btn-sm" data-idle-new="' + esc('아이티(1) ' + p.short) + '" aria-label="' + esc(p.full + ' 일정 만들기') + '">' +
              '<i class="fas fa-plus me-1" aria-hidden="true"></i>일정 만들기</button>' +
              '<button type="button" class="btn btn-outline-secondary btn-sm" data-idle-off="' + esc(p.full) + '" aria-label="' + esc(p.full + ' 휴무·개인일정 등록') + '">휴무</button></span>' : '') + '</li>';
        }).join('') + '</ul>';
    }
    if (data && !data.off) {
      h += '<button type="button" class="btn btn-outline-secondary w-100 mt-3" data-new="' + esc(di) + '"><i class="fas fa-plus me-1" aria-hidden="true"></i>이날 일정 만들기</button>';
    }
    openDrawer(mdw(di), h);
    drawer.setAttribute('data-day', di);
  }

  // ── 만들기·고치기 창 ─────────────────────────────────
  var form = null;        // {mode, ev, day, from}
  function staffOptions(sel) {
    var list = (data && data.staff) || [];
    var h = '<option value="">담당 없음</option>';
    var has = false;
    list.forEach(function (s) {
      if (s.code === sel) has = true;
      h += '<option value="' + esc(s.code) + '"' + (s.code === sel ? ' selected' : '') + '>' + esc(s.code + ' ' + s.name) + '</option>';
    });
    if (sel && !has) h += '<option value="' + esc(sel) + '" selected>' + esc(sel) + '</option>';
    return h;
  }
  function stripOwner(title, owner) {
    return owner && title.indexOf(owner + ' ') === 0 ? title.slice(owner.length + 1) : title;
  }
  // 달력에 보일 제목 — 서버 compose_title 과 같은 규칙(앞에 이니셜이 있으면 그 자리를 바꾸고, 없으면 앞에 붙임)
  function previewTitle(owner, text) {
    text = String(text || '').replace(/\s+/g, ' ').trim();
    if (!text) return '';
    var codes = ((data && data.staff) || []).map(function (s) { return s.code; }).concat(['YG']);
    var m = INITIAL_RE.exec(text);
    if (m && codes.indexOf(m[2].toUpperCase()) >= 0) return owner ? m[1] + owner + text.slice(m[0].length) : text;
    return owner ? owner + ' ' + text : text;
  }
  function openForm(mode, ev, day, fromDay) {
    // 휴무·개인일정 모양 제목('김태현 휴무(대체 근무)')은 휴무 창으로 고침(12-02 부장님) — 모양이 다르면 아래 일반 창(제목 한 칸)
    if (mode === 'edit' && ev && offEditOf(ev)) { openOffForm(ev.start, offEditOf(ev).who, fromDay, ev); return; }
    form = { mode: mode, ev: ev, day: day, from: fromDay || null };
    var owner = ev ? (ev.owner || '') : ((data && data.me) || '');
    var s = ev ? ev.start : (day || defaultDay());
    var en = ev ? ev.end : s;
    var allDay = ev ? ev.all_day : true;
    form.proj = null; form.projOrig = ''; form.auto = false; form.fill = { title: '', place: '', desc: '', crew: '' }; form.stage = '';
    form.smode = 'same'; form.umode = 'each'; form.ustage = {}; form.ucid = {}; form.udone = {}; form.udate = {}; form.utodo = {}; form.usame = false;   // 팀장님마다 공정·날짜·할 일(11-30), 날짜 모두 같게는 기본 풀림(12-01)
    form.wl = ev ? titleWl(ev.title) : ''; form.wlTouched = false; form.half = '';
    form.cid = mode === 'create' ? newClientId() : '';      // 이 창에서 만들 일정 id — 다시 눌러도 같은 값(11-30 점검)
    form.pmode = 'pick';                                    // 공사와의 관계(만들 때 꼭 고름, 11-30)
    // 만들기(11-30 부장님): 담당 + 시공팀(작업량) + 지역(장소 주소에서) + 할 일 → 기존 제목 양식으로 화면이 맞춤. 매니저는 할 일만 적으면 됨.
    //   고치기는 옛 제목을 조각으로 나누기 어려워 제목 한 칸 그대로
    form.parts = mode === 'create' && canLink();
    var placeF = '<div class="gw-sc-f"><label class="form-label" for="scfPlace">' + (form.parts ? '현장 주소' : '장소') + ' <span class="gw-sc-opt">선택</span></label>' +
        '<input class="form-control" id="scfPlace" name="place" maxlength="200" autocomplete="off" value="' + esc(ev ? ev.place : '') + '"' +
        (form.parts ? ' placeholder="예: 강남구 도산대로 1" aria-describedby="scfPlaceHelp"' : '') + '>' +
        (form.parts ? '<p class="gw-sc-f-help" id="scfPlaceHelp">적으면 지역(강남·용인 등)이 제목에 들어가요.</p>' : '') + '</div>';
    var ownerF = '<div class="gw-sc-f"><label class="form-label" for="scfOwner">담당</label>' +
        '<select class="form-select" id="scfOwner" name="owner" aria-describedby="scfPreview">' + staffOptions(owner) + '</select>' +
        (form.parts ? '' : '<p class="gw-sc-f-help" id="scfPreview" aria-live="polite"></p>') + '</div>';
    var h = '<form class="gw-sc-form" id="scForm" novalidate>' +
      (mode === 'create' ? kindSwitch(false) : '') +
      (canLink() ? projField() : '') +
      (form.parts
        ? ownerF +
          // 시공팀(11-30 부장님) — 아이티·팀장님 버튼으로 여러 명 고름(콜라보 현장: 층을 나눠 며칠 같이). 글자 칸은 직접 적을 때
          '<div class="gw-sc-f"><label class="form-label" for="scfCrew">시공팀 <span class="gw-sc-opt">선택</span></label>' +
            '<div class="gw-sc-stage gw-sc-crewpick" role="group" aria-label="시공팀 고르기">' + ['아이티'].concat(crewPickList()).map(function (c) {
              return '<button type="button" class="gw-sc-chip" data-crew-pick="' + esc(c) + '" aria-pressed="false">' + esc(c) + '</button>';
            }).join('') + '</div>' +
            '<div class="gw-sc-members" id="scfMembers" role="group" aria-label="아이티 시공 인원" hidden></div>' +
            '<input class="form-control gw-sc-crew-in" id="scfCrew" name="crew" maxlength="60" autocomplete="off" placeholder="버튼으로 고르거나 직접 적어요">' +
            '<p class="gw-sc-f-help" id="scfCrewMany" hidden>여러 팀장님이 같이 하면 맡은 층·구역은 할 일에 적어 주세요.</p></div>' +
          formWl('') + placeF +
          '<div class="gw-sc-f"><span class="form-label d-block" id="scfStageLabel">공정 <span class="gw-sc-opt">선택</span></span>' +
            // 시공팀이 둘 이상이면 공정을 팀장님마다 정할 수 있음(11-30 부장님 — 일정 때문에 같은 날 선배관·제품 설치를 나눠 치기도 함)
            // 방식 고르기는 세그먼트(위 [현장 일정 | 휴무·개인일정]과 같은 모양) — 아래 공정 버튼과 다른 종류로 보이게(11-30 부장님)
            '<div class="gw-seg gw-sc-kind gw-sc-smode" id="scfStageMode" role="group" aria-label="공정 정하는 방식" hidden>' +
              '<button type="button" class="gw-seg-btn" data-smode="same" aria-pressed="true">모두 같은 공정</button>' +
              '<button type="button" class="gw-seg-btn" data-smode="each" aria-pressed="false">팀장님마다 다르게</button></div>' +
            // 만드는 방식은 고르는 자리에서 몇 개가 생기는지 바로 보이게 — 공정 줄 위, 버튼에 개수, 아래에 생길 제목(11-30 부장님)
            '<div id="scfStageEach" hidden>' +
              '<span class="form-label d-block gw-sc-umode-k" id="scfUmodeLabel">만드는 방식</span>' +
              '<div class="gw-seg gw-sc-kind gw-sc-smode" role="group" aria-labelledby="scfUmodeLabel">' +
                '<button type="button" class="gw-seg-btn" data-umode="each" aria-pressed="true">팀장님마다 따로 · <span id="scfUmodeN">일정 2개</span></button>' +
                '<button type="button" class="gw-seg-btn" data-umode="one" aria-pressed="false">일정 하나로 함께 · 일정 1개</button></div>' +
              '<div class="gw-sc-umode-help" id="scfUmodeHelp" aria-live="polite"></div>' +
              '<div id="scfStageRows"></div></div>' +
            '<div id="scfStageSame">' +
            '<div class="gw-sc-stage" role="group" aria-labelledby="scfStageLabel">' + STAGES.map(function (s) {
              return '<button type="button" class="gw-sc-chip" data-stage="' + esc(s) + '" aria-pressed="false">' + esc(s) + '</button>';
            }).join('') +
            // 목록에 없는 공정은 직접 적기(11-30 부장님)
            '<button type="button" class="gw-sc-chip" data-stage-other aria-pressed="false" aria-controls="scfStageOther">직접 입력</button></div>' +
            '<input class="form-control gw-sc-stage-other" id="scfStageOther" maxlength="20" autocomplete="off" placeholder="예: 배관 보강" aria-label="공정 직접 입력" hidden></div></div>' +
          '<div class="gw-sc-f"><label class="form-label" for="scfTitle">할 일</label>' +
            '<input class="form-control" id="scfTitle" name="title" maxlength="160" autocomplete="off" placeholder="예: 디퓨저 타공작업" aria-describedby="scfPreview">' +
            '<p class="gw-sc-f-help" id="scfPreview" aria-live="polite"></p></div>'
        : '<div class="gw-sc-f"><label class="form-label" for="scfTitle">' + (ev ? '제목' : '현장·할 일') + '</label>' +
            '<input class="form-control" id="scfTitle" name="title" maxlength="200" autocomplete="off" required value="' + esc(ev ? stripOwner(ev.title, ev.owner) : '') + '" aria-describedby="scfPreview"></div>' +
          (mode === 'edit' && canLink() ? ecField() : '') +
          // 작업량·시간대는 고치기 창에 없음 — 있는 일정은 일정 창(밖)에서만(12-05 부장님 '왜 고치기 밖에도 안에도 있어', 가 안).
          //   제목 칸을 직접 고치면 적은 글자 그대로 저장((0.5)·(오전0.5)도 건드리지 않음)
          ownerF) +
      '<div class="gw-sc-f-row" id="scfDateRow">' +
        '<div class="gw-sc-f"><label class="form-label" for="scfStart">시작</label><input type="date" class="form-control" id="scfStart" name="start" required value="' + esc(s) + '"></div>' +
        '<div class="gw-sc-f"><label class="form-label" for="scfEnd">종료</label><input type="date" class="form-control" id="scfEnd" name="end" required value="' + esc(en) + '"></div>' +
      '</div>' +
      // 팀장님마다 따로 만들 때 — 날짜 칸이 팀장님별 줄로(11-30 부장님 '한 분은 2일, 한 분은 3일·중간 합류')
      '<div class="gw-sc-udates" id="scfUdates" hidden></div>' +
      '<p class="gw-sc-span-warn gw-sc-past" id="scfPastNote" role="status" hidden></p>' +
      '<p class="gw-sc-span-warn" id="scfSpanNote" role="status" hidden></p>' +
      '<p class="gw-sc-span-warn" id="scfCrewNote" role="status" hidden></p>' +
      '<div class="form-check form-switch gw-sc-f"><input class="form-check-input" type="checkbox" role="switch" id="scfAllDay" name="all_day"' + (allDay ? ' checked' : '') + '>' +
        '<label class="form-check-label" for="scfAllDay">종일</label></div>' +
      '<div class="gw-sc-f-row" id="scfTimes"' + (allDay ? ' hidden' : '') + '>' +
        '<div class="gw-sc-f"><label class="form-label" for="scfTime">시작 시간</label><input type="time" class="form-control" id="scfTime" name="time" step="600" value="' + esc(ev && !ev.all_day ? ev.time : '09:00') + '"></div>' +
        '<div class="gw-sc-f"><label class="form-label" for="scfTimeEnd">종료 시간</label><input type="time" class="form-control" id="scfTimeEnd" name="time_end" step="600" value="' + esc(ev && !ev.all_day ? ev.time_end : '10:00') + '"></div>' +
      '</div>' +
      (form.parts ? '' : placeF) +
      // 메모는 접어 둠(11-30 부장님 — 석 달에 1건) — [+ 메모 추가]로 열고, 메모가 있는 일정을 고칠 땐 펼쳐서
      (function () {
        var memo = ev ? stripMemo(ev.desc) : '';
        return '<div class="gw-sc-memo-row" id="scfMemoRow"' + (memo ? ' hidden' : '') + '>' +
            '<button type="button" class="btn btn-link btn-sm gw-sc-memo-add" data-memo-open aria-controls="scfDescBox" aria-describedby="scfMemoHint">' +
            '<i class="fas fa-plus me-1" aria-hidden="true"></i>메모 추가</button>' +
            '<span class="gw-sc-opt" id="scfMemoHint">특이사항·참고사항이 있을 때만 적어 주세요</span></div>' +
          '<div class="gw-sc-f" id="scfDescBox"' + (memo ? '' : ' hidden') + '><div class="gw-sc-memo-h"><label class="form-label" for="scfDesc">메모 ' +
            '<span class="gw-sc-opt">특이사항·참고사항이 있을 때만 적어 주세요</span></label>' +
            '<button type="button" class="btn btn-link btn-sm gw-sc-memo-add" data-memo-close aria-controls="scfDescBox">접기</button></div>' +
          '<textarea class="form-control" id="scfDesc" name="desc" rows="3" maxlength="2000">' + esc(memo) + '</textarea></div>';
      })() +
      '<p class="gw-sc-form-err" id="scfErr" role="alert"></p>' +
      '<div class="gw-sc-acts">' +
        '<button type="submit" class="btn btn-primary" id="scfSave">' + (mode === 'edit' ? '고친 내용 저장' : '만들기') + '</button>' +
        '<button type="button" class="btn btn-outline-secondary" data-form-cancel>취소</button></div>' +
      '<p class="gw-sc-d-note">' + (mode === 'edit'
        ? '저장하면 모든 직원 구글 캘린더에 함께 바뀌어요.'
        : '내 구글 캘린더에 만들고 일정공유에도 함께 올려요. 반복 일정은 <a href="' + esc(createUrl(s)) + '" target="_blank" rel="noopener">구글 캘린더<span class="visually-hidden"> (새 창)</span></a>에서 만들어 주세요.') + '</p>' +
      '</form>';
    openDrawer(mode === 'edit' ? '일정 고치기' : '일정 만들기', h);
    if (mode === 'edit') ecRender();
    form.el = $('scfErr');      // 답이 왔을 때 창이 아직 이 입력 창인지 보는 표시(11-30 점검)
    syncPreview();
    if (ev && canLink()) loadFormProject(ev);
    var t = mode === 'edit' ? $('scfTitle') : ($('scfProj') || $('scfTitle'));
    if (t) t.focus({ preventScroll: true });
  }

  // ── 외주 팀장님 휴무·개인일정 등록(11-30 부장님) ─────────────────────────
  //   제목은 지금 쓰는 모양 그대로 '이경택 휴무' · '김경국·남진열 개인일정(오전)'(담당 이니셜 없이 이름부터).
  //   휴무 = 하루 못 나옴(진한 회색), 개인일정 = 사정이 있는 날(옅은 점선) — 둘 다 그날 '대기'에서 빠짐.
  //   우리 시공팀(아이티)도 넣을 수 있게(12-01 부장님 — 대체 근무 휴무를 넣을 곳이 없어 구글에서 직접 올렸음).
  //   아이티는 성까지 쓴 이름('김태현 휴무') — 옛 일정 제목과 같은 모양, 서버는 이름으로 아이티 일정으로 알아봄.
  //   명단이 둘 다 없으면(서버 재시작 전) 전환 버튼을 안 보임
  var OFF_KINDS = ['휴무', '개인일정'];
  function offWatch() {
    return ((data && data.watch_crews) || []).slice().sort(function (a, b) { return a.localeCompare(b, 'ko'); });
  }
  function offOurs() {
    return ((data && data.our_crew) || []).map(function (m) { return m.full; }).filter(Boolean).sort(function (a, b) { return a.localeCompare(b, 'ko'); });
  }
  function offPeople() { return offWatch().concat(offOurs()); }       // 제목 순서 = 팀장님(가나다) 다음 아이티(가나다)
  function ourMember(name) { return ((data && data.our_crew) || []).filter(function (m) { return m.full === name; })[0] || null; }
  function offChips(list) {
    return list.map(function (n) {
      return '<button type="button" class="gw-sc-chip" data-off-who="' + esc(n) + '" aria-pressed="' + (form.who.indexOf(n) >= 0) + '">' + esc(n) + '</button>';
    }).join('');
  }
  function kindSwitch(off) {
    if (!offPeople().length) return '';
    return '<div class="gw-seg gw-sc-kind" role="group" aria-label="일정 종류">' +
      '<button type="button" class="gw-seg-btn" data-form-kind="work" aria-pressed="' + !off + '">현장 일정</button>' +
      '<button type="button" class="gw-seg-btn" data-form-kind="off" aria-pressed="' + off + '">휴무·개인일정</button></div>';
  }
  function offTitle() {
    if (!form || form.kind !== 'off' || !form.who.length) return '';
    var note = ($('scfOffNote') ? $('scfOffNote').value : '').replace(/[()]/g, ' ').replace(/\s+/g, ' ').trim();
    var who = offPeople().filter(function (n) { return form.who.indexOf(n) >= 0; });     // 팀장님 → 아이티, 각각 가나다순
    return who.join('·') + ' ' + form.offKind + (note ? '(' + note + ')' : '');
  }
  // 프로젝트 화면에서 [일정 만들기]로 들어옴 — 공사를 받아 고른 만들기 창(날짜는 공사 시작일이 오늘 뒤면 그날, 아니면 기본)
  //   못 받았으면 빈 창을 조용히 열지 않고 알림(openNext 와 같게)
  function openNewPending() {
    if (!pendingNew || !data || data.off || !canLink()) return;
    var code = pendingNew;
    pendingNew = '';
    getJson('/api/schedule/projects?q=' + encodeURIComponent(code)).then(function (j) {
      if (form || !drawer.hidden) return;          // 그사이 다른 창을 열었으면 그만
      var p = (j.projects || []).filter(function (x) { return x.code === code; })[0];
      openForm('create', null, p && p.start && p.start >= todayIso ? p.start : defaultDay(), null);
      if (p) pickProj(p);
      else if ($('scfProjHelp')) $('scfProjHelp').textContent = code + ' 공사를 찾지 못했어요. 공사 칸에서 다시 찾아 주세요.';
    }).catch(function () {
      flash('공사 정보를 불러오지 못해 일정 만들기 창을 열지 못했어요. [일정 만들기]로 다시 해 주세요.', true);
    });
  }

  // 고치기로 휴무 창을 열 수 있는 일정인가 — 종일이고 제목이 '(이니셜) 이름·이름 휴무|개인일정(사유)'이고 이름이 모두 명단에 있음
  function offEditOf(ev) {
    if (!ev || !ev.all_day || ev.recurring) return null;
    var hasOwner = !!(ev.owner && ev.title.indexOf(ev.owner + ' ') === 0);
    var t = hasOwner ? ev.title.slice(ev.owner.length + 1) : ev.title;
    var m = /^(\S+(?:·\S+)*) (휴무|개인일정)(?:\(([^()]*)\))?$/.exec(t);
    if (!m) return null;
    var who = m[1].split('·'), pool = offPeople();
    if (!who.every(function (w) { return pool.indexOf(w) >= 0; })) return null;
    return { who: who, kind: m[2], note: m[3] || '', owner: hasOwner ? ev.owner : '' };
  }
  function openOffForm(day, names, fromDay, ev) {
    var oe = ev ? offEditOf(ev) : null;
    form = { mode: oe ? 'edit' : 'create', kind: 'off', ev: oe ? ev : null, day: day, from: fromDay || null, who: (names || []).slice(),
             offKind: oe ? oe.kind : '휴무', offOwner: oe ? oe.owner : '',
             parts: false, proj: null, fill: { title: '', place: '', desc: '', crew: '' }, cid: oe ? '' : newClientId() };
    var s = oe ? ev.start : (day || defaultDay());
    var h = '<form class="gw-sc-form" id="scForm" novalidate>' + (oe ? '' : kindSwitch(true)) +
      '<div class="gw-sc-f">' +
        (offWatch().length ? '<span class="form-label d-block" id="scoWhoLabel">팀장님</span>' +
          '<div class="gw-sc-stage" role="group" aria-labelledby="scoWhoLabel">' + offChips(offWatch()) + '</div>' : '') +
        (offOurs().length ? '<span class="form-label d-block' + (offWatch().length ? ' mt-2' : '') + '" id="scoOurLabel">아이티</span>' +
          '<div class="gw-sc-stage" role="group" aria-labelledby="scoOurLabel">' + offChips(offOurs()) + '</div>' : '') +
        '<p class="gw-sc-f-help">여러 분이 같은 날 쉬면 함께 골라요.</p></div>' +
      '<div class="gw-sc-f"><span class="form-label d-block" id="scoKindLabel">종류</span>' +
        '<div class="gw-sc-stage" role="group" aria-labelledby="scoKindLabel">' + OFF_KINDS.map(function (k) {
          return '<button type="button" class="gw-sc-chip" data-off-kind="' + k + '" aria-pressed="' + (k === form.offKind) + '">' + k + '</button>';
        }).join('') + '</div><p class="gw-sc-f-help">휴무는 일을 쉬는 날, 개인일정은 사정이 있어 시간을 빼는 날이에요. 며칠이면 종료 날짜를 늘려 주세요.</p></div>' +
      '<div class="gw-sc-f"><label class="form-label" for="scfOffNote">사유·시간 <span class="gw-sc-opt">선택</span></label>' +
        '<input class="form-control" id="scfOffNote" name="off_note" maxlength="30" autocomplete="off" placeholder="예: 오전, 일요일 대체" aria-describedby="scfOffNoteHelp scfPreview" value="' + esc(oe ? oe.note : '') + '">' +
        // 팀장님이 사유를 말하지 않을 때도 있어 — 짐작해서 적지 않게(11-30 부장님)
        '<p class="gw-sc-f-help" id="scfOffNoteHelp">전달받은 사유·시간이 있을 때만 적어 주세요. 모르면 비워두세요.</p></div>' +
      '<div class="gw-sc-f-row">' +
        '<div class="gw-sc-f"><label class="form-label" for="scfStart">시작</label><input type="date" class="form-control" id="scfStart" name="start" required value="' + esc(s) + '"></div>' +
        '<div class="gw-sc-f"><label class="form-label" for="scfEnd">종료</label><input type="date" class="form-control" id="scfEnd" name="end" required value="' + esc(oe ? ev.end : s) + '"></div>' +
      '</div>' +
      '<p class="gw-sc-span-warn gw-sc-past" id="scfPastNote" role="status" hidden></p>' +
      '<p class="gw-sc-span-warn" id="scfCrewNote" role="status" hidden></p>' +
      '<p class="gw-sc-f-help" id="scfPreview" aria-live="polite"></p>' +
      '<p class="gw-sc-form-err" id="scfErr" role="alert"></p>' +
      '<div class="gw-sc-acts">' +
        '<button type="submit" class="btn btn-primary" id="scfSave">' + (oe ? '고친 내용 저장' : '등록') + '</button>' +
        '<button type="button" class="btn btn-outline-secondary" data-form-cancel>취소</button></div>' +
      '<p class="gw-sc-d-note">' + (oe ? '저장하면 모든 직원 구글 캘린더에 함께 바뀌어요.' : '내 구글 캘린더에 만들고 일정공유에도 함께 올려요.') + '</p>' +
      '</form>';
    openDrawer(oe ? '일정 고치기' : '일정 만들기', h);
    form.el = $('scfErr');
    syncOff();
    var first = drawer.querySelector('[data-off-who][aria-pressed="false"]') || drawer.querySelector('[data-off-who]');
    if (first && !form.who.length) first.focus({ preventScroll: true });
    else if ($('scfOffNote')) $('scfOffNote').focus({ preventScroll: true });
  }
  // 미리 보기 + 이미 잡힌 일정 알림(막지는 않음 — 현장 일정을 옮기는 중일 수 있어서)
  function syncOff() {
    if (!form || form.kind !== 'off') return;
    checkPast();
    var t = offTitle(), p = $('scfPreview'), n = $('scfCrewNote');
    if (t && form.offOwner) t = previewTitle(form.offOwner, t);
    if (p) p.innerHTML = t ? '달력에는 ' + qt(t) + ' 제목으로 보여요.' +
        (WORK_RE.test(t) ? ' 사유에 공사 낱말(설치·교체·세척 등)이 있으면 휴무가 아니라 현장 일정으로 보여요.' : '') : '쉬는 분을 고르면 제목이 돼요.';
    if (!n) return;
    var s = $('scfStart').value, en = $('scfEnd').value || s, msgs = [];
    if (s && data && data.events) {
      form.who.forEach(function (c) {
        // 아이티는 일정 시공팀이 '아이티' 하나로 잡혀서 제목에 이름(성 뺀 이름 포함)이 있는지로 봄, 휴가(연차 등)도 함께
        var m = ourMember(c), who = m ? c + ' 님' : c + ' 팀장님';
        var hits = data.events.filter(function (x) {
          return x.id !== (form.ev ? form.ev.id : '') && x.start <= en && x.end >= s && (m ? (x.crew || []).indexOf('아이티') >= 0 && (x.title.indexOf(m.full) >= 0 || x.title.indexOf(m.short) >= 0)
                                                   : (x.crew || []).indexOf(c) >= 0);
        });
        if (m) {
          var lv = (data.leave || []).filter(function (l) { return l.name === m.full && l.start <= en && l.end >= s; });
          if (lv.length) msgs.push(who + ' ' + shortMd(lv[0].start) + '에 이미 ' + (lv[0].what || '휴가') + '가 있어요.');
        }
        var off = hits.filter(function (x) { return offKind(x.title); }), work = hits.filter(function (x) { return !offKind(x.title); });
        if (off.length) msgs.push(who + ' ' + shortMd(off[0].start) + '에 이미 휴무·개인일정이 있어요(' + off[0].title + ').');
        if (work.length) msgs.push(who + ' ' + shortMd(work[0].start) + '에 현장 일정이 있어요(' + work[0].title + ').' + (work.length > 1 ? ' 외 ' + (work.length - 1) + '개' : ''));
      });
    }
    n.hidden = !msgs.length;
    n.textContent = msgs.join(' ');
  }
  function submitOff(f) {
    var err = $('scfErr'), btn = $('scfSave');
    var oedit = form.mode === 'edit' && form.ev;
    var body = { title: offTitle(), owner: oedit ? (form.offOwner || '') : '', start: f.start.value, end: f.end.value || f.start.value, all_day: true,
                 place: oedit ? (form.ev.place || '') : '', desc: oedit ? stripMemo(form.ev.desc) : '' };
    if (oedit) { body.expect = form.ev.updated || ''; body.expect_sig = contentSig(form.ev); }
    var bad = !form.who.length ? ['휴무·개인일정을 등록할 분을 골라 주세요.', drawer.querySelector('[data-off-who]')]
      : !body.start ? ['시작 날짜를 골라 주세요.', f.start]
      : body.end < body.start ? ['종료 날짜가 시작 날짜보다 빨라요.', f.end]
      : null;
    Array.prototype.forEach.call(f.querySelectorAll('[aria-invalid]'), function (x) { x.removeAttribute('aria-invalid'); });
    if (bad) {
      err.textContent = bad[0];
      if (bad[1]) { bad[1].setAttribute('aria-invalid', 'true'); bad[1].focus(); }
      return;
    }
    if (!pastOk([body.start])) return;
    err.textContent = '';
    if (form.cid && !oedit) body.client_id = form.cid;
    var f0 = form;
    busy = f0; busyAt = Date.now();
    btn.disabled = true;
    btn.textContent = '저장 중…';
    post(oedit ? '/api/schedule/events/' + encodeURIComponent(form.ev.id) + '/edit' : '/api/schedule/events', body).then(function (j) {
      if (busy === f0) busy = null;
      if (j.event && j.event.id) keepSaved(j.event, null);
      var msg = '‘' + ((j.event && j.event.title) || body.title) + '’ 일정을 ' + (oedit ? '고쳤어요.' : '만들었어요.');
      if (!formShown(f0)) { flash(msg); load(); return; }
      afterSave(msg, body.start);
    }).catch(function (er) {
      if (busy === f0) busy = null;
      var stale = oedit && (er.status === 409 || er.status === 404);      // 그사이 바뀌었거나 지워짐 — 일반 고치기와 같게
      if (!formShown(f0)) { flash(er.message, true); if (stale || er.network) load(true); return; }
      if (stale) { staleClose(er); return; }
      err.textContent = er.message;
      btn.disabled = false;
      btn.textContent = oedit ? '고친 내용 저장' : '등록';
    });
  }

  // ── 작업량(11-30 부장님 '수동 일정 만들기에도 공수') — 일정 창 버튼과 같은 값, 고른 때만 서버로 ──────────
  var WLP = /\((\s*(?:오전|오후)\s*)?(?:0?\.\d{1,2}\s*일?|\d(?:\.\d)?\s*일)\s*\)/;   // 서버 auto_calendar._WL_PAREN 과 같게
  var WLB = /(^|[^\d.~(])(0\.\d{1,2}(?:\s*일)?)(?![\d.~])/;
  function titleWl(t) {
    var m = WLP.exec(t || ''), s = m ? m[0] : ((WLB.exec(t || '') || [])[2] || '');
    if (!s) return '';
    if (/(^|[^.\d])1\s*일/.test(s)) return 'day';
    var n = (/\.(\d)(?!\d)/.exec(s) || [])[1];
    return n && n !== '0' && !/[1-9]\./.test(s) ? '0.' + n : '';
  }
  // 주소 → 짧은 지역(서버 auto_calendar.region 과 같게: 서울은 구, 그 밖은 첫 낱말(시·군은 뗌) — 시트 주소는 '용인 기흥구'처럼 줄여 씀).
  //   주소처럼 안 보이는 말('본사')은 '' — 낱말 중 구·시·군·읍·면·동·로·길·리로 끝나거나 숫자로 시작하는 것이 있어야 주소로 봄.
  //   '경기도 용인시'·'경기 용인시'처럼 도 이름이 앞에 있으면 떼고 본다
  var DO_RE = /^(경기|강원|충북|충남|전북|전남|경북|경남|제주|충청북|충청남|전라북|전라남|경상북|경상남)(도|특별자치도)?$/;
  function regionOf(a) {
    var t = String(a || '').trim().split(/\s+/).filter(Boolean);
    if (!t.length) return '';
    if (!t.some(function (x) { return /(구|시|군|읍|면|동|로|길|리)$/.test(x) || /^\d/.test(x); })) {
      // 주소 대신 지역 이름만 짧게 적은 것('강남', '판교') — 그대로 지역으로(11-30 부장님). 시·도 이름만이면 뺌
      return /^[가-힣]{2,4}$/.test(t[0]) && !DO_RE.test(t[0]) && !/^(서울|서울시|서울특별시)$/.test(t[0]) ? t[0] : '';
    }
    if (/^(서울|서울시|서울특별시)$/.test(t[0])) { if (t.length < 2) return ''; t = t.slice(1); }
    else if (DO_RE.test(t[0]) && t.length > 1) t = t.slice(1);
    var x = t[0];
    if (/구$/.test(x) && x.length >= 2) return x.length > 2 ? x.slice(0, -1) : x;
    if (/(시|군)$/.test(x) && x.length > 2) return x.slice(0, -1);
    return x;
  }
  // ── 고치기 창 시공팀 버튼(12-02 영업 제보 '고치기 수정 시 작업자 수정이 안 되네요') ─────────────
  //   고치기는 옛 제목 한 칸이라 시공팀을 글자로 고쳐야 했음. 제목 앞쪽의 시공팀 부분(팀장님 이름·'아이티(n) 이름,이름'·
  //   작업량 괄호)만 찾아 버튼으로 바꾼다 — 나머지(지역·할 일)는 그대로. 바뀐 제목은 칸과 '달력에는 …' 미리 보기로 바로 보임
  function ecShorts() { return ((data && data.our_crew) || []).map(function (m) { return m.short; }); }
  // 시공팀으로 알아볼 이름 — 전체 명단(거래 끝낸 팀장님 포함) + 이 창에서 직접 적은 이름. 버튼은 crew_pick + 제목에 있는 이름(12-02 점검 M4)
  function ecPool() {
    var all = ((data && data.crew_names) || []).filter(function (c) { return c !== '아이티'; });
    crewPickList().forEach(function (c) { if (all.indexOf(c) < 0) all.push(c); });
    ((form && form.ecExtras) || []).forEach(function (c) { if (all.indexOf(c) < 0) all.push(c); });
    return all;
  }
  // 낱말 나누기 — 괄호 안 띄어쓰기는 한 낱말('이경택(오전 0.5)'), 띄어쓰기 여러 칸·앞뒤 공백은 한 칸으로(12-02 점검 H2·M3)
  function ecWords(t) {
    var out = [], cur = '', depth = 0;
    String(t || '').replace(/\s+/g, ' ').trim().split('').forEach(function (ch) {
      if (ch === '(') depth++;
      if (ch === ')' && depth > 0) depth--;
      if (ch === ' ' && depth === 0) { if (cur) out.push(cur); cur = ''; } else cur += ch;
    });
    if (cur) out.push(cur);
    return out;
  }
  function ecMemRe(x) { return new RegExp('(^|[^가-힣])' + x + '($|[^가-힣])'); }
  function ecSplit(t) {
    var names = ['아이티'].concat(ecPool()).sort(function (a, b) { return b.length - a.length; });
    var list = (data && data.our_crew) || [];
    var memOk = function (x) { return list.some(function (m) { return m.short === x || m.full === x; }); };
    var words = ecWords(t), seg = [], it = false;
    for (var i = 0; i < words.length; i++) {
      var w = words[i];
      var lead = names.filter(function (n) { return w.indexOf(n) === 0; })[0];
      // 인원 낱말 — '종연,태현'·'(태현+정일)'·'종연/태현'·'태현,상흔(0.5)'·'김태현,박정일'(성까지)
      var core = /^\(.*\)$/.test(w) ? w.slice(1, -1) : w;            // '(태현+정일)'은 괄호를 벗김
      core = core.replace(/\([^()]*\)$/, '').replace(/^[(]+|[),:]+$/g, '');   // '상흔(0.5)'의 작업량 괄호는 뗌
      var parts = core.split(/[,+·\/.]/).filter(Boolean);
      var mem = it && parts.length && parts.every(memOk);
      var cnt = it && /^\(?\d+(\.\d+)?(인|명)?(\([^()]*\))?\)?,?$/.test(w);
      if (!(lead || mem || cnt)) break;
      if (lead === '아이티' || w.indexOf('아이티') >= 0) it = true;     // '이경택+아이티(1)'도
      seg.push(w);
    }
    var segT = seg.join(' ');
    return { seg: segT, rest: words.slice(seg.length).join(' '), it: /아이티/.test(segT),
             outs: ecPool().filter(function (n) { return segT.indexOf(n) >= 0; })
               .sort(function (a, b) { return segT.indexOf(a) - segT.indexOf(b); }),
             mem: it ? list.filter(function (m) { return ecMemRe(m.short).test(segT) || ecMemRe(m.full).test(segT); })
                        .map(function (m) { return m.short; }) : [] };
  }
  function ecField() {
    return '<div class="gw-sc-f"><span class="form-label d-block" id="scfEcLabel">시공팀 <span class="gw-sc-opt">누르면 제목의 시공팀이 바뀌어요</span></span>' +
      '<div class="gw-sc-stage gw-sc-crewpick" id="scfEcChips" role="group" aria-labelledby="scfEcLabel"></div>' +
      '<div class="gw-sc-members" id="scfEcMembers" role="group" aria-label="아이티 시공 인원" hidden></div>' +
      // 목록에 없는 팀장님(12-02 부장님 — 만들기 창의 직접 적기와 같게)
      '<div class="gw-sc-ec-add"><input class="form-control form-control-sm" id="scfEcCrewIn" maxlength="20" autocomplete="off" ' +
        'placeholder="목록에 없는 팀장님 이름" aria-label="목록에 없는 팀장님 이름 적기">' +
        '<button type="button" class="btn btn-outline-secondary btn-sm" data-ec-add>넣기</button></div></div>' +
      // 공정(12-02 부장님) — 제목 속 공정 낱말만 바꿈
      '<div class="gw-sc-f"><span class="form-label d-block" id="scfEsLabel">공정 <span class="gw-sc-opt">누르면 제목의 공정이 바뀌어요</span></span>' +
        '<div class="gw-sc-stage" role="group" aria-labelledby="scfEsLabel">' + STAGES.map(function (x) {
          return '<button type="button" class="gw-sc-chip" data-es-stage="' + esc(x) + '" aria-pressed="false">' + esc(x) + '</button>';
        }).join('') +
        '<button type="button" class="gw-sc-chip" data-es-other aria-pressed="false" aria-controls="scfEsOther">직접 입력</button></div>' +
        '<input class="form-control gw-sc-stage-other" id="scfEsOther" maxlength="20" autocomplete="off" placeholder="예: 배관 보강" aria-label="공정 직접 입력" hidden></div>';
  }
  function ecRender() {
    var tEl = $('scfTitle');
    if (!tEl || !$('scfEcMembers')) return;
    var x = ecSplit(tEl.value);
    var chips = $('scfEcChips');
    var fa = document.activeElement, fk = fa && fa.getAttribute ? (fa.getAttribute('data-ec-pick') ? 'data-ec-pick' : fa.getAttribute('data-ec-member') ? 'data-ec-member' : '') : '';
    var fv = fk ? fa.getAttribute(fk) : '';
    var shown = crewPickList().concat((form && form.ecExtras) || []);
    x.outs.forEach(function (c) { if (shown.indexOf(c) < 0) shown.push(c); });      // 거래 끝낸 팀장님이 제목에 있으면 켜진 버튼으로
    if (chips) chips.innerHTML = ['아이티'].concat(shown).map(function (c) {
      var on = c === '아이티' ? x.it : x.outs.indexOf(c) >= 0;
      return '<button type="button" class="gw-sc-chip" data-ec-pick="' + esc(c) + '" aria-pressed="' + on + '">' + esc(c) + '</button>';
    }).join('');
    esRender();
    checkCrew();
    var box = $('scfEcMembers'), list = (data && data.our_crew) || [];
    box.hidden = !x.it || !list.length;
    if (box.hidden) { ecRefocus(fk, fv); return; }
    box.innerHTML = '<span class="gw-sc-members-k">누가 가나요</span>' + list.map(function (m) {
      return '<button type="button" class="gw-sc-chip" data-ec-member="' + esc(m.short) + '" aria-pressed="' + (x.mem.indexOf(m.short) >= 0) + '">' + esc(m.short) + '</button>';
    }).join('');
    ecRefocus(fk, fv);
  }
  function ecRefocus(fk, fv) {       // 버튼을 다시 그려도 키보드 포커스는 같은 버튼에(12-02 점검 L3)
    if (!fk) return;
    var b = Array.prototype.filter.call(drawer.querySelectorAll('[' + fk + ']'), function (x) { return x.getAttribute(fk) === fv; })[0];
    if (b) b.focus({ preventScroll: true });
  }
  // 작업량은 첫 시공팀 바로 뒤('이경택(0.5), 아이티(1) 태현' · '아이티(2)(0.5) 정일,준연') — 서버 with_workload 와 같은 자리.
  //   맨 끝에 붙이면 아이티 인원 이름 뒤('태현(0.5)')가 되어 다음 누름에서 시공팀으로 못 읽었음
  function ecWl(seg, wlL) {
    var om = /^(아이티\(\d+\))\s+(.+)$/.exec(seg);
    if (om) return om[1] + wlL + ' ' + om[2];
    var m = /^[^,\s]+/.exec(seg);
    return m ? m[0] + wlL + seg.slice(m[0].length) : seg + wlL;
  }
  // 버튼 하나 누름 → 시공팀 부분만 다시 써서 제목 칸에. 아이티 인원을 안 건드렸으면 옛 아이티 글자('아이티 2(미정)')를 그대로 둠
  function ecToggle(name, member) {
    var tEl = $('scfTitle');
    if (!tEl) return;
    var x = ecSplit(tEl.value);
    var outs = x.outs.slice(), it = x.it, mem = x.mem.slice(), itTouched = false;
    if (member) {
      var k = mem.indexOf(member);
      if (k >= 0) mem.splice(k, 1); else mem.push(member);
      mem = ecShorts().filter(function (s) { return mem.indexOf(s) >= 0; });      // 명단 순서대로
      itTouched = true;
    } else if (name === '아이티') {
      it = !it; mem = []; itTouched = true;
    } else {
      var i = outs.indexOf(name);
      if (i >= 0) outs.splice(i, 1); else outs.push(name);
    }
    // 작업량은 원래 글자 그대로 옮김('(오전 0.5)'·'(0.5일)' — 12-02 점검 M3). 시공팀 쪽에 없을 때만 뒤쪽의 괄호 작업량을 가져옴
    //   (뒤쪽 '냉매 0.3 보충' 같은 괄호 없는 숫자는 건드리지 않음)
    var wlRaw = '', mw = WLP.exec(x.seg);
    if (mw) wlRaw = mw[0];
    else { var mb = WLB.exec(x.seg); if (mb) wlRaw = '(' + mb[2].replace(/\s+/g, '') + ')'; }
    if (!wlRaw) { var mh = /\(\s*(?:오전|오후)\s*\)/.exec(x.seg); if (mh) wlRaw = mh[0]; }   // '남진열(오후)' — 시공팀을 바꿔도 오전·오후는 남김(12-04)
    var rest = x.rest;
    if (!wlRaw) {
      var mr = WLP.exec(rest);
      if (mr) { wlRaw = mr[0]; rest = (rest.slice(0, mr.index) + rest.slice(mr.index + mr[0].length)).replace(/\s+/g, ' ').trim(); }
    }
    var itOld = '';
    if (x.it && !itTouched) {          // 옛 아이티 부분 그대로 — 팀장님 이름·작업량 괄호만 뺀 글자
      itOld = x.seg;
      x.outs.forEach(function (n) { itOld = itOld.replace(n, ''); });
      if (wlRaw) itOld = itOld.split(wlRaw).join('');
      itOld = withWl(itOld, '').replace(/^[\s,·+/]+|[\s,·+/]+$/g, '').replace(/\s+/g, ' ');
    }
    var itStr = !it ? '' : itTouched ? (mem.length ? '아이티(' + mem.length + ') ' + mem.join(',') : '아이티') : (itOld || '아이티');
    // 작업량은 시공팀 바로 뒤(서버 with_workload 와 같게) — 시공팀을 다 빼면 끝으로
    var seg = composeCrew({ outs: outs, extras: [], it: itStr });
    if (!seg) rest = rest.replace(/^[:·,\-\s]+/, '');           // 시공팀을 다 빼면 앞에 남는 ':' 정리(L1)
    tEl.value = seg ? [wlRaw ? ecWl(seg, wlRaw) : seg, rest].filter(Boolean).join(' ') : [rest, wlRaw].filter(Boolean).join(' ');
    ecRender();
    syncHalf();
    syncPreview();
  }
  function ecAdd() {
    var inp = $('scfEcCrewIn');
    if (!inp || !form) return;
    var v = inp.value.replace(/[()·,+\/:\s]/g, '');               // 이름에 띄어쓰기·구분 글자는 뺌('홍 길동' → '홍길동')
    if (!v) { inp.focus(); return; }
    if (v !== '아이티' && ecPool().indexOf(v) < 0) form.ecExtras = (form.ecExtras || []).concat([v]);
    var x0 = ecSplit($('scfTitle').value);
    // 이미 제목에 있으면(켜져 있으면) 그대로 — 넣기를 눌렀는데 빠지던 것(12-02 점검 M1)
    if (v === '아이티' ? !x0.it : x0.outs.indexOf(v) < 0) ecToggle(v, '');
    else ecRender();
    inp.value = '';
  }

  // ── 고치기 창 공정 버튼(12-02 부장님) — 시공팀 뒤쪽 제목에서 공정 낱말(띄어쓰기 무시)을 찾아 바꾸고, 없으면 지역 뒤에 넣음 ──
  // 버튼마다 제목에서 같은 공정으로 볼 말 — '설치'만 쓴 제목·'A/S 점검'·'철거 이전'(12-02 점검 M5)
  var STAGE_ALIAS = { '제품 설치': ['설치'], 'A/S·점검': ['A/S', 'AS', '점검'], '철거·이전': ['철거', '이전'] };
  function esRe(x) {
    var esc1 = function (c) { return c.replace(/[.*+?^${}()|[\]\\\/]/g, '\\$&'); };
    var groups = x.split(/[\s·]+/).filter(Boolean).map(function (g) { return g.split('').map(esc1).join('\\s*'); });
    // 낱말 경계 — 지역·현장명 안의 글자('배곧'의 '배')를 공정으로 잡지 않게(12-02 점검 H1)
    return new RegExp('(^|[\\s:(,])(' + groups.join('[\\s·,/]*') + ')(?=$|[\\s:),])');
  }
  function esFind(t) {
    t = String(t || '').replace(/\s+/g, ' ').trim();
    var x = ecSplit(t), base = x.seg ? x.seg.length + 1 : 0, best = null;
    var cands = [];
    STAGES.forEach(function (st) { cands.push([st, st]); (STAGE_ALIAS[st] || []).forEach(function (a) { cands.push([st, a]); }); });
    if (form && form.esCustom) cands.push([form.esCustom, form.esCustom]);
    cands.forEach(function (c) {
      var m = esRe(c[1]).exec(x.rest);
      if (!m) return;
      var i = base + m.index + m[1].length, len = m[2].length;
      if (!best || i < best.i || (i === best.i && len > best.len)) best = { s: c[0], i: i, len: len };
    });
    return best;
  }
  function esRender() {
    var tEl = $('scfTitle');
    if (!tEl || !drawer.querySelector('[data-es-stage]')) return;
    var f = esFind(tEl.value), other = $('scfEsOther');
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-es-stage]'), function (b) {
      b.setAttribute('aria-pressed', String(!!f && f.s === b.getAttribute('data-es-stage')));
    });
    var ob = drawer.querySelector('[data-es-other]');
    if (ob) ob.setAttribute('aria-pressed', String(!!(other && !other.hidden)));
  }
  function esSet(stage) {            // '' = 공정 빼기
    var tEl = $('scfTitle');
    if (!tEl || !form) return;
    var t = tEl.value.replace(/\s+/g, ' ').trim(), f = esFind(t);       // 위치를 같은 문자열로 셈(12-02 점검 H2)
    if (f) {
      var before = t.slice(0, f.i), w0 = stage.split(' ')[0];
      // '제품 마무리' → '제품 설치'를 누르면 '제품 제품 설치'가 되지 않게 앞 낱말이 겹치면 하나만
      var tail = before.replace(/\s+$/, '').split(' ').pop();
      if (stage.indexOf(' ') > 0 && tail && tail === w0) before = before.replace(/\S+\s*$/, '');
      t = before + stage + t.slice(f.i + f.len);
    }
    else if (stage) {
      var x = ecSplit(t), words = x.rest ? x.rest.split(' ') : [];
      var place = ($('scfPlace') && $('scfPlace').value) || '', reg = regionOf(place);
      // 만들기와 같은 순서 — 시공팀 지역 공정 할 일. 첫 낱말이 지역(장소 주소에 든 짧은 낱말: '일산'·'강서')이면 그 뒤에
      var at = /^[:·,\-]$/.test(words[0] || '') ? 1 : 0;           // ': 양천구 …' — 앞의 ':'는 건너뜀
      // 지역 낱말(장소 주소에 든 짧은 낱말: '일산'·'양천구 목동')은 모두 건너뛰고 그 뒤에
      var pl = place.replace(/\s+/g, '');
      var isReg = function (w) { return !!w && (w === reg || (w.length <= 4 && pl.indexOf(w) >= 0)); };
      while (at < words.length && isReg(words[at])) at++;
      words.splice(at, 0, stage);
      t = [x.seg, words.join(' ')].filter(Boolean).join(' ');
    }
    tEl.value = t.replace(/\s+/g, ' ').trim();
    ecRender();
    syncPreview();
  }

  function crewWl(crew, wl) {               // 작업량은 시공팀 바로 뒤 — 아이티는 '아이티(2)(0.5) 태현,상흔'
    var om = /^(아이티\(\d+\))\s+(.+)$/.exec(crew);
    return om ? om[1] + wl + ' ' + om[2] : crew + wl;
  }
  function partsText(crewOv, stageOv, todoOv) {     // 담당 이니셜은 서버가 붙임 — 여기선 '시공팀(작업량) 지역 공정 할 일'
    var crew = (crewOv !== undefined ? crewOv : ($('scfCrew') ? $('scfCrew').value : '')).replace(/\s+/g, ' ').trim();
    var todo = (todoOv || ($('scfTitle') ? $('scfTitle').value : '')).replace(/\s+/g, ' ').trim();
    var reg = regionOf($('scfPlace') ? $('scfPlace').value : '');
    if (reg && (todo.indexOf(reg) === 0 || crew.indexOf(reg) >= 0)) reg = '';     // 할 일에 이미 지역을 적었으면 두 번 안 씀
    var stage = stageOv !== undefined ? stageOv : (form && form.stage);
    var st = stage && todo.indexOf(stage) < 0 ? stage : '';   // 공정(선배관·마무리 등) — 할 일 앞에
    var wl = wlTag();
    var bits = crew ? [crewWl(crew, wl), reg, st, todo] : [reg, st, todo, wl];
    return bits.filter(Boolean).join(' ');
  }
  // 팀장님마다 공정(11-30 부장님) — 시공팀 칸의 팀 하나하나(협력 팀장님·직접 적은 이름·아이티 부분)
  function crewUnits() {
    var p = parseCrew($('scfCrew') ? $('scfCrew').value : '');
    return p.outs.concat(p.extras).map(function (u) { return { key: u, crew: u }; })
      .concat(p.it ? [{ key: '@it', crew: p.it }] : []);
  }
  function splitOn() { return !!(form && form.parts && form.mode === 'create' && form.smode === 'each' && crewUnits().length >= 2); }
  function unitStage(u) { return (form.ustage[u.key] || '').replace(/\s+/g, ' ').trim(); }
  function utodoPh() { return '비우면 아래 할 일에 입력된 값으로 들어가요.'; }   // 팀장님별 할 일 칸 안내(12-01 부장님 문구)
  function unitTodo(u) { return ((form.utodo || {})[u.key] || '').replace(/\s+/g, ' ').trim(); }   // 팀장님별 할 일(비면 아래 할 일)
  function unitDate(u) {                     // 팀장님별 날짜 — 안 고쳤으면 아래 시작·종료 값
    var ms = $('scfStart') ? $('scfStart').value : '', me = ($('scfEnd') && $('scfEnd').value) || ms;
    if (form.usame === true) return { s: ms, e: me };        // '날짜 모두 같게'를 체크했으면 위 시작·종료(기본은 풀림 — 12-01 부장님)
    var d = form.udate[u.key];
    return d && d.touched ? { s: d.s, e: d.e || d.s } : { s: ms, e: me };
  }
  function spanShort(s, e) { return s ? shortMd(s) + (e && e !== s ? '~' + shortMd(e) : '') : ''; }
  function renderUdates(us) {
    var ud = $('scfUdates');
    if (!ud) return;
    var same = form.usame === true;
    var keys = us.map(function (u) { return u.key; }).join('|') + (same ? '#same' : '');
    // '날짜 모두 같게'(12-01 부장님) — 기본은 줄 하나(모든 팀장님), 풀면 팀장님별 줄
    var head = '<div class="gw-sc-udates-h"><span class="form-label">시작 · 종료</span>' +
      '<label class="form-check gw-sc-usame"><input type="checkbox" class="form-check-input" data-usame' + (same ? ' checked' : '') + '> 날짜 모두 같게</label></div>';
    if (same) {
      var ms = $('scfStart') ? $('scfStart').value : '', me = ($('scfEnd') && $('scfEnd').value) || ms;
      if (ud.getAttribute('data-keys') !== keys) {
        ud.setAttribute('data-keys', keys);
        ud.innerHTML = head + '<div class="gw-sc-udate"><span class="gw-sc-urow-k">모든 팀장님</span>' +
          '<input type="date" class="form-control" data-ud-all="s" value="' + esc(ms) + '" aria-label="모든 팀장님 시작">' +
          '<span class="gw-sc-udate-sep" aria-hidden="true">~</span>' +
          '<input type="date" class="form-control" data-ud-all="e" value="' + esc(me) + '" aria-label="모든 팀장님 종료"></div>' +
          '<p class="gw-sc-f-help">팀장님마다 들어가는 날이 다르면 체크를 풀어 주세요.</p>';
      } else {
        var as = ud.querySelector('[data-ud-all="s"]'), ae = ud.querySelector('[data-ud-all="e"]');
        if (as && document.activeElement !== as) as.value = ms;
        if (ae && document.activeElement !== ae) ae.value = me;
      }
      return;
    }
    if (ud.getAttribute('data-keys') !== keys) {
      ud.setAttribute('data-keys', keys);
      ud.innerHTML = head + us.map(function (u) {
        var d = unitDate(u), lab = u.key === '@it' ? '아이티' : u.crew;
        return '<div class="gw-sc-udate"><span class="gw-sc-urow-k">' + esc(lab) + '</span>' +
          '<input type="date" class="form-control" data-ud-s="' + esc(u.key) + '" value="' + esc(d.s) + '" aria-label="' + esc(lab) + ' 시작">' +
          '<span class="gw-sc-udate-sep" aria-hidden="true">~</span>' +
          '<input type="date" class="form-control" data-ud-e="' + esc(u.key) + '" value="' + esc(d.e) + '" aria-label="' + esc(lab) + ' 종료"></div>';
      }).join('') + '<p class="gw-sc-f-help">팀장님마다 들어가는 날이 다르면 줄마다 고쳐 주세요.</p>';
    } else {                                   // 안 고친 줄은 아래 날짜를 따라감
      us.forEach(function (u) {
        if (form.udate[u.key] && form.udate[u.key].touched) return;
        var d = unitDate(u), si = ud.querySelector('[data-ud-s="' + cssq(u.key) + '"]'), ei = ud.querySelector('[data-ud-e="' + cssq(u.key) + '"]');
        if (si) si.value = d.s;
        if (ei) ei.value = d.e;
      });
    }
  }
  function splitTitles() {                   // 따로 = 팀장님마다 제목, 함께 = 제목 하나
    var us = crewUnits();
    if (form.umode === 'each') return us.map(function (u) { var d = unitDate(u); return { key: u.key, title: partsText(u.crew, unitStage(u), unitTodo(u)), s: d.s, e: d.e }; });
    var todo = ($('scfTitle') ? $('scfTitle').value : '').replace(/\s+/g, ' ').trim();
    var reg = regionOf($('scfPlace') ? $('scfPlace').value : '');
    var wl = wlTag();
    var head =us.map(function (u) { var s = unitStage(u); return crewWl(u.crew, wl) + (s && todo.indexOf(s) < 0 ? ' ' + s : ''); }).join(', ');
    if (reg && (todo.indexOf(reg) === 0 || head.indexOf(reg) >= 0)) reg = '';
    return [{ key: '@one', title: [head, reg, todo].filter(Boolean).join(' ') }];
  }
  function setCommonStage(v) {               // 공통 공정 칸에 값 넣기 — 목록에 있으면 버튼, 없으면 직접 입력
    form.stage = v;
    var inList = STAGES.indexOf(v) >= 0;
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-stage]'), function (b) { b.setAttribute('aria-pressed', String(inList && b.getAttribute('data-stage') === v)); });
    var ob = drawer.querySelector('[data-stage-other]'), oc = $('scfStageOther');
    if (ob) ob.setAttribute('aria-pressed', String(!!v && !inList));
    if (oc) { oc.hidden = !(v && !inList); oc.value = v && !inList ? v : ''; }
  }
  function cssq(s) { return window.CSS && CSS.escape ? CSS.escape(String(s)) : String(s).replace(/["\\]/g, '\\$&'); }
  function splitLocked() { return !!(form && form.udone && Object.keys(form.udone).length); }
  // 따로 만들기가 일부만 됨 — 시공팀·방식을 바꾸거나 만든 줄을 고치면 겹치거나 옛 제목으로 남으니 잠근다(11-30 흐름 점검)
  function lockSplit() {
    if (!splitLocked()) return;
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-smode], [data-umode], [data-crew-pick], [data-member], #scfCrew, [data-pmode], [data-usame]'), function (x) { x.disabled = true; });
    Object.keys(form.udone).forEach(function (k) {
      var q = '"' + cssq(k) + '"';
      Array.prototype.forEach.call(drawer.querySelectorAll('[data-ustage=' + q + '], [data-ustage-in=' + q + '], [data-utodo=' + q + '], [data-ud-s=' + q + '], [data-ud-e=' + q + ']'), function (x) { x.disabled = true; });
      Array.prototype.forEach.call(drawer.querySelectorAll('.gw-sc-urow, .gw-sc-udate'), function (row) {
        var hit = row.querySelector('[data-ustage=' + q + '], [data-ud-s=' + q + ']');
        var lab = row.querySelector('.gw-sc-urow-k');
        if (hit && lab && !lab.querySelector('.gw-sc-done')) lab.insertAdjacentHTML('beforeend', ' <span class="gw-sc-done">만듦</span>');
      });
    });
  }
  function carryUnit(u) {
    var st = unitStage(u), td = unitTodo(u), d = form.udate[u.key];
    if (st && !form.stage) setCommonStage(st);
    var t = $('scfTitle');
    if (td && t && !t.value.trim()) t.value = td;
    if (d && d.touched && d.s) { if ($('scfStart')) $('scfStart').value = d.s; if ($('scfEnd')) $('scfEnd').value = d.e || d.s; }
    form.smode = 'same';
  }
  function syncStageMode() {
    if (!form || !form.parts) return;
    var mode = $('scfStageMode'), each = $('scfStageEach'), same = $('scfStageSame'), rows = $('scfStageRows');
    if (!mode || !each || !same || !rows) return;
    var us = crewUnits(), many = form.mode === 'create' && us.length >= 2;
    // '팀장님마다 다르게'였는데 한 분만 남음 — 그분 몫(공정·할 일·날짜)을 공통 칸으로 옮겨 제목에서 빠지지 않게(11-30 흐름 점검)
    if (!many && form.smode === 'each' && us.length === 1) carryUnit(us[0]);
    mode.hidden = !many;
    var on = many && form.smode === 'each';
    each.hidden = !on;
    same.hidden = on;
    Array.prototype.forEach.call(mode.querySelectorAll('[data-smode]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-smode') === (on ? 'each' : 'same'))); });
    Array.prototype.forEach.call(each.querySelectorAll('[data-umode]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-umode') === form.umode)); });
    var un = $('scfUmodeN');
    if (un) un.textContent = '일정 ' + us.length + '개';
    each.setAttribute('data-uview', form.umode);     // 함께면 팀장님별 할 일 칸을 숨김(CSS). data-umode 는 버튼 이름이라 쓰면 안 됨(누르기가 엉킴)
    var perDate = on && form.umode === 'each', dr = $('scfDateRow'), ud = $('scfUdates');
    if (dr) dr.hidden = perDate;
    if (ud) ud.hidden = !perDate;
    if (perDate) renderUdates(us);
    checkPast();
    if (!on) return;
    var keys = us.map(function (u) { return u.key; }).join('|');
    if (rows.getAttribute('data-keys') !== keys) {      // 팀이 바뀌었을 때만 다시 그림(적던 칸이 지워지지 않게)
      rows.setAttribute('data-keys', keys);
      rows.innerHTML = us.map(function (u) {
        var cur = form.ustage[u.key] || '';
        var lab = u.key === '@it' ? '아이티' : u.crew;
        return '<div class="gw-sc-urow"><span class="gw-sc-urow-k">' + esc(lab) + '</span>' +
          '<div class="gw-sc-stage" role="group" aria-label="' + esc(lab) + ' 공정">' + STAGES.map(function (s) {
            return '<button type="button" class="gw-sc-chip" data-ustage="' + esc(u.key) + '" data-v="' + esc(s) + '" aria-pressed="' + (cur === s) + '">' + esc(s) + '</button>';
          }).join('') +
          '<input class="form-control form-control-sm gw-sc-urow-in" data-ustage-in="' + esc(u.key) + '" maxlength="20" autocomplete="off" placeholder="직접 입력" aria-label="' + esc(lab) + ' 공정 직접 입력" value="' + esc(STAGES.indexOf(cur) < 0 ? cur : '') + '">' +
          '</div>' +
          // 팀장님별 할 일(11-30 부장님) — 따로 만들 때만, 비우면 아래 공통 할 일
          '<input class="form-control gw-sc-urow-todo" data-utodo="' + esc(u.key) + '" maxlength="160" autocomplete="off" placeholder="' + esc(utodoPh()) + '" aria-label="' + esc(lab) + ' 할 일" value="' + esc((form.utodo || {})[u.key] || '') + '">' +
          '</div>';
      }).join('');
    }
  }
  function withWl(t, v) {                    // 미리 보기용 — 서버 with_workload 와 같은 규칙(작업량 자리만, 오전·오후와 '0.5일'의 '일'은 남김)
    var num = v === 'day' ? '1일' : v;
    var il = function (s) { return v && v !== 'day' && s.indexOf('일') >= 0 && s.indexOf('.') >= 0 ? '일' : ''; };
    var tidy = function (s) { return s.replace(/\s+/g, ' ').trim(); };
    var m = WLP.exec(t);
    // 작업량을 '없음'으로 해도 '(오전0.5)'의 오전·오후는 '(오전)'으로 남김(12-04 부장님 오전·오후 고르기)
    if (m) return tidy(t.slice(0, m.index) + (v ? '(' + (m[1] || '').trim() + num + il(m[0]) + ')' : (m[1] ? '(' + m[1].trim() + ')' : '')) + t.slice(m.index + m[0].length));
    m = WLB.exec(t);
    if (m) return tidy(t.slice(0, m.index + m[1].length) + (v ? num + il(m[2]) : '') + t.slice(m.index + m[0].length));
    var hp = v && v !== 'day' ? /\(\s*(오전|오후)\s*\)/.exec(t) : null;   // '남진열(오후)'에 0.5 → '남진열(오후0.5)'('(오후)(0.5)'로 두 번 안 붙임)
    if (hp) return tidy(t.slice(0, hp.index) + '(' + hp[1] + num + ')' + t.slice(hp.index + hp[0].length));
    var c = v ? crewRe().exec(t) : null;     // 작업량이 없던 제목 — 시공팀 바로 뒤(서버 _crew_re 와 같게), 없으면 끝
    if (c) return tidy(t.slice(0, c.index + c[0].length) + '(' + num + ')' + t.slice(c.index + c[0].length));
    return v ? tidy(t + ' (' + num + ')') : t;
  }
  function crewRe() {
    var names = ((data && data.crew_names) || ['아이티']).slice().sort(function (a, b) { return b.length - a.length; });
    var esc2 = function (s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
    return new RegExp('(?:' + names.map(esc2).join('|') + ')\\d*(?=[\\s(:+,/]|$)(?:\\([^()]*\\))*');
  }
  function formWl(cur, curH) {
    return '<div class="gw-sc-f"><span class="form-label d-block" id="scfWlLabel">작업량 <span class="gw-sc-opt">선택</span></span>' +
      '<div class="gw-sc-fwl"><div class="gw-seg gw-sc-wl" role="group" aria-labelledby="scfWlLabel">' + WL.map(function (w) {
        return '<button type="button" class="gw-seg-btn" data-fwl="' + w[0] + '" aria-pressed="' + (cur === w[0]) + '">' + w[1] + '</button>';
      }).join('') + '</div>' + wlOther(cur).replace('data-wl-other', 'data-fwl-other') + '</div>' +
      // 오전·오후(12-04 부장님) — 0.3·0.5로 잡힌 일정이 언제인지 알아야 남은 반나절에 다른 일을 넣음. 하루짜리는 숨김
      '<div class="gw-sc-fhalf" id="scfHalf"' + (cur === 'day' ? ' hidden' : '') + '><span class="gw-sc-fhalf-k" id="scfHalfLabel">시간대</span>' +
        '<div class="gw-seg gw-sc-wl" role="group" aria-labelledby="scfHalfLabel">' + HALVES.map(function (h) {
          return '<button type="button" class="gw-seg-btn" data-fhalf="' + h + '" aria-pressed="' + (curH === h) + '">' + h + '</button>';
        }).join('') + '</div></div>' +
      '<p class="gw-sc-f-help">제목의 시공팀 바로 뒤에 (0.5)·(오전0.5)처럼 붙어요. 하루는 (1일)이에요.</p></div>';
  }
  function setFormWl(v) {
    if (!form) return;
    form.wl = v; form.wlTouched = true;
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-fwl]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-fwl') === v)); });
    var o = drawer.querySelector('[data-fwl-other]');
    if (o) { o.value = WL_OTHER.indexOf(v) >= 0 ? v : ''; o.classList.toggle('on', !!o.value); }
    var hr = $('scfHalf');
    if (hr) hr.hidden = v === 'day';
    // 하루로 바꾸면 오전·오후는 뜻이 없음 — 만들기는 제목에 안 붙임(wlTag). 고른 오전·오후(form.half)는 그대로 두어
    //   하루가 아닌 값으로 돌아오면 다시 붙음. 작업량 줄은 만들기 창에만(12-05 가 안 — 고치기는 일정 창에서)
    syncHalf();
    syncPreview();
  }
  // ── 오전·오후(12-04 부장님) — 직원들이 쓰던 모양 그대로: 작업량이 있으면 '(오전0.5)', 없으면 시공팀 뒤 '(오전)' ──
  //   옛 제목은 '남진열(오후)'·'(오전0.5)'·'SH 오전 아이티'·'오후(0.5)'처럼 제각각 — 그중 하나를 읽고 그 자리만 바꿈.
  //   '(오후2시~)'·'아이티(오후2)'(인원)·'(오전일찍)'·'늦은오후시작'처럼 뒤에 다른 말이 붙은 건 오전·오후 표시로 안 봄.
  //   띄어 써도 숫자가 바로 오면('오후 2시 방문'·'아이티(오후 2)') 시각·인원이라 안 봄(12-04 점검)
  var HALVES = ['오전', '오후'];
  var HALF_TOKEN = /(^|[\s(:,])(오전|오후)(?=$|[):,(]|0?\.\d|\s(?!\d))/;
  function halfOf(t) {
    t = t || '';
    var m = WLP.exec(t);
    if (m && m[1]) return m[1].trim();
    m = HALF_TOKEN.exec(t);
    return m ? m[2] : '';
  }
  function dropHalf(t) {
    var m = WLP.exec(t);
    if (m && m[1]) return t.slice(0, m.index) + '(' + m[0].slice(1).replace(/^\s*(?:오전|오후)\s*/, '') + t.slice(m.index + m[0].length);
    var p = /\(\s*(?:오전|오후)\s*\)/.exec(t);
    if (p) return t.slice(0, p.index) + ' ' + t.slice(p.index + p[0].length);
    m = HALF_TOKEN.exec(t);
    if (m) return t.slice(0, m.index + m[1].length) + t.slice(m.index + m[0].length);
    return t;
  }
  function withHalf(t, h) {                  // 고치기 창 — 제목 칸 글자에서 오전·오후 자리만 바꿈
    // 여러 팀장님 일정 하나('남진열(오후0.5), 이경택(오후0.5)')는 모든 자리를 같이 바꿈(12-04 점검 — 첫 괄호만 바뀌어 섞였음)
    var s = t || '', prev;
    for (var i = 0; i < 8 && halfOf(s); i++) { prev = s; s = dropHalf(s); if (s === prev) break; }
    if (h) {
      var wlg = new RegExp(WLP.source, 'g'), c;
      if (WLP.test(s)) s = s.replace(wlg, function (w) { return '(' + h + w.slice(1).replace(/^\s+/, ''); });
      else if ((c = crewRe().exec(s))) s = s.slice(0, c.index + c[0].length) + '(' + h + ')' + s.slice(c.index + c[0].length);
      else s = s + ' (' + h + ')';
    }
    return s.replace(/\(\s+/g, '(').replace(/\s+\)/g, ')').replace(/\(\)/g, '').replace(/\s+/g, ' ').trim();
  }
  function curHalf() {                       // 만들기 창에서 고른 값(고치기 창엔 시간대 줄이 없음, 12-05)
    return form ? form.half || '' : '';
  }
  function syncHalf() {
    var h = curHalf();
    Array.prototype.forEach.call(drawer.querySelectorAll('[data-fhalf]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-fhalf') === h)); });
  }
  function setFormHalf(h) {                  // 누른 걸 다시 누르면 풀림
    if (!form) return;
    form.half = curHalf() === h ? '' : h;
    syncHalf();
    syncPreview();
  }
  function wlTag() {                         // 만들기 제목의 작업량 괄호 — '(0.5)'·'(오전0.5)'·'(오전)'·'(1일)'
    if (!form) return '';
    var n = form.wl ? (form.wl === 'day' ? '1일' : form.wl) : '';
    var h = form.half && form.wl !== 'day' ? form.half : '';
    return h || n ? '(' + h + n + ')' : '';
  }

  // 공사 칸·작업량은 서버가 받을 때만(재시작 전 서버엔 공사 찾기 API 가 없어 404 HTML → 공용 로그인 감시가
  //   '로그인 끝남'으로 보고 로그인 → 프로젝트 화면으로 튕겼음, 11-30)
  function canLink() { return !!(data && data.form >= 2); }

  // ── 공사 칸(11-30 부장님 '일정 만들 때 프로젝트 연결 — 서브 일정 관리') ──────────────
  //   코드·현장·고객으로 찾아 고르면 이 공사 일정으로 이어짐. 제목·장소·담당이 비어 있거나 전에 채운 그대로면 채움(고칠 수 있음)
  // 만들 때는 [공사 선택하기 | 등록 전 공사 | 공사와 관계없음] 중 하나를 꼭(11-30 부장님 — 깜빡 안 고르는 일정 막기)
  var PMODE_HELP = {
    pick: '고르면 이 공사 일정으로 이어지고, 제목·장소를 채워 드려요.',
    pre: '공사를 등록한 뒤 공사 대조에서 이 일정을 공사와 이어 주세요.',
    none: '공사와 잇지 않아요. 공사 대조에서도 묻지 않아요.'
  };
  function syncPMode() {
    var seg = $('scfPMode');
    if (!seg || !form) return;
    Array.prototype.forEach.call(seg.querySelectorAll('[data-pmode]'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-pmode') === form.pmode)); });
    var pick = form.pmode === 'pick';
    if (pick) { renderPicked(); return; }
    showHas([]);                                // 서브 일정 표시·버튼 글자도 되돌림(11-30 흐름 점검)
    ['scfPicked', 'scfPBox', 'scfHas'].forEach(function (id) { var el = $(id); if (el) el.hidden = true; });
    var help = $('scfProjHelp');
    if (help) help.textContent = PMODE_HELP[form.pmode] || '';
  }
  function projField() {
    var create = form && form.mode === 'create';
    return '<div class="gw-sc-f gw-sc-pf"><label class="form-label" for="scfProj">공사' + (create ? '' : ' <span class="gw-sc-opt">선택</span>') + '</label>' +
      (create ? '<div class="gw-seg gw-sc-kind gw-sc-pmode" id="scfPMode" role="group" aria-label="공사와의 관계">' +
        '<button type="button" class="gw-seg-btn" data-pmode="pick" aria-pressed="true">공사 선택하기</button>' +
        '<button type="button" class="gw-seg-btn" data-pmode="pre" aria-pressed="false">등록 전 공사</button>' +
        '<button type="button" class="gw-seg-btn" data-pmode="none" aria-pressed="false">공사와 관계없음</button></div>' : '') +
      '<div class="gw-sc-picked" id="scfPicked" hidden></div>' +
      '<div class="gw-sc-has" id="scfHas" role="status" hidden></div>' +
      '<div class="gw-sc-pbox" id="scfPBox"><input type="search" class="form-control" id="scfProj" role="combobox" aria-expanded="false" ' +
        'aria-controls="scfProjList" aria-autocomplete="list" aria-describedby="scfProjHelp" placeholder="코드·현장·고객으로 찾기" autocomplete="off" spellcheck="false">' +
      '<ul class="gw-sc-plist" id="scfProjList" role="listbox" aria-label="찾은 공사" hidden></ul></div>' +
      '<p class="gw-sc-f-help" id="scfProjHelp">고르면 이 공사 일정으로 이어지고, 제목·장소를 채워 드려요.</p></div>';
  }
  function projLine(p) {
    var span = p.start ? (p.end && p.end !== p.start ? md(p.start) + ' ~ ' + md(p.end) : md(p.start)) : '날짜 없음';
    return [p.addr || p.client || '', p.what || '', span].filter(Boolean).join(' · ');
  }
  function renderPicked() {
    var box = $('scfPicked'), pbox = $('scfPBox'), help = $('scfProjHelp');
    if (!box || !form) return;
    var p = form.proj;
    box.hidden = !p;
    pbox.hidden = !!p;
    if (form.pmode && form.pmode !== 'pick') { syncPMode(); return; }
    if (!p) { box.innerHTML = ''; showHas([]); if (help) help.textContent = PMODE_HELP.pick; return; }
    box.innerHTML = '<div class="gw-sc-picked-main"><b>' + esc(p.code) + '</b>' + (p.cancel ? '<span class="gw-sc-link-tag warn">취소된 공사</span>' : '') +
      '<span class="gw-sc-picked-sub">' + esc(projLine(p)) + '</span></div>' +
      (form.auto ? '' : '<button type="button" class="btn btn-sm btn-outline-secondary" data-proj-clear aria-label="' + esc(p.code + ' 공사 선택 해제') + '">해제</button>');
    if (help) help.textContent = form.auto ? '공사 등록으로 자동으로 만든 일정이라 공사를 바꿀 수 없어요.' : '이 공사 일정으로 이어져요.';
  }
  function loadFormProject(ev) {
    var f0 = form;
    var q = '?id=' + encodeURIComponent(ev.id) + '&title=' + encodeURIComponent(ev.title || '') +
      '&start=' + encodeURIComponent(ev.start || '') + '&end=' + encodeURIComponent(ev.end || '') + '&owner=' + encodeURIComponent(ev.owner || '');
    getJson('/api/schedule/links/by-event' + q)
      .catch(function () {
        // 이어진 공사를 못 읽었으면 '이어진 공사 없음'으로 보고 바꾸게 두지 않음 — 공사 칸은 잠그고 그대로 저장(11-30 점검)
        if (form !== f0) return null;
        form.projLocked = true;
        var pb = $('scfPBox'), help = $('scfProjHelp');
        if (pb) pb.hidden = true;
        if (help) help.textContent = '이어진 공사를 불러오지 못해 공사는 바꿀 수 없어요. 저장해도 공사 연결은 그대로예요. 바꾸려면 창을 닫았다 다시 열어 주세요.';
        return null;
      })
      .then(function (j) {
        if (form !== f0 || !j || !j.link) return;          // 이어진 공사만(제목으로 짐작한 공사는 고르지 않음)
        var p = (j.projects || []).filter(function (x) { return x.code === j.link.code; })[0] || { code: j.link.code };
        form.proj = p; form.projOrig = p.code; form.auto = j.link.origin === 'auto';
        renderPicked();
        loadHas(p.code);
      });
  }
  var projT = null, projSeq = 0, projHits = [];
  function searchProj(v) {
    clearTimeout(projT);
    var q = String(v || '').trim();
    if (!q) { showProjList([], ''); return; }
    projT = setTimeout(function () {
      var seq = ++projSeq;
      getJson('/api/schedule/projects?q=' + encodeURIComponent(q))
        .then(function (j) { if (seq === projSeq && $('scfProj')) showProjList(j.projects || [], q); },
          function () { if (seq === projSeq && $('scfProj')) showProjList([], q, true); });   // 실패를 '없음'으로 보이지 않게(11-30 점검)
    }, 200);
  }
  function showProjList(list, q, failed) {
    var ul = $('scfProjList'), inp = $('scfProj');
    if (!ul || !inp) return;
    projHits = list;
    inp.removeAttribute('aria-activedescendant');
    if (!q) { ul.hidden = true; ul.innerHTML = ''; inp.setAttribute('aria-expanded', 'false'); return; }
    ul.innerHTML = list.length ? list.map(function (p, i) {
      return '<li role="option" id="scfPO' + i + '" class="gw-sc-popt" data-pi="' + i + '" aria-selected="false">' +
        '<b>' + esc(p.code) + '</b>' + (p.cancel ? ' <span class="gw-sc-link-tag warn">취소</span>' : '') +
        '<span>' + esc(projLine(p)) + '</span></li>';
    }).join('') : '<li class="gw-sc-pnone" role="presentation">' + (failed ? '공사를 찾지 못했어요. 잠시 뒤 다시 찾아 주세요.' : '찾은 공사가 없어요.') + '</li>';
    ul.hidden = false;
    inp.setAttribute('aria-expanded', 'true');
  }
  function moveProj(d) {
    var ul = $('scfProjList'), inp = $('scfProj');
    var opts = ul ? ul.querySelectorAll('[role="option"]') : [];
    if (!opts.length) return;
    var cur = -1;
    Array.prototype.forEach.call(opts, function (o, i) { if (o.getAttribute('aria-selected') === 'true') cur = i; });
    var n = (cur + d + opts.length) % opts.length;
    Array.prototype.forEach.call(opts, function (o, i) { o.setAttribute('aria-selected', String(i === n)); });
    inp.setAttribute('aria-activedescendant', opts[n].id);
    opts[n].scrollIntoView({ block: 'nearest' });
  }
  // 고른 공사에 이미 이어진 일정 — 공사 등록 때 자동으로 만든 일정(메인)이 있으면 '서브 일정'으로 이어진다고 알림(11-30 부장님)
  function loadHas(code) {
    if (!(data && data.form >= 3)) return;        // 재시작 전 서버엔 이 주소가 없음(404 HTML → 로그인 감시가 튕김)
    var f0 = form;
    getJson('/api/schedule/projects/' + encodeURIComponent(code) + '/events')
      .then(function (j) {
        if (form !== f0 || !form.proj || form.proj.code !== code) return;
        var mine = form.ev ? form.ev.id : '';
        showHas((j.events || []).filter(function (e) { return e.id !== mine; }));
      }, function () {
        // 못 읽었으면(서버 503 포함) '이어진 일정 없음'처럼 보이지 않게 알림(11-30 점검)
        if (form !== f0 || !form.proj || form.proj.code !== code) return;
        showHas([]);
        var box = $('scfHas');
        if (!box) return;
        box.innerHTML = '<p class="gw-sc-has-h">이 공사에 이미 이어진 일정이 있는지 확인하지 못했어요. 자동 일정과 겹치지 않는지 달력에서 확인해 주세요.</p>';
        box.hidden = false;
      });
  }
  function showHas(list) {
    var box = $('scfHas'), btn = $('scfSave');
    if (!box) return;
    var sub = !!list.length && form && form.mode !== 'edit';
    if (form) form.sub = sub;
    if (btn && !btn.disabled) btn.textContent = form && form.mode === 'edit' ? '고친 내용 저장' : (sub ? '서브 일정 만들기' : '만들기');
    if (!list.length) { box.hidden = true; box.innerHTML = ''; return; }
    var auto = list.filter(function (e) { return e.origin === 'auto'; }).length;
    var line = function (e) { return '<li><span class="gw-sc-has-d">' + esc(spanText(e.start, e.end)) + '</span>' + esc(e.title) + '</li>'; };
    box.innerHTML = '<p class="gw-sc-has-h">' + (auto ? '공사 등록 때 자동으로 만든 일정이 이미 있어요.' : '이 공사에 이어진 일정이 ' + list.length + '개 있어요.') + '</p>' +
      '<ul>' + list.slice(0, 3).map(line).join('') + (list.length > 3 ? '<li class="gw-sc-has-more">외 ' + (list.length - 3) + '개</li>' : '') + '</ul>' +
      '<p class="gw-sc-has-f">' + (form && form.mode === 'edit' ? '이 일정도 같은 공사 일정으로 이어져요.' : '이 일정은 같은 공사의 서브 일정(선배관·마무리 등)으로 이어져요. 같은 일정이면 만들지 말고 위 일정을 고쳐 주세요.') + '</p>';
    box.hidden = false;
  }
  function pickProj(p) {
    if (!form || !p) return;
    form.proj = p;
    loadHas(p.code);
    var t = $('scfTitle'), pl = $('scfPlace'), ow = $('scfOwner'), cr = $('scfCrew');
    if (form.parts) {                          // 시공팀·할 일 조각(재시작 전 서버면 todo 가 없어 공사 내용 그대로)
      var todo = p.todo !== undefined ? p.todo : (p.what || '');
      if (cr && p.crew !== undefined && (!cr.value.trim() || cr.value === form.fill.crew)) {
        var pc0 = p.crew ? composeCrew(parseCrew(p.crew)) : '';     // '김재광 남진열' → '김재광, 남진열'(버튼과 같은 모양)
        cr.value = pc0; form.fill.crew = pc0;
      }
      if (t && todo && (!t.value.trim() || t.value === form.fill.title)) { t.value = todo; form.fill.title = todo; }
    } else if (t && p.text && (!t.value.trim() || t.value === form.fill.title)) { t.value = p.text; form.fill.title = p.text; }
    if (pl && p.addr && (!pl.value.trim() || pl.value === form.fill.place)) { pl.value = p.addr.slice(0, 200); form.fill.place = pl.value; }
    if (ow && p.initial && Array.prototype.some.call(ow.options, function (o) { return o.value === p.initial; })) ow.value = p.initial;   // 메인 일정처럼 공사 담당 이니셜
    showProjList([], '');
    renderPicked();
    syncMembers();
    syncPreview();
    checkSpan();
    checkCrew();
    if (t) t.focus({ preventScroll: true });
  }
  // 고른 공사의 공사 기간 밖이면 알림(11-30 부장님) — 공사 날짜가 바뀐 거면 PM 에서도 고치게
  // 지난 날짜(11-30 부장님 '올해 날짜를 눌러야 하는데 전년도를 누르는 경우') — 막지는 않음(뒤늦게 올리는 지난 일정이 있어서).
  //   7일 안이면 안내만, 그보다 지났으면 칸을 빨갛게 하고 연도를 굵게, [만들기] 때 한 번 더 물음. 새로 만들 때만(지난 일정 고치기는 그대로)
  var PAST_WARN_DAYS = 7;
  function longDate(s) { var d = parse(s); return '<b>' + d.getFullYear() + '년</b> ' + (d.getMonth() + 1) + '월 ' + d.getDate() + '일'; }
  function pastDates() {                     // 지금 창에서 쓰는 날짜 칸들(팀장님별 줄이 보이면 그 줄들)
    var ud = $('scfUdates');
    if (ud && !ud.hidden) return Array.prototype.slice.call(ud.querySelectorAll('input[type=date]'));
    return [$('scfStart'), $('scfEnd')].filter(Boolean);
  }
  function checkPast() {
    var n = $('scfPastNote');
    if (!n || !form || form.mode !== 'create') { if (n) n.hidden = true; return; }
    var limit = iso(addDays(parse(todayIso), -PAST_WARN_DAYS));
    var els = pastDates(), oldest = '';
    els.forEach(function (el) {
      var v = el.value, far = !!v && v < limit;
      el.classList.toggle('gw-sc-past-in', far);
      if (v && v < todayIso && (!oldest || v < oldest)) oldest = v;
    });
    n.hidden = !oldest;
    n.classList.toggle('far', !!oldest && oldest < limit);
    n.innerHTML = !oldest ? '' : oldest < limit
      ? longDate(oldest) + '이에요. 날짜가 맞는지 확인해 주세요.'
      : '지난 날짜예요(' + esc(shortMd(oldest)) + ').';
  }
  function pastOk(days) {                    // [만들기] 직전 — 7일보다 지난 날짜면 한 번 더 묻기
    if (!form || form.mode !== 'create') return true;
    var limit = iso(addDays(parse(todayIso), -PAST_WARN_DAYS));
    var far = days.filter(function (v) { return v && v < limit; }).sort()[0];
    if (!far) return true;
    var d = parse(far);
    return window.confirm(d.getFullYear() + '년 ' + (d.getMonth() + 1) + '월 ' + d.getDate() + '일, 지난 날짜예요.\n이 날짜로 만들까요?');
  }
  function dateRange() {                     // 지금 창의 날짜 범위 — 팀장님별 날짜를 쓰면 줄들의 처음~끝
    var ms = $('scfStart') ? $('scfStart').value : '', me = ($('scfEnd') && $('scfEnd').value) || ms;
    if (!(form && form.udate && splitOn() && form.umode === 'each')) return { s: ms, e: me };
    var s = '', e = '';
    crewUnits().forEach(function (u) { var d = unitDate(u); if (d.s && (!s || d.s < s)) s = d.s; if (d.e && (!e || d.e > e)) e = d.e; });
    return { s: s || ms, e: e || me };
  }
  function checkSpan() {
    var n = $('scfSpanNote');
    if (!n) return;
    var p = form && form.proj, rg = dateRange(), s = rg.s, en = rg.e;
    var out = p && p.start && s && (s < p.start || en > (p.end || p.start));
    n.hidden = !out;
    n.textContent = out ? '공사 기간(' + (p.end && p.end !== p.start ? md(p.start) + ' ~ ' + md(p.end) : md(p.start)) + ') 밖이에요. 공사 날짜가 바뀌었으면 PM에서도 고쳐 주세요.' : '';
  }
  function clearProj() {
    if (!form || form.auto) return;
    form.proj = null;
    checkSpan();
    renderPicked();
    var inp = $('scfProj');
    if (inp) { inp.value = ''; inp.focus(); }
  }
  drawer.addEventListener('mousedown', function (e) {      // 고르는 동안 입력 칸이 포커스를 잃어 목록이 닫히지 않게
    if (e.target.closest('.gw-sc-popt')) e.preventDefault();
  });
  // 고치기 창 직접 적기 — 공정은 입력이 끝났을 때(칸을 벗어나거나 Enter) 제목에 넣음. 칠 때마다 넣으면 한글 조합 중 글자
  //   ('배'·'백')가 제목의 다른 낱말을 덮었음(12-02 점검 H1). 팀장님 이름 칸 Enter = [넣기](L4)
  function esApplyOther() {
    var o = $('scfEsOther');
    if (!o || !form) return;
    var v2 = o.value.replace(/\s+/g, ' ').trim();
    if (v2 === (form.esCustom || '')) return;
    esSet(v2);
    form.esCustom = v2;
    esRender();
  }
  drawer.addEventListener('change', function (e) { if (e.target.id === 'scfEsOther') esApplyOther(); });
  drawer.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && !e.isComposing && e.target.id === 'scfEsOther') { e.preventDefault(); esApplyOther(); return; }
    if (e.key === 'Enter' && !e.isComposing && e.target.id === 'scfEcCrewIn') { e.preventDefault(); ecAdd(); return; }
    // 시공팀·공정 직접 입력·할 일 칸에서 Enter 가 바로 저장되던 것(11-30 흐름 점검) — 메모 칸은 줄바꿈
    if (e.key === 'Enter' && e.target.tagName === 'INPUT' && e.target.id !== 'scfProj' && e.target.closest('#scForm')
        && !/^(button|submit|checkbox|radio)$/.test(e.target.type)) { e.preventDefault(); return; }
    if (e.target.id !== 'scfProj') return;
    var ul = $('scfProjList');
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); if (ul && !ul.hidden) moveProj(e.key === 'ArrowDown' ? 1 : -1); return; }
    if (e.key === 'Enter') {
      e.preventDefault();                       // 공사 칸의 Enter 는 저장이 아니라 고르기
      var a = ul && ul.querySelector('[aria-selected="true"]');
      if (a) pickProj(projHits[+a.getAttribute('data-pi')]);
      else if (projHits.length === 1) pickProj(projHits[0]);
      return;
    }
    if (e.key === 'Escape' && ul && !ul.hidden) { e.preventDefault(); e.stopPropagation(); showProjList([], ''); }
  });
  drawer.addEventListener('focusout', function (e) {
    if (e.target.id === 'scfProj') setTimeout(function () { if (document.activeElement !== $('scfProj')) showProjList([], ''); }, 0);
  });
  function qt(t) { return '‘<span class="gw-sc-qt">' + esc(t) + '</span>’'; }   // 미리 보기 제목에 색(11-30 부장님)
  function syncPreview() {
    var p = $('scfPreview');
    if (!p) return;
    checkPast();
    if (splitOn()) {
      var hp = $('scfUmodeHelp');
      var hasPart = $('scfTitle').value.trim() || crewUnits().some(function (u) { return unitStage(u) || (form.umode === 'each' && unitTodo(u)); });
      if (hp && !hasPart) hp.innerHTML = '<span class="gw-sc-umode-h">할 일을 적거나 공정을 고르면 여기에 제목이 보여요.</span>';
      else if (hp) {
        var hs = splitTitles();
        hp.innerHTML = '<span class="gw-sc-umode-h">달력에 이렇게 생겨요' + (hs.length > 1 ? ' — 일정 ' + hs.length + '개' : ' — 일정 1개') + '</span>' +
          '<ul>' + hs.map(function (x) { return '<li><span class="gw-sc-qt">' + esc(previewTitle($('scfOwner').value, x.title)) + '</span>' + (x.s ? ' <span class="gw-sc-umode-d">(' + esc(spanShort(x.s, x.e)) + ')</span>' : '') + '</li>'; }).join('') + '</ul>';
      }
      var ts = $('scfTitle').value.trim() || crewUnits().some(function (u) { return unitStage(u) || (form.umode === 'each' && unitTodo(u)); }) ? splitTitles() : [];
      p.innerHTML = !ts.length ? '할 일을 적거나 공정을 고르면 제목이 돼요.'
        : ts.length === 1 ? '달력에는 ' + qt(previewTitle($('scfOwner').value, ts[0].title)) + ' 제목으로 보여요.'
        : '달력에 일정 ' + ts.length + '개가 생겨요: ' + ts.map(function (x) { return qt(previewTitle($('scfOwner').value, x.title)); }).join(', ');
      return;
    }
    var t = form && form.parts ? (($('scfTitle').value.trim() || form.stage ? previewTitle($('scfOwner').value, partsText()) : ''))
      : previewTitle($('scfOwner').value, $('scfTitle').value);
    p.innerHTML = t ? '달력에는 ' + qt(t) + ' 제목으로 보여요.'
      : (form && form.parts ? '할 일을 적으면 담당·시공팀·지역과 함께 제목이 돼요.' : '고른 사람 이니셜이 제목 앞에 붙어요.');
  }
  function cancelForm() {
    if (closeBlocked()) return;           // 저장·지우기를 기다리는 중(11-30 점검)
    if (form && form.ev) { var ev = form.ev, fr = form.from; form = null; openEvent(ev, fr, false); return; }
    if (form && form.back) { var bk = form.back, bf = form.backFrom; form = null; openEvent(bk, bf, false); return; }
    var back = form && form.from;
    form = null;
    if (back) openDay(back); else closeDrawer();
  }
  // 알림 — 잘 됐다는 알림은 8초 뒤 걷고, 주의(warn)는 [닫기]를 누르거나 다음 알림이 올 때까지 둠
  //   (공사 연결 실패 같은 주의가 8초 만에 사라져 못 보던 것, 11-30 점검)
  function flash(msg, warn) {
    var f = $('scFlash');
    if (!f) return;
    clearTimeout(flash.t);
    f.classList.toggle('gw-callout-warn', !!warn);
    f.hidden = !msg;
    if (!msg) { f.textContent = ''; return; }
    if (warn) {
      f.innerHTML = '<span>' + esc(msg) + '</span> <button type="button" class="btn btn-link btn-sm p-0 ms-1 align-baseline" data-flash-close>닫기</button>';
    } else {
      f.textContent = msg;
      flash.t = setTimeout(function () { f.hidden = true; }, 8000);
    }
  }
  if ($('scFlash')) $('scFlash').addEventListener('click', function (e) {
    if (e.target.closest('[data-flash-close]')) flash('');
  });
  // 그사이 구글에서 바뀌었거나 이미 지워진 일정 — 창을 닫고 새로 받아 보여 줌
  function staleClose(err) {
    form = null;
    closeDrawer();
    flash(err.message, true);
    load(true);
  }
  function afterSave(msg, day, warn) {
    form = null;
    closeDrawer();
    if (day) {
      var r = range();
      if (day < iso(r.start) || day > iso(r.end)) state.cur = parse(day);   // 다른 달에 만들었으면 그 달로
    }
    flash(msg, warn);
    load();
  }

  drawer.addEventListener('input', function (e) {
    if (e.target.id === 'scfTitle' || e.target.id === 'scfCrew' || e.target.id === 'scfPlace') syncPreview();
    if (e.target.id === 'scfTitle' && form && form.mode === 'edit') ecRender();

    if (e.target.hasAttribute && e.target.hasAttribute('data-utodo') && form) {
      form.utodo = form.utodo || {};
      form.utodo[e.target.getAttribute('data-utodo')] = e.target.value;
      syncPreview();
    }
    if (e.target.hasAttribute && e.target.hasAttribute('data-ustage-in') && form) {
      var ik = e.target.getAttribute('data-ustage-in');
      form.ustage[ik] = e.target.value.replace(/\s+/g, ' ').trim();
      Array.prototype.forEach.call(e.target.closest('.gw-sc-urow').querySelectorAll('[data-ustage]'), function (b) { b.setAttribute('aria-pressed', 'false'); });
      syncPreview();
    }
    if (e.target.id === 'scfStageOther' && form) { form.stage = e.target.value.replace(/\s+/g, ' ').trim(); syncPreview(); }
    if (e.target.id === 'scfCrew') { syncMembers(); checkCrew(); }
    if (e.target.id === 'scfProj') searchProj(e.target.value);
    if (e.target.id === 'scfOffNote') syncOff();
    if (e.target.getAttribute('aria-invalid')) {       // 고치기 시작하면 빨간 안내는 걷음
      e.target.removeAttribute('aria-invalid');
      var er = $('scfErr');
      if (er) er.textContent = '';
    }
  });
  drawer.addEventListener('change', function (e) {
    var t = e.target;
    if (t.id === 'scfOwner') syncPreview();
    if (t.hasAttribute('data-fwl-other') && t.value) setFormWl(t.value);
    if (t.id === 'scfAllDay') $('scfTimes').hidden = t.checked;
    if (t.hasAttribute('data-usame') && form) {
      form.usame = t.checked;
      syncStageMode(); syncPreview(); checkSpan(); checkCrew(); checkPast();
      return;
    }
    if (t.hasAttribute('data-ud-all') && form) {      // '모든 팀장님' 줄 = 위 시작·종료(숨김)를 바꿈
      var ms2 = $('scfStart'), me2 = $('scfEnd');
      if (t.getAttribute('data-ud-all') === 's') { if (ms2) ms2.value = t.value; if (me2 && me2.value && me2.value < t.value) me2.value = t.value; }
      else if (me2) me2.value = t.value;
      var other = drawer.querySelector('[data-ud-all="e"]');
      if (other && me2) other.value = me2.value;
      syncPreview(); checkSpan(); checkCrew(); checkPast();
      return;
    }
    if (t.hasAttribute('data-ud-s') || t.hasAttribute('data-ud-e')) {
      var uk2 = t.getAttribute('data-ud-s') || t.getAttribute('data-ud-e');
      var si2 = drawer.querySelector('[data-ud-s="' + cssq(uk2) + '"]'), ei2 = drawer.querySelector('[data-ud-e="' + cssq(uk2) + '"]');
      if (si2 && ei2 && t === si2 && ei2.value && ei2.value < si2.value) ei2.value = si2.value;   // 시작을 뒤로 옮기면 종료도 따라감
      form.udate[uk2] = { s: si2 ? si2.value : '', e: ei2 ? ei2.value : '', touched: true };
      syncPreview();
      checkSpan();
      checkCrew();
    }
    if (t.id === 'scfStart' && $('scfEnd').value && $('scfEnd').value < t.value) $('scfEnd').value = t.value;   // 시작을 뒤로 옮기면 종료도 따라감
    if ((t.id === 'scfStart' || t.id === 'scfEnd') && form && form.udate) { syncStageMode(); syncPreview(); }
    if (t.type === 'date') checkPast();
    if (t.id === 'scfStart' || t.id === 'scfEnd') { checkSpan(); checkCrew(); syncOff(); }
  });
  drawer.addEventListener('submit', function (e) {
    if (e.target.id !== 'scForm' || !form) return;
    e.preventDefault();
    if (busy === form) return;              // 답을 기다리는 중 Enter 로 또 보내지 않게(11-30 점검)
    if (form.kind === 'off') { submitOff(e.target); return; }
    if (form.mode === 'edit') {         // 칸을 벗어나지 않고 바로 저장을 눌러도 적은 공정·팀장님이 빠지지 않게(12-02 점검 L4)
      esApplyOther();
      if ($('scfEcCrewIn') && $('scfEcCrewIn').value.trim()) ecAdd();
    }
    var f = e.target, err = $('scfErr'), btn = $('scfSave');
    var body = {
      title: f.title.value, owner: f.owner.value, start: f.start.value, end: f.end.value || f.start.value,
      all_day: f.all_day.checked, time: f.time.value, time_end: f.time_end.value,
      place: f.place.value, desc: f.desc.value
    };
    if (form.mode === 'create' && $('scfPMode') && form.pmode === 'pick' && !form.proj) {
      err.textContent = '공사를 고르거나, 등록 전 공사·공사와 관계없음을 골라 주세요.';
      if ($('scfProj')) { $('scfProj').setAttribute('aria-invalid', 'true'); $('scfProj').focus(); }
      return;
    }
    if (splitLocked() && !(splitOn() && form.umode === 'each')) {
      err.textContent = '이미 만든 일정이 있어요. [팀장님마다 따로]로 못 만든 것만 다시 만들어 주세요.';
      return;
    }
    var splitList = null;
    if (splitOn()) {
      var anyS = crewUnits().some(function (u) { return unitStage(u) || (form.umode === 'each' && unitTodo(u)); });
      splitList = (body.title.trim() || anyS) ? splitTitles() : [];
      body.title = splitList.length ? splitList[0].title : '';
      if (splitList.length && form.umode === 'each') {
        var noS = crewUnits().filter(function (u) { return !unitStage(u) && !unitTodo(u); });
        if (!body.title.trim() || (!f.title.value.trim() && noS.length)) {   // 할 일이 비었으면 팀장님마다 공정이 있어야 제목이 됨
          err.textContent = (noS[0] ? (noS[0].key === '@it' ? '아이티' : noS[0].crew) + ' 공정을 고르거나 ' : '') + '할 일을 적어 주세요.';   // 줄 할 일·공정·공통 할 일 중 하나는 있어야 제목이 됨
          return;
        }
        var badD = splitList.filter(function (x) { return !x.s || (x.e && x.e < x.s); })[0];
        if (badD) {
          var bu = crewUnits().filter(function (u) { return u.key === badD.key; })[0];
          err.textContent = (bu ? (bu.key === '@it' ? '아이티' : bu.crew) + ' ' : '') + (!badD.s ? '시작 날짜를 골라 주세요.' : '종료 날짜가 시작 날짜보다 빨라요.');
          return;
        }
      }
    } else if (form.parts) body.title = (body.title.trim() || form.stage) ? partsText() : '';   // 작업량은 이미 제목에(서버 작업량 규칙은 같은 값이라 그대로)
    // 고치기 — 작업량은 이 창에 없어(12-05 가 안) 적은 제목 그대로. workload 도 안 보냄(form.wlTouched 는 만들기에서만 켜짐)
    var perDate = splitOn() && form.umode === 'each';     // 팀장님별 날짜 — 줄마다 아래에서 따로 검사(11-30 흐름 점검)
    var bad = !body.title.trim() && !(perDate && crewUnits().some(function (u) { return unitStage(u) || unitTodo(u); }))
        ? [form.parts ? '할 일을 적거나 공정을 골라 주세요.' : '현장명이나 할 일을 적어 주세요.', f.title]
      : !perDate && !body.start ? ['시작 날짜를 골라 주세요.', f.start]
      : !perDate && body.end < body.start ? ['종료 날짜가 시작 날짜보다 빨라요.', f.end]
      : (!body.all_day && (!body.time || !body.time_end)) ? ['시작·종료 시간을 골라 주세요.', f.time]
      : (!perDate && !body.all_day && body.end === body.start && body.time_end <= body.time) ? ['종료 시간이 시작 시간보다 빨라요.', f.time_end]
      : null;
    Array.prototype.forEach.call(f.querySelectorAll('[aria-invalid]'), function (x) { x.removeAttribute('aria-invalid'); });
    if (bad) {
      err.textContent = bad[0];
      bad[1].setAttribute('aria-invalid', 'true');
      bad[1].focus();
      return;
    }
    if (!pastOk(splitList && splitList.length > 1 ? splitList.map(function (x) { return x.s; }) : [body.start])) return;
    err.textContent = '';
    var edit = form.mode === 'edit';
    if (edit) { body.expect = form.ev.updated || ''; body.expect_sig = contentSig(form.ev); }
    if (form.wlTouched) body.workload = form.wl;
    var pc = form.proj ? form.proj.code : '';
    if (!form.projLocked && (!edit ? !!pc : (!form.auto && pc !== form.projOrig))) body.project = pc;   // 연결을 못 읽었으면 공사는 그대로
    if (!edit && form.cid) body.client_id = form.cid;     // 같은 창에서 다시 눌러도 같은 id — 두 번 만들어지지 않게(11-30 점검)
    if (!edit && $('scfPMode')) body.project_mode = form.pmode;
    var f0 = form;
    if (splitList && splitList.length > 1) { submitEach(f0, body, splitList, btn, err); return; }
    busy = f0; busyAt = Date.now();
    btn.disabled = true;
    btn.textContent = '저장 중…';
    post(edit ? '/api/schedule/events/' + encodeURIComponent(form.ev.id) + '/edit' : '/api/schedule/events', body).then(function (j) {
      if (busy === f0) busy = null;
      if (j.event && j.event.id) keepSaved(j.event, null);
      var t = (j.event && j.event.title) || previewTitle(body.owner, body.title);
      var pm = j.project ? ' ' + j.project + ' 공사에 이었어요.' : (j.project === '' && 'project' in body ? ' 공사 연결을 풀었어요.' : '');
      var msg = '‘' + t + '’ 일정을 ' + (edit ? '고쳤어요.' : '만들었어요.') + (j.link_error ? ' ' + j.link_error : pm);
      if (!formShown(f0)) { flash(msg, !!j.link_error); load(); return; }   // 창이 바뀌었으면 닫지 않고 알림만(11-30 점검)
      afterSave(msg, body.start, !!j.link_error);
    }).catch(function (er) {
      if (busy === f0) busy = null;
      var stale = er.status === 409 && edit || er.status === 404 && edit;   // 만들기의 404 는 입력을 지우지 않고 문구만(11-30 점검)
      if (!formShown(f0)) { flash(er.message, true); if (stale || er.network) load(true); return; }
      if (stale) { staleClose(er); return; }
      err.textContent = er.message;
      btn.disabled = false;
      btn.textContent = edit ? '고친 내용 저장' : (f0.sub ? '서브 일정 만들기' : '만들기');
    });
  });

  // 팀장님마다 따로 만들기(11-30 부장님) — 차례로 만든다. 일정마다 id 를 정해 두고(다시 눌러도 같은 id) 만든 것은 기억해,
  //   중간에 실패하면 다시 눌렀을 때 못 만든 것만 만든다. 하나라도 만들었으면 무엇을 만들었는지 알린다
  function submitEach(f0, base, list, btn, err) {
    busy = f0; busyAt = Date.now();
    btn.disabled = true;
    btn.textContent = '저장 중…';
    var made = [], firstStart = list.reduce(function (a, x) { return x.s && (!a || x.s < a) ? x.s : a; }, list[0].s || base.start);
    var todo = list.filter(function (x) { return !f0.udone[x.key]; });
    var chain = Promise.resolve();
    todo.forEach(function (x) {
      chain = chain.then(function () {
        var b = Object.assign({}, base, { title: x.title }, x.s ? { start: x.s, end: x.e || x.s } : {});
        b.client_id = f0.ucid[x.key] || (f0.ucid[x.key] = newClientId());
        return post('/api/schedule/events', b).then(function (j) {
          f0.udone[x.key] = (j.event && j.event.title) || previewTitle(base.owner, x.title);
          if (j.event && j.event.id) keepSaved(j.event, null);
          made.push(f0.udone[x.key]);
        });
      });
    });
    chain.then(function () {
      if (busy === f0) busy = null;
      var all = list.map(function (x) { return '‘' + f0.udone[x.key] + '’'; });
      var msg = '일정 ' + list.length + '개를 만들었어요: ' + all.join(', ');
      if (!formShown(f0)) { flash(msg); load(); return; }
      afterSave(msg, firstStart);
    }).catch(function (er) {
      if (busy === f0) busy = null;
      var done = list.filter(function (x) { return f0.udone[x.key]; }).map(function (x) { return '‘' + f0.udone[x.key] + '’'; });
      var m = (done.length ? done.join(', ') + ' 일정은 만들었어요. 나머지는 ' : '') + er.message +
        (done.length ? ' 다시 누르면 못 만든 것만 만들어요.' : '');
      if (!formShown(f0)) { flash(m, true); load(true); return; }
      err.textContent = m;
      lockSplit();
      btn.disabled = false;
      btn.textContent = f0.sub ? '서브 일정 만들기' : '만들기';
    });
  }
  function openDelete(ev, fromDay) {
    form = { mode: 'delete', ev: ev, day: null, from: fromDay || null };
    var h = '<div class="gw-sc-d-kind danger">일정 지우기</div>' +
      '<p class="gw-sc-d-title">' + esc(ev.title) + '</p>' +
      '<dl class="gw-dl gw-sc-dl"><div><dt>날짜</dt><dd>' + esc(spanText(ev.start, ev.end)) + '</dd></div></dl>' +
      '<p class="gw-sc-del-warn">지우면 모든 직원 구글 캘린더에서 함께 빠지고, 되돌릴 수 없어요.</p>' +
      '<p class="gw-sc-form-err" id="scfErr" role="alert"></p>' +
      '<div class="gw-sc-acts"><button type="button" class="btn btn-danger" data-del-ok>지우기</button>' +
      '<button type="button" class="btn btn-outline-secondary" data-form-cancel>취소</button></div>';
    openDrawer('일정 지우기', h);
    form.el = $('scfErr');
  }
  function doDelete(btn) {
    if (!form || form.mode !== 'delete' || btn.disabled) return;
    var ev = form.ev, f0 = form;
    busy = f0; busyAt = Date.now();
    btn.disabled = true;
    btn.textContent = '지우는 중…';
    post('/api/schedule/events/' + encodeURIComponent(ev.id) + '/delete', { expect: ev.updated || '', expect_sig: contentSig(ev) }).then(function () {
      if (busy === f0) busy = null;
      keepSaved(null, ev.id, ev);
      var msg = '‘' + ev.title + '’ 일정을 지웠어요.';
      if (!formShown(f0)) { flash(msg); load(); return; }     // 창이 바뀌었으면 닫지 않고 알림만(11-30 점검)
      afterSave(msg, null);
    }).catch(function (er) {
      if (busy === f0) busy = null;
      var stale = er.status === 409 || er.status === 404;
      if (!formShown(f0)) { flash(er.message, true); if (stale || er.network) load(true); return; }
      if (stale) { staleClose(er); return; }
      $('scfErr').textContent = er.message;
      btn.disabled = false;
      btn.textContent = '지우기';
    });
  }
  $('scCreate').addEventListener('click', function () {
    // 달을 넘기다 못 불러왔으면 버튼이 남아 있어도 만들 수 없음 — 조용히 아무 일 없던 것(11-30 점검)
    if (!data) { flash('일정을 불러온 뒤에 만들 수 있어요. 달력의 [다시 불러오기]를 눌러 주세요.', true); return; }
    if (data.off) return;
    openForm('create', null, defaultDay(), null);
  });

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
    goLoad();
  }
  // 이 탭에서 30분 안에 본 기간이면 그 자료로 바로 그리고 새 자료는 조용히 받음(앞뒤로 오갈 때 기다리지 않게, 11-30)
  function goLoad() {
    ++seq;                                   // 받는 중이던 앞 화면 자료가 덮지 않게
    held = null;                             // 앞 기간 자료가 이 기간으로 그려지지 않게(11-30 점검)
    clearTimeout(loadingTimer);
    $('scCal').classList.remove('is-loading');
    if (paintSnap()) { quietFails = Math.max(quietFails, 1); load(false, true); } else load();
  }
  $('scPrev').addEventListener('click', function () { move(-1); });
  $('scNext').addEventListener('click', function () { move(1); });
  $('scToday').addEventListener('click', function () { state.cur = new Date(); goLoad(); });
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
    } else if (t.id === 'scOrderOnly') {
      state.orderOnly = t.checked;
      if (t.checked) state.layers.field = true;            // 현장 일정을 꺼 둔 채면 아무것도 안 보이니 켬
    } else if (t.hasAttribute('data-owner')) {
      if (state.onlyMe && data) {      // [내 일정만]에서 하나를 바꾸면 '나만 켜진 상태'를 숨긴 목록으로 옮겨 이어 감
        state.hidden = (data.owners || []).map(function (o) { return o.code || '-'; }).filter(function (c) { return c !== data.me; });
        state.onlyMe = false;
      }
      var code = t.getAttribute('data-owner');
      state.hidden = state.hidden.filter(function (x) { return x !== code; });
      if (!t.checked) state.hidden.push(code);
    } else if (t.hasAttribute('data-crew')) {
      var crew = t.getAttribute('data-crew');
      state.hiddenCrew = state.hiddenCrew.filter(function (x) { return x !== crew; });
      if (!t.checked) state.hiddenCrew.push(crew);
    } else return;
    savePref();
    renderAll();
  });
  $('scOwnersAll').addEventListener('click', function () {
    var codes = (data && data.owners || []).map(function (o) { return o.code || '-'; });
    var allOn = !state.onlyMe && codes.every(function (c) { return state.hidden.indexOf(c) < 0; });
    state.hidden = allOn ? codes : [];          // 모두 해제 → 하나씩 골라 켜기
    state.onlyMe = false;
    savePref(); renderAll();
  });
  if ($('scCrewsAll')) $('scCrewsAll').addEventListener('click', function () {
    var names = (data && data.crews || []).map(function (c) { return c.name; });
    var allOn = names.every(function (c) { return state.hiddenCrew.indexOf(c) < 0; });
    state.hiddenCrew = allOn ? names : [];
    savePref(); renderAll();
  });
  $('scOwnersMe').addEventListener('click', function () {
    if (!data) return;
    state.onlyMe = true;
    state.layers.field = true;
    savePref();
    renderAll();
  });
  function resetFilters() {
    state.hidden = [];
    state.hiddenCrew = [];
    state.onlyMe = false;
    state.orderOnly = false;
    // 생일(bday)은 필터가 아니라 표시 설정 — 풀 때도 켜 둠(빠뜨려 [필터 풀기]가 생일을 끄고 저장하던 것, 11-30 점검).
    //   filtered()·필터 수 표시도 생일은 세지 않음
    state.layers = { field: true, leave: true, sat: true, off: true, bday: true };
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
    else if ((k === 'c' || k === 'C') && data && !data.off) openForm('create', null, defaultDay(), null);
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
      if (!data) return;
      if (state.view === 'month') {
        var m = $('scCal').querySelector('.gw-sc-month');
        var weeks = $('scCal').querySelectorAll('.gw-sc-week').length;
        if (!m || String(lanesFor(weeks)) !== m.style.getPropertyValue('--sc-lanes').trim()) renderMonth();
        else m.setAttribute('style', monthStyle(weeks));               // 줄 수는 같아도 높이는 창에 맞춤
      }
      renderWho();        // 달력 높이가 바뀐 뒤에 — 왼쪽 칸에 담당자·시공팀이 둘 다 들어가는지 다시 봄
    }, 150);
  });

  // ── 저절로 새로 고침(11-29 부장님 — 모니터 3개 중 하나에 일정을 띄워 두고 씀) ──────────
  //   5분마다(서버도 5분마다 구글을 다시 읽음) + 창으로 돌아올 때. 일정 창·입력 창을 열어 두었거나
  //   달력 안을 키보드로 다니는 중이면 건너뛴다 — 보던 것·쓰던 것이 사라지지 않게.
  var REFRESH_MS = 5 * 60 * 1000;
  var loadedAt = 0;
  var quietFails = 0;      // 저절로 새로 고침이 잇달아 실패한 수(11-29 점검)
  var refreshNote = '';
  // 키보드로 달력을 움직이는 중(30초 안)에만 미룸 — 예전엔 일정을 눌렀다 닫으면 포커스가 달력에 남아 그 뒤로 새로 고침이
  //   계속 멈췄음(모니터에 띄워 둔 화면이 몇 시간 옛 일정, 11-30 점검)
  var calKeyAt = 0;
  $('scCal').addEventListener('keydown', function () { calKeyAt = Date.now(); });
  function refreshOk() {
    if (document.hidden || !drawer.hidden) return false;
    var a = document.activeElement;
    return !(a && a !== document.body && $('scCal').contains(a) && Date.now() - calKeyAt < 30000);
  }
  function autoRefresh() {
    if (pendingNormal) return;          // 달 넘기기 받는 중 — 조용한 받기가 덮었다 실패하면 흐린 앞 달이 남던 것(11-30 점검)
    if (Date.now() - loadedAt >= REFRESH_MS && refreshOk()) load(false, true);
  }
  setInterval(autoRefresh, 60 * 1000);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) { autoRefresh(); checkVer(); } });

  // 저장이 있었나 20초마다 묻기(12-02 부장님 R4345-SJ — 공사 등록으로 만든 자동 일정이 새로 고침을 여러 번 해야 보였음).
  //   서버 저장 횟수(ver)만 묻는 가벼운 물음(구글은 읽지 않음) — 달라졌으면 조용히 새로 받는다. 서버가 ver 를 안 주면(재시작 전) 묻지 않음
  var verBusy = false;
  function checkVer() {
    if (verBusy || pendingNormal || quietBusy || !data || typeof data.ver !== 'number' || !refreshOk()) return;
    verBusy = true;
    fetch('/api/schedule/ver', { credentials: 'same-origin' }).then(function (r) {
      var ct = r.headers.get('content-type') || '';
      return (r.ok && !r.redirected && ct.indexOf('application/json') !== -1) ? r.json() : null;
    }).then(function (j) {
      verBusy = false;
      if (j && j.success && typeof j.ver === 'number' && data && typeof data.ver === 'number' &&
          j.ver !== data.ver && !pendingNormal && !quietBusy && refreshOk()) load(false, true);
    }).catch(function () { verBusy = false; });     // 못 물으면 다음 차례에(5분 새로 고침은 그대로)
  }
  setInterval(checkVer, 20 * 1000);

  // 새로 고침·다시 들어올 때 바로 보이게(11-30 부장님 '새로 고침하면 달력에 표시만 먼저 보임') —
  //   ①이 탭에서 30분 안에 받은 같은 기간 자료가 있으면 그걸로 화면 전체를 먼저 그리고 새 자료는 조용히 받아 바꿔 그림
  //   ②없으면 작은 달력(날짜만 있으면 됨)이라도 먼저. 자료는 sessionStorage(탭을 닫으면 지워짐 — 고객 연락처가 들어 있어서)
  if ($('scPage')) $('scPage').classList.add('sc-booting');     // 첫 자료 전까지만 목록 자리에 회색 줄(시공팀이 없는 달에 남지 않게)
  function boot() {
    if (paintSnap()) {
      quietFails = 1;          // 새 자료를 못 받으면 바로 '지금 보이는 건 몇 시 일정' 줄이 뜨게
      load(false, true);
    } else {
      renderMini();
      load();
    }
  }
  // 공용 화면(modern_base)이 DOMContentLoaded 에서 로그인 메일을 정함 — 그 뒤에 돌아야 남겨 둔 자료를 찾음(11-30 점검)
  if (document.readyState === 'loading' && !window.currentUserEmail) document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
