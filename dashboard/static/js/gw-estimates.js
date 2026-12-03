/* 그룹웨어 견적서 목록 (견적서 1단계, 2026-12-03) — 내 견적/전체, 상태, 고친 날, 찾기 + [새 견적](리드 고르기).
   규칙은 services/est_quotes.py. 서버에서 온 글자는 모두 esc() 로만 넣는다. 오른쪽 창은 견적 단가표와 같은 틀. */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  if (!$('eqsPage') || !$('eqsRows')) return;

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
          throw new Error((j && (j.message || (j.error && j.error.message))) || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
        }
        return j;
      });
    });
  }
  function post(url, body) {
    return api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  }
  function msg(text, kind) {
    var el = $('eqsMsg');
    if (!el) return;
    el.className = 'gw-vh-msg' + (text ? ' ' + (kind || 'info') : '');
    el.textContent = text || '';
  }
  function won(n) { return n == null || n === '' ? '' : Number(n).toLocaleString('ko-KR'); }
  function store(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* 저장 안 돼도 화면은 돈다 */ } }
  function load(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
  function token() {
    var a = new Uint8Array(12);
    (window.crypto || window.msCrypto).getRandomValues(a);
    return Array.prototype.map.call(a, function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
  }

  // 지우기 칸 — 머리 칸은 JS 가 더한다(템플릿은 재시작 전까지 옛것일 수 있음). 서버가 delete_block 을 안 주면(재시작 전) 칸을 안 그린다.
  var COLS = 9;
  function ensureDelHead(on) {
    var tr = document.querySelector('.gw-eqs-table thead tr');
    var th = tr && tr.querySelector('th[data-col="del"]');
    if (on && tr && !th) {
      th = document.createElement('th');
      th.scope = 'col'; th.setAttribute('data-col', 'del'); th.className = 'gw-eqs-c-del';
      th.innerHTML = '<span class="visually-hidden">더 보기</span>';
      tr.appendChild(th);
    }
    COLS = th ? 10 : 9;                              // 한 번 생긴 칸은 빈 목록에서도 그대로
  }

  var BADGE = { draft: 'gw-badge-wait', sent: 'gw-badge-field', won: 'gw-badge-active', lost: 'gw-badge-flex', void: 'gw-badge-flex' };
  var admin = $('eqsPage').getAttribute('data-admin') === '1';
  var S = { who: admin ? (load('gw.eqs.who') || 'me') : 'me', status: '', from: '', to: '', q: '', rows: [], stats: null, statusNames: null, seq: 0 };

  function statBtn(v, label, n, main) {
    var on = S.status === v;
    return '<button type="button" class="gw-stat gw-ck-stat' + (main ? ' gw-stat-main' : '') + (on ? ' active' : '') +
      '" data-st="' + v + '" aria-pressed="' + on + '"><span class="k">' + esc(label) + '</span>' +
      '<span class="v">' + n + '<small>건</small></span></button>';
  }
  function render() {
    var st = S.stats || { all: 0, draft: 0, sent: 0, won_month: 0 };
    $('eqsStats').innerHTML = statBtn('', '전체', st.all, true) + statBtn('draft', '작성 중', st.draft) +
      statBtn('sent', '보냄', st.sent) + '<div class="gw-stat"><div class="k">이번 달 계약</div><div class="v">' + st.won_month + '<small>건</small></div></div>';
    var sel = $('eqsStatus');
    if (sel && S.statusNames && sel.options.length <= 1) {
      Object.keys(S.statusNames).forEach(function (k) {
        var o = document.createElement('option');
        o.value = k; o.textContent = S.statusNames[k];
        sel.appendChild(o);
      });
    }
    if (sel) sel.value = S.status;
    $('eqsCount').textContent = S.rows.length + '건';
    if (!S.rows.length) {
      var filtered = S.status || S.from || S.to || S.q;
      $('eqsRows').innerHTML = '<tr><td colspan="' + COLS + '" class="gw-empty">' +
        (filtered ? '조건에 맞는 견적이 없어요.' : '아직 쓴 견적이 없어요. [새 견적]을 눌러 시작해 주세요.') + '</td></tr>';
      return;
    }
    $('eqsRows').innerHTML = S.rows.map(function (r) {
      return '<tr tabindex="0" role="link" data-no="' + esc(r.est_no) + '" aria-label="' + esc(r.est_no + ' ' + (r.customer || '') + ' 열기') + '">' +
        '<td class="c"><span class="gw-badge ' + (BADGE[r.status] || '') + '">' + esc(r.status_label) + '</span></td>' +
        '<td class="c gw-eqs-no">' + esc(r.est_no) + (r.lead_no ? '<br><small class="text-muted">' + esc(r.lead_no) + '</small>' : '') + '</td>' +
        '<td>' + esc(r.title || '') + (r.brands ? '<br><small class="text-muted">' + esc(r.brands) + '</small>' : '') + '</td>' +
        '<td>' + esc(r.customer || '-') + '</td><td class="gw-eqs-site">' + esc(r.site_address || '') + '</td>' +
        '<td class="c">' + esc(r.n_options) + '개</td><td class="num">' + (r.total ? won(r.total) + '원' : '-') + '</td>' +
        '<td class="c">' + esc(r.owner_initial || '-') + '</td>' +
        '<td class="c">' + esc((r.updated_at || '').slice(5, 16).replace('-', '.')) + '</td>' +
        // 빨간 [지우기] 대신 ⋯ 메뉴(12-03 다시 잡기 4단계) — 줄마다 빨간 버튼이 늘어서 있지 않게, 지우기는 한 번 더 열어야 보임
        (COLS === 10 ? '<td class="c gw-eqs-c-del"><button type="button" class="gw-eqs-more" data-more="' + esc(r.est_no) + '"' +
          ' aria-haspopup="menu" aria-expanded="false" aria-label="' + esc(r.est_no + ' ' + (r.customer || '') + ' 더 보기') + '">⋯</button></td>' : '') +
        '</tr>';
    }).join('');
  }
  function refresh() {
    var seq = ++S.seq;
    var qs = new URLSearchParams({ who: S.who, status: S.status, from: S.from, to: S.to, q: S.q });
    return api('/api/estimates/list?' + qs.toString()).then(function (j) {
      if (seq !== S.seq) return;
      S.rows = j.rows || []; S.stats = j.stats; S.statusNames = j.status;
      ensureDelHead(S.rows.some(function (r) { return 'delete_block' in r; }));
      // 지우기 결과는 목록을 다시 그린 뒤에 보여 준다(바로 지워지지 않게) — 실패 문구가 먼저
      if (S.flashErr) { msg(S.flashErr, 'err'); S.flashErr = ''; }
      else if (S.flash) { msg(S.flash, 'ok'); S.flash = ''; }
      else msg('');
      render();
    }).catch(function (e) {
      if (seq !== S.seq) return;
      msg(e.message, 'err');
      $('eqsRows').innerHTML = '<tr><td colspan="' + COLS + '" class="gw-empty">' + esc(e.message) + '</td></tr>';
    });
  }

  // ── 거르기 ──
  var who = $('eqsWho');
  function drawWho() {
    if (!who) return;
    Array.prototype.forEach.call(who.querySelectorAll('[data-who]'), function (b) {
      b.setAttribute('aria-pressed', String(b.getAttribute('data-who') === S.who));
    });
  }
  if (who && admin) {
    who.hidden = false;
    drawWho();
    who.addEventListener('click', function (ev) {
      var b = ev.target.closest('[data-who]');
      if (!b) return;
      S.who = b.getAttribute('data-who');
      store('gw.eqs.who', S.who);
      drawWho();
      refresh();
    });
  }
  $('eqsStats').addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-st]');
    if (!b) return;
    S.status = b.getAttribute('data-st');
    refresh();
  });
  var qTimer = null;
  $('eqsFilters').addEventListener('input', function (ev) {
    if (ev.target.id !== 'eqsSearch') return;
    clearTimeout(qTimer);
    qTimer = setTimeout(function () { S.q = ev.target.value.trim(); refresh(); }, 250);
  });
  $('eqsFilters').addEventListener('change', function (ev) {
    var id = ev.target.id;
    if (id === 'eqsStatus') S.status = ev.target.value;
    else if (id === 'eqsFrom') S.from = ev.target.value;
    else if (id === 'eqsTo') S.to = ev.target.value;
    else return;
    refresh();
  });
  $('eqsFilters').addEventListener('click', function (ev) {
    if (ev.target.id !== 'eqsReset') return;
    S.status = S.from = S.to = S.q = '';
    ['eqsFrom', 'eqsTo', 'eqsSearch'].forEach(function (id) { if ($(id)) $(id).value = ''; });
    refresh();
  });
  function openRow(tr) { window.location.href = '/estimates/' + encodeURIComponent(tr.getAttribute('data-no')); }
  // 견적 지우기 — 확인 창에 번호·고객을 보여 주고, 버전이 맞을 때만 서버가 지운다(목록을 연 뒤 누가 고쳤으면 409).
  var deleting = false;
  function deleteRow(no, btn) {
    if (deleting) { msg('다른 견적을 지우는 중이에요. 끝난 뒤 다시 눌러 주세요.', 'info'); return; }
    var r = S.rows.filter(function (x) { return x.est_no === no; })[0];
    if (!r) return;
    if (!window.confirm(no + ' 견적을 지울까요?\n\n고객: ' + (r.customer || '(없음)') + '\n견적명: ' + (r.title || '-') +
        '\n안 ' + r.n_options + '개와 줄이 모두 목록에서 사라져요.\n지운 견적은 되돌릴 수 없어요.')) return;
    deleting = true;
    if (btn) { btn.disabled = true; btn.textContent = '지우는 중…'; }
    msg(no + ' 견적을 지우는 중이에요…', 'info');
    post('/api/estimates/' + encodeURIComponent(no) + '/delete', { version: r._version }).then(function () {
      deleting = false;
      S.flash = no + ' 견적을 지웠어요.';
      refresh();
    }).catch(function (e) {
      deleting = false;
      S.flashErr = no + ' 견적을 지우지 못했어요. ' + e.message;
      refresh();                                    // 지울 수 없게 바뀌었거나 이미 지워졌으면 목록을 지금 모습으로
    });
  }
  // ── 줄 ⋯ 메뉴: 열기 · 지우기(지울 수 없으면 까닭) ──
  var menu = null, menuFor = null;
  function closeMenu(focusBack) {
    if (!menu || menu.hidden) return;
    menu.hidden = true;
    if (menuFor) { menuFor.setAttribute('aria-expanded', 'false'); if (focusBack && document.contains(menuFor)) menuFor.focus(); }
    menuFor = null;
  }
  function openMenu(btn) {
    var no = btn.getAttribute('data-more');
    var r = S.rows.filter(function (x) { return x.est_no === no; })[0];
    if (!r) return;
    if (!menu) {
      menu = document.createElement('div');
      menu.className = 'gw-eqs-menu'; menu.id = 'eqsMenu'; menu.setAttribute('role', 'menu'); menu.hidden = true;
      document.body.appendChild(menu);
      menu.addEventListener('click', function (ev) {
        var b = ev.target.closest('[data-mact]');
        if (!b || b.disabled) return;
        var n = menu.getAttribute('data-no'), act = b.getAttribute('data-mact'), from = menuFor;
        closeMenu(false);
        if (act === 'open') window.location.href = '/estimates/' + encodeURIComponent(n);
        else if (act === 'del') { deleteRow(n, null); if (from && document.contains(from)) from.focus(); }
      });
      menu.addEventListener('keydown', function (ev) {
        var items = Array.prototype.slice.call(menu.querySelectorAll('[role=menuitem]:not([disabled])'));
        var i = items.indexOf(document.activeElement);
        if (ev.key === 'Escape') { ev.preventDefault(); closeMenu(true); }
        else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
          ev.preventDefault();
          if (items.length) items[(i + (ev.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length].focus();
        } else if (ev.key === 'Tab') closeMenu(false);
      });
    }
    closeMenu(false);
    var can = r.delete_block === '';
    menu.setAttribute('data-no', no);
    menu.setAttribute('aria-label', no + ' 메뉴');
    menu.innerHTML = '<button type="button" role="menuitem" data-mact="open">열기</button>' +
      '<button type="button" role="menuitem" data-mact="del"' + (can ? '' : ' disabled') + '>견적 지우기' +
        (can ? '<small>초안만 · 되돌릴 수 없어요</small>' : '<small>' + esc(r.delete_block || '지울 수 없는 견적이에요') + '</small>') + '</button>';
    var rc = btn.getBoundingClientRect();
    menu.hidden = false;
    var w = menu.offsetWidth, h = menu.offsetHeight;
    var top = rc.bottom + 4 + h > window.innerHeight ? rc.top - h - 4 : rc.bottom + 4;
    menu.style.top = Math.max(4, top + window.scrollY) + 'px';
    menu.style.left = Math.max(4, rc.right - w + window.scrollX) + 'px';
    menuFor = btn;
    btn.setAttribute('aria-expanded', 'true');
    var first = menu.querySelector('[role=menuitem]');
    if (first) first.focus({ preventScroll: true });
  }
  document.addEventListener('click', function (ev) {
    if (menu && !menu.hidden && !menu.contains(ev.target) && !ev.target.closest('[data-more]')) closeMenu(false);
  });
  window.addEventListener('resize', function () { closeMenu(false); });
  window.addEventListener('scroll', function () { closeMenu(false); }, true);
  $('eqsRows').addEventListener('click', function (ev) {
    var m = ev.target.closest('[data-more]');
    if (m) { ev.stopPropagation(); if (menuFor === m) closeMenu(true); else openMenu(m); return; }
    var tr = ev.target.closest('tr[data-no]');
    if (tr) openRow(tr);
  });
  $('eqsRows').addEventListener('keydown', function (ev) {
    if (ev.target.closest('[data-more]')) return;    // ⋯ 버튼의 Enter·Space 는 버튼 몫
    var tr = ev.target.closest('tr[data-no]');
    if (tr && (ev.key === 'Enter' || ev.key === ' ')) { ev.preventDefault(); openRow(tr); }
  });

  // ── 새 견적(오른쪽 창) — 리드를 고르면 고객·연락처·현장·리드 번호가 들어감. 리드 없이도 시작 가능 ──
  var box = $('eqsDrawer'), opener = null, creating = null;
  function openDrawer() {
    if (!box) return;
    creating = { token: token(), lead: null, busy: false };
    box.hidden = false;
    document.body.classList.add('gw-drawer-open');
    $('eqsDrawerBody').innerHTML =
      '<p class="gw-eqs-help">리드를 선택하면 고객·연락처·현장이 채워져요. 리드가 없으면 아래 칸에 바로 적어 주세요.</p>' +
      '<label class="gw-eqs-lbl" for="eqsLeadQ">리드 찾기</label>' +
      '<input type="search" class="form-control" id="eqsLeadQ" autocomplete="off" spellcheck="false" placeholder="리드 번호·이름·연락처·주소…">' +
      '<label class="gw-eqs-all"><input type="checkbox" id="eqsLeadAll"> 다른 사람 리드도 찾기</label>' +
      // 선택한 리드 카드(12-03 부장님 '너무 눈에 안 띈다') — 고르면 목록을 접고 이 자리에 보여 줌. 다시 찾으면 목록은 카드 아래로 열림
      '<div class="gw-eqs-pickcard" id="eqsPickCard" role="group" aria-label="선택한 리드" hidden></div>' +
      '<div class="gw-eqs-leads" id="eqsLeads" aria-live="polite"><p class="text-muted">불러오는 중…</p></div>' +
      '<div class="gw-eqs-form">' +
        '<label class="gw-eqs-lbl" for="eqsCust">고객(상호·이름)</label><input class="form-control" id="eqsCust" maxlength="200" autocomplete="off">' +
        '<label class="gw-eqs-lbl" for="eqsContact">연락처</label><input class="form-control" id="eqsContact" maxlength="40" autocomplete="off" inputmode="tel">' +
        '<label class="gw-eqs-lbl" for="eqsAddr">현장 주소</label><input class="form-control" id="eqsAddr" maxlength="200" autocomplete="off">' +
        '<div class="gw-vh-msg" id="eqsDMsg" role="status" aria-live="polite"></div>' +
        '<button type="button" class="btn btn-primary w-100" id="eqsCreate">견적 쓰기 시작</button>' +
      '</div>';
    $('eqsDrawerTitle').focus();
    searchLeads('');
  }
  function closeDrawer() {
    if (!box) return;
    box.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    creating = null;
    if (opener && document.contains(opener)) opener.focus();
  }
  var leadSeq = 0, leadTimer = null, leadRows = [];
  function searchLeads(q) {
    var seq = ++leadSeq;
    var all = $('eqsLeadAll') && $('eqsLeadAll').checked ? '1' : '';
    if ($('eqsLeads')) $('eqsLeads').hidden = false;   // 리드를 선택해 접어 둔 목록도 다시 찾으면 연다
    api('/leads/api/search-for-project?' + new URLSearchParams({ q: q, all: all, limit: '20' }).toString()).then(function (j) {
      if (seq !== leadSeq || !$('eqsLeads')) return;
      var d = j.data || j;
      leadRows = d.leads || [];
      $('eqsLeads').innerHTML = leadRows.length ? '<ul class="gw-eqs-leadlist">' + leadRows.map(function (l, i) {
        return '<li><button type="button" data-lead="' + i + '"><b>' + esc(l.lead_no) + '</b> ' + esc(l.name || '') +
          leadInfo(l) + '</button></li>';
      }).join('') + '</ul>' : '<p class="text-muted">' + (q ? '맞는 리드가 없어요.' +
        // 문의 드랍 리드는 검색에서 뺀다(12-03) — 드랍 건만 맞았으면 '없는 리드'로 오해하지 않게 알려 줌
        (d.hidden_dropped > 0 ? ' 문의 드랍 리드 ' + Number(d.hidden_dropped) + '건은 빼고 찾았어요. 리드 번호를 끝까지 치면 나와요.' : '')
        : '최근 방문·견적 단계 리드가 없어요.') + '</p>';
    }).catch(function (e) {
      if (seq !== leadSeq || !$('eqsLeads')) return;
      $('eqsLeads').innerHTML = '<p class="gw-vh-msg err">' + esc(e.message) + '</p>';
    });
  }
  // 목록 줄과 카드가 같이 쓰는 둘째 줄(주소·상태·플랫폼) + 이미 붙은 공사
  function leadInfo(l) {
    return '<span>' + esc([l.address, l.status, l.platform].filter(Boolean).join(' · ')) + '</span>' +
      (l.linked_codes && l.linked_codes.length ? '<span class="gw-eqs-linked">이미 공사 ' + esc(l.linked_codes.join(', ')) + '</span>' : '');
  }
  function pickLead(l) {
    if (!l) return;
    creating.lead = l;
    var card = $('eqsPickCard');
    if (card) {
      card.innerHTML = '<div class="gw-eqs-pickcard-main"><span class="gw-eqs-pickcard-k">선택한 리드</span>' +
        '<p class="gw-eqs-pickcard-t"><b>' + esc(l.lead_no) + '</b> ' + esc(l.name || '') + '</p>' + leadInfo(l) + '</div>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary gw-eqs-unpick" id="eqsUnpick" aria-label="' +
        esc(l.lead_no) + ' 선택 해제">선택 해제</button>';
      card.hidden = false;
    }
    if ($('eqsLeads')) $('eqsLeads').hidden = true;
    $('eqsCust').value = l.name || '';
    $('eqsContact').value = l.phone || '';
    $('eqsAddr').value = l.address || '';
  }
  // 선택 해제 — 리드만 풀고 채워진 고객·연락처·현장 칸은 그대로 둔다(옛 '빼기'와 같음). 초점은 찾기 칸으로
  function unpickLead() {
    if (creating) creating.lead = null;
    var card = $('eqsPickCard');
    if (card) { card.hidden = true; card.innerHTML = ''; }
    if ($('eqsLeads')) $('eqsLeads').hidden = false;
    if ($('eqsLeadQ')) $('eqsLeadQ').focus();
  }
  function create() {
    if (!creating || creating.busy) return;
    creating.busy = true;
    var btn = $('eqsCreate');
    btn.disabled = true; btn.textContent = '만드는 중…';
    post('/api/estimates/create', {
      client_token: creating.token, lead_no: creating.lead ? creating.lead.lead_no : '',
      customer: $('eqsCust').value, contact: $('eqsContact').value, site_address: $('eqsAddr').value,
      drive_folder_id: creating.lead ? (creating.lead.folder_id_sheet || '') : ''
    }).then(function (j) {
      window.location.href = '/estimates/' + encodeURIComponent(j.est_no);
    }).catch(function (e) {
      if (creating) creating.busy = false;   // 같은 token 으로 다시 눌러도 한 건만 생김(서버 UNIQUE)
      btn.disabled = false; btn.textContent = '견적 쓰기 시작';
      var m = $('eqsDMsg'); if (m) { m.className = 'gw-vh-msg err'; m.textContent = e.message; }
    });
  }
  if (box) {
    box.addEventListener('click', function (ev) {
      if (ev.target.closest('[data-close]')) { closeDrawer(); return; }
      var b = ev.target.closest('[data-lead]');
      if (b) { pickLead(leadRows[Number(b.getAttribute('data-lead'))]); $('eqsCust').focus(); return; }
      if (ev.target.closest('#eqsUnpick')) { unpickLead(); return; }
      if (ev.target.id === 'eqsCreate') create();
    });
    box.addEventListener('input', function (ev) {
      if (ev.target.id !== 'eqsLeadQ') return;
      clearTimeout(leadTimer);
      leadTimer = setTimeout(function () { searchLeads(ev.target.value.trim()); }, 250);
    });
    box.addEventListener('change', function (ev) {
      if (ev.target.id === 'eqsLeadAll') searchLeads(($('eqsLeadQ') || {}).value || '');
    });
    document.addEventListener('keydown', function (ev) {
      if (box.hidden) return;
      if (ev.key === 'Escape') { closeDrawer(); return; }
      if (ev.key !== 'Tab') return;
      var panel = box.querySelector('.gw-drawer-panel');
      var items = Array.prototype.filter.call(
        panel.querySelectorAll('button:not([disabled]), input:not([disabled]), [tabindex]:not([tabindex="-1"])'),
        function (el) { return el.offsetParent !== null; });
      if (!items.length) return;
      var first = items[0], last = items[items.length - 1], c = document.activeElement;
      if (!panel.contains(c)) { ev.preventDefault(); first.focus(); return; }
      if (ev.shiftKey && (c === first || c === $('eqsDrawerTitle'))) { ev.preventDefault(); last.focus(); }
      else if (!ev.shiftKey && c === last) { ev.preventDefault(); first.focus(); }
    });
  }
  var newBtn = $('eqsNew');
  if (newBtn) newBtn.addEventListener('click', function () { opener = newBtn; openDrawer(); });

  // 편집 화면에서 지우고 넘어온 때(?deleted=번호) — 알림 한 번, 주소는 깨끗하게
  try {
    var gone = new URLSearchParams(window.location.search).get('deleted');
    if (gone && /^E-\d{4}-\d{4,}$/.test(gone)) {
      S.flash = gone + ' 견적을 지웠어요.';
      window.history.replaceState(null, '', window.location.pathname);
    }
  } catch (e) { /* 알림만 못 보여 줄 뿐 */ }
  refresh();
})();
