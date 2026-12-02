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
      $('eqsRows').innerHTML = '<tr><td colspan="9" class="gw-empty">' +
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
        '<td class="c">' + esc((r.updated_at || '').slice(5, 16).replace('-', '.')) + '</td></tr>';
    }).join('');
  }
  function refresh() {
    var seq = ++S.seq;
    var qs = new URLSearchParams({ who: S.who, status: S.status, from: S.from, to: S.to, q: S.q });
    return api('/api/estimates/list?' + qs.toString()).then(function (j) {
      if (seq !== S.seq) return;
      S.rows = j.rows || []; S.stats = j.stats; S.statusNames = j.status;
      msg('');
      render();
    }).catch(function (e) {
      if (seq !== S.seq) return;
      msg(e.message, 'err');
      $('eqsRows').innerHTML = '<tr><td colspan="9" class="gw-empty">' + esc(e.message) + '</td></tr>';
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
  $('eqsRows').addEventListener('click', function (ev) {
    var tr = ev.target.closest('tr[data-no]');
    if (tr) openRow(tr);
  });
  $('eqsRows').addEventListener('keydown', function (ev) {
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
      '<p class="gw-eqs-help">리드를 고르면 고객·연락처·현장이 채워져요. 리드가 없으면 아래 칸에 바로 적어 주세요.</p>' +
      '<label class="gw-eqs-lbl" for="eqsLeadQ">리드 찾기</label>' +
      '<input type="search" class="form-control" id="eqsLeadQ" autocomplete="off" spellcheck="false" placeholder="리드 번호·이름·연락처·주소…">' +
      '<label class="gw-eqs-all"><input type="checkbox" id="eqsLeadAll"> 다른 사람 리드도 찾기</label>' +
      '<div class="gw-eqs-leads" id="eqsLeads" aria-live="polite"><p class="text-muted">불러오는 중…</p></div>' +
      '<div class="gw-eqs-form">' +
        '<p class="gw-eqs-picked" id="eqsPicked">고른 리드 없음</p>' +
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
    api('/leads/api/search-for-project?' + new URLSearchParams({ q: q, all: all, limit: '20' }).toString()).then(function (j) {
      if (seq !== leadSeq || !$('eqsLeads')) return;
      var d = j.data || j;
      leadRows = d.leads || [];
      $('eqsLeads').innerHTML = leadRows.length ? '<ul class="gw-eqs-leadlist">' + leadRows.map(function (l, i) {
        return '<li><button type="button" data-lead="' + i + '"><b>' + esc(l.lead_no) + '</b> ' + esc(l.name || '') +
          '<span>' + esc([l.address, l.status, l.platform].filter(Boolean).join(' · ')) + '</span>' +
          (l.linked_codes && l.linked_codes.length ? '<span class="gw-eqs-linked">이미 공사 ' + esc(l.linked_codes.join(', ')) + '</span>' : '') +
          '</button></li>';
      }).join('') + '</ul>' : '<p class="text-muted">' + (q ? '맞는 리드가 없어요.' : '최근 방문·견적 단계 리드가 없어요.') + '</p>';
    }).catch(function (e) {
      if (seq !== leadSeq || !$('eqsLeads')) return;
      $('eqsLeads').innerHTML = '<p class="gw-vh-msg err">' + esc(e.message) + '</p>';
    });
  }
  function pickLead(l) {
    creating.lead = l;
    $('eqsPicked').innerHTML = '고른 리드 <b>' + esc(l.lead_no) + '</b> <button type="button" class="btn btn-link btn-sm p-0" id="eqsUnpick">빼기</button>';
    $('eqsCust').value = l.name || '';
    $('eqsContact').value = l.phone || '';
    $('eqsAddr').value = l.address || '';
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
      if (ev.target.id === 'eqsUnpick') { creating.lead = null; $('eqsPicked').textContent = '고른 리드 없음'; return; }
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

  refresh();
})();
