/* 그룹웨어 확인할 공사 (2026-11-29) — 시트가 견적·캘린더와 다른 공사를 보고 맞는 쪽을 고른다.
   고치기는 프로젝트 수정 API(PUT /api/projects/<코드>)를 그대로 쓴다(버전 확인·쓰기 대기열·카드 댓글 같음).
   서버에서 온 글자는 모두 esc() 로만 넣는다.
   점검 반영(11-29): 고른 뒤 포커스는 다음 줄 버튼으로, 알림은 숨은 live 영역으로 읽고 마우스·포커스가 있으면 안 닫힘,
   다른 곳으로 가는 버튼은 링크(새 창), 줄마다 Tab 한 번, 입력 오류는 입력칸 바로 밑. */
(function () {
  'use strict';

  var KIND = { date: '날짜', crew: '시공팀', est: '견적', cal: '캘린더 일정', lead: '리드 연결' };
  var KINDS = ['date', 'crew', 'est', 'cal', 'lead'];
  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  var CODE_RE = /^[A-Z]{1,2}\d{3,5}-[A-Z]{2,4}$/;
  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function md(s) { return s ? (+s.slice(5, 7)) + '/' + (+s.slice(8, 10)) : ''; }
  function api(url, opts) {
    opts = opts || {};
    var method = opts.method || 'GET';
    var init = { method: method, credentials: 'same-origin' };
    if (opts.body) {
      init.headers = { 'Content-Type': 'application/json' };
      init.body = JSON.stringify(opts.body);
    }
    return fetch(url, init).then(function (r) {
      var isJson = (r.headers.get('content-type') || '').indexOf('application/json') !== -1;
      if (r.status === 401 || r.redirected || (r.ok && !isJson)) throw new Error(SESSION_ENDED);
      return (isJson ? r.json() : Promise.reject()).catch(function () { return null; }).then(function (j) {
        if (!j || !r.ok || j.success === false) {
          var msg = j && (j.message || j.error);
          if (r.status === 409) msg = '그 사이 다른 사람이 이 공사를 고쳤어요. 새로 고친 뒤 다시 확인해 주세요.';
          if (r.status === 403 && !msg) msg = '이 공사를 고칠 권한이 없어요.';
          throw new Error(msg || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
        }
        return j;
      });
    });
  }

  var state = { who: 'me', kind: '', tab: 'items', owner: '', me: '', canEdit: false, items: [], loose: [], ready: false, open: null, opener: null };
  try {
    var saved = JSON.parse(localStorage.getItem('gw.checks') || '{}');
    if (saved.who === 'all' || saved.who === 'me') state.who = saved.who;
  } catch (e) { /* 저장 못 하는 브라우저 — 기본값 */ }
  function save() { try { localStorage.setItem('gw.checks', JSON.stringify({ who: state.who })); } catch (e) { /* 무시 */ } }

  function mine(x) { return state.who === 'all' ? (!state.owner || x.owner === state.owner) : x.owner === state.me; }
  function shownItems() { return state.items.filter(function (it) { return mine(it) && (!state.kind || it.kind === state.kind); }); }
  function shownLoose() { return state.loose.filter(mine); }
  function say(text) { $('ckLive').textContent = ''; setTimeout(function () { $('ckLive').textContent = text; }, 50); }

  // ── 그리기 ──
  function stat(kind, label, n, main) {
    var on = state.kind === kind;
    return '<button type="button" class="gw-stat gw-ck-stat' + (main ? ' gw-stat-main' : '') + (on ? ' active' : '') +
      '" data-kind="' + kind + '" aria-pressed="' + on + '"><span class="k">' + label + '</span>' +
      '<span class="v">' + n + '<small>건</small></span></button>';
  }
  function drawStats() {
    if (window.gwCkTabCount && state.ready && state.me) {            // 위 탭 숫자 — 내 공사에서 확인할 것(12-01)
      window.gwCkTabCount('checks', state.items.filter(function (x) { return x.owner === state.me; }).length);
    }
    var list = state.items.filter(mine), n = {};
    KINDS.forEach(function (k) { n[k] = 0; });
    list.forEach(function (it) { n[it.kind] = (n[it.kind] || 0) + 1; });
    var focusKind = document.activeElement && document.activeElement.closest && document.activeElement.closest('#ckStats [data-kind]');
    focusKind = focusKind ? focusKind.getAttribute('data-kind') : null;
    $('ckStats').innerHTML = stat('', state.who === 'me' ? '내가 확인할 것' : '확인할 것', list.length, true) +
      KINDS.map(function (k) { return stat(k, KIND[k], n[k]); }).join('');
    if (focusKind !== null) { var b = $('ckStats').querySelector('[data-kind="' + focusKind + '"]'); if (b) b.focus(); }
  }
  function drawOwners() {
    var os = {};
    state.items.concat(state.loose).forEach(function (x) { if (x.owner) os[x.owner] = (os[x.owner] || 0) + 1; });
    var sel = $('ckOwner'), cur = state.owner;
    sel.innerHTML = '<option value="">담당 전체</option>' + Object.keys(os).sort().map(function (o) {
      return '<option value="' + esc(o) + '"' + (o === cur ? ' selected' : '') + '>' + esc(o) + ' · ' + os[o] + '건</option>';
    }).join('');
    sel.hidden = state.who !== 'all';
  }
  function empty(cols, text) { return '<tr><td colspan="' + cols + '" class="gw-empty">' + text + '</td></tr>'; }
  function goBtn(key) {
    return '<td class="gw-ck-go"><button type="button" class="btn btn-sm btn-outline-secondary" data-open="' + esc(key) + '" aria-label="살펴보기">' +
      '<span class="gw-ck-go-t">살펴보기</span><i class="fas fa-chevron-right gw-ck-go-i" aria-hidden="true"></i></button></td>';
  }
  function drawRows() {
    document.querySelectorAll('.gw-ck-table').forEach(function (t) { t.classList.toggle('gw-ck-mine', state.who === 'me'); });
    if (!state.ready) {
      $('ckRows').innerHTML = empty(5, state.lastError ? '처음 맞추기를 하지 못했어요(' + state.lastError + '). 잠시 뒤 새로 고쳐 주세요.'
        : '처음 맞춰 보는 중이에요. 몇 분 뒤 새로 고쳐 주세요.');
      return;
    }
    var list = shownItems();
    if (state.tab === 'items') $('ckCount').textContent = list.length + '건';
    if (!list.length) {
      var t = state.kind ? KIND[state.kind] + '에서 확인할 게 없어요.'
        : state.who === 'me' ? '내 공사 중 확인할 게 없어요. 모두 맞아요.' : '시트와 다른 공사가 없어요. 모두 맞아요.';
      if (state.who === 'me' && !state.me) t = '내 이니셜을 찾지 못했어요. ‘전체’에서 봐 주세요.';
      $('ckRows').innerHTML = empty(5, esc(t));
      return;
    }
    $('ckRows').innerHTML = list.map(function (it) {
      return '<tr data-key="' + esc(it.key) + '">' +
        '<td class="gw-ck-who"><span class="gw-ck-ini">' + esc(it.owner || '-') + '</span></td>' +
        '<td class="gw-ck-code">' + esc(it.code) + '</td>' +
        '<td class="gw-ck-site">' + esc(it.site || '-') + '<small>' + esc(it.sub || '') + '</small></td>' +
        '<td class="gw-ck-q"><span class="gw-ck-tag">' + KIND[it.kind] + '</span>' + esc(it.q) + '<small>' + esc(it.qs) + '</small></td>' +
        goBtn(it.key) + '</tr>';
    }).join('');
  }
  function drawLoose() {
    var list = shownLoose();
    $('ckTabLoose').textContent = '캘린더에만 있는 일정' + (list.length ? ' ' + list.length : '');
    if (state.tab === 'loose') $('ckCount').textContent = list.length + '건';
    if (!list.length) { $('ckLooseRows').innerHTML = empty(4, '공사와 짝을 못 찾은 일정이 없어요.'); return; }
    $('ckLooseRows').innerHTML = list.map(function (x) {
      return '<tr data-key="' + esc(x.key) + '">' +
        '<td class="gw-ck-who"><span class="gw-ck-ini">' + esc(x.owner || '-') + '</span></td>' +
        '<td class="gw-ck-date">' + esc(md(x.start) + (x.end && x.end !== x.start ? '~' + md(x.end) : '')) + '</td>' +
        '<td class="gw-ck-q">' + esc(x.title) +
          (x.link_out ? ' <span class="gw-ck-why">· ' + esc(x.link_out) + '에 이었지만 확인 범위 밖 공사라 붙지 않았어요</span>' : '') +
          '</td>' + goBtn(x.key) + '</tr>';
    }).join('');
  }
  function drawAll() {
    document.querySelectorAll('#ckWho [data-who]').forEach(function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-who') === state.who)); });
    drawStats(); drawOwners(); drawRows(); drawLoose();
    $('ckStats').hidden = state.tab !== 'items';
  }

  // ── 오른쪽 창 ──
  function find(key) {
    for (var i = 0; i < state.items.length; i++) if (state.items[i].key === key) return { it: state.items[i], loose: false };
    for (var j = 0; j < state.loose.length; j++) if (state.loose[j].key === key) return { it: state.loose[j], loose: true };
    return null;
  }
  // 비교 상자 — 맨 위 '공사' 줄(어느 공사인지 대조, 12-01 부장님), 근거가 되는 이름은 굵게(it.hl), 빈 값은 옅게
  var EMPTY_VAL = { '비어 있음': 1, '날짜 없음': 1 };
  function markNames(text, names) {
    var h = esc(text);
    if (!names || !names.length) return h;
    var list = names.filter(function (n) { return /^[가-힣A-Za-z]+$/.test(n); }).sort(function (a, b) { return b.length - a.length; });   // 이름만(정규식 특수 글자 없음)
    if (!list.length) return h;
    return h.replace(new RegExp(list.join('|'), 'g'), function (m) { return '<strong>' + m + '</strong>'; });
  }
  function cmpHtml(rows, it) {
    var names = (it && it.hl) || [];
    var proj = it && it.site ? '<div class="gw-ck-cmp-row proj"><b>공사</b><span>' + esc(it.site) +
      (it.sub && it.kind !== 'est' ? ' · ' + esc(it.sub) : '') + '</span></div>' : '';
    return '<div class="gw-ck-cmp">' + proj + (rows || []).map(function (r) {
      // 일정 여러 개를 ' · '로 이은 것은 날짜로 시작하는 일정마다 줄을 나눔(12-01 부장님). '9/21 · 갤러리작업'처럼 뒤가 날짜가 아니면 그대로
      var v = String(r[1] == null ? '' : r[1]);
      var lines = v.split(/ · (?=\d{1,2}\/\d{1,2})/);
      var one = function (l) { return r[2] ? markNames(l, names) : esc(l); };
      return '<div class="gw-ck-cmp-row' + (r[2] ? ' hl' : '') + '"><b>' + esc(r[0]) + '</b><span' + (EMPTY_VAL[v] ? ' class="gw-ck-empty"' : '') + '>' +
        (lines.length > 1 ? lines.map(function (l) { return '<span class="gw-ck-cmp-l">' + one(l) + '</span>'; }).join('') : one(lines[0])) + '</span></div>';
    }).join('') + '</div>';
  }
  function projectLink(code) { return '/projects?search=' + encodeURIComponent(code) + '&fresh=1'; }
  var GO_NOTE = {   // 다른 곳으로 가서 하는 일 — 해 두면 밤에 다시 맞출 때 줄이 사라진다
    folder: '새 창에서 폴더가 열려요. 정리해 두면 밤에 다시 맞출 때 이 줄이 사라져요. 지금 할 수 없으면 아래 버튼을 눌러 주세요.',
    project: '새 창에서 프로젝트 화면이 열려요. 폴더 경로를 넣으면 밤에 다시 맞출 때 이 줄이 사라져요.',
    schedule: '새 창에서 그날 일정 화면이 열려요. 일정을 넣으면 밤에 다시 맞출 때 이 줄이 사라져요.'
  };
  function goHref(it) {
    var act = it.action || {};
    if (act.type === 'folder') return it.folder ? 'https://drive.google.com/drive/folders/' + encodeURIComponent(it.folder) : '';
    if (act.type === 'project') return projectLink(it.code);
    if (act.type === 'schedule') return '/schedule?view=day&date=' + encodeURIComponent(act.date || '');
    return '';
  }
  function field(id, label, value, extra) {
    return '<div class="gw-ck-field"><label for="' + id + '">' + label + '</label>' +
      '<input type="text" id="' + id + '" class="form-control" value="' + esc(value) + '" aria-describedby="ckErr" ' + (extra || '') + '>' +
      '<p class="gw-ck-err" id="ckErr" role="alert" hidden></p></div>';
  }
  // 두 답 말고 다른 값(12-01 부장님 — 9/30 공사를 10/1로 옮긴 경우처럼 '넓히기'·'그대로' 둘 다 아님)
  //   날짜 질문 = 공사 시작·종료, 시공자 질문 = 시공자. 저장은 [바꾸기]와 같은 길(시트·프로젝트 화면·슬랙 카드, 되돌리기)
  function customKind(it) {
    var t = (it.action || {}).type;
    if (!state.canEdit || !it.code) return '';
    if (it.kind === 'crew' && t === 'set') return 'crew';
    if (it.kind === 'date' && (t === 'set' || t === 'calfollow' || t === 'calclear')) return 'date';
    return '';
  }
  function customHtml(it, kind) {
    var f = (it.action || {}).fields || {}, sh = it.sheet || {};
    var inner;
    if (kind === 'date') {
      var s = f['공사 시작'] || sh['공사 시작'] || '', e = f['공사 종료'] || sh['공사 종료'] || s;
      inner = '<div class="gw-ck-custom-dates">' +
        '<div class="gw-ck-field"><label for="ckCS">공사 시작</label><input type="date" id="ckCS" class="form-control" value="' + esc(s) + '" aria-describedby="ckErr"></div>' +
        '<div class="gw-ck-field"><label for="ckCE">공사 종료</label><input type="date" id="ckCE" class="form-control" value="' + esc(e) + '" aria-describedby="ckErr"></div></div>';
    } else {
      inner = '<div class="gw-ck-field"><label for="ckCC">시공자</label><input type="text" id="ckCC" class="form-control" value="' +
        esc(f['시공자'] || sh['시공자'] || '') + '" maxlength="100" autocomplete="off" aria-describedby="ckErr" placeholder="예: 이경택, 아이티"></div>';
    }
    return '<button type="button" class="gw-ck-alt" data-do="custom" aria-expanded="false" aria-controls="ckCustom">' +
      (kind === 'date' ? '다른 날짜로 고치기' : '다른 시공자로 고치기') + '</button>' +
      '<div class="gw-ck-custom" id="ckCustom" hidden><p class="gw-ck-custom-h">' +
      (kind !== 'date' ? '위 두 답이 아니면 맞는 시공자를 넣어 주세요.'
        : CAL_ACT[(it.action || {}).type] ? '캘린더가 아니라 시트 날짜가 틀렸으면 맞는 날짜를 넣어 주세요. 시트 날짜가 바뀌어요.'
        : '옮긴 날짜처럼 위 두 답이 아니면 맞는 날짜를 넣어 주세요.') + '</p>' + inner +
      '<button type="button" class="btn btn-primary gw-ck-big" data-do="custom-save">이 ' + (kind === 'date' ? '날짜' : '시공자') + '로 고치기</button></div>';
  }
  function toggleCustom(btn) {
    var box = $('ckCustom'); if (!box) return;
    var open = box.hidden;
    box.hidden = !open;
    btn.setAttribute('aria-expanded', String(open));
    if (open) { var i = box.querySelector('input'); if (i) i.focus(); }
  }
  var ISO = /^\d{4}-\d{2}-\d{2}$/;
  function customFields(it) {
    var kind = customKind(it), sh = it.sheet || {};
    if (kind === 'date') {
      var s = ($('ckCS').value || '').trim(), e = ($('ckCE').value || '').trim() || s;
      if (!ISO.test(s)) return { err: '공사 시작 날짜를 골라 주세요.', at: 'ckCS' };
      if (!ISO.test(e)) return { err: '공사 종료 날짜를 골라 주세요.', at: 'ckCE' };
      if (e < s) return { err: '종료 날짜가 시작 날짜보다 빨라요.', at: 'ckCE' };
      if (s === (sh['공사 시작'] || '') && e === (sh['공사 종료'] || '')) return { err: '시트와 같은 날짜예요. 그대로면 위 버튼을 눌러 주세요.', at: 'ckCS' };
      return { fields: { '공사 시작': s, '공사 종료': e }, done: '공사 날짜를 ' + span(s, e) + '로 고쳤어요' };
    }
    var c = ($('ckCC').value || '').trim();
    if (!c) return { err: '시공자를 넣어 주세요.', at: 'ckCC' };
    if (c === (sh['시공자'] || '')) return { err: '시트와 같은 시공자예요. 그대로면 위 버튼을 눌러 주세요.', at: 'ckCC' };
    return { fields: { '시공자': c }, done: '시공자를 고쳤어요' };
  }
  function span(s, e) { return s === e ? md(s) : md(s) + '~' + md(e); }
  function openItem(key, opener) {
    var f = find(key);
    if (!f) return;
    state.open = f; state.opener = opener || null;
    var it = f.it, h, hasErr = false;
    if (f.loose) {
      $('ckDrawerTitle').textContent = md(it.start) + ' 일정';
      h = '<p class="gw-ck-ask">이 일정은 어느 공사예요?</p>' +
        '<p class="gw-ck-why">시트에서 이 일정과 맞는 공사를 찾지 못했어요. 아직 등록하지 않은 공사일 수도 있어요.</p>' +
        cmpHtml([['캘린더', md(it.start) + '  ' + it.title, 1]]) +
        field('ckLink', '공사 코드', it.guess || '', 'autocomplete="off" spellcheck="false" placeholder="예: G4232-YG" maxlength="12"') +
        '<div class="gw-ck-choices"><button type="button" class="btn btn-primary gw-ck-big" data-do="link">이 공사 일정이에요</button>' +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="keep">공사 일정이 아니에요</button></div>' +
        '<p class="gw-ck-note">아직 등록하지 않은 공사면 <a href="/projects" target="_blank" rel="noopener">프로젝트</a>에서 등록해 주세요. 연결한 일정은 밤에 다시 맞출 때 그 공사 일정으로 봐요.</p>';
      hasErr = true;
    } else {
      $('ckDrawerTitle').textContent = it.code;
      var act = it.action || {}, cal = !!CAL_ACT[act.type], change = act.type === 'set' || act.type === 'edit' || cal, href = goHref(it), pri;
      if (act.type === 'callink') {       // 애매한 손 일정 — 고르는 일정마다 버튼 하나(그 일정에 잇기)
        pri = (act.events || []).map(function (e) {
          return '<button type="button" class="btn btn-primary gw-ck-big" data-do="link-ev" data-ev="' + esc(e.id) + '"' + (state.canEdit ? '' : ' disabled') + '>' +
            esc(md(e.start) + ' ' + e.title) + ' — 이 일정이에요</button>';
        }).join('');
      } else if (change) {
        pri = '<button type="button" class="btn btn-primary gw-ck-big" data-do="fix"' + (state.canEdit ? '' : ' disabled') + '>' + esc(it.pri) + '</button>';
      } else if (href) {
        pri = '<a class="btn btn-primary gw-ck-big" href="' + esc(href) + '" target="_blank" rel="noopener">' + esc(it.pri) + '</a>';
      } else {
        pri = '';
      }
      var cust = customKind(it);
      h = '<p class="gw-ck-ask">' + esc(it.ask) + '</p><p class="gw-ck-why">' + esc(it.why) + '</p>' + cmpHtml(it.cmp, it) +
        (act.type === 'edit' ? field('ckEdit', '고칠 공사 내용', act.value, 'maxlength="200"') : '') +
        '<div class="gw-ck-choices">' + pri +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="keep">' + esc(it.keep) + '</button>' +
        (cust ? customHtml(it, cust) : '') + '</div>' +
        '<p class="gw-ck-note">' + esc(change
          ? (!state.canEdit ? '편집 권한이 있는 직원만 고칠 수 있어요.'
            : cal ? '일정공유 캘린더에 바로 반영돼요. 시트는 바뀌지 않아요.' : '바꾸면 프로젝트 화면과 슬랙 공사 카드도 같이 바뀌어요.')
          : (it.note || GO_NOTE[act.type] || '')) + '</p>' +
        '<p class="gw-ck-meta"><a href="' + projectLink(it.code) + '" target="_blank" rel="noopener">프로젝트 화면에서 열기</a></p>';
      hasErr = act.type === 'edit';
    }
    $('ckDrawerBody').innerHTML = h + (hasErr ? '' : '<p class="gw-ck-err" id="ckErr" role="alert" hidden></p>');
    $('ckDrawer').hidden = false;
    $('ckDrawerTitle').focus();
  }
  function closeDrawer(refocus) {
    $('ckDrawer').hidden = true;
    var o = state.opener; state.open = null; state.opener = null;
    if (refocus !== false && o && document.body.contains(o)) o.focus();
  }
  function showErr(msg, inputId) {
    var e = $('ckErr'); if (!e) return;
    e.textContent = msg; e.hidden = false;
    var inp = inputId && $(inputId);
    if (inp) { inp.setAttribute('aria-invalid', 'true'); inp.focus(); }
    else { var b = $('ckDrawerBody').querySelector('[data-do]:not([disabled])'); if (b) b.focus(); }
  }
  function busy(on) {
    document.querySelectorAll('#ckDrawerBody [data-do]').forEach(function (b) {
      var locked = b.getAttribute('data-do') === 'fix' && !state.canEdit;
      b.disabled = on || locked;
    });
  }

  // 아래 알림 — 마우스를 올리거나 포커스가 있으면 닫지 않는다
  var toastTimer = null, undoFn = null, toastHold = false;
  function hideLater() {
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { if (!toastHold) { $('ckToast').hidden = true; undoFn = null; } }, 8000);
  }
  function toast(text, undo) {
    $('ckToastText').textContent = text;
    undoFn = undo || null;
    $('ckUndo').hidden = !undo;
    $('ckToast').hidden = false;
    say(text + (undo ? '. 되돌리려면 화면 아래 되돌리기 버튼을 누르세요.' : ''));
    hideLater();
  }
  ['mouseenter', 'focusin'].forEach(function (ev) { $('ckToast').addEventListener(ev, function () { toastHold = true; clearTimeout(toastTimer); }); });
  ['mouseleave', 'focusout'].forEach(function (ev) { $('ckToast').addEventListener(ev, function () { toastHold = false; hideLater(); }); });

  function drop(it) {   // 되돌리면 같은 자리로 — 자리를 기억해 둔다. 포커스는 다음 줄 버튼으로
    var isLoose = state.loose.indexOf(it) !== -1, list = isLoose ? state.loose : state.items;
    var shown = isLoose ? shownLoose() : shownItems(), at = shown.indexOf(it);
    it._at = list.indexOf(it);
    list.splice(it._at, 1);
    drawAll();
    var btns = $(isLoose ? 'ckLooseRows' : 'ckRows').querySelectorAll('[data-open]');
    var next = btns[Math.min(Math.max(at, 0), btns.length - 1)];
    if (next) next.focus(); else $('ckDrawerTitle').blur();
  }
  function putBack(list, it) { list.splice(Math.min(it._at == null ? list.length : it._at, list.length), 0, it); drawAll(); }
  function putProject(code, fields, version) {
    var body = {};
    Object.keys(fields).forEach(function (k) { body[k] = fields[k]; });
    body._version = version;
    return api('/api/projects/' + encodeURIComponent(code), { method: 'PUT', body: body });
  }
  function bumpVersion(code, v) {
    if (v == null) return;
    state.items.forEach(function (x) { if (x.code === code) x.version = String(v); });
  }

  // 공사 ↔ 캘린더 자동 일정 질문(11-29) — 시트가 아니라 캘린더를 바꾼다
  var CAL_ACT = { calfollow: 'follow', calremove: 'remove', calensure: 'ensure', callink: 'link' };
  function doCal(it, what, eventId, force) {
    var act = it.action || {};
    var body = { what: what, code: it.code, event_ids: act.event_ids || [], event_id: eventId || '', force: !!force };
    busy(true);
    api('/api/schedule/links/act', { method: 'POST', body: body }).then(function (j) {
      closeDrawer(false); drop(it);
      // 다시 넣기는 서버가 실제로 한 일(넣음·이음·이미 있음)을 말해 준다(11-30 점검 — 이미 있어도 '넣었어요'라 했음)
      var done = j.message || (what === 'link' ? '일정을 이었어요' : what === 'ensure' ? '캘린더에 일정을 넣었어요' : it.done);
      var undo = what === 'remove' && j.done && j.done.length ? function () {
        return api('/api/schedule/links/restore', { method: 'POST', body: { code: it.code, event_ids: j.done } }).then(function () {
          putBack(state.items, it); toast(it.code + ' · 되돌렸어요');
        });
      } : null;
      toast(it.code + ' · ' + done, undo);
    }).catch(function (e) { busy(false); showErr(e.message); });
  }
  function doFix(it, custom) {
    var act = it.action || {}, fields = {};
    if (custom) {
      var c = customFields(it);
      if (c.err) { showErr(c.err, c.at); return; }
      fields = c.fields;
    } else if (CAL_ACT[act.type]) { doCal(it, CAL_ACT[act.type]); return; }
    else if (act.type === 'set') fields = act.fields || {};
    else if (act.type === 'edit') {
      var v = ($('ckEdit').value || '').trim();
      if (!v) { showErr('고칠 공사 내용을 넣어 주세요.', 'ckEdit'); return; }
      fields[act.field] = v;
    } else return;
    var before = {};
    Object.keys(fields).forEach(function (k) { before[k] = (it.sheet || {})[k] == null ? '' : it.sheet[k]; });
    busy(true);
    putProject(it.code, fields, it.version).then(function (j) {
      var v = j && j.project && j.project._version;
      bumpVersion(it.code, v);
      closeDrawer(false); drop(it);
      toast(it.code + ' · ' + (custom ? c.done : act.type === 'edit' ? '공사 내용을 고쳤어요' : it.done), function () {
        return putProject(it.code, before, v != null ? v : it.version).then(function (j2) {
          bumpVersion(it.code, j2 && j2.project && j2.project._version);
          putBack(state.items, it);
          toast(it.code + ' · 되돌렸어요');
        });
      });
    }).catch(function (e) { busy(false); showErr(e.message, custom ? '' : act.type === 'edit' ? 'ckEdit' : ''); });
  }
  function doMark(it, isLoose) {
    busy(true);
    var body = { key: it.key, fp: it.fp, choice: 'keep' };
    if (it.kind === 'lead') body.link_code = it.lead;   // '다른 현장이에요' — 사후 점검 알림에서도 뺀다
    api('/api/checks/mark', { method: 'POST', body: body }).then(function () {
      closeDrawer(false); drop(it);
      toast((isLoose ? '이 일정은' : it.code + ' ·') + ' 다시 묻지 않을게요', function () {
        return api('/api/checks/unmark', { method: 'POST', body: { key: it.key } }).then(function () {
          putBack(isLoose ? state.loose : state.items, it); toast('되돌렸어요');
        });
      });
    }).catch(function (e) { busy(false); showErr(e.message); });
  }
  function doLink(it) {
    var code = ($('ckLink').value || '').trim().toUpperCase();
    if (!CODE_RE.test(code)) { showErr('공사 코드를 G4232-YG 처럼 넣어 주세요.', 'ckLink'); return; }
    busy(true);
    api('/api/checks/mark', { method: 'POST', body: { key: it.key, fp: it.fp, choice: 'link', link_code: code } }).then(function () {
      closeDrawer(false); drop(it);
      toast(code + ' 공사 일정으로 연결했어요', function () {
        return api('/api/checks/unmark', { method: 'POST', body: { key: it.key } }).then(function () {
          putBack(state.loose, it); toast('되돌렸어요');
        });
      });
    }).catch(function (e) { busy(false); showErr(e.message, 'ckLink'); });
  }

  // ── 이벤트 ──
  $('ckWho').addEventListener('click', function (e) {
    var b = e.target.closest('[data-who]'); if (!b) return;
    state.who = b.getAttribute('data-who'); state.kind = ''; save(); drawAll();
  });
  $('ckStats').addEventListener('click', function (e) {
    var b = e.target.closest('[data-kind]'); if (!b) return;
    state.kind = b.getAttribute('data-kind'); drawAll();
  });
  $('ckOwner').addEventListener('change', function () { state.owner = this.value; drawAll(); });
  $('ckTabs').addEventListener('click', function (e) {
    var b = e.target.closest('[data-tab]'); if (!b) return;
    setTab(b.getAttribute('data-tab'));
  });
  $('ckTabs').addEventListener('keydown', function (e) {
    if (e.key !== 'ArrowRight' && e.key !== 'ArrowLeft') return;
    setTab(state.tab === 'items' ? 'loose' : 'items');
    $(state.tab === 'items' ? 'ckTabItems' : 'ckTabLoose').focus();
  });
  function setTab(t) {
    state.tab = t;
    [['items', 'ckTabItems', 'ckPaneItems'], ['loose', 'ckTabLoose', 'ckPaneLoose']].forEach(function (x) {
      var on = x[0] === t, b = $(x[1]);
      b.classList.toggle('active', on); b.setAttribute('aria-selected', String(on)); b.tabIndex = on ? 0 : -1;
      $(x[2]).hidden = !on;
    });
    drawAll();
  }
  ['ckRows', 'ckLooseRows'].forEach(function (id) {   // 줄 어디를 눌러도 열림(마우스) — 키보드는 줄마다 버튼 하나
    $(id).addEventListener('click', function (e) {
      var tr = e.target.closest('tr[data-key]'); if (!tr) return;
      openItem(tr.getAttribute('data-key'), tr.querySelector('[data-open]'));
    });
  });
  $('ckDrawer').addEventListener('click', function (e) {
    if (e.target.closest('[data-close]')) { closeDrawer(); return; }
    var b = e.target.closest('[data-do]'); if (!b || !state.open || b.disabled) return;
    var f = state.open, what = b.getAttribute('data-do');
    if (what === 'fix') doFix(f.it);
    else if (what === 'custom') toggleCustom(b);
    else if (what === 'custom-save') doFix(f.it, true);
    else if (what === 'link') doLink(f.it);
    else if (what === 'link-ev') doCal(f.it, 'link', b.getAttribute('data-ev'));
    else if (what === 'keep' && (f.it.action || {}).type === 'callink') doCal(f.it, 'ensure', '', true);   // 따로 새로 만들기
    else if (what === 'keep') doMark(f.it, f.loose);
  });
  $('ckDrawer').addEventListener('keydown', function (e) {   // 입력칸에서 Enter = 주 버튼
    if (e.key !== 'Enter' || !e.target.matches('#ckEdit, #ckLink, #ckCS, #ckCE, #ckCC')) return;
    e.preventDefault();
    var b = $('ckDrawerBody').querySelector(e.target.id === 'ckLink' ? '[data-do="link"]'
      : /^ckC/.test(e.target.id) ? '[data-do="custom-save"]' : '[data-do="fix"]');
    if (b && !b.disabled) b.click();
  });
  document.addEventListener('keydown', function (e) {
    if ($('ckDrawer').hidden) return;
    if (e.key === 'Escape') { closeDrawer(); return; }
    if (e.key === 'Tab') {   // 창 안에서만 돈다(제목은 처음 포커스 자리라 순서에서 뺌)
      var els = Array.prototype.filter.call($('ckDrawer').querySelectorAll('button, a[href], input'), function (x) { return !x.disabled && x.offsetParent !== null; });
      if (!els.length) return;
      var first = els[0], last = els[els.length - 1], cur = document.activeElement;
      if (els.indexOf(cur) === -1) { e.preventDefault(); (e.shiftKey ? last : first).focus(); }
      else if (e.shiftKey && cur === first) { e.preventDefault(); last.focus(); }
      else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
    }
  });
  $('ckUndo').addEventListener('click', function () {
    var fn = undoFn; undoFn = null; $('ckToast').hidden = true; toastHold = false;
    if (fn) fn().catch(function (e) { toast(e.message); });
  });
  $('ckRun').addEventListener('click', function () {
    var b = this; b.disabled = true;
    api('/api/checks/run', { method: 'POST', body: {} }).then(function (j) { toast(j.message || '다시 맞춰 보고 있어요.'); })
      .catch(function (e) { toast(e.message); }).then(function () { setTimeout(function () { b.disabled = false; }, 60000); });
  });

  function load() {
    api('/api/checks').then(function (j) {
      state.items = j.items || []; state.loose = j.loose || []; state.ready = !!j.ready;
      state.me = j.me || ''; state.canEdit = !!j.can_edit; state.lastError = (j.last_error || {}).message || '';
      if (!state.me && state.who === 'me') { state.who = 'all'; toast('내 이니셜을 찾지 못해 전체 공사를 보여 드려요.'); }
      $('ckRun').hidden = !j.admin;
      // 마지막으로 맞춘 결과가 오래됐거나 마지막 맞추기가 실패했으면 아래 안내 앞에 붙임(11-29)
      var warn = '';
      var le = j.last_error || {};
      if (le.message) warn = '⚠️ ' + md(String(le.at || '').slice(0, 10)) + ' ' + String(le.at || '').slice(11, 16) + ' 다시 맞추기를 하지 못했어요(' + le.message + '). 아래는 그 전 결과예요. ';
      else if (j.at && (Date.now() - new Date(j.at.replace(' ', 'T')).getTime()) > 26 * 3600 * 1000) warn = '⚠️ 마지막으로 맞춘 결과가 오래됐어요. ';
      if (j.at) $('ckFoot').textContent = warn + '밤마다 시트·견적 폴더·일정공유 캘린더를 다시 맞춰 봐요(마지막 ' + md(j.at.slice(0, 10)) + ' ' + j.at.slice(11, 16) + '). ‘시트가 맞아요’·‘비워 두기’를 고른 공사는 값이 바뀌기 전까지 다시 묻지 않아요.';
      else if (warn) $('ckFoot').textContent = warn;
      drawAll();
    }).catch(function (e) {
      $('ckRows').innerHTML = empty(5, esc(e.message));
      $('ckLooseRows').innerHTML = empty(4, esc(e.message));
    });
  }
  load();
})();
