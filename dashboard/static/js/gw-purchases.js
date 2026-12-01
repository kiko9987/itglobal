/* 그룹웨어 매입 확인 (2026-11-30) — 이카운트 매입을 공사별로 모아 이상한 것만 묻고, 맞아요 → 오늘 밤 원가 칸.
   틀·부품은 확인할 공사(gw-checks.js)와 같다. 서버에서 온 글자는 모두 esc() 로만 넣는다.
   매니저는 서버가 내 공사만 보내 준다(금액이 있어서). 경영지원·관리자는 전체. */
(function () {
  'use strict';

  var LABEL = { code: '코드', cancel: '취소', noconf: '확정 전', sheet: '시트', link: '이어 옴', dup: '겹침', brand: '제품',
                est: '견적', margin: '원가', vendor: '거래처', missing: '매입 없음' };
  var LOG = { done: '넣었어요', queued: '넣는 중이에요', skipped: '안 넣었어요', failed: '넣지 못했어요' };
  var FIELDS = ['제품대', '도급비', '자재비', '기타비'];
  var MODE = { auto: '이상 없어 바로', confirm: '확인 뒤', unconfirmed: '45일 지나 미확인' };
  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  var CODE_RE = /^[GRN]\d{4}-[A-Z]{2,3}$/;
  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function won(n) { n = +n || 0; return (n < 0 ? '-' : '') + Math.abs(n).toLocaleString('ko-KR'); }
  function md(s) { return s ? (+s.slice(5, 7)) + '/' + (+s.slice(8, 10)) : ''; }
  function api(url, opts) {
    opts = opts || {};
    var method = opts.method || 'GET';
    var init = { method: method, credentials: 'same-origin' };
    if (opts.body) { init.headers = { 'Content-Type': 'application/json' }; init.body = JSON.stringify(opts.body); }
    return fetch(url, init).then(function (r) {
      var isJson = (r.headers.get('content-type') || '').indexOf('application/json') !== -1;
      if (r.status === 401 || r.redirected || (r.ok && !isJson)) throw new Error(SESSION_ENDED);
      return (isJson ? r.json() : Promise.reject()).catch(function () { return null; }).then(function (j) {
        if (!j || !r.ok || j.success === false) {
          throw new Error((j && (j.message || j.error)) || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
        }
        return j;
      });
    });
  }

  var state = { who: 'me', view: 'ask', owner: '', vendor: '', q: '', me: '', seeAll: false, admin: false,
                items: [], ready: false, writeOn: false, open: null, opener: null, writes: null };

  function say(t) { $('pcLive').textContent = ''; setTimeout(function () { $('pcLive').textContent = t; }, 30); }
  // 내 공사 = 코드 담당이거나, 시트에 없는 코드로 들어온 매입의 비슷한 공사 담당(x.watch, 12-01)
  function mine(x) { return state.who === 'all' ? (!state.owner || x.owner === state.owner) : (x.owner === state.me || x.watch); }
  function visible(x) {
    if (!mine(x)) return false;
    if (state.vendor && !x.vend.some(function (v) { return v[0] === state.vendor; })) return false;
    if (state.q) {
      var q = state.q.toLowerCase();
      if ((x.code + ' ' + x.site + ' ' + x.work).toLowerCase().indexOf(q) === -1) return false;
    }
    return true;
  }
  function inView(x) {
    if (state.view === 'ask') return x.state === 'ask';
    if (state.view === 'ok') return x.state === 'ok';
    if (state.view === 'sent') return x.state === 'sent';
    if (state.view === 'admin') return x.flags.some(function (f) { return f.kind === 'vendor'; });
    return false;
  }
  function counts() {
    var n = { ask: 0, ok: 0, sent: 0, admin: 0 };
    state.items.filter(mine).forEach(function (x) {
      if (n[x.state] != null) n[x.state] += 1;
      if (x.flags.some(function (f) { return f.kind === 'vendor'; })) n.admin += 1;
    });
    return n;
  }
  function stat(v, label, n, main) {
    var on = state.view === v;
    return '<button type="button" class="gw-stat gw-ck-stat' + (main ? ' gw-stat-main' : '') + (on ? ' active' : '') +
      '" data-view="' + v + '" aria-pressed="' + on + '"><span class="k">' + label + '</span>' +
      '<span class="v">' + n + '<small>' + (v === 'writes' ? '' : '건') + '</small></span></button>';
  }
  function drawStats() {
    if (window.gwCkTabCount && state.ready && state.me) {            // 위 탭 숫자 — 내 공사에서 확인할 것(12-01)
      window.gwCkTabCount('purchases', state.items.filter(function (x) { return (x.owner === state.me || x.watch) && x.state === 'ask'; }).length);
    }
    var n = counts();
    var focusV = document.activeElement && document.activeElement.closest && document.activeElement.closest('#pcStats [data-view]');
    focusV = focusV ? focusV.getAttribute('data-view') : null;
    var h = stat('ask', state.who === 'me' ? '내가 확인할 것' : '확인할 것', n.ask, true) +
      stat('ok', '이상 없음', n.ok) + stat('sent', '경영지원에 보낸 것', n.sent);
    if (state.admin) h += stat('admin', '원가 칸 모르는 거래처', n.admin);
    h += '<button type="button" class="gw-stat gw-ck-stat' + (state.view === 'writes' ? ' active' : '') +
      '" data-view="writes" aria-pressed="' + (state.view === 'writes') + '"><span class="k">원가에 넣은 기록</span>' +
      '<span class="v gw-pc-v-text">최근 한 달</span></button>';
    $('pcStats').innerHTML = h;
    if (focusV) { var b = $('pcStats').querySelector('[data-view="' + focusV + '"]'); if (b) b.focus(); }
  }
  function drawFilters() {
    var os = {}, vs = {};
    state.items.forEach(function (x) {
      if (x.owner) os[x.owner] = (os[x.owner] || 0) + 1;
      if (mine(x)) x.vend.forEach(function (v) { vs[v[0]] = (vs[v[0]] || 0) + 1; });
    });
    var sel = $('pcOwner');
    sel.innerHTML = '<option value="">담당 전체</option>' + Object.keys(os).sort().map(function (o) {
      return '<option value="' + esc(o) + '"' + (o === state.owner ? ' selected' : '') + '>' + esc(o) + ' · ' + os[o] + '건</option>';
    }).join('');
    sel.hidden = state.who !== 'all';
    var vsel = $('pcVendor');
    vsel.innerHTML = '<option value="">거래처 전체</option>' + Object.keys(vs).sort(function (a, b) { return vs[b] - vs[a]; })
      .slice(0, 30).map(function (v) {
        return '<option value="' + esc(v) + '"' + (v === state.vendor ? ' selected' : '') + '>' + esc(v) + ' · ' + vs[v] + '</option>';
      }).join('');
  }
  function empty(cols, text) { return '<tr><td colspan="' + cols + '" class="gw-empty">' + text + '</td></tr>'; }
  function firstFlag(x) {
    var fl = x.flags.filter(function (f) {
      if (state.view === 'admin') return f.kind === 'vendor';
      return f.kind !== 'vendor' && !(f.kind === 'missing' && x.miss);      // 답한 '매입 없음'은 건너뜀
    });
    return fl[0] || null;
  }
  function vendCell(x) {
    if (!x.vend.length) return '<td class="gw-pc-amt gw-pc-none">없음</td>';
    var sum = x.vend.reduce(function (a, v) { return a + v[1]; }, 0);
    return '<td class="gw-pc-amt">' + won(sum) + '<small>' + esc(x.vend.map(function (v) { return v[0]; }).slice(0, 3).join(' · ')) + '</small></td>';
  }
  function whatCell(x) {
    if (state.view === 'ok') {
      var fs = FIELDS.filter(function (f) { return (x.put || {})[f]; });
      return '<td><span class="gw-pc-ok">이상 없음</span>' + (fs.length ? '<small class="gw-pc-small">' +
        esc(fs.map(function (f) { return f + ' ' + cellStatus(x, f); }).join(' · ')) + '</small>' : '') + '</td>';
    }
    if (state.view === 'sent') return '<td><span class="gw-ck-q">경영지원에 보냈어요<small>' + esc((x.mark || {}).by || '') + '</small></span></td>';
    var f = firstFlag(x);
    if (!f) return '<td></td>';
    return '<td><div class="gw-ck-q"><span class="gw-ck-tag">' + esc(LABEL[f.kind] || f.kind) + '</span>' + esc(f.q) +
      '<small>' + esc(f.qs) + '</small></div></td>';
  }
  function drawRows() {
    document.querySelectorAll('.gw-pc-table').forEach(function (t) { t.classList.toggle('gw-ck-mine', state.who === 'me'); });
    $('pcPaneItems').hidden = state.view === 'writes';
    $('pcPaneWrites').hidden = state.view !== 'writes';
    if (state.view === 'writes') return drawWrites();
    if (!state.ready) {
      $('pcRows').innerHTML = empty(6, '아직 맞춰 본 결과가 없어요. 밤에 이카운트 매입을 읽은 뒤 보여 드려요.');
      $('pcCount').textContent = '';
      return;
    }
    var rows = state.items.filter(function (x) { return visible(x) && inView(x); });
    $('pcCount').textContent = rows.length + '개 공사';
    if (!rows.length) {
      var t = { ask: '확인할 매입이 없어요.', ok: '이상 없는 공사가 없어요.', sent: '경영지원에 보낸 것이 없어요.', admin: '원가 칸을 모르는 거래처가 없어요.' };
      $('pcRows').innerHTML = empty(6, t[state.view] || '');
      return;
    }
    $('pcRows').innerHTML = rows.map(function (x) {
      return '<tr data-code="' + esc(x.code) + '"><td class="gw-ck-who"><span class="gw-ck-ini">' + esc(x.owner) + '</span></td>' +
        '<td class="gw-ck-code gw-pc-code" translate="no">' + esc(x.code) + '</td>' +
        '<td class="gw-ck-site">' + esc(x.site) + (x.work ? '<small>' + esc(x.work) + '</small>' : '') + '</td>' +
        vendCell(x) + whatCell(x) +
        '<td class="gw-ck-go"><button type="button" class="btn btn-sm ' + (state.view === 'ask' ? 'btn-primary' : 'btn-outline-secondary') +
        '" data-open="' + esc(x.code) + '" aria-label="' + esc(x.code) + ' 살펴보기"><span class="gw-ck-go-t">' +
        (state.view === 'ask' ? '확인하기' : '살펴보기') + '</span><i class="fas fa-chevron-right gw-ck-go-i" aria-hidden="true"></i></button></td></tr>';
    }).join('');
  }
  function drawWrites() {
    if (state.writes === null) {
      $('pcWriteRows').innerHTML = empty(6, '불러오는 중…');
      api('/api/purchases/writes').then(function (j) { state.writes = j.rows || []; drawWrites(); })
        .catch(function (e) { $('pcWriteRows').innerHTML = empty(6, esc(e.message)); });
      return;
    }
    var rows = state.writes.filter(function (w) {
      return (state.who === 'all' ? (!state.owner || w.code.split('-')[1] === state.owner) : w.code.split('-')[1] === state.me) &&
        (!state.q || w.code.toLowerCase().indexOf(state.q.toLowerCase()) !== -1);
    });
    $('pcCount').textContent = rows.length + '건';
    $('pcWriteRows').innerHTML = rows.length ? rows.map(function (w) {
      var how = w.state === 'skipped' ? '안 씀(그사이 시트가 바뀜)' : (MODE[w.mode] || w.mode) + (w.state === 'queued' ? ' · 넣는 중' : '');
      return '<tr><td class="gw-ck-date">' + md(w.at.slice(0, 10)) + ' ' + esc(w.at.slice(11, 16)) + '</td>' +
        '<td class="gw-ck-code gw-pc-code" translate="no">' + esc(w.code) + '</td><td class="gw-pc-c">' + esc(w.field) + '</td>' +
        '<td class="gw-pc-amt">' + won(w.before) + '</td><td class="gw-pc-amt">' + won(w.after) + '</td>' +
        '<td class="gw-pc-c">' + esc(how) + (w.by ? '<small class="gw-pc-small">' + esc(w.by) + '</small>' : '') + '</td></tr>';
    }).join('') : empty(6, '최근 한 달 동안 원가에 넣은 기록이 없어요.');
  }
  function drawAll() { drawStats(); drawFilters(); drawRows(); }

  // ── 오른쪽 창 ──
  function linesTable(x) {
    return '<h3 class="gw-pc-h">들어온 매입</h3><div class="gw-pc-lines-wrap"><table class="gw-pc-lines"><thead><tr><th>날짜</th><th>거래처</th>' +
      '<th class="gw-pc-lsite">현장</th><th>공급가</th></tr></thead><tbody>' + x.lines.map(function (l) {
        return '<tr' + (l.hl ? ' class="hl"' : '') + '><td class="gw-pc-c">' + esc(l.date) + '</td><td class="gw-pc-c">' + esc(l.partner) +
          '</td><td class="gw-pc-lsite">' + esc(l.site) + '</td><td class="gw-pc-amt' + (l.s < 0 ? ' neg' : '') + '">' + won(l.s) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
  }
  function candTable(x) {
    if (!x.cands || !x.cands.length) return '<p class="gw-ck-note">다른 데로 갔을 만한 매입을 찾지 못했어요.</p>';
    return '<h3 class="gw-pc-h">이 공사 것일 수 있는 매입</h3><div class="gw-pc-lines-wrap"><table class="gw-pc-lines gw-pc-cands"><thead><tr>' +
      '<th><span class="visually-hidden">고르기</span></th><th>날짜·거래처</th><th>들어온 코드</th><th>공급가</th></tr></thead><tbody>' +
      x.cands.map(function (c, i) {
        var lab = c.date + ' ' + c.partner + ' ' + won(c.s) + '원';
        return '<tr><td class="gw-pc-pick"><label class="gw-pc-pickbox"><input type="checkbox" id="pcCand' + i + '" value="' + esc(c.id) +
          '" aria-label="' + esc(lab) + '"></label></td>' +
          '<td class="gw-pc-c">' + esc(c.date) + '<small class="gw-pc-small">' + esc(c.partner) + '</small></td>' +
          '<td class="gw-pc-c"><span class="gw-pc-nowrap" translate="no">' + esc(c.code) + '</span><small class="gw-pc-small">' + esc(c.why) + '</small></td>' +
          '<td class="gw-pc-amt">' + won(c.s) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
  }
  function estBlock(x) {
    var e = x.est || {};
    if (!e['제품대'] && !e['도급비']) return '';
    function row(label, src, v, hl) {
      return '<div class="gw-ck-cmp-row gw-pc-cmp-row' + (hl ? ' hl' : '') + '"><b>' + label + '</b><span>' + src + '</span><span class="gw-pc-amt">' + won(v) + '</span></div>';
    }
    return '<h3 class="gw-pc-h">견적과 비교</h3><div class="gw-ck-cmp">' +
      (e['제품대'] ? row('견적 제품대', '확정 견적 오른쪽 칸', e['제품대']) + row('실제 제품 매입', '이카운트', (x.put || {})['제품대'] || 0, true) : '') +
      (e['도급비'] ? row('견적 도급비', '확정 견적 오른쪽 칸', e['도급비']) + row('실제 도급 매입', '이카운트', (x.put || {})['도급비'] || 0) : '') + '</div>';
  }
  // 원가 칸 한 칸의 지금 상태 — 쓰기 기록(넣음·넣는 중·안 씀·실패)을 그대로 따른다(11-30 점검: 계획을 '넣었어요'로 보이던 것)
  function cellStatus(x, f) {
    var put = (x.put || {})[f] || 0, sh = (x.sheet || {})[f], lg = (x.log || {})[f];
    if (sh != null && Math.abs(sh - put) <= 10) return lg && lg.state === 'done' ? '넣었어요' : '시트와 같아요';
    if (lg && lg.after === put && LOG[lg.state]) return LOG[lg.state] + (lg.note ? '(' + lg.note + ')' : '');
    if (sh == null) return '시트 칸이 수식·글자라 그대로 둬요';
    if (sh && !(lg && lg.after === sh)) return '시트에 사람이 넣은 값이 있어 그대로 둬요';
    if (!state.writeOn) return '원가 쓰기가 아직 꺼져 있어요';
    if (!x.conf) return '공사 확정 뒤에 넣어요';
    if ((x.writes || {})[f] != null) return '다음 맞춰 보기 때 넣어요';
    return '아직 안 넣었어요';
  }
  function costBox(x, f) {
    var put = x.put || {};
    var keys = FIELDS.filter(function (k) { return put[k]; });
    if (!keys.length) return '';
    var rows = keys.map(function (k) {
      return '<li><b>' + k + ' ' + won(put[k]) + '원</b> — ' + esc(cellStatus(x, k)) + '</li>';
    }).join('');
    var head = '';
    if (x.state === 'ask' && f && f.kind !== 'cancel' && f.kind !== 'noconf' && f.kind !== 'code') {
      head = state.writeOn ? (x.conf ? '[맞아요]를 누르면 다음 맞춰 보기 때(화~토 새벽) 원가 칸에 넣어요.' : '공사가 확정되면 원가 칸에 넣어요.')
        : '원가 쓰기가 아직 꺼져 있어 답만 받아 둬요.';
    }
    return '<div class="gw-pc-cost">' + (head ? '<p class="gw-pc-cost-h">' + esc(head) + '</p>' : '') + '<ul class="gw-pc-cost-list">' + rows + '</ul></div>';
  }
  function choices(x, f) {
    var h = '<div class="gw-ck-choices">';
    if (x.watch && x.state !== 'ask') {
      return '<p class="gw-ck-note">코드 담당(' + esc(x.owner) + ')이 답한 매입이에요. 바꿀 것이 있으면 코드 담당에게 알려 주세요.</p>';
    }
    if (x.state === 'sent') {
      var mm = missSent(x);
      if ((mm ? x.miss : (x.mark || {})).sent) return '<p class="gw-ck-note">경영지원에 이미 전했어요. 바꾸려면 경영지원에 알려 주세요.</p>';
      return h + '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="' + (mm ? 'munmark' : 'unmark') + '">되돌리기</button></div>';
    }
    if (f && f.kind === 'vendor') {
      return '<div class="gw-ck-choices gw-pc-fields">' + FIELDS.map(function (k) {
        return '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="vendor" data-field="' + k + '">' + k + '</button>';
      }).join('') + '</div>';
    }
    if (x.state === 'ok' && x.miss && !x.lines.length) {      // 매입이 하나도 없는 공사 — 답만 되돌릴 수 있음
      return h + '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="munmark">되돌리기</button></div>';
    }
    if (x.state === 'ok') {
      return h + '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">이상한 점이 있어요</button>' +
        (x.miss && !x.miss.sent ? '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="munmark">제품 매입 답 되돌리기</button>' : '') +
        '</div>' + noBox();
    }
    if (f.kind === 'missing') {
      var hasC = x.cands && x.cands.length;
      return h + (hasC ? '<button type="button" class="btn btn-primary gw-ck-big" data-do="claim">고른 매입을 이 공사로 잇기</button>' : '') +
        '<button type="button" class="btn ' + (hasC ? 'btn-outline-secondary' : 'btn-primary') + ' gw-ck-big" data-do="mnone">제품 매입이 따로 없는 공사예요</button>' +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">모르겠어요</button></div>' +
        '<p class="gw-ck-note">고객이 제품을 직접 준비했거나 재고로 썼다면 [제품 매입이 따로 없는 공사예요]를 눌러 주세요.</p>' + noBox(true);
    }
    if (f.kind === 'code' || f.kind === 'cancel') {
      var cs = (x.cands_code && x.cands_code.length ? x.cands_code : (x.cand ? [x.cand] : []));
      if (x.watch) {      // 비슷한 공사 담당 — 내 코드를 앞으로
        cs = cs.filter(function (c) { return c.split('-')[1] === state.me; })
          .concat(cs.filter(function (c) { return c.split('-')[1] !== state.me; }));
      }
      cs.forEach(function (c, i) {
        h += '<button type="button" class="btn ' + (i === 0 ? 'btn-primary' : 'btn-outline-secondary') + ' gw-ck-big" data-do="link" data-link="' + esc(c) + '">' + esc(c) + ' 공사 것이에요</button>';
      });
      h += '<div class="gw-ck-field"><label for="pcLink">' + (cs.length ? '다른 공사라면' : '어느 공사 것인가요') + '</label>' +
        '<input id="pcLink" name="code" class="form-control" placeholder="예: G4083-YG" autocomplete="off" spellcheck="false" translate="no"></div>' +
        '<button type="button" class="btn ' + (cs.length ? 'btn-outline-secondary' : 'btn-primary') + ' gw-ck-big" data-do="link">이 공사로 잇기</button>' +
        (x.watch ? '</div>' : '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">모르겠어요</button></div>');
      if (x.watch) return h + '<p class="gw-ck-note">코드 담당(' + esc(x.owner) + ')에게도 같이 보여요. 내 공사 것이면 잇기만 해 주세요.</p>';
      return h + noBox();
    }
    if (f.kind === 'sheet') {
      return h + '<button type="button" class="btn btn-primary gw-ck-big" data-do="apply">매입대로 바꾸기</button>' +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="keep">시트가 맞아요</button>' +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">둘 다 아니에요</button></div>' + noBox();
    }
    if (f.kind === 'noconf') {
      return h + '<button type="button" class="btn btn-primary gw-ck-big" data-do="yes">이 공사 매입이 맞아요</button>' +
        '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">아니에요</button></div>' +
        '<p class="gw-ck-note">공사 확정 날짜는 프로젝트 화면에서 넣어 주세요. 확정되면 원가 칸에 넣어요.</p>' + noBox();
    }
    return h + '<button type="button" class="btn btn-primary gw-ck-big" data-do="yes">맞아요, 원가에 넣기</button>' +
      '<button type="button" class="btn btn-outline-secondary gw-ck-big" data-do="no-open">아니에요</button></div>' + noBox();
  }
  function missSent(x) { return !!(x.miss && x.miss.choice === 'ask' && !(x.mark && x.mark.choice === 'no')); }
  var MISS_DONE = { claim: '고른 매입을 이 공사로 이었어요', none: '제품 매입이 따로 없는 공사로 답했어요' };
  function noBox(missing) {
    return '<div id="pcNoBox" hidden><div class="gw-ck-field"><label for="pcMemo">' +
      (missing ? '아는 것을 한 줄 남겨 주세요(안 써도 돼요)' : '무엇이 다른지 한 줄 남겨 주세요(안 써도 돼요)') + '</label>' +
      '<textarea id="pcMemo" class="form-control" rows="2" maxlength="300" placeholder="' +
      (missing ? '예: 삼한에서 11월 말에 출고' : '예: 실내기 1대는 다른 현장 것') + '"></textarea></div>' +
      '<button type="button" class="btn btn-primary gw-ck-big" data-do="' + (missing ? 'mask' : 'no') + '">경영지원에 보내기</button></div>';
  }
  function openDrawer(code, opener) {
    var x = state.items.filter(function (i) { return i.code === code; })[0];
    if (!x) return;
    state.open = x; state.opener = opener || null;
    var f = firstFlag(x);
    $('pcDrawerTitle').innerHTML = esc(x.code) + '<small class="gw-pc-title-site">' + esc(x.site) + '</small>';
    var h = '';
    if (x.state === 'sent') {
      var who = missSent(x) ? x.miss : (x.mark || {});
      h += '<p class="gw-ck-ask">경영지원에 보냈어요</p><p class="gw-ck-why">' + esc(who.by || '') + ' · ' + esc((who.at || '').slice(5, 16)) + '. 경영지원이 확인할 때까지 원가 칸은 더 바꾸지 않아요.</p>';
    } else if (x.state === 'ok' && x.miss && MISS_DONE[x.miss.choice] && state.view !== 'admin') {
      h += '<p class="gw-ck-ask">' + MISS_DONE[x.miss.choice] + '</p><p class="gw-ck-why">' + esc(x.miss.by || '') +
        '. 다음 맞춰 보기 때(화~토 새벽) 다시 맞춰 봐요. 잘못 눌렀으면 되돌려 주세요.</p>';
    } else if (x.state === 'ok' && !(f && state.view === 'admin')) {
      h += '<p class="gw-ck-ask">이상한 점을 찾지 못했어요</p><p class="gw-ck-why">겹친 매입·반품·두 회사 제품·원가와 매출을 맞춰 봤어요.' +
        (x.has_est ? ' 확정 견적의 원가 칸과도 맞춰 봤어요.' : ' 확정 견적에 원가 칸이 없어 견적과는 맞춰 보지 못했어요.') + '</p>';
    } else if (f) {
      h += '<p class="gw-ck-ask">' + esc(f.ask) + '</p><p class="gw-ck-why">' + esc(f.why) + '</p>';
    }
    if (f && f.kind === 'missing' && x.state === 'ask') h += candTable(x);
    if (x.lines.length) h += linesTable(x);
    h += estBlock(x) + costBox(x, f) + choices(x, state.view === 'admin' ? f : (x.state === 'ok' ? null : f));
    h += '<p class="gw-ck-err" id="pcErr" role="alert" hidden></p>';
    h += '<p class="gw-ck-meta">이카운트 ' + esc(state.basis || '') + ' 기준 · 전표 ' + x.lines.length + '건 · 공급가(부가세 뺀 값)</p>';
    $('pcDrawerBody').innerHTML = h;
    $('pcDrawer').hidden = false;
    $('pcDrawerTitle').focus();
  }
  function closeDrawer(refocus) {
    $('pcDrawer').hidden = true;
    var o = state.opener; state.open = null; state.opener = null;
    if (refocus !== false && o && document.body.contains(o)) o.focus();
  }
  function showErr(msg, inputId) {
    var e = $('pcErr'); if (!e) return;
    e.textContent = msg; e.hidden = false;
    var inp = inputId && $(inputId);
    if (inp) { inp.setAttribute('aria-invalid', 'true'); inp.focus(); }
  }
  function busy(on) { document.querySelectorAll('#pcDrawerBody [data-do]').forEach(function (b) { b.disabled = on; }); }

  // 아래 알림 — 마우스를 올리거나 포커스가 있으면 닫지 않는다
  var toastTimer = null, undoFn = null, toastHold = false;
  function hideLater() {
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { if (!toastHold) { $('pcToast').hidden = true; undoFn = null; } }, 8000);
  }
  function toast(text, undo) {
    $('pcToastText').textContent = text;
    undoFn = undo || null;
    $('pcUndo').hidden = !undo;
    $('pcToast').hidden = false;
    say(text + (undo ? '. 되돌리려면 화면 아래 되돌리기 버튼을 누르세요.' : ''));
    hideLater();
  }
  ['mouseenter', 'focusin'].forEach(function (ev) { $('pcToast').addEventListener(ev, function () { toastHold = true; clearTimeout(toastTimer); }); });
  ['mouseleave', 'focusout'].forEach(function (ev) { $('pcToast').addEventListener(ev, function () { toastHold = false; hideLater(); }); });

  // '제품 매입이 안 보여요' 답 — 다른 질문 답과 따로 저장(서버 purchase_missing)
  function answerMissing(x, choice, extra) {
    var body = { code: x.code, choice: choice, missing: true };
    Object.keys(extra || {}).forEach(function (k) { body[k] = extra[k]; });
    busy(true);
    return api('/api/purchases/mark', { method: 'POST', body: body }).then(function () {
      var prev = { state: x.state, miss: x.miss };
      x.miss = { choice: choice, by: '나', at: '', sent: 0 };
      var others = !x.mark && x.flags.some(function (g) { return g.kind !== 'missing' && g.kind !== 'vendor'; });
      x.state = others ? 'ask' : (choice === 'ask' ? 'sent' : 'ok');
      closeDrawer(false);
      drawAll();
      var next = $('pcRows').querySelector('[data-open]');
      if (next) next.focus();
      var msg = choice === 'claim' ? '고른 매입을 이 공사로 이었어요. 다음 맞춰 보기 때 다시 맞춰 봐요' :
        (choice === 'none' ? '제품 매입이 없는 공사로 둘게요' : '경영지원에 보냈어요');
      toast(msg, function () {
        return api('/api/purchases/unmark', { method: 'POST', body: { code: x.code, missing: true } }).then(function () {
          x.state = prev.state; x.miss = prev.miss; drawAll(); toast('되돌렸어요');
        });
      });
    }).catch(function (e) { busy(false); showErr(e.message); });
  }
  function answer(x, choice, extra) {
    var body = { code: x.code, fp: x.fp, choice: choice };
    Object.keys(extra || {}).forEach(function (k) { body[k] = extra[k]; });
    busy(true);
    return api('/api/purchases/mark', { method: 'POST', body: body }).then(function () {
      var prev = { state: x.state, mark: x.mark };
      x.state = choice === 'no' ? 'sent' : 'ok';
      x.mark = { choice: choice, by: '나', at: '' };
      closeDrawer(false);
      drawAll();
      var next = $('pcRows').querySelector('[data-open]');
      if (next) next.focus();
      var later = !state.writeOn ? '답을 받아 뒀어요' : (!x.conf ? '공사가 확정되면 원가 칸에 넣을게요' : '다음 맞춰 보기 때 원가 칸에 넣을게요');
      var msg = choice === 'no' ? '경영지원에 보냈어요' : (choice === 'link' ? '그 공사로 이었어요. 다음 맞춰 보기 때 다시 맞춰 봐요' :
        (choice === 'keep' ? '시트 값은 그대로 둘게요' : later));
      toast(msg, x.watch ? null : function () {      // 비슷한 공사 담당은 되돌리지 않음 — 코드 담당이 함
        return api('/api/purchases/unmark', { method: 'POST', body: { code: x.code } }).then(function () {
          x.state = prev.state; x.mark = prev.mark; drawAll(); toast('되돌렸어요');
        });
      });
    }).catch(function (e) { busy(false); showErr(e.message); });
  }

  // ── 이벤트 ──
  $('pcStats').addEventListener('click', function (e) {
    var b = e.target.closest('[data-view]'); if (!b) return;
    state.view = b.getAttribute('data-view');
    drawAll();
  });
  $('pcWho').addEventListener('click', function (e) {
    var b = e.target.closest('[data-who]'); if (!b) return;
    state.who = b.getAttribute('data-who');
    document.querySelectorAll('#pcWho [data-who]').forEach(function (x) { x.setAttribute('aria-pressed', String(x === b)); });
    try { localStorage.setItem('gw.purchases', JSON.stringify({ who: state.who })); } catch (err) { /* 무시 */ }
    drawAll();
  });
  $('pcOwner').addEventListener('change', function () { state.owner = this.value; drawAll(); });
  $('pcVendor').addEventListener('change', function () { state.vendor = this.value; drawRows(); });
  $('pcSearch').addEventListener('input', function () { state.q = this.value.trim(); drawRows(); });
  $('pcRows').addEventListener('click', function (e) {
    var b = e.target.closest('[data-open]');
    var tr = e.target.closest('tr[data-code]');
    if (b) openDrawer(b.getAttribute('data-open'), b);
    else if (tr) openDrawer(tr.getAttribute('data-code'), tr.querySelector('[data-open]'));
  });
  $('pcDrawer').addEventListener('click', function (e) {
    if (e.target.closest('[data-close]')) { closeDrawer(); return; }
    var b = e.target.closest('[data-do]'); if (!b || b.disabled || !state.open) return;
    var x = state.open, what = b.getAttribute('data-do');
    if (what === 'no-open') { $('pcNoBox').hidden = false; $('pcMemo').focus(); return; }
    if (what === 'no') { answer(x, 'no', { memo: ($('pcMemo') || {}).value || '' }); return; }
    if (what === 'mask') { answerMissing(x, 'ask', { memo: ($('pcMemo') || {}).value || '' }); return; }
    if (what === 'mnone') { answerMissing(x, 'none'); return; }
    if (what === 'munmark') {
      busy(true);
      api('/api/purchases/unmark', { method: 'POST', body: { code: x.code, missing: true } }).then(function () {
        x.miss = null; x.state = 'ask'; closeDrawer(false); drawAll(); toast('되돌렸어요. 다시 확인해 주세요');
      }).catch(function (err) { busy(false); showErr(err.message); });
      return;
    }
    if (what === 'claim') {
      var ids = Array.prototype.map.call($('pcDrawerBody').querySelectorAll('.gw-pc-cands input:checked'), function (i) { return i.value; });
      if (!ids.length) { showErr('이 공사 것인 매입을 하나 이상 골라 주세요.'); var c0 = $('pcCand0'); if (c0) c0.focus(); return; }
      answerMissing(x, 'claim', { lines: ids }); return;
    }
    if (what === 'link') {
      var code = b.getAttribute('data-link') || (($('pcLink') || {}).value || '').trim().toUpperCase();
      if (!CODE_RE.test(code)) { showErr('공사 코드를 G1234-AB 모양으로 넣어 주세요.', 'pcLink'); return; }
      answer(x, 'link', { link_code: code }); return;
    }
    if (what === 'unmark') {
      busy(true);
      api('/api/purchases/unmark', { method: 'POST', body: { code: x.code } }).then(function () {
        x.state = 'ask'; x.mark = null; closeDrawer(false); drawAll(); toast('되돌렸어요. 다시 확인해 주세요');
      }).catch(function (err) { busy(false); showErr(err.message); });
      return;
    }
    if (what === 'vendor') {
      var f = (x.flags.filter(function (g) { return g.kind === 'vendor'; })[0] || {});
      busy(true);
      api('/api/purchases/vendor', { method: 'POST', body: { partner: f.partner || '', field: b.getAttribute('data-field') } }).then(function () {
        closeDrawer(false); toast('다음 밤부터 ' + b.getAttribute('data-field') + '로 넣을게요');
      }).catch(function (err) { busy(false); showErr(err.message); });
      return;
    }
    answer(x, what);
  });
  $('pcDrawer').addEventListener('keydown', function (e) {   // 코드 입력칸에서 Enter = 잇기
    if (e.key !== 'Enter' || e.target.id !== 'pcLink') return;
    e.preventDefault();
    var b = $('pcDrawerBody').querySelector('[data-do="link"]:not([data-link])');
    if (b && !b.disabled) b.click();
  });
  document.addEventListener('keydown', function (e) {
    if ($('pcDrawer').hidden) return;
    if (e.key === 'Escape') { closeDrawer(); return; }
    if (e.key === 'Tab') {   // 창 안에서만 돈다
      var els = Array.prototype.filter.call($('pcDrawer').querySelectorAll('button, a[href], input, textarea'), function (x) { return !x.disabled && x.offsetParent !== null; });
      if (!els.length) return;
      var first = els[0], last = els[els.length - 1], cur = document.activeElement;
      if (els.indexOf(cur) === -1) { e.preventDefault(); (e.shiftKey ? last : first).focus(); }
      else if (e.shiftKey && cur === first) { e.preventDefault(); last.focus(); }
      else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
    }
  });
  $('pcUndo').addEventListener('click', function () {
    var fn = undoFn; undoFn = null; $('pcToast').hidden = true; toastHold = false;
    if (fn) fn().catch(function (err) { toast(err.message); });
  });
  $('pcRun').addEventListener('click', function () {
    var b = this; b.disabled = true;
    api('/api/purchases/run', { method: 'POST', body: {} }).then(function (j) { toast(j.message || '다시 맞춰 보고 있어요.'); })
      .catch(function (err) { toast(err.message); }).then(function () { setTimeout(function () { b.disabled = false; }, 60000); });
  });

  function load() {
    api('/api/purchases').then(function (j) {
      state.items = j.items || []; state.ready = !!j.ready; state.basis = j.basis || '';
      state.me = j.me || ''; state.seeAll = !!j.see_all; state.admin = !!j.admin; state.writeOn = !!j.write_enabled;
      $('pcWho').hidden = !state.seeAll;
      $('pcRun').hidden = !state.admin;
      if (state.seeAll) {
        try { var s = JSON.parse(localStorage.getItem('gw.purchases') || '{}'); if (s.who === 'all' || s.who === 'me') state.who = s.who; } catch (err) { /* 기본값 */ }
        if (!state.me) state.who = 'all';
        document.querySelectorAll('#pcWho [data-who]').forEach(function (x) { x.setAttribute('aria-pressed', String(x.getAttribute('data-who') === state.who)); });
      } else if (!state.me) {
        $('pcRows').innerHTML = empty(6, '내 이니셜을 찾지 못했어요. 경영지원에 알려 주세요.');
        return;
      }
      var le = j.error || {};
      var basis = j.basis ? '이카운트 ' + esc(j.basis) + ' 기준' : '';
      if (le.msg) basis = '⚠️ ' + esc(String(le.at || '').slice(5, 16)) + ' 다시 맞추지 못했어요(' + esc(le.msg) + '). 아래는 그 전 결과예요. ' + basis;
      if (!state.writeOn && j.ready) basis += ' · 원가 쓰기는 아직 꺼져 있어요(확인만 받아요)';
      else if (j.why_not) basis += ' · 지난번에 원가를 넣지 못했어요(' + esc(j.why_not) + ')';
      if (j.est_ok === false) basis += ' · 견적 원가를 못 읽어 바로 넣기를 쉬었어요';
      $('pcBasis').innerHTML = basis;
      if (state.admin && (j.bad_codes || []).length) {
        $('pcFoot').textContent = '코드 모양이 틀린 매입이 있어요(이카운트에서 고쳐 주세요): ' +
          j.bad_codes.map(function (b) { return b[0] + ' ' + b[1] + '건'; }).join(', ') + '. ' + $('pcFoot').textContent;
      }
      drawAll();
    }).catch(function (e) { $('pcRows').innerHTML = empty(6, esc(e.message)); });
  }
  load();
})();
