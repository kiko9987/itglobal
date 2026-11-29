/* 방문 일정 (2026-11-22 부장님, 영업 > 방문 일정 /visits/plan) — 슬랙 캔버스2 + /일정확정 대신 그룹웨어에서 다음 날 방문을 코스로 묶고 사람을 넣어 확정한다.
   차량 배정과 같은 모양(11-22 부장님): 위 코스 카드(= 차 카드), 왼쪽 사람 → 코스에 넣기.
   JW 가 메모장에서 하던 순서 — 아래 현장 목록(캔버스1, 지역끼리 모아 보임)을 체크해 [새 코스로]·끌어 올리기 또는
   체크해서 [코스 N으로] 한꺼번에 올려 코스를 먼저 묶고 → 사람 넣기 → 넣었다 뺐다. 휴대폰·키보드는 끌기 대신 단추.
   [임시 저장]은 DM 없이 저장, [일정 확정]은 /일정확정과 같은 처리(시트·슬랙 List·담당자/당번 DM·캔버스1)를 뒤에서 돌린다.
   확정하면 [차량 배정으로] — 차량 배정(/vehicles/assign)은 확정한 코스를 팀으로 받아 쓴다. 서버에서 온 글자는 모두 esc() 로만 넣는다. */
(function () {
  'use strict';

  function $(id) { return document.getElementById(id); }
  var root = $('vpPlan');
  if (!root) return;

  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  function api(url, init) {
    init = init || {};
    init.credentials = 'same-origin';
    var method = init.method || 'GET';
    return fetch(url, init).then(function (r) {
      var isJson = (r.headers.get('content-type') || '').indexOf('application/json') !== -1;
      if (r.status === 401 || r.redirected || (r.ok && !isJson)) throw new Error(SESSION_ENDED);
      return (isJson ? r.json() : Promise.reject()).catch(function () { return null; }).then(function (j) {
        if (!j || !r.ok || j.success === false) {
          var e = new Error((j && j.message) || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
          e.status = r.status;
          throw e;
        }
        return j;
      });
    });
  }
  function post(url, body) {
    return api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  }
  function cssq(v) { return String(v).replace(/["\\]/g, '\\$&'); }

  var P = { day: '', label: '', data: null, plan: null, canEdit: false, dirty: false,
            seq: 0, poll: null, names: {}, byNo: {}, focus: null };

  function say(text, kind) {
    var el = $('vpBarMsg');
    var useBar = el && !$('vpBar').hidden;
    var top = $('vpInfo');
    if (useBar) { el.className = 'gw-vh-msg gw-va-barmsg' + (text ? ' ' + (kind || 'info') : ''); el.textContent = text || ''; }
    else if (top) { top.className = 'gw-vp-info' + (text ? ' gw-vh-msg ' + (kind || 'info') : ''); top.textContent = text || ''; }
  }
  function setDirty(v) {
    P.dirty = v;
    if ($('vpSave')) $('vpSave').disabled = !v;
  }
  function addDays(day, n) {
    var d = new Date(day + 'T00:00:00');
    d.setDate(d.getDate() + n);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function setUrl() {
    if (!P.day) return;
    try { history.replaceState(null, '', '/visits/plan?day=' + P.day); } catch (e) { /* 무시 */ }
  }

  // ── 자료 ──
  // P.plan.courses = [{name, members: [이니셜], leads: [리드 No(가는 순서)], memo}]
  // P.pp = 체크한 사람(→ 코스로 끌기·[코스 고르기]) · P.checked = 체크한 현장(→ [코스 N으로 올리기]) — 둘 다 같은 방식(11-22 부장님)
  function courseOf(no) {
    for (var i = 0; i < P.plan.courses.length; i++) if (P.plan.courses[i].leads.indexOf(no) !== -1) return i;
    return -1;
  }
  // 사내 업무(11-23 부장님) = 현장 없이 사람 + 할 일(회사 안 일). 밖에 나가는 일은 기타 방문으로 현장 목록에 나온다
  function isWork(c) { return !!(c && c.kind === 'work'); }
  function label(i) {            // 방문 코스는 '코스 N', 사내 업무는 '사내 업무 N' — 종류마다 따로 셈(서버 course_labels 와 같음)
    var c = P.plan.courses[i];
    if (!c) return '';
    if (c.name) return c.name;
    var w = isWork(c), n = 0;
    for (var k = 0; k <= i; k++) if (isWork(P.plan.courses[k]) === w) n++;
    return (w ? '사내 업무 ' : '코스 ') + n;
  }
  function visitIdx() {
    var out = [];
    P.plan.courses.forEach(function (c, i) { if (!isWork(c)) out.push(i); });
    return out;
  }
  function offWhy(code) {
    var o = (P.data.off || []).filter(function (x) { return x.code === code; })[0];
    return o ? o.why : '';
  }
  function halfWhy(code) {
    var o = (P.data.half || []).filter(function (x) { return x.code === code; })[0];
    return o ? o.why : '';
  }
  function name(code) { return P.names[code] || code; }
  // 휴가자(반차·확정 전 토요 휴무 빼고)는 코스·당번에 넣지 못한다(11-23 부장님) — 서버도 확정을 막음
  function blocked(code) {
    return (P.data.off || []).some(function (x) { return x.code === code && !x.soft; });
  }
  function coursesWith(code) {
    var out = [];
    P.plan.courses.forEach(function (c, i) { if (c.members.indexOf(code) !== -1) out.push(i); });
    return out;
  }
  function isDuty(code) { return P.plan.online.some(function (o) { return o.code === code; }); }
  function inbox() { return P.data.visits.filter(function (v) { return courseOf(v.lead_no) === -1; }); }
  function checkedList() { return inbox().filter(function (v) { return P.checked[v.lead_no]; }).map(function (v) { return v.lead_no; }); }

  // 확정 전 점검 — 서버(visit_plan.warnings)와 같은 규칙. 확정할 때 서버가 다시 본다
  function warnings() {
    var out = [], offs = {}, count = {};
    (P.data.off || []).forEach(function (o) { offs[o.code] = o.why; });
    var done = {};
    P.plan.courses.forEach(function (c) { if (c.members.length) c.leads.forEach(function (n) { done[n] = 1; }); });
    var left = P.data.visits.filter(function (v) { return !done[v.lead_no]; }).length;
    if (left) out.push({ level: 'warn', text: '코스·사람이 안 정해진 현장 ' + left + '건 — 담당 DM 이 가지 않아요.' });
    P.plan.courses.forEach(function (c, i) {
      if (isWork(c) && c.members.length && !c.memo) out.push({ level: 'warn', course: i, text: label(i) + '에 할 일을 적어 주세요.' });
      if (isWork(c) && c.memo && !c.members.length) out.push({ level: 'warn', course: i, text: label(i) + '에 사람을 넣지 않았어요.' });
      if (c.leads.length && !c.members.length) out.push({ level: 'warn', course: i, text: label(i) + '에 사람을 넣지 않았어요(현장 ' + c.leads.length + '건).' });
      c.members.forEach(function (m) {
        count[m] = (count[m] || 0) + 1;
        if (offs[m]) out.push(blocked(m)
          ? { level: 'error', course: i, text: label(i) + '의 ' + name(m) + '님은 이날 ' + offs[m] + '예요 — 빼야 확정돼요.' }
          : { level: 'warn', course: i, text: label(i) + '의 ' + name(m) + '님은 이날 ' + offs[m] + '예요.' });
      });
      if (c.members.length) c.leads.forEach(function (n) {
        var v = P.byNo[n] || {};
        if (v.owner && c.members.indexOf(v.owner) === -1) {
          out.push({ level: 'warn', course: i, text: label(i) + '의 본인 방문 필수 현장(' + String(v.addr || n).slice(0, 30) + ')에 상담한 ' + name(v.owner) + '님이 없어요.' });
        }
      });
    });
    Object.keys(count).forEach(function (m) { if (count[m] > 1) out.push({ level: 'warn', text: name(m) + '님이 코스 ' + count[m] + '곳에 들어가 있어요.' }); });
    // 같은 주소의 다른 리드가 있는 현장(11-23) — 중복 등록·이미 다녀온 현장일 수 있음
    var same = P.data.visits.filter(function (v) { return ((P.data.same_site || {})[v.lead_no] || []).length; });
    if (same.length) out.push({ level: 'warn', text: '같은 주소에 다른 리드가 있는 현장 ' + same.length + '건(' +
      same.map(function (v) { return v.lead_no; }).join(', ') + ') — 중복 등록·이미 다녀온 현장인지 확인해 주세요.' });
    P.plan.online.forEach(function (o) {
      if (offs[o.code]) out.push({ level: blocked(o.code) ? 'error' : 'warn',
        text: '온라인 당번 ' + name(o.code) + '님은 이날 ' + offs[o.code] + '예요' + (blocked(o.code) ? ' — 빼야 확정돼요.' : '.') });
    });
    // 코스·사내 업무·당번 어디에도 없는 현장 직원 — 남는 인원을 빠뜨리지 않게(막지는 않음)
    if (P.plan.courses.length && !P.plan.online_shared) {
      var idle = P.data.people.filter(function (p) {
        return !p.extra && !coursesWith(p.code).length && !isDuty(p.code) && !offs[p.code];
      });
      if (idle.length) out.push({ level: 'warn', text: '아무 데도 안 들어간 사람 ' + idle.length + '명(' +
        idle.map(function (p) { return p.name; }).join(', ') + ') — 남는 인원은 사내 업무에 넣어 주세요.' });
    }
    // 확정을 막는 것부터 보이게(단추 줄은 첫 문장만 보임)
    return out.filter(function (w) { return w.level === 'error'; }).concat(out.filter(function (w) { return w.level !== 'error'; }));
  }

  // ── 그리기 ──
  // 누구 현장인지(11-23 부장님): 거래처·기타는 늘 이름, 본인 방문 필수면 '이름 · 본인 방문 필수'(진하게).
  //   온라인은 필수일 때만 — 그 밖엔 누가 가도 되는 건이라 이름을 달지 않는다
  //   miss = 코스 안인데 그 사람이 코스에 없음 → 주황 + 마우스를 올리면 이유(11-23 부장님: 줄을 늘리지 않고 그 자리만 표시)
  function who(v, miss) {
    if (!v.contact) return v.must ? '<span class="gw-va-smark">본인 방문 필수</span>' : '';
    var tip = miss ? '이 코스에 ' + v.contact + '님이 없어요' : (v.must ? v.contact + '님이 꼭 가야 하는 현장' : v.contact + '님 현장');
    return '<span class="gw-va-smark ' + (v.must ? 'must' : 'who') + (miss ? ' w' : '') + '" title="' + esc(tip) + '">' +
      '<i class="fas ' + (miss ? 'fa-triangle-exclamation' : 'fa-user') + '" aria-hidden="true"></i> ' + esc(v.contact) + (v.must ? ' · 본인 방문 필수' : '') +
      (miss ? '<span class="visually-hidden"> — 이 코스에 없음</span>' : '') + '</span>';
  }
  // 언제 생긴 현장인지(11-23 부장님) — 확정한 뒤 등록됐으면 '확정 뒤 추가', 슬랙으로 정한 날은 '당일 등록', 당일 배정한 건 '당일 배정'
  function isLate(v) {
    var c = P.data.confirmed_at;
    return !!(c && v.reg_at && v.reg_at > c.slice(0, 16));
  }
  function hm(at, base) {        // 같은 날이면 시:분, 다른 날이면 월/일 시:분
    return at.slice(0, 10) === base ? at.slice(11, 16) : +at.slice(5, 7) + '/' + +at.slice(8, 10) + ' ' + at.slice(11, 16);
  }
  // 당일 배정이 끝났지만 일부가 안 된 것 — 꼬리표·배정 직후 안내에 같이 쓴다(11-24 조용한 실패 점검)
  function urgentBad(r) {
    var bad = [];
    if (r.dm_failed) bad.push('DM ' + r.dm_failed + '명 실패');
    if (r.list_failed) bad.push('슬랙 List 못 고침(' + r.list_failed + ')');
    if (r.canvas_failed) bad.push('캔버스1 다시 쓰기 실패');
    return bad;
  }
  function whenTag(v) {
    var u = (P.data.urgent || {})[v.lead_no];
    if (u) {
      var r = u.result || {};
      // stale = '처리 중'이 5분 넘게 안 끝남(서버 재시작 등으로 끊김, 11-24 조용한 실패 점검) — 다시 배정할 수 있음
      var gone = u.state === 'failed' || u.state === 'stale';
      var ub = u.state === 'done' || !u.state ? urgentBad(r) : [];
      var st = u.state === 'running' ? ' · 처리 중' : u.state === 'stale' ? ' · 끊겼어요(다시 해 주세요)' : u.state === 'failed' ? ' 실패' : (ub.length ? ' · ' + ub.join(' · ') : '');
      var tip = u.state === 'stale' ? '처리 중에 끊겼어요 — 시트 영업 담당자·긴급 DM 이 됐는지 확인하고 다시 배정해 주세요'
        : u.state === 'failed' ? (r.message || '다시 해 주세요') : (u.by_name || '') + ' 님이 당일 배정' +
          (r.dm_failed ? ' — 못 받은 사람에게 전화로 알려 주세요' : '') +
          (r.list_failed ? ' — 슬랙 List 담당자 칸을 직접 바꿔 주세요' : '');
      return '<span class="gw-va-smark gw-vp-when urgent" title="' + esc(tip) + '">당일 배정 ' + (gone ? '' : esc(u.at)) + esc(st) + '</span>';
    }
    if (isLate(v)) return '<span class="gw-va-smark gw-vp-when">확정 뒤 추가 ' + esc(hm(v.reg_at, P.data.confirmed_at.slice(0, 10))) + '</span>';
    if (!P.data.confirmed_at && !P.data.editable && v.reg_at && v.reg_at.slice(0, 10) === P.data.day) {
      return '<span class="gw-va-smark gw-vp-when">당일 등록 ' + esc(v.reg_at.slice(11, 16)) + '</span>';
    }
    return '';
  }
  // 같은 주소의 다른 리드(11-23 부장님: L-04642 ↔ L-04650 같은 현장 두 번 등록) — 주황, 마우스를 올리면 자세히
  function siteTag(v) {
    var list = (P.data.same_site || {})[v.lead_no];
    if (!list || !list.length) return '';
    var f = list[0];
    var line = function (x) { return x.lead_no + ' ' + (x.name || '') + ' · ' + x.date + ' ' + (x.status || '') + (x.who ? ' · ' + x.who : ''); };
    return '<span class="gw-va-smark w gw-vp-same" title="' + esc('같은 주소의 다른 리드 — 같은 현장이면 중복 등록이에요\n' + list.map(line).join('\n')) + '">' +
      '<i class="fas fa-clone" aria-hidden="true"></i> 같은 주소 ' + esc(f.lead_no) + ' · ' + esc(f.date + ' ' + (f.status || '')) +
      (list.length > 1 ? ' 외 ' + (list.length - 1) : '') + '</span>';
  }
  function marks(v, miss) {
    return (v.platform ? '<span class="gw-va-smark plat">' + esc(v.platform) + '</span>' : '') + who(v, miss) +
      v.marks.filter(function (m) { return m !== '공사확정'; })      // 11-24 부장님: 필요 없음(서버에서도 뺌)
        .map(function (m) { return '<span class="gw-va-smark">' + esc(m) + '</span>'; }).join('') + whenTag(v) + siteTag(v);
  }
  function placeTag(v) { return v.place ? '<span class="gw-vp-place">' + esc(v.place) + '</span>' : ''; }
  function personTag(c) {
    var why = offWhy(c) || halfWhy(c);
    return why ? ' <small class="gw-va-leave' + (offWhy(c) ? ' gw-vp-offtag' : '') + '">' + esc(why) + '</small>' : '';
  }
  function checkedPeople() { return P.data.people.filter(function (p) { return P.pp[p.code]; }).map(function (p) { return p.code; }); }
  function personBtn(p) {
    var cs = coursesWith(p.code), on = !!P.pp[p.code];
    var tags = (cs.length ? '<small class="gw-va-visit">' + esc(cs.map(label).join(', ')) + '</small>' : '') + personTag(p.code) +
      (isDuty(p.code) ? ' <small class="gw-va-leave">온라인 당번</small>' : '');
    if (!P.canEdit) return '<div class="gw-va-person"><span class="gw-va-pname">' + esc(p.name) + '</span>' + tags + '</div>';
    if (blocked(p.code)) {       // 휴가 — 체크·끌기 없이 흐리게, 이름 오른쪽 주황 꼬리표
      return '<div class="gw-va-person gw-vp-pperson gw-vp-blocked" title="' + esc(p.name + '님은 이날 ' + offWhy(p.code) + '라 코스·당번에 넣을 수 없어요') + '">' +
        '<span class="gw-vp-check gw-vp-nocheck" aria-hidden="true"></span><span class="gw-va-pname">' + esc(p.name) + '</span>' + tags + '</div>';
    }
    // 현장 목록과 같은 방식 — 줄 아무 곳이나 눌러 체크, 체크한 사람을 끌면 모두 함께
    return '<div class="gw-va-person gw-vp-pperson' + (on ? ' on' : '') + (cs.length ? ' placed' : '') + '" draggable="true" data-pperson="' + esc(p.code) + '">' +
      '<input type="checkbox" class="form-check-input gw-vp-check" data-act="pcheck" data-code="' + esc(p.code) + '"' + (on ? ' checked' : '') +
      ' aria-label="' + esc(p.name) + ' 고르기"><span class="gw-va-pname">' + esc(p.name) + '</span>' + tags + '</div>';
  }
  // 사람 칸 위 한 줄 — 안내 글 ↔ '체크한 n명 → [코스 고르기]' 가 같은 자리(높이 고정)
  function peopleBar() {
    var n = checkedPeople().length;
    if (!P.canEdit) return '';
    if (!n) return '<span class="gw-vp-how">체크해서 코스로 끌어 놓으세요.</span>';
    return '<strong>' + n + '명</strong> → <select class="form-select form-select-sm gw-vp-liftsel" data-act="psel" aria-label="체크한 사람을 넣을 코스">' +
      '<option value="">코스에 넣기</option>' + P.plan.courses.map(function (c, i) { return '<option value="' + i + '">' + esc(label(i)) + '</option>'; }).join('') +
      '</select><button type="button" class="btn btn-sm btn-link" data-act="punchk">풀기</button>';
  }
  function peoplePanel() {
    var ppl = P.data.people;
    var off = ppl.filter(function (p) { return offWhy(p.code); });
    var free = ppl.filter(function (p) { return !offWhy(p.code) && !coursesWith(p.code).length; });
    var busy = ppl.filter(function (p) { return !offWhy(p.code) && coursesWith(p.code).length; });
    return [['코스 없음', free], ['코스 있음', busy], ['휴무', off]].map(function (g) {
      if (!g[1].length) return '';
      return '<div class="gw-va-group"><div class="gw-va-gtitle">' + esc(g[0]) + ' <span>' + g[1].length + '</span></div>' +
        '<div class="gw-va-plist">' + g[1].map(personBtn).join('') + '</div></div>';
    }).join('');
  }
  function ownerMissing(v, i) {
    var c = P.plan.courses[i];
    return !!(v.owner && c && c.members.length && c.members.indexOf(v.owner) === -1);
  }
  // 코스 칩을 주황으로 — 이날 휴무이거나 코스 두 곳에 들어감(문장은 아래 확정 단추 줄)
  function chipWarn(m) {
    if (offWhy(m)) return name(m) + '님은 이날 ' + offWhy(m) + '예요';
    var n = coursesWith(m).length;
    return n > 1 ? name(m) + '님이 코스 ' + n + '곳에 들어가 있어요' : '';
  }
  function courseRow(v, i, k, n) {
    var acts = P.canEdit ? '<span class="gw-vp-racts">' +
      '<button type="button" class="gw-vp-ic" data-act="up" data-lead="' + esc(v.lead_no) + '"' + (k === 0 ? ' disabled' : '') + ' aria-label="' + esc(v.place || v.lead_no) + ' 앞으로"><i class="fas fa-arrow-up" aria-hidden="true"></i></button>' +
      '<button type="button" class="gw-vp-ic" data-act="down" data-lead="' + esc(v.lead_no) + '"' + (k === n - 1 ? ' disabled' : '') + ' aria-label="' + esc(v.place || v.lead_no) + ' 뒤로"><i class="fas fa-arrow-down" aria-hidden="true"></i></button>' +
      '<button type="button" class="gw-vp-ic" data-act="out" data-lead="' + esc(v.lead_no) + '" aria-label="' + esc(v.place || v.lead_no) + ' 현장 목록으로 내리기" title="현장 목록으로 내리기"><i class="fas fa-arrow-turn-down" aria-hidden="true"></i></button></span>' : '';
    return '<li class="gw-vp-row"' + (P.canEdit ? ' draggable="true" data-drag-lead="' + esc(v.lead_no) + '"' : '') + '>' +
      '<span class="gw-vp-no" aria-hidden="true">' + (k + 1) + '</span><span class="gw-vp-rmain">' +
      '<span class="gw-vp-vtop">' + placeTag(v) + marks(v, ownerMissing(v, i)) + '<span class="gw-va-sno">' + esc(v.date) + ' · ' + esc(v.lead_no) + '</span></span>' +
      (v.addr ? '<span class="gw-vp-vaddr">' + esc(v.addr) + '</span>' : '') +
      (v.text ? '<span class="gw-vp-vtext" title="' + esc(v.text) + '">' + esc(v.text) + '</span>' : '') + '</span>' + acts + '</li>';
  }
  // 차량 배정에서 이 코스 사람에게 정한 차 — 보기만(고치는 건 차량 배정 화면, 11-23 부장님)
  function carTag(c) {
    var seen = {}, cars = [];
    c.members.forEach(function (m) {
      ((P.data.cars || {})[m] || []).forEach(function (car) { if (!seen[car.plate]) { seen[car.plate] = 1; cars.push(car); } });
    });
    if (!cars.length) return '';
    return '<span class="gw-vp-car" title="차량 배정에서 정한 차: ' + esc(cars.map(function (x) { return x.label + ' ' + x.plate; }).join(', ')) + '">' +
      '<i class="fas fa-car-side" aria-hidden="true"></i> ' + esc(cars.map(function (x) { return x.label; }).join(' · ')) + '</span>';
  }
  function courseCard(c, i, ws) {
    var work = isWork(c);
    var vs = c.leads.map(function (n) { return P.byNo[n]; }).filter(Boolean);
    var chips = c.members.map(function (m) {
      // 칩을 다른 코스로 끌면 옮기고, 왼쪽 사람 칸으로 끌면 이 코스에서 뺀다(11-22 부장님)
      var cw = chipWarn(m);
      return '<span class="gw-va-chip gw-vp-chip' + (cw ? ' w' : '') + '"' + (cw ? ' title="' + esc(cw) + '"' : '') +
        (P.canEdit ? ' draggable="true" data-chip="' + esc(m) + '" data-ci="' + i + '"' : '') + '>' +
        (cw ? '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i>' : '') + '<span class="gw-va-cname">' + esc(name(m)) + '</span>' + personTag(m) +
        (cw ? '<span class="visually-hidden"> — ' + esc(cw) + '</span>' : '') +
        (P.canEdit ? '<button type="button" class="gw-va-x" data-act="rmp" data-ci="' + i + '" data-code="' + esc(m) + '" aria-label="' + esc(label(i)) + '에서 ' + esc(name(m)) + ' 빼기">×</button>' : '') + '</span>';
    }).join('');
    var acts = '';
    if (P.canEdit) {
      // 체크한 현장은 코스 카드에 단추를 늘리지 않고(화면이 출렁임, 11-22 부장님) 위 '체크한 현장 → [코스 N로]' 줄·끌기로 올린다
    }
    // 캔버스2 섹션처럼 한 줄: 코스 N · 차 · 사람 칩 · 메모 · 현장 수 · [지우기] (메모를 제목 줄로, 11-23 부장님)
    var needTask = work && c.members.length && !c.memo;
    // 방문 코스 메모는 평소 [메모] 단추만, 눌러야 칸이 열리고 ×로 지우고 닫는다(11-24 부장님 — 차량 배정과 같게).
    //   사내 업무의 '할 일'은 꼭 적어야 해서 칸을 늘 보인다
    var memoShown = work || c.memo || P.memoOpen[i];
    var memo = !P.canEdit ? ''
      : !memoShown ? '<button type="button" class="gw-va-tool gw-vp-memobtn" data-act="memoopen" data-ci="' + i + '" aria-label="' + esc(label(i)) +
        ' 메모 쓰기"><i class="fas fa-pen" aria-hidden="true"></i> 메모</button>'
      : '<label class="gw-vp-memo' + (needTask ? ' w' : '') + '"><span>' + (work ? '할 일' : '메모') + '</span>' +
        '<input type="text" class="form-control form-control-sm" maxlength="200" data-act="memo" data-ci="' + i + '" value="' + esc(c.memo) + '" ' +
        (work ? 'placeholder="할 일을 적어 주세요"' : 'placeholder="특이사항이 있을 때만 적어 주세요" aria-describedby="vpMemoHelp"') + '>' +
        (work ? '' : '<button type="button" class="gw-va-x gw-vp-memox" data-act="memoclose" data-ci="' + i + '" aria-label="' + esc(label(i)) +
          ' 메모 지우고 닫기" title="메모 지우고 닫기"><i class="fas fa-xmark" aria-hidden="true"></i></button>') + '</label>';
    var nobody = vs.length || (work && c.memo);
    var head = '<div class="gw-vp-chead"><strong>' + esc(label(i)) + '</strong>' + (work ? '' : carTag(c)) +
      '<div class="gw-va-people">' + (chips || '<span class="gw-va-none' + (nobody ? ' w' : '') + '">' +
        (nobody ? '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i> ' : '') + (P.canEdit ? '여기에 사람을 놓으세요' : '사람 없음') + '</span>') + '</div>' +
      memo + (work ? '' : '<span class="gw-vp-ccount">현장 ' + vs.length + '</span>') +
      (P.canEdit ? '<button type="button" class="btn btn-sm btn-link gw-vp-cdel" data-act="delc" data-ci="' + i + '">지우기</button>' : '') + '</div>';
    var memoText = !P.canEdit && c.memo ? '<p class="gw-vp-memotext"><i class="fas fa-note-sticky" aria-hidden="true"></i> ' + (work ? '할 일 : ' : '') + esc(c.memo) + '</p>' : '';
    if (work) {
      return '<section class="gw-va-card gw-vp-course gw-vp-work' + (checkedPeople().length && P.canEdit ? ' can-drop' : '') +
        '" data-drop="course" data-ci="' + i + '" tabindex="-1" aria-label="' + esc(label(i)) + '">' + head + memoText + '</section>';
    }
    return '<section class="gw-va-card gw-vp-course' + (checkedPeople().length && P.canEdit ? ' can-drop' : '') +
      '" data-drop="course" data-ci="' + i + '" tabindex="-1" aria-label="' + esc(label(i)) + '">' + head +
      '<ol class="gw-vp-rows">' + vs.map(function (v, k) { return courseRow(v, i, k, vs.length); }).join('') + '</ol>' +
      (!vs.length ? '<p class="gw-vp-tempty">' + (P.canEdit ? '현장 목록에서 끌어 놓거나, 체크해서 옮겨 주세요.' : '현장 없음') + '</p>' : '') +
      (acts ? '<div class="gw-vp-cacts">' + acts + '</div>' : '') + memoText + '</section>';
  }
  // 현장 목록 — 지역(region)끼리 모아, 지역은 캔버스1에서 처음 나온 순서대로
  // 캔버스1처럼 기타 → 거래처 → 온라인 으로 먼저 나누고, 그 안에서 지역 서울 → 인천 → 경기 → 그 밖(11-23 부장님).
  //   같은 순위끼리는 지역 이름 순, 지역 안은 캔버스1 순서(날짜) 그대로
  var CATS = [['기타', '기타'], ['거래처', '거래처'], ['온라인 방문', '온라인']];
  function groupKey(v) { return (v.cat || '온라인 방문') + '|' + (v.region || '지역 모름'); }
  function inboxRows() {
    var left = inbox();
    return CATS.map(function (cat) {
      var mine = left.filter(function (v) { return (v.cat || '온라인 방문') === cat[0]; });
      if (!mine.length) return '';
      var groups = [];
      mine.forEach(function (v) {
        var key = v.region || '지역 모름';
        var g = groups.filter(function (x) { return x.key === key; })[0];
        if (!g) { g = { key: key, rank: v.region ? (v.region_rank == null ? 3 : v.region_rank) : 4, items: [] }; groups.push(g); }
        g.items.push(v);
      });
      groups.sort(function (a, b) { return a.rank - b.rank || a.key.localeCompare(b.key, 'ko'); });
      // 기타·거래처·온라인을 상자 하나씩, 지역은 소제목 대신 줄 맨 앞 칸(11-23 부장님 2안 — 지역당 1건이 많아 소제목이 줄만큼 생겼음)
      return '<section class="gw-vp-cat gw-vp-catbox"><h3 class="gw-vp-cattitle">' + esc(cat[1]) + ' <span>' + mine.length + '</span></h3>' +
        '<ul class="gw-vp-inrows">' + groups.map(function (g) { return regionRows(g, cat[0]); }).join('') + '</ul></section>';
    }).join('');
  }
  function regionRows(g, cat) {
    var gk = cat + '|' + g.key;
    var allOn = g.items.every(function (v) { return P.checked[v.lead_no]; });
    // 체크한 현장은 제목 줄의 '체크한 현장 → [새 코스로]·[코스 N로]' 로 올린다(지역 단추는 두지 않음, 11-22 부장님)
    return g.items.map(function (v, k) {
      var on = !!P.checked[v.lead_no];
      var check = P.canEdit ? '<input type="checkbox" class="form-check-input gw-vp-check" data-act="check" data-lead="' + esc(v.lead_no) + '"' + (on ? ' checked' : '') +
        ' aria-label="' + esc((v.place || '') + ' ' + v.lead_no) + ' 고르기">' : '';
      // 지역 칸 — 같은 지역이 이어지면 둘째 줄부터 흐리게. 2건 이상이면 첫 줄 지역 칸을 눌러 그 지역 모두 체크
      var rgn = k > 0
        ? '<span class="gw-vp-rgn same" aria-hidden="true">' + esc(g.key) + '</span>'
        : (P.canEdit && g.items.length > 1
          ? '<button type="button" class="gw-vp-rgn multi" data-act="checkgroup" data-group="' + esc(gk) + '" title="' + esc(g.key + ' ' + g.items.length + '건 ' + (allOn ? '체크 풀기' : '모두 체크')) + '">' +
            esc(g.key) + ' <small>' + g.items.length + '</small></button>'
          : '<span class="gw-vp-rgn">' + esc(g.key) + (g.items.length > 1 ? ' <small>' + g.items.length + '</small>' : '') + '</span>');
      return '<li class="gw-vp-inrow' + (on ? ' on' : '') + (k > 0 ? ' cont' : '') + '"' + (P.canEdit ? ' draggable="true" data-drag-lead="' + esc(v.lead_no) + '"' : '') + '>' + check + rgn +
        '<span class="gw-vp-rmain"><span class="gw-vp-vtop">' + marks(v) + '<strong>' + esc(v.date) + '</strong><span class="gw-va-sno">' + esc(v.lead_no) + '</span></span>' +
        (v.addr ? '<span class="gw-vp-vaddr">' + esc(v.addr) + '</span>' : '') +
        (v.text ? '<span class="gw-vp-vtext" title="' + esc(v.text) + '">' + esc(v.text) + '</span>' : '') + '</span>' +
        (!P.canEdit && P.data.can_urgent ? '<button type="button" class="btn btn-sm btn-outline-secondary gw-vp-urgentbtn" data-act="urgent" data-lead="' + esc(v.lead_no) + '">당일 배정</button>' : '') +
        '</li>';
        // 줄마다 있던 [새 코스로]는 뺐다(11-23 부장님) — 줄을 눌러 체크한 뒤 목록 위 '체크한 현장 → [새 코스로]·[코스 N로]' 하나로
    }).join('');
  }
  function selBar() {
    var n = checkedList().length;
    var bar = $('vpSelBar');
    if (!P.canEdit) {
      // 고칠 수 없는 날(지난 날·일정 담당 아님) — 남은 현장은 '배정 안 된 현장'이라고 분명히(11-23 부장님)
      var nLeft = inbox().length;
      bar.innerHTML = nLeft ? '<span class="gw-vp-unassigned"><i class="fas fa-triangle-exclamation" aria-hidden="true"></i> ' +
        (P.data.can_urgent ? '줄 끝 [당일 배정]으로 근처 매니저에게 맡길 수 있어요.'
          : P.data.source === 'sheet' ? '시트에 영업 담당자가 없어 코스에 넣지 못한 현장이에요.' : '코스·사람이 정해지지 않아 담당 DM 이 가지 않은 현장이에요.') + '</span>' : '';
      return;
    }
    if (!n) {
      bar.innerHTML = '<span class="gw-vp-how">줄을 눌러 체크한 뒤 여기서 코스로 옮기세요. 코스로 끌어 놓아도 돼요.</span>';
      return;
    }
    // 코스가 많으면 단추가 두 줄로 넘어가 목록이 밀림 → 4개부터는 목록 상자 하나로
    var vis = visitIdx();      // 사내 업무에는 현장을 넣지 않는다
    var to = vis.length > 3
      ? '<select class="form-select form-select-sm gw-vp-liftsel" data-act="liftsel" aria-label="체크한 현장을 올릴 코스"><option value="">코스 고르기</option>' +
        vis.map(function (i) { return '<option value="' + i + '">' + esc(label(i)) + '</option>'; }).join('') + '</select>'
      : vis.map(function (i) {
        return '<button type="button" class="btn btn-sm btn-outline-secondary" data-act="lift" data-ci="' + i + '">' + esc(label(i)) + '로</button>';
      }).join('');
    bar.innerHTML = '<strong>체크한 현장 ' + n + '건</strong> → ' + to + '<button type="button" class="btn btn-sm btn-primary" data-act="liftnew">새 코스로</button>' +
      '<button type="button" class="btn btn-sm btn-link" data-act="uncheck">체크 풀기</button>';
  }
  function dutyPanel() {
    var rows = P.plan.online.map(function (o, k) {
      if (!P.canEdit) return '<span class="gw-va-chip">' + esc(name(o.code)) + (o.shift ? ' (' + esc(o.shift) + ')' : '') + '</span>';
      var dw = offWhy(o.code) ? name(o.code) + '님은 이날 ' + offWhy(o.code) + '예요' : '';
      return '<span class="gw-va-chip gw-vp-dchip' + (dw ? ' w' : '') + '"' + (dw ? ' title="' + esc(dw) + '"' : '') + '>' +
        (dw ? '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i>' : '') + '<span class="gw-va-cname">' + esc(name(o.code)) + '</span>' + personTag(o.code) +
        '<select class="form-select form-select-sm gw-vp-shift" data-act="shift" data-k="' + k + '" aria-label="' + esc(name(o.code)) + ' 당번 시간">' +
        ['', '오전', '오후'].map(function (s) { return '<option value="' + s + '"' + (o.shift === s ? ' selected' : '') + '>' + (s || '종일') + '</option>'; }).join('') +
        '</select><button type="button" class="gw-va-x" data-act="rmduty" data-k="' + k + '" aria-label="' + esc(name(o.code)) + ' 당번 빼기">×</button></span>';
    }).join('');
    var add = '';
    if (P.canEdit) {
      add = '<select class="form-select form-select-sm gw-vp-addduty" data-act="addduty" aria-label="온라인 당번 지정하기"><option value="">+ 당번 지정하기</option>' +
        P.data.people.filter(function (p) { return !isDuty(p.code) && !blocked(p.code); }).map(function (p) {
          var w = offWhy(p.code) || halfWhy(p.code);
          return '<option value="' + esc(p.code) + '">' + esc(p.name) + (w ? ' (' + esc(w) + ')' : '') + '</option>';
        }).join('') + '</select>' +
        '<label class="gw-vp-shared"><input type="checkbox" data-act="shared"' + (P.plan.online_shared ? ' checked' : '') +
        (P.plan.online.length ? ' disabled' : '') + '> 당번 없이 전원이 나눠서 받기</label>';
    }
    var none = !P.plan.online.length && !P.canEdit
      ? '<span class="gw-va-none">' + (P.plan.online_shared ? '전원이 나눠서 받기' : '정하지 않음') + '</span>' : '';
    // 휴무·반차 줄은 뺐다(11-23 부장님) — 사람 칸의 '휴무' 묶음·이름 옆 꼬리표와 겹침
    return '<div class="gw-vp-drow"><h2 class="gw-vp-h">온라인 당번</h2>' + rows + none + add + '</div>';
  }
  // 확인할 것(11-23 부장님) — 맨 아래 떠 있는 확정 단추 줄 왼쪽에 첫 문장 + [외 n건]. 펼치면 줄 위로 겹쳐 뜬다(화면을 밀지 않음)
  function warnLine(ws) {
    var box = $('vpWarn');
    if (!box) return;
    var open = !$('vpWarnPop').hidden && ws.length > 1;
    $('vpWarnText').innerHTML = ws.length ? '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i> ' + esc(ws[0].text) : '';
    $('vpWarnText').title = ws.length ? ws[0].text : '';
    $('vpWarnMore').hidden = ws.length < 2;
    $('vpWarnMore').textContent = open ? '접기' : '외 ' + (ws.length - 1) + '건';
    $('vpWarnMore').setAttribute('aria-expanded', open ? 'true' : 'false');
    $('vpWarnPop').innerHTML = ws.map(function (w) {
      return '<li><i class="fas fa-triangle-exclamation" aria-hidden="true"></i> ' + esc(w.text) + '</li>';
    }).join('');
    $('vpWarnPop').hidden = !open;
    box.hidden = !ws.length;
  }
  function status() {
    var d = P.data, parts = ['<strong>' + esc(d.day_label) + ' 현장 ' + d.visits.length + '건</strong>'];
    if (d.confirmed_at) {
      parts.push('<span class="gw-badge gw-badge-ok">확정</span> <span class="gw-va-when">' + esc(d.confirmed_at.slice(5, 16)) +
        (d.confirmed_name ? ' · ' + esc(d.confirmed_name) : '') + '</span>');
      if (d.dm_mode === 'held') parts.push('<span class="gw-badge gw-badge-wait">DM 대기</span>');
    } else if (d.source === 'sheet') {
      parts.push('<span class="gw-badge gw-badge-ok">슬랙에서 확정</span>');     // /일정확정으로 정한 날(시트 담당자대로 보임)
    } else {
      parts.push('<span class="gw-badge gw-badge-wait">확정 전</span>');
    }
    if (d.saved_at && !d.confirmed_at) parts.push('<span class="gw-va-when">임시 저장 ' + esc(d.saved_at.slice(11, 16)) + (d.saved_name ? ' · ' + esc(d.saved_name) : '') + ' · DM 아직 안 보냄</span>');
    var notes = [];
    if (d.confirmed_at && d.dm_mode === 'held') notes.push('DM 은 차량 배정을 확정할 때 방문 일정과 차를 한 번에 보내요.');
    else if (d.confirmed_at && d.dm_mode === 'plain' && d.dm_at) notes.push('방문 일정 DM 만 먼저 보냈어요(' + d.dm_at.slice(11, 16) + ') — 차는 차량 배정을 확정할 때 따로 가요.' +
      // 못 받은 사람이 있으면(11-29 점검) — 차량 배정 화면에서 다시 보낼 수 있다
      (d.dm_failed ? ' 못 받은 사람이 있어요(' + d.dm_failed + ') — 차량 배정 화면의 [못 받은 사람에게 다시 보내기]로 보내 주세요.' : ''));
    if (d.dropped) notes.push('저장한 뒤 날짜가 바뀌거나 취소된 현장 ' + d.dropped + '건은 코스에서 뺐어요.');
    if (d.changed_since_confirm || (d.confirmed_at && P.dirty)) notes.push('확정한 뒤 고친 내용이 있어요. 다시 확정해야 담당자 DM 이 바뀌어요.');
    var late = P.canEdit && d.confirmed_at ? inbox().filter(isLate).length : 0;
    if (late) notes.push('확정 뒤 새로 생긴 현장 ' + late + '건 — 코스에 넣고 다시 확정해 주세요.');
    if (!d.editable) notes.push('오늘과 지난 날 일정은 고칠 수 없어요.' +
      (d.source === 'sheet' ? ' 시트 영업 담당자대로 보여 줘요(방문 완료한 현장 포함).' : ''));
    else if (!P.canEdit) notes.push('방문 일정은 관리자만 수정할 수 있어요.');
    $('vpStatus').innerHTML = parts.join(' ') + notes.map(function (n) { return '<span class="gw-va-draft">' + esc(n) + '</span>'; }).join('');
  }
  function render() {
    var ws = warnings(), left = inbox();
    Object.keys(P.checked).forEach(function (n) { if (courseOf(n) !== -1) delete P.checked[n]; });
    $('vpPeopleCount').textContent = P.data.people.length + '명';
    $('vpPeople').innerHTML = peoplePanel();
    $('vpPeopleHow').innerHTML = peopleBar();
    var nv = visitIdx().length, nw = P.plan.courses.length - nv;
    $('vpCourseCount').textContent = (nv ? nv + '개' : '') + (nw ? (nv ? ' · ' : '') + '사내 업무 ' + nw : '');
    var order = visitIdx().concat(P.plan.courses.map(function (c, i) { return i; }).filter(function (i) { return isWork(P.plan.courses[i]); }));
    $('vpCourses').innerHTML = order.map(function (i) { return courseCard(P.plan.courses[i], i, ws); }).join('') ||
      '<p class="gw-va-sempty">' + (P.canEdit ? '현장 목록에서 현장을 체크한 뒤 목록 위 [새 코스로]를 눌러 코스를 만들어 주세요.' : '아직 코스가 없어요.') + '</p>';
    $('vpAddCourse').hidden = !P.canEdit;
    $('vpAddWork').hidden = !P.canEdit;
    $('vpInboxCount').textContent = left.length + '건' + (left.length !== P.data.visits.length ? ' (전체 ' + P.data.visits.length + '건)' : '');
    var unassigned = !P.canEdit && left.length;          // 고칠 수 없는 날 남은 현장 = 배정 안 된 현장
    $('vpInboxTitle').textContent = unassigned ? '배정 안 된 현장' : '현장 목록';
    $('vpInbox').classList.toggle('gw-vp-inbox-left', !!unassigned);
    selBar();
    $('vpInList').innerHTML = inboxRows() ||
      '<p class="gw-va-sempty">' + (P.data.visits.length ? '모든 현장을 코스에 넣었어요.' : '이날 방문 일정이 없어요.') + '</p>';
    $('vpDuty').innerHTML = dutyPanel();
    warnLine(ws);
    $('vpBoard').classList.toggle('editing', P.canEdit);
    $('vpBar').hidden = !P.canEdit;
    // DM 은 차량 배정 확정 때 한 번에(11-25) — 기다리는 날은 단추에 'DM' 을 붙이지 않는다
    var waits = P.data.dm_mode === 'held' || (!P.data.confirmed_at && !P.data.cars_confirmed);
    $('vpConfirm').textContent = P.data.confirmed_at ? (waits ? '다시 확정' : '다시 확정 · 바뀐 사람에게 DM')
      : (waits ? '일정 확정' : '일정 확정 · DM 보내기');
    setDirty(P.dirty);
    status();
    if (P.focus) {
      var el = root.querySelector(P.focus);
      P.focus = null;
      if (el) { try { el.focus({ preventScroll: true }); } catch (e) { el.focus(); } }
    }
  }

  // ── 고치기 ──
  function changed(focusSel) { setDirty(true); P.focus = focusSel || null; render(); }
  function newCourse(kind) {
    var c = { name: '', members: [], leads: [], memo: '' };
    if (kind === 'work') c.kind = 'work';
    P.plan.courses.push(c);
    return P.plan.courses.length - 1;
  }
  function moveTo(nos, ci, before) {        // ci = -1 이면 현장 목록으로 내림, before = 이 현장 앞에 끼움
    if (ci !== -1 && isWork(P.plan.courses[ci])) return;
    nos.forEach(function (no) {
      var from = courseOf(no);
      if (from !== -1) P.plan.courses[from].leads.splice(P.plan.courses[from].leads.indexOf(no), 1);
      delete P.checked[no];
    });
    if (ci !== -1) {
      var leads = P.plan.courses[ci].leads;
      var at = before && nos.indexOf(before) === -1 ? leads.indexOf(before) : -1;
      if (at === -1) at = leads.length;
      Array.prototype.splice.apply(leads, [at, 0].concat(nos));
    }
    changed(ci === -1 ? '#vpInList [data-act="check"]' : '.gw-vp-course[data-ci="' + ci + '"]');
    say(ci === -1 ? '현장 목록으로 내렸어요.' : label(ci) + '에 현장 ' + nos.length + '건을 올렸어요.', 'info');
  }
  function movePerson(code, from, ci) {     // ci = -1 이면 코스에서 빼기(왼쪽 사람 칸에 놓음)
    if (ci !== -1 && blocked(code)) { render(); say(name(code) + '님은 이날 ' + offWhy(code) + '라 다른 코스로 옮길 수 없어요. 빼 주세요.', 'err'); return; }
    var src = P.plan.courses[from];
    if (src) src.members.splice(src.members.indexOf(code), 1);
    if (ci === -1) {
      changed('[data-act="pcheck"][data-code="' + cssq(code) + '"]');
      say(label(from) + '에서 ' + name(code) + '님을 뺐어요.', 'info');
      return;
    }
    var c = P.plan.courses[ci];
    if (c.members.indexOf(code) === -1) c.members.push(code);
    changed('.gw-vp-course[data-ci="' + ci + '"] .gw-va-x');
    say(name(code) + '님을 ' + label(from) + '에서 ' + label(ci) + '로 옮겼어요.', 'info');
  }
  function putPeople(codes, ci) {
    codes = codes.filter(function (code) { return !blocked(code); });
    if (!codes.length) { render(); return; }
    var c = P.plan.courses[ci];
    codes.forEach(function (code) { if (c.members.indexOf(code) === -1) c.members.push(code); delete P.pp[code]; });
    changed('.gw-vp-course[data-ci="' + ci + '"] .gw-va-x');
    say(label(ci) + '에 ' + codes.map(name).join(', ') + '님을 넣었어요.', 'info');
  }
  P.checked = {};
  P.pp = {};
  P.memoOpen = {};     // [메모]를 눌러 연 방문 코스(코스 번호 → 1)
  $('vpAddCourse').addEventListener('click', function () {
    var ci = newCourse();
    changed('.gw-vp-course[data-ci="' + ci + '"]');
  });
  $('vpAddWork').addEventListener('click', function () {
    var ci = newCourse('work');
    changed('.gw-vp-course[data-ci="' + ci + '"]');
  });
  root.addEventListener('click', function (e) {
    // 현장 목록 줄은 아무 곳이나 눌러도 체크(11-22 부장님) — 체크 칸 자체는 그대로
    var inrow = P.canEdit && e.target.closest('.gw-vp-inrow');
    if (inrow && !e.target.closest('button, input, a, select')) {
      var cb = inrow.querySelector('[data-act="check"]');
      if (cb) { cb.checked = !cb.checked; cb.dispatchEvent(new Event('change', { bubbles: true })); }
      return;
    }
    var prow = P.canEdit && e.target.closest('.gw-vp-pperson');      // 사람 줄도 아무 곳이나 눌러 체크
    if (prow && !e.target.closest('button, input, a, select')) {
      var pcb = prow.querySelector('[data-act="pcheck"]');
      if (pcb) { pcb.checked = !pcb.checked; pcb.dispatchEvent(new Event('change', { bubbles: true })); }
      return;
    }
    var ub = e.target.closest('[data-act="urgent"]');
    if (ub && P.data.can_urgent) { openUrgent(ub.getAttribute('data-lead')); return; }
    var b = e.target.closest('[data-act]');
    if (!b || b.disabled || !P.canEdit) return;
    if (b.matches('input')) return;                          // 체크·메모 칸은 change/input 에서
    var act = b.getAttribute('data-act'), no = b.getAttribute('data-lead'), ci = parseInt(b.getAttribute('data-ci'), 10);
    if (act === 'memoopen') { P.memoOpen[ci] = 1; P.focus = '[data-act="memo"][data-ci="' + ci + '"]'; render(); return; }
    if (act === 'memoclose') {
      delete P.memoOpen[ci];
      if (P.plan.courses[ci].memo) { P.plan.courses[ci].memo = ''; changed('[data-act="memoopen"][data-ci="' + ci + '"]'); }
      else { P.focus = '[data-act="memoopen"][data-ci="' + ci + '"]'; render(); }
      return;
    }
    if (act === 'punchk') { P.pp = {}; P.focus = '#vpPeople [data-act="pcheck"]'; render(); }
    else if (act === 'lift') { moveTo(checkedList(), ci); }
    else if (act === 'liftnew') { var list = checkedList(); if (list.length) moveTo(list, newCourse()); }
    else if (act === 'uncheck') { P.checked = {}; render(); }
    else if (act === 'checkgroup') {
      var gk = b.getAttribute('data-group');
      var items = inbox().filter(function (v) { return groupKey(v) === gk; });
      var allOn = items.every(function (v) { return P.checked[v.lead_no]; });
      items.forEach(function (v) { if (allOn) delete P.checked[v.lead_no]; else P.checked[v.lead_no] = true; });
      P.focus = '[data-act="checkgroup"][data-group="' + cssq(gk) + '"]';
      render();
    } else if (act === 'out') { moveTo([no], -1); }
    else if (act === 'up' || act === 'down') {
      var c = P.plan.courses[courseOf(no)], k = c.leads.indexOf(no), j = act === 'up' ? k - 1 : k + 1;
      if (j < 0 || j >= c.leads.length) return;
      c.leads.splice(k, 1); c.leads.splice(j, 0, no);
      changed('.gw-vp-course [data-act="' + act + '"][data-lead="' + cssq(no) + '"]');
    } else if (act === 'rmp') {
      var cm = P.plan.courses[ci], code = b.getAttribute('data-code');
      cm.members.splice(cm.members.indexOf(code), 1);
      changed('.gw-vp-course[data-ci="' + ci + '"]');
    } else if (act === 'delc') {
      var dc = P.plan.courses[ci];
      if ((dc.leads.length || dc.members.length) && !window.confirm(label(ci) + '를 지울까요?\n현장 ' + dc.leads.length + '건은 현장 목록으로 돌아가요.')) return;
      P.plan.courses.splice(ci, 1);
      P.memoOpen = {};                 // 코스 번호가 당겨지니 열어 둔 메모 칸도 닫는다
      changed('#vpAddCourse');
    } else if (act === 'rmduty') {
      P.plan.online.splice(parseInt(b.getAttribute('data-k'), 10), 1);
      changed('.gw-vp-addduty');
    }
  });
  root.addEventListener('change', function (e) {
    var el = e.target;
    if (!P.canEdit) return;
    var act = el.getAttribute('data-act');
    if (act === 'liftsel' && el.value !== '') {
      moveTo(checkedList(), parseInt(el.value, 10));
    } else if (act === 'psel' && el.value !== '') {
      putPeople(checkedPeople(), parseInt(el.value, 10));
    } else if (act === 'pcheck') {
      var code = el.getAttribute('data-code');
      if (el.checked) P.pp[code] = true; else delete P.pp[code];
      P.focus = '[data-act="pcheck"][data-code="' + cssq(code) + '"]';
      render();
    } else if (act === 'check') {
      if (el.checked) P.checked[el.getAttribute('data-lead')] = true; else delete P.checked[el.getAttribute('data-lead')];
      P.focus = '[data-act="check"][data-lead="' + cssq(el.getAttribute('data-lead')) + '"]';
      render();
    } else if (act === 'addduty' && el.value) {
      P.plan.online.push({ code: el.value, shift: '' });
      P.plan.online_shared = false;
      changed('.gw-vp-addduty');
    } else if (act === 'shift') {
      P.plan.online[parseInt(el.getAttribute('data-k'), 10)].shift = el.value;
      setDirty(true);
    } else if (act === 'shared') {
      P.plan.online_shared = el.checked;
      setDirty(true);
    }
  });
  root.addEventListener('input', function (e) {
    var el = e.target, act = el.getAttribute('data-act');
    if (!P.canEdit || act !== 'memo') return;
    P.plan.courses[parseInt(el.getAttribute('data-ci'), 10)].memo = el.value;
    setDirty(true);
  });
  root.addEventListener('keydown', function (e) {
    var me = e.target;     // 빈 메모 칸에서 Esc = 닫기
    if (e.key === 'Escape' && me.getAttribute && me.getAttribute('data-act') === 'memo' && !me.value.trim()) {
      var mci = parseInt(me.getAttribute('data-ci'), 10);
      if (P.plan.courses[mci] && !isWork(P.plan.courses[mci])) {
        delete P.memoOpen[mci];
        P.focus = '[data-act="memoopen"][data-ci="' + mci + '"]';
        render();
        return;
      }
    }
    if (e.key === 'Escape' && checkedPeople().length) { P.pp = {}; render(); }
  });

  // 끌어 놓기(마우스) — 사람 → 코스, 현장(목록·코스 안) → 코스 또는 현장 목록
  var drag = null;
  root.addEventListener('dragstart', function (e) {
    if (!P.canEdit || !e.target.closest) return;
    var chip = e.target.closest('[data-chip]');
    var p = e.target.closest('[data-pperson][draggable="true"]'), l = e.target.closest('[data-drag-lead]');
    if (chip) {
      drag = { people: [chip.getAttribute('data-chip')], from: parseInt(chip.getAttribute('data-ci'), 10) };
    } else if (p) {
      var code = p.getAttribute('data-pperson');
      drag = { people: P.pp[code] ? checkedPeople() : [code] };     // 체크한 사람을 끌면 체크한 사람 모두
    }
    else if (l) {
      var no = l.getAttribute('data-drag-lead');
      drag = { leads: P.checked[no] ? checkedList() : [no] };     // 체크한 현장을 끌면 체크한 것 모두
    } else return;
    try { e.dataTransfer.setData('text/plain', 'x'); e.dataTransfer.effectAllowed = 'move'; } catch (er) { /* 무시 */ }
  });
  function dropZone(e) {
    var z = e.target.closest && e.target.closest('[data-drop]');
    if (!z || !drag) return null;
    var kind = z.getAttribute('data-drop');
    if (drag.people && kind !== 'course' && !(kind === 'people' && drag.from !== undefined)) return null;   // 사람 칸엔 코스에서 뺄 때만
    if (drag.leads && kind === 'people') return null;
    if (drag.leads && kind === 'course' && isWork(P.plan.courses[parseInt(z.getAttribute('data-ci'), 10)])) return null;
    if (drag.from !== undefined && kind === 'course' && parseInt(z.getAttribute('data-ci'), 10) === drag.from) return null;
    return z;
  }
  root.addEventListener('dragover', function (e) {
    var z = dropZone(e);
    if (!z) return;
    e.preventDefault();
    root.querySelectorAll('.over, .before').forEach(function (x) { if (x !== z) x.classList.remove('over', 'before'); });
    z.classList.add('over');
    var row = drag.leads && z.getAttribute('data-drop') === 'course' && e.target.closest('.gw-vp-row');
    if (row) row.classList.add('before');                    // 이 줄 앞에 들어간다는 표시
  });
  root.addEventListener('dragleave', function (e) {
    var r = e.target.closest && e.target.closest('.gw-vp-row');
    if (r && !r.contains(e.relatedTarget)) r.classList.remove('before');
    var z = e.target.closest && e.target.closest('[data-drop]');
    if (z && !z.contains(e.relatedTarget)) z.classList.remove('over');
  });
  root.addEventListener('drop', function (e) {
    var z = dropZone(e);
    if (!z) return;
    e.preventDefault();
    var d = drag;
    drag = null;
    z.classList.remove('over');
    var ci = z.getAttribute('data-drop') === 'course' ? parseInt(z.getAttribute('data-ci'), 10) : -1;
    var row = ci !== -1 && e.target.closest('.gw-vp-row');
    root.querySelectorAll('.before').forEach(function (x) { x.classList.remove('before'); });
    if (d.people && d.from !== undefined) movePerson(d.people[0], d.from, ci);
    else if (d.people) putPeople(d.people, ci);
    else moveTo(d.leads, ci, row ? row.getAttribute('data-drag-lead') : null);
  });
  root.addEventListener('dragend', function () {
    drag = null;
    root.querySelectorAll('.over, .before').forEach(function (x) { x.classList.remove('over', 'before'); });
  });

  // ── 불러오기·저장·확정 ──
  function take(j) {
    P.data = j;
    P.plan = JSON.parse(JSON.stringify(j.plan));
    P.memoOpen = {};
    P.canEdit = !!j.can_edit;
    P.names = {}; P.byNo = {};
    j.people.forEach(function (p) { P.names[p.code] = p.name; });
    j.visits.forEach(function (v) { P.byNo[v.lead_no] = v; });
    P.checked = {};
    P.pp = {};
  }
  function load(day, keepMsg) {
    var my = ++P.seq;
    clearTimeout(P.poll);
    return api('/api/vehicles/plan?day=' + encodeURIComponent(day)).then(function (j) {
      if (my !== P.seq) return;
      take(j);
      P.day = j.day;
      $('vpDay').value = j.day;
      setUrl();
      setDirty(false);
      if (!keepMsg) say('');
      render();
      runState(j.run, false);
    }).catch(function (e) {
      if (my !== P.seq) return;
      say(e.message, 'err');
    });
  }
  // 날짜는 달력으로만 고른다(차량 배정과 같은 규칙 — 글자를 치면 '0001-11-23' 같은 날을 바로 불러왔음)
  (function pickerOnly(inp) {
    if (!inp) return;
    inp.addEventListener('click', function () { try { inp.showPicker(); } catch (e) { /* 무시 */ } });
    inp.addEventListener('keydown', function (e) {
      if (e.key === 'Tab' || e.key === 'Escape') return;
      e.preventDefault();
      if (e.key === 'Enter' || e.key === ' ') { try { inp.showPicker(); } catch (er) { /* 무시 */ } }
    });
    inp.addEventListener('paste', function (e) { e.preventDefault(); });
  })($('vpDay'));
  function go(day) {
    if (P.dirty && P.canEdit && !window.confirm('저장하지 않은 방문 일정이 있어요. 다른 날로 갈까요?')) { $('vpDay').value = P.day; return; }
    load(day);
  }
  $('vpPrev').addEventListener('click', function () { if (P.day) go(addDays(P.day, -1)); });
  $('vpNext').addEventListener('click', function () { if (P.day) go(addDays(P.day, 1)); });
  $('vpDay').addEventListener('change', function () { if (this.value) go(this.value); });

  function body() { return { day: P.day, plan: P.plan }; }
  function lock(on) { ['vpSave', 'vpConfirm'].forEach(function (id) { if ($(id)) $(id).disabled = on; }); }

  $('vpSave').addEventListener('click', function () {
    lock(true);
    post('/api/vehicles/plan', body()).then(function (j) {
      take(j); setDirty(false); render();
      say('임시 저장했어요. 담당자 DM 은 아직 안 보냈어요.', 'ok');
    }).catch(function (e) { say(e.message, 'err'); }).then(function () { lock(false); setDirty(P.dirty); });
  });

  $('vpWarnMore').addEventListener('click', function () {
    $('vpWarnPop').hidden = !$('vpWarnPop').hidden;
    warnLine(warnings());
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && !$('vpWarnPop').hidden) { $('vpWarnPop').hidden = true; warnLine(warnings()); $('vpWarnMore').focus(); }
  });
  document.addEventListener('click', function (e) {
    var pop = $('vpWarnPop');
    if (pop.hidden || (e.target.closest && e.target.closest('#vpWarn'))) return;
    pop.hidden = true;
    warnLine(warnings());
  });
  $('vpConfirm').addEventListener('click', function () {
    var ws = warnings();
    var err = ws.filter(function (w) { return w.level === 'error'; })[0];
    if (err) { say(err.text, 'err'); return; }
    var placed = P.plan.courses.filter(function (c) { return c.members.length && c.leads.length; });
    if (!placed.length) { say('사람과 현장을 넣은 코스가 없어요.', 'err'); return; }
    var people = {}, nSites = 0;
    placed.forEach(function (c) { nSites += c.leads.length; c.members.forEach(function (m) { people[m] = 1; }); });
    var lines = [P.data.day_label + ' 방문 일정을 ' + (P.data.confirmed_at ? '다시 ' : '') + '확정할까요?',
      '코스 ' + placed.length + '개 · 현장 ' + nSites + '건 · 담당자 ' + Object.keys(people).length + '명',
      dmWhen()];
    if (ws.length) {
      lines.push('', '확인할 것:');
      ws.forEach(function (w) { lines.push('· ' + w.text); });
    }
    if (!window.confirm(lines.join('\n'))) return;
    lock(true);
    P.runStart = Date.now();
    say('확정하는 중이에요 · 1분~1분 30초쯤 걸려요…', 'info');
    post('/api/vehicles/plan/confirm', body()).then(function (j) {
      setDirty(false);
      runState(j.run, true);
    }).catch(function (e) { lock(false); setDirty(P.dirty); say(e.message, 'err'); });
  });

  // ── 당일 배정(11-23 부장님) — 오늘 생긴 현장을 근처 매니저에게. 이름 옆에 오늘 가는 곳, 등록한 현장 직원은 미리 골라 둠 ──
  var U = { lead: '' };
  function todayPlaces(code) {
    var seen = {}, out = [];
    P.plan.courses.forEach(function (c) {
      if (isWork(c) || c.members.indexOf(code) === -1) return;
      c.leads.forEach(function (n) { var v = P.byNo[n]; var r = v && (v.region || v.place); if (r && !seen[r]) { seen[r] = 1; out.push(r); } });
    });
    return out;
  }
  function openUrgent(no) {
    var v = P.byNo[no];
    var dlg = $('vpUrgentDlg');
    if (!v || !dlg) return;
    U.lead = no;
    var pre = P.data.people.filter(function (p) { return p.name === v.contact; }).map(function (p) { return p.code; })[0] || '';
    $('vpUrgentTitle').textContent = (v.addr || no) + ' 당일 배정';
    $('vpUrgentMsg').textContent = '';
    $('vpUrgentList').innerHTML = P.data.people.filter(function (p) { return !blocked(p.code); }).map(function (p) {
      var where = todayPlaces(p.code);
      var tag = where.length ? where.join(' · ') : (isDuty(p.code) ? '온라인 당번' : '오늘 방문 없음');
      return '<label class="gw-vp-upick"><input type="checkbox" class="form-check-input" value="' + esc(p.code) + '"' + (p.code === pre ? ' checked' : '') + '>' +
        '<span class="gw-va-pname">' + esc(p.name) + '</span><small>' + esc(tag) + '</small>' + personTag(p.code) + '</label>';
    }).join('');
    try { dlg.showModal(); } catch (e) { dlg.setAttribute('open', ''); }
    var first = dlg.querySelector('input:checked') || dlg.querySelector('input');
    if (first) first.focus();
  }
  if ($('vpUrgentDlg')) {
    $('vpUrgentCancel').addEventListener('click', function () { $('vpUrgentDlg').close(); });
    $('vpUrgentOk').addEventListener('click', function () {
      var codes = [].map.call($('vpUrgentList').querySelectorAll('input:checked'), function (x) { return x.value; });
      if (!codes.length) { $('vpUrgentMsg').textContent = '맡길 사람을 골라 주세요.'; return; }
      var btn = this;
      btn.disabled = true;
      btn.textContent = '배정하는 중…';
      $('vpUrgentMsg').textContent = '';
      var day = P.day;
      var no = U.lead;
      post('/api/vehicles/plan/urgent', { day: day, lead_no: no, members: codes }).then(function (j) {
        $('vpUrgentDlg').close();
        load(day, true);
        say(j.names + '님에게 당일 배정했어요. 시트 기록과 긴급 DM 은 뒤에서 몇 초 안에 끝나요.', 'ok');
        // 뒤에서 끝난 결과(실패·DM 실패 등)를 — 전엔 12초 뒤 한 번만 다시 읽어 그때도 처리 중이면 결과를 못 봤다(11-24)
        waitUrgent(day, no, j.names, 0);
      }).catch(function (e) { $('vpUrgentMsg').textContent = e.message; }).then(function () {
        btn.disabled = false;
        btn.textContent = '당일 배정';
      });
    });
  }
  // 당일 배정 결과 기다리기 — 처리 중이면 3초마다 다시 읽고(최대 2분), 끝나면 실패·확인할 것을 알린다(11-24 조용한 실패 점검)
  function waitUrgent(day, no, names, tries) {
    clearTimeout(P.upoll);
    P.upoll = setTimeout(function () {
      if (P.day !== day || P.dirty) return;      // 다른 날로 갔거나 고치는 중이면 덮어쓰지 않음(꼬리표는 다음에 불러올 때)
      load(day, true).then(function () {
        if (P.day !== day || !P.data) return;
        var u = (P.data.urgent || {})[no];
        if (!u) return;
        var r = u.result || {};
        if (u.state === 'running') {
          if (tries < 40) { waitUrgent(day, no, names, tries + 1); return; }
          say(names + '님 당일 배정이 2분 넘게 처리 중이에요. 잠시 뒤 새로 고쳐 확인해 주세요.', 'warn');
          return;
        }
        if (u.state === 'failed') { say('당일 배정이 안 됐어요: ' + (r.message || '다시 해 주세요.'), 'err'); return; }
        if (u.state === 'stale') { say('당일 배정이 처리 중에 끊겼어요. 시트 영업 담당자·긴급 DM 을 확인하고 다시 해 주세요.', 'err'); return; }
        var bad = urgentBad(r);
        if (bad.length) say(names + '님에게 당일 배정했어요 — 확인 필요: ' + bad.join(' / ') +
          (r.dm_failed ? ' — 못 받은 사람에게 전화로 알려 주세요' : ''), 'warn');
        else say(names + '님에게 당일 배정했어요. 시트 기록과 긴급 DM ' + (r.dm || 0) + '명까지 끝났어요.', 'ok');
      });
    }, 3000);
  }
  // 확정하면 DM 이 언제 가는지(11-25) — 처음이면 차량 배정 확정 때 한 번에, 이미 보낸 날은 바뀐 사람에게만 바로
  function dmWhen() {
    var d = P.data, m = d.dm_mode || '';
    if (m === 'combined' || m === 'plain' || (!m && d.confirmed_at)) return '바뀐 사람에게만 바로 DM 이 가요.';
    if (d.cars_confirmed) return '차량 배정을 이미 확정한 날이라 방문 일정과 차를 한 번에 바로 보내요.';
    return 'DM 은 차량 배정을 확정할 때 방문 일정과 차를 한 번에 보내요(16:30까지 확정하지 않으면 일정만 먼저 가요).';
  }
  function resultText(r) {
    // 담당자·당번 DM 은 차량 배정을 확정할 때 차와 함께 한 통(11-25 부장님) — 그때까지 'DM 대기'
    var held = r.dm_mode === 'held';
    var bits = ['시트 담당자 ' + (r.sheet || 0) + '건', held ? '담당자·당번 DM 은 차량 배정을 확정할 때 함께 보내요' : '담당자 DM ' + (r.dm || 0) + '명'];
    if (r.work_dm) bits.push('사내 업무 DM ' + r.work_dm + '명');
    if (r.duty) bits.push('당번 DM ' + r.duty + '명');
    if (r.deassign) bits.push('재배정 안내 ' + r.deassign + '명');
    if (r.car_notice) bits.push('차량 배정 변경 알림 ' + r.car_notice + '명');
    var bad = [];
    if ((r.sheet_failed || []).length) bad.push('시트 저장 실패 ' + r.sheet_failed.length + '건');
    // 다시 확정 때 코스에서 빼고 아무에게도 안 준 현장 — 시트 담당자는 그대로 둔다(11-24 부장님)
    if ((r.left_assigned || []).length) bad.push('담당자 그대로 남은 현장 ' + r.left_assigned.length + '건(' +
      r.left_assigned.map(function (x) { return x.lead_no + ' ' + x.who; }).join(', ') + ' — 시트·List 확인)');
    // 방문봇 연결이 없으면 DM 을 통째로 못 보냄(11-24 조용한 실패 점검) — 전엔 'DM 0명' 초록으로 보였다
    if (r.bot_missing) {
      var miss = ['담당자 ' + (r.dm_failed || 0) + '명'];
      if (r.duty_failed) miss.push('당번 ' + r.duty_failed + '명');
      if (r.deassign_failed) miss.push('재배정 안내 ' + r.deassign_failed + '명');
      bad.push('방문봇 연결이 없어 DM 을 못 보냈어요(' + miss.join(' · ') + ') — 직접 알려 주세요');
    } else {
      // 당번 DM·재배정 안내 실패도 센다(11-24 조용한 실패 점검 — 전엔 담당자 DM 실패만 보였다)
      if (r.dm_failed) bad.push('DM 실패 ' + r.dm_failed + '명');
      if (r.duty_failed) bad.push('당번 DM 실패 ' + r.duty_failed + '명');
      if (r.deassign_failed) bad.push('재배정 안내 실패 ' + r.deassign_failed + '명');
    }
    if (r.dm_history_unread) bad.push('이전 DM 기록을 못 읽어 옛 DM 정리·빠진 사람 안내를 못 했어요(중복 DM 이 갈 수 있어요)');
    if (r.duty_save_failed) bad.push('온라인 당번 저장 실패(차량 배정 명단·당일 배정 권한에 영향)');
    if (r.car_request_failed) bad.push('차량 배정 요청 DM 실패' + (r.car_request_failed_n ? ' ' + r.car_request_failed_n + '명' : '') + '(배정 담당에게 직접 알려 주세요)');
    if (r.car_notice_failed) bad.push('차량 배정 변경 알림 실패' + (r.car_notice_failed_n ? ' ' + r.car_notice_failed_n + '명' : '') + '(배정 담당에게 직접 알려 주세요)');
    if (r.cards_error) bad.push('캔버스1 누락 점검을 못 했어요');
    if (r.dm_mode_failed) bad.push('DM 대기 상태를 저장하지 못했어요 — 차량 배정을 확정할 때 방문 일정 DM 이 함께 가지 않을 수 있어요');
    if (r.work_dm_failed) bad.push('사내 업무 DM 실패 ' + r.work_dm_failed + '명');
    if (r.list_skipped) bad.push('슬랙 List 못 고침(' + r.list_skipped + ')');
    if (r.list_failed) bad.push('슬랙 List 실패 ' + r.list_failed + '건');
    if ((r.list_not_found || []).length) bad.push('List 에 없는 리드 ' + r.list_not_found.length + '건(' + r.list_not_found.join(', ') + ')');
    if ((r.list_missing || []).length) bad.push('슬랙 List 담당자 칸에 선택지가 없는 사람이 있어요(' +
      r.list_missing.map(function (x) { return (x.names || []).join('·'); }).join(', ') + ')');
    // 사장님 DM 을 못 보냈으면 '알렸어요'라 하지 않는다(11-24 조용한 실패 점검)
    var bossFail = '사장님께 못 보냈어요 — 직접 알려 주세요';
    if ((r.cards || []).length) bad.push('캔버스1에 없는 방문 카드 ' + r.cards.length + '건(' + (r.admin_dm_failed ? bossFail : '사장님께 DM 으로 알렸어요') + ')');
    else if (r.admin_dm_failed) bad.push('확인 필요 사항을 ' + bossFail);
    // 캔버스2 — 봇이 다시 쓰고 /일정확정 해석기로 다시 읽어 대조(11-23)
    if (r.canvas2 && r.canvas2.ok) bits.push('캔버스2 다시 씀(대조 맞음)');
    else if (r.canvas2) bad.push(r.canvas2.diff && r.canvas2.diff.length ? '캔버스2 대조 다름 ' + r.canvas2.diff.length + '건(' + (r.canvas2.admin_dm_failed ? bossFail : '사장님께 DM') + ')' : (r.canvas2.reason || '캔버스2 쓰기 실패'));
    return { ok: bits.join(' · '), bad: bad };
  }
  // 확정 진행 상태 — running 이면 2초마다 다시 묻고, 끝나면 결과를 단추 위에
  function runState(run, fresh) {
    clearTimeout(P.poll);
    run = run || {};
    if (run.state === 'running') {
      lock(true);
      // 걸린 시간을 같이 보여 준다(11-23 JW 첫 확정: 실제 77초인데 '30초쯤'으로 멈춰 있어 보였음)
      if (!P.runStart) P.runStart = Date.now();
      var sec = Math.round((Date.now() - P.runStart) / 1000);
      say((run.by ? run.by + '님이 ' : '') + '확정하는 중이에요 · ' + (sec >= 4 ? sec + '초 지남 · ' : '') + '1분~1분 30초쯤 걸려요.' +
        (P.data.to_cars ? ' 끝나면 차량 배정으로 넘어가요.' : ''), 'info');      // 배정 담당은 끝나면 차량 배정 탭으로(11-24)
      var my = P.seq, day = P.day;
      P.poll = setTimeout(function () {
        api('/api/vehicles/plan/state?day=' + encodeURIComponent(day)).then(function (j) {
          P.pollFail = 0;
          if (my === P.seq) runState(j.run, true);
        }).catch(function () {
          if (my !== P.seq) return;
          // 상태를 못 읽으면 끝없이 다시 묻던 것 — 5번 연속이면 멈추고 알린다(11-24 조용한 실패 점검)
          P.pollFail = (P.pollFail || 0) + 1;
          if (P.pollFail >= 5) {
            P.pollFail = 0; P.runStart = 0;
            lock(false); setDirty(P.dirty);
            say('상태를 확인하지 못했어요. 새로 고쳐 주세요.', 'err');
            return;
          }
          runState(run, true);
        });
      }, 2000);
      return;
    }
    P.pollFail = 0;
    lock(false); setDirty(P.dirty);
    P.runStart = 0;
    if (!fresh) {
      if (run.state === 'stale') say('지난 확정이 중간에 끊겼어요. 다시 확정해 주세요.', 'err');
      else if (run.state === 'failed' && !P.data.confirmed_at) say('지난 확정이 안 됐어요: ' + ((run.result || {}).message || ''), 'err');
      return;
    }
    if (run.state === 'done') {
      var t = resultText(run.result || {});
      // 끝났다는 것부터 바로 보이고, 화면 자료는 뒤이어 새로 받는다
      say('확정했어요. ' + t.ok + (t.bad.length ? ' — 확인 필요: ' + t.bad.join(' / ') : ''), t.bad.length ? 'warn' : 'ok');
      load(P.day, true).then(function () {
        say('확정했어요. ' + t.ok + (t.bad.length ? ' — 확인 필요: ' + t.bad.join(' / ') : ''), t.bad.length ? 'warn' : 'ok');
        // 배정 담당(JW 등)은 확정이 깔끔하게 끝나면 같은 날 차량 배정 탭으로 바로 넘어간다(11-24 부장님).
        //   '확인 필요'가 있으면 결과를 읽어야 하니 넘어가지 않고 단추만
        if (P.data.to_cars && !t.bad.length) {
          var day = P.day;
          say('확정했어요. ' + t.ok + ' — 잠시 뒤 차량 배정으로 넘어가요.', 'ok');
          setTimeout(function () {
            if (P.day === day && !P.dirty) location.href = '/vehicles/assign?day=' + encodeURIComponent(day);
          }, 2500);
          return;
        }
        var link = document.createElement('a');
        link.className = 'btn btn-sm btn-outline-primary gw-vp-next'; link.textContent = '차량 배정으로';
        link.href = '/vehicles/assign?day=' + encodeURIComponent(P.day);
        var el = $('vpBarMsg');
        if (el && !$('vpBar').hidden) { el.appendChild(document.createTextNode(' ')); el.appendChild(link); }
      });
    } else if (run.state === 'failed' || run.state === 'stale') {
      say(run.state === 'stale' ? '확정이 중간에 끊겼어요. 다시 확정해 주세요.' : ((run.result || {}).message || '확정하지 못했어요.'), 'err');
    }
  }

  window.addEventListener('beforeunload', function (e) {
    if (P.dirty && P.canEdit) { e.preventDefault(); e.returnValue = ''; }
  });
  load(new URLSearchParams(location.search).get('day') || '');
})();
