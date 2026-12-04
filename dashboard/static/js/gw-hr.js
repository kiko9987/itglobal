/* 그룹웨어 인사 화면 — 구성원 목록·인사카드·수정 창, 내 정보.
   window.GW_HR = { mode: 'people' } 또는 { mode: 'me', personId } */
(function () {
  'use strict';

  // 로그인이 끝나 로그인 화면(200 HTML)으로 돌려보내졌거나 401 이면 멈춘다 — 예전엔 그 화면을 {} 로 읽어
  // 처리가 '된' 것처럼 보였음(11-24 조용한 실패 점검 4번, 결재함 gw-approval.js 와 같은 판정)
  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  function jsonOrEnd(r) {
    var ct = r.headers.get('content-type') || '';
    if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) {
      return Promise.reject(new Error(SESSION_ENDED));
    }
    return r.json().catch(function () { return {}; });
  }

  var CFG = window.GW_HR || {};
  // 로그인 방식(인사카드 access 칸) — 카드와 수정 창이 같은 말을 쓰게 여기 한곳에
  var ACCESS_LABEL = {
    staff: '회사 구글 계정',
    field: '로그인 번호·슬랙 휴가 앱 링크 (현장·미화 · 내 정보·휴가만)'
  };
  // 구성원 화면(12-04 SB 제안) — 이름 버튼 목록 대신 기본 정보 표, 줄을 누르면 오른쪽 창에 인사카드.
  // 표·창은 여기서 만든다: JS·CSS 는 고치면 바로 나가지만 템플릿은 서버를 다시 켜야 바뀌어서,
  // 옛 템플릿(.gw-split)이 내려와도 같은 화면이 되게 한다. 창은 .gw-page 안에 둔다(카드 안 입력칸 모양이 .gw-page 규칙을 따름).
  var PEOPLE_HTML =
    '<div class="gw-stats" id="hrStats" role="group" aria-label="상태로 거르기"></div>' +
    '<div class="gw-ap-filters gw-hp-filters" id="hrFilters">' +
    '<select class="gw-chip-select" id="hrDept" aria-label="부서"><option value="">부서 전체</option></select>' +
    '<input type="search" class="gw-chip-search" id="hrSearch" name="q" autocomplete="off" spellcheck="false" ' +
    'placeholder="이름·부서·직급·연락처 찾기…" aria-label="이름, 부서, 직급, 연락처로 찾기">' +
    '<div class="form-check form-switch gw-hp-switch"><input class="form-check-input" type="checkbox" role="switch" id="hrShowResigned">' +
    '<label class="form-check-label" for="hrShowResigned">퇴사자 보기</label></div>' +
    '<button type="button" class="gw-chip-reset" id="hrReset">거르기 풀기</button>' +
    '<span class="gw-ap-count" id="hrCount" aria-live="polite"></span></div>' +
    '<div class="gw-panel gw-ap-tablewrap"><table class="gw-table gw-table-click gw-hp-table">' +
    '<thead><tr>' +
    '<th scope="col" data-sort="name"><button type="button" class="gw-hp-sort">이름</button></th>' +
    '<th scope="col" data-sort="department"><button type="button" class="gw-hp-sort">부서</button></th>' +
    '<th scope="col">직급·직책</th>' +
    '<th scope="col" data-sort="hire_date"><button type="button" class="gw-hp-sort">입사일</button></th>' +
    '<th scope="col">연락처</th><th scope="col">상태</th>' +
    '</tr></thead>' +
    '<tbody id="hrRows"><tr><td colspan="6" class="gw-empty">불러오는 중…</td></tr></tbody></table></div>';
  var DRAWER_HTML =
    '<div class="gw-drawer-backdrop" data-close></div>' +
    '<aside class="gw-drawer-panel gw-hp-panel" role="dialog" aria-modal="true" aria-labelledby="hrDrawerTitle">' +
    '<div class="gw-drawer-head"><h2 id="hrDrawerTitle" tabindex="-1">인사카드</h2>' +
    '<button type="button" class="btn-close" data-close aria-label="닫기"></button></div>' +
    '<div class="gw-drawer-body"><section id="hrCard"></section></div></aside>';
  var drawerEl = null;

  function mountPeople() {
    var page = document.querySelector('.gw-page');
    var mount = document.getElementById('hrPeople') || document.querySelector('.gw-split');
    if (!page || !mount) return false;
    page.classList.add('gw-hp');
    var box = document.createElement('div');
    box.id = 'hrPeople';
    box.innerHTML = PEOPLE_HTML;
    mount.parentNode.replaceChild(box, mount);   // 옛 템플릿이면 그 안의 옛 #hrCard 도 같이 빠진다
    drawerEl = document.createElement('div');
    drawerEl.className = 'gw-drawer';
    drawerEl.id = 'hrDrawer';
    drawerEl.hidden = true;
    drawerEl.innerHTML = DRAWER_HTML;
    page.appendChild(drawerEl);
    return true;
  }

  var peopleReady = CFG.mode === 'people' && mountPeople();
  if (CFG.mode === 'people' && !peopleReady && window.console) console.error('[gw-hr] 구성원 화면 틀(#hrPeople)을 찾지 못했어요.');
  var cardEl = document.getElementById('hrCard');
  var state = { people: [], selectedId: null, showResigned: false, query: '', dept: '', status: '',
                sort: '', sortDir: 1, current: null, loadError: '', loadedResigned: false };

  // ── 공통 ──────────────────────────────────────────
  function esc(v) {
    return String(v == null ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function api(url, opts) {
    opts = opts || {};
    // 본문이 있을 때만 JSON 머리글을 붙인다 — 본문 없는 POST/DELETE(주민번호 전체 보기·서류 삭제)에
    // JSON 머리글을 붙이면 운영 보안 미들웨어가 빈 본문을 JSON 으로 읽다 400 을 낸다(11-10 운영에서 발견)
    var init = { method: opts.method || 'GET', credentials: 'same-origin' };
    if (opts.body) {
      init.headers = { 'Content-Type': 'application/json' };
      init.body = JSON.stringify(opts.body);
    }
    return fetch(url, init).then(function (r) {
      return jsonOrEnd(r).then(function (j) {
        if (!r.ok || j.success === false) {
          throw new Error(j.message || ('요청을 처리하지 못했습니다 (' + r.status + ')'));
        }
        return j;
      });
    });
  }

  function phone(v) {
    var d = String(v || '').replace(/\D/g, '');
    if (d.length === 11) return d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7);
    if (d.length === 10) return d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6);
    return v || '';
  }

  function tenure(from, to) {
    if (!from) return '';
    var a = new Date(from + 'T00:00:00');
    var b = to ? new Date(to + 'T00:00:00') : new Date();
    if (isNaN(a) || isNaN(b) || b < a) return '';
    var months = (b.getFullYear() - a.getFullYear()) * 12 + (b.getMonth() - a.getMonth());
    if (b.getDate() < a.getDate()) months -= 1;
    var y = Math.floor(months / 12), m = months % 12;
    if (y === 0 && m === 0) return '1개월 미만';
    return (y ? y + '년 ' : '') + (m ? m + '개월' : '').trim();
  }

  function initial(name) {
    return esc(String(name || '?').slice(0, 1));
  }

  // 현장·미화 직원 배지 = 직무(시공·미화 등). 직무가 비었으면 '현장'
  function fieldBadge(p) {
    if (p.access !== 'field') return '';
    return ' <span class="gw-badge gw-badge-field">' + esc(p.job_role || '현장') + '</span>';
  }

  // 인센티브(11-25 부장님) — 인사카드 인센티브 시작일이 오늘 이전이면. 시작일이 앞날이면 '인센티브 예정'
  function incentiveBadge(p) {
    var v = (p.incentive_from || '').slice(0, 10);
    if (!v || p.status === '퇴사') return '';
    var t = new Date(), today = t.getFullYear() + '-' + ('0' + (t.getMonth() + 1)).slice(-2) + '-' + ('0' + t.getDate()).slice(-2);
    return v <= today ? ' <span class="gw-badge gw-badge-incentive" title="인센티브 시작일 ' + esc(v) + '">인센티브</span>'
      : ' <span class="gw-badge gw-badge-incentive soon" title="인센티브 시작일 ' + esc(v) + '">인센티브 예정</span>';
  }

  function statusBadge(s) {
    var cls = s === '재직' ? 'gw-badge-active' : (s === '휴직' ? 'gw-badge-leave' : 'gw-badge-resigned');
    return '<span class="gw-badge ' + cls + '">' + esc(s) + '</span>';
  }

  // 직급·직책 — 두 값이 같은 글자면 한 번만(플렉스에서 '매니저'·'매니저'로 들어온 사람, 12-05 부장님). 데이터는 그대로
  function rankTitle(p) {
    var r = String(p.job_rank || '').trim(), t = String(p.job_title || '').trim();
    return t && t !== r ? [r, t].filter(Boolean) : (r ? [r] : []);
  }

  function org(p) {
    return [p.department].concat(rankTitle(p)).filter(Boolean).map(esc).join(' · ');
  }

  function dd(label, value, opts) {
    opts = opts || {};
    var empty = value == null || value === '';
    return '<div' + (opts.wide ? ' class="gw-dl-wide"' : '') + '><dt>' + esc(label) + '</dt>' +
      '<dd' + (empty ? ' class="empty"' : '') + (opts.id ? ' id="' + opts.id + '"' : '') + '>' +
      (empty ? '-' : (opts.html ? value : esc(value))) + '</dd></div>';
  }

  // ── 인사카드 ──────────────────────────────────────
  function renderCard(p) {
    state.current = p;
    var sr = document.getElementById('hrCardSr');
    if (sr) sr.textContent = (p.name || '') + ' 인사카드를 불러왔어요.';
    var dt = document.getElementById('hrDrawerTitle');   // 구성원 화면 오른쪽 창 제목 — 누구 카드인지
    if (dt) dt.textContent = (p.name ? p.name + ' ' : '') + '인사카드';
    var resigned = p.status === '퇴사';
    var h = '<div class="gw-card">';
    h += '<div class="gw-card-head"><div class="gw-avatar gw-avatar-lg" aria-hidden="true">' + initial(p.name) + '</div>' +
      '<div><h2 class="gw-card-name">' + esc(p.name) + ' ' + statusBadge(p.status) +
      fieldBadge(p) + incentiveBadge(p) + '</h2>' +
      '<div class="gw-card-org">' + (org(p) || '<span class="text-muted">소속 없음</span>') + '</div></div>';
    if (p.can_edit && CFG.mode !== 'me') {   // 수정은 구성원 화면에서(내 정보엔 수정 창이 없음)
      h += '<div class="gw-card-actions">' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" id="hrCertBtn" aria-expanded="false" aria-controls="hrCertPanel">' +
        '<i class="fas fa-file-signature me-1" aria-hidden="true"></i>증명서 발급</button>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" id="hrEditBtn">' +
        '<i class="fas fa-pen me-1" aria-hidden="true"></i>수정</button></div>';
    }
    h += '</div>';
    if (p.can_edit && CFG.mode !== 'me') h += '<div class="gw-cert" id="hrCertPanel" hidden></div>';
    h += tasksHtml(p);     // 입사·퇴사 할 일은 맨 위(11-20)
    h += myCertHtml(p);    // 내 정보: 증명서 신청(11-20)

    h += '<div class="gw-sec-title">근무</div><dl class="gw-dl">' +
      dd('입사일', p.hire_date) +
      dd('근속', tenure(p.hire_date, resigned ? (p.resign_date || p.last_work_date) : null)) +
      dd('그룹 입사일', p.group_hire_date) +
      dd('계약 형태', p.contract_type) +
      dd('직무', p.job_role) +
      (p.incentive_from ? dd('인센티브 시작일', p.incentive_from) : '') +
      '</dl>';

    var selfMode = CFG.mode === 'me' && p.can_self_edit;
    h += (selfMode
      ? '<div class="gw-sec-head"><div class="gw-sec-title">연락처</div>' + reqBtn(p, 'info', '수정') + '</div><div id="hrReq-info"></div>'
      : '<div class="gw-sec-title">연락처</div>') + '<dl class="gw-dl">' +
      dd('회사 메일', p.work_email) + dd('개인 메일', p.personal_email) + dd('전화', phone(p.phone)) +
      dd('주소', p.address, { wide: true }) + '</dl>';

    // 전체 보기 = 그 자리에서 * 만 풀림(다시 누르면 가림). 열람 기록은 남기지 않음(11-10 KiKO)
    var ssnHtml = p.has_ssn ? '<span class="gw-ssn-val">' + esc(p.ssn_masked) + '</span>' : '';
    if (p.has_ssn && p.can_reveal_ssn) {
      ssnHtml += '<button type="button" class="btn btn-sm btn-outline-secondary gw-ssn-btn" data-ssn-url="/api/hr/people/' + p.id + '/ssn" data-what="' + esc(p.name) + ' 주민등록번호" aria-label="' + esc(p.name) + ' 주민등록번호 전체 보기">전체 보기</button>';
    }
    h += '<div class="gw-sec-title">개인 정보</div><dl class="gw-dl">' +
      dd('성별', p.gender) + dd('생년월일', p.birth_date) +
      dd('주민등록번호', p.has_ssn ? ssnHtml : '', { html: true, id: 'hrSsnCell' }) + '</dl>';

    if (p.can_edit) {
      h += '<div class="gw-sec-title">그룹웨어</div><dl class="gw-dl">' +
        dd('로그인 메일', p.login_email) +
        dd('로그인 방식', ACCESS_LABEL[p.access] || ACCESS_LABEL.staff) +
        dd('슬랙 ID', p.slack_id) + '</dl>';
      if (p.access === 'field' && !resigned && CFG.mode !== 'me') {
        // 현장 직원 로그인 번호(11-15) — 번호를 만들어 직원 휴대폰 로그인 화면에 넣으면 그 휴대폰은 계속 로그인
        h += '<div class="gw-dev" id="hrDevices"><div class="gw-log">불러오는 중…</div></div>';
      }
    }

    if (resigned || p.resign_date) {
      h += '<div class="gw-sec-title">퇴사</div><dl class="gw-dl">' +
        dd('퇴사일', p.resign_date) + dd('마지막 근무일', p.last_work_date) +
        dd('퇴사 사유', p.resign_reason, { wide: true }) + '</dl>';
    }

    var appts = p.appointments || [];
    h += '<div class="gw-sec-title">발령 이력</div>';
    if (appts.length) {
      h += '<table class="gw-table gw-appt-table"><thead><tr><th>적용일</th><th>부서</th><th>직무</th><th>직급</th><th>직책</th><th>메모</th></tr></thead><tbody>';
      appts.forEach(function (a) {
        h += '<tr><td>' + esc(a.apply_date || '-') + '</td><td>' + esc(a.department || '') + '</td><td>' +
          esc(a.job_role || '') + '</td><td>' + esc(a.job_rank || '') + '</td><td>' + esc(a.job_title || '') +
          '</td><td>' + esc(a.memo || '') + '</td></tr>';
      });
      h += '</tbody></table>';
    } else {
      h += '<div class="gw-log">기록 없음</div>';
    }

    h += renderPrivate(p);

    if (p.can_edit && p.memo) {
      h += '<div class="gw-sec-title">메모</div><div style="white-space:pre-wrap">' + esc(p.memo) + '</div>';
    }

    if (p.access_log && p.access_log.length) {
      var labels = { edit: '수정', create: '추가', doc_upload: '서류 업로드', doc_delete: '서류 삭제', cert_issue: '증명서 발급', self_edit: '본인 수정' };
      h += '<details class="mt-3"><summary class="gw-log">수정 기록 ' + p.access_log.length + '건</summary><ul class="gw-log mt-1">';
      p.access_log.forEach(function (l) {
        h += '<li>' + esc(l.at) + ' · ' + esc(l.viewer_email) + ' · ' + esc(labels[l.action] || l.action) +
          (l.detail && l.action === 'edit' ? ' (' + esc(l.detail) + ')' : '') + '</li>';
      });
      h += '</ul></details>';
    }

    h += '</div>';
    cardEl.innerHTML = h;

    var editBtn = document.getElementById('hrEditBtn');
    if (editBtn) editBtn.addEventListener('click', function () { openEdit(p); });
    bindRequests(p);
    cardEl.querySelectorAll('[data-task-done]').forEach(function (b) {
      b.addEventListener('click', function () {
        b.disabled = true;
        api('/api/hr/tasks/' + b.getAttribute('data-task-done') + '/done', { method: 'POST' })
          .then(function () { return loadCard(p.id); })
          .catch(function (e) { b.disabled = false; window.alert(e.message); });
      });
    });
    var myCertBtn = document.getElementById('hrMyCertBtn');
    if (myCertBtn) myCertBtn.addEventListener('click', function () {
      var box = document.getElementById('hrMyCertForm');
      if (box.innerHTML) { box.innerHTML = ''; myCertBtn.setAttribute('aria-expanded', 'false'); return; }
      openMyCert(p, box, myCertBtn);
    });
    cardEl.querySelectorAll('[data-cert-cancel]').forEach(function (b) {
      b.addEventListener('click', function () {
        b.disabled = true;
        api('/api/hr/me/cert-request/' + b.getAttribute('data-cert-cancel') + '/cancel', { method: 'POST' })
          .then(function () { return loadCard(p.id); })
          .catch(function (x) { b.disabled = false; window.alert(x.message); });
      });
    });
    var certBtn = document.getElementById('hrCertBtn');
    if (certBtn) certBtn.addEventListener('click', function () { toggleCert(p, certBtn); });
    bindSsnToggles();
    bindPrivate(p);
    if (document.getElementById('hrDevices')) loadDevices(p);
  }

  function tasksHtml(p) {
    var h = '';
    // 입사·퇴사 할 일(11-20) — 경영지원·대표. 슬랙 DM 카드와 같은 일, 여기서 닫으면 슬랙도 닫힘
    var tasks = p.tasks || [];
    if (tasks.length && CFG.mode !== 'me') {
      h += '<div class="gw-sec-title">입사·퇴사 할 일</div><ul class="gw-tasks">';
      tasks.forEach(function (t) {
        var done = t.status === 'done';
        h += '<li class="gw-task' + (done ? ' done' : (/지남/.test(t.due_label || '') ? ' late' : '')) + '">' +
          '<div class="gw-task-main"><b>' + esc(t.title) + '</b> <span class="gw-task-due">' +
          (done ? '완료 · ' + esc(t.done_by || '') + ' · ' + esc((t.done_at || '').slice(0, 10)) : esc(t.due_label || '')) + '</span>' +
          (done ? '' : '<div class="gw-task-guide">' + esc(t.guide || '') + '</div>') + '</div>' +
          (done || !p.can_edit ? '' : '<button type="button" class="btn btn-sm btn-outline-primary" data-task-done="' + t.id + '" aria-label="' + esc(t.title) + ' 완료">완료</button>') +
          '</li>';
      });
      h += '</ul>';
    }
    return h;
  }

  // ── 내 정보 직접 고치기(11-20) — 연락처·비상연락망·서류 올리기는 본인이 바로(부장님: 본인 정보는 본인이) ──
  function reqBtn(p, kind, label) {
    return '<button type="button" class="btn btn-sm btn-outline-secondary" data-req-open="' + kind + '">' + label + '</button>';
  }
  function reqPost(url, body) {
    return api(url, { method: 'POST', body: body });
  }
  function openInfoForm(p, box, btn) {
    box.innerHTML = '<form class="gw-req-form" id="hrReqInfoForm">' +
      '<label>전화<input type="tel" class="form-control form-control-sm" name="phone" maxlength="20" value="' + esc(p.phone || '') + '"></label>' +
      '<label>개인 메일<input type="email" class="form-control form-control-sm" name="personal_email" maxlength="120" value="' + esc(p.personal_email || '') + '"></label>' +
      '<label class="gw-req-wide">주소<input type="text" class="form-control form-control-sm" name="address" maxlength="200" value="' + esc(p.address || '') + '"></label>' +
      '<div class="gw-req-btns"><button type="submit" class="btn btn-sm btn-primary">저장</button><button type="button" class="btn btn-sm btn-outline-secondary" data-req-close>닫기</button>' +
      '<span class="gw-form-error" role="alert"></span></div></form>';
    var f = box.querySelector('form');
    f.elements.phone.focus();
    f.querySelector('[data-req-close]').addEventListener('click', function () { box.innerHTML = ''; btn.focus(); });
    f.addEventListener('submit', function (e) {
      e.preventDefault();
      var err = f.querySelector('.gw-form-error'), sb = f.querySelector('button[type=submit]');
      sb.disabled = true; err.textContent = '';
      reqPost('/api/hr/me/contact', { phone: f.elements.phone.value, personal_email: f.elements.personal_email.value, address: f.elements.address.value })
        .then(function () { return loadCard(p.id); })
        .catch(function (x) { err.textContent = x.message; sb.disabled = false; });
    });
  }
  function famRow(x) {
    return '<div class="gw-req-fam"' + (x.id ? ' data-id="' + x.id + '"' : '') + '>' +
      '<input type="text" class="form-control form-control-sm" placeholder="이름" aria-label="이름" maxlength="30" value="' + esc(x.name || '') + '">' +
      '<input type="text" class="form-control form-control-sm" placeholder="관계 (예: 배우자)" aria-label="관계" maxlength="20" value="' + esc(x.relation || '') + '">' +
      '<input type="tel" class="form-control form-control-sm" placeholder="연락처" aria-label="연락처" maxlength="20" value="' + esc(x.phone || '') + '">' +
      '<button type="button" class="btn btn-sm btn-outline-danger" data-fam-del aria-label="이 줄 삭제">삭제</button></div>';
  }
  function openFamilyForm(p, box, btn) {
    var rows = (p.emergency || []).map(function (f) { return { id: f.id, name: f.name, relation: f.relation, phone: f.phone }; });
    if (!rows.length) rows.push({});
    box.innerHTML = '<form class="gw-req-form" id="hrReqFamForm"><div class="gw-req-fams">' + rows.map(famRow).join('') + '</div>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-fam-add>+ 사람 추가</button>' +
      '<div class="gw-req-btns"><button type="submit" class="btn btn-sm btn-primary">저장</button><button type="button" class="btn btn-sm btn-outline-secondary" data-req-close>닫기</button>' +
      '<span class="gw-form-error" role="alert"></span></div></form>';
    var f = box.querySelector('form'), list = f.querySelector('.gw-req-fams');
    function bindDel() {
      list.querySelectorAll('[data-fam-del]').forEach(function (b) { b.onclick = function () { b.parentElement.remove(); }; });
    }
    bindDel();
    list.querySelector('input').focus();
    f.querySelector('[data-fam-add]').addEventListener('click', function () {
      list.insertAdjacentHTML('beforeend', famRow({})); bindDel();
      list.lastElementChild.querySelector('input').focus();
    });
    f.querySelector('[data-req-close]').addEventListener('click', function () { box.innerHTML = ''; btn.focus(); });
    f.addEventListener('submit', function (e) {
      e.preventDefault();
      var err = f.querySelector('.gw-form-error'), sb = f.querySelector('button[type=submit]');
      var out = Array.prototype.map.call(list.querySelectorAll('.gw-req-fam'), function (r) {
        var i = r.querySelectorAll('input');
        var o = { name: i[0].value, relation: i[1].value, phone: i[2].value };
        if (r.getAttribute('data-id')) o.id = parseInt(r.getAttribute('data-id'), 10);
        return o;
      });
      sb.disabled = true; err.textContent = '';
      reqPost(CFG.mode === 'me' ? '/api/hr/me/emergency' : '/api/hr/people/' + p.id + '/emergency', { rows: out })
        .then(function () { return loadCard(p.id); })
        .catch(function (x) { cardErr(err, x.message, p, '비상연락망 저장'); sb.disabled = false; });
    });
  }
  function bindRequests(p) {
    cardEl.querySelectorAll('[data-req-open]').forEach(function (b) {
      b.addEventListener('click', function () {
        var kind = b.getAttribute('data-req-open'), box = document.getElementById('hrReq-' + kind);
        if (!box) return;
        if (box.innerHTML) { box.innerHTML = ''; return; }
        (kind === 'info' ? openInfoForm : openFamilyForm)(p, box, b);
      });
    });
  }

  // ── 내 정보: 증명서 신청(11-20) — 슬랙 [📜 증명서 신청]과 같은 장부·카드 ──
  var CERT_ST = { pending: 'gw-badge-wait', issued: 'gw-badge-active', rejected: 'gw-badge-reject', cancelled: '' };
  function myCertHtml(p) {
    if (CFG.mode !== 'me' || !p.cert_options) return '';
    var list = (p.cert_requests || []).slice(0, 5);
    var h = '<div class="gw-sec-head"><div class="gw-sec-title">증명서</div>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" id="hrMyCertBtn" aria-expanded="false" aria-controls="hrMyCertForm">' +
      '<i class="fas fa-file-signature me-1" aria-hidden="true"></i>증명서 신청</button></div><div id="hrMyCertForm"></div>';
    if (list.length) {
      h += '<ul class="gw-tasks">' + list.map(function (r) {
        return '<li class="gw-task' + (r.status === 'cancelled' ? ' done' : '') + '"><div class="gw-task-main"><b>' + esc(r.ctype) + '</b> ' +
          '<span class="gw-badge ' + (CERT_ST[r.status] || '') + '">' + esc(r.status_label) + '</span>' +
          '<div class="gw-task-guide">' + esc(r.company) + ' · ' + esc(r.purpose) + ' · ' + esc((r.created_at || '').slice(0, 10)) +
          (r.status === 'issued' ? ' — 슬랙 DM과 아래 서류에서 받을 수 있어요' : '') +
          (r.status === 'rejected' && r.note ? '<div class="text-danger">반려 사유: ' + esc(r.note) + '</div>' : '') + '</div></div>' +
          (r.status === 'pending' ? '<button type="button" class="btn btn-sm btn-outline-secondary" data-cert-cancel="' + r.id + '">신청 취소</button>' : '') +
          '</li>';
      }).join('') + '</ul>';
    } else {
      h += '<div class="gw-log">재직·경력증명서를 신청하면 경영지원이 발급해 슬랙 DM으로 보내 드려요.</div>';
    }
    return h;
  }
  function opt(list, sel) {
    return list.map(function (x) {
      var v = typeof x === 'object' ? x.key : x, t = typeof x === 'object' ? x.name : x;
      return '<option value="' + esc(v) + '"' + (v === sel ? ' selected' : '') + '>' + esc(t) + '</option>';
    }).join('');
  }
  function openMyCert(p, box, btn) {
    var o = p.cert_options, resigned = p.status === '퇴사';
    box.innerHTML = '<form class="gw-req-form gw-cert-req" id="hrMyCert">' +
      '<label>발급 회사<select class="form-select form-select-sm" name="company" required><option value="">고르기</option>' + opt(o.companies, '') + '</select></label>' +
      '<label>종류<select class="form-select form-select-sm" name="ctype">' + opt(o.types, resigned ? '경력증명서' : '재직증명서') + '</select></label>' +
      '<label>용도<select class="form-select form-select-sm" name="purpose">' + opt(o.purposes, o.purposes[0]) + '</select></label>' +
      '<label><span>제출처 <span class="text-muted">(선택 · 기타면 용도를 적어 주세요)</span></span><input type="text" class="form-control form-control-sm" name="dest" maxlength="60" placeholder="예: ○○은행 대출, 비자 신청"></label>' +
      '<label>주민등록번호 표기<select class="form-select form-select-sm" name="ssn">' + opt(o.ssn, o.ssn[0]) + '</select></label>' +
      '<label>받는 방법<select class="form-select form-select-sm" name="receive">' + opt(o.receive, o.receive[0]) + '</select></label>' +
      '<label><span>부수 <span class="text-muted">(원본일 때)</span></span><input type="number" class="form-control form-control-sm" name="copies" min="1" max="10" placeholder="1"></label>' +
      '<label><span>필요한 날 <span class="text-muted">(선택)</span></span><input type="date" class="form-control form-control-sm" name="need_by"></label>' +
      '<label class="gw-req-wide"><span>메모 <span class="text-muted">(선택)</span></span><input type="text" class="form-control form-control-sm" name="memo" maxlength="500" placeholder="예: 영문 필요, 입사일을 그룹 입사일로"></label>' +
      '<div class="gw-req-btns"><button type="submit" class="btn btn-sm btn-primary">신청</button>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" data-req-close>닫기</button>' +
      '<span class="gw-form-error" role="alert"></span></div></form>';
    btn.setAttribute('aria-expanded', 'true');
    var f = box.querySelector('form');
    f.elements.company.focus();
    f.querySelector('[data-req-close]').addEventListener('click', function () {
      box.innerHTML = ''; btn.setAttribute('aria-expanded', 'false'); btn.focus();
    });
    f.addEventListener('submit', function (e) {
      e.preventDefault();
      var err = f.querySelector('.gw-form-error'), sb = f.querySelector('button[type=submit]');
      if (!f.elements.company.value) { err.textContent = '발급 회사를 골라 주세요.'; f.elements.company.focus(); return; }
      var body = {};
      ['company', 'ctype', 'purpose', 'dest', 'ssn', 'receive', 'copies', 'need_by', 'memo'].forEach(function (k) { body[k] = f.elements[k].value; });
      sb.disabled = true; err.textContent = '';
      api('/api/hr/me/cert-request', { method: 'POST', body: body })
        .then(function (j) {
          // 저장은 됐는데 경영지원 카드가 한 장도 안 간 경우 — 모른 채 기다리지 않게 바로 알림(11-24 조용한 실패 점검)
          var warn = j && j.notified === false
            ? (j.warning || '신청은 저장했는데 경영지원에 알림이 안 갔어요. 경영지원에 직접 말해 주세요.') : '';
          if (warn) window.alert(warn);     // 카드 다시 불러오기가 실패해도 안내는 보이게 먼저
          return loadCard(p.id).then(function () {
            var sr = document.getElementById('hrCardSr');
            if (sr) sr.textContent = warn || '증명서를 신청했어요. 경영지원이 발급하면 슬랙 DM으로 보내 드려요.';
            var b2 = document.getElementById('hrMyCertBtn');
            if (b2) b2.focus();
          });
        })
        .catch(function (x) { err.textContent = x.message; sb.disabled = false; });
    });
  }

  // ── 서류 올리기 창(11-20) — 종류 + 파일 끌어 놓기/고르기 + [올리기] ──
  var DOC_MAX = 8 * 1024 * 1024;
  function bindDocUpload(p) {
    var btn = document.getElementById('hrDocUpBtn');
    if (!btn) return;
    var self = !(p.can_edit && CFG.mode !== 'me');
    var types = self ? (p.self_doc_types || []) : (p.doc_types || []);
    btn.addEventListener('click', function () {
      var box = document.getElementById('hrDocUp');
      if (box.innerHTML) { box.innerHTML = ''; btn.setAttribute('aria-expanded', 'false'); return; }
      btn.setAttribute('aria-expanded', 'true');
      box.innerHTML = '<form class="gw-req-form gw-doc-up" id="hrDocUpForm">' +
        '<label>서류 종류<select class="form-select form-select-sm" name="doc_type">' +
        types.map(function (t) { return '<option>' + esc(t) + '</option>'; }).join('') + '</select></label>' +
        '<label class="gw-drop" id="hrDrop"><input type="file" name="file" class="gw-drop-input" aria-describedby="hrDropHint">' +
        '<i class="fas fa-cloud-arrow-up" aria-hidden="true"></i>' +
        '<span class="gw-drop-text" id="hrDropText">파일을 여기로 끌어 놓거나 눌러서 고르세요</span>' +
        '<span class="gw-drop-hint" id="hrDropHint">PDF·사진·한글·워드·엑셀 · 8MB까지</span></label>' +
        (self ? '<p class="gw-req-wide gw-log mb-0">올리면 바로 서류 목록에 들어가요. 잘못 올렸으면 경영지원에 지워 달라고 해 주세요.</p>' : '') +
        '<div class="gw-req-btns"><button type="submit" class="btn btn-sm btn-primary">올리기</button>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-up-close>닫기</button>' +
        '<span class="gw-form-error" role="alert"></span></div></form>';
      var f = box.querySelector('form'), drop = box.querySelector('#hrDrop'), input = f.elements.file;
      var text = box.querySelector('#hrDropText'), err = f.querySelector('.gw-form-error');
      function picked() {
        var file = input.files[0];
        drop.classList.toggle('has-file', !!file);
        text.textContent = file ? file.name + ' (' + kb(file.size) + ')' : '파일을 여기로 끌어 놓거나 눌러서 고르세요';
        err.textContent = file && file.size > DOC_MAX ? '8MB까지 올릴 수 있어요.' : '';
      }
      input.addEventListener('change', picked);
      ['dragenter', 'dragover'].forEach(function (ev) {
        drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); });
      });
      ['dragleave', 'drop'].forEach(function (ev) {
        drop.addEventListener(ev, function () { drop.classList.remove('over'); });
      });
      drop.addEventListener('drop', function (e) {
        e.preventDefault();
        if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
          input.files = e.dataTransfer.files;
          picked();
        }
      });
      f.querySelector('[data-up-close]').addEventListener('click', function () {
        box.innerHTML = ''; btn.setAttribute('aria-expanded', 'false'); btn.focus();
      });
      f.elements.doc_type.focus();
      f.addEventListener('submit', function (e) {
        e.preventDefault();
        var file = input.files[0];
        if (!file) { err.textContent = '올릴 파일을 골라 주세요.'; return; }
        if (file.size > DOC_MAX) { err.textContent = '8MB까지 올릴 수 있어요.'; return; }
        var sb = f.querySelector('button[type=submit]');
        sb.disabled = true; err.textContent = '';
        var url = self ? '/api/hr/me/documents' : '/api/hr/people/' + p.id + '/documents';
        fetch(url, { method: 'POST', body: new FormData(f), credentials: 'same-origin' })
          .then(function (r) { return jsonOrEnd(r).then(function (j) { if (!r.ok || j.success === false) throw new Error(j.message || '올리지 못했어요.'); return j; }); })
          .then(function () {
            return loadCard(p.id).then(function () {
              var sr = document.getElementById('hrCardSr');
              if (sr) sr.textContent = '서류를 올렸어요: ' + file.name;
              var b2 = document.getElementById('hrDocUpBtn');
              if (b2) b2.focus();
            });
          })
          .catch(function (x) { cardErr(err, x.message, p, '서류 올리기'); sb.disabled = false; });
      });
    });
  }

  // ── 증명서 바로 발급(11-20) — 인사카드 관리자. 퇴직자·창구 요청용(직원 신청은 슬랙 전자결재 [📜 증명서 신청]) ──
  var CERT_PURPOSES = ['금융기관 제출', '관공서 제출', '회사·학교 제출', '기타'];
  function toggleCert(p, btn) {
    var panel = document.getElementById('hrCertPanel');
    if (!panel) return;
    if (!panel.hidden) { panel.hidden = true; btn.setAttribute('aria-expanded', 'false'); return; }
    var resigned = p.status === '퇴사';
    var groupDiff = p.group_hire_date && p.group_hire_date !== p.hire_date;
    panel.innerHTML =
      '<div class="gw-cert-title">증명서 발급 <span class="text-muted">직인이 찍힌 PDF를 만들고 아래 서류에도 남겨요</span></div>' +
      '<div class="gw-cert-grid">' +
      '<label>발급 회사<select class="form-select form-select-sm" id="hrCertCompany">' +
      '<option value="">고르기</option><option value="itg">(주)아이티글로벌</option><option value="group">(주)아이티글로벌그룹</option></select></label>' +
      '<label>종류<select class="form-select form-select-sm" id="hrCertType">' +
      (resigned ? '' : '<option>재직증명서</option>') + '<option>경력증명서</option></select></label>' +
      '<label>용도<select class="form-select form-select-sm" id="hrCertPurpose">' +
      CERT_PURPOSES.map(function (x) { return '<option>' + x + '</option>'; }).join('') + '</select></label>' +
      '<label class="gw-cert-wide"><span>제출처 <span class="text-muted">(선택)</span></span><input type="text" class="form-control form-control-sm" id="hrCertDest" maxlength="60" placeholder="예: ○○은행 대출, ○○구청"></label>' +
      '</div>' +
      '<label class="gw-cert-check"><input type="checkbox" id="hrCertSsn"' + (p.has_ssn ? '' : ' disabled') + '> 주민등록번호 전체 넣기' +
      (p.has_ssn ? '' : ' <span class="text-muted">(인사카드에 없음)</span>') + '</label>' +
      (groupDiff ? '<label class="gw-cert-check"><input type="checkbox" id="hrCertGroup"> 재직 기간을 그룹 입사일(' + esc(p.group_hire_date) + ')부터</label>' : '') +
      '<div class="gw-cert-actions"><button type="button" class="btn btn-sm btn-primary" id="hrCertGo">PDF 만들기</button>' +
      '<button type="button" class="btn btn-sm btn-outline-secondary" id="hrCertClose">닫기</button></div>' +
      '<div class="gw-cert-msg" id="hrCertMsg" role="status"></div>';
    panel.hidden = false;
    btn.setAttribute('aria-expanded', 'true');
    document.getElementById('hrCertCompany').focus();
    document.getElementById('hrCertClose').addEventListener('click', function () {
      panel.hidden = true; btn.setAttribute('aria-expanded', 'false'); btn.focus();
    });
    document.getElementById('hrCertGo').addEventListener('click', function () {
      var go = this, msg = document.getElementById('hrCertMsg');
      var dest = document.getElementById('hrCertDest').value.trim();
      var pv = document.getElementById('hrCertPurpose').value;
      // '기타'에 적은 내용이 있으면 그 내용만(11-20) — certificates.purpose_text 와 같게
      var purpose = (pv === '기타' && dest) ? dest : pv + (dest ? ' (' + dest + ')' : '');
      var g = document.getElementById('hrCertGroup');
      var company = document.getElementById('hrCertCompany').value;
      if (!company) {
        msg.className = 'gw-cert-msg text-danger';
        msg.textContent = '발급 회사를 골라 주세요.';
        document.getElementById('hrCertCompany').focus();
        return;
      }
      go.disabled = true;
      msg.className = 'gw-cert-msg';
      msg.textContent = '만드는 중…';
      fetch('/api/hr/people/' + p.id + '/certificate', {
        method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ company: company, ctype: document.getElementById('hrCertType').value, purpose: purpose,
                               ssn: document.getElementById('hrCertSsn').checked, group_date: !!(g && g.checked) })
      }).then(function (r) {
        if (!r.ok) return jsonOrEnd(r).then(function (j) { throw new Error(j.message || ('발급하지 못했어요 (' + r.status + ')')); });
        if (r.redirected) throw new Error(SESSION_ENDED);   // 로그인 화면을 PDF 로 받지 않게
        var no = r.headers.get('X-Doc-No') || '';
        var cd = r.headers.get('Content-Disposition') || '';
        var m = /filename\*=UTF-8''([^;]+)/i.exec(cd);
        var name = m ? decodeURIComponent(m[1]) : '증명서.pdf';
        return r.blob().then(function (b) {
          var a = document.createElement('a');
          a.href = URL.createObjectURL(b); a.download = name;
          document.body.appendChild(a); a.click(); a.remove();
          setTimeout(function () { URL.revokeObjectURL(a.href); }, 10000);
          return no;
        });
      }).then(function (no) {
        return loadCard(p.id).then(function () {
          var again = document.getElementById('hrCertBtn');
          if (again) again.focus();
          var sr = document.getElementById('hrCardSr');
          if (sr) sr.textContent = '증명서를 발급했어요. 발급번호 ' + no + ', 아래 서류에 남겼어요.';
        });
      }).catch(function (e) {
        go.disabled = false;
        msg.className = 'gw-cert-msg text-danger';
        cardErr(msg, e.message, p, '증명서 발급');
      });
    });
  }

  // 창을 JS 로 열면 닫힌 뒤 포커스가 여는 단추로 돌아가지 않음(부트스트랩은 data-bs 로 열 때만) → 직접 되돌림
  function returnFocusOnHide(modalEl) {
    var opener = document.activeElement;
    modalEl.addEventListener('hidden.bs.modal', function h() {
      modalEl.removeEventListener('hidden.bs.modal', h);
      if (opener && opener.focus && document.contains(opener)) opener.focus();
    });
  }

  // ── 현장 직원 로그인 번호 ─────────────────────────────
  var codeTimer = null;

  function renderDevices(p, j, code) {
    var box = document.getElementById('hrDevices');
    if (!box || !state.current || state.current.id !== p.id) return;
    var h = '<div class="gw-dev-head"><strong>로그인된 휴대폰</strong>' +
      '<button type="button" class="btn btn-sm btn-primary" id="hrDevCodeBtn"><i class="fas fa-mobile-alt me-1" aria-hidden="true"></i>로그인 번호 만들기</button></div>';
    if (code) {
      // 11-20: 7일·한 번만 — 미리 만들어 슬랙 DM 이나 1:1 로 전달(단톡방 X: 번호를 알면 그 직원으로 로그인)
      var until = (code.expires_at || '').slice(5, 10).replace('-', '/');
      h += '<div class="visually-hidden" role="status" id="hrDevSr">로그인 번호 ' + esc(code.code.split('').join(' ')) + ' 을 만들었어요.</div>' +
        '<div class="gw-dev-code"><div class="gw-dev-code-num" id="hrDevNum">' + esc(code.code.replace(/(\d{4})(\d{4})/, '$1 $2')) + '</div>' +
        '<div class="gw-dev-code-help" id="hrDevHelp">' + esc(p.name) + ' 님 휴대폰 로그인 화면의 <strong>「번호로 로그인」</strong>에 넣는 번호예요. ' +
        '<strong>' + esc(until) + '까지</strong> 한 번만 쓸 수 있어요. 이 화면을 닫으면 번호를 다시 볼 수 없어요.' +
        '<div class="gw-dev-code-act">' + (j.has_slack ? '<button type="button" class="btn btn-sm btn-primary" id="hrDevDm">슬랙 DM으로 보내기</button>' : '') +
        '<button type="button" class="btn btn-sm btn-outline-secondary" id="hrDevCopy">번호 복사</button>' +
        '<span class="gw-dev-code-msg" id="hrDevMsg" role="status"></span></div>' +
        '<div class="gw-log">단톡방에는 올리지 마세요. 번호를 아는 사람은 그 직원으로 로그인할 수 있어요.</div></div></div>';
    } else if (j.pending) {
      h += '<div class="gw-log mb-1">아직 안 쓴 번호가 있어요 (' + esc((j.pending.expires_at || '').slice(5, 10).replace('-', '/')) +
        '까지). 번호를 잃어버렸으면 새로 만들면 예전 번호는 없어져요.</div>';
    }
    var list = j.devices || [];
    if (list.length) {
      h += '<ul class="gw-dev-list">' + list.map(function (d) {
        return '<li><div><strong>' + esc(d.label || '기기') + '</strong><div class="gw-log">등록 ' + esc((d.created_at || '').slice(0, 10)) +
          ' · 마지막 사용 ' + esc((d.last_used_at || '').slice(0, 16)) + '</div></div>' +
          '<button type="button" class="btn btn-sm btn-outline-danger" data-dev-revoke="' + d.id + '">로그아웃</button></li>';
      }).join('') + '</ul>';
    } else {
      h += '<div class="gw-log">아직 로그인된 휴대폰이 없어요.</div>';
    }
    h += '<div class="gw-log mt-1">한 번 로그인한 휴대폰은 계속 열려요. ' + (j.idle_days || 90) + '일 동안 안 쓰거나 퇴사·로그인 방식 변경이 있으면, 또는 여기나 그 휴대폰에서 로그아웃하면 끝나요.</div>';
    box.innerHTML = h;

    document.getElementById('hrDevCodeBtn').addEventListener('click', function () {
      var b = this;
      b.disabled = true;
      api('/api/hr/people/' + p.id + '/device-code', { method: 'POST' }).then(function (c) {
        renderDevices(p, j, c);
        bindCodeActions(p, c);
      }).catch(function (e) { b.disabled = false; window.alert(e.message); });
    });
    box.querySelectorAll('[data-dev-revoke]').forEach(function (b) {
      b.addEventListener('click', function () {
        if (!window.confirm('이 휴대폰을 로그아웃할까요? 다시 쓰려면 새 번호로 로그인해야 해요.')) return;
        b.disabled = true;
        api('/api/hr/people/' + p.id + '/devices/' + b.getAttribute('data-dev-revoke') + '/revoke', { method: 'POST' })
          .then(function (r) { j.devices = r.devices; renderDevices(p, j, null); })
          .catch(function (e) { b.disabled = false; window.alert(e.message); });
      });
    });
  }

  function bindCodeActions(p, c) {
    var msg = document.getElementById('hrDevMsg');
    var dm = document.getElementById('hrDevDm');
    if (dm) dm.addEventListener('click', function () {
      dm.disabled = true;
      api('/api/hr/people/' + p.id + '/device-code/dm', { method: 'POST', body: { code: c.code } })
        .then(function () { msg.textContent = p.name + ' 님 슬랙 DM으로 보냈어요.'; })
        .catch(function (e) { dm.disabled = false; msg.textContent = e.message; });
    });
    var cp = document.getElementById('hrDevCopy');
    if (cp) cp.addEventListener('click', function () {
      var t = c.code.replace(/(\d{4})(\d{4})/, '$1 $2');
      (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject())
        .then(function () { msg.textContent = '번호를 복사했어요.'; })
        .catch(function () { msg.textContent = '복사가 안 돼요. 번호를 직접 적어 주세요.'; });
    });
  }

  function loadDevices(p) {
    api('/api/hr/people/' + p.id + '/devices').then(function (j) {
      if (!j.can_register) { var b = document.getElementById('hrDevices'); if (b) b.remove(); return; }
      renderDevices(p, j, null);
    }).catch(function (e) {
      var b = document.getElementById('hrDevices');
      if (b) b.innerHTML = '<div class="gw-log">' + esc(e.message) + '</div>';
    });
  }

  // ── 경력·학력·비상연락망·서류(본인·인사카드 관리자만 서버가 보내 줌) ─────────────
  function period2(a, b) {
    if (!a && !b) return '';
    return esc(a || '') + ' ~ ' + esc(b || '');
  }

  function table(head, rows) {
    return '<div class="gw-table-wrap"><table class="gw-table gw-appt-table"><thead><tr>' +
      head.map(function (x) { return '<th>' + esc(x) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      rows.join('') + '</tbody></table></div>';
  }

  function kb(n) {
    if (!n) return '';
    return n >= 1048576 ? (Math.round(n / 104857.6) / 10) + 'MB' : Math.max(1, Math.round(n / 1024)) + 'KB';
  }

  function renderPrivate(p) {
    if (!p.careers && !p.documents) return '';
    var h = '';
    if (p.careers && p.careers.length) {
      h += '<div class="gw-sec-title">경력</div>' + table(['회사', '부서', '직무', '직급', '계약', '기간'],
        p.careers.map(function (c) {
          return '<tr><td>' + esc(c.company) + '</td><td>' + esc(c.department) + '</td><td>' + esc(c.job_role) +
            '</td><td>' + esc(c.job_rank) + '</td><td>' + esc(c.contract_type) + '</td><td>' + period2(c.begin_date, c.end_date) + '</td></tr>';
        }));
    }
    if (p.educations && p.educations.length) {
      h += '<div class="gw-sec-title">학력</div>' + table(['학교', '전공', '구분', '졸업', '기간'],
        p.educations.map(function (e) {
          return '<tr><td>' + esc(e.school) + '</td><td>' + esc(e.major) + '</td><td>' + esc(e.level) +
            '</td><td>' + esc(e.graduate_type) + '</td><td>' + period2(e.begin_date, e.end_date) + '</td></tr>';
        }));
    }
    // 비상연락망과 가족 정보는 따로(11-20 부장님). 플렉스는 '가족 정보' 하나뿐이라 연락처 있는 가족을 비상연락망으로 옮겼다.
    // 비상연락망 = 본인(내 정보)·경영지원(인사카드)이 고침. 가족 정보 = 플렉스에서 옮긴 그대로 보기만(공제는 연말정산에서 따로).
    var canEm = (CFG.mode === 'me' && p.can_self_edit) || (p.can_edit && CFG.mode !== 'me');
    var em = p.emergency || [];
    if (em.length || canEm) {
      h += (canEm ? '<div class="gw-sec-head"><div class="gw-sec-title">비상연락망</div>' + reqBtn(p, 'family', em.length ? '수정' : '등록') + '</div><div id="hrReq-family"></div>'
                  : '<div class="gw-sec-title">비상연락망</div>');
      h += em.length
        ? '<p class="text-muted small mb-2">급할 때 연락할 사람이에요.</p>' + table(['이름', '관계', '연락처'], em.map(function (f) {
            return '<tr><td>' + esc(f.name) + '</td><td>' + esc(f.relation) + '</td><td>' + esc(phone(f.phone)) + '</td></tr>';
          }))
        : '<div class="gw-log">등록된 비상연락망이 없어요.' + (CFG.mode === 'me' ? ' 급할 때 연락할 사람을 알려 주세요.' : '') + '</div>';
    }
    if (p.families && p.families.length) {
      var famSsn = p.families.some(function (f) { return f.has_ssn; });
      h += '<div class="gw-sec-title">가족 정보</div>' +
        '<p class="text-muted small mb-2">플렉스에서 옮긴 가족 정보예요. 연말정산 부양가족 공제는 1월 연말정산 화면에서 따로 받아요.</p>' +
        table(['이름', '관계', '연락처'].concat(famSsn ? ['주민등록번호'] : []),
        p.families.map(function (f) {
          var ssn = f.has_ssn ? '<span class="gw-ssn-val">' + esc(f.ssn_masked) + '</span>' + (p.can_reveal_ssn ? ' <button type="button" class="btn btn-sm btn-outline-secondary gw-ssn-btn" data-ssn-url="/api/hr/families/' + f.id + '/ssn" data-what="' + esc(f.name) + ' 주민등록번호" aria-label="' + esc(f.name) + ' 주민등록번호 전체 보기">전체 보기</button>' : '') : '';
          return '<tr><td>' + esc(f.name) + '</td><td>' + esc(f.relation) + '</td><td>' + esc(phone(f.phone)) + '</td>' +
            (famSsn ? '<td data-fam-cell="' + f.id + '">' + ssn + '</td>' : '') + '</tr>';
        }));
    }
    var docs = p.documents || [];
    // 서류 올리기(11-20 다시) — 머리 [서류 올리기] → 종류 고르기 + 파일 끌어 놓기/고르기. 관리자는 인사카드 화면, 본인은 내 정보
    var upMode = (p.can_edit && CFG.mode !== 'me') ? 'admin' : (CFG.mode === 'me' && p.self_doc_types ? 'self' : '');
    if (docs.length || upMode) {
      h += upMode
        ? '<div class="gw-sec-head"><div class="gw-sec-title">서류</div><button type="button" class="btn btn-sm btn-outline-secondary" id="hrDocUpBtn" aria-expanded="false" aria-controls="hrDocUp">' +
          '<i class="fas fa-upload me-1" aria-hidden="true"></i>서류 올리기</button></div><div id="hrDocUp"></div>'
        : '<div class="gw-sec-title">서류</div>';
      if (docs.length) {
        h += table(['종류', '파일', '크기', '올린 날', ''], docs.map(function (d) {
          return '<tr><td>' + esc(d.doc_type || '기타') + '</td><td class="gw-doc-name">' + esc(d.file_name) + '</td><td>' + kb(d.size) +
            '</td><td>' + (d.uploaded_by === 'flex-import' ? '<span class="text-muted">플렉스에서 옮김</span>' : esc((d.created_at || '').slice(0, 10))) +
            '</td><td class="gw-doc-act">' +
            '<a class="btn btn-sm btn-outline-secondary" href="/api/hr/documents/' + d.id + '?view=1" target="_blank" rel="noopener" aria-label="' + esc(d.file_name) + ' 보기">보기</a> ' +
            '<a class="btn btn-sm btn-outline-secondary" href="/api/hr/documents/' + d.id + '" aria-label="' + esc(d.file_name) + ' 다운로드">다운로드</a>' +
            (p.can_edit && CFG.mode !== 'me' ? ' <button type="button" class="btn btn-sm btn-outline-danger" data-doc-del="' + d.id + '" aria-label="' + esc(d.file_name) + ' 삭제">삭제</button>' : '') +
            '</td></tr>';
        }));
      } else {
        h += '<div class="gw-log">올린 서류가 없어요.</div>';
      }
    }
    return h;
  }

  function bindPrivate(p) {
    cardEl.querySelectorAll('[data-doc-del]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        if (!window.confirm('이 서류를 지울까요? 지우면 되돌릴 수 없어요.')) return;
        api('/api/hr/documents/' + btn.getAttribute('data-doc-del'), { method: 'DELETE' })
          .then(function () { loadCard(p.id); })
          .catch(function (e) { window.alert(e.message); });
      });
    });
    bindDocUpload(p);
  }

  // 구성원 화면: 그 사이 창을 닫았거나 다른 사람을 열었으면 늦게 온 답은 버린다(닫은 창에 그리거나 다른 사람 카드를 덮지 않게)
  // 카드 안 작업(서류 올리기·증명서 발급·비상연락망 저장)이 실패했는데 그 사이 창을 닫아 오류 칸이 화면에 없으면 알림 창으로 알린다
  function cardErr(el, msg, p, what) {
    if (el && document.contains(el)) { el.textContent = msg; return; }
    window.alert((p && p.name ? p.name + ' 님 ' : '') + what + ' 실패: ' + msg);
  }

  function stale(id) {
    return CFG.mode === 'people' && state.selectedId !== id;
  }

  function loadCard(id) {
    // 창을 닫았거나 다른 사람을 연 뒤에 끝난 작업(서류 올리기·증명서 등)이 지금 카드를 '불러오는 중…'으로 지우지 않게 먼저 확인
    if (stale(id)) return Promise.resolve();
    cardEl.innerHTML = '<div class="gw-empty">불러오는 중…</div>';
    return api('/api/hr/people/' + id).then(function (j) {
      if (stale(id)) return;
      renderCard(j.person);
    }).catch(function (e) {
      if (stale(id)) return;
      cardEl.innerHTML = '<div class="gw-empty">' + esc(e.message) + '</div>';
    });
  }

  // 주민등록번호 전체 보기 ↔ 숨기기 — 본인·가족 공용. 한 번 받은 번호는 이 화면에서만 기억
  function bindSsnToggles() {
    cardEl.querySelectorAll('[data-ssn-url]').forEach(function (btn) {
      var val = btn.parentElement.querySelector('.gw-ssn-val');
      if (!val) return;
      var masked = val.textContent, full = null;
      btn.addEventListener('click', function () {
        var what = btn.getAttribute('data-what') || '주민등록번호';
        if (btn.getAttribute('aria-pressed') === 'true') {
          val.textContent = masked;
          btn.textContent = '전체 보기';
          btn.setAttribute('aria-label', what + ' 전체 보기');
          btn.setAttribute('aria-pressed', 'false');
          return;
        }
        function show() {
          val.textContent = full;
          btn.textContent = '숨기기';
          btn.setAttribute('aria-label', what + ' 숨기기');
          btn.setAttribute('aria-pressed', 'true');
        }
        if (full) { show(); return; }
        btn.disabled = true;
        api(btn.getAttribute('data-ssn-url'), { method: 'POST' }).then(function (j) {
          full = j.ssn;
          btn.disabled = false;
          show();
        }).catch(function (e) { btn.disabled = false; window.alert(e.message); });
      });
    });
  }

  // ── 구성원 표 ──────────────────────────────────────
  var rowsEl = document.getElementById('hrRows');
  var countEl = document.getElementById('hrCount');
  var STATUS_ORDER = ['재직', '휴직', '퇴사'];

  function none() {
    return '<span class="gw-hp-none">-</span>';   // 빈 값은 인사카드와 같은 '-'(임의로 채우지 않음)
  }

  function digits(v) {
    return String(v || '').replace(/\D/g, '');
  }

  function matches(p) {
    if (state.dept && (p.department || '') !== state.dept) return false;
    if (state.status && p.status !== state.status) return false;
    var q = state.query.trim().toLowerCase();
    if (!q) return true;
    var text = [p.name, p.department, p.job_role, p.job_rank, p.job_title, p.work_email, phone(p.phone)].join(' ').toLowerCase();
    if (text.indexOf(q) !== -1) return true;
    var qd = digits(q);     // 010-1234 처럼 줄표를 넣든 빼든 찾게
    return qd.length >= 3 && qd.length === q.replace(/[\s-]/g, '').length && digits(p.phone).indexOf(qd) !== -1;
  }

  function sorted(rows) {
    if (!state.sort) return rows;   // 기본 = 서버 순서(재직 → 휴직 → 퇴사, 입사일 순)
    var k = state.sort, dir = state.sortDir;
    return rows.slice().sort(function (a, b) {
      var x = a[k] || '', y = b[k] || '';
      if (!x !== !y) return x ? -1 : 1;   // 빈 값은 방향과 상관없이 맨 아래
      return String(x).localeCompare(String(y), 'ko') * dir;
    });
  }

  function renderStats() {
    var box = document.getElementById('hrStats');
    if (!box) return;
    var n = {};
    state.people.forEach(function (p) { n[p.status] = (n[p.status] || 0) + 1; });
    var tiles = [['', '전체', state.people.length]].concat(STATUS_ORDER.filter(function (s) {
      return s !== '퇴사' || state.showResigned;
    }).map(function (s) { return [s, s, n[s] || 0]; }));
    box.innerHTML = tiles.map(function (t) {
      var on = state.status === t[0];
      return '<button type="button" class="gw-stat gw-ck-stat' + (on ? ' active' : '') + '" data-st="' + esc(t[0]) +
        '" aria-pressed="' + on + '"><span class="k">' + esc(t[1]) + '</span><span class="v">' + t[2] + '<small>명</small></span></button>';
    }).join('');
  }

  function renderDepts() {
    var sel = document.getElementById('hrDept');
    if (!sel) return;
    var seen = {}, list = [];
    state.people.forEach(function (p) {
      var d = p.department || '';
      if (d && !seen[d]) { seen[d] = true; list.push(d); }
    });
    list.sort(function (a, b) { return a.localeCompare(b, 'ko'); });
    if (state.dept && !seen[state.dept]) state.dept = '';   // 고른 부서가 명단에서 사라졌으면 풀기
    sel.innerHTML = '<option value="">부서 전체</option>' + list.map(function (d) {
      return '<option value="' + esc(d) + '"' + (d === state.dept ? ' selected' : '') + '>' + esc(d) + '</option>';
    }).join('');
    sel.classList.toggle('on', !!state.dept);
  }

  function renderList() {
    if (!rowsEl) return;
    if (state.loadError) {   // 못 불러온 것을 '구성원 없음'으로 그리지 않는다 — 찾기·정렬을 눌러도 오류가 남게
      countEl.textContent = '';
      rowsEl.innerHTML = '<tr><td colspan="6" class="gw-empty" role="alert">' + esc(state.loadError) +
        ' <button type="button" class="btn btn-sm btn-outline-secondary ms-2" id="hrRetry">다시 불러오기</button></td></tr>';
      return;
    }
    var rows = sorted(state.people.filter(matches));
    var filtered = !!(state.query.trim() || state.dept || state.status);
    countEl.textContent = filtered ? state.people.length + '명 중 ' + rows.length + '명' : rows.length + '명';
    document.getElementById('hrFilters').classList.toggle('has-active-filters', filtered);
    document.querySelectorAll('.gw-hp-table th[data-sort]').forEach(function (th) {
      var on = th.getAttribute('data-sort') === state.sort;
      if (on) th.setAttribute('aria-sort', state.sortDir === 1 ? 'ascending' : 'descending');
      else th.removeAttribute('aria-sort');
    });
    // 다시 그려도 키보드 포커스가 같은 사람 줄에 남게
    var ae = document.activeElement;
    var focusId = ae && rowsEl.contains(ae) && ae.getAttribute('data-id');
    rowsEl.innerHTML = rows.map(function (p) {
      var resigned = p.status === '퇴사';
      var rank = rankTitle(p).map(esc).join(' · ');
      var hireSub = resigned ? (p.resign_date ? '퇴사 ' + p.resign_date : '') : tenure(p.hire_date, null);
      var tel = phone(p.phone);
      var contact = [tel ? '<span class="gw-hp-tel">' + esc(tel) + '</span>' : '',
                     p.work_email ? '<span class="gw-hp-sub">' + esc(p.work_email) + '</span>' : ''].join('');
      return '<tr data-id="' + p.id + '"' + (resigned ? ' class="resigned"' : '') +
        (p.id === state.selectedId ? ' aria-current="true"' : '') + '>' +
        '<td><button type="button" class="gw-hp-name" data-id="' + p.id + '" aria-haspopup="dialog" aria-label="' +
        esc(p.name) + ' 인사카드 열기">' + esc(p.name) + '</button>' +
        (resigned ? '' : fieldBadge(p)) + incentiveBadge(p) + '</td>' +
        '<td>' + (p.department ? esc(p.department) : none()) + '</td>' +
        '<td>' + (rank || none()) + '</td>' +
        '<td class="gw-hp-date">' + (p.hire_date ? esc(p.hire_date) : none()) +
        (hireSub ? '<span class="gw-hp-sub">' + esc(hireSub) + '</span>' : '') + '</td>' +
        '<td class="gw-hp-contact">' + (contact || none()) + '</td>' +
        '<td>' + statusBadge(p.status) + '</td></tr>';
    }).join('') || '<tr><td colspan="6" class="gw-empty">' +
      (filtered ? '조건에 맞는 구성원이 없어요. 찾는 말이나 거르기를 바꿔 보세요.'
                : '등록된 구성원이 없어요. [구성원 추가]를 눌러 등록해 주세요.') + '</td></tr>';
    if (focusId) {
      var back = rowsEl.querySelector('.gw-hp-name[data-id="' + focusId + '"]');
      if (back) back.focus({ preventScroll: true });
    }
  }

  function renderAll() {
    renderStats();
    renderDepts();
    renderList();
  }

  // ── 오른쪽 창(인사카드) ─────────────────────────────
  function openDrawer() {
    if (!drawerEl.hidden) return;
    drawerEl.hidden = false;
    document.body.classList.add('gw-drawer-open');
    document.getElementById('hrDrawerTitle').focus();
  }

  function closeDrawer() {
    if (!drawerEl || drawerEl.hidden) return;
    var id = state.selectedId;
    drawerEl.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    state.selectedId = null;     // 늦게 오는 카드 답은 stale() 이 버린다
    state.current = null;
    cardEl.innerHTML = '';       // 닫힌 창에 남의 인사 정보를 남겨 두지 않음
    try { history.replaceState(null, '', location.pathname + location.search); } catch (e) { /* 무시 */ }
    renderList();
    // 그 사람 줄이 표에 없으면(퇴사 처리 뒤, #번호 링크로 연 경우) 포커스가 사라지지 않게 찾기 칸으로
    var back = (id && rowsEl.querySelector('.gw-hp-name[data-id="' + id + '"]')) || document.getElementById('hrSearch');
    if (back) back.focus();
    document.getElementById('hrDrawerTitle').textContent = '인사카드';
  }

  function select(id) {
    state.selectedId = id;
    renderList();
    try { history.replaceState(null, '', '#' + id); } catch (e) { /* 무시 */ }
    openDrawer();
    return loadCard(id);
  }

  // keepId = 방금 저장한 사람(명단에서 빠졌어도 — 예: 퇴사 처리 — 저장된 카드를 보여 줌). 없으면 주소의 #번호(슬랙 알림 링크)
  var listSeq = 0;
  function loadList(keepId) {
    var seq = ++listSeq, resigned = state.showResigned;
    return api('/api/hr/people' + (resigned ? '?resigned=1' : '')).then(function (j) {
      if (seq !== listSeq) return;   // 스위치를 연달아 눌렀을 때 늦게 온 앞 답은 버림(스위치와 명단이 어긋나지 않게)
      state.loadError = '';
      state.people = j.people || [];
      state.loadedResigned = resigned;
      if (!resigned && state.status === '퇴사') state.status = '';
      renderAll();
      var want = keepId || parseInt((location.hash || '').slice(1), 10);
      if (want) select(want);
    }).catch(function (e) {
      if (seq !== listSeq) return;
      // 스위치만 바꾸다 실패했으면 스위치를 되돌리고 보던 명단은 그대로 둔다(켜진 스위치 + 퇴사자 없는 명단이 되지 않게)
      var sw = document.getElementById('hrShowResigned');
      if (state.people.length && state.loadedResigned !== resigned) {
        state.showResigned = state.loadedResigned;
        if (sw) sw.checked = state.showResigned;
        window.alert('명단을 다시 불러오지 못했어요: ' + e.message);
      } else {
        state.loadError = e.message || '명단을 불러오지 못했어요.';
        renderList();
      }
      // 저장 뒤 다시 불러오기가 실패해도 열린 창의 카드는 새로 받는다(저장 전 값이 남아 안 된 것처럼 보이지 않게)
      if (keepId) select(keepId);
    });
  }

  // ── 수정·추가 창 ───────────────────────────────────
  var modalEl = document.getElementById('hrEditModal');
  var formEl = document.getElementById('hrEditForm');
  var errEl = document.getElementById('hrEditError');
  var editingId = null;
  var FIELDS = ['name', 'status', 'contract_type', 'hire_date', 'group_hire_date', 'department', 'job_role',
    'job_rank', 'job_title', 'work_email', 'personal_email', 'phone', 'address', 'gender', 'birth_date',
    'login_email', 'access', 'slack_id', 'resign_date', 'last_work_date', 'resign_reason', 'memo', 'incentive_from'];

  // 수정 창의 로그인 방식 문구를 카드와 같게(템플릿이 옛 문구여도 맞춰짐)
  if (formEl && formEl.elements.access) {
    Array.prototype.forEach.call(formEl.elements.access.options, function (o) {
      if (o.value === 'staff') o.textContent = ACCESS_LABEL.staff;
      if (o.value === 'field') o.textContent = '로그인 번호·슬랙 휴가 앱 링크 (현장·미화)';
    });
    var accLabel = formEl.querySelector('label[for="f_access"]');
    if (accLabel) accLabel.textContent = '로그인 방식';
    var hint = formEl.elements.login_email && formEl.elements.login_email.parentNode.querySelector('.form-text');
    if (hint) hint.textContent = '회사 구글 계정으로 들어오는 메일이에요. 현장·미화 직원(로그인 번호·슬랙 링크)은 비워 둬도 돼요.';
  }

  function modal() {
    return window.bootstrap ? window.bootstrap.Modal.getOrCreateInstance(modalEl) : null;
  }

  var dirty = false;

  function openEdit(p) {
    if (!formEl) return;
    editingId = p ? p.id : null;
    dirty = false;
    document.getElementById('hrEditTitle').textContent = p ? p.name + ' 인사카드 수정' : '구성원 추가';
    FIELDS.forEach(function (k) {
      var el = formEl.elements[k];
      if (!el) return;
      var v = p ? p[k] : '';
      if (!p && k === 'status') v = '재직';
      if (!p && k === 'access') v = 'staff';
      el.value = v == null ? '' : v;
    });
    formEl.elements.ssn.value = '';
    formEl.elements.ssn.placeholder = p && p.has_ssn ? '저장됨 — 바꿀 때만 입력' : '숫자 13자리';
    errEl.textContent = '';
    fieldErr(formEl.elements.name, '');
    fieldErr(formEl.elements.ssn, '');
    var m = modal();
    if (m) { returnFocusOnHide(modalEl); m.show(); }
  }

  // 칸 오류는 그 칸 바로 아래 — 창 맨 아래에만 나와 어느 칸인지 찾아야 했음
  function fieldErr(input, msg) {
    var id = input.id + '_err';
    var box = document.getElementById(id);
    if (!box) {
      box = document.createElement('div');
      box.id = id;
      box.className = 'gw-form-error gw-field-err';
      input.parentNode.appendChild(box);
    }
    box.textContent = msg || '';
    if (msg) {
      input.setAttribute('aria-invalid', 'true');
      input.setAttribute('aria-describedby', id);
      input.focus();
    } else {
      input.removeAttribute('aria-invalid');
      input.removeAttribute('aria-describedby');
    }
  }

  if (formEl) {
    ['name', 'ssn'].forEach(function (k) {
      var el = formEl.elements[k];
      if (el) el.addEventListener('input', function () { if (el.getAttribute('aria-invalid')) fieldErr(el, ''); });
    });
    formEl.addEventListener('submit', function (e) {
      e.preventDefault();
      errEl.textContent = '';
      fieldErr(formEl.elements.name, '');
      fieldErr(formEl.elements.ssn, '');
      var body = {};
      FIELDS.forEach(function (k) { if (formEl.elements[k]) body[k] = formEl.elements[k].value; });
      if (!body.name.trim()) { fieldErr(formEl.elements.name, '이름을 입력하세요.'); return; }
      var ssn = formEl.elements.ssn.value.trim();
      if (ssn) {
        if (ssn.replace(/\D/g, '').length !== 13) { fieldErr(formEl.elements.ssn, '주민등록번호는 숫자 13자리여야 합니다.'); return; }
        body.ssn = ssn;
      }
      var saveBtn = document.getElementById('hrEditSave');
      saveBtn.disabled = true;
      saveBtn.textContent = '저장하는 중…';
      var req = editingId
        ? api('/api/hr/people/' + editingId, { method: 'PUT', body: body })
        : api('/api/hr/people', { method: 'POST', body: body });
      req.then(function (j) {
        var m = modal();
        dirty = false;   // 저장했으니 닫기 확인 없이
        if (m) m.hide();
        state.selectedId = j.person.id;
        return loadList(j.person.id);
      }).catch(function (err) {
        errEl.textContent = err.message;
      }).then(function () { saveBtn.disabled = false; saveBtn.textContent = '저장'; });
    });
    formEl.elements.ssn.addEventListener('input', function () { errEl.textContent = ''; });
    // 고친 내용이 있는데 닫으면 확인 — 실수로 닫아 입력한 걸 잃지 않게
    formEl.addEventListener('input', function () { dirty = true; });
    formEl.addEventListener('change', function () { dirty = true; });
    modalEl.addEventListener('hide.bs.modal', function (e) {
      if (dirty && !window.confirm('저장하지 않은 내용이 있어요.\n닫으면 고친 것이 사라져요. 닫을까요?')) { e.preventDefault(); return; }
      dirty = false;
    });
  }

  // ── 시작 ───────────────────────────────────────────
  if (CFG.mode === 'me' && CFG.personId) {
    loadCard(CFG.personId);
    return;
  }

  if (peopleReady) {
    rowsEl.addEventListener('click', function (e) {
      if (e.target.closest('#hrRetry')) { state.loadError = ''; rowsEl.innerHTML = '<tr><td colspan="6" class="gw-empty">불러오는 중…</td></tr>'; loadList(); return; }
      var tr = e.target.closest('tr[data-id]');
      if (!tr) return;
      // 그 줄의 전화·메일을 끌어서 고르는 중이면 열지 않음. 이름 버튼은 언제나 연다(다른 곳에 남은 선택 때문에 안 열리지 않게)
      var sel = window.getSelection && window.getSelection();
      if (!e.target.closest('button') && sel && !sel.isCollapsed && tr.contains(sel.anchorNode)) return;
      select(parseInt(tr.getAttribute('data-id'), 10));
    });
    document.getElementById('hrStats').addEventListener('click', function (e) {
      var b = e.target.closest('[data-st]');
      if (!b) return;
      state.status = b.getAttribute('data-st');
      renderStats();
      renderList();
    });
    document.querySelector('.gw-hp-table thead').addEventListener('click', function (e) {
      var b = e.target.closest('.gw-hp-sort');
      if (!b) return;
      var k = b.parentNode.getAttribute('data-sort');
      // 누를 때마다 오름 → 내림 → 기본 순서
      if (state.sort !== k) { state.sort = k; state.sortDir = 1; }
      else if (state.sortDir === 1) state.sortDir = -1;
      else { state.sort = ''; state.sortDir = 1; }
      renderList();
    });
    document.getElementById('hrDept').addEventListener('change', function (e) {
      state.dept = e.target.value;
      e.target.classList.toggle('on', !!state.dept);
      renderList();
    });
    document.getElementById('hrSearch').addEventListener('input', function (e) {
      state.query = e.target.value;
      renderList();
    });
    document.getElementById('hrReset').addEventListener('click', function () {
      state.query = ''; state.dept = ''; state.status = '';
      document.getElementById('hrSearch').value = '';
      renderAll();
    });
    document.getElementById('hrShowResigned').addEventListener('change', function (e) {
      state.showResigned = e.target.checked;
      loadList();
    });
    drawerEl.addEventListener('click', function (e) {
      if (e.target.closest('[data-close]')) closeDrawer();
    });
    document.addEventListener('keydown', function (e) {
      // 수정 창(부트스트랩)이 위에 떠 있으면 그 창이 Esc·Tab 을 맡는다
      if (drawerEl.hidden || document.body.classList.contains('modal-open')) return;
      if (e.key === 'Escape') { closeDrawer(); return; }
      if (e.key !== 'Tab') return;   // 창 안에서만 돈다
      var els = Array.prototype.filter.call(
        drawerEl.querySelectorAll('button, a[href], input, select, textarea, summary, [tabindex]:not([tabindex="-1"])'),
        function (x) { return !x.disabled && x.offsetParent !== null; });
      if (!els.length) { e.preventDefault(); return; }
      var first = els[0], last = els[els.length - 1], cur = document.activeElement;
      if (els.indexOf(cur) === -1) { e.preventDefault(); (e.shiftKey ? last : first).focus(); }
      else if (e.shiftKey && cur === first) { e.preventDefault(); last.focus(); }
      else if (!e.shiftKey && cur === last) { e.preventDefault(); first.focus(); }
    });
    // 화면을 연 채로 주소의 #번호만 바뀐 경우(슬랙 알림 링크를 같은 탭에서 엶)
    window.addEventListener('hashchange', function () {
      var id = parseInt((location.hash || '').slice(1), 10);
      if (id && id !== state.selectedId && !document.body.classList.contains('modal-open')) select(id);
    });
    var addBtn = document.getElementById('hrAddBtn');
    if (addBtn) addBtn.addEventListener('click', function () { openEdit(null); });
    loadList();
  }
})();
