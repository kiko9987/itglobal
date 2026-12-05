/* 그룹웨어 입찰 공고 (2026-11-18) — 나라장터 공고 목록 + 검토 표시.
   서버에서 온 글자는 모두 esc() 로만 넣는다. 링크는 나라장터(g2b.go.kr) 주소만 그대로 쓴다. */
(function () {
  'use strict';

  var WD = ['일', '월', '화', '수', '목', '금', '토'];
  var MARKS = [['', '표시 없음'], ['review', '검토 중'], ['join', '참여'], ['skip', '안 함']];
  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function safeUrl(u) {   // 나라장터·K-apt 주소만 링크로
    return /^https:\/\/((www|nuri)\.)?(g2b|k-apt)\.go\.kr\//.test(String(u || '')) ? u : '';
  }
  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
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
          throw new Error((j && j.message) || (method === 'GET'
            ? '불러오지 못했어요. 잠시 뒤 새로 고쳐 주세요. (오류 ' + r.status + ')'
            : '저장하지 못했어요. 잠시 뒤 다시 해 주세요. (오류 ' + r.status + ')'));
        }
        return j;
      });
    });
  }
  function won(n) {
    n = Number(n) || 0;
    if (!n) return '-';
    if (n < 1000) return '비공개';   // 발주처가 1원 등으로 넣은 금액 비공개 공고(11-19 동원대학)
    if (n >= 100000000) {
      var eok = Math.floor(n / 100000000), man = Math.floor((n % 100000000) / 10000);
      return eok + '억' + (man ? ' ' + man.toLocaleString('ko-KR') + '만' : '') + ' 원';
    }
    return Math.floor(n / 10000).toLocaleString('ko-KR') + '만 원';
  }
  function when(s) {
    if (!s) return '-';
    var d = new Date(s.replace(' ', 'T'));
    if (isNaN(d)) return s;
    return (d.getMonth() + 1) + '/' + d.getDate() + '(' + WD[d.getDay()] + ') ' + s.slice(11, 16);
  }
  function soon(s) {   // 48시간 안에 마감
    var d = new Date(String(s || '').replace(' ', 'T'));
    return !isNaN(d) && d - new Date() < 48 * 3600 * 1000 && d > new Date();
  }


  var state = { tab: 'eligible', q: '', closed: false, seq: 0, items: {}, open: '', anim: false,
    rows: [], area: '', src: '', showSkip: false, folded: {}, enabled: true, off: [] };
  // 제외 규칙(12-05) — 끈 규칙만 기억한다(새로 생긴 규칙은 기본으로 켜짐). 그룹웨어 다른 화면처럼 이 브라우저에
  var PREF_KEY = 'gw.bids';
  try {
    var savedPref = JSON.parse(localStorage.getItem(PREF_KEY) || '{}');
    if (Array.isArray(savedPref.off)) state.off = savedPref.off.filter(function (c) { return typeof c === 'string'; });
  } catch (e) { /* 저장값이 깨졌으면 기본값(모두 켬) */ }
  function savePref() { try { localStorage.setItem(PREF_KEY, JSON.stringify({ off: state.off })); } catch (e) { /* 저장 못 해도 이번엔 동작 */ } }
  function offQs() { return 'off=' + encodeURIComponent(state.off.join(',')); }
  // 입찰 일정 [입찰 공고에서 열기](12-05) — ?no=공고번호(&tab=blocked·&closed=1). 첫 불러오기 뒤 그 줄을 펼치고 주소에서는 뺀다
  var deep = (function () {
    try {
      var u = new URL(location.href), no = (u.searchParams.get('no') || '').slice(0, 40);
      if (!no) return '';
      if (u.searchParams.get('tab') === 'blocked') state.tab = 'blocked';
      if (u.searchParams.get('closed') === '1') state.closed = true;
      ['no', 'tab', 'closed'].forEach(function (k) { u.searchParams.delete(k); });
      if (history.replaceState) history.replaceState({}, '', u);
      return no;
    } catch (e) { return ''; }
  })();
  function ruleOf(it, code) { return (it.rules || []).filter(function (x) { return x.code === code; })[0]; }

  // ── 마감일 묶음(11-20 부장님: 쭉 나열되면 보기 힘듦) ──
  function dayStart(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function groupOf(it) {
    var d = new Date(String(it.close_at || '').replace(' ', 'T'));
    if (isNaN(d)) return { key: 'z', label: '마감 일시 없음' };
    if (d < new Date()) return { key: '0', label: '마감 지남' };
    var today = dayStart(new Date());
    var days = Math.round((dayStart(d) - today) / 86400000);
    if (days === 0) return { key: '1', label: '오늘 마감' };
    if (days === 1) return { key: '2', label: '내일 마감' };
    if (days <= 7) {   // 일주일 안은 날짜별(금요일에 '다음 주' 하나로 묶으면 24건이 몰림)
      var ymd = d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate();
      return { key: '3' + ymd, label: (d.getMonth() + 1) + '/' + d.getDate() + '(' + WD[d.getDay()] + ') 마감' };
    }
    return { key: '5', label: '그 이후' };
  }
  function render() {
    var all = state.rows;
    var skipped = all.filter(function (it) { return it.mark === 'skip'; }).length;
    var rows = all.filter(function (it) {
      return (!state.area || it.area === state.area) && (!state.src || (it.source || '나라장터') === state.src) &&
        (state.showSkip || it.mark !== 'skip');
    });
    $('bdSkipCnt').textContent = skipped ? '(' + skipped + ')' : '';
    $('bdCount').textContent = rows.length === all.length ? rows.length + '건' : rows.length + '건 / 전체 ' + all.length + '건';
    if (!rows.length) {
      $('bdRows').innerHTML = '<tr><td colspan="6" class="gw-empty">' + (!state.enabled ? '나라장터 연결 키가 서버에 없어요.'
        : all.length ? '고른 조건에 맞는 공고가 없어요.'
        : (state.status || {}).all_failed ? '지난번 모으기가 실패해서 공고를 못 받았어요. 다음 모으기 때 다시 받아요.'   // 11-24 — '공고 없음'과 구분
        : state.tab === 'eligible' ? '지금 들어갈 수 있는 마감 전 공고가 없어요.' : '입찰 불가능한 마감 전 공고가 없어요.') + '</td></tr>';
      return;
    }
    var groups = [], byKey = {};
    rows.forEach(function (it) {
      var g = groupOf(it);
      if (!byKey[g.key]) { byKey[g.key] = { key: g.key, label: g.label, items: [] }; groups.push(byKey[g.key]); }
      byKey[g.key].items.push(it);
    });
    groups.sort(function (a, b) { return a.key < b.key ? -1 : 1; });
    $('bdRows').innerHTML = groups.map(function (g) {
      var folded = !!state.folded[g.key];
      return '<tr class="gw-bd-grp' + (g.key === '1' || g.key === '2' ? ' urgent' : '') + '"><td colspan="6">' +
        '<button type="button" class="gw-bd-grp-btn" data-grp="' + g.key + '" aria-expanded="' + (folded ? 'false' : 'true') + '">' +
        '<i class="fas fa-chevron-' + (folded ? 'right' : 'down') + ' me-2" aria-hidden="true"></i>' + esc(g.label) +
        ' <b>' + g.items.length + '건</b></button></td></tr>' +
        (folded ? '' : g.items.map(row).join(''));
    }).join('');
    if (state.open) {   // 표시를 바꿔 다시 그려도 펼친 줄은 그대로(애니메이션 없이)
      var tr = $('bdRows').querySelector('tr.gw-bd-row[data-no="' + CSS.escape(state.open) + '"]');
      if (tr) openDetail(tr, false);
    }
  }

  function row(it) {
    var sel = '<select class="gw-chip-select gw-bd-mark" data-no="' + esc(it.bid_no) + '" aria-label="' + esc(it.title) + ' 표시">' +
      MARKS.map(function (m) {
        return '<option value="' + m[0] + '"' + (m[0] === it.mark ? ' selected' : '') + '>' + m[1] + '</option>';
      }).join('') + '</select>' +
      (it.mark ? '<div class="gw-bd-by">' + esc(it.mark_by) + ' · ' + esc(when(it.mark_at)) + '</div>' : '');
    var close = '<span class="' + (it.closed ? 'gw-bd-closed-t' : (soon(it.close_at) ? 'gw-bd-soon' : '')) + '">' +
      esc(when(it.close_at)) + '</span>' + (it.closed ? '<div class="gw-bd-sub">마감</div>' : '');
    var title = '<div class="gw-bd-title">' + (it.is_new ? '<span class="gw-badge gw-badge-new">New</span> ' : '') +
      esc(it.title) + '</div><div class="gw-bd-sub">' +
      '<span class="gw-bd-src ' + ({ '누리장터': 'nuri', '공동주택': 'apt' }[it.source] || 'g2b') + '">' + esc(it.source || '나라장터') + '</span>' +
      esc(it.demand_org || it.org) +
      (it.contact ? ' · 담당 ' + esc(it.contact) : '') + '</div>';
    var bAt = (it.detail || {}).briefing_at;   // 현장설명회 — 놓치면 못 들어가는 공고가 있어 줄에서 바로 보이게
    if (bAt) {
      title += '<div class="gw-bd-brief ' + (past(bAt) ? 'gone' : (soon(bAt) ? 'soon' : '')) + '">' +
        '<i class="fas fa-person-chalkboard me-1" aria-hidden="true"></i>현장설명회 ' + esc(when(bAt)) +
        (past(bAt) ? ' (지남)' : '') + '</div>';
    }
    var nuri = it.source === '누리장터';   // 자격·지역이 공고서에만 → '전국·면허 제한 없음'으로 보이면 오해
    var apt = it.source === '공동주택';
    var cond = '<div>' + (apt ? esc(it.site_region || '지역 미상') + ' 아파트' : nuri ? '지역·면허: 공고서 참조'
      : it.nationwide ? '<span class="gw-badge gw-badge-nation">전국</span> 지역 제한 없음'
      : esc((it.regions || []).join(', '))) + '</div><div class="gw-bd-sub">' +
      (apt ? '자격: K-apt 공고 참조' : nuri ? '누리장터 민간 공고' : esc((it.licenses || []).join(' 또는 ') || '면허 제한 없음')) + '</div>' +
      (it.category !== 'eligible' && it.reason ? '<div class="gw-bd-miss">' + esc(it.reason) + '</div>' : '') +
      // 공고문을 못 읽은 공고는 신용등급 같은 공고문 조건을 아직 안 따진 것 — 통과한 것처럼 보이지 않게(12-04)
      (it.category === 'eligible' && (it.rules || []).length   // 끈 제외 규칙에 걸린 공고 — 이유를 한 줄로
        ? '<div class="gw-bd-sub">' + it.rules.map(function (x) {
            return '<span class="gw-badge gw-badge-wait" title="' + esc(x.why) + '">' + esc(x.label) + '</span>';
          }).join(' ') + '</div>' : '') +
      (it.category === 'eligible' && UNREAD[it.notice_state]
        ? '<div class="gw-bd-sub"><span class="gw-badge gw-badge-wait">' +
          (it.notice_state === 'check' ? checkWhat(it).join('·') + ' 확인 필요' : '공고문 확인 전') + '</span></div>' : '');
    var open = state.open === it.bid_no;
    return '<tr class="gw-bd-row' + (it.mark === 'skip' ? ' gw-bd-skip' : '') + (open ? ' gw-bd-open' : '') +
      '" data-no="' + esc(it.bid_no) + '" tabindex="0" aria-expanded="' + (open ? 'true' : 'false') +
      '" title="눌러서 자세히 보기">' +
      '<td class="gw-bd-close">' + close + '</td>' +
      '<td>' + title + '</td>' +
      '<td class="gw-bd-nw">' + esc(it.award_method || it.contract_method) + '</td>' +
      '<td class="num gw-bd-nw">' + esc(won(it.price)) + '</td>' +
      '<td>' + cond + '</td>' +
      '<td>' + sel + '</td></tr>';
  }

  // 공고문 조건을 아직 못 본 까닭(서버 notice_state) — 줄 배지 설명·펼친 '확인할 것'에 같이 쓴다
  //   check = 공고문은 읽었지만 사람이 봐야 할 조건이 있음(읽음 ≠ 판정함) — 신용등급 기준을 판정 못 했거나(12-04)
  //           시공·설치 실적이 참가 조건(12-05, 민간 실적으로 될 수도 있어 자동으로 막지 않음)
  var UNREAD = { pending: '공고문을 아직 읽지 않았어요.', fail: '공고문을 읽지 못했어요.', none: '첨부에서 공고문을 찾지 못했어요.',
    check: '공고문의 등급 기준을 자동으로 판정하지 못했어요.' };
  function checkWhat(it) {
    var n = it.notice || {}, out = [];
    if (n.credit === 'check') out.push('신용등급');
    if (n.perf === 'check') out.push('실적 조건');
    return out.length ? out : ['신용등급'];
  }
  function perfFlag(it) {
    return ((it.notice || {}).flags || []).filter(function (f) { return f.key === 'perf_req'; })[0];
  }
  function unreadWhy(it) { return (it.files || []).length ? UNREAD[it.notice_state] : '첨부파일이 없어요.'; }

  // ── 펼친 상세 — 나라장터 공고 상세처럼 표로, 맨 위엔 우리가 판단할 것만 먼저 ──
  function full(s) { return s ? esc(when(s)) : ''; }
  function past(s) { var d = new Date(String(s || '').replace(' ', 'T')); return !isNaN(d) && d < new Date(); }
  function chk(ok, label, text) {   // ok: true=됨, false=안 됨, null=주의, 'info'=알아 둘 것
    var cls = ok === 'info' ? 'info' : ok === true ? 'ok' : ok === false ? 'no' : 'warn';
    var ic = { ok: 'fa-circle-check', no: 'fa-circle-xmark', warn: 'fa-circle-exclamation', info: 'fa-circle-info' }[cls];
    return '<li class="gw-bd-chk ' + cls + '"><i class="fas ' + ic + '" aria-hidden="true"></i>' +
      '<span class="gw-bd-chk-l">' + esc(label) + '</span><span class="gw-bd-chk-t">' + text + '</span></li>';
  }
  function blank(html) {   // 글자만 남겼을 때 비었거나 '-' 뿐이면 빈 칸
    var t = String(html == null ? '' : html).replace(/<[^>]*>/g, '').replace(/\s+/g, '');
    return !t || t === '-';
  }
  // 나라장터처럼 [항목|값|항목|값]. 빈 칸은 숨긴다(11-20 — 누리장터·공동주택은 없는 항목이 많아 '-'투성이였음):
  //   둘 다 비면 줄째 빼고, 한쪽만 비면 남은 쪽이 끝까지
  function tr2(l1, v1, l2, v2) {
    var e1 = blank(v1), e2 = !l2 || blank(v2);
    if (e1 && e2) return '';
    if (e1) { l1 = l2; v1 = v2; l2 = ''; }
    else if (e2) l2 = '';
    return '<tr><th scope="row">' + esc(l1) + '</th><td' + (l2 ? '' : ' colspan="3"') + '>' + v1 + '</td>' +
      (l2 ? '<th scope="row">' + esc(l2) + '</th><td>' + v2 + '</td>' : '') + '</tr>';
  }
  function sect(title, rows) {
    if (!rows) return '';   // 묶음 전체가 비면 제목도 뺀다
    return '<h3 class="gw-bd-sec">' + esc(title) + '</h3><table class="gw-bd-kv">' +
      '<colgroup><col class="k"><col><col class="k"><col></colgroup>' + rows + '</table>';
  }
  // ── 공고문에서 찾은 조건(11-20) — 첨부 공고문을 서버가 읽어 둔 것. 판정은 사람이, 원문 줄을 함께 ──
  function noticeBlock(it) {
    if (it.source && it.source !== '나라장터') return '';
    if (!(it.files || []).length) {
      return it.category === 'eligible'
        ? '<h3 class="gw-bd-sec">공고문에서 찾은 조건</h3><p class="gw-bd-ntc-msg">첨부파일이 없어 공고문 조건을 확인하지 못했어요. 나라장터에서 공고문을 확인하세요.</p>' : '';
    }
    var n = it.notice;
    var btn = function (label) {
      return '<button type="button" class="btn btn-sm btn-outline-secondary gw-bd-ntc-read" data-no="' + esc(it.bid_no) + '">' +
        '<i class="fas fa-file-lines me-1" aria-hidden="true"></i>' + esc(label) + '</button>';
    };
    var head = '<h3 class="gw-bd-sec">공고문에서 찾은 조건</h3>';
    if (!n) {
      return head + '<p class="gw-bd-ntc-msg">아직 공고문을 읽지 않았어요. 입찰 가능한 공고는 모을 때 자동으로 읽어요. ' + btn('지금 읽기') + '</p>';
    }
    if (n.status !== 'ok') {
      return head + '<p class="gw-bd-ntc-msg">' + esc(n.message || '공고문을 읽지 못했어요.') + ' ' + btn('다시 읽기') + '</p>';
    }
    var flags = (n.flags || []).map(function (f) {
      var ok = f.level === 'info' ? 'info' : null;
      var extra = '';
      if (f.key === 'credit' && f.ok === false) { ok = false; extra = ' — 우리 등급(' + esc((it.ours || {}).grade) + ')으로는 안 돼요'; }
      if (f.key === 'credit' && f.ok === true) { ok = true; extra = ' — 우리 등급(' + esc((it.ours || {}).grade) + ')으로 돼요'; }
      if (f.key === 'perf_req' && f.ok === false) { ok = false; extra = ' — 납품 실적이 없어 참가할 수 없어요'; }
      return chk(ok, f.label, '<b>' + esc(f.line) + '</b>' + extra);
    }).join('');
    var raw = (n.sections || []).map(function (s) {
      return '<details class="gw-bd-ntc-raw"><summary>' + esc(s.title) + ' 원문</summary><div>' +
        s.lines.map(function (l) { return '<p>' + esc(l) + '</p>'; }).join('') + '</div></details>';
    }).join('');
    return head +
      (flags ? '<ul class="gw-bd-chks gw-bd-ntc-flags" aria-label="공고문에서 찾은 조건">' + flags + '</ul>'
        : '<p class="gw-bd-ntc-msg">확약서·실적·신용등급·직접생산 같은 눈에 띄는 조건 문구는 없었어요.</p>') +
      raw + '<p class="gw-bd-sub gw-bd-ntc-src">' + esc(n.file_name) + ' 에서 ' + esc(when(n.read_at)) + '에 읽음 · 공고문 원본이 기준이에요 ' +
      (n.reread_error ? '<span role="status">· 다시 읽지 못해 전에 읽은 내용을 보여 드려요(' + esc(n.reread_error) + ') </span>' : '') +
      btn('다시 읽기') + '</p>';   // 잘못 읽어 막힌 공고를 화면에서 다시 읽을 수 있게(12-04)
  }
  function detail(it) {
    var d = it.detail || {};
    var has = Object.keys(d).length > 0;
    var lic = (it.licenses || []).join(' 또는 ');
    var held = (state.held || []).join(', ');
    // 1) 확인할 것
    var rg = esc((it.regions || []).join(', '));
    var checks = it.region_ok ? chk(true, '참가 지역', rg + ' — 김포 업체 참가 가능')
      : it.nationwide ? chk(true, '참가 지역', '<b>지역 제한 없음(전국 공고)</b> — 어느 지역 업체나 들어와서 경쟁이 셀 수 있어요')
      : chk(false, '참가 지역', '<b>' + rg + '</b> — 김포 업체는 참가할 수 없어요');
    checks += it.license_ok
      ? chk(true, '면허', esc(lic || '제한 없음') + (lic ? ' — 보유' : ''))
      : chk(false, '면허', '<b>' + esc(it.missing || '우리 면허로 안 됨') + (it.missing ? ' 없음' : '') + '</b> — ' + esc(lic) +
          (lic.indexOf('+') > -1 ? ' 모두 있어야 해요' : ''));
    if (it.source === '누리장터' || it.source === '공동주택') checks = '';   // 지역·면허는 아래 '참가 자격' 한 줄로
    var pf = perfFlag(it), dr = ruleOf(it, 'delivery_record');
    checks += it.hard_reason ? chk(false, '참가 조건', esc(it.hard_reason))
      // 누리장터는 아래 「공고문에서 찾은 조건」 단락이 없어 '아래 원문'을 가리키지 않는다
      : dr ? chk(false, '참가 조건', '<b>' + esc(dr.why) + '</b> <span class="gw-bd-sub">우리는 실적 신고 전이라 참가할 수 없어요</span>')
      : pf && pf.ok !== false ? chk(null, '참가 조건', '<b>실적 조건 확인 필요</b> <span class="gw-bd-sub">공고문 참가 자격에 시공·설치 실적이 있어요. ' +
          '세금계산서 같은 민간 실적으로 되는지 공고문에서 확인하세요</span>')
      : it.source === '공동주택'   // K-apt 는 실적·PQ 항목이 없어 '없음'이라 하면 틀림 — 입찰·낙찰 방식만
        ? chk(true, '입찰 방식', esc([it.contract_method, it.award_method].filter(Boolean).join(' · ') || '-'))
        : chk(true, '참가 조건', '실적제한·사전심사(PQ) 없음 · ' + esc(it.award_method || it.contract_method) +
            (it.notice_state === 'ok' ? '' : ' <span class="gw-bd-sub">나라장터 공고 정보 기준이에요</span>'));
    var cf = ((it.notice || {}).flags || []).filter(function (f) { return f.key === 'credit' && f.ok === false; })[0];
    if (cf) {
      // 원문 줄은 아래 「공고문에서 찾은 조건」에 — 여기는 기준만 짧게(서버 사유에 'BB0 이상'이 있으면 그것)
      var need = (String(it.reason || '').match(/신용평가등급 (\S+ 이상)/) || [])[1];
      checks += chk(false, '신용평가등급', '<b>' + esc(need || cf.line) + '</b> — 우리 등급(' + esc((it.ours || {}).grade) + ')으로는 안 돼요');
    } else if (it.category === 'eligible' && it.notice_state === 'check' && (it.notice || {}).credit === 'check') {
      checks += chk(null, '신용평가등급', '<b>직접 확인 필요</b> <span class="gw-bd-sub">' + esc(UNREAD.check) +
        ' 아래 「공고문에서 찾은 조건」의 원문을 확인하세요</span>');
    } else if (it.category === 'eligible' && it.notice_state !== 'check' && UNREAD[it.notice_state]) {
      checks += chk(null, '공고문 조건', '<b>아직 확인 전</b> <span class="gw-bd-sub">' + esc(unreadWhy(it)) +
        ' 신용평가등급·실적 조건은 공고문에서 확인하세요</span>');
    }
    if (d.briefing_at) {
      checks += chk(past(d.briefing_at) ? false : null, '현장설명회',
        '<b>' + full(d.briefing_at) + '</b>' + (d.briefing_place ? ' · ' + esc(d.briefing_place) : '') +
        (past(d.briefing_at) ? ' — 지났어요.' : '') + ' <span class="gw-bd-sub">참석이 필수인지 공고문에서 확인하세요</span>');
    }
    if (it.source === '누리장터') {   // 민간 입찰 — 자격·지역이 공고서에만 있어 자동 판정 못 함(11-20)
      checks += chk(null, '참가 자격', '<b>공고서 참조</b> <span class="gw-bd-sub">누리장터 민간 공고는 면허·지역 조건이 첨부 공고서에만 있어요. ' +
        '[누리장터에서 보기]를 누른 뒤 공고번호 ' + esc(it.bid_no) + '로 찾아보세요</span>');
    }
    if (it.source === '공동주택') {   // 아파트 입찰(11-20) — 면허·실적 조건은 K-apt 공고 화면·첨부에
      checks += chk(null, '참가 자격', '<b>K-apt 공고 참조</b>' +
        (d.apt_perf_cert === '예' ? ' · <b>실적증명서 제출</b>' : '') + (d.apt_credit_cert === '예' ? ' · 신용평가등급확인서 제출' : '') +
        ' <span class="gw-bd-sub">입찰 시스템: ' + esc(d.apt_auth || '-') + ' — 응찰은 그 사이트에서 해요</span>');
    }
    var ours = it.ours || {};
    if (it.bid_kind === '물품' && it.source !== '공동주택') {   // 우리 등록 물품 분류와 대조(11-20)
      var miss = ours.products_missing || [];
      if (!ours.products_known) {
        checks += chk(null, '물품 등록', '<b>' + esc((d.products || []).join(', ') || '공고문의 물품 분류') + '</b>' +
          ' <span class="gw-bd-sub">나라장터에 이 물품으로 등록돼 있어야 해요 — 「우리 회사 정보」에 등록 물품을 넣으면 자동으로 대조해요</span>');
      } else if (miss.length) {
        checks += chk(false, '물품 등록', '<b>우리 미등록: ' + esc(miss.join(', ')) + '</b>' +
          ' <span class="gw-bd-sub">참가 등록 마감 전에 나라장터에 물품 분류를 추가해야 해요</span>');
      } else {
        checks += chk(true, '물품 등록', '공고 물품 분류 모두 등록돼 있어요');
      }
    }
    if (ours.qual) {   // 물품 적격심사 85점(별표2·3) — 우리 신용등급으로
      var q = ours.qual;
      if (!ours.grade) {
        checks += chk(null, '적격심사', '<b>85점 이상이어야 낙찰</b> <span class="gw-bd-sub">「우리 회사 정보」에 신용평가등급을 넣으면 필요한 금액을 계산해요</span>');
      } else if (q.table === 'T1') {
        checks += chk(null, '적격심사', '<b>10억 이상 물품(이행실적 30점 포함)</b> <span class="gw-bd-sub">실적 점수가 있어 자동 계산은 안 해요</span>');
      } else if (q.need_pct == null) {
        checks += chk(false, '적격심사', '<b>신용등급 ' + esc(ours.grade) + '로는 85점을 넘길 수 없어요</b>');
      } else {
        var amt = d.budget ? ' · 사정률 100%면 약 ' + esc(won(Math.ceil(d.budget * q.need_pct / 100))) : '';
        checks += chk(q.gap_pct > 0 ? null : true, '적격심사',
          '<b>신용등급 ' + esc(ours.grade) + '(' + esc(q.credit_pts) + '점) → 예정가격의 ' + esc(q.need_pct) + '% 이상</b>' +
          (q.gap_pct > 0 ? ' — 하한율(' + esc(q.lower_pct) + '%)보다 ' + esc(q.gap_pct) + '%p 높게' : '') + amt +
          ' <span class="gw-bd-sub">신용등급 통과 기준·이행실적 평가는 아래 「공고문에서 찾은 조건」에서 확인하세요</span>');
      }
    }
    if (d.qual_at) {
      checks += chk(past(d.qual_at) ? false : (soon(d.qual_at) ? null : true), '참가 등록 마감',
        '<b>' + full(d.qual_at) + '</b>' + (past(d.qual_at) ? ' — 지났어요' : '') + ' <span class="gw-bd-sub">(나라장터 입찰참가자격 등록)</span>');
    }
    checks += chk(it.closed ? false : (soon(it.close_at) ? null : true), '입찰 마감',
      '<b>' + full(it.close_at) + '</b>' + (it.closed ? ' — 지났어요' : ''));
    // 2) 표
    var tel = d.contact_tel ? '<a href="tel:' + esc(d.contact_tel.replace(/[^0-9+]/g, '')) + '">' + esc(d.contact_tel) + '</a>' : '';
    var mail = d.contact_email && /^[^\s@<>"']+@[^\s@<>"']+$/.test(d.contact_email)
      ? '<a href="mailto:' + esc(d.contact_email) + '">' + esc(d.contact_email) + '</a>' : '';
    var files = (it.files || []).map(function (f) {
      var u = safeUrl(f.url);
      return u ? '<li><a href="' + esc(u) + '" target="_blank" rel="noopener">' + esc(f.name) + '</a></li>' : '';
    }).join('');
    // 누리장터 공고는 공고별 주소가 없어 누리장터 첫 화면으로(공고번호로 검색) — 11-20
    var du = safeUrl(it.detail_url) || (it.source === '누리장터' ? 'https://nuri.g2b.go.kr/' : '');
    var body =
      sect('일정',
        tr2('입찰 시작', full(d.begin_at), '입찰 마감', '<b>' + full(it.close_at) + '</b>') +
        tr2('참가 등록 마감', full(d.qual_at), '개찰', full(it.open_at)) +
        tr2('현장설명회', full(d.briefing_at), '설명회 장소', esc(d.briefing_place)) +
        tr2('공고 게시', full(it.posted_at), '개찰 장소', esc(d.open_place))) +
      sect('금액·낙찰',
        tr2(it.source === '누리장터' ? '기준금액' : '추정가격', '<b>' + esc(won(it.price)) + '</b>',
            '배정예산', d.budget ? esc(won(d.budget)) : '') +
        tr2('부가세 포함', esc(d.vat_note)) +
        tr2('부가세', d.vat ? esc(won(d.vat)) : '', '낙찰하한율', esc(d.lower_rate)) +
        tr2('계약 방법', esc([it.contract_method, d.bid_method].filter(Boolean).join(' · ')),
            '예정가격', esc([d.price_method, d.price_count].filter(Boolean).join(' · '))) +
        tr2('낙찰 방법', esc(d.award_full || it.award_method)) +
        (it.bid_kind === '물품'
          ? tr2('구매 물품', esc((d.products || []).join(', '))) +
            tr2('납품 기한', d.deliver_days ? '계약일부터 ' + esc(d.deliver_days) + '일' : '', '납품 조건', esc(d.deliver_cond)) +
            tr2('제조업체만', esc(d.maker_only), '물품 분류 제한', esc(d.product_limit))
          : '')) +
      sect('참가 조건',
        (it.source === '나라장터' || !it.source   // 면허·지역 제한 칸은 나라장터만 있음 — 다른 곳에 '제한 없음'은 틀린 말
          ? tr2('참가가능지역', esc((it.regions || []).join(', '))) +
            tr2('면허', esc(lic || '제한 없음') + (held ? ' <span class="gw-bd-sub">(우리 면허: ' + esc(held) + ')</span>' : ''))
          : '') +
        tr2('참가 자격', esc(d.nuri_qual), '지역 제한', esc(d.nuri_region)) +                       // 누리장터
        tr2('실적증명서', esc(d.apt_perf_cert), '신용평가 확인서', esc(d.apt_credit_cert)) +          // 공동주택
        tr2('응찰 시스템', esc(d.apt_auth), '지급 조건', esc(d.apt_pay)) +
        tr2('공고 내용', esc(d.apt_content)) +
        tr2('주공종', esc(d.main_license), '공사현장', esc(d.site_region || it.site_region)) +
        tr2('공동수급', esc(d.joint), '지역 공동도급', esc(d.joint_region))) +
      sect('공고·문의',
        tr2('공고번호', esc(it.bid_no + '-' + it.bid_ord) + (d.re_notice === '예' ? ' (재공고)' : ''), '참조번호', esc(d.ref_no)) +
        tr2('발주기관', esc(it.org), '수요기관', esc(it.demand_org)) +
        tr2('담당자', esc(d.contact_name || it.contact), '연락처', [tel, mail].filter(Boolean).join(' · '))) +
      '<h3 class="gw-bd-sec">첨부파일</h3>' +
      (files ? '<ul class="gw-bd-files">' + files + '</ul>'
        : '<p class="gw-bd-sub">' + (it.source === '공동주택' ? '첨부파일은 K-apt 공고 화면에 있어요.' : '첨부파일이 없어요.') + '</p>');
    var foot = '<div class="gw-bd-acc-foot">처음 본 때 ' + esc(when(it.first_seen)) +
      (it.mark ? ' · ' + esc(it.mark_label) + ' 표시: ' + esc(it.mark_by) + ' ' + esc(when(it.mark_at)) : '') +
      (has ? '' : ' · 일정·낙찰하한율 같은 세부 항목은 다음 모으기 때 채워져요.') + '</div>';
    return '<tr class="gw-bd-detail"><td colspan="6"><div class="gw-bd-acc' + (state.anim ? ' gw-bd-slide' : '') + '">' +
      '<div class="gw-bd-acc-top"><ul class="gw-bd-chks" aria-label="확인할 것">' + checks + '</ul>' +
      (du ? '<a class="btn btn-sm btn-primary gw-bd-acc-go" href="' + esc(du) + '" target="_blank" rel="noopener">' +
        '<i class="fas fa-up-right-from-square me-1" aria-hidden="true"></i>' + ({ '공동주택': 'K-apt에서 보기', '누리장터': '누리장터에서 보기' }[it.source] || '나라장터에서 보기') + '</a>' : '') + '</div>' +
      noticeBlock(it) + body + foot + '</div></td></tr>';
  }
  function closeDetail() {
    var rows = $('bdRows');
    Array.prototype.forEach.call(rows.querySelectorAll('tr.gw-bd-detail'), function (x) { x.remove(); });
    Array.prototype.forEach.call(rows.querySelectorAll('tr.gw-bd-open'), function (x) {
      x.classList.remove('gw-bd-open');
      x.setAttribute('aria-expanded', 'false');
    });
  }
  function openDetail(tr, animate) {
    var it = state.items[tr.getAttribute('data-no')];
    if (!it) return;
    closeDetail();
    state.open = it.bid_no;
    state.anim = animate;
    tr.classList.add('gw-bd-open');
    tr.setAttribute('aria-expanded', 'true');
    tr.insertAdjacentHTML('afterend', detail(it));
  }

  // ── 지난번 모으기 결과(11-24 조용한 실패 점검) — 일부·전부 못 모았거나 지역·면허를 못 본 공고가 있으면
  //   목록이 비어도 '공고가 없어요'로만 보이지 않게 표 위에 한 줄. 템플릿을 안 바꿔도 되게 여기서 만든다
  function warnBox() {
    var el = $('bdWarn');
    if (el) return el;
    var wrap = document.querySelector('#bdPage .gw-ap-tablewrap');
    if (!wrap) return null;
    el = document.createElement('p');
    el.id = 'bdWarn';
    el.className = 'gw-bd-miss';
    el.setAttribute('role', 'status');
    el.style.margin = '0 2px 8px';
    el.hidden = true;
    wrap.insertAdjacentElement('beforebegin', el);
    return el;
  }
  function warnText(st) {
    st = st || {};
    var out = [];
    if (st.all_failed) {
      out.push('지난번 모으기 실패(' + st.at + ') — 나라장터·누리장터·공동주택 어디서도 공고를 받지 못했어요. 목록이 예전 그대로일 수 있어요.');
    } else if (st.errors > 0) {
      out.push('지난번 모으기(' + st.at + ')에서 일부 못 모았어요(' + st.errors + '곳) — 빠진 공고가 있을 수 있어요. 다음 모으기 때 다시 받아요.');
    }
    if (st.pending > 0) {
      out.push('참가 지역·면허를 아직 확인 못 한 공고 ' + st.pending + '건은 목록에 넣지 않았어요 — 다음 모으기 때 다시 확인해요.');
    }
    return out.join(' ');
  }
  function showWarn(st) {
    var el = warnBox();
    if (!el) return;
    var t = warnText(st);
    el.textContent = t;
    el.hidden = !t;
  }

  // ── 제외 규칙 체크박스(12-05) — 켜면 그 규칙에 걸린 공고를 「입찰 불가능」에 사유와 함께. 판정·공고는 그대로 ──
  var rulesBox = (function () {
    var box = document.createElement('fieldset');
    box.className = 'gw-bd-rules';
    box.id = 'bdRules';
    box.hidden = true;   // 옛 서버(규칙 목록 없음)에서는 숨김
    box.innerHTML = '<legend>입찰 불가로 볼 조건</legend><div class="gw-bd-rules-list" id="bdRuleList"></div>' +
      '<span class="gw-bd-sub gw-bd-rules-help">체크한 조건에 걸린 공고는 「입찰 불가능한 공고」로 옮겨 사유와 함께 보여요</span>' +
      // 체크를 푼 조건이 있을 때만 — 홈·아침 알림 건수는 모두 체크한 기준이라 탭 건수와 달라 보이는 까닭(12-05 부장님)
      '<span class="gw-bd-sub gw-bd-rules-diff" id="bdRuleDiff" role="status"></span>' +
      '<span class="visually-hidden" id="bdRuleLive" aria-live="polite"></span>';
    $('bdTabs').insertAdjacentElement('afterend', box);
    box.addEventListener('change', function (ev) {
      var cb = ev.target.closest('input[data-rule]');
      if (!cb) return;
      var code = cb.getAttribute('data-rule');
      state.off = state.off.filter(function (c) { return c !== code; });
      if (!cb.checked) state.off.push(code);
      savePref();
      var name = cb.getAttribute('data-label');
      $('bdRuleLive').textContent = name + (cb.checked ? ' 체크 — 걸린 공고를 「입찰 불가능한 공고」로 옮겼어요.'
        : ' 체크 해제 — 걸린 공고도 「입찰 가능한 공고」에 사유와 함께 보여요.');
      load();
    });
    return box;
  })();
  function drawRules(rules) {
    if (!rules || !rules.length) { rulesBox.hidden = true; return; }
    rulesBox.hidden = false;
    var list = $('bdRuleList');
    var focused = document.activeElement && document.activeElement.getAttribute && document.activeElement.getAttribute('data-rule');
    list.innerHTML = rules.map(function (r) {
      var id = 'bdRule_' + r.code;
      return '<label class="gw-bd-xrule" for="' + esc(id) + '"><input type="checkbox" id="' + esc(id) + '" data-rule="' + esc(r.code) +
        '" data-label="' + esc(r.label) + '" aria-label="' + esc(r.label + ', 걸린 공고 ' + r.count + '건') + '"' +
        (r.on ? ' checked' : '') + '> ' + esc(r.label) +
        ' <span class="gw-bd-rule-n" aria-hidden="true">' + esc(r.count) + '</span></label>';   // 건수는 입력 이름에 넣어 읽힘
    }).join('');
    if (focused) { var again = $('bdRule_' + focused); if (again) again.focus(); }   // 다시 그려도 키보드 위치 유지
    var offN = rules.filter(function (r) { return !r.on; }).length;
    $('bdRuleDiff').textContent = offN ? '조건 ' + offN + '개를 풀어 뒀어요. 홈 건수와 아침 알림은 모두 체크한 기준이라 이 화면 건수와 달라요' : '';
  }

  function load() {
    var my = ++state.seq;
    var qs = '?tab=' + encodeURIComponent(state.tab) + (state.closed ? '&closed=1' : '') +
      (state.q ? '&q=' + encodeURIComponent(state.q) : '') + '&' + offQs();
    api('/api/bids' + qs).then(function (j) {
      if (my !== state.seq) return;
      $('bdCntEligible').textContent = j.counts.eligible;
      $('bdCntBlocked').textContent = j.counts.blocked;
      drawRules(j.rules);
      // 맨 위 설명 석 줄 → 한 줄 + 접힌 [입찰 가능 기준](11-28 부장님 점검 C5). 문구는 그대로, 열어 둔 상태는 다시 그려도 유지
      $('bdRule').innerHTML = '나라장터·누리장터·공동주택(K-apt)의 냉난방 관련 공사 공고와 물품(구매·설치) 공고를 모았어요.' +
        '<details class="gw-help sm gw-bd-help"' + (state.ruleOpen ? ' open' : '') + '><summary><i class="fas fa-circle-question" aria-hidden="true"></i> 입찰 가능 기준' +
        '<i class="fas fa-chevron-down gw-help-fold" aria-hidden="true"></i></summary><div class="gw-help-body"><ul>' +
        '<li>참가가능지역 제한 없음(전국) 또는 경기도·김포시 포함</li>' +
        '<li>지금 면허(' + esc((j.held || []).join(', ')) + ')로 참가 가능</li>' +
        '<li>실적제한·사전심사(PQ)·지명경쟁·4억 이상 적격심사 없음</li>' +
        (j.rules   // 12-05 제외 규칙 — 서버가 새 규칙을 쓸 때만(재시작 전 옛 서버에서는 틀린 안내가 됨)
          ? '<li>위 「입찰 불가로 볼 조건」에서 체크한 조건(신용등급 미달·납품 실적 조건 등)에 걸리지 않음</li>' +
            '<li>공고문을 아직 못 읽었거나 조건을 판정하지 못한 공고는 줄에 표시</li>'
          : j.notice_rule ? '<li>공고문의 신용평가등급 기준이 우리 등급 이하. 못 읽었거나 판정 못 한 공고는 줄에 표시</li>' : '') +
        (j.planned && j.planned.length ? '<li>준비 중인 면허: ' + esc(j.planned.join(', ')) + '</li>' : '') +
        '</ul></div></details>';
      var bh = $('bdRule').querySelector('.gw-bd-help');
      if (bh) bh.addEventListener('toggle', function () { state.ruleOpen = bh.open; });
      state.held = j.held || [];
      state.enabled = !!j.enabled;
      state.rows = j.items || [];
      state.items = {};
      state.rows.forEach(function (it) { state.items[it.bid_no] = it; });
      if (state.open && !state.items[state.open]) state.open = '';
      state.status = j.collect_status || {};
      render();
      $('bdFoot').textContent = j.last_collect ? '마지막으로 모은 때: ' + j.last_collect + ' (하루 세 번 07:20·12:20·16:20)' : '';
      showWarn(state.status);
      if (deep) openDeep();
    }).catch(function (e) {
      if (my !== state.seq) return;
      $('bdRows').innerHTML = '<tr><td colspan="6" class="gw-empty">' + esc(e.message) + '</td></tr>';
    });
  }

  function openDeep() {
    var no = deep;
    deep = '';
    var tr = $('bdRows').querySelector('tr.gw-bd-row[data-no="' + CSS.escape(no) + '"]');
    if (!tr) {   // 표시가 바뀌었거나 조건에 따라 다른 탭으로 옮겨짐 — 조용히 목록만 보이지 않게 한 줄
      var el = warnBox();
      if (el) {
        el.textContent = (el.textContent ? el.textContent + ' ' : '') + '입찰 일정에서 연 공고(' + no + ')를 이 목록에서 찾지 못했어요. ' +
          '표시가 바뀌었거나 다른 탭으로 옮겨졌을 수 있어요.' +
          (state.closed ? ' 마감 지난 공고가 많아 목록 뒤쪽이 잘렸을 수도 있어요. 공고명으로 찾아 주세요.' : '');
        el.hidden = false;
      }
      return;
    }
    openDetail(tr, false);
    tr.scrollIntoView({ block: 'center' });
    try { tr.focus({ preventScroll: true }); } catch (e) { /* 무시 */ }
  }

  $('bdTabs').addEventListener('click', function (ev) {
    var b = ev.target.closest('button[data-tab]');
    if (!b) return;
    state.tab = b.getAttribute('data-tab');
    Array.prototype.forEach.call(this.querySelectorAll('button'), function (x) {
      var on = x === b;
      x.classList.toggle('active', on);
      x.setAttribute('aria-selected', on ? 'true' : 'false');
      x.tabIndex = on ? 0 : -1;
    });
    load();
  });
  var qt;
  $('bdQ').addEventListener('input', function () {
    clearTimeout(qt);
    var v = this.value.trim();
    qt = setTimeout(function () { state.q = v; load(); }, 250);
  });
  $('bdClosed').addEventListener('change', function () { state.closed = this.checked; load(); });
  $('bdArea').addEventListener('change', function () { state.area = this.value; render(); });
  (function () {   // 플랫폼 고르기(11-20) — 템플릿을 안 바꿔 재시작 없이 붙도록 여기서 만든다
    var sel = document.createElement('select');
    sel.className = 'gw-chip-select';
    sel.id = 'bdSrc';
    sel.setAttribute('aria-label', '플랫폼');
    [['', '플랫폼 전체'], ['나라장터', '나라장터'], ['누리장터', '누리장터'], ['공동주택', '공동주택']].forEach(function (o) {
      var op = document.createElement('option');
      op.value = o[0];
      op.textContent = o[1];
      sel.appendChild(op);
    });
    $('bdArea').insertAdjacentElement('afterend', sel);
    sel.addEventListener('change', function () { state.src = this.value; render(); });
  })();
  $('bdSkip').addEventListener('change', function () { state.showSkip = this.checked; render(); });
  $('bdRows').addEventListener('click', function (ev) {
    var gb = ev.target.closest('button.gw-bd-grp-btn');   // 묶음 머리줄 = 접기·펴기
    if (gb) {
      var k = gb.getAttribute('data-grp');
      state.folded[k] = !state.folded[k];
      render();
      var again = $('bdRows').querySelector('button.gw-bd-grp-btn[data-grp="' + k + '"]');
      if (again) again.focus();
      return;
    }
    var nb = ev.target.closest('button.gw-bd-ntc-read');   // 공고문 읽기(받아서 글로 바꾸는 데 10~30초)
    if (nb) {
      var no = nb.getAttribute('data-no');
      nb.disabled = true;
      nb.innerHTML = '<i class="fas fa-spinner fa-spin me-1" aria-hidden="true"></i>읽는 중…';
      api('/api/bids/' + encodeURIComponent(no) + '/notice?' + offQs(), { method: 'POST', body: {} }).then(function (j) {
        var was = state.items[no];
        if (was && j.item && j.item.category !== was.category) {   // 공고문 기준 때문에 탭이 바뀜 — 말없이 사라지지 않게
          alert(j.item.category === 'eligible' ? '공고문을 다시 확인해 「입찰 가능한 공고」로 옮겼어요.'
            : '「입찰 불가능한 공고」로 옮겼어요.' + (j.item.reason ? '\n' + j.item.reason : ''));
          load();
          var tab = $('bdTabs').querySelector('button.active');   // 펼친 줄이 사라지므로 커서는 탭으로
          if (tab) tab.focus();
          return;
        }
        if (was) {
          was.notice = j.notice;
          if (j.item) {   // 사유·상태도 새 값으로(불가능 탭에서 읽어 사유만 늘어난 경우 포함)
            was.notice_state = j.item.notice_state;
            was.reason = j.item.reason;
            was.rules = j.item.rules;
            was.notice = j.item.notice || j.notice;
          }
        }
        render();   // 줄의 '공고문 확인 전' 배지도 같이 바뀌게(펼친 줄은 render 가 다시 펼침)
        var again = $('bdRows').querySelector('tr.gw-bd-row[data-no="' + CSS.escape(no) + '"]');
        if (again) again.focus();   // 누른 버튼이 다시 그려져 없어지므로 커서는 그 줄로
      }).catch(function (e) {
        nb.disabled = false;
        nb.textContent = '다시 읽기';
        alert(e.message);
      });
      return;
    }
    if (ev.target.closest('a, button, select, input, label, .gw-bd-detail')) return;   // 링크·표시 칸은 펼치기 제외
    var tr = ev.target.closest('tr.gw-bd-row');
    if (!tr) return;
    if (state.open === tr.getAttribute('data-no')) {
      state.open = '';
      closeDetail();
    } else {
      openDetail(tr, true);
    }
  });
  $('bdRows').addEventListener('keydown', function (ev) {   // 줄에 커서가 있을 때 Enter·Space 로 펼치기
    if ((ev.key !== 'Enter' && ev.key !== ' ') || !ev.target.classList || !ev.target.classList.contains('gw-bd-row')) return;
    ev.preventDefault();
    ev.target.click();
  });
  document.addEventListener('keydown', function (ev) {
    if (ev.key !== 'Escape' || !state.open) return;
    var tr = $('bdRows').querySelector('tr.gw-bd-open');
    state.open = '';
    closeDetail();
    if (tr) tr.focus();
  });
  $('bdRows').addEventListener('change', function (ev) {
    var s = ev.target.closest('select.gw-bd-mark');
    if (!s) return;
    s.disabled = true;
    api('/api/bids/' + encodeURIComponent(s.getAttribute('data-no')) + '/mark', { method: 'POST', body: { mark: s.value } })
      .then(function () { load(); })
      .catch(function (e) { s.disabled = false; alert(e.message); load(); });
  });

  // ── 우리 회사 정보 창(11-20) ──
  (function () {
    var box = $('bdProfile'), form = $('bdProfileForm'), opener = null;
    if (!box || !form) return;   // 재시작 전 옛 템플릿
    function close() { box.hidden = true; if (opener) opener.focus(); }
    function fill(j) {
      var p = j.profile || {};
      var sel = form.elements.credit_grade;
      sel.innerHTML = '<option value="">선택 안 함</option>' + (j.grades || []).map(function (g) {
        return '<option value="' + esc(g) + '">' + esc(g.replace(/0$/, '°')) + '</option>';
      }).join('');
      sel.value = p.credit_grade || '';
      form.elements.entity.value = p.entity || '';
      form.elements.credit_agency.value = p.credit_agency || '';
      form.elements.credit_until.value = p.credit_until || '';
      form.elements.licenses.value = (p.licenses || []).join(', ');
      form.elements.planned.value = (p.planned || []).join(', ');
      form.elements.products.value = (p.products || []).map(function (x) { return x.code + ' ' + (x.name || ''); }).join('\n');
      form.elements.bonus.value = String(p.bonus || 0);
      form.elements.startup.checked = !!p.startup;
      $('bdProfileMeta').textContent = p.updated_at ? '마지막 저장: ' + p.updated_at + ' · ' + (p.updated_by || '') : '';
      Array.prototype.forEach.call(form.elements, function (el) { el.disabled = !j.can_edit; });
      $('bdProfileSave').hidden = !j.can_edit;
      $('bdProfileMsg').textContent = j.can_edit ? '' : '보기만 할 수 있어요(고치기는 관리자).';
    }
    $('bdProfileBtn').addEventListener('click', function () {
      opener = this;
      box.hidden = false;
      $('bdProfileMsg').textContent = '불러오는 중…';
      api('/api/bids/profile').then(fill).catch(function (e) { $('bdProfileMsg').textContent = e.message; });
    });
    box.addEventListener('click', function (ev) { if (ev.target.closest('[data-close]')) close(); });
    document.addEventListener('keydown', function (ev) { if (ev.key === 'Escape' && !box.hidden) close(); });
    form.addEventListener('submit', function (ev) {
      ev.preventDefault();
      var f = form.elements;
      var body = { entity: f.entity.value, credit_grade: f.credit_grade.value, credit_agency: f.credit_agency.value,
        credit_until: f.credit_until.value, licenses: f.licenses.value, planned: f.planned.value,
        products: f.products.value, bonus: f.bonus.value, startup: f.startup.checked };
      $('bdProfileSave').disabled = true;
      $('bdProfileMsg').textContent = '저장 중…';
      api('/api/bids/profile', { method: 'POST', body: body }).then(function () {
        $('bdProfileMsg').textContent = '저장했어요. 공고를 다시 따졌어요.';
        load();
      }).catch(function (e) { $('bdProfileMsg').textContent = e.message; })
        .then(function () { $('bdProfileSave').disabled = false; });
    });
  })();

  if (state.tab !== 'eligible' || state.closed) {   // 입찰 일정에서 열 때 고른 탭·'마감 지난 공고도 보기'를 화면에도
    Array.prototype.forEach.call($('bdTabs').querySelectorAll('button[data-tab]'), function (x) {
      var on = x.getAttribute('data-tab') === state.tab;
      x.classList.toggle('active', on);
      x.setAttribute('aria-selected', on ? 'true' : 'false');
      x.tabIndex = on ? 0 : -1;
    });
    $('bdClosed').checked = state.closed;
  }
  load();
})();
