/* 매출 통계(11-28 전체 점검 3차) — 옛 PM 통계(src/js/pages/stats-page.js)와 같은 계산을 그룹웨어 틀로.
 *  - 기준: 공사 확정 날짜, 총액1(없으면 '총액 1'), 담당자별은 직원 명단 비영업(non_sales) 제외
 *  - 바뀐 점: 올해·작년을 한 그래프에 겹침, 아직 안 온 달은 그리지 않음(전엔 12월이 0으로 떨어져 보였음),
 *    요약 칸은 '작년 같은 날짜까지'와 비교
 *  - 11-28 밤 보완(부장님 'A·B + 3개'):
 *    A 사업자별·담당자별·월 평균도 '작년 같은 날짜까지'와 비교(전엔 작년 1년 전체와 비교해 올해가 줄어 보였음),
 *      이번 달 막대는 옅게 + 'N일까지'
 *    B 담당자별 = 표(올해·작년 같은 기간·작년 대비·건수), 사업자별 = 숫자 두 줄 + 월별 쌓은 막대,
 *      달 막대를 누르면 그 달 확정 공사(오른쪽 창, 거래처를 누르면 프로젝트 화면)
 *    새 칸: 해마다 누적 매출(최근 4년), 유입 경로별 매출(올해만 — 작년은 '온라인'으로 묶여 있음), 공사 금액 구간별 건수
 *    거래처 칸(누적 옆 반 칸): 다시 맡긴 거래처 vs 새 거래처(작년 같은 기간 대비) + 올해 상위 5곳
 *  - 그래프 칸은 layout() 이 그림: JS 는 바로 바뀌고 템플릿은 재시작 뒤라 칸 구성을 여기 한 곳에 둠(옛 템플릿에서도 새 칸)
 */
(function () {
  'use strict';

  var SESSION_ENDED = '로그인이 끝났어요. 새로 고친 뒤 다시 해 주세요.';
  var TODAY = new Date();
  var CUR = TODAY.getFullYear();
  var PREV = CUR - 1;
  var CM = TODAY.getMonth();   // 0~11
  var CD = TODAY.getDate();
  var YEARS = [CUR - 3, CUR - 2, CUR - 1, CUR];
  var MON = ['1월', '2월', '3월', '4월', '5월', '6월', '7월', '8월', '9월', '10월', '11월', '12월'];
  var BUCKETS = [   // 공사 금액 구간 — lines 는 그래프 아래 두 줄 글자(휴대폰에서 한 줄이면 겹침)
    { max: 3e6, label: '300만 미만', lines: ['300만', '미만'] },
    { max: 1e7, label: '300만~1천만', lines: ['300만~', '1천만'] },
    { max: 3e7, label: '1천만~3천만', lines: ['1천만~', '3천만'] },
    { max: 1e8, label: '3천만~1억', lines: ['3천만~', '1억'] },
    { max: Infinity, label: '1억 이상', lines: ['1억', '이상'] }
  ];
  // 그래프 색 — 홈 매출 그래프와 같은 색. 테마 색 값(--s-chart*, 1안 주황)이 있으면 그걸, 없으면(옛 남색 ?theme=b) 예전 파랑.
  // 테마 클래스가 붙은 뒤 읽도록 그릴 때마다 다시 읽음(palette())
  var C_CUR = '#2f6fde', C_PREV = '#cbd5e1', C_G = '#2f6fde', C_R = '#334155';
  var C_OLD = ['#c9cfd6', '#9aa4b1'];   // 누적 그래프의 3·2년 전 — 옅은 회색 두 단계
  function palette() {
    var cs = getComputedStyle(document.body);
    var v = function (n, fb) { return cs.getPropertyValue(n).trim() || fb; };
    C_CUR = C_G = v('--s-chart', '#2f6fde');
    C_PREV = v('--s-chart-prev', '#cbd5e1');
    C_R = v('--s-chart-2', '#334155');
  }
  var charts = {};
  var DATA = null;   // 마지막 계산 결과(오른쪽 창이 씀)

  function $(id) { return document.getElementById(id); }
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function getJson(url) {
    return fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json', 'X-Requested-With': 'XMLHttpRequest' } })
      .then(function (r) {
        var ct = r.headers.get('content-type') || '';
        if (r.status === 401 || r.redirected || (r.ok && ct.indexOf('application/json') === -1)) throw new Error(SESSION_ENDED);
        return r.json().catch(function () { return {}; }).then(function (j) {
          if (!r.ok || j.success === false) throw new Error(j.message || j.error || ('불러오지 못했어요 (' + r.status + ')'));
          return j;
        });
      });
  }

  // ── 칸 구성 ───────────────────────────────────────────────────────
  var LEG_CP = '<div class="gw-st-legend" aria-hidden="true"><span class="cur"></span>' + CUR + '년<span class="prev"></span>작년 같은 기간</div>';
  function layout() {
    var grid = $('stGrid') || document.querySelector('#stPage .gw-st-grid');
    if (!grid) return;
    grid.id = 'stGrid';
    grid.innerHTML =
      '<section class="gw-panel gw-st-card gw-st-a-month" aria-labelledby="stMonthTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stMonthTitle">월별 매출</h2>' +
          '<div class="gw-st-legend" aria-hidden="true"><span class="cur"></span>' + CUR + '년<span class="prev"></span>' + PREV + '년</div></div>' +
        '<div class="gw-st-chart gw-st-click"><canvas id="stMonth" role="img" aria-label="월별 매출 그래프"></canvas></div>' +
        '<div class="gw-st-foot"><span>' + (CM + 1) + '월은 ' + CD + '일까지라 옅게 그렸어요. 막대를 누르면 그 달에 확정한 공사가 보여요.</span>' +
          '<button type="button" class="btn btn-sm btn-outline-secondary" id="stMonthList">이번 달 공사 목록</button></div>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-co" aria-labelledby="stCoTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stCoTitle">사업자별 매출</h2></div>' +
        '<div class="gw-st-co" id="stCoNums"></div>' +
        '<div class="gw-st-head gw-st-subhead"><h3 class="gw-st-sub">' + CUR + '년 월별</h3>' +
          '<div class="gw-st-legend" aria-hidden="true"><span class="g"></span>글로벌<span class="r"></span>글로벌그룹</div></div>' +
        '<div class="gw-st-chart gw-st-short"><canvas id="stCoMonth" role="img" aria-label="올해 사업자별 월 매출 그래프"></canvas></div>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-cum" aria-labelledby="stCumTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stCumTitle">해마다 누적 매출</h2>' +
          '<div class="gw-st-legend gw-st-legend-line" id="stCumLegend" aria-hidden="true"></div></div>' +
        '<div class="gw-st-chart gw-st-short"><canvas id="stCum" role="img" aria-label="해마다 누적 매출 그래프"></canvas></div>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-cl" aria-labelledby="stClTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stClTitle">거래처</h2>' + LEG_CP + '</div>' +
        '<div class="gw-st-cl" id="stClSplit"></div>' +
        '<div class="gw-st-head gw-st-subhead"><h3 class="gw-st-sub">' + CUR + '년 상위 5곳</h3><span class="gw-st-note gw-st-note-in" id="stClShare"></span></div>' +
        '<div class="gw-table-wrap"><table class="gw-table gw-st-table gw-st-cltable" id="stClTop" aria-labelledby="stClTitle"><tbody><tr><td>불러오는 중…</td></tr></tbody></table></div>' +
        '<p class="gw-st-note" id="stClNote"></p>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-mgr" aria-labelledby="stMgrTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stMgrTitle">담당자별 매출</h2>' + LEG_CP + '</div>' +
        '<p class="gw-st-note gw-st-note-top" id="stMgrWarn" role="status" hidden></p>' +
        '<div class="gw-table-wrap"><table class="gw-table gw-st-table" id="stMgr" aria-labelledby="stMgrTitle"><tbody><tr><td>불러오는 중…</td></tr></tbody></table></div>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-ch" aria-labelledby="stChTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stChTitle">' + CUR + '년 유입 경로별 매출</h2></div>' +
        '<div class="gw-table-wrap"><table class="gw-table gw-st-table" id="stCh" aria-labelledby="stChTitle"><tbody><tr><td>불러오는 중…</td></tr></tbody></table></div>' +
        '<p class="gw-st-note">작년 공사는 유입 경로가 \'온라인\'으로 묶여 있어서 올해만 보여 드려요.</p>' +
      '</section>' +
      '<section class="gw-panel gw-st-card gw-st-a-amt" aria-labelledby="stAmtTitle">' +
        '<div class="gw-st-head"><h2 class="gw-st-title" id="stAmtTitle">공사 금액 구간별 건수</h2>' + LEG_CP + '</div>' +
        '<p class="gw-st-note gw-st-note-top" id="stAmtNote"></p>' +
        '<div class="gw-st-chart gw-st-short"><canvas id="stAmt" role="img" aria-label="공사 금액 구간별 건수 그래프"></canvas></div>' +
      '</section>';
    setFoot(true);
    if (!$('stDrawer')) {
      var d = document.createElement('div');
      d.className = 'gw-drawer'; d.id = 'stDrawer'; d.hidden = true;
      d.innerHTML = '<div class="gw-drawer-backdrop" data-close></div>' +
        '<aside class="gw-drawer-panel gw-st-panel" role="dialog" aria-modal="true" aria-labelledby="stDrawerTitle">' +
          '<div class="gw-drawer-head"><h2 id="stDrawerTitle" tabindex="-1">확정한 공사</h2>' +
            '<button type="button" class="btn-close" data-close aria-label="닫기"></button></div>' +
          '<div class="gw-drawer-body" id="stDrawerBody"></div></aside>';
      document.body.appendChild(d);
    }
  }

  // 아래 안내 — 직원 명단을 못 읽으면 비영업 인원이 담당자별에 섞이므로 '빼요' 대신 사실대로(11-29 점검)
  function setFoot(staffOk) {
    var foot = $('stFoot') || document.querySelector('#stPage .gw-vh-foot');
    if (foot) foot.textContent = '공사 확정 날짜가 있는 공사의 총액1을 그 달 매출로 세어요. 작년 비교는 모두 작년 같은 날짜까지만 더해요. ' +
      '미수금은 확정한 해 기준이고, ' + (staffOk
        ? '담당자별에는 영업이 아닌 사람(경영지원 등)은 빼요.'
        : '이번에는 직원 명단을 불러오지 못해 담당자별에 영업이 아닌 사람(경영지원 등)도 들어가 있어요.');
    var warn = $('stMgrWarn');
    if (warn) {
      warn.hidden = staffOk;
      warn.textContent = staffOk ? '' : '직원 명단을 불러오지 못해 영업이 아닌 사람(경영지원 등)도 들어가 있어요. \'새로고침\' 버튼을 눌러 다시 해 주세요.';
    }
  }

  // ── 숫자 ─────────────────────────────────────────────────────────
  // '2026-11-27', '2026. 11. 27', '2026/11/27 …' 모두
  function ymd(v) {
    var m = /(\d{4})\D+(\d{1,2})\D+(\d{1,2})/.exec(String(v || ''));
    return m ? { y: +m[1], m: +m[2] - 1, d: +m[3] } : null;
  }
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var n = parseFloat(String(v == null ? '' : v).replace(/[^\d.-]/g, ''));
    return isFinite(n) ? n : 0;
  }
  function eok(v) {   // 억 원 한 자리
    if (v > 0 && v < 5e6) return '0.1억 미만';
    return (v / 1e8).toLocaleString('ko-KR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + '억';
  }
  function man(v) { return Math.round(v / 1e4).toLocaleString('ko-KR') + '만'; }
  function e2(v) { return Math.round(v / 1e6) / 100; }   // 그래프용 억, 소수 둘째 자리
  function pct(cur, prev) {
    if (!prev) return null;
    return Math.round((cur - prev) / prev * 1000) / 10;
  }
  function arrow(cur, prev) {   // ▲ 13.5% — 작년 같은 기간이 0이면 '–'
    var p = pct(cur, prev);
    if (p === null) return '<span class="gw-st-d flat">–</span>';
    var cls = p > 0 ? 'up' : p < 0 ? 'down' : 'flat';
    var a = p > 0 ? '▲' : p < 0 ? '▼' : '';
    return '<span class="gw-st-d ' + cls + '">' + (a ? '<span aria-hidden="true">' + a + ' </span>' : '') +
      '<span class="visually-hidden">' + (p > 0 ? '늘어남 ' : p < 0 ? '줄어듦 ' : '') + '</span>' + Math.abs(p).toLocaleString('ko-KR') + '%</span>';
  }
  function delta(cur, prev, unit) {
    if (pct(cur, prev) === null) return '<span class="gw-st-vs">작년 같은 기간 자료 없음</span>';
    return arrow(cur, prev) + ' <span class="gw-st-vs">작년 같은 기간 ' + esc(unit(prev)) + '</span>';
  }
  // 거래처 이름 칸에 실제 이름이 아닌 값(유입 경로를 적은 것)은 거래처로 세지 않음
  var NOT_CLIENT = { '온라인': 1, '전화': 1, '개인': 1, '-': 1, '당근': 1, '홈페이지': 1, '카카오톡': 1, '큐플레이스': 1, '채널톡': 1, '메일': 1 };
  function clientKey(v) {
    var s = String(v == null ? '' : v).trim();
    if (!s || NOT_CLIENT[s]) return '';
    return s.replace(/\(주\)|㈜|주식회사|\(유\)|\s/g, '') || '';
  }
  function sameSpan(d) { return d.m < CM || (d.m === CM && d.d <= CD); }   // 작년 같은 날짜까지(오늘이 11/28 이면 1/1~11/28)

  function compute(projects, nonSales) {
    var zeros = function () { return Array(12).fill(0); };
    var S = {
      ym: {},                                   // 해 → 달별 매출(누적 그래프)
      month: { cur: zeros(), prev: zeros(), prevToDay: 0 },
      rev: { cur: 0, prevSame: 0 }, cnt: { cur: 0, prevSame: 0 },
      out: { cur: 0, prev: 0 },
      co: { cur: { g: zeros(), r: zeros() }, curT: { g: 0, r: 0 }, prevT: { g: 0, r: 0 } },
      mgr: {}, ch: {},
      amt: { cur: BUCKETS.map(function () { return { n: 0, sum: 0 }; }), prev: BUCKETS.map(function () { return { n: 0, sum: 0 }; }) },
      avg: { cur: [0, 0], prev: [0, 0] },       // [합, 건수] — 금액 있는 공사만
      rows: {}                                  // '해-달' → 확정 공사(오른쪽 창)
    };
    YEARS.forEach(function (y) { S.ym[y] = zeros(); });
    // 거래처 — 처음 맡긴 해(시트 전체에서 가장 이른 공사 확정). 이름은 (주)·주식회사·띄어쓰기를 빼고 맞춤
    S.cl = { first: {}, name: {}, cur: {}, rep: { cur: [0, 0], prev: [0, 0] }, neu: { cur: [0, 0], prev: [0, 0] }, skip: [0, 0] };
    projects.forEach(function (p) {
      var d = ymd(p['공사 확정']), k = clientKey(p['거래처명']);
      if (!d || !k) return;
      if (!(k in S.cl.first) || d.y < S.cl.first[k]) S.cl.first[k] = d.y;
    });
    var skip = {};
    (nonSales || []).forEach(function (n) { skip[String(n).trim()] = 1; });
    projects.forEach(function (p) {
      var d = ymd(p['공사 확정']);
      if (!d) return;
      var amt = num(p['총액1'] != null && p['총액1'] !== '' ? p['총액1'] : p['총액 1']);
      if (S.ym[d.y]) S.ym[d.y][d.m] += amt;
      if (d.y !== CUR && d.y !== PREV) return;
      var isCur = d.y === CUR, same = !isCur && sameSpan(d);
      var co = String(p['사업자'] || '').trim();
      var ck = co === '글로벌' ? 'g' : co === '글로벌그룹' ? 'r' : '';
      var who = String(p['담당자'] || '').trim();
      var rk = d.y + '-' + d.m;
      (S.rows[rk] || (S.rows[rk] = [])).push({
        code: String(p['프로젝트 코드'] || '').trim(), client: String(p['거래처명'] || p['사업자명'] || '').trim(),
        who: who, co: co, amt: amt, day: d.d
      });
      if (isCur) {
        S.month.cur[d.m] += amt; S.rev.cur += amt; S.cnt.cur += 1;
        S.out.cur += Math.max(0, num(p['미수금']));
        if (ck) { S.co.cur[ck][d.m] += amt; S.co.curT[ck] += amt; }
        var chn = String(p['유입 구분'] || '').trim();
        if (!chn || chn === '-') chn = '비어 있음';
        var c = S.ch[chn] || (S.ch[chn] = { amt: 0, n: 0 });
        c.amt += amt; c.n += 1;
      } else {
        S.month.prev[d.m] += amt;
        S.out.prev += Math.max(0, num(p['미수금']));
        if (d.m === CM && d.d <= CD) S.month.prevToDay += amt;
        if (same) {
          S.rev.prevSame += amt; S.cnt.prevSame += 1;
          if (ck) S.co.prevT[ck] += amt;
        }
      }
      if (who && !skip[who] && (isCur || same)) {
        var m = S.mgr[who] || (S.mgr[who] = { cur: 0, prev: 0, n: 0, pn: 0 });
        if (isCur) { m.cur += amt; m.n += 1; } else { m.prev += amt; m.pn += 1; }
      }
      if (isCur || same) {
        var ck2 = clientKey(p['거래처명']), side = isCur ? 'cur' : 'prev', yr = isCur ? CUR : PREV;
        if (!ck2) { if (isCur) { S.cl.skip[0] += 1; S.cl.skip[1] += amt; } }
        else {
          // 다시 맡긴 = 이 해보다 앞서 맡긴 적 있음(곳수는 한 번만 셈)
          var bag = S.cl.first[ck2] < yr ? S.cl.rep : S.cl.neu;
          bag[side][1] += amt;
          var seen = S.cl['seen_' + side] || (S.cl['seen_' + side] = {});
          if (!seen[ck2]) { seen[ck2] = 1; bag[side][0] += 1; }
          if (isCur) {
            var t = S.cl.cur[ck2] || (S.cl.cur[ck2] = { n: String(p['거래처명']).trim(), amt: 0, cnt: 0 });
            t.amt += amt; t.cnt += 1;
          }
        }
      }
      if (amt > 0 && (isCur || same)) {
        var k = isCur ? 'cur' : 'prev';
        for (var i = 0; i < BUCKETS.length; i++) {
          if (amt < BUCKETS[i].max) { S.amt[k][i].n += 1; S.amt[k][i].sum += amt; break; }
        }
        S.avg[k][0] += amt; S.avg[k][1] += 1;
      }
    });
    return S;
  }

  // ── 요약 칸 ──────────────────────────────────────────────────────
  function renderStats(S) {
    var months = CM + 1;
    var avgCur = S.rev.cur / months, avgPrev = S.rev.prevSame / months;
    $('stStats').innerHTML =
      '<div class="gw-stat gw-st-main"><div class="k">' + CUR + '년 매출 · 1월~오늘</div>' +
        '<div class="v">' + esc(eok(S.rev.cur)) + '</div><div class="s">' + delta(S.rev.cur, S.rev.prevSame, eok) + '</div></div>' +
      '<div class="gw-stat"><div class="k">' + CUR + '년 확정 공사</div>' +
        '<div class="v">' + S.cnt.cur.toLocaleString('ko-KR') + ' <small>건</small></div>' +
        '<div class="s">' + delta(S.cnt.cur, S.cnt.prevSame, function (v) { return v.toLocaleString('ko-KR') + '건'; }) + '</div></div>' +
      '<div class="gw-stat"><div class="k">월 평균 매출 · ' + months + '개월</div>' +
        '<div class="v">' + esc(eok(avgCur)) + '</div><div class="s"><span class="gw-st-vs">작년 같은 기간 월 평균 ' + esc(eok(avgPrev)) + '</span></div></div>' +
      '<div class="gw-stat"><div class="k">미수금 · ' + CUR + '년 확정분</div>' +
        '<div class="v">' + esc(eok(S.out.cur)) + '</div><div class="s"><span class="gw-st-vs">' + PREV + '년 확정분 ' + esc(eok(S.out.prev)) + '</span></div></div>';
  }

  // ── 그래프 ───────────────────────────────────────────────────────
  var TICK = '#6b7684', GRID = '#eef0f3';
  function axisEok() {
    return { beginAtZero: true, grid: { color: GRID }, border: { display: false }, ticks: { callback: function (v) { return v + '억'; }, color: TICK } };
  }
  function tipEok(ctx) {
    var v = ctx.chart.options.indexAxis === 'y' ? ctx.parsed.x : ctx.parsed.y;
    return ' ' + ctx.dataset.label + ' ' + (v == null ? '-' : v.toLocaleString('ko-KR', { maximumFractionDigits: 2 }) + '억');
  }
  function draw(id, cfg) {
    if (charts[id]) charts[id].destroy();
    var c = $(id);
    if (!c || typeof Chart === 'undefined') return;
    var o = cfg.options || {};
    cfg.options = Object.assign({ responsive: true, maintainAspectRatio: false, animation: false }, o);
    cfg.options.plugins = Object.assign({ legend: { display: false }, tooltip: { callbacks: { label: tipEok } } }, o.plugins || {});
    charts[id] = new Chart(c.getContext('2d'), cfg);
  }
  function faded(hex) { return /^#[0-9a-f]{6}$/i.test(hex) ? hex + '66' : hex; }

  function renderMonth(S) {
    var cur = S.month.cur.map(function (v, i) { return i <= CM ? e2(v) : null; });
    draw('stMonth', {
      type: 'bar',
      data: { labels: MON, datasets: [
        { label: PREV + '년', data: S.month.prev.map(e2), backgroundColor: C_PREV, borderRadius: 4, order: 2 },
        { label: CUR + '년', data: cur, order: 1, borderRadius: 4,
          // 이번 달은 아직 진행 중 — 옅게 + 테두리
          backgroundColor: cur.map(function (v, i) { return i === CM ? faded(C_CUR) : C_CUR; }),
          borderColor: C_CUR, borderWidth: cur.map(function (v, i) { return i === CM ? 1.5 : 0; }) }
      ] },
      options: {
        scales: { y: axisEok(), x: { grid: { display: false }, ticks: { color: TICK } } },
        plugins: { tooltip: { callbacks: {
          label: function (ctx) { return tipEok(ctx) + (ctx.datasetIndex === 1 && ctx.dataIndex === CM ? ' (' + CD + '일까지)' : ''); },
          afterBody: function (items) {
            if (!items.length || items[0].dataIndex !== CM) return '';
            return '작년 ' + (CM + 1) + '월 1~' + CD + '일 ' + e2(S.month.prevToDay) + '억';
          },
          footer: function () { return '누르면 확정한 공사 목록'; }
        } } },
        onHover: function (ev, els) { ev.native.target.style.cursor = els.length ? 'pointer' : 'default'; },
        onClick: function (ev, els, chart) {
          var hit = els.length ? els : chart.getElementsAtEventForMode(ev.native, 'index', { intersect: false }, false);
          if (!hit.length) return;
          var i = hit[0].index;
          var y = els.length ? (els[0].datasetIndex === 1 ? CUR : PREV) : (i <= CM ? CUR : PREV);
          if (y === CUR && i > CM) y = PREV;
          openMonth(y, i, $('stMonthList'));
        }
      }
    });
    $('stMonth').setAttribute('aria-label', '월별 매출 — ' + MON.map(function (m, i) {
      return m + ' ' + CUR + '년 ' + (cur[i] == null ? '-' : cur[i] + '억' + (i === CM ? '(' + CD + '일까지)' : '')) + ', ' + PREV + '년 ' + e2(S.month.prev[i]) + '억';
    }).join('; '));
  }

  function renderCompany(S) {
    var row = function (key, name) {
      return '<div class="gw-st-co-row"><span class="sw ' + key + '" aria-hidden="true"></span><span class="n">' + name + '</span>' +
        '<span class="v">' + esc(eok(S.co.curT[key])) + '</span>' +
        '<span class="s">' + delta(S.co.curT[key], S.co.prevT[key], eok) + '</span></div>';
    };
    $('stCoNums').innerHTML = row('g', '글로벌') + row('r', '글로벌그룹');
    var labels = MON.slice(0, CM + 1);
    draw('stCoMonth', {
      type: 'bar',
      data: { labels: labels, datasets: [
        { label: '글로벌', data: S.co.cur.g.slice(0, CM + 1).map(e2), backgroundColor: C_G, borderRadius: 2, stack: 'a' },
        { label: '글로벌그룹', data: S.co.cur.r.slice(0, CM + 1).map(e2), backgroundColor: C_R, borderRadius: 2, stack: 'a' }
      ] },
      options: { scales: { y: Object.assign(axisEok(), { stacked: true }), x: { stacked: true, grid: { display: false }, ticks: { color: TICK } } } }
    });
    $('stCoMonth').setAttribute('aria-label', CUR + '년 사업자별 월 매출 — ' + labels.map(function (m, i) {
      return m + ' 글로벌 ' + e2(S.co.cur.g[i]) + '억, 글로벌그룹 ' + e2(S.co.cur.r[i]) + '억';
    }).join('; '));
  }

  function renderCum(S) {
    var ys = YEARS.filter(function (y) { return S.ym[y].some(function (v) { return v > 0; }); });
    var style = function (y) {
      if (y === CUR) return { c: C_CUR, w: 3 };
      if (y === PREV) return { c: C_R, w: 2 };
      return { c: C_OLD[Math.max(0, Math.min(1, y - (CUR - 3)))], w: 1.5 };
    };
    var sets = ys.map(function (y) {
      var run = 0, st = style(y);
      return { label: y + '년', data: S.ym[y].map(function (v, i) { run += v; return y === CUR && i > CM ? null : e2(run); }),
        borderColor: st.c, backgroundColor: st.c, borderWidth: st.w, pointRadius: 0, pointHoverRadius: 4, tension: 0.2,
        order: y === CUR ? 0 : 1 };
    });
    draw('stCum', {
      type: 'line',
      data: { labels: MON, datasets: sets },
      options: { interaction: { mode: 'index', intersect: false },
        scales: { y: axisEok(), x: { grid: { display: false }, ticks: { color: TICK } } } }
    });
    $('stCumLegend').innerHTML = ys.slice().reverse().map(function (y) {
      return '<span class="ln" style="background:' + style(y).c + '"></span>' + y + '년';
    }).join('');
    $('stCum').setAttribute('aria-label', '해마다 누적 매출 — ' + ys.map(function (y) {
      var t = S.ym[y].reduce(function (a, v, i) { return a + (y === CUR && i > CM ? 0 : v); }, 0);
      return y + '년 ' + (y === CUR ? (CM + 1) + '월 ' + CD + '일까지 ' : '') + e2(t) + '억';
    }).join('; ') + '; 작년 같은 날짜까지 ' + e2(S.rev.prevSame) + '억');
  }

  function bars(a, b, max) {   // 표 안 작은 막대 — 올해(주황)·작년 같은 기간(회색)
    var w = function (v) { return max ? Math.max(v > 0 ? 1 : 0, Math.round(v / max * 100)) : 0; };
    return '<div class="gw-st-bars" aria-hidden="true"><span class="c" style="width:' + w(a) + '%"></span>' +
      (b == null ? '' : '<span class="p" style="width:' + w(b) + '%"></span>') + '</div>';
  }

  function renderManagers(S) {
    var list = Object.keys(S.mgr).map(function (k) { var m = S.mgr[k]; return { n: k, cur: m.cur, prev: m.prev, cnt: m.n }; })
      .filter(function (x) { return x.cur > 0 || x.prev > 0; })
      .sort(function (a, b) { return b.cur - a.cur || b.prev - a.prev; });
    var max = list.reduce(function (a, x) { return Math.max(a, x.cur, x.prev); }, 0);
    var tc = 0, tp = 0, tn = 0;
    var body = list.map(function (x) {
      tc += x.cur; tp += x.prev; tn += x.cnt;
      return '<tr' + (x.cur ? '' : ' class="muted"') + '><th scope="row">' + esc(x.n) + '</th>' +
        '<td class="gw-st-barcell">' + bars(x.cur, x.prev, max) + '</td>' +
        '<td class="n">' + (x.cur ? esc(eok(x.cur)) : '-') + '</td><td class="n gw-st-pv">' + (x.prev ? esc(eok(x.prev)) : '-') + '</td>' +
        '<td class="c">' + arrow(x.cur, x.prev) + '</td><td class="c">' + x.cnt.toLocaleString('ko-KR') + '</td></tr>';
    }).join('');
    $('stMgr').innerHTML =
      '<thead><tr><th scope="col">담당자</th><th scope="col" class="gw-st-barcell"><span class="visually-hidden">비교 막대</span></th>' +
        '<th scope="col">' + CUR + '년</th><th scope="col">작년 같은 기간</th><th scope="col">작년 대비</th><th scope="col">건수</th></tr></thead>' +
      '<tbody>' + (body || '<tr><td colspan="6" class="gw-st-empty">영업 담당자 매출이 없어요.</td></tr>') + '</tbody>' +
      (list.length ? '<tfoot><tr><th scope="row">합계</th><td class="gw-st-barcell"></td><td class="n">' + esc(eok(tc)) + '</td>' +
        '<td class="n gw-st-pv">' + esc(eok(tp)) + '</td><td class="c">' + arrow(tc, tp) + '</td><td class="c">' + tn.toLocaleString('ko-KR') + '</td></tr></tfoot>' : '');
  }

  function renderChannels(S) {
    var all = Object.keys(S.ch).map(function (k) { return { n: k, amt: S.ch[k].amt, cnt: S.ch[k].n }; })
      .sort(function (a, b) { return b.amt - a.amt; });
    // 8개가 넘으면 작은 것은 '그 밖'으로
    var list = all.length > 8 ? all.slice(0, 7) : all;
    if (all.length > 8) {
      var rest = all.slice(7).reduce(function (a, x) { a.amt += x.amt; a.cnt += x.cnt; return a; }, { n: '그 밖', amt: 0, cnt: 0 });
      list.push(rest);
    }
    var total = all.reduce(function (a, x) { return a + x.amt; }, 0);
    var max = list.reduce(function (a, x) { return Math.max(a, x.amt); }, 0);
    $('stCh').innerHTML =
      '<thead><tr><th scope="col">경로</th><th scope="col">매출</th><th scope="col">비중</th><th scope="col">건수</th><th scope="col">건당 평균</th></tr></thead>' +
      '<tbody>' + (list.map(function (x) {
        var share = total ? Math.round(x.amt / total * 100) : 0;
        return '<tr><th scope="row">' + esc(x.n) + '</th><td class="n">' + esc(eok(x.amt)) + '</td>' +
          '<td class="gw-st-share">' + bars(x.amt, null, max) + '<span>' + share + '%</span></td>' +
          '<td class="c">' + x.cnt.toLocaleString('ko-KR') + '</td><td class="n">' + (x.cnt ? esc(man(x.amt / x.cnt)) : '-') + '</td></tr>';
      }).join('') || '<tr><td colspan="5" class="gw-st-empty">올해 확정한 공사가 없어요.</td></tr>') + '</tbody>';
  }

  function renderClients(S) {
    var C = S.cl;
    var max = Math.max(C.rep.cur[1], C.rep.prev[1], C.neu.cur[1], C.neu.prev[1]);
    var named = C.rep.cur[1] + C.neu.cur[1];
    var row = function (bag, label) {
      return '<div class="gw-st-cl-row"><div class="gw-st-cl-top"><span class="n">' + label + '</span>' +
          '<span class="v">' + esc(eok(bag.cur[1])) + ' <small>' + bag.cur[0].toLocaleString('ko-KR') + '곳</small></span></div>' +
        bars(bag.cur[1], bag.prev[1], max) +
        '<div class="gw-st-cl-sub"><span class="gw-st-vs">' + (named ? '올해 거래처 매출의 ' + Math.round(bag.cur[1] / named * 100) + '%' : '') + '</span>' +
          '<span>' + arrow(bag.cur[1], bag.prev[1]) + ' <span class="gw-st-vs">작년 같은 기간 ' + esc(eok(bag.prev[1])) +
          ' · ' + bag.prev[0].toLocaleString('ko-KR') + '곳</span></span></div></div>';
    };
    $('stClSplit').innerHTML = row(C.rep, '다시 맡긴 거래처') + row(C.neu, '새 거래처');
    var top = Object.keys(C.cur).map(function (k) { return C.cur[k]; })
      .sort(function (a, b) { return b.amt - a.amt; }).slice(0, 5);
    var topSum = top.reduce(function (a, x) { return a + x.amt; }, 0);
    $('stClShare').textContent = S.rev.cur ? '올해 매출의 ' + Math.round(topSum / S.rev.cur * 100) + '%' : '';
    $('stClTop').innerHTML = '<thead><tr><th scope="col">거래처</th><th scope="col">매출</th><th scope="col">건수</th></tr></thead><tbody>' +
      (top.map(function (x) {
        return '<tr><th scope="row" class="gw-st-dclient"><a href="/projects?search=' + encodeURIComponent(x.n) + '&amp;fresh=1" target="_blank" rel="noopener">' + esc(x.n) + '</a></th>' +
          '<td class="n">' + esc(eok(x.amt)) + '</td><td class="c">' + x.cnt.toLocaleString('ko-KR') + '</td></tr>';
      }).join('') || '<tr><td colspan="3" class="gw-st-empty">올해 확정한 공사가 없어요.</td></tr>') + '</tbody>';
    $('stClNote').textContent = '처음 맡긴 해는 시트에 남은 기록(2023년부터)으로 따져요.' +
      (C.skip[0] ? ' 거래처 이름 대신 \'온라인\'·\'전화\' 같은 값이 적힌 공사 ' + C.skip[0].toLocaleString('ko-KR') + '건(' + eok(C.skip[1]) + ')은 뺐어요.' : '');
  }

  function renderAmount(S) {
    var ac = S.avg.cur, ap = S.avg.prev;
    $('stAmtNote').innerHTML = '건당 평균 <b>' + (ac[1] ? esc(man(ac[0] / ac[1])) + ' 원' : '-') + '</b>' +
      ' <span class="gw-st-vs">· 작년 같은 기간 ' + (ap[1] ? esc(man(ap[0] / ap[1])) + ' 원' : '-') + '</span>';
    var tot = { cur: ac[0], prev: ap[0] };
    draw('stAmt', {
      type: 'bar',
      data: { labels: BUCKETS.map(function (b) { return b.lines; }), datasets: [
        { label: CUR + '년', data: S.amt.cur.map(function (b) { return b.n; }), backgroundColor: C_CUR, borderRadius: 4 },
        { label: '작년 같은 기간', data: S.amt.prev.map(function (b) { return b.n; }), backgroundColor: C_PREV, borderRadius: 4 }
      ] },
      options: {
        scales: { y: { beginAtZero: true, grid: { color: GRID }, border: { display: false }, ticks: { precision: 0, color: TICK, callback: function (v) { return v + '건'; } } },
          x: { grid: { display: false }, ticks: { color: TICK, autoSkip: false, maxRotation: 0 } } },
        plugins: { tooltip: { callbacks: { title: function (items) { return items.length ? BUCKETS[items[0].dataIndex].label : ''; }, label: function (ctx) {
          var k = ctx.datasetIndex === 0 ? 'cur' : 'prev', b = S.amt[k][ctx.dataIndex];
          var share = tot[k] ? Math.round(b.sum / tot[k] * 100) : 0;
          return ' ' + ctx.dataset.label + ' ' + b.n.toLocaleString('ko-KR') + '건 · ' + eok(b.sum) + ' (매출의 ' + share + '%)';
        } } } }
      }
    });
    $('stAmt').setAttribute('aria-label', '공사 금액 구간별 건수 — ' + BUCKETS.map(function (b, i) {
      return b.label + ' ' + CUR + '년 ' + S.amt.cur[i].n + '건(' + eok(S.amt.cur[i].sum) + '), 작년 같은 기간 ' + S.amt.prev[i].n + '건(' + eok(S.amt.prev[i].sum) + ')';
    }).join('; '));
  }

  function renderCharts(S) {
    palette();
    renderMonth(S);
    renderCompany(S);
    renderCum(S);
    renderAmount(S);
  }

  // ── 오른쪽 창: 그 달 확정 공사 ────────────────────────────────────
  var opener = null, shown = null;
  function closeDrawer() {
    var box = $('stDrawer');
    box.hidden = true;
    document.body.classList.remove('gw-drawer-open');
    shown = null;
    if (opener && document.contains(opener)) opener.focus();
  }
  function trapTab(e) {
    var box = $('stDrawer');
    if (e.key !== 'Tab' || box.hidden) return;
    var panel = box.querySelector('.gw-drawer-panel');
    var items = Array.prototype.filter.call(
      panel.querySelectorAll('a[href], button:not([disabled]), [tabindex]:not([tabindex="-1"])'),
      function (el) { return el.offsetParent !== null; });
    if (!items.length) return;
    var first = items[0], last = items[items.length - 1], c = document.activeElement;
    if (!panel.contains(c)) { e.preventDefault(); first.focus(); return; }
    if (e.shiftKey && (c === first || c === $('stDrawerTitle'))) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && c === last) { e.preventDefault(); first.focus(); }
  }
  function stepMonth(y, m, step) {
    m += step;
    if (m < 0) { m = 11; y -= 1; } else if (m > 11) { m = 0; y += 1; }
    if (y < PREV || (y === CUR && m > CM) || y > CUR) return null;
    return { y: y, m: m };
  }
  function openMonth(y, m, from) {
    if (!DATA) return;
    var box = $('stDrawer');
    if (box.hidden) opener = from || document.activeElement;
    shown = { y: y, m: m };
    var rows = (DATA.rows[y + '-' + m] || []).slice().sort(function (a, b) { return b.amt - a.amt; });
    var sum = rows.reduce(function (a, r) { return a + r.amt; }, 0);
    var prevM = stepMonth(y, m, -1), nextM = stepMonth(y, m, 1);
    var partial = y === CUR && m === CM;
    $('stDrawerTitle').textContent = y + '년 ' + (m + 1) + '월 확정 공사';
    $('stDrawerBody').innerHTML =
      '<div class="gw-st-dnav">' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-step="-1"' + (prevM ? '' : ' disabled') + '><i class="fas fa-chevron-left me-1" aria-hidden="true"></i>이전 달</button>' +
        '<p class="gw-st-dsum" aria-live="polite"><b>' + rows.length.toLocaleString('ko-KR') + '건 · ' + esc(eok(sum)) + '</b>' +
          (partial ? ' <span class="gw-st-vs">' + CD + '일까지</span>' : '') + '</p>' +
        '<button type="button" class="btn btn-sm btn-outline-secondary" data-step="1"' + (nextM ? '' : ' disabled') + '>다음 달<i class="fas fa-chevron-right ms-1" aria-hidden="true"></i></button>' +
      '</div>' +
      (rows.length ?
        '<p class="gw-st-note">금액이 큰 순서예요. 거래처를 누르면 새 탭에서 그 공사를 열어요.</p>' +
        '<div class="gw-table-wrap"><table class="gw-table gw-st-dtable"><thead><tr>' +
          '<th scope="col">확정일</th><th scope="col">거래처</th><th scope="col">담당자</th><th scope="col" class="gw-st-dco">사업자</th><th scope="col">금액</th>' +
        '</tr></thead><tbody>' + rows.map(function (r) {
          var name = esc(r.client || r.code || '(이름 없음)');
          var cell = r.code ? '<a href="/projects?search=' + encodeURIComponent(r.code) + '&amp;fresh=1" target="_blank" rel="noopener">' + name + '</a>' : name;
          return '<tr><td class="c">' + (m + 1) + '/' + r.day + '</td><td class="gw-st-dclient">' + cell +
            (r.code ? '<small>' + esc(r.code) + '</small>' : '') + '</td><td class="c">' + esc(r.who || '-') + '</td>' +
            '<td class="c gw-st-dco">' + esc(r.co || '-') + '</td><td class="n">' + esc(man(r.amt)) + '</td></tr>';
        }).join('') + '</tbody></table></div>'
        : '<p class="gw-st-empty">이 달에 확정한 공사가 없어요.</p>');
    $('stDrawerBody').querySelectorAll('[data-step]').forEach(function (b) {
      b.addEventListener('click', function () {
        var t = stepMonth(shown.y, shown.m, +b.getAttribute('data-step'));
        if (t) { openMonth(t.y, t.m); var again = $('stDrawerBody').querySelector('[data-step="' + b.getAttribute('data-step') + '"]:not([disabled])'); (again || $('stDrawerTitle')).focus(); }
      });
    });
    if (box.hidden) {
      box.hidden = false;
      document.body.classList.add('gw-drawer-open');
      $('stDrawerTitle').focus();
    }
  }

  // ── 불러오기 ─────────────────────────────────────────────────────
  function load() {
    var btn = $('stRefresh');
    if (btn) btn.disabled = true;
    Promise.all([
      getJson('/api/projects/list'),
      getJson('/api/staff-directory').catch(function (e) {
        if (window.console) console.warn('[매출 통계] 직원 명단 못 불러옴', e);
        return null;
      })
    ]).then(function (res) {
      var j = res[0];
      var projects = Array.isArray(j) ? j : (Array.isArray(j.data) ? j.data : []);
      var staffOk = !!(res[1] && res[1].ok !== false && Array.isArray(res[1].non_sales));
      setFoot(staffOk);
      var S = DATA = compute(projects, staffOk ? res[1].non_sales : []);
      renderStats(S);
      renderManagers(S);
      renderChannels(S);
      renderClients(S);
      if (typeof Chart === 'undefined') {
        document.querySelectorAll('.gw-st-chart').forEach(function (el) { el.innerHTML = '<div class="gw-empty">그래프 도구를 불러오지 못했어요. 새로 고쳐 주세요.</div>'; });
        return;
      }
      renderCharts(S);
    }).catch(function (e) {
      $('stStats').innerHTML = '<div class="gw-stat"><div class="k">매출 통계</div><div class="v gw-st-err">' + esc(e.message || '불러오지 못했어요.') + '</div></div>';
    }).then(function () { if (btn) btn.disabled = false; });
  }

  layout();
  if ($('stRefresh')) $('stRefresh').addEventListener('click', load);
  $('stMonthList').addEventListener('click', function () { openMonth(CUR, CM, this); });
  $('stDrawer').addEventListener('click', function (ev) { if (ev.target.closest('[data-close]')) closeDrawer(); });
  document.addEventListener('keydown', function (ev) {
    if ($('stDrawer').hidden) return;
    if (ev.key === 'Escape') closeDrawer();
    else trapTab(ev);
  });
  load();
})();
