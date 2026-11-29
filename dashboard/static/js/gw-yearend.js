/* 그룹웨어 연말정산 — 직원(mode 'me')·경영지원 현황판(mode 'admin').
   간소화 자료는 ① 홈택스 일괄제공 동의 ② PDF 직접 업로드 둘 다 받는다. 계산·신고는 세무사. */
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

  var CFG = window.GW_YE || {};

  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function api(url, opts) {
    opts = opts || {};
    var init = { method: opts.method || 'GET', credentials: 'same-origin' };
    if (opts.form) { init.body = opts.form; }
    else if (opts.body) { init.headers = { 'Content-Type': 'application/json' }; init.body = JSON.stringify(opts.body); }
    return fetch(url, init).then(function (r) {
      return jsonOrEnd(r).then(function (j) {
        if (!r.ok || j.success === false) {
          var err = new Error(j.message || ('처리하지 못했습니다 (' + r.status + ')'));
          err.status = r.status;      // 409 = 그 사이 상태가 바뀜 → 현황판을 새로 불러옴(11-24 조용한 실패 점검)
          throw err;
        }
        return j;
      });
    });
  }

  function md(s) {
    if (!s) return '';
    var p = s.slice(0, 10).split('-');
    return Number(p[1]) + '월 ' + Number(p[2]) + '일';
  }

  function kb(n) {
    if (!n) return '';
    return n >= 1048576 ? (Math.round(n / 104857.6) / 10) + 'MB' : Math.max(1, Math.round(n / 1024)) + 'KB';
  }

  function badge(status, label) {
    var cls = { draft: 'gw-badge-resigned', submitted: 'gw-badge-leave', returned: 'gw-badge-reject', done: 'gw-badge-active' }[status] || 'gw-badge-resigned';
    return '<span class="gw-badge ' + cls + '">' + esc(label) + '</span>';
  }

  function docList(docs, deletable) {
    if (!docs.length) return '';
    return '<ul class="gw-ye-files">' + docs.map(function (d) {
      return '<li><i class="fas fa-file-alt" aria-hidden="true"></i> <a href="/api/hr/documents/' + d.id + '?view=1" target="_blank" rel="noopener">' +
        esc(d.file_name) + '</a> <span class="text-muted">' + kb(d.size) + '</span>' +
        (deletable ? ' <button type="button" class="btn btn-sm btn-link text-danger p-0 ms-1" data-ye-del="' + d.id + '" aria-label="' + esc(d.file_name) + ' 삭제">삭제</button>' : '') + '</li>';
    }).join('') + '</ul>';
  }

  // 저장·제출 결과만 낭독기에 짧게 알림(화면 전체 aria-live 는 다시 그릴 때마다 통째로 읽혀 뺐음).
  // 같은 말을 연달아 넣어도 다시 읽히게 한 번 비웠다가 넣음
  function announce(msg) {
    var sr = document.getElementById('yeSr');
    if (!sr) return;
    sr.textContent = '';
    setTimeout(function () { sr.textContent = msg; }, 60);
  }

  function uploader(kind, label, multiple) {
    return '<form class="gw-doc-upload" data-ye-up="' + kind + '">' +
      '<input type="file" class="form-control form-control-sm" name="file" ' + (multiple ? 'multiple ' : '') +
      'accept=".pdf,.jpg,.jpeg,.png,.heic" aria-label="' + esc(label) + '">' +
      '<button type="submit" class="btn btn-sm btn-outline-primary">업로드</button>' +
      '<span class="gw-form-error" role="alert"></span></form>';
  }

  // ── 직원 ─────────────────────────────────────────
  if (CFG.mode === 'me') {
    var box = document.getElementById('yeBox');
    var data = null;

    var load = function () {
      return api('/api/yearend/me').then(function (j) { data = j.ye; render(); })
        .catch(function (e) { box.innerHTML = '<div class="gw-empty">' + esc(e.message) + '</div>'; });
    };

    var submitting = false;   // 제출 중엔 앞서 보낸 저장 결과로 화면을 다시 그리지 않음(늦게 온 응답이 제출 화면을 덮지 않게)

    // quiet: 글 칸 저장 — 화면을 다시 그리지 않음. 칸에서 바로 [제출하기]를 누르면 change(저장)가 먼저 일어나는데,
    // 그때 다시 그리면 누르던 단추가 바뀌어 클릭이 사라졌음
    var save = function (patch, quiet) {
      return api('/api/yearend/me', { method: 'POST', body: patch }).then(function (j) {
        if (submitting) return;
        data = j.ye;
        if (!quiet) render();
        announce('저장했어요.');
      }).catch(function (e) { if (submitting) return; window.alert(e.message); load(); });
    };

    var guideBulk = '<ol class="gw-ye-steps">' +
      '<li>회사가 1월 초에 홈택스에 연말정산 대상자 명단을 등록해요.</li>' +
      '<li>홈택스(또는 손택스 앱) → 연말정산 간소화 → <b>간소화자료 일괄제공</b>에서 회사 제공에 <b>동의</b>해 주세요.</li>' +
      '<li>부양가족 공제를 받으면 부양가족도 홈택스에서 <b>자료 제공 동의</b>를 해 둬야 함께 넘어가요.</li>' +
      '<li>동의했으면 아래에 체크해 주세요. 자료는 국세청이 회사·세무사에 바로 보내요.</li></ol>';
    var guidePdf = '<ol class="gw-ye-steps">' +
      '<li>홈택스(또는 손택스 앱) → 연말정산 간소화에서 자료를 조회해요.</li>' +
      '<li><b>한 번에 내려받기</b>로 PDF를 받아 아래에 업로드해 주세요(부양가족 자료 포함).</li></ol>';

    var render = function () {
      var v = data, s = v.submission, season = v.season;
      var open = season.status === 'open';
      var editable = open && (s.status === 'draft' || s.status === 'returned');
      document.getElementById('yeTitle').textContent = v.year + '년 귀속 연말정산';
      var h = '';

      h += '<div class="gw-panel gw-ye-head"><div>' + badge(s.status, s.status_label) +
        ' <span class="gw-ye-season">' + esc(season.status_label) + (season.due_date ? ' · 마감 ' + esc(md(season.due_date)) : '') + '</span></div>' +
        (season.notice ? '<div class="gw-ye-notice">' + esc(season.notice) + '</div>' : '') + '</div>';

      if (s.status === 'returned' && s.returned_reason) {
        h += '<div class="gw-callout gw-callout-warn"><b>보완 요청</b> · ' + esc(s.returned_reason) + '</div>';
      }

      if (!open) {
        h += '<div class="gw-panel"><h2 class="gw-panel-title">' + (season.status === 'closed' ? '연말정산 자료 받기가 끝났어요' : '1월에 시작해요') + '</h2>' +
          '<p class="gw-panel-desc">' + (season.status === 'closed' ? '결과(원천징수영수증)가 나오면 아래와 내 정보 → 서류에 올라와요.' :
            '홈택스 간소화 자료는 1월 15일쯤 열려요. 미리 홈택스(손택스) 로그인 방법을 확인해 두고, 부양가족 공제를 받을 분은 부양가족 자료 제공 동의를 받아 두세요.') + '</p>' +
          '<details><summary class="gw-log">간소화 자료 내는 두 가지 방법 미리 보기</summary><div class="gw-sec-title">① 홈택스 일괄제공 동의</div>' + guideBulk +
          '<div class="gw-sec-title">② PDF 직접 업로드</div>' + guidePdf + '</details></div>';
      } else {
        // 1. 방법
        h += '<div class="gw-panel"><h2 class="gw-panel-title">1. 간소화 자료 내는 방법</h2><div class="gw-ye-methods">' +
          '<label class="gw-ye-method' + (s.method === 'bulk' ? ' on' : '') + '"><input type="radio" name="yeMethod" value="bulk"' + (s.method === 'bulk' ? ' checked' : '') + (editable ? '' : ' disabled') + '>' +
          '<span><b>홈택스 일괄제공 동의</b> <span class="gw-badge gw-badge-active">추천</span><br><small>동의만 하면 국세청이 회사로 바로 보내요</small></span></label>' +
          '<label class="gw-ye-method' + (s.method === 'pdf' ? ' on' : '') + '"><input type="radio" name="yeMethod" value="pdf"' + (s.method === 'pdf' ? ' checked' : '') + (editable ? '' : ' disabled') + '>' +
          '<span><b>간소화 PDF 직접 업로드</b><br><small>홈택스에서 받은 PDF를 올려요</small></span></label></div>';
        if (s.method === 'bulk') {
          h += guideBulk +
            '<label class="gw-ye-check"><input type="checkbox" id="yeBulk"' + (s.bulk_consent ? ' checked' : '') + (editable ? '' : ' disabled') + '> 홈택스에서 회사 자료 제공에 동의했어요</label>' +
            '<label class="gw-ye-check"><input type="checkbox" id="yeFamCon"' + (s.family_consent ? ' checked' : '') + (editable ? '' : ' disabled') + '> 부양가족도 자료 제공 동의를 받았어요 <span class="text-muted">(부양가족 공제를 받는 경우)</span></label>';
        } else if (s.method === 'pdf') {
          h += guidePdf + docList(v.simple_docs, editable) + (editable ? uploader('simple', '간소화 PDF', false) : '');
        }
        h += '</div>';

        // 2. 부양가족 — 인사카드 가족은 비상연락망이라 여기 보이지 않는다(11-19). 공제 대상은 본인이 적는다.
        h += '<div class="gw-panel"><h2 class="gw-panel-title">2. 부양가족 공제</h2>' +
          '<p class="gw-panel-desc">공제받을 부양가족이 작년과 같은지 골라 주세요. 처음 받거나 바뀌었으면 이름·관계를 적어 주세요. ' +
          '인사카드의 비상연락망은 공제에 쓰이지 않아요.</p>';
        h += '<div class="gw-ye-methods">' +
          '<label class="gw-ye-method sm' + (s.family_status === 'none' ? ' on' : '') + '"><input type="radio" name="yeFam" value="none"' + (s.family_status === 'none' ? ' checked' : '') + (editable ? '' : ' disabled') + '> 작년과 같아요(변경 없음)</label>' +
          '<label class="gw-ye-method sm' + (s.family_status === 'changed' ? ' on' : '') + '"><input type="radio" name="yeFam" value="changed"' + (s.family_status === 'changed' ? ' checked' : '') + (editable ? '' : ' disabled') + '> 바뀌었거나 처음이에요</label></div>';
        if (s.family_status === 'changed') {
          h += '<textarea class="form-control form-control-sm mt-2" id="yeFamNote" rows="2" maxlength="1000" aria-label="바뀐 부양가족 내용" placeholder="예: 배우자, 자녀(2026년 6월 출생) 새로 추가, 어머니 기본공제 추가"' + (editable ? '' : ' disabled') + '>' + esc(s.family_note || '') + '</textarea>';
        }
        h += '</div>';

        // 3. 추가 증빙
        h += '<div class="gw-panel"><h2 class="gw-panel-title">3. 추가 증빙 <span class="gw-panel-sub">해당될 때만</span></h2>' +
          '<p class="gw-panel-desc">간소화에 안 나오는 것: 월세 계약서·이체 내역, 안경·교복 영수증, 간소화에 빠진 의료비·기부금 영수증 등</p>' +
          docList(v.extra_docs, editable) + (editable ? uploader('extra', '추가 증빙', true) : '') +
          '<textarea class="form-control form-control-sm mt-2" id="yeNote" rows="2" maxlength="1000" aria-label="경영지원·세무사에 전할 말" placeholder="경영지원·세무사에 전할 말(선택)"' + (editable ? '' : ' disabled') + '>' + esc(s.note || '') + '</textarea></div>';

        // 제출
        h += '<div class="gw-panel">';
        if (editable) {
          var probs = v.problems || [];
          // '바뀐 내용을 적어 주세요'는 서버가 맨 마지막에 넣음 → 글을 치는 동안 화면에서 바로 지우고 [제출하기]를 켜려고 표시해 둠
          // (내용이 이미 있으면 숨긴 채로 하나 넣어 둬, 다 지웠을 때 다시 보이게)
          var famProb = s.family_status === 'changed' && !(s.family_note || '').trim();
          h += '<ul class="gw-ye-probs" id="yeProbs"' + (probs.length ? '' : ' hidden') + '>' + probs.map(function (p, i) {
            return '<li' + (famProb && i === probs.length - 1 ? ' data-ye-prob="famnote"' : '') + '>' + esc(p) + '</li>';
          }).join('') +
            (s.family_status === 'changed' && !famProb ? '<li data-ye-prob="famnote" hidden>바뀐 부양가족 내용을 적어 주세요.</li>' : '') + '</ul>' +
            '<p class="gw-panel-desc" id="yeReady"' + (probs.length ? ' hidden' : '') + '>다 됐어요. 제출하면 경영지원이 확인해요.</p>';
          h += '<button type="button" class="btn btn-primary" id="yeSubmit"' + (probs.length ? ' disabled' : '') + '>제출하기</button>';
        } else if (s.status === 'submitted') {
          h += '<p class="gw-panel-desc">' + esc(md(s.submitted_at)) + '에 제출했어요. 경영지원이 확인 중이에요.</p>' +
            '<button type="button" class="btn btn-outline-secondary btn-sm" id="yeReopen">수정하기</button>';
        } else if (s.status === 'done') {
          h += '<p class="gw-panel-desc">경영지원이 확인을 마쳤어요.</p>';
        }
        h += '</div>';
      }

      if (v.result_docs && v.result_docs.length) {
        h += '<div class="gw-panel"><h2 class="gw-panel-title">결과 · 근로소득 원천징수영수증</h2>' + docList(v.result_docs, false) + '</div>';
      }
      var FOC = 'a[href], button, input, select, textarea';
      var ae = document.activeElement, key = null, idx = -1;
      if (ae && box.contains(ae)) {
        key = ae.id ? '#' + ae.id : (ae.name && ae.type === 'radio' ? 'input[name="' + ae.name + '"][value="' + ae.value + '"]' : null);
        idx = Array.prototype.indexOf.call(box.querySelectorAll(FOC), ae);
      }
      box.innerHTML = h;
      bind(editable);
      if (key || idx >= 0) {
        var back = (key && box.querySelector(key)) || (idx >= 0 ? box.querySelectorAll(FOC)[idx] : null);
        if (back && !back.disabled) back.focus({ preventScroll: true });
      }
    };

    var bind = function (editable) {
      if (!editable) {
        var ro = document.getElementById('yeReopen');
        if (ro) ro.addEventListener('click', function () {
          ro.disabled = true;   // 처리 중 두 번 눌리지 않게
          api('/api/yearend/me/reopen', { method: 'POST' }).then(function (j) {
            data = j.ye; render();
            announce('다시 고칠 수 있어요. 고친 뒤 다시 제출해 주세요.');
          }).catch(function (e) {
            window.alert(e.message);
            // 그 사이 경영지원이 완료·보완 요청을 함(409·403) — 지금 상태로 다시 그림(11-29)
            if (e.status === 409 || e.status === 403) load(); else ro.disabled = false;
          });
        });
        return;
      }
      box.querySelectorAll('input[name=yeMethod]').forEach(function (r) {
        r.addEventListener('change', function () { save({ method: r.value }); });
      });
      box.querySelectorAll('input[name=yeFam]').forEach(function (r) {
        r.addEventListener('change', function () { save({ family_status: r.value }); });
      });
      var b = document.getElementById('yeBulk');
      if (b) b.addEventListener('change', function () { save({ bulk_consent: b.checked }); });
      var fc = document.getElementById('yeFamCon');
      if (fc) fc.addEventListener('change', function () { save({ family_consent: fc.checked }); });
      ['yeFamNote', 'yeNote'].forEach(function (id) {
        var el = document.getElementById(id);
        if (el) el.addEventListener('change', function () {
          var patch = {}; patch[id === 'yeNote' ? 'note' : 'family_note'] = el.value; save(patch, true);
        });
      });
      // 바뀐 부양가족 내용: 치는 동안 '적어 주세요' 안내를 지우고 [제출하기]를 켬(저장은 change·제출 때)
      var famNote = document.getElementById('yeFamNote');
      var famLi = box.querySelector('[data-ye-prob="famnote"]');
      if (famNote && famLi) famNote.addEventListener('input', function () {
        famLi.hidden = !!famNote.value.trim();
        var left = Array.prototype.filter.call(box.querySelectorAll('#yeProbs li'), function (li) { return !li.hidden; }).length;
        var ul = document.getElementById('yeProbs'), ready = document.getElementById('yeReady'), sb = document.getElementById('yeSubmit');
        if (ul) ul.hidden = !left;
        if (ready) ready.hidden = !!left;
        if (sb && !submitting) sb.disabled = !!left;
      });
      box.querySelectorAll('[data-ye-del]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          if (!window.confirm('이 파일을 지울까요?')) return;
          api('/api/yearend/me/documents/' + btn.getAttribute('data-ye-del'), { method: 'DELETE' })
            .then(function (j) { data = j.ye; render(); }).catch(function (e) { window.alert(e.message); });
        });
      });
      box.querySelectorAll('form[data-ye-up]').forEach(function (form) {
        form.addEventListener('submit', function (e) {
          e.preventDefault();
          var err = form.querySelector('.gw-form-error');
          var files = Array.prototype.slice.call(form.elements.file.files);
          if (!files.length) { err.textContent = '파일을 골라 주세요.'; return; }
          var big = files.filter(function (f) { return f.size > 8 * 1024 * 1024; });
          if (big.length) { err.textContent = '8MB까지 업로드할 수 있습니다.'; return; }
          var btn = form.querySelector('button'); btn.disabled = true; err.textContent = '';
          var chain = Promise.resolve();
          files.forEach(function (f) {
            chain = chain.then(function () {
              var fd = new FormData(); fd.append('file', f); fd.append('kind', form.getAttribute('data-ye-up'));
              return api('/api/yearend/me/documents', { method: 'POST', form: fd }).then(function (j) { data = j.ye; });
            });
          });
          // 실패: 앞서 올라간 파일까지 맞추려 다시 불러오되, 다시 그린 뒤 같은 칸에 오류를 다시 띄움(바로 지워지지 않게)
          var kind = form.getAttribute('data-ye-up');
          chain.then(render).catch(function (x) {
            var msg = x.message;
            load().then(function () {
              var again = box.querySelector('form[data-ye-up="' + kind + '"] .gw-form-error');
              if (again) again.textContent = msg; else window.alert(msg);
            });
          });
        });
      });
      var sub = document.getElementById('yeSubmit');
      if (sub) sub.addEventListener('click', function () {
        // 메모 칸에 쓰다 바로 누른 경우도 저장
        var patch = {};
        var n = document.getElementById('yeNote'); if (n) patch.note = n.value;
        var fn = document.getElementById('yeFamNote'); if (fn) patch.family_note = fn.value;
        sub.disabled = true;
        submitting = true;
        api('/api/yearend/me', { method: 'POST', body: patch })
          .then(function () { return api('/api/yearend/me/submit', { method: 'POST' }); })
          .then(function (j) {
            submitting = false; data = j.ye; render();
            announce('제출했어요. 경영지원이 확인해요.');
          })
          .catch(function (e) { submitting = false; window.alert(e.message); load(); });
      });
    };

    load();
    return;
  }

  // ── 경영지원 현황판 ───────────────────────────────
  if (CFG.mode !== 'admin') return;
  var root = document.getElementById('yeAdmin');
  var A = null;

  var loadAdmin = function () {
    return api('/api/yearend/admin').then(function (j) { A = j; renderAdmin(); })
      .catch(function (e) { root.innerHTML = '<div class="gw-empty">' + esc(e.message) + '</div>'; });
  };

  var renderAdmin = function () {
    var s = A.season, rows = A.rows;
    document.getElementById('yeAdminTitle').textContent = A.year + '년 귀속 연말정산 현황';
    var cnt = { draft: 0, submitted: 0, returned: 0, done: 0 };
    rows.forEach(function (r) { cnt[r.status] = (cnt[r.status] || 0) + 1; });
    var h = '<div class="gw-panel"><div class="gw-ye-season-form">' +
      '<label>진행 <select class="form-select form-select-sm" id="yeSt">' +
      [['prep', '준비 중(직원에게 안내만)'], ['open', '진행 중(자료 받기)'], ['closed', '마감']].map(function (o) {
        return '<option value="' + o[0] + '"' + (s.status === o[0] ? ' selected' : '') + '>' + o[1] + '</option>';
      }).join('') + '</select></label>' +
      '<label>직원 마감일 <input type="date" class="form-control form-control-sm" id="yeDue" value="' + esc(s.due_date || '') + '"></label>' +
      '<label class="gw-ye-wide">직원 안내 문구 <input class="form-control form-control-sm" id="yeNotice" maxlength="300" value="' + esc(s.notice || '') + '" placeholder="예: 1월 31일까지 꼭 제출해 주세요."></label>' +
      '<button type="button" class="btn btn-sm btn-primary" id="yeSaveSeason">저장</button></div>' +
      '<div class="gw-ye-actions">' +
      '<a class="btn btn-sm btn-outline-secondary" href="/api/yearend/admin/roster.xlsx?year=' + A.year + '" id="yeRoster"><i class="fas fa-file-excel me-1" aria-hidden="true"></i>홈택스 등록 명단(엑셀)</a>' +
      '<a class="btn btn-sm btn-outline-secondary" href="/api/yearend/admin/bundle.zip?year=' + A.year + '" id="yeBundle"><i class="fas fa-file-archive me-1" aria-hidden="true"></i>전체 자료 묶음(세무사 전달용)</a>' +
      '<button type="button" class="btn btn-sm btn-outline-primary" id="yeNotify"' + (s.status === 'open' ? '' : ' disabled aria-describedby="yeNotifyWhy"') + '><i class="fab fa-slack me-1" aria-hidden="true"></i>미제출·보완 대상 슬랙 알림</button>' +
      (s.status === 'open' ? '' : '<span class="gw-log" id="yeNotifyWhy">슬랙 알림은 진행 중일 때만 보낼 수 있어요.</span>') +
      '</div><div class="gw-log mt-1">명단에는 주민등록번호 전체가 들어가요. 명단·묶음을 받으면 기록이 남습니다.</div></div>';

    h += '<div class="gw-stats">' +
      '<div class="gw-stat"><div class="k">전체</div><div class="v">' + rows.length + '명</div></div>' +
      '<div class="gw-stat"><div class="k">제출</div><div class="v">' + cnt.submitted + '명</div></div>' +
      '<div class="gw-stat"><div class="k">완료</div><div class="v">' + cnt.done + '명</div></div>' +
      '<div class="gw-stat"><div class="k">작성 중·보완</div><div class="v">' + (cnt.draft + cnt.returned) + '명</div></div></div>';

    h += '<div class="gw-panel gw-table-wrap"><table class="gw-table gw-appt-table"><thead><tr><th>이름</th><th>상태</th><th>방식</th><th>홈택스 동의</th><th>부양가족</th><th>간소화 PDF</th><th>추가 증빙</th><th>원천징수영수증</th><th>제출</th><th aria-label="처리"></th></tr></thead><tbody>' +
      rows.map(function (r) {
        var method = { bulk: '일괄제공', pdf: 'PDF' }[r.method] || '-';
        var consent = r.method === 'bulk' ? (r.bulk_consent ? '예' : '<span class="text-danger">아직</span>') + (r.family_consent ? ' · 가족 예' : '') : '-';
        // 바뀐 내용을 마우스를 올려야만(title) 보던 것 → 아래에 글자로
        var fam = { none: '변경 없음', changed: '변경 있음' + (r.family_note ? '<br><span class="small text-muted">' + esc(r.family_note) + '</span>' : '') }[r.family_status] || '-';
        // 줄마다 같은 이름 단추 → 낭독기엔 누구 것인지 함께
        var who = esc(r.name);
        var acts = '<a class="btn btn-sm btn-outline-secondary" href="/hr/people#' + r.person_id + '" aria-label="' + who + ' 자료">자료</a>';
        if (r.status === 'submitted') acts += ' <button type="button" class="btn btn-sm btn-outline-success" data-done="' + r.person_id + '" data-name="' + who + '" aria-label="' + who + ' 완료 처리">완료</button>' +
          ' <button type="button" class="btn btn-sm btn-outline-danger" data-return="' + r.person_id + '" aria-label="' + who + ' 보완 요청">보완 요청</button>';
        if (r.status === 'done') acts += ' <button type="button" class="btn btn-sm btn-outline-secondary" data-undone="' + r.person_id + '" data-name="' + who + '" aria-label="' + who + ' 완료 취소">완료 취소</button>';
        // 영수증 업로드: 숨긴 파일 칸을 이름표로 감싸면 Tab 으로 못 가서 키보드로 못 올렸음 → 단추가 숨은 칸을 누름
        acts += ' <button type="button" class="btn btn-sm btn-outline-primary" data-pick="' + r.person_id + '" aria-label="' + who + ' 영수증 업로드">영수증 업로드</button>' +
          '<input type="file" hidden accept=".pdf,.jpg,.jpeg,.png" data-result="' + r.person_id + '" data-name="' + who + '" aria-label="' + esc(r.name) + ' 원천징수영수증 파일">';
        return '<tr><td><b>' + esc(r.name) + '</b><br><span class="text-muted small">' + esc(r.department) + '</span></td><td>' + badge(r.status, r.status_label) +
          (r.returned_reason && r.status === 'returned' ? '<br><span class="small text-muted">' + esc(r.returned_reason) + '</span>' : '') + '</td><td>' + method + '</td><td>' + consent +
          '</td><td>' + fam + '</td><td>' + (r.simple || '-') + '</td><td>' + (r.extra || '-') + '</td><td>' + (r.result || '-') + '</td><td>' + esc(md(r.submitted_at)) + '</td><td class="gw-doc-act">' + acts + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    root.innerHTML = h;
    bindAdmin();
  };

  var post = function (url, body) { return api(url + (url.indexOf('?') < 0 ? '?year=' + A.year : ''), { method: 'POST', body: body }); };
  // 다시 불러온 뒤 결과를 낭독기에 짧게
  var reloadSay = function (msg) { return function () { return loadAdmin().then(function () { announce(msg); }); }; };

  var bindAdmin = function () {
    document.getElementById('yeSaveSeason').addEventListener('click', function () {
      var sb = this;
      var st = document.getElementById('yeSt').value;
      if (st === 'open' && A.season.status !== 'open' && !window.confirm('직원들이 연말정산 자료를 낼 수 있게 엽니다. 계속할까요?')) return;
      // 마감도 확인 — 저장하면 바로 직원 제출·수정이 막힘
      if (st === 'closed' && A.season.status !== 'closed' && !window.confirm('연말정산 자료 받기를 마감합니다. 직원들은 더 이상 제출하거나 고칠 수 없어요. 계속할까요?')) return;
      sb.disabled = true;
      post('/api/yearend/admin/season', { status: st, due_date: document.getElementById('yeDue').value, notice: document.getElementById('yeNotice').value })
        .then(reloadSay('저장했어요.')).catch(function (e) { sb.disabled = false; window.alert(e.message); });
    });
    // 전체 자료 묶음 — 링크로 바로 받으면 빠진 파일이 있어도 모름 → 받아서 저장하고, 서버가 알려 준
    // 빠진 파일 수(X-Missing-Files)가 있으면 안내(11-24 조용한 실패 점검)
    var bl = document.getElementById('yeBundle');
    if (bl) bl.addEventListener('click', function (e) {
      if (bl.getAttribute('aria-busy') === 'true') { e.preventDefault(); return; }
      e.preventDefault();
      bl.setAttribute('aria-busy', 'true'); bl.classList.add('disabled');
      var done = function () { bl.removeAttribute('aria-busy'); bl.classList.remove('disabled'); };
      fetch(bl.getAttribute('href'), { credentials: 'same-origin' }).then(function (r) {
        if (!r.ok) return jsonOrEnd(r).then(function (j) { throw new Error(j.message || ('받지 못했어요 (' + r.status + ')')); });
        if (r.redirected) throw new Error(SESSION_ENDED);   // 로그인 화면을 zip 으로 받지 않게
        var miss = parseInt(r.headers.get('X-Missing-Files') || '0', 10) || 0;
        var cd = r.headers.get('Content-Disposition') || '';
        var m = /filename\*=UTF-8''([^;]+)/i.exec(cd);
        var name = m ? decodeURIComponent(m[1]) : ('연말정산_' + A.year + '귀속_자료.zip');
        return r.blob().then(function (b) {
          var a = document.createElement('a');
          a.href = URL.createObjectURL(b); a.download = name;
          document.body.appendChild(a); a.click(); a.remove();
          setTimeout(function () { URL.revokeObjectURL(a.href); }, 10000);
          return miss;
        });
      }).then(function (miss) {
        done();
        if (miss > 0) {
          window.alert('묶음은 받았는데 파일 ' + miss + '개를 서버에서 찾지 못해 빠졌어요.\n' +
            'zip 안 「누락_파일_목록.txt」에 누구 무슨 서류인지 적어 두었어요. 본인에게 다시 올려 달라고 해 주세요.');
        } else {
          announce('전체 자료 묶음을 받았어요.');
        }
      }).catch(function (err) { done(); window.alert(err.message); });
    });
    var nb = document.getElementById('yeNotify');
    if (nb) nb.addEventListener('click', function () {
      if (!window.confirm('아직 제출하지 않았거나 보완 요청을 받은 직원에게 슬랙 알림을 보낼까요?')) return;
      nb.disabled = true;
      post('/api/yearend/admin/notify', {}).then(function (j) {
        window.alert(j.sent.length + '명에게 알림을 보냈어요.' + (j.skipped.length ? '\n슬랙 알림을 못 보낸 사람(직접 알려 주세요): ' + j.skipped.join(', ') : ''));
        nb.disabled = false;
      }).catch(function (e) { window.alert(e.message); nb.disabled = false; });
    });
    // 처리 중엔 그 줄 단추를 잠가 두 번 누르지 않게
    var busyRow = function (b, on) {
      var cell = b.closest('td') || b.parentElement;
      cell.querySelectorAll('button').forEach(function (x) { x.disabled = on; });
    };
    // 상태 바꾸기 실패 — 409(그 사이 직원이 상태를 바꿈)면 알린 뒤 현황판을 새로 불러 지금 상태를 보여 줌
    var statusFail = function (b) {
      return function (e) {
        window.alert(e.message);
        if (e.status === 409) loadAdmin(); else busyRow(b, false);
      };
    };
    root.querySelectorAll('[data-done]').forEach(function (b) {
      b.addEventListener('click', function () {
        if (!window.confirm(b.getAttribute('data-name') + ' 님 자료 확인을 마치고 「완료」로 바꿀까요?')) return;
        busyRow(b, true);
        post('/api/yearend/admin/' + b.getAttribute('data-done') + '/status', { status: 'done' }).then(reloadSay(b.getAttribute('data-name') + ' 님을 완료로 바꿨어요.'))
          .catch(statusFail(b));
      });
    });
    root.querySelectorAll('[data-undone]').forEach(function (b) {
      b.addEventListener('click', function () {
        if (!window.confirm(b.getAttribute('data-name') + ' 님을 「제출」 상태로 되돌릴까요?')) return;
        busyRow(b, true);
        post('/api/yearend/admin/' + b.getAttribute('data-undone') + '/status', { status: 'submitted' }).then(reloadSay(b.getAttribute('data-name') + ' 님을 제출 상태로 되돌렸어요.'))
          .catch(statusFail(b));
      });
    });
    root.querySelectorAll('[data-return]').forEach(function (b) {
      b.addEventListener('click', function () {
        var reason = window.prompt('보완 요청 사유(직원에게 슬랙으로 갑니다)');
        if (!reason || !reason.trim()) return;
        busyRow(b, true);
        post('/api/yearend/admin/' + b.getAttribute('data-return') + '/status', { status: 'returned', reason: reason })
          .then(function (j) {
            if (j.notified === false) window.alert('보완 요청은 저장했지만 슬랙 알림은 못 보냈어요. 직원에게 직접 알려 주세요.');
            reloadSay('보완 요청을 저장했어요.')();
          })
          .catch(statusFail(b));
      });
    });
    root.querySelectorAll('[data-pick]').forEach(function (b) {
      b.addEventListener('click', function () {
        var inp = root.querySelector('input[data-result="' + b.getAttribute('data-pick') + '"]');
        if (inp) inp.click();
      });
    });
    root.querySelectorAll('input[data-result]').forEach(function (inp) {
      inp.addEventListener('change', function () {
        var f = inp.files[0];
        if (!f) return;
        // 고르자마자 올라가 슬랙까지 가던 것 → 한 번 묻고, 어느 경우든 칸을 비워 같은 파일을 다시 고를 수 있게
        if (!window.confirm(inp.getAttribute('data-name') + ' 님 영수증을 올리고 슬랙으로 알릴까요?')) { inp.value = ''; return; }
        var fd = new FormData(); fd.append('file', f);
        inp.value = '';
        busyRow(inp, true);
        api('/api/yearend/admin/' + inp.getAttribute('data-result') + '/result?year=' + A.year, { method: 'POST', form: fd })
          .then(function (j) {
            if (!j.notified) window.alert('업로드했어요. 슬랙 알림을 못 보냈어요. 직원에게 직접 알려 주세요.');
            reloadSay(inp.getAttribute('data-name') + ' 님 영수증을 올렸어요.')();
          })
          .catch(function (e) { busyRow(inp, false); window.alert(e.message); });
      });
    });
  };

  loadAdmin();
})();
