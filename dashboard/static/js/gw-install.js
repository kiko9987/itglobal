/* 사용자 메뉴 [앱으로 설치] (2026-11-15, 다우오피스처럼).
   - 크롬·엣지(안드로이드·PC): 브라우저가 준 설치 신호(beforeinstallprompt, 머리에서 window.__gwInstallEvt 로 받아 둠)가
     있으면 눌렀을 때 바로 설치 창.
   - 아이폰(사파리는 사이트가 설치 창을 띄울 수 없음)·신호가 없을 때: 기기에 맞는 안내 창.
   - 이미 홈 화면 앱으로 열려 있으면 메뉴를 숨긴다.
   서비스 워커는 쓰지 않는다(sw.js 머리말 — 2026-07-08 끈 이유). */
(function () {
  'use strict';

  var item = document.getElementById('gwInstallItem');
  var btn = document.getElementById('gwInstallBtn');
  if (!item || !btn) return;

  function standalone() {
    try {
      return window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
    } catch (e) { return false; }
  }

  if (standalone()) { item.hidden = true; return; }

  // 일정·프로젝트 화면은 그 화면만 여는 앱으로 따로 설치된다(11-29, 모니터 여러 대에 띄워 두기) — 문구도 그에 맞게
  var link = document.querySelector('link[rel="manifest"]');
  var appName = link ? (link.getAttribute('data-app-name') || '') : '';
  if (appName) {
    btn.innerHTML = '<i class="fas fa-window-restore me-2" aria-hidden="true"></i>';
    btn.appendChild(document.createTextNode('‘' + appName + '’ 화면을 앱으로 설치'));
    var lead = document.querySelector('#gwInstallModal .gw-install-body > p.mb-2');
    if (lead) {
      lead.textContent = '';
      var b = document.createElement('strong');
      b.textContent = appName;
      lead.appendChild(b);
      lead.appendChild(document.createTextNode(' 화면만 여는 앱을 따로 만들어요. 작업 표시줄에 아이콘이 따로 생기고, 창을 둔 모니터 자리를 기억해요.'));
    }
  }

  function os() {
    var ua = navigator.userAgent || '';
    // 아이패드 사파리는 맥처럼 보이므로 터치 지원으로 가린다
    if (/iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1)) return 'ios';
    if (/Android/.test(ua)) return 'android';
    return 'pc';
  }

  // 아이폰 안내를 브라우저별로(11-18 부장님 "안내가 부족"). 템플릿을 고치면 재시작이 필요해 여기서 채운다.
  //   - 사파리: iOS 26 은 공유가 ⋯ 메뉴 안, 예전 iOS 는 아래쪽 가운데 공유 버튼 → 둘 다 적음
  //   - 아이폰 크롬(CriOS): 주소창 오른쪽 공유 버튼
  //   - 카카오톡·슬랙 등 다른 앱 안 화면: 바로 추가가 안 됨 → 사파리로 먼저
  //   아이폰은 홈 화면 앱과 사파리가 로그인을 따로 기억해서, 아이콘으로 처음 열면 한 번 더 로그인해야 한다.
  function iosKind() {
    var ua = navigator.userAgent || '';
    if (/KAKAOTALK|NAVER\(inapp|Line\/|FBAN|FBAV|Instagram|Slack/i.test(ua)) return 'inapp';
    if (/CriOS/.test(ua)) return 'chrome';
    return 'safari';
  }

  var SHARE = '<i class="fas fa-arrow-up-from-bracket" aria-hidden="true"></i>';
  var LOGIN_NOTE = '<p class="gw-install-note">아이폰은 홈 화면 아이콘과 사파리가 로그인을 따로 기억해요. ' +
    '아이콘으로 처음 열 때 한 번 더 로그인해 주세요. 번호로 로그인하는 분은 경영지원에서 새 번호를 받아 넣으면 돼요.</p>';

  function iosHtml(kind) {
    if (kind === 'inapp') {
      return '<p class="mb-2"><strong>지금은 카카오톡·슬랙 같은 다른 앱 안에서 열린 화면이라 바로 추가할 수 없어요.</strong></p>' +
        '<ol>' +
        '<li>화면 아래나 위의 <strong>⋯</strong> 또는 나침반 아이콘을 눌러 <strong>Safari로 열기</strong>를 고르세요.</li>' +
        '<li>사파리에서 이름 메뉴의 <strong>앱으로 설치</strong>를 다시 누르면 이어서 안내가 나와요.</li>' +
        '</ol>';
    }
    if (kind === 'chrome') {
      return '<ol>' +
        '<li>주소창 오른쪽의 공유 버튼 ' + SHARE + '을 누르세요.</li>' +
        '<li>목록에서 <strong>홈 화면에 추가</strong>를 누르세요. 안 보이면 목록을 위로 밀어 보세요.</li>' +
        '<li>이름이 <strong>아이티글로벌</strong>인지 보고 오른쪽 위 <strong>추가</strong>를 누르세요.</li>' +
        '<li>홈 화면에 생긴 <strong>아이티글로벌</strong> 아이콘으로 여세요.</li>' +
        '</ol>' + LOGIN_NOTE;
    }
    return '<ol>' +
      '<li>사파리 아래쪽 주소창 옆의 <strong>⋯</strong>을 누르고 <strong>공유</strong> ' + SHARE + '를 누르세요. ' +
      '화면 아래 가운데에 공유 버튼 ' + SHARE + '이 바로 보이면 그걸 누르면 돼요.</li>' +
      '<li>나온 목록을 위로 밀어 <strong>홈 화면에 추가</strong> <i class="fas fa-square-plus" aria-hidden="true"></i>를 누르세요.</li>' +
      '<li><strong>웹 앱으로 열기</strong>가 보이면 켜 둔 채로, 오른쪽 위 <strong>추가</strong>를 누르세요.</li>' +
      '<li>홈 화면에 생긴 <strong>아이티글로벌</strong> 아이콘으로 여세요. 주소창 없이 앱처럼 열려요.</li>' +
      '</ol>' + LOGIN_NOTE +
      '<p class="gw-install-note">슬랙에서 링크를 눌러 열었다면 오른쪽 아래 나침반 아이콘으로 사파리에서 먼저 열어 주세요.</p>';
  }

  // PC 안내(12-04 부장님 '크롬은 왜 안내만 나와?') — 크롬은 화면을 조금 써 본 뒤(누르기·잠시 머물기)에야 설치 신호를 주고,
  //   이미 설치한 앱이면 주지 않는다. 그땐 브라우저 메뉴로 설치 — 요즘 크롬은 '전송, 저장, 공유' 안에 있음. 템플릿을 고치면 재시작이 필요해 여기서 채운다
  function pcHtml() {
    var edge = /Edg\//.test(navigator.userAgent || '');
    var name = appName ? '‘' + appName + '’' : '아이티글로벌';
    var menu = edge
      ? '오른쪽 위 <strong>⋯</strong> → <strong>앱</strong> → <strong>이 사이트를 앱으로 설치</strong>'
      : '오른쪽 위 <strong>⋮</strong> → <strong>전송, 저장, 공유</strong> → <strong>페이지를 앱으로 설치</strong>';
    return '<ol>' +
      '<li>주소창 오른쪽에 <strong>설치</strong> 아이콘 <i class="fas fa-desktop" aria-hidden="true"></i>이 보이면 누르세요.</li>' +
      '<li>아이콘이 없으면 ' + menu + '를 고르세요.' +
        (edge ? '' : ' 메뉴 이름이 <strong>바로가기 만들기</strong>로 보이면 그걸 누르고 <strong>창으로 열기</strong>에 체크해 주세요.') + '</li>' +
      '<li>이름이 <strong>' + name + '</strong>인지 보고 <strong>설치</strong>를 누르세요.</li>' +
      '</ol>' +
      '<p class="gw-install-note">브라우저가 설치 창을 바로 띄워 주지 않을 때 이 안내가 나와요. 화면을 잠시 쓰다가 다시 누르면 설치 창이 바로 뜨기도 해요. ' +
      '이미 설치했다면 주소창 오른쪽의 <strong>앱에서 열기</strong> 아이콘이나 작업 표시줄 아이콘으로 여세요.</p>';
  }

  function showGuide() {
    var modal = document.getElementById('gwInstallModal');
    if (!modal) return;
    var which = os();
    if (which === 'ios') {
      var box = modal.querySelector('[data-os="ios"]');
      if (box) box.innerHTML = iosHtml(iosKind());   // 고정 문구만(사용자 값 없음)
    }
    if (which === 'pc') {
      var pbox = modal.querySelector('[data-os="pc"]');
      if (pbox) pbox.innerHTML = pcHtml();          // 고정 문구 + 앱 이름(서버가 정한 '일정'·'프로젝트'만)
    }
    modal.querySelectorAll('[data-os]').forEach(function (el) { el.hidden = el.getAttribute('data-os') !== which; });
    if (window.bootstrap) window.bootstrap.Modal.getOrCreateInstance(modal).show();
  }

  btn.addEventListener('click', function (ev) {
    ev.preventDefault();
    var evt = window.__gwInstallEvt;
    if (evt && typeof evt.prompt === 'function') {
      window.__gwInstallEvt = null;   // 설치 창은 한 번만 띄울 수 있음
      try {
        evt.prompt();
        if (evt.userChoice) {
          evt.userChoice.then(function (c) { if (c && c.outcome === 'accepted') item.hidden = true; });
        }
        return;
      } catch (e) { /* 아래 안내로 */ }
    }
    showGuide();
  });

  window.addEventListener('appinstalled', function () { item.hidden = true; });
})();
