import logger from '../utils/logger.js';

/**
 * 전역 fetch interceptor - 모든 API 요청의 401 응답을 자동 처리 + 화면이 열려 있는 동안 로그인 유지
 *
 * 하루 한 번 로그인(2026-11-29 부장님 — 모니터 3개에 일정·프로젝트 창을 띄워 두고 씀, "계속 로그아웃 되는 거 불편"):
 *   - 예전: 마우스·키보드를 4시간 안 쓰면 화면이 스스로 로그인 창으로 보냈고(5분 전 노란 띠 경고),
 *     서버도 화면을 열거나 [지금 연장하기]를 누른 뒤 4시간이 지나면 끊었다 → 옆 모니터에 띄운 창이 오후마다 튕김.
 *   - 지금: 화면이 열려 있으면 30분마다 /api/auth/ping 으로 로그인을 연장한다(손을 안 대도).
 *     끊는 건 서버가 정한다 — 새벽 4시가 지나면 그날 로그인이 끝나서(dashboard/auth.py SESSION_DAY_RESET_HOUR)
 *     다음 연장이 401 → 로그인 창으로. 창을 다 닫아 두면 예전처럼 4시간 뒤 끝난다.
 */

// 원본 fetch를 백업
const originalFetch = window.fetch;

const REDIRECT_LOCK_DURATION = 5000; // 5초 (다중 탭 리다이렉트 방지)
const KEEPALIVE_MS = 30 * 60 * 1000; // 30분마다 연장 — 서버 4시간 기준보다 넉넉히 짧게

let lastPing = 0;
let pinging = false;
let stopped = false;   // 로그인 전 화면(첫 연장이 401)이면 연장하지 않는다

/**
 * 이중 리다이렉트 방지 (다중 탭 대응)
 * localStorage를 사용하여 탭 간 리다이렉트 상태 공유
 */
function isAlreadyRedirecting() {
  try {
    const redirectState = localStorage.getItem('auth_redirecting');
    if (!redirectState) return false;

    const { timestamp } = JSON.parse(redirectState);
    const now = Date.now();

    // 5초 이내에 다른 탭에서 리다이렉트 시작했으면 무시
    if (now - timestamp < REDIRECT_LOCK_DURATION) {
      return true;
    }

    // 5초 지났으면 만료된 것으로 간주하고 제거
    localStorage.removeItem('auth_redirecting');
    return false;
  } catch (error) {
    // localStorage 접근 실패 시 (incognito 모드 등)
    logger.warn('[Auth] localStorage 접근 실패, 이중 리다이렉트 방지 비활성화:', error);
    return false;
  }
}

function setRedirectingState() {
  try {
    localStorage.setItem('auth_redirecting', JSON.stringify({
      timestamp: Date.now(),
      tabId: crypto.randomUUID ? crypto.randomUUID() : Math.random().toString(36)
    }));
  } catch (error) {
    logger.warn('[Auth] localStorage 설정 실패:', error);
  }
}

/** 로그인 창으로 — 돌아올 주소를 적어 둔다. 다른 탭이 이미 보내는 중이면 기다린다. */
function goLogin(reason) {
  if (isAlreadyRedirecting()) {
    logger.debug('[Auth] 다른 탭에서 이미 리다이렉트 진행 중, 현재 탭은 대기');
    return;
  }
  setRedirectingState();
  logger.warn(`[Auth] 로그인 끝남(${reason}) - 로그인 페이지로 이동`);
  const currentPath = window.location.pathname + window.location.search;
  if (currentPath !== '/login' && currentPath !== '/') {
    sessionStorage.setItem('returnUrl', currentPath);
  }
  window.location.href = '/login?session_expired=true';
}

/**
 * 로그인 연장. 401·로그인 화면(HTML)이 오면 로그인이 끝난 것 → 로그인 창으로.
 * 처음(화면을 열 때)엔 로그인 전 화면일 수 있어 조용히 넘어간다.
 */
async function keepAlive(first) {
  if (pinging || stopped) return;
  pinging = true;
  try {
    const response = await originalFetch('/api/auth/ping', { method: 'POST' });
    const contentType = response.headers.get('content-type') || '';
    if (response.status === 401 || contentType.includes('text/html')) {
      if (first) stopped = true;
      else goLogin('연장 거절');
      return;
    }
    if (!response.ok) {
      logger.warn(`[Auth] 로그인 연장 실패: HTTP ${response.status}`);   // 서버 오류는 다음 차례에 다시
      return;
    }
    lastPing = Date.now();
  } catch (error) {
    // 네트워크 끊김·PC 절전 직후 — 다음 차례(1분 뒤 확인)에 다시 한다
    logger.debug('[Auth] 로그인 연장 중 예외 (네트워크):', error.message);
  } finally {
    pinging = false;
  }
}

// 화면을 열 때 한 번, 그 뒤로 30분마다. 숨은 탭·절전 뒤엔 타이머가 늦게 돌 수 있어 1분마다 '30분 지났나'만 본다.
keepAlive(true);
setInterval(() => {
  if (Date.now() - lastPing >= KEEPALIVE_MS) keepAlive(false);
}, 60000);
// 창으로 돌아오면(절전·최소화 뒤) 바로 확인 — 그사이 끝났으면 바로 로그인 창으로
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && Date.now() - lastPing >= KEEPALIVE_MS) keepAlive(false);
});

/**
 * URL이 내부 API 요청인지 확인
 * @param {string|Request} urlOrRequest - URL 문자열 또는 Request 객체
 * @returns {boolean}
 */
function isInternalAPIRequest(urlOrRequest) {
  let url;

  // Request 객체인 경우
  if (urlOrRequest instanceof Request) {
    url = urlOrRequest.url;
  } else if (typeof urlOrRequest === 'string') {
    url = urlOrRequest;
  } else {
    return false;
  }

  // 절대 URL인 경우 (https://, http://)
  if (url.startsWith('http://') || url.startsWith('https://')) {
    // 현재 도메인과 다른 경우 외부 요청으로 간주
    const currentHost = window.location.host;
    const urlObj = new URL(url);
    if (urlObj.host !== currentHost) {
      return false; // 외부 API (Google Analytics, Sentry 등)
    }
    // 같은 도메인이면 경로 체크
    url = urlObj.pathname;
  }

  // 상대 URL 또는 같은 도메인의 절대 URL
  // /api/ 또는 /leads/api/로 시작하는 경우 내부 API로 간주
  return url.startsWith('/api/') || url.startsWith('/leads/api/');
}

// fetch를 오버라이드 (화이트리스트 방식)
window.fetch = async function(...args) {
  const urlOrRequest = args[0];

  // 내부 API 요청인 경우에만 인증 체크
  const isInternalAPI = isInternalAPIRequest(urlOrRequest);

  try {
    const response = await originalFetch(...args);

    // 내부 API 요청이 아니면 그대로 반환 (써드파티 SDK 영향 안 받음)
    if (!isInternalAPI) {
      return response;
    }

    // 401 Unauthorized 응답 처리 (내부 API만)
    if (response.status === 401) {
      // 이미 리다이렉트 중이면 중복 처리 방지 (다중 탭 대응)
      if (isAlreadyRedirecting()) {
        logger.debug('[Auth] 다른 탭에서 이미 리다이렉트 진행 중, 현재 탭은 대기');
        return response;
      }

      setRedirectingState();
      logger.warn('[Auth] 세션 만료 감지 (401) - 로그인 페이지로 리다이렉트');

      // 현재 페이지 URL을 저장 (로그인 후 돌아올 수 있도록)
      const currentPath = window.location.pathname + window.location.search;
      if (currentPath !== '/login' && currentPath !== '/') {
        sessionStorage.setItem('returnUrl', currentPath);
      }

      // 로그인 페이지로 리다이렉트
      window.location.href = '/login?session_expired=true';

      // 응답은 그대로 반환 (리다이렉트 전까지 에러 방지)
      return response;
    }

    // API 요청인데 HTML이 반환된 경우 (세션 만료로 로그인 페이지 리다이렉트됨)
    const contentType = response.headers.get('content-type');
    if (contentType && contentType.includes('text/html')) {
      if (isAlreadyRedirecting()) {
        logger.debug('[Auth] 다른 탭에서 이미 리다이렉트 진행 중, 현재 탭은 대기');
        return response;
      }

      setRedirectingState();
      logger.warn('[Auth] API 요청에 HTML 응답 감지 - 세션 만료로 판단');

      // 현재 페이지 URL을 저장
      const currentPath = window.location.pathname + window.location.search;
      if (currentPath !== '/login' && currentPath !== '/') {
        sessionStorage.setItem('returnUrl', currentPath);
      }

      // 로그인 페이지로 리다이렉트
      window.location.href = '/login?session_expired=true';

      return response;
    }

    return response;
  } catch (error) {
    // 네트워크 오류 등은 그대로 throw
    throw error;
  }
};

logger.debug('[Auth] 전역 인증 interceptor 활성화 (화면이 열려 있는 동안 로그인 유지)');
