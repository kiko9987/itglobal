/**
 * InvoiceLicense — 사업자등록증 업로드/열람 + 세금계산서 발행 요청 (경량 컨트롤러).
 *
 * PM 아코디언 문서 카드의 인라인 버튼이 window.invoiceLicense 를 참조한다.
 *  - ② 등록증: 상태 lazy 조회 → 업로드(FormData)·열람(새 탭 Drive)
 *  - ③ 계산서: 모달 → POST /api/invoice/request → 슬랙 #계산서_관리 카드 발송(백엔드 공용 코어)
 *
 * 백엔드 경로는 모두 '/api/invoice/...' (보안 미들웨어 CSRF 통과 위해 /api/ 접두사 필수).
 */
import logger from '../utils/logger.js';
import { activeInvoiceLines, overIssuedAmount, sameBizName } from '../utils/billStatus.js';
import {
  stagePayers, payerTitle, PAYER_ORDER, vatFlag,
  payerSupplyOf, payerVatParts, rowShare, rowGross, rowSwitchKind, fillRemaining, shareCheck, invoiceTaxParts,
  payerStatusPieces, grossChangeNote,
} from '../utils/payerSplit.js';

function esc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 속성 선택자용 값 escape (프로젝트 코드는 단순하지만 안전하게). */
function attr(v) {
  return String(v == null ? '' : v).replace(/["\\]/g, '\\$&');
}

export default class InvoiceLicense {
  constructor() {
    this._modal = null;
    this._status = {};   // code → {exists, required, view_url}
    this._issuedP = {};  // code → Promise(이미발행 요약) — 아코디언 렌더 때 미리 조회(모달 즉시 오픈)
    this._payersP = {};  // code → Promise(부담자 창 초기값) — 같은 방식(2026-10-20 '부담자 설정 느림' 제보)
    window.invoiceLicense = this;
  }

  // ───────────────────────────── 공통 헬퍼 ─────────────────────────────
  _findProject(code) {
    const c = String(code || '').trim();
    try {
      const sm = window.projectListApp && window.projectListApp.stateManager;
      if (sm && typeof sm.findProject === 'function') {
        const p = sm.findProject(c);
        if (p) return p;
      }
    } catch (_) { /* noop */ }
    if (Array.isArray(window.projectsData)) {
      return window.projectsData.find(x => String(x['프로젝트 코드'] || '').trim() === c) || null;
    }
    return null;
  }

  _toast(message, type = 'info') {
    import('./Toast.js').then(({ default: Toast }) => {
      new Toast().show(message, type);
    }).catch(() => logger.debug(`[알림] ${message}`));
  }

  _modalHost() {
    let host = document.getElementById('invoiceModalHost');
    if (!host) {
      host = document.createElement('div');
      host.id = 'invoiceModalHost';
      document.body.appendChild(host);
    }
    return host;
  }

  // ─────────────────────── ② 등록증 상태 lazy 조회 ───────────────────────
  /** 아코디언 body 렌더 직후 호출 — 등록증 상태 조회.
   * ⚠️ 이 훅은 renderAccordionContent 내부(아코디언이 아직 document 에 삽입되기 *전*)에서
   * 동기 호출된다. 따라서 DOM 존재 여부로 가드하면 안 된다(항상 null → 조기 return 버그).
   * refreshStatus 의 _applyStatus 는 fetch 완료(비동기) 시점에 실행되며, 그때는 이미 삽입돼
   * 있어 안전하게 뱃지를 갱신한다. */
  onAccordionRendered(code) {
    const c = String(code || '').trim();
    if (!c) return;
    this.refreshStatus(c);
    // 계산서 요청 모달용 이미발행 요약도 미리 (버튼 클릭 시 조회 대기로 모달이 늦게 뜨던 문제)
    this._issuedP[c] = this._fetchIssued(c);
    // [부담자 설정] 버튼이 보이는 사람(편집자 이상)만 — 창 초기값 미리
    if (['editor', 'admin', 'super_admin'].includes(window.userRole || 'viewer')) {
      this._payersP[c] = this._fetchPayers(c);
    }
  }

  /** 부담자 창 초기값 {payers, total2, stage_values}. 실패·행 없음이면 null. */
  async _fetchPayers(code) {
    try {
      const resp = await fetch(`/api/invoice/payers/${encodeURIComponent(code)}`, { credentials: 'same-origin' });
      const json = await resp.json().catch(() => ({}));
      return (resp.ok && json.success !== false && json.data) ? json.data : null;
    } catch (e) {
      logger.debug('[InvoiceLicense] 부담자 조회 실패:', e);
      return null;
    }
  }

  /** 이미 발행된 계산서 요약(슬랙 모달과 같은 서버 계산). 실패 시 null → 모달은 기존 동작. */
  async _fetchIssued(code) {
    try {
      const resp = await fetch(`/api/invoice/issued/${encodeURIComponent(code)}`, { credentials: 'same-origin' });
      const json = await resp.json().catch(() => ({}));
      return (resp.ok && json.success !== false && json.data) ? json.data : null;
    } catch (e) {
      logger.debug('[InvoiceLicense] 이미발행 조회 실패:', e);
      return null;
    }
  }

  async refreshStatus(code) {
    const c = String(code || '').trim();
    if (!c) return;
    try {
      const resp = await fetch(`/api/invoice/license/status/${encodeURIComponent(c)}`, {
        credentials: 'same-origin',
      });
      const json = await resp.json().catch(() => ({}));
      if (!resp.ok || json.success === false || !json.data) {
        this._applyStatusFail(c);
        return;
      }
      const d = json.data;
      this._status[c] = d;
      this._applyStatus(c, d);
    } catch (e) {
      logger.debug('[InvoiceLicense] 등록증 상태 조회 실패:', e);
      this._applyStatusFail(c);
    }
  }

  /** 상태 조회 실패 시 — '확인 중…' 에 멈추지 않도록 명확한 실패 뱃지로 전환. */
  _applyStatusFail(code) {
    const badge = document.querySelector(`[data-il-status="${attr(code)}"]`);
    if (badge) {
      badge.innerHTML = '';
      badge.textContent = '상태 확인 실패 (새로고침)';
      badge.style.background = '#fde7e9';
      badge.style.color = '#b42318';
      badge.style.padding = '3px 10px';   // 직전이 링크(padding 0)였을 수 있어 pill 복원
    }
  }

  _applyStatus(code, d) {
    const c = String(code || '').trim();
    const holder = document.querySelector(`[data-il-status="${attr(c)}"]`);
    if (holder) {
      if (d.exists && d.view_url) {
        // 등록증 있음 → 문서 폴더 값처럼 '링크'로 (클릭 시 새 탭 Drive 열람). 별도 열람 버튼 불필요.
        holder.style.background = 'transparent';
        holder.style.padding = '0';
        holder.style.color = '';
        holder.innerHTML =
          `<a href="${esc(d.view_url)}" target="_blank" rel="noopener"
              class="text-decoration-none" style="color:#0d6efd;"
              title="사업자등록증 열람 (새 탭)">사업자등록증 열기</a>`;
      } else if (d.source === 'partner') {
        // 등록증 파일은 없지만 거래처 탭에 상호 있음 → 계산서 발행 가능 (긍정 상태, 열람 링크 없음)
        holder.innerHTML = '';
        //   ('거래처 정보'라 쓰면 거래처명=일을 맡긴 업체 정보로 읽혀서 문구 바꿈, 2026-10-28)
        holder.textContent = '첨부되지 않음 (이전 계산서 발행 정보 있음)';
        holder.style.background = '#e3f4e8';
        holder.style.color = '#1c7c3d';
        holder.style.padding = '3px 10px';
        holder.title = '이 상호로 계산서를 발행한 기록이 있어 계산서 요청 가능 (등록증 파일 없음 — 업로드하면 열람·첨부 가능)';
      } else {
        // 없음 → pill 뱃지. (예전 '등록증 불필요 (거래처)'는 09-02부터 모든 공사 등록증 필수라 지움)
        let label, bg, fg;
        if (d.exists) { label = '등록증 있음'; bg = '#e3f4e8'; fg = '#1c7c3d'; }  // view_url 없을 때 fallback
        else { label = '첨부되지 않음'; bg = '#fdeede'; fg = '#b45309'; }
        holder.innerHTML = '';
        holder.textContent = label;
        holder.style.background = bg;
        holder.style.color = fg;
        holder.style.padding = '3px 10px';
      }
    }
    // 편집 모드 컨트롤(업로드/삭제) — 내가 올린 파일(source==='own')일 때만 [삭제], 그 외 [업로드].
    // reuse(다른 폴더 재활용)·partner(거래처 이력, 파일 없음)는 이 프로젝트에 삭제할 파일이 없음.
    const edit = document.querySelector(`[data-il-edit="${attr(c)}"]`);
    if (edit) {
      edit.innerHTML = (d.source === 'own')
        ? `<button type="button" class="btn btn-outline-danger btn-sm construction-action-btn"
                   title="사업자등록증 삭제 (휴지통 이동)"
                   onclick="window.invoiceLicense && window.invoiceLicense.deleteLicense('${attr(c)}')">
             <i class="fas fa-trash"></i><span>삭제</span>
           </button>`
        : `<button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn"
                   title="사업자등록증 업로드 (이미지·PDF)"
                   onclick="window.invoiceLicense && window.invoiceLicense.pickFile('${attr(c)}')">
             <i class="fas fa-upload"></i><span>등록증 업로드</span>
           </button>`;
    }
    const invBtn = document.querySelector(`[data-il-invoice="${attr(c)}"]`);
    if (invBtn) {
      const blocked = !!(d.required && !d.exists);
      // 비활성화하지 않는다 — disabled면 pointer-events:none 이라 클릭·hover 둘 다 죽는다.
      // 눌러서 '등록증 필요' 안내 모달(openInvoiceModal 가드)을 띄우는 편이 발견성이 좋다.
      invBtn.disabled = false;
      invBtn.classList.remove('disabled');
      invBtn.title = blocked ? '사업자등록증 업로드 후 요청 가능 — 눌러서 안내 확인' : '세금계산서 발행 요청';
    }
  }

  // ─────────────────────── ② 업로드 / 삭제 ───────────────────────
  pickFile(code) {
    const input = document.querySelector(`[data-il-file="${attr(code)}"]`);
    if (input) input.click();
  }

  onFilePicked(code, inputEl) {
    const file = inputEl && inputEl.files && inputEl.files[0];
    if (inputEl) inputEl.value = '';   // 같은 파일 재선택 시에도 change 발생하도록 초기화
    if (!file) return;
    // 서버 업로드 상한(프로덕션 MAX_CONTENT_LENGTH 8MB) — 클라이언트 사전 차단.
    const MAX = 8 * 1024 * 1024;
    if (file.size > MAX) {
      this._toast(`파일이 너무 큽니다 (${(file.size / 1024 / 1024).toFixed(1)}MB) — 8MB 이하로 올려주세요.`, 'error');
      return;
    }
    this._upload(code, file, false);
  }

  async _upload(code, file, force) {
    const c = String(code || '').trim();
    const badge = document.querySelector(`[data-il-status="${attr(c)}"]`);
    if (badge) {
      badge.innerHTML = '';
      badge.textContent = '업로드 중…';
      badge.style.background = '#eef0f2'; badge.style.color = '#4b5563'; badge.style.padding = '3px 10px';
    }

    let res;
    try {
      const fd = new FormData();
      fd.append('code', c);
      fd.append('file', file, file.name);
      if (force) fd.append('force', '1');
      const resp = await fetch('/api/invoice/license/upload', {
        method: 'POST', credentials: 'same-origin', body: fd,
      });
      res = await resp.json().catch(() => ({}));
      if (!resp.ok || res.success === false) {
        const e = res && res.error;
        const msg = (e && (typeof e === 'object' ? e.message : e)) || `업로드 실패 (HTTP ${resp.status})`;
        this._toast(msg, 'error');
        await this.refreshStatus(c);
        return;
      }
    } catch (e) {
      logger.debug('[InvoiceLicense] 업로드 오류:', e);
      this._toast('네트워크 오류로 업로드에 실패했습니다.', 'error');
      await this.refreshStatus(c);
      return;
    }

    const d = res.data || {};
    if (d.warned && !d.saved) {
      // OCR 게이트 경고 — 확인 후 강제 저장.
      const ok = window.confirm(`${d.warning}\n\n그래도 이 파일을 사업자등록증으로 등록할까요?`);
      if (ok) { await this._upload(c, file, true); }
      else { await this.refreshStatus(c); }
      return;
    }
    this._toast('사업자등록증을 저장했습니다.', 'success');
    await this.refreshStatus(c);
  }

  async deleteLicense(code) {
    const c = String(code || '').trim();
    if (!c) return;
    if (!window.confirm('사업자등록증을 삭제할까요?\n(Drive 휴지통으로 이동 — 필요 시 복구 가능)')) return;
    const r = await this._postRaw('/api/invoice/license/delete', { code: c });
    if (!r.ok) { this._toast(r.message || '삭제에 실패했습니다.', 'error'); return; }
    this._toast('사업자등록증을 삭제했습니다 (휴지통).', 'success');
    await this.refreshStatus(c);
  }

  // ─────────────────────── ③ 세금계산서 요청 ───────────────────────
  async openInvoiceModal(code) {
    const c = String(code || '').trim();
    const d = this._status[c] || {};
    if (d.required && !d.exists) {
      this._showAlert('사업자등록증 필요',
        '이 공사는 세금계산서를 발행하기 전에 사업자등록증이 있어야 해요.\n먼저 [등록증 업로드]로 파일을 올려 주세요.');
      return;
    }
    // 이미 발행된 계산서 → 슬랙 모달과 동일하게 안내 + 발행 금액 '잔여 공급가' 프리필 (전액 재요청 방지)
    //   아코디언 렌더 때 미리 받아둔 결과 사용 → 보통 즉시. 없으면 이때 조회.
    const iss = await (this._issuedP[c] || (this._issuedP[c] = this._fetchIssued(c)));
    const p = this._findProject(c) || {};
    // 시트 빈값 placeholder '-' 는 빈칸으로 (슬랙 _build_invoice_button_value 와 동일).
    const clean = (v) => { const s = String(v == null ? '' : v).trim(); return s === '-' ? '' : s; };
    const biz = clean(p['사업자명']) || clean(p['사업자']);
    const addr = clean(p['현장 주소']) || clean(p['현장주소']);
    // 총액 1 이 float('9900000.0')로 와도 '.0'의 0이 붙어 10배 되지 않게 정수부만 추출.
    // (digit-join 은 "9900000.0"→"99000000" 10배 버그. 슬랙 _build_invoice_button_value 의
    //  int(float()) 와 동일한 방어. 콤마 문자열·숫자·소수 문자열 모두 안전.)
    const amtNum = Number(String(p['총액 1'] ?? '').replace(/,/g, ''));
    const amtDigits = (Number.isFinite(amtNum) && amtNum > 0) ? String(Math.trunc(amtNum)) : '';
    const remaining = iss && iss.remaining_supply != null ? Number(iss.remaining_supply) : null;
    const amtDisp = remaining != null ? remaining.toLocaleString('ko-KR')
      : (amtDigits ? Number(amtDigits).toLocaleString('ko-KR') : '');
    // 이메일: 서버가 해석한 값(거래처 탭 이메일 우선 > 발주처, 슬랙과 동일) → 없으면 발주처 fallback.
    const email = clean(d.email) || clean(p['발주처 이메일']);
    const vatRaw = String(p['부가세'] || '').trim();
    // 시트 부가세 truthy = 'VAT 별도'(sep). 슬랙 _build_invoice_button_value 와 동일 규칙.
    const vatSep = /^(true|y|yes|1|별도|vat\s*별도)$/i.test(vatRaw);

    // 계산서 발행 단계 — 단일 선택. 기본값 없음(placeholder) → 요청자가 직접 선택.
    //   드롭다운은 귀속 '단계'만 표시(입금액 미표시 — 그 금액으로 한정된 것처럼 보이지
    //   않게). 세금계산서는 입금 전 선발행 가능 → 금액 없는 단계도 선택 허용(슬랙과 동일),
    //   선발행이면 아래 힌트로 조용히 안내. 발행 금액은 '발행 금액' 필드에서 자유 입력.
    const stageInfo = ['계약금', '중도금', '잔금'].map((s) => {
      const amt = Number(String(p[s] ?? '').replace(/,/g, '')) || 0;
      const tok = String(p[`${s} 계산서`] ?? '').trim();
      const issued = tok === '발행' || tok === '일반';
      return { s, amt, issued };
    });
    // 나눠 내는 공사(2026-10-19·20): 칸 = 사람 → '누구 계산서인가요'(부담자 칸만, 칸 배정 순서)를 맨 위에서 고르고,
    //   고르면 사업자명·이메일·발행 금액(그 사람 부담액 − 이미 발행)·수정발행 후보를 그 사람 것으로 바꿈.
    const payers = stagePayers(p);
    const split = Object.keys(payers).length > 0;
    const payerPrefill = (d && d.payers) || {};
    const perIssued = (iss && iss.payers) || {};
    // 서버 조회 실패 때 화면 데이터로 그 사람 발행액(그 칸 장 줄 합, 줄 없이 '발행'이면 부담액)
    const localIssued = (s) => {
      const lines = activeInvoiceLines(p['계산서_메모']).filter((it) => it.stage === s && it.amt > 0);
      if (lines.length) return lines.reduce((a, it) => a + it.amt, 0);
      return stageInfo.find((x) => x.s === s)?.issued ? payers[s].amount : 0;
    };
    const issuedOf = (s) => (perIssued[s] ? Number(perIssued[s].issued) || 0 : localIssued(s));
    const stageOptions = split
      ? ['<option value="" selected disabled>부담자 선택</option>'].concat(
        PAYER_ORDER.filter((s) => payers[s]).map((s) => {
          const py = payers[s];
          const got = issuedOf(s);
          const tail = got >= py.amount - 1 ? ' · 발행 완료' : (got > 0 ? ` · 발행 ${got.toLocaleString()}원` : '');
          return `<option value="${s}">${esc(`${payerTitle(py)} · 부담 ${py.amount.toLocaleString()}원${tail}`)}</option>`;
        }),
      ).join('')
      : ['<option value="" selected disabled>단계 선택</option>'].concat(
        stageInfo.map((x) => {
          const issuedTxt = x.issued ? ' · 발행됨' : '';
          return `<option value="${x.s}">${esc(`${x.s}${issuedTxt}`)}</option>`;
        }),
      ).join('');

    // 수정발행 — 대체할 기존 계산서 (2026-10-01, 슬랙 모달과 동일). 장 금액이 기록된 현재 유효
    //   계산서만 후보. 체크한 장은 첨부 완료 시 메모에 '취소' 줄로 남아 현재 계산서에서 빠짐.
    //   후보는 서버 목록 우선(요청 시 서버 대조와 같은 기준), 조회 실패면 화면 데이터로 계산.
    const active = iss ? (iss.active || [])
      : activeInvoiceLines(p['계산서_메모']).filter((it) => it.amt > 0).slice(0, 10);
    // 총액 초과 경고는 서버 안내 문구에 포함 → 서버 조회 실패 때만 화면에서 계산
    const over = iss ? 0 : overIssuedAmount(p);
    // 나눠 내는 공사는 사람을 고른 뒤 그 사람 안내로 채움(#ilIssuedBox), 수정발행 후보도 그 사람 칸만 보임
    const issuedHtml = split ? `
      <div id="ilIssuedBox" class="mb-2 small" style="display:none; background:#f8f9fa; border:1px solid var(--gray-200); border-radius:6px; padding:0.5rem 0.65rem; white-space:pre-line;"></div>`
      : (iss && iss.warn ? `
      <div class="mb-2 small" style="background:#f8f9fa; border:1px solid var(--gray-200); border-radius:6px; padding:0.5rem 0.65rem; white-space:pre-line;">${esc(iss.warn)}</div>` : '');
    const replaceHtml = active.length ? `
      <div class="mb-2" id="ilRepBox" role="group" aria-labelledby="ilRepLabel" ${split ? 'style="display:none;"' : ''}><label class="form-label" id="ilRepLabel">기존 발행 계산서 <span class="text-muted small">(수정발행 시 선택)</span></label>
        ${active.map((it, i) => `
          <div class="form-check" data-rep-stage="${esc(it.stage)}">
            <input class="form-check-input" type="checkbox" id="ilRep${i}" data-rep="${i}">
            <label class="form-check-label small" for="ilRep${i}">${esc(`${it.date ? it.date.slice(5) : '날짜없음'} ${it.stage} ${it.amt.toLocaleString()}원${it.biz ? ` · ${it.biz}` : ''}`)}</label>
          </div>`).join('')}
        <div class="small text-muted mt-1"><i class="fas fa-rotate me-1" aria-hidden="true"></i>기존 계산서 수정발행이 필요한 경우에만 체크</div>
        ${over ? `<div class="small mt-1" style="color:#d9480f;"><i class="fas fa-triangle-exclamation me-1" aria-hidden="true"></i>발행 계산서 합계 ${over.toLocaleString()}원이 총액을 넘어요. 예전 수정발행에서 대체 표시가 빠졌는지 확인해 주세요.</div>` : ''}
      </div>` : '';

    // 부담자 설정이 안 된 나눠 내는 공사 의심 — 이미 다른 사업자로 발행된 계산서가 있으면 안내 (2026-10-19).
    //   과거 기록상 이런 공사는 드물어(2건) 엉뚱하게 뜨는 일이 거의 없다.
    const otherBiz = !Object.keys(payers).length && biz
      && active.some((it) => it.biz && !sameBizName(it.biz, biz));
    const payerHint = otherBiz ? `
      <div class="small mb-2" style="padding:.45rem .6rem; border-radius:6px; background:#fff7ed; color:#9a3412;"><i class="fas fa-users me-1" aria-hidden="true"></i>이 공사에 다른 사업자로 발행한 계산서가 있어요.
        여러 사람이 나눠 내는 공사라면 <a href="#" data-pl-open style="color:inherit; font-weight:600; text-decoration:underline;">부담자 설정</a>을 먼저 해 주세요.</div>` : '';

    const stageBlock = split ? `
      <div class="mb-2"><label class="form-label" for="ilStage">누구 계산서인가요</label>
        <select id="ilStage" class="form-select" style="width:100%;">${stageOptions}</select>
        <div class="small text-muted mt-1">나눠 내는 공사예요. 고른 사람 기준으로 아래 칸이 채워져요.</div>
        <div id="ilStageHint" class="small mt-1" style="display:none; color:#4e5968;"></div></div>` : `
      <div class="mb-2"><label class="form-label" for="ilStage">발행 단계</label>
        <select id="ilStage" class="form-select" style="width:100%;" aria-describedby="ilStageHelp">${stageOptions}</select>
        <div id="ilStageHelp" class="small text-muted mt-1">총액을 한 번에 발행하면 나머지 단계는 '-'(발행 없음)로 적혀요.</div>
        <div id="ilStageHint" class="small mt-1" style="display:none; color:#4e5968;"></div></div>`;
    // 나눠 내는 공사: 부담자를 고르기 전엔 사업자명·금액·이메일이 비어 있음 — 왜 비었는지 안내 (2026-10-28)
    //   발행 금액 칸(약 210px)에도 다 보이게 짧게 (12-05)
    const SPLIT_PH = '부담자를 고르면 채워져요';
    const body = `
      ${split ? stageBlock : ''}
      <div class="mb-2"><label class="form-label" for="ilBiz">사업자명</label>
        <input id="ilBiz" type="text" class="form-control" autocomplete="off" value="${esc(split ? '' : biz)}" placeholder="${split ? SPLIT_PH : '예: (주)아이티글로벌'}"></div>
      <div class="mb-2"><label class="form-label" for="ilAddr">현장 주소</label>
        <input id="ilAddr" type="text" class="form-control" autocomplete="off" value="${esc(addr)}" placeholder="현장 주소"></div>
      ${payerHint}
      ${issuedHtml}
      ${replaceHtml}
      <div class="row">
        <div class="col mb-2"><label class="form-label" for="ilAmt">발행 금액 <span class="text-muted small">(원)</span></label>
          <input id="ilAmt" type="text" inputmode="numeric" class="form-control" autocomplete="off" value="${esc(split ? '' : amtDisp)}" placeholder="${split ? SPLIT_PH : '예: 9,600,000'}"></div>
        <div class="col mb-2"><label class="form-label" for="ilVat">부가세</label>
          <select id="ilVat" class="form-select" style="width:100%;">
            <option value="sep" ${vatSep ? 'selected' : ''}>VAT 별도</option>
            <option value="incl" ${vatSep ? '' : 'selected'}>VAT 포함</option>
          </select></div>
      </div>
      <div id="ilTaxLine" class="small text-muted mb-2" role="status" style="display:none; font-variant-numeric:tabular-nums;"></div>
      <div class="mb-2"><label class="form-label" for="ilEmail">이메일 <span class="text-muted small">(계산서 수신)</span></label>
        <input id="ilEmail" type="email" autocomplete="email" spellcheck="false" class="form-control" value="${esc(split ? '' : email)}" placeholder="${split ? SPLIT_PH : 'example@company.com'}"></div>
      ${split ? '' : stageBlock}
      <div class="mb-1"><label class="form-label" for="ilMemo">요청사항 <span class="text-muted small">(선택)</span></label>
        <textarea id="ilMemo" class="form-control" rows="2" placeholder="청구/영수 발행·특이사항 등"></textarea></div>
    `;

    this._showModal(`세금계산서 발행 요청 — ${c}`, body, async (el) => {
      const amt = (el.querySelector('#ilAmt').value || '').replace(/[^\d]/g, '');
      const stage = (el.querySelector('#ilStage') || {}).value || '';
      if (!stage) return split ? '누구 계산서인지 골라 주세요.' : '발행 단계를 골라 주세요.';
      const payload = {
        code: c,
        biz: (el.querySelector('#ilBiz').value || '').trim(),
        addr: (el.querySelector('#ilAddr').value || '').trim(),
        amt,
        vat: el.querySelector('#ilVat').value || 'sep',
        email: (el.querySelector('#ilEmail').value || '').trim(),
        memo: (el.querySelector('#ilMemo').value || '').trim(),
        stages: stage,
        replace: [...el.querySelectorAll('input[data-rep]:checked')]
          .map((cb) => active[Number(cb.dataset.rep)]).filter(Boolean),
      };
      let err = await this._postRaw('/api/invoice/request', payload);
      // 금액 사전 점검 경고(부가세 포함 금액 의심·총액 초과) — 확인하면 그대로 다시 보냄 (2026-10-15)
      if (!err.ok && err.code === 'INVOICE_AMOUNT_CHECK') {
        if (!window.confirm(`${err.message}\n\n이 금액 그대로 요청할까요?`)) return err.message;
        err = await this._postRaw('/api/invoice/request', { ...payload, confirm_amount: true });
      }
      if (!err.ok) return err.message;
      delete this._issuedP[c];   // 다음에 열 땐 새로 조회
      this._toast('세금계산서 요청을 #계산서_관리 채널에 보냈어요.', 'success');
      return null;
    }, {
      icon: 'fa-file-invoice-dollar', submitLabel: '요청 보내기',
      // 선발행 안내(최소 가이드): 입금 없는 단계를 고르면 조용히 힌트만 — 차단하지 않음.
      onRender: (el) => {
        const plOpen = el.querySelector('[data-pl-open]');
        if (plOpen) {
          plOpen.addEventListener('click', (ev) => {
            ev.preventDefault();
            el.addEventListener('hidden.bs.modal', () => this.openPayerModal(c), { once: true });
            this._modal.hide();
          });
        }
        const sel = el.querySelector('#ilStage');
        const hint = el.querySelector('#ilStageHint');
        // 공급가액·세액·합계 (2026-12-04 부장님 결정) — 공급가액 + 세액 = 그 사람(공사)의 받을 돈이 되게 끝자리를 맞춘 값.
        //   카드에도 같은 계산(서버 payer_split.invoice_tax_parts)으로 적혀 발행 담당이 홈택스 세액 칸을 맞춘다.
        const taxLine = el.querySelector('#ilTaxLine');
        const projVat = (Number(String(p['총액 2'] ?? '').replace(/,/g, '')) || 0)
          > (Number(String(p['총액 1'] ?? '').replace(/,/g, '')) || 0);
        const refreshTax = () => {
          if (!taxLine) return;
          const amtN = Number(String((el.querySelector('#ilAmt') || {}).value || '').replace(/[^\d]/g, '')) || 0;
          const vatV = (el.querySelector('#ilVat') || {}).value || 'sep';
          const py = split && sel ? payers[sel.value] : null;
          // 남은 받을 돈 — 서버(_invoice_request_tax_parts)와 같은 계산: 받을 돈 − 이미 발행 + 이번에 대체할 장
          const repSum = [...el.querySelectorAll('input[data-rep]:checked')]
            .map((cb) => active[Number(cb.dataset.rep)])
            .filter((it) => it && (!py || it.stage === sel.value))
            .reduce((a, it) => a + (Number(it.amt) || 0), 0);
          let left = 0;
          if (py) left = Math.max(0, py.amount - issuedOf(sel.value));
          else if (!split && iss && iss.uncertain) left = 0;
          else if (!split && iss && iss.total2 != null) left = Math.max(0, Number(iss.total2) - (Number(iss.issued_gross) || 0));
          else if (!split && !(iss && iss.has_issued)) left = Number(String(p['총액 2'] ?? '').replace(/,/g, '')) || 0;
          if (!(iss && iss.uncertain && !py)) left += repSum;
          if (!projVat || !amtN || (py && py.vatFree) || (split && !py)) { taxLine.style.display = 'none'; return; }
          const t = invoiceTaxParts(amtN, vatV, left);
          const fmtW = (n) => n.toLocaleString('ko-KR');
          taxLine.textContent = `공급가액 ${fmtW(t.supply)}원 · 세액 ${fmtW(t.tax)}원 · 합계 ${fmtW(t.total)}원`;
          taxLine.style.display = '';
        };
        ['input', 'change'].forEach((ev) => {
          const a = el.querySelector('#ilAmt'); if (a) a.addEventListener(ev, refreshTax);
          const v = el.querySelector('#ilVat'); if (v) v.addEventListener(ev, refreshTax);
        });
        el.querySelectorAll('input[data-rep]').forEach((cb) => cb.addEventListener('change', refreshTax));
        refreshTax();
        if (!sel || !hint) return;
        const amtByStage = Object.fromEntries(stageInfo.map((x) => [x.s, x.amt]));
        sel.addEventListener('change', () => {
          const paid = amtByStage[sel.value] || 0;
          const notes = [];
          // 나눠 내는 공사: 사람을 고르면 사업자명·이메일·발행 금액(부담액 − 이미 발행)·안내·수정발행 후보를 그 사람 것으로
          const py = payers[sel.value];
          if (py) {
            const s = sel.value;
            const pre = payerPrefill[s] || {};
            const bizEl = el.querySelector('#ilBiz');
            const emailEl = el.querySelector('#ilEmail');
            const amtEl = el.querySelector('#ilAmt');
            if (bizEl) bizEl.value = pre.name || py.name;
            if (emailEl) {
              emailEl.value = pre.email || py.email || '';
              emailEl.placeholder = emailEl.value ? '' : '이 사람 이메일이 없어요. 넣어 주세요.';
            }
            const per = perIssued[s] || {};
            const got = issuedOf(s);
            // 남은 공급가 = 서버 계산(총액1/총액2 비율) 우선, 조회 실패면 부가세 설정대로 환산
            const vatNow = (el.querySelector('#ilVat') || {}).value === 'sep';
            const leftGross = Math.max(0, py.amount - got);
            const leftSupply = per.remaining_supply != null ? Number(per.remaining_supply)
              : (vatNow ? Math.round(leftGross / 1.1) : leftGross);
            if (amtEl) amtEl.value = leftSupply > 0 ? leftSupply.toLocaleString('ko-KR') : '';
            const box = el.querySelector('#ilIssuedBox');
            if (box) {
              const txt = per.warn || (got > 0
                ? `${payerTitle(py)} 발행됨 ${got.toLocaleString()}원 / 부담액 ${py.amount.toLocaleString()}원`
                : '');
              box.textContent = txt;
              box.style.display = txt ? '' : 'none';
            }
            // 수정발행 후보 = 그 사람 칸 계산서만 (다른 사람 것은 숨기고 체크 해제)
            const repBox = el.querySelector('#ilRepBox');
            if (repBox) {
              let shown = 0;
              repBox.querySelectorAll('[data-rep-stage]').forEach((row) => {
                const mine = row.dataset.repStage === s;
                row.style.display = mine ? '' : 'none';
                if (!mine) { const cb = row.querySelector('input'); if (cb) cb.checked = false; }
                if (mine) shown += 1;
              });
              repBox.style.display = shown ? '' : 'none';
            }
            if (got >= py.amount - 1) {
              notes.push(['fa-file-invoice', `${payerTitle(py)} 계산서는 부담액만큼 이미 발행됐어요. 수정발행이면 기존 계산서를 체크해 주세요.`]);
            }
            if (py.method === '현금') notes.push(['fa-money-bill', '이 사람은 계산서 없이 현금으로 내기로 돼 있어요. 맞는지 확인해 주세요.']);
            if (py.method === '카드') notes.push(['fa-credit-card', '이 사람은 카드로 내기로 돼 있어요. 맞는지 확인해 주세요.']);
            if ((Number(py.received) || 0) <= 0) notes.push(['fa-clock', '선발행이에요. 이 사람은 아직 입금이 없으니 발행 금액을 확인해 주세요.']);
          } else if (sel.value && paid <= 0) {
            notes.push(['fa-clock', '선발행이에요. 이 단계는 아직 입금이 없으니 발행 금액을 확인해 주세요.']);
          }
          // 안내 줄 = [아이콘, 글] — 글은 textContent 로만 넣는다
          hint.replaceChildren(...notes.map(([ic, txt]) => {
            const row = document.createElement('div');
            const i = document.createElement('i');
            i.className = `fas ${ic} me-1`; i.setAttribute('aria-hidden', 'true');
            row.append(i, document.createTextNode(txt));
            return row;
          }));
          hint.style.display = notes.length ? '' : 'none';
        });
        sel.addEventListener('change', refreshTax);   // 위 처리(발행 금액 채움) 뒤에 다시 계산
      },
    });
  }

  // ─────────────────────── ④ 부담자 설정 (나눠 내는 공사) ───────────────────────
  /** 한 공사를 여러 사람이 나눠 내는 경우의 부담자 설정 — 매니저도 사용 (2026-10-19).
   *  구분은 자유(임대인·임차인, 한 법인의 두 사업자, 병원·원장 등 — 2026-10-20 범용화).
   *  사람은 고르기·숫자만 입력하고, 서버가 칸(첫째=계약금·둘째=잔금·셋째=중도금)을 정해 '○○ 부담자' 칸과
   *  칸 메모 맨 윗줄('◆ 임대인 이희승')을 형식대로 기록한다. 차수(몇 번째 돈)는 입금 기록 때 메모에 남는다.
   *  여는 곳은 아코디언 [부담자 설정]뿐(2026-10-21 등록 창 체크박스 제거 — 공사 뒤에 협의되는 경우가 많음). */
  async openPayerModal(code) {
    const c = String(code || '').trim();
    // 아코디언을 펼칠 때 미리 받아 둔 값 → 클릭 즉시 열림. 저장 때 서버가 시트 최신값으로 다시 검사한다.
    let info = await (this._payersP[c] || (this._payersP[c] = this._fetchPayers(c)));
    if (!info) {
      delete this._payersP[c];   // 실패한 조회는 재사용하지 않고 한 번 더
      info = await this._fetchPayers(c);
    }
    if (!info) {
      this._toast('부담자 정보를 불러오지 못했어요. 화면을 새로 고친 뒤 다시 열어 주세요.', 'error');
      return;
    }
    const total2 = Number(info.total2 || 0);
    const sv = info.stage_values || {};
    const fmt = (n) => (Number(n) || 0).toLocaleString('ko-KR');
    const num = (v) => Number(String(v == null ? '' : v).replace(/[^\d]/g, '')) || 0;
    const STAGES3 = ['계약금', '중도금', '잔금'];
    // 부가세 별도 표기(2026-10-21 사용자 요청 — 다른 화면과 같게). 칸에는 지금처럼 '받을 돈'(부가세 포함)을 적고,
    //   창에서만 부가세 별도로 보여 주고 입력받는다. 비율 = 부가세 별도 공사면 1.1 (서버 payer_split.vat_ratio 와 같음,
    //   총액 비율 아님 — '현금 · 부가세 없음' 몫이 있으면 총액 2 가 줄어 비율이 틀어짐).
    //   현금을 부가세 없이 받는 사람('현금 · 부가세 없음')은 나누지 않음 — G4148 임대인 600만, G4151·52 현금은 부가세 포함.
    const proj = this._findProject(c) || {};
    // 사람(칸)별 계산서 발행액 — 끊은 사람은 자동 채움이 부담액을 바꾸지 않게. 조회 실패면 시트의 '○○ 계산서' 표시로.
    let issAll = null;
    try { issAll = await (this._issuedP[c] || (this._issuedP[c] = this._fetchIssued(c))); } catch (_) { issAll = null; }
    const issuedOfStage = (s) => {
      if (!s) return 0;
      const one = issAll && issAll.payers ? issAll.payers[s] : null;
      if (one) return Number(one.issued) || 0;
      const tok = String(proj[`${s} 계산서`] ?? '').trim();
      return tok === '발행' || tok === '일반' ? 1 : 0;   // 금액은 몰라도 '끊었음'만 알면 됨
    };
    const total1 = Number(info.total1 != null ? info.total1 : num(proj['총액 1'])) || 0;
    const ratio = Number(info.vat_ratio) || (vatFlag({ ...proj, '총액 1': total1, '총액 2': total2 }) ? 1.1 : 1);
    const vatSep = ratio > 1;
    // 금액 방식(2026-12-04 부장님 — 부담자마다 'VAT 별도·VAT 포함·VAT 없음'). 칸에는 늘 받을 돈(부가세 포함)을 적는다.
    //   VAT 별도(기본) = ×1.1 / VAT 포함 = 넣은 값 그대로 / VAT 없음 = 현금 · 부가세 없음(vat_free, 결제 방식은 현금 고정).
    //   부가세 없는 공사는 금액이 하나라 방식 고르기를 숨긴다. 금액 규칙은 utils/payerSplit.js(시험 대상).
    const KIND_LABEL = { supply: 'VAT 별도', gross: 'VAT 포함', none: 'VAT 없음' };
    // 저장된 사람은 칸 배정 순서(계약금 → 잔금 → 중도금)대로 — 서버가 줄 순서로 칸을 정하므로 다시 저장해도 그대로
    const saved = (info.payers || []).slice()
      .sort((a, b) => PAYER_ORDER.indexOf(a.stage) - PAYER_ORDER.indexOf(b.stage));
    const init = saved.length ? saved : [{ role: '', method: '계산서' }, { role: '', method: '계산서' }];
    const methodOpts = ['계산서', '현금', '카드'];
    const rowHtml = (p) => {
      const vf = !!p.vat_free && vatSep;
      const gross = Number(p.amount) || 0;
      const kind = vf ? 'none' : 'supply';
      const share = gross ? payerSupplyOf(gross, vatSep, vf) : 0;
      const method = vf ? '현금' : (p.method || '계산서');
      // data-pair-*: 손대지 않고 저장하면 원래 받을 돈 그대로 보냄(1원 반올림 어긋남 방지). VAT 없음 줄은 짝 없음.
      //   data-touched: 입력자가 금액을 직접 넣은 줄 — 자동 채움이 덮어쓰지 않는다(저장된 줄도 처음엔 손 안 댄 줄)
      return `
      <div class="pl-row mb-2" style="position:relative; border:1px solid var(--gray-200); border-radius:8px; padding:.6rem .7rem;"
           data-kind="${kind}" data-pair-gross="${vf ? 0 : gross}" data-pair-share="${vf || !gross ? '' : share}" data-touched=""
           data-received="${Number(p.received) || 0}" data-issued="${issuedOfStage(p.stage)}" data-saved-stage="${esc(p.stage || '')}"
           data-gross-orig="${gross}">
        <div class="d-flex gap-2 mb-2" style="padding-right:2.4rem;">
          <input class="form-control form-control-sm" data-f="role" list="plRoleList" value="${esc(p.role || '')}"
                 placeholder="구분 (예: 임대인)" aria-label="구분" style="max-width:128px;">
          <input class="form-control form-control-sm" data-f="name" value="${esc(p.name || '')}"
                 placeholder="사업자명 (거래처 탭에서 검색)" aria-label="사업자명" autocomplete="off">
        </div>
        <div class="d-flex gap-2 flex-wrap">
          ${vatSep ? `<select class="form-select form-select-sm" data-f="kind" aria-label="금액 방식" style="max-width:112px;">
            ${['supply', 'gross', 'none'].map((k) => `<option value="${k}" ${kind === k ? 'selected' : ''}>${KIND_LABEL[k]}</option>`).join('')}
          </select>` : ''}
          <input class="form-control form-control-sm" data-f="amount" inputmode="numeric" aria-label="부담액"
                 value="${share ? fmt(share) : ''}" placeholder="부담액" style="max-width:140px; font-variant-numeric:tabular-nums;">
          <select class="form-select form-select-sm" data-f="method" aria-label="결제 방식" style="max-width:96px;" ${vf ? 'disabled' : ''}
                  title="${vf ? 'VAT 없음은 현금으로만 받아요' : '결제 방식'}">
            ${methodOpts.map((m) => `<option value="${m}" ${method === m ? 'selected' : ''}>${m}</option>`).join('')}
          </select>
          <select class="form-select form-select-sm" data-f="stage" aria-label="돈이 쌓일 칸" style="max-width:112px;" title="이 사람 돈이 쌓일 칸 (보통은 자동)">
            <option value="">칸 자동</option>
            ${PAYER_ORDER.map((s) => `<option value="${s}" ${p.stage === s ? 'selected' : ''}>${s} 칸</option>`).join('')}
          </select>
          <input class="form-control form-control-sm" data-f="biz_no" value="${esc(p.biz_no || '')}"
                 placeholder="사업자번호" aria-label="사업자번호" style="max-width:130px;">
          <input class="form-control form-control-sm" data-f="email" value="${esc(p.email || '')}"
                 placeholder="계산서 받을 이메일" aria-label="계산서 받을 이메일" style="min-width:150px; flex:1;">
        </div>
        <div class="pl-suggest small" style="display:none; margin-top:.35rem;"></div>
        <div class="pl-info small text-muted" style="margin-top:.35rem;"></div>
        <div class="pl-note small" role="status" style="display:none; margin-top:.35rem; padding:.3rem .55rem; border-radius:6px;
             background:#fff7ed; color:#9a3412;"></div>
        <button type="button" class="btn btn-sm btn-outline-danger" data-pl-del title="이 줄 빼기" aria-label="이 줄 빼기"
                style="position:absolute; top:.6rem; right:.7rem;">
          <i class="fas fa-xmark" aria-hidden="true"></i></button>
      </div>`;
    };
    const fv = (r, f) => ((r.querySelector(`[data-f="${f}"]`) || {}).value || '').trim();
    const rowState = (r) => ({
      kind: vatSep ? (fv(r, 'kind') || 'supply') : 'supply', value: num(fv(r, 'amount')),
      pairGross: Number(r.dataset.pairGross) || 0, pairShare: r.dataset.pairShare == null ? '' : r.dataset.pairShare,
      // 이미 돈을 받았거나 계산서를 끊은 사람은 자동 채움이 부담액을 바꾸지 않는다(과입금·수정발행이 말없이 생김)
      touched: r.dataset.touched === '1' || (Number(r.dataset.received) || 0) > 0 || (Number(r.dataset.issued) || 0) > 0,
    });
    const rowGrossOf = (r) => rowGross(rowState(r), vatSep);
    // 줄 아래 안내 — VAT 포함: '공급가액 X원 + 세액 Y원', 그 밖: '받을 돈 X원 (VAT 포함/부가세 없음)', 저장된 줄은 칸·받은 돈
    const refreshInfo = (r) => {
      const box = r.querySelector('.pl-info');
      const note = r.querySelector('.pl-note');
      if (!box) return;
      const st = rowState(r);
      const gross = rowGrossOf(r);
      const parts = [];
      if (vatSep && gross && st.kind === 'gross') {
        // 세액 = 넣은 금액 − 공급가액 → 둘의 합이 늘 넣은 금액 (10,000,000 = 9,090,909 + 909,091)
        const pt = payerVatParts(gross, vatSep, false);
        parts.push(`공급가액 ${fmt(pt.supply)}원 + 세액 ${fmt(pt.vat)}원`);
      } else if (vatSep && gross) {
        parts.push(`받을 돈 ${fmt(gross)}원 (${st.kind === 'none' ? '부가세 없음' : 'VAT 포함'})`);
      }
      // 칸·받은 돈·남음(더 받음·완납)·계산서 끊음 — 받은 돈이 더 많으면 '더 받음'(표시만, payerStatusPieces)
      parts.push(...payerStatusPieces({ stage: r.dataset.savedStage, gross,
        received: r.dataset.received, issued: r.dataset.issued }));
      // 조각마다 줄바꿈 없이 묶음 — 좁은 창에서 '계산서 / 끊음'처럼 꼬리만 떨어지지 않고 ' · ' 자리에서만 끊김
      box.innerHTML = parts.map((p, i) => `<span style="white-space:nowrap;">${esc(p)}${i < parts.length - 1 ? ' ·' : ''}</span>`).join(' ');
      box.style.display = parts.length ? '' : 'none';
      // 바뀜 안내 — 상태 줄 끝에 묻히지 않게 따로 한 줄(강조 바탕 하나)
      if (!note) return;
      const notes = [];
      if (r.dataset.grossNote) {
        notes.push(r.dataset.grossNote);
        if ((Number(r.dataset.issued) || 0) > 0) notes.push('계산서를 끊은 사람이라 수정발행이 필요할 수 있어요');
      }
      if (r.dataset.autoFilled === '1' && gross) notes.push('남은 금액으로 채웠어요');
      note.innerHTML = notes.length
        ? `<i class="fas fa-circle-info" aria-hidden="true" style="margin-right:.35rem;"></i>${esc(notes.join(' · '))}` : '';
      note.style.display = notes.length ? '' : 'none';
    };
    const deposits = STAGES3.map((s) => `${s} ${fmt(sv[s])}원`).join(' · ');
    const totalTxt = vatSep ? `${fmt(total1)}원 (VAT 별도)` : `${fmt(total2)}원`;
    // 기본 예시는 흔한 경우만 (병원·원장 같은 특수한 경우는 직접 입력 — 2026-10-21 사용자 결정)
    const ROLE_EXAMPLES = ['임대인', '임차인', '본점', '지점', '법인', '개인사업자'];
    const body = `
      <div class="small text-muted mb-2">한 공사를 여러 사람이 나눠 낼 때만 설정해요.
        예: 임대인과 임차인, 한 법인의 두 사업자.<br>
        사람마다 칸이 하나씩 정해져요(첫째 계약금 칸, 둘째 잔금 칸, 셋째 중도금 칸). 각자 낸 돈은 자기 칸에 쌓이고,
        몇 번째 돈인지(계약금·중도금·잔금·일시불)는 입금 메모에 차수로 남아요.</div>
      <div class="small mb-2" style="background:#f8f9fa; border-radius:8px; padding:.45rem .65rem;">
        지금까지 입금: ${deposits} · 공사 총액: ${totalTxt}</div>
      ${vatSep ? `<div class="small text-muted mb-2">금액은 사람마다 VAT 별도·포함·없음 중 골라 넣어요.
        한 사람 금액을 넣으면 손대지 않은 마지막 사람에게 남은 금액이 채워지고, 그 금액도 고칠 수 있어요.</div>` : ''}
      <datalist id="plRoleList">${ROLE_EXAMPLES.map((r) => `<option value="${r}"></option>`).join('')}</datalist>
      <div id="plRows">${init.map(rowHtml).join('')}</div>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="plAdd"><i class="fas fa-plus" aria-hidden="true"></i> 부담자 추가</button>
      <div id="plSum" class="small mt-2" role="status" style="white-space:pre-line;"></div>
      <div class="small text-muted mt-1">모두 빼고 저장하면 나눠 내기가 해제돼요.</div>`;

    // 서버로는 늘 받을 돈(부가세 포함)을 보냄. kind = 금액 방식(서버는 VAT 포함 줄이 있으면 합계를 정확히 맞는지 봄)
    const collect = (el) => [...el.querySelectorAll('.pl-row')].map((r) => {
      const st = rowState(r);
      const none = vatSep && st.kind === 'none';
      return { role: fv(r, 'role'), name: fv(r, 'name'), amount: st.value ? String(rowGrossOf(r)) : '',
        kind: st.kind, method: none ? '현금' : fv(r, 'method'), vat_free: none,
        stage: fv(r, 'stage'), biz_no: fv(r, 'biz_no'), email: fv(r, 'email') };
    }).filter((p) => p.name || p.amount);
    const basisOf = (payers) => (payers.some((p) => p.kind === 'gross') ? 'gross' : 'supply');

    // 합계 확인 — 판정은 utils/payerSplit.shareCheck(서버 payer_split.share_check 미러: 저장 경고·밤 정합성 점검과 같음).
    //   VAT 포함 줄이 있으면 받을 돈 합이 저장 뒤 총액2와 정확히 같아야 맞음.
    const refreshSum = (el) => {
      const rows = collect(el);
      const box = el.querySelector('#plSum');
      if (!box) return;
      const list = rows.map((p) => ({ amount: Number(p.amount) || 0, vatFree: !!p.vat_free }));
      const basis = basisOf(rows);
      const chk = shareCheck(list, { total1, total2, vatSep, basis });
      if (!vatSep || !total1) {
        box.textContent = `부담액 합계 ${fmt(chk.gross)}원 / 공사 총액 ${fmt(total2)}원${chk.ok ? '' : ` (차이 ${fmt(total2 - chk.gross)}원)`}`;
        box.style.color = chk.ok ? '#1c7c3d' : '#d9480f';
        return;
      }
      const shareSum = [...el.querySelectorAll('.pl-row')].reduce((a, r) => a + rowShare(rowState(r), true), 0);
      let txt = `부담액 합계 ${fmt(shareSum)}원 / 공사 총액 ${fmt(total1)}원 (VAT 별도)`
        + (shareSum !== total1 && !chk.ok ? ` · 차이 ${fmt(total1 - shareSum)}원` : '');
      // 받을 돈(부가세 포함) — 저장 뒤 총액2와 비교. VAT 포함 줄이 있거나 어긋날 때만 보여 줌(늘 보이면 숫자만 많아짐)
      if (basis === 'gross' || chk.gross !== chk.want) {
        txt += `\n받을 돈 합계 ${fmt(chk.gross)}원 / 총액2: ${fmt(chk.want)}원`
          + (chk.gross !== chk.want && !chk.ok ? ` · 차이 ${fmt(chk.want - chk.gross)}원` : '');
      }
      // 시트 총액2 만 따로 고쳐진 공사 — 별도 합은 맞는데 받을 돈 합이 시트 총액2와 다름(서버도 저장 때 같은 것을 묻는다)
      if (chk.kind === 'total2') {
        txt += `\n받을 돈 합계가 지금 총액2(${fmt(total2)}원)와 ${fmt(total2 - chk.gross)}원 달라요.`;
      }
      // 'VAT 없음' 몫엔 부가세를 안 붙여 총액 2 를 시스템이 다시 계산(저장 때 시트·PM 반영 + 경영지원 알림)
      const vf = list.filter((p) => p.vatFree).reduce((a, p) => a + p.amount, 0);
      const hadVf = (info.payers || []).some((p) => p.vat_free);   // 원래 있었다가 빼면 표준 계산으로 되돌아감
      const t2Changes = (vf > 0 || hadVf) && total2 > 0 && chk.want !== total2;
      // 표기는 PM 화면과 같게 '총액2'(붙여 씀), 금액과는 콜론으로 구분 — '총액 2 17,046,200원'이 2억으로 읽혔음(10-21)
      if (vf > 0) txt += `\nVAT 없음 ${fmt(vf)}원엔 부가세를 붙이지 않아요.`;
      if (t2Changes) txt += `\n저장하면 총액2가 ${fmt(total2)}원 → ${fmt(chk.want)}원으로 바뀌고 경영지원에 알림이 가요.`;
      box.textContent = txt;
      box.style.color = !chk.ok ? '#d9480f' : (t2Changes ? '#191f28' : '#1c7c3d');
    };

    // 나머지 자동 채움 — 손대지 않은 마지막 줄(지금 고친 줄 빼고)에 남은 금액(utils/payerSplit.fillRemaining)
    const autoFill = (el, editedRow) => {
      const rows = [...el.querySelectorAll('.pl-row')];
      const res = fillRemaining(rows.map(rowState), rows.indexOf(editedRow), { total1, total2, vatSep });
      if (!res) return;
      const r = rows[res.idx];
      const amt = r.querySelector('[data-f="amount"]');
      if (!amt) return;
      const before = num(amt.value);
      amt.value = res.value ? fmt(res.value) : '';
      r.dataset.pairGross = String(res.pairGross || 0);
      r.dataset.pairShare = res.pairShare === '' || res.pairShare == null ? '' : String(res.pairShare);
      // '남은 금액으로 채웠어요'는 숫자가 실제로 바뀐 때만(같은 값이면 원래 표시 그대로)
      if (res.value !== before) r.dataset.autoFilled = res.value ? '1' : '';
      refreshInfo(r);
    };
    const afterChange = (el, r) => {
      autoFill(el, r);
      el.querySelectorAll('.pl-row').forEach(refreshInfo);
      refreshSum(el);
    };

    const bindRow = (el, r) => {
      const del = r.querySelector('[data-pl-del]');
      if (del) del.addEventListener('click', () => { r.remove(); afterChange(el, null); });
      const amt = r.querySelector('[data-f="amount"]');
      if (amt) {
        amt.addEventListener('input', () => {
          // 직접 넣은 줄 — 자동 채움이 덮어쓰지 않는다. 비우면 다시 채울 수 있는 줄로
          r.dataset.touched = num(amt.value) ? '1' : '';
          r.dataset.autoFilled = '';
          if ((Number(r.dataset.issued) || 0) > 0) {
            // 계산서를 끊은 줄은 금액을 직접 고쳐도 처음 받을 돈과 비교해 바뀜 안내(처음 값으로 돌아오면 지움 — 표시만)
            const base = Number(r.dataset.grossOrig) || 0;
            r.dataset.grossBase = base ? String(base) : '';
            r.dataset.grossNote = grossChangeNote(base, rowGrossOf(r));
          } else {
            r.dataset.grossNote = '';
            r.dataset.grossBase = '';
          }
          afterChange(el, r);
        });
        amt.addEventListener('blur', () => {
          const n = num(amt.value);
          amt.value = n ? fmt(n) : '';
        });
      }
      const kindSel = r.querySelector('[data-f="kind"]');
      const meth = r.querySelector('[data-f="method"]');
      if (kindSel) {
        let prev = kindSel.value;
        kindSel.addEventListener('change', () => {
          // 공급가 몫을 그대로 두고 그 방식의 숫자로 바꿈(rowSwitchKind) — 별도 6,042,000 → 없음 6,042,000.
          //   받을 돈을 유지하면 부가세 없는 사람이 부가세만큼 더 내는 것처럼 남는다(11-03 G4151 가짜 과입금).
          const st = { ...rowState(r), kind: prev };
          const grossBefore = rowGross(st, vatSep);
          const nx = rowSwitchKind(st, kindSel.value, vatSep);
          if (amt) amt.value = nx.value ? fmt(nx.value) : '';
          r.dataset.pairGross = String(nx.pairGross || 0);
          r.dataset.pairShare = nx.pairShare === '' || nx.pairShare == null ? '' : String(nx.pairShare);
          prev = kindSel.value;
          // 받을 돈이 바뀌면 한 번 알려 줌(VAT 없음 ↔ 별도·포함) — 받을 돈을 그대로 두려면 금액을 다시 넣으면 됨
          const grossAfter = rowGrossOf(r);
          //   비교 기준은 처음 방식을 바꾸기 전 받을 돈 — 원래대로 돌리면 안내도 사라짐
          if (!r.dataset.grossBase) r.dataset.grossBase = String(grossBefore || 0);
          r.dataset.grossNote = grossChangeNote(r.dataset.grossBase, grossAfter);
          // VAT 없음 = 현금 · 부가세 없음 — 결제 방식은 현금으로 고정
          if (meth) {
            const none = kindSel.value === 'none';
            // VAT 없음으로 가기 전 결제 방식을 기억했다가 되돌릴 때 복원(계산서 사람이 '현금'으로 남지 않게)
            if (none && !meth.disabled) r.dataset.prevMethod = meth.value;
            if (!none && meth.disabled && r.dataset.prevMethod) meth.value = r.dataset.prevMethod;
            if (none) meth.value = '현금';
            meth.disabled = none;
            meth.title = none ? 'VAT 없음은 현금으로만 받아요' : '결제 방식';
          }
          afterChange(el, r);
        });
      }
      refreshInfo(r);
      // 거래처 탭 자동완성 — 고르면 사업자명·사업자번호·이메일 채움
      const name = r.querySelector('[data-f="name"]');
      const sug = r.querySelector('.pl-suggest');
      let timer = null;
      if (name && sug) {
        name.addEventListener('input', () => {
          clearTimeout(timer);
          const q = name.value.trim();
          if (q.length < 2) { sug.style.display = 'none'; return; }
          timer = setTimeout(async () => {
            try {
              const resp = await fetch(`/api/invoice/partner-search?q=${encodeURIComponent(q)}`, { credentials: 'same-origin' });
              const json = await resp.json().catch(() => ({}));
              const items = (json.data && json.data.items) || [];
              if (!items.length) { sug.style.display = 'none'; return; }
              sug.innerHTML = items.map((it, k) => `<a href="#" data-k="${k}" class="d-block text-decoration-none"
                  style="padding:2px 4px;">${esc(it.name)} <span class="text-muted">${esc(it.bno || '')}${it.ceo ? ` · ${esc(it.ceo)}` : ''}</span></a>`).join('');
              sug.style.display = '';
              sug.querySelectorAll('a[data-k]').forEach((a) => a.addEventListener('click', (ev) => {
                ev.preventDefault();
                const it = items[Number(a.dataset.k)] || {};
                name.value = it.name || name.value;
                const bn = r.querySelector('[data-f="biz_no"]');
                const em = r.querySelector('[data-f="email"]');
                if (bn && it.bno) bn.value = it.bno;
                if (em && it.email) em.value = it.email;
                sug.style.display = 'none';
              }));
            } catch (_) { sug.style.display = 'none'; }
          }, 250);
        });
      }
    };

    this._showModal(`부담자 설정 — ${c}`, body, async (el) => {
      const payers = collect(el);
      const basis = basisOf(payers);   // 서버는 VAT 포함 줄이 있으면 합계를 정확히 맞는지 봄(경고 문구도 그 기준)
      let r = await this._postRaw(`/api/invoice/payers/${encodeURIComponent(c)}`, { payers, basis });
      if (!r.ok && r.code === 'PAYER_TOTAL_CHECK') {
        if (!window.confirm(`${r.message}\n\n그대로 저장할까요?`)) return r.message;
        r = await this._postRaw(`/api/invoice/payers/${encodeURIComponent(c)}`, { payers, basis, confirm_total: true });
      }
      if (!r.ok) return r.message;
      this._payersP[c] = this._fetchPayers(c);   // 저장한 값으로 다음 열기 준비
      const fields = (r.data && r.data.fields) || {};
      try {
        if (window.projectRowAccordion && Object.keys(fields).length) {
          window.projectRowAccordion.applyExternalFields(c, fields);
        }
      } catch (_) { /* noop */ }
      this._toast(payers.length ? '부담자를 저장했어요.' : '나눠 내기를 해제했어요.', 'success');
      return null;
    }, {
      icon: 'fa-people-arrows', submitLabel: '저장', maxWidth: 640,
      onRender: (el) => {
        el.querySelectorAll('.pl-row').forEach((r) => bindRow(el, r));
        refreshSum(el);
        const add = el.querySelector('#plAdd');
        if (add) {
          add.addEventListener('click', () => {
            const rows = el.querySelector('#plRows');
            if (!rows || rows.querySelectorAll('.pl-row').length >= 3) {
              this._toast('부담자는 3명까지 정할 수 있어요.', 'warning');
              return;
            }
            rows.insertAdjacentHTML('beforeend', rowHtml({ method: '계산서' }));
            const nr = rows.lastElementChild;
            bindRow(el, nr);
            afterChange(el, null);   // 새 줄에 남은 금액(없으면 빈 칸)
          });
        }
      },
    });
  }

  // POST(JSON) → {ok, code, message, data}. APIResponse error.{code,message} 파싱.
  async _postRaw(url, payload) {
    try {
      const resp = await fetch(url, {
        method: 'POST', credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload || {}),
      });
      const json = await resp.json().catch(() => ({}));
      const ok = resp.ok && json.success !== false;
      const e = json.error;
      const isObj = e && typeof e === 'object';
      const message = (isObj ? e.message : e) || json.message || (ok ? '' : `요청이 실패했어요(HTTP ${resp.status}).`);
      return { ok, code: (isObj ? e.code : '') || '', message, data: json.data };
    } catch (_) {
      return { ok: false, code: 'NETWORK', message: '서버에 연결하지 못했어요. 인터넷 연결을 확인한 뒤 다시 해 주세요.' };
    }
  }

  // ─────────────────────── 모달 (A/S 와 동일 룩) ───────────────────────
  _showModal(title, bodyHtml, onSubmit, opts = {}) {
    const host = this._modalHost();
    const icon = opts.icon || 'fa-file-invoice';
    const submitLabel = opts.submitLabel || '확인';
    host.innerHTML = `
      <div class="modal fade" id="ilActionModal" tabindex="-1">
        <div class="modal-dialog modal-dialog-centered" style="max-width: ${Number(opts.maxWidth) || 520}px;"><div class="modal-content">
          <div class="modal-header" style="background-color:#fafbfc; border-bottom:1px solid var(--gray-200); padding:1.1rem 1.25rem;">
            <h5 class="modal-title" style="font-weight:600; color:var(--gray-900); display:flex; align-items:center; gap:0.5rem;">
              <i class="fas ${icon}" style="color:#6b7684;" aria-hidden="true"></i>${esc(title)}</h5>
            <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="닫기"></button></div>
          <div class="modal-body">${bodyHtml}<div id="ilModalAlert" class="text-danger small mt-2" role="alert" style="white-space:pre-line;"></div></div>
          <div class="modal-footer" style="background-color:var(--gray-50); border-top:1px solid var(--gray-200); padding:1rem 1.25rem;">
            <button type="button" class="btn as-btn-cancel" data-bs-dismiss="modal">취소</button>
            <button type="button" class="btn as-btn-submit" id="ilModalSubmit">${esc(submitLabel)}</button>
          </div>
        </div></div>
      </div>`;
    const el = host.querySelector('#ilActionModal');
    this._modal = new bootstrap.Modal(el);
    const submitBtn = el.querySelector('#ilModalSubmit');
    submitBtn.addEventListener('click', async () => {
      submitBtn.disabled = true;
      const err = await onSubmit(el);
      submitBtn.disabled = false;
      if (err) { el.querySelector('#ilModalAlert').textContent = err; return; }
      this._modal.hide();
    });
    if (typeof opts.onRender === 'function') { try { opts.onRender(el); } catch (_) {} }
    this._modal.show();
  }

  _showAlert(title, message, opts = {}) {
    const host = this._modalHost();
    const icon = opts.icon || 'fa-triangle-exclamation';
    const color = opts.iconColor || '#e0a800';
    host.innerHTML = `
      <div class="modal fade" id="ilActionModal" tabindex="-1">
        <div class="modal-dialog modal-dialog-centered" style="max-width: 460px;"><div class="modal-content">
          <div class="modal-header" style="background-color:#fafbfc; border-bottom:1px solid var(--gray-200); padding:1.1rem 1.25rem;">
            <h5 class="modal-title" style="font-weight:600; color:var(--gray-900); display:flex; align-items:center; gap:0.5rem;">
              <i class="fas ${icon}" style="color:${color};"></i>${esc(title)}</h5>
            <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="닫기"></button></div>
          <div class="modal-body" style="padding:1.25rem;">
            <div style="display:flex; gap:0.75rem; align-items:flex-start;">
              <i class="fas ${icon}" style="color:${color}; font-size:1.6rem; line-height:1; margin-top:0.1rem;"></i>
              <div style="font-size:var(--font-size-sm); line-height:1.55; color:var(--gray-800);">${esc(message).replace(/\n/g, '<br>')}</div>
            </div>
          </div>
          <div class="modal-footer" style="background-color:var(--gray-50); border-top:1px solid var(--gray-200); padding:0.85rem 1.25rem;">
            <button type="button" class="btn as-btn-submit" data-bs-dismiss="modal">확인</button>
          </div>
        </div></div>
      </div>`;
    const el = host.querySelector('#ilActionModal');
    this._modal = new bootstrap.Modal(el);
    this._modal.show();
  }
}
