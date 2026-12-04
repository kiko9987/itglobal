/**
 * ProjectNudge — 공사 담당자에게 알리기 (2026-12-04, 관리자 전용).
 *
 * 아코디언 위쪽 버튼 줄의 [담당자에게 알리기] → 작은 창에서 사유(계산서 발행·수금·금액 확인·계약서)를 고르고 보내면
 * 그 공사 담당자 슬랙 개인 메시지로 간다. 같은 공사·같은 사유는 하루 한 번(서버가 막음).
 * 12-05: 사유를 여러 개 골라 한 통으로 보낼 수 있다(체크). 미리 골라 두는 것은 가장 급한 하나뿐.
 *        계약서는 자동 근거가 없어 메모가 있어야 보낼 수 있다.
 * 버튼은 ProjectRowAccordion.generateNudgeButton 이 관리자에게만 만든다. 서버(/api/project-nudge)도 같은 권한을 본다.
 *
 * 창은 InvoiceLicense 와 같은 자리(#invoiceModalHost)·같은 id(#ilActionModal)에 그린다 — 한 번에 하나만 뜨고,
 * PC·휴대폰 창 스타일(modal-system.css·pm-mobile.css)을 그대로 물려받는다.
 */
import logger from '../utils/logger.js';

function esc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function attr(v) {
  return String(v == null ? '' : v).replace(/["\\]/g, '\\$&');
}

/** '2026-12-04 14:03:22' → '12/4 14:03' (시각이 없으면 날짜만) */
function shortAt(at) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/.exec(String(at || ''));
  if (!m) return '';
  const day = `${Number(m[2])}/${Number(m[3])}`;
  return m[4] ? `${day} ${m[4]}:${m[5]}` : day;
}

const SEND_TIMEOUT_MS = 30000;   // 서버가 슬랙에 묻고 답하는 데 걸리는 시간보다 넉넉히
const MEMO_REQUIRED_FALLBACK = ['contract'];   // 서버가 memo_required 를 안 주면(옛 서버) — 옛 서버엔 계약서 사유 자체가 없다

const isAdmin = () => ['admin', 'super_admin'].includes(window.userRole || '');

export default class ProjectNudge {
  constructor() {
    this._modal = null;
    this._last = {};   // code → 마지막 알림(없으면 null) — 아코디언을 다시 그릴 때 바로 채우려고
    window.projectNudge = this;
  }

  // ───────────────────────────── 서버 ─────────────────────────────
  /** timeoutMs 를 주면 그 시간 안에 답이 없을 때 code 'TIMEOUT' 으로 돌려준다(보내기 — 갔는지 모르는 상태). */
  async _api(url, payload, timeoutMs) {
    const ctl = timeoutMs && typeof AbortController === 'function' ? new AbortController() : null;
    const timer = ctl ? setTimeout(() => ctl.abort(), timeoutMs) : null;
    try {
      const base = { credentials: 'same-origin', headers: { Accept: 'application/json' } };
      if (ctl) base.signal = ctl.signal;
      const resp = await fetch(url, payload === undefined ? base : {
        ...base,
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
        body: JSON.stringify(payload),
      });
      const json = await resp.json().catch(() => null);
      // 로그인이 풀리면 서버가 로그인 화면으로 돌려보내(HTML) JSON 이 아니게 온다
      if (resp.status === 401 || (!json && (resp.redirected || resp.ok))) {
        return { ok: false, code: 'LOGIN', message: '로그인이 풀렸습니다. 화면을 새로 고쳐 다시 로그인한 뒤 눌러 주세요.' };
      }
      if (!json) {
        return { ok: false, code: 'BAD_RESPONSE', message: `서버가 알 수 없는 답을 보냈습니다 (HTTP ${resp.status}). 잠시 뒤 다시 해 주세요.` };
      }
      const e = json.error;
      const isObj = e && typeof e === 'object';
      const ok = resp.ok && json.success === true;
      return {
        ok,
        code: (isObj ? e.code : '') || '',
        message: (isObj ? e.message : e) || (ok ? '' : `요청이 실패했습니다 (HTTP ${resp.status}).`),
        details: (isObj && e.details) || null,
        data: json.data,
      };
    } catch (err) {
      logger.warn('[알리기] 요청 실패', err);
      if (err && err.name === 'AbortError') {
        return { ok: false, code: 'TIMEOUT', message: '서버의 답을 받지 못했습니다.' };
      }
      return { ok: false, code: 'NETWORK', message: '서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.' };
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  // ───────────────────── 아코디언 '마지막 알림' ─────────────────────
  /** 아코디언을 그린 직후 — 마지막 알림 한 줄을 불러와 버튼 옆에 적는다(관리자만). */
  onAccordionRendered(projectCode) {
    const code = String(projectCode || '').trim();
    if (!code || !isAdmin()) return;
    if (code in this._last) this._paintLast(code);
    this._api(`/api/project-nudge/${encodeURIComponent(code)}/last`).then((r) => {
      if (!r.ok) {
        logger.warn(`[알리기] 마지막 알림 조회 실패 (${code}): ${r.message}`);
        this._paintLast(code, '마지막 알림을 불러오지 못했습니다');
        return;
      }
      this._last[code] = (r.data && r.data.last) || null;
      this._paintLast(code);
    });
  }

  _paintLast(code, failText) {
    const el = document.querySelector(`[data-nudge-last="${attr(code)}"]`);
    if (!el) return;   // 아직 문서에 안 붙었거나 편집 중 — 다음에 그릴 때 채운다
    const btn = el.parentElement && el.parentElement.querySelector('.nudge-btn');
    if (btn && !btn.dataset.baseTitle) btn.dataset.baseTitle = btn.title;
    const setBtnTitle = (extra) => { if (btn) btn.title = extra ? `${btn.dataset.baseTitle}\n${extra}` : btn.dataset.baseTitle; };
    const last = this._last[code];
    if (failText) {
      el.textContent = failText;
      el.removeAttribute('title');
      el.hidden = false;
      setBtnTitle(failText);
      return;
    }
    if (!last) { el.hidden = true; el.textContent = ''; setBtnTitle(''); return; }
    const unknown = last.state === 'unknown';
    el.textContent = `마지막 알림 ${shortAt(last.at)} · ${last.label}${unknown ? ' · 갔는지 확인 안 됨' : ''}`;
    el.title = `${last.by_name || '관리자'} 님이 ${last.to_name || '담당자'} 님에게 보냄${last.memo ? ` — ${last.memo}` : ''}`;
    el.hidden = false;
    setBtnTitle(`${el.textContent} (${el.title})`);   // 좁은 PC 에서는 옆 글자가 숨어 버튼 설명으로만 보인다
  }

  // ───────────────────────────── 창 ─────────────────────────────
  _host() {
    let host = document.getElementById('invoiceModalHost');
    if (!host) {
      host = document.createElement('div');
      host.id = 'invoiceModalHost';
      document.body.appendChild(host);
    }
    return host;
  }

  async open(projectCode) {
    const code = String(projectCode || '').trim();
    if (!code || !isAdmin()) return;
    if (this._opening) return;   // 두 번 눌러도 창은 하나
    this._opening = true;
    try {
      if (!window.bootstrap || !window.bootstrap.Modal) throw new Error('bootstrap.Modal 없음');
      const r = await this._api(`/api/project-nudge/${encodeURIComponent(code)}`);
      this._show(code, r);
    } catch (err) {
      // 창을 못 띄운 채 아무 일도 없는 것처럼 보이지 않게 한다
      logger.error('[알리기] 창 열기 실패', err);
      window.alert('알리기 창을 열지 못했습니다. 화면을 새로 고친 뒤 다시 눌러 주세요.');
    } finally {
      this._opening = false;
    }
  }

  /** keepChecked: 다시 그릴 때 사람이 골라 둔 것을 그대로 두려고(없으면 서버가 고른 가장 급한 하나만). */
  _reasonHtml(st, keepChecked) {
    const canSend = !!(st.manager && st.manager.ok);   // 보낼 수 없는 공사는 미리 고르지 않는다(고른 것처럼 보이지 않게)
    const keep = (key) => (keepChecked ? keepChecked.includes(key) : st.suggested === key);
    return st.reasons.map((x) => {
      const sent = x.sent_today;
      let none;
      if (x.key === 'amount') {
        none = `${x.unchecked && x.unchecked.length ? '확인된 차이는 없습니다.' : '자동으로 확인되는 차이는 없습니다.'} 확인할 내용을 메모에 적어 주세요.`;
      } else if (x.key === 'contract') {
        none = '자동으로 확인하는 내용은 없습니다. 계약서에 빠졌거나 틀린 정보를 메모에 적어 주세요.';
      } else {
        none = x.unchecked && x.unchecked.length ? '상태를 확인하지 못했습니다.' : '지금 확인되는 것은 없습니다.';
      }
      const lines = x.lines && x.lines.length
        ? x.lines.map((t) => `<li>${esc(t)}</li>`).join('')
        : `<li class="pn-none">${none}</li>`;
      const unchecked = x.unchecked && x.unchecked.length
        ? `<div class="pn-unchecked"><i class="fas fa-circle-question" aria-hidden="true"></i>지금 확인하지 못한 항목: ${esc(x.unchecked.join(', '))}</div>`
        : '';
      const sentLine = sent
        ? `<div class="pn-sent"><i class="fas fa-check" aria-hidden="true"></i>오늘 ${esc(shortAt(sent.at).split(' ')[1] || '')} ${esc(sent.by_name || '관리자')} 님이 보냈습니다. 같은 사유는 하루에 한 번만 보냅니다.</div>`
        : '';
      return `
        <label class="pn-reason${sent ? ' is-sent' : ''}" data-pn-reason="${esc(x.key)}">
          <input type="checkbox" name="pnReason" value="${esc(x.key)}"${sent ? ' disabled' : ''}${canSend && !sent && keep(x.key) ? ' checked' : ''}>
          <span class="pn-reason-body">
            <span class="pn-reason-title">${esc(x.label)}${x.level === 'strong' ? '<span class="pn-flag">확인 필요</span>' : ''}</span>
            <ul class="pn-lines">${lines}</ul>
            ${unchecked}
            ${sentLine}
          </span>
        </label>`;
    }).join('');
  }

  _historyHtml(history) {
    if (!history || !history.length) return '<p class="pn-empty">아직 보낸 알림이 없습니다.</p>';
    return `<ul class="pn-history">${history.map((h) => `
      <li>
        <span class="pn-h-at">${esc(shortAt(h.at))}</span>
        <span class="pn-h-what">${esc(h.label)}${h.state === 'unknown' ? ' <span class="pn-h-unknown">갔는지 확인 안 됨</span>' : ''}</span>
        <span class="pn-h-who">${esc(h.by_name || '관리자')} → ${esc(h.to_name || '담당자')}</span>
        ${h.memo ? `<span class="pn-h-memo">${esc(h.memo)}</span>` : ''}
      </li>`).join('')}</ul>`;
  }

  _bodyHtml(code, st) {
    const mgr = st.manager || {};
    const to = mgr.ok
      ? `<span class="pn-to"><i class="fas fa-user" aria-hidden="true"></i>${esc(mgr.name)} 님의 슬랙 개인 메시지로 보냅니다.</span>`
      : '';
    return `
      <div class="pn-project">
        <span class="pn-code">${esc(code)}</span><span class="pn-site">${esc(st.site)}</span>
        ${st.cancelled ? '<span class="pn-cancelled">취소된 공사</span>' : ''}
      </div>
      ${st.note ? `<div class="pn-projnote"><span class="pn-projnote-label">공사 메모</span><span class="pn-projnote-text">${esc(st.note)}</span><span class="pn-projnote-hint">메시지에 함께 보냅니다</span></div>` : ''}
      ${to}
      ${mgr.ok && mgr.note ? `<div class="pn-notice" role="note"><i class="fas fa-circle-info" aria-hidden="true"></i><span>${esc(mgr.note)}</span></div>` : ''}
      ${mgr.ok ? '' : `<div class="pn-notice" role="alert"><i class="fas fa-triangle-exclamation" aria-hidden="true"></i><span>${esc(mgr.why)}</span></div>`}
      <div class="pn-result" data-pn-result role="status" aria-live="polite" hidden></div>
      <fieldset class="pn-reasons"${mgr.ok ? '' : ' disabled'} aria-describedby="pnReasonsHelp">
        <legend class="form-label">알릴 내용</legend>
        <p class="pn-reasons-help" id="pnReasonsHelp">여러 개를 고르면 메시지 한 통으로 보냅니다.</p>
        <div data-pn-reasons>${this._reasonHtml(st)}</div>
      </fieldset>
      <div class="pn-memo">
        <label class="form-label" for="pnMemo">메모 <span class="pn-optional" data-pn-memo-tag>선택</span></label>
        <input type="text" class="form-control" id="pnMemo" name="nudge_memo" maxlength="${Number(st.memo_max) || 200}"
               autocomplete="off" placeholder="담당자에게 덧붙일 말…"${mgr.ok ? '' : ' disabled'}>
      </div>
      <div class="pn-history-wrap">
        <div class="form-label">보낸 기록</div>
        <div data-pn-history>${this._historyHtml(st.history)}</div>
      </div>`;
  }

  _show(code, r) {
    const host = this._host();
    const st = r.ok ? r.data : null;
    const body = st
      ? this._bodyHtml(code, st)
      : `<div class="pn-notice" role="alert"><i class="fas fa-triangle-exclamation" aria-hidden="true"></i><span>${esc(r.message || '공사 상태를 불러오지 못했습니다.')}</span></div>`;
    const canSend = !!(st && st.manager && st.manager.ok);
    host.innerHTML = `
      <div class="modal fade pn-modal" id="ilActionModal" tabindex="-1" aria-labelledby="pnTitle">
        <div class="modal-dialog modal-dialog-centered modal-dialog-scrollable" style="max-width: 560px;"><div class="modal-content">
          <div class="modal-header" style="background-color:#fafbfc; border-bottom:1px solid var(--gray-200); padding:1.1rem 1.25rem;">
            <h5 class="modal-title" id="pnTitle" style="font-weight:600; color:var(--gray-900); display:flex; align-items:center; gap:0.5rem;">
              <i class="fas fa-bell" style="color:#6b7684;" aria-hidden="true"></i>담당자에게 알리기</h5>
            <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="닫기"></button></div>
          <div class="modal-body">${body}
            <div class="pn-notice" data-pn-alert role="alert" hidden><i class="fas fa-triangle-exclamation" aria-hidden="true"></i><span></span></div>
          </div>
          <div class="modal-footer" style="background-color:var(--gray-50); border-top:1px solid var(--gray-200); padding:1rem 1.25rem;">
            ${canSend ? '<span class="pn-send-hint" id="pnSendHint" data-pn-hint aria-live="polite"></span>' : ''}
            <button type="button" class="btn as-btn-cancel" data-bs-dismiss="modal">닫기</button>
            ${canSend ? '<button type="button" class="btn as-btn-submit" data-pn-send aria-describedby="pnSendHint">보내기</button>' : ''}
          </div>
        </div></div>
      </div>`;
    const el = host.querySelector('#ilActionModal');
    this._modal = new window.bootstrap.Modal(el);
    this._memoRequired = (st && Array.isArray(st.memo_required)) ? st.memo_required : MEMO_REQUIRED_FALLBACK;
    if (canSend) this._bind(el, code, st);
    this._modal.show();
  }

  _alert(el, message) {
    const box = el.querySelector('[data-pn-alert]');
    if (!box) return;
    box.querySelector('span').textContent = message || '';
    box.hidden = !message;
  }

  _picked(el) {
    return [...el.querySelectorAll('input[name="pnReason"]:checked:not(:disabled)')].map((i) => i.value);
  }

  /** 보내기 버튼·안내 글을 지금 고른 것에 맞춘다 — 못 보내는 상태면 버튼을 끄고 왜 못 보내는지 옆에 적는다. */
  _syncSend(el) {
    const btn = el.querySelector('[data-pn-send]');
    if (!btn) return;
    const anyLeft = !!el.querySelector('input[name="pnReason"]:not(:disabled)');
    btn.hidden = !anyLeft;   // 오늘 모든 사유를 다 보냈으면 보낼 것이 없다
    const picked = this._picked(el);
    const memoEl = el.querySelector('#pnMemo');
    const memo = ((memoEl && memoEl.value) || '').trim();
    const needMemo = picked.some((k) => (this._memoRequired || MEMO_REQUIRED_FALLBACK).includes(k));
    const tag = el.querySelector('[data-pn-memo-tag]');
    if (tag) {
      tag.textContent = needMemo ? '필수' : '선택';
      tag.classList.toggle('is-required', needMemo);
    }
    if (memoEl) {
      memoEl.placeholder = needMemo ? '계약서에 빠졌거나 틀린 정보를 적어 주세요…' : '담당자에게 덧붙일 말…';
      if (needMemo) memoEl.setAttribute('aria-required', 'true'); else memoEl.removeAttribute('aria-required');
    }
    let why = '';
    if (anyLeft && !picked.length) why = '알릴 내용을 하나 이상 골라 주세요.';
    else if (anyLeft && needMemo && !memo) why = '계약서를 고르면 메모를 적어야 보낼 수 있습니다.';
    const hint = el.querySelector('[data-pn-hint]');
    if (hint && hint.textContent !== why) hint.textContent = why;
    if (!this._sending) btn.disabled = !!why;
  }

  _bind(el, code, st) {
    const btn = el.querySelector('[data-pn-send]');
    this._syncSend(el);
    el.addEventListener('change', (e) => {
      if (e.target && e.target.name === 'pnReason') { this._alert(el, ''); this._syncSend(el); }
    });
    el.querySelector('#pnMemo').addEventListener('input', () => this._syncSend(el));
    btn.addEventListener('click', async () => {
      const picked = this._picked(el);
      const memo = (el.querySelector('#pnMemo').value || '').trim();
      this._syncSend(el);
      if (!picked.length || btn.disabled) return;   // 못 보내는 이유는 버튼 옆에 이미 적혀 있다
      this._alert(el, '');
      btn.disabled = true;
      const idle = btn.textContent;
      btn.textContent = '보내는 중…';
      this._sending = true;   // 보내는 동안에는 창이 닫히지 않는다(결과를 못 보고 닫히지 않게)
      // 사유 하나면 옛 서버(재시작 전)도 알아듣게 reason 도 함께 보낸다. 여럿이면 reasons 만 — 옛 서버는 '사유를 골라 주세요'로 거절(아무것도 안 감)
      const payload = picked.length === 1 ? { reason: picked[0], reasons: picked, memo } : { reasons: picked, memo };
      const r = await this._api(`/api/project-nudge/${encodeURIComponent(code)}`, payload, SEND_TIMEOUT_MS);
      this._sending = false;
      btn.disabled = false;
      btn.textContent = idle;
      if (!el.isConnected) return;   // 그 사이 다른 창이 이 자리를 덮음
      if (!r.ok) {
        // 답을 못 받음(시간 초과·연결 끊김·알 수 없는 답) = 갔을 수도 있다 — '보내지 못했다'고 단정하지 않는다
        const unsure = ['TIMEOUT', 'NETWORK', 'BAD_RESPONSE'].includes(r.code);
        // 여러 사유를 보냈는데 '사유를 골라 주세요' = 서버가 아직 재시작 전(예전 판) — 아무것도 가지 않았다
        const oldServer = r.code === 'VALIDATION_ERROR' && picked.length > 1 && !/메모/.test(r.message || '');
        this._alert(el, unsure
          ? `${r.message} 갔는지 알 수 없으니 아래 보낸 기록을 확인하고, 기록에 없으면 다시 보내 주세요.`
          : (oldServer ? '지금은 서버가 여러 사유를 한 번에 받지 못해 보내지 않았습니다. 사유를 하나씩 골라 보내 주세요.'
            : (r.message || '보내지 못했습니다. 잠시 뒤 다시 보내 주세요.')));
        // 다른 관리자가 먼저 보냈거나 결과를 모르는 경우 — 창 안 상태를 서버 기준으로 다시 맞춘다
        // 사람이 골라 둔 것은 그대로 두고 다시 그린다 — 이미 보낸 사유만 잠겨 빠진다
        if (unsure || ['ALREADY_SENT', 'BUSY', 'SLACK_UNKNOWN', 'INTERNAL_ERROR'].includes(r.code)) await this._refresh(el, code, null, picked);
        return;
      }
      const sent = r.data.sent;
      const recorded = r.data.recorded !== false;
      this._last[code] = sent;
      this._paintLast(code);
      const box = el.querySelector('[data-pn-result]');
      box.innerHTML = `<i class="fas fa-circle-check" aria-hidden="true"></i><span>${esc(r.data.to_name)} 님에게 보냈습니다. ${esc(sent.label)} · ${esc(shortAt(sent.at))}${
        recorded ? '' : '<br>메시지는 갔지만 보낸 기록을 남기지 못했습니다. 오늘 이 내용을 다시 보내지 말고 전산 담당자에게 알려 주세요.'}</span>`;
      box.hidden = false;
      el.querySelector('#pnMemo').value = '';
      // 기록이 안 남았으면 서버는 '아직 안 보냄'으로 답한다 — 서버 기준으로 다시 그리면 또 보낼 수 있게 풀려 버리므로 여기서만 잠근다
      if (recorded) await this._refresh(el, code, sent, []);
      else { this._lockAll(el, sent); this._syncSend(el); }
    });
    el.addEventListener('hide.bs.modal', (e) => { if (this._sending) e.preventDefault(); });
  }

  _lock(el, reason) {
    const input = el.querySelector(`input[name="pnReason"][value="${attr(reason)}"]`);
    if (input) { input.checked = false; input.disabled = true; input.closest('.pn-reason').classList.add('is-sent'); }
  }

  /** 한 통에 같이 간 사유 전부 — 옛 서버의 답에는 reasons 가 없고 reason 하나뿐이다. */
  _lockAll(el, sent) {
    (Array.isArray(sent.reasons) && sent.reasons.length ? sent.reasons : [sent.reason]).forEach((k) => this._lock(el, k));
  }

  /** 보낸 뒤·겹친 뒤 — 사유 칸과 보낸 기록을 서버 기준으로 다시 그린다. 못 불러오면 방금 보낸 사유만 잠근다.
   *  keepChecked: 다시 그린 뒤에도 골라 둘 사유(보낸 뒤 = [] — 다음 사유를 저절로 고르지 않는다). */
  async _refresh(el, code, sent, keepChecked) {
    const r = await this._api(`/api/project-nudge/${encodeURIComponent(code)}`);
    if (r.ok) {
      const st = { ...r.data, suggested: '' };
      if (Array.isArray(r.data.memo_required)) this._memoRequired = r.data.memo_required;
      el.querySelector('[data-pn-reasons]').innerHTML = this._reasonHtml(st, keepChecked || []);
      el.querySelector('[data-pn-history]').innerHTML = this._historyHtml(st.history);
      const last = (st.history || [])[0] || null;
      if (last) { this._last[code] = last; this._paintLast(code); }
    } else if (sent) {
      this._lockAll(el, sent);
    } else {
      logger.warn(`[알리기] 창 상태 새로 고침 실패 (${code}): ${r.message}`);
      const box = el.querySelector('[data-pn-alert] span');
      if (box && !box.textContent.includes('다시 열어')) box.textContent += ' 보낸 기록을 새로 불러오지 못했습니다. 창을 닫고 다시 열어 확인해 주세요.';
    }
    this._syncSend(el);
  }
}
