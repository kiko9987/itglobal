/**
 * 공사 → 캘린더 확인 창 (자동 일정 A안, 2026-11-29 설계 docs/designs/schedule-auto-calendar-2026-12.md).
 *
 * 원칙(부장님): 캘린더 일정은 사람이 확인한 뒤에만 옮기거나 지운다. 창은 한 번 — 두 번 묻지 않고 **버튼 글자가 결과를 말한다**.
 * 지운 뒤에는 되돌리기. 체크 기본값: 손대지 않은 자동 일정만 체크, 구글에서 사람이 고친 것·직접 올린 일정은 체크 안 함.
 *
 *  - askOnSave(code, project, changes) → 날짜 저장 때. {move, delete, workload} | null(물을 것 없음) | false(닫음 = 저장 안 함)
 *  - calendarSection(items, mode) / readChecked(root) / submitLabel(base, items, mode) → 취소·재개 사유 창 안에 넣는 목록
 *  - fetchLinks(code) → {enabled, links, deleted}
 *  - showUndo(code, ids) → '일정 N개를 지웠어요 · 되돌리기'
 * 서버에서 온 글자는 escHtml 로만 넣는다.
 */
import { escHtml } from '../utils/escapeHtml.js';

const WL_LABEL = { half: '반나절', day: '하루' };

export async function fetchLinks(code) {
  try {
    const r = await fetch(`/api/schedule/links?code=${encodeURIComponent(code)}`, { credentials: 'same-origin' });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.success) return { enabled: true, error: j.message || '캘린더 일정을 불러오지 못했어요.', links: [], deleted: [] };
    return j;
  } catch (e) {
    return { enabled: true, error: '캘린더 일정을 불러오지 못했어요.', links: [], deleted: [] };
  }
}

function md(s) { return s ? `${+s.slice(5, 7)}/${+s.slice(8, 10)}` : ''; }
function span(a, b) { return !a ? '' : (!b || a === b ? md(a) : `${md(a)}~${md(b)}`); }

/** 체크 목록 HTML — mode: 'move' | 'delete' | 'restore' */
export function calendarSection(items, mode, title) {
  if (!items || !items.length) return '';
  const rows = items.map((it, i) => {
    const tag = it.origin === 'auto' ? (it.touched ? '자동 · 사람이 고침' : '자동') : '직접 올린 일정';
    const warn = mode === 'restore' ? '' : (it.origin === 'auto' && !it.touched ? '' :
      `<div class="cc-warn" data-warn="${i}" hidden>${it.origin === 'auto' ? '구글에서 사람이 고친 일정이에요.' : '직접 올린 일정이에요.'} 같이 ${mode === 'move' ? '옮겨져요' : '지워져요'}.</div>`);
    return `<li class="cc-row">
        <label class="cc-label"><input type="checkbox" class="form-check-input cc-check" data-i="${i}" data-id="${escHtml(it.event_id)}"
          data-origin="${escHtml(it.origin)}" data-touched="${it.touched ? 1 : 0}" ${it.checked ? 'checked' : ''}>
          <span class="cc-date">${escHtml(span(it.start, it.end))}</span>
          <span class="cc-title">${escHtml(it.title)}</span>
          <span class="cc-tag${it.origin === 'auto' && !it.touched ? '' : ' cc-tag-hand'}">${tag}</span></label>
        ${warn}</li>`;
  }).join('');
  return `<div class="cc-box"><div class="cc-head">${escHtml(title)}</div><ul class="cc-list">${rows}</ul></div>`;
}

export function readChecked(root) {
  return Array.from(root.querySelectorAll('.cc-check:checked')).map(c => c.getAttribute('data-id'));
}

/** 버튼 글자 — 고른 결과를 그대로 말한다 */
export function submitLabel(base, root, mode) {
  const checked = Array.from(root.querySelectorAll('.cc-check:checked'));
  const hand = checked.filter(c => c.getAttribute('data-origin') !== 'auto' || c.getAttribute('data-touched') === '1').length;
  const verb = { move: '옮기기', delete: '지우기', restore: '다시 만들기' }[mode];
  if (!checked.length) return `${base} · 일정은 그대로`;
  const lead = /기$/.test(base) ? base.slice(0, -1) + '고' : base + '하고';     // '날짜 지우기' → '날짜 지우고', '날짜 저장' → '날짜 저장하고'
  return `${lead} 일정 ${checked.length}개 ${verb}` + (hand && mode !== 'restore' ? `(직접·고친 일정 ${hand}개 포함)` : '');
}

/** 체크를 바꾸면 경고 줄·버튼 글자를 맞춘다 */
export function wireSection(root, button, base, mode) {
  const sync = () => {
    root.querySelectorAll('.cc-check').forEach((c) => {
      const w = root.querySelector(`[data-warn="${c.getAttribute('data-i')}"]`);
      if (w) w.hidden = !c.checked;
    });
    button.textContent = submitLabel(base, root, mode);
  };
  root.addEventListener('change', (e) => { if (e.target.classList.contains('cc-check')) sync(); });
  sync();
}

function ensureStyle() {
  if (document.getElementById('ccStyle')) return;
  const st = document.createElement('style');
  st.id = 'ccStyle';
  st.textContent = `
  .cc-box{border:1px solid var(--gray-200,#e5e8eb);border-radius:8px;padding:.7rem .8rem;margin:.2rem 0 .9rem;background:#fff}
  .cc-head{font-weight:600;font-size:.875rem;margin-bottom:.4rem;color:var(--gray-900,#191f28)}
  .cc-list{list-style:none;margin:0;padding:0;display:grid;gap:.35rem}
  .cc-label{display:grid;grid-template-columns:auto 4.6rem 1fr auto;gap:.5rem;align-items:center;cursor:pointer;font-size:.875rem;min-height:32px}
  .cc-date{color:var(--gray-600,#4e5968);font-variant-numeric:tabular-nums}
  .cc-title{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .cc-tag{font-size:.75rem;font-weight:600;border-radius:6px;padding:1px 7px;background:#ecfdf5;color:#047857;white-space:nowrap}
  .cc-tag-hand{background:#f2f4f6;color:#4e5968}
  .cc-warn{margin:.15rem 0 0 1.75rem;font-size:.8125rem;color:#b45309}
  .cc-wl{display:flex;gap:.4rem;flex-wrap:wrap;margin-top:.3rem}
  .cc-wl .btn{min-height:40px;min-width:56px}
  .cc-wl .btn[aria-pressed="true"]{background:#fff1e8;border-color:#c2410c;color:#9a3412;font-weight:600}
  .cc-wl .cc-wl-other{width:auto;min-height:40px;min-width:96px}
  .cc-wl .cc-wl-other.on{background-color:#fff1e8;border-color:#c2410c;color:#9a3412;font-weight:600}
  .cc-toast{position:fixed;left:50%;bottom:28px;transform:translateX(-50%);z-index:2000;display:flex;gap:14px;align-items:center;
    max-width:calc(100vw - 32px);padding:12px 16px;border-radius:12px;background:#191f28;color:#fff;font-size:.875rem}
  .cc-toast button{border:0;background:none;color:#fed7aa;font-weight:700;min-height:36px}
  @media (max-width:575.98px){.cc-label{grid-template-columns:auto 4rem 1fr}.cc-tag{grid-column:2/-1;justify-self:start}}`;
  document.head.appendChild(st);
}

function modal({ title, body, primary, close = '닫기' }) {
  ensureStyle();
  return new Promise((resolve) => {
    let host = document.getElementById('ccModalHost');
    if (!host) { host = document.createElement('div'); host.id = 'ccModalHost'; document.body.appendChild(host); }
    host.innerHTML = `
      <div class="modal fade" id="ccModal" tabindex="-1" aria-labelledby="ccModalTitle">
        <div class="modal-dialog modal-dialog-centered" style="max-width:560px;"><div class="modal-content">
          <div class="modal-header" style="background:#fafbfc;padding:1.05rem 1.25rem;">
            <h5 class="modal-title" id="ccModalTitle" style="font-weight:600;display:flex;gap:.5rem;align-items:center;">
              <i class="fas fa-calendar-days" style="color:#c2410c;" aria-hidden="true"></i>${escHtml(title)}</h5>
            <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="닫기"></button></div>
          <div class="modal-body" style="padding:1.1rem 1.25rem;">${body}<div id="ccAlert" class="text-danger small mt-2" role="alert"></div></div>
          <div class="modal-footer" style="background:#fafbfc;padding:.8rem 1.25rem;">
            <button type="button" class="btn as-btn-cancel" data-bs-dismiss="modal">${escHtml(close)}</button>
            <button type="button" class="btn as-btn-submit" id="ccSubmit" style="background:#c2410c;border-color:#c2410c;color:#fff;">${escHtml(primary)}</button>
          </div></div></div></div>`;
    const el = host.querySelector('#ccModal');
    modal.last = el;
    let m;
    try { m = new bootstrap.Modal(el); } catch (_) { modal.last = null; resolve(null); return; }   // 창을 못 띄우면 묻지 않고 그대로
    let result = false;                                     // 닫기·바탕 클릭·Esc = false(저장 안 함)
    el.addEventListener('hidden.bs.modal', () => { host.innerHTML = ''; resolve(result); }, { once: true });
    el.querySelector('#ccSubmit').addEventListener('click', () => {
      const wl = el.querySelector('.cc-wl [aria-pressed="true"]');
      const other = el.querySelector('.cc-wl [data-wl-other]');
      result = { read: readChecked(el), wl: wl ? wl.getAttribute('data-wl') : (other && other.value) || '' };
      m.hide();
    });
    m.show();
    setTimeout(() => { try { (el.querySelector('.cc-check, .cc-wl .btn, #ccSubmit') || el).focus(); } catch (_) {} }, 250);
  });
}

// 작업량(11-30 부장님) — 일정공유 제목에 0.3·0.5·0.7 이 많이 쓰임. 그 밖의 0.1~0.9 는 [다른 값]
const WL_BTNS = [['0.3', '0.3'], ['0.5', '0.5'], ['0.7', '0.7'], ['day', '하루'], ['', '나중에 정하기']];
const WL_OTHER = ['0.1', '0.2', '0.4', '0.6', '0.8', '0.9'];
function wlButtons(cur) {
  return `<div class="cc-wl" role="group" aria-labelledby="ccWlLabel">` + WL_BTNS.map(([v, l]) =>
    `<button type="button" class="btn btn-sm btn-outline-secondary" data-wl="${v}" aria-pressed="${cur === v}">${l}</button>`).join('') +
    `<select class="form-select form-select-sm cc-wl-other" data-wl-other aria-label="다른 작업량"><option value="">다른 값</option>` +
    WL_OTHER.map(v => `<option value="${v}">${v}</option>`).join('') + `</select></div>`;
}

/**
 * 날짜 저장 확인. project = 저장 전 행, changes = 바뀐 칸.
 * 반환 null = 물을 것 없음(그대로 저장), false = 닫음(저장 안 함), {move, delete, workload, workload_event}
 */
export async function askOnSave(code, project, changes) {
  const oldStart = (project && project['공사 시작']) || '';
  const oldEnd = (project && project['공사 종료']) || '';
  const newStart = '공사 시작' in changes ? (changes['공사 시작'] || '') : oldStart;
  const newEnd = '공사 종료' in changes ? (changes['공사 종료'] || '') : oldEnd;
  if (String(oldStart).slice(0, 10) === String(newStart).slice(0, 10) && String(oldEnd).slice(0, 10) === String(newEnd).slice(0, 10)) return null;
  const info = await fetchLinks(code);
  if (!info.enabled) return null;
  if (info.error) {
    // 캘린더를 못 읽어도 날짜 저장은 막지 않는다 — 일정은 그대로 두고 '확인할 공사'가 나중에 묻는다
    return { move: [], delete: [], workload: null };
  }
  const links = info.links || [];
  // 나눠서 하는 공사(11-30) — 공정 일정은 날짜마다 따로라 공사 기간으로 옮기지 않는다(달력·공사 일정 칸에서 하나씩).
  //   날짜를 지울 때만 아래에서 지울지 묻는다
  if (info.split && newStart) return null;
  const ns = String(newStart).slice(0, 10), ne0 = String(newEnd || '').slice(0, 10);
  const newSpan = span(ns, ne0 && ne0 >= ns ? ne0 : ns);      // 종료가 시작보다 앞이면 하루(서버 span_of 와 같게)
  if (!links.length) {
    if (!newStart) return null;
    // 첫 날짜 — 캘린더에 일정이 생긴다. 작업량만 묻는다(나중에 일정 화면에서도 바꿀 수 있음)
    const res = await modal({
      title: `${code} 캘린더 일정`,
      body: `<p style="margin:0 0 .6rem;">일정공유 캘린더에 <b>${escHtml(newSpan)}</b> 일정이 생겨요. 같은 공사로 보이는 일정이 이미 있으면 새로 만들지 않고 그 일정에 이어요.</p>
             <div style="font-weight:600;font-size:.875rem;" id="ccWlLabel">작업량</div>${wlButtons('')}
             <p class="small text-muted" style="margin:.6rem 0 0;">작업량은 제목에 (0.5)처럼 붙고, 하루는 (1일)로 붙어요. 일정 화면에서 언제든 바꿀 수 있어요.</p>`,
      primary: '날짜 저장하고 일정 넣기',
    });
    if (res === false) return false;
    if (res === null) return null;
    return { move: [], delete: [], workload: res.wl || '' };
  }
  if (!newStart) {
    const items = links;
    return await withList(code, items, 'delete', '날짜 지우기', '날짜를 지우면 캘린더 일정도 지울까요?');
  }
  return await withList(code, links, 'move', '날짜 저장', `캘린더 일정도 ${newSpan}로 옮길까요?`);
}

async function withList(code, items, mode, base, question) {
  const p = modal({
    title: `${code} 캘린더 일정`,
    body: `<p style="margin:0 0 .2rem;font-weight:600;font-size:1.05rem;">${escHtml(question)}</p>` +
      `<p style="margin:0 0 .6rem;color:#4e5968;">체크한 일정만 ${mode === 'move' ? '옮겨요' : '지워요'}. 직접 올린 일정은 기본으로 그대로 둬요.</p>` +
      calendarSection(items, mode, '연결된 캘린더 일정'),
    primary: base,
  });
  const el = modal.last;
  if (el) wireSection(el, el.querySelector('#ccSubmit'), base, mode);
  const res = await p;
  if (res === false) return false;
  if (res === null) return null;
  return mode === 'move' ? { move: res.read, delete: [], workload: null } : { move: [], delete: res.read, workload: null };
}

// 작업량 버튼(나눔 버튼) — 하나만 눌림. 버튼을 누르면 [다른 값]은 비우고, [다른 값]을 고르면 버튼은 모두 풀림
document.addEventListener('click', (e) => {
  const b = e.target.closest && e.target.closest('.cc-wl [data-wl]');
  if (!b) return;
  b.parentElement.querySelectorAll('[data-wl]').forEach(x => x.setAttribute('aria-pressed', String(x === b)));
  const o = b.parentElement.querySelector('[data-wl-other]');
  if (o) { o.value = ''; o.classList.remove('on'); }
});
document.addEventListener('change', (e) => {
  const o = e.target.closest && e.target.closest('.cc-wl [data-wl-other]');
  if (!o) return;
  o.classList.toggle('on', !!o.value);
  o.parentElement.querySelectorAll('[data-wl]').forEach(x => x.setAttribute('aria-pressed', String(!o.value && x.getAttribute('data-wl') === '')));
});

/** 지운 뒤 '되돌리기' — 지우기는 서버 뒤에서 하므로 아직이면 한 번 더 기다렸다가 */
export function showUndo(code, ids, text) {
  if (!ids || !ids.length) return;
  ensureStyle();
  let t = document.getElementById('ccToast');
  if (!t) { t = document.createElement('div'); t.id = 'ccToast'; t.className = 'cc-toast'; t.setAttribute('role', 'status'); document.body.appendChild(t); }
  t.innerHTML = `<span>${escHtml(text || `캘린더 일정 ${ids.length}개를 지웠어요`)}</span><button type="button">되돌리기</button>`;
  t.hidden = false;
  let hold = false, timer = null;
  const hide = () => { timer = setTimeout(() => { if (!hold) t.hidden = true; }, 8000); };
  t.onmouseenter = t.onfocusin = () => { hold = true; clearTimeout(timer); };
  t.onmouseleave = t.onfocusout = () => { hold = false; hide(); };
  t.querySelector('button').onclick = async () => {
    t.querySelector('button').disabled = true;
    const go = () => fetch('/api/schedule/links/restore', {
      method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ code, event_ids: ids }),
    }).then(r => r.json());
    let j = await go().catch(() => ({}));
    if (j && j.success && !j.restored) { await new Promise(r => setTimeout(r, 1800)); j = await go().catch(() => ({})); }
    t.innerHTML = `<span>${j && j.success && j.restored ? `일정 ${j.restored}개를 되돌렸어요` : escHtml((j && j.message) || '되돌리지 못했어요. 일정 화면에서 다시 넣어 주세요.')}</span>`;
    hold = false; hide();
  };
  hide();
}
