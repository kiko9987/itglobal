/**
 * ProjectSchedule — 프로젝트 아코디언 '공사 일정' 칸 (2026-11-30 부장님).
 *
 * 그룹웨어 공사 일정에서 이 공사에 이어진 일정(메인 = 공사 등록 때 자동으로 만든 일정, 서브 = 직원이 공사를 골라 만든 일정)을
 * 날짜순으로 보여 주고, 작업량 합계와 [일정 만들기]·[달력에서 보기]를 둔다. 일정 하나를 누르면 그 날짜 달력에서 그 일정이 열린다.
 * 백엔드: GET /api/schedule/projects/<code>/events (blueprints/gw_schedule.py — 일정 창 '이 공사 일정'과 같은 자료).
 * 작업량·공정 낱말 규칙은 static/js/gw-schedule.js(titleWl·stageOf)와 같게 둔다.
 */
import logger from '../utils/logger.js';

const WD = ['일', '월', '화', '수', '목', '금', '토'];
const WLP = /\((\s*(?:오전|오후)\s*)?(?:0?\.\d{1,2}\s*일?|\d(?:\.\d)?\s*일)\s*\)/;
const WLB = /(^|[^\d.~(])(0\.\d{1,2}(?:\s*일)?)(?![\d.~])/;
const STAGES = ['선배관', '제품 설치', '마무리', '철거·이전', '타공', '덕트', 'A/S·점검', '세척'];
const STAGE_RE = [['선배관', /선배관|배관/], ['마무리', /마무리/], ['철거·이전', /철거|이전|이설/], ['타공', /타공/],
  ['덕트', /덕트|급기|환기/], ['A/S·점검', /A\/?S|점검|수리|누수|누설/], ['세척', /세척/], ['제품 설치', /제품|설치/]];

function esc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function titleWl(t) {
  const m = WLP.exec(t || '');
  const s = m ? m[0] : ((WLB.exec(t || '') || [])[2] || '');
  if (!s) return '';
  if (/(^|[^.\d])1\s*일/.test(s)) return 'day';
  const n = (/\.(\d)(?!\d)/.exec(s) || [])[1];
  return n && n !== '0' && !/[1-9]\./.test(s) ? '0.' + n : '';
}
function wlDays(t) { const w = titleWl(t); return w === 'day' ? 1 : (w ? parseFloat(w) : 0); }
function stageOf(t) {
  t = t || '';
  for (const s of STAGES) if (t.indexOf(s) >= 0) return s;
  for (const [name, re] of STAGE_RE) if (re.test(t)) return name;
  return '';
}
function todayIso() {
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}
function md(s) {
  const d = new Date(String(s).slice(0, 10) + 'T00:00:00');
  return isNaN(d) ? String(s || '') : `${d.getMonth() + 1}/${d.getDate()}(${WD[d.getDay()]})`;
}
function schedUrl(day, id) {
  const u = new URLSearchParams({ view: 'month', date: day });
  if (id) u.set('ev', id);
  return '/schedule?' + u.toString();
}

export default class ProjectSchedule {
  constructor() {
    window.projectSchedule = this;
    this.seq = {};
    this.cache = {};       // 공사 코드 → {at, list} 또는 {at, error}
    document.addEventListener('click', (e) => {
      const b = e.target.closest('[data-ps-retry]');
      if (b) { const k = b.getAttribute('data-ps-retry'); delete this.cache[k]; this.onAccordionRendered(k); return; }
      const st = e.target.closest('[data-ps-stage]');
      if (st) this.stageAct(st);
    });
  }

  /** 아코디언 하단에 끼울 자리 — 자료는 펼친 뒤 따로 받는다. 1분 안에 받은 자료가 있으면 바로 그 모양으로
   *  (아코디언은 펼친 뒤에도 다시 그려질 수 있어서, 받은 자료를 그린 칸이 화면에서 바뀌어 '확인 중…'에 멈추던 것 — 11-30 실측) */
  sectionHtml(code) {
    code = String(code || '').trim();
    if (!code) return '';
    const v = this.view(code);
    return `
      <div class="legacy-card mt-3 project-schedule-card" data-ps-card="${esc(code)}">
        <div class="ps-head">
          <span class="legacy-card-label"><i class="fas fa-calendar-days me-2" style="color:#1c7ed6;" aria-hidden="true"></i>공사 일정</span>
          <span class="ps-sum" data-ps-sum="${esc(code)}">${esc(v.sum)}</span>
          <span class="ps-acts" data-ps-acts="${esc(code)}">${v.acts}</span>
        </div>
        <div class="ps-body" data-ps-body="${esc(code)}" aria-live="polite">${v.html}</div>
      </div>`;
  }

  async onAccordionRendered(code) {
    code = String(code || '').trim();
    if (!code) return;
    const my = (this.seq[code] = (this.seq[code] || 0) + 1);
    const c = this.cache[code];
    if (c && c.list && Date.now() - c.at < 60 * 1000) { this.paint(code); return; }
    try {
      const res = await fetch(`/api/schedule/projects/${encodeURIComponent(code)}/events`, { credentials: 'same-origin' });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data.success !== true) throw new Error(data.message || `불러오지 못했어요 (${res.status})`);
      if (this.seq[code] !== my) return;
      this.cache[code] = { at: Date.now(), list: (data.events || []).slice(), stages: (data.stages || []).slice(),
        stagesError: !!data.stages_error };
    } catch (e) {
      if (this.seq[code] !== my) return;
      logger.warn('[ProjectSchedule] 공사 일정 읽기 실패', code, e);
      // 못 읽었는데 '일정 없음'으로 보이면 메인 일정을 또 만들 수 있음 — 실패를 그대로 알림
      this.cache[code] = { at: Date.now(), error: true };
    }
    this.paint(code);
  }

  /** 지금 화면에 있는 이 공사 칸 모두에(받는 사이 다시 그려졌어도) */
  paint(code) {
    const v = this.view(code);
    document.querySelectorAll(`[data-ps-acts="${CSS.escape(code)}"]`).forEach((a) => { a.innerHTML = v.acts; });
    document.querySelectorAll(`[data-ps-body="${CSS.escape(code)}"]`).forEach((b) => { b.innerHTML = v.html; });
    document.querySelectorAll(`[data-ps-sum="${CSS.escape(code)}"]`).forEach((s) => { s.textContent = v.sum; });
  }

  /** 버튼 — 일정이 없으면 [일정 만들기], 있으면 메인 일정은 공사 등록 때 이미 있으니 [서브 일정 추가](11-30 부장님).
   *  못 읽었을 때도 [일정 만들기]를 두되 만들기 창이 '이미 이어진 일정'을 다시 확인해 알려 줌 */
  acts(code, has) {
    return `<a class="btn btn-sm btn-outline-secondary" href="/schedule?new=${encodeURIComponent(code)}" data-ps-new="${esc(code)}">
      <i class="fas fa-plus me-1" aria-hidden="true"></i>${has ? '서브 일정 추가' : '일정 만들기'}</a>`;
  }

  view(code) {
    const c = this.cache[code];
    if (!c || (!c.list && !c.error)) return { sum: '', acts: this.acts(code, false), html: '<span class="ps-muted">확인 중…</span>' };
    if (c.error) {
      return { sum: '', acts: this.acts(code, false), html: `<span class="ps-err" role="alert">일정을 불러오지 못했어요.</span>
        <button type="button" class="btn btn-link btn-sm p-0 ms-1" data-ps-retry="${esc(code)}">다시 불러오기</button>` };
    }
    const list = c.list.slice().sort((a, b) => (a.start < b.start ? -1 : a.start > b.start ? 1 : 0));
    const todo = this.stageHtml(code, c);
    if (!list.length) {
      return { sum: '', acts: this.acts(code, false),
        html: (todo || '<span class="ps-muted">이어진 일정이 없어요. [일정 만들기]로 이 공사 일정을 만들 수 있어요.</span>') };
    }
    const today = todayIso();
    let sum = 0, noWl = 0;
    list.forEach((x) => { const d = wlDays(x.title); if (d) sum += d; else noWl++; });
    // 공정 분리 공사는 등록 때 적은 공정 이름이 먼저 — 제목 낱말로 짐작하면 '옥상 공사'가 '철거·이전'(제목의 '이전설치')으로 보였음(12-04 부장님)
    const named = {};
    (c.stages || []).forEach((s) => { if (s.event_id && s.stage) named[s.event_id] = s.stage; });
    const items = list.map((x) => {
      const end = x.end || x.start;
      const span = md(x.start) + (end && end !== x.start ? ' ~ ' + md(end) : '');
      const st = named[x.id] || stageOf(x.title);
      const past = end < today;
      const day = String(x.start).slice(0, 10);
      return `<li class="${past ? 'past' : ''}">
        <a class="ps-go" href="${esc(schedUrl(day, x.id))}" title="달력에서 이 일정 열기">
          <span class="ps-d">${esc(span)}</span>${st ? `<span class="ps-s">${esc(st)}</span>` : ''}
          <span class="ps-t">${esc(x.title)}</span>${x.origin === 'auto' ? '<span class="ps-main">메인</span>' : ''}${x.origin === 'checked' ? '<span class="ps-chk" title="공사 대조 밤 점검이 이 공사 일정으로 이었어요">점검으로 이음</span>' : ''}
        </a><a class="ps-edit" href="${esc(schedUrl(day, x.id) + '&edit=1')}" aria-label="${esc(md(x.start) + ' 일정 고치기')}">고치기</a></li>`;
    }).join('');
    return {
      acts: this.acts(code, true),
      sum: `${list.length}개` + (sum ? ` · 작업량 합계 ${Math.round(sum * 10) / 10}일` : ''),
      html: `<ol class="ps-list">${items}</ol>` + todo +
        (noWl && sum ? `<p class="ps-muted mb-0">작업량이 안 적힌 일정 ${noWl}개는 합계에서 빠졌어요.</p>` : ''),
    };
  }

  /** 공정 분리 — 아직 일정이 없는 공정(날짜 미정·구글에서 지움). 날짜를 넣으면 그날 하루 일정을 만든다(11-30 부장님) */
  stageHtml(code, c) {
    if (c.stagesError) return '<p class="ps-err mb-0" role="alert">공정을 불러오지 못했어요. 날짜 미정 공정이 있을 수 있어요.</p>';
    const left = (c.stages || []).filter((s) => !s.event_id);
    if (!left.length) return '';
    const rows = left.map((s) => {
      const id = `ps-sd-${esc(code)}-${esc(s.k)}`;
      return `<li class="ps-stage-row">
        <span class="ps-s">${esc(s.stage)}</span>
        <span class="ps-muted">${s.date ? esc(md(s.date)) + ' · 일정 없음' : '날짜 미정'}</span>
        <label class="visually-hidden" for="${id}">${esc(s.stage)} 날짜</label>
        <input type="date" class="form-control form-control-sm ps-stage-date" id="${id}" value="${esc(s.date || '')}">
        <button type="button" class="btn btn-sm btn-outline-primary" data-ps-stage="set" data-code="${esc(code)}" data-k="${esc(s.k)}">일정 만들기</button>
        <button type="button" class="btn btn-sm btn-link" data-ps-stage="drop" data-code="${esc(code)}" data-k="${esc(s.k)}"
          aria-label="${esc(s.stage)} 공정 빼기">빼기</button>
        <span class="ps-err ps-stage-msg" role="alert"></span>
      </li>`;
    }).join('');
    return `<div class="ps-stages"><div class="ps-stages-head">일정이 아직 없는 공정</div><ul class="ps-stage-list">${rows}</ul></div>`;
  }

  async stageAct(btn) {
    const li = btn.closest('li');
    const msg = li && li.querySelector('.ps-stage-msg');
    const code = btn.getAttribute('data-code'), k = btn.getAttribute('data-k');
    const drop = btn.getAttribute('data-ps-stage') === 'drop';
    const day = li ? (li.querySelector('.ps-stage-date') || {}).value : '';
    if (msg) msg.textContent = '';
    if (!drop && !day) { if (msg) msg.textContent = '날짜를 골라 주세요.'; return; }
    if (drop && !window.confirm('이 공정을 빼요. 하지 않기로 한 공정이 맞나요?')) return;
    li.querySelectorAll('button').forEach((b) => { b.disabled = true; });
    try {
      const res = await fetch(`/api/schedule/projects/${encodeURIComponent(code)}/stages/${encodeURIComponent(k)}`, {
        method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(drop ? { drop: true } : { date: day }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data.success !== true) throw new Error(data.message || `저장하지 못했어요 (${res.status})`);
      delete this.cache[code];
      await this.onAccordionRendered(code);
      // 캘린더 자동 반영이 꺼져 있으면 날짜만 적힘 — 다시 그리면 사라지는 글 대신 창으로 알림
      if (data.did === 'off' && data.message) window.alert(data.message);
    } catch (e) {
      logger.warn('[ProjectSchedule] 공정 저장 실패', code, k, e);
      li.querySelectorAll('button').forEach((b) => { b.disabled = false; });
      if (msg) msg.textContent = e.message || '저장하지 못했어요.';
    }
  }
}

export { ProjectSchedule };
