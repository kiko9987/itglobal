/**
 * ProjectStagesField — 새 프로젝트 등록 창 '공정 분리' (2026-11-30 부장님).
 *
 * 인테리어 연계 아파트 공사처럼 선배관 먼저, 제품 설치는 인테리어 진행 뒤로 띄엄띄엄 가는 공사.
 * 체크하면 공정 줄(공정 이름 + 날짜, 모르면 '날짜 미정')이 나오고, 등록 때 _stages 로 보낸다.
 * 서버(services/auto_calendar.py)는 날짜가 있는 공정마다 하루짜리 자동 일정을 만들고, 미정 공정은
 * 프로젝트 공사 일정 칸에서 날짜를 넣을 때 만든다. 체크하지 않으면 지금처럼 공사 시작~종료 한 막대.
 *
 * 칸은 JS 가 만든다(템플릿을 고치면 서버를 다시 켜야 보여서 — 빌드만으로 바로 보이게).
 * 입력에는 name 을 달지 않는다(등록 창 FormData 가 시트 칸으로 보내지 않게).
 */
const NAMES = ['선배관', '제품 설치', '마무리', '철거·이전', '타공', '덕트', 'A/S·점검', '세척'];   // 일정 만들기 창 공정 버튼과 같은 목록(gw-schedule.js STAGES)
const MAX = 8;

function esc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

export default class ProjectStagesField {
  /** host = 일정 정보 카드 몸통, start/end = 공사 시작·종료 칸, same = '시작일과 동일' 체크 */
  constructor(host, start, end, same) {
    this.start = start;
    this.end = end;
    this.same = same;
    this.seq = 0;
    if (!host || host.querySelector('.mp-stages')) return;
    host.insertAdjacentHTML('beforeend', `
      <div class="mp-stages">
        <div class="form-check">
          <input class="form-check-input" type="checkbox" id="mp-split-check" aria-controls="mp-stage-box">
          <label class="form-check-label" for="mp-split-check">공정 분리</label>
          <span class="mp-stage-hint">선배관 먼저, 제품 설치는 나중처럼 날짜가 떨어진 공사</span>
        </div>
        <div id="mp-stage-box" class="mp-stage-box" hidden>
          <datalist id="mp-stage-names">${NAMES.map((n) => `<option value="${esc(n)}"></option>`).join('')}</datalist>
          <ol class="mp-stage-list" id="mp-stage-list"></ol>
          <button type="button" class="btn btn-sm btn-outline-secondary" id="mp-stage-add"><i class="fas fa-plus me-1" aria-hidden="true"></i>공정 추가</button>
          <p class="mp-stage-note">날짜가 있는 공정마다 그날 하루 일정이 캘린더에 만들어져요. 아직 모르는 날짜는 '날짜 미정'으로 두고,
            정해지면 프로젝트 화면 공사 일정 칸에서 넣어 주세요. 공사 시작·종료는 공정 날짜에 맞춰 채워지고, 종료일은 고칠 수 있어요.</p>
        </div>
      </div>`);
    this.box = host.querySelector('#mp-stage-box');
    this.list = host.querySelector('#mp-stage-list');
    this.check = host.querySelector('#mp-split-check');
    this.check.addEventListener('change', () => this.toggle());
    host.querySelector('#mp-stage-add').addEventListener('click', () => {
      if (this.rows().length >= MAX) return;
      const r = this.addRow('', '', false);
      r.querySelector('.mp-stage-name').focus();
    });
    this.list.addEventListener('click', (e) => {
      const del = e.target.closest('.mp-stage-del');
      if (!del) return;
      del.closest('li').remove();
      this.sync();
    });
    this.list.addEventListener('change', (e) => {
      if (e.target.classList.contains('mp-stage-tbd')) {
        const d = e.target.closest('li').querySelector('.mp-stage-date');
        d.disabled = e.target.checked;
        if (e.target.checked) d.value = '';
      }
      this.sync();
    });
  }

  on() { return !!(this.check && this.check.checked); }
  rows() { return this.list ? [...this.list.querySelectorAll('li')] : []; }

  toggle() {
    this.box.hidden = !this.on();
    if (this.on() && !this.rows().length) {
      // 흔한 모양 — 선배관(공사 시작일) + 제품 설치(날짜 미정)
      this.addRow('선배관', (this.start && this.start.value) || '', false);
      this.addRow('제품 설치', '', true);
    }
    if (this.on() && this.same && this.same.checked) {
      this.same.checked = false;          // 공정이 나뉘면 종료일은 따로
      if (this.end) this.end.disabled = false;
    }
    this.sync();
  }

  addRow(name, day, tbd) {
    const i = ++this.seq;
    this.list.insertAdjacentHTML('beforeend', `
      <li class="mp-stage-row">
        <label class="visually-hidden" for="mp-stage-name-${i}">공정</label>
        <input type="text" class="form-control form-control-sm mp-stage-name" id="mp-stage-name-${i}" list="mp-stage-names"
          maxlength="20" value="${esc(name)}" placeholder="공정(예: 선배관)" autocomplete="off">
        <label class="visually-hidden" for="mp-stage-date-${i}">날짜</label>
        <input type="date" class="form-control form-control-sm mp-stage-date" id="mp-stage-date-${i}" value="${esc(day)}" ${tbd ? 'disabled' : ''}>
        <label class="form-check mp-stage-tbd-wrap"><input type="checkbox" class="form-check-input mp-stage-tbd" ${tbd ? 'checked' : ''}> 날짜 미정</label>
        <button type="button" class="btn btn-sm btn-link mp-stage-del" aria-label="이 공정 빼기"><i class="fas fa-xmark" aria-hidden="true"></i></button>
      </li>`);
    return this.list.lastElementChild;
  }

  /** 공사 시작 = 가장 이른 공정 날짜, 종료가 비었거나 마지막 공정보다 앞이면 마지막 공정 날짜 */
  sync() {
    if (!this.on() || !this.start) return;
    const days = this.read().map((s) => s.date).filter(Boolean).sort();
    if (!days.length) return;
    if (this.start.value !== days[0]) {
      this.start.value = days[0];
      this.start.dispatchEvent(new Event('change', { bubbles: true }));
    }
    const last = days[days.length - 1];
    if (this.end && (!this.end.value || this.end.value < last)) this.end.value = last;
  }

  read() {
    return this.rows().map((li) => ({
      stage: (li.querySelector('.mp-stage-name').value || '').trim(),
      date: li.querySelector('.mp-stage-tbd').checked ? '' : (li.querySelector('.mp-stage-date').value || ''),
      tbd: li.querySelector('.mp-stage-tbd').checked,
    }));
  }

  /** 등록 전 확인 — 고칠 것 목록(없으면 []) */
  validate() {
    if (!this.on()) return [];
    const st = this.read();
    const out = [];
    if (st.length < 2) out.push("공정은 두 개 이상 넣어 주세요. 한 번에 끝나는 공사면 '공정 분리' 체크를 풀어 주세요.");
    if (st.some((s) => !s.stage)) out.push('공정 이름을 넣어 주세요.');
    if (st.some((s) => !s.tbd && !s.date)) out.push("공정 날짜를 고르거나 '날짜 미정'을 체크해 주세요.");
    if (!st.some((s) => s.date)) out.push('날짜를 정한 공정이 하나는 있어야 해요(첫 공정 날짜가 공사 시작일이 돼요).');
    return out;
  }

  /** 보낼 값 — 공정 분리 공사가 아니면 null */
  value() {
    if (!this.on()) return null;
    return this.read().map(({ stage, date }) => ({ stage, date }));
  }

  reset() {
    if (!this.check) return;
    this.check.checked = false;
    this.list.innerHTML = '';
    this.box.hidden = true;
  }
}

export { ProjectStagesField };
