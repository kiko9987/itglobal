/**
 * ModernProjectModal - 레거시의 모든 기능을 완전히 포함한 현대화 모달
 */
import AmountCalculator from '../utils/AmountCalculator.js';
import FormValidator from '../utils/FormValidator.js';
import ProjectStagesField from './ProjectStagesField.js';
import ProjectCodeGenerator from '../utils/ProjectCodeGenerator.js';
import { isNonSales } from '../utils/staffDirectory.js';
import { initLeadProjectLoader, getLinkedLead, clearLinkedLead, linkLead } from '../utils/leadProjectLoader.js';
import {
  businessNamesForPartner, findRepeatClient, inflowGroup, isPartnerName, shortPartnerName, suggestPartnerForBiz,
  suggestPartnerFromPhone, suggestPartnerFromText, isSplitBizValue,
} from '../utils/partnerName.js';

import logger from '../utils/logger.js';

// '홈페이지로'·'당근으로'·'메일로' — 받침(ㄹ 빼고) 있으면 '으로'
function withRo(word) {
  const s = String(word || '');
  const c = s.charCodeAt(s.length - 1);
  if (c < 0xAC00 || c > 0xD7A3) return `${s}로`;
  const jong = (c - 0xAC00) % 28;
  return `${s}${jong === 0 || jong === 8 ? '로' : '으로'}`;
}

export default class ModernProjectModal {
  constructor() {
    this.modal = null;
    this.modalElement = null;
    this.form = null;
    this.toastComponent = null;

    // 유틸리티 인스턴스
    this.codeGenerator = new ProjectCodeGenerator();

    // 데이터 로드 재시도 설정
    this.loadRetryCount = 0;
    this.MAX_LOAD_RETRIES = 10; // 최대 2초 대기 (10 × 200ms)

    this.initialized = false;
  }

  /**
   * 모달 초기화
   */
  async init() {
    if (this.initialized) return;

    this.modalElement = document.getElementById('modernProjectModal');
    if (!this.modalElement) {
      logger.warn('현대화된 프로젝트 모달 엘리먼트를 찾을 수 없습니다.');
      return;
    }

    this.modal = new bootstrap.Modal(this.modalElement);
    this.form = document.getElementById('modernProjectForm');

    // 제출·재시도 진행 중 모달 닫기 방지 (X 버튼·ESC·backdrop 클릭 모두 차단)
    // Bootstrap 5: hide.bs.modal 이벤트에서 preventDefault() 로 취소 가능.
    this.modalElement.addEventListener('hide.bs.modal', (ev) => {
      if (this._submitInProgress) {
        ev.preventDefault();
        // 잠깐 안내 (연속 시도 방지 위해 debounce)
        if (!this._closePreventNotified) {
          this._closePreventNotified = true;
          this.showAlert('등록이 진행 중입니다. 완료 후 자동으로 닫힙니다.', 'info');
          setTimeout(() => { this._closePreventNotified = false; }, 3000);
        }
        return;
      }
      // 입력하던 내용이 있는데 바깥 클릭·Esc·✕·[취소]로 닫으면 다 지워졌음 → 먼저 묻는다(PC 점검 2차 11-16)
      if (this._userTouched && !confirm('입력한 내용이 있습니다.\n창을 닫으면 모두 지워집니다. 닫을까요?')) {
        ev.preventDefault();
      }
    });

    // 직원이 직접 입력·선택했는지(코드가 채운 값은 빼고) — 닫을 때 물을지 정함
    const markTouched = (e) => { if (e.isTrusted) this._userTouched = true; };
    if (this.form) {
      this.form.addEventListener('input', markTouched);
      this.form.addEventListener('change', markTouched);
    }

    this.linkFieldLabels();
    this.bindEvents();
    this.initialized = true;
  }

  /**
   * 칸 이름표(label)를 바로 아래 입력칸과 이어 준다 — 템플릿 label 에 for 가 없어 이름표를 눌러도 칸으로 안 가고
   * 낭독기가 칸 이름을 못 읽었음(16칸, PC 점검 2차 11-16). 체크박스 묶음 제목은 건너뜀.
   */
  linkFieldLabels() {
    this.modalElement.querySelectorAll('label.form-label:not([for])').forEach((lab) => {
      const box = lab.parentElement;
      const ctl = box && box.querySelector('input:not([type="hidden"]):not([type="checkbox"]):not([type="radio"]), select, textarea');
      if (ctl && ctl.id) lab.htmlFor = ctl.id;
    });
  }

  /**
   * 이벤트 바인딩
   */
  bindEvents() {
    // 프로젝트 코드 미리보기 - populateDropdowns에서 재바인딩됨

    // 금액 입력 - 콤마 포맷팅
    const amountDisplayInput = document.getElementById('modern-total-amount-display');
    const vatCheckbox = document.getElementById('modern-vat-included');

    if (amountDisplayInput) {
      amountDisplayInput.addEventListener('input', (e) => this.handleAmountInput(e));
      amountDisplayInput.addEventListener('blur', () => this.updateAmount());
    }
    if (vatCheckbox) {
      vatCheckbox.addEventListener('change', () => this.updateAmount());
    }

    // 빠른 금액 버튼
    const amountBtns = this.modalElement.querySelectorAll('.modern-amount-btn');
    // 단추가 금액을 '바꾸지' 않고 '더하는데' 이름이 '일억원'이라 두 번 누르면 2억이 됐음 → 이름에 + 를 붙인다(PC 점검 2차 11-16)
    const QUICK_LABELS = { 100000000: '+1억', 10000000: '+1천만', 1000000: '+100만', 100000: '+10만', 50000: '+5만' };
    amountBtns.forEach(btn => {
      const amt = parseInt(btn.dataset.amount, 10);
      if (QUICK_LABELS[amt]) {
        btn.textContent = QUICK_LABELS[amt];
        btn.setAttribute('aria-label', `총액1에 ${QUICK_LABELS[amt].slice(1)}원 더하기`);
        btn.title = `총액1에 ${QUICK_LABELS[amt].slice(1)}원을 더합니다`;
      }
      btn.addEventListener('click', (e) => {
        const amount = parseInt(e.currentTarget.dataset.amount, 10);
        this.addQuickAmount(amount);
      });
    });

    const resetBtn = document.getElementById('modern-amount-reset-btn');
    if (resetBtn) {
      resetBtn.addEventListener('click', () => this.resetAmount());
    }

    // 공사 구분 체크박스 (최대 2개)
    const workCategoryCheckboxes = this.modalElement.querySelectorAll('.modern-work-category-checkbox');
    workCategoryCheckboxes.forEach(checkbox => {
      checkbox.addEventListener('change', (e) => this.handleCheckboxLimit(e, '.modern-work-category-checkbox', 'modern-work-category-error', 2, 'modern-work-category'));
    });

    // 기계 분류 체크박스 (최대 2개)
    const machineCategoryCheckboxes = this.modalElement.querySelectorAll('.modern-machine-category-checkbox');
    machineCategoryCheckboxes.forEach(checkbox => {
      checkbox.addEventListener('change', (e) => this.handleCheckboxLimit(e, '.modern-machine-category-checkbox', 'modern-machine-category-error', 2));
    });

    // 브랜드 체크박스 (최대 2개)
    const brandCategoryCheckboxes = this.modalElement.querySelectorAll('.modern-brand-category-checkbox');
    brandCategoryCheckboxes.forEach(checkbox => {
      checkbox.addEventListener('change', (e) => this.handleCheckboxLimit(e, '.modern-brand-category-checkbox', 'modern-brand-category-error', 2));
    });

    // 도급 구분 체크박스 (최대 2개)
    const contractCategoryCheckboxes = this.modalElement.querySelectorAll('.modern-contract-category-checkbox');
    contractCategoryCheckboxes.forEach(checkbox => {
      checkbox.addEventListener('change', (e) => this.handleCheckboxLimit(e, '.modern-contract-category-checkbox', 'modern-contract-category-error', 2));
    });

    // 시공자 체크박스 - 이벤트 위임 (체크박스가 동적으로 생성되므로 정적 바인딩 안 됨)
    // window.renderConstructorCheckboxes 헬퍼가 매번 새로 그리기 때문에
    // 모달 요소에 위임하여 동적 체크박스도 정상 작동
    this.modalElement.addEventListener('change', (e) => {
      // 일반 시공자 체크박스 (최대 3개)
      if (e.target.matches('.modern-constructor-checkbox')) {
        this.handleCheckboxLimit(e, '.modern-constructor-checkbox', 'modern-constructor-error', 3);
        this.updateConstructorHiddenInput();
        return;
      }
      // 기타 체크박스 - 입력창 토글
      if (e.target.id === 'modern-constructor-other-check') {
        const otherInput = document.getElementById('modern-constructor-other-input');
        if (otherInput) {
          if (e.target.checked) {
            otherInput.classList.remove('d-none');
            otherInput.focus();
          } else {
            otherInput.classList.add('d-none');
            otherInput.value = '';
          }
          this.updateConstructorHiddenInput();
        }
      }
    });

    // 기타 입력란 텍스트 변경 - 이벤트 위임
    this.modalElement.addEventListener('input', (e) => {
      if (e.target.id === 'modern-constructor-other-input') {
        this.updateConstructorHiddenInput();
      }
    });

    // 날짜 동기화 ('시작일과 동일' 체크박스)
    const sameDateCheck = document.getElementById('modern-same-date-check');
    const startDateInput = document.getElementById('modern-start-date');
    const endDateInput = document.getElementById('modern-end-date');

    // 템플릿이 날짜 칸에 onkeydown/onpaste="return false" 를 걸어 Tab·Shift+Tab 까지 막혀 커서가 갇히고
    // 키보드로 날짜를 넣거나 지울 수 없었음 → 걷어 낸다(달력 단추·클릭 선택은 그대로). PC 점검 2차 11-16
    [startDateInput, endDateInput].forEach((el) => {
      if (!el) return;
      el.onkeydown = null;
      el.onpaste = null;
      el.removeAttribute('onkeydown');
      el.removeAttribute('onpaste');
    });

    if (sameDateCheck && startDateInput && endDateInput) {
      sameDateCheck.addEventListener('change', (e) => {
        if (e.target.checked) {
          endDateInput.value = startDateInput.value;
          endDateInput.disabled = true;
        } else {
          endDateInput.disabled = false;
        }
      });

      startDateInput.addEventListener('change', () => {
        // 종료일의 최소값을 시작일로 설정
        if (startDateInput.value) {
          endDateInput.min = startDateInput.value;
        }

        // 시작일과 동일 체크박스가 체크되어 있으면 종료일도 동일하게
        if (sameDateCheck.checked) {
          endDateInput.value = startDateInput.value;
        }
      });
    }

    // 공정 분리(11-30 부장님) — 일정 정보 카드 아래에 공정 줄
    if (startDateInput) {
      this.stages = new ProjectStagesField(startDateInput.closest('.card-body'), startDateInput, endDateInput, sameDateCheck);
      // 지난 날짜 안내(11-30 부장님 '전년도 날짜를 누르는 경우') — 막지 않고 알림, 7일보다 지났으면 빨갛게·연도 굵게
      const host = startDateInput.closest('.card-body');
      const st = host && host.querySelector('.mp-stages');
      if (host && !host.querySelector('#mp-past-note')) {
        const note = '<p class="mp-past-note" id="mp-past-note" role="status" hidden></p>';
        if (st) st.insertAdjacentHTML('beforebegin', note); else host.insertAdjacentHTML('beforeend', note);
      }
      if (host) {
        host.addEventListener('change', () => this.checkPastDates());
        host.addEventListener('input', () => this.checkPastDates());
        host.addEventListener('click', () => setTimeout(() => this.checkPastDates(), 0));   // 날짜 미정 체크·공정 줄 빼기
      }
    }

    // 이메일 검증
    const emailInput = document.getElementById('modern-manager-email');
    const emailUnknownCheck = document.getElementById('modern-email-unknown-check');

    if (emailInput && emailUnknownCheck) {
      emailInput.addEventListener('input', () => this.validateEmail());
      emailInput.addEventListener('blur', () => this.validateEmail());

      emailUnknownCheck.addEventListener('change', (e) => {
        if (e.target.checked) {
          // 원래 이메일 보존(복원용) — 실제 값일 때만 저장. 그래야 해제 시 되살림.
          const cur = (emailInput.value || '').trim();
          if (cur && cur !== '-') emailInput.dataset.prevEmail = cur;
          emailInput.value = '-';
          emailInput.readOnly = true;  // disabled 대신 readOnly 사용 (FormData에 포함됨)
          emailInput.style.backgroundColor = '#e9ecef';  // 비활성화된 것처럼 보이게
          emailInput.style.cursor = 'not-allowed';
          this.hideEmailError();
        } else {
          emailInput.readOnly = false;
          emailInput.style.backgroundColor = '';
          emailInput.style.cursor = '';
          // 보존해둔 원래 이메일 복원 (없으면 빈칸)
          emailInput.value = emailInput.dataset.prevEmail || '';
          delete emailInput.dataset.prevEmail;
        }
      });
    }

    // 주소 검증 (도로명/지번)
    const addressInput = document.getElementById('modern-address');
    if (addressInput) {
      addressInput.addEventListener('blur', () => {
        this.validateAddress();
        // 수동 입력 시 방문 등록과 동일한 주소 파싱 규칙(서버) 적용
        this.normalizeAddressViaServer();
        this.scheduleLeadMatch(0);
      });
      // 연결 해제로 주소가 비면 변환 주소 칸도 비움 (불러온 주소 표시가 남지 않게)
      addressInput.addEventListener('input', () => {
        if (!(addressInput.value || '').trim()) this.showLoadedAddressAsSaved();
      });
    }

    // 리드 없이 연락처·주소를 넣으면 최근 방문 리드와 대조해 알림 (2026-11-06)
    //   연락처는 번호가 다 들어갔을 때, 주소는 칸을 벗어날 때(위 blur). 유입 구분이 바뀌면 다시
    //   (거래처면 연락처로는 안 맞춤)
    const phoneInputForMatch = document.getElementById('modern-manager-phone');
    if (phoneInputForMatch) {
      phoneInputForMatch.addEventListener('input', () => {
        const digits = (phoneInputForMatch.value || '').replace(/\D/g, '');
        if (digits.length >= 10 || digits.length === 0) this.scheduleLeadMatch(400);
      });
      phoneInputForMatch.addEventListener('blur', () => this.scheduleLeadMatch(0));
    }
    const clientForMatch = document.getElementById('modern-client');
    if (clientForMatch) clientForMatch.addEventListener('change', () => this.scheduleLeadMatch(0));

    // 유입 구분 ↔ 사업자명 잠금 연동
    // 거래처가 아니면 사업자명은 '-' 고정 + readonly (사업자등록증 미수령 전 상태)
    // 거래처면 편집 가능 + datalist 자동완성 복구
    const clientSelectForLock = document.getElementById('modern-client');
    if (clientSelectForLock) {
      clientSelectForLock.addEventListener('change', () => this.syncBusinessNameLock());
      // 초기 로드 시에도 상태 정리 (기본값이 비어있으면 lock 해제)
      this.syncBusinessNameLock();
    }
    // '사업자등록증 미수령' 체크 토글 → 사업자명 입력/필수 상태 재동기화
    const bizPendingCheck = document.getElementById('modern-business-name-pending');
    if (bizPendingCheck) {
      bizPendingCheck.addEventListener('change', () => this.syncBusinessNameLock());
    }
    // 거래처 유입: 사업자명을 넣으면 같은 곳 기존 거래처명(없으면 짧은 사업자명)을 거래처명 칸에 제안.
    //   이미 고른 거래처명은 건드리지 않음 (고객이 돈 내는 인테리어 경유 공사는 직접 고름)
    // 거래처명을 넣으면 사업자명 목록을 그 거래처 공사에 쓰인 상호로 좁힘 (2026-10-23 사용자 요청)
    const partnerInputForBiz = document.getElementById('modern-partner-name');
    if (partnerInputForBiz) {
      partnerInputForBiz.addEventListener('input', (e) => {
        this.filterBusinessNamesByPartner();
        this.onPartnerTyped(e);
      });
    }
    const bizInputForPartner = document.getElementById('modern-business-name');
    if (bizInputForPartner) {
      bizInputForPartner.addEventListener('change', () => this.suggestPartnerName());
    }

    // '수동 입력' 토글 → 유입구분·담당자·연락처·이메일·주소 잠금/해제 (기본 잠금)
    const manualInputCheck = document.getElementById('modern-manual-input');
    if (manualInputCheck) {
      manualInputCheck.addEventListener('change', () => this.syncManualInputLock());
    }
    this.syncManualInputLock();  // 초기 잠금 적용

    // 날짜 입력 필드 클릭 이벤트 (아이콘 클릭 시 날짜 선택창 열기)
    const calendarIcons = this.modalElement.querySelectorAll('.calendar-icon');
    calendarIcons.forEach(icon => {
      // <span> 이라 키보드로 못 눌렀음 → 단추처럼(Tab·Enter·Space)
      icon.setAttribute('role', 'button');
      icon.setAttribute('tabindex', '0');
      icon.setAttribute('aria-label', '달력에서 날짜 고르기');
      icon.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); icon.click(); }
      });
      icon.addEventListener('click', () => {
        const inputGroup = icon.closest('.input-group');
        const dateInput = inputGroup.querySelector('input[type="date"]');
        if (dateInput && !dateInput.disabled) {
          dateInput.showPicker();
        }
      });
    });

    // 날짜 입력 필드 직접 클릭 시에도 날짜 선택창 열기
    const dateInputs = this.modalElement.querySelectorAll('input[type="date"]');
    dateInputs.forEach(input => {
      input.addEventListener('click', () => {
        if (!input.disabled) {
          input.showPicker();
        }
      });
    });

    // 폴더 경로 입력 검증
    const documentPathInput = document.getElementById('modern-document-path');
    if (documentPathInput) {
      documentPathInput.addEventListener('input', () => this.validateFolderPath());
      documentPathInput.addEventListener('paste', () => {
        // paste 이벤트 후 input 값이 업데이트될 때까지 대기
        setTimeout(() => this.validateFolderPath(), 10);
      });
    }

    // 폼 제출
    if (this.form) {
      this.form.addEventListener('submit', (e) => {
        e.preventDefault();
        this.submitProject();
      });
    }

    // 모달 닫히기 전 이벤트 (포커스 관리 - 접근성)
    this.modalElement.addEventListener('hide.bs.modal', () => {
      // 모달 내부에 포커스가 있으면 안전한 곳으로 이동
      // aria-hidden이 설정되기 전에 포커스를 이동시켜 접근성 경고 방지
      const activeElement = document.activeElement;
      if (this.modalElement.contains(activeElement)) {
        // 모달을 연 단추로 포커스 이동 (없으면 body). 단추가 onclick 으로 열어 data-bs-target 이 없으므로
        // open() 때 기억해 둔 요소를 먼저 쓴다(PC 점검 2차 — 예전엔 늘 body 로 빠졌음)
        const triggerButton = (this._opener && document.contains(this._opener) && this._opener)
          || document.querySelector('[data-bs-target="#modernProjectModal"]');
        if (triggerButton && triggerButton.offsetParent !== null) {
          triggerButton.focus();
        } else {
          document.body.focus();
        }
      }
    });

    // 모달 닫힘 이벤트
    this.modalElement.addEventListener('hidden.bs.modal', () => {
      this.resetForm();
    });

    // 리드→프로젝트 로더 (방문 현장 불러오기, 방문 예약/견적 제출)
    initLeadProjectLoader({
      inputId: 'modern-lead-search-input',
      resultsId: 'modern-lead-search-results',
      leadNoInputId: 'modern-lead-no',
      linkedInfoId: 'modern-lead-linked-info',
      linkedInfoTextId: 'modern-lead-linked-info-text',
      unlinkBtnId: 'modern-lead-unlink-btn',
      badgeId: 'lead-linked-badge',
      badgeTextId: 'lead-linked-badge-text',
      modalId: 'modernProjectModal',
      emailUnknownCheckId: 'modern-email-unknown-check',
      myOnlyCheckboxId: 'modern-lead-my-only',
      targets: {
        client: 'modern-client',
        siteManager: 'modern-site-manager',
        phone: 'modern-manager-phone',
        email: 'modern-manager-email',
        address: 'modern-address',
        documentPath: 'modern-document-path',
      },
      // 온라인 유입이고 사업자명이 아직 없으면 '사업자등록증 미수령' 자동 체크
      // (상업/의료시설 사업자 고객이 기본 — 개인 고객이면 매니저가 해제). 2026-09-20 B.
      // 다시 맡긴 곳이면 유입 '거래처' (2026-11-28) — 같은 곳 앞선 공사 찾기
      findRepeat: (lead) => findRepeatClient(lead, window.ITGlobalApp?.api?.getCurrentData?.() || this._projectRows || []),
      onCleared: () => this.renderRepeatNote(null),
      onLinked: (lead, info) => {
        this.renderRepeatNote(info && info.repeat ? info : null);
        this.showLoadedAddressAsSaved();
        // 거래처 현장이면 고객명으로 거래처명 채우기 (기존 거래처명과 맞을 때만)
        this.fillPartnerFromLead(lead);
        const clientEl = document.getElementById('modern-client');
        const bizEl = document.getElementById('modern-business-name');
        const pendingCheck = document.getElementById('modern-business-name-pending');
        if (!clientEl || !pendingCheck) return;
        const inflow = (clientEl.value || '').trim();
        const bizVal = (bizEl?.value || '').trim();
        if (inflow && inflow !== '거래처' && (!bizVal || bizVal === '-') && !pendingCheck.checked) {
          pendingCheck.checked = true;
          pendingCheck.dispatchEvent(new Event('change', { bubbles: true }));
        }
      },
    });
    logger.info('[ModernProjectModal] Lead-project loader initialized');
  }

  /**
   * 모달 열기
   */
  async open() {
    logger.debug('[ModernProjectModal] open() 호출됨');
    try {
      if (!this.initialized) {
        logger.debug('[ModernProjectModal] 초기화 시작');
        await this.init();
      }

      if (!this.modal) {
        throw new Error('모달 초기화에 실패했습니다.');
      }

      // 시공자 체크박스 영역 동적 렌더링 (DB 캐시 기반 - 시공자 관리 변경 자동 반영)
      this.renderConstructorField();

      // 2026-07-10 이전 성공 상태 리셋 — 재오픈 시 버튼·플래그·idem-key 초기화.
      // 성공 시 finally 에서 이 값들을 유지하기 때문에 다음 오픈에서 반드시 초기화 필요.
      this._submitInProgress = false;
      this._currentIdempotencyKey = null;
      this._userTouched = false;
      // 닫으면 포커스를 돌려줄 단추(창 안이 아닌 지금 포커스)
      this._opener = this.modalElement.contains(document.activeElement) ? null : document.activeElement;
      const submitBtn = document.getElementById('modern-submit-new-project');
      if (submitBtn) {
        submitBtn.disabled = false;
        if (submitBtn.innerHTML.includes('등록 완료')) {
          // 템플릿 원본 형태로 복원 (스피너 span + '프로젝트 등록' 텍스트)
          submitBtn.innerHTML =
            '<span class="spinner-border spinner-border-sm me-2 d-none" id="modern-submit-loading"></span>프로젝트 등록';
        }
      }

      // 모달 먼저 즉시 표시 (UX 개선)
      this.modal.show();

      // 금액 토글 라벨(부가세 별도/없음)·총액2 초기 동기화
      this.updateAmount();

      // 데이터는 백그라운드에서 로딩 (await 제거)
      this.loadOptionsInBackground();

    } catch (error) {
      logger.error('[ModernProjectModal] 모달 열기 오류:', error);
      this.showAlert('등록 창을 열지 못했습니다. 새로고침한 뒤 다시 눌러 주세요.', 'danger');
    }
  }

  /**
   * 시공자 체크박스 영역을 DB 캐시 기반으로 동적 렌더링
   * 시공자 관리 모달에서 변경하면 자동으로 반영됨
   * @param {Array<string>} selectedValues - 이미 선택된 시공자 이름 (편집 모드 등)
   */
  renderConstructorField(selectedValues = []) {
    if (typeof window.renderConstructorCheckboxes !== 'function') {
      logger.warn('[ModernProjectModal] renderConstructorCheckboxes 헬퍼 함수 없음');
      return;
    }
    window.renderConstructorCheckboxes('modern-constructor-categories', {
      selectedValues: selectedValues,
      checkboxClass: 'modern-constructor-checkbox',
      idPrefix: 'modern-constructor',
      showOther: true,
      otherCheckId: 'modern-constructor-other-check',
      otherInputId: 'modern-constructor-other-input',
    });
  }

  /**
   * 캐시 유효성 검사
   */
  isCacheValid() {
    return this.optionsCache &&
           (Date.now() - this.optionsCacheTime) < this.CACHE_TTL;
  }

  /**
   * 옵션 데이터 로딩 (프로젝트 데이터에서 즉시 추출)
   *
   * 변경 사항:
   * - API 호출 제거 → 페이지에 이미 로드된 프로젝트 데이터 재사용
   * - 로딩 상태 제거 → 동기적으로 즉시 완료
   * - 필터와 100% 동일한 데이터 사용
   * - 재시도 횟수 제한으로 무한 루프 방지
   */
  loadOptionsInBackground() {
    try {
      // ProjectListAPI.getCurrentData()가 fallback 체인 처리
      // (stateManager → filters → app.currentData)
      const projectData = window.ITGlobalApp?.api?.getCurrentData();

      if (!projectData || !Array.isArray(projectData) || projectData.length === 0) {
        // 최대 재시도 횟수 체크
        if (this.loadRetryCount < this.MAX_LOAD_RETRIES) {
          this.loadRetryCount++;
          logger.debug(`[ModernProjectModal] 데이터 대기 중 - 재시도 ${this.loadRetryCount}/${this.MAX_LOAD_RETRIES}`);
          setTimeout(() => this.loadOptionsInBackground(), 200);
          return;
        } else {
          logger.error('[ModernProjectModal] 최대 재시도 횟수 초과 - 데이터 로드 실패');
          return;
        }
      }

      // 성공 시 재시도 카운터 리셋
      this.loadRetryCount = 0;

      // 프로젝트 데이터에서 옵션 추출 (필터와 동일한 로직)
      const options = this.extractOptionsFromProjectData(projectData);

      logger.debug('[ModernProjectModal] 추출된 옵션:', {
        owners: options.owners?.length,
        companies: options.companies?.length,
        clients: options.clients?.length
      });

      // UI 업데이트 (캐시 불필요 - 프로젝트 데이터가 이미 캐시됨)
      this.populateDropdowns({ options });

      // 유입 구분은 시트 데이터 유효성 검사에서 다시 로드 (사용자가 시트에서 수정한 값 반영)
      this.refreshInflowOptions();

      // 비활성/퇴사 담당자 제외 목록 로드 후 담당자 드롭다운 재필터
      this.refreshInactiveOwners();

      logger.debug('[ModernProjectModal] 옵션 로드 완료 (0ms)');

    } catch (error) {
      logger.error('[ModernProjectModal] 옵션 로드 오류:', error);
    }
  }

  /**
   * 유입 구분 값에 따라 사업자명 필드 상태 동기화.
   * - 거래처: 편집 가능 + datalist 자동완성 유지 + '-' 이면 값 비움
   * - 그 외: '-' 자동 입력 + readonly + datalist 자동완성 비활성화
   */
  /**
   * 수동 입력 잠금 (2026-09-02) — 기본(체크 해제) 시 방문 현장 불러오기가 채우는 필드
   * (유입구분·발주처담당자·연락처·이메일·현장주소)를 회색 잠금. '수동 입력' 체크 시 해제.
   * 불러오기 사용을 유도해 사업자 정보 품질 확보. 사업자명은 syncBusinessNameLock(유입구분 연동)이 별도 관리.
   */
  syncManualInputLock() {
    const manualCheck = document.getElementById('modern-manual-input');
    const manual = !!(manualCheck && manualCheck.checked);
    const GRAY = '#e9ecef';
    // 주소·유입구분만 불러오기 품질 위해 수동입력 토글로 잠금 유지 (주소=정규화 필요).
    ['modern-address'].forEach((id) => {
      const el = document.getElementById(id);
      if (!el) return;
      el.readOnly = !manual;
      el.style.backgroundColor = manual ? '' : GRAY;
      el.style.cursor = manual ? '' : 'not-allowed';
    });
    // 발주처 담당자·연락처는 문의자와 실제 발주처가 다를 수 있어 항상 편집 가능
    //   (불러온 리드 값으로 프리필하되 수정 허용, 2026-09-20 사용자 요청).
    ['modern-site-manager', 'modern-manager-phone'].forEach((id) => {
      const el = document.getElementById(id);
      if (!el) return;
      el.readOnly = false;
      if (el.style.backgroundColor === GRAY) el.style.backgroundColor = '';
      if (el.style.cursor === 'not-allowed') el.style.cursor = '';
    });
    // 이메일은 '확인 불가' 토글로만 제어 — 수동입력 껐다 켜면 이메일이 잠기던 버그 수정
    //   (2026-09-20). 확인 불가 체크면 그대로(잠금 '-') 두고, 아니면 편집 가능하게 보장.
    const emailEl = document.getElementById('modern-manager-email');
    const emailUnknown = document.getElementById('modern-email-unknown-check');
    if (emailEl && !(emailUnknown && emailUnknown.checked)) {
      emailEl.readOnly = false;
      if (emailEl.style.backgroundColor === GRAY) emailEl.style.backgroundColor = '';
      if (emailEl.style.cursor === 'not-allowed') emailEl.style.cursor = '';
    }
    // 유입구분 select — readOnly 미지원 → pointer-events/tabindex 로 잠금 (값은 불러오기가 설정·submit 유지)
    const client = document.getElementById('modern-client');
    if (client) {
      client.style.pointerEvents = manual ? '' : 'none';
      client.style.backgroundColor = manual ? '' : GRAY;
      client.style.cursor = manual ? '' : 'not-allowed';
      client.tabIndex = manual ? 0 : -1;
    }
    // (이메일 '확인 불가' 체크는 불러오기의 이메일 로직과 얽혀 있어 잠그지 않음)
    // 수동 입력 켜면 '불러오기에 웬만한 건 다 있다' 안내 표시 → 불러오기 재유도
    const hint = document.getElementById('modern-manual-hint');
    if (hint) hint.classList.toggle('d-none', !manual);
    // 수동 입력 시 방문 현장 불러오기 UI(검색칸 · '내 방문 현장만')는 숨김 — 불러오기를 안 쓰므로
    const searchWrap = document.getElementById('modern-lead-search-wrapper');
    if (searchWrap) searchWrap.style.display = manual ? 'none' : '';
    const myOnlyWrap = document.getElementById('modern-lead-my-only')?.closest('.form-check');
    if (myOnlyWrap) myOnlyWrap.style.display = manual ? 'none' : '';
    // 수동 입력 토글 시 유입 구분 초기화 (이전 값 잔존 방지) — 안 하면 '거래처'가 남아
    // 사업자명이 계속 편집 가능 상태로 남음.
    // 단, 방문 현장이 연결된 상태면 불러온 유입을 보존 (2026-09-20: 수동입력 체크 시
    //   로드된 유입 구분이 '선택'으로 초기화되던 문제 수정).
    const leadNoEl = document.getElementById('modern-lead-no');
    const hasLinkedLead = !!(leadNoEl && (leadNoEl.value || '').trim());
    const clientSelForReset = document.getElementById('modern-client');
    if (clientSelForReset && !hasLinkedLead) clientSelForReset.value = '';
    // 사업자명 잠금(유입구분 연동)은 그대로 재적용
    this.syncBusinessNameLock();
  }

  // ─────────────────────────────────────────────────────────────
  // 수동 입력 리드 대조 (2026-11-06)
  // 방문한 현장인데 리드 없이 수동으로 등록하면 리드 번호가 안 이어져 나중에 찾기 어렵다.
  // 연락처·주소를 넣는 순간 최근 방문 리드(/leads/api/match-for-project)를 찾아 주소 칸 아래에
  // 알림 → [이 리드로 연결]이면 불러오기와 똑같이 연결, [다른 현장입니다]면 감사 로그에 남김.
  // 알림이 떠 있는데 둘 다 안 누르고 등록하면 제출 때 한 번 더 묻는다.
  // ─────────────────────────────────────────────────────────────

  scheduleLeadMatch(delay = 0) {
    clearTimeout(this._leadMatchTimer);
    // 불러오기 연결은 연락처 칸 input 이벤트 뒤에 리드 번호를 넣으므로 항상 한 박자 늦게 판단
    this._leadMatchTimer = setTimeout(() => { this.checkLeadMatch(); }, Math.max(delay, 50));
  }

  _leadMatchQuery() {
    const leadNo = (document.getElementById('modern-lead-no')?.value || '').trim();
    if (leadNo) return null;
    const phone = (document.getElementById('modern-manager-phone')?.value || '').trim();
    const address = (document.getElementById('modern-address-normalized')?.value
      || document.getElementById('modern-address')?.value || '').trim();
    const inflow = (document.getElementById('modern-client')?.value || '').trim();
    if (phone.replace(/\D/g, '').length < 9 && !address) return null;
    return { phone, address, inflow };
  }

  async checkLeadMatch() {
    const q = this._leadMatchQuery();
    if (!q) { this.renderLeadMatch([]); this._leadMatchKey = ''; return; }
    const key = `${q.phone}|${q.address}|${q.inflow}`;
    if (key === this._leadMatchKey) return this._leadMatchInflight;   // 같은 값 — 진행 중이면 그 결과를 기다림
    this._leadMatchKey = key;
    const seq = (this._leadMatchSeq = (this._leadMatchSeq || 0) + 1);
    this._leadMatchInflight = this._fetchLeadMatch(q, seq);
    return this._leadMatchInflight;
  }

  async _fetchLeadMatch(q, seq) {
    try {
      const params = new URLSearchParams(q);
      const res = await fetch(`/leads/api/match-for-project?${params}`, { credentials: 'same-origin' });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (seq !== this._leadMatchSeq || !this._leadMatchQuery()) return;   // 그 사이 입력이 바뀌었거나 리드가 연결됨
      const dismissed = this._leadMatchDismissed || new Set();
      const leads = ((json.data && json.data.leads) || []).filter((l) => !dismissed.has(l.lead_no));
      this.renderLeadMatch(leads);
    } catch (err) {
      logger.warn('[ModernProjectModal] 리드 대조 실패:', err);
      this._leadMatchKey = '';   // 다음 입력 때 다시 시도
    }
  }

  _leadMatchBox() {
    let box = document.getElementById('modern-lead-match');
    if (box) return box;
    const anchor = document.getElementById('modern-address-normalized-note');
    if (!anchor || !anchor.parentElement) return null;
    box = document.createElement('div');
    box.id = 'modern-lead-match';
    box.className = 'd-none mt-3';
    box.style.cssText = 'padding: 0.7rem 0.9rem; background-color: #fff8e1; border-left: 4px solid #ffc107; border-radius: 0.25rem; font-size: var(--font-size-sm); color: #5c4a00;';
    anchor.parentElement.appendChild(box);
    box.addEventListener('click', (e) => {
      const linkBtn = e.target.closest('[data-lead-match-link]');
      if (linkBtn) {
        e.preventDefault();
        this.linkMatchedLead(linkBtn.getAttribute('data-lead-match-link'));
        return;
      }
      if (e.target.closest('[data-lead-match-dismiss]')) {
        e.preventDefault();
        this.dismissLeadMatch();
      }
    });
    return box;
  }

  renderLeadMatch(leads) {
    this._leadMatchPending = leads || [];
    const box = this._leadMatchBox();
    if (!box) return;
    if (!this._leadMatchPending.length) {
      box.classList.add('d-none');
      box.innerHTML = '';
      return;
    }
    const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => (
      { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const md = (d) => { const m = /^\d{4}-(\d{2})-(\d{2})/.exec(d || ''); return m ? `${+m[1]}/${+m[2]}` : ''; };
    const rows = this._leadMatchPending.map((l) => `
      <div style="display: flex; align-items: center; justify-content: space-between; gap: 0.5rem; padding: 0.35rem 0; border-top: 1px dashed #f0d58a;">
        <div style="min-width: 0;">
          <strong>${esc(l.lead_no)}</strong> · ${esc(l.name || '이름 없음')} · ${esc(md(l.visit_date))} ${esc(l.status)}${l.manager ? ` (${esc(l.manager)})` : ''}
          <div style="font-size: 0.78rem; color: #7a6a2a;">${esc(l.address || '-')} · ${esc(l.match)} 같음</div>
        </div>
        <button type="button" class="btn btn-sm btn-warning" data-lead-match-link="${esc(l.lead_no)}" style="white-space: nowrap; font-size: 0.78rem;">이 리드로 연결</button>
      </div>`).join('');
    box.innerHTML = `
      <div style="font-weight: 600; margin-bottom: 0.2rem;">🔗 이미 방문한 현장일 수 있어요</div>
      <div style="margin-bottom: 0.3rem;">같은 현장이면 리드로 연결해 주세요. 리드 번호가 함께 저장돼 나중에 찾기 쉽습니다.</div>
      ${rows}
      <div style="text-align: right; margin-top: 0.4rem;">
        <button type="button" class="btn btn-sm btn-outline-secondary" data-lead-match-dismiss="1" style="font-size: 0.78rem;">다른 현장입니다</button>
      </div>`;
    box.classList.remove('d-none');
  }

  linkMatchedLead(leadNo) {
    const lead = (this._leadMatchPending || []).find((l) => l.lead_no === leadNo);
    if (!lead || !linkLead(lead)) return;   // 사업자·유입 구분이 안 맞으면 불러오기 쪽 경고가 뜸
    // 연결됐으니 수동 입력 해제 → 불러오기로 채운 상태와 같게 (리드가 연결돼 있어 유입 구분 유지)
    const manualCheck = document.getElementById('modern-manual-input');
    if (manualCheck && manualCheck.checked) {
      manualCheck.checked = false;
      this.syncManualInputLock();
    }
    this.renderLeadMatch([]);
    this._leadMatchKey = '';
    document.getElementById('modern-lead-linked-info')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  dismissLeadMatch() {
    const leads = this._leadMatchPending || [];
    if (!leads.length) return;
    const q = this._leadMatchQuery() || {};
    this._leadMatchDismissed = this._leadMatchDismissed || new Set();
    leads.forEach((l) => this._leadMatchDismissed.add(l.lead_no));
    fetch('/api/leads/match-for-project/dismiss', {
      method: 'POST',
      credentials: 'same-origin',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ lead_nos: leads.map((l) => l.lead_no), phone: q.phone || '', address: q.address || '' }),
    }).catch((err) => logger.warn('[ModernProjectModal] 대조 무시 기록 실패:', err));
    this.renderLeadMatch([]);
  }

  /** 제출 직전 — 대조 알림을 그냥 두고 등록하면 한 번 더 확인. 등록을 멈추면 false */
  async confirmLeadMatchBeforeSubmit() {
    clearTimeout(this._leadMatchTimer);
    // 방금 친 값도 반영 (같은 값이면 진행 중인 대조를 기다리거나 바로 끝남)
    try { await this.checkLeadMatch(); } catch (_) { /* 대조 실패는 등록을 막지 않음 */ }
    if (!this._leadMatchQuery()) return true;
    const leads = this._leadMatchPending || [];
    if (!leads.length) return true;
    const names = leads.map((l) => l.lead_no).join(', ');
    const ok = window.confirm(
      `앞서 찾은 방문 리드(${names})와 연결하지 않고 등록할까요?\n\n`
      + "같은 현장이면 '취소'를 누르고 주소 아래 알림에서 [이 리드로 연결]을 눌러 주세요.");
    if (ok) {
      this.dismissLeadMatch();
      return true;
    }
    document.getElementById('modern-lead-match')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return false;
  }

  resetLeadMatch() {
    clearTimeout(this._leadMatchTimer);
    this._leadMatchSeq = (this._leadMatchSeq || 0) + 1;
    this._leadMatchKey = '';
    this._leadMatchInflight = null;
    this._leadMatchDismissed = new Set();
    this.renderLeadMatch([]);
  }

  /**
   * 유입 구분 값에 따라 거래처명 칸 상태 동기화 (2026-10-22).
   * - 거래처: 입력 가능 + 필수 + 목록 자동완성 (일을 맡긴 업체 — 고객이 돈을 내도 인테리어 이름)
   * - 그 밖: 잠금 + 비움 → 서버가 등록 때 자동으로 채움 (같은 곳 공사가 있으면 그 이름, 없으면 유입 묶음)
   */
  syncPartnerNameLock() {
    const clientSelect = document.getElementById('modern-client');
    const input = document.getElementById('modern-partner-name');
    if (!clientSelect || !input) return;
    const requiredMark = document.getElementById('modern-partner-name-required');
    const hint = document.getElementById('modern-partner-name-hint');
    const inflow = (clientSelect.value || '').trim();
    const lock = (placeholder, hintText) => {
      input.value = '';
      input.readOnly = true;
      input.style.backgroundColor = '#e9ecef';
      input.style.cursor = 'not-allowed';
      input.removeAttribute('list');
      input.placeholder = placeholder;
      if (requiredMark) requiredMark.style.display = 'none';
      if (hint) hint.textContent = hintText;
    };
    if (!inflow) {
      this._partnerLeadHint = '';
      lock('유입 구분 선택 후 입력', '');
      return;
    }
    if (inflow !== '거래처') {
      this._partnerLeadHint = '';
      // 이 경우 등록 창에선 사업자명을 못 넣음('-' 고정·미수령) → 등록증이 들어올 때 바뀐다는 것만 (2026-10-28)
      lock('등록하면 자동으로 채웁니다',
        `등록증이 첨부돼 사업자명이 채워지면 그 상호로 자동으로 바뀝니다. 그 전에는 '${inflowGroup(inflow)}'으로 표시됩니다.`);
      return;
    }
    input.readOnly = false;
    input.style.backgroundColor = '';
    input.style.cursor = '';
    input.setAttribute('list', 'modernPartnerNameList');
    input.placeholder = '일을 맡긴 업체 (목록에서 고르거나 입력)';
    if (requiredMark) requiredMark.style.display = '';
    // 방문 현장을 불러와 생긴 안내는 '미수령' 체크 등으로 다시 맞출 때도 유지 (2026-10-23 — 덮어써서 안 돌아왔음)
    if (hint) hint.textContent = this._partnerLeadHint || ModernProjectModal.PARTNER_HINT;
    this.suggestPartnerName();
  }

  /** 거래처명 칸 기본 안내 (거래처 유입) */
  static PARTNER_HINT = '공사를 맡긴 업체명을 입력해주세요. 결제는 고객이 해도 업체명으로 적습니다.';

  /** 거래처명을 손으로 고치면 '불러온 현장' 안내는 맞지 않으니 기본 안내로 */
  onPartnerTyped(e) {
    if (!e.isTrusted || !this._partnerLeadHint) return;
    this._partnerLeadHint = '';
    const hint = document.getElementById('modern-partner-name-hint');
    if (hint) hint.textContent = ModernProjectModal.PARTNER_HINT;
  }

  /**
   * 방문 현장(거래처 리드)을 불러왔을 때 거래처명 채우기 (2026-10-23).
   * 리드 고객명은 자유 입력('인투익스', '양준혁/코나아이', '안산 인테리어 실장', 현장 이름 '북서울꿈의숲')이라
   * ① 고객명이 기존 거래처명과 맞을 때 ② 아니면 연락처가 같은 이전 공사들이 한 거래처로 모일 때만 채우고,
   * 둘 다 아니면 불러온 이름을 안내만 한다 — 사람·최종 고객 이름이 거래처명으로 들어가지 않게.
   */
  fillPartnerFromLead(lead) {
    const inflow = (document.getElementById('modern-client')?.value || '').trim();
    const input = document.getElementById('modern-partner-name');
    const hint = document.getElementById('modern-partner-name-hint');
    if (inflow !== '거래처' || !input || (input.value || '').trim()) return;
    const name = String(lead?.name || '').trim();
    const rows = window.ITGlobalApp?.api?.getCurrentData?.() || this._projectRows || [];
    const found = (name && name !== '-' ? suggestPartnerFromText(name, rows) : '')
      || suggestPartnerFromPhone(lead?.phone, rows);
    if (found) {
      input.value = found;
      input.dispatchEvent(new Event('input', { bubbles: true }));
      this._partnerLeadHint = '불러온 현장의 거래처명으로 자동 입력. 다른 경우 직접 입력해주세요.';
    } else if (name && name !== '-') {
      this._partnerLeadHint = `불러온 현장 이름(${name})이 거래처 목록에 없습니다. 일을 맡긴 업체를 고르거나 입력하세요.`;
    } else {
      return;                                   // 이름·연락처 모두 단서 없음 → 기본 안내 그대로
    }
    if (hint) hint.textContent = this._partnerLeadHint;
  }

  /**
   * 다시 맡긴 곳 안내 (2026-11-28) — 방문 현장을 불러왔는데 같은 곳 앞선 공사가 있어 유입을 리드 플랫폼 대신
   * '거래처'로 넣었을 때 유입 칸 아래에 이유를 보여 주고, 다른 곳이면 플랫폼으로 되돌릴 수 있게 한다
   * (불러오면 유입 칸이 잠겨 직접 못 바꿈). info=null 이면 숨김.
   */
  renderRepeatNote(info) {
    let box = document.getElementById('modern-repeat-note');
    if (!info) {
      this._repeatInfo = null;
      if (box) { box.classList.add('d-none'); box.textContent = ''; }
      return;
    }
    this._repeatInfo = info;
    const select = document.getElementById('modern-client');
    if (!box) {
      // 유입·거래처명·사업자명 줄 아래 한 줄 전체 — 유입 칸(좁음) 안에 넣으면 여러 줄로 길게 접힘
      const anchor = select && (select.closest('.row') || select.parentElement);
      if (!anchor) return;
      box = document.createElement('div');
      box.id = 'modern-repeat-note';
      box.className = 'd-none mt-2 mb-3';
      box.setAttribute('role', 'status');
      box.style.cssText = 'padding: 0.55rem 0.75rem; background-color: #f1f5f9; border-radius: 0.375rem; font-size: var(--font-size-sm); color: #334155; line-height: 1.5;';
      anchor.insertAdjacentElement('afterend', box);
      box.addEventListener('click', (e) => {
        const btn = e.target.closest('[data-repeat-undo]');
        if (!btn) return;
        e.preventDefault();
        const to = btn.getAttribute('data-repeat-undo');
        const sel = document.getElementById('modern-client');
        if (!sel || !Array.from(sel.options).some((o) => o.value === to)) return;
        // 불러올 때 같은 곳 이름으로 채운 거래처명은 비움 — 다른 곳이라고 했으니
        const partnerEl = document.getElementById('modern-partner-name');
        if (partnerEl && (partnerEl.value || '').trim() === (this._repeatPartner || '')) {
          partnerEl.value = '';
          partnerEl.dispatchEvent(new Event('input', { bubbles: true }));
        }
        sel.value = to;
        sel.dispatchEvent(new Event('change', { bubbles: true }));
        // 온라인 유입으로 불러온 것과 같게 — 사업자명이 없으면 '사업자등록증 미수령' 체크 (onLinked 와 같은 규칙)
        const bizVal = (document.getElementById('modern-business-name')?.value || '').trim();
        const pending = document.getElementById('modern-business-name-pending');
        if (pending && !pending.checked && (!bizVal || bizVal === '-')) {
          pending.checked = true;
          pending.dispatchEvent(new Event('change', { bubbles: true }));
        }
        box.textContent = `유입을 ${withRo(to)} 되돌렸어요.`;
      });
    }
    const r = info.repeat;
    this._repeatPartner = r.partner;
    const when = r.date ? ` · ${r.date}` : '';
    const canUndo = info.platformInflow && select
      && Array.from(select.options).some((o) => o.value === info.platformInflow);
    box.textContent = '';
    const icon = document.createElement('i');
    icon.className = 'fas fa-redo-alt me-1';
    icon.setAttribute('aria-hidden', 'true');
    box.appendChild(icon);
    box.appendChild(document.createTextNode(
      `다시 맡긴 곳이라 유입을 '거래처'로 넣었어요 — ${r.partner} 앞선 공사 ${r.code}${when}. `
      + `문의는 ${withRo(info.platformInflow)} 들어왔어요.`));
    if (!canUndo) {
      // 글로벌은 거래처·소개·기타만 — 다른 곳이면 사업자를 바꿔야 되돌릴 수 있음(바꾸면 이 안내를 다시 그림)
      const company = (document.getElementById('modern-company')?.value || '').trim();
      if (company) {
        box.appendChild(document.createTextNode(
          ` '${info.platformInflow}' 유입은 ${company}에 넣을 수 없어서, 다른 곳이면 사업자를 바꾼 뒤 되돌리세요.`));
      }
    } else {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn btn-link btn-sm p-0 ms-1 align-baseline';
      btn.setAttribute('data-repeat-undo', info.platformInflow);
      btn.textContent = `다른 곳이면 ${withRo(info.platformInflow)} 되돌리기`;
      // 휴대폰은 누를 자리 44px (글자 버튼이라 23px 였음)
      if (window.matchMedia && window.matchMedia('(max-width: 767.98px)').matches) {
        btn.style.cssText = 'min-height: 44px; display: inline-flex; align-items: center;';
      }
      box.appendChild(btn);
    }
    box.classList.remove('d-none');
  }

  /** 거래처 유입이고 거래처명이 비어 있으면 사업자명으로 제안 (같은 곳 기존 이름 > 짧은 사업자명) */
  suggestPartnerName() {
    const inflow = (document.getElementById('modern-client')?.value || '').trim();
    const input = document.getElementById('modern-partner-name');
    if (inflow !== '거래처' || !input || (input.value || '').trim()) return;
    const biz = (document.getElementById('modern-business-name')?.value || '').trim();
    if (!isPartnerName(biz)) return;
    input.value = suggestPartnerForBiz(biz, this._projectRows) || shortPartnerName(biz);
    this.filterBusinessNamesByPartner();
  }

  /**
   * 사업자명 자동완성 목록 — 거래처 유입이고 거래처명이 있으면 그 거래처 공사에 쓰인 상호만
   * (거래처 자신 상호 먼저, 그다음 그 거래처를 통해 돈 낸 고객 상호). 해당 상호가 없는 새 거래처거나
   * 거래처명이 비면 전체 목록. 목록 밖 상호도 직접 입력 가능(datalist).
   */
  filterBusinessNamesByPartner() {
    const list = document.getElementById('modernBusinessNameList');
    if (!list) return;
    const inflow = (document.getElementById('modern-client')?.value || '').trim();
    const partner = (document.getElementById('modern-partner-name')?.value || '').trim();
    let names = this._allBusinessNames || [];
    if (inflow === '거래처' && isPartnerName(partner)) {
      const rows = window.ITGlobalApp?.api?.getCurrentData?.() || this._projectRows || [];
      const narrowed = businessNamesForPartner(partner, rows);
      if (narrowed.length) names = narrowed;
    }
    list.innerHTML = '';
    names.forEach((name) => {
      const option = document.createElement('option');
      option.value = name;
      list.appendChild(option);
    });
  }

  syncBusinessNameLock() {
    this.syncPartnerNameLock();
    this.filterBusinessNamesByPartner();
    const clientSelect = document.getElementById('modern-client');
    const bizInput = document.getElementById('modern-business-name');
    if (!clientSelect || !bizInput) return;

    const requiredMark = document.getElementById('modern-business-name-required');
    const pendingWrap = document.getElementById('modern-business-name-pending-wrap');
    const pendingCheck = document.getElementById('modern-business-name-pending');
    const inflow = (clientSelect.value || '').trim();
    const isPartner = inflow === '거래처';

    // 유입 미선택 → '-' 고정, 미수령 옵션 숨김
    if (!inflow) {
      if (pendingCheck) pendingCheck.checked = false;
      if (pendingWrap) pendingWrap.style.display = 'none';
      if (requiredMark) requiredMark.style.display = 'none';
      bizInput.value = '-';
      bizInput.readOnly = true;
      bizInput.style.backgroundColor = '#e9ecef';
      bizInput.style.cursor = 'not-allowed';
      bizInput.removeAttribute('list');
      bizInput.placeholder = '유입 구분 선택 후 입력';
      return;
    }

    // 유입 선택됨(거래처·온라인 모두) → '미수령' 체크박스 노출.
    // (2026-09-20 B: 온라인 유입도 사업자 고객이 많고 계산서 게이트상 등록증이 필수라
    //  미수령 추적을 허용. 미수령=등록증 대기(빈칸→첨부 시 OCR 자동채움), 해제=개인/불요('-').)
    if (pendingWrap) pendingWrap.style.display = '';
    const pending = !!(pendingCheck && pendingCheck.checked);

    if (pending) {
      // 미수령: 입력 잠금 + 비움 (등록 후 사업자등록증 첨부 → OCR 자동 채움)
      bizInput.value = '';
      bizInput.readOnly = true;
      bizInput.style.backgroundColor = '#e9ecef';
      bizInput.style.cursor = 'not-allowed';
      bizInput.removeAttribute('list');
      bizInput.placeholder = '사업자등록증 수령 후 첨부 시 자동 기재';
      if (requiredMark) requiredMark.style.display = 'none';
    } else if (isPartner) {
      // 거래처 수령: 편집 가능 + 필수 표시
      bizInput.readOnly = false;
      bizInput.style.backgroundColor = '';
      bizInput.style.cursor = '';
      bizInput.setAttribute('list', 'modernBusinessNameList');
      bizInput.placeholder = '사업자등록증 상호 (필수)';
      if (bizInput.value === '-') bizInput.value = '';
      if (requiredMark) requiredMark.style.display = '';
    } else {
      // 온라인 + 미수령 해제 = 개인/등록증 불요 → '-' 고정 (직접입력은 거래처만)
      if (requiredMark) requiredMark.style.display = 'none';
      bizInput.value = '-';
      bizInput.readOnly = true;
      bizInput.style.backgroundColor = '#e9ecef';
      bizInput.style.cursor = 'not-allowed';
      bizInput.removeAttribute('list');
      bizInput.placeholder = '';
    }
  }

  /**
   * 시트 D열의 데이터 유효성 검사 값으로 유입 구분 드롭다운 갱신.
   * 실패 시 기존 프로젝트 D열 유니크 값(=extractOptionsFromProjectData 산출값)이 유지됨.
   */
  async refreshInflowOptions() {
    try {
      console.log('[INFLOW] fetch /api/inflow-options 시작');
      const res = await fetch('/api/inflow-options', { credentials: 'same-origin' });
      console.log(`[INFLOW] response status: ${res.status}`);
      if (!res.ok) {
        const errText = await res.text().catch(() => '');
        console.warn(`[INFLOW] fetch 실패 (${res.status})`, errText);
        return;
      }
      const json = await res.json();
      console.log('[INFLOW] response body:', json);
      const options = Array.isArray(json.options) ? json.options.filter(Boolean) : [];
      if (!options.length) {
        console.warn('[INFLOW] options 배열이 비어있음 - 시트 D열 dataValidation 확인 필요');
        return;
      }

      const clientSelect = document.getElementById('modern-client');
      if (!clientSelect || clientSelect.tagName !== 'SELECT') return;

      // 마스터 목록 저장 후 사업자별 필터 적용 (선택값 복원은 필터가 처리)
      this.inflowMasterOptions = options.slice();
      this.applyInflowCompanyFilter();
      logger.debug(`[ModernProjectModal] 유입 구분 옵션 갱신: ${options.length}개`);
    } catch (err) {
      logger.warn('[ModernProjectModal] 유입 구분 옵션 갱신 예외:', err);
    }
  }

  /**
   * 사용자 관리에서 비활성/퇴사 처리된 담당자를 담당자 드롭다운에서 제외.
   * 목록은 기존 프로젝트 데이터 기준이라 사용자 상태를 못 반영하므로, DB에서 별도 조회해 거른다.
   */
  async refreshInactiveOwners() {
    try {
      const res = await fetch('/api/inactive-managers', { credentials: 'same-origin' });
      if (!res.ok) return;
      const json = await res.json();
      const list = Array.isArray(json.inactive_managers) ? json.inactive_managers : [];
      this.inactiveOwnerSet = new Set(
        list.map((u) => (u.name || '').trim()).filter(Boolean),
      );

      // 이미 그려진 담당자 드롭다운에서 비활성/퇴사 인원 옵션 제거
      const ownerSelect = document.getElementById('modern-owner');
      if (ownerSelect) {
        const current = ownerSelect.value;
        Array.from(ownerSelect.options).forEach((opt) => {
          if (opt.value && this.inactiveOwnerSet.has(opt.value)) opt.remove();
        });
        // 현재 선택값이 제외 대상이었으면 초기화
        if (current && this.inactiveOwnerSet.has(current)) ownerSelect.value = '';
      }
      logger.debug(`[ModernProjectModal] 비활성/퇴사 담당자 제외: ${this.inactiveOwnerSet.size}명`);
    } catch (err) {
      logger.warn('[ModernProjectModal] 비활성/퇴사 담당자 목록 로드 예외:', err);
    }
  }

  /**
   * 사업자 선택에 따라 유입 구분 드롭다운 옵션을 제한.
   * - 글로벌 / 플렌트: 거래처·소개·기타만
   * - 글로벌그룹: 소개·온라인 제외한 나머지 전부 (거래처는 2026-11-28 부터 허용)
   * - 미선택: 마스터 전체
   * 매번 마스터 목록(this.inflowMasterOptions)에서 재구성하므로 사업자를 바꿔도 원복됨.
   */
  applyInflowCompanyFilter(notifyOnDrop = false) {
    const clientSelect = document.getElementById('modern-client');
    if (!clientSelect || clientSelect.tagName !== 'SELECT') return;
    const master = Array.isArray(this.inflowMasterOptions) ? this.inflowMasterOptions : [];
    if (!master.length) return;

    const company = (document.getElementById('modern-company')?.value || '').trim();
    const allowed = this._allowedInflowOptions(company, master);
    const currentValue = clientSelect.value;

    // 첫 옵션(placeholder "선택")만 유지하고 재구성
    while (clientSelect.children.length > 1) {
      clientSelect.removeChild(clientSelect.lastChild);
    }
    allowed.forEach((v) => {
      const opt = document.createElement('option');
      opt.value = v;
      opt.textContent = v;
      clientSelect.appendChild(opt);
    });

    // 이전 선택값이 허용 목록에 남아있으면 복원, 아니면 미선택으로 리셋
    let dropped = '';
    if (currentValue && allowed.includes(currentValue)) {
      clientSelect.value = currentValue;
    } else {
      if (currentValue) dropped = currentValue;
      clientSelect.value = '';
    }
    // 사업자명 잠금 상태 재동기화 (거래처 여부 변동 반영)
    this.syncBusinessNameLock();
    // 다시 맡긴 곳 안내가 떠 있으면 바뀐 사업자 기준으로 되돌리기 버튼을 다시 그림
    if (this._repeatInfo && getLinkedLead() && clientSelect.value === '거래처') this.renderRepeatNote(this._repeatInfo);

    // 사업자를 바꿔서 기존 유입구분이 무효가 됐을 때만 처리 (초기 옵션 로딩 땐 조용히).
    if (notifyOnDrop && dropped) {
      if (getLinkedLead()) {
        // 불러온 현장이 바뀐 사업자와 안 맞음 → 유입구분만 비우면 다른 값으로 재선택돼
        // 거래처 현장이 글로벌그룹에 등록되는 허점이 생김. 현장 연결 자체를 해제한다.
        clearLinkedLead();
        this.showAlert(
          `${company}에는 이 현장(유입구분: ${dropped})을 지정할 수 없어 현장 연결을 해제했습니다. 사업자를 확인하세요.`,
          'warning',
        );
      } else {
        // 리드 없이 수동으로 고른 유입구분이면 그 값만 초기화.
        this.showAlert(
          `선택한 사업자(${company})에서는 유입구분 '${dropped}'을(를) 쓸 수 없어 초기화했습니다. 유입구분을 다시 선택하세요.`,
          'warning',
        );
      }
    }
  }

  /**
   * 사업자별 허용 유입 구분 목록 산출.
   * @param {string} company 사업자 (글로벌 / 글로벌그룹 / 플렌트)
   * @param {string[]} master 시트 D열 마스터 옵션
   * @returns {string[]}
   */
  _allowedInflowOptions(company, master) {
    // 사업자 표기 흔들림(플렌트/플랜트) 흡수
    const GLOBAL_OR_PLANT = new Set(['글로벌', '플렌트', '플랜트']);
    if (GLOBAL_OR_PLANT.has(company)) {
      const whitelist = new Set(['거래처', '소개', '기타']);
      return master.filter((v) => whitelist.has(v));
    }
    if (company === '글로벌그룹') {
      // '거래처'는 2026-11-28 부터 허용(부장님) — 기계설비 등록이 그룹이라 관공서 공사는 거래처가 넘겨줘도
      //   그룹으로 계약하고, 다시 맡긴 곳은 유입 '거래처'(인센티브 2회 이상 거래 기준)
      const blacklist = new Set(['소개', '온라인']);
      return master.filter((v) => !blacklist.has(v));
    }
    return master.slice();
  }

  /**
   * 프로젝트 데이터에서 옵션 추출 (필터와 동일한 로직)
   */
  extractOptionsFromProjectData(projectData) {
    // 담당자 목록 추출 (필터와 동일)
    const owners = [...new Set(
      projectData
        .map(item => (item['담당자'] || '').trim())
        .filter(owner => owner)
    )].sort();

    // 사업자 목록 추출 (필터와 동일)
    const companies = [...new Set(
      projectData
        .map(item => (item['사업자'] || '').trim())
        .filter(company => company)
    )].sort();

    // 유입 구분 초기값 = 기존 프로젝트 D열 유니크 값 (서버 fetch 전 fallback)
    // 실제 마스터 목록은 /projects/api/inflow-options 로 시트 validation을 조회해 덮어씀
    const clients = [...new Set(
      projectData
        .map(item => (item['유입 구분'] || '').trim())
        .filter(client => client)
    )].sort((a, b) => a.localeCompare(b, 'ko'));

    // 사업자명 목록 추출 (E열, 신규). 나눠 내는 공사의 '최영희 / 기종원' 모음은 상호가 아니라 뺌 (2026-10-28)
    const businessNames = [...new Set(
      projectData
        .map(item => (item['사업자명'] || '').trim())
        .filter(name => name && !isSplitBizValue(name))
    )].sort((a, b) => a.localeCompare(b, 'ko'));

    // 거래처명 목록 — 실제 이름만 (온라인·전화 등 분류값 제외). 같은 곳 제안용으로 공사 목록도 보관
    const partnerNames = [...new Set(
      projectData
        .map(item => (item['거래처명'] || '').trim())
        .filter(name => isPartnerName(name))
    )].sort((a, b) => a.localeCompare(b, 'ko'));
    this._projectRows = projectData;

    return { owners, companies, clients, businessNames, partnerNames };
  }

  /**
   * 드롭다운 로딩 상태 설정
   */
  setDropdownsLoading(isLoading) {
    const ownerSelect = document.getElementById('modern-owner');
    const companySelect = document.getElementById('modern-company');
    const clientInput = document.getElementById('modern-client');  // 이제 select
    const businessNameInput = document.getElementById('modern-business-name');

    if (isLoading) {
      // 로딩 중 - 비활성화 및 로딩 메시지
      if (ownerSelect) {
        ownerSelect.disabled = true;
        ownerSelect.innerHTML = '<option value="">로딩 중...</option>';
      }
      if (companySelect) {
        companySelect.disabled = true;
      }
      if (clientInput) {
        clientInput.disabled = true;
        // select는 placeholder 없음, 첫 옵션 텍스트 변경으로 안내
        if (clientInput.tagName === 'SELECT' && clientInput.children[0]) {
          clientInput.children[0].textContent = '로딩 중...';
        } else {
          clientInput.placeholder = '로딩 중...';
        }
      }
      if (businessNameInput) {
        businessNameInput.disabled = true;
        businessNameInput.placeholder = '로딩 중...';
      }
    } else {
      // 로딩 완료 - 활성화
      if (ownerSelect) {
        ownerSelect.disabled = false;
      }
      if (companySelect) {
        companySelect.disabled = false;
      }
      if (clientInput) {
        clientInput.disabled = false;
        if (clientInput.tagName === 'SELECT' && clientInput.children[0]) {
          clientInput.children[0].textContent = '선택';
        } else {
          clientInput.placeholder = '거래처 입력';
        }
      }
      if (businessNameInput) {
        businessNameInput.disabled = false;
        businessNameInput.placeholder = '사업자등록증 상호';
      }
    }
  }

  /**
   * 드롭다운 채우기 (담당자, 사업자, 거래처)
   */
  populateDropdowns(data) {
    console.log('[DEBUG] populateDropdowns 시작');

    // 사업자 목록
    const companies = data.options?.companies || data.companies || [];
    console.log('[DEBUG] 사업자 수:', companies.length);

    const companySelect = document.getElementById('modern-company');
    if (companySelect) {
      companySelect.disabled = false;
      companySelect.innerHTML = '<option value="">사업자 선택</option>';
      companies.forEach(company => {
        const option = document.createElement('option');
        option.value = company;
        option.textContent = company;
        companySelect.appendChild(option);
      });

      // innerHTML 변경 후 이벤트 리스너 재바인딩
      companySelect.removeEventListener('change', this._companyChangeHandler);
      this._companyChangeHandler = () => {
        console.log('[DEBUG] 사업자 변경됨:', companySelect.value);
        this.updateCodePreview();
        // 사업자별 유입 구분 옵션 필터 재적용 (기존 선택이 무효화되면 경고)
        this.applyInflowCompanyFilter(true);
      };
      companySelect.addEventListener('change', this._companyChangeHandler);
      console.log('[DEBUG] 사업자 이벤트 리스너 연결됨');
    } else {
      console.error('[DEBUG] modern-company 엘리먼트를 찾을 수 없음');
    }

    // 담당자 목록 (제외할 인원 필터링)
    // - isNonSales: 서버 직원 명단(staffDirectory)의 비영업·퇴사 인원 (2026-10-28 3차 — 예전 하드코딩)
    // - inactiveOwnerSet: 사용자 관리에서 비활성/퇴사 처리된 인원 (DB, refreshInactiveOwners로 로드)
    const inactiveSet = this.inactiveOwnerSet || new Set();
    const owners = data.options?.owners || data.owners || [];
    const filteredOwners = owners.filter(owner => !isNonSales(owner) && !inactiveSet.has(owner));
    console.log('[DEBUG] 담당자 수:', filteredOwners.length);

    const ownerSelect = document.getElementById('modern-owner');
    if (ownerSelect) {
      ownerSelect.disabled = false;
      ownerSelect.innerHTML = '<option value="">담당자 선택</option>';
      filteredOwners.forEach(owner => {
        const option = document.createElement('option');
        option.value = owner;
        option.textContent = owner;
        ownerSelect.appendChild(option);
      });

      // 2026-07-08 편의: 로그인한 사용자 본인으로 담당자 기본 선택.
      // 매니저는 대부분 자기 프로젝트를 등록하니 수동 클릭 한 번을 줄임.
      // 수동 수정은 그대로 가능. 시트 담당자 목록에 없거나 excludedOwners에 있으면 미선택.
      const currentUserName = (window.userDisplayName || '').trim();
      if (currentUserName && filteredOwners.includes(currentUserName)) {
        ownerSelect.value = currentUserName;
      }

      // innerHTML 변경 후 이벤트 리스너 재바인딩
      ownerSelect.removeEventListener('change', this._ownerChangeHandler);
      this._ownerChangeHandler = () => {
        console.log('[DEBUG] 담당자 변경됨:', ownerSelect.value);
        this.updateCodePreview();
      };
      ownerSelect.addEventListener('change', this._ownerChangeHandler);
      console.log('[DEBUG] 담당자 이벤트 리스너 연결됨');
    } else {
      console.error('[DEBUG] modern-owner 엘리먼트를 찾을 수 없음');
    }

    // 거래처 (D열, 유입채널) - select 드롭다운
    const clients = data.options?.clients || data.clients || [];
    const clientSelect = document.getElementById('modern-client');
    if (clientSelect && clientSelect.tagName === 'SELECT') {
      // 마스터 목록 저장(사업자별 필터 원본). 시트 validation fetch 성공 시 refreshInflowOptions가 덮어씀.
      this.inflowMasterOptions = clients.slice();
      this.applyInflowCompanyFilter();
    }

    // 사업자명 (E열, 신규) - datalist 자동완성
    const businessNames = data.options?.businessNames || data.businessNames || [];
    // 전체 목록은 보관 — 거래처 유입이면 filterBusinessNamesByPartner 가 그 거래처 상호로 좁힘
    this._allBusinessNames = businessNames;
    this.filterBusinessNamesByPartner();

    // 거래처명 - datalist 자동완성 (실제 이름만)
    const partnerNames = data.options?.partnerNames || data.partnerNames || [];
    const partnerNameList = document.getElementById('modernPartnerNameList');
    if (partnerNameList) {
      partnerNameList.innerHTML = '';
      partnerNames.forEach(name => {
        const option = document.createElement('option');
        option.value = name;
        partnerNameList.appendChild(option);
      });
    }
  }

  /**
   * 페이지 로드 시 프리페치 (더 이상 필요 없음 - 프로젝트 데이터 재사용)
   *
   * 변경 사항: API 호출 제거, 호환성 유지를 위해 빈 함수로 유지
   */
  async prefetchOptions() {
    // 프로젝트 데이터에서 직접 추출하므로 프리페치 불필요
    logger.debug('[ModernProjectModal] prefetchOptions 호출됨 (프로젝트 데이터 재사용으로 인해 불필요)');
  }

  /**
   * 프로젝트 코드 미리보기 업데이트
   */
  updateCodePreview() {
    console.log('[DEBUG] updateCodePreview 호출됨');
    const company = document.getElementById('modern-company')?.value;
    const owner = document.getElementById('modern-owner')?.value;
    const codeElement = document.getElementById('modern-generated-code');

    console.log('[DEBUG] 현재 값:', { company, owner, codeElement: !!codeElement });

    if (!codeElement) {
      console.error('[DEBUG] modern-generated-code 엘리먼트를 찾을 수 없음');
      return;
    }

    console.log('[DEBUG] previewCode 호출 시작');
    this.codeGenerator.previewCode(company, owner, (code, error) => {
      console.log('[DEBUG] previewCode 콜백:', { code, error });
      if (code === 'loading') {
        codeElement.innerHTML = '<span class="spinner-border spinner-border-sm text-warning me-2" role="status" aria-hidden="true"></span>코드 생성 중...';
        codeElement.className = 'generated-code loading';
        codeElement.style.fontFamily = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
        codeElement.style.letterSpacing = 'normal';
      } else if (error) {
        codeElement.textContent = error;
        codeElement.className = 'generated-code error';
        codeElement.style.fontFamily = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
        codeElement.style.letterSpacing = 'normal';
      } else {
        codeElement.textContent = code;
        codeElement.className = 'generated-code success';
        // 시스템 폰트 사용 (가독성 개선)
        codeElement.style.fontFamily = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
        codeElement.style.letterSpacing = 'normal';
        codeElement.style.fontWeight = '700';
      }
    });
  }

  /**
   * 금액 입력 처리 (콤마 포맷팅)
   */
  handleAmountInput(event) {
    let value = event.target.value.replace(/[^0-9]/g, ''); // 숫자만 추출

    if (value) {
      // 콤마 추가
      const formatted = parseInt(value).toLocaleString('ko-KR');
      event.target.value = formatted;

      // hidden input에 숫자값 저장
      const hiddenInput = document.getElementById('modern-total-amount');
      if (hiddenInput) {
        hiddenInput.value = value;
      }
    } else {
      const hiddenInput = document.getElementById('modern-total-amount');
      if (hiddenInput) {
        hiddenInput.value = '0';
      }
    }

    // 총액2 실시간 업데이트
    this.updateAmount();
  }

  /**
   * 금액 업데이트
   */
  updateAmount() {
    const hiddenInput = document.getElementById('modern-total-amount');
    const vatCheckbox = document.getElementById('modern-vat-included');
    const displayElement = document.getElementById('modern-display-amount');
    const koreanElement = document.getElementById('modern-amount-korean');

    if (!hiddenInput || !displayElement) return;

    const amount = parseFloat(hiddenInput.value) || 0;
    const includeVAT = vatCheckbox?.checked || false;

    // 토글 라벨 명확화 (매니저 혼동 방지 2026-09-20): 켜짐=부가세 별도(총액1에 부가세를
    //   더해 총액2), 꺼짐=부가세 없음(총액2=총액1). 계산·저장(부가세 TRUE/FALSE)은 동일,
    //   표기만 상태에 맞게 바꿈.
    const vatLabel = document.querySelector('label[for="modern-vat-included"]');
    if (vatLabel) vatLabel.textContent = includeVAT ? '부가세 별도' : '부가세 없음';

    const result = AmountCalculator.formatAmountDisplay(amount, includeVAT);

    displayElement.textContent = result.formatted;
    if (koreanElement) {
      koreanElement.textContent = result.korean;
    }
  }

  /**
   * 빠른 금액 추가
   */
  addQuickAmount(amount) {
    const hiddenInput = document.getElementById('modern-total-amount');
    const displayInput = document.getElementById('modern-total-amount-display');

    if (!hiddenInput || !displayInput) return;

    const current = parseFloat(hiddenInput.value) || 0;
    const newAmount = current + amount;

    hiddenInput.value = newAmount;
    displayInput.value = newAmount.toLocaleString('ko-KR');

    this.updateAmount();
  }

  /**
   * 금액 초기화
   */
  resetAmount() {
    const hiddenInput = document.getElementById('modern-total-amount');
    const displayInput = document.getElementById('modern-total-amount-display');

    if (hiddenInput) hiddenInput.value = '0';
    if (displayInput) displayInput.value = '';

    this.updateAmount();
  }

  /**
   * 체크박스 제한 처리 (범용)
   * @param {Event} event - 체크박스 change 이벤트
   * @param {string} selector - 체크박스 셀렉터
   * @param {string} errorId - 에러 메시지 요소 ID
   * @param {number} maxLimit - 최대 선택 개수 (기본값: 2)
   * @param {string} hiddenInputId - hidden input ID (선택 사항)
   */
  handleCheckboxLimit(event, selector, errorId, maxLimit = 2, hiddenInputId = null) {
    const checkboxes = this.modalElement.querySelectorAll(selector);
    const checkedBoxes = Array.from(checkboxes).filter(cb => cb.checked);
    const errorElement = document.getElementById(errorId);

    // 최대 개수 제한
    if (checkedBoxes.length > maxLimit) {
      event.target.checked = false;
      if (errorElement) {
        errorElement.classList.remove('d-none');
        setTimeout(() => {
          errorElement.classList.add('d-none');
        }, 3000);
      }
    } else {
      if (errorElement) {
        errorElement.classList.add('d-none');
      }
    }

    // hidden input이 있으면 선택된 값을 콤마로 구분하여 저장
    if (hiddenInputId) {
      const hiddenInput = document.getElementById(hiddenInputId);
      if (hiddenInput) {
        const values = checkedBoxes.map(cb => cb.value);
        hiddenInput.value = values.join(', ');
      }
    }
  }

  /**
   * 시공자 hidden input 업데이트 (일반 체크박스 + 기타 입력값 포함)
   */
  updateConstructorHiddenInput() {
    const checkboxes = this.modalElement.querySelectorAll('.modern-constructor-checkbox');
    const checkedBoxes = Array.from(checkboxes).filter(cb => cb.checked);
    const hiddenInput = document.getElementById('modern-constructor');

    // 일반 체크박스 값 수집
    const values = checkedBoxes.map(cb => cb.value);

    // 기타 체크박스가 체크되어 있고 입력값이 있으면 추가
    const otherCheck = document.getElementById('modern-constructor-other-check');
    const otherInput = document.getElementById('modern-constructor-other-input');

    if (otherCheck && otherCheck.checked && otherInput && otherInput.value.trim()) {
      values.push(otherInput.value.trim());
    }

    // hidden input 업데이트
    if (hiddenInput) {
      hiddenInput.value = values.join(', ');
    }
  }

  /**
   * 이메일 검증
   */
  validateEmail() {
    const emailInput = document.getElementById('modern-manager-email');
    const errorElement = document.getElementById('modern-email-error');

    if (!emailInput || !errorElement) return;

    const email = emailInput.value.trim();

    // 빈 값이거나 "확인 불가"인 경우는 검증하지 않음
    if (!email || email === '확인 불가') {
      this.hideEmailError();
      return;
    }

    // 이메일 정규식
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

    if (!emailRegex.test(email)) {
      errorElement.classList.remove('d-none');
      return false;
    } else {
      this.hideEmailError();
      return true;
    }
  }

  hideEmailError() {
    const errorElement = document.getElementById('modern-email-error');
    if (errorElement) {
      errorElement.classList.add('d-none');
    }
  }

  /**
   * 주소 검증 (도로명/지번)
   */
  validateAddress() {
    const addressInput = document.getElementById('modern-address');
    const infoElement = document.getElementById('modern-address-info');
    if (!addressInput) return;

    const address = addressInput.value.trim();
    if (!address) {
      if (infoElement) infoElement.classList.add('d-none');
      return;
    }

    // 지번 경고는 제거됨 (2026-09-03) — 지번/도로명 최종 변환은 아래 '변환 주소'가 담당.
    // 도로명 키워드가 있으면 불필요한 공백만 정리하고 안내 표시.
    const hasDoro = ['로', '길', '대로'].some(keyword => address.includes(keyword));
    if (hasDoro) {
      addressInput.value = address.replace(/\s+/g, ' ');
      if (infoElement) infoElement.classList.remove('d-none');
    } else if (infoElement) {
      infoElement.classList.add('d-none');
    }
  }

  /**
   * 현장 주소 서버 정규화 미리보기 (2026-09-03).
   * 수동 입력(편집 가능)일 때만, blur 시 방문 등록과 동일한 address_resolver 규칙을 서버에서 적용해
   * 하단 '변환 주소' 필드에 결과를 보여준다(원본 입력은 그대로 유지). 저장값은 이 변환 주소.
   * 불러오기로 채워진 readonly 주소는 이미 정규화됨 → 미리보기 skip.
   */
  async normalizeAddressViaServer() {
    const el = document.getElementById('modern-address');
    const out = document.getElementById('modern-address-normalized');
    const note = document.getElementById('modern-address-normalized-note');
    if (!el || el.readOnly || !out) return;    // 수동 입력(편집 가능)일 때만
    const raw = el.value.trim();
    if (!raw) {
      out.value = '';
      this._normAddr = null;
      if (note) note.classList.add('d-none');
      return;
    }
    if (raw.length < 4) return;
    if (this._normAddr && this._normAddr.raw === raw) {  // 이미 변환됨 → 필드만 반영, 재요청 방지
      out.value = this._normAddr.saved;
      return;
    }
    try {
      const r = await this._resolveAddress(raw);   // {saved, kind, changed, regionChanged}
      if (el.value.trim() !== raw) return;         // 대기 중 값 바뀌면 무시
      out.value = r.saved;
      if (note) {
        if (r.regionChanged) {
          // 입력 대비 시/구가 바뀜 → 여러 도시 공유 도로명 오매칭 위험 (silent override 금지)
          note.className = 'form-text text-danger';
          note.innerHTML = '<i class="fas fa-triangle-exclamation me-1"></i>⚠️ 시·구가 바뀌었습니다 — 오매칭 의심, 주소를 꼭 확인하세요';
        } else if (r.kind === 'normalized') {
          note.className = 'form-text text-success';
          note.innerHTML = '<i class="fas fa-check-circle me-1"></i>파싱 규칙 적용됨 (이 값으로 저장)';
        } else if (r.kind === 'estimated') {
          note.className = 'form-text text-warning';
          note.innerHTML = '<i class="fas fa-wand-magic-sparkles me-1"></i>[추정] 지번→도로명 변환 (재확인 권장 · 이 값으로 저장)';
        } else if (r.kind === 'same') {
          note.className = 'form-text text-muted';
          note.textContent = '정규화 확인됨 (이 값으로 저장)';
        } else {
          note.className = 'form-text text-warning';
          note.innerHTML = '<i class="fas fa-exclamation-triangle me-1"></i>변환 불가 — 입력값 그대로 저장';
        }
        note.classList.remove('d-none');
      }
    } catch (err) {
      logger.warn('[ModernProjectModal] 주소 정규화 예외:', err);
    }
  }

  /**
   * 불러온 리드 주소를 '변환 주소' 칸에도 표시 (2026-11-06).
   * 리드 주소는 방문 등록 때 이미 변환돼 그대로 저장하는데(resolveSaveAddress), '저장되는 값' 칸이
   * 비어 있으면 변환이 안 된 것처럼 보였다. 주소가 비면(연결 해제) 칸도 비운다.
   */
  showLoadedAddressAsSaved() {
    const el = document.getElementById('modern-address');
    const out = document.getElementById('modern-address-normalized');
    const note = document.getElementById('modern-address-normalized-note');
    if (!el || !out) return;
    const v = (el.value || '').trim();
    out.value = v;
    this._normAddr = v ? { raw: v, saved: v } : null;
    if (note) {
      note.className = v ? 'form-text text-muted' : 'form-text text-muted d-none';
      note.textContent = v ? '불러온 현장 주소 그대로 저장 (방문 등록 때 이미 변환됨)' : '';
    }
  }

  /**
   * 서버 주소 정규화 코어. 캐시(this._normAddr={raw,saved}) 갱신 후 {saved,verified,changed} 반환.
   * verified 아니면 saved=raw(입력값 그대로).
   */
  async _resolveAddress(raw) {
    const res = await fetch('/api/resolve-address', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      credentials: 'same-origin',
      body: JSON.stringify({ address: raw }),
    });
    if (!res.ok) throw new Error(`resolve ${res.status}`);
    const j = await res.json();
    // 서버(공용 파이프라인)가 이미 저장값(normalized)·kind·region_changed 결정. 프론트는 그대로 사용.
    const ok = !!(j && j.success);
    const saved = (ok && j.normalized) ? j.normalized : raw;
    this._normAddr = { raw, saved };
    return {
      saved,
      kind: ok ? (j.kind || 'failed') : 'failed',
      changed: !!(ok && j.changed),
      regionChanged: !!(ok && j.region_changed),
    };
  }

  /**
   * submit 시 저장할 현장 주소(변환값) 확정.
   * 수동 입력이면 캐시 히트 시 재요청 없이, 아니면 재정규화(실패=raw). 불러오기(readonly)는 이미 정규화됨→그대로.
   */
  async resolveSaveAddress() {
    const el = document.getElementById('modern-address');
    const raw = (el?.value || '').trim();
    if (!raw || (el && el.readOnly)) return raw;
    if (this._normAddr && this._normAddr.raw === raw) return this._normAddr.saved;
    try {
      return (await this._resolveAddress(raw)).saved;
    } catch (_) {
      return raw;
    }
  }

  /**
   * 폴더 경로 입력 검증
   */
  validateFolderPath() {
    const input = document.getElementById('modern-document-path');
    if (!input) return;

    const value = input.value.trim();

    // 기존 에러 메시지 제거
    let errorDiv = document.getElementById('modern-folder-path-error');
    let successDiv = document.getElementById('modern-folder-path-success');

    if (errorDiv) errorDiv.remove();
    if (successDiv) successDiv.remove();

    // 입력값이 없으면 검증하지 않음
    if (!value) {
      input.style.borderColor = 'var(--gray-300)';
      return;
    }

    // 1. 로컬 경로 감지 (C:\ through I:\)
    const localPathPattern = /^[C-I]:[\\\/]/i;
    if (localPathPattern.test(value)) {
      this.showFolderPathError(
        '로컬 경로는 사용할 수 없습니다. 탐색기에서 폴더 우클릭 → "추가 옵션 표시" → "링크를 클립보드로 복사"를 사용해주세요.',
        input
      );
      return;
    }

    // 2. Google Drive URL에서 폴더 ID 추출
    let folderId = null;

    // 형식 1: https://drive.google.com/drive/folders/{ID}
    const urlPattern1 = /drive\.google\.com\/drive\/(?:u\/\d+\/)?folders\/([a-zA-Z0-9_-]+)/;
    const urlMatch1 = value.match(urlPattern1);

    // 형식 2: https://drive.google.com/open?id={ID} (윈도우 탐색기 "링크를 클립보드로 복사")
    const urlPattern2 = /drive\.google\.com\/open\?id=([a-zA-Z0-9_-]+)/;
    const urlMatch2 = value.match(urlPattern2);

    if (urlMatch1) {
      folderId = urlMatch1[1];
    } else if (urlMatch2) {
      folderId = urlMatch2[1];
    }

    if (folderId) {
      // 폴더 ID로 자동 변경
      input.value = folderId;
      this.showFolderPathSuccess('폴더 ID가 자동으로 추출되었습니다.', input);
      return;
    }

    // 3. 이미 폴더 ID 형식인 경우 (20자 이상의 영숫자와 -_)
    const folderIdPattern = /^[a-zA-Z0-9_-]{20,}$/;
    if (folderIdPattern.test(value)) {
      input.style.borderColor = '#28a745';
      this.showFolderPathSuccess('올바른 폴더 ID 형식입니다.', input);
      return;
    }

    // 4. 기타 경우 — 잘못된 형식으로 명시적 에러 안내 (2026-07-14)
    //   지금까지는 조용히 skip 이라 매니저가 잘못 붙여넣은 채로 저장하는 사고 발생.
    this.showFolderPathError(
      'Google Drive 폴더 링크 or 폴더 ID가 아니에요. '
      + '탐색기에서 폴더 우클릭 → "추가 옵션 표시" → "링크를 클립보드로 복사" 를 붙여넣으세요.',
      input,
    );
  }

  /**
   * 폴더 경로 에러 메시지 표시
   */
  showFolderPathError(message, inputElement) {
    inputElement.style.borderColor = '#dc3545';

    const errorDiv = document.createElement('div');
    errorDiv.id = 'modern-folder-path-error';
    errorDiv.className = 'mt-2 p-2 rounded';
    errorDiv.style.cssText = 'background-color: #f8d7da; border-left: 4px solid #dc3545; font-size: 0.875rem;';
    errorDiv.innerHTML = `
      <div style="display: flex; align-items: flex-start; gap: 0.5rem;">
        <i class="fas fa-exclamation-triangle" style="color: #721c24; margin-top: 2px;"></i>
        <div style="color: #721c24;">${message}</div>
      </div>
    `;

    inputElement.parentElement.appendChild(errorDiv);
  }

  /**
   * 폴더 경로 성공 메시지 표시
   */
  showFolderPathSuccess(message, inputElement) {
    inputElement.style.borderColor = '#28a745';

    const successDiv = document.createElement('div');
    successDiv.id = 'modern-folder-path-success';
    successDiv.className = 'mt-2 p-2 rounded';
    successDiv.style.cssText = 'background-color: #d4edda; border-left: 4px solid #28a745; font-size: 0.875rem;';
    successDiv.innerHTML = `
      <div style="display: flex; align-items: flex-start; gap: 0.5rem;">
        <i class="fas fa-check-circle" style="color: #155724; margin-top: 2px;"></i>
        <div style="color: #155724;">${message}</div>
      </div>
    `;

    inputElement.parentElement.appendChild(successDiv);
  }

  /**
   * 서버 오류를 사용자 친화적 메시지로 변환
   */
  getUserFriendlyErrorMessage(error) {
    const errorMessage = error.message || '';
    const statusCode = error.statusCode;

    // 구글 시트 연동 오류
    if (errorMessage.includes('Google Sheets') || errorMessage.includes('GOOGLE_SHEET_ID')) {
      return '구글 시트 연동에 일시적인 문제가 있습니다. 잠시 후 다시 시도하거나 관리자에게 문의하세요.';
    }

    // 네트워크 오류
    if (errorMessage.includes('Failed to fetch') || errorMessage.includes('NetworkError') || errorMessage.includes('네트워크')) {
      return '네트워크 연결에 문제가 있습니다. 인터넷 연결을 확인해주세요.';
    }

    // HTTP 상태 코드별 처리
    if (statusCode === 400) {
      // 2026-07-08 필드명 표시 시도: 서버 응답에서 어느 필드가 문제인지 추출
      // 지원 형식:
      //   - "필드 'X'는 필수입니다"
      //   - "X 필드가 필요합니다"
      //   - error.fieldErrors = { field: '메시지' }
      if (error.fieldErrors && typeof error.fieldErrors === 'object') {
        const parts = Object.entries(error.fieldErrors).map(([f, m]) => `• ${f}: ${m}`);
        return `다음 항목을 확인해주세요:\n${parts.join('\n')}`;
      }
      const fieldMatch = errorMessage.match(/(?:필드\s*['"]?([^'"\s]+)['"]?|['"]?([^'"\s]+)['"]?\s*필드)/);
      if (fieldMatch) {
        const field = fieldMatch[1] || fieldMatch[2];
        return `'${field}' 필드를 확인해주세요.\n(서버 메시지: ${errorMessage.slice(0, 200)})`;
      }
      // 서버 메시지가 이해 가능한 한글이면 그대로 노출
      if (errorMessage && errorMessage.length < 200 && /[가-힣]/.test(errorMessage)) {
        return `입력 오류: ${errorMessage}`;
      }
      return '입력하신 정보에 문제가 있습니다. 모든 필드를 다시 확인해주세요.';
    }
    if (statusCode === 401 || statusCode === 403) {
      return '로그인이 필요하거나 권한이 없습니다.';
    }
    if (statusCode === 404) {
      return '요청하신 정보를 찾을 수 없습니다. 페이지를 새로고침해주세요.';
    }
    if (statusCode === 409) {
      return '이미 존재하는 프로젝트입니다. 프로젝트 코드를 확인해주세요.';
    }
    if (statusCode === 500) {
      return '서버에서 일시적인 문제가 발생했습니다. 잠시 후 다시 시도해주세요.';
    }
    if (statusCode === 502 || statusCode === 503 || statusCode === 504) {
      return '서버가 일시적으로 응답하지 않습니다. 잠시 후 다시 시도해주세요.';
    }

    // 기타 오류
    if (errorMessage.includes('timeout') || errorMessage.includes('시간 초과')) {
      return '요청 시간이 초과되었습니다. 네트워크 상태를 확인하고 다시 시도해주세요.';
    }

    // 기본 메시지 (원본 메시지가 사용자에게 이해 가능한 경우)
    if (errorMessage && errorMessage.length < 100 && !errorMessage.includes('Error') && !errorMessage.includes('Exception')) {
      return errorMessage;
    }

    // 최종 폴백
    return '프로젝트 등록 중 문제가 발생했습니다. 잠시 후 다시 시도하거나 관리자에게 문의하세요.';
  }

  /**
   * 제출 전 최종 유효성 검증
   */
  validateBeforeSubmit() {
    const errors = [];

    // 1. 프로젝트 코드 확인
    const codeElement = document.getElementById('modern-generated-code');
    const code = codeElement?.textContent.trim();
    if (!code || code === '사업자와 담당자를 선택하세요' || code.includes('코드 생성 중') || code.includes('선택하세요')) {
      errors.push('프로젝트 코드가 생성되지 않았습니다. 사업자와 담당자를 선택해주세요.');
    }

    // 2. 필수 필드 확인
    const company = document.getElementById('modern-company')?.value;
    const owner = document.getElementById('modern-owner')?.value;
    const client = document.getElementById('modern-client')?.value;
    const address = document.getElementById('modern-address')?.value;

    if (!company) errors.push('사업자를 선택해주세요.');
    if (!owner) errors.push('담당자를 선택해주세요.');
    // 칸 이름이 '유입 구분'인데 '거래처'라고 안내해 엉뚱한 칸을 찾게 했음(PC 점검 2차 11-16)
    if (!client || !client.trim()) errors.push('유입 구분을 골라 주세요. 방문 현장을 불러오거나 [수동 입력하기]를 체크하면 고를 수 있습니다.');
    if (!address || !address.trim()) errors.push('현장 주소를 입력해주세요.');

    // 2-1. 거래처 유입은 사업자명(사업자등록증 상호) 필수 — '미수령' 체크 시에만 예외 허용.
    //      미수령 건은 비워둔 채 등록 후, 사업자등록증 첨부 시 OCR 자동 채움 흐름으로 처리됨.
    if (client === '거래처') {
      const bizName = (document.getElementById('modern-business-name')?.value || '').trim();
      const bizPending = document.getElementById('modern-business-name-pending')?.checked;
      if (!bizPending && (!bizName || bizName === '-')) {
        errors.push('거래처 유입은 사업자명(사업자등록증 상호)이 필수입니다. 아직 못 받았다면 "사업자등록증 미수령"을 체크하세요.');
      }
      // 2-2. 거래처 유입은 거래처명(일을 맡긴 업체)도 필수 (2026-10-22)
      const partnerName = (document.getElementById('modern-partner-name')?.value || '').trim();
      if (!isPartnerName(partnerName)) {
        errors.push('거래처 유입은 거래처명이 필요합니다. 일을 맡긴 업체를 목록에서 고르거나 입력하세요.');
      }
    }

    // 3. 금액 검증
    const totalAmount = document.getElementById('modern-total-amount')?.value;
    if (!totalAmount || parseFloat(totalAmount) <= 0) {
      errors.push('총액1을 입력해 주세요.');
    }

    // 4. 공사 구분 최소 선택 확인
    const workCategories = this.modalElement.querySelectorAll('.modern-work-category-checkbox:checked');
    if (workCategories.length === 0) {
      errors.push('공사 구분을 최소 1개 이상 선택해주세요.');
    }

    // 5. 시공자 "기타" 체크 시 입력값 확인
    const constructorOtherCheck = document.getElementById('modern-constructor-other-check');
    const constructorOtherInput = document.getElementById('modern-constructor-other-input');
    if (constructorOtherCheck?.checked && (!constructorOtherInput?.value || !constructorOtherInput.value.trim())) {
      errors.push('시공자 "기타"를 선택한 경우 이름을 입력해주세요.');
    }

    // 6. 날짜 검증 (이미 있지만 재확인)
    const startDate = document.getElementById('modern-start-date')?.value;
    const endDate = document.getElementById('modern-end-date')?.value;
    if (startDate && endDate) {
      const dateValidation = FormValidator.validateDateRange(startDate, endDate);
      if (!dateValidation.isValid) {
        errors.push(dateValidation.message);
      }
    }

    // 6-1. 공정 분리 공사의 공정
    if (this.stages) errors.push(...this.stages.validate());

    // 7. 이메일 검증 (이미 있지만 재확인)
    const emailInput = document.getElementById('modern-manager-email');
    if (emailInput?.value && emailInput.value !== '-' && !this.validateEmail()) {
      errors.push('올바른 이메일 형식을 입력해주세요.');
    }

    return {
      isValid: errors.length === 0,
      errors: errors
    };
  }

  /**
   * 폼 데이터 fingerprint 계산 (Idempotency Key 용).
   * 서버 dedup hash 와 동일한 필드 (사업자|담당자|주소|시작일|총액) + 오늘 날짜.
   * 같은 데이터로 같은 날 재클릭 → 무조건 같은 key → 서버 idem 캐시 100% 히트.
   * crypto.subtle 없거나 실패 시 UUID 로 fallback (기존 동작 유지).
   */
  async _computeFormFingerprint() {
    try {
      const fd = new FormData(this.form);
      const biz = (fd.get('사업자') || '').toString().trim();
      const owner = (fd.get('담당자') || '').toString().trim();
      const addr = (fd.get('현장 주소') || '').toString().trim();
      const start = (fd.get('공사 시작') || '').toString().trim().slice(0, 10);
      const amount = (fd.get('총액 1') || '').toString().replace(/[,₩\s]/g, '');
      const today = new Date().toISOString().slice(0, 10);
      const raw = `${biz}|${owner}|${addr}|${start}|${amount}|${today}`;
      if (crypto?.subtle) {
        const buf = new TextEncoder().encode(raw);
        const hashBuf = await crypto.subtle.digest('SHA-256', buf);
        const hex = Array.from(new Uint8Array(hashBuf))
          .map(b => b.toString(16).padStart(2, '0'))
          .join('');
        return `fp-${hex.slice(0, 32)}`;
      }
    } catch (err) {
      logger.debug('[ModernProjectModal] fingerprint 계산 실패, UUID fallback:', err);
    }
    return (typeof crypto !== 'undefined' && crypto.randomUUID)
      ? crypto.randomUUID()
      : `idem-${Date.now()}-${Math.random().toString(36).slice(2)}`;
  }

  /**
   * 프로젝트 제출 (재시도 로직 포함)
   */
  async submitProject(retryCount = 0) {
    const maxRetries = 2; // 최대 2회 재시도
    const submitBtn = document.getElementById('modern-submit-new-project');
    const submitLoading = document.getElementById('modern-submit-loading');
    let willRetry = false; // 재시도 예정 플래그
    let didSucceed = false; // 성공 플래그 — finally 에서 버튼 원복 스킵 판단

    // 2026-07-08 재진입 방지: 최초 제출(retryCount=0)에서 이미 submit 진행 중이면 skip.
    // 폼 더블 클릭·엔터 연타로 인한 신규 프로젝트 중복 등록 방지.
    // 내부 재시도(retryCount > 0)는 예외 — 진행 중인 submit 자체가 재호출한 것.
    if (retryCount === 0) {
      if (this._submitInProgress) {
        logger.debug('[ModernProjectModal] submitProject 재진입 감지 - 스킵');
        return;
      }
      this._submitInProgress = true;
      // 2026-07-10 Idempotency Key — 폼 데이터 fingerprint 기반.
      //   기존: crypto.randomUUID() → 재클릭마다 새 key → 서버 idem 캐시 miss → 중복 등록 발생.
      //     실제 관측 (G3852/G3853, R3854/R3855): 서버 응답 후 프론트 상태 리셋되면서
      //     매니저 재클릭 시 새 UUID 발급 → 두 요청 페이로드는 100% 같은데 서버 idem miss.
      //   개선: 서버 dedup hash 와 동일 필드로 프론트 fingerprint 생성.
      //     같은 데이터면 무조건 같은 key → 서버 idem 캐시가 100% 히트 (Redis 정상시).
      //   날짜 접미로 다른 날 같은 데이터 재등록은 정상 허용.
      this._currentIdempotencyKey = await this._computeFormFingerprint();
    }

    // 0. 최초 제출 시에만 최종 유효성 검증 수행
    if (retryCount === 0) {
      const validation = this.validateBeforeSubmit();
      if (!validation.isValid) {
        // 검증 실패: 모든 오류를 하나의 메시지로 표시
        const errorMessage = validation.errors.join('\n• ');
        this.showAlert(`다음 항목을 확인해 주세요.\n\n• ${errorMessage}`, 'danger');
        this._submitInProgress = false;  // 검증 실패도 클리어
        this.focusFirstInvalidField();
        return;
      }
      // 리드 없이 등록하는데 대조된 방문 리드를 그냥 두었으면 한 번 더 확인 (2026-11-06)
      if (!(await this.confirmLeadMatchBeforeSubmit())) {
        this._submitInProgress = false;
        return;
      }
      // 7일보다 지난 날짜면 한 번 더 확인 (11-30 부장님 — 전년도 클릭 실수)
      if (!this.confirmPastDates()) {
        this._submitInProgress = false;
        return;
      }
    }

    // 1. 버튼을 "추가 중..." 상태로 변경
    const originalButtonText = submitBtn ? submitBtn.innerHTML : '';
    if (submitBtn) {
      submitBtn.disabled = true;
      if (retryCount > 0) {
        submitBtn.innerHTML = `<i class="fas fa-circle-notch fa-spin me-1"></i>재시도 중... (${retryCount}/${maxRetries})`;
      } else {
        submitBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>추가 중...';
      }
    }
    if (submitLoading) submitLoading.classList.remove('d-none');

    try {
      // 2. 폼 데이터 수집
      const formData = new FormData(this.form);
      const projectData = {};

      for (let [key, value] of formData.entries()) {
        projectData[key] = value;
      }

      // 현장 주소 → 변환 주소(파싱 규칙 적용값)로 저장.
      //   수동 입력: 서버 정규화값(캐시 히트면 재요청 없음, 미스면 재정규화, 실패=입력값).
      //   불러오기(readonly): 이미 정규화됨 → 입력값 그대로.
      const _saveAddr = await this.resolveSaveAddress();
      if (_saveAddr) projectData['현장 주소'] = _saveAddr;

      // 프로젝트 코드 추가
      const codeElement = document.getElementById('modern-generated-code');
      const code = codeElement?.textContent.trim();
      if (code && code !== '사업자와 담당자를 선택하세요') {
        projectData['프로젝트 코드'] = code;
      }

      // VAT 포함 여부 (백엔드 호환: boolean → "TRUE"/"FALSE" 문자열)
      // 필드명: '부가세' (google_sheets.py column_mapping의 R열과 일치)
      const vatCheckbox = document.getElementById('modern-vat-included');
      projectData['부가세'] = vatCheckbox?.checked ? 'TRUE' : 'FALSE';

      // 공사 구분 (hidden input에서 가져오기)
      const workCategoryHidden = document.getElementById('modern-work-category');
      if (workCategoryHidden && workCategoryHidden.value) {
        projectData['공사 구분'] = workCategoryHidden.value;
      }

      // 기계 분류 처리
      const selectedMachineCategories = [];
      this.modalElement.querySelectorAll('.modern-machine-category-checkbox:checked').forEach(cb => {
        selectedMachineCategories.push(cb.value);
      });
      if (selectedMachineCategories.length > 0) {
        projectData['기계 분류'] = selectedMachineCategories.join(', ');
      }

      // 브랜드 처리
      const selectedBrands = [];
      this.modalElement.querySelectorAll('.modern-brand-category-checkbox:checked').forEach(cb => {
        selectedBrands.push(cb.value);
      });
      if (selectedBrands.length > 0) {
        projectData['브랜드'] = selectedBrands.join(', ');
      }

      // 도급 구분 처리
      const selectedContracts = [];
      this.modalElement.querySelectorAll('.modern-contract-category-checkbox:checked').forEach(cb => {
        selectedContracts.push(cb.value);
      });
      if (selectedContracts.length > 0) {
        projectData['도급 구분'] = selectedContracts.join(', ');
      }

      // 3. 날짜 검증
      const startDate = projectData['공사 시작'];
      const endDate = projectData['공사 종료'];
      if (startDate && endDate) {
        const dateValidation = FormValidator.validateDateRange(startDate, endDate);
        if (!dateValidation.isValid) {
          // 검증 실패: 버튼 복구
          if (submitBtn) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = originalButtonText;
          }
          if (submitLoading) submitLoading.classList.add('d-none');

          this.showAlert(dateValidation.message, 'danger');
          return;
        }
      }

      // 4. 이메일 검증
      const emailInput = document.getElementById('modern-manager-email');
      if (emailInput && emailInput.value && emailInput.value !== '-') {
        if (!this.validateEmail()) {
          // 검증 실패: 버튼 복구
          if (submitBtn) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = originalButtonText;
          }
          if (submitLoading) submitLoading.classList.add('d-none');

          this.showAlert('올바른 이메일 형식을 입력해주세요.', 'danger');
          emailInput.focus();
          return;
        }
      }

      // 4-1. 임시 금액 확인 — 7,777,777 처럼 한 숫자만 되풀이한 총액은 금액을 정하기 전에 넣은 값일 수 있다
      //   (2026-11-26 G4281: 등록 때 7,777,777원이 그대로 이카운트 매출로 들어갔다가 나중에 840,000원으로 고침)
      if (retryCount === 0) {
        const totalDigits = String(projectData['총액 1'] || '').replace(/[^0-9]/g, '');
        if (/^(\d)\1{5,}$/.test(totalDigits)) {
          const shown = Number(totalDigits).toLocaleString('ko-KR');
          if (!window.confirm(`총액 1이 ${shown}원이에요. 임시로 넣은 금액이 아닌가요?\n실제 공사 금액이 맞으면 [확인], 고치려면 [취소]를 눌러 주세요.`)) {
            if (submitBtn) {
              submitBtn.disabled = false;
              submitBtn.innerHTML = originalButtonText;
            }
            if (submitLoading) submitLoading.classList.add('d-none');
            const totalInput = document.getElementById('modern-total-amount-display');
            if (totalInput) totalInput.focus();
            return;
          }
        }
      }

      // 5. 총액 2는 구글 시트 수식으로 처리되므로 프론트엔드에서는 전송하지 않음
      // 백엔드에서 다음 수식이 자동 삽입됨: =IF(R:R=TRUE, Q:Q+ROUND(Q:Q*0.1,0), Q:Q)

      // 5-1. 공정 분리 — 공정마다 하루짜리 자동 일정(서버 auto_calendar)
      const stages = this.stages ? this.stages.value() : null;
      if (stages) projectData._stages = stages;

      // 6. 진행 상황 표시 (모달 내부)
      if (retryCount === 0) {
        this.showProgressBanner('서버에 저장 중입니다...');
      } else {
        this.showProgressBanner(`재시도 중입니다... (${retryCount}/${maxRetries})`);
      }

      // 7. 서버 전송 — Idempotency-Key 헤더 + 120초 타임아웃 (Google Sheets 재시도 버짓 대비)
      const abortCtrl = ('AbortSignal' in window && typeof AbortSignal.timeout === 'function')
        ? { signal: AbortSignal.timeout(120000) }
        : {};
      const response = await fetch('/api/projects/auto', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Idempotency-Key': this._currentIdempotencyKey || '',
        },
        credentials: 'same-origin',
        body: JSON.stringify(projectData),
        ...abortCtrl,
      });

      // 응답 body 안전 파싱 (재시작 중 body 잘림 방어)
      const _readJson = async (resp) => {
        try {
          const text = await resp.text();
          return text ? JSON.parse(text) : {};
        } catch (_) {
          return {};
        }
      };

      if (!response.ok) {
        const errorData = await _readJson(response);
        const statusCode = response.status;

        if (statusCode === 401) {
          // 인증 오류는 특별 처리 (로그인 페이지로 리다이렉트)
          throw new Error('AUTH_REQUIRED');
        }

        // 재시도 가능한 에러인지 표시하기 위해 상태 코드 포함
        const error = new Error(errorData.error || errorData.message || `HTTP ${statusCode}`);
        error.statusCode = statusCode; // 재시도 로직에서 사용
        if (errorData.error_id) error.error_id = errorData.error_id;
        throw error;
      }

      const result = await _readJson(response);

      // 백엔드 응답 포맷 호환: success 또는 ok 필드 체크
      const isSuccess = result.success === true || result.ok === true;

      if (isSuccess) {
        didSucceed = true;
        // 성공 시 버튼을 "✓ 등록 완료" 상태로 즉시 표시하고 disabled 유지.
        // finally 블록에서 원복 스킵 → 재클릭 자체 물리적으로 불가능.
        if (submitBtn) {
          submitBtn.disabled = true;
          submitBtn.innerHTML = '<i class="fas fa-check me-1"></i>등록 완료';
        }
        // 8. 진행 배너 메시지 변경 (데이터 동기화 중)
        // 2026-07-10 UX 개선 — 모달 즉시 닫기 + 데이터 동기화는 백그라운드로.
        //   기존: 동기화 완료 대기 후 닫음 → refreshData 8초+ 걸리면 매니저 대기 중
        //   재클릭 → 새 idempotency key → 서버 dedup 놓치면 중복 등록 (G3852/G3853 관측).
        //   개선: 서버 응답 받자마자 모달 닫음. 동기화는 fire-and-forget.
        const projectCode = result.project_code;
        const projectData = result.project_data;

        this.hideProgressBanner();
        // hide.bs.modal 이벤트 preventDefault 방지를 위해 먼저 flag 내림.
        // 재클릭 방지는 submitBtn.disabled + '등록 완료' 표시로 이미 커버됨.
        // (2026-07-13 사용자 관측: 등록 성공 후 모달이 자동으로 안 닫히고 X 버튼 필요)
        this._submitInProgress = false;
        this._userTouched = false;   // 등록이 끝났으니 닫을 때 묻지 않음
        this.modal.hide();

        // 백그라운드 동기화 — await 하지 않음
        (async () => {
          let syncSuccess = false;
          try {
            if (projectData && window.DataSyncManager && window.DataSyncManager.addProjectRealTime) {
              window.DataSyncManager.addProjectRealTime(projectData);
              syncSuccess = true;
            } else if (window.projectListApp && window.projectListApp.refreshData) {
              await window.projectListApp.refreshData(true, false, false);
              syncSuccess = true;
            }
          } catch (syncError) {
            logger.error('[ModernProjectModal] 백그라운드 동기화 오류:', syncError);
          }
          if (!syncSuccess) {
            // 동기화 실패 시 사용자에게 새로고침 유도
            if (window.showPageAlert) {
              window.showPageAlert(
                '프로젝트가 저장됐지만 화면 갱신에 실패했어요. 잠시 후 새로고침됩니다.',
                'warning'
              );
            }
            setTimeout(() => window.location.reload(), 3000);
          }
        })();

        // 13. 성공 메시지 — 프로젝트 코드 포함 (사용자 확인용)
        const successMsg = result.deduped
          ? `동일 프로젝트가 이미 등록되어 있어 기존 코드로 연결했습니다: ${projectCode}`
          : `새 프로젝트가 등록되었습니다: ${projectCode}`;
        if (window.showPageAlert) {
          window.showPageAlert(successMsg, 'success');
        } else {
          this.showSuccessMessage(successMsg);
        }

        // 13-b. 수금관리 모드에서 완납(미수금=0) 프로젝트는 필터에 안 잡혀 안 보임 → 사용자 안내
        try {
          const receivable = parseFloat(projectData?.['미수금'] || 0);
          const isReceivablesMode =
            document.getElementById('outstandingFilter')?.value === 'outstanding';
          if (isReceivablesMode && receivable <= 0) {
            // 새 프로젝트 결과 안내 → 페이지 헤더
            const msg = '완납 상태로 등록되어 수금관리 모드에서는 숨겨집니다. 상단 토글을 끄시면 확인할 수 있어요.';
            if (window.showPageAlert) {
              window.showPageAlert(msg, 'info');
            } else {
              const toast = await this.getToastComponent();
              toast.show(msg, 'info', 6000);
            }
          }
        } catch (hiddenNoticeError) {
          logger.debug('[ModernProjectModal] 완납 안내 표시 스킵:', hiddenNoticeError);
        }

        // localStorage 이벤트 (cross-tab sync)
        const eventData = {
          type: 'project_created',
          project_code: result.project_code,
          timestamp: new Date().toISOString()
        };
        localStorage.setItem('newProjectCreated', JSON.stringify(eventData));
        localStorage.removeItem('newProjectCreated');

      } else {
        throw new Error(result.message || result.error || '등록에 실패했습니다.');
      }

    } catch (error) {
      logger.error('프로젝트 등록 오류:', error);

      // 인증 오류 특별 처리 (리다이렉트)
      if (error.message === 'AUTH_REQUIRED') {
        this.hideProgressBanner();
        this.showAlert('로그인이 필요합니다. 로그인 페이지로 이동합니다.', 'warning');
        setTimeout(() => window.location.href = '/login', 2000);
        return;
      }

      // 14. 재시도 로직 - 네트워크 오류 및 일시적 서버 오류에 대해서만 재시도
      // 단, Google Sheets 연동 비활성화 같은 설정 문제는 재시도 제외
      const isConfigurationError =
        error.message.includes('Google Sheets 연동') ||
        error.message.includes('GOOGLE_SHEET_ID');

      const isRetryableError =
        !isConfigurationError && (
          // 네트워크 오류 (fetch 실패)
          error.message.includes('Failed to fetch') ||
          error.message.includes('NetworkError') ||
          error.message.includes('네트워크') ||
          // 일시적 서버 오류 (502, 504)
          // 503은 메시지 내용으로 판단 (일시적 오류 vs 설정 오류)
          error.statusCode === 502 ||
          error.statusCode === 504 ||
          (error.statusCode === 503 && !isConfigurationError)
        );

      if (isRetryableError && retryCount < maxRetries) {
        logger.debug(`[ModernProjectModal] 재시도 ${retryCount + 1}/${maxRetries}`);

        // 재시도 플래그 설정 (finally에서 버튼 복구 건너뛰기 위함)
        willRetry = true;

        // 재시도 카운트다운 메시지 표시 (모달 내부 배너)
        const retryDelay = retryCount + 1;
        this.showProgressBanner(`네트워크 오류. ${retryDelay}초 후 자동으로 재시도합니다... (${retryCount + 1}/${maxRetries})`);

        // 지수 백오프: 1초, 2초
        setTimeout(() => {
          this.submitProject(retryCount + 1);
        }, 1000 * retryDelay);

        return; // finally 블록으로 이동 (재시도 중이므로 버튼은 복구하지 않음)
      }

      // 15. 최종 실패 - 진행 배너 숨김 및 사용자 친화적 에러 메시지 표시
      // 모달은 열린 채로 유지하여 사용자가 수정/재시도 가능하도록 함
      this.hideProgressBanner();
      const userFriendlyMessage = this.getUserFriendlyErrorMessage(error);
      // 서버가 반환한 error_id 있으면 사용자 안내에 포함 (관리자 문의 시 로그 추적용)
      const errorIdSuffix = error.error_id
        ? `\n\n오류 ID: ${error.error_id} (관리자에게 전달)`
        : '';
      this.showAlert(userFriendlyMessage + errorIdSuffix, 'danger');
    } finally {
      // 14. 버튼과 스피너 복구
      // - 성공 (didSucceed=true): 버튼 "✓ 등록 완료" 상태 유지, 모달 닫히면 재열림 시 초기화됨.
      //     이걸 유지해야 재클릭이 물리적으로 불가능 → 중복 등록 원천 차단 (2026-07-10).
      // - 재시도 예정 (willRetry=true): 버튼 "재시도 중..." 상태 유지, 재귀 호출이 처리.
      // - 검증 실패 / 서버 실패: 버튼 원복, 사용자가 수정·재시도 가능.
      if (!willRetry && !didSucceed) {
        if (submitBtn) {
          submitBtn.disabled = false;
          if (submitBtn.innerHTML.includes('추가 중') || submitBtn.innerHTML.includes('재시도 중')) {
            submitBtn.innerHTML = originalButtonText;
          }
        }
        if (submitLoading) {
          submitLoading.classList.add('d-none');
        }
        // 재진입 방지 플래그 해제 — 실패 시에만 (성공/재시도는 계속 유지)
        this._submitInProgress = false;
        // Idempotency key 정리 — 다음 최초 제출 시 새 key 발급되도록
        this._currentIdempotencyKey = null;
      } else if (didSucceed) {
        // 성공 후에도 스피너는 숨김 (버튼은 "✓ 등록 완료" 유지)
        if (submitLoading) {
          submitLoading.classList.add('d-none');
        }
        // _submitInProgress / _currentIdempotencyKey 는 유지 → 모달 재오픈까지 재클릭 100% 차단
      }
    }
  }

  /**
   * 폼 초기화
   */
  /** 지난 날짜 — 공사 시작·종료와 공정 날짜 중 가장 이른 날 */
  pastDateInputs() {
    const els = [document.getElementById('modern-start-date'), document.getElementById('modern-end-date')];
    document.querySelectorAll('#mp-stage-list .mp-stage-date').forEach((el) => { if (!el.disabled) els.push(el); });
    return els.filter(Boolean);
  }

  pastLimits() {
    const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    const t = new Date();
    const far = new Date(t.getFullYear(), t.getMonth(), t.getDate() - 7);
    return { today: iso(t), far: iso(far) };
  }

  checkPastDates() {
    const note = document.getElementById('mp-past-note');
    if (!note) return;
    const { today, far } = this.pastLimits();
    let oldest = '';
    this.pastDateInputs().forEach((el) => {
      const v = el.value;
      el.classList.toggle('mp-past-in', !!v && v < far);
      if (v && v < today && (!oldest || v < oldest)) oldest = v;
    });
    note.hidden = !oldest;
    note.classList.toggle('far', !!oldest && oldest < far);
    if (!oldest) { note.innerHTML = ''; return; }
    const [y, m, d] = oldest.split('-').map(Number);
    note.innerHTML = oldest < far
      ? `<b>${y}년</b> ${m}월 ${d}일이에요. 날짜가 맞는지 확인해 주세요.`
      : `지난 날짜예요(${m}/${d}).`;
  }

  confirmPastDates() {
    const { far } = this.pastLimits();
    const v = this.pastDateInputs().map((el) => el.value).filter((x) => x && x < far).sort()[0];
    if (!v) return true;
    const [y, m, d] = v.split('-').map(Number);
    return window.confirm(`${y}년 ${m}월 ${d}일, 지난 날짜예요.
이 날짜로 등록할까요?`);
  }

  resetForm() {
    if (this.form) {
      this.form.reset();
    }
    if (this.stages) this.stages.reset();
    this.checkPastDates();

    // 변환 주소 미리보기 + 캐시 초기화
    this._normAddr = null;
    const normOut = document.getElementById('modern-address-normalized');
    if (normOut) normOut.value = '';
    const normNote = document.getElementById('modern-address-normalized-note');
    if (normNote) normNote.classList.add('d-none');

    // 유입 구분 ↔ 사업자명 잠금 + 수동 입력 잠금 재동기화 (form.reset 은 change 이벤트를 fire 하지 않음)
    // 리셋 시 '수동 입력' 체크 해제 → 기본 잠금 상태 복귀 (syncManualInputLock 이 syncBusinessNameLock 도 호출)
    this.syncManualInputLock();

    // 리드 연결 UI 초기화
    this.resetLeadMatch();
    this.renderRepeatNote(null);
    const leadNo = document.getElementById('modern-lead-no');
    if (leadNo) leadNo.value = '';
    const leadLinked = document.getElementById('modern-lead-linked-info');
    if (leadLinked) leadLinked.classList.add('d-none');
    const leadBadge = document.getElementById('lead-linked-badge');
    if (leadBadge) leadBadge.classList.add('d-none');
    const leadSearchInput = document.getElementById('modern-lead-search-input');
    if (leadSearchInput) leadSearchInput.value = '';
    const leadResults = document.getElementById('modern-lead-search-results');
    if (leadResults) {
      leadResults.classList.add('d-none');
      leadResults.innerHTML = '';
    }

    // 코드 미리보기 초기화
    const codeElement = document.getElementById('modern-generated-code');
    if (codeElement) {
      codeElement.textContent = '사업자와 담당자를 선택하세요';
      codeElement.className = 'generated-code';
      codeElement.style.fontFamily = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
      codeElement.style.letterSpacing = 'normal';
    }

    // 금액 입력 필드 초기화
    const totalAmountDisplay = document.getElementById('modern-total-amount-display');
    const totalAmountHidden = document.getElementById('modern-total-amount');
    if (totalAmountDisplay) totalAmountDisplay.value = '';
    if (totalAmountHidden) totalAmountHidden.value = '0';

    // 금액 표시 초기화
    const displayElement = document.getElementById('modern-display-amount');
    const koreanElement = document.getElementById('modern-amount-korean');
    if (displayElement) displayElement.textContent = '0원';
    if (koreanElement) koreanElement.textContent = '(금 영원정)';

    // 체크박스 초기화
    this.modalElement.querySelectorAll('.modern-work-category-checkbox').forEach(cb => cb.checked = false);
    this.modalElement.querySelectorAll('.modern-machine-category-checkbox').forEach(cb => cb.checked = false);
    this.modalElement.querySelectorAll('.modern-brand-category-checkbox').forEach(cb => cb.checked = false);
    this.modalElement.querySelectorAll('.modern-contract-category-checkbox').forEach(cb => cb.checked = false);
    this.modalElement.querySelectorAll('.modern-constructor-checkbox').forEach(cb => cb.checked = false);

    // 시공자 기타 체크박스 및 입력창 초기화
    const constructorOtherCheck = document.getElementById('modern-constructor-other-check');
    const constructorOtherInput = document.getElementById('modern-constructor-other-input');
    if (constructorOtherCheck) constructorOtherCheck.checked = false;
    if (constructorOtherInput) {
      constructorOtherInput.value = '';
      constructorOtherInput.classList.add('d-none');
    }

    // 날짜 동기화 체크박스 초기화
    const sameDateCheck = document.getElementById('modern-same-date-check');
    const endDateInput = document.getElementById('modern-end-date');
    if (sameDateCheck) sameDateCheck.checked = false;
    if (endDateInput) endDateInput.disabled = false;

    // 이메일 확인 불가 체크박스 초기화
    const emailUnknownCheck = document.getElementById('modern-email-unknown-check');
    const emailInput = document.getElementById('modern-manager-email');
    if (emailUnknownCheck) emailUnknownCheck.checked = false;
    if (emailInput) {
      emailInput.readOnly = false;
      emailInput.style.backgroundColor = '';
      emailInput.style.cursor = '';
      delete emailInput.dataset.prevEmail;  // 보존해둔 원래 이메일 정리 (잔여 복원 방지)
    }

    // 폴더 경로 입력 초기화
    const documentPathInput = document.getElementById('modern-document-path');
    if (documentPathInput) {
      documentPathInput.style.borderColor = 'var(--gray-300)';
    }
    const folderPathError = document.getElementById('modern-folder-path-error');
    const folderPathSuccess = document.getElementById('modern-folder-path-success');
    if (folderPathError) folderPathError.remove();
    if (folderPathSuccess) folderPathSuccess.remove();

    // 에러 메시지 숨기기
    this.hideEmailError();
    const addressInfo = document.getElementById('modern-address-info');
    if (addressInfo) addressInfo.classList.add('d-none');
  }

  /**
   * 알림 표시
   */
  showAlert(message, type = 'info') {
    const container = document.getElementById('modernModalAlertContainer');
    if (!container) {
      window.alert(message);
      return;
    }

    const alertElement = document.createElement('div');
    alertElement.className = `alert alert-${type} alert-dismissible fade show`;
    // 오류는 낭독기가 바로 읽고, 줄바꿈(• 목록)이 한 줄로 붙지 않게(PC 점검 2차 11-16)
    alertElement.setAttribute('role', type === 'danger' ? 'alert' : 'status');
    alertElement.style.whiteSpace = 'pre-line';
    alertElement.innerHTML = `${message}<button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="알림 닫기"></button>`;

    container.innerHTML = '';
    container.appendChild(alertElement);

    // 스크롤 위치와 무관하게 알림이 보이도록 화면 안으로 스크롤 (2026-08-29).
    // 알림은 modal-body 최상단, 등록 버튼은 하단 footer 라, 아래로 스크롤한 상태에서
    // 검증 실패하면 상단 알림이 시야 밖 → '버튼 눌러도 반응 없음'처럼 느껴지던 UX 문제 해결.
    try {
      alertElement.scrollIntoView({ behavior: 'smooth', block: 'center' });
    } catch (_) {
      /* scrollIntoView 미지원 환경 무시 */
    }

    // 오류(빨강)는 직원이 닫을 때까지 남긴다 — 5초 만에 사라져 무엇을 고칠지·오류 번호를 못 읽었음(PC 점검 2차 11-16)
    if (type !== 'danger') setTimeout(() => alertElement.remove(), 5000);
  }

  /**
   * 등록 검증에 걸린 첫 칸으로 커서를 옮긴다(직원이 칸을 찾지 않게). 잠긴 칸(유입 구분)은 건너뜀.
   */
  focusFirstInvalidField() {
    const val = (id) => String(document.getElementById(id)?.value || '').trim();
    const checks = [
      ['modern-company', () => !val('modern-company')],
      ['modern-owner', () => !val('modern-owner')],
      ['modern-address', () => !val('modern-address')],
      ['modern-total-amount-display', () => !(parseFloat(val('modern-total-amount')) > 0)],
    ];
    const hit = checks.find(([id, bad]) => document.getElementById(id) && bad());
    if (!hit) return;
    const el = document.getElementById(hit[0]);
    setTimeout(() => { try { el.focus(); } catch (_) { /* 무시 */ } }, 50);
  }

  /**
   * 진행 상황 배너 표시/숨김
   */
  showProgressBanner(message) {
    const banner = document.getElementById('modernModalProgressBanner');
    const messageElement = document.getElementById('modernModalProgressMessage');

    if (banner && messageElement) {
      messageElement.textContent = message;
      banner.classList.remove('d-none');
    }
  }

  hideProgressBanner() {
    const banner = document.getElementById('modernModalProgressBanner');
    if (banner) {
      banner.classList.add('d-none');
    }
  }

  /**
   * Toast 컴포넌트 가져오기
   */
  async getToastComponent() {
    if (!this.toastComponent) {
      const { default: Toast } = await import('./Toast.js');
      this.toastComponent = new Toast();
    }
    return this.toastComponent;
  }

  /**
   * 성공 메시지
   */
  async showSuccessMessage(message) {
    const toast = await this.getToastComponent();
    toast.show(message, 'success');
  }

  /**
   * 에러 메시지
   */
  async showErrorMessage(message) {
    const toast = await this.getToastComponent();
    toast.show(message, 'error');
  }

  /**
   * 모달 닫기
   */
  close() {
    if (this.modal) {
      this.modal.hide();
    }
  }


  /**
   * 정리
   */
  destroy() {
    this.codeGenerator.cleanup();

    if (this.modal) {
      this.modal.dispose();
      this.modal = null;
    }
  }
}
