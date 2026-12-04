/**
 * Project Row Accordion 컴포넌트
 * 행 클릭시 5개 정보 카드를 표시하는 아코디언
 * 통합 편집 모드 지원 (권한별 편집 제어)
 */
import UnifiedBadgeSystem from './UnifiedBadgeSystem.js';
import { showFriendlyError, getProjectSaveError } from '../utils/userFriendlyErrors.js';
import { validateAndNormalizeDate, validateDateRange, attachDateValidator } from '../utils/dateValidator.js';
import { getSocketManager } from './SocketManager.js';
import EditState from '../utils/EditState.js';
import TomSelect from 'tom-select';
import 'tom-select/dist/css/tom-select.bootstrap5.css';
import AmountCalculator from '../utils/AmountCalculator.js';
import { escHtml } from '../utils/escapeHtml.js';
import { codeCopyButtonHtml, installCodeCopy } from '../utils/codeCopy.js';
import { askOnSave, fetchLinks, calendarSection, wireSection, readChecked, showUndo } from './CalendarConfirm.js';
import {
  renderItgfolderLink, bindItgfolderProtocolHandler as bindItgfolderProtocolHandlerShared, FOLDER_ID_RE,
} from '../utils/itgfolder.js';

// 🆕 ModeManager import
import { getGlobalModeManager } from '../utils/globalModeManager.js';
import { TABLE_MODE, ACCORDION_MODE } from '../constants/ViewModes.js';

// 🆕 전역 로거 import
import logger from '../utils/logger.js';
import { computeBillStagesFromColumns, computeYSummary, normalizeToken, BILL_STAGE_COL, BILL_STAGES, billAmountLines, billIssueDate, isPreIssued, billHeadline, splitBillNote } from '../utils/billStatus.js';
import {
  payerLine, getStagePayer, stagePayers, stripPayerLine, payerTitle, vatFreeAmount, calcTotal2, isSplit, bizDisplay,
} from '../utils/payerSplit.js';
import { PARTNER_GROUP_LABELS, isPartnerName } from '../utils/partnerName.js';
import { activeSalesManagers, ownerSuffix, companyPrefix } from '../utils/staffDirectory.js';

// 부가세 칸 글자 → 켜짐(부가세 별도) 여부. 2026-10-28 표기 '포함/미포함' → '별도/없음'(새 공사 창·슬랙과 같게,
//   예전 '포함'이 실제로는 '총액1에 부가세를 더함=별도'라 반대로 읽혔음). 옛 표기·'VAT 별도/포함'도 받음.
function isVatOnText(t) {
  const s = String(t == null ? '' : t);
  if (/없음|미포함/.test(s)) return false;
  return /별도|포함|true/i.test(s);
}

/**
 * 메모 상태 확인 (빈 메모 vs 실제 메모)
 * @param {string} memo - 메모 내용
 * @returns {object} { isEmpty: boolean, isTemplate: boolean }
 */
function checkMemoStatus(memo) {
  // 나눠 내는 공사의 '◆ 부담자' 줄만 있는 메모 = 입금 기록 없음
  memo = stripPayerLine(memo);
  if (!memo || !memo.trim()) {
    return { isEmpty: true, isTemplate: false };
  }

  // 자동 생성 템플릿 체크
  const template = '입금일: \n입금자:';
  const trimmedMemo = memo.trim();

  if (trimmedMemo === template || trimmedMemo === '입금일:\n입금자:') {
    return { isEmpty: true, isTemplate: true };
  }

  return { isEmpty: false, isTemplate: false };
}

export default class ProjectRowAccordion {
  // 클래스 상수 (모든 인스턴스에서 공유)
  static CARD_TYPES = ['basic', 'construction', 'financial', 'collection', 'profit'];

  constructor() {
    installCodeCopy();   // 요약줄 코드 복사 아이콘 (목록 표와 공용, 한 번만 등록)
    this.accordionContainer = null;
    this.isOpen = false;
    this.currentProject = null;
    this.projectCards = {};
    this.fieldMemoButton = null; // 필드 메모 버튼 컴포넌트
    this.lastTriggeredField = null; // 자동 계산을 트리거한 필드 추적
    this.dataTable = null; // DataTable 인스턴스 저장
    this.unifiedBadgeSystem = new UnifiedBadgeSystem(); // 통합 뱃지 시스템

    // 🆕 탭 고유 ID 생성 (sessionStorage 사용, 탭마다 독립적)
    this.tabId = sessionStorage.getItem('tab_id');
    if (!this.tabId) {
      this.tabId = this.generateTabId();
      sessionStorage.setItem('tab_id', this.tabId);
      logger.debug(`[ProjectRowAccordion] 새 탭 ID 생성: ${this.tabId}`);
    } else {
      logger.debug(`[ProjectRowAccordion] 기존 탭 ID 사용: ${this.tabId}`);
    }

    // 🆕 ModeManager 초기화 (전역 인스턴스 사용)
    this.modeManager = getGlobalModeManager();

    this.eventListenersInitialized = false; // 이벤트 리스너 중복 방지 플래그
    this.tomSelectInstances = []; // Tom Select 인스턴스 저장
    this.pendingMemoChanges = {}; // 저장 대기 중인 메모 변경사항

    // itgfolder:// 프로토콜 실패 감지 (2026-07-08)
    this.bindItgfolderProtocolHandler();

    // 🆕 EditState: 단일 진실 소스 (Single Source of Truth)
    this.editState = null;

    // 🆕 아코디언 모드 변경 이벤트 리스너 (메모리 누수 방지: bound handler 저장)
    this.boundHandleAccordionModeChange = this.handleAccordionModeChange.bind(this);
    this.modeManager.on('accordionModeChanged', this.boundHandleAccordionModeChange);

    // 동시 저장 요청 큐잉 시스템
    this.saveQueue = [];  // 대기 중인 저장 요청들

    // Heartbeat 타이머 (잠금 자동 연장)
    this.heartbeatInterval = null;
    this.heartbeatFailureCount = 0;  // Heartbeat 연속 실패 횟수
    this.isSavingInProgress = false;  // 현재 저장 진행 중 여부

    // 전역 이벤트 리스너 참조 저장 (destroy 시 제거용)
    this.documentClickHandler = null;
    this.documentKeydownHandler = null;

    // beforeunload 핸들러 (편집 중 페이지 이탈 경고)
    this.beforeUnloadHandler = (e) => {
      if (this.modeManager.isEditMode()) {
        e.preventDefault();
        e.returnValue = ''; // Chrome에서 필요
        return ''; // 일부 브라우저에서 필요
      }
    };

    // 권한별 편집 가능 카드 정의
    this.CARD_EDIT_PERMISSIONS = {
      'basic': ['admin', 'editor'],          // 기본정보
      'construction': ['admin', 'editor'],   // 공사정보
      'financial': ['admin'],                // 금액정보 (admin만)
      'collection': ['admin'],               // 수금정보 (admin만)
      'profit': ['admin', 'editor'],         // 손익정보
      'document': ['admin', 'editor'],       // 문서폴더
      'notes': ['admin', 'editor']           // 수금특이사항
    };
  }

  /**
   * 탭 고유 ID 생성 (UUID v4)
   * @returns {string} UUID 문자열
   */
  generateTabId() {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function(c) {
      const r = Math.random() * 16 | 0;
      const v = c === 'x' ? r : (r & 0x3 | 0x8);
      return v.toString(16);
    });
  }

  /**
   * 사용자 권한별 편집 가능한 카드 목록 반환
   */
  getEditableCards(userRole) {
    const editableCards = [];

    for (const [cardType, allowedRoles] of Object.entries(this.CARD_EDIT_PERMISSIONS)) {
      if (allowedRoles.includes(userRole)) {
        editableCards.push(cardType);
      }
    }

    return editableCards;
  }

  /**
   * 🆕 아코디언 모드 변경 이벤트 핸들러
   * @param {object} data - { oldMode, newMode, currentCombination }
   */
  handleAccordionModeChange(data) {
    logger.debug(`[ProjectRowAccordion] 아코디언 모드 변경 감지: ${data.oldMode} → ${data.newMode}`);

    if (data.newMode === ACCORDION_MODE.EDIT) {
      // 편집 모드 활성화 시 beforeunload 경고 활성화
      window.addEventListener('beforeunload', this.beforeUnloadHandler);
      logger.debug('[ProjectRowAccordion] beforeunload 경고 활성화');
    } else {
      // 뷰 모드로 전환 시 beforeunload 경고 비활성화
      window.removeEventListener('beforeunload', this.beforeUnloadHandler);
      logger.debug('[ProjectRowAccordion] beforeunload 경고 비활성화');
    }
  }

  /**
   * 사용자가 특정 카드를 편집할 수 있는지 확인
   */
  canEditCard(cardType, userRole) {
    // super_admin은 admin으로 처리
    const normalizedRole = userRole === 'super_admin' ? 'admin' : userRole;
    const allowedRoles = this.CARD_EDIT_PERMISSIONS[cardType] || [];
    return allowedRoles.includes(normalizedRole);
  }

  /**
   * 아코디언 초기화
   */
  async init() {
    this.createAccordionContainer();
    await this.initializeFieldMemoButton();
    this.setupFieldMemoEventListener(); // 메모 업데이트 이벤트 구독
    this.setupProjectLockEventListener(); // 프로젝트 잠금 변경 이벤트 구독
    this.setupEditFailureNotificationListener(); // 편집 데드레터 브라우저 알림
  }

  /**
   * FieldMemoButton 초기화
   */
  async initializeFieldMemoButton() {
    try {
      const { default: FieldMemoButton } = await import('./FieldMemoButton.js');
      this.fieldMemoButton = new FieldMemoButton();
      // FieldMemoButton 초기화 완료
    } catch (error) {
      logger.error('[ERROR] FieldMemoButton 초기화 실패:', error);
    }
  }

  /**
   * fieldMemoUpdated 이벤트 리스너 설정
   * 메모 저장 후 UI 즉시 갱신
   */
  setupFieldMemoEventListener() {
    document.addEventListener('fieldMemoUpdated', (e) => {
      const { projectCode, fieldName, memo } = e.detail;

      // 현재 열려있는 아코디언이 해당 프로젝트라면 데이터 갱신
      if (this.currentProject && this.currentProject['프로젝트 코드'] === projectCode) {
        const memoKey = `${fieldName}_메모`;
        this.currentProject[memoKey] = memo;

        // 🆕 편집 모드일 때는 pendingMemoChanges에 저장 (저장 버튼 클릭 시 한번에 저장)
        if (this.modeManager.isEditMode() && this.editState && this.editState.isActive) {
          this.pendingMemoChanges[memoKey] = memo;
          logger.debug(`[메모 추적] ${memoKey} 변경 감지:`, memo?.substring(0, 50) || '(빈 값)');
        }

        // 버튼 아이콘 즉시 업데이트
        const card = document.getElementById(`card-collection-${projectCode}`);
        if (card && this.fieldMemoButton) {
          const button = card.querySelector(`.field-memo-btn[data-field="${fieldName}"]`);
          if (button) {
            this.fieldMemoButton.updateButtonIcon(button, memo);
          }
        }

        logger.debug(`[ACCORDION] 메모 UI 갱신 완료: ${projectCode} / ${fieldName}`);
      }
    });
  }

  /**
   * 프로젝트 잠금 변경 이벤트 리스너 설정
   * WebSocket을 통해 실시간으로 잠금 상태 변경 감지
   */
  setupProjectLockEventListener() {
    try {
      const socketManager = getSocketManager();

      // 프로젝트 잠금 상태 변경 이벤트 구독
      socketManager.on('project_lock_changed', (data) => {
        logger.debug('🔔 [실시간] 프로젝트 잠금 상태 변경 이벤트 수신:', data);

        // 현재 열려있는 아코디언이 해당 프로젝트인지 확인
        if (this.currentProject && this.currentProject['프로젝트 코드'] === data.project_code) {
          logger.debug(`🔄 [실시간] 현재 프로젝트의 잠금 상태가 변경됨: ${data.project_code}`);

          // 편집 버튼 상태 즉시 업데이트
          this.updateEditButtonLockStatus(data.project_code);
        }
      });

      logger.debug('✅ [WebSocket] 프로젝트 잠금 이벤트 리스너 설정 완료');
    } catch (error) {
      logger.warn('⚠️ [WebSocket] SocketManager 초기화 실패 (WebSocket 기능 비활성):', error);
    }
  }

  /**
   * 편집 데드레터 브라우저 알림 리스너
   *
   * 서버 sheet_write_queue 워커가 3회 재시도 후 실패 시 error_notification
   * 이벤트를 broadcast. target_user_email 이 현재 사용자와 일치할 때만 표시.
   * 이유: 매니저는 슬랙 DM 받아도 할 게 없어서 화면 알림으로만 인지시킴.
   */
  setupEditFailureNotificationListener() {
    try {
      const socketManager = getSocketManager();
      socketManager.on('error_notification', (data) => {
        const me = (window.currentUserEmail || '').trim().toLowerCase();
        const target = (data?.target_user_email || '').trim().toLowerCase();
        if (!target || target !== me) return;
        const title = data.title || '편집 저장 실패';
        const msg = data.message || '방금 저장하신 편집이 실제로 반영되지 않았습니다.';
        const idSuffix = data.op_id ? ` (op_id: ${data.op_id.slice(0, 8)})` : '';
        // 시스템 알림 헤더 우선, 없으면 페이지 알림, 최후 alert
        const fullMsg = `⚠️ ${title}\n${msg}${idSuffix}`;
        if (window.showSystemAlert) {
          window.showSystemAlert(fullMsg, data.severity || 'warning');
        } else if (window.showPageAlert) {
          window.showPageAlert(fullMsg, 'warning');
        } else {
          alert(fullMsg);
        }
        logger.warn('[EditFailure] 편집 데드레터 알림 표시:', data);
      });
      logger.debug('✅ [WebSocket] 편집 실패 알림 리스너 설정 완료');
    } catch (error) {
      logger.warn('⚠️ [WebSocket] 편집 실패 리스너 설정 실패:', error);
    }
  }

  /**
   * 아코디언 컨테이너 생성
   */
  createAccordionContainer() {
    this.accordionContainer = document.createElement('div');
    this.accordionContainer.className = 'project-accordion-container';
    // 초기 숨김 상태는 CSS에서 처리됨
  }

  /**
   * 테이블 행에 아코디언 기능 추가
   */
  attachToTable(tableElement, dataTable) {
    if (!tableElement) {
      logger.error('[ERROR] [아코디언] attachToTable: 테이블 요소가 없습니다');
      return;
    }

    if (!dataTable) {
      logger.error('[ERROR] [아코디언] attachToTable: DataTable 인스턴스가 없습니다');
      return;
    }

    // DataTable 인스턴스 저장
    this.dataTable = dataTable;

    // 이벤트 리스너가 이미 등록되어 있으면 스킵 (중복 방지)
    if (this.eventListenersInitialized) {      return;
    }

    // DataTable의 row 클릭 이벤트 바인딩 (아코디언 행 제외)
    tableElement.addEventListener('click', (e) => {
      // 이벤트 위임으로 tbody tr:not(.accordion-row) 체크
      const clickedRow = e.target.closest('tbody tr');
      if (!clickedRow || clickedRow.classList.contains('accordion-row')) return;

      // 액션 버튼 클릭 시 아코디언 토글 방지
      if (e.target.closest('.action-buttons')) {
        return;
      }

      const row = clickedRow;
      const rowData = this.dataTable.row(row).data();

      if (rowData) {
        // 먼저 행 선택 표시 (아코디언과 별개로)
        this.selectTableRow(row);

        this.toggleAccordion(row, rowData);
      } else {
      }
    });

    // 카드별 이벤트 바인딩 (편집/저장/취소 버튼 등)
    this.bindCardEvents();

    // ESC 키 및 외부 클릭 이벤트 바인딩
    this.bindEvents();

    // 이벤트 리스너 등록 완료 플래그 설정
    this.eventListenersInitialized = true;
  }

  /**
   * 테이블 행 선택 표시 (아코디언과 별개)
   */
  selectTableRow(tableRow) {
    // 이전 선택된 행들에서 table-active 제거 (아코디언이 열려있지 않은 행만)
    document.querySelectorAll('tbody tr.table-active').forEach(row => {
      // 현재 아코디언이 열린 행은 유지
      if (this.isOpen && row.querySelector('.accordion-container')) {
        return; // 아코디언 열린 행은 그대로 유지
      }
      row.classList.remove('table-active');
    });

    // 클릭한 행에 선택 표시
    tableRow.classList.add('table-active');
  }

  /**
   * 편집 모드 종료 및 잠금 해제
   * (아코디언 열림/닫힘 상태는 별도 처리)
   */
  cleanupEditMode() {
    if (this.modeManager.isEditMode() && this.currentProject) {
      const currentProjectCode = this.currentProject['프로젝트 코드'];
      logger.debug(`🧹 [편집 모드] 정리 - ${currentProjectCode} 잠금 해제`);

      // 편집 모드 종료 (잠금 해제 포함)
      this.disableUnifiedEditMode(currentProjectCode);
    }
  }

  /**
   * 아코디언 토글
   */
  toggleAccordion(tableRow, projectData) {
    const projectCode = projectData['프로젝트 코드'];

    // 같은 행 클릭시 닫기 — 편집 중 고친 내용이 있으면 먼저 묻는다(예전엔 말없이 버리고 임시 저장분까지 지움)
    if (this.isOpen && this.currentProject && this.currentProject['프로젝트 코드'] === projectCode) {
      if (!this._confirmDiscardEdits('펼침을 닫으면')) return;
      this.closeAccordion();
      return;
    }

    // 다른 행이 열려있다면 직접 전환 (닫기 없이)
    if (this.isOpen) {
      // 🆕 편집 중이면 변경사항 확인 경고
      if (this.modeManager.isEditMode() && this.editState && this.editState.isActive) {
        const changes = this.editState.collectChanges();

        if (Object.keys(changes).length > 0) {
          const currentProjectName = this.currentProject?.['프로젝트명'] || '현재 프로젝트';
          const confirmed = confirm(
            `"${currentProjectName}"에 저장하지 않은 변경사항이 있습니다.\n\n` +
            `다른 프로젝트로 이동하시겠습니까?\n\n` +
            `• 확인: 변경사항을 버리고 이동\n` +
            `• 취소: 현재 프로젝트 계속 편집`
          );
          if (!confirmed) {
            return; // 이동 취소
          }
        }
      }

      // 편집 모드 정리
      this.cleanupEditMode();

      // 기존 아코디언 제거만 하고 상태는 유지
      const existingAccordion = document.querySelector('.accordion-row');
      if (existingAccordion) {
        existingAccordion.remove();
      }
      // 기존 테이블 행 활성화 해제
      document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));
    }

    // 새 아코디언 열기 (isOpen 상태 연속성 유지)
    this.openAccordion(tableRow, projectData);
  }

  /**
   * 아코디언 열기
   */
  openAccordion(tableRow, projectData) {
    // DOM 검증: 유효한 테이블 행인지 확인
    if (!tableRow || !tableRow.parentElement) {
      logger.warn('[아코디언] 유효하지 않은 테이블 행, 아코디언을 열 수 없습니다');
      return;
    }

    // 데이터 검증: 필수 데이터가 있는지 확인
    if (!projectData || !projectData['프로젝트 코드']) {
      logger.error('[아코디언] 프로젝트 데이터가 유효하지 않습니다:', projectData);
      // 페이지 액션 결과 (아코디언 표 관련) → 페이지 헤더
      if (window.showPageAlert) window.showPageAlert('프로젝트 정보를 불러올 수 없습니다', 'error');
      else this.showToast('프로젝트 정보를 불러올 수 없습니다', 'error');
      return;
    }

    try {
      this.currentProject = projectData; // 전체 프로젝트 데이터 저장
      this.originalProjectCode = projectData['프로젝트 코드']; // 원본 프로젝트 코드 저장

      // 행 번호는 현재 프로젝트 코드에서 추출 (G2851-YG에서 2851 추출)
      const projectCode = projectData['프로젝트 코드'];
      const match = projectCode.match(/([GPR])(\d+)/);
      if (match) {
        this.currentRowNumber = parseInt(match[2], 10);
        // 행번호 추출 완료
      } else {
        logger.warn(`[행번호] 프로젝트 코드에서 행번호 추출 실패: ${projectCode}`);
      }

      const wasAlreadyOpen = this.isOpen; // 이미 열려있었는지 기록

      const isCancelledInitial = this.isProjectCancelled(projectData);

      // 아코디언 내용 생성
      this.renderAccordionContent(projectData, isCancelledInitial);

      this.toggleCancelledStyles(projectCode, isCancelledInitial);

      // 테이블 행 다음에 아코디언 삽입
      const nextRow = tableRow.nextElementSibling;
      if (nextRow && nextRow.classList.contains('accordion-row')) {
        nextRow.remove();
      }

      // 새 아코디언 행 생성
      const accordionRow = document.createElement('tr');
      accordionRow.className = 'accordion-row';
      accordionRow.innerHTML = `
        <td colspan="100%">
          <div class="accordion-content"></div>
        </td>
      `;

      accordionRow.querySelector('.accordion-content').appendChild(this.accordionContainer);
      tableRow.insertAdjacentElement('afterend', accordionRow);

      // 아코디언 표시 - CSS 클래스로 제어
      this.accordionContainer.classList.remove('accordion-slide-down', 'accordion-slide-up');
      this.accordionContainer.classList.add('show');

      // 애니메이션 효과 (취소 상태는 건너뜀)
      if (!isCancelledInitial) {
        this.accordionContainer.style.display = 'none';
        void this.accordionContainer.offsetHeight; // 강제 리플로우
        this.accordionContainer.style.display = 'block';
        this.accordionContainer.classList.add('accordion-slide-down');
      } else {
        this.accordionContainer.style.display = 'block';
      }

      // 테이블 행 활성화 표시
      document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));
      tableRow.classList.add('table-active');

      // 이미 열려있던 경우 즉시 상태 설정, 새로 여는 경우 DOM 완성 후 설정
      if (wasAlreadyOpen) {
        this.isOpen = true; // 즉시 설정하여 상태 연속성 유지
      }

      // 계산식 실행 및 데이터 검증 (브라우저 렌더링 완료 후)
      requestAnimationFrame(() => {
        // DOM 요소 준비 확인 후 계산 실행
        const projectCode = projectData['프로젝트 코드'];
        const financialCard = document.getElementById(`card-financial-${projectCode}`);

        if (financialCard) {
          this.calculateAmountFields(projectCode);
          this.calculateProfitFields(projectCode);
          // 검증 UI 완전 비활성화 - 일반 텍스트로 깔끔하게 표시
          // this.validateCalculatedFields(projectCode, projectData);

          // 기존 검증 아이콘 완전 제거
          this.removeAllValidationIcons();

          // 아코디언 내부의 모든 툴팁 초기화 (메모 툴팁 포함)
          this.initializeAccordionTooltips();

          // 계산서 메모 버튼 리스너 연결 (금액정보 카드) — 최신 메모는 getter로 제공
          if (this.fieldMemoButton) {
            this.fieldMemoButton.attachButtonListeners(financialCard, () => ({
              '계산서_메모': this.currentProject?.['계산서_메모'] || null,
            }));
          }

          // 프로젝트 잠금 상태 체크 및 버튼 업데이트
          this.updateEditButtonLockStatus(projectCode);

          // 새로 여는 경우에만 DOM 완성 후 isOpen 상태 설정
          if (!wasAlreadyOpen) {
            this.isOpen = true;
          }
        } else {
          // DOM이 준비되지 않은 경우 fallback으로 작은 지연 후 재시도
          setTimeout(() => {
            this.calculateAmountFields(projectCode);
            this.calculateProfitFields(projectCode);
            this.removeAllValidationIcons();
            this.initializeAccordionTooltips();

            // 프로젝트 잠금 상태 체크 및 버튼 업데이트
            this.updateEditButtonLockStatus(projectCode);

            if (!wasAlreadyOpen) {
              this.isOpen = true;
            }
          }, 50);
        }
      });

    } catch (error) {
      // 오류 처리: 렌더링 중 오류 발생 시 안전하게 복구
      logger.error('[아코디언] 렌더링 오류:', error);
      logger.error('[아코디언] 문제 데이터:', projectData);

      // 상태 복구
      this.isOpen = false;
      this.currentProject = null;

      // 사용자에게 알림 — 아코디언 표 관련 → 페이지 헤더
      if (window.showPageAlert) window.showPageAlert('아코디언을 열 수 없습니다. 데이터를 확인해주세요.', 'error');
      else this.showToast('아코디언을 열 수 없습니다. 데이터를 확인해주세요.', 'error');

      // 오류 발생 시 생성된 DOM 정리
      document.querySelectorAll('.accordion-row').forEach(row => row.remove());
      document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));
    }
  }

  /**
   * 아코디언 닫기
   */
  closeAccordion() {
    if (!this.isOpen) return;
    this.restorePortalMenus(true);

    // 편집 모드 정리
    this.cleanupEditMode();

    // 애니메이션으로 닫기
    this.accordionContainer.classList.add('accordion-slide-up');

    // 정리 작업을 한 번만 실행하도록 플래그 관리
    let cleanupExecuted = false;

    // 애니메이션 완료 후 콜백
    const handleAnimationEnd = () => {
      if (cleanupExecuted) return; // 중복 실행 방지
      cleanupExecuted = true;

      document.querySelectorAll('.accordion-row').forEach(row => row.remove());
      this.accordionContainer.classList.remove('show');
      this.accordionContainer.classList.remove('accordion-slide-up');
      this.accordionContainer.removeEventListener('animationend', handleAnimationEnd);

      // pending된 테이블 업데이트가 있으면 실행
      if (this.pendingTableUpdate && this.dataTable) {
        this.dataTable.draw(false);
        this.pendingTableUpdate = false;
        logger.debug('✅ [DataTable] pending 업데이트 실행 완료 (아코디언 닫힘)');
      }
    };

    this.accordionContainer.addEventListener('animationend', handleAnimationEnd, { once: true });

    // 안전장치: animationend가 발생하지 않을 경우를 대비한 timeout
    // 브라우저가 바쁘거나 백그라운드 탭일 때 애니메이션 이벤트가 누락될 수 있음
    setTimeout(() => {
      if (!cleanupExecuted) {
        logger.warn('[아코디언] animationend 이벤트 누락, 강제 정리 실행');
        handleAnimationEnd();
      }
    }, 1000);

    // 테이블 행 활성화 해제
    document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));

    this.isOpen = false;
    this.currentProject = null;
  }

  /**
   * 아코디언 내용 렌더링
   */
  renderAccordionContent(projectData, isCancelled = false) {
    const projectCode = projectData['프로젝트 코드'];
    const shellClass = isCancelled ? 'accordion-shell project-cancelled' : 'accordion-shell';

    this.accordionContainer.innerHTML = `
      <div class="${shellClass}" data-project-code="${projectCode}">
        <div class="row-details">
          <div class="card border-0 shadow-sm">
            <div class="card-body p-4">

              <!-- 프로젝트 정보 타이틀 -->
              <div class="row mb-3">
                <div class="col-12">
                  <div class="project-title-section" data-project-code="${projectCode}">
                    <div class="project-title-flex">
                      <div class="project-title-info" id="header-${projectCode}">
                        ${this.generateHeaderFields(projectCode, projectData, false)}
                      </div>
                      <div class="project-actions-container">
                        ${this.generateUnifiedEditButtons(projectCode, projectData)}
                        <span class="as-action-slot" data-project-code="${projectCode}">${this.generateAsRequestButton(projectCode)}</span>
                        ${this.generateInvoiceRequestButton(projectCode)}
                        ${this.generatePayerSplitButton(projectCode, projectData)}
                        ${this.generateNudgeButton(projectCode)}
                        ${this.generateCancelResumeButton(projectCode, projectData)}
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <!-- 5개 정보 카드를 가로로 배치 -->
              <div class="all-info-container">
                <div class="row">

                  <!-- 기본정보 카드 -->
                  <div class="col-xxl-2 col-xl-3 col-lg-4 col-md-6 info-card-column">
                    ${this.generateBasicInfoCard(projectCode, projectData)}
                  </div>

                  <!-- 공사정보 카드 -->
                  <div class="col-xxl-2 col-xl-3 col-lg-4 col-md-6 info-card-column">
                    ${this.generateConstructionInfoCard(projectCode, projectData)}
                  </div>

                  <!-- 금액정보 카드 -->
                  <div class="col-xxl-2 col-xl-3 col-lg-4 col-md-6 info-card-column">
                    ${this.generateFinancialInfoCard(projectCode, projectData)}
                  </div>

                  <!-- 수금정보 카드 -->
                  <div class="col-xxl-2 col-xl-3 col-lg-4 col-md-6 info-card-column">
                    ${this.generateCollectionInfoCard(projectCode, projectData)}
                  </div>

                  <!-- 손익정보 카드 -->
                  <div class="col-xxl-2 col-xl-3 col-lg-4 col-md-6 info-card-column">
                    ${this.generateProfitInfoCard(projectCode, projectData)}
                  </div>

                </div>
              </div>

              <!-- 하단 문서 정보 섹션 (문서 폴더 · 사업자등록증 · 수금 특이사항 · 시공 사진[관리자] 3~4등분) -->
              <div class="mt-3">
                <div class="row">
                  ${(() => {
                    // 시공 완료 사진 칸(관리자 전용)이 있으면 4등분, 없으면 기존 3등분
                    const cp = this.generateCasePhotosSection(projectData['프로젝트 코드']);
                    const col = cp ? 'col-md-3' : 'col-md-4';
                    return `
                  <div class="${col}">
                    ${this.generateDocumentSection(projectData)}
                  </div>
                  <div class="${col}">
                    ${this.generateInvoiceLicenseSection(projectData['프로젝트 코드'])}
                  </div>
                  <div class="${col}">
                    ${this.generateCollectionNotesSection(projectData)}
                  </div>
                  ${cp ? `<div class="col-md-3">${cp}</div>` : ''}`;
                  })()}
                </div>
              </div>

              <!-- 공사 일정(11-30 부장님) — 그룹웨어 공사 일정에서 이 공사에 이어진 메인·서브 일정, 작업량 합계, [일정 만들기] -->
              ${window.projectSchedule ? window.projectSchedule.sectionHtml(projectData['프로젝트 코드']) : ''}

            </div>
          </div>
        </div>
      </div>
    `;

    // 실시간 계산 이벤트 바인딩 (프로젝트별로 매번 새로 바인딩 필요)
    // 총액1 → 총액2, 결제금액 → 미수금 등의 계산 이벤트
    this.bindCalculationEvents(projectCode);

    // 사업자등록증 상태 lazy 조회 (있음/없음·열람 버튼·계산서 요청 게이트 채움)
    try {
      if (window.invoiceLicense && typeof window.invoiceLicense.onAccordionRendered === 'function') {
        window.invoiceLicense.onAccordionRendered(projectCode);
      }
    } catch (_) { /* noop */ }

    // 시공 완료 사진 칸 (관리자 전용) — 최근 접수·썸네일 lazy 조회
    try {
      if (window.casePhotos && typeof window.casePhotos.onAccordionRendered === 'function') {
        window.casePhotos.onAccordionRendered(projectCode);
      }
    } catch (_) { /* noop */ }

    // 공사 일정 칸(11-30) — 이 공사에 이어진 일정 lazy 조회
    try {
      if (window.projectSchedule && typeof window.projectSchedule.onAccordionRendered === 'function') {
        window.projectSchedule.onAccordionRendered(projectCode);
      }
    } catch (e) { logger.warn('[ProjectSchedule] 칸 불러오기 실패', e); }

    // 담당자에게 알리기(12-04, 관리자만) — 버튼 옆 '마지막 알림' 한 줄
    try {
      if (window.projectNudge && typeof window.projectNudge.onAccordionRendered === 'function') {
        window.projectNudge.onAccordionRendered(projectCode);
      }
    } catch (e) { logger.warn('[ProjectNudge] 마지막 알림 불러오기 실패', e); }
  }

  /**
   * 시공자 필드 포맷팅 (뷰모드): 3명 이상일 때 3번째부터 줄바꿈
   */
  formatConstructorField(constructorValue) {
    if (!constructorValue || constructorValue === '-') {
      return '-';
    }

    // 쉼표로 분리
    const names = constructorValue.split(',').map(n => escHtml(n.trim())).filter(n => n);   // 이스케이프 (2026-11-13)

    // 3명 이상이면 2명까지는 한 줄, 3번째부터 줄바꿈
    if (names.length >= 3) {
      const firstTwo = names.slice(0, 2).join(', ');
      const remaining = names.slice(2).join(', ');
      return `${firstTwo}, <br>${remaining}`;
    }

    // 2명 이하는 그대로
    return names.join(', ');
  }

  /**
   * 기본정보 카드 생성
   */
  generateBasicInfoCard(projectCode, rowData) {
    return `
      <div class="info-card compact-card" id="card-basic-${projectCode}">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h6 class="text-primary">
            <i class="fas fa-building me-1"></i>기본정보
          </h6>
          <div class="card-edit-buttons">
            ${this.generateEditButtons(projectCode, 'basic')}
          </div>
        </div>
        <div class="card-grid">
          <div class="compact-item">
            <small title="일을 맡긴 곳 — 거래처 유입이면 그 업체, 아니면 고객 상호(사업자명을 짧게)">거래처명</small>
            <div class="editable-value" data-field="거래처명">${this.partnerValueHtml(rowData['거래처명'])}</div>
          </div>
          ${this.bizNameItemHtml(rowData)}
          ${this.companyItemHtml(rowData)}
          <div class="compact-item">
            <small>발주처 담당자</small>
            <div class="editable-value" data-field="발주처 담당자">${escHtml(rowData['발주처 담당자'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>도급구분</small>
            <div class="editable-value" data-field="도급 구분">${escHtml(rowData['도급 구분'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>발주처 연락처</small>
            <div class="editable-value" data-field="발주처 연락처">${escHtml(rowData['발주처 연락처'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>시공자</small>
            <div class="editable-value" data-field="시공자">${this.formatConstructorField(rowData['시공자'])}</div>
          </div>
          <div class="compact-item">
            <small>발주처 이메일</small>
            <div class="editable-value" data-field="발주처 이메일">${escHtml(rowData['발주처 이메일'] || '-')}</div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 거래처명 표시 — 온라인·전화 같은 분류값은 회색 + '아직 이름 없음' 툴팁(업체 이름으로 읽혀서, 2026-10-28).
   * 글자는 그대로라 수정 칸 값(textContent)도 그대로.
   */
  partnerValueHtml(value) {
    const s = String(value ?? '').trim() || '-';
    const esc = s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    if (s === '-' || isPartnerName(s)) return esc;
    return `<span class="text-muted" title="아직 이름 없음 — 사업자명이 채워지면 그 상호로 자동으로 바뀝니다">${esc}</span>`;
  }

  /**
   * 기본정보 '사업자명' 칸. 나눠 내는 공사는 부담자 두 사람을 보여 주고 이 칸에서는 안 고침 —
   * 수정 칸으로 두면 화면 글자(두 사람)가 그대로 시트 사업자명에 저장됨. 사람별 상호는 [부담자 설정]에서 (2026-10-28).
   */
  /**
   * 내부 사업자 칸 — 관리자만 편집 (2026-11-18 KiKO, R4130-JSH 계기).
   * 사업자는 계산서 발행 법인·입금 통장을 정하고 바꾸면 코드 앞글자(G/R)도 바뀐다.
   * 관리자가 아니면 편집되지 않는 일반 칸으로 그려 저장 때 아예 보내지 않는다(서버도 같은 기준으로 막음).
   */
  companyItemHtml(rowData) {
    const label = `<small title="이 공사를 맡은 우리 쪽 사업자 (시트 '사업자' 칸) — 고객 상호는 사업자명">내부 사업자</small>`;
    const value = escHtml(rowData['사업자'] || '-');
    if (this.isAdminUser()) {
      return `<div class="compact-item">${label}
            <div class="editable-value" data-field="사업자">${value}</div>
          </div>`;
    }
    return `<div class="compact-item">${label}
            <div title="사업자는 관리자만 바꿀 수 있어요 — 계산서 발행 법인과 입금 통장이 함께 바뀌어서, 바꿔야 하면 경영지원에 요청해 주세요">${value}</div>
          </div>`;
  }

  bizNameItemHtml(rowData) {
    if (!isSplit(rowData)) {
      return `<div class="compact-item">
            <small title="사업자등록증 상호 (계산서 기준)">사업자명</small>
            <div class="editable-value" data-field="사업자명">${escHtml(rowData['사업자명'] || '-')}</div>
          </div>`;
    }
    const esc = (v) => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    return `<div class="compact-item">
            <small title="나눠 내는 공사 — 사람별 상호는 [부담자 설정]에서 바꿉니다">사업자명</small>
            <div title="나눠 내는 공사 — 사람별 상호는 [부담자 설정]에서 바꿉니다">${esc(bizDisplay(rowData))}</div>
          </div>`;
  }

  /**
   * 공사정보 카드 생성
   */
  generateConstructionInfoCard(projectCode, rowData) {
    return `
      <div class="info-card compact-card" id="card-construction-${projectCode}">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h6 class="text-success">
            <i class="fas fa-hammer me-1"></i>공사정보
          </h6>
          <div class="card-edit-buttons">
            ${this.generateEditButtons(projectCode, 'construction')}
          </div>
        </div>
        <div class="card-grid">
          <div class="compact-item">
            <small>공사구분</small>
            <div class="editable-value" data-field="공사 구분">${escHtml(rowData['공사 구분'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>공사확정</small>
            <div>${rowData['공사 확정'] ? this.formatDate(rowData['공사 확정']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>기계분류</small>
            <div class="editable-value" data-field="기계 분류">${escHtml(rowData['기계 분류'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>공사시작</small>
            <div class="editable-value" data-field="공사 시작">${rowData['공사 시작'] ? this.formatDate(rowData['공사 시작']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>브랜드</small>
            <div class="editable-value" data-field="브랜드">${escHtml(rowData['브랜드'] || '-')}</div>
          </div>
          <div class="compact-item">
            <small>공사종료</small>
            <div class="editable-value" data-field="공사 종료">${rowData['공사 종료'] ? this.formatDate(rowData['공사 종료']) : '-'}</div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 금액정보 카드 생성
   */
  generateFinancialInfoCard(projectCode, rowData) {
    // 총액2는 API에서 받은 값을 그대로 사용 (재계산하지 않음)
    const totalAmount = rowData['총액 2'] || rowData['총액2'] || rowData['총액'] || 0;
    const total2Value = parseFloat(totalAmount) || 0;
    // 총액2 값 설정

    return `
      <div class="info-card compact-card" id="card-financial-${projectCode}" data-card-type="financial">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h6 class="text-warning">
            <i class="fas fa-won-sign me-1"></i>금액정보
          </h6>
          <div class="card-edit-buttons">
            ${this.generateEditButtons(projectCode, 'financial')}
          </div>
        </div>
        <div class="card-grid">
          <div class="compact-item">
            <small>총액1</small>
            <div class="editable-value" data-field="총액 1">${rowData['총액 1'] ? this.formatCurrency(rowData['총액 1']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>부가세</small>
            <div class="editable-value" data-field="부가세" data-original-value="${this.unifiedBadgeSystem.vatBadge.normalizeStatus(rowData['부가세'])}">${this.unifiedBadgeSystem.createBadge('vat', rowData['부가세'])}</div>
          </div>
          <div class="compact-item">
            <small>총액2</small>
            <div class="editable-value calculated-field" data-field="총액 2" data-original-value="${total2Value}">${total2Value > 0 ? this.formatCurrency(total2Value) : '-'}</div>
          </div>
          <div class="compact-item compact-item--bill">
            <small>계산서</small>
            <div class="editable-value" data-field="계산서">${this.formatBillStatus(rowData)}${(() => {
              const m = String(rowData['계산서_메모'] || '').trim();
              return m ? ` <span class="memo-tooltip-trigger has-memo" data-bs-toggle="tooltip" data-bs-title="${this.escapeHTML(m)}" aria-label="계산서 메모 보기"><i class="fas fa-sticky-note text-success"></i></span>` : '';
            })()}</div>
            ${this.fieldMemoButton ? this.fieldMemoButton.createButton('계산서', projectCode, rowData['계산서_메모'] || null, 0, true) : ''}
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 계산서 정보 파싱
   * 형식: "일반-계약금, N입금-중도금, 카드-잔금"
   */
  parseBillStatus(billValue) {
    const result = {
      stages: {}  // { '계약금': '일반', '중도금': 'N입금', ... }
    };

    if (!billValue || billValue === '-' || billValue === '미발행') {
      logger.debug('[parseBillStatus] 빈 값 또는 미발행:', billValue);
      return result;
    }

    logger.debug('[parseBillStatus] 파싱 시작:', billValue);

    // 콤마로 분리된 각 항목 처리 — 두 형식 모두 지원 (2026-09-06):
    //  · 하이픈 "카테고리-단계" (사이트 편집기 산물, 예: "일반-잔금")
    //  · 단일 토큰 (레거시·수동, 실데이터 99%):
    //      계약금/중도금/잔금 → 그 단계 하나만(일반), N입금/카드결제/혼합 → 잔금 칸
    const items = billValue.split(',').map(s => s.trim()).filter(Boolean);

    items.forEach(item => {
      if (item.includes('-')) {
        const parts = item.split('-');
        const category = parts[0].trim();
        const stage = parts[1].trim();
        if (stage) result.stages[stage] = category || '일반';
      } else if (item === '계약금' || item === '중도금' || item === '잔금') {
        result.stages[item] = '일반';
      } else if (item === 'N입금') {
        result.stages['잔금'] = 'N입금';
      } else if (item === '카드결제') {
        result.stages['잔금'] = '카드';
      } else if (item === '혼합') {
        result.stages['잔금'] = '혼합';
      } else {
        logger.warn(`[parseBillStatus] 미지 토큰 무시: "${item}"`);
      }
    });

    logger.debug('[parseBillStatus] 파싱 결과:', result);
    return result;
  }

  /**
   * 계산서 카테고리에 따른 아이콘 반환
   */
  getBillStatusIcon(category, rowData = null, stage = '') {
    const iconMap = {
      '발행': { icon: 'fas fa-receipt text-primary', label: '세금계산서 발행' },
      '일반': { icon: 'fas fa-receipt text-primary', label: '세금계산서 발행' },
      '선발행': { icon: 'fas fa-receipt bill-preissued', label: '세금계산서 선발행 · 입금 대기' },
      'N입금': { icon: 'fas fa-sack-dollar text-secondary', label: '현금 입금 (계산서 불필요)' },
      '카드': { icon: 'fas fa-credit-card text-info', label: '카드결제 (영수증 자동)' },
      '미발행': { icon: 'fas fa-exclamation-triangle text-danger', label: '수금완료 · 세금계산서 미발행 (요청 필요)' },
      // '발행예정'(진행중·수금완료 전)은 액션 불필요 → 아이콘 미표시(노이즈 제거). Y요약 로직엔 유지.
      '기타': { icon: 'fas fa-circle-question text-warning', label: '특이 정산 (메모 참고)' },
      '확인필요': { icon: 'fas fa-circle-question text-warning', label: '특이 정산 (메모 참고)' },
      '혼합': { icon: 'fas fa-circle-question text-warning', label: '특이 정산 (메모 참고)' }
    };

    const info = iconMap[category];
    if (!info) return '';

    // 발행 → 수금 모드 테이블처럼 사업자·발행액 툴팁 + 슬랙 계산서 카드 바로가기(클릭).
    //   클릭은 ProjectTable 이 document 에 건 위임 핸들러(.bill-invoice-issued)가 처리하므로
    //   같은 클래스·data 속성만 내면 배선 불필요. rowData·stage 있을 때만 리치 렌더.
    if ((category === '발행' || category === '일반' || category === '선발행') && rowData && stage) {
      const code = String(rowData['프로젝트 코드'] || '').trim();
      const issued = billIssueDate(rowData, stage);
      const pl = payerLine(rowData, stage);   // 나눠 내는 공사: 이 칸 부담자 (없으면 '')
      const lines = [...(pl ? [pl] : []), billHeadline(rowData, stage), ...(issued ? [`발행일 ${issued}`] : []),
        ...billAmountLines(rowData, stage), '클릭 시 계산서 링크로 이동'];
      const title = this.escapeHTML(lines.join('\n'));
      return ` <span class="memo-tooltip-trigger bill-status bill-invoice-issued" role="button" tabindex="0" style="cursor:pointer;" data-invoice-code="${this.escapeHTML(code)}" data-invoice-stage="${this.escapeHTML(stage)}" data-bs-toggle="tooltip" data-bs-title="${title}" aria-label="${this.escapeHTML(lines.join(', '))}"><span class="bill-icon-spacer"></span><i class="${info.icon}"></i></span>`;
    }

    // 카드 → 사업자·결제액 참고 툴팁(상세 수수료 분해는 테이블 전용).
    if (category === '카드' && rowData && stage) {
      const amt = parseFloat(rowData[stage] || 0);
      const pl = payerLine(rowData, stage);
      // 나눠 내는 공사는 맨 위 사람 줄이 결제한 사람 — 시트 사업자명(한 사람 몫)은 붙이지 않음
      const biz = pl ? '' : String(rowData['사업자명'] || '').trim();
      const lines = [...(pl ? [pl] : []), '카드결제 (영수증 자동)'];
      if (biz) lines.push(biz);
      if (amt > 0) lines.push(`${stage} ${amt.toLocaleString()}원`);
      const title = this.escapeHTML(lines.join('\n'));
      return ` <span class="memo-tooltip-trigger bill-status" data-bs-toggle="tooltip" data-bs-title="${title}" aria-label="${this.escapeHTML(lines.join(', '))}"><span class="bill-icon-spacer"></span><i class="${info.icon}"></i></span>`;
    }

    // 나눠 내는 공사 ⚠️ = 그 사람 완납 + 계산서 없음/덜 나감 → 사람 줄 + 사람 기준 문구
    if (category === '미발행' && rowData && stage) {
      const note = splitBillNote(rowData, stage);
      if (note) {
        const lines = [payerLine(rowData, stage), note].filter(Boolean);
        const title = this.escapeHTML(lines.join('\n'));
        return ` <span class="memo-tooltip-trigger bill-status" data-bs-toggle="tooltip" data-bs-title="${title}" aria-label="${this.escapeHTML(lines.join(', '))}"><span class="bill-icon-spacer"></span><i class="${info.icon}"></i></span>`;
      }
    }

    return ` <span class="memo-tooltip-trigger bill-status" data-bs-toggle="tooltip" data-bs-title="${info.label}" aria-label="${info.label}"><span class="bill-icon-spacer"></span><i class="${info.icon}"></i></span>`;
  }

  /**
   * 수금정보 카드 생성
   */
  generateCollectionInfoCard(projectCode, rowData) {
    // 메모 데이터 및 금액 추출
    const memos = {
      계약금: rowData['계약금_메모'] || null,
      중도금: rowData['중도금_메모'] || null,
      잔금: rowData['잔금_메모'] || null
    };

    const amounts = {
      계약금: rowData['계약금'] || 0,
      중도금: rowData['중도금'] || 0,
      잔금: rowData['잔금'] || 0
    };

    // 계산서 단계별 상태 (금액 결합: 입금됐는데 미발행이면 ⚠️)
    const billStages = computeBillStagesFromColumns(rowData);

    // 메모 버튼 HTML 생성 (FieldMemoButton이 초기화되어 있을 때만)
    // UX 개선: 아코디언 내부에서는 항상 메모 버튼 표시 (금액 입력 중일 수 있음)
    const getMemoButton = (fieldName) => {
      if (!this.fieldMemoButton) return '';
      return this.fieldMemoButton.createButton(
        fieldName,
        projectCode,
        memos[fieldName],
        amounts[fieldName],
        true  // 아코디언 내부에서는 항상 편집 가능 (금액 입력 중일 수 있음)
      );
    };

    // 카드 생성 후 메모 버튼 이벤트 연결 (setTimeout으로 DOM 렌더링 후 실행)
    setTimeout(() => {
      const card = document.getElementById(`card-collection-${projectCode}`);
      if (card && this.fieldMemoButton) {
        // Getter 함수로 최신 메모 데이터 제공 (클로저 문제 해결)
        this.fieldMemoButton.attachButtonListeners(card, () => {
          return {
            '계약금_메모': this.currentProject?.['계약금_메모'] || null,
            '중도금_메모': this.currentProject?.['중도금_메모'] || null,
            '잔금_메모': this.currentProject?.['잔금_메모'] || null
          };
        });
      }
    }, 50);

    // 메모 필드 HTML 생성 (3단계 시각화 + 계산서 아이콘)
    // 1. 금액 없음 → 아이콘 없음
    // 2. 금액 있음 + 메모 없음 → 빈 아이콘 + 주황색 경고
    // 3. 금액 있음 + 메모 있음 → 채워진 아이콘 + 초록색
    // 4. 계산서 발행 → 해당 단계에 계산서 아이콘 표시
    const createMemoField = (fieldName, memoKey) => {
      const amount = AmountCalculator.safeParseCurrency(rowData[fieldName] || 0);
      const memo = memos[memoKey];
      const formattedAmount = this.formatCurrency(amount);
      // 계산서 단계별 아이콘 (🧾/💵/💳/⚠️미발행/❓혼합) — 발행/카드는 사업자·발행액 툴팁+링크.
      //   선발행(발행했는데 그 단계 입금 0·미수금 남음)은 주황 🧾 — 입금되면 자동으로 파랑(발행)
      const billCategory = isPreIssued(rowData, fieldName) ? '선발행' : billStages[fieldName];
      const billIcon = this.getBillStatusIcon(billCategory, rowData, fieldName);

      let valueMarkup;
      // 나눠 내는 공사(2026-10-19): 메모 툴팁은 실제 시트 메모 그대로(부담자 '◆' 줄은 메모에 기록됨).
      //   아직 안 낸 칸은 '-' 툴팁에 부담자 한 줄.
      const pLine = payerLine(rowData, fieldName);

      if (amount > 0) {
        const memoStatus = checkMemoStatus(memo);
        const tooltipText = memoStatus.isEmpty ? '메모를 작성해주세요' : this.escapeHTML(memo);
        const iconType = memoStatus.isEmpty ? 'far' : 'fas';
        const stateClass = memoStatus.isEmpty ? 'no-memo' : 'has-memo';
        const iconColorClass = 'text-success';  // 금액이 있으면 항상 초록색

        valueMarkup = `
          <span class="memo-value-wrapper">
            <span class="memo-amount-text">${formattedAmount}</span>
            <span class="memo-tooltip-trigger ${stateClass}" data-bs-toggle="tooltip" data-bs-title="${tooltipText}" aria-label="${memoStatus.isEmpty ? '메모를 작성해주세요' : '메모 보기'}">
              <i class="${iconType} fa-sticky-note ${iconColorClass}"></i>
            </span>
            ${billIcon}
          </span>
        `;
      } else if (pLine) {
        // 아직 안 낸 부담자 칸 — '-' 위에 마우스를 올리면 누가 얼마 낼지
        valueMarkup = `<span data-bs-toggle="tooltip" data-bs-title="${this.escapeHTML(pLine)}" aria-label="${this.escapeHTML(pLine)}">${formattedAmount}</span>${billIcon}`;
      } else {
        valueMarkup = `${formattedAmount}${billIcon}`;
      }

      return `
        <div class="editable-value" data-field="${fieldName}">
          ${valueMarkup}
        </div>
        ${getMemoButton(memoKey)}
      `;
    };

    // 나눠 내는 공사: 칸 이름은 그대로 두고 마우스를 올리면 그 칸 사람('임대인 이희승') — 이름을 붙이면
    //   길어서 금액·메모 아이콘이 밀려남(2026-10-20 사용자 지적)
    const stageTitle = (s) => {
      const p = getStagePayer(rowData, s);
      return p ? `<span title="${this.escapeHTML(payerLine(rowData, s))}">${s}</span>` : s;
    };

    return `
      <div class="info-card compact-card" id="card-collection-${projectCode}" data-card-type="collection">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h6 class="text-danger">
            <i class="fas fa-credit-card me-1"></i>수금정보
          </h6>
          <div class="card-edit-buttons">
            ${this.generateEditButtons(projectCode, 'collection')}
          </div>
        </div>
        <div class="card-grid">
          <div class="compact-item">
            <small>${stageTitle('계약금')}</small>
            <div class="editable-value-wrapper">
              ${createMemoField('계약금', '계약금')}
            </div>
          </div>
          <div class="compact-item">
            <small>미수금</small>
            <div class="editable-value calculated-field" data-field="미수금" data-original-value="${rowData['미수금'] || 0}">${(() => {
              const outstanding = rowData['미수금'] || 0;
              const numValue = parseFloat(outstanding) || 0;
              const colorClass = numValue === 0 ? 'text-success fw-semibold' : 'text-danger fw-semibold';
              const displayValue = this.formatCurrency(numValue);
              return `<span class="${colorClass}">${displayValue}</span>`;
            })()}</div>
          </div>
          <div class="compact-item">
            <small>${stageTitle('중도금')}</small>
            <div class="editable-value-wrapper">
              ${createMemoField('중도금', '중도금')}
            </div>
          </div>
          <div class="compact-item">
            <small>수금확인</small>
            <div class="editable-value" data-field="수금 확인" data-original-value="${this.unifiedBadgeSystem.collectionBadge.normalizeStatus(rowData['수금 확인'])}">${this.formatCollectionStatus(rowData['수금 확인'])}</div>
          </div>
          <div class="compact-item">
            <small>${stageTitle('잔금')}</small>
            <div class="editable-value-wrapper">
              ${createMemoField('잔금', '잔금')}
            </div>
          </div>
          <div class="compact-item">
            <small>수금날짜</small>
            <div class="editable-value" data-field="수금 날짜">${rowData['수금 날짜'] ? this.formatDate(rowData['수금 날짜']) : '-'}</div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 손익정보 카드 생성
   */
  generateProfitInfoCard(projectCode, rowData) {
    return `
      <div class="info-card compact-card" id="card-profit-${projectCode}">
        <div class="d-flex justify-content-between align-items-center mb-3">
          <h6 class="text-info">
            <i class="fas fa-chart-line me-1"></i>손익정보
          </h6>
          <div class="card-edit-buttons">
            ${this.generateEditButtons(projectCode, 'profit')}
          </div>
        </div>
        <div class="card-grid">
          <div class="compact-item">
            <small>제품대</small>
            <div class="editable-value" data-field="제품대">${rowData['제품대'] ? this.formatCurrency(rowData['제품대']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>도급비</small>
            <div class="editable-value" data-field="도급비">${rowData['도급비'] ? this.formatCurrency(rowData['도급비']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>자재비</small>
            <div class="editable-value" data-field="자재비">${rowData['자재비'] ? this.formatCurrency(rowData['자재비']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>기타비</small>
            <div class="editable-value" data-field="기타비">${rowData['기타비'] ? this.formatCurrency(rowData['기타비']) : '-'}</div>
          </div>
          <div class="compact-item">
            <small>마진율</small>
            <div class="editable-value calculated-field" data-field="마진율" data-original-value="${rowData['마진율'] || 0}">${(() => {
              // 원가 4칸이 모두 비면 시트 수식이 마진율 100%·순익=총액을 내는데, 초록으로 보이면 이익으로 읽힘
              //   → '원가 미입력'으로 표시(PC 점검 11-16). 값 자체(시트)는 그대로.
              if (this._costsAllEmpty(rowData)) return '<span class="text-muted">원가 미입력</span>';
              const marginRate = rowData['마진율'];
              // API에서 마진율 값이 있으면 사용, 없으면 계산
              if (marginRate !== undefined && marginRate !== null && marginRate !== '') {
                const numValue = parseFloat(marginRate) || 0;
                const colorClass = numValue > 0 ? 'text-success fw-semibold' :
                                   numValue < 0 ? 'text-danger fw-semibold' : 'text-muted';
                return `<span class="${colorClass}">${numValue.toFixed(1)}%</span>`;
              }
              // Fallback: 클라이언트에서 계산
              return this.calculateMarginRate(rowData);
            })()}</div>
          </div>
          <div class="compact-item">
            <small>순익</small>
            <div class="editable-value calculated-field" data-field="순익" data-original-value="${rowData['순익'] || 0}">${(() => {
              const netProfit = rowData['순익'];
              if (netProfit === undefined || netProfit === null) {
                return '-';
              }
              const numValue = parseFloat(netProfit) || 0;
              const colorClass = this._costsAllEmpty(rowData) ? 'text-muted' :
                                numValue > 0 ? 'text-success fw-semibold' :
                                numValue < 0 ? 'text-danger fw-semibold' : 'text-muted';
              const displayValue = numValue >= 0 ? this.formatCurrency(numValue) : `-${this.formatCurrency(Math.abs(numValue))}`;
              return `<span class="${colorClass}">${displayValue}</span>`;
            })()}</div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 통합 편집 버튼 생성 (아코디언 헤더용)
   */
  generateUnifiedEditButtons(projectCode, rowData) {
    const userRole = window.userRole || 'viewer';

    // viewer 권한은 편집 버튼 자체를 숨김
    if (userRole === 'viewer') {
      return '';
    }

    // 공사 취소 상태: 관리자만 편집 버튼 (계산서 발행 후 취소 등 사후 정정, 2026-10-16). 나머지는 숨김.
    //   서버(PUT /api/projects)도 같은 규칙 — 관리자 아니면 403.
    const collectionNotes = rowData?.['수금 관련 특이사항'] || '';
    const cancelled = !!collectionNotes && /공사\s*취소/.test(collectionNotes);
    if (cancelled && !this.isAdminUser()) {
      return '';
    }

    return `
      <div class="unified-edit-buttons me-2" data-project-code="${projectCode}">
        <button class="btn btn-outline-secondary btn-sm unified-edit-btn"
                data-project-code="${projectCode}"
                title="${cancelled ? '편집 (관리자 전용 — 취소된 공사)' : '편집'}">
          <i class="fas fa-edit"></i><span>편집</span>
        </button>
        <button class="btn btn-outline-success btn-sm unified-save-btn d-none"
                data-project-code="${projectCode}"
                title="저장">
          <i class="fas fa-check"></i><span>저장</span>
        </button>
        <button class="btn btn-outline-danger btn-sm unified-cancel-btn d-none"
                data-project-code="${projectCode}"
                title="취소">
          <i class="fas fa-times"></i><span>취소</span>
        </button>
      </div>
    `;
  }

  /**
   * 카드별 편집 버튼 생성 (통합 편집 모드로 전환하여 제거)
   */
  generateEditButtons(projectCode, cardType) {
    // 통합 편집 모드로 전환하므로 카드별 버튼은 비활성화
    return '';
  }

  /**
   * 취소/재개 버튼 생성
   */
  generateCancelResumeButton(projectCode, rowData) {
    // 조회 권한엔 단추를 만들지 않는다 — 서버(/api/project/cancel·resume)가 편집자 이상만 받아
    //   눌러도 권한 오류만 났음. 부담자 설정 단추와 같은 판정 (PC 점검 11-16)
    const role = window.userRole || 'viewer';
    if (!['editor', 'admin', 'super_admin'].includes(role)) return '';
    const collectionNotes = rowData['수금 관련 특이사항'] || '';
    const isCancelled = collectionNotes && /공사\s*취소/.test(collectionNotes);

    if (isCancelled) {
      return `
        <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn construction-resume-btn resume-construction-btn"
                data-project-code="${projectCode}"
                title="공사 재개">
          <i class="fas fa-play"></i><span>공사 재개</span>
        </button>
      `;
    } else {
      return `
        <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn construction-cancel-btn cancel-construction-btn"
                data-project-code="${projectCode}"
                title="공사 취소">
          <i class="fas fa-times"></i><span>공사 취소</span>
        </button>
      `;
    }
  }

  generateAsRequestButton(projectCode) {
    // 접수/완료 관리 버튼은 A/S 관리 모드에서만 노출한다.
    //   일반(프로젝트) 모드에서는 항상 'A/S 요청'만 — 일반 뷰에 접수/완료 관리
    //   버튼이 뜨면 문맥에 안 맞아 생뚱맞기 때문. (2026-08-31)
    const inst = window.__projectTableInstance;
    const asMode = !!(inst && inst._asModeActive);
    if (asMode) {
      const a = window.asView && window.asView.byCode && window.asView.byCode[String(projectCode || '').trim()];
      const st = a ? String(a['진행 상태'] || '').trim() : '';
      const asNo = a ? a['No'] : '';
      // 잘못 올린 요청을 닫는 [요청 취소] — 슬랙 A/S 카드와 같은 처리 (2026-11-16)
      const cancelBtn = `
      <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn"
              title="A/S 요청 취소 (${asNo})"
              onclick="window.asView && window.asView.openCancel('${asNo}')">
        <i class="fas fa-ban"></i><span>요청 취소</span>
      </button>`;
      if (st === '요청됨') {
        return `
      <button type="button" class="btn btn-primary btn-sm construction-action-btn"
              title="A/S 접수 (${asNo})"
              onclick="window.asView && window.asView.openAccept('${asNo}')">
        <i class="fas fa-clipboard-check"></i><span>A/S 접수</span>
      </button>${cancelBtn}
    `;
      }
      if (st === '접수 완료') {
        return `
      <button type="button" class="btn btn-success btn-sm construction-action-btn"
              title="A/S 조치 완료 (${asNo})"
              onclick="window.asView && window.asView.openComplete('${asNo}')">
        <i class="fas fa-flag-checkered"></i><span>A/S 완료</span>
      </button>${cancelBtn}
    `;
      }
    }
    // 일반 모드 / 무 A/S / 처리완료 → 새 A/S 요청
    return `
      <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn"
              title="이 현장 A/S 요청"
              onclick="window.asView && window.asView.openProjectRequest('${projectCode}')">
        <i class="fas fa-screwdriver-wrench"></i><span>A/S 요청</span>
      </button>
    `;
  }

  /**
   * 문서 섹션 생성 (통합 편집 모드 적용)
   */
  /**
   * 폴더 링크 HTML 렌더링.
   * - 폴더 ID 패턴이면 itgfolder:// 커스텀 프로토콜 (클라이언트 Explorer 직접 열기)
   * - 그 외 경로면 기존 API 경유
   */
  renderFolderLink(localPath, projectCode) {
    if (!localPath) return '폴더 경로가 설정되지 않았습니다.';
    // 휴대폰: itgfolder:// 는 윈도우 PC 탐색기 전용이라 안 열림 → 폴더 ID 면 구글 드라이브 웹으로 (2026-11-15)
    if (FOLDER_ID_RE.test(String(localPath).trim()) && window.matchMedia?.('(max-width: 767.98px)').matches) {
      const id = escHtml(String(localPath).trim());
      return `<a href="https://drive.google.com/drive/folders/${id}" target="_blank" rel="noopener"
                 class="text-decoration-none" style="color: #1d4ed8;">구글 드라이브에서 열기</a>`;
    }
    // 폴더 ID 패턴이면 itgfolder:// (탐색기 직접 열기) — 리드 페이지와 공용 유틸
    const itgLink = renderItgfolderLink(localPath, { text: '문서 폴더 열기' });
    if (itgLink) return itgLink;
    return `<a href="#" class="text-decoration-none folder-open-link" data-project-code="${escHtml(projectCode)}" style="color: #1d4ed8;">${escHtml(localPath)}</a>`;
  }

  /**
   * itgfolder:// 링크 클릭 감지 (프로토콜 미설치 시 설치 안내) — 공용 유틸로 이동 (utils/itgfolder.js).
   */
  bindItgfolderProtocolHandler() {
    bindItgfolderProtocolHandlerShared();
  }

  generateDocumentSection(rowData) {
    const localPath = (rowData['견적서 및 계약서 폴더 경로'] || '').trim();
    const projectCode = rowData['프로젝트 코드'];

    return `
      <div class="legacy-card mt-3 document-card ${localPath ? '' : 'document-card-empty'}">
        <div class="legacy-card-row">
          <div class="legacy-card-main">
            <span class="legacy-card-label">
              <i class="fab fa-google-drive me-2" style="color: #4285f4;"></i>
              문서 폴더
            </span>
            <div class="editable-value" data-field="견적서 및 계약서 폴더 경로" data-original-value="${escHtml(localPath)}">
              ${this.renderFolderLink(localPath, projectCode)}
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 사업자등록증 섹션 — 문서 카드 (2026-09-01, 2026-09-02 편집 게이트화).
   * 일반 모드: 상태만 노출(있음=열기 링크 / 없음 / 불필요). 업로드·삭제는 **편집 모드에서만**
   *   (다른 필드와 동일한 편집 게이트) — `.il-edit-controls` 는 기본 숨김, 편집 진입 시 표시.
   *   있으면 [삭제], 없으면 [업로드] (내용은 onAccordionRendered→_applyStatus 가 채움).
   * 세금계산서 요청 버튼은 상단 액션바(generateInvoiceRequestButton).
   */
  generateInvoiceLicenseSection(projectCode) {
    const code = String(projectCode || '').trim();
    if (!code) return '';
    return `
      <div class="legacy-card mt-3 invoice-license-card" data-il-code="${code}">
        <div class="legacy-card-row" style="flex-wrap:wrap;">
          <div class="legacy-card-main" style="flex-wrap:wrap; gap:8px;">
            <span class="legacy-card-label">
              <i class="fas fa-file-invoice me-2" style="color:#0d6efd;"></i>사업자등록증
            </span>
            <span class="il-status" data-il-status="${code}"
                  style="display:inline-flex; align-items:center; padding:3px 10px; border-radius:12px;
                         background:#eef0f2; color:#4b5563;">확인 중…</span>
            <span class="il-edit-controls" data-il-edit="${code}"
                  style="display:none; gap:8px; align-items:center; flex-wrap:wrap;"></span>
            <input type="file" data-il-file="${code}" accept="image/*,.pdf,.heic" style="display:none;"
                   onchange="window.invoiceLicense && window.invoiceLicense.onFilePicked('${code}', this)">
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 시공 완료 사진 칸 — 문서 카드 줄의 4번째 칸 (2026-10-12, 관리자 전용).
   * 사진·작업지시서 업로드 + [글 요청] → 평일 아침 Claude 예약 작업이 초안 작성.
   * 사진은 화면에 띄우지 않는다(드라이브 문서 폴더/시공사례 에서 확인). 내용은 CasePhotos.js 가 채운다.
   */
  generateCasePhotosSection(projectCode) {
    const code = String(projectCode || '').trim();
    const role = window.userRole || 'viewer';
    if (!code || (role !== 'admin' && role !== 'super_admin')) return '';
    return `
      <div class="legacy-card mt-3 case-photos-card" data-cp-card="${code}">
        <div class="legacy-card-row" style="flex-wrap:wrap;">
          <div class="legacy-card-main" style="flex-wrap:wrap; gap:8px;">
            <span class="legacy-card-label">
              <i class="fas fa-camera me-2" style="color:#1c7ed6;"></i>시공 사진
            </span>
            <span data-cp-body="${code}" style="display:inline-flex; flex-wrap:wrap; gap:6px; align-items:center;">
              <span style="color:#adb5bd;">확인 중…</span>
            </span>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 세금계산서 요청 버튼 — 상단 액션바 (A/S 요청과 나란히, 2026-09-02).
   * data-il-invoice 로 게이트(등록증 미보유 시 눌러도 안내 모달)는 onAccordionRendered→_applyStatus·openInvoiceModal 가 처리.
   * invoice-request-btn 클래스로 편집 모드 시 숨김 대상.
   */
  generateInvoiceRequestButton(projectCode) {
    const code = String(projectCode || '').trim();
    if (!code) return '';
    return `
      <button type="button" class="btn btn-outline-primary btn-sm construction-action-btn invoice-request-btn" data-il-invoice="${code}"
              title="세금계산서 발행 요청"
              onclick="window.invoiceLicense && window.invoiceLicense.openInvoiceModal('${code}')">
        <i class="fas fa-file-invoice"></i><span>세금계산서 요청</span>
      </button>
    `;
  }

  /**
   * 부담자 설정 버튼 — 한 공사를 여러 사람이 나눠 낼 때(임대인·임차인, 한 법인의 두 사업자, 병원·원장 등)
   * 부담자 입력 (2026-10-19, 편집자 이상 = 매니저도). 이미 나눠 내는 공사면 사람 수 표시.
   * invoice-request-btn 클래스 → 편집 모드 때 함께 숨김.
   */
  generatePayerSplitButton(projectCode, projectData = {}) {
    const code = String(projectCode || '').trim();
    const role = window.userRole || 'viewer';
    if (!code || !['editor', 'admin', 'super_admin'].includes(role)) return '';
    const n = Object.keys(stagePayers(projectData || {})).length;
    return `
      <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn invoice-request-btn"
              title="한 공사를 여러 사람이 나눠 낼 때 누가 얼마를 내는지 설정 (임대인·임차인 등)"
              onclick="window.invoiceLicense && window.invoiceLicense.openPayerModal('${code}')">
        <i class="fas fa-people-arrows"></i><span>부담자 설정${n ? ` (${n})` : ''}</span>
      </button>
    `;
  }

  /**
   * 담당자에게 알리기 버튼 — 관리자(admin·super_admin)에게만 (2026-12-04 SB 제안·부장님 결정).
   * 총액이 안 맞거나 계산서를 안 끊었거나 수금이 늦은 공사를 담당자 슬랙 개인 메시지로 알린다(창은 ProjectNudge.js).
   * 요청 묶음([A/S 요청]·[세금계산서 요청]·[부담자 설정], 뒤에 [작업지시서] 예정)과 따로 [편집] 뒤에 둔다.
   * 옆 글자(nudge-last)는 '마지막 알림 날짜·사유' — ProjectNudge.onAccordionRendered 가 채운다.
   */
  generateNudgeButton(projectCode) {
    const code = String(projectCode || '').trim();
    if (!code || !this.isAdminUser()) return '';
    return `
      <span class="nudge-action-slot" data-nudge-slot="${escHtml(code)}">
        <button type="button" class="btn btn-outline-secondary btn-sm construction-action-btn nudge-btn"
                title="계산서 발행·수금·금액 확인을 이 공사 담당자에게 슬랙으로 알립니다 (관리자만 보임)"
                onclick="window.projectNudge ? window.projectNudge.open('${escHtml(code)}') : alert('알리기 기능을 아직 불러오지 못했습니다. 화면을 새로 고친 뒤 다시 눌러 주세요.')">
          <i class="fas fa-bell" aria-hidden="true"></i><span>담당자에게 알리기</span>
        </button>
        <span class="nudge-last" data-nudge-last="${escHtml(code)}" hidden></span>
      </span>
    `;
  }

  /**
   * 외부(부담자 설정 등)에서 바뀐 필드를 테이블 행·열린 아코디언에 반영 (2026-10-19).
   */
  applyExternalFields(projectCode, fields) {
    try {
      const table = window.projectListApp?.components?.table?.table || this.dataTable;
      if (!table || !fields) return;
      const idx = table.rows().indexes().toArray()
        .find((i) => (table.row(i).data() || {})['프로젝트 코드'] === projectCode);
      if (idx === undefined) return;
      const row = table.row(idx);
      const data = { ...row.data(), ...fields };
      row.data(data).invalidate().draw(false);
      if (this.isOpen && this.currentProject?.['프로젝트 코드'] === projectCode) {
        this.currentProject = { ...this.currentProject, ...fields };
        this.reopenAccordion(projectCode, data);
      }
    } catch (e) {
      logger.error('[applyExternalFields] 오류:', e);
    }
  }

  /**
   * 수금 특이사항 섹션 생성 (통합 편집 모드 적용)
   */
  generateCollectionNotesSection(rowData) {
    const notes = (rowData['수금 관련 특이사항'] || '').trim();

    return `
      <div class="legacy-card mt-3 collection-card ${notes ? '' : 'collection-card-empty'}">
        <div class="legacy-card-row">
          <div class="legacy-card-main">
            <span class="legacy-card-label">
              <i class="fas fa-sticky-note me-2 text-success"></i>
              수금 특이사항
            </span>
            <div class="editable-value" data-field="수금 관련 특이사항" data-original-value="${escHtml(notes)}">
              ${notes ? escHtml(notes) : '특이사항이 없습니다.'}
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * 실시간 계산 이벤트 바인딩
   */
  bindCalculationEvents(projectCode) {

    // 총액1 입력 시 실시간 계산 (자체 구현)
    this.accordionContainer.addEventListener('input', (e) => {
      const target = e.target;
      if (!target.matches('input[data-field="총액1"], input[data-field="총액 1"]')) return;

      // 모던 모듈 자체 계산 로직 사용
      this.calculateTotal2FromTotal1(projectCode, e.target.value);
    });

    // 계약금, 중도금, 잔금 입력 시 미수금 실시간 계산 (순수 모던 구현)
    this.accordionContainer.addEventListener('input', (e) => {
      const target = e.target;
      if (!target.matches('input[data-field="계약금"], input[data-field="중도금"], input[data-field="잔금"]')) return;
      const fieldName = e.target.getAttribute('data-field');

      // 트리거된 필드 추적 (잔금 입력 시 수금확인 자동 설정용)
      this.lastTriggeredField = fieldName;

      // 모던 모듈 자체 미수금 계산 로직 사용
      setTimeout(() => {
        this.calculateOutstandingAmount(projectCode);
      }, 100);
    });

    // 총액2는 calculated-field이므로 input 이벤트가 없음 (총액1 + 부가세로 자동 계산됨)
  }

  /**
   * 카드 이벤트 바인딩
   */
  bindCardEvents() {
    // === 통합 편집 버튼 이벤트 ===

    // 통합 편집 버튼 클릭
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.unified-edit-btn')) return;
      const target = e.target.closest('.unified-edit-btn');
      const projectCode = target.dataset.projectCode;
      this.enableUnifiedEditMode(projectCode);
    });

    // 통합 저장 버튼 클릭
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.unified-save-btn')) return;
      const target = e.target.closest('.unified-save-btn');
      const projectCode = target.dataset.projectCode;
      this.saveAllChanges(projectCode);
    });

    // 통합 취소 버튼 클릭
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.unified-cancel-btn')) return;
      const target = e.target.closest('.unified-cancel-btn');
      const projectCode = target.dataset.projectCode;
      // 고친 칸이 있을 때만 묻는다(PC 점검 11-16 — [저장] 바로 옆이라 잘못 누르기 쉬움)
      if (!this._confirmDiscardEdits('편집을 취소하면')) return;
      this.cancelAllChanges(projectCode);
    });

    // === 개별 카드 편집 이벤트 제거됨 - 통합 편집 모드만 사용 ===
    // .edit-card-btn, .save-card-btn, .cancel-card-btn 이벤트 리스너 완전 제거
    // generateEditButtons()가 빈 문자열을 반환하므로 버튼 자체가 렌더링되지 않음

    // 공사 취소 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      const target = e.target.closest('.cancel-construction-btn');
      if (!target) return;
      const projectCode = target.dataset.projectCode;
      this.cancelConstruction(projectCode);
    });

    // 공사 재개 버튼 이벤트 (취소 상태에서)
    this.accordionContainer.addEventListener('click', (e) => {
      const target = e.target.closest('.resume-construction-btn');
      if (!target) return;
      const projectCode = target.dataset.projectCode;
      this.resumeConstruction(projectCode);
    });

    // 폴더 열기 링크 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      const target = e.target.closest('.folder-open-link');
      if (!target) return;

      e.preventDefault(); // 기본 링크 동작 방지
      logger.debug('[폴더 열기] 링크 클릭됨:', target);

      const projectCode = target.dataset.projectCode;
      logger.debug('[폴더 열기] 프로젝트 코드:', projectCode);

      if (!projectCode) {
        logger.error('[폴더 열기] 프로젝트 코드가 없습니다');
        this.showMessage('프로젝트 코드를 찾을 수 없습니다.', 'error');
        return;
      }

      this.openFolder(projectCode);
    });

    // 폴더 편집 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.edit-folder-btn')) return;
      const target = e.target.closest('.edit-folder-btn');
      const documentCard = target.closest('.document-card');
      this.toggleFolderEditMode(documentCard, true);
    });

    // 폴더 저장 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.save-folder-btn')) return;
      const target = e.target.closest('.save-folder-btn');
      const documentCard = target.closest('.document-card');
      this.saveFolderPath(documentCard);
    });

    // 폴더 취소 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.cancel-folder-btn')) return;
      const target = e.target.closest('.cancel-folder-btn');
      const documentCard = target.closest('.document-card');
      this.toggleFolderEditMode(documentCard, false);
    });

    // 메모 편집 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.edit-notes-btn')) return;
      const target = e.target.closest('.edit-notes-btn');
      const collectionCard = target.closest('.collection-card');
      this.toggleNotesEditMode(collectionCard, true);
    });

    // 메모 저장 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.save-notes-btn')) return;
      const target = e.target.closest('.save-notes-btn');
      const collectionCard = target.closest('.collection-card');
      this.saveCollectionNotes(collectionCard);
    });

    // 메모 취소 버튼 이벤트
    this.accordionContainer.addEventListener('click', (e) => {
      if (!e.target.closest('.cancel-notes-btn')) return;
      const target = e.target.closest('.cancel-notes-btn');
      const collectionCard = target.closest('.collection-card');
      this.toggleNotesEditMode(collectionCard, false);
    });


    // 키보드: 예전 카드별 Enter 저장·Esc 취소 처리기는 뺐다(PC 점검 11-16).
    //   카드별 저장이 없어진 뒤로 Enter 를 누르면 "개별 카드 저장은 더 이상 지원되지 않습니다" 경고 창이 뜨고,
    //   글 칸 줄바꿈·여러 개 고르기 단추 Enter 까지 막혔으며, Esc 는 코드 자리에 객체를 넘겨 오류가 났음.
    //   저장은 위 [저장] 하나로만 한다.

    // 클릭 외부 감지 - 통합 편집 시스템에서는 외부 클릭 시 자동 저장하지 않음
    // 사용자가 명시적으로 "저장" 또는 "취소" 버튼을 클릭해야 함
    // 중복 등록 방지
    if (!this.documentClickHandler) {
      this.documentClickHandler = (e) => {
        if (!this.isOpen) return;

        // 테이블 관련 요소 클릭은 제외 (이벤트 버블링 방지)
        const isTableClick = e.target.closest('table, tbody, tr, td, .dataTables_wrapper');
        if (isTableClick) return;

        // 아코디언 내부 클릭인지 확인
        // 통합 편집 시스템에서는 외부 클릭 시 아무 동작 안 함 (명시적 저장/취소만 허용)
      };
      document.addEventListener('click', this.documentClickHandler);
    }
  }

  /**
   * 카드 편집 모드 활성화 (레거시 동일)
   */
  enableCardEditing(projectCode, cardType) {
    const card = document.getElementById(`card-${cardType}-${projectCode}`);

    // 권한이 없는 카드는 워터마크만 추가하고 편집 모드 진입하지 않음
    const userRole = window.userRole || 'viewer';
    if (!this.canEditCard(cardType, userRole)) {
      // 워터마크만 추가
      if (!card.querySelector('.readonly-watermark')) {
        const watermark = document.createElement('div');
        watermark.className = 'readonly-watermark';
        watermark.innerHTML = '<i class="fas fa-lock"></i>';
        card.insertBefore(watermark, card.firstChild);
        card.classList.add('readonly-card');
      }
      return; // 편집 모드 진입 중단
    }

    // 편집 모드 클래스 추가
    card.classList.add('editing');

    // 편집 가능한 필드들을 입력 필드로 변환
    card.querySelectorAll('.editable-value').forEach((element, index) => {
      const field = element;
      const fieldName = field.dataset.field;
      // 현재 값 가져오기 - 모든 필드 통일 처리
      let currentValue = field.textContent.trim();

      // textContent가 빈 값이면 기존 input에서 값 추출 시도 (모든 필드 타입)
      if (!currentValue || currentValue === '') {
        const existingInput = field.querySelector('input, textarea, select');
        if (existingInput) {
          if (existingInput.type === 'checkbox') {
            currentValue = existingInput.checked ? '별도' : '없음';
          } else {
            currentValue = existingInput.value || '';
          }
        }

        // 그래도 값이 없으면 프로젝트 데이터에서 가져오기
        if (!currentValue || currentValue === '') {
          const originalData = this.currentProject;
          currentValue = originalData[fieldName] || '';
        }
      }

      // 원본 값 저장 (취소 시 복원용)
      // 부가세, 수금확인은 HTML 템플릿에서 data-original-value가 이미 설정되어 있음
      // 나머지 필드는 현재 화면에 표시된 HTML을 저장 (인풋 생성 전)
      const hasInput = field.querySelector('input, textarea, select');
      if (!hasInput) {
        // 텍스트 상태인 경우만 원본값 저장
        if (fieldName !== '부가세' && fieldName !== '수금 확인') {
          // 현재 화면에 표시된 텍스트 또는 HTML 저장
          field.dataset.originalValue = field.innerHTML;
        }
      }

      // 계산 필드인지 확인 (편집하지 않음)
      const isCalculatedField = this.isCalculatedField(fieldName);

      if (isCalculatedField) {
        // 계산 필드는 편집하지 않고 현재 값 유지하지만, 편집 시작 시점의 원본 HTML 저장
        const originalHTML = field.innerHTML;
        field.setAttribute('data-edit-original-value', originalHTML);        return;
      }

      // 필드 타입에 따른 입력 요소 생성
      const inputElement = this.createInputElement(fieldName, currentValue);
      field.innerHTML = inputElement;
    });

    // 실시간 콤마 포맷팅 이벤트 리스너 추가 (레거시 동일)
    card.querySelectorAll('.money-field').forEach((element, index) => {
      const input = element;

      // 입력 시 실시간 콤마 포맷팅
      input.addEventListener('input', (e) => {
        let cursorPosition = e.target.selectionStart;
        let value = e.target.value.replace(/[^0-9]/g, '');
        let beforeCommas = (e.target.value.substring(0, cursorPosition).match(/,/g) || []).length;

        if (value) {
          let formattedValue = parseInt(value).toLocaleString('ko-KR');
          e.target.value = formattedValue;

          // 커서 위치 재조정 (콤마 추가/제거에 따른)
          let afterCommas = (formattedValue.substring(0, cursorPosition).match(/,/g) || []).length;
          let newPosition = cursorPosition + (afterCommas - beforeCommas);
          e.target.setSelectionRange(newPosition, newPosition);
        } else {
          e.target.value = '';
        }
      });

      // 포커스 시 선택 (레거시 동일)
      input.addEventListener('focus', (e) => {
        setTimeout(() => e.target.select(), 50);
      });

      // 페이스트 이벤트 처리
      input.addEventListener('paste', (e) => {
        setTimeout(() => {
          let value = e.target.value.replace(/[^0-9]/g, '');
          if (value) {
            e.target.value = parseInt(value).toLocaleString('ko-KR');
          }
        }, 10);
      });
    });

    // textarea 이벤트 처리 (레거시 동일)
    card.querySelectorAll('textarea.inline-edit-input').forEach((element, index) => {
      const textarea = element;

      // 자동 높이 조절
      textarea.addEventListener('input', function() {
        this.style.height = 'auto';
        this.style.height = this.scrollHeight + 'px';
      });
    });

    // Financial 카드 편집 시작 시, Collection 카드의 미수금 필드에도 원본값 저장
    if (cardType === 'financial') {
      const collectionCard = document.getElementById(`card-collection-${projectCode}`);
      if (collectionCard) {
        const outstandingField = collectionCard.querySelector('.editable-value[data-field="미수금"]');
        if (outstandingField && !outstandingField.getAttribute('data-edit-original-value')) {
          const originalHTML = outstandingField.innerHTML;
          outstandingField.setAttribute('data-edit-original-value', originalHTML);        }
      }
    }

    // 자동 계산 트리거 이벤트 리스너 추가 (레거시 동일)
    this.addCalculationEventListeners(card, projectCode);

    // 버튼 상태 변경 및 애니메이션 (통합 편집 모드에서는 스킵)
    // === 개별 카드 버튼 참조 제거됨 - 통합 편집 모드만 사용 ===
    // .edit-card-btn, .save-card-btn, .cancel-card-btn 제거됨

    // 🆕 EditState 업데이트 (카드 레벨 통합 이벤트 핸들러)
    // 중복 등록 방지: 이미 리스너가 등록되어 있으면 스킵
    if (this.editState && this.editState.isActive && !card.dataset.editstateListenerAttached) {
      // 공통 핸들러 함수 (input/change 이벤트 모두 처리)
      const updateEditState = (e) => {
        // 편집 가능한 필드에서 발생한 이벤트만 처리
        const editableField = e.target.closest('.editable-value');
        if (editableField && editableField.dataset.field) {
          const fieldName = editableField.dataset.field;
          let value;

          // 필드 타입에 따른 값 추출
          if (e.target.type === 'checkbox') {
            value = e.target.checked ? 'true' : 'false';
          } else if (e.target.classList.contains('money-field')) {
            // 금액 필드: 콤마 제거 후 저장
            value = e.target.value.replace(/,/g, '');
          } else {
            value = e.target.value;
          }

          // EditState에 필드 업데이트 기록
          this.editState.updateField(fieldName, value);
          logger.debug(`[EditState] ${fieldName} 업데이트:`, value);
        }
      };

      // 이벤트 위임: input과 change 이벤트 모두 처리
      card.addEventListener('input', updateEditState, { capture: true });
      card.addEventListener('change', updateEditState, { capture: true }); // 날짜, 체크박스 등

      // 리스너 등록 완료 플래그
      card.dataset.editstateListenerAttached = 'true';
      logger.debug(`[EditState] 카드 input/change 리스너 등록 완료: ${cardType}`);
    }

    // 날짜 필드 생성이 완료된 후 공사 시작일/종료일 검증 설정
    setTimeout(() => {
      this.setupDateRangeValidationForCard(projectCode, cardType);
    }, 150);
  }

  /**
   * 카드의 공사 시작일/종료일 검증 설정
   */
  setupDateRangeValidationForCard(projectCode, cardType) {
    const card = document.getElementById(`card-${cardType}-${projectCode}`);
    if (!card) return;

    // 시작일과 종료일 입력 필드 찾기
    const startDateInput = card.querySelector('input[data-date-type="start"]');
    const endDateInput = card.querySelector('input[data-date-type="end"]');

    if (!startDateInput || !endDateInput) return;

    // 이미 이벤트가 설정되어 있는지 확인 (중복 방지)
    if (startDateInput._dateValidationSet || endDateInput._dateValidationSet) {
      return;
    }

    // 시작일 변경 시 종료일의 최소값 설정
    const startChangeHandler = () => {
      if (startDateInput.value) {
        endDateInput.min = startDateInput.value;

        // 현재 종료일이 시작일보다 이른 경우 초기화
        if (endDateInput.value && endDateInput.value < startDateInput.value) {
          endDateInput.value = '';
        }
      } else {
        // 시작일이 비어있으면 min 제거
        endDateInput.removeAttribute('min');
      }
    };
    startDateInput.addEventListener('change', startChangeHandler);
    startDateInput._dateValidationSet = true;

    // 종료일은 검증 플래그만 설정 (시작일 제한 없음)
    endDateInput._dateValidationSet = true;

    // 초기 로드 시 min 설정
    if (startDateInput.value) {
      endDateInput.min = startDateInput.value;
    }
  }

  /**
   * 드롭다운 필드 옵션 반환 (레거시 동일)
   */
  getDropdownOptions(fieldName) {
    const dropdownOptions = {
      // 기본 정보 카드
      '사업자': ['글로벌', '글로벌그룹'],
      '도급 구분': ['외주', '내부', '일당', '기타'],

      // 공사 정보 카드
      '공사 구분': ['설치', '이전', '세척', '철거', 'A/S', '판매', '매입', '기타'],
      '기계 분류': ['신품', '중고', '기존제품', '기타'],
      '브랜드': ['LG', '삼성', '캐리어', 'FCU', '덕트', '기타'],
      '계약 형태': ['일반', '리스', '렌탈', '기타'],

      // 시공자 옵션 - DB에서 로드 (window.__CONSTRUCTORS_CACHE__),
      // 캐시가 없을 때만 아래 하드코딩 폴백 사용 (시드 데이터와 일치)
      '시공자': (window.__CONSTRUCTORS_CACHE__) ? window.__CONSTRUCTORS_CACHE__ : {
        categories: [
          { name: '메인', options: ['고승빈', '구상모', '노성현', '남진열', '최태식', '한현규', '현재호'] },
          { name: '서브', options: ['김재광', '박성준', '우성덕트', '송파팀장'] },
          { name: '내부', options: ['아이티', '김종연', '김태현', '일당'] },
          { name: '세척', options: ['김석홍'] }
        ]
      },

      // 계산서 옵션 - 카테고리별 구조화 (각 단계=1카테고리, 카테고리는 여러 단계 가능, 총 3개까지)
      '계산서': {
        categories: [
          { name: '발행', options: ['계약금', '중도금', '잔금'] },
          { name: 'N입금', options: ['계약금', '중도금', '잔금'] },
          { name: '카드', options: ['계약금', '중도금', '잔금'] }
        ],
        special: ['미발행']
      }
    };

    return dropdownOptions[fieldName] || null;
  }

  /**
   * 계산서 드롭다운 생성 (카테고리별 체크박스)
   */
  createBillStatusDropdown(fieldName, currentValue, dropdownOptions) {
    const dropdownId = `bill-status-${Math.random().toString(36).substr(2, 9)}`;

    // 현재 값 파싱
    // 형식: "현금결제-계약금, N입금-중도금, 카드결제-잔금"
    const selectedItems = {};  // { '현금결제-계약금': true, 'N입금-중도금': true }
    let isMibalhaeng = false;
    // (2026-09-07) 단계별 컬럼(source of truth)에서 복원 — Y는 요약값이라 per-stage 파싱 불가.
    //   계약금/중도금/잔금 계산서 컬럼값(발행/N입금/카드)을 체크박스로 복원.
    //   미발행/확인필요/공란 → 미체크.
    const _p = this.currentProject || {};
    BILL_STAGES.forEach((stage) => {
      const tok = normalizeToken(_p[BILL_STAGE_COL[stage]]);
      if (tok === '발행') selectedItems[`발행-${stage}`] = true;
      else if (tok === 'N입금') selectedItems[`N입금-${stage}`] = true;
      else if (tok === '카드') selectedItems[`카드-${stage}`] = true;
    });

    // 표시할 텍스트
    const displayText = currentValue && currentValue !== '-' ? currentValue : '선택';

    // 미발행 옵션 (맨 위에 표시)
    const specialHtml = `
      <li class="p-0">
        <label class="d-flex align-items-center w-100 m-0 cursor-pointer" style="padding: 0.5rem 0.75rem; gap: 0.5rem; border-bottom: 2px solid #dee2e6;">
          <span style="font-size: 0.875rem;">미발행</span>
          <input class="form-check-input m-0 bill-special-checkbox" type="checkbox" value="미발행"
                 ${isMibalhaeng ? 'checked' : ''}>
        </label>
      </li>
    `;

    // 카테고리별 체크박스 HTML 생성 (한 줄로)
    const categoryHtml = dropdownOptions.categories.map((category, catIndex) => `
      <li class="p-0 bill-category-group" data-category="${category.name}">
        <div style="display: flex; align-items: center; padding: 0.5rem 0.75rem; gap: 0.75rem;">
          <strong style="font-size: 0.8125rem; color: #495057; min-width: 60px;">[${category.name}]</strong>
          <div style="display: flex; gap: 0.75rem; flex: 1;">
            ${category.options.map(option => {
              const itemKey = `${category.name}-${option}`;
              // 나눠 내는 공사: 이름표는 칸 이름 그대로(10-19 결정 — '계약금(임대인)'은 줄바꿈), 사람은 마우스 올릴 때만
              const payer = getStagePayer(_p, option);
              return `
                <label class="d-flex align-items-center m-0 cursor-pointer" style="gap: 0.25rem;"
                       ${payer ? `title="${this.escapeHTML(payerTitle(payer))}"` : ''}>
                  <span style="font-size: 0.8125rem; white-space: nowrap;">${option}</span>
                  <input class="form-check-input m-0 bill-stage-checkbox" type="checkbox"
                         value="${option}"
                         data-category="${category.name}"
                         data-item-key="${itemKey}"
                         ${selectedItems[itemKey] ? 'checked' : ''}>
                </label>
              `;
            }).join('')}
          </div>
        </div>
      </li>
    `).join('');

    return `
      <div class="dropdown multi-select-dropdown inline-edit-input" data-field="${fieldName}">
        <button class="form-select form-select-sm dropdown-toggle text-start multi-select-btn"
                type="button" id="${dropdownId}" data-bs-toggle="dropdown"
                data-bs-auto-close="outside"
                data-bs-boundary="viewport"
                aria-expanded="false"
                style="height: auto; white-space: normal; padding-top: 0.375rem; padding-bottom: 0.375rem;">
          <span class="selected-text">${displayText}</span>
        </button>
        <ul class="dropdown-menu bill-status-dropdown" aria-labelledby="${dropdownId}"
            style="max-width: 400px; min-width: 300px; z-index: 9999;">
          ${specialHtml}
          ${categoryHtml}
        </ul>
      </div>
    `;
  }

  /**
   * 시공자 드롭다운 생성 (카테고리별 체크박스, 한 줄에 5개씩)
   */
  createConstructorDropdown(fieldName, currentValue, dropdownOptions) {
    const dropdownId = `constructor-${Math.random().toString(36).substr(2, 9)}`;

    // 현재 값 파싱 (콤마로 구분)
    const selectedItems = currentValue ? currentValue.split(',').map(s => s.trim()).filter(v => v && v !== '-') : [];

    // 활성 / 비활성 옵션 분리
    const allActiveOptions = dropdownOptions.categories.flatMap(cat => cat.options || []);
    const allInactiveOptions = dropdownOptions.categories.flatMap(cat => cat.inactiveOptions || []);

    // 진짜 "기타": 활성도 비활성도 아닌 값
    const otherValues = selectedItems.filter(v => !allActiveOptions.includes(v) && !allInactiveOptions.includes(v));
    const otherValue = otherValues.length > 0 ? otherValues[0] : '';

    // 정상 체크 대상: 활성 옵션에 있는 값들
    const normalValues = selectedItems.filter(v => allActiveOptions.includes(v));

    // 비활성 시공자 중 현재 프로젝트에 저장된 값들 (회색 옵션으로 표시)
    const inactiveSelected = selectedItems.filter(v => allInactiveOptions.includes(v));

    // 표시할 텍스트
    const displayText = selectedItems.length > 0 ? selectedItems.join(', ') : '선택';

    // 카테고리별 체크박스 HTML 생성 (계산서와 100% 동일 구조, flex-wrap: wrap만 추가)
    // 비활성 시공자 중 현재 프로젝트에 저장된 것은 해당 카테고리에 회색으로 추가 표시
    // 기타는 별도 [기타] 카테고리 row로 분리 (otherHtml에서 처리)
    const categoryHtml = dropdownOptions.categories
      .filter(category => category.name !== '기타')  // 하단 '[기타] 직접 입력' 로 대체 (중복 방지)
      .map(category => {
      // 이 카테고리의 비활성 시공자 중 현재 프로젝트에 저장된 것만 표시
      const inactiveInThisCategory = (category.inactiveOptions || []).filter(name => inactiveSelected.includes(name));
      const inactiveOptionsHtml = inactiveInThisCategory.map(option => `
        <label class="d-flex align-items-center m-0 cursor-pointer" style="gap: 0.25rem; opacity: 0.55;" title="비활성 시공자 (거래 중단)">
          <span style="font-size: 0.8125rem; white-space: nowrap; color: #6c757d;">${option}</span>
          <input class="form-check-input m-0 constructor-checkbox" type="checkbox"
                 value="${option}"
                 data-category="${category.name}"
                 data-inactive="true"
                 checked>
        </label>
      `).join('');

      return `
        <li class="p-0 bill-category-group constructor-category-group" data-category="${category.name}">
          <div style="display: flex; align-items: flex-start; padding: 0.5rem 0.75rem; gap: 0.75rem;">
            <strong style="font-size: 0.8125rem; color: #495057; min-width: 60px; flex-shrink: 0; line-height: 1.75;">[${category.name}]</strong>
            <div style="display: flex; gap: 0.75rem; flex: 1; flex-wrap: wrap; row-gap: 1rem;">
              ${category.options.map(option => `
                <label class="d-flex align-items-center m-0 cursor-pointer" style="gap: 0.25rem; min-width: 80px; flex-shrink: 0;">
                  <span style="font-size: 0.8125rem; white-space: nowrap;">${option}</span>
                  <input class="form-check-input m-0 constructor-checkbox" type="checkbox"
                         value="${option}"
                         data-category="${category.name}"
                         ${normalValues.includes(option) ? 'checked' : ''}>
                </label>
              `).join('')}
              ${inactiveOptionsHtml}
            </div>
          </div>
        </li>
      `;
    }).join('');

    // [기타] 카테고리 row (다른 카테고리와 동일한 형식 + 체크박스 옆에 입력란)
    const otherHtml = `
      <li class="p-0 bill-category-group constructor-category-group" data-category="기타">
        <div style="display: flex; align-items: center; padding: 0.5rem 0.75rem; gap: 0.75rem;">
          <strong style="font-size: 0.8125rem; color: #495057; min-width: 60px; flex-shrink: 0;">[기타]</strong>
          <div style="display: flex; gap: 0.75rem; flex: 1; align-items: center;">
            <label class="d-flex align-items-center m-0 cursor-pointer" for="${dropdownId}-other-check" style="gap: 0.25rem; min-width: 80px; flex-shrink: 0;">
              <span style="font-size: 0.8125rem; white-space: nowrap;">직접 입력</span>
              <input class="form-check-input m-0 constructor-other-check" type="checkbox"
                     id="${dropdownId}-other-check" ${otherValue ? 'checked' : ''}>
            </label>
            <input type="text" class="form-control form-control-sm constructor-other-input ${otherValue ? '' : 'd-none'}"
                   id="${dropdownId}-other-input" placeholder="이름 입력" aria-label="시공자 기타 이름" value="${escHtml(otherValue)}"
                   style="font-size: 0.8125rem; height: 28px; padding: 0.25rem 0.5rem; flex: 1; min-width: 0; max-width: 250px;">
          </div>
        </div>
      </li>
    `;

    return `
      <div class="dropdown multi-select-dropdown inline-edit-input" data-field="${fieldName}">
        <button class="form-select form-select-sm dropdown-toggle text-start multi-select-btn"
                type="button" id="${dropdownId}" data-bs-toggle="dropdown"
                data-bs-auto-close="outside"
                aria-expanded="false"
                style="height: auto; white-space: normal; padding-top: 0.375rem; padding-bottom: 0.375rem;">
          <span class="selected-text">${displayText}</span>
        </button>
        <ul class="dropdown-menu bill-status-dropdown constructor-dropdown" aria-labelledby="${dropdownId}"
            style="z-index: 9999;">
          ${categoryHtml}
          ${otherHtml}
        </ul>
      </div>
    `;
  }

  /**
   * 입력 요소 생성 (멀티셀렉트 지원)
   */
  createInputElement(fieldName, currentValue) {
    // 편집칸 이름 — 칸 이름표와 이어지지 않아 낭독기가 '편집 가능 텍스트'로만 읽던 것 (11-16)
    const ariaName = `aria-label="${escHtml(fieldName)}"`;

    // 멀티셀렉트가 필요한 필드들 (최대 2개 선택, 시공자는 최대 3개)
    const multiSelectFields = ['공사 구분', '기계 분류', '브랜드', '도급 구분', '시공자'];

    // 드롭다운 필드들
    const dropdownOptions = this.getDropdownOptions(fieldName);
    if (dropdownOptions) {
      // 계산서 필드 특별 처리 - 카테고리별 체크박스
      if (fieldName === '계산서' && dropdownOptions.categories) {
        return this.createBillStatusDropdown(fieldName, currentValue, dropdownOptions);
      }

      // 시공자 필드 특별 처리 - 카테고리별 체크박스
      if (fieldName === '시공자' && dropdownOptions.categories) {
        logger.debug('[시공자] createConstructorDropdown 호출', { fieldName, hasCategories: !!dropdownOptions.categories });
        return this.createConstructorDropdown(fieldName, currentValue, dropdownOptions);
      }

      // 멀티셀렉트 필드 처리 - 체크박스 드롭다운
      if (multiSelectFields.includes(fieldName)) {
        // 현재 값을 쉼표로 split (예: "신축, 증축" → ['신축', '증축'])
        const selectedValues = currentValue ? currentValue.split(',').map(v => v.trim()).filter(v => v && v !== '-') : [];
        const dropdownId = `multiselect-${fieldName.replace(/\s/g, '-')}-${Math.random().toString(36).substr(2, 9)}`;

        // 시공자 필드: 드롭다운 옵션에 없는 값 찾기 (기타로 입력한 값)
        let otherValue = '';
        let normalValues = selectedValues;

        if (fieldName === '시공자') {
          // 옵션에 없는 값들을 찾음
          const otherValues = selectedValues.filter(v => !dropdownOptions.includes(v));
          if (otherValues.length > 0) {
            otherValue = otherValues[0]; // 첫 번째 기타 값만 사용
            normalValues = selectedValues.filter(v => dropdownOptions.includes(v));
            logger.debug(`📝 [편집 모드] 시공자 "기타" 값 감지: "${otherValue}"`);
          }
        }

        // 선택된 값들을 표시할 텍스트
        const displayText = selectedValues.length > 0 ? selectedValues.join(', ') : '선택';

        // 체크박스 옵션 HTML (일반 드롭다운과 동일한 스타일)
        const checkboxesHtml = dropdownOptions.map(option => `
          <li class="p-0">
            <label class="d-flex align-items-center w-100 m-0 cursor-pointer" for="${dropdownId}-${option}"
                   style="padding: 0.5rem 0.75rem; gap: 0.5rem;">
              <span style="flex: 1; font-size: 0.875rem;">${option}</span>
              <input class="form-check-input m-0" type="checkbox" value="${option}"
                     id="${dropdownId}-${option}"
                     ${normalValues.includes(option) ? 'checked' : ''}>
            </label>
          </li>
        `).join('');

        // 시공자 필드에 "기타" 체크박스 + 입력창 추가
        const otherCheckboxHtml = fieldName === '시공자' ? `
          <li class="p-0">
            <label class="d-flex align-items-center w-100 m-0 cursor-pointer" for="${dropdownId}-other-check"
                   style="padding: 0.5rem 0.75rem; gap: 0.5rem;">
              <span style="flex: 1; font-size: 0.875rem;">기타</span>
              <input class="form-check-input m-0 accordion-constructor-other-check" type="checkbox"
                     id="${dropdownId}-other-check" ${otherValue ? 'checked' : ''}>
            </label>
          </li>
          <li class="p-0 ${otherValue ? '' : 'd-none'} accordion-constructor-other-input-container" id="${dropdownId}-other-input-container" style="margin-top: -0.25rem;">
            <div style="padding: 0.25rem 0.75rem 0.5rem 0.75rem;">
              <input type="text" class="form-control form-control-sm accordion-constructor-other-input"
                     id="${dropdownId}-other-input" placeholder="이름 입력" aria-label="시공자 기타 이름"
                     value="${escHtml(otherValue)}"
                     style="font-size: 0.875rem;">
            </div>
          </li>
        ` : '';

        // Bootstrap 드롭다운 + 체크박스 (form-select 스타일 모방)
        // 시공자 필드는 가로 배치를 위해 인라인 스타일 제거
        const dropdownStyle = fieldName === '시공자' ? '' : 'style="max-height: 200px; overflow-y: auto;"';

        // 시공자 필드: 3명 이상 선택 시 자연스럽게 줄바꿈되도록 버튼 스타일 추가
        const buttonStyle = fieldName === '시공자' ? 'style="height: auto; white-space: normal; padding-top: 0.375rem; padding-bottom: 0.375rem;"' : '';

        return `
          <div class="dropdown multi-select-dropdown inline-edit-input" data-field="${fieldName}">
            <button class="form-select form-select-sm dropdown-toggle text-start multi-select-btn"
                    type="button" id="${dropdownId}" data-bs-toggle="dropdown"
                    data-bs-auto-close="outside"
                    aria-expanded="false"
                    ${buttonStyle}>
              <span class="selected-text">${displayText}</span>
            </button>
            <ul class="dropdown-menu" aria-labelledby="${dropdownId}"
                ${dropdownStyle}>
              ${checkboxesHtml}
              ${otherCheckboxHtml}
            </ul>
          </div>
        `;
      }

      // 일반 단일 선택 드롭다운
      const optionsHtml = dropdownOptions.map(option =>
        `<option value="${option}" ${currentValue === option ? 'selected' : ''}>${option}</option>`
      ).join('');
      return `<select class="form-select form-select-sm inline-edit-input" ${ariaName}>${optionsHtml}</select>`;
    }

    // 이메일 필드 (레거시 동일 - placeholder 없음)
    if (fieldName.includes('이메일')) {
      return `<input type="email" class="form-control form-control-sm inline-edit-input" ${ariaName}
                     value="${escHtml(currentValue)}">`;
    }

    // 연락처 필드 (레거시 동일 - placeholder 없음)
    if (fieldName.includes('연락처')) {
      return `<input type="tel" class="form-control form-control-sm inline-edit-input input-manager" ${ariaName}
                     value="${escHtml(currentValue)}"
                     pattern="[0-9]{3}-[0-9]{4}-[0-9]{4}">`;
    }

    // 날짜 필드들 - 날짜 검증 추가
    if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
      const dateValue = this.parseDate(currentValue);
      const inputId = 'date-input-' + Math.random().toString(36).substr(2, 9);

      // 공사 시작일/종료일 구분을 위한 data 속성
      const isStartDate = fieldName.includes('시작');
      const isEndDate = fieldName.includes('종료');
      const dateType = isStartDate ? 'start' : (isEndDate ? 'end' : '');

      // 나중에 attachDateValidator로 검증 적용
      setTimeout(() => {
        const dateInput = document.getElementById(inputId);
        if (dateInput) {
          attachDateValidator(dateInput, (normalized) => {          });
        }
      }, 100);

      return `<input type="date"
                     id="${inputId}"
                     class="form-control form-control-sm inline-edit-input date-validated"
                     ${ariaName}
                     value="${dateValue}"
                     data-date-type="${dateType}"
                     data-field-name="${fieldName}"
                     style="cursor: pointer;"
                     lang="ko-KR"
                     onclick="this.showPicker ? this.showPicker() : this.focus()">`;
    }

    // 마진율 필드 (레거시 동일 - 계산 필드, 편집 불가)
    if (fieldName === '마진율') {
      return `<span class="calculated-field text-muted">
                ${currentValue}
              </span>`;
    }

    // 견적서 및 계약서 폴더 경로 필드
    //   2026-07-10 fix — input 에 data-field 속성 추가.
    //   기존엔 draft 자동 저장 (querySelectorAll('input[data-field]')) 이 이 인풋을
    //   못 잡아서 편집 도중 실수로 새로고침 시 폴더 경로 유실. 값은 별도 명시 리스너로
    //   EditState 에 반영되지만 draft 백업 대상엔 빠져있었음.
    if (fieldName === '견적서 및 계약서 폴더 경로') {
      return `<div class="folder-input-wrapper" style="position: relative; display: inline-block; width: 100%;">
                <input type="text" class="form-control form-control-sm inline-edit-input folder-path-input"
                       data-field="${fieldName}" ${ariaName}
                       value="${escHtml(currentValue)}"
                       placeholder="구글 드라이브 폴더 주소를 붙여 넣으세요"
                       style="width: 100%; padding-right: 35px;">
                <i class="fas fa-check-circle folder-success-icon"
                   style="position: absolute; right: 10px; top: 50%; transform: translateY(-50%);
                          color: #23923c; font-size: 18px; display: none; pointer-events: none;"></i>
              </div>`;
    }

    // 수금 특이사항 필드 - 텍스트 인풋으로 변경
    //   2026-07-10 fix — 폴더 경로와 같은 이유로 data-field 추가 (draft 커버리지).
    if (fieldName.includes('특이사항') && fieldName.includes('수금')) {
      return `<input type="text" class="form-control form-control-sm inline-edit-input collection-notes-input"
                     data-field="${fieldName}" ${ariaName}
                     placeholder="수금 관련 특이사항을 입력하세요."
                     value="${escHtml(currentValue)}">`;
    }

    // 금액 필드들 - 실시간 콤마 포맷팅 (레거시 동일 - placeholder 있음)
    if (fieldName.includes('총액') || fieldName.includes('제품대') || fieldName.includes('도급비') ||
        fieldName.includes('자재비') || fieldName.includes('기타비') || fieldName.includes('잔금') ||
        fieldName.includes('계약금') || fieldName.includes('중도금') || fieldName.includes('미수금')) {
      const numericValue = this.parseNumeric(currentValue);
      const inputId = 'money-input-' + Math.random().toString(36).substr(2, 9);
      return `<input type="text" class="form-control form-control-sm inline-edit-input money-field"
                     id="${inputId}" ${ariaName}
                     value="${numericValue ? parseInt(numericValue).toLocaleString('ko-KR') : ''}"
                     placeholder="금액 입력"
                     class="inline-edit-select"
                     data-field-type="money">`;
    }

    // 부가세 필드 - Bootstrap form-switch with badge (토글+뱃지)
    if (fieldName === '부가세') {
      const isChecked = isVatOnText(currentValue);
      const checkboxId = 'vat-checkbox-' + Math.random().toString(36).substr(2, 9);
      return `
        <div class="form-check form-switch">
          <input type="checkbox" class="form-check-input inline-edit-input vat-checkbox"
                 id="${checkboxId}" role="switch" aria-label="부가세 별도"
                 data-field="부가세"
                 ${isChecked ? 'checked' : ''}
                 onchange="
                   const badge = this.nextElementSibling;
                   const isChecked = this.checked;
                   badge.textContent = isChecked ? '별도' : '없음';
                   badge.className = 'badge ms-2 vat-status-badge';
                   badge.style.backgroundColor = isChecked ? '#cfe2ff' : '#f8f9fa';
                   badge.style.color = isChecked ? '#084298' : '#6c757d';
                   badge.dataset.vatStatus = isChecked ? 'true' : 'false';
                 ">
          <span class="badge ms-2 vat-status-badge"
                style="background-color: ${isChecked ? '#cfe2ff' : '#f8f9fa'}; color: ${isChecked ? '#084298' : '#6c757d'};"
                data-vat-status="${isChecked ? 'true' : 'false'}">
            ${isChecked ? '별도' : '없음'}
          </span>
        </div>
      `;
    }

    // 수금확인 필드 - Bootstrap form-switch with badge (토글+뱃지)
    if (fieldName === '수금 확인') {
      const isCompleted = currentValue === 'true' || currentValue === '완료' || currentValue === '✓' || currentValue === 'Y';
      const checkboxId = 'collection-checkbox-' + Math.random().toString(36).substr(2, 9);
      return `
        <div class="form-check form-switch">
          <input type="checkbox" class="form-check-input inline-edit-input collection-checkbox"
                 id="${checkboxId}" role="switch" aria-label="수금 완료"
                 data-field="수금 확인"
                 ${isCompleted ? 'checked' : ''}
                 onchange="
                   const badge = this.nextElementSibling;
                   const isChecked = this.checked;
                   badge.textContent = isChecked ? '완료' : '대기';
                   badge.className = 'badge ms-2 collection-status-badge';
                   badge.style.backgroundColor = isChecked ? '#d1edcc' : '#fff3cd';
                   badge.style.color = isChecked ? '#0f5132' : '#664d03';
                   badge.dataset.status = isChecked ? 'true' : 'false';
                 ">
          <span class="badge ms-2 collection-status-badge"
                style="background-color: ${isCompleted ? '#d1edcc' : '#fff3cd'}; color: ${isCompleted ? '#0f5132' : '#664d03'};"
                data-status="${isCompleted ? 'true' : 'false'}">
            ${isCompleted ? '완료' : '대기'}
          </span>
        </div>
      `;
    }

    // 거래처명 (2026-10-22) — 일을 맡긴 곳. 기존 거래처 이름 + 유입 묶음 자동완성
    if (fieldName === '거래처명') {
      const inflow = String(this.currentProject?.['유입 구분'] || '').trim();
      return `<input type="text" class="form-control form-control-sm inline-edit-input text-input"
                     list="${this.ensurePartnerNameDatalist(inflow)}" autocomplete="off" ${ariaName}
                     value="${escHtml(currentValue)}">`;
    }

    // 기본 텍스트 필드 (레거시 동일 - placeholder 없음)
    return `<input type="text" class="form-control form-control-sm inline-edit-input text-input" ${ariaName}
                   value="${escHtml(currentValue)}">`;
  }

  /**
   * 거래처명 자동완성 목록 — 실제 거래처 이름 가나다순, 유입 묶음(온라인·전화 등)은 맨 아래.
   * 거래처 유입 공사는 묶음 값을 아예 안 띄움(일을 맡긴 업체 이름만 — 서버도 저장 거부).
   * 예전엔 묶음이 맨 위라 잘못 누르면 진짜 거래처명이 '온라인'으로 덮였음 (2026-10-28).
   */
  ensurePartnerNameDatalist(inflow = '') {
    const id = 'accordionPartnerNameList';
    let list = document.getElementById(id);
    if (!list) {
      list = document.createElement('datalist');
      list.id = id;
      document.body.appendChild(list);
    }
    const rows = window.projectsData || window.ITGlobalApp?.api?.getCurrentData?.() || [];
    const names = [...new Set(rows.map((r) => String(r['거래처명'] || '').trim()).filter((n) => isPartnerName(n)))]
      .sort((a, b) => a.localeCompare(b, 'ko'));
    list.innerHTML = '';
    [...names, ...(inflow === '거래처' ? [] : PARTNER_GROUP_LABELS)].forEach((n) => {
      const opt = document.createElement('option');
      opt.value = n;
      list.appendChild(opt);
    });
    return id;
  }

  /**
   * 카드 변경사항 저장 (레거시 동일)
   */
  async saveCardChanges(projectCode, cardType) {
    // 🚫 개별 카드 저장 기능은 더 이상 지원되지 않습니다
    logger.warn(
      '[레거시] saveCardChanges() 호출이 차단되었습니다.\n' +
      '개별 카드 편집 기능은 제거되었으며, 통합 편집 모드를 사용해야 합니다.\n' +
      `호출 위치: projectCode=${projectCode}, cardType=${cardType}`
    );
    this.showMessage('개별 카드 저장은 더 이상 지원되지 않습니다. 상단의 "편집" 버튼을 사용해주세요.', 'warning');
    return;

    // === 아래 코드는 실행되지 않음 (레거시 코드 보존) ===
    const card = document.getElementById(`card-${cardType}-${projectCode}`);

    // 카드 요소 존재 확인
    if (!card) {
      logger.error(`❌ [ERROR] 카드를 찾을 수 없음: card-${cardType}-${projectCode}`);
      return;
    }

    const saveBtn = card.querySelector('.save-card-btn');
    const cancelBtn = card.querySelector('.cancel-card-btn');

    // 버튼 요소 존재 확인
    if (!saveBtn || !cancelBtn) {
      logger.error(`❌ [ERROR] 버튼을 찾을 수 없음: saveBtn=${!!saveBtn}, cancelBtn=${!!cancelBtn}`);
      return;
    }
    const changes = {};

    // 버튼 비활성화 및 로딩 상태
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    const originalSaveText = saveBtn.innerHTML;
    saveBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>저장중...';

    // 변경된 필드들 수집 및 검증 (금액 필드 콤마 제거)
    let validationErrors = [];
    card.querySelectorAll('.editable-value').forEach((element, index) => {
      const field = element;
      const fieldName = field.dataset.field;
      const input = field.querySelector('input, select, textarea, .inline-edit-input');

      if (input) {
        let value;

        // VAT 체크박스 처리 - 레거시 동일 (문자열 'true'/'false')
        if (input.classList.contains('vat-checkbox')) {
          value = input.checked ? 'true' : 'false';
        }
        // 수금확인 체크박스 처리 - 부가세와 동일 (문자열 'true'/'false')
        else if (input.classList.contains('collection-checkbox')) {
          value = input.checked ? 'true' : 'false';
        }
        else {
          value = input.value; // input, select, textarea 모두 .value 지원
        }

        // 필드별 검증
        const validation = this.validateField(fieldName, value);
        if (!validation.isValid) {
          validationErrors.push(`${fieldName}: ${validation.message}`);
          input.classList.add('is-invalid');
          return;
        } else {
          input.classList.remove('is-invalid');
        }

        // 금액 필드인 경우 콤마 제거
        if (input.classList.contains('money-field')) {
          value = value.replace(/[^0-9]/g, '');
        }
        // 날짜 필드는 YYYY-MM-DD 형식 그대로 전송 (백엔드/구글시트에서 처리)
        // else if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
        //   value = this.formatDateForSave(value);  // 불필요한 이중 변환 제거
        // }
        changes[fieldName] = value;
      }
    });

    // 검증 오류가 있으면 중단
    if (validationErrors.length > 0) {
      saveBtn.innerHTML = originalSaveText;
      saveBtn.disabled = false;
      cancelBtn.disabled = false;
      this.showMessage(`입력 오류: ${validationErrors.join(', ')}`, 'error');
      return;
    }

    // 계산된 필드들은 구글 시트 수식으로 관리되므로 전송하지 않음
    // this.addCalculatedFieldsToChanges(card, changes);  // 백엔드에서 필터링하므로 주석 처리

    try {
      // API를 통해 변경사항 저장
      const _to = ('AbortSignal' in window && typeof AbortSignal.timeout === 'function')
        ? { signal: AbortSignal.timeout(120000) } : {};
      // 최소 400ms 노출 보장 (스피너 정지 오해 방지)
      const _minShow = new Promise(r => setTimeout(r, 400));
      const [response] = await Promise.all([
        fetch(`/api/projects/${projectCode}`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify(changes),
          ..._to,
        }),
        _minShow,
      ]);

      if (!response.ok) {
        // 서버의 구체적인 에러 메시지 읽기
        let errorMessage = `저장 중 오류가 발생했습니다 (HTTP ${response.status})`;
        let serverErrorId = null;
        try {
          const errorData = await response.json();
          if (errorData.message) {
            errorMessage = errorData.message;
          } else if (errorData.error) {
            errorMessage = errorData.error;
            // 필드 정보가 있으면 추가
            if (errorData.field) {
              errorMessage += ` (필드: ${errorData.field})`;
            }
          }
          serverErrorId = errorData.error_id || errorData.errorId || null;
        } catch (e) {
          // JSON 파싱 실패 시 기본 메시지 사용
          console.error('Failed to parse error response:', e);
        }
        const err = new Error(errorMessage);
        if (serverErrorId) err.error_id = serverErrorId;
        err.status = response.status;
        throw err;
      }

      const result = await response.json();

      if (result.success || Array.isArray(result)) {
        // 성공 애니메이션
        saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>완료!';
        saveBtn.style.transform = 'scale(1.05)';
        setTimeout(() => {
          saveBtn.style.transform = 'scale(1)';
        }, 200);

        // 성공 시 편집 모드 해제 (업데이트된 데이터로)
        // 딜레이 제거로 깜빡임 방지
        if (result.project) {
          // 전체 프로젝트 데이터로 카드 업데이트
          this.updateCardWithProjectData(projectCode, cardType, result.project);
        } else {
          // 변경사항만으로 업데이트 (레거시 방식)
          this.disableCardEditing(projectCode, cardType, changes);
        }

        // 🔥 실시간 계산 실행 (카드 업데이트 이후 - DOM 값 정확히 반영)
        this.triggerRealTimeCalculations(projectCode, Object.keys(changes));

        // 부분 업데이트 이벤트 발송 (전체 새로고침 방지)
        window.dispatchEvent(new CustomEvent('projectUpdated', {
          detail: {
            project: result.project || result,
            projectCode: projectCode,
            action: 'update',
            partialUpdate: true  // 부분 업데이트 플래그
          }
        }));

        this.showMessage('변경사항이 저장되었습니다.', 'success');
      } else {
        throw new Error(result.message || '저장에 실패했습니다.');
      }

    } catch (error) {
      // 오류 상태 복원
      saveBtn.innerHTML = originalSaveText;
      saveBtn.disabled = false;
      cancelBtn.disabled = false;

      this.showMessage(error.message || '저장 중 오류가 발생했습니다.', 'error');
    }
  }

  /**
   * 카드 편집 취소 (값 복원)
   * ⚠️ 통합 취소(cancelAllChanges)에서만 호출됨 - 개별 버튼 제거됨
   */
  cancelCardEditing(projectCode, cardType) {
    const card = document.getElementById(`card-${cardType}-${projectCode}`);
    const cancelBtn = card.querySelector('.cancel-card-btn');

    // 취소 버튼 애니메이션 (카드별 버튼이 있는 경우에만)
    if (cancelBtn && !cancelBtn.disabled) {
      cancelBtn.disabled = true;
      cancelBtn.style.transform = 'scale(0.95)';
      setTimeout(() => {
        cancelBtn.style.transform = 'scale(1)';
        setTimeout(() => cancelBtn.disabled = false, 500);
      }, 100);
    }

    // 해당 카드의 원본 값으로 복원 (편집 가능 필드 + 계산 필드 모두)
    if (!card) {
      logger.error(`[ERROR] 카드를 찾을 수 없음: card-${cardType}-${projectCode}`);
      return;
    }

    // 편집 중인 모든 필드 찾기 (.editable-value와 그 안의 input 모두)
    const allFields = card.querySelectorAll('.editable-value');

    allFields.forEach((element, index) => {
      const fieldName = element.dataset.field;
      const isCalculatedField = this.isCalculatedField(fieldName);
      const editOriginalValue = element.getAttribute('data-edit-original-value');
      const originalValue = element.dataset.originalValue;

      if (isCalculatedField) {
        // 계산 필드는 편집 시작 시점의 원본 값으로 복원
        if (editOriginalValue !== null) {
          element.innerHTML = editOriginalValue;
        }
      } else if (fieldName === '부가세') {
        // 부가세는 뱃지로 복원
        
        const vatValue = originalValue === 'true' ? '별도' : '없음';
        const badge = this.unifiedBadgeSystem.createBadge('vat', vatValue);
        
        element.innerHTML = badge;
      } else if (fieldName === '수금 확인') {
        // 수금 확인은 뱃지로 복원
        
        const collectionValue = originalValue === 'true' ? '완료' : '대기';
        const badge = this.formatCollectionStatus(collectionValue);
        
        element.innerHTML = badge;
      } else {
        // 일반 편집 필드는 원본 값으로 복원 (날짜 필드도 동일)
        if (originalValue) {
          element.innerHTML = originalValue;
        } else {
          // originalValue가 없으면 빈 값 대신 '-' 표시
          element.innerHTML = '-';
        }
      }
    });

    // 드롭다운 체크박스 리셋 (멀티셀렉트 필드)
    const multiSelectDropdowns = card.querySelectorAll('.multi-select-dropdown');
    multiSelectDropdowns.forEach(dropdown => {
      const fieldName = dropdown.dataset.field;
      const dropdownMenu = dropdown.querySelector('.dropdown-menu');
      const dropdownButton = dropdown.querySelector('.dropdown-toggle');

      if (!dropdownMenu) return;

      // Bootstrap 드롭다운이 열려있으면 닫기
      if (dropdownButton && dropdownMenu.classList.contains('show')) {
        const bsDropdown = bootstrap.Dropdown.getInstance(dropdownButton);
        if (bsDropdown) {
          bsDropdown.hide();
        }
      }

      // 원본 값 가져오기
      const displayElement = card.querySelector(`[data-field="${fieldName}"]`);
      const originalValue = displayElement?.dataset?.originalValue || '';

      // 원본 값을 쉼표로 split하여 배열로 변환
      const originalValues = originalValue ? originalValue.split(',').map(v => v.trim()).filter(v => v && v !== '-') : [];

      logger.debug(`📋 [편집 취소] "${fieldName}" 체크박스 리셋: ${originalValues.join(', ')}`);

      // 모든 체크박스를 원본 상태로 복원
      const checkboxes = dropdownMenu.querySelectorAll('.form-check-input:not(.accordion-constructor-other-check)');
      checkboxes.forEach(checkbox => {
        checkbox.checked = originalValues.includes(checkbox.value);
      });

      // "기타" 체크박스 및 입력창 리셋 (시공자 필드)
      if (fieldName === '시공자') {
        const otherCheck = dropdownMenu.querySelector('.accordion-constructor-other-check');
        const otherInputContainer = dropdownMenu.querySelector('.accordion-constructor-other-input-container');
        const otherInput = dropdownMenu.querySelector('.accordion-constructor-other-input');

        if (otherCheck) {
          otherCheck.checked = false;
        }
        if (otherInputContainer) {
          otherInputContainer.classList.add('d-none');
        }
        if (otherInput) {
          otherInput.value = '';
        }

        logger.debug('✅ [편집 취소] "기타" 체크박스 및 입력창 리셋 완료');
      }
    });

    // Financial 카드 편집 취소 시, Collection 카드의 미수금도 복원 (계산 연동)
    if (cardType === 'financial') {
      const collectionCard = document.getElementById(`card-collection-${projectCode}`);
      if (collectionCard) {
        const outstandingField = collectionCard.querySelector('.editable-value[data-field="미수금"]');
        if (outstandingField) {
          const editOriginalValue = outstandingField.getAttribute('data-edit-original-value');
          const originalValue = outstandingField.dataset.originalValue;

          if (editOriginalValue !== null) {
            outstandingField.innerHTML = editOriginalValue;
          } else if (originalValue) {
            outstandingField.innerHTML = originalValue;
          }
        }
      }
    }

    this.disableCardEditing(projectCode, cardType);
  }

  /**
   * 카드 편집 모드 해제
   */
  disableCardEditing(projectCode, cardType, newValues = null) {
    this.restorePortalMenus(true);     // 편집 칸이 글자로 바뀌기 전에 떠 있던 메뉴부터 제자리로
    const card = document.getElementById(`card-${cardType}-${projectCode}`);

    // 새 값이 있으면 적용
    if (newValues) {
      card.querySelectorAll('.editable-value').forEach((element, index) => {
        const field = element;
        const fieldName = field.dataset.field;

        if (newValues[fieldName] !== undefined) {
          let displayValue = newValues[fieldName];
          let colorClass = '';

          // 필드 타입에 따른 표시 형식 변환 및 색상 적용 (레거시 동일)
          if (fieldName.includes('총액') || fieldName.includes('제품대') || fieldName.includes('도급비') || fieldName.includes('자재비') || fieldName.includes('기타비') || fieldName.includes('잔금') || fieldName.includes('계약금') || fieldName.includes('중도금')) {
            displayValue = this.formatCurrency(displayValue);
          } else if (fieldName === '미수금') {
            // 미수금 색상: 0원이면 녹색, 있으면 빨간색
            displayValue = this.formatCurrency(displayValue);
            const numValue = parseFloat(displayValue.replace(/[^0-9]/g, '')) || 0;
            colorClass = numValue === 0 ? 'text-success fw-bold' : 'text-danger fw-bold';
          } else if (fieldName === '순익' || fieldName === '마진율') {
            // 순익/마진율 색상: 양수면 녹색, 음수면 빨간색, 0이면 회색
            const numValue = parseFloat(displayValue) || 0;
            if (fieldName === '순익') {
              displayValue = this.formatCurrency(displayValue);
            }
            colorClass = numValue > 0 ? 'text-success fw-bold' :
                        numValue < 0 ? 'text-danger fw-bold' : 'text-muted';
          } else if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
            displayValue = this.formatDate(displayValue);
          } else if (fieldName === '부가세') {
            // 🔥 createBadge를 사용하여 일관된 뱃지 표시 (normalizeStatus 내장)
            displayValue = this.unifiedBadgeSystem.createBadge('vat', newValues[fieldName]);
          } else if (fieldName === '수금 확인') {
            // 🔥 normalizeStatus를 사용하여 다양한 형식("완료", "true", true 등) 처리
            displayValue = this.formatCollectionStatus(newValues[fieldName]);
          } else if (fieldName === '거래처명') {
            displayValue = this.partnerValueHtml(displayValue);
          }

          // 색상 클래스 적용
          if (colorClass) {
            field.innerHTML = `<span class="${colorClass}">${displayValue}</span>`;
          } else {
            field.innerHTML = displayValue;
          }

          // data-original-value 업데이트 (부가세, 수금 확인 뱃지 필드는 실제 값을 저장)
          if (fieldName === '부가세' || fieldName === '수금 확인') {
            // 🔥 normalizeStatus를 사용하여 일관된 boolean 값으로 저장
            const badgeType = fieldName === '부가세' ? 'vatBadge' : 'collectionBadge';
            field.dataset.originalValue = this.unifiedBadgeSystem[badgeType].normalizeStatus(newValues[fieldName]);
          } else {
            field.dataset.originalValue = field.textContent.trim();
          }
        }
      });
    }

    // 편집 완료 후 백업 속성 정리
    card.querySelectorAll('.editable-value').forEach((element, index) => {
      const field = element;
      field.removeAttribute('data-edit-original-value');
    });

    // 🆕 드롭다운 인스턴스 정리
    // 2026-09-03 버그 fix: dispose() 만 하면 열려있던(.show) 계산서/시공자 드롭다운이
    // 안 닫히고 죽은 채 계속 떠 있음. auto-close="outside" 라 그 뒤 클릭 한 번을
    // '바깥 클릭=닫기'로 가로채 버튼이 안 먹는 것처럼 보임. → dispose 전에 hide() 로 확실히 닫는다.
    const dropdownButtons = card.querySelectorAll('.dropdown-toggle');
    dropdownButtons.forEach(button => {
      const bsDropdown = bootstrap.Dropdown.getInstance(button);
      if (bsDropdown) {
        try { bsDropdown.hide(); } catch (_) { /* 이미 닫힘/전환 중 → 무시 */ }
        bsDropdown.dispose();
      }
      button.setAttribute('aria-expanded', 'false');
    });

    // 드롭다운 메뉴 정리: body로 옮겨진 경우 복귀 + 열림(.show) 강제 해제 (안전망)
    const dropdownMenus = card.querySelectorAll('.multi-select-dropdown .dropdown-menu');
    dropdownMenus.forEach(menu => {
      const dropdown = menu.closest('.multi-select-dropdown');
      if (dropdown && menu.parentElement === document.body) {
        dropdown.appendChild(menu);
      }
      menu.classList.remove('show');
    });

    // 편집 모드 클래스 제거
    card.classList.remove('editing');

    // 버튼 상태 변경 (카드별 버튼이 있는 경우에만)
    const editBtn = card.querySelector('.edit-card-btn');
    const saveBtn = card.querySelector('.save-card-btn');
    const cancelBtn = card.querySelector('.cancel-card-btn');

    if (editBtn && saveBtn && cancelBtn) {
      editBtn.classList.remove('d-none');
      saveBtn.classList.add('d-none');
      cancelBtn.classList.add('d-none');
    }
  }

  /**
   * 전체 프로젝트 데이터로 카드 업데이트 (서버에서 받은 최신 데이터 사용)
   * - 깜빡임 없이 부드럽게 편집 모드에서 일반 모드로 전환
   */
  updateCardWithProjectData(projectCode, cardType, projectData) {
    const card = document.getElementById(`card-${cardType}-${projectCode}`);

    if (!card) {
      logger.error(`[updateCardWithProjectData] 카드를 찾을 수 없음: card-${cardType}-${projectCode}`);
      return;
    }

    logger.debug(`[updateCardWithProjectData] ${cardType} 카드 업데이트 시작:`, projectData);

    // 🆕 드롭다운 인스턴스 정리 (편집 모드 종료 전에 먼저 정리)
    const dropdownButtons = card.querySelectorAll('.dropdown-toggle');
    dropdownButtons.forEach(button => {
      const bsDropdown = bootstrap.Dropdown.getInstance(button);
      if (bsDropdown) {
        bsDropdown.dispose();
      }
    });

    // 드롭다운 메뉴를 원래 위치로 복귀 (body에 추가된 경우)
    const dropdownMenus = card.querySelectorAll('.multi-select-dropdown .dropdown-menu');
    dropdownMenus.forEach(menu => {
      const dropdown = menu.closest('.multi-select-dropdown');
      if (dropdown && menu.parentElement === document.body) {
        dropdown.appendChild(menu);
      }
    });

    // 🔥 editing 클래스는 HTML 업데이트 후에 제거 (깜빡임 방지)
    // 순서: 1) innerHTML 업데이트로 input 제거 → 2) editing 클래스 제거

    // 모든 편집 가능한 필드를 순회하면서 업데이트
    card.querySelectorAll('.editable-value').forEach((element) => {
      const fieldName = element.dataset.field;
      const newValue = projectData[fieldName];

      // 🔥 메모 필드(계약금/중도금/잔금)는 여기서 값과 아이콘을 함께 처리 (한 번에!)
      const isMemoField = fieldName === '계약금' || fieldName === '중도금' || fieldName === '잔금';
      if (isMemoField) {
        const amountFieldName = fieldName + ' (금액)';
        // "(금액)" 필드가 비어있거나 빈 문자열이면 원본 필드(계약금/중도금/잔금)에서 fallback
        const amountValueRaw = projectData[amountFieldName] || projectData[fieldName] || '';
        const memoData = projectData[fieldName + '_메모'];
        const hasMemo = memoData && memoData.trim() !== '';
        const hasAmount = AmountCalculator.safeParseCurrency(amountValueRaw) !== 0;

        // 금액 + 메모 아이콘을 한 번에 설정
        element.removeAttribute('data-bs-toggle');
        element.removeAttribute('data-bs-title');
        element.style.cursor = '';

        if (!hasAmount) {
          element.innerHTML = this.formatCurrency(amountValueRaw);
        } else {
          const tooltipText = hasMemo ? this.escapeHTML(memoData) : '메모를 작성해주세요';
          const iconType = hasMemo ? 'fas' : 'far';
          const stateClass = hasMemo ? 'has-memo' : 'no-memo';
          const iconColorClass = 'text-success';  // 금액이 있으면 항상 초록색
          const ariaLabel = hasMemo ? '메모 보기' : '메모를 작성해주세요';

          element.innerHTML = `
            <span class="memo-value-wrapper" data-bs-toggle="tooltip" data-bs-title="${tooltipText}" aria-label="${ariaLabel}">
              <span class="memo-amount-text">${this.formatCurrency(amountValueRaw)}</span>
              <span class="memo-tooltip-trigger ${stateClass}">
                <i class="${iconType} fa-sticky-note ms-1 ${iconColorClass}"></i>
              </span>
            </span>
          `;
        }

        // data-original-value 업데이트
        element.dataset.originalValue = amountValueRaw;
        return; // 메모 필드 처리 완료
      }

      if (newValue !== undefined && newValue !== null) {
        let displayValue = newValue;
        let colorClass = '';

        logger.debug(`  [필드 업데이트] ${fieldName}: ${newValue}`);

        // 필드 타입에 따른 표시 형식 변환 및 색상 적용 (disableCardEditing과 동일 로직)
        if (fieldName.includes('총액') || fieldName.includes('제품대') || fieldName.includes('도급비') ||
            fieldName.includes('자재비') || fieldName.includes('기타비')) {
          displayValue = this.formatCurrency(displayValue);
        } else if (fieldName === '미수금') {
          displayValue = this.formatCurrency(displayValue);
          const numValue = parseFloat(displayValue.replace(/[^0-9]/g, '')) || 0;
          colorClass = numValue === 0 ? 'text-success fw-semibold' : 'text-danger fw-semibold';
        } else if (fieldName === '순익' || fieldName === '마진율') {
          const numValue = parseFloat(displayValue) || 0;
          if (fieldName === '순익') {
            displayValue = this.formatCurrency(displayValue);
          }
          colorClass = numValue > 0 ? 'text-success fw-semibold' :
                      numValue < 0 ? 'text-danger fw-semibold' : 'text-muted';
        } else if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
          displayValue = this.formatDate(displayValue);
        } else if (fieldName === '부가세') {
          // 🔥 createBadge를 사용하여 일관된 뱃지 표시 (normalizeStatus 내장)
          displayValue = this.unifiedBadgeSystem.createBadge('vat', newValue);
        } else if (fieldName === '수금 확인') {
          // 🔥 normalizeStatus를 사용하여 다양한 형식("완료", "true", true 등) 처리
          displayValue = this.formatCollectionStatus(newValue);
        } else if (fieldName === '거래처명') {
          displayValue = this.partnerValueHtml(displayValue);
        }

        // 색상 클래스 적용하여 innerHTML 업데이트
        if (colorClass) {
          element.innerHTML = `<span class="${colorClass}">${displayValue}</span>`;
        } else {
          element.innerHTML = displayValue;
        }

        // data-original-value 업데이트 (다음 편집을 위해)
        if (fieldName === '부가세' || fieldName === '수금 확인') {
          // 🔥 normalizeStatus를 사용하여 일관된 boolean 값으로 저장
          const badgeType = fieldName === '부가세' ? 'vatBadge' : 'collectionBadge';
          element.dataset.originalValue = this.unifiedBadgeSystem[badgeType].normalizeStatus(newValue);
        } else {
          element.dataset.originalValue = element.textContent.trim();
        }


      }
    });

    // 편집 완료 후 백업 속성 정리 (data-edit-original-value만 제거)
    card.querySelectorAll('.editable-value').forEach((element) => {
      element.removeAttribute('data-edit-original-value');
    });

    // 버튼 상태 변경 (개별 카드 버튼이 있는 경우만)
    const editBtn = card.querySelector('.edit-card-btn');
    if (editBtn) {
      editBtn.classList.remove('d-none');
    }
    card.querySelectorAll('.save-card-btn, .cancel-card-btn').forEach(btn => btn.classList.add('d-none'));

    // HTML 업데이트 완료 후 editing 클래스 제거 (깜빡임 방지)
    card.classList.remove('editing');

  }

  /**
   * 메모 버튼 아이콘 업데이트 (저장 후 메모 상태 반영)
   */
  updateMemoButtonIcons(projectCode, projectData) {
    logger.debug('[updateMemoButtonIcons] 시작:', {
      projectCode,
      projectData,
      hasFieldMemoButton: !!this.fieldMemoButton
    });

    if (!this.fieldMemoButton) {
      logger.warn('[updateMemoButtonIcons] FieldMemoButton이 초기화되지 않음');
      return;
    }

    const collectionCard = document.getElementById(`card-collection-${projectCode}`);
    if (!collectionCard) {
      logger.warn(`[updateMemoButtonIcons] 수금 카드를 찾을 수 없음: card-collection-${projectCode}`);
      return;
    }

    // 메모 가능한 필드 (계약금, 중도금, 잔금)
    const memoableFields = ['계약금', '중도금', '잔금'];

    memoableFields.forEach(fieldName => {
      const memoKey = `${fieldName}_메모`;
      const memo = projectData[memoKey] || '';
      const amount = AmountCalculator.safeParseCurrency(projectData[fieldName] || 0);

      logger.debug(`  [메모 필드] ${fieldName}:`, {
        amount,
        memo: memo ? `"${memo}"` : '(없음)',
        memoLength: memo.length
      });

      // 메모 버튼 아이콘 업데이트 (편집 모드용)
      const button = collectionCard.querySelector(`.field-memo-btn[data-field="${fieldName}"]`);
      if (button) {
        this.fieldMemoButton.updateButtonIcon(button, memo);
        logger.debug(`[메모 버튼 아이콘 업데이트] ${fieldName}: ${memo ? '메모 있음' : '메모 없음'}`);
      }

      // .editable-value 내부의 아이콘 업데이트 (읽기 모드용)
      const valueElement = collectionCard.querySelector(`.editable-value[data-field="${fieldName}"]`);
      if (valueElement) {
        const formattedAmount = this.formatCurrency(amount);
        valueElement.removeAttribute('data-bs-toggle');
        valueElement.removeAttribute('data-bs-title');
        valueElement.style.cursor = '';

        if (amount > 0) {
          const tooltipText = memo ? this.escapeHTML(memo) : '메모를 작성해주세요';
          const iconType = memo ? 'fas' : 'far';
          const stateClass = memo ? 'has-memo' : 'no-memo';
          const iconColorClass = 'text-success';  // 금액이 있으면 항상 초록색

          valueElement.innerHTML = `
            <span class="memo-value-wrapper" data-bs-toggle="tooltip" data-bs-title="${tooltipText}" aria-label="${memo ? '메모 보기' : '메모를 작성해주세요'}">
              <span class="memo-amount-text">${formattedAmount}</span>
              <span class="memo-tooltip-trigger ${stateClass}">
                <i class="${iconType} fa-sticky-note ms-1 ${iconColorClass}"></i>
              </span>
            </span>
          `;
        } else {
          valueElement.textContent = formattedAmount;
        }

        valueElement.dataset.originalValue = formattedAmount;

        logger.debug(`[메모 필드 업데이트 완료] ${fieldName}: ${formattedAmount}, 메모: ${memo ? '있음' : '없음'}`);
      } else {
        logger.warn(`[updateMemoButtonIcons] editable-value 요소를 찾을 수 없음: ${fieldName}`);
      }
    });

    // Bootstrap tooltip 재초기화 (DOM 변경 후 필수)
    try {
      // 수금 카드 내의 모든 tooltip 재초기화
      const tooltipTriggerList = collectionCard.querySelectorAll('[data-bs-toggle="tooltip"]');
      tooltipTriggerList.forEach(tooltipTriggerEl => {
        // 기존 tooltip 인스턴스 제거 (있으면)
        const existingTooltip = window.bootstrap?.Tooltip.getInstance(tooltipTriggerEl);
        if (existingTooltip) {
          existingTooltip.dispose();
        }
        // 새 tooltip 인스턴스 생성
        new window.bootstrap.Tooltip(tooltipTriggerEl);
      });
      logger.debug('[Bootstrap Tooltip] 재초기화 완료');
    } catch (error) {
      logger.error('[Bootstrap Tooltip] 재초기화 실패:', error);
    }
  }

  /**
   * 아코디언 내부 필드 업데이트 (공사 취소/재개 시)
   */
  updateAccordionFields(projectCode, updatedProject) {
    // accordionContainer 자체를 사용 (project-accordion-content는 존재하지 않음)
    const accordion = this.accordionContainer;
    if (!accordion) {
      logger.warn(`[updateAccordionFields] 아코디언 컨테이너를 찾을 수 없음: ${projectCode}`);
      return;
    }

    // 1. 수금 관련 특이사항 업데이트
    const receivableNotesField = accordion.querySelector('[data-field="수금 관련 특이사항"] .editable-value');
    if (receivableNotesField) {
      receivableNotesField.textContent = updatedProject['수금 관련 특이사항'] || '-';
    }

    // 2. 수금 확인 체크박스 업데이트
    const collectionConfirmedCheckbox = accordion.querySelector('[data-field="수금 확인"] input[type="checkbox"]');
    if (collectionConfirmedCheckbox) {
      // 🔥 normalizeStatus를 사용하여 다양한 형식("완료", "true", true 등) 일관되게 처리
      const isConfirmed = this.unifiedBadgeSystem.collectionBadge.normalizeStatus(updatedProject['수금 확인']) === 'true';
      collectionConfirmedCheckbox.checked = isConfirmed;
    }

    // 3. 공사 확정일 업데이트
    const constructionConfirmedField = accordion.querySelector('[data-field="공사 확정"] .editable-value');
    if (constructionConfirmedField) {
      const newDate = updatedProject['공사 확정'] || updatedProject['공사 확정일'] || '';
      constructionConfirmedField.textContent = newDate || '-';
    }

    logger.debug(`[updateAccordionFields] 필드 업데이트 완료: ${projectCode}`);
  }

  /**
   * 공사 취소 사유 입력 모달 (앱 표준 Bootstrap 모달, AsView 스타일과 통일). 2026-09-16.
   * @returns {Promise<string|null>} 입력한 사유(trim), 닫기/빈값이면 null.
   */
  async _promptCancelReason(projectCode) {
    // 공사 취소 때 연결된 캘린더 일정 — 같은 창에서 고르고, 버튼 글자가 결과를 말한다(11-29 부장님)
    const info = await fetchLinks(projectCode);
    this._calendarPick = [];
    const cal = info.enabled && info.links && info.links.length ? { items: info.links, mode: 'delete', title: '연결된 캘린더 일정' } : null;
    return this._promptReasonModal(projectCode, {
      calendar: cal,
      title: '공사 취소', icon: 'fa-ban', color: '#dc3545', submit: '취소 확정', label: '취소 사유',
      notice: '취소는 <b>바로 반영</b>되며, <b>매출 0원 처리</b>는 경영지원 확인(✅) 후 완료됩니다.',
      placeholder: '예: 고객 변심 / 타업체 진행 / 계약 해지',
    });
  }

  /**
   * 공사 재개 사유 입력 모달 (2026-11-03 경영지원 요청 — 슬랙 [취소 되돌리기]도 사유 창).
   * @returns {Promise<string|null>}
   */
  async _promptResumeReason(projectCode) {
    // 취소 때 지운 캘린더 일정 — 다시 만들지 같은 창에서 고른다
    const info = await fetchLinks(projectCode);
    this._calendarPick = [];
    const cal = info.enabled && info.deleted && info.deleted.length ? { items: info.deleted, mode: 'restore', title: '취소 때 지운 캘린더 일정' } : null;
    return this._promptReasonModal(projectCode, {
      calendar: cal,
      title: '공사 재개', icon: 'fa-play', color: '#0d6efd', submit: '재개 확정', label: '재개 사유',
      notice: '공사 취소가 풀리고 <b>금액이 취소 전으로</b> 돌아갑니다. 경영지원에는 #영업_관리 카드로 알립니다.',
      placeholder: '예: 고객이 다시 진행 요청 / 잘못 취소함',
    });
  }

  /** 취소·재개 공용 사유 입력 모달 (o: title·icon·color·submit·label·notice·placeholder). */
  _promptReasonModal(projectCode, o) {
    return new Promise((resolve) => {
      let host = document.getElementById('cancelReasonModalHost');
      if (!host) {
        host = document.createElement('div');
        host.id = 'cancelReasonModalHost';
        document.body.appendChild(host);
      }
      host.innerHTML = `
        <div class="modal fade" id="cancelReasonModal" tabindex="-1" aria-labelledby="cancelReasonModalTitle">
          <div class="modal-dialog modal-dialog-centered" style="max-width:520px;"><div class="modal-content">
            <div class="modal-header" style="background-color:#fafbfc; border-bottom:1px solid var(--gray-200); padding:1.1rem 1.25rem;">
              <h5 class="modal-title" id="cancelReasonModalTitle" style="font-weight:600; color:var(--gray-900); display:flex; align-items:center; gap:0.5rem;">
                <i class="fas ${o.icon}" style="color:${o.color};" aria-hidden="true"></i>${o.title} — ${projectCode}</h5>
              <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="닫기"></button></div>
            <div class="modal-body" style="padding:1.25rem;">
              <div style="font-size:var(--font-size-sm); color:var(--gray-700); background:var(--gray-50); border:1px solid var(--gray-200); border-radius:6px; padding:0.6rem 0.8rem; margin-bottom:0.9rem;">
                ${o.notice}
              </div>
              <label class="form-label" for="cancelReasonInput" style="font-weight:600;">${o.label} <span style="color:#dc3545;" aria-hidden="true">*</span></label>
              <textarea id="cancelReasonInput" class="form-control" rows="3" aria-required="true"
                aria-describedby="cancelReasonAlert" placeholder="${o.placeholder}"></textarea>
              <div id="cancelReasonAlert" class="text-danger small mt-2" role="alert"></div>
              ${o.calendar ? '<div id="cancelReasonCal" style="margin-top:.9rem;">' + calendarSection(o.calendar.items, o.calendar.mode, o.calendar.title) + '</div>' : ''}
            </div>
            <div class="modal-footer" style="background-color:var(--gray-50); border-top:1px solid var(--gray-200); padding:0.85rem 1.25rem;">
              <button type="button" class="btn as-btn-cancel" data-bs-dismiss="modal">닫기</button>
              <button type="button" class="btn as-btn-submit" id="cancelReasonSubmit"
                style="background-color:${o.color}; border-color:${o.color}; color:#fff;">${o.submit}</button>
            </div>
          </div></div>
        </div>`;
      const el = host.querySelector('#cancelReasonModal');
      let modal;
      try {
        modal = new bootstrap.Modal(el);
      } catch (_) {
        // Bootstrap 미로드 등 fallback — 기본 prompt
        host.innerHTML = '';
        const v = (window.prompt(`${o.label} (필수)`) || '').trim();
        resolve(v || null);
        return;
      }
      let submitted = false;
      const submitBtn = el.querySelector('#cancelReasonSubmit');
      const calBox = el.querySelector('#cancelReasonCal');
      if (calBox) wireSection(calBox, submitBtn, o.submit, o.calendar.mode);
      submitBtn.addEventListener('click', () => {
        this._calendarPick = calBox ? readChecked(calBox) : [];
        const v = (el.querySelector('#cancelReasonInput').value || '').trim();
        if (!v) {
          el.querySelector('#cancelReasonAlert').textContent = `${o.label}를 입력해야 합니다.`;
          return;
        }
        submitted = true;
        resolve(v);
        modal.hide();
      });
      el.addEventListener('hidden.bs.modal', () => {
        if (!submitted) resolve(null);
        host.innerHTML = '';
      }, { once: true });
      modal.show();
      setTimeout(() => { try { el.querySelector('#cancelReasonInput').focus(); } catch (_) {} }, 250);
    });
  }

  /**
   * 공사 취소 처리
   */
  async cancelConstruction(projectCode) {
    // 2026-09-16: 취소 사유 필수 입력(앱 스타일 모달). 매출(총액)=0 은 경영지원(샛별) 확인 후 반영.
    const reason = await this._promptCancelReason(projectCode);
    if (!reason) {
      return;  // 닫기/빈 사유 → 취소 안 함
    }

    // 버튼 찾기 및 로딩 상태 설정
    const cancelBtn = document.querySelector(`.cancel-construction-btn[data-project-code="${projectCode}"]`);
    if (!cancelBtn) {
      logger.error('[cancelConstruction] 취소 버튼을 찾을 수 없습니다.');
      return;
    }

    const originalBtnHTML = cancelBtn.innerHTML;
    cancelBtn.disabled = true;
    cancelBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>취소 중...';

    // 원래 상태 저장 (롤백용)
    const originalData = window.projectListApp?.stateManager?.findProject(projectCode);

    try {
      const _to = ('AbortSignal' in window && typeof AbortSignal.timeout === 'function')
        ? { signal: AbortSignal.timeout(120000) } : {};
      // 최소 400ms 노출 보장 — write-behind 응답이 100ms 이내면 스피너가 정지된 것처럼 보이는 문제 방지
      const _minShow = new Promise(r => setTimeout(r, 400));
      const [response] = await Promise.all([
        fetch('/api/project/cancel', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify({ projectCode, reason, _calendar_delete: this._calendarPick || [] }),
          ..._to,
        }),
        _minShow,
      ]);

      // 응답 body 안전하게 파싱 (재시작 중 응답 잘림 등 방어)
      let result;
      try {
        const text = await response.text();
        result = text ? JSON.parse(text) : {};
      } catch (parseErr) {
        throw new Error(response.ok
          ? '서버 응답 처리 중 문제가 발생했습니다. 잠시 후 다시 시도해 주세요.'
          : `서버 오류 (HTTP ${response.status})`);
      }

      if (result.success && result.updated_project) {
        if (this._calendarPick && this._calendarPick.length) showUndo(projectCode, this._calendarPick);
        // 1. 아코디언 내부 UI 업데이트 (수금확인, 공사확정일, 특이사항)
        this.updateAccordionFields(projectCode, result.updated_project);

        // 2. 버튼 업데이트
        const buttonContainer = document.querySelector(`.project-title-section[data-project-code="${projectCode}"] .project-actions-container`);
        if (buttonContainer) {
          buttonContainer.innerHTML = this.generateCancelResumeButton(projectCode, result.updated_project);
        }

        // 3. 취소 스타일 적용 (그레이스케일, 워터마크)
        this.applyCancelledProjectStyles(projectCode);

        // 4. StateManager 동기화 — 필터 재적용 함께 실행 (필터 우선)
        // 취소로 필터 조건에 안 맞아진 프로젝트가 필터 리스트에 남아있으면 UX 혼란.
        // 필터 정확성 우선. 리스트 리렌더로 아코디언 리셋될 수 있는데 이는 사용자가
        // 직접 조작한 결과라 자연스러움.
        if (window.projectListApp?.stateManager) {
          window.projectListApp.stateManager.updateSingleProject(projectCode, result.updated_project);
        }

        // 5. 메인 테이블 행 업데이트
        this.updateMainTableRow(projectCode, '공사취소');

        // 6. 전역 이벤트 발생
        window.dispatchEvent(new CustomEvent('projectUpdated', {
          detail: {
            projectCode: projectCode,
            action: 'cancel_construction',
            updatedProject: result.updated_project,
            partialUpdate: true
          }
        }));

        this.showMessage('공사가 취소되었습니다. (매출 0원 반영은 경영지원 확인 후)', 'success');
      } else {
        const err = new Error(result.error || '공사 취소에 실패했습니다.');
        if (result.error_id) err.error_id = result.error_id;
        throw err;
      }

    } catch (error) {
      logger.error('[cancelConstruction] 오류:', error);

      // 롤백 시도
      if (originalData && window.projectListApp?.stateManager) {
        logger.warn('[cancelConstruction] 롤백 시도 중...');
        window.projectListApp.stateManager.updateSingleProject(projectCode, originalData);
      }

      // 버튼 상태 복원
      if (cancelBtn) {
        cancelBtn.disabled = false;
        cancelBtn.innerHTML = originalBtnHTML;
      }

      this.showMessage(error.message || '공사 취소 중 오류가 발생했습니다.', 'error');
    }
  }

  /**
   * 공사 재개 처리 (취소 상태에서)
   */
  async resumeConstruction(projectCode) {
    // 2026-11-03: 확인 창 대신 재개 사유(필수) — #영업_관리 재개 카드·슬랙 스레드에 남음
    const reason = await this._promptResumeReason(projectCode);
    if (!reason) {
      return;
    }

    // 버튼 찾기 및 로딩 상태 설정
    const resumeBtn = document.querySelector(`.resume-construction-btn[data-project-code="${projectCode}"]`);
    if (!resumeBtn) {
      logger.error('[resumeConstruction] 재개 버튼을 찾을 수 없습니다.');
      return;
    }

    const originalBtnHTML = resumeBtn.innerHTML;
    resumeBtn.disabled = true;
    resumeBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>재개 중...';

    // 원래 상태 저장 (롤백용)
    const originalData = window.projectListApp?.stateManager?.findProject(projectCode);

    try {
      const _to = ('AbortSignal' in window && typeof AbortSignal.timeout === 'function')
        ? { signal: AbortSignal.timeout(120000) } : {};
      // 최소 400ms 노출 보장 (스피너 정지 오해 방지)
      const _minShow = new Promise(r => setTimeout(r, 400));
      const [response] = await Promise.all([
        fetch('/api/project/resume', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify({ projectCode, reason, _calendar_restore: this._calendarPick || [] }),
          ..._to,
        }),
        _minShow,
      ]);

      // 응답 body 안전하게 파싱 (재시작 중 응답 잘림 등 방어)
      let result;
      try {
        const text = await response.text();
        result = text ? JSON.parse(text) : {};
      } catch (parseErr) {
        throw new Error(response.ok
          ? '서버 응답 처리 중 문제가 발생했습니다. 잠시 후 다시 시도해 주세요.'
          : `서버 오류 (HTTP ${response.status})`);
      }

      if (result.success && result.updated_project) {
        // 1. 아코디언 내부 UI 업데이트 (필드 복원)
        this.updateAccordionFields(projectCode, result.updated_project);

        // 2. 버튼 업데이트
        const buttonContainer = document.querySelector(`.project-title-section[data-project-code="${projectCode}"] .project-actions-container`);
        if (buttonContainer) {
          buttonContainer.innerHTML = this.generateCancelResumeButton(projectCode, result.updated_project);
        }

        // 3. 취소 스타일 제거
        this.removeCancelledProjectStyles(projectCode);

        // 4. StateManager 동기화 — 필터 재적용 함께 실행 (필터 우선, 취소와 대칭)
        if (window.projectListApp?.stateManager) {
          window.projectListApp.stateManager.updateSingleProject(projectCode, result.updated_project);
        }

        // 5. 메인 테이블 행 업데이트 (상태 재계산)
        this.updateMainTableRow(projectCode, null);

        // 6. 전역 이벤트 발생
        window.dispatchEvent(new CustomEvent('projectUpdated', {
          detail: {
            projectCode: projectCode,
            action: 'resume_construction',
            updatedProject: result.updated_project,
            partialUpdate: true
          }
        }));

        this.showMessage('공사가 재개되었습니다.', 'success');
      } else if (result.success && result.already_active) {
        // 이미 정상 상태 (백엔드가 200 + already_active=true 반환) — 실패 아님
        // 사용자에게 정보만 알리고 재개 버튼 로딩 해제
        this.showMessage('이미 정상 상태입니다.', 'info');
        resumeBtn.disabled = false;
        resumeBtn.innerHTML = originalBtnHTML;
      } else {
        const err = new Error(result.error || '공사 재개에 실패했습니다.');
        if (result.error_id) err.error_id = result.error_id;
        throw err;
      }

    } catch (error) {
      logger.error('[resumeConstruction] 오류:', error);

      // 롤백 시도
      if (originalData && window.projectListApp?.stateManager) {
        logger.warn('[resumeConstruction] 롤백 시도 중...');
        window.projectListApp.stateManager.updateSingleProject(projectCode, originalData);
      }

      // 버튼 상태 복원
      if (resumeBtn) {
        resumeBtn.disabled = false;
        resumeBtn.innerHTML = originalBtnHTML;
      }

      this.showMessage(error.message || '공사 재개 중 오류가 발생했습니다.', 'error');
    }
  }

  isProjectCancelled(projectData) {
    if (!projectData) return false;
    const notes = projectData['수금 관련 특이사항'] || '';
    return typeof notes === 'string' && /공사\s*취소/.test(notes);
  }

  /** 관리자(admin·super_admin) 여부 — 취소된 공사 편집 허용 판단 */
  isAdminUser() {
    const role = window.userRole || '';
    return role === 'admin' || role === 'super_admin';
  }

  toggleCancelledStyles(projectCode, isCancelled) {
    if (isCancelled) {
      this.applyCancelledProjectStyles(projectCode);
    } else {
      this.removeCancelledProjectStyles(projectCode);
    }
  }

  getAccordionShell() {
    return this.accordionContainer?.querySelector('.accordion-shell') || null;
  }

  /**
   * 취소된 프로젝트 스타일 적용
   */
  applyCancelledProjectStyles(projectCode) {
    const shell = this.getAccordionShell();
    if (!shell) {
      logger.warn(`[applyCancelledProjectStyles] 아코디언 컨테이너를 찾을 수 없음: ${projectCode}`);
      return;
    }

    shell.classList.add('project-cancelled');

    // 관리자: 취소 표기(회색·워터마크)는 그대로, 편집은 가능 (2026-10-16). CSS .admin-editable 이
    //   취소 아코디언의 pointer-events:none 을 풀어줌.
    if (this.isAdminUser()) {
      shell.classList.add('admin-editable');
    } else {
      // 편집 버튼만 비활성화 (재개 버튼은 제외)
      const editButtons = shell.querySelectorAll('.unified-edit-btn');
      editButtons.forEach(btn => {
        btn.disabled = true;
        btn.classList.add('disabled');
      });

      // 편집 가능한 필드 비활성화
      const editableFields = shell.querySelectorAll('.editable-value');
      editableFields.forEach(field => {
        field.setAttribute('contenteditable', 'false');
        field.style.pointerEvents = 'none';
      });
    }

    // 워터마크 추가
    const cardBody = shell.querySelector('.card-body');
    if (cardBody && !cardBody.querySelector('.cancelled-watermark')) {
      const watermark = document.createElement('div');
      watermark.className = 'cancelled-watermark';
      watermark.textContent = '공사 취소';
      cardBody.style.position = 'relative';
      cardBody.appendChild(watermark);
    }

    // 재개 버튼이 있으면 명시적으로 활성화 (CSS에서 비활성화되지 않도록)
    const resumeBtn = shell.querySelector('.resume-construction-btn');
    if (resumeBtn) {
      resumeBtn.disabled = false;
      resumeBtn.style.pointerEvents = 'auto';
      resumeBtn.classList.remove('disabled');
    }
  }

  /**
   * 취소된 프로젝트 스타일 제거
   */
  removeCancelledProjectStyles(projectCode) {
    const shell = this.getAccordionShell();
    if (!shell) {
      logger.warn(`[removeCancelledProjectStyles] 아코디언 컨테이너를 찾을 수 없음: ${projectCode}`);
      return;
    }

    shell.classList.remove('project-cancelled', 'admin-editable');


    const editButtons = shell.querySelectorAll('.unified-edit-btn');
    editButtons.forEach(btn => {
      btn.disabled = false;
      btn.classList.remove('disabled');
    });

    const editableFields = shell.querySelectorAll('.editable-value');
    editableFields.forEach(field => {
      field.removeAttribute('contenteditable');
      field.style.pointerEvents = '';
    });

    const watermark = shell.querySelector('.cancelled-watermark');
    if (watermark) {
      watermark.remove();
    }
  }

  /**
   * 메인 테이블 행 업데이트 (공사 취소/재개 시)
   * @param {string} projectCode - 프로젝트 코드
   * @param {string|null} newStatus - 새 상태 ('공사취소' 또는 null for 재계산)
   */
  updateMainTableRow(projectCode, newStatus) {
    try {
      // ProjectTable 컴포넌트의 table 인스턴스 가져오기
      const table = window.projectListApp?.components?.table?.table;
      if (!table) {
        logger.warn('[updateMainTableRow] DataTable 인스턴스를 찾을 수 없습니다.');
        return;
      }

      const accordionWasOpen = this.isOpen && this.currentProject?.['프로젝트 코드'] === projectCode;

      // 해당 프로젝트 코드의 행 찾기 (필터/검색 무시하고 모든 데이터 검색)
      const rowData = table.rows({search: 'removed'}).data().toArray().find(row =>
        row['프로젝트 코드'] === projectCode
      );

      if (!rowData) {
        logger.warn(`[updateMainTableRow] 프로젝트 ${projectCode}을(를) 찾을 수 없습니다.`);
        return;
      }

      // 데이터 업데이트
      if (newStatus === '공사취소') {
        rowData['수금 관련 특이사항'] = '공사 취소';
        rowData['수금 확인'] = false;  // 수금 확인 false로 설정
        rowData['공사 확정'] = '';      // 공사 확정일 초기화
      } else if (newStatus === null) {
        // 재개 시 특이사항 초기화
        rowData['수금 관련 특이사항'] = '';

        if (window.dayjs) {
          rowData['공사 확정'] = window.dayjs().format('YYYY-MM-DD');
        } else {
          const now = new Date();
          const yyyy = now.getFullYear();
          const mm = String(now.getMonth() + 1).padStart(2, '0');
          const dd = String(now.getDate()).padStart(2, '0');
          rowData['공사 확정'] = `${yyyy}-${mm}-${dd}`;
        }
      }

      // DataTable 행 찾기 및 업데이트
      const rowIndex = table.rows().data().toArray().findIndex(row =>
        row['프로젝트 코드'] === projectCode
      );

      if (rowIndex !== -1) {
        const row = table.row(rowIndex);
        row.data(rowData);

        if (accordionWasOpen) {
          // 아코디언이 열린 상태에서는 draw를 지연하고 상태를 재설정
          this.pendingTableUpdate = true;
        } else {
          row.invalidate().draw(false);
        }

        // 행 DOM 요소 가져오기
        const rowNode = row.node();
        if (rowNode) {
          const isCancelledNow = this.isProjectCancelled(rowData);
          if (isCancelledNow) {
            rowNode.classList.add('project-cancelled-row');
          } else {
            rowNode.classList.remove('project-cancelled-row');
          }

          if (!isCancelledNow) {
            rowNode.classList.add('row-flash');
            setTimeout(() => {
              rowNode.classList.remove('row-flash');
            }, 1000);
          }
        }

        if (accordionWasOpen) {
          // 안전한 방식: draw로 모든 렌더러 적용 후 아코디언 재오픈
          const savedProjectCode = projectCode;
          const savedProjectData = { ...rowData };

          // 테이블 업데이트 (배지, 날짜, 금액 등 모든 렌더러 정상 작동)
          row.invalidate().draw(false);

          // draw 완료 후 취소 스타일 클래스 재적용 + 아코디언 재오픈
          // (2026-07-07): draw가 tr DOM을 새로 생성해서 line 3130에서 붙인
          // .project-cancelled-row 클래스가 유실됨. rowCallback이 실행되긴 하지만
          // 취소 상태 매칭이 확실치 않으므로 여기서 명시적으로 재적용.
          setTimeout(() => {
            const freshRow = table.row(rowIndex);
            const freshRowNode = freshRow?.node();
            if (freshRowNode) {
              const isCancelled = this.isProjectCancelled(rowData);
              if (isCancelled) {
                freshRowNode.classList.add('project-cancelled-row');
              } else {
                freshRowNode.classList.remove('project-cancelled-row');
              }
            }
            this.reopenAccordion(savedProjectCode, savedProjectData);
          }, 0);
        }

        logger.debug(`[updateMainTableRow] 프로젝트 ${projectCode} 행 업데이트 완료`);
      }

    } catch (error) {
      logger.error('[updateMainTableRow] 오류:', error);
    }
  }

  /**
   * 아코디언 상태를 강제로 초기화 (테이블이 재렌더링 되었을 때 사용)
   */
  hardResetAccordionState() {
    this.isOpen = false;
    this.currentProject = null;
    this.originalProjectCode = null;
    this.currentRowNumber = null;
    this.pendingTableUpdate = false;

    if (this.accordionContainer) {
      this.accordionContainer.classList.remove('show', 'accordion-slide-down', 'accordion-slide-up');
    }

    document.querySelectorAll('.accordion-row').forEach(row => row.remove());
    document.querySelectorAll('tbody tr.table-active').forEach(row => row.classList.remove('table-active'));
  }

  /**
   * 폴더 열기 (폴더 ID가 아닌 값: Drive 링크·옛 PC 경로).
   * 2026-11-13 보안 점검: 서버는 더 이상 아무것도 실행하지 않고, 검증된 Drive 주소만 돌려준다.
   * Drive 주소면 브라우저 새 탭으로 열고, PC 경로면 클립보드에 복사해 탐색기 주소창에 붙여 넣게 한다.
   */
  async openFolder(projectCode) {
    if (!projectCode) {
      logger.error('[폴더 열기] 프로젝트 코드가 없습니다');
      return;
    }

    try {
      const response = await fetch(`/api/folder/open/${encodeURIComponent(projectCode)}`, {
        credentials: 'same-origin'
      });
      const data = await response.json();

      if (data.success && typeof data.url === 'string' && data.url.startsWith('https://drive.google.com/')) {
        // 'noopener' 를 넘기면 창이 열려도 null 이 돌아와 매번 '팝업이 막혀' 경고가 떴다(11-15) — 열고 나서 끊는다
        const win = window.open(data.url, '_blank');
        if (win) {
          win.opener = null;
        } else {
          this.showMessage('팝업이 막혀 폴더를 열지 못했습니다. 브라우저에서 이 사이트의 팝업을 허용해 주세요.', 'warning');
        }
        return;
      }

      if (data.folder_type === 'local_path' && data.folder_path) {
        try {
          await navigator.clipboard.writeText(data.folder_path);
          this.showMessage('PC 폴더 경로라 웹에서 바로 열 수 없습니다. 경로를 복사했으니 탐색기 주소창에 붙여 넣으세요.', 'info');
        } catch (_) {
          this.showMessage('PC 폴더 경로라 웹에서 바로 열 수 없습니다. 경로를 복사해 탐색기 주소창에 붙여 넣으세요.', 'info');
        }
        return;
      }

      this.showMessage(data.error || '폴더를 열 수 없습니다.', 'error');
    } catch (error) {
      logger.error('[폴더 열기 오류]', error);
      this.showMessage('폴더를 여는 중 오류가 났습니다.', 'error');
    }
  }

  /**
   * 유틸리티 메서드들
   */
  formatCollectionStatus(status) {
    return this.unifiedBadgeSystem.createBadge('collection', status);
  }

  formatDate(dateString) {
    if (!dateString || dateString === '-') return '-';

    try {
      if (typeof dateString === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(dateString)) {
        return dateString;
      }

      const date = new Date(dateString);
      if (isNaN(date.getTime())) return dateString;

      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');

      return `${year}-${month}-${day}`;
    } catch (error) {
      return dateString;
    }
  }

  parseDate(dateString) {
    // 엄격한 빈 값 처리 - 다양한 빈 값 형태 처리
    if (!dateString ||
        dateString === '-' ||
        dateString === '' ||
        dateString === null ||
        dateString === undefined ||
        dateString === 'undefined' ||
        dateString === 'null' ||
        String(dateString).trim() === '' ||
        String(dateString).trim() === '-' ||
        String(dateString).trim().toLowerCase() === 'null') {
      return '';
    }

    // 문자열로 변환하고 trim
    const dateStr = String(dateString).trim();

    // 빈 문자열이면 반환
    if (dateStr === '') {
      return '';
    }

    // YYYY/M/D 형식을 YYYY-MM-DD로 변환
    if (dateStr.includes('/')) {
      const parts = dateStr.split('/');
      if (parts.length === 3 && parts.every(part => !isNaN(parseInt(part)))) {
        const year = parts[0];
        const month = parts[1].padStart(2, '0');
        const day = parts[2].padStart(2, '0');
        return `${year}-${month}-${day}`;
      }
    }

    // YYYY-MM-DD 형식은 그대로 반환 (더 엄격한 검증)
    if (dateStr.includes('-') && /^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      // 실제 유효한 날짜인지 검증
      const [year, month, day] = dateStr.split('-').map(Number);
      if (year >= 1900 && year <= 2100 && month >= 1 && month <= 12 && day >= 1 && day <= 31) {
        return dateStr;
      }
    }

    // 다른 형식 시도 - 더 엄격한 검증
    try {
      const date = new Date(dateStr);
      if (isNaN(date.getTime()) || date.getFullYear() < 1900 || date.getFullYear() > 2100) {
        return '';
      }

      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      return `${year}-${month}-${day}`;
    } catch (error) {
      return '';
    }
  }

  /**
   * 날짜를 구글 시트 저장용 형식(YYYY/MM/DD)으로 변환 (레거시 동일)
   */
  formatDateForSave(dateString) {
    if (!dateString || dateString === '-') return '';

    // YYYY-MM-DD → YYYY/MM/DD 변환
    if (dateString.includes('-')) {
      const parts = dateString.split('-');
      if (parts.length === 3) {
        return `${parts[0]}/${parts[1]}/${parts[2]}`;
      }
    }

    return dateString;
  }

  /**
   * 수금 날짜를 오늘로 설정 (레거시 동일)
   */
  setCollectionDateToToday(projectCode) {
    // 이미 수금 날짜가 있으면 그대로 둠 — 다 받은 공사의 금액 오타만 고쳐도 날짜가 오늘로 바뀌던 것 (2026-10-28).
    //   날짜는 로컬(한국) 기준: toISOString()은 UTC라 08:00~08:59 에는 어제 날짜가 들어갔음.
    //   Returns 실제로 넣은 날짜('' = 안 바꿈).
    const collectionCard = document.getElementById(`card-collection-${projectCode}`);
    const dateInput = collectionCard?.querySelector('[data-field="수금 날짜"] input[type="date"]');
    if (!dateInput || dateInput.value) return '';
    const d = new Date();
    const today = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    dateInput.value = today;
    return today;
  }

  /**
   * 수금 날짜를 초기화 (레거시 동일)
   */
  resetCollectionDate(projectCode) {
    const collectionCard = document.getElementById(`card-collection-${projectCode}`);

    if (collectionCard) {
      const dateField = collectionCard.querySelector('[data-field="수금 날짜"]');
      if (dateField) {
        // 편집 모드인지 확인
        const dateInput = dateField.querySelector('input[type="date"]');
        if (dateInput) {
          dateInput.value = '';        }
      }
    }
  }

  formatCurrency(amount) {
    if (!amount || amount === '-') return '-';

    const numValue = typeof amount === 'string' ?
      parseFloat(amount.replace(/[^0-9.-]/g, '')) :
      parseFloat(amount);

    if (isNaN(numValue) || numValue === 0) return '-';

    return numValue.toLocaleString() + '원';
  }

  parseNumeric(value) {
    if (!value || value === '-') return '';

    const numValue = typeof value === 'string' ?
      parseFloat(value.replace(/[^0-9.-]/g, '')) :
      parseFloat(value);

    return isNaN(numValue) ? '' : numValue.toString();
  }

  /**
   * HTML 특수문자 이스케이프 (XSS 방지)
   */
  escapeHTML(str) {
    if (!str) return '';
    return str.replace(/[&<>"']/g, function(match) {
      return {
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        '"': '&quot;',
        "'": '&#39;'
      }[match];
    });
  }

  /**
   * 아코디언 내부의 모든 툴팁 초기화
   * Bootstrap 5 표준 방식: data-bs-toggle="tooltip" 속성 사용
   */
  initializeAccordionTooltips() {
    if (!this.accordionContainer) return;

    // 기존 툴팁 인스턴스 제거 (메모리 누수 방지)
    const existingTooltips = this.accordionContainer.querySelectorAll('[data-bs-toggle="tooltip"]');
    existingTooltips.forEach(el => {
      const instance = window.bootstrap?.Tooltip.getInstance(el);
      if (instance) {
        instance.dispose();
      }
    });

    // 새로 렌더링된 모든 [data-bs-toggle="tooltip"] 요소에 대해 툴팁 초기화
    const tooltipElements = this.accordionContainer.querySelectorAll('[data-bs-toggle="tooltip"]');
    tooltipElements.forEach(el => {
      if (window.bootstrap && window.bootstrap.Tooltip) {
        new window.bootstrap.Tooltip(el, {
          container: 'body',  // 툴팁이 테이블 바깥에 표시되도록 함
          trigger: 'hover',
          placement: 'top',
          html: false
        });
      }
    });

    if (tooltipElements.length > 0) {
      logger.debug(`[ProjectRowAccordion] 툴팁 ${tooltipElements.length}개 초기화 완료`);
    }
  }

  formatBillStatus(rowData) {
    // 뱃지 형식으로 통일 (2026-07-14) — 부가세 뱃지와 시각적 통일.
    // 미발행/발행완료/현금(N입금)/부분 발행 등을 색으로 구분.
    const billValue = rowData['계산서'] ?? '';
    let displayValue = billValue;
    if (billValue === true || billValue === 'TRUE' || billValue === '✓' || billValue === 'true') {
      displayValue = '발행완료';
    }
    if (this.unifiedBadgeSystem && typeof this.unifiedBadgeSystem.createBadge === 'function') {
      return this.unifiedBadgeSystem.createBadge('invoice', displayValue);
    }
    // fallback (badge system 미초기화 시)
    return displayValue || '미발행';
  }

  /**
   * 계산서 값에서 카테고리별 아이콘 추출
   * 예: "일반-계약금, N입금-중도금" → 일반 아이콘 + N입금 아이콘
   */
  extractBillIcons(billValue) {
    if (!billValue || billValue === '-' || billValue === '미발행') {
      return '';
    }

    // 사용된 카테고리를 Set으로 수집 (중복 제거)
    const categories = new Set();
    const items = billValue.split(',').map(s => s.trim());

    items.forEach(item => {
      const parts = item.split('-');
      if (parts.length === 2) {
        const category = parts[0].trim();
        categories.add(category);
      }
    });

    // 각 카테고리에 대한 아이콘 생성
    let icons = '';
    categories.forEach(category => {
      icons += this.getBillStatusIcon(category);
    });

    return icons;
  }

  calculateMarginRate(rowData) {
    // 마진율 계산 로직 - Google Sheets와 동일하게 총액 1 기준
    const totalAmount = parseFloat(rowData['총액 1'] || rowData['총액1'] || rowData['총액'] || 0);
    const costs = parseFloat(rowData['제품대'] || 0) +
                 parseFloat(rowData['도급비'] || 0) +
                 parseFloat(rowData['자재비'] || 0) +
                 parseFloat(rowData['기타비'] || 0);

    if (totalAmount === 0) return '<span class="text-muted">-</span>';

    const marginRate = ((totalAmount - costs) / totalAmount) * 100;
    const colorClass = marginRate > 0 ? 'text-success fw-semibold' :
                       marginRate < 0 ? 'text-danger fw-semibold' : 'text-muted';

    return `<span class="${colorClass}">${marginRate.toFixed(1)}%</span>`;
  }

  /**
   * 계산된 필드들을 변경사항에 추가 (저장 시 계산 결과 포함)
   */
  addCalculatedFieldsToChanges(card, changes) {
    // 계산 필드들의 현재 값을 수집
    const calculatedFields = ['총액 2', '미수금', '마진율', '순익'];

    calculatedFields.forEach(fieldName => {
      const field = card.querySelector(`[data-field="${fieldName}"].editable-value.calculated-field`);
      if (field) {
        // textContent에서 값 추출 (span 태그 내부 텍스트)
        let value = field.textContent.trim();

        // 화폐 단위 제거 (1,000원 → 1000)
        if (fieldName === '총액 2' || fieldName === '미수금' || fieldName === '순익') {
          value = value.replace(/[^0-9-]/g, '');
        }
        // 퍼센트 제거 (15.5% → 15.5)
        else if (fieldName === '마진율') {
          value = value.replace(/[^0-9.-]/g, '');
        }

        // 값이 있으면 변경사항에 추가 (미수금은 0도 저장)
        if (value && value !== '-') {
          changes[fieldName] = value;
        }
      }
    });

    // 수금확인 자동 설정된 값도 포함 (잔금 입력 시 자동 설정됨)
    if (this.lastTriggeredField === '잔금') {
      const confirmBadge = card.querySelector('[data-field="수금 확인"] .collection-status-badge');
      const dateField = card.querySelector('[data-field="수금 날짜"]');

      if (confirmBadge) {
        const confirmValue = confirmBadge.dataset.status === 'true' ? 'true' : 'false';
        changes['수금 확인'] = confirmValue;
      }

      if (dateField) {
        const dateInput = dateField.querySelector('input');
        if (dateInput) {
          const dateValue = dateInput.value;
          if (dateValue && dateValue !== '-') {
            changes['수금 날짜'] = dateValue;
          }
        }
      }
    }
  }

  /**
   * 계산 필드인지 확인 (자동 계산되는 읽기 전용 필드)
   */
  isCalculatedField(fieldName) {
    const calculatedFields = [
      '총액 2',      // 총액1 + 부가세로 계산
      '총액2',       // 공백 없는 버전
      '미수금',      // 총액2 - (계약금 + 중도금 + 잔금)으로 계산 (백엔드에서 통일됨)
      '마진율',     // 마진율 계산 결과 (마진율 %)
      '순익'        // 순익 계산 결과 (총액1 - 모든 비용)
    ];

    return calculatedFields.includes(fieldName);
  }

  /**
   * 편집 중 실시간 계산 이벤트 리스너 추가 (레거시 동일)
   */
  addCalculationEventListeners(card, projectCode) {
    // 기존 계산 이벤트 리스너 제거 (중복 방지)
    this.removeCalculationEventListeners(card);

    // 편집 모드에서 총액1 변경 시 → 총액2 자동 계산 (개별 input 바인딩)
    const total1Input = card.querySelector('[data-field="총액 1"] input');
    if (total1Input) {
      const total1Handler = () => {
        this.lastTriggeredField = '총액 1';
        
        this.calculateTotal2FromTotal1(projectCode);
      };
      total1Input.addEventListener('input', total1Handler);
      total1Input._calculationHandler = total1Handler; // 제거용 참조 저장
    }

    // 부가세 체크박스 변경 시 → 총액2 자동 계산
    const vatCheckbox = card.querySelector('[data-field="부가세"] .vat-checkbox');
    if (vatCheckbox) {
      const vatHandler = () => {
        // 입금된 프로젝트의 '부가세 별도' 해제 → 확인 (취소 시 체크 복원 — change 재발송으로 뱃지·총액2 원복)
        if (!vatCheckbox.checked && !this._confirmVatOffWithDeposits(projectCode)) {
          vatCheckbox.checked = true;
          vatCheckbox.dispatchEvent(new Event('change'));
          return;
        }
        this.lastTriggeredField = '부가세';
        this.calculateTotal2FromTotal1(projectCode);
      };
      vatCheckbox.addEventListener('change', vatHandler);
      vatCheckbox._calculationHandler = vatHandler;
    }

    // 편집 모드에서 결제 관련 필드 변경 시 → 미수금 자동 계산 (개별 input 바인딩)
    const paymentFields = ['계약금', '중도금', '잔금']; // 총액2 제거 (계산 필드이므로 input 이벤트 없음)
    paymentFields.forEach(fieldName => {
      const paymentInput = card.querySelector(`[data-field="${fieldName}"] input`);
      if (paymentInput) {
        const paymentHandler = () => {
          this.lastTriggeredField = fieldName;

          this.calculateOutstandingAmount(projectCode);
          this._showPayerAmountHint(paymentInput, fieldName);
        };
        paymentInput.addEventListener('input', paymentHandler);
        paymentInput._calculationHandler = paymentHandler;
        this._showPayerAmountHint(paymentInput, fieldName);   // 편집 시작 때도 칸 주인 표시
      }
    });

    // 비용 관련 필드 변경 시 → 순익/마진율 자동 계산
    const costFields = ['제품대', '도급비', '자재비', '기타비'];
    costFields.forEach(fieldName => {
      const costInput = card.querySelector(`[data-field="${fieldName}"] input`);
      if (costInput) {
        const costHandler = () => {
          this.lastTriggeredField = fieldName;
          this.calculateProfitFields(projectCode);
        };
        costInput.addEventListener('input', costHandler);
        costInput._calculationHandler = costHandler;
      }
    });
  }

  /**
   * 나눠 내는 공사 편집 중 금액 칸 안내 (2026-10-20) — 칸 = 사람.
   *  · 부담자 칸: 마우스를 올리면 '임대인 이희승 · 부담 6,887,100원' (부담액보다 많이 적으면 빨간 테두리)
   *  · 부담자 없는 칸에 금액: 빨간 테두리 + 낸 사람의 칸에 적으라는 안내
   * 칸 옆에 글을 붙이면 좁은 칸이 세로로 길어져서(10-21 사용자 지적) 툴팁(title)·테두리로만 표시.
   */
  _showPayerAmountHint(input, stage) {
    if (!input) return;
    const payers = stagePayers(this.currentProject || {});
    const val = parseFloat(String(input.value || '').replace(/[^0-9]/g, '') || '0') || 0;
    const p = payers[stage];
    let text = '';
    let warn = false;
    if (p) {
      text = `${payerTitle(p)} · 부담 ${p.amount.toLocaleString()}원`;
      if (val > p.amount + 1) { text += ` — ${(val - p.amount).toLocaleString()}원 더 많음`; warn = true; }
    } else if (Object.keys(payers).length && val > 0) {
      text = '이 칸엔 부담자가 없습니다. 낸 사람의 칸에 적어 주세요.';
      warn = true;
    }
    if (text) input.title = text; else input.removeAttribute('title');
    input.classList.toggle('is-invalid', warn);
  }

  /**
   * 이미 입금된 프로젝트에서 '부가세 별도'를 해제할 때 확인 (2026-10-07 경영지원 요청).
   * 계산서 발행 예정이던 건을 고객이 입금 후 현금거래로 바꾸는 경우 — 받은 돈·발행된
   * 계산서를 먼저 확인하도록. 저장값이 '별도'가 아니었거나 입금 0원이면 묻지 않음(true).
   * @returns {boolean} true=해제 진행, false=취소
   */
  _confirmVatOffWithDeposits(projectCode) {
    const proj = this.currentProject || {};
    if (proj['프로젝트 코드'] && proj['프로젝트 코드'] !== projectCode) return true;
    const origSep = this.unifiedBadgeSystem?.vatBadge?.normalizeStatus(proj['부가세']) === 'true';
    if (!origSep) return true;

    const collectionCard = document.getElementById(`card-collection-${projectCode}`);
    const financialCard = document.getElementById(`card-financial-${projectCode}`);
    const readMoney = (cardEl, field, fallback) => {
      const input = cardEl?.querySelector(`[data-field="${field}"] input`);
      const raw = (input && input.offsetParent !== null) ? input.value : fallback;
      return parseFloat(String(raw ?? '').replace(/[^0-9]/g, '') || '0') || 0;
    };
    const paid = ['계약금', '중도금', '잔금']
      .map(stage => [stage, readMoney(collectionCard, stage, proj[stage])])
      .filter(([, amt]) => amt > 0);
    if (!paid.length) return true;

    const won = n => `${Math.round(n).toLocaleString('ko-KR')}원`;
    const total1 = readMoney(financialCard, '총액 1', proj['총액 1']);
    const lines = paid.map(([stage, amt]) => {
      const inv = String(proj[`${stage} 계산서`] ?? '').trim();   // 발행 / 미발행 / N입금 …
      const p = getStagePayer(proj, stage);                        // 나눠 내는 공사: 그 칸 사람
      return `· ${stage}${p ? `(${payerTitle(p)})` : ''} ${won(amt)} 입금${inv && inv !== '-' ? ` (계산서 ${inv})` : ''}`;
    });
    // 지금 총액 2 — 나눠 내는 공사의 '현금 · 부가세 없음' 몫은 부가세 없이 (2026-10-21)
    const total2Now = calcTotal2(total1, true, vatFreeAmount({ ...proj, 부가세: true }));
    const totalLine = total1 > 0
      ? `\n부가세를 해제하면 총액이 ${won(total2Now)} → ${won(total1)}로 바뀝니다.`
      : '';
    // 나눠 내는 공사: 사람별 부담액은 부가세 포함 금액이라 저절로 안 바뀜
    const payerLineMsg = Object.keys(stagePayers(proj)).length
      ? '\n나눠 내는 공사입니다. 사람별 부담액은 그대로 남으니 [부담자 설정]에서 함께 고쳐 주세요.\n'
      : '';
    return confirm(
      `⚠️ 이미 입금된 프로젝트입니다.\n${lines.join('\n')}\n${totalLine}\n${payerLineMsg}` +
      `받은 금액과 세금계산서 발행 여부를 확인한 뒤 진행하세요.\n\n` +
      `• 확인: 부가세 해제\n• 취소: 부가세 별도 유지`
    );
  }

  /**
   * 기존 계산 이벤트 리스너 제거 (중복 방지)
   */
  removeCalculationEventListeners(card) {
    const allInputs = card.querySelectorAll('input, .vat-checkbox');
    allInputs.forEach(input => {
      if (input._calculationHandler) {
        const eventType = input.classList.contains('vat-checkbox') ? 'change' : 'input';
        input.removeEventListener(eventType, input._calculationHandler);
        delete input._calculationHandler;
      }
    });
  }

  /**
   * 자동 계산식 1: 총액1 → 총액2 (부가세 포함/미포함) - 레거시 동일
   */
  calculateTotal2FromTotal1(projectCode, inputValue = null) {
    const financialCard = document.getElementById(`card-financial-${projectCode}`);
    if (!financialCard) {
      logger.warn(`[ERROR] [계산] 금액정보 카드를 찾을 수 없음: ${projectCode}`);
      return;
    }

    // 편집 모드인지 확인
    const isEditMode = financialCard.classList.contains('editing');

    // 편집 모드가 아니면 실행하지 않음 (API 값 사용)
    if (!isEditMode) {
      return;
    }

    // 총액1 값 가져오기 (매개변수가 있으면 사용, 없으면 필드에서 가져오기)
    let total1Value;
    if (inputValue !== null) {
      total1Value = parseFloat(inputValue.replace(/[^0-9.-]/g, '')) || 0;
    } else {
      const total1Input = financialCard.querySelector('[data-field="총액 1"] input');
      total1Value = parseFloat(total1Input.value?.replace(/[^0-9]/g, '') || '0') || 0;
    }

    

    // 부가세 체크박스 상태 가져오기
    const vatCheckbox = financialCard.querySelector('[data-field="부가세"] .vat-checkbox');
    const vatIncluded = vatCheckbox.checked;

    // 나눠 내는 공사: '현금 · 부가세 없음' 몫엔 부가세를 안 붙임 — 서버 _calculate_total2 와 같은 계산 (2026-10-21)
    const vatFree = vatIncluded ? vatFreeAmount({ ...(this.currentProject || {}), 부가세: true }) : 0;

    // 총액2 계산 — 서버·시트 수식과 같은 버림 + 끝자리 1/9원 보정 (2026-10-28: 일반 공사만 반올림이라
    //   편집 중 미리보기가 저장 결과와 1원 다르던 것)
    let total2Value = calcTotal2(total1Value, vatIncluded, vatFree);

    // NaN/Infinity 검증 및 안전 처리
    if (!Number.isFinite(total2Value)) {
      logger.warn(`[계산 필드 검증] 총액2 계산 오류: total1=${total1Value}, vatIncluded=${vatIncluded}, result=${total2Value}`);
      total2Value = total1Value || 0;  // 안전값으로 총액1 사용
    }

    // 음수 값 검증
    if (total2Value < 0) {
      logger.warn(`[계산 필드 검증] 총액2가 음수: ${total2Value} → 0으로 처리`);
      total2Value = 0;
    }

    

    // 총액2 필드 업데이트 (calculated-field이므로 display만 존재)
    const total2Display = financialCard.querySelector('[data-field="총액 2"].editable-value.calculated-field') ||
                          financialCard.querySelector('[data-field="총액2"].editable-value.calculated-field');

    if (total2Display) {
      const displayValue = total2Value > 0 ? `${parseInt(total2Value).toLocaleString('ko-KR')}원` : '-';
      total2Display.textContent = displayValue;
      // data-original-value는 저장 시에만 사용되므로 편집 중에는 업데이트 안 함
    }

    // 연쇄 계산 트리거 (즉시 실행)
    this.calculateOutstandingAmount(projectCode); // 미수금 재계산
    this.calculateProfitFields(projectCode);      // 마진율, 순익 재계산
  }

  /**
   * 자동 계산식 2: 미수금 및 수금확인/수금날짜 자동 설정 - 레거시 동일
   */
  calculateOutstandingAmount(projectCode) {
    const financialCard = document.getElementById(`card-financial-${projectCode}`);
    const collectionCard = document.getElementById(`card-collection-${projectCode}`);
    if (!financialCard || !collectionCard) return;

    // 총액2 가져오기 - 총액2는 읽기 전용 필드이므로 항상 display에서 가져옴
    let totalAmount = 0;

    // 다양한 selector로 총액2 요소 찾기 시도
    let total2Display = financialCard.querySelector('[data-field="총액 2"].editable-value');
    if (!total2Display) {
      total2Display = financialCard.querySelector('[data-field="총액2"].editable-value');
    }
    if (!total2Display) {
      total2Display = financialCard.querySelector('.editable-value[data-field="총액 2"]');
    }
    if (!total2Display) {
      total2Display = financialCard.querySelector('.editable-value[data-field="총액2"]');
    }
    if (total2Display) {
      // 총액2는 계산 필드이므로 display 요소에서만 값 추출
      const displayText = total2Display.textContent || total2Display.innerText || '';
      totalAmount = parseFloat(displayText.replace(/[^0-9]/g, '') || '0') || 0;
      
    } else {
      logger.error(`❌ [미수금] 총액2 display 요소를 찾을 수 없음 (financial 카드: ${financialCard?.id})`);

      // 디버깅: financial 카드의 모든 요소 출력
      if (financialCard) {
        const allEditableValues = financialCard.querySelectorAll('.editable-value');      }
    }

    // 결제 금액들 가져오기 - 편집 모드와 표시 모드 모두 고려
    let contractAmount = 0, midAmount = 0, finalAmount = 0;

    const contractInput = collectionCard.querySelector('[data-field="계약금"] input');
    const contractDisplay = collectionCard.querySelector('[data-field="계약금"] .editable-value');
    if (contractInput && contractInput.offsetParent !== null) {
      contractAmount = parseFloat(contractInput.value.replace(/[^0-9]/g, '') || '0') || 0;
    } else if (contractDisplay) {
      contractAmount = parseFloat((contractDisplay.textContent || '').replace(/[^0-9]/g, '') || '0') || 0;
    }

    const midInput = collectionCard.querySelector('[data-field="중도금"] input');
    const midDisplay = collectionCard.querySelector('[data-field="중도금"] .editable-value');
    if (midInput && midInput.offsetParent !== null) {
      midAmount = parseFloat(midInput.value.replace(/[^0-9]/g, '') || '0') || 0;
    } else if (midDisplay) {
      midAmount = parseFloat((midDisplay.textContent || '').replace(/[^0-9]/g, '') || '0') || 0;
    }

    const finalInput = collectionCard.querySelector('[data-field="잔금"] input');
    const finalDisplay = collectionCard.querySelector('[data-field="잔금"] .editable-value');
    if (finalInput && finalInput.offsetParent !== null) {
      finalAmount = parseFloat(finalInput.value.replace(/[^0-9]/g, '') || '0') || 0;
    } else if (finalDisplay) {
      finalAmount = parseFloat((finalDisplay.textContent || '').replace(/[^0-9]/g, '') || '0') || 0;
    }

    // 미수금 계산
    let outstandingAmount = totalAmount - contractAmount - midAmount - finalAmount;

    // NaN/Infinity 검증 및 안전 처리
    if (!Number.isFinite(outstandingAmount)) {
      logger.warn(`[계산 필드 검증] 미수금 계산 오류: totalAmount=${totalAmount}, payments=${contractAmount + midAmount + finalAmount}, result=${outstandingAmount}`);
      outstandingAmount = 0;
    }

    // 음수 허용 (과수금 상태일 수 있음) - 하지만 극단적인 값은 제한
    if (Math.abs(outstandingAmount) > 1e15) {  // 1000조 이상의 비정상 값
      logger.warn(`[계산 필드 검증] 미수금이 비정상적으로 큼: ${outstandingAmount} → 0으로 처리`);
      outstandingAmount = 0;
    }

    

    // 미수금 필드 업데이트 (calculated-field이므로 display만 존재)
    const outstandingDisplay = collectionCard.querySelector('[data-field="미수금"].editable-value.calculated-field');

    if (outstandingDisplay) {
      const colorClass = Math.abs(outstandingAmount) < 2 ? 'text-success fw-semibold' : 'text-danger fw-semibold';
      const displayValue = this.formatCurrency(outstandingAmount);
      outstandingDisplay.innerHTML = `<span class="${colorClass}">${displayValue}</span>`;
      
    }

    // 미수금 변경 시 수금확인 및 수금날짜 자동 설정 (개선: 모든 필드 변경에 반응)
    // 미수금에 영향을 주는 모든 필드: 총액1, 부가세, 계약금, 중도금, 잔금
    const fieldsAffectingOutstanding = ['총액 1', '총액1', '부가세', '계약금', '중도금', '잔금'];

    if (fieldsAffectingOutstanding.includes(this.lastTriggeredField)) {
      const confirmBadge = collectionCard.querySelector('[data-field="수금 확인"] .collection-status-badge');
      const dateInput = collectionCard.querySelector('[data-field="수금 날짜"] input');

      // 2원 미만 차이는 0 (시트 미수금 수식 ABS(...)<2 와 같은 기준 — 333만3,333원씩 3번 받은 공사 등)
      if (Math.abs(outstandingAmount) < 2) {
        // 미수금이 0이면 수금확인 = 완료, 수금날짜 = (비어 있을 때만) 오늘
        if (confirmBadge) {
          confirmBadge.dataset.status = 'true';
          confirmBadge.textContent = '완료';
          confirmBadge.className = 'badge ms-2 collection-status-badge';
          confirmBadge.style.backgroundColor = '#d1edcc';
          confirmBadge.style.color = '#0f5132';

          // 토글 버튼도 함께 업데이트
          const collectionCheckbox = collectionCard.querySelector('[data-field="수금 확인"] .collection-checkbox');
          if (collectionCheckbox) {
            collectionCheckbox.checked = true;
          }

          // 🆕 EditState에 수금 확인 기록
          if (this.editState && this.editState.isActive) {
            this.editState.updateField('수금 확인', 'true');
            logger.debug('[EditState] 수금 확인 자동 설정: true');
          }
        }
        // 수금 날짜 자동 설정 — 이미 날짜가 있으면 유지
        const setDate = this.setCollectionDateToToday(projectCode);

        // 🆕 EditState에 수금 날짜 기록 (새로 넣었을 때만)
        if (setDate && this.editState && this.editState.isActive) {
          this.editState.updateField('수금 날짜', setDate);
          logger.debug('[EditState] 수금 날짜 자동 설정:', setDate);
        }
      } else {
        // 미수금이 0보다 크면 수금확인 = 대기, 수금날짜 클리어
        if (confirmBadge) {
          confirmBadge.dataset.status = 'false';
          confirmBadge.textContent = '대기';
          confirmBadge.className = 'badge ms-2 collection-status-badge';
          confirmBadge.style.backgroundColor = '#fff3cd';
          confirmBadge.style.color = '#664d03';

          // 토글 버튼도 함께 업데이트
          const collectionCheckbox = collectionCard.querySelector('[data-field="수금 확인"] .collection-checkbox');
          if (collectionCheckbox) {
            collectionCheckbox.checked = false;
          }

          // 🆕 EditState에 수금 확인 기록
          if (this.editState && this.editState.isActive) {
            this.editState.updateField('수금 확인', 'false');
            logger.debug('[EditState] 수금 확인 자동 설정: false');
          }
        }
        // 수금 날짜 초기화 (레거시 resetCollectionDate 동일)
        this.resetCollectionDate(projectCode);

        // 🆕 EditState에 수금 날짜 기록 (빈 값)
        if (this.editState && this.editState.isActive) {
          this.editState.updateField('수금 날짜', '');
          logger.debug('[EditState] 수금 날짜 초기화: (빈 값)');
        }
      }
    }
  }

  /**
   * 자동 계산식 2: 총액2 계산 (총액1 + 부가세) - 레거시 동일
   */
  calculateAmountFields(projectCode) {
    const financialCard = document.getElementById(`card-financial-${projectCode}`);
    if (!financialCard) return;

    // 총액1 값 가져오기
    const total1Field = financialCard.querySelector('[data-field="총액 1"], [data-field="총액1"]');
    let total1 = 0;
    if (total1Field) {
      const total1Text = total1Field.textContent || '';
      total1 = parseFloat(total1Text.replace(/[^\d.-]/g, '')) || 0;
    }

    // 부가세 포함 여부 확인
    const vatField = financialCard.querySelector('[data-field="부가세"]');
    let vatIncluded = false;
    if (vatField) {
      const vatText = vatField.textContent || '';
      vatIncluded = isVatOnText(vatText) ||
                   vatField.classList.contains('vat-included');
    }

    // 총액2 계산 — 서버 _calculate_total2 와 같은 규칙(calcTotal2: 부가세 절사 + 끝자리 1/9원 보정,
    //   나눠 내는 공사의 '현금 · 부가세 없음' 몫은 부가세 없이). 아코디언을 펼칠 때마다 불려 API 값을 덮어쓰므로
    //   예전 '총액1 + 10%' 그대로면 305호가 17,646,200 으로 보였음(10-21 사용자 제보).
    const proj = (this.currentProject && this.currentProject['프로젝트 코드'] === projectCode) ? this.currentProject : {};
    const vatFree = vatIncluded ? vatFreeAmount({ ...proj, 부가세: true }) : 0;
    const total2 = calcTotal2(total1, vatIncluded, vatFree);

    // 총액2 필드 업데이트
    const total2Field = financialCard.querySelector('[data-field="총액 2"], [data-field="총액2"]');
    if (total2Field) {
      const formattedTotal2 = this.formatCurrency(total2);
      total2Field.textContent = formattedTotal2;

      // 계산 결과임을 표시
      total2Field.classList.add('calculated-field', 'text-primary');
      // total2Field.setAttribute('title', '자동 계산된 값 (총액1 + 부가세)'); // 툴팁 제거
    }
  }

  /**
   * 자동 계산식 3: 순익 및 마진율 계산 - 레거시 동일
   */
  calculateProfitFields(projectCode) {
    const financialCard = document.getElementById(`card-financial-${projectCode}`);
    const profitCard = document.getElementById(`card-profit-${projectCode}`);
    if (!financialCard || !profitCard) return;

    // 편집 모드인지 확인
    const isEditMode = profitCard.classList.contains('editing');

    // 편집 모드가 아니면 실행하지 않음 (API 값 사용)
    if (!isEditMode) {
      // 편집 모드가 아니므로 재계산 스킵
      return;
    }

    // 총액1 가져오기 (부가세 제외 수입)
    const total1Input = financialCard.querySelector('[data-field="총액 1"] input');
    const totalAmount = parseFloat(total1Input?.value?.replace(/[^0-9]/g, '') || '0') || 0;

    // 비용 항목들 가져오기
    const productInput = profitCard.querySelector('[data-field="제품대"] input');
    const contractInput = profitCard.querySelector('[data-field="도급비"] input');
    const materialInput = profitCard.querySelector('[data-field="자재비"] input');
    const otherInput = profitCard.querySelector('[data-field="기타비"] input');

    const productCost = parseFloat(productInput?.value?.replace(/[^0-9]/g, '') || '0') || 0;
    const contractCost = parseFloat(contractInput?.value?.replace(/[^0-9]/g, '') || '0') || 0;
    const materialCost = parseFloat(materialInput?.value?.replace(/[^0-9]/g, '') || '0') || 0;
    const otherCost = parseFloat(otherInput?.value?.replace(/[^0-9]/g, '') || '0') || 0;

    // 순익 계산
    const totalCosts = productCost + contractCost + materialCost + otherCost;
    let netProfit = totalAmount - totalCosts;

    // NaN/Infinity 검증 및 안전 처리
    if (!Number.isFinite(netProfit)) {
      logger.warn(`[계산 필드 검증] 순익 계산 오류: totalAmount=${totalAmount}, totalCosts=${totalCosts}, result=${netProfit}`);
      netProfit = 0;
    }

    // 마진율 계산
    let marginRate;
    if (totalAmount === 0) {
      // 총액이 0인 경우 마진율 0%
      marginRate = 0;
    } else if (totalAmount > 0) {
      marginRate = (netProfit / totalAmount) * 100;

      // NaN/Infinity 검증
      if (!Number.isFinite(marginRate)) {
        logger.warn(`[계산 필드 검증] 마진율 계산 오류: netProfit=${netProfit}, totalAmount=${totalAmount}, result=${marginRate}`);
        marginRate = 0;
      }

      // 극단적인 값 제한 (-1000% ~ 1000%)
      if (marginRate > 1000) {
        logger.warn(`[계산 필드 검증] 마진율이 1000%를 초과: ${marginRate.toFixed(1)}% → 1000%로 제한`);
        marginRate = 1000;
      } else if (marginRate < -1000) {
        logger.warn(`[계산 필드 검증] 마진율이 -1000% 미만: ${marginRate.toFixed(1)}% → -1000%로 제한`);
        marginRate = -1000;
      }
    } else {
      // 총액이 음수인 경우 (비정상)
      logger.warn(`[계산 필드 검증] 총액이 음수: ${totalAmount}, 마진율 0%로 처리`);
      marginRate = 0;
    }

    // UI 업데이트 (calculated-field이므로 display만 존재)
    const profitDisplay = profitCard.querySelector('[data-field="마진율"].editable-value.calculated-field');
    if (profitDisplay) {
      const colorClass = marginRate > 0 ? 'text-success fw-semibold' :
                        marginRate < 0 ? 'text-danger fw-semibold' : 'text-muted';
      profitDisplay.innerHTML = `<span class="${colorClass}">${marginRate.toFixed(1)}%</span>`;
    }

    // 순익 표시 (calculated-field이므로 display만 존재)
    const netProfitDisplay = profitCard.querySelector('[data-field="순익"].editable-value.calculated-field');
    if (netProfitDisplay) {
      const colorClass = netProfit > 0 ? 'text-success fw-semibold' :
                        netProfit < 0 ? 'text-danger fw-semibold' : 'text-muted';
      const displayValue = netProfit >= 0 ? this.formatCurrency(netProfit) : `-${this.formatCurrency(Math.abs(netProfit))}`;
      netProfitDisplay.innerHTML = `<span class="${colorClass}">${displayValue}</span>`;
    }
  }

  /**
   * 필드별 검증 (레거시 동일)
   */
  validateField(fieldName, value) {
    // 필수 필드 검증 (레거시 동일)
    const requiredFields = ['사업자', '발주처 담당자', '공사 구분'];
    if (requiredFields.includes(fieldName) && (!value || value.trim() === '')) {
      return { isValid: false, message: '필수 입력 항목입니다' };
    }

    // 이메일 검증 (레거시 동일)
    if (fieldName.includes('이메일')) {
      const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      if (value && value.trim() && !emailRegex.test(value)) {
        return { isValid: false, message: '올바른 이메일 형식을 입력하세요 (예: example@company.com)' };
      }
    }

    // 연락처 검증 (레거시 동일)
    if (fieldName.includes('연락처')) {
      if (value && value.trim()) {
        // 숫자와 하이픈만 허용
        const phoneRegex = /^[0-9-]+$/;
        if (!phoneRegex.test(value)) {
          return { isValid: false, message: '숫자와 하이픈만 입력 가능합니다' };
        }
        // 휴대폰 형식 확인
        const mobileRegex = /^01[0-9]-\d{4}-\d{4}$/;
        const landlineRegex = /^0[2-9][0-9]-\d{3,4}-\d{4}$/;
        if (!mobileRegex.test(value) && !landlineRegex.test(value)) {
          return { isValid: false, message: '올바른 전화번호 형식을 입력하세요 (예: 010-1234-5678)' };
        }
      }
    }

    // 금액 검증 (레거시 동일)
    if (fieldName.includes('총액') || fieldName.includes('제품대') || fieldName.includes('도급비') ||
        fieldName.includes('자재비') || fieldName.includes('기타비') || fieldName.includes('계약금') ||
        fieldName.includes('중도금') || fieldName.includes('잔금') || fieldName.includes('미수금')) {
      if (value && value.trim()) {
        const numericValue = value.replace(/[^0-9]/g, '');
        if (isNaN(parseInt(numericValue)) || numericValue === '') {
          return { isValid: false, message: '숫자만 입력 가능합니다' };
        }
        const amount = parseInt(numericValue);
        if (amount < 0) {
          return { isValid: false, message: '음수는 입력할 수 없습니다' };
        }
        if (amount > 999999999999) { // 1조 원 제한
          return { isValid: false, message: '입력 가능한 최대 금액을 초과했습니다' };
        }
      }
    }

    // 날짜 검증 (레거시 동일)
    if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
      if (value && value.trim()) {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
          return { isValid: false, message: '올바른 날짜 형식(YYYY-MM-DD)을 입력하세요' };
        }
        // 날짜 유효성 검사
        const date = new Date(value);
        if (isNaN(date.getTime())) {
          return { isValid: false, message: '존재하지 않는 날짜입니다' };
        }
        // 미래 날짜 제한 (공사 시작/종료일 제외)
        if (!fieldName.includes('시작') && !fieldName.includes('종료')) {
          const today = new Date();
          today.setHours(23, 59, 59, 999);
          if (date > today) {
            return { isValid: false, message: '미래 날짜는 입력할 수 없습니다' };
          }
        }
      }
    }

    // 텍스트 길이 검증 (레거시 동일)
    if (value && typeof value === 'string') {
      if (fieldName.includes('현장 주소') && value.length > 200) {
        return { isValid: false, message: '주소는 200자 이내로 입력하세요' };
      }
      if (fieldName.includes('공사 내용') && value.length > 500) {
        return { isValid: false, message: '공사 내용은 500자 이내로 입력하세요' };
      }
      if (fieldName.includes('특이사항') && value.length > 1000) {
        return { isValid: false, message: '특이사항은 1000자 이내로 입력하세요' };
      }
    }

    return { isValid: true };
  }

  /**
   * 메시지 표시
   */
  showMessage(message, type) {
    // 예전엔 window.projectToast(어디에도 정의 없음)가 없으면 alert 로 떨어져, 저장·취소 완료 안내까지
    // 매번 [확인]을 눌러야 했다(PC 점검 11-16). → 공용 알림으로. 오류는 직원이 닫을 때까지 남긴다.
    const duration = type === 'error' ? 0 : (type === 'warning' ? 7000 : 4000);
    import('./Toast.js').then(({ default: Toast }) => {
      new Toast().show(message, type, duration);
    }).catch(() => alert(message));
  }

  /** 손익 카드: 원가(제품대·도급비·자재비·기타비)가 모두 비었는지 */
  _costsAllEmpty(rowData) {
    return ['제품대', '도급비', '자재비', '기타비'].every(k => !(parseFloat(String(rowData?.[k] ?? '').replace(/[^0-9.-]/g, '')) || 0));
  }

  /**
   * 편집 중 입력칸 값을 지금 바로 임시 저장(sessionStorage)한다. 5초 주기 저장과 같은 형식.
   */
  _writeDraftNow(projectCode) {
    try {
      const shell = this.getAccordionShell?.();
      if (!shell) return;
      const inputs = shell.querySelectorAll('input[data-field], textarea[data-field], select[data-field]');
      if (inputs.length === 0) return;
      const snapshot = { _savedAt: new Date().toISOString(), _projectCode: projectCode, fields: {} };
      inputs.forEach(el => {
        const field = el.dataset.field;
        if (field) snapshot.fields[field] = el.value;
      });
      sessionStorage.setItem(`itg_draft_${projectCode}`, JSON.stringify(snapshot));
    } catch (e) {
      logger.debug('[편집 모드] draft 자동 저장 실패 (무시):', e);
    }
  }

  /**
   * 편집 중 저장하지 않은 변경(칸 값·메모)이 있는지.
   */
  _hasUnsavedEdits() {
    if (!(this.modeManager?.isEditMode() && this.editState && this.editState.isActive)) return false;
    try {
      const changes = this.editState.collectChanges() || {};
      return Object.keys(changes).length > 0 || Object.keys(this.pendingMemoChanges || {}).length > 0;
    } catch (_) {
      return false;
    }
  }

  /**
   * 저장 안 한 변경이 있으면 버릴지 묻는다. 없으면 바로 true(PC 점검 11-16).
   */
  _confirmDiscardEdits(whenText) {
    if (!this._hasUnsavedEdits()) return true;
    // whenText 예: '펼침을 닫으면', '편집을 취소하면'
    return confirm(`저장하지 않은 변경이 있습니다.\n${whenText} 고친 내용이 사라집니다. 계속할까요?`);
  }

  /**
   * 이벤트 바인딩 (레거시 동일)
   */
  bindEvents() {
    // ESC 키로 아코디언 닫기 (편집 중이 아닌 경우만)
    // 중복 등록 방지
    if (!this.documentKeydownHandler) {
      this.documentKeydownHandler = (e) => {
        if (e.key === 'Escape' && this.isOpen) {
          // 편집 중인 필드가 있는지 확인
          const editingInputs = this.accordionContainer.querySelectorAll('.inline-edit-input');
          if (editingInputs.length === 0) {
            this.closeAccordion();
          }
        }
      };
      document.addEventListener('keydown', this.documentKeydownHandler);
    }
  }

  /**
   * 자동 계산 필드 데이터 검증 시스템
   * 계산된 값과 구글 시트 원본 값을 비교하여 불일치 시 경고 표시
   */
  validateCalculatedFields(projectCode, rowData) {
    if (!projectCode || !rowData) return;

    const calculatedFields = [
      {
        name: '총액 2',
        type: 'currency',
        calculator: () => this.calculateTotal2(rowData),
        original: rowData['총액 2'] || rowData['총액2'] || 0
      },
      {
        name: '미수금',
        type: 'currency',
        calculator: () => this.calculateOutstandingAmountValue(rowData),
        original: rowData['미수금'] || 0
      },
      {
        name: '마진율',
        type: 'percentage',
        calculator: () => this.calculateMarginRateValue(rowData),
        original: rowData['마진율'] || 0
      },
      {
        name: '순익',
        type: 'currency',
        calculator: () => this.calculateNetProfitValue(rowData),
        original: rowData['순익'] || 0
      }
    ];

    calculatedFields.forEach(field => {
      this.validateSingleField(projectCode, field);
    });
  }

  /**
   * 개별 필드 검증
   */
  validateSingleField(projectCode, field) {
    const calculatedValue = field.calculator();
    const originalValue = this.parseNumericValue(field.original, field.type);
    const isMatch = this.compareValues(calculatedValue, originalValue, field.type);

    // 해당 필드 요소 찾기
    const $fieldElement = document.querySelector(`.accordion-container [data-field="${field.name}"]`);

    if ($fieldElement) {
      // 기존 검증 아이콘 제거
      $fieldElement.querySelectorAll('.data-validation-icon').forEach(el => el.remove());

      // 검증 UI 비활성화 - 일반 텍스트처럼 깔끔하게 표시
      // if (!isMatch) {
      //   this.addDataValidationIcon($fieldElement, field, calculatedValue, originalValue);
      // }
    }
  }

  /**
   * 데이터 불일치 시 경고 아이콘 추가
   */
  addDataValidationIcon($fieldElement, field, calculatedValue, originalValue) {
    const iconHtml = `
      <span class="data-validation-icon ms-1"
            data-bs-toggle="tooltip"
            data-bs-placement="top"
            data-bs-html="true"
            title="<strong>[WARN] 데이터 불일치</strong><br/>
                   계산값: <span class='text-warning'>${this.formatValue(calculatedValue, field.type)}</span><br/>
                   원본값: <span class='text-info'>${this.formatValue(originalValue, field.type)}</span><br/>
                   <small class='text-muted'>데이터 동기화가 필요할 수 있습니다</small>"
            class="help-icon">
        <i class="fas fa-exclamation-circle text-warning help-icon"></i>
      </span>
    `;

    $fieldElement.insertAdjacentHTML('beforeend', iconHtml);

    // Bootstrap tooltip 초기화
    const tooltip = new bootstrap.Tooltip($fieldElement.querySelector('.data-validation-icon'));
  }

  /**
   * 계산 함수들 (검증용)
   */
  calculateTotal2(rowData) {
    const total1 = parseFloat(rowData['총액'] || rowData['총액 1'] || 0);
    const vatValue = rowData['부가세'];
    const vatIncluded = vatValue === true || (typeof vatValue === 'string' && isVatOnText(vatValue));

    // AmountCalculator 사용 (FLOOR + 끝자리 1/9원 보정 적용)
    return AmountCalculator.calculateWithVAT(total1, vatIncluded);
  }

  calculateOutstandingAmountValue(rowData) {
    const total = parseFloat(rowData['총액 2'] || rowData['총액2'] || rowData['총액'] || 0);
    const contract = parseFloat(rowData['계약금'] || 0);
    const interim = parseFloat(rowData['중도금'] || 0);
    const final = parseFloat(rowData['잔금'] || 0);

    return Math.max(0, total - contract - interim - final);
  }

  calculateMarginRateValue(rowData) {
    // Google Sheets와 동일하게 총액 1 기준
    const totalAmount = parseFloat(rowData['총액 1'] || rowData['총액1'] || rowData['총액'] || 0);
    const costs = parseFloat(rowData['제품대'] || 0) +
                 parseFloat(rowData['도급비'] || 0) +
                 parseFloat(rowData['자재비'] || 0) +
                 parseFloat(rowData['기타비'] || 0);

    if (totalAmount === 0) return 0;
    return ((totalAmount - costs) / totalAmount) * 100;
  }

  calculateNetProfitValue(rowData) {
    // Google Sheets와 동일하게 총액 1 기준
    const totalAmount = parseFloat(rowData['총액 1'] || rowData['총액1'] || rowData['총액'] || 0);
    const costs = parseFloat(rowData['제품대'] || 0) +
                 parseFloat(rowData['도급비'] || 0) +
                 parseFloat(rowData['자재비'] || 0) +
                 parseFloat(rowData['기타비'] || 0);

    return totalAmount - costs;
  }

  /**
   * 숫자 값 파싱
   */
  parseNumericValue(value, type) {
    if (!value) return 0;

    if (typeof value === 'string') {
      if (type === 'percentage') {
        return parseFloat(value.replace('%', '')) || 0;
      } else {
        return parseFloat(value.replace(/[^0-9.-]/g, '')) || 0;
      }
    }

    return parseFloat(value) || 0;
  }

  /**
   * 값 비교 (오차범위 고려)
   */
  compareValues(calculated, original, type) {
    const tolerance = type === 'percentage' ? 0.1 : 100; // 퍼센트는 0.1%, 금액은 100원 오차 허용
    return Math.abs(calculated - original) <= tolerance;
  }

  /**
   * 값 포맷팅
   */
  formatValue(value, type) {
    if (type === 'percentage') {
      return value.toFixed(1) + '%';
    } else {
      return this.formatCurrency(value);
    }
  }

  /**
   * 실시간 계산 트리거 - 변경된 필드에 따라 적절한 계산 실행
   */
  triggerRealTimeCalculations(projectCode, changedFields) {
    if (!projectCode || !changedFields || changedFields.length === 0) return;

    // 금액 관련 필드가 변경된 경우 총액2 계산
    const amountFields = ['총액 1', '총액1', '부가세'];
    const shouldCalculateAmount = changedFields.some(field =>
      amountFields.some(amountField => field.includes(amountField))
    );

    // 손익 관련 필드가 변경된 경우 순익/마진율 계산
    const profitFields = ['총액 1', '총액1', '제품대', '도급비', '자재비', '기타비'];
    const shouldCalculateProfit = changedFields.some(field =>
      profitFields.some(profitField => field.includes(profitField))
    );

    // 미수금 관련 필드가 변경된 경우 미수금 계산 (향후 구현)
    const receivableFields = ['총액 2', '총액2', '계약금', '중도금', '잔금'];
    const shouldCalculateReceivable = changedFields.some(field =>
      receivableFields.some(receivableField => field.includes(receivableField))
    );

    

    // 계산 실행 (순서 중요: 총액2 → 순익 → 미수금)
    if (shouldCalculateAmount) {      this.calculateAmountFields(projectCode);
    }

    if (shouldCalculateProfit) {      this.calculateProfitFields(projectCode);
    }

    if (shouldCalculateReceivable) {      this.calculateOutstandingAmount(projectCode);
    }

    // 계산 완료 후 시각적 피드백 (계산된 필드 강조)
    setTimeout(() => {
      const calculatedFields = ['.calculated-field', '[data-field="총액 2"]', '[data-field="순익"]', '[data-field="마진율"]'];
      calculatedFields.forEach(selector => {
        const element = document.querySelector(`#accordion-${projectCode} ${selector}`);
        if (element) {
          element.classList.add('calculation-highlight');
          setTimeout(() => element.classList.remove('calculation-highlight'), 1500);
        }
      });
    }, 100);
  }

  /**
   * 폴더 편집 모드 토글
   */
  toggleFolderEditMode(documentCard, enable) {
    if (!documentCard) return;

    const cardRow = documentCard.querySelector('.legacy-card-row');
    const cardEdit = documentCard.querySelector('.legacy-card-edit');
    const input = cardEdit?.querySelector('.folder-path-input');

    if (enable) {
      // 편집 모드로 전환
      cardRow?.classList.add('d-none');
      cardEdit?.classList.remove('d-none');
      input?.focus();
      
      // Google Drive 링크 자동 파싱 이벤트 추가
      if (input && !input.dataset.folderParsingAttached) {
        // 폴더 경로 필드는 folder-path-input 클래스 기반이라 다른 필드처럼
        // .editable-value 부모의 dataset.field로 잡히는 EditState 위임 리스너를
        // 거치지 않는다. 여기서 명시적으로 EditState.updateField 호출해야 저장 시
        // 변경사항으로 인식됨 (2026-07-08 매니저 배포 첫날 실측 사고 대응).
        const FOLDER_FIELD = '견적서 및 계약서 폴더 경로';
        const syncEditState = () => {
          this.parseDriveFolderUrl(input);
          if (this.editState && this.editState.isActive) {
            this.editState.updateField(FOLDER_FIELD, input.value.trim());
          }
        };
        input.addEventListener('input', syncEditState);
        input.addEventListener('paste', () => {
          // paste는 브라우저가 값 세팅한 뒤에 잡아야 하니 미세 지연
          setTimeout(syncEditState, 10);
        });
        input.dataset.folderParsingAttached = 'true';

        // 편집 모드 진입 시 기존 값 검증
        if (input.value.trim()) {
          setTimeout(() => this.parseDriveFolderUrl(input), 100);
        }
      }
    } else {
      // 보기 모드로 전환
      cardRow?.classList.remove('d-none');
      cardEdit?.classList.add('d-none');
    }
  }

  /**
   * 폴더 경로 저장
   */
  saveFolderPath(documentCard) {
    if (!documentCard) return;

    const input = documentCard.querySelector('.folder-path-input');
    const valueDisplay = documentCard.querySelector('[data-role="folder-display"]');
    const projectCode = this.currentProject?.['프로젝트 코드'];

    if (!input || !valueDisplay || !projectCode) return;

    const newPath = input.value.trim();
    const fieldName = '견적서 및 계약서 폴더 경로';

    // UI 업데이트
    valueDisplay.textContent = newPath || '폴더 경로가 설정되지 않았습니다.';
    valueDisplay.title = newPath;

    // 카드 스타일 업데이트
    if (newPath) {
      documentCard.classList.remove('document-card-empty');
    } else {
      documentCard.classList.add('document-card-empty');
    }

    // 편집 모드 종료
    this.toggleFolderEditMode(documentCard, false);

    // 데이터는 이미 통합 편집 모드의 EditState를 통해 관리됨
  }

  /**
   * Google Drive URL에서 폴더 ID 자동 추출
   */
  parseDriveFolderUrl(input) {
    if (!input) return;

    const value = input.value.trim();
    const wrapper = input.closest('.folder-input-wrapper');
    const successIcon = wrapper?.querySelector('.folder-success-icon');

    // 에러 메시지 helper (wrapper 아래 div 추가/삭제)
    const setError = (message) => {
      if (!wrapper?.parentElement) return;
      let err = wrapper.parentElement.querySelector('.folder-error-msg');
      if (message) {
        if (!err) {
          err = document.createElement('div');
          err.className = 'folder-error-msg mt-1';
          err.style.cssText = 'color: #dc3545; font-size: 0.85rem;';
          wrapper.parentElement.appendChild(err);
        }
        err.textContent = message;
      } else if (err) {
        err.remove();
      }
    };

    // 값이 비어있으면 주황색 테두리, 아이콘·에러 숨김
    if (!value) {
      input.style.borderColor = '#fd7e14';
      input.classList.remove('valid-folder-id');
      if (successIcon) successIcon.style.display = 'none';
      setError(null);
      return;
    }

    // 1. 로컬 경로 감지 (C:\ through I:\) - 경고
    const localPathPattern = /^[C-I]:[\\/]/i;
    if (localPathPattern.test(value)) {
      logger.warn('[폴더 경로] 로컬 경로는 권장하지 않습니다:', value);
      input.style.borderColor = '#dc3545';
      input.classList.remove('valid-folder-id');
      if (successIcon) successIcon.style.display = 'none';
      setError('로컬 경로는 사용할 수 없어요. 탐색기에서 폴더 우클릭 → "추가 옵션 표시" → "링크를 클립보드로 복사" 를 붙여넣으세요.');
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
      input.value = folderId;
      logger.info('[폴더 경로] Google Drive 링크에서 폴더 ID 추출:', folderId);
      input.style.borderColor = '#23923c';
      input.style.transition = 'border-color 0.3s';
      input.classList.add('valid-folder-id');
      if (successIcon) {
        successIcon.style.display = 'block';
        successIcon.style.opacity = '1';
      }
      setError(null);
      return;
    }

    // 3. 이미 폴더 ID 형식인 경우 (Google Drive ID는 정확히 33자)
    const folderIdPattern = /^[a-zA-Z0-9_-]{33}$/;
    if (folderIdPattern.test(value)) {
      logger.debug('[폴더 경로] 올바른 폴더 ID 형식:', value);
      input.style.borderColor = '#23923c';
      input.style.transition = 'border-color 0.3s';
      input.classList.add('valid-folder-id');
      if (successIcon) {
        successIcon.style.display = 'block';
        successIcon.style.opacity = '1';
      }
      setError(null);
      return;
    }

    // 잘못된 형식 — 빨간 테두리 + 명시적 에러 메시지 (2026-07-14)
    input.style.borderColor = '#dc3545';
    input.classList.remove('valid-folder-id');
    if (successIcon) successIcon.style.display = 'none';
    setError('Google Drive 폴더 링크 or 폴더 ID(33자)가 아니에요. 탐색기에서 폴더 우클릭 → "추가 옵션 표시" → "링크를 클립보드로 복사" 를 붙여넣으세요.');
  }


  /**
   * 메모 편집 모드 토글
   */
  toggleNotesEditMode(collectionCard, enable) {
    if (!collectionCard) return;

    const cardRow = collectionCard.querySelector('.legacy-card-row');
    const cardEdit = collectionCard.querySelector('.legacy-card-edit');
    const textarea = cardEdit?.querySelector('.collection-notes-input');

    if (enable) {
      // 편집 모드로 전환
      cardRow?.classList.add('d-none');
      cardEdit?.classList.remove('d-none');
      textarea?.focus();

      // 2026-07-10 EditState 명시 리스너 등록 — 폴더 경로와 동일 구조 이슈.
      //   수금 특이사항 input 은 .legacy-card-edit 안에 있고 .editable-value 부모가
      //   없어 카드 위임 핸들러가 field 를 감지 못 함 → 저장 시 "변경사항 없음" 오인식.
      //   폴더 경로 fix (2026-07-08) 와 같은 방식으로 명시 리스너 추가.
      if (textarea && !textarea.dataset.editstateAttached) {
        const NOTES_FIELD = '수금 관련 특이사항';
        const syncNotes = () => {
          if (this.editState && this.editState.isActive) {
            this.editState.updateField(NOTES_FIELD, textarea.value);
          }
        };
        textarea.addEventListener('input', syncNotes);
        textarea.addEventListener('paste', () => setTimeout(syncNotes, 10));
        textarea.dataset.editstateAttached = 'true';
      }
    } else {
      // 보기 모드로 전환
      cardRow?.classList.remove('d-none');
      cardEdit?.classList.add('d-none');
    }
  }

  /**
   * 수금 특이사항 저장
   */
  saveCollectionNotes(collectionCard) {
    if (!collectionCard) return;

    const textarea = collectionCard.querySelector('.collection-notes-input');
    const valueDisplay = collectionCard.querySelector('[data-role="notes-display"]');
    const projectCode = this.currentProject?.['프로젝트 코드'];

    if (!textarea || !valueDisplay || !projectCode) return;

    const newNotes = textarea.value.trim();
    const fieldName = '수금 관련 특이사항';

    // UI 업데이트
    valueDisplay.textContent = newNotes || '특이사항이 없습니다.';
    valueDisplay.title = newNotes;

    // 카드 스타일 업데이트
    if (newNotes) {
      collectionCard.classList.remove('collection-card-empty');
    } else {
      collectionCard.classList.add('collection-card-empty');
    }

    // 편집 모드 종료
    this.toggleNotesEditMode(collectionCard, false);

    // 데이터는 이미 통합 편집 모드의 EditState를 통해 관리됨
  }

  /**
   * 모든 검증 아이콘 제거
   */
  removeAllValidationIcons() {
    if (this.accordionContainer) {
      const validationIcons = this.accordionContainer.querySelectorAll('.data-validation-icon');
      validationIcons.forEach(icon => {
        // Bootstrap tooltip 제거
        const tooltip = bootstrap.Tooltip.getInstance(icon);
        if (tooltip) {
          tooltip.dispose();
        }
        icon.remove();
      });
    }
  }

  // ==============================
  // 통합 편집 모드 메서드들
  // ==============================

  /**
   * 통합 편집 모드 진입 (권한별 카드 활성화)
   */
  async enableUnifiedEditMode(projectCode) {


    // 통합 편집 진입 시 현재 프로젝트 코드로 originalProjectCode 재설정
    // (이전 저장에서 코드가 변경되었을 수 있으므로 최신 상태로 동기화)
    const currentCode = this.currentProject?.['프로젝트 코드'] || projectCode;
    if (this.originalProjectCode !== currentCode) {

      this.originalProjectCode = currentCode;
    }

    // 원본 메모 값 저장 (임시 저장 비교용)
    this.originalMemos = {
      '계약금_메모': this.currentProject?.['계약금_메모'] || '',
      '중도금_메모': this.currentProject?.['중도금_메모'] || '',
      '잔금_메모': this.currentProject?.['잔금_메모'] || '',
      '계산서_메모': this.currentProject?.['계산서_메모'] || ''
    };
    logger.debug('[편집 모드] 원본 메모 저장:', this.originalMemos);

    // 🆕 메모 변경사항 추적 초기화
    this.pendingMemoChanges = {};
    logger.debug('[편집 모드] 메모 변경사항 추적 초기화');

    // 세션 체크는 authInterceptor.js가 자동으로 처리하므로 별도 체크 불필요
    // 모든 fetch 요청에서 401 응답 시 자동으로 로그인 페이지로 리다이렉트됨
    // (이전에는 여기서 /api/projects/list?limit=1 호출로 세션 체크를 했으나,
    //  불필요한 API 요청으로 편집 모드 진입이 느려지는 문제가 있었음)

    const userRole = window.userRole || 'viewer';

    if (userRole === 'viewer') {
      this.showMessage('편집 권한이 없습니다.', 'error');
      return;
    }

    // 2026-07-08 draft 복구 체크 — 이전 편집 세션에서 저장된 미완료 값이 있으면 안내
    try {
      const draftKey = `itg_draft_${projectCode}`;
      const draftRaw = sessionStorage.getItem(draftKey);
      if (draftRaw) {
        const draft = JSON.parse(draftRaw);
        const draftAt = new Date(draft._savedAt || 0);
        const ageMin = (Date.now() - draftAt.getTime()) / 60000;
        // 30분 이내 draft만 복구 제안 (오래된 것은 stale 위험)
        if (ageMin < 30 && confirm(
          `저장하지 않은 편집 내용이 있습니다(${Math.max(1, Math.round(ageMin))}분 전).\n` +
          `이어서 고칠까요?\n\n` +
          `[확인] 불러와서 이어서 편집\n[취소] 버리고 새로 편집`
        )) {
          this._pendingDraft = draft;
        } else {
          sessionStorage.removeItem(draftKey);
        }
      }
    } catch (e) {
      logger.debug('[편집 모드] draft 복구 시도 오류 (무시):', e);
    }

    // draft 자동 저장 시작 (5초 주기, 편집 종료 시 clear)
    if (this._draftAutoSaveTimer) clearInterval(this._draftAutoSaveTimer);
    this._draftAutoSaveTimer = setInterval(() => this._writeDraftNow(projectCode), 5000);

    // 프로젝트 잠금 획득 시도
    try {
      logger.debug(`🔒 [잠금] 프로젝트 잠금 획득 시도: ${projectCode} (탭 ID: ${this.tabId})`);
      const lockResponse = await fetch('/api/project-lock/acquire', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        credentials: 'same-origin',
        body: JSON.stringify({
          project_code: projectCode,
          tab_id: this.tabId
        })
      });

      const lockResult = await lockResponse.json();

      if (!lockResult.success) {
        // 다른 사용자가 편집 중
        logger.warn(`⚠️ [잠금] 잠금 획득 실패: ${lockResult.message}`);
        this.showMessage(lockResult.message, 'warning');
        return;
      }

      logger.debug(`✅ [잠금] 프로젝트 잠금 획득 성공: ${projectCode}`);

      // Heartbeat 시작 (5분마다 자동 연장)
      this.startLockHeartbeat(projectCode);
    } catch (error) {
      logger.error('❌ [잠금] 잠금 획득 중 오류:', error);
      this.showMessage('편집 모드 진입 중 오류가 발생했습니다.', 'error');
      return;
    }

    // 🆕 EditState 초기화 (잠금 획득 성공 후)
    this.editState = new EditState();
    this.editState.initialize(this.currentProject);
    logger.debug('[EditState] 편집 상태 초기화 완료');

    // A안: EditState 초기화 검증 (실패 시 편집 모드 진입 차단)
    if (!this.editState || !this.editState.isActive) {
      logger.error('[EditState] ❌ 초기화 실패 - 편집 모드를 시작할 수 없습니다.');
      this.showMessage('편집 시스템 오류가 발생했습니다. 페이지를 새로고침한 후 다시 시도해주세요.', 'error');

      // 획득한 락 즉시 해제
      await this.releaseProjectLock(projectCode);
      return;
    }

    // UI 수정을 try-catch로 감싸서 오류 시 잠금 해제 (레이스 컨디션 방지)
    try {
      // 모든 카드 목록 (권한 없는 카드도 포함하여 워터마크 표시용)
      const allCardTypes = ['basic', 'construction', 'financial', 'collection', 'profit'];



      // 1. 헤더 필드를 편집 모드로 전환
      const headerContainer = document.getElementById(`header-${projectCode}`);
      if (headerContainer) {        headerContainer.innerHTML = this.generateHeaderFields(projectCode, this.currentProject, true);
        headerContainer.classList.add('editing');

        // 헤더 필드 이벤트 바인딩 (프로젝트 코드 실시간 업데이트)
        this.bindHeaderFieldEvents(projectCode);
        this.ensureInflowOptions(projectCode);   // 유입 구분 선택지 채우기 (비동기)
      }

      // 2. 각 카드를 편집 모드로 전환 (권한 없는 카드는 워터마크 표시)
      allCardTypes.forEach(cardType => {
        const card = document.getElementById(`card-${cardType}-${projectCode}`);
        if (card) {
          this.enableCardEditing(projectCode, cardType, true); // 버튼 업데이트 스킵
        }
      });

      // 3. 문서 폴더와 수금 특이사항도 권한에 따라 활성화
      if (this.canEditCard('document', userRole)) {
        const documentCard = this.accordionContainer.querySelector('.document-card');
        if (documentCard) {
          documentCard.classList.add('editing');
          const editableField = documentCard.querySelector('.editable-value');
          if (editableField) {
            const fieldName = editableField.dataset.field;
            const currentValue = editableField.dataset.originalValue || '';
            const inputElement = this.createInputElement(fieldName, currentValue);
            editableField.innerHTML = inputElement;
            
            // Google Drive 링크 자동 파싱 + EditState 동기화 이벤트 추가
            // (2026-07-08 fix: 폴더 경로 붙여넣기 → 저장 시 '변경사항 없음' 오인식 사고 대응.
            //  통합 편집 모드는 enableCardEditing을 안 거쳐서 카드 레벨 위임 리스너가 없다.
            //  folder-path-input에서 직접 EditState.updateField 호출해야 dirtyFields에 반영됨.)
            setTimeout(() => {
              const folderInput = editableField.querySelector('.folder-path-input');
              if (folderInput) {
                const syncFolderEditState = () => {
                  this.parseDriveFolderUrl(folderInput);
                  if (this.editState && this.editState.isActive) {
                    this.editState.updateField(fieldName, folderInput.value.trim());
                  }
                };
                folderInput.addEventListener('input', syncFolderEditState);
                folderInput.addEventListener('paste', () => {
                  // paste는 브라우저가 값 세팅 후에 잡아야 함
                  setTimeout(syncFolderEditState, 10);
                });

                // 편집 모드 진입 시 기존 값 검증
                if (folderInput.value.trim()) {
                  this.parseDriveFolderUrl(folderInput);
                }
              } else {
                logger.warn('[문서 폴더] folder-path-input을 찾을 수 없음');
              }
            }, 100);
          }
        }
      }

      if (this.canEditCard('notes', userRole)) {
        const collectionCard = this.accordionContainer.querySelector('.collection-card');
        if (collectionCard) {
          collectionCard.classList.add('editing');
          const editableField = collectionCard.querySelector('.editable-value');
          if (editableField) {
            const fieldName = editableField.dataset.field;
            const currentValue = editableField.dataset.originalValue || '';
            const inputElement = this.createInputElement(fieldName, currentValue);
            editableField.innerHTML = inputElement;

            // 2026-07-10 fix — 수금 특이사항도 폴더 경로와 같은 이슈였다.
            //   통합 편집 모드는 collection-card(=legacy-card 구조)에 대해 카드 위임
            //   리스너가 없어서 input 이벤트가 EditState 로 전파되지 않음 → 저장 시
            //   "변경사항 없음" 오인식. 폴더 fix (2026-07-08) 와 같은 방식으로 여기서도
            //   input 직접 리스너 등록.
            setTimeout(() => {
              const notesInput = editableField.querySelector('.collection-notes-input');
              if (notesInput) {
                const syncNotesEditState = () => {
                  if (this.editState && this.editState.isActive) {
                    this.editState.updateField(fieldName, notesInput.value);
                  }
                };
                notesInput.addEventListener('input', syncNotesEditState);
                notesInput.addEventListener('paste', () => setTimeout(syncNotesEditState, 10));
              } else {
                logger.warn('[수금 특이사항] collection-notes-input을 찾을 수 없음');
              }
            }, 100);
          }
        }
      }

      // 통합 버튼 상태 변경
      this.updateUnifiedButtons(projectCode, 'editing');

      // 편집 모드 시 상단 액션 버튼(A/S 요청 · 공사 취소/재개) 숨김 — 저장/취소만 노출.
      // ⚠️ '.construction-action-btn' 은 A/S·공사취소·문서카드 등록증/계산서 버튼이 공유하므로
      //   actions 컨테이너로 스코프 + 특정 클래스 타겟. (기존 querySelector 첫 매치만 숨겨
      //   A/S 버튼만 사라지고 공사취소가 남던 버그 수정, 2026-09-02.)
      const shell = this.accordionContainer.querySelector(`.accordion-shell[data-project-code="${projectCode}"]`);
      if (shell) {
        const actions = shell.querySelector('.project-actions-container');
        if (actions) {
          actions.querySelectorAll('.as-action-slot, .invoice-request-btn, .nudge-action-slot, .cancel-construction-btn, .resume-construction-btn')
            .forEach(el => { el.style.display = 'none'; });
        }
        // 편집 모드에서만 사업자등록증 업로드/삭제 컨트롤 노출 (일반 모드=열기 링크만)
        const ilEdit = shell.querySelector('.il-edit-controls');
        if (ilEdit) ilEdit.style.display = 'inline-flex';
      }

      // 🆕 ModeManager를 통한 편집 모드 활성화
      const modeChangeSuccess = this.modeManager.setAccordionMode(ACCORDION_MODE.EDIT);
      if (!modeChangeSuccess) {
        throw new Error('편집 모드 전환에 실패했습니다.');
      }

      // 🔥 Tom Select 멀티셀렉트 초기화 전에 기존 드롭다운 인스턴스 정리
      setTimeout(() => {
        // 기존 Bootstrap Dropdown 인스턴스 제거
        this.restorePortalMenus(true);   // dispose 하면 '닫힘' 신호가 안 와 떠 있던 메뉴가 남음 (2026-10-28)
        allCardTypes.forEach(cardType => {
          const card = document.getElementById(`card-${cardType}-${projectCode}`);
          if (card) {
            const dropdownButtons = card.querySelectorAll('.dropdown-toggle');
            dropdownButtons.forEach(button => {
              const bsDropdown = bootstrap.Dropdown.getInstance(button);
              if (bsDropdown) {
                bsDropdown.dispose();
              }
            });
          }
        });

        // 새로운 드롭다운 초기화
        this.initializeTomSelectMultiSelects();

        // 2026-07-08 draft 실제 적용 — _pendingDraft(line 4715)를 실제 폼 필드에 주입.
        // 이전엔 confirm에서 '확인'을 눌러도 값이 채워지지 않아 매니저가 다시 처음부터
        // 입력해야 했음 (반쪽 구현). 편집 UI가 완전히 렌더된 이 시점에 주입해야 안전.
        if (this._pendingDraft && this._pendingDraft.fields) {
          try {
            const shell = this.accordionContainer.querySelector(
              `.accordion-shell[data-project-code="${projectCode}"]`
            );
            let applied = 0;
            if (shell) {
              Object.entries(this._pendingDraft.fields).forEach(([field, value]) => {
                if (value === undefined || value === null) return;
                const el = shell.querySelector(
                  `input[data-field="${field}"], textarea[data-field="${field}"], select[data-field="${field}"]`
                );
                if (el) {
                  el.value = value;
                  // 값 변경 이벤트 발생 — Tom Select·계산식·validation 등이 반응해야 함
                  el.dispatchEvent(new Event('input', { bubbles: true }));
                  el.dispatchEvent(new Event('change', { bubbles: true }));
                  applied++;
                }
              });
            }
            logger.info(`[편집 모드] draft 값 ${applied}개 폼 필드에 복구 완료`);
            if (applied > 0) {
              this.showMessage(`이전 미저장 편집 내용 ${applied}개 필드 복구됨`, 'info');
            }
          } catch (draftErr) {
            logger.warn('[편집 모드] draft 폼 적용 실패:', draftErr);
          } finally {
            this._pendingDraft = null;
          }
        }
      }, 100);

    } catch (uiError) {
      // UI 수정 중 오류 발생 시 잠금 해제 및 롤백
      logger.error('❌ [UI 수정] 편집 모드 UI 변경 중 오류 발생:', uiError);

      // 잠금 해제 시도
      try {
        this.stopLockHeartbeat();
        await fetch('/api/project-lock/release', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify({
            project_code: projectCode,
            tab_id: this.tabId
          })
        });
        logger.debug(`✅ [롤백] 잠금 해제 완료 (UI 오류로 인한 롤백)`);
      } catch (releaseError) {
        logger.error('❌ [롤백] 잠금 해제 실패:', releaseError);
      }

      this.showMessage('편집 모드 UI 로드 중 오류가 발생했습니다. 페이지를 새로고침 해주세요.', 'error');
      return;
    }

    // 🆕 beforeunload 경고 활성화 (편집 중 페이지 이탈 방지)
    window.addEventListener('beforeunload', this.beforeUnloadHandler);
    logger.debug('✅ [beforeunload] 페이지 이탈 경고 활성화');

  }

  /**
   * 통합 버튼 상태 업데이트
   */
  updateUnifiedButtons(projectCode, mode) {
    // 최신 코드로 먼저 찾고, 없으면 원본 코드로 찾기 (코드 변경 시 대응)
    let buttonsContainer = this.accordionContainer.querySelector(`.unified-edit-buttons[data-project-code="${projectCode}"]`);
    if (!buttonsContainer && this.originalProjectCode) {
      buttonsContainer = this.accordionContainer.querySelector(`.unified-edit-buttons[data-project-code="${this.originalProjectCode}"]`);
    }
    if (!buttonsContainer) {
      logger.warn(`⚠️ [통합 버튼] 버튼 컨테이너를 찾을 수 없음: ${projectCode}`);
      return;
    }

    const editBtn = buttonsContainer.querySelector('.unified-edit-btn');
    const saveBtn = buttonsContainer.querySelector('.unified-save-btn');
    const cancelBtn = buttonsContainer.querySelector('.unified-cancel-btn');

    if (mode === 'editing') {
      editBtn.classList.add('d-none');
      saveBtn.classList.remove('d-none');
      cancelBtn.classList.remove('d-none');
    } else {
      editBtn.classList.remove('d-none');
      saveBtn.classList.add('d-none');
      cancelBtn.classList.add('d-none');
    }
  }

  /**
   * 전체 카드 변경사항 수집
   */
  collectAllChanges(projectCode) {

    // 🆕 EditState가 활성화되어 있으면 EditState.collectChanges() 사용 (단일 진실 소스)
    if (this.editState && this.editState.isActive) {
      logger.debug('[EditState] ✅ EditState.collectChanges() 사용 - 단일 진실 소스에서 변경사항 수집');
      const changes = this.editState.collectChanges();

      // 🆕 메모 변경사항 병합 (FieldMemoButton을 통해 저장된 메모)
      if (Object.keys(this.pendingMemoChanges).length > 0) {
        Object.assign(changes, this.pendingMemoChanges);
        logger.debug(`[메모 병합] ${Object.keys(this.pendingMemoChanges).length}개 메모 변경사항 추가`);
      }

      logger.debug('[EditState] 수집된 변경사항 (메모 포함):', changes);
      return changes;
    }

    // 레거시 로직 (EditState 비활성 시 fallback)
    // ⚠️ EditState가 비활성화된 경우 편집 시스템 오류로 간주
    logger.error('[EditState] ❌ 비정상 상태: EditState가 비활성화되었습니다. 편집이 불가능합니다.');
    logger.error('[EditState] isEditMode:', this.modeManager.isEditMode());
    logger.error('[EditState] editState:', this.editState);
    logger.error('[EditState] editState.isActive:', this.editState?.isActive);

    // 🆕 메시지는 호출하는 쪽(try-catch)에서 표시하도록 함 (중복 방지)
    // 편집 차단 (저장 불가)
    throw new Error('EditState가 비활성화되어 저장할 수 없습니다.');
  }

  /**
   * 통합 저장 (한 번에 전송, 아코디언 유지)
   */
  async saveAllChanges(projectCode) {
    // 동시 저장 요청 큐잉 처리
    if (this.isSavingInProgress) {
      // 큐에 이미 같은 프로젝트가 있으면 이전 대기 Promise reject 후 제거 (최신 요청만 유지)
      const staleItems = this.saveQueue.filter(item => item.projectCode === projectCode);
      staleItems.forEach(item => {
        if (item.timeoutId) clearTimeout(item.timeoutId);
        item.reject(new Error('superseded'));
      });
      this.saveQueue = this.saveQueue.filter(item => item.projectCode !== projectCode);

      // 큐에 추가 (60초 timeout — hang 시 무한 대기 방지)
      return new Promise((resolve, reject) => {
        const queueItem = {
          projectCode,
          resolve,
          reject,
          timestamp: Date.now(),
          timeoutId: null,
        };
        queueItem.timeoutId = setTimeout(() => {
          // 60초 대기 후에도 처리 안 되면 fail-safe
          this.saveQueue = this.saveQueue.filter(item => item !== queueItem);
          reject(new Error('save_queue_timeout'));
          logger.error('[SAVE_QUEUE] 60초 timeout — 큐 대기 요청 강제 실패:', projectCode);
        }, 60000);
        this.saveQueue.push(queueItem);

        const saveBtn = this.accordionContainer.querySelector('.unified-save-btn');
        if (saveBtn) {
          saveBtn.innerHTML = `<i class="fas fa-clock me-1"></i>대기 중 (${this.saveQueue.length})`;
        }
      });
    }

    // 저장 진행 중 플래그 설정
    this.isSavingInProgress = true;

    try {
      await this._executeSave(projectCode);
    } catch (error) {
      throw error;
    } finally {
      // 성공/실패 여부와 관계없이 플래그 해제
      this.isSavingInProgress = false;

      // shell 입력 락 해제 (2026-07-10) — 성공/실패/취소/타임아웃 모든 경로 커버.
      if (this._savingShellLock) {
        const { el, prevPointer, prevOpacity } = this._savingShellLock;
        el.style.pointerEvents = prevPointer;
        el.style.opacity = prevOpacity;
        el.classList.remove('saving-in-progress');
        this._savingShellLock = null;
      }

      // 큐에 대기 중인 요청 처리 (플래그 해제 후)
      this._processNextInQueue();
    }
  }

  /**
   * 실제 저장 로직 실행
   */
  async _executeSave(projectCode) {

    // 변경사항 수집 (EditState 에러 시 자동 편집 종료)
    let allChanges;
    try {
      allChanges = this.collectAllChanges(projectCode);
    } catch (error) {
      logger.error('[collectAllChanges] ❌ 변경사항 수집 중 오류:', error);
      this.showMessage('편집 시스템 오류가 발생했습니다. 편집 모드를 종료합니다.', 'error');

      // 🆕 자동으로 편집 모드 종료 (사용자가 직접 취소하지 않아도 됨)
      this.disableUnifiedEditMode(projectCode);
      throw error; // 저장 프로세스 중단
    }    

    // 날짜 범위 검증 (공사 시작 <= 공사 종료)
    const startDate = allChanges['공사 시작'] || this.currentProject['공사 시작'];
    const endDate = allChanges['공사 종료'] || this.currentProject['공사 종료'];

    if (startDate && endDate) {
      const rangeValidation = validateDateRange(startDate, endDate);
      if (!rangeValidation.valid) {
        this.showMessage(`날짜 검증 실패: ${rangeValidation.error}`, 'error');
        throw new Error(`날짜 검증 실패: ${rangeValidation.error}`);
      }
    }

    const saveBtn = this.accordionContainer.querySelector('.unified-save-btn');
    const cancelBtn = this.accordionContainer.querySelector('.unified-cancel-btn');

    if (Object.keys(allChanges).length === 0) {
      // 변경사항 없음 - 버튼에 피드백 표시 후 편집 모드 해제
      saveBtn.innerHTML = '<i class="fas fa-info-circle me-1"></i>변경사항 없음';
      saveBtn.classList.remove('btn-outline-success');
      saveBtn.classList.add('btn-secondary');

      setTimeout(() => {
        // 버튼 원래 상태로 복구
        saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>저장';
        saveBtn.classList.remove('btn-secondary');
        saveBtn.classList.add('btn-outline-success');

        // 편집 모드 해제
        this.cancelAllChanges(projectCode);
      }, 800);

      return;  // 플래그 해제는 finally에서
    }

    if (!saveBtn || !cancelBtn) {
      logger.error('❌ [통합 저장] 버튼을 찾을 수 없습니다.');
      throw new Error('저장 버튼을 찾을 수 없습니다.');
    }

    // 공사 → 캘린더 확인 창(자동 일정 A안, 11-29) — 날짜가 바뀌면 연결 일정을 옮길지·지울지, 첫 날짜면 작업량을 묻는다.
    //   창을 닫으면 저장하지 않는다. 결과는 PUT 의 _calendar 로 보내고 서버는 체크한 일정만 처리한다.
    let calDecision = null;
    if ('공사 시작' in allChanges || '공사 종료' in allChanges) {
      calDecision = await askOnSave(this.originalProjectCode || projectCode, this.currentProject || {}, allChanges);
      if (calDecision === false) return;   // 플래그 해제는 finally에서
    }

    // 버튼 비활성화 및 로딩 상태
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    const originalSaveText = saveBtn.innerHTML;
    saveBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>저장중...';

    // 2026-07-10 저장 진행 중 shell 전체 입력 락.
    //   증상: 스피너 도는 도중 다른 필드에 계속 입력 가능 → EditState 는 업데이트되지만
    //     서버 응답 후 collectAllChanges 재실행 없이 currentProject 갱신 → 유실.
    //   해결: shell 에 pointer-events: none + dim 처리. saveBtn 은 이미 disabled 라
    //     스피너만 표시되고 다른 입력·클릭은 차단됨. finally 에서 반드시 원복.
    const savingShell = this.accordionContainer.querySelector(
      `.accordion-shell[data-project-code="${projectCode}"]`
    ) || this.accordionContainer;
    this._savingShellLock = {
      el: savingShell,
      prevPointer: savingShell.style.pointerEvents,
      prevOpacity: savingShell.style.opacity,
    };
    savingShell.style.pointerEvents = 'none';
    savingShell.style.opacity = '0.75';
    savingShell.classList.add('saving-in-progress');

    // 메모 필드 분리 (별도 API로 처리) - catch 블록에서도 접근 가능하도록 try 밖에서 선언
    const memoChanges = {};
    const projectChanges = {};

    try {

      Object.keys(allChanges).forEach(key => {
        if (key.endsWith('_메모')) {
          memoChanges[key] = allChanges[key];
        } else {
          projectChanges[key] = allChanges[key];
        }
      });

      logger.debug('[통합 저장] 프로젝트 변경:', Object.keys(projectChanges));
      logger.debug('[통합 저장] 메모 변경:', Object.keys(memoChanges));

      // 1. 프로젝트 필드 저장 (메모 제외)
      let result = null;
      if (Object.keys(projectChanges).length > 0) {
        const apiProjectCode = this.originalProjectCode || projectCode;

        // 🔒 Optimistic Lock: 현재 버전 추가
        const currentVersion = this.currentProject?._version || '0';
        projectChanges._version = currentVersion;
        if (calDecision) projectChanges._calendar = calDecision;
        logger.debug(`[Optimistic Lock] 버전 포함 저장 요청: ${currentVersion}`);

        const startTime = performance.now();
        const response = await fetch(`/api/projects/${apiProjectCode}`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify(projectChanges)
        });

        const endTime = performance.now();
        logger.debug(`⏱️ [통합 저장] 프로젝트 필드 저장 API 소요 시간: ${(endTime - startTime).toFixed(0)}ms`);

        // 응답 body 안전 파싱 (서버 재시작 중 body 잘림 방어)
        const _readEditJson = async (resp) => {
          try {
            const text = await resp.text();
            return text ? JSON.parse(text) : {};
          } catch (_) { return {}; }
        };

        // 🔒 Optimistic Lock: 409 Conflict 처리 (병합 UI)
        if (response.status === 409) {
          const conflictResult = await _readEditJson(response);
          logger.warn(`[Optimistic Lock] 버전 충돌 감지: ${conflictResult.message}`);

          // 최신 데이터로 UI 업데이트 (서버에서 current_data 반환)
          if (conflictResult.current_data) {
            this.updateAllCardsWithProjectData(projectCode, conflictResult.current_data);
            this.currentProject = conflictResult.current_data;
            logger.info('[409 병합] 최신 데이터로 UI 업데이트 완료');
          }

          // 병합 UI: 사용자에게 선택권 제공.
          //   2026-07-10 문구 명확화 — 계속 편집 선택 시 EditState 를 최신 기준으로
          //   재초기화하므로 사용자가 이번 편집 세션에 입력했던 내용은 사라진다.
          //   기존 문구는 "계속 편집" 이 자기 편집을 유지하는 것처럼 오인될 수 있었음.
          const userChoice = confirm(
            '⚠️ 다른 사용자가 이 프로젝트를 먼저 수정했습니다.\n\n' +
            '화면이 최신 버전으로 업데이트되었습니다.\n' +
            '(주의: 이번에 편집한 내용은 초기화됩니다.)\n\n' +
            '[확인] 최신 데이터로 편집 재시작\n' +
            '[취소] 편집 모드 종료'
          );

          if (userChoice) {
            // 2026-07-10 fix — 계속 편집 선택 시 EditState 를 최신 데이터 기준으로
            //   재초기화 (dirtyFields·originalData·currentData 모두 리셋).
            //   기존엔 편집 상태가 구 baseline 그대로 남아있어 이후 저장 시 dirty 판정
            //   오작동 및 메모 변경사항이 최신 데이터와 병합되지 않는 위험이 있었음.
            //   pendingMemoChanges 도 함께 리셋 — 다른 사용자가 이미 메모를 수정했을 수
            //   있어서 이번 세션의 로컬 메모 변경을 그대로 서버에 보내면 덮어씀 위험.
            if (this.editState && conflictResult.current_data) {
              this.editState.initialize(conflictResult.current_data);
            }
            this.pendingMemoChanges = {};

            this.showMessage(
              '최신 버전으로 업데이트되었습니다. 다시 편집해주세요.',
              'info',
              3000
            );
            logger.info('[409 병합] 사용자가 계속 편집 선택 — EditState 재초기화 + 메모 변경 리셋');
          } else {
            // 편집 종료: 편집 모드 해제
            this.disableUnifiedEditMode(projectCode);
            this.showMessage(
              '편집 모드가 종료되었습니다.',
              'info',
              3000
            );
            logger.info('[409 병합] 사용자가 편집 종료 선택');
          }

          // 충돌 에러를 throw하여 저장 프로세스 중단
          throw new Error('version_conflict');
        }

        if (!response.ok) {
          // error_id 추출용 안전 파싱
          const errData = await _readEditJson(response);
          const err = new Error(
            errData.error || errData.message ||
            `HTTP ${response.status}: ${response.statusText}`
          );
          if (errData.error_id) err.error_id = errData.error_id;
          err.status = response.status;
          throw err;
        }

        result = await _readEditJson(response);

        if (!result.success) {
          const err = new Error(result.message || result.error || '저장에 실패했습니다.');
          if (result.error_id) err.error_id = result.error_id;
          throw err;
        }
        if (calDecision && calDecision.delete && calDecision.delete.length) {
          showUndo(apiProjectCode, calDecision.delete);     // 날짜를 지우며 캘린더 일정도 지웠으면 되돌리기
        }
      } else {
        // 프로젝트 변경사항이 없으면 가짜 result 생성
        // 메모만 변경된 경우를 대비하여 현재 프로젝트 데이터 사용
        logger.debug('[통합 저장] 프로젝트 필드 변경 없음, 메모만 업데이트');
        result = { success: true, project: null };  // null로 설정하여 나중에 currentProject 사용
      }

      // 프로젝트 코드가 변경되었는지 확인 (담당자/사업자 변경 시)
      const finalProjectCode = result?.project_code || projectCode;
      if (finalProjectCode !== projectCode) {
        logger.debug(`[통합 저장] 프로젝트 코드 변경 감지: ${projectCode} → ${finalProjectCode}`);
      }

      // 2. 메모 저장 (Batch API - 순차 처리로 SSL 에러 방지)
      if (Object.keys(memoChanges).length > 0) {
        saveBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>메모 저장중...';

        // 메모 배열 구성
        // original_memo = 편집 시작 때 본 메모 — 그 사이 입금 기록 등으로 바뀌었으면 서버가 덮지 않음 (2026-10-28)
        const memos = Object.entries(memoChanges).map(([memoKey, memoValue]) => ({
          field_name: memoKey.replace('_메모', ''),
          memo: memoValue || null,
          original_memo: (this.originalMemos && this.originalMemos[memoKey]) || ''
        }));

        logger.debug(`[통합 저장] Batch API로 ${memos.length}개 메모 저장 요청 (프로젝트 코드: ${finalProjectCode})`);

        const controller = new AbortController();
        const timeoutId = setTimeout(() => controller.abort(), 30000); // 타임아웃 30초 (3개 메모 * 10초)

        try {
          const memoStartTime = performance.now();
          const batchResponse = await fetch('/api/projects/field-memos/batch', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            credentials: 'same-origin',
            signal: controller.signal,
            body: JSON.stringify({
              project_code: finalProjectCode,  // 변경된 프로젝트 코드 사용
              memos: memos
            })
          });

          clearTimeout(timeoutId);
          const memoEndTime = performance.now();
          logger.debug(`⏱️ [통합 저장] 메모 일괄 저장 API 소요 시간: ${(memoEndTime - memoStartTime).toFixed(0)}ms`);

          if (!batchResponse.ok) {
            const errorText = await batchResponse.text();
            throw new Error(`메모 일괄 저장 실패: HTTP ${batchResponse.status} - ${errorText}`);
          }

          const batchResult = await batchResponse.json();

          // 결과 로깅
          logger.debug(`[통합 저장] Batch 결과: ${batchResult.message}`);
          logger.debug(`[통합 저장] 성공: ${batchResult.success_count}개, 실패: ${batchResult.failed_count}개`);

          // 실패한 메모가 있으면 에러 발생
          if (batchResult.failed_count > 0) {
            // 충돌난 칸은 지금 시트 메모로 바꿔 둠 → 다시 편집하면 최신 메모에서 시작
            const conflicts = batchResult.results.filter(r => r.conflict);
            conflicts.forEach(r => {
              this.currentProject[`${r.field_name}_메모`] = r.current_memo || '';
              if (this.originalMemos) this.originalMemos[`${r.field_name}_메모`] = r.current_memo || '';
            });
            if (conflicts.length) {
              throw new Error(`${conflicts.map(r => r.field_name).join(', ')} 메모: ${conflicts[0].message}`);
            }
            const failedFields = batchResult.results
              .filter(r => !r.success)
              .map(r => `${r.field_name} (${r.message})`)
              .join(', ');
            throw new Error(`일부 메모 저장 실패: ${failedFields}`);
          }

          // 성공한 메모들의 로컬 데이터 업데이트
          Object.entries(memoChanges).forEach(([memoKey, memoValue]) => {
            this.currentProject[memoKey] = memoValue;
          });

          logger.debug(`[통합 저장] 모든 메모 저장 완료: ${batchResult.success_count}개`);

        } catch (error) {
          clearTimeout(timeoutId);

          if (error.name === 'AbortError') {
            throw new Error(`메모 저장 타임아웃: 30초 초과`);
          }

          // 에러를 상위로 전파
          throw error;
        }

        saveBtn.innerHTML = '<i class="fas fa-circle-notch fa-spin me-1"></i>저장중...';
      }

      if (result.success) {
        // 성공 애니메이션 - 테두리에서 채움 초록색으로 변경
        // 🆕 Google Sheets 반영 상태 UI 피드백
        saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>저장됨 · <i class="fas fa-table me-1"></i>시트 반영 중...';
        saveBtn.classList.remove('btn-outline-success');
        saveBtn.classList.add('btn-success');
        saveBtn.style.transform = 'scale(1.05)';
        setTimeout(() => {
          saveBtn.style.transform = 'scale(1)';
        }, 200);

        // 0.3초 후 완전 완료 메시지로 변경
        setTimeout(() => {
          saveBtn.innerHTML = '<i class="fas fa-check-double me-1"></i>저장 완료!';
        }, 300);

        // 나눠 내는 공사: 공사 금액·부가세를 바꿨는데 사람별 부담액 합계가 안 맞으면 바로 안내
        //   (부담액은 자동으로 안 바뀜 — 2026-10-26 308호·309호). 저장 완료 표시 뒤에 띄움.
        if (result.payer_warning) {
          setTimeout(() => this.showMessage(
            `⚠️ 부담자 금액도 고쳐 주세요\n\n나눠 내는 공사인데, 바뀐 공사 금액과 사람별 부담액 합계가 맞지 않습니다.\n`
            + `• ${result.payer_warning}\n\n💡 이 화면의 [부담자 설정]에서 사람별 부담액을 새 공사 금액에 맞춰 주세요.`,
            'warning'), 600);
        }



        // 서버 응답을 반영하여 currentProject 업데이트
        let updatedProjectData;
        if (result.project) {
          const memoBackup = {};
          const memoFields = ['계약금_메모', '중도금_메모', '잔금_메모', '계산서_메모'];
          memoFields.forEach(field => {
            if (this.currentProject[field] !== undefined) {
              memoBackup[field] = this.currentProject[field];
              logger.debug(`[메모 백업] ${field} = "${this.currentProject[field]}"`);
            }
          });

          updatedProjectData = { ...result.project };
          Object.assign(updatedProjectData, memoBackup);
          logger.debug('[저장 완료] 서버 데이터 반영 (메모 복원 포함)');
        } else {
          updatedProjectData = { ...this.currentProject };
          Object.assign(updatedProjectData, projectChanges);
          logger.debug('[저장 완료] 서버가 project 데이터를 반환하지 않아 변경분만 반영');
        }

        this.currentProject = updatedProjectData;

        if (result.project_code) {
          this.currentProject['프로젝트 코드'] = result.project_code;
        }

        logger.debug('[저장 완료] currentProject 갱신 완료:', this.currentProject);

        // 프로젝트 코드 변경 확인
        const finalProjectCode = this.currentProject['프로젝트 코드'] || projectCode;
        const projectCodeChanged = result.old_project_code && result.old_project_code !== finalProjectCode;

        if (projectCodeChanged) {
          logger.debug(`[코드 변경] ${result.old_project_code} → ${finalProjectCode}`);

          // 1. 구 코드로 획득한 락 즉시 해제 (새 코드로 락이 남지 않도록)
          this.releaseProjectLock(result.old_project_code).catch(error => {
            logger.warn('⚠️ [잠금] 구 코드 락 해제 중 오류 (무시됨):', error);
          });

          // 2. DataTable 행 업데이트
          const rowUpdateSuccess = this.updateDataTableRow(result.old_project_code, finalProjectCode, this.currentProject);

          // 3. StateManager 전역 상태 업데이트 (프로젝트 코드 변경 시에도 필수)
          if (window.projectListApp?.stateManager) {
            const updateSuccess = window.projectListApp.stateManager.updateSingleProject(
              finalProjectCode,
              this.currentProject,
              result.old_project_code  // 이전 프로젝트 코드로 검색
            );
            if (updateSuccess) {
              logger.debug('[데이터 동기화] StateManager 업데이트 완료 (프로젝트 코드 변경됨)');
            } else {
              logger.warn('[데이터 동기화] StateManager 업데이트 실패 - 프로젝트를 찾을 수 없습니다');
            }
          }

          // 4. DOM 내 data-project-code 및 ID 동기화
          this.syncDomProjectCode(result.old_project_code, finalProjectCode);

          // 5. 아코디언 행을 새 위치로 이동 (정렬 변경 대응)
          const repositioned = this.moveAccordionRow(finalProjectCode);

          const projectUpdatedDetail = {
            partialUpdate: true,
            project: this.currentProject,
            projectCode: finalProjectCode,
            oldProjectCode: result.old_project_code
          };

          if (!rowUpdateSuccess || !repositioned) {
            logger.warn('[코드 변경] 아코디언 위치 재배치에 실패하여 안전 모드로 재오픈 수행');
            this.reopenAccordion(finalProjectCode, this.currentProject);

            window.dispatchEvent(new CustomEvent('projectUpdated', { detail: projectUpdatedDetail }));

            saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>저장';
            saveBtn.classList.remove('btn-success');
            saveBtn.classList.add('btn-outline-success');
            saveBtn.disabled = false;
            cancelBtn.disabled = false;

            this.disableUnifiedEditMode(finalProjectCode, true);
            return;
          } else {
            // 새 행에 활성화 스타일 적용
            const targetRow = this.dataTable?.row(`#row-${finalProjectCode}`).node();
            if (targetRow) {
              document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));
              targetRow.classList.add('table-active');
            }
          }

          // 6. 편집 모드 정리 (이후 DOM 복원 작업 없음)
          this.disableUnifiedEditMode(finalProjectCode, true);

          // 7. 카드 및 헤더를 최신 데이터로 갱신
          this.updateAllCardsWithProjectData(finalProjectCode, this.currentProject);

          const headerContainerForCodeChange = document.getElementById(`header-${finalProjectCode}`);
          if (headerContainerForCodeChange) {
            headerContainerForCodeChange.innerHTML = this.generateHeaderFields(finalProjectCode, this.currentProject, false);
          }

          // 8. 이벤트 발송 (다른 컴포넌트 동기화용)
          window.dispatchEvent(new CustomEvent('projectUpdated', { detail: projectUpdatedDetail }));

          // 저장 버튼 상태 복원
          saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>저장';
          saveBtn.classList.remove('btn-success');
          saveBtn.classList.add('btn-outline-success');
          saveBtn.disabled = false;
          cancelBtn.disabled = false;

          return;
        }

        // 저장된 값으로 카드 업데이트 및 편집 모드 해제
        // 버튼 원래 상태로 복구
        saveBtn.innerHTML = '<i class="fas fa-check me-1"></i>저장';
        saveBtn.classList.remove('btn-success');
        saveBtn.classList.add('btn-outline-success');
        saveBtn.disabled = false;
        cancelBtn.disabled = false;

        // 서버에서 반환된 전체 프로젝트 데이터로 업데이트 (계산 필드 포함)
        logger.debug('[저장 완료] 서버 응답:', {
          hasProject: !!result.project,
          project: result.project,
          memoChanges: Object.keys(memoChanges)
        });

        // 최신 프로젝트 코드 사용 (실시간 변경 대응)
        const currentCode = this.currentProject['프로젝트 코드'] || projectCode;

        if (currentCode !== projectCode) {
          this.syncDomProjectCode(projectCode, currentCode);
        }

        // 1. 편집 모드 정리 (heartbeat, beforeunload, 이벤트 정리 등)
        this.disableUnifiedEditMode(currentCode, true);

        // 2. 서버 데이터로 모든 카드 재렌더링 (메모 아이콘 포함)
        this.updateAllCardsWithProjectData(currentCode, this.currentProject);

        // 3. 헤더도 서버 데이터로 재렌더링
        const headerContainer = document.getElementById(`header-${currentCode}`);
        if (headerContainer) {
          headerContainer.innerHTML = this.generateHeaderFields(currentCode, this.currentProject, false);
        }

        // DataTable 행 업데이트 (모든 필드 변경 반영)
        // 프로젝트 코드가 변경되지 않은 경우에도 다른 필드 변경사항을 테이블에 반영
        this.updateDataTableRow(currentCode, currentCode, this.currentProject);

        // localStorage 캐시 무효화 (F5 새로고침 시 최신 데이터 표시되도록)
        try {
          const namespace = 'itg_dashboard';
          const keysToRemove = [];
          for (let key in localStorage) {
            if (key.startsWith(namespace)) {
              keysToRemove.push(key);
            }
          }
          keysToRemove.forEach(key => localStorage.removeItem(key));
          logger.debug('[캐시 무효화] localStorage 캐시 삭제 완료:', keysToRemove.length);
        } catch (error) {
          logger.warn('[캐시 무효화] localStorage 클리어 실패:', error);
        }

        // StateManager 전역 상태 업데이트 (토글 시 최신 데이터 표시 보장)
        if (window.projectListApp?.stateManager) {
          const updateSuccess = window.projectListApp.stateManager.updateSingleProject(
            currentCode,
            this.currentProject
          );
          if (updateSuccess) {
            logger.debug('[데이터 동기화] StateManager 업데이트 완료 - 토글 시 최신 데이터 표시됨');
          } else {
            logger.warn('[데이터 동기화] StateManager 업데이트 실패 - 프로젝트를 찾을 수 없습니다');
          }
        }

        // 부분 업데이트 이벤트 발송 (아코디언 유지)
        window.dispatchEvent(new CustomEvent('projectUpdated', {
          detail: { partialUpdate: true, project: this.currentProject, projectCode: currentCode }
        }));

        // Toast 제거 - 저장 버튼의 시각적 피드백만으로 충분
        // this.showMessage('변경사항이 저장되었습니다.', 'success');

      } else {
        throw new Error(result.message || '저장에 실패했습니다.');
      }

    } catch (error) {
      // 상세 에러 로그 (디버깅용)
      logger.error('❌ [통합 저장] 저장 실패:', {
        errorMessage: error.message,
        errorStack: error.stack,
        projectCode: projectCode,
        hasProjectChanges: Object.keys(projectChanges).length > 0,
        projectChangesKeys: Object.keys(projectChanges),
        hasMemoChanges: Object.keys(memoChanges).length > 0,
        memoChangesKeys: Object.keys(memoChanges),
        url: window.location.href,
        timestamp: new Date().toISOString()
      });

      // 오류 상태 복원
      saveBtn.innerHTML = originalSaveText;
      saveBtn.disabled = false;
      cancelBtn.disabled = false;

      // 사용자 친화적 에러 메시지 표시
      const friendlyError = getProjectSaveError(error);
      this.showMessage(
        `${friendlyError.message}\n\n💡 ${friendlyError.action}`,
        'error'
      );

      // 상세 에러는 콘솔에만 기록
      logger.error('[상세 에러]', friendlyError.originalError);
    }
    // 플래그 해제는 saveAllChanges()의 finally에서 처리
  }

  /**
   * 큐에 대기 중인 다음 저장 요청 처리
   */
  _processNextInQueue() {
    if (this.saveQueue.length === 0) {

      return;
    }

    const nextRequest = this.saveQueue.shift();
    // 큐 처리 시작 시 timeout 취소 (더 이상 fail-safe 필요 없음)
    if (nextRequest.timeoutId) clearTimeout(nextRequest.timeoutId);
    // 다음 저장 실행
    this.saveAllChanges(nextRequest.projectCode)
      .then(() => nextRequest.resolve())
      .catch((error) => nextRequest.reject(error));
  }

  /**
   * 모든 카드를 서버 데이터로 업데이트
   */
  updateAllCardsWithProjectData(projectCode, projectData) {


    let updatedCount = 0;

    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${projectCode}`);
      if (card) {
        this.updateCardWithProjectData(projectCode, cardType, projectData);
        updatedCount++;
      }
    });

    
  }

  /**
   * 통합 취소 (모든 카드 원본 복원, 아코디언 유지)
   */
  cancelAllChanges(projectCode) {



    // 먼저 각 카드의 모든 드롭다운 버튼 찾아서 닫기
    let closedCount = 0;
    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${projectCode}`);
      if (card) {
        const dropdownButtons = card.querySelectorAll('.dropdown-toggle');
        dropdownButtons.forEach(button => {
          const bsDropdown = bootstrap.Dropdown.getInstance(button);
          if (bsDropdown) {
            bsDropdown.hide();
            closedCount++;
          }
        });
      }
    });
    logger.debug(`🔽 [통합 취소] ${closedCount}개 드롭다운 닫기 완료`);

    // 모든 카드를 원본 값으로 복원
    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${projectCode}`);
      if (card && card.classList.contains('editing')) {
        this.cancelCardEditing(projectCode, cardType);
      }
    });

    // 문서 폴더 복원
    const documentCard = this.accordionContainer.querySelector('.document-card');
    if (documentCard && documentCard.classList.contains('editing')) {
      const editableField = documentCard.querySelector('.editable-value');
      if (editableField) {
        const originalValue = editableField.dataset.originalValue || '';
        const projectCode = this.currentProject?.['프로젝트 코드'] || '';
        editableField.innerHTML = this.renderFolderLink(originalValue, projectCode);
      }
      documentCard.classList.remove('editing');
    }

    // 수금 특이사항 복원
    const collectionCard = this.accordionContainer.querySelector('.collection-card');
    if (collectionCard && collectionCard.classList.contains('editing')) {
      const editableField = collectionCard.querySelector('.editable-value');
      if (editableField) {
        const originalValue = editableField.dataset.originalValue || '';
        editableField.innerHTML = originalValue ? escHtml(originalValue) : '특이사항이 없습니다.';   // 이스케이프 (2026-11-13)
      }
      collectionCard.classList.remove('editing');
    }

    // 편집 모드 해제 (헤더 필드도 data-original-value로 복원됨)
    this.disableUnifiedEditMode(projectCode);

    
  }

  /**
   * 통합 편집 모드 해제
   */
  disableUnifiedEditMode(projectCode, skipDataRestore = false) {

    // 2026-07-10 편집 모드 해제 시 열려있는 폴더 편집 모드도 함께 종료
    // (통합 편집 저장 완료 시 폴더 입력 칸이 편집 모드로 남는 문제 fix)
    const currentCodeForFolder = this.currentProject?.['프로젝트 코드'] || projectCode;
    const rootEl = document.getElementById(`content-${currentCodeForFolder}`) || document;
    rootEl.querySelectorAll('.document-card').forEach(docCard => {
      const cardEdit = docCard.querySelector('.legacy-card-edit');
      if (cardEdit && !cardEdit.classList.contains('d-none')) {
        this.toggleFolderEditMode(docCard, false);
      }
    });

    // 2026-07-08 draft 자동 저장 timer 종료 + 저장된 draft 삭제 (편집 완료·취소 시)
    if (this._draftAutoSaveTimer) {
      clearInterval(this._draftAutoSaveTimer);
      this._draftAutoSaveTimer = null;
    }
    try {
      sessionStorage.removeItem(`itg_draft_${projectCode}`);
    } catch (e) { /* ignore */ }

    // 현재 프로젝트 코드 사용 (실시간 업데이트로 변경되었을 수 있음)
    const currentCode = this.currentProject?.['프로젝트 코드'] || projectCode;

    // 🆕 모든 카드의 드롭다운 정리 (저장 후 편집 모드 해제 시)
    let disposedCount = 0;
    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${currentCode}`);
      if (card) {
        const dropdownButtons = card.querySelectorAll('.dropdown-toggle');
        dropdownButtons.forEach(button => {
          const bsDropdown = bootstrap.Dropdown.getInstance(button);
          if (bsDropdown) {
            // 드롭다운 닫고 인스턴스 제거
            bsDropdown.hide();
            bsDropdown.dispose();
            disposedCount++;
          }
        });

        // 드롭다운 메뉴를 원래 위치로 복귀 (body에 추가된 경우)
        const dropdownMenus = card.querySelectorAll('.multi-select-dropdown .dropdown-menu');
        dropdownMenus.forEach(menu => {
          const dropdown = menu.closest('.multi-select-dropdown');
          if (dropdown && menu.parentElement === document.body) {
            dropdown.appendChild(menu);
          }
        });
      }
    });
    if (disposedCount > 0) {
      logger.debug(`🔽 [편집 모드 해제] ${disposedCount}개 드롭다운 정리 완료`);
    }

    // 🆕 beforeunload 경고 비활성화
    window.removeEventListener('beforeunload', this.beforeUnloadHandler);
    logger.debug('✅ [beforeunload] 페이지 이탈 경고 비활성화');

    // Heartbeat 정지
    this.stopLockHeartbeat();

    // 🆕 EditState 정리 (편집 모드 해제 시)
    if (this.editState && this.editState.isActive) {
      this.editState.destroy();
      this.editState = null;
      logger.debug('[EditState] 편집 상태 정리 완료');
    }

    // 🆕 메모 변경사항 추적 초기화
    this.pendingMemoChanges = {};
    logger.debug('[편집 모드 해제] 메모 변경사항 추적 초기화');

    // 🆕 메모 원본으로 복원 (취소 시)
    if (!skipDataRestore && this.originalMemos && this.currentProject) {
      const currentProjectCode = this.currentProject['프로젝트 코드'];
      logger.debug('[메모 복원] 원본 메모로 복원 시작:', this.originalMemos);

      // 모든 데이터 소스의 메모를 원본으로 복원
      ['계약금_메모', '중도금_메모', '잔금_메모'].forEach(memoKey => {
        const originalMemo = this.originalMemos[memoKey] || '';

        // 1. DataTables 캐시 복원
        if (window.projectListApp?.components?.table?.table) {
          const table = window.projectListApp.components.table.table;
          const rows = table.rows().data().toArray();
          rows.forEach((row, idx) => {
            if (row['프로젝트 코드'] === currentProjectCode) {
              row[memoKey] = originalMemo;
              table.row(idx).data(row);
            }
          });
        }

        // 2. filters.currentData 복원
        if (window.projectListApp?.components?.filters?.currentData) {
          const targetProject = window.projectListApp.components.filters.currentData.find(
            p => p['프로젝트 코드'] === currentProjectCode
          );
          if (targetProject) targetProject[memoKey] = originalMemo;
        }

        // 3. StateManager.currentData 복원
        if (window.projectListApp?.stateManager?.currentData) {
          const targetProject = window.projectListApp.stateManager.currentData.find(
            p => p['프로젝트 코드'] === currentProjectCode
          );
          if (targetProject) targetProject[memoKey] = originalMemo;
        }

        // 4. window.projectsData 복원
        if (window.projectsData) {
          const targetProject = window.projectsData.find(
            p => p['프로젝트 코드'] === currentProjectCode
          );
          if (targetProject) targetProject[memoKey] = originalMemo;
        }

        // 5. currentProject 복원
        this.currentProject[memoKey] = originalMemo;
      });

      logger.debug('[메모 복원] 원본 메모 복원 완료');
    }

    // 🆕 모든 카드의 EditState 리스너 플래그 제거 (중복 등록 방지 플래그 초기화)
    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${currentCode}`);
      if (card && card.dataset.editstateListenerAttached) {
        delete card.dataset.editstateListenerAttached;
      }
    });

    // 🆕 헤더 컨테이너의 EditState 리스너 플래그 제거
    const headerContainerForCleanup = document.getElementById(`header-${currentCode}`);
    if (headerContainerForCleanup && headerContainerForCleanup.dataset.editstateListenerAttached) {
      delete headerContainerForCleanup.dataset.editstateListenerAttached;
    }

    logger.debug('[EditState] 카드/헤더 리스너 플래그 정리 완료');

    // Tom Select 인스턴스 정리 (네이티브 멀티셀렉트는 정리 불필요)
    this.tomSelectInstances = [];

    // 1. 헤더 필드 처리
    const headerContainer = document.getElementById(`header-${currentCode}`);
    if (headerContainer && headerContainer.classList.contains('editing')) {
      if (!skipDataRestore) {
        // 취소 시: data-original-value로 복원
        const managerField = headerContainer.querySelector('[data-field="담당자"]');
        const addressField = headerContainer.querySelector('[data-field="현장 주소"]');
        const contentField = headerContainer.querySelector('[data-field="공사 내용"]');
        const inflowField = headerContainer.querySelector('[data-field="유입 구분"]');

        const restoredData = {
          '담당자': managerField?.dataset.originalValue || this.currentProject['담당자'] || '',
          '현장 주소': addressField?.dataset.originalValue || this.currentProject['현장 주소'] || '',
          '공사 내용': contentField?.dataset.originalValue || this.currentProject['공사 내용'] || '',
          '유입 구분': inflowField?.dataset.originalValue || this.currentProject['유입 구분'] || ''
        };

        // 원본 프로젝트 코드로 헤더 생성 (취소 시 원래 코드로 복원)
        headerContainer.innerHTML = this.generateHeaderFields(this.originalProjectCode, restoredData, false);
        headerContainer.id = `header-${this.originalProjectCode}`;
      }

      headerContainer.classList.remove('editing');
    }

    // 2. 모든 카드의 편집 모드 해제 (cardTypes 재사용)
    ProjectRowAccordion.CARD_TYPES.forEach(cardType => {
      // 현재 코드로 카드 찾기 (실시간 업데이트로 변경되었을 수 있음)
      let card = document.getElementById(`card-${cardType}-${currentCode}`);

      // 현재 코드로 못 찾으면 원본 코드로 시도
      if (!card) {
        card = document.getElementById(`card-${cardType}-${this.originalProjectCode}`);
      }

      // readonly 카드는 워터마크만 제거
      if (card && card.classList.contains('readonly-card')) {
        const watermark = card.querySelector('.readonly-watermark');
        if (watermark) {
          watermark.remove();
        }
        card.classList.remove('readonly-card');
        return;
      }

      if (card && card.classList.contains('editing')) {
        

        if (!skipDataRestore) {
          // 취소 시: .editable-value를 읽기 전용 뷰로 복원
          card.querySelectorAll('.editable-value').forEach(field => {
            const fieldName = field.dataset.field;
            const editBackup = field.getAttribute('data-edit-original-value');
            const originalValue = field.dataset.originalValue;

            // 1. 백업된 HTML이 있으면 복원
            if (editBackup !== null) {
              field.innerHTML = editBackup;
              return;
            }

            // 2. 부가세 뱃지 복원
            if (fieldName === '부가세') {
              const vatValue = originalValue === 'true';
              const badge = this.unifiedBadgeSystem
                ? this.unifiedBadgeSystem.createBadge('vat', vatValue ? '별도' : '없음')
                : (vatValue ? '별도' : '없음');
              field.innerHTML = badge;
              return;
            }

            // 3. 수금 확인 뱃지 복원
            if (fieldName === '수금 확인') {
              const collectionValue = originalValue === 'true';
              const status = collectionValue ? '완료' : '대기';
              field.innerHTML = this.formatCollectionStatus(status);
              return;
            }

            // 4. data-original-value로 복원
            if (originalValue !== undefined) {
              let displayValue = originalValue;
              let colorClass = '';

              // 필드 타입별 포맷팅
              if (fieldName.includes('총액') || fieldName.includes('제품대') || fieldName.includes('도급비') ||
                  fieldName.includes('자재비') || fieldName.includes('기타비') || fieldName.includes('잔금') ||
                  fieldName.includes('계약금') || fieldName.includes('중도금')) {
                displayValue = this.formatCurrency(displayValue);
              } else if (fieldName === '미수금') {
                displayValue = this.formatCurrency(displayValue);
                const numValue = parseFloat(displayValue.replace(/[^0-9]/g, '')) || 0;
                colorClass = numValue === 0 ? 'text-success fw-bold' : 'text-danger fw-bold';
              } else if (fieldName === '순익' || fieldName === '마진율') {
                const numValue = parseFloat(displayValue) || 0;
                if (fieldName === '순익') {
                  displayValue = this.formatCurrency(displayValue);
                }
                colorClass = numValue > 0 ? 'text-success fw-bold' :
                            numValue < 0 ? 'text-danger fw-bold' : 'text-muted';
              } else if (fieldName.includes('날짜') || fieldName.includes('시작') || fieldName.includes('종료')) {
                displayValue = this.formatDate(displayValue);
              } else if (fieldName === '거래처명' && !/</.test(displayValue)) {
                displayValue = this.partnerValueHtml(displayValue);   // 저장된 원본이 글자면 회색 표시 다시
              }

              if (colorClass) {
                field.innerHTML = `<span class="${colorClass}">${displayValue}</span>`;
              } else {
                field.innerHTML = displayValue || '-';
              }
              return;
            }

            // 5. 마지막 수단: 현재 input/select 값 사용
            const activeSelect = field.querySelector('select');
            if (activeSelect && activeSelect.selectedOptions.length > 0) {
              field.innerHTML = activeSelect.selectedOptions[0].textContent;
            } else {
              const activeInput = field.querySelector('input, textarea');
              field.innerHTML = activeInput ? activeInput.value : '';
            }
          });
        }

        // 백업 속성 정리 (취소 시에만)
        if (!skipDataRestore) {
          card.querySelectorAll('.editable-value').forEach(field => {
            field.removeAttribute('data-edit-original-value');
          });

          // 메모 필드 아이콘 제거 (취소 시에만)
          if (cardType === 'collection') {
            card.querySelectorAll('.editable-value[data-field="계약금"], .editable-value[data-field="중도금"], .editable-value[data-field="잔금"]').forEach(field => {
              const icon = field.querySelector('i.fa-sticky-note');
              if (icon) {
                icon.remove();
              }
              field.removeAttribute('data-bs-toggle');
              field.removeAttribute('data-bs-title');
              field.style.cursor = '';
            });
          }
        }

        // editing 클래스 제거 (취소 시에만 - 저장 시에는 이미 updateCardWithProjectData에서 제거됨)
        if (!skipDataRestore) {
          card.classList.remove('editing');
        } else {
          card.classList.remove('editing');
        }

      }

      // 카드 ID 복원 (취소 시만)
      if (!skipDataRestore && card && currentCode !== this.originalProjectCode) {
        card.id = `card-${cardType}-${this.originalProjectCode}`;
      }
    });

    // currentProject 프로젝트 코드 복원 (취소 시만)
    if (!skipDataRestore && this.currentProject) {
      this.currentProject['프로젝트 코드'] = this.originalProjectCode;
    }

    // 문서 폴더 editing 클래스 제거 + input → read-only view 복원
    // 2026-07-13 관측: 저장(skipDataRestore=true) 후에도 input 이 남아있어
    // 편집 가능 상태로 보임. CARD_TYPES 에 'document' 가 없어
    // updateAllCardsWithProjectData 가 이 카드를 스킵하기 때문. 여기서 직접 재렌더.
    const documentCard = this.accordionContainer.querySelector('.document-card');
    if (documentCard && documentCard.classList.contains('editing')) {
      const editableField = documentCard.querySelector('.editable-value');
      if (editableField) {
        const projectCode = this.currentProject?.['프로젝트 코드'] || '';
        // skipDataRestore: 서버 최신값(this.currentProject) 사용 / else: 원본 복원
        const displayValue = skipDataRestore
          ? (this.currentProject?.['견적서 및 계약서 폴더 경로'] || '').trim()
          : (editableField.dataset.originalValue || '');
        editableField.innerHTML = this.renderFolderLink(displayValue, projectCode);
        editableField.dataset.originalValue = displayValue;
      }
      documentCard.classList.remove('editing');
    }

    // 수금 특이사항 editing 클래스 제거 + textarea → read-only view 복원
    const collectionCard = this.accordionContainer.querySelector('.collection-card');
    if (collectionCard && collectionCard.classList.contains('editing')) {
      const editableField = collectionCard.querySelector('.editable-value');
      if (editableField) {
        const displayValue = skipDataRestore
          ? (this.currentProject?.['수금 관련 특이사항'] || '').trim()
          : (editableField.dataset.originalValue || '');
        editableField.innerHTML = displayValue || '특이사항이 없습니다.';
        editableField.dataset.originalValue = displayValue;
      }
      collectionCard.classList.remove('editing');
    }

    // 통합 버튼 상태 변경
    this.updateUnifiedButtons(projectCode, 'view');

    // 편집 모드 해제 시 상단 액션 버튼(A/S 요청 · 공사 취소/재개) 복원.
    const shell = this.accordionContainer.querySelector(`.accordion-shell[data-project-code="${projectCode}"]`);
    if (shell) {
      const actions = shell.querySelector('.project-actions-container');
      if (actions) {
        actions.querySelectorAll('.as-action-slot, .invoice-request-btn, .nudge-action-slot, .cancel-construction-btn, .resume-construction-btn')
          .forEach(el => { el.style.display = ''; });
      }
      // 편집 종료 시 사업자등록증 업로드/삭제 컨트롤 숨김 (일반 모드=열기 링크만)
      const ilEdit = shell.querySelector('.il-edit-controls');
      if (ilEdit) ilEdit.style.display = 'none';
    }

    // 툴팁 인스턴스가 dispose된 뒤 뷰 모드 마크업으로 복원되므로 재초기화
    this.initializeAccordionTooltips();

    // 🆕 ModeManager를 통한 편집 모드 해제
    this.modeManager.setAccordionMode(ACCORDION_MODE.VIEW);

    // 원본 메모 참조 정리
    this.originalMemos = null;

    // 프로젝트 잠금 해제 (항상 originalProjectCode로 해제)
    // 프로젝트 코드가 저장 중 변경되었더라도 락은 원본 코드로 획득했으므로
    // 원본 코드로 해제해야 락이 풀립니다.
    const lockCodeToRelease = this.originalProjectCode || projectCode;
    this.releaseProjectLock(lockCodeToRelease).catch(error => {
      logger.warn('⚠️ [잠금] 잠금 해제 중 오류 (무시됨):', error);
    });

  }

  /**
   * 프로젝트 잠금 해제 헬퍼 함수
   */
  async releaseProjectLock(projectCode) {
    try {
      const response = await fetch('/api/project-lock/release', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        credentials: 'same-origin',
        body: JSON.stringify({
          project_code: projectCode,
          tab_id: this.tabId
        })
      });

      const result = await response.json();

      if (result.success) {
        logger.debug(`🔓 [잠금] 프로젝트 잠금 해제 성공: ${projectCode}`);
      } else {
        logger.warn(`⚠️ [잠금] 잠금 해제 실패: ${result.message}`);
      }

      return result;
    } catch (error) {
      logger.error('❌ [잠금] 잠금 해제 중 오류:', error);
      throw error;
    }
  }

  /**
   * 편집 버튼 잠금 상태 업데이트
   */
  async updateEditButtonLockStatus(projectCode) {
    try {
      // 잠금 상태 조회
      const response = await fetch(`/api/project-lock/status/${projectCode}`, {
        credentials: 'same-origin'
      });
      const result = await response.json();

      if (!result.success) {
        return;
      }

      const lockInfo = result.lock_info;
      const isLocked = result.is_locked;

      // 편집 버튼 찾기
      const editBtn = this.accordionContainer.querySelector('.unified-edit-btn');
      if (!editBtn) {
        return;
      }

      if (isLocked) {
        // 다른 사용자가 편집 중
        const lockedByName = lockInfo.user_name;
        editBtn.disabled = true;
        editBtn.innerHTML = `<i class="fas fa-lock me-1"></i>${escHtml(lockedByName)}님이 편집 중...`;
        editBtn.title = `${lockedByName}님이 현재 이 프로젝트를 편집하고 있습니다`;
      } else {
        // 잠금 없음 - 편집 가능
        editBtn.disabled = false;
        editBtn.innerHTML = '<i class="fas fa-edit"></i><span>편집</span>';
        editBtn.title = '편집';
      }
    } catch (error) {
      logger.warn('⚠️ [잠금] 잠금 상태 확인 중 오류 (무시됨):', error);
    }
  }

  /**
   * 컴포넌트 정리
   */
  destroy() {
    // ModeManager 이벤트 리스너 제거 (메모리 누수 방지)
    if (this.boundHandleAccordionModeChange) {
      this.modeManager.off('accordionModeChanged', this.boundHandleAccordionModeChange);
      this.boundHandleAccordionModeChange = null;
    }

    // Heartbeat 타이머 정리 (메모리 누수 방지)
    this.stopLockHeartbeat();

    // 모든 input 필드의 계산 핸들러 제거
    if (this.accordionContainer) {
      this.accordionContainer.querySelectorAll('.inline-edit-input').forEach(input => {
        if (input._calculationHandler) {
          ['input', 'change', 'blur'].forEach(eventType => {
            input.removeEventListener(eventType, input._calculationHandler);
          });
          delete input._calculationHandler;
        }

        // 날짜 검증 핸들러 제거
        if (input._dateValidatorAttached) {
          input.removeEventListener('blur', input._dateBlurHandler);
          input.removeEventListener('input', input._dateInputHandler);
          delete input._dateValidatorAttached;
          delete input._dateBlurHandler;
          delete input._dateInputHandler;
        }
      });

      // DOM 제거 (이벤트 리스너 자동 정리)
      this.accordionContainer.remove();
      this.accordionContainer = null;
    }

    // 전역 document 이벤트 리스너 제거
    if (this.documentClickHandler) {
      document.removeEventListener('click', this.documentClickHandler);
      this.documentClickHandler = null;
    }
    if (this.documentKeydownHandler) {
      document.removeEventListener('keydown', this.documentKeydownHandler);
      this.documentKeydownHandler = null;
    }

    // Tom Select 인스턴스 정리
    this.tomSelectInstances = [];

    // 저장 큐 정리
    this.saveQueue = [];
    this.isSavingInProgress = false;

    // 참조 정리
    this.isOpen = false;
    this.currentProject = null;
    this.projectCards = {};
    this.dataTable = null;
    this.unifiedBadgeSystem = null;  }

  /**
   * ========================================
   * 헤더 편집 기능 (담당자, 현장주소, 공사내용)
   * ========================================
   */

  /**
   * 활성 담당자 목록 가져오기 (퇴사자 제외, 실제 사용 중인 담당자만)
   */
  getActiveManagersFromData() {
    // 1. ManagerBadge에서 활성 담당자 기본 목록
    const baseManagers = this.unifiedBadgeSystem.managerBadge.getActiveManagers();

    // 2. DataTable에서 실제 사용 중인 담당자 추출
    const dataTableManagers = new Set();

    if (this.dataTable) {
      this.dataTable.rows().every(function() {
        const rowData = this.data();
        const manager = rowData['담당자'];
        if (manager) {
          dataTableManagers.add(manager.trim());
        }
      });
    }

    // 3~4. 서버 직원 명단(staffDirectory) 기준 지금 영업 담당자 — 새 사람은 나오고 퇴사·비영업은 빠짐
    //   (2026-10-28 3차: 예전 하드코딩 목록이라 신입이 안 나오고 퇴사자가 남았음). 서버를 못 부르면
    //   화면 표 이름에서 비영업·퇴사만 뺀다. 지금 공사의 담당자는 목록에 없어도 선택값 유지용으로 넣음.
    const activeManagers = activeSalesManagers([...baseManagers, ...dataTableManagers]);
    const curManager = String(this.currentProject?.['담당자'] || '').trim();
    if (curManager && curManager !== '-' && !activeManagers.includes(curManager)) activeManagers.push(curManager);

    // 5. 가나다순 정렬
    return activeManagers.sort((a, b) => a.localeCompare(b, 'ko-KR'));
  }

  /**
   * 프로젝트 행번호 가져오기 (Google Sheets 기준)
   */
  getProjectRowNumber(projectCode) {
    if (!this.dataTable) return 0;

    const row = this.dataTable.row(`#row-${projectCode}`);
    if (row && row.index() !== undefined) {
      // DataTable index는 0-based, Google Sheets는 2부터 시작 (1행은 헤더)
      return row.index() + 2;
    }

    return 0;
  }

  /**
   * 프로젝트 코드 미리보기 — 서버 project_code_generator.regenerate_project_code 와 같은 규칙:
   * 번호는 지금 코드 그대로, 앞 글자(사업자)·접미사(담당자)만 직원 명단(staffDirectory)으로.
   * 접미사를 모르는 담당자면 지금 접미사 유지(서버가 저장 때 막고 안내).
   */
  generateProjectCode(oldCode, company, manager) {
    const m = String(oldCode || '').match(/^([A-Z])(\d+)(-[A-Za-z]+)?$/);
    if (!m) return oldCode;
    const prefix = companyPrefix(company) || m[1];
    const sfx = ownerSuffix(manager);
    return `${prefix}${m[2]}${sfx ? '-' + sfx : (m[3] || '')}`;
  }

  /**
   * 헤더 필드 생성 (읽기/편집 모드)
   */
  generateHeaderFields(projectCode, projectData, isEditMode = false) {
    const manager = projectData['담당자'] || '';
    const address = projectData['현장 주소'] || '';
    const content = projectData['공사 내용'] || '';
    // 유입 구분 (2026-11-03 경영지원 요청) — 기본정보 카드가 꽉 차서 요약줄 담당자 뒤에
    const inflowRaw = String(projectData['유입 구분'] ?? '').trim();
    const inflow = inflowRaw === '-' ? '' : inflowRaw;

    if (!isEditMode) {
      // 읽기 모드 - 빈 값일 때 안내 메시지 표시
      const displayAddress = address || '주소 정보 없음';
      const displayContent = content || '공사내용 없음';

      return `
        <div class="project-code-badge">
          <i class="fas fa-tag me-2"></i>${escHtml(projectCode)}${codeCopyButtonHtml(projectCode)}
        </div>
        <div class="project-manager-info">
          <i class="fas fa-user me-2"></i>${escHtml(manager || '담당자 미지정')}
        </div>
        <div class="project-inflow-info" title="유입 구분">
          <i class="fas fa-sign-in-alt me-2"></i>${escHtml(inflow || '유입 구분 없음')}
        </div>
        <div class="project-address-info" title="${escHtml(displayAddress)}">
          <i class="fas fa-map-marker-alt me-2"></i>${escHtml(displayAddress)}${codeCopyButtonHtml(address, '주소 복사')}
        </div>
        <div class="project-content-info" title="${escHtml(displayContent)}">
          <i class="fas fa-tools me-2"></i>${escHtml(displayContent)}
        </div>
      `;
    } else {
      // 편집 모드 - 실제 값만 사용 (빈 값이면 placeholder 표시)
      const activeManagers = this.getActiveManagersFromData();

      return `
        <div class="project-code-badge readonly" id="code-badge-${projectCode}">
          <i class="fas fa-tag me-2"></i>${escHtml(projectCode)}
        </div>
        <div class="project-manager-info editable">
          <i class="fas fa-user me-2"></i>
          <select class="header-edit-select" data-field="담당자" data-original-value="${escHtml(manager)}">
            <option value="">담당자 선택</option>
            ${activeManagers.map(m => `
              <option value="${escHtml(m)}" ${m === manager ? 'selected' : ''}>${escHtml(m)}</option>
            `).join('')}
          </select>
        </div>
        <div class="project-inflow-info editable" title="유입 구분">
          <i class="fas fa-sign-in-alt me-2"></i>
          <select class="header-edit-select" data-field="유입 구분" data-original-value="${escHtml(inflowRaw)}">
            ${this.inflowOptionsHtml(inflowRaw)}
          </select>
        </div>
        <div class="project-address-info editable wide-field">
          <i class="fas fa-map-marker-alt me-2"></i>
          <input type="text" class="header-edit-input"
                 data-field="현장 주소"
                 data-original-value="${escHtml(address)}"
                 value="${escHtml(address)}"
                 placeholder="현장 주소를 입력하세요">
        </div>
        <div class="project-content-info editable wide-field">
          <i class="fas fa-tools me-2"></i>
          <input type="text" class="header-edit-input"
                 data-field="공사 내용"
                 data-original-value="${escHtml(content)}"
                 value="${escHtml(content)}"
                 placeholder="공사 내용을 입력하세요">
        </div>
      `;
    }
  }

  /**
   * 유입 구분 선택지 — 시트 D열 드롭다운(/api/inflow-options, 한 번 받아 둠). 지금 값이 목록에 없으면
   * (옛 '온라인' 등) 맨 위에 그대로 둬서 안 고친 채 저장해도 값이 안 바뀜.
   */
  inflowOptionsHtml(current) {
    const cur = String(current ?? '').trim();
    const list = [...(ProjectRowAccordion._inflowOptions || [])];
    if (cur && cur !== '-' && !list.includes(cur)) list.unshift(cur);
    const head = (!cur || cur === '-') ? `<option value="${escHtml(cur)}" selected>유입 구분 선택</option>` : '';
    return head + list.map(v =>
      `<option value="${escHtml(v)}" ${v === cur ? 'selected' : ''}>${escHtml(v)}</option>`).join('');
  }

  async ensureInflowOptions(projectCode) {
    if (!ProjectRowAccordion._inflowOptions) {
      try {
        const res = await fetch('/api/inflow-options', { credentials: 'same-origin' });
        const json = await res.json();
        if (Array.isArray(json.options) && json.options.length) {
          ProjectRowAccordion._inflowOptions = json.options.map(v => String(v).trim()).filter(Boolean);
        }
      } catch (e) {
        logger.warn('[INFLOW] 유입 구분 목록 조회 실패:', e);
      }
    }
    const sel = document.querySelector(`#header-${CSS.escape(projectCode)} select[data-field="유입 구분"]`);
    if (sel && ProjectRowAccordion._inflowOptions) {
      const keep = sel.value;
      sel.innerHTML = this.inflowOptionsHtml(keep);
    }
  }

  /**
   * 헤더 프로젝트 코드 실시간 업데이트
   */
  updateHeaderProjectCode(oldProjectCode) {
    // 번호는 지금 코드 그대로(서버 regenerate_project_code 와 같음) — 행 번호는 더 안 씀 (2026-10-28 3차)

    // 현재 선택된 사업자/담당자 가져오기
    const headerContainer = document.getElementById(`header-${oldProjectCode}`);
    const basicCard = document.getElementById(`card-basic-${oldProjectCode}`);

    let company = this.currentProject['사업자'];
    let manager = this.currentProject['담당자'];
    // 편집 중인 값 가져오기 (사업자는 기본정보 카드에 있음)
    if (basicCard) {
      const companyField = basicCard.querySelector('[data-field="사업자"]');
      // 필드 컨테이너(div) 안에 select 요소가 있을 수 있으므로 직접 찾아야 함
      const companySelect = companyField?.querySelector('select') ||
                           (companyField?.tagName === 'SELECT' ? companyField : null);
      if (companySelect) {
        company = companySelect.value;      }
    }

    // 담당자는 헤더에 있음
    if (headerContainer) {
      const managerSelect = headerContainer.querySelector('[data-field="담당자"]');
      if (managerSelect && managerSelect.tagName === 'SELECT') {
        manager = managerSelect.value;
      }
    }
    // 새 프로젝트 코드 생성
    const newProjectCode = this.generateProjectCode(oldProjectCode, company, manager);

    // 헤더 배지 텍스트만 업데이트 (미리보기 용도)
    const codeBadge = document.getElementById(`code-badge-${oldProjectCode}`);
    if (codeBadge) {
      codeBadge.innerHTML = `<i class="fas fa-tag me-2"></i>${newProjectCode}`;

      // 변경되었음을 시각적으로 표시
      if (newProjectCode !== oldProjectCode) {
        codeBadge.classList.add('code-changed');
        setTimeout(() => codeBadge.classList.remove('code-changed'), 1000);
      }

      // NOTE: 배지 ID는 변경하지 않음 (미리보기만)
    }

    // NOTE: 카드 ID와 currentProject['프로젝트 코드']는 여기서 변경하지 않음
    // - 저장 전 미리보기 용도이므로 DOM ID는 원본 유지
    // - 저장 성공 시 _executeSave()에서 서버 응답 기반으로 안전하게 업데이트
    // - 이렇게 해야 취소/재편집 시 DOM 요소를 정상적으로 찾을 수 있음

    return newProjectCode;
  }

  /**
   * 헤더 필드 이벤트 바인딩
   */
  bindHeaderFieldEvents(projectCode) {
    const headerContainer = document.getElementById(`header-${projectCode}`);
    if (!headerContainer) return;

    // 🆕 EditState: 헤더 컨테이너 전체에 이벤트 위임 (모든 헤더 필드 추적)
    // 중복 등록 방지: 이미 리스너가 등록되어 있으면 스킵
    if (this.editState && this.editState.isActive && !headerContainer.dataset.editstateListenerAttached) {
      headerContainer.addEventListener('input', (e) => {
        const field = e.target.closest('[data-field]');
        if (field) {
          const fieldName = field.dataset.field;
          let value;

          if (e.target.tagName === 'SELECT') {
            value = e.target.value;
          } else if (e.target.type === 'checkbox') {
            value = e.target.checked;
          } else {
            value = e.target.value;
          }

          this.editState.updateField(fieldName, value);
          logger.debug(`[EditState] 헤더 필드 업데이트: ${fieldName} =`, value);
        }
      });

      // change 이벤트도 처리 (select, checkbox 등)
      headerContainer.addEventListener('change', (e) => {
        const field = e.target.closest('[data-field]');
        if (field) {
          const fieldName = field.dataset.field;
          let value;

          if (e.target.tagName === 'SELECT') {
            value = e.target.value;
          } else if (e.target.type === 'checkbox') {
            value = e.target.checked;
          } else {
            value = e.target.value;
          }

          this.editState.updateField(fieldName, value);
          logger.debug(`[EditState] 헤더 필드 변경: ${fieldName} =`, value);
        }
      });

      // 리스너 등록 완료 플래그
      headerContainer.dataset.editstateListenerAttached = 'true';
      logger.debug('[EditState] 헤더 input 리스너 등록 완료');
    }

    // 담당자 변경 시 (프로젝트 코드 재계산)
    const managerSelect = headerContainer.querySelector('[data-field="담당자"]');
    if (managerSelect) {
      managerSelect.addEventListener('change', () => {
        // 항상 최신 프로젝트 코드 사용
        const currentCode = this.currentProject['프로젝트 코드'];
        const newCode = this.updateHeaderProjectCode(currentCode);
        // NOTE: 헤더 컨테이너 ID는 여기서 변경하지 않음
        // 저장 후 서버 응답에 따라 _executeSave에서 안전하게 업데이트
        // (코드 변경이 거부될 수 있으므로 미리 ID를 바꾸면 불일치 발생)
      });
    }

    // 기본정보 카드의 사업자 변경 시 (프로젝트 코드 재계산)
    const basicCard = document.getElementById(`card-basic-${projectCode}`);
    if (basicCard) {
      const companySelect = basicCard.querySelector('[data-field="사업자"]');
      if (companySelect) {
        companySelect.addEventListener('change', () => {
          // 항상 최신 프로젝트 코드 사용
          const currentCode = this.currentProject['프로젝트 코드'];
          const newCode = this.updateHeaderProjectCode(currentCode);
          // NOTE: 헤더 컨테이너 ID는 여기서 변경하지 않음
          // 저장 후 서버 응답에 따라 _executeSave에서 안전하게 업데이트
          // (코드 변경이 거부될 수 있으므로 미리 ID를 바꾸면 불일치 발생)
        });
      }
    }
  }

  /**
   * DataTable 행 업데이트 (프로젝트 코드 변경 시)
   */
  updateDataTableRow(oldCode, newCode, projectData) {
    if (!this.dataTable) {
      logger.warn('⚠️ [DataTable] DataTable 인스턴스 없음');
      return false;
    }

    logger.debug(`🔍 [DataTable] 행 찾기 시작: oldCode=${oldCode}, newCode=${newCode}`);

    // 방법 1: ID 선택자로 찾기
    let row = this.dataTable.row(`#row-${oldCode}`);
    logger.debug(`🔍 [DataTable] 방법1 (ID #row-${oldCode}):`, row.index());

    // 방법 2: oldCode로 못 찾으면 newCode로 시도
    if (!row || row.index() === undefined) {
      logger.debug(`⚠️ [DataTable] oldCode로 찾기 실패, newCode로 재시도: ${newCode}`);
      row = this.dataTable.row(`#row-${newCode}`);
      logger.debug(`🔍 [DataTable] 방법2 (ID #row-${newCode}):`, row.index());
    }

    // 방법 3: data-project-code 속성으로 DOM 검색
    if (!row || row.index() === undefined) {
      logger.debug(`⚠️ [DataTable] ID로 찾기 실패, DOM 검색 시도`);
      const rowElement = document.querySelector(`tr[data-project-code="${oldCode}"]`);
      if (rowElement) {
        row = this.dataTable.row(rowElement);
        logger.debug(`🔍 [DataTable] 방법3 (data-project-code=${oldCode}):`, row.index());
      }
    }

    // 방법 4: 데이터 검색 (프로젝트 코드 필드로 찾기)
    if (!row || row.index() === undefined) {
      logger.debug(`⚠️ [DataTable] DOM 검색 실패, 데이터 검색 시도`);
      row = this.dataTable.row((idx, data) => {
        return data['프로젝트 코드'] === oldCode || data['프로젝트 코드'] === newCode;
      });
      logger.debug(`🔍 [DataTable] 방법4 (데이터 검색):`, row.index());
    }

    // 여전히 못 찾으면 실패 반환
    if (!row || row.index() === undefined) {
      logger.error(`❌ [DataTable] 모든 방법으로 행을 찾을 수 없음: ${oldCode}/${newCode}`);
      return false;
    }

    logger.debug(`✅ [DataTable] 행 찾기 성공, 인덱스:`, row.index());

    // 1. 행 데이터 업데이트
    row.data(projectData); // 데이터만 업데이트

    // 2. 프로젝트 코드가 변경된 경우 무조건 draw (reopenAccordion이 행을 찾을 수 있도록)
    const codeChanged = oldCode !== newCode;

    if (codeChanged) {
      // 프로젝트 코드 변경 시 즉시 draw (reopenAccordion에서 새 행을 찾을 수 있도록)
      this.dataTable.draw(false);
      logger.debug('✅ [DataTable] 테이블 재렌더링 완료 (프로젝트 코드 변경)');
    } else if (!this.isOpen || this.currentProject?.['프로젝트 코드'] !== newCode) {
      // 아코디언이 닫혀있거나 다른 프로젝트인 경우에만 draw
      this.dataTable.draw(false); // false = 현재 페이지 유지
      logger.debug('✅ [DataTable] 테이블 재렌더링 완료 (아코디언 닫힘)');
    } else {
      // 아코디언이 열려있으면 draw 연기 (플래그 설정)
      this.pendingTableUpdate = true;
      logger.debug('⏭️ [DataTable] draw() 건너뜀 (아코디언 열려있음, 닫힌 후 자동 업데이트됨)');
    }

    // 3. 행 ID 업데이트 (DOM 조작)
    const rowNode = row.node();
    if (rowNode) {
      rowNode.id = `row-${newCode}`;
      rowNode.setAttribute('data-project-code', newCode);
    }

    logger.debug(`✅ [DataTable] 행 업데이트 성공: ${oldCode} → ${newCode}`);
    return true;
  }

  /**
   * 프로젝트 코드 변경 시 DOM 식별자 동기화
   */
  syncDomProjectCode(oldCode, newCode) {
    if (!oldCode || !newCode || oldCode === newCode) {
      return;
    }

    const shell = this.getAccordionShell();
    if (shell) {
      shell.dataset.projectCode = newCode;
      shell.querySelectorAll('[data-project-code]').forEach(element => {
        if (element.dataset.projectCode === oldCode) {
          element.dataset.projectCode = newCode;
        }
      });
    }

    if (this.accordionContainer) {
      this.accordionContainer.dataset.currentProjectCode = newCode;
    } else {
      logger.warn('[syncDomProjectCode] accordionContainer가 정의되지 않음');
    }

    const buttonsContainer = this.accordionContainer?.querySelector(`.unified-edit-buttons[data-project-code="${oldCode}"]`);
    if (buttonsContainer) {
      buttonsContainer.dataset.projectCode = newCode;
    }

    ['.unified-edit-btn', '.unified-save-btn', '.unified-cancel-btn'].forEach(selector => {
      const button = this.accordionContainer?.querySelector(`${selector}[data-project-code="${oldCode}"]`);
      if (button) {
        button.dataset.projectCode = newCode;
      }
    });

    const titleSection = this.accordionContainer?.querySelector(`.project-title-section[data-project-code="${oldCode}"]`);
    if (titleSection) {
      titleSection.dataset.projectCode = newCode;
    }

    const headerContainer = document.getElementById(`header-${oldCode}`);
    if (headerContainer) {
      headerContainer.id = `header-${newCode}`;
    }

    const cards = [
      'basic', 'schedule', 'payment', 'construction', 'management',
      'files', 'financial', 'collection', 'profit'
    ];
    cards.forEach(cardType => {
      const card = document.getElementById(`card-${cardType}-${oldCode}`);
      if (card) {
        card.id = `card-${cardType}-${newCode}`;
      }
    });

    const codeBadge = document.getElementById(`code-badge-${oldCode}`);
    if (codeBadge) {
      codeBadge.id = `code-badge-${newCode}`;
    }

    this.originalProjectCode = newCode;
  }

  /**
   * 데이터테이블 정렬 변경 후 아코디언 행을 새 위치로 이동
   */
  moveAccordionRow(newProjectCode) {
    const accordionRow = this.accordionContainer?.closest('.accordion-row');
    if (!accordionRow) {
      logger.warn('[moveAccordionRow] 아코디언 행을 찾을 수 없습니다.');
      return false;
    }
    accordionRow.dataset.projectCode = newProjectCode;

    if (!this.dataTable || typeof this.dataTable.row !== 'function') {
      logger.warn('[moveAccordionRow] DataTable 인스턴스를 찾을 수 없습니다.');
      return false;
    }

    const targetRow = this.dataTable.row(`#row-${newProjectCode}`).node();
    if (!targetRow || !targetRow.parentNode) {
      logger.warn(`[moveAccordionRow] 대상 테이블 행을 찾을 수 없습니다: ${newProjectCode}`);
      return false;
    }

    // 아코디언 행을 새 위치로 이동
    targetRow.parentNode.insertBefore(accordionRow, targetRow.nextSibling);
    this.accordionContainer.classList.add('show');
    this.isOpen = true;
    return true;
  }

  /**
   * 아코디언 재오픈 (프로젝트 코드 변경 후)
   */
  reopenAccordion(newProjectCode, projectData) {


    // 1. 기존 아코디언 닫기 (즉시)
    document.querySelectorAll('.accordion-row').forEach(row => row.remove());
    this.accordionContainer.classList.remove('show');
    document.querySelectorAll('tbody tr').forEach(row => row.classList.remove('table-active'));

    // 2. 새 프로젝트 코드로 아코디언 열기
    setTimeout(() => {
      let newRow = this.dataTable.row(`#row-${newProjectCode}`).node();

      // ID로 못 찾으면 데이터 검색
      if (!newRow) {
        logger.debug(`🔍 [Accordion] ID로 찾기 실패, 데이터 검색: ${newProjectCode}`);
        const row = this.dataTable.row((idx, data) => {
          return data['프로젝트 코드'] === newProjectCode;
        });
        newRow = row.node();
      }

      if (newRow) {
        this.openAccordion(newRow, projectData);
      } else {
        // DataTable에서 행을 찾지 못한 경우: 페이지 새로고침
        logger.warn(`⚠️ [Accordion] DataTable에서 행을 찾을 수 없음: ${newProjectCode}, 페이지 새로고침`);
        window.location.reload();
      }
    }, 150);
  }

  /**
   * 화면 맨 위층(body)으로 옮겨 띄운 체크박스 메뉴(계산서·시공자 등)를 제자리로 (2026-10-28).
   * 메뉴가 열린 채로 카드가 다시 그려지거나(저장·취소·재초기화) 펼침이 닫히면 원래 버튼이 사라져 '닫힘'
   * 신호가 안 와서 메뉴가 화면에 그대로 남았음. force=true 면 열린 것도 전부, 아니면 버튼이 없어졌거나
   * 이미 닫힌 것만.
   */
  restorePortalMenus(force = false) {
    document.querySelectorAll('body > .dropdown-menu[data-portal="1"]').forEach((m) => {
      const owner = m._portalOwner;
      const open = owner && owner.button.isConnected && owner.button.classList.contains('show');
      if (!force && open) return;
      if (owner && owner.button.isConnected) {
        try { bootstrap.Dropdown.getInstance(owner.button)?.hide(); } catch (e) { /* 이미 정리됨 */ }
      }
      if (m.dataset.portal === '1') {    // hide 가 restoreMenu 를 못 불렀으면 직접
        if (owner && owner.restore) owner.restore();
        else m.remove();
      }
    });
  }

  /** 남은 메뉴 정리 리스너 — 화면 어디를 눌러도·스크롤·창 크기 바꿔도 주인 없는 메뉴는 치움 (한 번만 등록) */
  ensurePortalMenuSweeper() {
    if (window.__itgPortalMenuSweeper) return;
    window.__itgPortalMenuSweeper = true;
    const sweep = () => this.restorePortalMenus(false);
    document.addEventListener('mousedown', sweep, true);
    window.addEventListener('resize', sweep);
    document.addEventListener('scroll', sweep, true);
  }

  /**
   * 체크박스 드롭다운 멀티셀렉트 초기화
   * - Bootstrap 드롭다운 + 체크박스
   * - 최대 2개 선택 제한
   */
  initializeTomSelectMultiSelects() {
    this.restorePortalMenus(true);     // 다시 초기화 전에 떠 있던 메뉴부터 제자리로
    this.ensurePortalMenuSweeper();
    const multiSelectDropdowns = this.accordionContainer.querySelectorAll('.multi-select-dropdown');
    logger.debug(`🔧 [CheckboxDropdown] 초기화 대상: ${multiSelectDropdowns.length}개 필드`);

    multiSelectDropdowns.forEach(dropdown => {
      const fieldName = dropdown.dataset.field || '';
      const button = dropdown.querySelector('.dropdown-toggle');
      const selectedText = dropdown.querySelector('.selected-text');
      const checkboxes = dropdown.querySelectorAll('.form-check-input');
      const dropdownMenu = dropdown.querySelector('.dropdown-menu');

      // Bootstrap Dropdown 초기화 (popperConfig로 body에 추가)
      const bsDropdown = new bootstrap.Dropdown(button, {
        popperConfig: {
          strategy: 'fixed',
          modifiers: [
            {
              name: 'preventOverflow',
              options: {
                boundary: 'viewport'
              }
            }
          ]
        }
      });

      // 드롭다운 열릴 때 body에 추가
      button.addEventListener('shown.bs.dropdown', () => {
        // 버튼이 화면에 없으면(카드 다시 그리는 중 등) 열지 않음 — 위치가 0,0 으로 계산돼 왼쪽 위에 남았음 (2026-10-28)
        const rect = button.getBoundingClientRect();
        if (!button.isConnected || (rect.width === 0 && rect.height === 0)) {
          bsDropdown.hide();
          return;
        }
        document.body.appendChild(dropdownMenu);
        dropdownMenu.dataset.portal = '1';
        dropdownMenu._portalOwner = { button, restore: restoreMenu };

        // 위치 계산
        dropdownMenu.style.position = 'fixed';
        dropdownMenu.style.top = `${rect.bottom + 2}px`;
        dropdownMenu.style.left = `${rect.left}px`;

        // 시공자 필드: 한 줄 6명 한도, 7명 이상은 자동 wrap
        // (max-width로 박스 폭 제한 → 옵션 폭 80 × 6 + 라벨/padding ≈ 720px)
        if (fieldName === '시공자') {
          dropdownMenu.style.width = 'max-content';
          dropdownMenu.style.minWidth = '420px';
          dropdownMenu.style.maxWidth = '680px';
          dropdownMenu.style.maxHeight = 'none';
          dropdownMenu.style.overflowY = 'visible';
          dropdownMenu.style.padding = '0.75rem 0 0.75rem 0.5rem';  // 위/좌/아래 여백 추가, 우측은 그대로
        } else if (fieldName === '계산서') {
          // 계산서 필드는 카테고리별 레이아웃 (이미 HTML에서 설정됨)
          dropdownMenu.style.width = 'auto';
          dropdownMenu.style.minWidth = '300px';
          dropdownMenu.style.maxWidth = '400px';
          dropdownMenu.style.maxHeight = 'none';
          dropdownMenu.style.overflowY = 'visible';
        } else {
          dropdownMenu.style.width = `${rect.width}px`;
          dropdownMenu.style.minWidth = `${rect.width}px`;
          dropdownMenu.style.maxWidth = `${rect.width}px`;
        }

        dropdownMenu.style.zIndex = '9999';
        dropdownMenu.style.display = 'block';
      });

      // 드롭다운 닫힐 때 원래 위치로 복귀 — 닫힘 신호 없이 버튼이 사라진 경우도 restorePortalMenus 가 이걸 부름
      const restoreMenu = () => {
        delete dropdownMenu.dataset.portal;
        dropdownMenu._portalOwner = null;
        if (!dropdown.isConnected) {      // 카드가 다시 그려져 원래 자리가 없어짐 → 메뉴도 치움
          dropdownMenu.remove();
          return;
        }
        dropdown.appendChild(dropdownMenu);
        // 스타일 초기화
        dropdownMenu.style.position = '';
        dropdownMenu.style.top = '';
        dropdownMenu.style.left = '';
        dropdownMenu.style.width = '';
        dropdownMenu.style.minWidth = '';
        dropdownMenu.style.maxWidth = '';
        dropdownMenu.style.maxHeight = '';
        dropdownMenu.style.overflowY = '';
        dropdownMenu.style.padding = '';
        dropdownMenu.style.flexDirection = '';
        dropdownMenu.style.flexWrap = '';
        dropdownMenu.style.gap = '';
        dropdownMenu.style.zIndex = '';
        dropdownMenu.style.display = '';

        // 시공자 필드의 li 스타일도 초기화
        if (fieldName === '시공자') {
          const listItems = dropdownMenu.querySelectorAll('li');
          listItems.forEach(li => {
            li.style.flex = '';
            li.style.width = '';
            li.style.listStyle = '';
            li.style.padding = '';
            li.style.display = '';

            const label = li.querySelector('label');
            if (label) {
              label.style.justifyContent = '';
              label.style.width = '';
              label.style.padding = '';
              label.style.margin = '';
              label.style.display = '';
            }
          });
        }
      };
      button.addEventListener('hidden.bs.dropdown', restoreMenu);

      // 계산서 필드: 카테고리별 체크박스 이벤트 처리
      if (fieldName === '계산서') {
        const billStageCheckboxes = dropdownMenu.querySelectorAll('.bill-stage-checkbox');
        const billSpecialCheckbox = dropdownMenu.querySelector('.bill-special-checkbox');

        // 단계별 체크박스 이벤트 (계약금, 중도금, 잔금)
        billStageCheckboxes.forEach(checkbox => {
          checkbox.addEventListener('change', () => {
            const category = checkbox.dataset.category;
            const stage = checkbox.value;

            if (checkbox.checked) {
              // 미발행 체크박스 해제
              if (billSpecialCheckbox) {
                billSpecialCheckbox.checked = false;
              }

              // (2026-09-06) 같은 카테고리를 여러 단계에 허용 — 큰 현장은 계약금·중도금·
              // 잔금 각 단계에서 세금계산서를 별도 발행하므로 일반-계약금 + 일반-중도금 +
              // 일반-잔금 동시 선택이 필요. 기존 "각 카테고리 1개만" 제약을 제거.

              // 같은 단계의 다른 카테고리 체크박스 해제 (각 단계는 1개 카테고리만 — 유지)
              billStageCheckboxes.forEach(cb => {
                if (cb.value === stage && cb !== checkbox) {
                  cb.checked = false;
                }
              });

              // 전체 선택 개수 확인 (최대 3개)
              const checkedCount = Array.from(billStageCheckboxes).filter(cb => cb.checked).length;
              if (checkedCount > 3) {
                checkbox.checked = false;
                logger.debug('✋ [계산서] 최대 3개까지만 선택 가능합니다');
                return;
              }
            }

            this.updateBillStatusSelection(billStageCheckboxes, billSpecialCheckbox, selectedText, fieldName);
          });
        });

        // 미발행 체크박스 이벤트
        if (billSpecialCheckbox) {
          billSpecialCheckbox.addEventListener('change', () => {
            if (billSpecialCheckbox.checked) {
              // 모든 단계별 체크박스 해제
              billStageCheckboxes.forEach(cb => {
                cb.checked = false;
              });
            }

            this.updateBillStatusSelection(billStageCheckboxes, billSpecialCheckbox, selectedText, fieldName);
          });
        }
      }

      // 시공자 필드: 카테고리별 체크박스 이벤트 처리
      if (fieldName === '시공자') {
        const constructorCheckboxes = dropdownMenu.querySelectorAll('.constructor-checkbox');
        const otherCheck = dropdownMenu.querySelector('.constructor-other-check');
        const otherInput = dropdownMenu.querySelector('.constructor-other-input');

        // 일반 체크박스 이벤트
        constructorCheckboxes.forEach(checkbox => {
          checkbox.addEventListener('change', () => {
            // 전체 선택 개수 확인 (최대 3개)
            const checkedCount = Array.from(constructorCheckboxes).filter(cb => cb.checked).length;
            const otherChecked = otherCheck && otherCheck.checked ? 1 : 0;

            if (checkbox.checked && (checkedCount + otherChecked) > 3) {
              checkbox.checked = false;
              logger.debug('✋ [시공자] 최대 3개까지만 선택 가능합니다');
              return;
            }

            this.updateConstructorSelection(constructorCheckboxes, otherCheck, otherInput, selectedText, fieldName);
          });
        });

        // 기타 체크박스 이벤트 (입력란이 같은 row의 우측에 표시됨)
        if (otherCheck && otherInput) {
          otherCheck.addEventListener('change', () => {
            const normalCheckedCount = Array.from(constructorCheckboxes).filter(cb => cb.checked).length;

            if (otherCheck.checked && normalCheckedCount >= 3) {
              otherCheck.checked = false;
              logger.debug('✋ [시공자] 최대 3개까지만 선택 가능합니다');
              return;
            }

            if (otherCheck.checked) {
              otherInput.classList.remove('d-none');
              otherInput.focus();
            } else {
              otherInput.classList.add('d-none');
              otherInput.value = '';
            }

            this.updateConstructorSelection(constructorCheckboxes, otherCheck, otherInput, selectedText, fieldName);
          });

          // 입력창 값 변경 시 선택된 값 업데이트
          otherInput.addEventListener('input', () => {
            this.updateConstructorSelection(constructorCheckboxes, otherCheck, otherInput, selectedText, fieldName);
          });
        }
      }

      // 체크박스 변경 이벤트 (계산서 필드는 별도 이벤트 리스너 있으므로 제외)
      if (fieldName !== '계산서') {
        checkboxes.forEach(checkbox => {
          checkbox.addEventListener('change', () => {
            // 시공자 필드: 기타 체크박스를 제외한 일반 체크박스만 카운트
            let effectiveCount;
            if (fieldName === '시공자') {
              const normalCheckedBoxes = Array.from(checkboxes).filter(cb =>
                cb.checked && !cb.classList.contains('accordion-constructor-other-check')
                && !cb.classList.contains('constructor-other-check')   // 카테고리형 기타도 제외
              );
              effectiveCount = normalCheckedBoxes.length;

              // 기타 체크박스가 체크되어 있으면 +1
              const otherCheck = dropdownMenu.querySelector('.accordion-constructor-other-check');
              if (otherCheck && otherCheck.checked) {
                effectiveCount++;
              }
            } else {
              const checkedBoxes = Array.from(checkboxes).filter(cb => cb.checked);
              effectiveCount = checkedBoxes.length;
            }

            // 최대 선택 제한 (시공자: 3개, 나머지: 2개)
            const maxLimit = fieldName === '시공자' ? 3 : 2;
            if (effectiveCount > maxLimit) {
              checkbox.checked = false;
              logger.debug(`✋ [CheckboxDropdown] "${fieldName}" 최대 ${maxLimit}개까지만 선택 가능`);
              return;
            }

            // 시공자 필드는 별도 메서드로 처리 (기타 입력값 포함)
            if (fieldName === '시공자') {
              const otherCheck = dropdownMenu.querySelector('.accordion-constructor-other-check');
              const otherInput = dropdownMenu.querySelector('.accordion-constructor-other-input');
              this.updateAccordionConstructorSelection(checkboxes, selectedText, otherCheck, otherInput, fieldName);
            } else {
              // 선택된 값 업데이트
              const checkedBoxes = Array.from(checkboxes).filter(cb => cb.checked);
              const selectedValues = checkedBoxes.map(cb => cb.value);
              selectedText.textContent = selectedValues.length > 0 ? selectedValues.join(', ') : '선택';
              logger.debug(`✅ [CheckboxDropdown] "${fieldName}" 선택된 항목: ${selectedValues.length}개`);

              // 🆕 EditState: 드롭다운 선택값 업데이트
              if (this.editState && this.editState.isActive && fieldName) {
                const finalValue = selectedValues.length > 0 ? selectedValues.join(', ') : '';
                this.editState.updateField(fieldName, finalValue);
                logger.debug(`[EditState] 드롭다운 업데이트: ${fieldName} =`, finalValue);
              }
            }
          });
        });
      }

      logger.debug(`✅ [CheckboxDropdown] "${fieldName}" 초기화 완료`);
    });

    logger.debug(`🎉 [CheckboxDropdown] 총 ${multiSelectDropdowns.length}개 필드 초기화 완료`);
  }

  /**
   * 아코디언 시공자 선택 업데이트 (일반 체크박스 + 기타 입력값 포함)
   */
  updateAccordionConstructorSelection(checkboxes, selectedText, otherCheck, otherInput, fieldName) {
    // 기타 체크박스를 제외한 일반 체크박스만 수집 (두 클래스 변형 모두 + 'on' 방어).
    //   카테고리형 드롭다운은 'constructor-other-check', 아코디언형은 'accordion-…'.
    //   클래스 어긋나 못 걸러내면 체크박스 기본값 'on'이 시공자에 섞임(R4075-SD 사고).
    const checkedBoxes = Array.from(checkboxes).filter(cb =>
      cb.checked
      && !cb.classList.contains('accordion-constructor-other-check')
      && !cb.classList.contains('constructor-other-check')
      && cb.value !== 'on'
    );
    const selectedValues = checkedBoxes.map(cb => cb.value);

    // 기타 체크박스가 체크되어 있고 입력값이 있으면 추가
    if (otherCheck && otherCheck.checked && otherInput && otherInput.value.trim()) {
      selectedValues.push(otherInput.value.trim());
    }

    // 선택된 값 표시 업데이트
    selectedText.textContent = selectedValues.length > 0 ? selectedValues.join(', ') : '선택';

    // 🆕 EditState: 드롭다운 선택값 업데이트
    if (this.editState && this.editState.isActive && fieldName) {
      const finalValue = selectedValues.length > 0 ? selectedValues.join(', ') : '';
      this.editState.updateField(fieldName, finalValue);
      logger.debug(`[EditState] 드롭다운 업데이트: ${fieldName} =`, finalValue);
    }

    logger.debug(`✅ [CheckboxDropdown] "${fieldName}" 선택된 항목: ${selectedValues.length}개`, selectedValues);
  }

  /**
   * 계산서 선택 업데이트 (카테고리-단계 형식)
   * 형식: "현금결제-계약금, N입금-중도금, 카드결제-잔금"
   */
  /**
   * 시공자 선택 값 업데이트
   */
  updateConstructorSelection(constructorCheckboxes, otherCheck, otherInput, selectedText, fieldName) {
    const selectedItems = [];

    // 일반 체크박스에서 선택된 값
    constructorCheckboxes.forEach(cb => {
      if (cb.checked) {
        selectedItems.push(cb.value);
      }
    });

    // 기타 입력값 추가
    if (otherCheck && otherCheck.checked && otherInput && otherInput.value.trim()) {
      selectedItems.push(otherInput.value.trim());
    }

    // 선택된 값 표시
    const displayText = selectedItems.length > 0 ? selectedItems.join(', ') : '선택';
    selectedText.textContent = displayText;

    // EditState 업데이트
    if (this.editState && this.editState.isActive && fieldName) {
      const finalValue = selectedItems.length > 0 ? selectedItems.join(', ') : '';
      this.editState.updateField(fieldName, finalValue);
      logger.debug(`[EditState] ${fieldName} 업데이트: ${finalValue}`);
    }
  }

  updateBillStatusSelection(billStageCheckboxes, billSpecialCheckbox, selectedText, fieldName) {
    // (2026-09-07) 단계별 컬럼(source of truth) 저장 + Y 요약 자동계산.
    const _amt = (s) => AmountCalculator.safeParseCurrency(this.currentProject?.[s] || 0);
    const stageCat = { 계약금: '', 중도금: '', 잔금: '' };
    const mibalhaeng = !!(billSpecialCheckbox && billSpecialCheckbox.checked);
    if (!mibalhaeng) {
      billStageCheckboxes.forEach((cb) => {
        if (cb.checked) stageCat[cb.value] = cb.dataset.category; // 발행/N입금/카드
      });
    }
    // 단계별 상태: 체크됨→카테고리 / 미체크+입금있음→미발행 / 그 외→없음
    const stages = {};
    BILL_STAGES.forEach((s) => {
      stages[s] = stageCat[s] ? stageCat[s] : (_amt(s) > 0 ? '미발행' : '');
    });
    if (this.editState && this.editState.isActive) {
      // 컬럼(Z/AA/AB) 저장 — 없음은 '-'
      BILL_STAGES.forEach((s) => {
        this.editState.updateField(BILL_STAGE_COL[s], stages[s] || '-');
      });
    }
    // Y(계산서) = "{마지막 입금단계} - {상태}" 자동계산. 앵커·상태에 단계 금액 필요 → currentProject 전달.
    //   나눠 내는 공사는 사람별 상태를 행의 칸 값으로 계산하므로 방금 고른 값을 얹어서 넘김.
    let yRow = this.currentProject;
    if (Object.keys(stagePayers(yRow || {})).length) {
      yRow = { ...yRow };
      BILL_STAGES.forEach((s) => { yRow[BILL_STAGE_COL[s]] = stages[s] || '-'; });
    }
    const ySummary = computeYSummary(stages, yRow);
    if (selectedText) selectedText.textContent = ySummary;
    if (this.editState && this.editState.isActive && fieldName) {
      this.editState.updateField(fieldName, ySummary);
      logger.debug(`[EditState] ${fieldName}(요약) → ${ySummary}`);
    }
  }

  /**
   * 프로젝트 잠금 heartbeat 시작 (30초마다 자동 연장)
   * @param {string} projectCode - 프로젝트 코드
   */
  startLockHeartbeat(projectCode) {
    // 기존 heartbeat 정리
    this.stopLockHeartbeat();

    logger.debug(`🫀 [Heartbeat] 시작: ${projectCode} (30초마다 잠금 연장)`);

    // 30초(30,000ms)마다 잠금 연장
    this.heartbeatInterval = setInterval(async () => {
      try {
        logger.debug(`🫀 [Heartbeat] 잠금 연장 요청: ${projectCode} (탭 ID: ${this.tabId})`);
        const response = await fetch('/api/project-lock/heartbeat', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify({
            project_code: projectCode,
            tab_id: this.tabId
          })
        });

        const result = await response.json();

        if (result.success) {
          logger.debug(`✅ [Heartbeat] 잠금 연장 성공: ${projectCode}`);
          // 성공 시 실패 카운터 리셋
          this.heartbeatFailureCount = 0;
        } else {
          logger.warn(`⚠️ [Heartbeat] 잠금 연장 실패: ${result.message}`);
          // 다른 사용자가 잠금을 빼앗은 경우 편집 모드 종료
          this.stopLockHeartbeat();
          // 고치던 내용은 임시 저장분으로 남긴다(예전엔 편집 종료가 임시 저장분까지 지웠음 — PC 점검 11-16)
          const hadEdits = this._hasUnsavedEdits();
          let backupDraft = null;
          if (hadEdits) {
            this._writeDraftNow(projectCode);
            try { backupDraft = sessionStorage.getItem(`itg_draft_${projectCode}`); } catch (_) {}
          }
          this.showMessage(hadEdits
            ? '다른 사람이 이 공사를 편집하고 있어 편집을 닫았습니다. 고치던 내용은 다음에 [편집]을 누르면 불러올 수 있습니다.'
            : '다른 사람이 이 공사를 편집하고 있어 편집을 닫았습니다.', 'warning');
          // 편집 모드 강제 종료
          this.disableUnifiedEditMode(projectCode);
          if (backupDraft) {
            try { sessionStorage.setItem(`itg_draft_${projectCode}`, backupDraft); } catch (_) {}
          }
        }
      } catch (error) {
        logger.error('❌ [Heartbeat] 네트워크 오류:', error);

        // 연속 실패 횟수 증가
        this.heartbeatFailureCount++;
        logger.warn(`⚠️ [Heartbeat] 연속 실패 횟수: ${this.heartbeatFailureCount}`);

        // 3회 연속 실패 시 경고
        if (this.heartbeatFailureCount === 3) {
          // 네트워크 상태 = 시스템 알림 → 사이트 최상단 헤더
          if (window.showSystemAlert) window.showSystemAlert('⚠️ 네트워크가 불안정합니다. 편집 내용을 저장하세요.', 'warning');
          else this.showToast('⚠️ 네트워크가 불안정합니다. 편집 내용을 저장하세요.', 'warning');
          logger.warn('⚠️ [Heartbeat] 3회 연속 실패 - 사용자에게 경고');
        }

        // 5회 연속 실패 시 편집 모드 자동 종료
        if (this.heartbeatFailureCount >= 5) {
          logger.error('❌ [Heartbeat] 5회 연속 실패 - 편집 모드 자동 종료');
          this.stopLockHeartbeat();
          // dirty 필드 있으면 draft 로 남는 것 안내 (사용자가 복구 방법 명확 인지)
          const dirtyCount = (this.editState && this.editState.dirtyFields)
            ? this.editState.dirtyFields.size : 0;
          const hasDraft = (() => {
            try { return !!sessionStorage.getItem(`itg_draft_${projectCode}`); }
            catch (_) { return false; }
          })();
          let msg = '네트워크 연결이 불안정하여 편집 모드가 종료됩니다.';
          if (dirtyCount > 0 && hasDraft) {
            msg += `\n\n⚠️ 저장하지 않은 변경 ${dirtyCount}개가 있습니다.\n이 프로젝트를 다시 편집하시면 복구 안내가 표시됩니다.`;
          } else if (dirtyCount > 0) {
            msg += `\n\n⚠️ 저장하지 않은 변경 ${dirtyCount}개가 있습니다. 네트워크 복구 후 다시 시도해 주세요.`;
          } else {
            msg += '\n작업 내용을 확인해 주세요.';
          }
          // 시스템 알림 (헤더) 우선 — 사용자 인지도 최우선
          if (window.showSystemAlert) {
            window.showSystemAlert(msg, 'warning');
          } else {
            alert(msg);
          }
          // draft 는 남겨두고 편집 모드만 해제 (disableUnifiedEditMode 내부에서
          // draft 삭제하니 skipDataRestore=true 대신 별도 처리 필요)
          // → 임시로 draft 저장 지속: disableUnifiedEditMode 호출 전에 draft 백업
          let backupDraft = null;
          try { backupDraft = sessionStorage.getItem(`itg_draft_${projectCode}`); }
          catch (_) {}
          this.disableUnifiedEditMode(projectCode);
          if (backupDraft) {
            try { sessionStorage.setItem(`itg_draft_${projectCode}`, backupDraft); }
            catch (_) {}
          }
        }
      }
    }, 30 * 1000); // 30초
  }

  /**
   * 프로젝트 잠금 heartbeat 정지
   */
  stopLockHeartbeat() {
    if (this.heartbeatInterval) {
      clearInterval(this.heartbeatInterval);
      this.heartbeatInterval = null;
      this.heartbeatFailureCount = 0;  // 실패 카운터 리셋
      logger.debug(`🫀 [Heartbeat] 정지`);
    }
  }

  /**
   * Toast 알림 표시
   * @param {string} message - 표시할 메시지
   * @param {string} type - 알림 타입 ('success', 'error', 'warning', 'info')
   */
  showToast(message, type = 'info') {
    // Toast 컴포넌트 동적 로딩
    import('./Toast.js').then(({ default: Toast }) => {
      new Toast().show(message, type);
    }).catch(error => {
      // Toast 로딩 실패 시 콘솔에 메시지 출력
      logger.error('[Toast] 로딩 실패:', error);
      logger.debug(`[알림] ${message}`);
    });
  }
}
