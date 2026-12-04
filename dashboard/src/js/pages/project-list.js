/**
 * Project List Page - 메인 진입점 (Orchestration Only)
 * 전문가 리뷰: "app.init()이 orchestration만 담당하게 리팩터링"
 */

// 서비스 임포트 (데이터, 상태, 캐시 관리 분리)
import DataManager from '../services/DataManager.js';
import StateManager from '../services/StateManager.js';
import CacheStatusManager from '../services/CacheStatusManager.js';
import MetadataManager from '../services/MetadataManager.js';

// 유틸리티 임포트
import { buttonStateManager } from '../utils/ButtonStateManager.js';
import DataValidator from '../utils/DataValidator.js';
import { exposeGlobalAPI } from '../api/ProjectListAPI.js';
import { addSkipLink, enhanceTableAccessibility, announceToScreenReader } from '../utils/accessibility.js';

import logger from '../utils/logger.js';
// 컴포넌트 임포트 (동적 로딩으로 성능 최적화)
const ProjectTable = () => import('../components/ProjectTable.js');
const ModernProjectFilters = () => import('../components/ModernProjectFilters.js');
const ModernProjectModal = () => import('../components/ModernProjectModal.js');
const UserModal = () => import('../components/UserModal.js');
const AuditLogModal = () => import('../components/AuditLogModal.js');
const MobileCardView = () => import('../components/MobileCardView.js');
const MobileChrome = () => import('../components/MobileChrome.js');
const AsView = () => import('../components/AsView.js');
const InvoiceLicense = () => import('../components/InvoiceLicense.js');
const CasePhotos = () => import('../components/CasePhotos.js');
const ProjectSchedule = () => import('../components/ProjectSchedule.js');
const ProjectNudge = () => import('../components/ProjectNudge.js');

// 그룹웨어 빠른 찾기에서 '?search=코드&fresh=1' 로 오면 그 공사가 바로 보이게 —
//   이전에 걸어 둔 필터·수금 관리 모드·A/S 모드(세션에 남은 것)를 비우고 fresh 는 주소에서 지운다.
//   필터 복원(_restoreFiltersFromUrl)·모드 복원보다 먼저 돌아야 하므로 모듈을 읽는 즉시 실행 (2026-11-10)
(function consumeFreshSearch() {
  try {
    const params = new URLSearchParams(window.location.search);
    if (params.get('fresh') !== '1') return;
    ['itg_filters_v1', 'itg_receivables_mode', 'itg_as_mode'].forEach((k) => sessionStorage.removeItem(k));
    params.delete('fresh');
    const qs = params.toString();
    window.history.replaceState({}, '', window.location.pathname + (qs ? '?' + qs : '') + window.location.hash);
  } catch (_) { /* 저장소를 못 써도 검색어 자체는 URL 로 복원됨 */ }
})();

/**
 * 프로젝트 리스트 페이지 메인 클래스 (Orchestration Only)
 * 전문가 리뷰: "데이터 로딩, UI 컴포넌트, 상태 저장을 각각 별도 클래스로 나눠"
 */
class ProjectListApp {
  constructor() {
    // 서비스 인스턴스 (분리된 책임)
    this.dataManager = new DataManager();
    this.stateManager = new StateManager();
    this.metadataManager = new MetadataManager();
    this.cacheStatusManager = null; // 소켓 연결 후 초기화

    // 컴포넌트 컨테이너
    this.components = {};
    this.isInitialized = false;
    this.socket = null;
    this.isRefreshing = false; // 중복 새로고침 방지 플래그
    this.eventListenersAttached = false; // 이벤트 리스너 중복 등록 방지 플래그
  }

  /**
   * 애플리케이션 초기화 (Orchestration Only)
   * 전문가 리뷰: "app.init()이 orchestration만 담당하게"
   */
  async init() {
    logger.debug('[ProjectListApp] init() 호출됨, isInitialized:', this.isInitialized);
    console.trace('[ProjectListApp] init() 호출 스택');

    if (this.isInitialized) {
      logger.warn('[ProjectListApp] 이미 초기화되었습니다. 중복 init() 호출 방지');
      return;
    }

    // 즉시 플래그 설정하여 중복 호출 방지
    this.isInitialized = true;
    logger.debug('[ProjectListApp] isInitialized 플래그 설정됨');

    try {
      logger.debug('[ProjectListApp] Orchestration 시작');

      // 0. 마지막 visibility 변경 시간 초기화
      this.lastVisibilityChange = Date.now();

      // 1. 메타데이터 로드 (사용자 권한, 기본 설정)
      const metadata = this.metadataManager.loadPageMetadata();
      logger.debug('[ProjectListApp] 페이지 메타데이터 로드:', metadata);

      // 2. 상태 관리 초기화 (메타데이터 기반)
      this.stateManager.initializeState();
      this.stateManager.setUserPermissions(this.metadataManager.getUserPermissions());

      // 3. 웹소켓 연결 설정
      this.setupWebSocketConnection();

      // 4. 캐시 상태 관리 초기화 (서버 푸시 기반)
      this.cacheStatusManager = new CacheStatusManager(this.socket);
      this.cacheStatusManager.exposeGlobalFunction();
      this.cacheStatusManager.startMonitoring();

      // 5. 컴포넌트 로딩 및 등록
      await this.loadComponents();
      this.stateManager.registerComponents(this.components);

      // 6. 이벤트 리스너 설정 (단순화) - 중복 등록 방지 포함
      this.setupEventListeners();

      // 7. 초기 데이터 로드 (DataManager 사용)
      await this.loadInitialData();

      // 8. 통계 데이터 별도 로드 (API 기반)
      await this.loadStatisticsData();

      // 9. 권한 기반 UI 적용
      this.stateManager.applyPermissions();

      // 10. 접근성(A11y) 개선 적용
      this.enhanceAccessibility();

      logger.debug('[ProjectListApp] Orchestration 완료');

    } catch (error) {
      logger.error('[ProjectListApp] 초기화 실패:', error);
      this.showErrorMessage('화면을 불러오지 못했습니다. 새로고침(F5) 해 주세요.');
      this.isInitialized = false; // 실패 시 플래그 재설정
    }
  }

  /**
   * 컴포넌트 동적 로딩
   */
  async loadComponents() {

    const loadPromises = [
      ProjectTable().then(module => {
        this.components.table = new module.default();
      }),
      ModernProjectFilters().then(module => {
        this.components.filters = new module.default();
      }),
      ModernProjectModal().then(module => {
        this.components.modernModal = new module.default();
        // 옵션 데이터 프리페치 (백그라운드)
        this.components.modernModal.prefetchOptions();
      }).catch(err => {
        logger.error('[ERROR] ModernProjectModal 로드 실패:', err);
      }),
      UserModal().then(module => {
        this.components.userModal = new module.default();
      }),
      AuditLogModal().then(module => {
        this.components.auditLogModal = new module.default();
      }).catch(err => {
        logger.error('[ERROR] AuditLogModal 로드 실패:', err);
      }),
      MobileCardView().then(module => {
        this.components.mobileView = new module.default();
      }),
      // 휴대폰 폭 머리 줄 ⋯ 메뉴·필터 접기 (넓은 화면은 CSS 로 그대로, 2026-11-15)
      MobileChrome().then(module => {
        this.components.mobileChrome = new module.default({ pageClass: 'pmm-projects' });
      }).catch(err => {
        logger.error('[ERROR] MobileChrome 로드 실패:', err);
      }),
      // 펼침(ProjectRowAccordion)은 ProjectTable 이 만들어 window.projectRowAccordion 에 둔다.
      //   여기서 하나 더 만들던 것(init 안 된 채 아무도 안 씀, 전역 모드 알림만 듣고 있었음)은 11-16 에 뺌
      AsView().then(module => {
        this.components.asView = new module.default();
        window.asView = this.components.asView;  // accordion 'A/S 요청' 버튼에서 접근
        // byCode 백그라운드 사전 적재 — 'A/S 요청' 클릭 시 진행 중 A/S 판정을 즉시(무요청)로.
        //   (버튼은 모드-게이트라 일반 모드에서 접수/완료 버튼은 노출되지 않음)
        this.components.asView.loadMap();
      }).catch(err => {
        logger.error('[ERROR] AsView 로드 실패:', err);
      }),
      InvoiceLicense().then(module => {
        this.components.invoiceLicense = new module.default();
        window.invoiceLicense = this.components.invoiceLicense;  // 아코디언 등록증/계산서 버튼에서 참조
      }).catch(err => {
        logger.error('[ERROR] InvoiceLicense 로드 실패:', err);
      }),
      CasePhotos().then(module => {
        this.components.casePhotos = new module.default();  // window.casePhotos (아코디언 시공 완료 사진 칸)
      }).catch(err => {
        logger.error('[ERROR] CasePhotos 로드 실패:', err);
      }),
      ProjectSchedule().then(module => {
        this.components.projectSchedule = new module.default();  // window.projectSchedule (아코디언 공사 일정 칸, 11-30)
      }).catch(err => {
        logger.error('[ERROR] ProjectSchedule 로드 실패:', err);
      }),
      ProjectNudge().then(module => {
        this.components.projectNudge = new module.default();  // window.projectNudge (아코디언 [담당자에게 알리기], 12-04)
      }).catch(err => {
        logger.error('[ERROR] ProjectNudge 로드 실패:', err);
      })
    ];

    await Promise.all(loadPromises);

    // 현대화된 필터 컴포넌트 초기화 및 콜백 등록
    if (this.components.filters) {
      await this.components.filters.init();
      this.components.filters.onFilterChange((filteredData) => {
        this.filteredData = filteredData;
        this.components.table?.updateData(filteredData);
        this.components.mobileView?.updateCards(filteredData);
        this.components.mobileChrome?.syncFilterCount?.();
      });

      // HTML에서 접근할 수 있도록 글로벌 변수 설정
      window.modernFilters = this.components.filters;

      // 그룹웨어 새 화면(시범 명단)에만 있는 상태 칸 — 자리가 없으면 불러오지도 않음 (2026-11-10)
      const statusCardsEl = document.getElementById('projectStatusCards');
      if (statusCardsEl) {
        import('../components/ProjectStatusCards.js')
          .then(({ default: ProjectStatusCards }) => {
            this.components.statusCards = new ProjectStatusCards(statusCardsEl, this.components.filters);
          })
          .catch(err => logger.error('[ERROR] ProjectStatusCards 로드 실패:', err));
      }

      // 그룹웨어 새 화면 PC 필터 줄 정리(검색 앞으로·자주 쓰는 필터·더보기·걸린 조건 칩, 11-16 저녁).
      //   모양은 PC 폭에서만 걸리고 휴대폰은 MobileChrome 의 [검색+필터 n] 그대로
      if (document.body.classList.contains('gw-shell')) {
        import('../components/FilterBarPC.js')
          .then(({ default: FilterBarPC }) => {
            this.components.filterBar = new FilterBarPC(this.components.filters);
          })
          .catch(err => logger.error('[ERROR] FilterBarPC 로드 실패:', err));
      }
    }

    // [ROCKET] 테이블은 updateUI()에서 데이터와 함께 초기화됨
    logger.debug('[SUCCESS] 테이블 컴포넌트 로드 완료 (초기화는 updateUI에서 수행)');

    // [ROCKET] 액션 버튼 초기화
    if (this.components.actionButtons) {
      await this.components.actionButtons.init();
    }

  }

  /**
   * 이벤트 리스너 설정
   */
  setupEventListeners() {
    // 새로고침 버튼
    const refreshBtn = document.getElementById('refreshProjectBtn');
    if (refreshBtn) {
      refreshBtn.addEventListener('click', () => this.refreshData(true, true, true)); // forceRefresh=true, showOverlay=true, showMessage=true
    }

    // 글로벌 키보드 단축키
    document.addEventListener('keydown', (e) => {
      if (e.ctrlKey || e.metaKey) {
        switch (e.key) {
          case 'r':
            e.preventDefault();
            this.refreshData(true, true, true); // forceRefresh=true, showOverlay=true, showMessage=true
            break;
          case 'f':
            e.preventDefault();
            this.components.filters?.focusSearch();
            break;
        }
      }
    });

    // 웹소켓 연결은 init()에서 이미 수행되므로 여기서는 제거 (중복 방지)

    // 프로젝트 모달에서 발생하는 projectUpdated 이벤트 처리 (중복 등록 방지)
    if (!this.eventListenersAttached) {
      window.addEventListener('projectUpdated', (event) => {
        const { partialUpdate, project, projectCode, action } = event.detail || {};

        logger.debug(`🔔 [이벤트] projectUpdated 수신:`, {
          partialUpdate,
          hasProject: !!project,
          projectCode,
          action
        });

        // 부분 업데이트 플래그가 있으면 UI 업데이트 건너뛰기
        if (partialUpdate) {
          logger.debug(`🔄 [부분 업데이트] 프로젝트 ${projectCode} - UI 업데이트 건너뜀 (백엔드 캐시만 무효화)`);

          // 캐시만 무효화 (다음 로드 시 최신 데이터 가져오기 위해)
          this.dataManager.clearCache();

          // UI는 전혀 건드리지 않음 - 아코디언이 열려있으면 그대로 유지
          logger.debug(`✅ [캐시 무효화] 다음 데이터 로드 시 최신 데이터 사용`);

          // 필터 결과에서 사라진 프로젝트의 아코디언 자동 정리 (수금 관리 모드에서 자주 발생)
          // 예:
          //   · 미수금 필터 ON + 미수금=0 저장 → 필터 outstanding 에서 제외
          //   · 미수금 필터 ON + 공사 취소 → '수금 관련 특이사항' 에 '공사 취소' 추가되어 자동 제외
          //   · 미수금 필터 ON + '수금 확인' 체크 → 미수금 처리 완료로 제외
          // 11-16: 실제 펼침(window.projectRowAccordion)을 보도록 고침 — 예전엔 비어 있는 객체를 봐서 늘 건너뜀.
          //   남아 있는지는 바뀐 공사 한 건을 지금 필터 규칙(filterRows)에 바로 대 본다
          //   (stateManager.filteredData 는 첫 화면 뒤 비어 있을 수 있어 모든 저장을 '빠짐'으로 오판함).
          try {
            const accordion = this._getAccordion();
            const filtersComp = this.components.filters;
            const latest = this.stateManager?.findProject?.(projectCode) || project || event.detail?.updatedProject;
            const stillVisible = (latest && typeof filtersComp?.filterRows === 'function')
              ? filtersComp.filterRows([latest]).length > 0
              : (this.stateManager?.filteredData || []).some(p => p?.['프로젝트 코드'] === projectCode);
            if (!stillVisible && accordion?.isOpen &&
                accordion?.currentProject?.['프로젝트 코드'] === projectCode) {
              logger.info(`[필터-아코디언] ${projectCode} ${action || 'edit'} 후 필터 결과에서 제외됨 → 아코디언 자동 닫기`);
              const receivablesOn = !!filtersComp?.filters?.outstanding;
              // action 별 안내 메시지 세분화
              let msg;
              if (action === 'cancel_construction') {
                msg = receivablesOn
                  ? `${projectCode} 공사를 취소했습니다. 수금 관리 모드에서는 취소된 공사가 보이지 않습니다. 다시 보려면 위의 '수금 관리 모드'를 끄세요.`
                  : `${projectCode} 공사를 취소했습니다. 취소된 공사는 목록에서 숨겨집니다. 다시 보려면 '취소된 공사 제외하기'를 끄세요.`;
              } else if (action === 'resume_construction') {
                msg = `${projectCode} 공사를 재개했습니다. 지금 걸린 필터 조건에 맞지 않아 목록에서 빠졌습니다.`;
              } else {
                msg = `${projectCode} 저장했습니다. 지금 걸린 필터 조건에 맞지 않아 목록에서 빠졌습니다.`;
              }
              // 저장 처리 쪽이 이 알림을 보낸 뒤에도 마무리(편집 끝내기 등)를 이어서 하므로, 그게 끝난 다음에 닫는다
              setTimeout(() => {
                try {
                  if (!accordion.isOpen || accordion.currentProject?.['프로젝트 코드'] !== projectCode) return;
                  // 편집 모드가 남아 있으면 저장된 값 기준으로 정리 (이미 저장 완료 후라 안전)
                  if (accordion.modeManager?.isEditMode?.()) {
                    accordion.disableUnifiedEditMode(projectCode, true);
                  }
                  accordion.closeAccordion?.();
                  if (window.showSystemAlert) {
                    window.showSystemAlert(msg, 'info');
                  }
                } catch (closeErr) {
                  logger.warn('[필터-아코디언] 닫기 오류 (무시):', closeErr);
                }
              }, 0);
            }
          } catch (err) {
            logger.warn('[필터-아코디언] 정리 로직 오류 (무시):', err);
          }
        } else {
          // 전체 새로고침 (레거시 방식 또는 partialUpdate 플래그 없을 때)
          logger.warn(`⚠️ [전체 새로고침] partialUpdate 플래그 없음 - 호출 위치 확인 필요`);
          console.trace('[전체 새로고침 스택]');
          this.dataManager.clearCache();
          this.refreshData(true, false); // 오버레이 없이 새로고침
        }
      });

      this.eventListenersAttached = true;
      logger.debug('✅ [이벤트] projectUpdated 이벤트 리스너 등록 완료');
    }

    // [ROCKET] LocalStorage 브로드캐스트 이벤트 (탭 간 동기화)
    window.addEventListener('storage', (event) => {
      // 새 프로젝트 생성 브로드캐스트
      if (event.key === 'newProjectCreated' && event.newValue) {
        try {
          const newProjectData = JSON.parse(event.newValue);
          logger.debug('다른 탭에서 새 프로젝트 생성됨:', newProjectData);
          // DataManager를 통한 캐시 클리어 및 데이터 새로고침
          this.dataManager.clearCache();
          this.refreshData(true, false); // 오버레이 없이 새로고침
          // 처리 완료 후 LocalStorage 항목 제거
          localStorage.removeItem('newProjectCreated');
        } catch (error) {
          logger.error('newProjectCreated 이벤트 처리 오류:', error);
        }
      }

    });
  }

  /**
   * 로딩 오버레이 표시
   */
  showLoadingOverlay() {
    const overlay = document.getElementById('tableLoadingOverlay');
    const tableWrapper = document.querySelector('.table-wrapper');
    const mobileContainer = document.getElementById('mobileCardContainer');

    // 오버레이 표시
    if (overlay) {
      overlay.style.display = 'flex';
    }

    // 테이블 래퍼 및 모바일 컨테이너 숨김 (visibility 사용)
    if (tableWrapper) {
      tableWrapper.style.visibility = 'hidden';
      tableWrapper.style.opacity = '0';
    }
    if (mobileContainer) {
      mobileContainer.style.visibility = 'hidden';
      mobileContainer.style.opacity = '0';
    }
  }

  /**
   * 로딩 오버레이 숨김 및 테이블 표시
   */
  hideLoadingOverlay() {
    const overlay = document.getElementById('tableLoadingOverlay');
    const tableWrapper = document.querySelector('.table-wrapper');
    const mobileContainer = document.getElementById('mobileCardContainer');

    // 오버레이 숨김
    if (overlay) {
      overlay.style.display = 'none';
    }

    // 테이블 래퍼 및 모바일 컨테이너 표시 (헤더와 데이터 동시에 나타남)
    if (tableWrapper) {
      tableWrapper.style.visibility = 'visible';
      tableWrapper.style.opacity = '1';
    }
    if (mobileContainer) {
      mobileContainer.style.visibility = 'visible';
      mobileContainer.style.opacity = '1';
    }
  }

  /**
   * 초기 데이터 로드 (DataManager 사용)
   */
  async loadInitialData() {
    try {
      logger.debug('[ProjectListApp] 초기 데이터 로드 시작');

      // 로딩 오버레이 표시 (HTML에서는 display: none으로 시작)
      this.showLoadingOverlay();

      // DataManager를 통한 데이터 로드
      const result = await this.dataManager.loadProjectData();

      if (result.data && result.data.length > 0) {
        // StateManager를 통한 상태 업데이트 (필터 재적용 건너뜀 - updateUI에서 처리)
        this.stateManager.setCurrentData(result.data, true);

        // UI 업데이트 (StateManager의 리스너 통해 자동 처리)
        await this.updateUI(result.data);

        logger.debug(`[ProjectListApp] 데이터 로드 완료: ${result.data.length}개 항목 (${result.fromCache ? '캐시' : '서버'})`);

        // DataTable draw 이벤트 한 번만 리스닝하여 렌더링 완료 감지
        const table = this.components.table?.table;
        if (table) {
          table.one('draw.dt', () => {
            logger.debug('[ProjectListApp] DataTable 렌더링 완료');
            this.hideLoadingOverlay();
          });
          // draw 이벤트가 발생하지 않을 경우를 대비한 fallback (1초 후)
          setTimeout(() => {
            const overlay = document.getElementById('tableLoadingOverlay');
            if (overlay && overlay.style.display !== 'none') {
              logger.debug('[ProjectListApp] Fallback: 오버레이 강제 숨김');
              this.hideLoadingOverlay();
            }
          }, 1000);
        } else {
          this.hideLoadingOverlay();
        }
      } else {
        this.showErrorMessage('공사 목록을 불러오지 못했습니다. [새로고침]을 눌러 다시 해 주세요.');
        this.hideLoadingOverlay();
      }

    } catch (error) {
      logger.error('[ProjectListApp] 데이터 로딩 실패:', error);
      this.showErrorMessage('공사 목록을 불러오지 못했습니다. [새로고침]을 눌러 다시 해 주세요.');
      // 에러 발생 시에도 로딩 오버레이 숨김
      this.hideLoadingOverlay();
    }
  }

  /**
   * 통계 데이터 별도 로드 (MetadataManager 사용)
   * 전문가 리뷰: "상세 데이터는 API로만 받도록"
   */
  async loadStatisticsData() {
    try {
      logger.debug('[ProjectListApp] 통계 데이터 로드 시작');

      // MetadataManager를 통한 통계 데이터 로드
      const statistics = await this.metadataManager.loadProjectStatistics();

      if (statistics) {
        // 통계 UI 업데이트
        this.metadataManager.updateStatisticsUI(statistics);
        logger.debug('[ProjectListApp] 통계 데이터 로드 완료:', statistics);
      }

    } catch (error) {
      logger.error('[ProjectListApp] 통계 데이터 로딩 실패:', error);
      // 통계 데이터는 필수가 아니므로 에러 메시지 표시하지 않음
    }
  }


  /**
   * 실제로 쓰는 펼침 — ProjectTable 이 만들어 window.projectRowAccordion 에 둔다.
   * (예전엔 this.components.accordion 을 봤는데 11-16 정리로 빠져 편집 중 보호가 통째로 꺼졌었음)
   */
  _getAccordion() {
    return window.projectRowAccordion || this.components?.table?.accordion || null;
  }

  _isEditing() {
    return !!this._getAccordion()?.modeManager?.isEditMode?.();
  }

  /**
   * 직원이 직접 새로고침할 때 — 펼침에서 편집 중이면 먼저 묻고, 계속하면 편집을 닫는다.
   * 고친 내용이 없으면 묻지 않고 편집만 닫는다. 그대로 두기로 하면 false.
   */
  confirmLeaveEditForRefresh() {
    const accordion = this._getAccordion();
    if (!accordion?.modeManager?.isEditMode?.()) return true;
    const ok = typeof accordion._confirmDiscardEdits === 'function'
      ? accordion._confirmDiscardEdits('새로고침하면')
      : confirm('저장하지 않은 변경이 있습니다.\n새로고침하면 고친 내용이 사라집니다. 계속할까요?');
    if (!ok) {
      logger.debug('[ProjectListApp] 사용자가 편집 중 새로고침을 취소했습니다.');
      return false;
    }
    // 편집 취소와 같은 정리(원래 값 복원·잠금 해제·임시 저장분 지움) — 직원이 버리기로 고른 뒤에만
    accordion.cleanupEditMode?.();
    return true;
  }

  /**
   * 편집 중에 들어온 자동 새로고침(다른 직원의 새 공사 등록 소켓 등)은 미뤘다가, 편집이 끝나면 한 번만 반영한다.
   * 저장 직후 시트 쓰기가 끝나기 전에 읽지 않도록 편집이 끝나고 조금 기다린다.
   */
  _deferRefreshUntilEditEnds(forceRefresh) {
    this._deferredRefresh = { forceRefresh: !!forceRefresh || !!this._deferredRefresh?.forceRefresh };
    if (this._deferredRefreshListener) return;
    const modeManager = this._getAccordion()?.modeManager;
    if (!modeManager?.on) return;
    this._deferredRefreshListener = () => {
      if (modeManager.isEditMode()) return;
      modeManager.off('accordionModeChanged', this._deferredRefreshListener);
      this._deferredRefreshListener = null;
      setTimeout(() => {
        const pending = this._deferredRefresh;
        this._deferredRefresh = null;
        if (!pending) return;
        logger.debug('[ProjectListApp] 편집이 끝나 미뤄 둔 새로고침을 반영합니다.');
        this.refreshData(pending.forceRefresh, false); // 다시 편집 중이면 또 미룸
      }, 3000);
    };
    modeManager.on('accordionModeChanged', this._deferredRefreshListener);
  }

  /**
   * 데이터 새로고침 (DataManager 사용)
   * @param {boolean} forceRefresh - 캐시 무시
   * @param {boolean} showOverlay - 표 위 로딩 가림막
   * @param {boolean} showMessage - 직원이 직접 누른 새로고침(Ctrl+R 등): 편집 중이면 묻고, 실패하면 알림
   * @param {{userInitiated?: boolean}} opts - showMessage 없이도 '직원이 누른 것'으로 다룰 때(fullRefresh)
   * @returns {Promise<'ok'|'failed'|'busy'|'deferred'|'cancelled'>}
   *   busy = 이미 새로고침 중이라 바로 돌아옴, deferred = 편집 중이라 미룸, cancelled = 직원이 편집을 이어가기로 함
   */
  async refreshData(forceRefresh = false, showOverlay = true, showMessage = false, opts = {}) {
    // 중복 호출 방지를 위한 debouncing
    if (this.isRefreshing) {
      logger.debug('[ProjectListApp] 새로고침이 이미 진행 중입니다.');
      return 'busy';
    }

    const userInitiated = opts.userInitiated ?? !!showMessage;
    if (this._isEditing()) {
      if (!userInitiated) {
        // 자동 새로고침은 표를 다시 그려 고치던 내용을 날리므로 편집이 끝날 때까지 미룸
        logger.debug('[ProjectListApp] 편집 모드 중이므로 자동 새로고침을 미룹니다.');
        this._deferRefreshUntilEditEnds(forceRefresh);
        return 'deferred';
      }
      if (!this.confirmLeaveEditForRefresh()) return 'cancelled';
    }

    this.isRefreshing = true;
    let releaseWaiters = () => {};
    this._refreshPromise = new Promise((resolve) => { releaseWaiters = resolve; });
    let status = 'failed';
    const refreshBtn = document.getElementById('refreshProjectBtn');

    try {
      if (showMessage && refreshBtn) {
        buttonStateManager.setLoading(refreshBtn, '새로고침 중…');
      }

      // 강제 새로고침 시 테이블 로딩 오버레이 표시 (서버에서 데이터 가져올 때)
      // showOverlay가 false이면 오버레이를 표시하지 않음 (스켈레톤이 있는 경우)
      if (forceRefresh && showOverlay) {
        this.showLoadingOverlay();
      }

      // DataManager를 통한 데이터 새로고침
      const result = await this.dataManager.loadProjectData(forceRefresh);

      if (result.data) {
        // StateManager를 통한 상태 업데이트 (필터 재적용 건너뜀 - updateUI에서 처리)
        this.stateManager.setCurrentData(result.data, true);
        await this.updateUI(result.data);

        if (showMessage && refreshBtn) {
          buttonStateManager.setSuccess(refreshBtn, '새로고침');
          this.showSuccessMessage('데이터가 성공적으로 업데이트되었습니다.');

          // 2초 후 버튼을 원래 상태로 복원
          setTimeout(() => {
            buttonStateManager.reset(refreshBtn);
          }, 2000);
        }

        logger.debug(`[ProjectListApp] 데이터 새로고침 완료: ${result.data.length}개 항목`);
        status = 'ok';
        if (forceRefresh) this._deferredRefresh = null; // 미뤄 둔 새로고침은 이걸로 반영됨

        // 강제 새로고침 시 DataTable draw 이벤트 리스닝
        if (forceRefresh) {
          const table = this.components.table?.table;
          if (table) {
            table.one('draw.dt', () => {
              logger.debug('[ProjectListApp] DataTable 렌더링 완료 (새로고침)');
              this.hideLoadingOverlay();
            });
            // draw 이벤트가 발생하지 않을 경우를 대비한 fallback (1초 후)
            setTimeout(() => {
              const overlay = document.getElementById('tableLoadingOverlay');
              if (overlay && overlay.style.display !== 'none') {
                logger.debug('[ProjectListApp] Fallback: 오버레이 강제 숨김 (새로고침)');
                this.hideLoadingOverlay();
              }
            }, 1000);
          } else {
            this.hideLoadingOverlay();
          }
        }
      } else if (forceRefresh) {
        this.hideLoadingOverlay();
      }

    } catch (error) {
      logger.error('[ProjectListApp] 새로고침 실패:', error);
      status = 'failed';
      // 실패를 삼키지 않는다 — 단추가 없어도(Ctrl+R) 직원이 누른 새로고침이면 알림 (PC 점검 11-16)
      if (showMessage) {
        if (refreshBtn) buttonStateManager.setError(refreshBtn, '실패');
        this.showErrorMessage('목록을 다시 불러오지 못했습니다. 잠시 뒤 다시 새로고침해 주세요.');
      }
      // 에러 시에도 로딩 오버레이 숨김
      if (forceRefresh) {
        this.hideLoadingOverlay();
      }
    } finally {
      // 새로고침 완료 후 플래그 해제
      this.isRefreshing = false;
      this._refreshPromise = null;
      releaseWaiters();
    }
    return status;
  }

  /**
   * UI 업데이트 (StateManager 기반)
   */
  async updateUI(data) {
    // StateManager가 이미 상태를 관리하므로 여기서는 UI 컴포넌트 업데이트만

    // 테이블 초기화 여부 확인 (재초기화하지 않음 - 한글 설정 유지)
    if (this.components.table && !this.components.table.table) {
      // 최초 초기화만 수행 (이미 초기화된 경우 건너뜀)
      if (!$.fn.dataTable.isDataTable('#projectsTable')) {
        await this.components.table.init();
      } else {
        // 이미 초기화된 인스턴스를 참조
        this.components.table.table = $('#projectsTable').DataTable();
      }
    }

    // 현대화된 필터에 데이터 전달하여 동적 옵션 생성
    if (this.components.filters && data) {
      this.components.filters.currentData = data;
      this.components.filters.isDataLoaded = true;

      // DOM 업데이트를 위한 Promise 체인으로 처리
      await new Promise(resolve => {
        // 필터 옵션 재생성
        this.components.filters.populateAllFilters(data);

        // DOM 렌더링 완료를 위한 다음 프레임 대기
        requestAnimationFrame(() => {
          // 추가 브라우저 렌더링 시간 확보
          setTimeout(() => {
            // 필터 적용 및 콜백 실행
            this.components.filters.applyFilters();
            resolve();
          }, 10);
        });
      });
    }

    // 필터된 데이터로 UI 업데이트 (StateManager의 콜백을 통해 처리됨)
    // 휴대폰 카드: 필터 콜백(onFilterChange)이 이미 거른 결과로 그렸다. 예전엔 여기서 stateManager.filteredData
    //   (이 경로에선 늘 빈 배열)로 다시 그려 카드가 0장이었음 → 콜백이 남긴 결과를 쓴다 (2026-11-15)
    const filteredData = this.filteredData || this.stateManager.filteredData;
    this.components.mobileView?.updateCards(filteredData);

    // 마지막 업데이트 시간 표시
    this.updateLastRefreshTime();

    logger.debug('[ProjectListApp] UI 업데이트 완료');
  }


  /**
   * 웹소켓 연결 설정
   */
  setupWebSocketConnection() {
    // 이미 연결되어 있으면 중복 연결 방지
    if (this.socket) {
      logger.debug('[Socket.IO] 이미 연결되어 있습니다. 중복 연결 방지.');
      return;
    }

    if (window.io) {
      // Socket.IO Polling 전용 설정 (개발 환경 Werkzeug 호환성)
      // WebSocket 업그레이드 시도를 막아 "Invalid frame header" 오류 방지
      const socket = window.io({
        transports: ['polling'],  // WebSocket 비활성화
        upgrade: false,           // polling에서 WebSocket으로 업그레이드 시도 방지
        timeout: 20000,           // 20초 타임아웃
        forceNew: false           // 기존 연결 재사용
      });

      // 임시로 자동 새로고침 비활성화 (무한 루프 방지)
      // socket.on('data_updated', (data) => {
      //   // 실시간 업데이트 시에는 모든 캐시를 우회하고 최신 데이터 강제 로드
      //   this.clearLocalCache();
      //   this.refreshData(true);
      // });

      // [ROCKET] 새 프로젝트 추가 이벤트 처리
      socket.on('new_project_added', (data) => {
        this.refreshData(true, false); // 오버레이 없이 새로고침 (스켈레톤 행 유지)
        this.showSuccessMessage('새 프로젝트가 추가되었습니다.');
      });

      // 공사 취소 이벤트 처리 — 자기 자신이 발생시킨 이벤트는 무시
      // (2026-07-07): 로컬 cancelConstruction이 이미 아코디언 UI + StateManager 갱신했으므로
      // 여기서 다시 stateManager.updateSingleProject를 호출하면 applyCurrentFilters가 리스트
      // 리렌더 → 아코디언 닫힘 + 스크롤 top. 다른 매니저 PC에선 정상 반영이 필요하므로 skip은
      // 자기 자신에게만.
      socket.on('project_cancelled', (data) => {
        logger.debug('[Socket.IO] 공사 취소 이벤트 수신:', data);
        if (data.sender_email && data.sender_email === window.userEmail) {
          logger.debug('[Socket.IO] 자기 자신의 취소 액션 — 재렌더 skip');
          return;
        }
        if (this.stateManager && data.updated_project) {
          this.stateManager.updateSingleProject(data.project_code, data.updated_project);
        }
        this.showSuccessMessage(`프로젝트 ${data.project_code}이(가) 취소되었습니다.`);
      });

      // 공사 재개 이벤트 처리 — 취소와 동일한 self-echo skip 규칙
      socket.on('project_resumed', (data) => {
        logger.debug('[Socket.IO] 공사 재개 이벤트 수신:', data);
        if (data.sender_email && data.sender_email === window.userEmail) {
          logger.debug('[Socket.IO] 자기 자신의 재개 액션 — 재렌더 skip');
          return;
        }
        if (this.stateManager && data.updated_project) {
          this.stateManager.updateSingleProject(data.project_code, data.updated_project);
        }
        this.showSuccessMessage(`프로젝트 ${data.project_code}이(가) 재개되었습니다.`);
      });

      socket.on('connect', () => {
        logger.debug('[Socket.IO] 소켓 연결 성공');
      });

      socket.on('disconnect', (reason) => {
        logger.debug('[Socket.IO] 소켓 연결 끊어짐:', reason);
      });

      // WebSocket 연결 에러 핸들링 (Ctrl+F5 등)
      socket.on('connect_error', (error) => {
        logger.warn('[Socket.IO] 연결 오류 (무시 가능):', error.message);
        // 에러를 무시하고 polling으로 자동 전환됨
      });

      socket.on('error', (error) => {
        logger.warn('[Socket.IO] Socket 오류:', error);
      });

      // 소켓 인스턴스를 컴포넌트들이 사용할 수 있도록 저장
      this.socket = socket;
    }
  }



  /**
   * 알림 표시 유틸리티
   *
   * 두 스코프 지원:
   *  - showSystemAlert : 사이트 최상단 헤더 (#systemAlertContainer)
   *    시스템 전역 상태 알림용 (자동 새로고침 · 앱 초기화 · 파이프라인 실패 · 네트워크 · 인증 만료)
   *  - showPageAlert   : 페이지 서브 헤더 (#headerAlertContainer)
   *    페이지 액션 결과 알림용 (프로젝트 추가·취소·재개 · 아코디언 열기 · 리드 CRUD)
   *
   * 레거시 wrapper (showSuccessMessage / showErrorMessage / showToast) 는 유지하되
   * 각 캐시점에서 명시적으로 두 스코프 중 하나를 호출하도록 리팩터됐음.
   * 기본 라우팅: success → page, error → system, generic toast → system.
   */
  showSystemAlert(message, type = 'info') {
    // 오류·주의는 직원이 닫을 때까지 남긴다(Toast 의 duration 0 = 닫기 단추) — 4초 만에 사라져 못 읽던 것 (11-16)
    //   성공·안내는 지금처럼 4초 뒤 사라짐
    const sticky = ['error', 'danger', 'warning'].includes(type);
    import('../components/Toast.js').then(({ default: Toast }) => {
      new Toast().show(message, type, sticky ? 0 : 4000);
    });
    announceToScreenReader(message, type === 'error' ? 'assertive' : 'polite');
  }

  showPageAlert(message, type = 'info') {
    // 휴대폰 상세 시트가 열려 있으면 머리글 자리는 시트에 가려 안 보임 → 시트 안 알림 자리로 (11-16)
    if (document.documentElement.classList.contains('pmm-sheet-open')
        && window.matchMedia?.('(max-width: 767.98px)').matches) {
      this.showSystemAlert(message, type);
      return;
    }
    const container = document.getElementById('headerAlertContainer');
    if (!container) {
      // 페이지 서브 헤더 슬롯이 없으면 시스템 스코프로 fallback
      this.showSystemAlert(message, type);
      return;
    }
    const typeMap = {
      success: 'alert-success',
      error:   'alert-danger',
      danger:  'alert-danger',
      warning: 'alert-warning',
      info:    'alert-info',
    };
    const klass = typeMap[type] || 'alert-info';
    const escaped = String(message)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
    // 얇은(py-1) 알림 — alert-dismissible 의 절대위치 X 대신 flex 인라인으로 수직 중앙 정렬
    container.innerHTML = `
      <div class="alert ${klass} fade show mb-0 py-1 px-3 d-flex align-items-center" role="alert" style="font-size: 0.9rem; gap: 0.5rem;">
        <span style="flex:1;">${escaped}</span>
        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="닫기" style="position:static; padding:0.35rem; margin:0; font-size:0.6rem;"></button>
      </div>
    `;
    // 오류는 직원이 닫을 때까지 남긴다(PC 점검 2차 11-16)
    if (type !== 'error' && type !== 'danger') {
      setTimeout(() => { container.innerHTML = ''; }, 3000);
    }
    announceToScreenReader(message, type === 'error' ? 'assertive' : 'polite');
  }

  // 레거시 wrapper — success는 페이지 성격이 더 강함 (액션 결과)
  showSuccessMessage(message) {
    this.showPageAlert(message, 'success');
  }
  // 레거시 wrapper — error는 시스템 성격이 더 강함 (앱·파이프라인)
  showErrorMessage(message) {
    this.showSystemAlert(message, 'error');
  }
  // 레거시 wrapper — 일반 toast는 시스템 (자동 새로고침 등)
  showToast(message, type = 'info') {
    this.showSystemAlert(message, type);
  }

  /**
   * 접근성(A11y) 개선 적용
   */
  enhanceAccessibility() {
    logger.debug('[A11y] 접근성 개선 적용 시작');

    // 1. Skip Link 추가 (메인 콘텐츠로 건너뛰기)
    addSkipLink();

    // 2. DataTables 접근성 개선
    const projectTable = document.querySelector('#projects-table');
    if (projectTable) {
      enhanceTableAccessibility(projectTable);
    }

    // 3. 스크린 리더 전용 스타일 추가
    if (!document.getElementById('a11y-styles')) {
      const style = document.createElement('style');
      style.id = 'a11y-styles';
      style.textContent = `
        .sr-only {
          position: absolute;
          width: 1px;
          height: 1px;
          padding: 0;
          margin: -1px;
          overflow: hidden;
          clip: rect(0, 0, 0, 0);
          white-space: nowrap;
          border-width: 0;
        }
        .sr-only-focusable:focus {
          position: static;
          width: auto;
          height: auto;
          overflow: visible;
          clip: auto;
          white-space: normal;
        }
      `;
      document.head.appendChild(style);
    }

    logger.debug('[A11y] 접근성 개선 적용 완료');
  }

  /**
   * 마지막 업데이트 시간 표시
   */
  updateLastRefreshTime() {
    const timeElement = document.getElementById('lastRefreshTime');
    if (timeElement) {
      const now = new Date();
      timeElement.textContent = `마지막 업데이트: ${now.toLocaleTimeString('ko-KR')}`;
    }
  }


  /**
   * 앱 정리 (페이지 언로드 시) - 분리된 서비스들 정리
   */
  cleanup() {
    logger.debug('[ProjectListApp] 정리 작업 시작');

    // Socket 연결 먼저 정리 (중요!)
    if (this.socket) {
      try {
        logger.debug('[ProjectListApp] Socket 연결 해제 중...');
        // 이미 끊어진 소켓이면 무시
        if (this.socket.connected) {
          this.socket.removeAllListeners();  // 모든 이벤트 리스너 제거
          this.socket.disconnect();
        }
        this.socket = null;
        logger.debug('[ProjectListApp] Socket 연결 해제 완료');
      } catch (error) {
        logger.warn('[ProjectListApp] Socket 해제 실패:', error);
      }
    }

    // 유틸리티 정리
    try {
      buttonStateManager.cleanup();
    } catch (error) {
      logger.warn('[ProjectListApp] buttonStateManager 정리 실패:', error);
    }

    // 서비스들 정리
    if (this.stateManager) {
      try {
        this.stateManager.cleanup();
      } catch (error) {
        logger.warn('[ProjectListApp] stateManager 정리 실패:', error);
      }
    }

    if (this.metadataManager) {
      try {
        this.metadataManager.cleanup();
      } catch (error) {
        logger.warn('[ProjectListApp] metadataManager 정리 실패:', error);
      }
    }

    if (this.cacheStatusManager) {
      try {
        this.cacheStatusManager.cleanup();
      } catch (error) {
        logger.warn('[ProjectListApp] cacheStatusManager 정리 실패:', error);
      }
    }

    // 컴포넌트들 정리
    Object.values(this.components).forEach(component => {
      if (component && typeof component.cleanup === 'function') {
        try {
          component.cleanup();
        } catch (error) {
          logger.warn('[ProjectListApp] 컴포넌트 정리 실패:', error);
        }
      }
    });

    // 초기화 플래그 리셋 (재초기화 가능하도록)
    this.isInitialized = false;
    logger.debug('[ProjectListApp] isInitialized 플래그 리셋');

    logger.debug('[ProjectListApp] 정리 작업 완료');
  }
}

// 싱글톤 패턴: 전역에 이미 인스턴스가 있으면 재사용
let app;

// 모듈 중복 로드 방지
if (window.__projectListAppModuleLoaded) {
  logger.warn('[ProjectListApp] 모듈이 이미 로드되었습니다. 중복 실행 방지');
  app = window.__projectListAppInstance;
} else {
  logger.debug('[ProjectListApp] 모듈 최초 로드');
  window.__projectListAppModuleLoaded = true;

  // 이전 인스턴스가 있으면 강제 cleanup (빠른 새로고침 대응)
  if (window.__projectListAppInstance) {
    logger.debug('[ProjectListApp] 이전 인스턴스 정리 중...');
    try {
      window.__projectListAppInstance.cleanup();
    } catch (error) {
      logger.warn('[ProjectListApp] 이전 인스턴스 정리 실패:', error);
    }
    window.__projectListAppInstance = null;
  }

  logger.debug('[ProjectListApp] 새 인스턴스 생성');
  app = new ProjectListApp();
  window.__projectListAppInstance = app;
  window.ProjectListApp = app; // 레거시 호환성
  window.projectListApp = app; // DataSyncManager 호환성 (소문자)

  // 알림 헬퍼 window 전역 노출 — 다른 컴포넌트(ProjectRowAccordion·ModernProjectModal 등)가
  // app 인스턴스 참조 없이 직접 호출할 수 있게. showSystemAlert = 사이트 최상단 헤더,
  // showPageAlert = 페이지 서브 헤더. 스코프 분류 규칙은 app 클래스 정의부 주석 참조.
  window.showSystemAlert = (msg, type) => app.showSystemAlert(msg, type);
  window.showPageAlert = (msg, type) => app.showPageAlert(msg, type);

  // DOM 준비 완료 시 초기화
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => app.init());
  } else {
    app.init();
  }

  // 페이지 언로드 시 정리 (beforeunload + pagehide 둘 다 처리)
  const handlePageUnload = () => {
    logger.debug('[ProjectListApp] 페이지 언로드 - 정리 시작');

    // 프로젝트 잠금 해제 (동기 방식으로 즉시 전송)
    try {
      // sendBeacon을 사용하여 페이지 종료 시에도 요청이 전송되도록 함
      const lockReleaseData = JSON.stringify({});
      const lockReleaseUrl = '/api/project-lock/release-all-user-locks';

      if (navigator.sendBeacon) {
        // sendBeacon 사용 (페이지 종료 시에도 전송 보장)
        const blob = new Blob([lockReleaseData], { type: 'application/json' });
        navigator.sendBeacon(lockReleaseUrl, blob);
        logger.debug('[ProjectListApp] 프로젝트 잠금 해제 요청 전송 (sendBeacon)');
      } else {
        // sendBeacon 미지원 시 동기 fetch 사용
        fetch(lockReleaseUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: lockReleaseData,
          keepalive: true  // 페이지 종료 후에도 요청 유지
        }).catch(err => {
          logger.warn('[ProjectListApp] 잠금 해제 요청 실패 (무시됨):', err);
        });
        logger.debug('[ProjectListApp] 프로젝트 잠금 해제 요청 전송 (fetch)');
      }
    } catch (error) {
      logger.warn('[ProjectListApp] 프로젝트 잠금 해제 실패:', error);
    }

    app.cleanup();
    window.__projectListAppModuleLoaded = false; // 플래그 리셋
  };

  window.addEventListener('beforeunload', handlePageUnload);
  window.addEventListener('pagehide', handlePageUnload);  // iOS Safari 및 Ctrl+F5 대응

  // 페이지가 다시 보일 때 5분 이상 경과 시에만 새로고침 (세밀한 상태 제어)
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && app.isInitialized) {
      const now = Date.now();
      const timeSinceLastChange = now - app.lastVisibilityChange;

      // 5분(300초) 이상 떨어져 있었을 때만 새로고침
      const REFRESH_THRESHOLD = 5 * 60 * 1000; // 5분

      if (timeSinceLastChange < REFRESH_THRESHOLD) {
        logger.debug(`🔒 [새로고침 차단] 마지막 변경 후 ${Math.round(timeSinceLastChange / 1000)}초만 지남 (최소 ${REFRESH_THRESHOLD / 1000}초 필요)`);
        app.lastVisibilityChange = now;
        return;
      }

      // 편집 모드 체크 (실제 편집 상태 확인)
      const isEditingMode = app._isEditing() ||                                        // 펼침 편집 중
                            document.querySelector('.accordion-content .editing') ||   // 아코디언 내 편집 요소
                            document.querySelector('input:focus, textarea:focus, select:focus'); // 포커스된 입력 필드

      if (isEditingMode) {
        logger.debug('🔒 [새로고침 차단] 편집 중이라 자동 새로고침 건너뜀');
        app.lastVisibilityChange = now;
        return;
      }

      // 펼침(PC)이나 휴대폰 상세 시트가 열려 있으면 새로고침 건너뛰기
      //   예전엔 '.accordion-row.open' 을 봤는데 open 클래스를 붙이는 곳이 없어 늘 false 였음 —
      //   휴대폰에서 통화하고 5분 뒤 돌아오면 시트가 다시 그려지며 맨 위로 튀던 것 (11-16)
      const openAccordion = !!app._getAccordion()?.isOpen
        || document.documentElement.classList.contains('pmm-sheet-open');
      if (openAccordion) {
        logger.debug('🔒 [새로고침 차단] 아코디언이 열려있어 자동 새로고침 건너뜀');
        app.lastVisibilityChange = now;
        return;
      }

      logger.debug('🔄 [자동 새로고침] 5분 이상 경과, 데이터 새로고침 시작');
      app.lastVisibilityChange = now;

      // 자동 새로고침 (오버레이 없이) — 실제로 다시 불러왔을 때만 '갱신' 안내 (실패·미룸이면 안 띄움)
      app.refreshData(false, false).then((status) => {
        if (status !== 'ok') return;
        // 수금 관리 모드에서는 토스트를 덜 방해되게 표시
        const isCollectionMode = app.components?.filters?.filters?.outstanding === 'outstanding';

        if (isCollectionMode) {
          // 수금 관리 모드에서는 간단한 메시지만 로그에 기록
          logger.debug('ℹ️ [수금 모드] 자동 갱신 완료 (토스트 생략)');
        } else {
          // 일반 모드에서는 토스트 표시
          app.showToast('최신 데이터로 갱신되었습니다', 'info');
        }
      });
    }
  });
}

// 모던화된 API 노출
const projectAPI = exposeGlobalAPI(app);

// DataSyncManager: 프로젝트 생성 후 실시간 테이블 업데이트
window.DataSyncManager = {
  /**
   * DataTable 초기화 대기 (최대 10초)
   */
  async waitForDataTable(maxWaitTime = 10000) {
    const startTime = Date.now();
    let loggedOnce = false;

    while (true) {
      const elapsed = Date.now() - startTime;

      // ProjectTable 컴포넌트의 table 인스턴스가 있는지 확인 (더 정확한 방법)
      const isTableReady = window.projectListApp?.components?.table?.table != null;

      if (isTableReady) {
        logger.debug('[DataSyncManager] DataTable 초기화 완료 확인 (ProjectTable.table 인스턴스 존재)');
        return true;
      }

      // 2초 후에 한 번만 로그 출력
      if (!loggedOnce && elapsed > 2000) {
        logger.debug('[DataSyncManager] DataTable 초기화 대기 중... (ProjectTable 컴포넌트 로딩 중)');
        loggedOnce = true;
      }

      if (elapsed > maxWaitTime) {
        logger.warn('[DataSyncManager] DataTable 초기화 대기 시간 초과 (10초)');
        logger.warn('[DataSyncManager] 페이지 로드 직후라면 정상입니다. 데이터 로딩 완료 후 새로고침으로 프로젝트가 표시됩니다.');
        return false;
      }

      await new Promise(resolve => setTimeout(resolve, 100));
    }
  },

  addProjectRealTime(projectData) {
    logger.debug('[DataSyncManager] 새 프로젝트 추가 시작');
    logger.debug('[DataSyncManager] 받은 데이터:', JSON.stringify(projectData, null, 2));

    // ProjectTable 컴포넌트의 table 인스턴스 확인
    const table = window.projectListApp?.components?.table?.table;
    if (!table) {
      logger.debug('[DataSyncManager] DataTable 초기화 전이므로 데이터 새로고침으로 처리');
      // 오버레이 없이 조용히 새로고침 (프로젝트가 이미 저장되었으므로)
      this.refreshData(false);
      return;
    }

    try {
      // 데이터 무결성 검증: 필수 필드가 모두 있는지 확인
      const requiredFields = ['프로젝트 코드', '담당자', '유입 구분'];
      const hasAllFields = requiredFields.every(field =>
        projectData.hasOwnProperty(field)
      );

      if (!hasAllFields) {
        logger.warn('[DataSyncManager] 필수 필드가 누락되어 전체 새로고침 실행:', projectData);
        this.refreshData(true);
        return;
      }

      // localStorage 캐시 무효화 (다음 새로고침 시 서버에서 최신 데이터 가져오기)
      if (window.projectListApp?.dataManager?.clearCache) {
        window.projectListApp.dataManager.clearCache();
        logger.debug('[DataSyncManager] 캐시 무효화 완료');
      }

      // 새 행 추가 (DataTables API 사용)
      const newRow = table.row.add(projectData).draw(false);
      logger.debug('[DataSyncManager] 테이블에 새 행 추가 완료');

      // StateManager 업데이트 (리스너 자동 호출로 필터/모바일 카드 등 모든 구독자 갱신)
      const stateManager = window.projectListApp?.stateManager;
      if (stateManager) {
        const newData = [...stateManager.currentData, projectData];
        stateManager.setCurrentData(newData);
        logger.debug('[DataSyncManager] StateManager 데이터 업데이트 완료 (dataChange 리스너 통지됨)');
      }

      // 추가된 행에 스크롤 및 하이라이트
      const rowNode = newRow.node();
      if (rowNode) {
        // 부드러운 스크롤
        setTimeout(() => {
          rowNode.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }, 100);

        // 하이라이트 애니메이션 (확장/축소 효과)
        rowNode.classList.add('new-row-pulse');
        logger.debug('[DataSyncManager] 새 행에 확장/축소 애니메이션 적용');

        setTimeout(() => {
          rowNode.classList.remove('new-row-pulse');
        }, 2000);
      }
    } catch (error) {
      logger.error('[DataSyncManager] 행 추가 실패:', error);
      logger.warn('[DataSyncManager] 실패로 인해 전체 새로고침 실행');
      this.refreshData(true);
    }
  },

  refreshData(showOverlay = true) {
    logger.debug('[DataSyncManager] 데이터 새로고침 (force=true, showOverlay=' + showOverlay + ')');

    if (app && app.refreshData) {
      app.refreshData(true, showOverlay); // forceRefresh=true로 캐시 무시
    } else if (app && app.dataManager && app.dataManager.loadData) {
      app.dataManager.loadData(true); // force refresh
    }
  }
};

// ES6 모듈 export
export { app as ProjectListApp, projectAPI };
export default ProjectListApp;