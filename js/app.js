/**
 * 南海寺入寺／用餐回報及統計系統 — 主互動控制器
 */
(function () {
  const cfg = window.AppConfig;
  const parser = window.NameParser;
  const api = window.MealAPI;

  const EXCLUSIVE_DRINKS = ['當日茶水', '無'];
  const TEMP_CHOICES = [
    { key: '冰', label: '冷(冰)', activeClass: 'active-cold' },
    { key: '常溫', label: '常溫', activeClass: 'active-room' },
    { key: '熱', label: '熱', activeClass: 'active-hot' }
  ];

  // ==================== 系統狀態 ====================
  const state = {
    lists: JSON.parse(JSON.stringify(cfg.DEFAULT_LISTS)),
    applicantGroups: JSON.parse(JSON.stringify(cfg.DEFAULT_APPLICANT_GROUPS)),
    allGroups: [],

    // Tab 1: 入寺/用餐回報狀態
    currentStep: 1,
    skipMealStep: false,
    isLocked: false,
    lockReason: '',
    lookupMatches: [],
    editingRecordId: '',
    editingUpdatedAt: '',
    forceNewBatch: false,

    selectedMealType: '午齋',
    selectedPortion: '1',
    selectedLocation: '義工教室',
    selectedNeeds: new Set(),

    // Tab 1 步驟 3 茶水點心狀態
    step3Tea: {
      pickupTime: '',
      selectedDrinks: new Set(),
      drinkMeta: {}, // { drinkKey: { qty: number, temp: '冰'|'常溫'|'熱' } }
      snackCount: 0
    },

    // Tab 1 步驟 4 確認名單
    confirmMealNames: [],
    confirmNoMealNames: [],

    // Tab 2: 獨立茶水點心申請頁狀態
    teaPage: {
      isLocked: false,
      lockReason: '',
      lookupMatches: [],
      editingId: '',
      editingUpdatedAt: '',
      forceNewBatch: false,
      pickupTime: '',
      selectedDrinks: new Set(),
      drinkMeta: {},
      snackCount: 0
    },

    // Tab 4: 餐點查詢與統計
    queryRecords: [],
    queryTeaRecords: [],
    queryHasLoaded: false,
    queryContext: {
      active: false,
      scrollY: 0,
      dirty: false,
      visibleCount: 0,
      label: ''
    },

    // 匯出彈窗暫存當日資料
    exportCache: {
      dateSlash: '',
      mealType: '午齋',
      mealRecords: [],
      teaRecords: []
    }
  };

  let lookupTimer = null;
  let teaLookupTimer = null;
  let activeSheetConfig = null;
  let cloudModalShownForCurrentOutage = false;

  // ==================== DOM 參照 ====================
  const $ = (id) => document.getElementById(id);

  const els = {
    taipeiClockPill: $('taipeiClockPill'),
    taipeiClockText: $('taipeiClockText'),
    mobileMenuBtn: $('mobileMenuBtn'),
    mobileActivePageLabel: $('mobileActivePageLabel'),
    mobileMenuDrawer: $('mobileMenuDrawer'),
    closeMobileMenuBtn: $('closeMobileMenuBtn'),
    appVersionText: $('appVersionText'),
    cloudErrorBanner: $('cloudErrorBanner'),
    cloudErrorDetail: $('cloudErrorDetail'),
    btnRetryCloud: $('btnRetryCloud'),

    backToQueryBar: $('backToQueryBar'),
    btnBackToQuery: $('btnBackToQuery'),
    backToQueryInfo: $('backToQueryInfo'),

    stepIndicator1: $('stepIndicator1'),
    stepIndicator2: $('stepIndicator2'),
    stepIndicator3: $('stepIndicator3'),
    stepIndicator4: $('stepIndicator4'),
    reportStep1: $('reportStep1'),
    reportStep2: $('reportStep2'),
    reportStep3: $('reportStep3'),
    reportStep4: $('reportStep4'),

    inputApplicant: $('inputApplicant'),
    dropdownApplicant: $('dropdownApplicant'),
    applicantHint: $('applicantHint'),
    inputGroup: $('inputGroup'),
    dropdownGroup: $('dropdownGroup'),
    groupHint: $('groupHint'),
    inputDate: $('inputDate'),
    selectedWeekday: $('selectedWeekday'),
    btnDateToday: $('btnDateToday'),
    btnDateTomorrow: $('btnDateTomorrow'),
    btnDateDemo1219: $('btnDateDemo1219'),

    inputIdentity: $('inputIdentity'),
    dropdownIdentity: $('dropdownIdentity'),
    identityOtherWrap: $('identityOtherWrap'),
    inputIdentityOther: $('inputIdentityOther'),

    lockBanner: $('lockBanner'),
    lockBannerText: $('lockBannerText'),
    btnLockGoTomorrow: $('btnLockGoTomorrow'),
    lookupBox: $('lookupBox'),
    lookupStatusBadge: $('lookupStatusBadge'),
    lookupTimestampText: $('lookupTimestampText'),
    lookupActions: $('lookupActions'),
    btnAddAnotherBatch: $('btnAddAnotherBatch'),
    btnDeleteCurrent: $('btnDeleteCurrent'),
    existingRecordPills: $('existingRecordPills'),

    inputMealNames: $('inputMealNames'),
    inputNoMealNames: $('inputNoMealNames'),
    mealCountBadge: $('mealCountBadge'),
    noMealCountBadge: $('noMealCountBadge'),
    mealParsedPreview: $('mealParsedPreview'),
    noMealParsedPreview: $('noMealParsedPreview'),
    btnResetForm: $('btnResetForm'),
    btnStep1Next: $('btnStep1Next'),

    step2MealCountHint: $('step2MealCountHint'),
    groupMealType: $('groupMealType'),
    groupPortion: $('groupPortion'),
    portionOtherWrap: $('portionOtherWrap'),
    inputPortionOther: $('inputPortionOther'),
    groupLocation: $('groupLocation'),
    locationOtherWrap: $('locationOtherWrap'),
    inputLocationOther: $('inputLocationOther'),
    groupNeeds: $('groupNeeds'),
    btnClearNeeds: $('btnClearNeeds'),
    needsOtherWrap: $('needsOtherWrap'),
    inputNeedsOther: $('inputNeedsOther'),
    inputUtensils: $('inputUtensils'),
    utensilQuickChips: $('utensilQuickChips'),
    inputNotes: $('inputNotes'),
    btnStep2Back: $('btnStep2Back'),
    btnStep2Next: $('btnStep2Next'),

    step3NoMealBanner: $('step3NoMealBanner'),
    groupDrinkPickup: $('groupDrinkPickup'),
    groupDrink: $('groupDrink'),
    btnClearDrink: $('btnClearDrink'),
    drinkOtherWrap: $('drinkOtherWrap'),
    inputDrinkOther: $('inputDrinkOther'),
    drinkQtyList: $('drinkQtyList'),
    btnStep3SnackMinus: $('btnStep3SnackMinus'),
    inputStep3Snack: $('inputStep3Snack'),
    btnStep3SnackPlus: $('btnStep3SnackPlus'),
    step3SnackChips: $('step3SnackChips'),
    step3NotesWrap: $('step3NotesWrap'),
    inputNotesStep3: $('inputNotesStep3'),
    btnStep3Back: $('btnStep3Back'),
    btnStep3Next: $('btnStep3Next'),

    duplicateWarning: $('duplicateWarning'),
    duplicateWarningText: $('duplicateWarningText'),
    confirmMealCount: $('confirmMealCount'),
    confirmNoMealCount: $('confirmNoMealCount'),
    addMealPersonInput: $('addMealPersonInput'),
    btnAddMealPerson: $('btnAddMealPerson'),
    addNoMealPersonInput: $('addNoMealPersonInput'),
    btnAddNoMealPerson: $('btnAddNoMealPerson'),
    confirmMealList: $('confirmMealList'),
    confirmNoMealList: $('confirmNoMealList'),
    confirmModeBadge: $('confirmModeBadge'),
    confirmSummaryGrid: $('confirmSummaryGrid'),
    btnStep4Back: $('btnStep4Back'),
    btnSaveReport: $('btnSaveReport'),

    // Tab 2: 獨立茶水點心申請
    teaApplicant: $('teaApplicant'),
    dropdownTeaApplicant: $('dropdownTeaApplicant'),
    teaGroup: $('teaGroup'),
    dropdownTeaGroup: $('dropdownTeaGroup'),
    teaGroupHint: $('teaGroupHint'),
    teaDate: $('teaDate'),
    btnTeaDateToday: $('btnTeaDateToday'),
    btnTeaDateTomorrow: $('btnTeaDateTomorrow'),
    teaSelectedWeekday: $('teaSelectedWeekday'),
    teaLockBanner: $('teaLockBanner'),
    teaLockBannerText: $('teaLockBannerText'),
    btnTeaLockGoTomorrow: $('btnTeaLockGoTomorrow'),
    teaLookupBox: $('teaLookupBox'),
    teaLookupStatusBadge: $('teaLookupStatusBadge'),
    teaLookupTimestampText: $('teaLookupTimestampText'),
    teaLookupActions: $('teaLookupActions'),
    btnTeaAddAnother: $('btnTeaAddAnother'),
    btnTeaDeleteCurrent: $('btnTeaDeleteCurrent'),
    teaExistingRecordPills: $('teaExistingRecordPills'),
    teaGroupPickup: $('teaGroupPickup'),
    teaGroupDrink: $('teaGroupDrink'),
    btnTeaClearDrinks: $('btnTeaClearDrinks'),
    teaDrinkOtherWrap: $('teaDrinkOtherWrap'),
    inputTeaDrinkOther: $('inputTeaDrinkOther'),
    teaDrinkQtyList: $('teaDrinkQtyList'),
    btnTeaSnackMinus: $('btnTeaSnackMinus'),
    inputTeaSnack: $('inputTeaSnack'),
    btnTeaSnackPlus: $('btnTeaSnackPlus'),
    teaSnackChips: $('teaSnackChips'),
    inputTeaNotes: $('inputTeaNotes'),
    btnTeaReset: $('btnTeaReset'),
    btnSaveTea: $('btnSaveTea'),

    // Tab 4: 餐點查詢與統計（日期區間選擇器）
    queryDateFrom: $('queryDateFrom'),
    queryDateTo: $('queryDateTo'),
    queryDateRangeWrap: $('queryDateRangeWrap'),
    queryDateRangeBtn: $('queryDateRangeBtn'),
    queryDateRangeText: $('queryDateRangeText'),
    dateRangePopover: $('dateRangePopover'),
    drPrevMonth: $('drPrevMonth'),
    drNextMonth: $('drNextMonth'),
    drMonthLabel: $('drMonthLabel'),
    drDaysGrid: $('drDaysGrid'),
    drSelectionHint: $('drSelectionHint'),
    drCancelBtn: $('drCancelBtn'),
    drApplyBtn: $('drApplyBtn'),
    queryMealType: $('queryMealType'),
    queryKeyword: $('queryKeyword'),
    btnRunQuery: $('btnRunQuery'),
    btnQueryExportExcel: $('btnQueryExportExcel'),
    kpiTotalMeals: $('kpiTotalMeals'),
    kpiPortionBreakdown: $('kpiPortionBreakdown'),
    kpiTotalGroups: $('kpiTotalGroups'),
    kpiLocationBreakdown: $('kpiLocationBreakdown'),
    kpiNoMealCount: $('kpiNoMealCount'),
    kpiTeaSummary: $('kpiTeaSummary'),
    kpiSnackSummary: $('kpiSnackSummary'),
    queryResultCount: $('queryResultCount'),
    queryTableBody: $('queryTableBody'),

    // Modals & Picker
    pickerSheetModal: $('pickerSheetModal'),
    pickerSheetTitle: $('pickerSheetTitle'),
    closePickerSheetBtn: $('closePickerSheetBtn'),
    pickerSheetSearch: $('pickerSheetSearch'),
    pickerSheetList: $('pickerSheetList'),

    versionUpdateModal: $('versionUpdateModal'),
    versionUpdateDesc: $('versionUpdateDesc'),
    versionUpdateMeta: $('versionUpdateMeta'),
    btnForceReloadWithDraft: $('btnForceReloadWithDraft'),

    recordDetailModal: $('recordDetailModal'),
    recordDetailModalTitle: $('recordDetailModalTitle'),
    recordDetailModalBody: $('recordDetailModalBody'),
    closeRecordDetailBtn: $('closeRecordDetailBtn'),
    okRecordDetailBtn: $('okRecordDetailBtn'),

    saveSuccessModal: $('saveSuccessModal'),
    saveSuccessTitle: $('saveSuccessTitle'),
    saveSuccessMessage: $('saveSuccessMessage'),
    saveSuccessMeta: $('saveSuccessMeta'),
    closeSaveSuccessBtn: $('closeSaveSuccessBtn'),

    cloudErrorModal: $('cloudErrorModal'),
    closeCloudErrorModalBtn: $('closeCloudErrorModalBtn'),
    cloudErrorModalDesc: $('cloudErrorModalDesc'),
    dismissCloudErrorModalBtn: $('dismissCloudErrorModalBtn'),
    retryFromCloudErrorModalBtn: $('retryFromCloudErrorModalBtn'),

    exportModal: $('exportModal'),
    closeExportModalBtn: $('closeExportModalBtn'),
    cancelExportModalBtn: $('cancelExportModalBtn'),
    exportDate: $('exportDate'),
    exportMealType: $('exportMealType'),
    exportMealPreview: $('exportMealPreview'),
    exportTeaPreview: $('exportTeaPreview'),
    exportRosterPreview: $('exportRosterPreview'),
    btnExportMealOnly: $('btnExportMealOnly'),
    btnExportTeaOnly: $('btnExportTeaOnly'),
    btnExportRosterOnly: $('btnExportRosterOnly'),
    confirmExportAllBtn: $('confirmExportAllBtn'),

    toastContainer: $('toastContainer'),
    loadingOverlay: $('loadingOverlay'),
    loadingText: $('loadingText')
  };

  // ==================== 工具函式 ====================
  function showToast(msg, type = 'info') {
    const div = document.createElement('div');
    div.className = `toast ${type}`;
    div.textContent = msg;
    els.toastContainer.appendChild(div);
    setTimeout(() => {
      div.style.opacity = '0';
      div.style.transition = 'opacity 0.25s';
      setTimeout(() => div.remove(), 260);
    }, 3200);
  }

  function setLoading(show, text = '處理中...') {
    els.loadingText.textContent = text;
    els.loadingOverlay.classList.toggle('hidden', !show);
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function isMobileViewport() {
    return window.innerWidth <= 768;
  }

  function formatQtyNumber(num) {
    const n = Number(num);
    if (!isFinite(n) || n <= 0) return '1';
    return Number.isInteger(n) ? String(n) : String(Math.round(n * 100) / 100);
  }

  /**
   * 正規化餐量清單：純數字、移除包饅、必定包含 0.5 與 其他
   */
  function getNormalizedPortionOptions() {
    const raw = state.lists['餐量'] || cfg.DEFAULT_LISTS['餐量'];
    const cleaned = [];
    const addUnique = (val) => {
      if (val && !cleaned.includes(val)) cleaned.push(val);
    };
    addUnique('0.5');
    raw.forEach((item) => {
      const s = String(item || '').trim();
      if (!s || s.includes('包') || s.includes('饅') || s === '其他') return;
      const numStr = s.replace(/[Bb]$/i, '').trim();
      const num = Number(numStr);
      if (!isNaN(num) && num > 0) {
        addUnique(Number.isInteger(num) ? String(num) : String(Math.round(num * 100) / 100));
      }
    });
    ['0.7', '1', '1.5', '2'].forEach(addUnique);
    cleaned.sort((a, b) => Number(a) - Number(b));
    cleaned.push('其他');
    return cleaned;
  }

  function normalizePortionStr(raw) {
    const s = String(raw || '').trim();
    if (!s || s.includes('包') || s.includes('饅')) return '1';
    const numStr = s.replace(/[Bb]$/i, '').trim();
    const num = Number(numStr);
    if (!isNaN(num) && num > 0) {
      return Number.isInteger(num) ? String(num) : String(Math.round(num * 100) / 100);
    }
    return numStr || '1';
  }

  function withOtherOption(arr) {
    const base = (arr || []).filter((x) => x !== '其他');
    return [...base, '其他'];
  }

  function defaultTempForDrink(name) {
    const s = String(name || '');
    if (s.includes('冰') || s.includes('冷')) return '冰';
    if (s.includes('熱')) return '熱';
    return '常溫';
  }

  function openMobileMenu() {
    els.mobileMenuDrawer.classList.remove('hidden');
    els.mobileMenuBtn.setAttribute('aria-expanded', 'true');
    document.body.style.overflow = 'hidden';
  }

  function closeMobileMenu() {
    els.mobileMenuDrawer.classList.add('hidden');
    els.mobileMenuBtn.setAttribute('aria-expanded', 'false');
    document.body.style.overflow = '';
  }

  function openRecordDetailModal(rec) {
    const hasMeal = Number(rec.mealCount || 0) > 0;
    const wk = cfg.getChineseWeekday(rec.date);
    els.recordDetailModalTitle.textContent = `📋 ${rec.date} (${wk}) ${rec.group} 回報明細（唯讀）`;

    const summaryItems = [
      ['日期', `${rec.date} (${wk})`],
      ['申請人', rec.applicant || '—'],
      ['組別', rec.group || '—'],
      ['身份', rec.identity || '—'],
      ['餐別', rec.mealType || (hasMeal ? '午齋' : '不用餐')],
      ['送餐地點', hasMeal ? rec.location || '—' : '—'],
      ['餐量 × 份數', hasMeal ? `${normalizePortionStr(rec.portion)} × ${rec.mealCount} 份` : '0 份（不用餐）'],
      ['不用餐人數', `${rec.noMealCount || 0} 人`],
      ['用餐需求', rec.needs || '無'],
      ['餐具需求', rec.utensils || '無'],
      ['茶水點心', rec.drink || '無'],
      ['備註', rec.notes || '無'],
      ['最後異動時間', rec.updatedAt || '—']
    ];

    const summaryHtml = `<div class="summary-grid">${summaryItems
      .map(
        ([k, v]) => `
        <div class="summary-cell">
          <div class="s-key">${escapeHtml(k)}</div>
          <div class="s-val">${escapeHtml(v)}</div>
        </div>`
      )
      .join('')}</div>`;

    const mealNamesBlock = hasMeal
      ? `<div class="detail-names-block">
          <h4>🍱 用餐名單（共 ${rec.mealCount} 人）</h4>
          <p>${escapeHtml(rec.mealNames || '（無名單）')}</p>
        </div>`
      : '';

    const noMealNamesBlock =
      Number(rec.noMealCount || 0) > 0
        ? `<div class="detail-names-block">
            <h4>🙌 不用餐名單（共 ${rec.noMealCount} 人）</h4>
            <p>${escapeHtml(rec.noMealNames || '（無名單）')}</p>
          </div>`
        : '';

    els.recordDetailModalBody.innerHTML = summaryHtml + mealNamesBlock + noMealNamesBlock;
    els.recordDetailModal.classList.remove('hidden');
  }

  function closeRecordDetailModal() {
    els.recordDetailModal.classList.add('hidden');
  }

  let pendingRequiredVersion = '';

  function getActiveTabName() {
    const active = document.querySelector('.tab-panel.active');
    return active ? active.id.replace(/^tab-/, '') : 'report';
  }

  function hasUnsavedFormContent() {
    return Boolean(
      els.inputMealNames.value.trim() ||
      els.inputNoMealNames.value.trim() ||
      els.inputNotes.value.trim() ||
      state.step3Tea.selectedDrinks.size > 0 ||
      Number(state.step3Tea.snackCount || 0) > 0 ||
      state.teaPage.selectedDrinks.size > 0 ||
      Number(state.teaPage.snackCount || 0) > 0 ||
      els.inputTeaNotes.value.trim()
    );
  }

  /**
   * 強制重整更新前將目前填寫資料暫存至 sessionStorage（2 分鐘有效、還原後立即清除）
   */
  function saveUpdateDraft() {
    try {
      const draft = {
        savedAt: Date.now(),
        activeTab: getActiveTabName(),
        report: {
          currentStep: state.currentStep,
          applicant: els.inputApplicant.value,
          group: els.inputGroup.value,
          date: els.inputDate.value,
          identity: els.inputIdentity.value,
          identityOther: els.inputIdentityOther.value,
          mealNames: state.currentStep === 4 ? parser.joinNames(state.confirmMealNames) : els.inputMealNames.value,
          noMealNames: state.currentStep === 4 ? parser.joinNames(state.confirmNoMealNames) : els.inputNoMealNames.value,
          selectedMealType: state.selectedMealType,
          selectedPortion: state.selectedPortion,
          portionOther: els.inputPortionOther.value,
          selectedLocation: state.selectedLocation,
          locationOther: els.inputLocationOther.value,
          selectedNeeds: Array.from(state.selectedNeeds),
          needsOther: els.inputNeedsOther.value,
          utensils: els.inputUtensils.value,
          notes: els.inputNotes.value,
          editingRecordId: state.editingRecordId,
          forceNewBatch: state.forceNewBatch,
          step3Tea: {
            pickupTime: state.step3Tea.pickupTime,
            selectedDrinks: Array.from(state.step3Tea.selectedDrinks),
            drinkMeta: state.step3Tea.drinkMeta,
            drinkOther: els.inputDrinkOther.value,
            snackCount: state.step3Tea.snackCount
          }
        },
        tea: {
          applicant: els.teaApplicant.value,
          group: els.teaGroup.value,
          date: els.teaDate.value,
          pickupTime: state.teaPage.pickupTime,
          selectedDrinks: Array.from(state.teaPage.selectedDrinks),
          drinkMeta: state.teaPage.drinkMeta,
          drinkOther: els.inputTeaDrinkOther.value,
          snackCount: state.teaPage.snackCount,
          notes: els.inputTeaNotes.value,
          editingId: state.teaPage.editingId,
          forceNewBatch: state.teaPage.forceNewBatch
        }
      };
      sessionStorage.setItem(cfg.STORAGE_KEYS.UPDATE_DRAFT, JSON.stringify(draft));
    } catch (e) {
      // sessionStorage 不可用時略過
    }
  }

  /**
   * 頁面重載後自動檢查並還原 2 分鐘內的一次性草稿（還原後立刻刪除）
   */
  function restoreUpdateDraftIfAny() {
    let raw = null;
    try {
      raw = sessionStorage.getItem(cfg.STORAGE_KEYS.UPDATE_DRAFT);
      if (!raw) return false;
      // 一次性使用：讀出後立刻刪除，避免殘留
      sessionStorage.removeItem(cfg.STORAGE_KEYS.UPDATE_DRAFT);
    } catch (e) {
      return false;
    }

    try {
      const draft = JSON.parse(raw);
      if (!draft || !draft.savedAt || Date.now() - draft.savedAt > cfg.DRAFT_TTL_MS) {
        return false;
      }

      if (draft.report) {
        const r = draft.report;
        els.inputApplicant.value = r.applicant || '';
        els.inputGroup.value = r.group || '';
        if (r.date) els.inputDate.value = r.date;
        els.inputIdentity.value = r.identity || '';
        els.inputIdentityOther.value = r.identityOther || '';
        els.inputMealNames.value = r.mealNames || '';
        els.inputNoMealNames.value = r.noMealNames || '';
        state.selectedMealType = r.selectedMealType || '';
        state.selectedPortion = r.selectedPortion || '1';
        els.inputPortionOther.value = r.portionOther || '';
        state.selectedLocation = r.selectedLocation || '義工教室';
        els.inputLocationOther.value = r.locationOther || '';
        state.selectedNeeds = new Set(r.selectedNeeds || []);
        els.inputNeedsOther.value = r.needsOther || '';
        els.inputUtensils.value = r.utensils || '';
        els.inputNotes.value = r.notes || '';
        els.inputNotesStep3.value = r.notes || '';
        state.editingRecordId = r.editingRecordId || '';
        state.forceNewBatch = Boolean(r.forceNewBatch);

        if (r.step3Tea) {
          state.step3Tea.pickupTime = r.step3Tea.pickupTime || '';
          state.step3Tea.selectedDrinks = new Set(r.step3Tea.selectedDrinks || []);
          state.step3Tea.drinkMeta = r.step3Tea.drinkMeta || {};
          els.inputDrinkOther.value = r.step3Tea.drinkOther || '';
          state.step3Tea.snackCount = Number(r.step3Tea.snackCount || 0);
        }

        applyDateLockState();
        renderAllOptionGroups();
        updateNamePreviews();
        handleApplicantChanged(els.inputApplicant.value, true, false);

        if (r.currentStep && r.currentStep >= 1 && r.currentStep <= 4) {
          if (r.currentStep === 2 && state.skipMealStep) goToStep(3);
          else goToStep(r.currentStep);
        }
      }

      if (draft.tea) {
        const t = draft.tea;
        els.teaApplicant.value = t.applicant || '';
        els.teaGroup.value = t.group || '';
        if (t.date) els.teaDate.value = t.date;
        state.teaPage.pickupTime = t.pickupTime || '';
        state.teaPage.selectedDrinks = new Set(t.selectedDrinks || []);
        state.teaPage.drinkMeta = t.drinkMeta || {};
        els.inputTeaDrinkOther.value = t.drinkOther || '';
        state.teaPage.snackCount = Number(t.snackCount || 0);
        els.inputTeaNotes.value = t.notes || '';
        state.teaPage.editingId = t.editingId || '';
        state.teaPage.forceNewBatch = Boolean(t.forceNewBatch);

        applyTeaDateLockState();
        renderTeaPageControls();
        handleTeaApplicantChanged(els.teaApplicant.value, true, false);
      }

      if (draft.activeTab && draft.activeTab !== 'report') {
        switchTab(draft.activeTab);
      }

      showToast(`已更新至最新版（${cfg.APP_VERSION}），並為您還原剛才填寫的草稿！`, 'success');
      return true;
    } catch (e) {
      return false;
    }
  }

  function openVersionUpdateModal({ requiredVersion, message }) {
    pendingRequiredVersion = requiredVersion || '';
    els.versionUpdateDesc.textContent =
      message || '系統已有新版本，為避免舊版程式造成資料異常，請點選下方按鈕更新至最新版。';
    els.versionUpdateMeta.innerHTML = `
      <div>目前使用版本：<strong>${escapeHtml(cfg.APP_VERSION)}</strong></div>
      <div>系統要求版本：<strong>${escapeHtml(requiredVersion || '最新版本')}</strong></div>
    `;
    els.versionUpdateModal.classList.remove('hidden');
  }

  function forceReloadToLatestVersion() {
    saveUpdateDraft();
    const url = new URL(window.location.href);
    if (pendingRequiredVersion) url.searchParams.set('v', pendingRequiredVersion);
    url.searchParams.set('_t', String(Date.now()));
    window.location.replace(url.toString());
  }

  /**
   * 檢查遠端 version.json（啟動與切回前景時觸發），避免手機／LINE 瀏覽器讀到舊快取
   */
  async function checkAppVersionUpdate(isResumeCheck = false) {
    if (window.location.protocol !== 'http:' && window.location.protocol !== 'https:') return;
    try {
      const res = await fetch(`version.json?_t=${Date.now()}`, { cache: 'no-store' });
      if (!res.ok) return;
      const data = await res.json();
      const remoteVer = String(data.version || '').trim();
      if (remoteVer && remoteVer !== cfg.APP_VERSION) {
        if (isResumeCheck && hasUnsavedFormContent()) {
          openVersionUpdateModal({
            requiredVersion: remoteVer,
            message: `偵測到系統已更新至 ${remoteVer}，請點選更新以載入最新功能。`
          });
          return;
        }
        const key = 'nanhai_reloaded_ver';
        if (sessionStorage.getItem(key) !== remoteVer) {
          sessionStorage.setItem(key, remoteVer);
          pendingRequiredVersion = remoteVer;
          forceReloadToLatestVersion();
        }
      }
    } catch (e) {
      // 離線或讀取失敗時不阻擋主流程
    }
  }

  // ==================== 儲存成功＆連線異常彈窗 ====================
  function showSaveSuccessModal({ title, message, metaLines }) {
    els.saveSuccessTitle.textContent = title || '已儲存成功！';
    els.saveSuccessMessage.textContent = message || '資料已成功送出，欄位已清空，可繼續填寫下一筆。';
    els.saveSuccessMeta.innerHTML = (metaLines || []).map((line) => `<div>${escapeHtml(line)}</div>`).join('');
    els.saveSuccessModal.classList.remove('hidden');
  }

  function closeSaveSuccessModal() {
    els.saveSuccessModal.classList.add('hidden');
  }

  function showCloudErrorModal(errMsg) {
    els.cloudErrorModalDesc.textContent = `連線失敗原因：${errMsg || '無法連線至後台'}。請檢查網路連線後重試。`;
    els.cloudErrorModal.classList.remove('hidden');
  }

  function closeCloudErrorModal() {
    els.cloudErrorModal.classList.add('hidden');
  }

  // ==================== 台灣時間即時鐘與鎖定檢查 ====================
  function updateTaipeiClock() {
    const now = cfg.getTaipeiNowParts();
    const lockedToday = now.hour >= cfg.LOCK_HOUR;
    els.taipeiClockText.textContent = `台灣 ${now.hourStr}:${now.minuteStr}:${now.secondStr} (${lockedToday ? '今日07:00已鎖定' : '今日開放'})`;
    els.taipeiClockPill.classList.toggle('locked-now', lockedToday);

    if (els.inputDate.value) {
      const check = cfg.checkDateLocked(els.inputDate.value);
      if (check.locked !== state.isLocked) applyDateLockState();
    }
    if (els.teaDate.value) {
      const checkTea = cfg.checkDateLocked(els.teaDate.value);
      if (checkTea.locked !== state.teaPage.isLocked) applyTeaDateLockState();
    }
  }

  function applyDateLockState() {
    const dateVal = els.inputDate.value;
    els.selectedWeekday.textContent = dateVal ? `(${cfg.getChineseWeekday(dateVal)})` : '';
    const check = cfg.checkDateLocked(dateVal);
    state.isLocked = check.locked;
    state.lockReason = check.reason;

    els.lockBanner.classList.toggle('hidden', !state.isLocked);
    if (state.isLocked) els.lockBannerText.textContent = check.reason;

    const lockedTargets = [
      els.inputMealNames,
      els.inputNoMealNames,
      els.inputIdentity,
      els.inputIdentityOther,
      els.inputPortionOther,
      els.inputLocationOther,
      els.inputNeedsOther,
      els.inputDrinkOther,
      els.inputUtensils,
      els.inputNotes,
      els.inputNotesStep3,
      els.inputStep3Snack,
      els.btnStep3SnackMinus,
      els.btnStep3SnackPlus,
      els.btnClearNeeds,
      els.btnClearDrink,
      els.btnAddAnotherBatch,
      els.btnDeleteCurrent,
      els.btnResetForm,
      els.addMealPersonInput,
      els.btnAddMealPerson,
      els.addNoMealPersonInput,
      els.btnAddNoMealPerson,
      els.btnSaveReport
    ];
    lockedTargets.forEach((el) => {
      if (el) el.disabled = state.isLocked;
    });

    document
      .querySelectorAll(
        '#mealDetailsCard .choice-btn, #drinkDetailsCard .choice-btn, #utensilQuickChips .chip-mini, #step3SnackChips .chip-mini, #drinkQtyList button, #drinkQtyList input, .identity-row-wrap .combo-toggle'
      )
      .forEach((el) => {
        el.disabled = state.isLocked;
      });
  }

  function applyTeaDateLockState() {
    const dateVal = els.teaDate.value;
    els.teaSelectedWeekday.textContent = dateVal ? `(${cfg.getChineseWeekday(dateVal)})` : '';
    const check = cfg.checkDateLocked(dateVal);
    state.teaPage.isLocked = check.locked;
    state.teaPage.lockReason = check.reason;

    els.teaLockBanner.classList.toggle('hidden', !state.teaPage.isLocked);
    if (state.teaPage.isLocked) els.teaLockBannerText.textContent = check.reason;

    [
      els.btnTeaClearDrinks,
      els.inputTeaDrinkOther,
      els.btnTeaSnackMinus,
      els.inputTeaSnack,
      els.btnTeaSnackPlus,
      els.inputTeaNotes,
      els.btnTeaReset,
      els.btnSaveTea,
      els.btnTeaAddAnother,
      els.btnTeaDeleteCurrent
    ].forEach((el) => {
      if (el) el.disabled = state.teaPage.isLocked;
    });

    document
      .querySelectorAll('#teaFormCard .choice-btn, #teaSnackChips .chip-mini, #teaDrinkQtyList button, #teaDrinkQtyList input')
      .forEach((el) => {
        el.disabled = state.teaPage.isLocked;
      });
  }

  // ==================== 分頁切換與返回查詢上下文 ====================
  function updateBackToQueryBar() {
    const show = state.queryContext.active;
    els.backToQueryBar.classList.toggle('hidden', !show);
    if (show) {
      els.btnBackToQuery.textContent = `← 返回餐點查詢與統計（共 ${state.queryContext.visibleCount} 筆）`;
      els.backToQueryInfo.textContent = state.queryContext.label || '可隨時返回原查詢列表繼續檢視';
    }
  }

  const TAB_LABELS = {
    report: '📝 入寺/用餐回報',
    tea: '🍵 茶水點心',
    vehicle: '🚗 車輛進出',
    query: '📊 餐點查詢與統計'
  };

  function switchTab(tabName, opts = {}) {
    document.querySelectorAll('.nav-tab, .mobile-nav-item').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `tab-${tabName}`);
    });
    if (els.mobileActivePageLabel && TAB_LABELS[tabName]) {
      els.mobileActivePageLabel.textContent = TAB_LABELS[tabName];
    }
    closeMobileMenu();

    if (tabName === 'tea') {
      // 若茶水頁尚未填寫申請人，沿用瀏覽器紀錄
      if (!els.teaApplicant.value.trim()) {
        const lastApp = localStorage.getItem(cfg.STORAGE_KEYS.LAST_APPLICANT) || '';
        if (lastApp) {
          els.teaApplicant.value = lastApp;
          handleTeaApplicantChanged(lastApp, true, false);
        }
      }
      renderTeaPageControls();
    }

    if (tabName === 'query') {
      state.queryContext.active = false;
      updateBackToQueryBar();
      if (!state.queryHasLoaded || state.queryContext.dirty) {
        state.queryContext.dirty = false;
        runQuery().then(() => {
          if (opts.restoreScrollY != null) {
            window.scrollTo({ top: opts.restoreScrollY, behavior: 'auto' });
          }
        });
      } else if (opts.restoreScrollY != null) {
        requestAnimationFrame(() => {
          window.scrollTo({ top: opts.restoreScrollY, behavior: 'auto' });
        });
      }
    }
  }

  // ==================== 手機底部抽屜選擇器 + 電腦版安全下拉 ====================
  function closeAllDesktopDropdowns() {
    document.querySelectorAll('.combo-dropdown').forEach((dd) => dd.classList.add('hidden'));
  }

  function openPickerSheet({ title, currentVal, getOptions, onPick }) {
    activeSheetConfig = { title, currentVal, getOptions, onPick };
    els.pickerSheetTitle.textContent = title;
    els.pickerSheetSearch.value = '';
    renderPickerSheetList('');
    els.pickerSheetModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closePickerSheet() {
    els.pickerSheetModal.classList.add('hidden');
    document.body.style.overflow = '';
    activeSheetConfig = null;
  }

  function renderPickerSheetList(filterText) {
    if (!activeSheetConfig) return;
    const options = activeSheetConfig.getOptions() || [];
    const q = filterText.trim();
    const qLow = q.toLowerCase();
    const filtered = qLow ? options.filter((o) => o.toLowerCase().includes(qLow)) : options;

    let html = '';
    if (q && !options.some((o) => o === q)) {
      html += `<button type="button" class="sheet-option custom-opt" data-val="${escapeHtml(q)}"><span>＋ 使用自訂輸入：「${escapeHtml(q)}」</span><span>套用</span></button>`;
    }

    if (filtered.length === 0 && !q) {
      html += `<div class="combo-empty">尚無清單項目，請於上方輸入框自行輸入</div>`;
    } else {
      filtered.forEach((opt) => {
        const isSel = opt === activeSheetConfig.currentVal;
        html += `<button type="button" class="sheet-option ${isSel ? 'selected' : ''}" data-val="${escapeHtml(opt)}"><span>${escapeHtml(opt)}</span>${isSel ? '<span>✓</span>' : ''}</button>`;
      });
    }

    els.pickerSheetList.innerHTML = html;
    els.pickerSheetList.querySelectorAll('[data-val]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.dataset.val;
        const cb = activeSheetConfig && activeSheetConfig.onPick;
        closePickerSheet();
        if (cb) cb(val);
      });
    });
  }

  function setupCombobox({ inputEl, dropdownEl, title, getOptions, onSelect }) {
    const wrapper = inputEl.closest('.combobox');
    const toggleBtn = wrapper.querySelector('.combo-toggle');

    function renderDesktopDropdown(filterText = '') {
      const options = getOptions() || [];
      const q = filterText.trim().toLowerCase();
      const filtered = q ? options.filter((o) => o.toLowerCase().includes(q)) : options;

      let html = '';
      filtered.forEach((opt) => {
        const isSel = opt === inputEl.value.trim();
        html += `<div class="combo-option ${isSel ? 'selected' : ''}" data-val="${escapeHtml(opt)}">${escapeHtml(opt)}</div>`;
      });

      const exactMatch = options.some((o) => o === filterText.trim());
      if (filterText.trim() && !exactMatch) {
        html += `<div class="combo-custom-hint" data-val="${escapeHtml(filterText.trim())}">＋ 使用自訂輸入：「${escapeHtml(filterText.trim())}」</div>`;
      } else if (filtered.length === 0) {
        html += `<div class="combo-empty">尚無清單項目，可直接輸入文字</div>`;
      }

      dropdownEl.innerHTML = html;
      dropdownEl.classList.remove('hidden');

      dropdownEl.querySelectorAll('[data-val]').forEach((item) => {
        item.addEventListener('click', (e) => {
          e.preventDefault();
          e.stopPropagation();
          inputEl.value = item.dataset.val;
          dropdownEl.classList.add('hidden');
          if (onSelect) onSelect(item.dataset.val, false);
        });
      });
    }

    function openPickerIfMobile(e) {
      if (inputEl.disabled) return false;
      if (isMobileViewport()) {
        if (e) e.preventDefault();
        inputEl.blur();
        openPickerSheet({
          title,
          currentVal: inputEl.value.trim(),
          getOptions,
          onPick: (val) => {
            inputEl.value = val;
            if (onSelect) onSelect(val, false);
          }
        });
        return true;
      }
      return false;
    }

    inputEl.addEventListener('click', (e) => {
      if (openPickerIfMobile(e)) return;
      closeAllDesktopDropdowns();
      renderDesktopDropdown(inputEl.value);
    });

    inputEl.addEventListener('focus', () => {
      if (inputEl.disabled || isMobileViewport()) return;
      closeAllDesktopDropdowns();
      renderDesktopDropdown(inputEl.value);
    });

    inputEl.addEventListener('input', () => {
      if (inputEl.disabled || isMobileViewport()) return;
      renderDesktopDropdown(inputEl.value);
      if (onSelect) onSelect(inputEl.value.trim(), true);
    });

    toggleBtn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (openPickerIfMobile(e)) return;
      const wasHidden = dropdownEl.classList.contains('hidden');
      closeAllDesktopDropdowns();
      if (wasHidden) {
        renderDesktopDropdown('');
        inputEl.focus();
      }
    });
  }

  // ==================== 共用茶水＋溫度＋B數＋點心引擎 ====================
  function toggleTeaDrink(teaState, opt, isLocked, renderFn, otherInputEl) {
    if (isLocked) return;
    if (teaState.selectedDrinks.has(opt)) {
      teaState.selectedDrinks.delete(opt);
      delete teaState.drinkMeta[opt];
    } else {
      if (EXCLUSIVE_DRINKS.includes(opt)) {
        teaState.selectedDrinks.clear();
        teaState.drinkMeta = {};
      } else {
        EXCLUSIVE_DRINKS.forEach((ex) => {
          teaState.selectedDrinks.delete(ex);
          delete teaState.drinkMeta[ex];
        });
      }
      teaState.selectedDrinks.add(opt);
      if (opt !== '無' && !teaState.drinkMeta[opt]) {
        teaState.drinkMeta[opt] = { qty: 1, temp: defaultTempForDrink(opt) };
      }
    }
    renderFn();
    if (opt === '其他' && teaState.selectedDrinks.has('其他') && !otherInputEl.value.trim()) {
      otherInputEl.focus();
    }
  }

  function serializeTeaState(teaState, otherInputEl) {
    const items = [];
    const temps = new Set();
    let totalB = 0;

    teaState.selectedDrinks.forEach((key) => {
      if (key === '無') {
        items.push('無');
        return;
      }
      const displayName = key === '其他' ? otherInputEl.value.trim() : key;
      if (!displayName) return;
      const meta = teaState.drinkMeta[key] || { qty: 1, temp: defaultTempForDrink(displayName) };
      const qty = Number(meta.qty || 1);
      const temp = meta.temp || '常溫';
      totalB = Math.round((totalB + qty) * 100) / 100;
      temps.add(temp);
      items.push(`${displayName}(${temp}) ${formatQtyNumber(qty)}B`);
    });

    const snackCount = Math.max(0, parseInt(teaState.snackCount, 10) || 0);
    const hasDrinks = totalB > 0;
    const hasData = hasDrinks || snackCount > 0;
    const drinkDetails = items.join('、');

    // 用於用餐回報總表顯示的簡明摘要
    const summaryParts = [];
    if (drinkDetails) summaryParts.push(drinkDetails);
    if (snackCount > 0) summaryParts.push(`點心 ${snackCount}份`);
    if (hasData && teaState.pickupTime) summaryParts.push(`[${teaState.pickupTime}]`);

    return {
      hasData,
      pickupTime: teaState.pickupTime || '',
      drinkDetails,
      temperature: Array.from(temps).join('、'),
      totalB,
      snackCount,
      combinedSummary: summaryParts.join('｜')
    };
  }

  function parseTeaDetailsIntoState(teaState, rawDrinkStr, fallbackTemp, otherInputEl) {
    teaState.selectedDrinks = new Set();
    teaState.drinkMeta = {};
    otherInputEl.value = '';

    const raw = String(rawDrinkStr || '').trim();
    if (!raw) return;

    // 拆解「｜[早齋後]」或「點心 X份」等來自用餐回報的合併字串
    const segs = raw.split('｜').map((s) => s.trim()).filter(Boolean);
    let drinkPart = '';
    segs.forEach((seg) => {
      const mPickup = seg.match(/^\[(早齋後|午齋後)\]$/);
      if (mPickup) {
        teaState.pickupTime = mPickup[1];
        return;
      }
      const mSnack = seg.match(/^點心\s*(\d+)\s*份?$/);
      if (mSnack) {
        teaState.snackCount = Number(mSnack[1]) || 0;
        return;
      }
      drinkPart = drinkPart ? `${drinkPart}、${seg}` : seg;
    });

    const stdDrinks = (state.lists['飲料需求'] || []).filter((x) => x !== '其他');
    const tokens = drinkPart
      .split(/[、,，;；]+/)
      .map((s) => s.trim())
      .filter(Boolean);

    const customNames = [];
    let customMeta = { qty: 1, temp: fallbackTemp || '常溫' };

    tokens.forEach((tok) => {
      if (tok === '無') {
        teaState.selectedDrinks.add('無');
        return;
      }
      let name = tok;
      let qty = 1;
      let temp = fallbackTemp || '';

      const mQty = name.match(/^(.+?)\s*(\d+(?:\.\d+)?)\s*[Bb]$/);
      if (mQty) {
        name = mQty[1].trim();
        qty = Number(mQty[2]) || 1;
      }
      const mTemp = name.match(/^(.+?)\s*[（(]([^)）]+)[)）]$/);
      if (mTemp) {
        name = mTemp[1].trim();
        const tRaw = mTemp[2].trim();
        temp = tRaw.includes('冰') || tRaw.includes('冷') ? '冰' : tRaw.includes('熱') ? '熱' : '常溫';
      }
      if (!temp) temp = defaultTempForDrink(name);

      if (stdDrinks.includes(name)) {
        teaState.selectedDrinks.add(name);
        teaState.drinkMeta[name] = { qty, temp };
      } else {
        customNames.push(name.replace(/^其他[：:]\s*/, ''));
        customMeta = { qty, temp };
      }
    });

    if (customNames.length > 0) {
      teaState.selectedDrinks.add('其他');
      otherInputEl.value = customNames.join('、');
      teaState.drinkMeta['其他'] = customMeta;
    }
  }

  function renderDrinkQtyRows({ teaState, container, otherInputEl, isLocked, onRerender }) {
    const activeDrinks = Array.from(teaState.selectedDrinks).filter((d) => d !== '無');
    if (activeDrinks.length === 0) {
      const msg = teaState.selectedDrinks.has('無')
        ? '已選擇「無」飲料需求，無需填寫數量。'
        : '尚未選擇飲料（可選填，或直接填寫下方點心份數）';
      container.innerHTML = `<div class="drink-qty-empty">${msg}</div>`;
      return;
    }

    container.innerHTML = '';
    activeDrinks.forEach((key) => {
      if (!teaState.drinkMeta[key]) {
        teaState.drinkMeta[key] = { qty: 1, temp: defaultTempForDrink(key) };
      }
      const meta = teaState.drinkMeta[key];
      const label = key === '其他' ? (otherInputEl.value.trim() || '其他飲料') : key;

      const row = document.createElement('div');
      row.className = 'drink-qty-row';

      const nameEl = document.createElement('div');
      nameEl.className = 'drink-qty-name';
      nameEl.textContent = label;

      // 溫度切換：冷(冰) / 常溫 / 熱
      const tempGroup = document.createElement('div');
      tempGroup.className = 'drink-temp-group';
      TEMP_CHOICES.forEach((tc) => {
        const tBtn = document.createElement('button');
        tBtn.type = 'button';
        tBtn.className = `temp-btn ${meta.temp === tc.key ? tc.activeClass : ''}`;
        tBtn.textContent = tc.label;
        tBtn.disabled = isLocked;
        tBtn.addEventListener('click', () => {
          meta.temp = tc.key;
          onRerender();
        });
        tempGroup.appendChild(tBtn);
      });

      const controls = document.createElement('div');
      controls.className = 'drink-qty-controls';

      const stepper = document.createElement('div');
      stepper.className = 'qty-stepper';

      const minusBtn = document.createElement('button');
      minusBtn.type = 'button';
      minusBtn.className = 'qty-btn';
      minusBtn.textContent = '−';
      minusBtn.disabled = isLocked;
      minusBtn.addEventListener('click', () => {
        meta.qty = Math.max(0.5, Math.round(((meta.qty || 1) - 0.5) * 10) / 10);
        onRerender();
      });

      const qtyInput = document.createElement('input');
      qtyInput.type = 'number';
      qtyInput.className = 'qty-input';
      qtyInput.step = '0.5';
      qtyInput.min = '0.5';
      qtyInput.value = formatQtyNumber(meta.qty);
      qtyInput.disabled = isLocked;
      qtyInput.addEventListener('change', () => {
        const parsed = parseFloat(qtyInput.value);
        meta.qty = !isNaN(parsed) && parsed > 0 ? parsed : 1;
        qtyInput.value = formatQtyNumber(meta.qty);
      });

      const unitSpan = document.createElement('span');
      unitSpan.className = 'qty-unit';
      unitSpan.textContent = 'B';

      const plusBtn = document.createElement('button');
      plusBtn.type = 'button';
      plusBtn.className = 'qty-btn';
      plusBtn.textContent = '＋';
      plusBtn.disabled = isLocked;
      plusBtn.addEventListener('click', () => {
        meta.qty = Math.round(((meta.qty || 1) + 0.5) * 10) / 10;
        onRerender();
      });

      stepper.append(minusBtn, qtyInput, unitSpan, plusBtn);
      controls.appendChild(stepper);

      [0.5, 1, 1.5, 2].forEach((preset) => {
        const pBtn = document.createElement('button');
        pBtn.type = 'button';
        pBtn.className = 'chip-mini';
        pBtn.textContent = `${preset}B`;
        pBtn.disabled = isLocked;
        pBtn.addEventListener('click', () => {
          meta.qty = preset;
          onRerender();
        });
        controls.appendChild(pBtn);
      });

      const rmBtn = document.createElement('button');
      rmBtn.type = 'button';
      rmBtn.className = 'icon-btn del';
      rmBtn.textContent = '移除';
      rmBtn.disabled = isLocked;
      rmBtn.addEventListener('click', () => {
        teaState.selectedDrinks.delete(key);
        delete teaState.drinkMeta[key];
        onRerender();
      });
      controls.appendChild(rmBtn);

      row.append(nameEl, tempGroup, controls);
      container.appendChild(row);
    });
  }

  // ==================== Tab 1 表單選項渲染 ====================
  function syncOtherInputsVisibility() {
    els.identityOtherWrap.classList.toggle('hidden', els.inputIdentity.value.trim() !== '其他');
    els.portionOtherWrap.classList.toggle('hidden', state.selectedPortion !== '其他');
    els.locationOtherWrap.classList.toggle('hidden', state.selectedLocation !== '其他');
    els.needsOtherWrap.classList.toggle('hidden', !state.selectedNeeds.has('其他'));
    els.drinkOtherWrap.classList.toggle('hidden', !state.step3Tea.selectedDrinks.has('其他'));
  }

  function resolveIdentityValue() {
    const raw = els.inputIdentity.value.trim();
    return raw === '其他' ? els.inputIdentityOther.value.trim() : raw;
  }

  function resolvePortionValue() {
    if (state.selectedPortion === '其他') {
      return normalizePortionStr(els.inputPortionOther.value.trim());
    }
    return normalizePortionStr(state.selectedPortion || '1');
  }

  function resolveLocationValue() {
    return state.selectedLocation === '其他' ? els.inputLocationOther.value.trim() : state.selectedLocation;
  }

  function resolveNeedsValue() {
    const list = [];
    state.selectedNeeds.forEach((item) => {
      if (item === '其他') {
        const custom = els.inputNeedsOther.value.trim();
        if (custom) list.push(custom);
      } else {
        list.push(item);
      }
    });
    return list.join('、');
  }

  function renderSingleButtonGroup(container, options, currentVal, isLocked, onChange) {
    container.innerHTML = '';
    (options || []).forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${opt === currentVal ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = isLocked;
      btn.addEventListener('click', () => {
        if (isLocked) return;
        onChange(opt);
        renderSingleButtonGroup(container, options, opt, isLocked, onChange);
      });
      container.appendChild(btn);
    });
  }

  function renderMultiButtonGroup(container, options, selectedSet, isLocked, onChange) {
    container.innerHTML = '';
    (options || []).forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${selectedSet.has(opt) ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = isLocked;
      btn.addEventListener('click', () => {
        if (isLocked) return;
        if (selectedSet.has(opt)) selectedSet.delete(opt);
        else selectedSet.add(opt);
        onChange();
        renderMultiButtonGroup(container, options, selectedSet, isLocked, onChange);
      });
      container.appendChild(btn);
    });
  }

  function renderStep3DrinkSection() {
    renderSingleButtonGroup(els.groupDrinkPickup, cfg.TEA_PICKUP_TIMES, state.step3Tea.pickupTime, state.isLocked, (val) => {
      state.step3Tea.pickupTime = val;
    });

    const drinkOpts = withOtherOption(state.lists['飲料需求']);
    els.groupDrink.innerHTML = '';
    drinkOpts.forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${state.step3Tea.selectedDrinks.has(opt) ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () =>
        toggleTeaDrink(state.step3Tea, opt, state.isLocked, renderStep3DrinkSection, els.inputDrinkOther)
      );
      els.groupDrink.appendChild(btn);
    });

    els.inputStep3Snack.value = String(state.step3Tea.snackCount || 0);
    syncOtherInputsVisibility();
    renderDrinkQtyRows({
      teaState: state.step3Tea,
      container: els.drinkQtyList,
      otherInputEl: els.inputDrinkOther,
      isLocked: state.isLocked,
      onRerender: renderStep3DrinkSection
    });
  }

  function renderAllOptionGroups() {
    const lists = state.lists;
    const portionOpts = getNormalizedPortionOptions();
    const locationOpts = withOtherOption(lists['送餐地點']);
    const needsOpts = withOtherOption(lists['用餐需求']);

    renderSingleButtonGroup(els.groupMealType, lists['餐別'], state.selectedMealType, state.isLocked, (val) => {
      state.selectedMealType = val;
      if (!state.forceNewBatch && state.lookupMatches.length > 0) {
        const matched = state.lookupMatches.find((r) => r.mealType === val);
        if (matched) applyRecordToForm(matched);
      }
    });

    renderSingleButtonGroup(els.groupPortion, portionOpts, state.selectedPortion, state.isLocked, (val) => {
      state.selectedPortion = val;
      syncOtherInputsVisibility();
      if (val === '其他') els.inputPortionOther.focus();
    });

    renderSingleButtonGroup(els.groupLocation, locationOpts, state.selectedLocation, state.isLocked, (val) => {
      state.selectedLocation = val;
      syncOtherInputsVisibility();
      if (val === '其他') els.inputLocationOther.focus();
    });

    renderMultiButtonGroup(els.groupNeeds, needsOpts, state.selectedNeeds, state.isLocked, () => {
      syncOtherInputsVisibility();
      if (state.selectedNeeds.has('其他') && !els.inputNeedsOther.value.trim()) {
        els.inputNeedsOther.focus();
      }
    });

    renderStep3DrinkSection();

    const utensilOpts =
      lists['餐具需求'] && lists['餐具需求'].length > 0
        ? lists['餐具需求']
        : cfg.DEFAULT_LISTS['餐具需求'];
    els.utensilQuickChips.innerHTML = '';
    utensilOpts.forEach((opt) => {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'chip-mini';
      chip.textContent = `＋ ${opt}`;
      chip.disabled = state.isLocked;
      chip.addEventListener('click', () => {
        const mealCnt = parser.parseNames(els.inputMealNames.value).length;
        const textToInsert = opt.includes('免洗') && mealCnt > 0 ? `${opt}×${mealCnt}` : opt;
        const cur = els.inputUtensils.value.trim();
        if (!cur) els.inputUtensils.value = textToInsert;
        else if (!cur.includes(opt)) els.inputUtensils.value = `${cur}、${textToInsert}`;
      });
      els.utensilQuickChips.appendChild(chip);
    });
  }

  // ==================== 姓名即時解析預覽 ====================
  function updateNamePreviews() {
    const mealNames = parser.parseNames(els.inputMealNames.value);
    const noMealNames = parser.parseNames(els.inputNoMealNames.value);

    els.mealCountBadge.textContent = `已辨識 ${mealNames.length} 人`;
    els.noMealCountBadge.textContent = `已辨識 ${noMealNames.length} 人`;

    renderPreviewTags(els.mealParsedPreview, mealNames);
    renderPreviewTags(els.noMealParsedPreview, noMealNames);

    state.skipMealStep = mealNames.length === 0 && noMealNames.length > 0;
    els.stepIndicator2.classList.toggle('skipped', state.skipMealStep);

    if (mealNames.length > 0) {
      els.btnStep1Next.textContent = `下一步：用餐填寫（用餐 ${mealNames.length} 人${noMealNames.length > 0 ? ` / 不用餐 ${noMealNames.length} 人` : ''}）→`;
    } else if (noMealNames.length > 0) {
      els.btnStep1Next.textContent = `無人用餐，跳至步驟 3 茶水點心（不用餐 ${noMealNames.length} 人）→`;
    } else {
      els.btnStep1Next.textContent = '下一步 →';
    }
  }

  function renderPreviewTags(container, names) {
    if (!names.length) {
      container.innerHTML = '';
      return;
    }
    const maxShow = 12;
    const shown = names.slice(0, maxShow);
    let html = shown.map((n, i) => `<span class="name-tag">${i + 1}. ${escapeHtml(n)}</span>`).join('');
    if (names.length > maxShow) {
      html += `<span class="name-tag more-tag">...另有 ${names.length - maxShow} 人</span>`;
    }
    container.innerHTML = html;
  }

  // ==================== Tab 1 申請人連動與既有紀錄查詢 ====================
  function handleApplicantChanged(applicantName, isTyping, clearGroup = false) {
    const clean = (applicantName || '').trim();
    const groups = state.applicantGroups[clean] || [];

    if (clearGroup) {
      els.inputGroup.value = '';
      state.lookupMatches = [];
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      els.lookupBox.classList.add('hidden');
    }

    if (groups.length > 0) {
      els.groupHint.textContent = `此申請人負責 ${groups.length} 個組別：${groups.join('、')}（請點選或自行輸入）`;
      if (!isTyping && clean) localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, clean);
    } else if (clean) {
      els.groupHint.textContent = '非「申請人清單」人員，請選擇或自行輸入組別名稱';
    } else {
      els.groupHint.textContent = '選擇申請人後將自動列出負責組別';
    }
    scheduleLookup();
  }

  function getGroupOptionsForApplicant(applicantVal) {
    const app = (applicantVal || '').trim();
    const assigned = state.applicantGroups[app] || [];
    return assigned.length > 0 ? assigned : state.allGroups;
  }

  function scheduleLookup() {
    clearTimeout(lookupTimer);
    lookupTimer = setTimeout(() => performLookup(), 260);
  }

  async function performLookup(preferredRecordId = '') {
    const applicant = els.inputApplicant.value.trim();
    const group = els.inputGroup.value.trim();
    const dateVal = els.inputDate.value;

    if (!applicant || !group || !dateVal) {
      state.lookupMatches = [];
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      els.lookupBox.classList.add('hidden');
      return;
    }

    try {
      const res = await api.lookupRecords(applicant, group, dateVal);
      state.lookupMatches = res.records || [];
      state.forceNewBatch = false;

      if (state.lookupMatches.length > 0) {
        let target = null;
        if (preferredRecordId) target = state.lookupMatches.find((r) => r.id === preferredRecordId);
        if (!target && state.selectedMealType) target = state.lookupMatches.find((r) => r.mealType === state.selectedMealType);
        if (!target) target = state.lookupMatches[0];
        applyRecordToForm(target);
      } else {
        state.editingRecordId = '';
        state.editingUpdatedAt = '';
      }
      renderLookupBox();
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`查詢既有紀錄失敗：${err.message}`, 'error');
    }
  }

  function applyRecordToForm(rec) {
    state.editingRecordId = rec.id || '';
    state.editingUpdatedAt = rec.updatedAt || '';
    state.forceNewBatch = false;

    els.inputMealNames.value = rec.mealNames || '';
    els.inputNoMealNames.value = rec.noMealNames || '';

    const idStd = (state.lists['身份'] || []).filter((x) => x !== '其他');
    const recId = String(rec.identity || '').trim();
    if (recId && !idStd.includes(recId)) {
      els.inputIdentity.value = '其他';
      els.inputIdentityOther.value = recId.replace(/^其他[：:]\s*/, '');
    } else {
      els.inputIdentity.value = recId;
      els.inputIdentityOther.value = '';
    }

    const hasMeal = Number(rec.mealCount || 0) > 0;
    state.selectedMealType = hasMeal && rec.mealType !== '不用餐' ? (rec.mealType || '') : '';

    // 餐量正規化（純數字，非標準值歸入其他數字框）
    const stdPortions = getNormalizedPortionOptions().filter((x) => x !== '其他');
    const normP = hasMeal ? normalizePortionStr(rec.portion || '1') : '1';
    if (hasMeal && !stdPortions.includes(normP)) {
      state.selectedPortion = '其他';
      els.inputPortionOther.value = normP;
    } else {
      state.selectedPortion = normP;
      els.inputPortionOther.value = '';
    }

    const locStd = (state.lists['送餐地點'] || []).filter((x) => x !== '其他');
    const recLoc = String(rec.location || '').trim();
    if (hasMeal && recLoc && !locStd.includes(recLoc)) {
      state.selectedLocation = '其他';
      els.inputLocationOther.value = recLoc.replace(/^其他[：:]\s*/, '');
    } else {
      state.selectedLocation = recLoc || '義工教室';
      els.inputLocationOther.value = '';
    }

    const needsStd = (state.lists['用餐需求'] || []).filter((x) => x !== '其他');
    const rawNeeds = String(rec.needs || '')
      .split(/[、,，;；]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    state.selectedNeeds = new Set();
    const customNeeds = [];
    rawNeeds.forEach((tok) => {
      if (needsStd.includes(tok)) state.selectedNeeds.add(tok);
      else customNeeds.push(tok.replace(/^其他[：:]\s*/, ''));
    });
    if (customNeeds.length > 0) {
      state.selectedNeeds.add('其他');
      els.inputNeedsOther.value = customNeeds.join('、');
    } else {
      els.inputNeedsOther.value = '';
    }

    state.step3Tea.pickupTime = '';
    state.step3Tea.snackCount = 0;
    parseTeaDetailsIntoState(state.step3Tea, rec.drink || '', '', els.inputDrinkOther);

    els.inputUtensils.value = rec.utensils || '';
    els.inputNotes.value = rec.notes || '';
    els.inputNotesStep3.value = rec.notes || '';

    renderAllOptionGroups();
    updateNamePreviews();
    renderLookupBox();
  }

  /**
   * 儲存後或重置時清空回報表單（僅保留申請人沿用瀏覽器紀錄與目前日期）
   */
  function resetMealFormKeepApplicant(clearGroupAlso = true) {
    if (clearGroupAlso) {
      els.inputGroup.value = '';
      state.lookupMatches = [];
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      els.lookupBox.classList.add('hidden');
    }

    els.inputMealNames.value = '';
    els.inputNoMealNames.value = '';
    els.inputIdentity.value = '義工';
    els.inputIdentityOther.value = '';
    state.selectedMealType = '午齋';
    state.selectedPortion = '1';
    els.inputPortionOther.value = '';
    state.selectedLocation = '義工教室';
    els.inputLocationOther.value = '';
    state.selectedNeeds.clear();
    els.inputNeedsOther.value = '';

    state.step3Tea.pickupTime = '';
    state.step3Tea.selectedDrinks.clear();
    state.step3Tea.drinkMeta = {};
    state.step3Tea.snackCount = 0;
    els.inputDrinkOther.value = '';
    els.inputStep3Snack.value = '0';

    els.inputUtensils.value = '';
    els.inputNotes.value = '';
    els.inputNotesStep3.value = '';

    state.confirmMealNames = [];
    state.confirmNoMealNames = [];
    renderAllOptionGroups();
    updateNamePreviews();
  }

  function renderLookupBox() {
    const applicant = els.inputApplicant.value.trim();
    const group = els.inputGroup.value.trim();
    const dateVal = els.inputDate.value;
    if (!applicant || !group || !dateVal) {
      els.lookupBox.classList.add('hidden');
      return;
    }

    els.lookupBox.classList.remove('hidden');

    if (state.lookupMatches.length === 0) {
      els.lookupBox.classList.add('empty-lookup');
      els.lookupStatusBadge.textContent = '尚無既有回報';
      els.lookupTimestampText.textContent = '儲存後將建立新回報紀錄';
      els.lookupActions.classList.add('hidden');
      els.existingRecordPills.innerHTML = '';
      return;
    }

    els.lookupBox.classList.remove('empty-lookup');
    els.lookupActions.classList.remove('hidden');

    if (state.forceNewBatch || !state.editingRecordId) {
      els.lookupStatusBadge.textContent = `同日已有 ${state.lookupMatches.length} 筆｜正在新增另一筆`;
      const latestTs = state.lookupMatches[state.lookupMatches.length - 1].updatedAt || '--';
      els.lookupTimestampText.textContent = `同日最近異動時間：${latestTs}`;
      els.btnDeleteCurrent.classList.add('hidden');
    } else {
      els.lookupStatusBadge.textContent = state.isLocked ? '已載入既有紀錄（唯讀）' : '已載入既有紀錄（可修改）';
      els.lookupTimestampText.textContent = `最後異動時間：${state.editingUpdatedAt || '--'}`;
      els.btnDeleteCurrent.classList.remove('hidden');
    }

    els.existingRecordPills.innerHTML = '';
    state.lookupMatches.forEach((rec) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      const isActive = !state.forceNewBatch && rec.id === state.editingRecordId;
      btn.className = `record-pill ${isActive ? 'active' : ''}`;
      const desc =
        Number(rec.mealCount || 0) > 0
          ? `${rec.mealType} · ${normalizePortionStr(rec.portion)}×${rec.mealCount}人 · ${rec.location || '未選地點'}`
          : `不用餐 ${rec.noMealCount}人${rec.drink ? ` · 茶水:${rec.drink}` : ''}`;
      btn.textContent = `${desc} (${rec.updatedAt || ''})`;
      btn.addEventListener('click', () => applyRecordToForm(rec));
      els.existingRecordPills.appendChild(btn);
    });
  }

  // ==================== 四步驟切換與驗證 ====================
  function goToStep(step) {
    state.currentStep = step;

    els.reportStep1.classList.toggle('hidden', step !== 1);
    els.reportStep2.classList.toggle('hidden', step !== 2);
    els.reportStep3.classList.toggle('hidden', step !== 3);
    els.reportStep4.classList.toggle('hidden', step !== 4);

    const indicators = [els.stepIndicator1, els.stepIndicator2, els.stepIndicator3, els.stepIndicator4];
    indicators.forEach((ind, idx) => {
      const sNum = idx + 1;
      ind.classList.toggle('active', sNum === step);
      ind.classList.toggle('done', sNum < step && !(sNum === 2 && state.skipMealStep));
      ind.classList.toggle('skipped', sNum === 2 && state.skipMealStep);
    });

    if (step === 2) {
      const cnt = parser.parseNames(els.inputMealNames.value).length;
      els.step2MealCountHint.textContent = `本次用餐人數：${cnt} 人`;
    }

    if (step === 3) {
      els.step3NoMealBanner.classList.toggle('hidden', !state.skipMealStep);
      els.step3NotesWrap.classList.toggle('hidden', !state.skipMealStep);
      els.inputNotesStep3.value = els.inputNotes.value;
      els.btnStep3Back.textContent = state.skipMealStep ? '← 上一步：基本與名單' : '← 上一步：用餐填寫';
      renderStep3DrinkSection();
    }

    if (step === 4) {
      state.confirmMealNames = parser.parseNames(els.inputMealNames.value);
      state.confirmNoMealNames = parser.parseNames(els.inputNoMealNames.value);
      renderConfirmStep();
    }

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function validateStep1() {
    if (!els.inputApplicant.value.trim()) {
      showToast('請選擇或輸入「申請人」', 'warn');
      return false;
    }
    if (!els.inputGroup.value.trim()) {
      showToast('請選擇或輸入「組別」', 'warn');
      return false;
    }
    if (!els.inputDate.value) {
      showToast('請選擇「日期」', 'warn');
      return false;
    }
    if (els.inputIdentity.value.trim() === '其他' && !els.inputIdentityOther.value.trim()) {
      els.inputIdentityOther.focus();
      showToast('選擇「身份：其他」時，請填寫其他身份內容（必填）', 'warn');
      return false;
    }

    const mealNames = parser.parseNames(els.inputMealNames.value);
    const noMealNames = parser.parseNames(els.inputNoMealNames.value);
    if (mealNames.length === 0 && noMealNames.length === 0) {
      showToast('請至少填寫「用餐姓名」或「不用餐姓名」', 'warn');
      return false;
    }

    state.skipMealStep = mealNames.length === 0;
    return true;
  }

  function validateStep2() {
    if (state.skipMealStep) return true;
    if (!state.selectedMealType) {
      showToast('請選擇「餐別」', 'warn');
      return false;
    }
    if (!state.selectedPortion) {
      showToast('請選擇「餐量規格」', 'warn');
      return false;
    }
    if (state.selectedPortion === '其他') {
      const pNum = Number(els.inputPortionOther.value.trim());
      if (!els.inputPortionOther.value.trim() || isNaN(pNum) || pNum <= 0) {
        els.inputPortionOther.focus();
        showToast('選擇「餐量：其他」時，請輸入大於 0 的數字（必填）', 'warn');
        return false;
      }
    }
    if (!state.selectedLocation) {
      showToast('請選擇「送餐地點」', 'warn');
      return false;
    }
    if (state.selectedLocation === '其他' && !els.inputLocationOther.value.trim()) {
      els.inputLocationOther.focus();
      showToast('選擇「送餐地點：其他」時，請填寫送餐地點（必填）', 'warn');
      return false;
    }
    if (state.selectedNeeds.has('其他') && !els.inputNeedsOther.value.trim()) {
      els.inputNeedsOther.focus();
      showToast('選擇「用餐需求：其他」時，請填寫其他用餐需求（必填）', 'warn');
      return false;
    }
    return true;
  }

  function validateStep3() {
    if (state.step3Tea.selectedDrinks.has('其他') && !els.inputDrinkOther.value.trim()) {
      els.inputDrinkOther.focus();
      showToast('勾選「飲料：其他」時，請填寫其他飲料名稱（必填）', 'warn');
      return false;
    }
    const teaData = serializeTeaState(state.step3Tea, els.inputDrinkOther);
    if (teaData.hasData && !state.step3Tea.pickupTime) {
      showToast('有申請茶水或點心時，請選擇「領取時間（早齋後／午齋後）」', 'warn');
      return false;
    }
    return true;
  }

  function syncConfirmNamesBackToStep1() {
    els.inputMealNames.value = parser.joinNames(state.confirmMealNames);
    els.inputNoMealNames.value = parser.joinNames(state.confirmNoMealNames);
    updateNamePreviews();
  }

  // ==================== 步驟 4：名單確認與儲存 ====================
  function renderConfirmStep() {
    els.confirmMealCount.textContent = `${state.confirmMealNames.length} 人`;
    els.confirmNoMealCount.textContent = `${state.confirmNoMealNames.length} 人`;

    const allCombined = [...state.confirmMealNames, ...state.confirmNoMealNames];
    const dups = parser.findDuplicates(allCombined);
    const dupSet = new Set(dups);

    if (dups.length > 0) {
      els.duplicateWarning.classList.remove('hidden');
      els.duplicateWarningText.textContent = `以下姓名重複出現（或同時出現在用餐與不用餐）：${dups.join('、')}，請確認是否為同名或重複貼上。`;
    } else {
      els.duplicateWarning.classList.add('hidden');
    }

    renderEditablePersonList(els.confirmMealList, state.confirmMealNames, 'meal', dupSet);
    renderEditablePersonList(els.confirmNoMealList, state.confirmNoMealNames, 'nomeal', dupSet);
    renderConfirmSummary();
  }

  function renderEditablePersonList(container, list, kind, dupSet) {
    if (list.length === 0) {
      container.innerHTML = `<div class="empty-list-msg">目前沒有人員${state.isLocked ? '' : '（可使用上方輸入框新增）'}</div>`;
      return;
    }

    container.innerHTML = '';
    list.forEach((name, idx) => {
      const row = document.createElement('div');
      row.className = `person-row ${dupSet.has(name) ? 'dup-row' : ''}`;

      const idxSpan = document.createElement('span');
      idxSpan.className = 'person-idx';
      idxSpan.textContent = `${idx + 1}`;

      const input = document.createElement('input');
      input.type = 'text';
      input.className = 'person-input';
      input.value = name;
      input.disabled = state.isLocked;
      input.addEventListener('change', () => {
        const val = input.value.trim();
        if (!val) list.splice(idx, 1);
        else list[idx] = val;
        renderConfirmStep();
      });

      const moveBtn = document.createElement('button');
      moveBtn.type = 'button';
      moveBtn.className = 'icon-btn';
      moveBtn.textContent = kind === 'meal' ? '改不用餐' : '改用餐';
      moveBtn.disabled = state.isLocked;
      moveBtn.addEventListener('click', () => {
        const [moved] = list.splice(idx, 1);
        if (kind === 'meal') state.confirmNoMealNames.push(moved);
        else state.confirmMealNames.push(moved);
        state.skipMealStep = state.confirmMealNames.length === 0;
        renderConfirmStep();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'icon-btn del';
      delBtn.textContent = '刪除';
      delBtn.disabled = state.isLocked;
      delBtn.addEventListener('click', () => {
        list.splice(idx, 1);
        state.skipMealStep = state.confirmMealNames.length === 0;
        renderConfirmStep();
      });

      row.append(idxSpan, input, moveBtn, delBtn);
      container.appendChild(row);
    });
  }

  function addPersonToConfirmList(kind) {
    if (state.isLocked) return;
    const input = kind === 'meal' ? els.addMealPersonInput : els.addNoMealPersonInput;
    const raw = input.value.trim();
    if (!raw) return;
    const parsed = parser.parseNames(raw);
    const toAdd = parsed.length > 0 ? parsed : [raw];
    if (kind === 'meal') state.confirmMealNames.push(...toAdd);
    else state.confirmNoMealNames.push(...toAdd);
    state.skipMealStep = state.confirmMealNames.length === 0;
    input.value = '';
    renderConfirmStep();
  }

  function renderConfirmSummary() {
    const slashDate = cfg.toSlashDate(els.inputDate.value);
    const wk = cfg.getChineseWeekday(els.inputDate.value);
    const isUpdate = Boolean(state.editingRecordId && !state.forceNewBatch);
    els.confirmModeBadge.textContent = state.isLocked
      ? '唯讀檢視（已鎖定）'
      : isUpdate
        ? '更新既有回報'
        : '新增回報紀錄';

    const hasMeal = state.confirmMealNames.length > 0;
    const teaInfo = serializeTeaState(state.step3Tea, els.inputDrinkOther);
    const items = [
      ['日期', `${slashDate} (${wk})`],
      ['申請人', els.inputApplicant.value.trim()],
      ['組別', els.inputGroup.value.trim()],
      ['身份', resolveIdentityValue() || '（未填）'],
      ['用餐人數', hasMeal ? `${state.confirmMealNames.length} 人` : '0 人（不用餐）'],
      ['不用餐人數', `${state.confirmNoMealNames.length} 人`],
      ['餐別', hasMeal ? state.selectedMealType || '（未選）' : '不用餐（略過）'],
      ['餐量規格', hasMeal ? `${resolvePortionValue()} × ${state.confirmMealNames.length} 份` : '—'],
      ['送餐地點', hasMeal ? resolveLocationValue() || '（未選）' : '—'],
      ['用餐需求', hasMeal ? resolveNeedsValue() || '無' : '—'],
      ['餐具需求', hasMeal ? els.inputUtensils.value.trim() || '無' : '—'],
      ['茶水點心', teaInfo.combinedSummary || '無（未填寫）'],
      ['備註', els.inputNotes.value.trim() || '無']
    ];

    els.confirmSummaryGrid.innerHTML = items
      .map(
        ([k, v]) => `
        <div class="summary-cell">
          <div class="s-key">${escapeHtml(k)}</div>
          <div class="s-val">${escapeHtml(v)}</div>
        </div>`
      )
      .join('');
  }

  async function handleSaveReport() {
    if (state.isLocked) {
      showToast(state.lockReason, 'error');
      return;
    }

    const cleanMeal = state.confirmMealNames.map((s) => s.trim()).filter(Boolean);
    const cleanNoMeal = state.confirmNoMealNames.map((s) => s.trim()).filter(Boolean);

    if (cleanMeal.length === 0 && cleanNoMeal.length === 0) {
      return showToast('用餐與不用餐名單皆為空，無法儲存', 'warn');
    }

    const hasMeal = cleanMeal.length > 0;
    if (hasMeal) {
      state.skipMealStep = false;
      if (!state.selectedMealType || !resolveLocationValue()) {
        syncConfirmNamesBackToStep1();
        goToStep(2);
        return showToast('您有新增用餐人員，請先補選「餐別」與「送餐地點」', 'warn');
      }
    }

    const teaData = serializeTeaState(state.step3Tea, els.inputDrinkOther);
    const record = {
      id: state.forceNewBatch ? '' : state.editingRecordId,
      applicant: els.inputApplicant.value.trim(),
      group: els.inputGroup.value.trim(),
      date: cfg.toSlashDate(els.inputDate.value),
      noMealNames: parser.joinNames(cleanNoMeal),
      noMealCount: cleanNoMeal.length,
      mealNames: parser.joinNames(cleanMeal),
      mealCount: cleanMeal.length,
      identity: resolveIdentityValue(),
      mealType: hasMeal ? state.selectedMealType : '不用餐',
      portion: hasMeal ? resolvePortionValue() : '',
      needs: hasMeal ? resolveNeedsValue() : '',
      location: hasMeal ? resolveLocationValue() : '',
      drink: teaData.combinedSummary,
      utensils: hasMeal ? els.inputUtensils.value.trim() : '',
      notes: els.inputNotes.value.trim()
    };

    const teaSyncPayload = {
      hasData: teaData.hasData,
      pickupTime: teaData.pickupTime,
      drinkDetails: teaData.drinkDetails,
      temperature: teaData.temperature,
      totalB: teaData.totalB,
      snackCount: teaData.snackCount,
      notes: record.notes
    };

    setLoading(true, api.isCloudMode() ? '正在儲存至後台...' : '正在儲存至本機暫存...');
    try {
      const res = await api.saveRecord(record, state.forceNewBatch, teaSyncPayload);
      localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, record.applicant);
      state.queryContext.dirty = true;

      // 儲存成功後清空回報欄位（僅保留申請人與日期），返回步驟 1 並跳出成功視窗
      resetMealFormKeepApplicant(true);
      if (state.queryContext.active) {
        state.queryContext.label = '已完成更新，可直接填寫下一筆或點左側返回查詢列表';
        updateBackToQueryBar();
      }
      goToStep(1);

      const metaLines = [
        `日期：${record.date}　｜　組別：${record.group}`,
        `用餐：${record.mealCount} 人（${record.mealType}${record.portion ? ` · 餐量 ${record.portion}` : ''}）　｜　不用餐：${record.noMealCount} 人`,
        teaData.hasData ? `茶水點心（已同步至後台「茶水申請」）：${teaData.combinedSummary}` : '',
        `最後異動時間：${res.updatedAt}`
      ].filter(Boolean);

      showSaveSuccessModal({
        title: res.savedLocally ? '已暫存於本機！' : '已儲存成功！',
        message: res.savedLocally
          ? '目前為本機暫存模式，表單欄位已清空（保留申請人），可繼續輸入下一筆。'
          : '資料已寫入後台，表單欄位已清空（僅保留申請人），您可以直接繼續輸入下一筆！',
        metaLines
      });
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`儲存失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  async function handleDeleteCurrent() {
    if (state.isLocked) {
      showToast(state.lockReason, 'error');
      return;
    }
    if (!state.editingRecordId) return;
    const ok = window.confirm(
      `確定要刪除這筆回報紀錄嗎？\n日期：${cfg.toSlashDate(els.inputDate.value)}\n組別：${els.inputGroup.value}\n餐別：${state.selectedMealType || '不用餐'}`
    );
    if (!ok) return;

    setLoading(true, '正在刪除紀錄...');
    try {
      await api.deleteRecord(state.editingRecordId, els.inputDate.value);
      state.queryContext.dirty = true;
      resetMealFormKeepApplicant(false);
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      await performLookup();
      showToast('已刪除該筆回報紀錄', 'success');
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`刪除失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== Tab 2: 獨立茶水點心申請頁邏輯 ====================
  function renderTeaPageControls() {
    const tp = state.teaPage;
    renderSingleButtonGroup(els.teaGroupPickup, cfg.TEA_PICKUP_TIMES, tp.pickupTime, tp.isLocked, (val) => {
      tp.pickupTime = val;
      if (!tp.forceNewBatch && tp.lookupMatches.length > 0) {
        const m = tp.lookupMatches.find((r) => r.pickupTime === val);
        if (m) applyTeaRecordToForm(m);
      }
    });

    const drinkOpts = withOtherOption(state.lists['飲料需求']);
    els.teaGroupDrink.innerHTML = '';
    drinkOpts.forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${tp.selectedDrinks.has(opt) ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = tp.isLocked;
      btn.addEventListener('click', () =>
        toggleTeaDrink(tp, opt, tp.isLocked, renderTeaPageControls, els.inputTeaDrinkOther)
      );
      els.teaGroupDrink.appendChild(btn);
    });

    els.teaDrinkOtherWrap.classList.toggle('hidden', !tp.selectedDrinks.has('其他'));
    els.inputTeaSnack.value = String(tp.snackCount || 0);

    renderDrinkQtyRows({
      teaState: tp,
      container: els.teaDrinkQtyList,
      otherInputEl: els.inputTeaDrinkOther,
      isLocked: tp.isLocked,
      onRerender: renderTeaPageControls
    });
  }

  function handleTeaApplicantChanged(applicantName, isTyping, clearGroup = false) {
    const clean = (applicantName || '').trim();
    const groups = state.applicantGroups[clean] || [];

    if (clearGroup) {
      els.teaGroup.value = '';
      state.teaPage.lookupMatches = [];
      state.teaPage.editingId = '';
      state.teaPage.editingUpdatedAt = '';
      state.teaPage.forceNewBatch = false;
      els.teaLookupBox.classList.add('hidden');
    }

    if (groups.length > 0) {
      els.teaGroupHint.textContent = `此申請人負責 ${groups.length} 個組別：${groups.join('、')}（請點選或自行輸入）`;
      if (!isTyping && clean) localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, clean);
    } else if (clean) {
      els.teaGroupHint.textContent = '非「申請人清單」人員，請選擇或自行輸入單位名稱';
    } else {
      els.teaGroupHint.textContent = '選擇申請人後將列出負責組別';
    }
    scheduleTeaLookup();
  }

  function scheduleTeaLookup() {
    clearTimeout(teaLookupTimer);
    teaLookupTimer = setTimeout(() => performTeaLookup(), 260);
  }

  async function performTeaLookup(preferredId = '') {
    const applicant = els.teaApplicant.value.trim();
    const group = els.teaGroup.value.trim();
    const dateVal = els.teaDate.value;

    if (!applicant || !group || !dateVal) {
      state.teaPage.lookupMatches = [];
      state.teaPage.editingId = '';
      state.teaPage.editingUpdatedAt = '';
      state.teaPage.forceNewBatch = false;
      els.teaLookupBox.classList.add('hidden');
      return;
    }

    try {
      const res = await api.lookupTeaRecords(applicant, group, dateVal);
      state.teaPage.lookupMatches = res.records || [];
      state.teaPage.forceNewBatch = false;
      if (state.teaPage.lookupMatches.length > 0) {
        let target = null;
        if (preferredId) target = state.teaPage.lookupMatches.find((r) => r.id === preferredId);
        if (!target && state.teaPage.pickupTime) target = state.teaPage.lookupMatches.find((r) => r.pickupTime === state.teaPage.pickupTime);
        if (!target) target = state.teaPage.lookupMatches[0];
        applyTeaRecordToForm(target);
      } else {
        state.teaPage.editingId = '';
        state.teaPage.editingUpdatedAt = '';
      }
      renderTeaLookupBox();
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`查詢茶水申請失敗：${err.message}`, 'error');
    }
  }

  function applyTeaRecordToForm(rec) {
    const tp = state.teaPage;
    tp.editingId = rec.id || '';
    tp.editingUpdatedAt = rec.updatedAt || '';
    tp.forceNewBatch = false;
    tp.pickupTime = rec.pickupTime || '';
    tp.snackCount = Number(rec.snackCount || 0);
    parseTeaDetailsIntoState(tp, rec.drinkDetails || '', rec.temperature || '', els.inputTeaDrinkOther);
    els.inputTeaNotes.value = rec.notes || '';
    renderTeaPageControls();
    renderTeaLookupBox();
  }

  function resetTeaFormKeepApplicant(clearGroupAlso = true) {
    const tp = state.teaPage;
    if (clearGroupAlso) {
      els.teaGroup.value = '';
      tp.lookupMatches = [];
      tp.editingId = '';
      tp.editingUpdatedAt = '';
      tp.forceNewBatch = false;
      els.teaLookupBox.classList.add('hidden');
    }
    tp.pickupTime = '';
    tp.selectedDrinks.clear();
    tp.drinkMeta = {};
    tp.snackCount = 0;
    els.inputTeaDrinkOther.value = '';
    els.inputTeaSnack.value = '0';
    els.inputTeaNotes.value = '';
    renderTeaPageControls();
  }

  function renderTeaLookupBox() {
    const tp = state.teaPage;
    if (!els.teaApplicant.value.trim() || !els.teaGroup.value.trim() || !els.teaDate.value) {
      els.teaLookupBox.classList.add('hidden');
      return;
    }
    els.teaLookupBox.classList.remove('hidden');

    if (tp.lookupMatches.length === 0) {
      els.teaLookupBox.classList.add('empty-lookup');
      els.teaLookupStatusBadge.textContent = '尚無既有茶水申請';
      els.teaLookupTimestampText.textContent = '儲存後將寫入「茶水申請」工作表';
      els.teaLookupActions.classList.add('hidden');
      els.teaExistingRecordPills.innerHTML = '';
      return;
    }

    els.teaLookupBox.classList.remove('empty-lookup');
    els.teaLookupActions.classList.remove('hidden');

    if (tp.forceNewBatch || !tp.editingId) {
      els.teaLookupStatusBadge.textContent = `同日已有 ${tp.lookupMatches.length} 筆｜正在新增另一筆`;
      els.teaLookupTimestampText.textContent = `同日最近異動時間：${tp.lookupMatches[tp.lookupMatches.length - 1].updatedAt || '--'}`;
      els.btnTeaDeleteCurrent.classList.add('hidden');
    } else {
      els.teaLookupStatusBadge.textContent = tp.isLocked ? '已載入既有申請（唯讀）' : '已載入既有申請（可修改）';
      els.teaLookupTimestampText.textContent = `最後異動時間：${tp.editingUpdatedAt || '--'}`;
      els.btnTeaDeleteCurrent.classList.remove('hidden');
    }

    els.teaExistingRecordPills.innerHTML = '';
    tp.lookupMatches.forEach((rec) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      const isActive = !tp.forceNewBatch && rec.id === tp.editingId;
      btn.className = `record-pill ${isActive ? 'active' : ''}`;
      btn.textContent = `${rec.pickupTime || '未選時段'} · ${rec.drinkDetails || '無飲料'}${rec.snackCount > 0 ? ` · 點心${rec.snackCount}份` : ''} (${rec.updatedAt || ''})`;
      btn.addEventListener('click', () => applyTeaRecordToForm(rec));
      els.teaExistingRecordPills.appendChild(btn);
    });
  }

  async function handleSaveTea() {
    const tp = state.teaPage;
    if (tp.isLocked) {
      showToast(tp.lockReason, 'error');
      return;
    }
    const applicant = els.teaApplicant.value.trim();
    const group = els.teaGroup.value.trim();
    const dateVal = els.teaDate.value;

    if (!applicant) return showToast('請選擇或輸入「申請人姓名」', 'warn');
    if (!group) return showToast('請選擇或輸入「單位 / 組別」', 'warn');
    if (!dateVal) return showToast('請選擇「訂購日期」', 'warn');
    if (!tp.pickupTime) return showToast('請選擇「領取時間（早齋後／午齋後）」', 'warn');
    if (tp.selectedDrinks.has('其他') && !els.inputTeaDrinkOther.value.trim()) {
      els.inputTeaDrinkOther.focus();
      return showToast('勾選「其他飲料」時，請填寫飲料名稱（必填）', 'warn');
    }

    const serialized = serializeTeaState(tp, els.inputTeaDrinkOther);
    if (!serialized.hasData) {
      return showToast('請至少選擇一種飲料或填寫點心份數', 'warn');
    }

    const record = {
      id: tp.forceNewBatch ? '' : tp.editingId,
      applicant,
      group,
      date: cfg.toSlashDate(dateVal),
      pickupTime: serialized.pickupTime,
      drinkDetails: serialized.drinkDetails,
      temperature: serialized.temperature,
      totalB: serialized.totalB,
      snackCount: serialized.snackCount,
      notes: els.inputTeaNotes.value.trim(),
      source: '獨立申請'
    };

    setLoading(true, '正在儲存至「茶水申請」...');
    try {
      const res = await api.saveTeaRecord(record, tp.forceNewBatch);
      localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, applicant);
      state.queryContext.dirty = true;

      resetTeaFormKeepApplicant(true);
      showSaveSuccessModal({
        title: res.savedLocally ? '已暫存於本機！' : '茶水點心已儲存成功！',
        message: '申請資料已寫入後台「茶水申請」，欄位已清空（保留申請人），可繼續輸入下一筆。',
        metaLines: [
          `日期：${record.date}　｜　單位：${record.group}　｜　領取：${record.pickupTime}`,
          `飲料：${record.drinkDetails || '無'}（共 ${record.totalB}B）`,
          `點心：${record.snackCount} 份`,
          `最後異動時間：${res.updatedAt}`
        ]
      });
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`儲存茶水申請失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  async function handleDeleteTeaCurrent() {
    const tp = state.teaPage;
    if (tp.isLocked || !tp.editingId) return;
    if (!window.confirm(`確定要刪除這筆茶水點心申請嗎？\n日期：${cfg.toSlashDate(els.teaDate.value)}\n單位：${els.teaGroup.value}`)) {
      return;
    }
    setLoading(true, '正在刪除茶水申請...');
    try {
      await api.deleteTeaRecord(tp.editingId, els.teaDate.value);
      state.queryContext.dirty = true;
      resetTeaFormKeepApplicant(false);
      tp.editingId = '';
      tp.editingUpdatedAt = '';
      await performTeaLookup();
      showToast('已刪除該筆茶水點心申請', 'success');
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`刪除失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== Tab 4: 日期區間選擇器與餐點查詢 ====================
  const drDraft = {
    viewYear: 2026,
    viewMonth: 12,
    startDash: '',
    endDash: ''
  };

  function setQueryDateRange(fromDash, toDash) {
    let a = cfg.toDashDate(fromDash || cfg.getTaipeiNowParts().dateDash);
    let b = cfg.toDashDate(toDash || a);
    if (b < a) [a, b] = [b, a];
    els.queryDateFrom.value = a;
    els.queryDateTo.value = b;
    els.queryDateRangeText.textContent = `${cfg.toSlashDate(a)} ～ ${cfg.toSlashDate(b)}`;
  }

  function openDateRangePopover() {
    const curFrom = els.queryDateFrom.value || cfg.getTaipeiNowParts().dateDash;
    const curTo = els.queryDateTo.value || curFrom;
    drDraft.startDash = curFrom;
    drDraft.endDash = curTo;
    const parts = curFrom.split('-').map(Number);
    drDraft.viewYear = parts[0] || 2026;
    drDraft.viewMonth = parts[1] || 1;
    renderDateRangeCalendar();
    els.dateRangePopover.classList.remove('hidden');
    els.queryDateRangeBtn.setAttribute('aria-expanded', 'true');
  }

  function closeDateRangePopover() {
    els.dateRangePopover.classList.add('hidden');
    els.queryDateRangeBtn.setAttribute('aria-expanded', 'false');
  }

  function renderDateRangeCalendar() {
    const y = drDraft.viewYear;
    const m = drDraft.viewMonth;
    els.drMonthLabel.textContent = `${y}年 ${m}月`;

    const firstDow = new Date(y, m - 1, 1).getDay();
    const daysInMonth = new Date(y, m, 0).getDate();
    const todayDash = cfg.getTaipeiNowParts().dateDash;

    els.drDaysGrid.innerHTML = '';
    for (let i = 0; i < firstDow; i++) {
      const empty = document.createElement('button');
      empty.type = 'button';
      empty.className = 'dr-day empty';
      empty.disabled = true;
      els.drDaysGrid.appendChild(empty);
    }

    for (let day = 1; day <= daysInMonth; day++) {
      const dash = `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'dr-day';
      btn.textContent = String(day);

      if (dash === todayDash) btn.classList.add('today');
      if (drDraft.startDash && dash === drDraft.startDash) btn.classList.add('range-start');
      if (drDraft.endDash && dash === drDraft.endDash) btn.classList.add('range-end');
      if (drDraft.startDash && drDraft.endDash && dash > drDraft.startDash && dash < drDraft.endDash) {
        btn.classList.add('in-range');
      }

      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (!drDraft.startDash || drDraft.endDash) {
          drDraft.startDash = dash;
          drDraft.endDash = '';
        } else if (dash < drDraft.startDash) {
          drDraft.endDash = drDraft.startDash;
          drDraft.startDash = dash;
        } else {
          drDraft.endDash = dash;
        }
        renderDateRangeCalendar();
      });

      els.drDaysGrid.appendChild(btn);
    }

    if (drDraft.startDash && drDraft.endDash) {
      els.drSelectionHint.textContent = `${cfg.toSlashDate(drDraft.startDash)} ～ ${cfg.toSlashDate(drDraft.endDash)}`;
    } else if (drDraft.startDash) {
      els.drSelectionHint.textContent = `起 ${cfg.toSlashDate(drDraft.startDash)}，請點結束日`;
    } else {
      els.drSelectionHint.textContent = '請點選開始與結束日期';
    }
  }

  function applyDateRangePreset(preset) {
    const todayDash = cfg.getTaipeiNowParts().dateDash;
    const base = new Date(`${todayDash}T12:00:00+08:00`);
    const fmt = (dt) => cfg.getTaipeiNowParts(dt).dateDash;

    let from = todayDash;
    let to = todayDash;

    if (preset === 'tomorrow') {
      base.setDate(base.getDate() + 1);
      from = fmt(base);
      to = from;
    } else if (preset === 'week') {
      const dow = base.getDay(); // 0=日..6=六
      const start = new Date(base);
      start.setDate(base.getDate() - dow);
      const end = new Date(start);
      end.setDate(start.getDate() + 6);
      from = fmt(start);
      to = fmt(end);
    } else if (preset === 'last7') {
      const start = new Date(base);
      start.setDate(base.getDate() - 6);
      from = fmt(start);
      to = todayDash;
    } else if (preset === 'month') {
      const y = base.getFullYear();
      const m = base.getMonth() + 1;
      const lastDay = new Date(y, m, 0).getDate();
      from = `${y}-${String(m).padStart(2, '0')}-01`;
      to = `${y}-${String(m).padStart(2, '0')}-${String(lastDay).padStart(2, '0')}`;
    }

    drDraft.startDash = from;
    drDraft.endDash = to;
    const parts = from.split('-').map(Number);
    drDraft.viewYear = parts[0];
    drDraft.viewMonth = parts[1];
    renderDateRangeCalendar();
  }

  async function runQuery() {
    const fromVal = els.queryDateFrom.value;
    const toVal = els.queryDateTo.value || fromVal;
    const mealType = els.queryMealType.value;

    setLoading(true, '正在查詢餐點與茶水資料...');
    try {
      const [mealRes, teaRes] = await Promise.all([
        api.queryRecords(fromVal, toVal, mealType),
        api.queryTeaRecords(fromVal, toVal)
      ]);
      state.queryRecords = mealRes.records || [];
      state.queryTeaRecords = teaRes.records || [];
      state.queryHasLoaded = true;
      renderQueryResults();
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`查詢失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  function renderQueryResults() {
    const kw = els.queryKeyword.value.trim().toLowerCase();
    const list = state.queryRecords.filter((r) => {
      if (!kw) return true;
      const hay = `${r.applicant} ${r.group} ${r.location} ${r.mealNames} ${r.noMealNames} ${r.notes} ${r.utensils} ${r.needs} ${r.drink}`.toLowerCase();
      return hay.includes(kw);
    });

    const teaList = state.queryTeaRecords.filter((t) => {
      if (!kw) return true;
      const hay = `${t.applicant} ${t.group} ${t.drinkDetails} ${t.pickupTime} ${t.notes}`.toLowerCase();
      return hay.includes(kw);
    });

    const portionMap = {};
    const locMap = {};
    let totalMeals = 0;
    let totalNoMeals = 0;
    let mealBatchCount = 0;

    list.forEach((r) => {
      const mc = Number(r.mealCount || 0);
      const nmc = Number(r.noMealCount || 0);
      totalMeals += mc;
      totalNoMeals += nmc;
      if (mc > 0) {
        mealBatchCount += 1;
        const pKey = normalizePortionStr(r.portion || '1');
        portionMap[pKey] = (portionMap[pKey] || 0) + mc;
        const loc = r.location || '未選';
        locMap[loc] = (locMap[loc] || 0) + mc;
      }
    });

    els.kpiTotalMeals.textContent = totalMeals;
    const pParts = Object.entries(portionMap)
      .sort((a, b) => Number(a[0]) - Number(b[0]))
      .map(([k, v]) => `${k}B×${v}`);
    els.kpiPortionBreakdown.textContent = pParts.length ? pParts.join('、') : '尚無用餐紀錄';

    els.kpiTotalGroups.textContent = `${mealBatchCount} / ${list.length}`;
    const locParts = Object.entries(locMap).map(([k, v]) => `${k}:${v}`);
    els.kpiLocationBreakdown.textContent = locParts.length ? locParts.slice(0, 4).join(' · ') : '--';

    els.kpiNoMealCount.textContent = totalNoMeals;

    const totalTeaB = Math.round(teaList.reduce((acc, t) => acc + Number(t.totalB || 0), 0) * 100) / 100;
    const totalSnacks = teaList.reduce((acc, t) => acc + Number(t.snackCount || 0), 0);
    els.kpiTeaSummary.textContent = `${totalTeaB} B`;
    els.kpiSnackSummary.textContent = `茶水 ${teaList.length} 筆 · 點心 ${totalSnacks} 份`;

    els.queryResultCount.textContent = `共 ${list.length} 筆餐點紀錄`;

    if (list.length === 0) {
      els.queryTableBody.innerHTML = `<tr><td colspan="11" class="empty-cell">查無符合條件的回報紀錄</td></tr>`;
      return;
    }

    const sorted = list.slice().sort((a, b) => {
      if (a.date !== b.date) return b.date.localeCompare(a.date);
      return (a.location || '').localeCompare(b.location || '');
    });

    els.queryTableBody.innerHTML = '';
    sorted.forEach((rec) => {
      const tr = document.createElement('tr');
      const extras = [rec.needs, rec.utensils, rec.drink && rec.drink !== '無' ? `茶:${rec.drink}` : '']
        .filter(Boolean)
        .join(' / ');
      const locked = cfg.checkDateLocked(rec.date).locked;

      // 欄位順序：操作 | 日期 | 申請人 | 組別 | 餐別 | 送餐地點 | 餐量×份數 | 不用餐 | 特殊餐/餐具/茶水 | 備註 | 最後異動時間
      tr.innerHTML = `
        <td class="col-action-sticky"><button type="button" class="btn btn-sm btn-outline btn-jump-rec">${locked ? '檢視' : '編輯'}</button></td>
        <td>${escapeHtml(rec.date)}</td>
        <td>${escapeHtml(rec.applicant)}</td>
        <td><strong>${escapeHtml(rec.group)}</strong></td>
        <td>${escapeHtml(rec.mealType || (rec.mealCount > 0 ? '午齋' : '不用餐'))}</td>
        <td>${escapeHtml(rec.location || '-')}</td>
        <td>${rec.mealCount > 0 ? `<span class="badge-portion">${escapeHtml(normalizePortionStr(rec.portion))} × ${rec.mealCount}</span>` : '-'}</td>
        <td>${rec.noMealCount > 0 ? `${rec.noMealCount} 人` : '-'}</td>
        <td>${escapeHtml(extras || '-')}</td>
        <td>${escapeHtml(rec.notes || '-')}</td>
        <td>${escapeHtml(rec.updatedAt || '-')}</td>
      `;

      tr.querySelector('.btn-jump-rec').addEventListener('click', async () => {
        // 若為已鎖定紀錄（檢視），改以專屬唯讀彈窗檢視明細，避免覆蓋或鎖死「入寺/用餐回報」填報畫面
        if (locked) {
          openRecordDetailModal(rec);
          return;
        }

        state.queryContext = {
          active: true,
          scrollY: window.scrollY,
          dirty: false,
          visibleCount: list.length,
          label: `目前編輯：${rec.date} · ${rec.applicant} · ${rec.group}`
        };
        updateBackToQueryBar();

        els.inputApplicant.value = rec.applicant;
        els.inputGroup.value = rec.group;
        els.inputDate.value = cfg.toDashDate(rec.date);
        handleApplicantChanged(rec.applicant, true, false);
        applyDateLockState();
        switchTab('report');
        goToStep(1);
        await performLookup(rec.id);
      });

      els.queryTableBody.appendChild(tr);
    });
  }

  // ==================== 匯出此日 Excel 報表中心（三合一） ====================
  async function openExportModal(presetDashDate, presetMealType) {
    const defaultDate =
      presetDashDate ||
      (!api.isCloudMode() ? '2026-12-19' : els.queryDateFrom.value || cfg.getTaipeiNowParts().dateDash);
    els.exportDate.value = defaultDate;
    els.exportMealType.value = presetMealType && presetMealType !== '不用餐' && presetMealType !== '全部' ? presetMealType : '午齋';
    els.exportModal.classList.remove('hidden');
    await refreshExportPreview();
  }

  function closeExportModal() {
    els.exportModal.classList.add('hidden');
  }

  async function refreshExportPreview() {
    const d = els.exportDate.value;
    const mt = els.exportMealType.value;
    if (!d) return;

    els.exportMealPreview.textContent = '統計讀取中...';
    els.exportTeaPreview.textContent = '統計讀取中...';
    els.exportRosterPreview.textContent = '統計讀取中...';

    try {
      const [mealRes, teaRes] = await Promise.all([
        api.queryRecords(d, d, mt),
        api.queryTeaRecords(d, d)
      ]);
      const mealRecords = (mealRes.records || []).filter((r) => Number(r.mealCount || 0) > 0);
      const teaRecords = teaRes.records || [];

      state.exportCache = {
        dateSlash: cfg.toSlashDate(d),
        mealType: mt,
        mealRecords,
        teaRecords
      };

      const totalMeals = mealRecords.reduce((acc, r) => acc + Number(r.mealCount || 0), 0);
      const agg = window.MealExcelExporter.aggregateRecords(mealRecords);
      const locs = Array.from(new Set(mealRecords.map((r) => r.location || '義工教室')));

      els.exportMealPreview.textContent =
        mealRecords.length > 0 ? `共 ${agg.length} 組、總計 ${totalMeals} 份（${mt}）` : `尚無 ${mt} 用餐紀錄（可匯出空白表）`;

      const totalTeaB = Math.round(teaRecords.reduce((acc, t) => acc + Number(t.totalB || 0), 0) * 100) / 100;
      const totalSnacks = teaRecords.reduce((acc, t) => acc + Number(t.snackCount || 0), 0);
      els.exportTeaPreview.textContent =
        teaRecords.length > 0 ? `共 ${teaRecords.length} 筆申請、飲料 ${totalTeaB}B、點心 ${totalSnacks} 份` : '尚無茶水點心申請（可匯出空白登記表）';

      els.exportRosterPreview.textContent =
        mealRecords.length > 0
          ? `涵蓋 ${locs.length} 個地點（${locs.join('、')}），共 ${totalMeals} 人`
          : '尚無用餐名單（可匯出空白範本）';
    } catch (err) {
      els.exportMealPreview.textContent = `讀取失敗：${err.message}`;
    }
  }

  async function runSingleExport(kind) {
    const { dateSlash, mealType, mealRecords, teaRecords } = state.exportCache;
    if (!dateSlash) return showToast('請先選擇匯出日期', 'warn');

    setLoading(true, '正在產生 Excel 報表...');
    try {
      let filename = '';
      if (kind === 'meal') {
        filename = await window.MealExcelExporter.downloadDailyMealExcel({ dateStr: dateSlash, mealType, records: mealRecords });
      } else if (kind === 'tea') {
        filename = await window.MealExcelExporter.downloadTeaSnackExcel({
          dateStr: dateSlash,
          teaRecords,
          drinkColumns: state.lists['飲料需求'] || []
        });
      } else if (kind === 'roster') {
        filename = await window.MealExcelExporter.downloadPickupRosterExcel({ dateStr: dateSlash, mealType, records: mealRecords });
      }
      showToast(`已成功下載：${filename}`, 'success');
    } catch (err) {
      showToast(`匯出失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  async function runExportAllThree() {
    const { dateSlash, mealType, mealRecords, teaRecords } = state.exportCache;
    if (!dateSlash) return showToast('請先選擇匯出日期', 'warn');

    setLoading(true, '正在一次產出 3 份 Excel 報表...');
    try {
      await window.MealExcelExporter.downloadDailyMealExcel({ dateStr: dateSlash, mealType, records: mealRecords });
      await new Promise((r) => setTimeout(r, 350));
      await window.MealExcelExporter.downloadTeaSnackExcel({
        dateStr: dateSlash,
        teaRecords,
        drinkColumns: state.lists['飲料需求'] || []
      });
      await new Promise((r) => setTimeout(r, 350));
      await window.MealExcelExporter.downloadPickupRosterExcel({ dateStr: dateSlash, mealType, records: mealRecords });
      closeExportModal();
      showToast('已成功匯出 3 份報表（配送明細、飲料點心、取餐登記表）！', 'success');
    } catch (err) {
      showToast(`匯出失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== 連線初始化與異常處理 ====================
  function updateConnectionUI(showModalOnError = false) {
    const conn = api.getConnectionState();
    if (conn.mode === 'cloud') {
      cloudModalShownForCurrentOutage = false;
      els.cloudErrorBanner.classList.add('hidden');
      els.btnDateDemo1219.classList.add('hidden');
      closeCloudErrorModal();
    } else {
      els.cloudErrorDetail.textContent = `錯誤原因：${conn.cloudError || '無法連線'}。目前資料暫存於本機瀏覽器。`;
      els.cloudErrorBanner.classList.remove('hidden');
      els.btnDateDemo1219.classList.remove('hidden');
      if (showModalOnError && !cloudModalShownForCurrentOutage) {
        cloudModalShownForCurrentOutage = true;
        showCloudErrorModal(conn.cloudError);
      }
    }
  }

  async function initDataFromSource() {
    setLoading(true, '正在載入最新清單...');
    try {
      const data = await api.fetchInit();
      updateConnectionUI(Boolean(data.fallbackFromCloud));

      state.lists = { ...cfg.DEFAULT_LISTS, ...(data.lists || {}) };
      state.applicantGroups = data.applicantGroups || {};
      state.allGroups = data.allGroups || [];

      const mealTypes = state.lists['餐別'] || cfg.DEFAULT_LISTS['餐別'];
      els.queryMealType.innerHTML =
        `<option value="全部" selected>全部餐別</option>` +
        mealTypes.map((m) => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`).join('') +
        `<option value="不用餐">不用餐</option>`;
      els.exportMealType.innerHTML = mealTypes
        .map((m) => `<option value="${escapeHtml(m)}" ${m === '午齋' ? 'selected' : ''}>${escapeHtml(m)}</option>`)
        .join('');

      renderAllOptionGroups();
      renderTeaPageControls();
      handleApplicantChanged(els.inputApplicant.value, true, false);
      handleTeaApplicantChanged(els.teaApplicant.value, true, false);
    } catch (err) {
      if (err && err.versionMismatch) return;
      updateConnectionUI(true);
      showToast(`載入清單失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  async function handleReconnect() {
    closeCloudErrorModal();
    api.resetCloudFallback();
    cloudModalShownForCurrentOutage = false;
    await initDataFromSource();
    if (api.isCloudMode()) {
      showToast('已重新連線至後台！', 'success');
    }
  }

  // ==================== 事件綁定與啟動 ====================
  function bindEvents() {
    document.addEventListener('pointerdown', (e) => {
      if (!e.target.closest('.combobox')) closeAllDesktopDropdowns();
      if (!e.target.closest('#queryDateRangeWrap')) closeDateRangePopover();
    });

    // 手機底部抽屜選擇器
    els.closePickerSheetBtn.addEventListener('click', closePickerSheet);
    els.pickerSheetModal.addEventListener('click', (e) => {
      if (e.target === els.pickerSheetModal) closePickerSheet();
    });
    els.pickerSheetSearch.addEventListener('input', () => renderPickerSheetList(els.pickerSheetSearch.value));
    els.pickerSheetSearch.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && activeSheetConfig && els.pickerSheetSearch.value.trim()) {
        e.preventDefault();
        const val = els.pickerSheetSearch.value.trim();
        const cb = activeSheetConfig.onPick;
        closePickerSheet();
        if (cb) cb(val);
      }
    });

    // 手機右上角漢堡選單
    els.mobileMenuBtn.addEventListener('click', openMobileMenu);
    els.closeMobileMenuBtn.addEventListener('click', closeMobileMenu);
    els.mobileMenuDrawer.addEventListener('click', (e) => {
      if (e.target === els.mobileMenuDrawer) closeMobileMenu();
    });

    // 唯讀檢視彈窗
    els.closeRecordDetailBtn.addEventListener('click', closeRecordDetailModal);
    els.okRecordDetailBtn.addEventListener('click', closeRecordDetailModal);
    els.recordDetailModal.addEventListener('click', (e) => {
      if (e.target === els.recordDetailModal) closeRecordDetailModal();
    });

    // 鎖定橫幅一鍵切換至明天新增資料
    const getTomorrowDash = () => {
      const today = cfg.getTaipeiNowParts().dateDash;
      const d = new Date(`${today}T12:00:00+08:00`);
      d.setDate(d.getDate() + 1);
      return cfg.getTaipeiNowParts(d).dateDash;
    };

    els.btnLockGoTomorrow.addEventListener('click', () => {
      els.inputDate.value = getTomorrowDash();
      resetMealFormKeepApplicant(true);
      applyDateLockState();
      goToStep(1);
      showToast('已切換至明天，可直接新增資料', 'info');
    });

    els.btnTeaLockGoTomorrow.addEventListener('click', () => {
      els.teaDate.value = getTomorrowDash();
      resetTeaFormKeepApplicant(true);
      applyTeaDateLockState();
      showToast('已切換至明天，可直接新增茶水申請', 'info');
    });

    // 版本過舊強制更新視窗按鈕 ＋ 監聽後台版本不符通知 ＋ 手機切回前景檢查
    els.btnForceReloadWithDraft.addEventListener('click', forceReloadToLatestVersion);
    api.onVersionMismatch((info) => {
      openVersionUpdateModal(info);
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        checkAppVersionUpdate(true);
      }
    });

    // 儲存成功＆連線異常視窗
    els.closeSaveSuccessBtn.addEventListener('click', closeSaveSuccessModal);
    els.saveSuccessModal.addEventListener('click', (e) => {
      if (e.target === els.saveSuccessModal) closeSaveSuccessModal();
    });
    els.closeCloudErrorModalBtn.addEventListener('click', closeCloudErrorModal);
    els.dismissCloudErrorModalBtn.addEventListener('click', closeCloudErrorModal);
    els.retryFromCloudErrorModalBtn.addEventListener('click', handleReconnect);
    els.btnRetryCloud.addEventListener('click', handleReconnect);

    api.onCloudFallback(() => {
      updateConnectionUI(true);
    });

    // 頁籤導覽（含桌面橫列與手機抽屜選單）
    document.querySelectorAll('.nav-tab, .mobile-nav-item').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    document.querySelectorAll('[data-jump-tab]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.jumpTab));
    });

    // 返回查詢列表
    els.btnBackToQuery.addEventListener('click', () => {
      switchTab('query', { restoreScrollY: state.queryContext.scrollY });
    });

    // 步驟指示器
    [els.stepIndicator1, els.stepIndicator2, els.stepIndicator3, els.stepIndicator4].forEach((ind) => {
      ind.addEventListener('click', () => {
        const target = Number(ind.dataset.step);
        if (target === state.currentStep) return;
        if (target === 2 && state.skipMealStep) {
          showToast('本筆無人用餐，已略過「用餐填寫」步驟', 'info');
          return;
        }
        if (state.currentStep === 4) syncConfirmNamesBackToStep1();

        if (state.isLocked || target < state.currentStep) {
          goToStep(target);
          return;
        }
        if (state.currentStep === 1 && !validateStep1()) return;
        if (target >= 3 && !state.skipMealStep && !validateStep2()) {
          goToStep(2);
          return;
        }
        if (target >= 4 && !validateStep3()) {
          goToStep(3);
          return;
        }
        goToStep(target);
      });
    });

    // Tab 1 Combobox
    setupCombobox({
      inputEl: els.inputApplicant,
      dropdownEl: els.dropdownApplicant,
      title: '選擇申請人（護淨）',
      getOptions: () => state.lists['申請人'] || [],
      onSelect: (val, isTyping) => handleApplicantChanged(val, isTyping, true)
    });
    setupCombobox({
      inputEl: els.inputGroup,
      dropdownEl: els.dropdownGroup,
      title: '選擇組別 / 單位',
      getOptions: () => getGroupOptionsForApplicant(els.inputApplicant.value),
      onSelect: () => scheduleLookup()
    });
    setupCombobox({
      inputEl: els.inputIdentity,
      dropdownEl: els.dropdownIdentity,
      title: '選擇身份',
      getOptions: () => withOtherOption(state.lists['身份'] || []),
      onSelect: (val) => {
        syncOtherInputsVisibility();
        if (val === '其他') els.inputIdentityOther.focus();
      }
    });

    // Tab 2 茶水頁 Combobox
    setupCombobox({
      inputEl: els.teaApplicant,
      dropdownEl: els.dropdownTeaApplicant,
      title: '選擇申請人姓名',
      getOptions: () => state.lists['申請人'] || [],
      onSelect: (val, isTyping) => handleTeaApplicantChanged(val, isTyping, true)
    });
    setupCombobox({
      inputEl: els.teaGroup,
      dropdownEl: els.dropdownTeaGroup,
      title: '選擇單位 / 組別',
      getOptions: () => getGroupOptionsForApplicant(els.teaApplicant.value),
      onSelect: () => scheduleTeaLookup()
    });

    // Tab 1 日期
    els.inputDate.addEventListener('change', () => {
      applyDateLockState();
      scheduleLookup();
    });
    els.btnDateToday.addEventListener('click', () => {
      els.inputDate.value = cfg.getTaipeiNowParts().dateDash;
      applyDateLockState();
      scheduleLookup();
    });
    els.btnDateTomorrow.addEventListener('click', () => {
      const today = cfg.getTaipeiNowParts().dateDash;
      const d = new Date(`${today}T12:00:00+08:00`);
      d.setDate(d.getDate() + 1);
      els.inputDate.value = cfg.getTaipeiNowParts(d).dateDash;
      applyDateLockState();
      scheduleLookup();
    });
    els.btnDateDemo1219.addEventListener('click', () => {
      els.inputDate.value = '2026-12-19';
      applyDateLockState();
      scheduleLookup();
    });

    // Tab 2 茶水頁日期
    els.teaDate.addEventListener('change', () => {
      applyTeaDateLockState();
      scheduleTeaLookup();
    });
    els.btnTeaDateToday.addEventListener('click', () => {
      els.teaDate.value = cfg.getTaipeiNowParts().dateDash;
      applyTeaDateLockState();
      scheduleTeaLookup();
    });
    els.btnTeaDateTomorrow.addEventListener('click', () => {
      const today = cfg.getTaipeiNowParts().dateDash;
      const d = new Date(`${today}T12:00:00+08:00`);
      d.setDate(d.getDate() + 1);
      els.teaDate.value = cfg.getTaipeiNowParts(d).dateDash;
      applyTeaDateLockState();
      scheduleTeaLookup();
    });

    // 同日新增另一筆 / 刪除
    els.btnAddAnotherBatch.addEventListener('click', () => {
      if (state.isLocked) return;
      state.forceNewBatch = true;
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      resetMealFormKeepApplicant(false);
      renderLookupBox();
      showToast('已切換為新增同日另一筆回報', 'info');
    });
    els.btnDeleteCurrent.addEventListener('click', handleDeleteCurrent);

    els.btnTeaAddAnother.addEventListener('click', () => {
      if (state.teaPage.isLocked) return;
      state.teaPage.forceNewBatch = true;
      state.teaPage.editingId = '';
      state.teaPage.editingUpdatedAt = '';
      resetTeaFormKeepApplicant(false);
      renderTeaLookupBox();
      showToast('已切換為新增同日另一筆茶水申請', 'info');
    });
    els.btnTeaDeleteCurrent.addEventListener('click', handleDeleteTeaCurrent);

    // 姓名即時解析
    els.inputMealNames.addEventListener('input', updateNamePreviews);
    els.inputNoMealNames.addEventListener('input', updateNamePreviews);

    // 備註雙向同步
    els.inputNotes.addEventListener('input', () => { els.inputNotesStep3.value = els.inputNotes.value; });
    els.inputNotesStep3.addEventListener('input', () => { els.inputNotes.value = els.inputNotesStep3.value; });

    // 其他飲料名稱即時同步數量列標題
    els.inputDrinkOther.addEventListener('input', renderStep3DrinkSection);
    els.inputTeaDrinkOther.addEventListener('input', renderTeaPageControls);

    // 清除按鈕
    els.btnClearNeeds.addEventListener('click', () => {
      state.selectedNeeds.clear();
      els.inputNeedsOther.value = '';
      renderAllOptionGroups();
    });
    els.btnClearDrink.addEventListener('click', () => {
      state.step3Tea.pickupTime = '';
      state.step3Tea.selectedDrinks.clear();
      state.step3Tea.drinkMeta = {};
      state.step3Tea.snackCount = 0;
      els.inputDrinkOther.value = '';
      renderStep3DrinkSection();
    });
    els.btnTeaClearDrinks.addEventListener('click', () => {
      state.teaPage.selectedDrinks.clear();
      state.teaPage.drinkMeta = {};
      els.inputTeaDrinkOther.value = '';
      renderTeaPageControls();
    });

    // 點心份數微調（步驟 3 & 獨立茶水頁）
    function bindSnackControls(teaObj, minusBtn, inputEl, plusBtn, chipsWrap, getLocked) {
      const applyVal = (v) => {
        if (getLocked()) return;
        teaObj.snackCount = Math.max(0, parseInt(v, 10) || 0);
        inputEl.value = String(teaObj.snackCount);
      };
      minusBtn.addEventListener('click', () => applyVal((teaObj.snackCount || 0) - 1));
      plusBtn.addEventListener('click', () => applyVal((teaObj.snackCount || 0) + 1));
      inputEl.addEventListener('change', () => applyVal(inputEl.value));
      chipsWrap.querySelectorAll('[data-snack]').forEach((btn) => {
        btn.addEventListener('click', () => applyVal(btn.dataset.snack));
      });
    }
    bindSnackControls(state.step3Tea, els.btnStep3SnackMinus, els.inputStep3Snack, els.btnStep3SnackPlus, els.step3SnackChips, () => state.isLocked);
    bindSnackControls(state.teaPage, els.btnTeaSnackMinus, els.inputTeaSnack, els.btnTeaSnackPlus, els.teaSnackChips, () => state.teaPage.isLocked);

    // 重置按鈕
    els.btnResetForm.addEventListener('click', () => {
      resetMealFormKeepApplicant(false);
      state.forceNewBatch = false;
      showToast('已清除表單內容', 'info');
    });
    els.btnTeaReset.addEventListener('click', () => {
      resetTeaFormKeepApplicant(false);
      state.teaPage.forceNewBatch = false;
      showToast('已清除茶水申請內容', 'info');
    });

    // Tab 1 四步驟前後按鈕
    els.btnStep1Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(state.skipMealStep ? 3 : 2);
      if (!validateStep1()) return;
      goToStep(state.skipMealStep ? 3 : 2);
    });
    els.btnStep2Back.addEventListener('click', () => goToStep(1));
    els.btnStep2Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(3);
      if (!validateStep2()) return;
      goToStep(3);
    });
    els.btnStep3Back.addEventListener('click', () => goToStep(state.skipMealStep ? 1 : 2));
    els.btnStep3Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(4);
      if (!validateStep3()) return;
      goToStep(4);
    });
    els.btnStep4Back.addEventListener('click', () => {
      if (!state.isLocked) syncConfirmNamesBackToStep1();
      goToStep(3);
    });

    els.btnSaveReport.addEventListener('click', handleSaveReport);
    els.btnSaveTea.addEventListener('click', handleSaveTea);

    // 步驟 4 新增人員
    els.btnAddMealPerson.addEventListener('click', () => addPersonToConfirmList('meal'));
    els.addMealPersonInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); addPersonToConfirmList('meal'); }
    });
    els.btnAddNoMealPerson.addEventListener('click', () => addPersonToConfirmList('nomeal'));
    els.addNoMealPersonInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); addPersonToConfirmList('nomeal'); }
    });

    // 日期區間選擇器事件
    els.queryDateRangeBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      if (els.dateRangePopover.classList.contains('hidden')) openDateRangePopover();
      else closeDateRangePopover();
    });
    els.drPrevMonth.addEventListener('click', (e) => {
      e.stopPropagation();
      drDraft.viewMonth -= 1;
      if (drDraft.viewMonth < 1) { drDraft.viewMonth = 12; drDraft.viewYear -= 1; }
      renderDateRangeCalendar();
    });
    els.drNextMonth.addEventListener('click', (e) => {
      e.stopPropagation();
      drDraft.viewMonth += 1;
      if (drDraft.viewMonth > 12) { drDraft.viewMonth = 1; drDraft.viewYear += 1; }
      renderDateRangeCalendar();
    });
    els.dateRangePopover.querySelectorAll('[data-dr-preset]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        applyDateRangePreset(btn.dataset.drPreset);
      });
    });
    els.drCancelBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      closeDateRangePopover();
    });
    els.drApplyBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      const s = drDraft.startDash || cfg.getTaipeiNowParts().dateDash;
      const end = drDraft.endDash || s;
      setQueryDateRange(s, end);
      closeDateRangePopover();
      runQuery();
    });

    // 查詢分頁與三合一匯出彈窗
    els.btnRunQuery.addEventListener('click', runQuery);
    els.queryKeyword.addEventListener('input', renderQueryResults);
    els.btnQueryExportExcel.addEventListener('click', () => {
      openExportModal(els.queryDateFrom.value, els.queryMealType.value);
    });

    els.closeExportModalBtn.addEventListener('click', closeExportModal);
    els.cancelExportModalBtn.addEventListener('click', closeExportModal);
    els.exportModal.addEventListener('click', (e) => {
      if (e.target === els.exportModal) closeExportModal();
    });
    els.exportDate.addEventListener('change', refreshExportPreview);
    els.exportMealType.addEventListener('change', refreshExportPreview);
    els.btnExportMealOnly.addEventListener('click', () => runSingleExport('meal'));
    els.btnExportTeaOnly.addEventListener('click', () => runSingleExport('tea'));
    els.btnExportRosterOnly.addEventListener('click', () => runSingleExport('roster'));
    els.confirmExportAllBtn.addEventListener('click', runExportAllThree);
  }

  async function bootstrap() {
    if (els.appVersionText) els.appVersionText.textContent = cfg.APP_VERSION;
    checkAppVersionUpdate();
    bindEvents();

    const defaultDate = cfg.getDefaultEditableDashDate();
    els.inputDate.value = defaultDate;
    els.teaDate.value = defaultDate;
    els.inputIdentity.value = '義工';

    const todayDash = cfg.getTaipeiNowParts().dateDash;
    setQueryDateRange(todayDash, todayDash);

    const lastApp = localStorage.getItem(cfg.STORAGE_KEYS.LAST_APPLICANT);
    if (lastApp) {
      els.inputApplicant.value = lastApp;
      els.teaApplicant.value = lastApp;
    }

    updateTaipeiClock();
    setInterval(updateTaipeiClock, 1000);
    applyDateLockState();
    applyTeaDateLockState();
    updateNamePreviews();

    await initDataFromSource();
    const restored = restoreUpdateDraftIfAny();
    if (!restored && els.inputApplicant.value && els.inputGroup.value) {
      await performLookup();
    }
  }

  document.addEventListener('DOMContentLoaded', bootstrap);
})();
