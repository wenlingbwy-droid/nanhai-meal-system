/**
 * 南海寺入寺／用餐回報及統計系統 — 主互動控制器
 */
(function () {
  const cfg = window.AppConfig;
  const parser = window.NameParser;
  const api = window.MealAPI;

  const EXCLUSIVE_DRINKS = ['無'];
  const UNIT_CHOICES = ['B', '桶', '瓶'];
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

    // Tab 1: 入寺/用餐回報狀態（五步驟：1 基本資料 → 2 人員名單 → 3 用餐填寫 → 4 茶水點心 → 5 確認儲存）
    currentStep: 1,
    skipMealStep: false,
    isLocked: false,
    lockReason: '',
    lookupMatches: [],
    lookupTeaMatches: [],
    editingRecordId: '',
    editingUpdatedAt: '',
    forceNewBatch: false,
    loadedFromRecord: false, // 標記目前名單是否來自既有紀錄，換組／換日期時據此自動清空殘留名單
    lastLookupKey: '', // 記錄最近一次查詢的「申請人||組別||日期」避免重複查詢覆蓋編輯中名單

    selectedMealType: '午齋',
    selectedSpecialMeal: '一般',
    specialMealOtherOpen: false,
    customSpecialMeals: [],
    selectedPortion: '1',
    selectedLocation: '義工教室',
    selectedNeeds: new Set(),

    // 方案 A：存檔後同組續報下一餐狀態與快照
    continueMealMode: false,
    continueMealMeta: null,
    lastSavedReportSnapshot: null,

    // 方案 B：步驟 2 同餐混搭不同份量狀態
    mixedPortionMode: false,
    mixedPortions: {}, // { '0.5': 2, '2': 1 }
    mixedCustomPortion: { spec: '', qty: 0 },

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
  let exportPreviewSeq = 0;

  /**
   * 清理手機小數點數字輸入（支援全形小數點／逗號自動轉半形，保留輸入中的尾端小數點如 "3."）
   */
  function normalizeDecimalInputString(raw) {
    const converted = String(raw || '')
      .replace(/[。．,，]/g, '.')
      .replace(/[^\d.]/g, '');
    const firstDot = converted.indexOf('.');
    if (firstDot === -1) return converted;
    return converted.slice(0, firstDot + 1) + converted.slice(firstDot + 1).replace(/\./g, '');
  }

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
    btnBannerChangeCode: $('btnBannerChangeCode'),
    btnRetryCloud: $('btnRetryCloud'),

    backToQueryBar: $('backToQueryBar'),
    btnBackToQuery: $('btnBackToQuery'),
    backToQueryInfo: $('backToQueryInfo'),

    stepIndicator1: $('stepIndicator1'),
    stepIndicator2: $('stepIndicator2'),
    stepIndicator3: $('stepIndicator3'),
    stepIndicator4: $('stepIndicator4'),
    stepIndicator5: $('stepIndicator5'),
    reportStep1: $('reportStep1'),
    reportStep2: $('reportStep2'),
    reportStep3: $('reportStep3'),
    reportStep4: $('reportStep4'),
    reportStep5: $('reportStep5'),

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
    btnDateNextDay: $('btnDateNextDay'),
    btnDateDemo1219: $('btnDateDemo1219'),
    continueMealBanner: $('continueMealBanner'),
    continueMealTitle: $('continueMealTitle'),
    continueMealText: $('continueMealText'),
    btnCancelContinueMode: $('btnCancelContinueMode'),

    inputIdentity: $('inputIdentity'),
    dropdownIdentity: $('dropdownIdentity'),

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
    btnStep2Back: $('btnStep2Back'),
    btnStep2Next: $('btnStep2Next'),

    step3MealCountHint: $('step3MealCountHint'),
    groupMealType: $('groupMealType'),
    duplicateMealBanner: $('duplicateMealBanner'),
    duplicateMealBannerText: $('duplicateMealBannerText'),
    specialMealFieldGroup: $('specialMealFieldGroup'),
    groupSpecialMeal: $('groupSpecialMeal'),
    specialMealOtherWrap: $('specialMealOtherWrap'),
    inputSpecialMealOther: $('inputSpecialMealOther'),
    btnAddSpecialMealOther: $('btnAddSpecialMealOther'),
    specialMealInfoNote: $('specialMealInfoNote'),
    portionFieldGroup: $('portionFieldGroup'),
    btnToggleMixedPortion: $('btnToggleMixedPortion'),
    singlePortionWrap: $('singlePortionWrap'),
    groupPortion: $('groupPortion'),
    portionOtherWrap: $('portionOtherWrap'),
    inputPortionOther: $('inputPortionOther'),
    mixedPortionPanel: $('mixedPortionPanel'),
    mixedStatusBar: $('mixedStatusBar'),
    mixedStatusText: $('mixedStatusText'),
    btnMixedFillRemaining: $('btnMixedFillRemaining'),
    btnMixedReset: $('btnMixedReset'),
    mixedPortionRows: $('mixedPortionRows'),
    mixedCustomPortionVal: $('mixedCustomPortionVal'),
    btnMixedCustomMinus: $('btnMixedCustomMinus'),
    mixedCustomPortionQty: $('mixedCustomPortionQty'),
    btnMixedCustomPlus: $('btnMixedCustomPlus'),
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
    btnStep3Back: $('btnStep3Back'),
    btnStep3Next: $('btnStep3Next'),

    step4NoMealBanner: $('step4NoMealBanner'),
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
    teaNotesStep4Wrap: $('teaNotesStep4Wrap'),
    inputTeaNotesStep4: $('inputTeaNotesStep4'),
    btnStep4Back: $('btnStep4Back'),
    btnStep4Next: $('btnStep4Next'),

    duplicateWarning: $('duplicateWarning'),
    duplicateWarningText: $('duplicateWarningText'),
    mixedMismatchWarning: $('mixedMismatchWarning'),
    mixedMismatchWarningText: $('mixedMismatchWarningText'),
    btnFixMixedPortion: $('btnFixMixedPortion'),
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
    btnStep5Back: $('btnStep5Back'),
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
    btnOpenLineReport: $('btnOpenLineReport'),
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
    continueNextMealBtn: $('continueNextMealBtn'),
    closeSaveSuccessBtn: $('closeSaveSuccessBtn'),

    cloudErrorModal: $('cloudErrorModal'),
    closeCloudErrorModalBtn: $('closeCloudErrorModalBtn'),
    cloudErrorModalDesc: $('cloudErrorModalDesc'),
    btnModalChangeCode: $('btnModalChangeCode'),
    dismissCloudErrorModalBtn: $('dismissCloudErrorModalBtn'),
    retryFromCloudErrorModalBtn: $('retryFromCloudErrorModalBtn'),

    setupCodeModal: $('setupCodeModal'),
    setupCodeModalTitle: $('setupCodeModalTitle'),
    inputSetupCode: $('inputSetupCode'),
    setupCodeError: $('setupCodeError'),
    setupCodeErrorText: $('setupCodeErrorText'),
    btnSaveSetupCode: $('btnSaveSetupCode'),
    btnCancelSetupCode: $('btnCancelSetupCode'),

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
    loadingText: $('loadingText'),

    manualLightboxModal: $('manualLightboxModal'),
    manualLightboxCaption: $('manualLightboxCaption'),
    manualLightboxImg: $('manualLightboxImg'),
    closeManualLightboxBtn: $('closeManualLightboxBtn'),

    lineReportModal: $('lineReportModal'),
    lineReportModalTitle: $('lineReportModalTitle'),
    lineReportModalDesc: $('lineReportModalDesc'),
    lineReportTextarea: $('lineReportTextarea'),
    closeLineReportModalBtn: $('closeLineReportModalBtn'),
    cancelLineReportModalBtn: $('cancelLineReportModalBtn'),
    btnCopyLineReport: $('btnCopyLineReport')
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

  function defaultUnitForDrink(name) {
    const s = String(name || '');
    if (s.includes('瓶')) return '瓶';
    return 'B';
  }

  function computeTeaUnitTotals(teaRecords) {
    let totalB = 0;
    let totalBucket = 0;
    let totalBottle = 0;
    let totalSnacks = 0;
    (teaRecords || []).forEach((t) => {
      totalSnacks += Number(t.snackCount || 0);
      const hasExplicitOther = t.totalBucket != null || t.totalBottle != null;
      if (hasExplicitOther) {
        totalB = Math.round((totalB + Number(t.totalB || 0)) * 100) / 100;
        totalBucket = Math.round((totalBucket + Number(t.totalBucket || 0)) * 100) / 100;
        totalBottle = Math.round((totalBottle + Number(t.totalBottle || 0)) * 100) / 100;
      } else {
        // 向下相容舊版後台未回傳 totalBucket/totalBottle 時，直接由 drinkDetails 解析單位
        const raw = String(t.drinkDetails || '').trim();
        let parsedAny = false;
        if (raw) {
          raw.split(/[、,，;；]+/).map((s) => s.trim()).filter(Boolean).forEach((tok) => {
            const m = tok.match(/(\d+(?:\.\d+)?)\s*([Bb]|桶|瓶)$/);
            if (!m) return;
            parsedAny = true;
            const val = Number(m[1] || 0);
            const u = m[2] === '桶' ? '桶' : m[2] === '瓶' ? '瓶' : 'B';
            if (u === '桶') totalBucket = Math.round((totalBucket + val) * 100) / 100;
            else if (u === '瓶') totalBottle = Math.round((totalBottle + val) * 100) / 100;
            else totalB = Math.round((totalB + val) * 100) / 100;
          });
        }
        if (!parsedAny) {
          totalB = Math.round((totalB + Number(t.totalB || 0)) * 100) / 100;
        }
      }
    });
    return { totalB, totalBucket, totalBottle, totalSnacks };
  }

  function formatTeaTotalsText({ totalB, totalBucket, totalBottle }) {
    const parts = [];
    if (totalB > 0 || (totalBucket === 0 && totalBottle === 0)) parts.push(`${totalB} B`);
    if (totalBucket > 0) parts.push(`${totalBucket} 桶`);
    if (totalBottle > 0) parts.push(`${totalBottle} 瓶`);
    return parts.join(' · ');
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
    const effMealCount = parser.resolveEffectiveCount(rec.mealNames, rec.mealCount);
    const effNoMealCount = parser.resolveEffectiveCount(rec.noMealNames, rec.noMealCount);
    const hasMeal = effMealCount > 0;
    const wk = cfg.getChineseWeekday(rec.date);
    els.recordDetailModalTitle.textContent = `📋 ${rec.date} (${wk}) ${rec.group} 回報明細（唯讀）`;

    const isSpecial = hasMeal && Boolean(rec.specialMeal && rec.specialMeal !== '一般');
    const summaryItems = [
      ['日期', `${rec.date} (${wk})`],
      ['申請人', rec.applicant || '—'],
      ['組別', rec.group || '—'],
      ['身份', rec.identity || '—'],
      ['餐別', rec.mealType || (hasMeal ? '午齋' : '不用餐')],
      ['特殊餐', hasMeal ? (rec.specialMeal || '一般') : '—'],
      ['送餐地點', hasMeal ? rec.location || '—' : '—'],
      ['餐量 × 份數', hasMeal ? (isSpecial ? `${rec.specialMeal} × ${effMealCount} 份` : `${normalizePortionStr(rec.portion)} × ${effMealCount} 份`) : '0 份（不用餐）'],
      ['不用餐人數', `${effNoMealCount} 人`],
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
          <h4>🍱 用餐名單（共 ${effMealCount} 人）</h4>
          <p>${escapeHtml(rec.mealNames || '（無名單）')}</p>
        </div>`
      : '';

    const noMealNamesBlock =
      effNoMealCount > 0
        ? `<div class="detail-names-block">
            <h4>🙌 不用餐名單（共 ${effNoMealCount} 人）</h4>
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
          mealNames: state.currentStep === 5 ? parser.joinNames(state.confirmMealNames) : els.inputMealNames.value,
          noMealNames: state.currentStep === 5 ? parser.joinNames(state.confirmNoMealNames) : els.inputNoMealNames.value,
          selectedMealType: state.selectedMealType,
          selectedSpecialMeal: state.selectedSpecialMeal,
          specialMealOtherOpen: state.specialMealOtherOpen,
          specialMealOther: els.inputSpecialMealOther.value,
          customSpecialMeals: state.customSpecialMeals.slice(),
          selectedPortion: state.selectedPortion,
          portionOther: els.inputPortionOther.value,
          mixedPortionMode: state.mixedPortionMode,
          mixedPortions: state.mixedPortions,
          mixedCustomPortion: state.mixedCustomPortion,
          selectedLocation: state.selectedLocation,
          locationOther: els.inputLocationOther.value,
          selectedNeeds: Array.from(state.selectedNeeds),
          needsOther: els.inputNeedsOther.value,
          utensils: els.inputUtensils.value,
          notes: els.inputNotes.value,
          teaNotes: els.inputTeaNotesStep4.value,
          editingRecordId: state.editingRecordId,
          forceNewBatch: state.forceNewBatch,
          loadedFromRecord: state.loadedFromRecord,
          lastLookupKey: state.lastLookupKey,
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
        els.inputIdentity.value = r.identity || '義工';
        els.inputMealNames.value = r.mealNames || '';
        els.inputNoMealNames.value = r.noMealNames || '';
        state.selectedMealType = r.selectedMealType || '午齋';
        if (Array.isArray(r.customSpecialMeals)) {
          r.customSpecialMeals.forEach((m) => {
            const clean = String(m || '').trim();
            if (clean && clean !== '一般' && !state.customSpecialMeals.includes(clean)) {
              state.customSpecialMeals.push(clean);
            }
          });
          saveCustomSpecialMeals();
        }
        state.selectedSpecialMeal = r.selectedSpecialMeal || '一般';
        state.specialMealOtherOpen = Boolean(r.specialMealOtherOpen);
        els.inputSpecialMealOther.value = r.specialMealOther || '';
        state.selectedPortion = r.selectedPortion || '1';
        els.inputPortionOther.value = r.portionOther || '';
        state.mixedPortionMode = Boolean(r.mixedPortionMode);
        state.mixedPortions = r.mixedPortions ? { ...r.mixedPortions } : {};
        state.mixedCustomPortion = r.mixedCustomPortion
          ? { spec: String(r.mixedCustomPortion.spec || ''), qty: Math.max(0, parseInt(r.mixedCustomPortion.qty, 10) || 0) }
          : { spec: '', qty: 0 };
        els.mixedCustomPortionVal.value = state.mixedCustomPortion.spec;
        els.mixedCustomPortionQty.value = String(state.mixedCustomPortion.qty);
        state.selectedLocation = r.selectedLocation || '義工教室';
        els.inputLocationOther.value = r.locationOther || '';
        state.selectedNeeds = new Set(r.selectedNeeds || []);
        els.inputNeedsOther.value = r.needsOther || '';
        els.inputUtensils.value = r.utensils || '';
        els.inputNotes.value = r.notes || '';
        els.inputTeaNotesStep4.value = r.teaNotes || '';
        state.editingRecordId = r.editingRecordId || '';
        state.forceNewBatch = Boolean(r.forceNewBatch);
        state.loadedFromRecord = Boolean(r.loadedFromRecord);
        state.lastLookupKey = r.lastLookupKey || '';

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

        if (r.currentStep && r.currentStep >= 1 && r.currentStep <= 5) {
          if (r.currentStep === 3 && state.skipMealStep) goToStep(4);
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
  function addDaysToDashDate(dashDate, deltaDays) {
    const baseDash = cfg.toDashDate(dashDate || cfg.getTaipeiNowParts().dateDash);
    const d = new Date(`${baseDash}T12:00:00+08:00`);
    d.setDate(d.getDate() + deltaDays);
    return cfg.getTaipeiNowParts(d).dateDash;
  }

  function getNextMealSuggestion(prevMealType, prevDateDash) {
    if (prevMealType === '早齋') {
      return { mealType: '午齋', dateDash: prevDateDash, crossedDay: false, label: '「午齋」' };
    }
    if (prevMealType === '午齋') {
      return { mealType: '藥石', dateDash: prevDateDash, crossedDay: false, label: '「藥石」' };
    }
    if (prevMealType === '藥石') {
      const nextDate = addDaysToDashDate(prevDateDash, 1);
      return { mealType: '早齋', dateDash: nextDate, crossedDay: true, label: `隔天 ${cfg.toSlashDate(nextDate).slice(5)}「早齋」` };
    }
    return { mealType: '午齋', dateDash: prevDateDash, crossedDay: false, label: '「午齋」' };
  }

  function showSaveSuccessModal({ title, message, metaLines, showContinueMeal = false, continueBtnLabel = '' }) {
    els.saveSuccessTitle.textContent = title || '已儲存成功！';
    els.saveSuccessMessage.textContent = message || '資料已成功送出，欄位已清空，可繼續填寫下一筆。';
    els.saveSuccessMeta.innerHTML = (metaLines || []).map((line) => `<div>${escapeHtml(line)}</div>`).join('');
    if (showContinueMeal && state.lastSavedReportSnapshot) {
      els.continueNextMealBtn.textContent = continueBtnLabel || '➕ 同組續報下一餐（保留組別與名單）';
      els.continueNextMealBtn.classList.remove('hidden');
    } else {
      els.continueNextMealBtn.classList.add('hidden');
    }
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
    els.taipeiClockText.textContent = `台灣 ${now.hourStr}:${now.minuteStr}:${now.secondStr} (${lockedToday ? '今日09:00已鎖定' : '今日開放'})`;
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
      els.inputSpecialMealOther,
      els.btnAddSpecialMealOther,
      els.btnToggleMixedPortion,
      els.inputPortionOther,
      els.btnMixedFillRemaining,
      els.btnMixedReset,
      els.mixedCustomPortionVal,
      els.btnMixedCustomMinus,
      els.mixedCustomPortionQty,
      els.btnMixedCustomPlus,
      els.inputLocationOther,
      els.inputNeedsOther,
      els.inputDrinkOther,
      els.inputUtensils,
      els.inputNotes,
      els.inputTeaNotesStep4,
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
        '#mealDetailsCard .choice-btn, #mealDetailsCard .choice-custom-del, #mixedPortionRows button, #mixedPortionRows input, #drinkDetailsCard .choice-btn, #utensilQuickChips .chip-mini, #step3SnackChips .chip-mini, #drinkQtyList button, #drinkQtyList input, .identity-row-wrap .combo-toggle'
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
    query: '📊 餐點查詢與統計',
    manual: '📖 系統手冊'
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
    // 電腦版自動聚焦搜尋／自訂輸入框，可直接打字篩選或點選全部清單
    if (!isMobileViewport()) {
      setTimeout(() => els.pickerSheetSearch.focus(), 40);
    }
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

  function setupCombobox({ inputEl, title, getOptions, onSelect }) {
    const wrapper = inputEl.closest('.combobox');
    const toggleBtn = wrapper.querySelector('.combo-toggle');

    // 電腦版與手機版全面統一採用選擇器彈窗：開啟一律列出完整選項，並支援即時搜尋與自訂輸入
    function openUnifiedPicker(e) {
      if (inputEl.disabled) return;
      if (e) {
        e.preventDefault();
        e.stopPropagation();
      }
      inputEl.blur();
      closeAllDesktopDropdowns();
      openPickerSheet({
        title,
        currentVal: inputEl.value.trim(),
        getOptions,
        onPick: (val) => {
          inputEl.value = val;
          if (onSelect) onSelect(val, false);
        }
      });
    }

    inputEl.addEventListener('click', openUnifiedPicker);
    toggleBtn.addEventListener('click', openUnifiedPicker);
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
        teaState.drinkMeta[opt] = {
          qty: 1,
          temp: defaultTempForDrink(opt),
          unit: defaultUnitForDrink(opt)
        };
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
    let totalBucket = 0;
    let totalBottle = 0;

    teaState.selectedDrinks.forEach((key) => {
      if (key === '無') {
        items.push('無');
        return;
      }
      const displayName = key === '其他' ? otherInputEl.value.trim() : key;
      if (!displayName) return;
      const meta = teaState.drinkMeta[key] || {
        qty: 1,
        temp: defaultTempForDrink(displayName),
        unit: defaultUnitForDrink(displayName)
      };
      const qty = Number(meta.qty || 1);
      const temp = meta.temp || '常溫';
      const unit = UNIT_CHOICES.includes(meta.unit) ? meta.unit : defaultUnitForDrink(displayName);
      if (unit === '桶') totalBucket = Math.round((totalBucket + qty) * 100) / 100;
      else if (unit === '瓶') totalBottle = Math.round((totalBottle + qty) * 100) / 100;
      else totalB = Math.round((totalB + qty) * 100) / 100;
      temps.add(temp);
      items.push(`${displayName}(${temp}) ${formatQtyNumber(qty)}${unit}`);
    });

    const snackCount = Math.max(0, parseInt(teaState.snackCount, 10) || 0);
    const hasDrinks = totalB > 0 || totalBucket > 0 || totalBottle > 0;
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
      totalBucket,
      totalBottle,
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
    let customMeta = { qty: 1, temp: fallbackTemp || '常溫', unit: 'B' };

    tokens.forEach((tok) => {
      if (tok === '無') {
        teaState.selectedDrinks.add('無');
        return;
      }
      let name = tok;
      let qty = 1;
      let temp = fallbackTemp || '';
      let unit = '';

      const mQty = name.match(/^(.+?)\s*(\d+(?:\.\d+)?)\s*([Bb]|桶|瓶)$/);
      if (mQty) {
        name = mQty[1].trim();
        qty = Number(mQty[2]) || 1;
        unit = mQty[3] === '桶' ? '桶' : mQty[3] === '瓶' ? '瓶' : 'B';
      }
      const mTemp = name.match(/^(.+?)\s*[（(]([^)）]+)[)）]$/);
      if (mTemp) {
        name = mTemp[1].trim();
        const tRaw = mTemp[2].trim();
        temp = tRaw.includes('冰') || tRaw.includes('冷') ? '冰' : tRaw.includes('熱') ? '熱' : '常溫';
      }
      if (!temp) temp = defaultTempForDrink(name);
      if (!unit) unit = defaultUnitForDrink(name);

      if (stdDrinks.includes(name)) {
        teaState.selectedDrinks.add(name);
        teaState.drinkMeta[name] = { qty, temp, unit };
      } else {
        customNames.push(name.replace(/^其他[：:]\s*/, ''));
        customMeta = { qty, temp, unit };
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
        teaState.drinkMeta[key] = {
          qty: 1,
          temp: defaultTempForDrink(key),
          unit: defaultUnitForDrink(key)
        };
      }
      const meta = teaState.drinkMeta[key];
      if (!UNIT_CHOICES.includes(meta.unit)) {
        meta.unit = defaultUnitForDrink(key);
      }
      const label = key === '其他' ? (otherInputEl.value.trim() || '其他飲料') : key;
      const isBUnit = meta.unit === 'B';
      const stepVal = isBUnit ? 0.5 : 1;
      const minVal = isBUnit ? 0.5 : 1;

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

      // 單位切換：B / 桶 / 瓶（預設 B，瓶裝飲料預設瓶）
      const unitGroup = document.createElement('div');
      unitGroup.className = 'drink-unit-group';
      UNIT_CHOICES.forEach((u) => {
        const uBtn = document.createElement('button');
        uBtn.type = 'button';
        uBtn.className = `unit-btn ${meta.unit === u ? 'active' : ''}`;
        uBtn.textContent = u;
        uBtn.disabled = isLocked;
        uBtn.addEventListener('click', () => {
          meta.unit = u;
          if (u !== 'B') {
            meta.qty = Math.max(1, Math.round(meta.qty || 1));
          }
          onRerender();
        });
        unitGroup.appendChild(uBtn);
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
        meta.qty = Math.max(minVal, Math.round(((meta.qty || 1) - stepVal) * 10) / 10);
        onRerender();
      });

      const qtyInput = document.createElement('input');
      qtyInput.type = 'number';
      qtyInput.inputMode = isBUnit ? 'decimal' : 'numeric';
      qtyInput.className = 'qty-input';
      qtyInput.step = String(stepVal);
      qtyInput.min = String(minVal);
      qtyInput.value = formatQtyNumber(meta.qty);
      qtyInput.disabled = isLocked;
      qtyInput.addEventListener('change', () => {
        const parsed = parseFloat(qtyInput.value);
        if (!isNaN(parsed) && parsed > 0) {
          meta.qty = isBUnit ? parsed : Math.max(1, Math.round(parsed));
        } else {
          meta.qty = 1;
        }
        qtyInput.value = formatQtyNumber(meta.qty);
      });

      const unitSpan = document.createElement('span');
      unitSpan.className = 'qty-unit';
      unitSpan.textContent = meta.unit;

      const plusBtn = document.createElement('button');
      plusBtn.type = 'button';
      plusBtn.className = 'qty-btn';
      plusBtn.textContent = '＋';
      plusBtn.disabled = isLocked;
      plusBtn.addEventListener('click', () => {
        meta.qty = Math.round(((meta.qty || 1) + stepVal) * 10) / 10;
        onRerender();
      });

      stepper.append(minusBtn, qtyInput, unitSpan, plusBtn);
      controls.appendChild(stepper);

      const presets = isBUnit ? [0.5, 1, 1.5, 2] : meta.unit === '桶' ? [1, 2, 3, 5] : [1, 5, 10, 20];
      presets.forEach((preset) => {
        const pBtn = document.createElement('button');
        pBtn.type = 'button';
        pBtn.className = 'chip-mini';
        pBtn.textContent = `${preset}${meta.unit}`;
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

      row.append(nameEl, tempGroup, unitGroup, controls);
      container.appendChild(row);
    });
  }

  // ==================== 特殊餐（單選，預設一般；可多次新增自訂特殊餐） ====================
  function loadCustomSpecialMeals() {
    try {
      const raw = localStorage.getItem(cfg.STORAGE_KEYS.CUSTOM_SPECIAL_MEALS);
      const arr = raw ? JSON.parse(raw) : [];
      if (Array.isArray(arr)) {
        state.customSpecialMeals = arr
          .map((s) => String(s || '').trim())
          .filter((s, idx, a) => s && s !== '一般' && s !== '其他' && a.indexOf(s) === idx);
      }
    } catch (e) {
      state.customSpecialMeals = [];
    }
  }

  function saveCustomSpecialMeals() {
    try {
      localStorage.setItem(cfg.STORAGE_KEYS.CUSTOM_SPECIAL_MEALS, JSON.stringify(state.customSpecialMeals));
    } catch (e) {
      // ignore
    }
  }

  function isSpecialMealSelected() {
    return Boolean(state.selectedSpecialMeal && state.selectedSpecialMeal !== '一般');
  }

  function getSpecialMealChoices() {
    const rawList = state.lists['特殊餐'] || cfg.DEFAULT_LISTS['特殊餐'] || ['一般'];
    const stdList = ['一般'];
    rawList.forEach((item) => {
      const s = String(item || '').trim();
      if (!s || s === '一般' || s === '其他' || s === '無') return;
      if (!stdList.includes(s)) stdList.push(s);
    });
    const customList = state.customSpecialMeals.filter((s) => s && s !== '一般' && !stdList.includes(s));
    return { stdList, customList };
  }

  function syncPortionVisibilityForSpecialMeal() {
    const isSpec = isSpecialMealSelected();
    if (els.portionFieldGroup) {
      els.portionFieldGroup.classList.toggle('hidden', isSpec);
    }
    if (els.specialMealInfoNote) {
      els.specialMealInfoNote.classList.toggle('hidden', !isSpec);
      if (isSpec) {
        const mealCnt = parser.parseNames(els.inputMealNames.value).length;
        els.specialMealInfoNote.textContent = `✨ 已選擇特殊餐「${state.selectedSpecialMeal}」：本筆 ${mealCnt} 份將於配送明細表獨立列在「${state.selectedSpecialMeal}」欄，無需填寫一般餐量（0.5B～2B）。`;
      }
    }
  }

  function renderSpecialMealSection() {
    const { stdList, customList } = getSpecialMealChoices();
    els.groupSpecialMeal.innerHTML = '';

    stdList.forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${opt === state.selectedSpecialMeal ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () => {
        if (state.isLocked) return;
        state.selectedSpecialMeal = opt;
        state.specialMealOtherOpen = false;
        if (opt !== '一般') resetMixedPortions();
        renderSpecialMealSection();
        renderMixedPortionSection();
      });
      els.groupSpecialMeal.appendChild(btn);
    });

    customList.forEach((opt) => {
      const isActive = opt === state.selectedSpecialMeal;
      const wrap = document.createElement('span');
      wrap.className = `choice-btn-custom-wrap ${isActive ? 'is-active' : ''}`;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${isActive ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () => {
        if (state.isLocked) return;
        state.selectedSpecialMeal = opt;
        state.specialMealOtherOpen = false;
        resetMixedPortions();
        renderSpecialMealSection();
        renderMixedPortionSection();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'choice-custom-del';
      delBtn.title = `移除自訂特殊餐「${opt}」`;
      delBtn.setAttribute('aria-label', `移除自訂特殊餐 ${opt}`);
      delBtn.textContent = '×';
      delBtn.disabled = state.isLocked;
      delBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (state.isLocked) return;
        state.customSpecialMeals = state.customSpecialMeals.filter((x) => x !== opt);
        saveCustomSpecialMeals();
        if (state.selectedSpecialMeal === opt) {
          state.selectedSpecialMeal = '一般';
        }
        renderSpecialMealSection();
        renderMixedPortionSection();
      });

      wrap.append(btn, delBtn);
      els.groupSpecialMeal.appendChild(wrap);
    });

    // 「＋ 其他」按鈕可重複點擊以新增多種自訂特殊餐
    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = `choice-btn choice-btn-add ${state.specialMealOtherOpen ? 'active' : ''}`;
    addBtn.textContent = '＋ 其他';
    addBtn.disabled = state.isLocked;
    addBtn.addEventListener('click', () => {
      if (state.isLocked) return;
      state.specialMealOtherOpen = !state.specialMealOtherOpen;
      els.specialMealOtherWrap.classList.toggle('hidden', !state.specialMealOtherOpen);
      addBtn.classList.toggle('active', state.specialMealOtherOpen);
      if (state.specialMealOtherOpen) {
        setTimeout(() => els.inputSpecialMealOther.focus(), 20);
      }
    });
    els.groupSpecialMeal.appendChild(addBtn);

    els.specialMealOtherWrap.classList.toggle('hidden', !state.specialMealOtherOpen);
    syncPortionVisibilityForSpecialMeal();
  }

  function commitCustomSpecialMeal() {
    if (state.isLocked) return false;
    const val = els.inputSpecialMealOther.value.trim();
    if (!val) {
      els.inputSpecialMealOther.focus();
      showToast('請先輸入特殊餐名稱再點「加入並選取」', 'warn');
      return false;
    }
    if (val === '其他') {
      els.inputSpecialMealOther.focus();
      showToast('請輸入具體的特殊餐名稱（例如：貴賓、麵食、包饅+水果）', 'warn');
      return false;
    }

    const { stdList } = getSpecialMealChoices();
    if (val !== '一般' && !stdList.includes(val) && !state.customSpecialMeals.includes(val)) {
      state.customSpecialMeals.push(val);
      saveCustomSpecialMeals();
    }
    state.selectedSpecialMeal = val;
    state.specialMealOtherOpen = false;
    els.inputSpecialMealOther.value = '';
    if (val !== '一般') resetMixedPortions();

    renderSpecialMealSection();
    renderMixedPortionSection();
    showToast(`已新增並選取特殊餐「${val}」（可再點「＋ 其他」新增更多種）`, 'success');
    return true;
  }

  // ==================== Tab 1 表單選項渲染 ====================
  function syncOtherInputsVisibility() {
    els.portionOtherWrap.classList.toggle('hidden', state.selectedPortion !== '其他');
    els.locationOtherWrap.classList.toggle('hidden', state.selectedLocation !== '其他');
    els.needsOtherWrap.classList.toggle('hidden', !state.selectedNeeds.has('其他'));
    els.drinkOtherWrap.classList.toggle('hidden', !state.step3Tea.selectedDrinks.has('其他'));
  }

  function resolveIdentityValue() {
    return els.inputIdentity.value.trim();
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

  // ==================== 方案 B：同餐混搭不同份量引擎與防呆 ====================
  function getStandardNumericPortions() {
    return getNormalizedPortionOptions().filter((x) => x !== '其他');
  }

  function resetMixedPortions() {
    state.mixedPortionMode = false;
    state.mixedPortions = {};
    state.mixedCustomPortion = { spec: '', qty: 0 };
    if (els.mixedCustomPortionVal) els.mixedCustomPortionVal.value = '';
    if (els.mixedCustomPortionQty) els.mixedCustomPortionQty.value = '0';
  }

  /**
   * 整理目前混搭份量清單（若自訂數字與標準餐量重複則自動合併）
   */
  function getMixedPortionEntries() {
    const stdKeys = getStandardNumericPortions();
    const mergedMap = new Map();

    stdKeys.forEach((pKey) => {
      const q = Math.max(0, parseInt(state.mixedPortions[pKey], 10) || 0);
      if (q > 0) mergedMap.set(pKey, (mergedMap.get(pKey) || 0) + q);
    });

    const customQty = Math.max(0, parseInt(state.mixedCustomPortion.qty, 10) || 0);
    const rawSpec = String(state.mixedCustomPortion.spec || '').trim();
    let hasInvalidCustomSpec = false;

    if (customQty > 0) {
      const num = Number(rawSpec.replace(/[Bb]$/i, '').trim());
      if (!rawSpec || isNaN(num) || num <= 0) {
        hasInvalidCustomSpec = true;
      } else {
        const normSpec = normalizePortionStr(rawSpec);
        mergedMap.set(normSpec, (mergedMap.get(normSpec) || 0) + customQty);
      }
    }

    const entries = Array.from(mergedMap.entries())
      .map(([portion, count]) => ({ portion, count }))
      .sort((a, b) => Number(a.portion) - Number(b.portion));

    let totalAllocated = entries.reduce((acc, e) => acc + e.count, 0);
    if (hasInvalidCustomSpec) totalAllocated += customQty;

    return { entries, totalAllocated, hasInvalidCustomSpec };
  }

  function updateMixedStatusBar() {
    if (!state.mixedPortionMode) return;
    const mealCount = parser.parseNames(els.inputMealNames.value).length;
    const { totalAllocated, hasInvalidCustomSpec } = getMixedPortionEntries();
    const diff = mealCount - totalAllocated;

    els.mixedStatusBar.classList.remove('status-ok', 'status-under', 'status-over');
    if (hasInvalidCustomSpec) {
      els.mixedStatusBar.classList.add('status-over');
      els.mixedStatusText.textContent = `⚠️ 請填寫「其他餐量」的大於 0 數字（已分配 ${totalAllocated} / ${mealCount} 人）`;
    } else if (diff === 0 && mealCount > 0) {
      els.mixedStatusBar.classList.add('status-ok');
      els.mixedStatusText.textContent = `✅ 已完整分配 ${totalAllocated} / ${mealCount} 人`;
    } else if (diff > 0) {
      els.mixedStatusBar.classList.add('status-under');
      els.mixedStatusText.textContent = `本次用餐 ${mealCount} 人 ｜ 已分配 ${totalAllocated} 人（尚餘 ${diff} 人未分配）`;
    } else {
      els.mixedStatusBar.classList.add('status-over');
      els.mixedStatusText.textContent = `⚠️ 超出人數！本次用餐 ${mealCount} 人，已分配 ${totalAllocated} 人（多了 ${Math.abs(diff)} 人）`;
    }
  }

  function renderMixedPortionSection() {
    const isEditingSingle = Boolean(state.editingRecordId && !state.forceNewBatch);
    if (isEditingSingle && state.mixedPortionMode) {
      resetMixedPortions();
    }

    els.btnToggleMixedPortion.classList.toggle('active', state.mixedPortionMode);
    els.btnToggleMixedPortion.textContent = state.mixedPortionMode ? '↩ 切回單一餐量' : '🔀 同餐有不同份量？';
    els.singlePortionWrap.classList.toggle('hidden', state.mixedPortionMode);
    els.mixedPortionPanel.classList.toggle('hidden', !state.mixedPortionMode);

    if (!state.mixedPortionMode) return;

    updateMixedStatusBar();

    const stdKeys = getStandardNumericPortions();
    els.mixedPortionRows.innerHTML = '';
    stdKeys.forEach((pKey) => {
      const qty = Math.max(0, parseInt(state.mixedPortions[pKey], 10) || 0);
      const row = document.createElement('div');
      row.className = `mixed-portion-row ${qty > 0 ? 'has-qty' : ''}`;

      const specEl = document.createElement('div');
      specEl.className = 'mixed-portion-spec';
      specEl.textContent = `餐量 ${pKey}`;

      const stepper = document.createElement('div');
      stepper.className = 'qty-stepper';

      const minusBtn = document.createElement('button');
      minusBtn.type = 'button';
      minusBtn.className = 'qty-btn';
      minusBtn.textContent = '−';
      minusBtn.disabled = state.isLocked;
      minusBtn.addEventListener('click', () => {
        state.mixedPortions[pKey] = Math.max(0, qty - 1);
        renderMixedPortionSection();
      });

      const qtyInput = document.createElement('input');
      qtyInput.type = 'number';
      qtyInput.inputMode = 'numeric';
      qtyInput.className = 'qty-input';
      qtyInput.min = '0';
      qtyInput.step = '1';
      qtyInput.value = String(qty);
      qtyInput.disabled = state.isLocked;
      qtyInput.addEventListener('change', () => {
        state.mixedPortions[pKey] = Math.max(0, parseInt(qtyInput.value, 10) || 0);
        renderMixedPortionSection();
      });

      const unitSpan = document.createElement('span');
      unitSpan.className = 'qty-unit';
      unitSpan.textContent = '人';

      const plusBtn = document.createElement('button');
      plusBtn.type = 'button';
      plusBtn.className = 'qty-btn';
      plusBtn.textContent = '＋';
      plusBtn.disabled = state.isLocked;
      plusBtn.addEventListener('click', () => {
        state.mixedPortions[pKey] = qty + 1;
        renderMixedPortionSection();
      });

      stepper.append(minusBtn, qtyInput, unitSpan, plusBtn);
      row.append(specEl, stepper);
      els.mixedPortionRows.appendChild(row);
    });

    // 防呆：正在輸入小數點（如 "3."）時絕不覆寫輸入框游標位置
    if (document.activeElement !== els.mixedCustomPortionVal) {
      els.mixedCustomPortionVal.value = state.mixedCustomPortion.spec || '';
    }
    els.mixedCustomPortionQty.value = String(state.mixedCustomPortion.qty || 0);
  }

  function toggleMixedPortionMode() {
    if (state.isLocked) return;
    if (!state.mixedPortionMode) {
      if (state.editingRecordId && !state.forceNewBatch) {
        showToast('編輯既有單筆紀錄時不支援混搭拆筆；若要重配多種份量，請點「＋ 同日新增另一筆」或刪除後重新填報', 'warn');
        return;
      }
      const mealCount = parser.parseNames(els.inputMealNames.value).length;
      if (mealCount <= 1) {
        showToast('本次僅 1 人用餐，直接點選單一餐量即可', 'info');
        return;
      }
      state.mixedPortionMode = true;
    } else {
      state.mixedPortionMode = false;
    }
    renderMixedPortionSection();
  }

  // ==================== 方案 A：續報模式提示與重複餐別防呆 ====================
  function renderContinueMealBanner() {
    const show = Boolean(state.continueMealMode && state.continueMealMeta);
    els.continueMealBanner.classList.toggle('hidden', !show);
    if (!show) return;

    const meta = state.continueMealMeta;
    els.continueMealTitle.textContent = `續報模式：已保留「${meta.group}」名單`;
    els.continueMealText.textContent = meta.crossedDay
      ? `剛才已送出「${meta.fromMealType}」，系統已自動切換至隔天（${meta.targetDateSlash}）並預選「${meta.targetMealType}」。若名單有異動可直接增刪，確認後按「下一步」即可。`
      : `剛才已送出「${meta.fromMealType}」，餐別已自動預切換為「${meta.targetMealType}」（避免重複報到上一餐）。若名單有異動可直接增刪，確認後按「下一步」即可。`;
  }

  function clearContinueMealMode() {
    state.continueMealMode = false;
    state.continueMealMeta = null;
    renderContinueMealBanner();
  }

  function getDuplicateMealMatches() {
    if (state.skipMealStep || !state.selectedMealType) return [];
    // 僅在「新增模式 / 續報模式」時檢查是否與同日既有餐別重複（編輯既有紀錄本身不算重複）
    const isEditingExisting = Boolean(state.editingRecordId && !state.forceNewBatch);
    if (isEditingExisting) return [];
    return (state.lookupMatches || []).filter(
      (r) => r.mealType === state.selectedMealType && Number(r.mealCount || 0) > 0
    );
  }

  function updateDuplicateMealBanner() {
    const dups = getDuplicateMealMatches();
    const show = !state.isLocked && dups.length > 0;
    els.duplicateMealBanner.classList.toggle('hidden', !show);
    if (!show) return;

    const group = els.inputGroup.value.trim() || '本組';
    const dateSlash = cfg.toSlashDate(els.inputDate.value);
    const totalPrev = dups.reduce((acc, r) => acc + Number(r.mealCount || 0), 0);
    els.duplicateMealBannerText.textContent = `「${group}」於 ${dateSlash} 已有 ${dups.length} 筆「${state.selectedMealType}」回報（共 ${totalPrev} 人）。若要改報其他餐別請直接切換上方按鈕；若確定要同餐別再加報一筆則可繼續。`;
  }

  function startContinueNextMeal() {
    const snap = state.lastSavedReportSnapshot;
    if (!snap) {
      closeSaveSuccessModal();
      return;
    }

    const next = getNextMealSuggestion(snap.mealType, snap.dateDash);
    closeSaveSuccessModal();

    els.inputApplicant.value = snap.applicant;
    els.inputGroup.value = snap.group;
    els.inputDate.value = next.dateDash;
    els.inputIdentity.value = snap.identity || '義工';
    // 保留上一筆用餐名單供快速增刪；不用餐名單刻意清空避免跨餐重複統計
    els.inputMealNames.value = snap.mealNames || '';
    els.inputNoMealNames.value = '';

    state.editingRecordId = '';
    state.editingUpdatedAt = '';
    state.forceNewBatch = true;
    state.loadedFromRecord = false;
    state.lastLookupKey = '';

    state.selectedMealType = next.mealType;
    state.selectedSpecialMeal = '一般';
    state.specialMealOtherOpen = false;
    els.inputSpecialMealOther.value = '';
    state.selectedPortion = '1';
    els.inputPortionOther.value = '';
    resetMixedPortions();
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
    els.inputTeaNotesStep4.value = '';

    state.continueMealMode = true;
    state.continueMealMeta = {
      group: snap.group,
      fromMealType: snap.mealType || '上一餐',
      targetMealType: next.mealType,
      targetDateSlash: cfg.toSlashDate(next.dateDash),
      crossedDay: next.crossedDay
    };

    applyDateLockState();
    renderContinueMealBanner();
    renderAllOptionGroups();
    updateNamePreviews();
    handleApplicantChanged(snap.applicant, true, false);
    goToStep(1);

    showToast(
      next.crossedDay
        ? `已帶入「${snap.group}」名單並切換至隔天早齋！確認日期後按「下一步」即可調整名單`
        : `已帶入「${snap.group}」名單，餐別已預切換為「${next.mealType}」！按「下一步」即可調整名單`,
      'info'
    );
  }

  function renderAllOptionGroups() {
    const lists = state.lists;
    const portionOpts = getNormalizedPortionOptions();
    const locationOpts = withOtherOption(lists['送餐地點']);
    const needsOpts = withOtherOption(lists['用餐需求']);

    renderSingleButtonGroup(els.groupMealType, lists['餐別'], state.selectedMealType, state.isLocked, (val) => {
      state.selectedMealType = val;
      if (!state.forceNewBatch && !state.continueMealMode && state.lookupMatches.length > 0) {
        const matched = state.lookupMatches.find((r) => r.mealType === val);
        if (matched) applyRecordToForm(matched);
      }
      updateDuplicateMealBanner();
    });

    renderSpecialMealSection();

    renderSingleButtonGroup(els.groupPortion, portionOpts, state.selectedPortion, state.isLocked, (val) => {
      state.selectedPortion = val;
      syncOtherInputsVisibility();
      if (val === '其他') els.inputPortionOther.focus();
    });

    renderMixedPortionSection();
    updateDuplicateMealBanner();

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
    els.stepIndicator3.classList.toggle('skipped', state.skipMealStep);

    if (mealNames.length > 0) {
      els.btnStep2Next.textContent = `下一步：用餐填寫（用餐 ${mealNames.length} 人${noMealNames.length > 0 ? ` / 不用餐 ${noMealNames.length} 人` : ''}）→`;
    } else if (noMealNames.length > 0) {
      els.btnStep2Next.textContent = `無人用餐，跳至步驟 4 茶水點心（不用餐 ${noMealNames.length} 人）→`;
    } else {
      els.btnStep2Next.textContent = '下一步 →';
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

  // ==================== Tab 1 申請人連動與既有紀錄查詢（步驟 1 按下一步才查詢） ====================
  function buildCurrentLookupKey() {
    return `${els.inputApplicant.value.trim()}||${els.inputGroup.value.trim()}||${cfg.toSlashDate(els.inputDate.value)}`;
  }

  /**
   * 切換申請人／組別／日期時，若先前曾自動載入舊紀錄，立即清空舊紀錄殘留名單與表單內容
   * （不會在輸入變動當下頻繁查詢後台，改於步驟 1 按「下一步」時統一查詢）
   */
  function handleBasicKeyChanged() {
    state.lastLookupKey = '';
    state.lookupMatches = [];
    state.lookupTeaMatches = [];
    els.lookupBox.classList.add('hidden');
    updateDuplicateMealBanner();

    if (state.loadedFromRecord || state.editingRecordId) {
      state.loadedFromRecord = false;
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      resetMealFormKeepApplicant(false);
    }
  }

  function handleApplicantChanged(applicantName, isTyping, clearGroup = false) {
    const clean = (applicantName || '').trim();
    const groups = state.applicantGroups[clean] || [];

    if (clearGroup) {
      els.inputGroup.value = '';
      clearContinueMealMode();
      handleBasicKeyChanged();
    }

    if (groups.length > 0) {
      els.groupHint.textContent = `此申請人負責 ${groups.length} 個組別：${groups.join('、')}（請點選或自行輸入）`;
      if (!isTyping && clean) localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, clean);
    } else if (clean) {
      els.groupHint.textContent = '非「申請人清單」人員，請選擇或自行輸入組別名稱';
    } else {
      els.groupHint.textContent = '選擇申請人後將自動列出負責組別';
    }
  }

  function getGroupOptionsForApplicant(applicantVal) {
    const app = (applicantVal || '').trim();
    const assigned = state.applicantGroups[app] || [];
    return assigned.length > 0 ? assigned : state.allGroups;
  }

  async function performLookup(preferredRecordId = '', preserveForm = false) {
    const applicant = els.inputApplicant.value.trim();
    const group = els.inputGroup.value.trim();
    const dateVal = els.inputDate.value;

    if (!applicant || !group || !dateVal) {
      state.lookupMatches = [];
      state.lookupTeaMatches = [];
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      state.loadedFromRecord = false;
      state.lastLookupKey = '';
      els.lookupBox.classList.add('hidden');
      updateDuplicateMealBanner();
      return;
    }

    try {
      const [res, teaRes] = await Promise.all([
        api.lookupRecords(applicant, group, dateVal),
        api.lookupTeaRecords(applicant, group, dateVal).catch(() => ({ records: [] }))
      ]);
      state.lookupMatches = res.records || [];
      state.lookupTeaMatches = (teaRes && teaRes.records) ? teaRes.records : [];
      state.lastLookupKey = buildCurrentLookupKey();

      if (preserveForm) {
        // 續報模式下只更新同日既有紀錄列表供防呆檢查，絕不覆蓋已帶入的名單與預切換餐別
        state.forceNewBatch = true;
        state.editingRecordId = '';
        state.editingUpdatedAt = '';
        state.loadedFromRecord = false;
        renderLookupBox();
        updateDuplicateMealBanner();
        return;
      }

      state.forceNewBatch = false;

      if (state.lookupMatches.length > 0) {
        let target = null;
        if (preferredRecordId) target = state.lookupMatches.find((r) => r.id === preferredRecordId);
        if (!target && state.selectedMealType) target = state.lookupMatches.find((r) => r.mealType === state.selectedMealType);
        if (!target) target = state.lookupMatches[0];
        applyRecordToForm(target);
      } else {
        // 查無既有紀錄時，若先前有載入他組舊資料則清空，避免殘留
        if (state.loadedFromRecord || state.editingRecordId) {
          state.loadedFromRecord = false;
          state.editingRecordId = '';
          state.editingUpdatedAt = '';
          resetMealFormKeepApplicant(false);
        } else {
          state.editingRecordId = '';
          state.editingUpdatedAt = '';
        }
      }
      renderLookupBox();
      updateDuplicateMealBanner();
    } catch (err) {
      if (err && err.versionMismatch) return;
      showToast(`查詢既有紀錄失敗：${err.message}`, 'error');
    }
  }

  function applyRecordToForm(rec) {
    state.editingRecordId = rec.id || '';
    state.editingUpdatedAt = rec.updatedAt || '';
    state.forceNewBatch = false;
    state.loadedFromRecord = true;
    clearContinueMealMode();
    resetMixedPortions();

    els.inputMealNames.value = rec.mealNames || '';
    els.inputNoMealNames.value = rec.noMealNames || '';

    const recId = String(rec.identity || '').trim().replace(/^其他[：:]\s*/, '');
    els.inputIdentity.value = recId || '義工';

    const hasMeal = Number(rec.mealCount || 0) > 0;
    state.selectedMealType = hasMeal && rec.mealType !== '不用餐' ? (rec.mealType || '') : '';

    // 特殊餐載入（非清單內自訂名稱亦自動納入自訂選項供選取）
    const recSpecial = String(rec.specialMeal || '').trim();
    state.specialMealOtherOpen = false;
    els.inputSpecialMealOther.value = '';
    if (hasMeal && recSpecial && recSpecial !== '一般') {
      const { stdList } = getSpecialMealChoices();
      if (!stdList.includes(recSpecial) && !state.customSpecialMeals.includes(recSpecial)) {
        state.customSpecialMeals.push(recSpecial);
        saveCustomSpecialMeals();
      }
      state.selectedSpecialMeal = recSpecial;
    } else {
      state.selectedSpecialMeal = '一般';
    }

    // 餐量正規化（純數字，非標準值歸入其他數字框）
    const stdPortions = getNormalizedPortionOptions().filter((x) => x !== '其他');
    const isSpecRec = hasMeal && state.selectedSpecialMeal !== '一般';
    const normP = hasMeal && !isSpecRec ? normalizePortionStr(rec.portion || '1') : '1';
    if (hasMeal && !isSpecRec && !stdPortions.includes(normP)) {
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
    // 編輯既有紀錄時僅從「茶水申請」同步紀錄（SYNC_<id>）回填原茶水備註，絕不混入步驟 3 用餐備註
    const syncedTea = rec.id
      ? (state.lookupTeaMatches || []).find((t) => t.id === `SYNC_${rec.id}`)
      : null;
    els.inputTeaNotesStep4.value = syncedTea ? (syncedTea.notes || '') : '';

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
      state.lookupTeaMatches = [];
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      state.forceNewBatch = false;
      state.lastLookupKey = '';
      els.lookupBox.classList.add('hidden');
    }
    state.loadedFromRecord = false;

    els.inputMealNames.value = '';
    els.inputNoMealNames.value = '';
    els.inputIdentity.value = '義工';
    state.selectedMealType = '午齋';
    state.selectedSpecialMeal = '一般';
    state.specialMealOtherOpen = false;
    els.inputSpecialMealOther.value = '';
    state.selectedPortion = '1';
    els.inputPortionOther.value = '';
    resetMixedPortions();
    clearContinueMealMode();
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
    els.inputTeaNotesStep4.value = '';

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
      const isSpecPill = Boolean(rec.specialMeal && rec.specialMeal !== '一般');
      const desc =
        Number(rec.mealCount || 0) > 0
          ? `${rec.mealType} · ${isSpecPill ? rec.specialMeal : normalizePortionStr(rec.portion)}×${rec.mealCount}人 · ${rec.location || '未選地點'}`
          : `不用餐 ${rec.noMealCount}人${rec.drink ? ` · 茶水:${rec.drink}` : ''}`;
      btn.textContent = `${desc} (${rec.updatedAt || ''})`;
      btn.addEventListener('click', () => applyRecordToForm(rec));
      els.existingRecordPills.appendChild(btn);
    });
  }

  // ==================== 五步驟切換與驗證（1基本資料 → 2人員名單 → 3用餐填寫 → 4茶水點心 → 5確認儲存） ====================
  function goToStep(step) {
    state.currentStep = step;

    els.reportStep1.classList.toggle('hidden', step !== 1);
    els.reportStep2.classList.toggle('hidden', step !== 2);
    els.reportStep3.classList.toggle('hidden', step !== 3);
    els.reportStep4.classList.toggle('hidden', step !== 4);
    els.reportStep5.classList.toggle('hidden', step !== 5);

    const indicators = [
      els.stepIndicator1,
      els.stepIndicator2,
      els.stepIndicator3,
      els.stepIndicator4,
      els.stepIndicator5
    ];
    indicators.forEach((ind, idx) => {
      const sNum = idx + 1;
      ind.classList.toggle('active', sNum === step);
      ind.classList.toggle('done', sNum < step && !(sNum === 3 && state.skipMealStep));
      ind.classList.toggle('skipped', sNum === 3 && state.skipMealStep);
    });

    if (step === 2) {
      renderLookupBox();
      updateNamePreviews();
    }

    if (step === 3) {
      const cnt = parser.parseNames(els.inputMealNames.value).length;
      els.step3MealCountHint.textContent = `本次用餐人數：${cnt} 人`;
      renderSpecialMealSection();
      renderMixedPortionSection();
      updateDuplicateMealBanner();
    }

    if (step === 4) {
      els.step4NoMealBanner.classList.toggle('hidden', !state.skipMealStep);
      els.btnStep4Back.textContent = state.skipMealStep ? '← 上一步：人員名單' : '← 上一步：用餐填寫';
      renderStep3DrinkSection();
    }

    if (step === 5) {
      state.confirmMealNames = parser.parseNames(els.inputMealNames.value);
      state.confirmNoMealNames = parser.parseNames(els.inputNoMealNames.value);
      renderConfirmStep();
    }

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function validateStep1Basic() {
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
    return true;
  }

  function validateStep2Names() {
    const mealNames = parser.parseNames(els.inputMealNames.value);
    const noMealNames = parser.parseNames(els.inputNoMealNames.value);
    if (mealNames.length === 0 && noMealNames.length === 0) {
      showToast('請至少填寫「用餐姓名」或「不用餐姓名」', 'warn');
      return false;
    }
    state.skipMealStep = mealNames.length === 0;
    return true;
  }

  /**
   * 步驟 1 按下一步：確認基本資料後才查詢後台既有紀錄，並進入步驟 2 人員名單
   */
  async function proceedFromStep1ToStep2() {
    if (!validateStep1Basic()) return;
    const key = buildCurrentLookupKey();
    if (key !== state.lastLookupKey) {
      setLoading(true, '正在查詢該組既有回報紀錄...');
      try {
        await performLookup('', state.continueMealMode);
      } finally {
        setLoading(false);
      }
    }
    goToStep(2);
  }

  function validateStep3Meal() {
    if (state.skipMealStep) return true;
    if (!state.selectedMealType) {
      showToast('請選擇「餐別」', 'warn');
      return false;
    }

    // 若使用者展開「其他特殊餐」並已輸入文字但忘了點加入，按「下一步」時貼心自動加入並選取
    if (state.specialMealOtherOpen && els.inputSpecialMealOther.value.trim()) {
      if (!commitCustomSpecialMeal()) return false;
    }

    if (!isSpecialMealSelected()) {
      if (state.mixedPortionMode) {
        const mealCount = parser.parseNames(els.inputMealNames.value).length;
        const mixed = getMixedPortionEntries();
        if (mixed.hasInvalidCustomSpec) {
          els.mixedCustomPortionVal.focus();
          showToast('您填寫了「其他餐量」人數，請先輸入大於 0 的餐量數字（例如 0.8 或 2.5）', 'warn');
          return false;
        }
        if (mixed.entries.length === 0) {
          showToast('已開啟「同餐混搭不同份量」，請分配各餐量人數（或點右上角切回單一餐量）', 'warn');
          return false;
        }
        if (mixed.totalAllocated !== mealCount) {
          const diff = mealCount - mixed.totalAllocated;
          showToast(
            diff > 0
              ? `混搭餐量目前共 ${mixed.totalAllocated} 人，尚有 ${diff} 人未分配，請調整至與用餐人數（${mealCount} 人）一致`
              : `混搭餐量目前共 ${mixed.totalAllocated} 人，超出用餐人數 ${Math.abs(diff)} 人，請調整至與用餐人數（${mealCount} 人）一致`,
            'warn'
          );
          return false;
        }
      } else {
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

  function validateStep4Tea() {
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

  function syncConfirmNamesBackToStep2() {
    els.inputMealNames.value = parser.joinNames(state.confirmMealNames);
    els.inputNoMealNames.value = parser.joinNames(state.confirmNoMealNames);
    updateNamePreviews();
  }

  // ==================== 步驟 5：名單確認與儲存 ====================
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

    // 防呆檢查：若開啟混搭餐量，步驟 5 增刪名單導致人數與混搭合計不符時立即阻擋
    let isMixedMismatch = false;
    if (!isSpecialMealSelected() && state.mixedPortionMode && state.confirmMealNames.length > 0) {
      const mixed = getMixedPortionEntries();
      if (mixed.hasInvalidCustomSpec || mixed.totalAllocated !== state.confirmMealNames.length) {
        isMixedMismatch = true;
        els.mixedMismatchWarning.classList.remove('hidden');
        els.mixedMismatchWarningText.textContent = mixed.hasInvalidCustomSpec
          ? '步驟 3「其他餐量」尚未填入有效數字，請返回步驟 3 補填。'
          : `目前用餐名單共 ${state.confirmMealNames.length} 人，但步驟 3 混搭餐量總計 ${mixed.totalAllocated} 人（相差 ${Math.abs(state.confirmMealNames.length - mixed.totalAllocated)} 人）。請先回步驟 3 調整一致後再儲存。`;
      } else {
        els.mixedMismatchWarning.classList.add('hidden');
      }
    } else {
      els.mixedMismatchWarning.classList.add('hidden');
    }
    els.btnSaveReport.disabled = state.isLocked || isMixedMismatch;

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
        if (!val) {
          list.splice(idx, 1);
        } else if (parser.hasGroupCountPattern(val) || /[、,，;；\n\r]/.test(val)) {
          const expanded = parser.parseNames(val);
          if (expanded.length > 0) list.splice(idx, 1, ...expanded);
          else list[idx] = val;
        } else {
          list[idx] = val;
        }
        state.skipMealStep = state.confirmMealNames.length === 0;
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
    const isSpecMeal = hasMeal && isSpecialMealSelected();
    const teaInfo = serializeTeaState(state.step3Tea, els.inputDrinkOther);
    let portionSummaryText = '—';
    if (hasMeal) {
      if (isSpecMeal) {
        portionSummaryText = `${state.selectedSpecialMeal} × ${state.confirmMealNames.length} 份（獨立特殊餐欄）`;
      } else if (state.mixedPortionMode) {
        const mixed = getMixedPortionEntries();
        if (mixed.entries.length > 1) {
          portionSummaryText = `${mixed.entries.map((e) => `${e.portion} × ${e.count}份`).join('、')}（自動拆 ${mixed.entries.length} 筆寫入，共用地點與備註）`;
        } else if (mixed.entries.length === 1) {
          portionSummaryText = `${mixed.entries[0].portion} × ${mixed.entries[0].count} 份`;
        } else {
          portionSummaryText = '（尚未分配份數）';
        }
      } else {
        portionSummaryText = `${resolvePortionValue()} × ${state.confirmMealNames.length} 份`;
      }
    }

    const items = [
      ['日期', `${slashDate} (${wk})`],
      ['申請人', els.inputApplicant.value.trim()],
      ['組別', els.inputGroup.value.trim()],
      ['身份', resolveIdentityValue() || '（未填）'],
      ['用餐人數', hasMeal ? `${state.confirmMealNames.length} 人` : '0 人（不用餐）'],
      ['不用餐人數', `${state.confirmNoMealNames.length} 人`],
      ['餐別', hasMeal ? state.selectedMealType || '（未選）' : '不用餐（略過）'],
      ['特殊餐', hasMeal ? state.selectedSpecialMeal || '一般' : '—'],
      ['餐量規格', portionSummaryText],
      ['送餐地點', hasMeal ? resolveLocationValue() || '（未選）' : '—'],
      ['用餐需求', hasMeal ? resolveNeedsValue() || '無' : '—'],
      ['餐具需求', hasMeal ? els.inputUtensils.value.trim() || '無' : '—'],
      ['用餐備註', els.inputNotes.value.trim() || '無'],
      ['茶水點心', teaInfo.combinedSummary || '無（未填寫）'],
      ['茶水備註', els.inputTeaNotesStep4.value.trim() || '無']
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

    const expandSafe = (arr) => {
      const out = [];
      arr.forEach((raw) => {
        const s = String(raw || '').trim();
        if (!s) return;
        if (parser.hasGroupCountPattern(s)) {
          const expanded = parser.parseNames(s);
          if (expanded.length > 0) {
            out.push(...expanded);
            return;
          }
        }
        out.push(s);
      });
      return out;
    };
    const cleanMeal = expandSafe(state.confirmMealNames);
    const cleanNoMeal = expandSafe(state.confirmNoMealNames);

    if (cleanMeal.length === 0 && cleanNoMeal.length === 0) {
      return showToast('用餐與不用餐名單皆為空，無法儲存', 'warn');
    }

    const hasMeal = cleanMeal.length > 0;
    const isSpecMeal = hasMeal && isSpecialMealSelected();
    let mixedEntries = [];
    if (hasMeal) {
      state.skipMealStep = false;
      if (!state.selectedMealType || !resolveLocationValue()) {
        syncConfirmNamesBackToStep2();
        goToStep(3);
        return showToast('您有新增用餐人員，請先補選「餐別」與「送餐地點」', 'warn');
      }
      if (!isSpecMeal && state.mixedPortionMode) {
        const mixed = getMixedPortionEntries();
        if (mixed.hasInvalidCustomSpec || mixed.entries.length === 0 || mixed.totalAllocated !== cleanMeal.length) {
          syncConfirmNamesBackToStep2();
          goToStep(3);
          return showToast(
            `混搭餐量人數（${mixed.totalAllocated} 人）與目前用餐名單（${cleanMeal.length} 人）不符，請先調整一致`,
            'warn'
          );
        }
        mixedEntries = mixed.entries;
      }
    }

    // 防呆確認：若為新增／續報模式且同日同組同餐別已存在，跳出二次確認避免手滑重複報同一餐
    if (hasMeal) {
      const dupMatches = getDuplicateMealMatches();
      if (dupMatches.length > 0) {
        const prevCount = dupMatches.reduce((acc, r) => acc + Number(r.mealCount || 0), 0);
        const confirmDup = window.confirm(
          `【防呆確認】\n「${els.inputGroup.value.trim()}」在 ${cfg.toSlashDate(els.inputDate.value)} 已有 ${dupMatches.length} 筆「${state.selectedMealType}」回報（共 ${prevCount} 人）。\n\n確定要再新增一筆「${state.selectedMealType}」嗎？\n（若原本是要改報其他餐別，請按「取消」並回步驟 3 切換餐別）`
        );
        if (!confirmDup) {
          showToast('已取消送出，您可回步驟 3 確認餐別', 'info');
          return;
        }
      }
    }

    const teaData = serializeTeaState(state.step3Tea, els.inputDrinkOther);
    const commonBase = {
      applicant: els.inputApplicant.value.trim(),
      group: els.inputGroup.value.trim(),
      date: cfg.toSlashDate(els.inputDate.value),
      identity: resolveIdentityValue(),
      mealType: hasMeal ? state.selectedMealType : '不用餐',
      specialMeal: hasMeal ? (state.selectedSpecialMeal || '一般') : '',
      needs: hasMeal ? resolveNeedsValue() : '',
      location: hasMeal ? resolveLocationValue() : '',
      utensils: hasMeal ? els.inputUtensils.value.trim() : '',
      notes: els.inputNotes.value.trim()
    };

    const teaSyncPayload = {
      hasData: teaData.hasData,
      pickupTime: teaData.pickupTime,
      drinkDetails: teaData.drinkDetails,
      temperature: teaData.temperature,
      totalB: teaData.totalB,
      totalBucket: teaData.totalBucket,
      totalBottle: teaData.totalBottle,
      snackCount: teaData.snackCount,
      // 獨立茶水點心備註，不再混入用餐備註
      notes: els.inputTeaNotesStep4.value.trim()
    };

    // 保留本筆快照供存檔後「➕ 同組續報下一餐」使用
    const savedSnapshot = {
      applicant: commonBase.applicant,
      group: commonBase.group,
      dateDash: els.inputDate.value,
      identity: els.inputIdentity.value.trim() || '義工',
      mealNames: parser.joinNames(cleanMeal),
      mealType: commonBase.mealType
    };

    const isMultiSplit = hasMeal && !isSpecMeal && state.mixedPortionMode && mixedEntries.length > 1;
    const batches = [];

    if (isMultiSplit) {
      let offset = 0;
      mixedEntries.forEach((entry, idx) => {
        const slice = cleanMeal.slice(offset, offset + entry.count);
        offset += entry.count;
        batches.push({
          record: {
            ...commonBase,
            id: '',
            mealNames: parser.joinNames(slice),
            mealCount: slice.length,
            portion: entry.portion,
            // 防呆：不用餐名單與茶水只掛在第 1 筆，避免多筆拆單時重複計算
            noMealNames: idx === 0 ? parser.joinNames(cleanNoMeal) : '',
            noMealCount: idx === 0 ? cleanNoMeal.length : 0,
            drink: idx === 0 ? teaData.combinedSummary : ''
          },
          forceNew: true,
          teaSync: idx === 0 ? teaSyncPayload : null
        });
      });
    } else {
      const singlePortion = hasMeal && !isSpecMeal
        ? (state.mixedPortionMode && mixedEntries.length === 1 ? mixedEntries[0].portion : resolvePortionValue())
        : '';
      batches.push({
        record: {
          ...commonBase,
          id: state.forceNewBatch ? '' : state.editingRecordId,
          mealNames: parser.joinNames(cleanMeal),
          mealCount: cleanMeal.length,
          portion: singlePortion,
          noMealNames: parser.joinNames(cleanNoMeal),
          noMealCount: cleanNoMeal.length,
          drink: teaData.combinedSummary
        },
        forceNew: state.forceNewBatch,
        teaSync: teaSyncPayload
      });
    }

    setLoading(true, api.isCloudMode() ? '正在儲存至後台...' : '正在儲存至本機暫存...');
    let lastRes = null;
    try {
      for (let i = 0; i < batches.length; i++) {
        if (batches.length > 1) {
          setLoading(true, `正在寫入第 ${i + 1} / ${batches.length} 筆混搭餐量...`);
        }
        try {
          lastRes = await api.saveRecord(batches[i].record, batches[i].forceNew, batches[i].teaSync);
        } catch (batchErr) {
          if (batchErr && batchErr.versionMismatch) return;
          if (i > 0) {
            state.queryContext.dirty = true;
            showToast(`已寫入前 ${i} / ${batches.length} 筆，第 ${i + 1} 筆失敗：${batchErr.message}`, 'error');
            return;
          }
          throw batchErr;
        }
      }

      localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, commonBase.applicant);
      state.queryContext.dirty = true;
      state.lastSavedReportSnapshot = savedSnapshot;

      // 儲存成功後清空回報欄位（僅保留申請人與日期），返回步驟 1 並跳出成功視窗
      resetMealFormKeepApplicant(true);
      if (state.queryContext.active) {
        state.queryContext.label = '已完成更新，可直接填寫下一筆或點左側返回查詢列表';
        updateBackToQueryBar();
      }
      goToStep(1);

      const portionSummaryLine = isMultiSplit
        ? `混搭餐量（自動拆 ${batches.length} 筆寫入）：${mixedEntries.map((e) => `${e.portion}×${e.count}份`).join('、')}`
        : isSpecMeal
          ? `用餐：${cleanMeal.length} 人（${commonBase.mealType} · 特殊餐：${commonBase.specialMeal}）　｜　不用餐：${cleanNoMeal.length} 人`
          : `用餐：${cleanMeal.length} 人（${commonBase.mealType}${batches[0].record.portion ? ` · 餐量 ${batches[0].record.portion}` : ''}）　｜　不用餐：${cleanNoMeal.length} 人`;

      const metaLines = [
        `日期：${commonBase.date}　｜　組別：${commonBase.group}`,
        portionSummaryLine,
        isMultiSplit && cleanNoMeal.length > 0 ? `不用餐：${cleanNoMeal.length} 人` : '',
        commonBase.notes ? `備註（已套用至本餐所有份量）：${commonBase.notes}` : '',
        teaData.hasData ? `茶水點心（已同步至後台「茶水申請」）：${teaData.combinedSummary}` : '',
        `最後異動時間：${lastRes ? lastRes.updatedAt : ''}`
      ].filter(Boolean);

      const nextSuggest = getNextMealSuggestion(savedSnapshot.mealType, savedSnapshot.dateDash);
      const continueLabel = cleanMeal.length > 0
        ? `➕ 同組續報下一餐（預設帶入${nextSuggest.label}與名單）`
        : `➕ 同組續報下一餐（保留「${savedSnapshot.group}」）`;

      showSaveSuccessModal({
        title: lastRes && lastRes.savedLocally ? '已暫存於本機！' : '已儲存成功！',
        message: lastRes && lastRes.savedLocally
          ? '目前為本機暫存模式，欄位已清空。您可點上方續報同組下一餐，或清空填下一組。'
          : '資料已寫入後台！若同組還要報下一餐，可直接點上方「同組續報下一餐」省去重貼名單。',
        metaLines,
        showContinueMeal: true,
        continueBtnLabel: continueLabel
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
      totalBucket: serialized.totalBucket,
      totalBottle: serialized.totalBottle,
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
      const totalsDesc = formatTeaTotalsText(serialized);
      showSaveSuccessModal({
        title: res.savedLocally ? '已暫存於本機！' : '茶水點心已儲存成功！',
        message: '申請資料已寫入後台「茶水申請」，欄位已清空（保留申請人），可繼續輸入下一筆。',
        metaLines: [
          `日期：${record.date}　｜　單位：${record.group}　｜　領取：${record.pickupTime}`,
          `飲料：${record.drinkDetails || '無'}${record.drinkDetails ? `（合計 ${totalsDesc}）` : ''}`,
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
      const hay = `${r.applicant} ${r.group} ${r.location} ${r.specialMeal || ''} ${r.mealNames} ${r.noMealNames} ${r.notes} ${r.utensils} ${r.needs} ${r.drink}`.toLowerCase();
      return hay.includes(kw);
    });

    const teaList = state.queryTeaRecords.filter((t) => {
      if (!kw) return true;
      const hay = `${t.applicant} ${t.group} ${t.drinkDetails} ${t.pickupTime} ${t.notes}`.toLowerCase();
      return hay.includes(kw);
    });

    const portionMap = {};
    const specialMealMap = {};
    const locMap = {};
    let totalMeals = 0;
    let totalNoMeals = 0;
    let mealBatchCount = 0;

    list.forEach((r) => {
      const mc = parser.resolveEffectiveCount(r.mealNames, r.mealCount);
      const nmc = parser.resolveEffectiveCount(r.noMealNames, r.noMealCount);
      totalMeals += mc;
      totalNoMeals += nmc;
      if (mc > 0) {
        mealBatchCount += 1;
        const sm = String(r.specialMeal || '').trim();
        if (sm && sm !== '一般') {
          specialMealMap[sm] = (specialMealMap[sm] || 0) + mc;
        } else {
          const pKey = normalizePortionStr(r.portion || '1');
          portionMap[pKey] = (portionMap[pKey] || 0) + mc;
        }
        const loc = r.location || '未選';
        locMap[loc] = (locMap[loc] || 0) + mc;
      }
    });

    els.kpiTotalMeals.textContent = totalMeals;
    const pParts = Object.entries(portionMap)
      .sort((a, b) => Number(a[0]) - Number(b[0]))
      .map(([k, v]) => `${k}B×${v}`);
    const spParts = Object.entries(specialMealMap).map(([k, v]) => `${k}×${v}`);
    const allBreakdownParts = [...pParts, ...spParts];
    els.kpiPortionBreakdown.textContent = allBreakdownParts.length ? allBreakdownParts.join('、') : '尚無用餐紀錄';

    els.kpiTotalGroups.textContent = `${mealBatchCount} / ${list.length}`;
    const locParts = Object.entries(locMap).map(([k, v]) => `${k}:${v}`);
    els.kpiLocationBreakdown.textContent = locParts.length ? locParts.slice(0, 4).join(' · ') : '--';

    els.kpiNoMealCount.textContent = totalNoMeals;

    const teaTotals = computeTeaUnitTotals(teaList);
    els.kpiTeaSummary.textContent = formatTeaTotalsText(teaTotals);
    els.kpiSnackSummary.textContent = `茶水 ${teaList.length} 筆 · 點心 ${teaTotals.totalSnacks} 份`;

    els.queryResultCount.textContent = `共 ${list.length} 筆餐點紀錄`;

    if (list.length === 0) {
      els.queryTableBody.innerHTML = `<tr><td colspan="13" class="empty-cell">查無符合條件的回報紀錄</td></tr>`;
      return;
    }

    const renderExpandableNamesTd = (tdEl, rawNames, effCount) => {
      const str = String(rawNames || '').trim();
      if (!str) {
        tdEl.textContent = '-';
        return;
      }
      const parsed = parser.parseNames(str);
      const compact = parser.compactDisplayNames(parsed);
      const totalCnt = effCount || parsed.length;

      // 人數 <= 5 且未展開成超長字串時直接完整顯示
      if (parsed.length <= 5 && str.length <= 40) {
        tdEl.textContent = parsed.join('、');
        return;
      }

      const previewText =
        compact.length <= 4 && compact.join('、').length <= 36
          ? compact.join('、')
          : `${parsed.slice(0, 4).join('、')}…（共${totalCnt}人）`;
      const fullText = parsed.join('、');

      // 若壓縮後已等於完整文字（例如只有單純原始字串）就不必展開按鈕
      if (previewText === fullText) {
        tdEl.textContent = fullText;
        return;
      }

      let expanded = false;
      const span = document.createElement('span');
      span.textContent = previewText;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'names-toggle-btn';
      btn.textContent = '展開';
      btn.addEventListener('click', () => {
        expanded = !expanded;
        span.textContent = expanded ? fullText : previewText;
        btn.textContent = expanded ? '收合' : '展開';
      });
      tdEl.append(span, btn);
    };

    const parseUpdatedAtMs = (val) => {
      const s = String(val || '').trim();
      if (!s) return 0;
      const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
      if (m) {
        return Date.UTC(
          Number(m[1]),
          Number(m[2]) - 1,
          Number(m[3]),
          Number(m[4] || 0),
          Number(m[5] || 0),
          Number(m[6] || 0)
        );
      }
      const parsed = Date.parse(s);
      return isNaN(parsed) ? 0 : parsed;
    };

    const sorted = list.slice().sort((a, b) => {
      const ta = parseUpdatedAtMs(a.updatedAt);
      const tb = parseUpdatedAtMs(b.updatedAt);
      if (tb !== ta) return tb - ta;
      const ua = String(a.updatedAt || '');
      const ub = String(b.updatedAt || '');
      if (ub !== ua) return ub.localeCompare(ua);
      return String(b.date || '').localeCompare(String(a.date || ''));
    });

    els.queryTableBody.innerHTML = '';
    sorted.forEach((rec) => {
      const tr = document.createElement('tr');
      const extras = [rec.needs, rec.utensils, rec.drink && rec.drink !== '無' ? `茶:${rec.drink}` : '']
        .filter(Boolean)
        .join(' / ');
      const locked = cfg.checkDateLocked(rec.date).locked;

      const effMealCount = parser.resolveEffectiveCount(rec.mealNames, rec.mealCount);
      const effNoMealCount = parser.resolveEffectiveCount(rec.noMealNames, rec.noMealCount);
      const isSpecRec = effMealCount > 0 && Boolean(rec.specialMeal && rec.specialMeal !== '一般');
      const portionCellHtml = effMealCount > 0
        ? isSpecRec
          ? `<span class="badge-portion badge-special">${escapeHtml(rec.specialMeal)} × ${effMealCount}</span>`
          : `<span class="badge-portion">${escapeHtml(normalizePortionStr(rec.portion))} × ${effMealCount}</span>`
        : '-';

      // 欄位順序：操作 | 日期 | 申請人 | 組別 | 餐別 | 送餐地點 | 餐量×份數 | 不用餐 | 用餐名單 | 不用餐名單 | 特殊餐/餐具/茶水 | 備註 | 最後異動時間
      tr.innerHTML = `
        <td class="col-action-sticky"><button type="button" class="btn btn-sm btn-outline btn-jump-rec">${locked ? '檢視' : '編輯'}</button></td>
        <td>${escapeHtml(rec.date)}</td>
        <td>${escapeHtml(rec.applicant)}</td>
        <td><strong>${escapeHtml(rec.group)}</strong></td>
        <td>${escapeHtml(rec.mealType || (effMealCount > 0 ? '午齋' : '不用餐'))}</td>
        <td>${escapeHtml(rec.location || '-')}</td>
        <td>${portionCellHtml}</td>
        <td>${effNoMealCount > 0 ? `${effNoMealCount} 人` : '-'}</td>
        <td class="names-cell meal-names-td"></td>
        <td class="names-cell nomeal-names-td"></td>
        <td>${escapeHtml(extras || '-')}</td>
        <td>${escapeHtml(rec.notes || '-')}</td>
        <td>${escapeHtml(rec.updatedAt || '-')}</td>
      `;

      renderExpandableNamesTd(tr.querySelector('.meal-names-td'), rec.mealNames, effMealCount);
      renderExpandableNamesTd(tr.querySelector('.nomeal-names-td'), rec.noMealNames, effNoMealCount);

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
        await performLookup(rec.id);
        goToStep(2);
      });

      els.queryTableBody.appendChild(tr);
    });
  }

  // ==================== 前一晚備餐統計回報（LINE 文字產出與分享） ====================
  function getFilteredQueryData() {
    const kw = els.queryKeyword.value.trim().toLowerCase();
    const list = state.queryRecords.filter((r) => {
      if (!kw) return true;
      const hay = `${r.applicant} ${r.group} ${r.location} ${r.specialMeal || ''} ${r.mealNames} ${r.noMealNames} ${r.notes} ${r.utensils} ${r.needs} ${r.drink}`.toLowerCase();
      return hay.includes(kw);
    });
    const teaList = state.queryTeaRecords.filter((t) => {
      if (!kw) return true;
      const hay = `${t.applicant} ${t.group} ${t.drinkDetails} ${t.pickupTime} ${t.notes}`.toLowerCase();
      return hay.includes(kw);
    });
    return { list, teaList };
  }

  function buildLinePrepReportText() {
    const fromSlash = cfg.toSlashDate(els.queryDateFrom.value);
    const toSlash = cfg.toSlashDate(els.queryDateTo.value || els.queryDateFrom.value);
    const mealFilter = els.queryMealType.value;
    const kw = els.queryKeyword.value.trim();
    const { list, teaList } = getFilteredQueryData();

    const fmtDateTitle = (slash) => {
      const wk = cfg.getChineseWeekday(slash).replace(/^週/, '');
      return `${slash.slice(5)} (${wk})`;
    };

    const dateTitle = fromSlash === toSlash ? fmtDateTitle(fromSlash) : `${fmtDateTitle(fromSlash)} ～ ${fmtDateTitle(toSlash)}`;
    const filterTag = mealFilter && mealFilter !== '全部' ? `【${mealFilter}】` : '';

    const lines = [];
    lines.push(`📅 ${dateTitle} ${filterTag}備餐統計回報${kw ? `（篩選：${kw}）` : ''}`);
    lines.push('━━━━━━━━━━━━━━');

    const portionMap = {};
    const specialMealMap = {};
    const locMap = {};
    let totalMeals = 0;
    let totalNoMeals = 0;
    let mealBatchCount = 0;

    const isBreakfastOrDinnerOnly = mealFilter === '早齋' || mealFilter === '藥石';

    list.forEach((r) => {
      const mc = parser.resolveEffectiveCount(r.mealNames, r.mealCount);
      const nmc = parser.resolveEffectiveCount(r.noMealNames, r.noMealCount);
      totalMeals += mc;
      totalNoMeals += nmc;
      if (mc > 0) {
        mealBatchCount += 1;
        const sm = String(r.specialMeal || '').trim();
        if (sm && sm !== '一般') {
          specialMealMap[sm] = (specialMealMap[sm] || 0) + mc;
        } else {
          const pKey = normalizePortionStr(r.portion || '1');
          portionMap[pKey] = (portionMap[pKey] || 0) + mc;
        }
        const loc = r.location || '未選';
        locMap[loc] = (locMap[loc] || 0) + mc;
      }
    });

    const pParts = [
      ...Object.entries(portionMap)
        .sort((a, b) => Number(a[0]) - Number(b[0]))
        .map(([k, v]) => `${k}B×${v}`),
      ...Object.entries(specialMealMap).map(([k, v]) => `${k}×${v}`)
    ];
    const locParts = Object.entries(locMap).map(([k, v]) => `${k} ${v}`);

    const teaTotals = computeTeaUnitTotals(teaList);

    lines.push(`🍱 總用餐份數：${totalMeals} 份（${mealBatchCount} 筆）`);
    if (pParts.length) lines.push(`・餐量分佈：${pParts.join('、')}`);
    if (locParts.length) lines.push(`・地點分佈：${locParts.join('、')}`);
    if (totalNoMeals > 0) lines.push(`🙌 不用餐：${totalNoMeals} 人`);
    if (!isBreakfastOrDinnerOnly) {
      lines.push(`🍵 茶水點心：${formatTeaTotalsText(teaTotals)}｜點心 ${teaTotals.totalSnacks} 份（${teaList.length} 筆）`);
    }

    // 依日期 → 餐別 → 地點整理各組明細（合併同組混搭餐量）
    const mealActive = list.filter((r) => parser.resolveEffectiveCount(r.mealNames, r.mealCount) > 0);
    if (mealActive.length > 0) {
      const byDate = new Map();
      mealActive.forEach((r) => {
        if (!byDate.has(r.date)) byDate.set(r.date, []);
        byDate.get(r.date).push(r);
      });
      const sortedDates = Array.from(byDate.keys()).sort();
      const mealOrder = ['早齋', '午齋', '藥石'];

      sortedDates.forEach((dKey) => {
        lines.push('');
        if (sortedDates.length > 1) {
          lines.push(`【${fmtDateTitle(dKey)} 用餐明細】`);
        } else {
          lines.push('【用餐明細】');
        }
        const dayRecs = byDate.get(dKey);
        const mealTypes = Array.from(new Set(dayRecs.map((r) => r.mealType || '午齋'))).sort((a, b) => {
          const ia = mealOrder.indexOf(a);
          const ib = mealOrder.indexOf(b);
          return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
        });

        mealTypes.forEach((mt) => {
          const mtRecs = dayRecs.filter((r) => (r.mealType || '午齋') === mt);
          const mtTotal = mtRecs.reduce((s, r) => s + parser.resolveEffectiveCount(r.mealNames, r.mealCount), 0);
          lines.push(`▸ ${mt}（${mtTotal} 份）`);

          const qtyCols = window.MealExcelExporter.collectQtyColumns(mtRecs);
          const agg = window.MealExcelExporter.aggregateRecords(mtRecs, qtyCols);
          const byLoc = new Map();
          agg.forEach((item) => {
            if (!byLoc.has(item.location)) byLoc.set(item.location, []);
            byLoc.get(item.location).push(item);
          });

          byLoc.forEach((items, loc) => {
            const locSum = items.reduce((s, it) => s + Object.values(it.counts).reduce((a, b) => a + b, 0), 0);
            lines.push(`📍 ${loc}（${locSum} 份）`);
            items.forEach((it) => {
              const pStr = window.MealExcelExporter.formatQtySummary(it.counts, qtyCols);
              const extra = [it.special, it.notes].filter(Boolean).join('／');
              let groupLabel = it.group;
              if (isBreakfastOrDinnerOnly) {
                const compactNames = parser.compactDisplayNames(it.names || []);
                if (compactNames.length === 1) {
                  groupLabel = `${it.group} ${compactNames[0]}`;
                } else if (compactNames.length > 1) {
                  groupLabel = `${it.group}（${compactNames.join('、')}）`;
                }
              }
              lines.push(`・${groupLabel}：${pStr}${extra ? `（${extra}）` : ''}`);
            });
          });
        });
      });
    }

    if (!isBreakfastOrDinnerOnly && teaList.length > 0) {
      lines.push('');
      lines.push('【茶水點心明細】');
      const pickupOrder = ['早齋後', '午齋後'];
      const sortedTea = teaList.slice().sort((a, b) => {
        if (a.date !== b.date) return a.date.localeCompare(b.date);
        const pa = pickupOrder.indexOf(a.pickupTime);
        const pb = pickupOrder.indexOf(b.pickupTime);
        return (pa === -1 ? 99 : pa) - (pb === -1 ? 99 : pb);
      });
      sortedTea.forEach((t) => {
        const parts = [];
        if (t.drinkDetails) parts.push(t.drinkDetails);
        if (Number(t.snackCount || 0) > 0) parts.push(`點心 ${t.snackCount}份`);
        const datePrefix = fromSlash !== toSlash ? `${t.date.slice(5)} ` : '';
        const noteStr = t.notes ? `（${t.notes}）` : '';
        lines.push(`・${datePrefix}[${t.pickupTime || '未指定'}] ${t.group}：${parts.join('、') || '無'}${noteStr}`);
      });
    }

    if (mealActive.length === 0 && (isBreakfastOrDinnerOnly || teaList.length === 0) && totalNoMeals === 0) {
      lines.push('');
      lines.push(isBreakfastOrDinnerOnly ? '（此查詢條件下尚無用餐資料）' : '（此查詢條件下尚無用餐與茶水點心資料）');
    }

    return lines.join('\n');
  }

  async function openLineReportModal() {
    if (!state.queryHasLoaded) {
      await runQuery();
    }
    const text = buildLinePrepReportText();
    els.lineReportTextarea.value = text;
    els.lineReportModal.classList.remove('hidden');
  }

  function closeLineReportModal() {
    els.lineReportModal.classList.add('hidden');
  }

  async function copyTextToClipboard(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch (e) {
        // fallback below
      }
    }
    const ta = els.lineReportTextarea;
    ta.focus();
    ta.select();
    ta.setSelectionRange(0, ta.value.length);
    try {
      return document.execCommand('copy');
    } catch (e) {
      return false;
    }
  }

  // ==================== 匯出此日 Excel 報表中心（三合一） ====================
  function setExportButtonsBusy(busy, dateSlash = '') {
    const mmdd = dateSlash ? dateSlash.slice(5) : '';
    [els.btnExportMealOnly, els.btnExportTeaOnly, els.btnExportRosterOnly, els.confirmExportAllBtn].forEach((btn) => {
      if (btn) btn.disabled = busy;
    });
    if (els.confirmExportAllBtn) {
      els.confirmExportAllBtn.textContent = busy
        ? `⏳ 讀取 ${mmdd || '當日'} 資料中...`
        : mmdd
          ? `📥 下載 ${mmdd} 全部`
          : '📥 下載全部';
    }
  }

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
    if (!d || !/^\d{4}-\d{2}-\d{2}$/.test(d)) return;

    const targetSlash = cfg.toSlashDate(d);
    const seq = ++exportPreviewSeq;
    // 防呆：切換日期讀取期間先清空舊快取並鎖住下載按鈕，避免手快下載到舊日期檔名與資料
    state.exportCache.dateSlash = '';
    setExportButtonsBusy(true, targetSlash);

    els.exportMealPreview.textContent = '統計讀取中...';
    els.exportTeaPreview.textContent = '統計讀取中...';
    els.exportRosterPreview.textContent = '統計讀取中...';

    try {
      const [mealRes, teaRes] = await Promise.all([
        api.queryRecords(d, d, mt),
        api.queryTeaRecords(d, d)
      ]);
      // 若使用者已切到更新的日期，捨棄過期回應
      if (seq !== exportPreviewSeq) return;

      const mealRecords = (mealRes.records || []).filter((r) => Number(r.mealCount || 0) > 0);
      const teaRecords = teaRes.records || [];

      state.exportCache = {
        dateSlash: targetSlash,
        mealType: mt,
        mealRecords,
        teaRecords
      };

      const totalMeals = mealRecords.reduce((acc, r) => acc + Number(r.mealCount || 0), 0);
      const agg = window.MealExcelExporter.aggregateRecords(mealRecords);
      const locs = Array.from(new Set(mealRecords.map((r) => r.location || '義工教室')));

      els.exportMealPreview.textContent =
        mealRecords.length > 0 ? `共 ${agg.length} 組、總計 ${totalMeals} 份（${mt}）` : `尚無 ${mt} 用餐紀錄（可匯出空白表）`;

      const teaTotals = computeTeaUnitTotals(teaRecords);
      els.exportTeaPreview.textContent =
        teaRecords.length > 0
          ? `共 ${teaRecords.length} 筆申請、飲料 ${formatTeaTotalsText(teaTotals)}、點心 ${teaTotals.totalSnacks} 份`
          : '尚無茶水點心申請（可匯出空白登記表）';

      els.exportRosterPreview.textContent =
        mealRecords.length > 0
          ? `涵蓋 ${locs.length} 個地點（${locs.join('、')}），共 ${totalMeals} 人`
          : '尚無用餐名單（可匯出空白範本）';

      setExportButtonsBusy(false, targetSlash);
    } catch (err) {
      if (seq !== exportPreviewSeq) return;
      els.exportMealPreview.textContent = `讀取失敗：${err.message}`;
      setExportButtonsBusy(false, '');
    }
  }

  /**
   * 匯出前強制核對畫面目前的匯出日期與餐別，確保檔名與內容 100% 對應使用者選擇的用餐日期
   */
  async function ensureFreshExportCache() {
    const selectedDash = els.exportDate.value;
    const selectedMealType = els.exportMealType.value;
    if (!selectedDash) {
      showToast('請先選擇匯出日期', 'warn');
      return null;
    }
    const expectedSlash = cfg.toSlashDate(selectedDash);
    if (state.exportCache.dateSlash !== expectedSlash || state.exportCache.mealType !== selectedMealType) {
      await refreshExportPreview();
    }
    if (state.exportCache.dateSlash !== expectedSlash) {
      showToast('資料尚未載入完成，請稍候再試', 'warn');
      return null;
    }
    return state.exportCache;
  }

  async function runSingleExport(kind) {
    const cache = await ensureFreshExportCache();
    if (!cache) return;
    const { dateSlash, mealType, mealRecords, teaRecords } = cache;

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
    const cache = await ensureFreshExportCache();
    if (!cache) return;
    const { dateSlash, mealType, mealRecords, teaRecords } = cache;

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
      showToast(`已成功匯出 ${dateSlash.slice(5)} 全部 3 份報表！`, 'success');
    } catch (err) {
      showToast(`匯出失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== 首次使用連線代碼設定（未設定前封鎖系統，設定後裝置永久記憶） ====================
  function openSetupCodeModal(allowCancel = false) {
    els.setupCodeModalTitle.textContent = allowCancel ? '🔑 更換系統連線代碼' : '🔐 首次使用設定';
    els.inputSetupCode.value = allowCancel ? cfg.getGasId() : '';
    els.setupCodeError.classList.add('hidden');
    els.setupCodeErrorText.textContent = '';
    els.btnCancelSetupCode.classList.toggle('hidden', !allowCancel);
    els.setupCodeModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
    setTimeout(() => els.inputSetupCode.focus(), 60);
  }

  function closeSetupCodeModal() {
    els.setupCodeModal.classList.add('hidden');
    document.body.style.overflow = '';
  }

  function showSetupCodeError(msg) {
    els.setupCodeErrorText.textContent = msg;
    els.setupCodeError.classList.remove('hidden');
  }

  function applyInitData(data) {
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
  }

  async function handleVerifyAndSaveSetupCode() {
    const raw = els.inputSetupCode.value.trim();
    if (!raw) {
      showSetupCodeError('請先貼上管理者提供的系統連線代碼。');
      els.inputSetupCode.focus();
      return;
    }

    els.setupCodeError.classList.add('hidden');
    els.btnSaveSetupCode.disabled = true;
    setLoading(true, '正在驗證連線代碼...');
    try {
      const { gasId, initData } = await api.verifyGasId(raw);
      cfg.setGasId(gasId);
      closeSetupCodeModal();
      closeCloudErrorModal();
      applyInitData(initData);
      restoreUpdateDraftIfAny();
      showToast('設定完成！這台裝置已自動記住，之後開啟不需再設定。', 'success');
    } catch (err) {
      if (err && err.versionMismatch) return;
      showSetupCodeError(err.message || '連線失敗，請確認代碼是否輸入完整正確，或檢查網路後再試。');
    } finally {
      els.btnSaveSetupCode.disabled = false;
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
    } else if (conn.mode === 'manual-local') {
      // 尚未設定連線代碼：強制彈出設定視窗封鎖系統
      openSetupCodeModal(false);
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
    if (!cfg.getGasId()) {
      openSetupCodeModal(false);
      return false;
    }
    setLoading(true, '正在載入最新清單...');
    try {
      const data = await api.fetchInit();
      applyInitData(data);
      return true;
    } catch (err) {
      if (err && err.versionMismatch) return false;
      if (err && err.notConfigured) {
        openSetupCodeModal(false);
        return false;
      }
      updateConnectionUI(true);
      showToast(`載入清單失敗：${err.message}`, 'error');
      return false;
    } finally {
      setLoading(false);
    }
  }

  async function handleReconnect() {
    closeCloudErrorModal();
    if (!cfg.getGasId()) {
      openSetupCodeModal(false);
      return;
    }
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
    els.continueNextMealBtn.addEventListener('click', startContinueNextMeal);
    els.closeSaveSuccessBtn.addEventListener('click', closeSaveSuccessModal);
    els.saveSuccessModal.addEventListener('click', (e) => {
      if (e.target === els.saveSuccessModal) closeSaveSuccessModal();
    });
    els.btnCancelContinueMode.addEventListener('click', () => {
      resetMealFormKeepApplicant(true);
      showToast('已取消續報並清空表單', 'info');
    });

    // 特殊餐：自訂新增事件（支援多次新增多種）
    els.btnAddSpecialMealOther.addEventListener('click', commitCustomSpecialMeal);
    els.inputSpecialMealOther.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        commitCustomSpecialMeal();
      }
    });

    // 方案 B：混搭餐量控制事件
    els.btnToggleMixedPortion.addEventListener('click', toggleMixedPortionMode);
    els.btnMixedFillRemaining.addEventListener('click', () => {
      if (state.isLocked) return;
      const mealCount = parser.parseNames(els.inputMealNames.value).length;
      const mixed = getMixedPortionEntries();
      const rem = mealCount - mixed.totalAllocated;
      if (rem <= 0) {
        showToast('目前已無剩餘未分配人數', 'info');
        return;
      }
      state.mixedPortions['1'] = (parseInt(state.mixedPortions['1'], 10) || 0) + rem;
      renderMixedPortionSection();
    });
    els.btnMixedReset.addEventListener('click', () => {
      if (state.isLocked) return;
      state.mixedPortions = {};
      state.mixedCustomPortion = { spec: '', qty: 0 };
      renderMixedPortionSection();
    });
    els.inputPortionOther.addEventListener('input', () => {
      const clean = normalizeDecimalInputString(els.inputPortionOther.value);
      if (clean !== els.inputPortionOther.value) {
        els.inputPortionOther.value = clean;
      }
    });
    els.mixedCustomPortionVal.addEventListener('input', () => {
      const clean = normalizeDecimalInputString(els.mixedCustomPortionVal.value);
      if (clean !== els.mixedCustomPortionVal.value) {
        els.mixedCustomPortionVal.value = clean;
      }
      state.mixedCustomPortion.spec = clean;
      // 僅更新頂部核對狀態列，不重建 DOM、不覆寫輸入框游標位置，確保手機可流暢輸入 2.5 / 3.5
      updateMixedStatusBar();
    });
    els.btnMixedCustomMinus.addEventListener('click', () => {
      if (state.isLocked) return;
      state.mixedCustomPortion.qty = Math.max(0, (parseInt(state.mixedCustomPortion.qty, 10) || 0) - 1);
      renderMixedPortionSection();
    });
    els.btnMixedCustomPlus.addEventListener('click', () => {
      if (state.isLocked) return;
      state.mixedCustomPortion.qty = (parseInt(state.mixedCustomPortion.qty, 10) || 0) + 1;
      renderMixedPortionSection();
    });
    els.mixedCustomPortionQty.addEventListener('change', () => {
      if (state.isLocked) return;
      state.mixedCustomPortion.qty = Math.max(0, parseInt(els.mixedCustomPortionQty.value, 10) || 0);
      renderMixedPortionSection();
    });
    els.btnFixMixedPortion.addEventListener('click', () => {
      syncConfirmNamesBackToStep2();
      goToStep(3);
    });
    els.closeCloudErrorModalBtn.addEventListener('click', closeCloudErrorModal);
    els.dismissCloudErrorModalBtn.addEventListener('click', closeCloudErrorModal);
    els.retryFromCloudErrorModalBtn.addEventListener('click', handleReconnect);
    els.btnRetryCloud.addEventListener('click', handleReconnect);
    els.btnBannerChangeCode.addEventListener('click', () => openSetupCodeModal(true));
    els.btnModalChangeCode.addEventListener('click', () => {
      closeCloudErrorModal();
      openSetupCodeModal(true);
    });

    // 首次設定系統連線代碼視窗事件（未設定時不可點背景關閉）
    els.btnSaveSetupCode.addEventListener('click', handleVerifyAndSaveSetupCode);
    els.inputSetupCode.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        handleVerifyAndSaveSetupCode();
      }
    });
    els.btnCancelSetupCode.addEventListener('click', () => {
      if (cfg.getGasId()) closeSetupCodeModal();
    });

    api.onCloudFallback(() => {
      updateConnectionUI(true);
    });

    // 頁籤導覽（含桌面橫列與手機抽屜選單）
    document.querySelectorAll('.nav-tab, .mobile-nav-item').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    document.querySelectorAll('[data-jump-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        switchTab(btn.dataset.jumpTab);
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    });

    // 系統手冊：快速目錄跳轉與圖片點擊放大檢視
    document.querySelectorAll('[data-manual-scroll]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = $(btn.dataset.manualScroll);
        if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    });

    const closeManualLightbox = () => {
      els.manualLightboxModal.classList.add('hidden');
      document.body.style.overflow = '';
    };
    document.querySelectorAll('.manual-shot-card').forEach((card) => {
      card.addEventListener('click', () => {
        const img = card.querySelector('img');
        const cap = card.querySelector('figcaption');
        if (!img) return;
        els.manualLightboxImg.src = img.src;
        els.manualLightboxImg.alt = img.alt || '操作畫面放大檢視';
        els.manualLightboxCaption.textContent = cap ? cap.textContent.replace(/（點圖放大）$/, '') : '操作畫面檢視';
        els.manualLightboxModal.classList.remove('hidden');
        document.body.style.overflow = 'hidden';
      });
    });
    els.closeManualLightboxBtn.addEventListener('click', closeManualLightbox);
    els.manualLightboxModal.addEventListener('click', (e) => {
      if (e.target === els.manualLightboxModal) closeManualLightbox();
    });

    // 返回查詢列表
    els.btnBackToQuery.addEventListener('click', () => {
      switchTab('query', { restoreScrollY: state.queryContext.scrollY });
    });

    // 步驟指示器（五步驟：1 基本資料 → 2 人員名單 → 3 用餐填寫 → 4 茶水點心 → 5 確認儲存）
    [
      els.stepIndicator1,
      els.stepIndicator2,
      els.stepIndicator3,
      els.stepIndicator4,
      els.stepIndicator5
    ].forEach((ind) => {
      ind.addEventListener('click', async () => {
        const target = Number(ind.dataset.step);
        if (target === state.currentStep) return;
        if (target === 3 && state.skipMealStep) {
          showToast('本筆無人用餐，已略過「用餐填寫」步驟', 'info');
          return;
        }
        if (state.currentStep === 5) syncConfirmNamesBackToStep2();

        if (target < state.currentStep) {
          goToStep(target);
          return;
        }
        if (state.currentStep === 1) {
          if (!validateStep1Basic()) return;
          const key = buildCurrentLookupKey();
          if (key !== state.lastLookupKey) {
            setLoading(true, '正在查詢該組既有回報紀錄...');
            try {
              await performLookup('', state.continueMealMode);
            } finally {
              setLoading(false);
            }
          }
          if (target === 2) {
            goToStep(2);
            return;
          }
        }
        if (state.isLocked) {
          goToStep(target);
          return;
        }
        if (target >= 3 && !validateStep2Names()) {
          goToStep(2);
          return;
        }
        if (target >= 4 && !state.skipMealStep && !validateStep3Meal()) {
          goToStep(3);
          return;
        }
        if (target >= 5 && !validateStep4Tea()) {
          goToStep(4);
          return;
        }
        goToStep(target);
      });
    });

    // Tab 1 Combobox（電腦與手機皆統一開啟選擇器彈窗，列出全部項目＋搜尋與自訂輸入）
    setupCombobox({
      inputEl: els.inputApplicant,
      title: '選擇申請人（護淨）',
      getOptions: () => state.lists['申請人'] || [],
      onSelect: (val, isTyping) => handleApplicantChanged(val, isTyping, true)
    });
    setupCombobox({
      inputEl: els.inputGroup,
      title: '選擇組別 / 單位',
      getOptions: () => getGroupOptionsForApplicant(els.inputApplicant.value),
      onSelect: () => handleBasicKeyChanged()
    });
    setupCombobox({
      inputEl: els.inputIdentity,
      title: '選擇身份（或自行輸入）',
      getOptions: () => (state.lists['身份'] || []).filter((x) => x !== '其他'),
      onSelect: () => {}
    });

    // Tab 2 茶水頁 Combobox
    setupCombobox({
      inputEl: els.teaApplicant,
      title: '選擇申請人姓名',
      getOptions: () => state.lists['申請人'] || [],
      onSelect: (val, isTyping) => handleTeaApplicantChanged(val, isTyping, true)
    });
    setupCombobox({
      inputEl: els.teaGroup,
      title: '選擇單位 / 組別',
      getOptions: () => getGroupOptionsForApplicant(els.teaApplicant.value),
      onSelect: () => scheduleTeaLookup()
    });

    // Tab 1 日期（變更時僅更新鎖定狀態並清空已載入舊紀錄殘留，不頻繁打後台，按下一步才查詢）
    const onTab1DateChanged = () => {
      applyDateLockState();
      handleBasicKeyChanged();
    };
    els.inputDate.addEventListener('change', onTab1DateChanged);
    els.btnDateToday.addEventListener('click', () => {
      els.inputDate.value = cfg.getTaipeiNowParts().dateDash;
      onTab1DateChanged();
    });
    els.btnDateTomorrow.addEventListener('click', () => {
      const today = cfg.getTaipeiNowParts().dateDash;
      els.inputDate.value = addDaysToDashDate(today, 1);
      onTab1DateChanged();
    });
    els.btnDateNextDay.addEventListener('click', () => {
      const base = els.inputDate.value || cfg.getTaipeiNowParts().dateDash;
      els.inputDate.value = addDaysToDashDate(base, 1);
      onTab1DateChanged();
    });
    els.btnDateDemo1219.addEventListener('click', () => {
      els.inputDate.value = '2026-12-19';
      onTab1DateChanged();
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
      els.inputTeaNotesStep4.value = '';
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

    // Tab 1 五步驟前後按鈕
    els.btnStep1Next.addEventListener('click', proceedFromStep1ToStep2);
    els.btnStep2Back.addEventListener('click', () => goToStep(1));
    els.btnStep2Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(state.skipMealStep ? 4 : 3);
      if (!validateStep2Names()) return;
      goToStep(state.skipMealStep ? 4 : 3);
    });
    els.btnStep3Back.addEventListener('click', () => goToStep(2));
    els.btnStep3Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(4);
      if (!validateStep3Meal()) return;
      goToStep(4);
    });
    els.btnStep4Back.addEventListener('click', () => goToStep(state.skipMealStep ? 2 : 3));
    els.btnStep4Next.addEventListener('click', () => {
      if (state.isLocked) return goToStep(5);
      if (!validateStep4Tea()) return;
      goToStep(5);
    });
    els.btnStep5Back.addEventListener('click', () => {
      if (!state.isLocked) syncConfirmNamesBackToStep2();
      goToStep(4);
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

    // 查詢分頁、LINE 備餐回報與三合一匯出彈窗
    els.btnRunQuery.addEventListener('click', runQuery);
    els.queryKeyword.addEventListener('input', renderQueryResults);
    els.btnOpenLineReport.addEventListener('click', openLineReportModal);
    els.closeLineReportModalBtn.addEventListener('click', closeLineReportModal);
    els.cancelLineReportModalBtn.addEventListener('click', closeLineReportModal);
    els.lineReportModal.addEventListener('click', (e) => {
      if (e.target === els.lineReportModal) closeLineReportModal();
    });
    els.btnCopyLineReport.addEventListener('click', async () => {
      const ok = await copyTextToClipboard(els.lineReportTextarea.value);
      showToast(ok ? '已複製備餐統計文字，可直接貼上回報！' : '請長按文字框手動複製', ok ? 'success' : 'warn');
    });
    els.btnQueryExportExcel.addEventListener('click', () => {
      openExportModal(els.queryDateFrom.value, els.queryMealType.value);
    });

    els.closeExportModalBtn.addEventListener('click', closeExportModal);
    els.cancelExportModalBtn.addEventListener('click', closeExportModal);
    els.exportModal.addEventListener('click', (e) => {
      if (e.target === els.exportModal) closeExportModal();
    });
    els.exportDate.addEventListener('change', refreshExportPreview);
    els.exportDate.addEventListener('input', refreshExportPreview);
    els.exportMealType.addEventListener('change', refreshExportPreview);
    els.btnExportMealOnly.addEventListener('click', () => runSingleExport('meal'));
    els.btnExportTeaOnly.addEventListener('click', () => runSingleExport('tea'));
    els.btnExportRosterOnly.addEventListener('click', () => runSingleExport('roster'));
    els.confirmExportAllBtn.addEventListener('click', runExportAllThree);
  }

  async function bootstrap() {
    if (els.appVersionText) els.appVersionText.textContent = cfg.APP_VERSION;
    loadCustomSpecialMeals();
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

    if (!cfg.getGasId()) {
      openSetupCodeModal(false);
      return;
    }

    const ok = await initDataFromSource();
    if (ok) restoreUpdateDraftIfAny();
  }

  document.addEventListener('DOMContentLoaded', bootstrap);
})();
