/**
 * 南海寺用餐回報及統計系統 — 主互動控制器
 */
(function () {
  const cfg = window.AppConfig;
  const parser = window.NameParser;
  const api = window.MealAPI;

  // ==================== 系統狀態 ====================
  const state = {
    lists: JSON.parse(JSON.stringify(cfg.DEFAULT_LISTS)),
    applicantGroups: JSON.parse(JSON.stringify(cfg.DEFAULT_APPLICANT_GROUPS)),
    allGroups: [],
    currentStep: 1,
    isLocked: false,
    lockReason: '',

    // 既有紀錄管理
    lookupMatches: [],
    editingRecordId: '',
    editingUpdatedAt: '',
    forceNewBatch: false,

    // 表單目前選取狀態（餐別、飲料需求不預設；餐量預設 1B；送餐地點預設 義工教室）
    selectedMealType: '',
    selectedPortion: '1B',
    selectedLocation: '義工教室',
    selectedNeeds: new Set(),
    selectedDrink: '',

    // 步驟二確認中的名單
    confirmMealNames: [],
    confirmNoMealNames: [],

    // 查詢結果快取
    queryRecords: []
  };

  let lookupTimer = null;

  // ==================== DOM 參照 ====================
  const $ = (id) => document.getElementById(id);

  const els = {
    taipeiClockPill: $('taipeiClockPill'),
    taipeiClockText: $('taipeiClockText'),
    connStatusBtn: $('connStatusBtn'),
    connStatusText: $('connStatusText'),
    cloudErrorBanner: $('cloudErrorBanner'),
    cloudErrorDetail: $('cloudErrorDetail'),
    btnRetryCloud: $('btnRetryCloud'),
    goSettingsFromError: $('goSettingsFromError'),
    demoRibbon: $('demoRibbon'),
    goSettingsFromRibbon: $('goSettingsFromRibbon'),
    openExportModalBtn: $('openExportModalBtn'),

    stepIndicator1: $('stepIndicator1'),
    stepIndicator2: $('stepIndicator2'),
    reportStep1: $('reportStep1'),
    reportStep2: $('reportStep2'),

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

    lockBanner: $('lockBanner'),
    lockBannerText: $('lockBannerText'),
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

    inputIdentity: $('inputIdentity'),
    dropdownIdentity: $('dropdownIdentity'),
    identityOtherWrap: $('identityOtherWrap'),
    inputIdentityOther: $('inputIdentityOther'),
    groupMealType: $('groupMealType'),
    groupPortion: $('groupPortion'),
    groupLocation: $('groupLocation'),
    locationOtherWrap: $('locationOtherWrap'),
    inputLocationOther: $('inputLocationOther'),
    groupNeeds: $('groupNeeds'),
    btnClearNeeds: $('btnClearNeeds'),
    needsOtherWrap: $('needsOtherWrap'),
    inputNeedsOther: $('inputNeedsOther'),
    groupDrink: $('groupDrink'),
    btnClearDrink: $('btnClearDrink'),
    drinkOtherWrap: $('drinkOtherWrap'),
    inputDrinkOther: $('inputDrinkOther'),
    inputUtensils: $('inputUtensils'),
    utensilQuickChips: $('utensilQuickChips'),
    inputNotes: $('inputNotes'),

    btnResetForm: $('btnResetForm'),
    btnNextStep: $('btnNextStep'),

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
    btnBackStep1: $('btnBackStep1'),
    btnSaveReport: $('btnSaveReport'),

    queryDateFrom: $('queryDateFrom'),
    queryDateTo: $('queryDateTo'),
    queryMealType: $('queryMealType'),
    queryKeyword: $('queryKeyword'),
    btnRunQuery: $('btnRunQuery'),
    btnQueryExportExcel: $('btnQueryExportExcel'),
    kpiTotalMeals: $('kpiTotalMeals'),
    kpiPortionBreakdown: $('kpiPortionBreakdown'),
    kpiTotalGroups: $('kpiTotalGroups'),
    kpiLocationBreakdown: $('kpiLocationBreakdown'),
    kpiNoMealCount: $('kpiNoMealCount'),
    kpiTotalPeople: $('kpiTotalPeople'),
    queryResultCount: $('queryResultCount'),
    queryTableBody: $('queryTableBody'),

    openSheetLink: $('openSheetLink'),
    inputGasUrl: $('inputGasUrl'),
    btnSaveGasUrl: $('btnSaveGasUrl'),
    btnRestoreDefaultGas: $('btnRestoreDefaultGas'),
    btnUseDemoMode: $('btnUseDemoMode'),
    btnResetDemoData: $('btnResetDemoData'),
    diagBox: $('diagBox'),

    exportModal: $('exportModal'),
    closeExportModalBtn: $('closeExportModalBtn'),
    cancelExportModalBtn: $('cancelExportModalBtn'),
    exportDate: $('exportDate'),
    exportMealType: $('exportMealType'),
    exportPreviewBox: $('exportPreviewBox'),
    confirmExportExcelBtn: $('confirmExportExcelBtn'),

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

  // ==================== 台灣時間即時鐘與鎖定檢查 ====================
  function updateTaipeiClock() {
    const now = cfg.getTaipeiNowParts();
    const lockedToday = now.hour >= cfg.LOCK_HOUR;
    els.taipeiClockText.textContent = `台灣 ${now.hourStr}:${now.minuteStr}:${now.secondStr} (${lockedToday ? '今日07:00已鎖定' : '今日開放填報'})`;
    els.taipeiClockPill.classList.toggle('locked-now', lockedToday);

    // 若跨越 07:00 邊界即時刷新鎖定狀態
    if (els.inputDate.value) {
      const check = cfg.checkDateLocked(els.inputDate.value);
      if (check.locked !== state.isLocked) {
        applyDateLockState();
      }
    }
  }

  function applyDateLockState() {
    const dateVal = els.inputDate.value;
    els.selectedWeekday.textContent = dateVal ? `(${cfg.getChineseWeekday(dateVal)})` : '';
    const check = cfg.checkDateLocked(dateVal);
    state.isLocked = check.locked;
    state.lockReason = check.reason;

    els.lockBanner.classList.toggle('hidden', !state.isLocked);
    if (state.isLocked) {
      els.lockBannerText.textContent = check.reason;
    }

    // 鎖定時停用除查詢條件（申請人、組別、日期）以外的所有輸入與操作
    const lockedTargets = [
      els.inputMealNames,
      els.inputNoMealNames,
      els.inputIdentity,
      els.inputIdentityOther,
      els.inputLocationOther,
      els.inputNeedsOther,
      els.inputDrinkOther,
      els.inputUtensils,
      els.inputNotes,
      els.btnNextStep,
      els.btnClearNeeds,
      els.btnClearDrink,
      els.btnAddAnotherBatch,
      els.btnDeleteCurrent
    ];
    lockedTargets.forEach((el) => {
      if (el) el.disabled = state.isLocked;
    });

    document.querySelectorAll('#mealDetailsCard .choice-btn, #mealDetailsCard .combo-toggle, #utensilQuickChips .chip-mini').forEach((btn) => {
      btn.disabled = state.isLocked;
    });

    if (state.isLocked && state.currentStep === 2) {
      goToStep(1);
    }
  }

  // ==================== 分頁切換 ====================
  function switchTab(tabName) {
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `tab-${tabName}`);
    });
    if (tabName === 'query') {
      runQuery();
    }
  }

  // ==================== Combobox 元件（下拉＋支援自由輸入非清單值） ====================
  function setupCombobox({ inputEl, dropdownEl, getOptions, onSelect }) {
    const wrapper = inputEl.closest('.combobox');
    const toggleBtn = wrapper.querySelector('.combo-toggle');

    function renderDropdown(filterText = '') {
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
        item.addEventListener('mousedown', (e) => {
          e.preventDefault();
          inputEl.value = item.dataset.val;
          dropdownEl.classList.add('hidden');
          if (onSelect) onSelect(item.dataset.val);
        });
      });
    }

    inputEl.addEventListener('focus', () => {
      if (inputEl.disabled) return;
      renderDropdown(inputEl.value);
    });

    inputEl.addEventListener('input', () => {
      if (inputEl.disabled) return;
      renderDropdown(inputEl.value);
      if (onSelect) onSelect(inputEl.value.trim(), true);
    });

    inputEl.addEventListener('blur', () => {
      setTimeout(() => dropdownEl.classList.add('hidden'), 150);
    });

    toggleBtn.addEventListener('click', () => {
      if (inputEl.disabled) return;
      if (dropdownEl.classList.contains('hidden')) {
        renderDropdown('');
        inputEl.focus();
      } else {
        dropdownEl.classList.add('hidden');
      }
    });
  }

  // ==================== 選項按鈕列渲染 ====================
  function renderSingleButtonGroup(container, options, currentVal, onChange) {
    container.innerHTML = '';
    (options || []).forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${opt === currentVal ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () => {
        if (state.isLocked) return;
        onChange(opt);
        renderSingleButtonGroup(container, options, opt, onChange);
      });
      container.appendChild(btn);
    });
  }

  function renderMultiButtonGroup(container, options, selectedSet, onChange) {
    container.innerHTML = '';
    (options || []).forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${selectedSet.has(opt) ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () => {
        if (state.isLocked) return;
        if (selectedSet.has(opt)) selectedSet.delete(opt);
        else selectedSet.add(opt);
        onChange();
        renderMultiButtonGroup(container, options, selectedSet, onChange);
      });
      container.appendChild(btn);
    });
  }

  function withOtherOption(arr) {
    const base = (arr || []).filter((x) => x !== '其他');
    return [...base, '其他'];
  }

  function syncOtherInputsVisibility() {
    const showIdentityOther = els.inputIdentity.value.trim() === '其他';
    els.identityOtherWrap.classList.toggle('hidden', !showIdentityOther);

    const showLocationOther = state.selectedLocation === '其他';
    els.locationOtherWrap.classList.toggle('hidden', !showLocationOther);

    const showNeedsOther = state.selectedNeeds.has('其他');
    els.needsOtherWrap.classList.toggle('hidden', !showNeedsOther);

    const showDrinkOther = state.selectedDrink === '其他';
    els.drinkOtherWrap.classList.toggle('hidden', !showDrinkOther);
  }

  function resolveIdentityValue() {
    const raw = els.inputIdentity.value.trim();
    if (raw === '其他') return els.inputIdentityOther.value.trim();
    return raw;
  }

  function resolveLocationValue() {
    if (state.selectedLocation === '其他') return els.inputLocationOther.value.trim();
    return state.selectedLocation;
  }

  function resolveDrinkValue() {
    if (state.selectedDrink === '其他') return els.inputDrinkOther.value.trim();
    return state.selectedDrink;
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

  function renderAllOptionGroups() {
    const lists = state.lists;

    // 餐量預設 1B（若清單無 1B 才退回第一項）；餐別與飲料需求維持不預設
    if (!state.selectedPortion) {
      state.selectedPortion = lists['餐量'].includes('1B') ? '1B' : (lists['餐量'][0] || '1B');
    }

    const locationOpts = withOtherOption(lists['送餐地點']);
    const needsOpts = withOtherOption(lists['用餐需求']);
    const drinkOpts = withOtherOption(lists['飲料需求']);

    renderSingleButtonGroup(els.groupMealType, lists['餐別'], state.selectedMealType, (val) => {
      state.selectedMealType = val;
      // 若同日有多筆不同餐別紀錄且未強制新增，切換餐別時自動切換對應既有紀錄
      if (!state.forceNewBatch && state.lookupMatches.length > 0) {
        const matched = state.lookupMatches.find((r) => r.mealType === val);
        if (matched) {
          applyRecordToForm(matched);
        } else {
          clearDetailFieldsOnly(true);
          state.editingRecordId = '';
          state.editingUpdatedAt = '';
          renderLookupBox();
        }
      }
    });

    renderSingleButtonGroup(els.groupPortion, lists['餐量'], state.selectedPortion, (val) => {
      state.selectedPortion = val;
    });

    renderSingleButtonGroup(els.groupLocation, locationOpts, state.selectedLocation, (val) => {
      state.selectedLocation = val;
      syncOtherInputsVisibility();
      if (val === '其他') els.inputLocationOther.focus();
    });

    renderMultiButtonGroup(els.groupNeeds, needsOpts, state.selectedNeeds, () => {
      syncOtherInputsVisibility();
      if (state.selectedNeeds.has('其他') && !els.inputNeedsOther.value.trim()) {
        els.inputNeedsOther.focus();
      }
    });

    renderSingleButtonGroup(els.groupDrink, drinkOpts, state.selectedDrink, (val) => {
      state.selectedDrink = val;
      syncOtherInputsVisibility();
      if (val === '其他') els.inputDrinkOther.focus();
    });

    syncOtherInputsVisibility();

    // 餐具快速點選標籤
    const utensilOpts = lists['餐具需求'] && lists['餐具需求'].length > 0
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
        const textToInsert = (opt.includes('免洗') && mealCnt > 0) ? `${opt}×${mealCnt}` : opt;
        const cur = els.inputUtensils.value.trim();
        if (!cur) {
          els.inputUtensils.value = textToInsert;
        } else if (!cur.includes(opt)) {
          els.inputUtensils.value = `${cur}、${textToInsert}`;
        }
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

    els.btnNextStep.textContent = `下一步：確認名單（用餐 ${mealNames.length} 人 / 不用餐 ${noMealNames.length} 人）→`;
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

  // ==================== 申請人 -> 組別連動與既有紀錄查詢 ====================
  function handleApplicantChanged(applicantName, isTyping) {
    const clean = (applicantName || '').trim();
    const groups = state.applicantGroups[clean] || [];
    if (groups.length > 0) {
      els.groupHint.textContent = `此申請人負責 ${groups.length} 個組別：${groups.join('、')}（亦可自行輸入）`;
      if (!isTyping) {
        localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, clean);
        // 若目前組別空白或不在該申請人負責組別內，且只有一組則自動帶入
        if (groups.length === 1) {
          els.inputGroup.value = groups[0];
        } else if (!els.inputGroup.value.trim()) {
          els.inputGroup.value = groups[0];
        }
      }
    } else if (clean) {
      els.groupHint.textContent = '非「申請人清單」人員，請選擇或自行輸入組別名稱';
    } else {
      els.groupHint.textContent = '選擇申請人後將自動列出負責組別';
    }
    scheduleLookup();
  }

  function getGroupOptionsForCurrentApplicant() {
    const app = els.inputApplicant.value.trim();
    const assigned = state.applicantGroups[app] || [];
    if (assigned.length > 0) return assigned;
    return state.allGroups;
  }

  function scheduleLookup() {
    clearTimeout(lookupTimer);
    lookupTimer = setTimeout(() => {
      performLookup();
    }, 260);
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
        if (preferredRecordId) {
          target = state.lookupMatches.find((r) => r.id === preferredRecordId);
        }
        if (!target && state.selectedMealType) {
          target = state.lookupMatches.find((r) => r.mealType === state.selectedMealType);
        }
        if (!target) {
          target = state.lookupMatches[0];
        }
        applyRecordToForm(target);
      } else {
        state.editingRecordId = '';
        state.editingUpdatedAt = '';
      }
      renderLookupBox();
    } catch (err) {
      showToast(`查詢既有紀錄失敗：${err.message}`, 'error');
    }
  }

  function applyRecordToForm(rec) {
    state.editingRecordId = rec.id || '';
    state.editingUpdatedAt = rec.updatedAt || '';
    state.forceNewBatch = false;

    els.inputMealNames.value = rec.mealNames || '';
    els.inputNoMealNames.value = rec.noMealNames || '';

    // 身份：若不在標準清單中，保留原值或對應「其他」
    const idStd = (state.lists['身份'] || []).filter((x) => x !== '其他');
    const recId = String(rec.identity || '').trim();
    if (recId && !idStd.includes(recId)) {
      els.inputIdentity.value = '其他';
      els.inputIdentityOther.value = recId.replace(/^其他[：:]\s*/, '');
    } else {
      els.inputIdentity.value = recId;
      els.inputIdentityOther.value = '';
    }

    state.selectedMealType = rec.mealType || '';
    state.selectedPortion = rec.portion || '1B';

    // 送餐地點：若不在標準清單中，自動勾選「其他」並帶入文字框
    const locStd = (state.lists['送餐地點'] || []).filter((x) => x !== '其他');
    const recLoc = String(rec.location || '').trim();
    if (recLoc && !locStd.includes(recLoc)) {
      state.selectedLocation = '其他';
      els.inputLocationOther.value = recLoc.replace(/^其他[：:]\s*/, '');
    } else {
      state.selectedLocation = recLoc || '義工教室';
      els.inputLocationOther.value = '';
    }

    // 飲料需求：若不在標準清單中，自動勾選「其他」並帶入文字框
    const drinkStd = (state.lists['飲料需求'] || []).filter((x) => x !== '其他');
    const recDrink = String(rec.drink || '').trim();
    if (recDrink && !drinkStd.includes(recDrink)) {
      state.selectedDrink = '其他';
      els.inputDrinkOther.value = recDrink.replace(/^其他[：:]\s*/, '');
    } else {
      state.selectedDrink = recDrink;
      els.inputDrinkOther.value = '';
    }

    // 用餐需求：非標準項目自動歸入「其他」文字框
    const needsStd = (state.lists['用餐需求'] || []).filter((x) => x !== '其他');
    const rawNeeds = String(rec.needs || '')
      .split(/[、,，;；]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    state.selectedNeeds = new Set();
    const customNeeds = [];
    rawNeeds.forEach((tok) => {
      if (needsStd.includes(tok)) {
        state.selectedNeeds.add(tok);
      } else {
        customNeeds.push(tok.replace(/^其他[：:]\s*/, ''));
      }
    });
    if (customNeeds.length > 0) {
      state.selectedNeeds.add('其他');
      els.inputNeedsOther.value = customNeeds.join('、');
    } else {
      els.inputNeedsOther.value = '';
    }

    els.inputUtensils.value = rec.utensils || '';
    els.inputNotes.value = rec.notes || '';

    renderAllOptionGroups();
    updateNamePreviews();
    renderLookupBox();
  }

  function clearDetailFieldsOnly(keepMealType = false) {
    els.inputMealNames.value = '';
    els.inputNoMealNames.value = '';
    els.inputIdentity.value = '';
    els.inputIdentityOther.value = '';
    if (!keepMealType) state.selectedMealType = '';
    state.selectedPortion = '1B';
    state.selectedLocation = '義工教室';
    els.inputLocationOther.value = '';
    state.selectedNeeds.clear();
    els.inputNeedsOther.value = '';
    state.selectedDrink = '';
    els.inputDrinkOther.value = '';
    els.inputUtensils.value = '';
    els.inputNotes.value = '';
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
      btn.textContent = `${rec.mealType} · ${rec.portion}×${rec.mealCount}人 · ${rec.location || '未選地點'} (${rec.updatedAt || ''})`;
      btn.addEventListener('click', () => {
        applyRecordToForm(rec);
      });
      els.existingRecordPills.appendChild(btn);
    });
  }

  // ==================== 步驟二：確認名單（修改／新增／刪除） ====================
  function goToStep(step) {
    state.currentStep = step;
    els.reportStep1.classList.toggle('hidden', step !== 1);
    els.reportStep2.classList.toggle('hidden', step !== 2);
    els.stepIndicator1.classList.toggle('active', step === 1);
    els.stepIndicator1.classList.toggle('done', step === 2);
    els.stepIndicator2.classList.toggle('active', step === 2);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function handleNextStep() {
    if (state.isLocked) {
      showToast(state.lockReason, 'error');
      return;
    }

    const applicant = els.inputApplicant.value.trim();
    const group = els.inputGroup.value.trim();
    const dateVal = els.inputDate.value;

    if (!applicant) return showToast('請選擇或輸入「申請人」', 'warn');
    if (!group) return showToast('請選擇或輸入「組別」', 'warn');
    if (!dateVal) return showToast('請選擇「用餐日期」', 'warn');

    const mealNames = parser.parseNames(els.inputMealNames.value);
    const noMealNames = parser.parseNames(els.inputNoMealNames.value);

    if (mealNames.length === 0 && noMealNames.length === 0) {
      return showToast('請至少填寫「用餐姓名」或「不用餐姓名」', 'warn');
    }

    if (!state.selectedMealType) {
      return showToast('請選擇「餐別」', 'warn');
    }

    // 檢查四個欄位的「其他」必填文字方塊
    if (els.inputIdentity.value.trim() === '其他' && !els.inputIdentityOther.value.trim()) {
      els.inputIdentityOther.focus();
      return showToast('選擇「身份：其他」時，請填寫其他身份內容（必填）', 'warn');
    }

    if (mealNames.length > 0) {
      if (!state.selectedPortion) return showToast('請選擇「餐量規格」', 'warn');
      if (!state.selectedLocation) return showToast('請選擇「送餐地點」', 'warn');
      if (state.selectedLocation === '其他' && !els.inputLocationOther.value.trim()) {
        els.inputLocationOther.focus();
        return showToast('選擇「送餐地點：其他」時，請填寫送餐地點（必填）', 'warn');
      }
    } else if (state.selectedLocation === '其他' && !els.inputLocationOther.value.trim()) {
      els.inputLocationOther.focus();
      return showToast('選擇「送餐地點：其他」時，請填寫送餐地點（必填）', 'warn');
    }

    if (state.selectedNeeds.has('其他') && !els.inputNeedsOther.value.trim()) {
      els.inputNeedsOther.focus();
      return showToast('選擇「用餐需求：其他」時，請填寫其他用餐需求（必填）', 'warn');
    }

    if (state.selectedDrink === '其他' && !els.inputDrinkOther.value.trim()) {
      els.inputDrinkOther.focus();
      return showToast('選擇「飲料需求：其他」時，請填寫其他飲料需求（必填）', 'warn');
    }

    state.confirmMealNames = mealNames.slice();
    state.confirmNoMealNames = noMealNames.slice();

    renderConfirmStep();
    goToStep(2);
  }

  function renderConfirmStep() {
    els.confirmMealCount.textContent = `${state.confirmMealNames.length} 人`;
    els.confirmNoMealCount.textContent = `${state.confirmNoMealNames.length} 人`;

    // 偵測重複名單（包含同欄重複或同時出現在用餐與不用餐）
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
      container.innerHTML = `<div class="empty-list-msg">目前沒有人員（可使用上方輸入框新增）</div>`;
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
      input.addEventListener('change', () => {
        const val = input.value.trim();
        if (!val) {
          list.splice(idx, 1);
        } else {
          list[idx] = val;
        }
        renderConfirmStep();
      });

      const moveBtn = document.createElement('button');
      moveBtn.type = 'button';
      moveBtn.className = 'icon-btn';
      moveBtn.textContent = kind === 'meal' ? '改不用餐' : '改用餐';
      moveBtn.title = kind === 'meal' ? '移至不用餐名單' : '移至用餐名單';
      moveBtn.addEventListener('click', () => {
        const [moved] = list.splice(idx, 1);
        if (kind === 'meal') state.confirmNoMealNames.push(moved);
        else state.confirmMealNames.push(moved);
        renderConfirmStep();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'icon-btn del';
      delBtn.textContent = '刪除';
      delBtn.addEventListener('click', () => {
        list.splice(idx, 1);
        renderConfirmStep();
      });

      row.append(idxSpan, input, moveBtn, delBtn);
      container.appendChild(row);
    });
  }

  function addPersonToConfirmList(kind) {
    const input = kind === 'meal' ? els.addMealPersonInput : els.addNoMealPersonInput;
    const raw = input.value.trim();
    if (!raw) return;
    const parsed = parser.parseNames(raw);
    const toAdd = parsed.length > 0 ? parsed : [raw];
    if (kind === 'meal') state.confirmMealNames.push(...toAdd);
    else state.confirmNoMealNames.push(...toAdd);
    input.value = '';
    renderConfirmStep();
  }

  function renderConfirmSummary() {
    const slashDate = cfg.toSlashDate(els.inputDate.value);
    const wk = cfg.getChineseWeekday(els.inputDate.value);
    const isUpdate = Boolean(state.editingRecordId && !state.forceNewBatch);
    els.confirmModeBadge.textContent = isUpdate ? '更新既有回報' : '新增回報紀錄';

    const items = [
      ['用餐日期', `${slashDate} (${wk})`],
      ['申請人', els.inputApplicant.value.trim()],
      ['組別', els.inputGroup.value.trim()],
      ['身份', resolveIdentityValue() || '（未填）'],
      ['餐別', state.selectedMealType || '（未選）'],
      ['餐量 × 用餐人數', `${state.selectedPortion} × ${state.confirmMealNames.length} 人`],
      ['不用餐人數', `${state.confirmNoMealNames.length} 人`],
      ['送餐地點', resolveLocationValue() || '（未選）'],
      ['用餐需求', resolveNeedsValue() || '無'],
      ['飲料需求', resolveDrinkValue() || '未選'],
      ['餐具需求', els.inputUtensils.value.trim() || '無'],
      ['備註(包裝與特殊需求)', els.inputNotes.value.trim() || '無']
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

    // 清除空字串項目
    const cleanMeal = state.confirmMealNames.map((s) => s.trim()).filter(Boolean);
    const cleanNoMeal = state.confirmNoMealNames.map((s) => s.trim()).filter(Boolean);

    if (cleanMeal.length === 0 && cleanNoMeal.length === 0) {
      return showToast('用餐與不用餐名單皆為空，無法儲存', 'warn');
    }
    const resolvedLocation = resolveLocationValue();
    if (cleanMeal.length > 0 && !resolvedLocation) {
      return showToast('有用餐人員時請返回選擇或填寫「送餐地點」', 'warn');
    }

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
      mealType: state.selectedMealType,
      portion: state.selectedPortion,
      needs: resolveNeedsValue(),
      location: resolvedLocation,
      drink: resolveDrinkValue(),
      utensils: els.inputUtensils.value.trim(),
      notes: els.inputNotes.value.trim()
    };

    setLoading(true, api.isCloudMode() ? '正在儲存至 Google Sheet...' : '正在儲存至本機暫存...');
    try {
      const res = await api.saveRecord(record, state.forceNewBatch);
      localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, record.applicant);

      // 同步回步驟一文字框並重新查詢確認最後異動時間
      els.inputMealNames.value = record.mealNames;
      els.inputNoMealNames.value = record.noMealNames;
      updateNamePreviews();
      goToStep(1);
      await performLookup(res.id);
      if (res.savedLocally) {
        showToast(`已暫存於本機模式！最後異動時間：${res.updatedAt}`, 'warn');
      } else {
        showToast(`儲存成功！最後異動時間：${res.updatedAt}`, 'success');
      }
    } catch (err) {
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
      `確定要刪除這筆回報紀錄嗎？\n日期：${cfg.toSlashDate(els.inputDate.value)}\n組別：${els.inputGroup.value}\n餐別：${state.selectedMealType}`
    );
    if (!ok) return;

    setLoading(true, '正在刪除紀錄...');
    try {
      await api.deleteRecord(state.editingRecordId, els.inputDate.value);
      clearDetailFieldsOnly();
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      await performLookup();
      showToast('已刪除該筆用餐回報', 'success');
    } catch (err) {
      showToast(`刪除失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== 多日期查詢與統計 ====================
  async function runQuery() {
    const fromVal = els.queryDateFrom.value;
    const toVal = els.queryDateTo.value || fromVal;
    const mealType = els.queryMealType.value;

    setLoading(true, '正在查詢回報資料...');
    try {
      const res = await api.queryRecords(fromVal, toVal, mealType);
      state.queryRecords = res.records || [];
      renderQueryResults();
    } catch (err) {
      showToast(`查詢失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  function renderQueryResults() {
    const kw = els.queryKeyword.value.trim().toLowerCase();
    const list = state.queryRecords.filter((r) => {
      if (!kw) return true;
      const hay = `${r.applicant} ${r.group} ${r.location} ${r.mealNames} ${r.noMealNames} ${r.notes} ${r.utensils} ${r.needs}`.toLowerCase();
      return hay.includes(kw);
    });

    // 計算統計 KPI
    const portionMap = { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 };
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
        const pKey = portionMap.hasOwnProperty(r.portion) ? r.portion : '1B';
        portionMap[pKey] += mc;
        const loc = r.location || '未選';
        locMap[loc] = (locMap[loc] || 0) + mc;
      }
    });

    els.kpiTotalMeals.textContent = totalMeals;
    const pParts = Object.entries(portionMap)
      .filter(([, v]) => v > 0)
      .map(([k, v]) => `${k}×${v}`);
    els.kpiPortionBreakdown.textContent = pParts.length ? pParts.join('、') : '尚無用餐紀錄';

    els.kpiTotalGroups.textContent = `${mealBatchCount} / ${list.length}`;
    const locParts = Object.entries(locMap).map(([k, v]) => `${k}:${v}`);
    els.kpiLocationBreakdown.textContent = locParts.length ? locParts.slice(0, 4).join(' · ') : '--';

    els.kpiNoMealCount.textContent = totalNoMeals;
    els.kpiTotalPeople.textContent = totalMeals + totalNoMeals;
    els.queryResultCount.textContent = `共 ${list.length} 筆紀錄`;

    if (list.length === 0) {
      els.queryTableBody.innerHTML = `<tr><td colspan="11" class="empty-cell">查無符合條件的回報紀錄</td></tr>`;
      return;
    }

    // 依日期降序、地點排序
    const sorted = list.slice().sort((a, b) => {
      if (a.date !== b.date) return b.date.localeCompare(a.date);
      return (a.location || '').localeCompare(b.location || '');
    });

    els.queryTableBody.innerHTML = '';
    sorted.forEach((rec) => {
      const tr = document.createElement('tr');
      const extras = [rec.needs, rec.utensils, rec.drink && rec.drink !== '無' ? `飲:${rec.drink}` : '']
        .filter(Boolean)
        .join(' / ');
      const locked = cfg.checkDateLocked(rec.date).locked;

      tr.innerHTML = `
        <td>${escapeHtml(rec.date)}</td>
        <td>${escapeHtml(rec.mealType)}</td>
        <td>${escapeHtml(rec.location || '-')}</td>
        <td><strong>${escapeHtml(rec.group)}</strong></td>
        <td>${escapeHtml(rec.applicant)}</td>
        <td>${rec.mealCount > 0 ? `<span class="badge-portion">${escapeHtml(rec.portion)} × ${rec.mealCount}</span>` : '-'}</td>
        <td>${rec.noMealCount > 0 ? `${rec.noMealCount} 人` : '-'}</td>
        <td>${escapeHtml(extras || '-')}</td>
        <td>${escapeHtml(rec.notes || '-')}</td>
        <td>${escapeHtml(rec.updatedAt || '-')}</td>
        <td><button type="button" class="btn btn-sm btn-outline btn-jump-rec">${locked ? '檢視' : '編輯'}</button></td>
      `;

      tr.querySelector('.btn-jump-rec').addEventListener('click', async () => {
        els.inputApplicant.value = rec.applicant;
        els.inputGroup.value = rec.group;
        els.inputDate.value = cfg.toDashDate(rec.date);
        handleApplicantChanged(rec.applicant, true);
        applyDateLockState();
        switchTab('report');
        goToStep(1);
        await performLookup(rec.id);
      });

      els.queryTableBody.appendChild(tr);
    });
  }

  // ==================== 匯出當日用餐 Excel 彈窗 ====================
  async function openExportModal(presetDashDate, presetMealType) {
    const defaultDate =
      presetDashDate ||
      (!api.isCloudMode() ? '2026-12-19' : els.inputDate.value || cfg.getTaipeiNowParts().dateDash);
    els.exportDate.value = defaultDate;
    els.exportMealType.value = presetMealType || '午齋';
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
    els.exportPreviewBox.textContent = '正在統計當日回報資料...';
    try {
      const res = await api.queryRecords(d, d, mt);
      const records = (res.records || []).filter((r) => Number(r.mealCount || 0) > 0);
      const total = records.reduce((acc, r) => acc + Number(r.mealCount || 0), 0);
      const agg = window.MealExcelExporter.aggregateRecords(records);
      const wk = cfg.getChineseWeekday(d);

      if (records.length === 0) {
        els.exportPreviewBox.innerHTML = `
          <strong>${cfg.toSlashDate(d)} (${wk}) ${escapeHtml(mt)}</strong><br/>
          目前尚無用餐回報紀錄（仍可匯出空白標準格式表格供人工補填）。
        `;
      } else {
        const portionSum = { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 };
        agg.forEach((row) => {
          Object.keys(portionSum).forEach((k) => { portionSum[k] += row.counts[k] || 0; });
        });
        const pText = Object.entries(portionSum)
          .filter(([, v]) => v > 0)
          .map(([k, v]) => `${k}×${v}`)
          .join('、');
        els.exportPreviewBox.innerHTML = `
          <strong>${cfg.toSlashDate(d)} (${wk}) ${escapeHtml(mt)}</strong><br/>
          共 <strong>${agg.length} 組</strong>、總計 <strong>${total} 份</strong>（${escapeHtml(pText)}）
        `;
      }
    } catch (err) {
      els.exportPreviewBox.textContent = `預覽讀取失敗：${err.message}`;
    }
  }

  async function handleConfirmExportExcel() {
    const d = els.exportDate.value;
    const mt = els.exportMealType.value;
    if (!d) return showToast('請先選擇匯出日期', 'warn');

    setLoading(true, '正在產生 Excel 配送明細表...');
    try {
      const res = await api.queryRecords(d, d, mt);
      const filename = await window.MealExcelExporter.downloadDailyMealExcel({
        dateStr: cfg.toSlashDate(d),
        mealType: mt,
        records: res.records || []
      });
      closeExportModal();
      showToast(`已成功匯出：${filename}`, 'success');
    } catch (err) {
      showToast(`匯出 Excel 失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  // ==================== 連線初始化與設定 ====================
  function updateConnectionBadges() {
    const conn = api.getConnectionState();
    els.connStatusBtn.classList.remove('cloud', 'demo', 'fallback');

    if (conn.mode === 'cloud') {
      els.connStatusBtn.classList.add('cloud');
      els.connStatusText.textContent = '☁️ 已連線 Google Sheet';
      els.cloudErrorBanner.classList.add('hidden');
      els.demoRibbon.classList.add('hidden');
      els.btnDateDemo1219.classList.add('hidden');
    } else if (conn.mode === 'fallback-local') {
      els.connStatusBtn.classList.add('fallback');
      els.connStatusText.textContent = '⚠️ 連線異常（本機模式）';
      els.cloudErrorDetail.textContent = `錯誤訊息：${conn.cloudError || '無法連線'}。目前系統已切換至本機模式，資料暫存於本機瀏覽器。`;
      els.cloudErrorBanner.classList.remove('hidden');
      els.demoRibbon.classList.add('hidden');
      els.btnDateDemo1219.classList.remove('hidden');
    } else {
      els.connStatusBtn.classList.add('demo');
      els.connStatusText.textContent = '🧪 本機測試模式';
      els.cloudErrorBanner.classList.add('hidden');
      els.demoRibbon.classList.remove('hidden');
      els.btnDateDemo1219.classList.remove('hidden');
    }
  }

  async function initDataFromSource(showDiagnostic = false) {
    setLoading(true, '正在連線 Google Sheet 並載入清單...');
    try {
      const data = await api.fetchInit();
      updateConnectionBadges();

      state.lists = { ...cfg.DEFAULT_LISTS, ...(data.lists || {}) };
      state.applicantGroups = data.applicantGroups || {};
      state.allGroups = data.allGroups || [];

      // 同步查詢頁的餐別下拉選單
      const mealTypes = state.lists['餐別'] || cfg.DEFAULT_LISTS['餐別'];
      els.queryMealType.innerHTML =
        `<option value="全部">全部餐別</option>` +
        mealTypes.map((m) => `<option value="${escapeHtml(m)}" ${m === '午齋' ? 'selected' : ''}>${escapeHtml(m)}</option>`).join('');
      els.exportMealType.innerHTML = mealTypes
        .map((m) => `<option value="${escapeHtml(m)}" ${m === '午齋' ? 'selected' : ''}>${escapeHtml(m)}</option>`)
        .join('');

      renderAllOptionGroups();
      handleApplicantChanged(els.inputApplicant.value, true);

      if (data.fallbackFromCloud) {
        if (showDiagnostic) {
          els.diagBox.classList.remove('hidden');
          els.diagBox.classList.add('err');
          els.diagBox.innerHTML = `<strong>⚠️ 雲端連線異常，已自動切換至本機模式</strong><br/>原因：${escapeHtml(data.cloudError)}<br/>請確認 Apps Script 已部署為「網路應用程式」且誰可以存取為「所有人」。`;
        }
      } else if (showDiagnostic && data.sheetStatus) {
        els.diagBox.classList.remove('hidden', 'err');
        els.diagBox.innerHTML = `
          <strong>✅ Google Sheet 連線成功！</strong><br/>
          試算表名稱：${escapeHtml(data.sheetStatus.spreadsheetName)}<br/>
          工作表狀態：清單（${data.sheetStatus.listsSheet ? '已讀取' : '使用預設'}）、申請人清單（${data.sheetStatus.applicantsSheet ? '已讀取' : '尚未建立'}）、用餐回報（${data.sheetStatus.reportsSheet ? '已就緒' : '首次儲存時自動建立'}）<br/>
          伺服器台灣時間：${escapeHtml(data.server.serverTime)}
        `;
      }
    } catch (err) {
      updateConnectionBadges();
      showToast(`載入清單失敗：${err.message}`, 'error');
      if (showDiagnostic) {
        els.diagBox.classList.remove('hidden');
        els.diagBox.classList.add('err');
        els.diagBox.innerHTML = `<strong>❌ 連線失敗</strong><br/>${escapeHtml(err.message)}`;
      }
    } finally {
      setLoading(false);
    }
  }

  // ==================== 事件綁定與啟動 ====================
  function bindEvents() {
    // 頁籤導覽
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    document.querySelectorAll('[data-jump-tab]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.jumpTab));
    });
    els.connStatusBtn.addEventListener('click', () => switchTab('settings'));
    els.goSettingsFromRibbon.addEventListener('click', () => switchTab('settings'));
    els.goSettingsFromError.addEventListener('click', () => switchTab('settings'));
    els.btnRetryCloud.addEventListener('click', async () => {
      api.resetCloudFallback();
      await initDataFromSource(false);
      if (api.isCloudMode()) {
        showToast('已重新連線至 Google Sheet！', 'success');
      }
    });

    // 監聽執行中途發生雲端連線異常，立即顯示頂部警告並切換本機模式
    api.onCloudFallback((errMsg) => {
      updateConnectionBadges();
      showToast(`Google Sheet 連線異常，已自動切換為本機模式（${errMsg}）`, 'error');
    });

    // Combobox 綁定
    setupCombobox({
      inputEl: els.inputApplicant,
      dropdownEl: els.dropdownApplicant,
      getOptions: () => state.lists['申請人'] || [],
      onSelect: (val, isTyping) => handleApplicantChanged(val, isTyping)
    });

    setupCombobox({
      inputEl: els.inputGroup,
      dropdownEl: els.dropdownGroup,
      getOptions: () => getGroupOptionsForCurrentApplicant(),
      onSelect: () => scheduleLookup()
    });

    setupCombobox({
      inputEl: els.inputIdentity,
      dropdownEl: els.dropdownIdentity,
      getOptions: () => withOtherOption(state.lists['身份'] || []),
      onSelect: (val) => {
        syncOtherInputsVisibility();
        if (val === '其他') els.inputIdentityOther.focus();
      }
    });

    // 日期事件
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

    // 同日新增另一筆 / 刪除
    els.btnAddAnotherBatch.addEventListener('click', () => {
      if (state.isLocked) return;
      state.forceNewBatch = true;
      state.editingRecordId = '';
      state.editingUpdatedAt = '';
      clearDetailFieldsOnly();
      renderLookupBox();
      showToast('已切換為新增同日另一筆回報（例如不同餐別或不同餐量）', 'info');
    });

    els.btnDeleteCurrent.addEventListener('click', handleDeleteCurrent);

    // 姓名即時解析
    els.inputMealNames.addEventListener('input', updateNamePreviews);
    els.inputNoMealNames.addEventListener('input', updateNamePreviews);

    // 清除用餐需求 / 飲料需求
    els.btnClearNeeds.addEventListener('click', () => {
      state.selectedNeeds.clear();
      els.inputNeedsOther.value = '';
      renderAllOptionGroups();
    });

    els.btnClearDrink.addEventListener('click', () => {
      state.selectedDrink = '';
      els.inputDrinkOther.value = '';
      renderAllOptionGroups();
    });

    // 重置表單（恢復預設：餐別不預設、飲料不預設、餐量 1B、送餐地點 義工教室）
    els.btnResetForm.addEventListener('click', () => {
      clearDetailFieldsOnly(false);
      state.forceNewBatch = false;
      showToast('已清除表單內容', 'info');
    });

    // 步驟一 -> 步驟二 -> 儲存
    els.btnNextStep.addEventListener('click', handleNextStep);
    els.btnBackStep1.addEventListener('click', () => {
      // 返回步驟一時同步保留在步驟二修改過的名單
      els.inputMealNames.value = parser.joinNames(state.confirmMealNames);
      els.inputNoMealNames.value = parser.joinNames(state.confirmNoMealNames);
      updateNamePreviews();
      goToStep(1);
    });
    els.btnSaveReport.addEventListener('click', handleSaveReport);

    // 步驟二新增人員
    els.btnAddMealPerson.addEventListener('click', () => addPersonToConfirmList('meal'));
    els.addMealPersonInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        addPersonToConfirmList('meal');
      }
    });
    els.btnAddNoMealPerson.addEventListener('click', () => addPersonToConfirmList('nomeal'));
    els.addNoMealPersonInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        addPersonToConfirmList('nomeal');
      }
    });

    // 查詢分頁
    els.btnRunQuery.addEventListener('click', runQuery);
    els.queryKeyword.addEventListener('input', renderQueryResults);
    els.btnQueryExportExcel.addEventListener('click', () => {
      const mt = els.queryMealType.value === '全部' ? '午齋' : els.queryMealType.value;
      openExportModal(els.queryDateFrom.value, mt);
    });

    // 匯出彈窗
    els.openExportModalBtn.addEventListener('click', () => openExportModal());
    els.closeExportModalBtn.addEventListener('click', closeExportModal);
    els.cancelExportModalBtn.addEventListener('click', closeExportModal);
    els.exportModal.addEventListener('click', (e) => {
      if (e.target === els.exportModal) closeExportModal();
    });
    els.exportDate.addEventListener('change', refreshExportPreview);
    els.exportMealType.addEventListener('change', refreshExportPreview);
    els.confirmExportExcelBtn.addEventListener('click', handleConfirmExportExcel);

    // 連線設定
    els.openSheetLink.href = cfg.SPREADSHEET_URL;
    els.inputGasUrl.value = cfg.getGasUrl();

    els.btnSaveGasUrl.addEventListener('click', async () => {
      const url = els.inputGasUrl.value.trim();
      if (url && !/^https:\/\/script\.google\.com\/macros\/s\//.test(url)) {
        showToast('網址格式應為 https://script.google.com/macros/s/.../exec', 'warn');
      }
      cfg.setGasUrl(url);
      api.resetCloudFallback();
      await initDataFromSource(true);
      if (url && api.isCloudMode()) showToast('已儲存並完成連線測試', 'success');
    });

    els.btnRestoreDefaultGas.addEventListener('click', async () => {
      const defUrl = cfg.resetGasUrlToDefault();
      els.inputGasUrl.value = defUrl;
      api.resetCloudFallback();
      await initDataFromSource(true);
      if (api.isCloudMode()) showToast('已恢復系統預設 GAS 連線網址', 'success');
    });

    els.btnUseDemoMode.addEventListener('click', async () => {
      cfg.setGasUrl('');
      api.resetCloudFallback();
      els.inputGasUrl.value = '';
      els.diagBox.classList.add('hidden');
      await initDataFromSource(false);
      showToast('已手動切換為本機測試模式', 'info');
    });

    els.btnResetDemoData.addEventListener('click', () => {
      api.resetDemoData();
      showToast('已重置 12/19 範例示範資料', 'success');
      runQuery();
    });
  }

  async function bootstrap() {
    bindEvents();

    // 初始化日期（填報頁預設為可編輯日期，查詢頁在測試模式預設 12/19 方便檢視）
    els.inputDate.value = cfg.getDefaultEditableDashDate();
    const defaultQueryDate = api.isCloudMode() ? cfg.getTaipeiNowParts().dateDash : '2026-12-19';
    els.queryDateFrom.value = defaultQueryDate;
    els.queryDateTo.value = defaultQueryDate;

    // 恢復上次選擇的申請人
    const lastApp = localStorage.getItem(cfg.STORAGE_KEYS.LAST_APPLICANT);
    if (lastApp) els.inputApplicant.value = lastApp;

    updateTaipeiClock();
    setInterval(updateTaipeiClock, 1000);
    applyDateLockState();
    updateNamePreviews();

    await initDataFromSource(false);
    if (els.inputApplicant.value && els.inputGroup.value) {
      await performLookup();
    }
  }

  document.addEventListener('DOMContentLoaded', bootstrap);
})();
