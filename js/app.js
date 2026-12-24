/**
 * 南海寺用餐回報及統計系統 — 主互動控制器（四步驟精靈版）
 */
(function () {
  const cfg = window.AppConfig;
  const parser = window.NameParser;
  const api = window.MealAPI;

  const EXCLUSIVE_DRINKS = ['當日茶水', '無'];

  // ==================== 系統狀態 ====================
  const state = {
    lists: JSON.parse(JSON.stringify(cfg.DEFAULT_LISTS)),
    applicantGroups: JSON.parse(JSON.stringify(cfg.DEFAULT_APPLICANT_GROUPS)),
    allGroups: [],

    currentStep: 1,
    skipMealStep: false,
    isLocked: false,
    lockReason: '',

    // 既有紀錄管理
    lookupMatches: [],
    editingRecordId: '',
    editingUpdatedAt: '',
    forceNewBatch: false,

    // 表單目前選取狀態（餐別、飲料不預設；餐量預設 1B；送餐地點預設 義工教室）
    selectedMealType: '',
    selectedPortion: '1B',
    selectedLocation: '義工教室',
    selectedNeeds: new Set(),
    selectedDrinks: new Set(),
    drinkQuantities: {}, // { drinkKey: number (單位 B) }

    // 步驟 4 確認中的名單
    confirmMealNames: [],
    confirmNoMealNames: [],

    // 多日期查詢快取與返回上下文
    queryRecords: [],
    queryHasLoaded: false,
    queryContext: {
      active: false,
      scrollY: 0,
      dirty: false,
      visibleCount: 0,
      label: ''
    }
  };

  let lookupTimer = null;
  let activeSheetConfig = null;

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
    openExportModalBtn: $('openExportModalBtn'),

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
    groupDrink: $('groupDrink'),
    btnClearDrink: $('btnClearDrink'),
    drinkOtherWrap: $('drinkOtherWrap'),
    inputDrinkOther: $('inputDrinkOther'),
    drinkQtyList: $('drinkQtyList'),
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

    pickerSheetModal: $('pickerSheetModal'),
    pickerSheetTitle: $('pickerSheetTitle'),
    closePickerSheetBtn: $('closePickerSheetBtn'),
    pickerSheetSearch: $('pickerSheetSearch'),
    pickerSheetList: $('pickerSheetList'),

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

  function isMobileViewport() {
    return window.innerWidth <= 768;
  }

  function formatQtyNumber(num) {
    const n = Number(num);
    if (!isFinite(n) || n <= 0) return '1';
    return Number.isInteger(n) ? String(n) : String(Math.round(n * 100) / 100);
  }

  // ==================== 台灣時間即時鐘與鎖定檢查 ====================
  function updateTaipeiClock() {
    const now = cfg.getTaipeiNowParts();
    const lockedToday = now.hour >= cfg.LOCK_HOUR;
    els.taipeiClockText.textContent = `台灣 ${now.hourStr}:${now.minuteStr}:${now.secondStr} (${lockedToday ? '今日07:00已鎖定' : '今日開放'})`;
    els.taipeiClockPill.classList.toggle('locked-now', lockedToday);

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

    // 鎖定時停用所有資料異動欄位（保留申請人、組別、日期及步驟檢視按鈕）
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
      els.inputNotesStep3,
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
        '#mealDetailsCard .choice-btn, #drinkDetailsCard .choice-btn, #utensilQuickChips .chip-mini, #drinkQtyList .qty-btn, #drinkQtyList .qty-input, #drinkQtyList .icon-btn, .identity-row-wrap .combo-toggle'
      )
      .forEach((el) => {
        el.disabled = state.isLocked;
      });
  }

  // ==================== 分頁切換與返回查詢上下文 ====================
  function updateBackToQueryBar() {
    const show = state.queryContext.active;
    els.backToQueryBar.classList.toggle('hidden', !show);
    if (show) {
      els.btnBackToQuery.textContent = `← 返回多日期查詢結果（共 ${state.queryContext.visibleCount} 筆）`;
      els.backToQueryInfo.textContent = state.queryContext.label || '可隨時返回原查詢列表繼續檢視';
    }
  }

  function switchTab(tabName, opts = {}) {
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `tab-${tabName}`);
    });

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

  // ==================== 選項與飲料數量（B）渲染 ====================
  function withOtherOption(arr) {
    const base = (arr || []).filter((x) => x !== '其他');
    return [...base, '其他'];
  }

  function syncOtherInputsVisibility() {
    els.identityOtherWrap.classList.toggle('hidden', els.inputIdentity.value.trim() !== '其他');
    els.locationOtherWrap.classList.toggle('hidden', state.selectedLocation !== '其他');
    els.needsOtherWrap.classList.toggle('hidden', !state.selectedNeeds.has('其他'));
    els.drinkOtherWrap.classList.toggle('hidden', !state.selectedDrinks.has('其他'));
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

  /**
   * 將多選飲料＋各飲料數量（單位 B）格式化為寫入試算表的字串
   * 例如：「常溫開水 1B、熱開水 0.5B、冰的運動飲料 1B」
   */
  function resolveDrinkValue() {
    const items = [];
    state.selectedDrinks.forEach((key) => {
      if (key === '無') {
        items.push('無');
        return;
      }
      const displayName = key === '其他' ? els.inputDrinkOther.value.trim() : key;
      if (!displayName) return;
      const qty = formatQtyNumber(state.drinkQuantities[key] || 1);
      items.push(`${displayName} ${qty}B`);
    });
    return items.join('、');
  }

  /**
   * 從試算表字串還原多選飲料與各飲料數量 B
   */
  function parseDrinksIntoState(rawDrinkStr) {
    state.selectedDrinks = new Set();
    state.drinkQuantities = {};
    els.inputDrinkOther.value = '';

    const raw = String(rawDrinkStr || '').trim();
    if (!raw) return;

    const stdDrinks = (state.lists['飲料需求'] || []).filter((x) => x !== '其他');
    const tokens = raw
      .split(/[、,，;；]+/)
      .map((s) => s.trim())
      .filter(Boolean);

    const customNames = [];
    let customQty = 1;

    tokens.forEach((tok) => {
      if (tok === '無') {
        state.selectedDrinks.add('無');
        return;
      }
      // 拆出尾端數量（例如「常溫開水 1.5B」或「常溫開水1B」）
      let namePart = tok;
      let qtyPart = 1;
      const m = tok.match(/^(.+?)\s*(\d+(?:\.\d+)?)\s*[Bb]$/);
      if (m) {
        namePart = m[1].trim();
        qtyPart = Number(m[2]) || 1;
      }

      if (stdDrinks.includes(namePart)) {
        state.selectedDrinks.add(namePart);
        state.drinkQuantities[namePart] = qtyPart;
      } else {
        customNames.push(namePart.replace(/^其他[：:]\s*/, ''));
        customQty = qtyPart;
      }
    });

    if (customNames.length > 0) {
      state.selectedDrinks.add('其他');
      els.inputDrinkOther.value = customNames.join('、');
      state.drinkQuantities['其他'] = customQty;
    }
  }

  function toggleDrinkSelection(opt) {
    if (state.isLocked) return;
    if (state.selectedDrinks.has(opt)) {
      state.selectedDrinks.delete(opt);
      delete state.drinkQuantities[opt];
    } else {
      // 互斥規則：當日茶水／無 與其他飲料互斥，其餘飲料可複選
      if (EXCLUSIVE_DRINKS.includes(opt)) {
        state.selectedDrinks.clear();
        state.drinkQuantities = {};
      } else {
        EXCLUSIVE_DRINKS.forEach((ex) => {
          state.selectedDrinks.delete(ex);
          delete state.drinkQuantities[ex];
        });
      }
      state.selectedDrinks.add(opt);
      if (opt !== '無' && !state.drinkQuantities[opt]) {
        state.drinkQuantities[opt] = 1;
      }
    }
    renderDrinkSection();
    if (opt === '其他' && state.selectedDrinks.has('其他') && !els.inputDrinkOther.value.trim()) {
      els.inputDrinkOther.focus();
    }
  }

  function renderDrinkQtyList() {
    const activeDrinks = Array.from(state.selectedDrinks).filter((d) => d !== '無');
    if (activeDrinks.length === 0) {
      const msg = state.selectedDrinks.has('無')
        ? '已選擇「無」飲料需求，無需填寫數量。'
        : '尚未選擇飲料（茶水飲料為選填，若無需求可直接點「下一步」）';
      els.drinkQtyList.innerHTML = `<div class="drink-qty-empty">${msg}</div>`;
      return;
    }

    els.drinkQtyList.innerHTML = '';
    activeDrinks.forEach((key) => {
      const qty = state.drinkQuantities[key] || 1;
      const label = key === '其他' ? (els.inputDrinkOther.value.trim() || '其他飲料') : key;

      const row = document.createElement('div');
      row.className = 'drink-qty-row';

      const nameEl = document.createElement('div');
      nameEl.className = 'drink-qty-name';
      nameEl.textContent = label;

      const controls = document.createElement('div');
      controls.className = 'drink-qty-controls';

      const stepper = document.createElement('div');
      stepper.className = 'qty-stepper';

      const minusBtn = document.createElement('button');
      minusBtn.type = 'button';
      minusBtn.className = 'qty-btn';
      minusBtn.textContent = '−';
      minusBtn.disabled = state.isLocked;
      minusBtn.addEventListener('click', () => {
        const next = Math.max(0.5, Math.round(((state.drinkQuantities[key] || 1) - 0.5) * 10) / 10);
        state.drinkQuantities[key] = next;
        renderDrinkQtyList();
      });

      const qtyInput = document.createElement('input');
      qtyInput.type = 'number';
      qtyInput.className = 'qty-input';
      qtyInput.step = '0.5';
      qtyInput.min = '0.5';
      qtyInput.value = formatQtyNumber(qty);
      qtyInput.disabled = state.isLocked;
      qtyInput.addEventListener('change', () => {
        const parsed = parseFloat(qtyInput.value);
        state.drinkQuantities[key] = !isNaN(parsed) && parsed > 0 ? parsed : 1;
        qtyInput.value = formatQtyNumber(state.drinkQuantities[key]);
      });

      const unitSpan = document.createElement('span');
      unitSpan.className = 'qty-unit';
      unitSpan.textContent = 'B';

      const plusBtn = document.createElement('button');
      plusBtn.type = 'button';
      plusBtn.className = 'qty-btn';
      plusBtn.textContent = '＋';
      plusBtn.disabled = state.isLocked;
      plusBtn.addEventListener('click', () => {
        const next = Math.round(((state.drinkQuantities[key] || 1) + 0.5) * 10) / 10;
        state.drinkQuantities[key] = next;
        renderDrinkQtyList();
      });

      stepper.append(minusBtn, qtyInput, unitSpan, plusBtn);

      // 快速點選 0.5B / 1B / 1.5B / 2B
      [0.5, 1, 1.5, 2].forEach((preset) => {
        const pBtn = document.createElement('button');
        pBtn.type = 'button';
        pBtn.className = 'chip-mini';
        pBtn.textContent = `${preset}B`;
        pBtn.disabled = state.isLocked;
        pBtn.addEventListener('click', () => {
          state.drinkQuantities[key] = preset;
          renderDrinkQtyList();
        });
        controls.appendChild(pBtn);
      });

      const rmBtn = document.createElement('button');
      rmBtn.type = 'button';
      rmBtn.className = 'icon-btn del';
      rmBtn.textContent = '移除';
      rmBtn.disabled = state.isLocked;
      rmBtn.addEventListener('click', () => {
        state.selectedDrinks.delete(key);
        delete state.drinkQuantities[key];
        renderDrinkSection();
      });

      controls.prepend(stepper);
      controls.appendChild(rmBtn);
      row.append(nameEl, controls);
      els.drinkQtyList.appendChild(row);
    });
  }

  function renderDrinkSection() {
    const drinkOpts = withOtherOption(state.lists['飲料需求']);
    els.groupDrink.innerHTML = '';
    drinkOpts.forEach((opt) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `choice-btn ${state.selectedDrinks.has(opt) ? 'active' : ''}`;
      btn.textContent = opt;
      btn.disabled = state.isLocked;
      btn.addEventListener('click', () => toggleDrinkSelection(opt));
      els.groupDrink.appendChild(btn);
    });
    syncOtherInputsVisibility();
    renderDrinkQtyList();
  }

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

  function renderAllOptionGroups() {
    const lists = state.lists;

    if (!state.selectedPortion) {
      state.selectedPortion = lists['餐量'].includes('1B') ? '1B' : (lists['餐量'][0] || '1B');
    }

    const locationOpts = withOtherOption(lists['送餐地點']);
    const needsOpts = withOtherOption(lists['用餐需求']);

    renderSingleButtonGroup(els.groupMealType, lists['餐別'], state.selectedMealType, (val) => {
      state.selectedMealType = val;
      if (!state.forceNewBatch && state.lookupMatches.length > 0) {
        const matched = state.lookupMatches.find((r) => r.mealType === val);
        if (matched) {
          applyRecordToForm(matched);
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

    renderDrinkSection();

    // 餐具快速點選標籤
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

    state.skipMealStep = mealNames.length === 0 && noMealNames.length > 0;
    els.stepIndicator2.classList.toggle('skipped', state.skipMealStep);

    if (mealNames.length > 0) {
      els.btnStep1Next.textContent = `下一步：用餐填寫（用餐 ${mealNames.length} 人${noMealNames.length > 0 ? ` / 不用餐 ${noMealNames.length} 人` : ''}）→`;
    } else if (noMealNames.length > 0) {
      els.btnStep1Next.textContent = `無人用餐，跳至步驟 3 茶水飲料（不用餐 ${noMealNames.length} 人）→`;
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

  // ==================== 申請人 -> 組別連動與既有紀錄查詢 ====================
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
      if (!isTyping && clean) {
        localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, clean);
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
    state.selectedPortion = hasMeal ? (rec.portion || '1B') : '1B';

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

    parseDrinksIntoState(rec.drink || '');

    els.inputUtensils.value = rec.utensils || '';
    els.inputNotes.value = rec.notes || '';
    els.inputNotesStep3.value = rec.notes || '';

    renderAllOptionGroups();
    updateNamePreviews();
    renderLookupBox();
  }

  function clearDetailFieldsOnly() {
    els.inputMealNames.value = '';
    els.inputNoMealNames.value = '';
    els.inputIdentity.value = '';
    els.inputIdentityOther.value = '';
    state.selectedMealType = '';
    state.selectedPortion = '1B';
    state.selectedLocation = '義工教室';
    els.inputLocationOther.value = '';
    state.selectedNeeds.clear();
    els.inputNeedsOther.value = '';
    state.selectedDrinks.clear();
    state.drinkQuantities = {};
    els.inputDrinkOther.value = '';
    els.inputUtensils.value = '';
    els.inputNotes.value = '';
    els.inputNotesStep3.value = '';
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
          ? `${rec.mealType} · ${rec.portion}×${rec.mealCount}人 · ${rec.location || '未選地點'}`
          : `不用餐 ${rec.noMealCount}人${rec.drink ? ` · 飲:${rec.drink}` : ''}`;
      btn.textContent = `${desc} (${rec.updatedAt || ''})`;
      btn.addEventListener('click', () => {
        applyRecordToForm(rec);
      });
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
      renderDrinkSection();
    }

    if (step === 4) {
      state.confirmMealNames = parser.parseNames(els.inputMealNames.value);
      state.confirmNoMealNames = parser.parseNames(els.inputNoMealNames.value);
      renderConfirmStep();
    }

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function validateStep1() {
    const applicant = els.inputApplicant.value.trim();
    const group = els.inputGroup.value.trim();
    const dateVal = els.inputDate.value;

    if (!applicant) {
      showToast('請選擇或輸入「申請人」', 'warn');
      return false;
    }
    if (!group) {
      showToast('請選擇或輸入「組別」', 'warn');
      return false;
    }
    if (!dateVal) {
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
    // 茶水飲料可完全不填寫；但若勾選了「其他」，則名稱必填
    if (state.selectedDrinks.has('其他') && !els.inputDrinkOther.value.trim()) {
      els.inputDrinkOther.focus();
      showToast('勾選「飲料需求：其他」時，請填寫其他飲料名稱（必填）', 'warn');
      return false;
    }
    return true;
  }

  function syncConfirmNamesBackToStep1() {
    els.inputMealNames.value = parser.joinNames(state.confirmMealNames);
    els.inputNoMealNames.value = parser.joinNames(state.confirmNoMealNames);
    updateNamePreviews();
  }

  // ==================== 步驟 4：名單確認（修改／新增／刪除／移動） ====================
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
    const items = [
      ['日期', `${slashDate} (${wk})`],
      ['申請人', els.inputApplicant.value.trim()],
      ['組別', els.inputGroup.value.trim()],
      ['身份', resolveIdentityValue() || '（未填）'],
      ['用餐人數', hasMeal ? `${state.confirmMealNames.length} 人` : '0 人（不用餐）'],
      ['不用餐人數', `${state.confirmNoMealNames.length} 人`],
      ['餐別', hasMeal ? state.selectedMealType || '（未選）' : '不用餐（略過）'],
      ['餐量規格', hasMeal ? `${state.selectedPortion} × ${state.confirmMealNames.length} 份` : '—'],
      ['送餐地點', hasMeal ? resolveLocationValue() || '（未選）' : '—'],
      ['用餐需求', hasMeal ? resolveNeedsValue() || '無' : '—'],
      ['餐具需求', hasMeal ? els.inputUtensils.value.trim() || '無' : '—'],
      ['茶水飲料（單位 B）', resolveDrinkValue() || '無（未填寫）'],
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

    // 若在步驟 4 臨時新增了用餐人員，檢查步驟 2 必填是否齊全
    const hasMeal = cleanMeal.length > 0;
    if (hasMeal) {
      state.skipMealStep = false;
      if (!state.selectedMealType || !resolveLocationValue()) {
        syncConfirmNamesBackToStep1();
        goToStep(2);
        return showToast('您有新增用餐人員，請先補選「餐別」與「送餐地點」', 'warn');
      }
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
      mealType: hasMeal ? state.selectedMealType : '不用餐',
      portion: hasMeal ? state.selectedPortion : '',
      needs: hasMeal ? resolveNeedsValue() : '',
      location: hasMeal ? resolveLocationValue() : '',
      drink: resolveDrinkValue(),
      utensils: hasMeal ? els.inputUtensils.value.trim() : '',
      notes: els.inputNotes.value.trim()
    };

    setLoading(true, api.isCloudMode() ? '正在儲存至 Google Sheet...' : '正在儲存至本機暫存...');
    try {
      const res = await api.saveRecord(record, state.forceNewBatch);
      localStorage.setItem(cfg.STORAGE_KEYS.LAST_APPLICANT, record.applicant);
      state.queryContext.dirty = true;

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
      `確定要刪除這筆回報紀錄嗎？\n日期：${cfg.toSlashDate(els.inputDate.value)}\n組別：${els.inputGroup.value}\n餐別：${state.selectedMealType || '不用餐'}`
    );
    if (!ok) return;

    setLoading(true, '正在刪除紀錄...');
    try {
      await api.deleteRecord(state.editingRecordId, els.inputDate.value);
      state.queryContext.dirty = true;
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
      state.queryHasLoaded = true;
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
      const hay = `${r.applicant} ${r.group} ${r.location} ${r.mealNames} ${r.noMealNames} ${r.notes} ${r.utensils} ${r.needs} ${r.drink}`.toLowerCase();
      return hay.includes(kw);
    });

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
        <td>${escapeHtml(rec.mealType || (rec.mealCount > 0 ? '午齋' : '不用餐'))}</td>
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
        // 紀錄查詢上下文與捲動位置，讓使用者可一鍵回到原查詢列表
        state.queryContext = {
          active: true,
          scrollY: window.scrollY,
          dirty: false,
          visibleCount: list.length,
          label: `目前${locked ? '檢視' : '編輯'}：${rec.date} · ${rec.applicant} · ${rec.group}`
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

  // ==================== 匯出當日用餐 Excel 彈窗 ====================
  async function openExportModal(presetDashDate, presetMealType) {
    const defaultDate =
      presetDashDate ||
      (!api.isCloudMode() ? '2026-12-19' : els.inputDate.value || cfg.getTaipeiNowParts().dateDash);
    els.exportDate.value = defaultDate;
    els.exportMealType.value = presetMealType && presetMealType !== '不用餐' ? presetMealType : '午齋';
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
          Object.keys(portionSum).forEach((k) => {
            portionSum[k] += row.counts[k] || 0;
          });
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

  // ==================== 連線初始化與重連刷新 ====================
  function updateConnectionBadges() {
    const conn = api.getConnectionState();
    els.connStatusBtn.classList.remove('cloud', 'fallback');

    if (conn.mode === 'cloud') {
      els.connStatusBtn.classList.add('cloud');
      els.connStatusText.textContent = '☁️ 已連線 Google Sheet ↻';
      els.cloudErrorBanner.classList.add('hidden');
      els.btnDateDemo1219.classList.add('hidden');
    } else {
      els.connStatusBtn.classList.add('fallback');
      els.connStatusText.textContent = '⚠️ 連線異常（本機模式）↻';
      els.cloudErrorDetail.textContent = `錯誤訊息：${conn.cloudError || '無法連線'}。目前系統已切換至本機模式，資料暫存於本機瀏覽器。`;
      els.cloudErrorBanner.classList.remove('hidden');
      els.btnDateDemo1219.classList.remove('hidden');
    }
  }

  async function initDataFromSource() {
    setLoading(true, '正在連線 Google Sheet 並載入清單...');
    try {
      const data = await api.fetchInit();
      updateConnectionBadges();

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
      handleApplicantChanged(els.inputApplicant.value, true, false);
    } catch (err) {
      updateConnectionBadges();
      showToast(`載入清單失敗：${err.message}`, 'error');
    } finally {
      setLoading(false);
    }
  }

  async function handleReconnectAndRefresh() {
    api.resetCloudFallback();
    await initDataFromSource();
    if (api.isCloudMode()) {
      showToast('已重新連線並同步最新清單！', 'success');
      if (els.inputApplicant.value && els.inputGroup.value && els.inputDate.value) {
        await performLookup();
      }
    }
  }

  // ==================== 事件綁定與啟動 ====================
  function bindEvents() {
    // 點擊電腦版下拉外部時關閉選單（避免滑動捲軸被 blur 關閉）
    document.addEventListener('pointerdown', (e) => {
      if (!e.target.closest('.combobox')) {
        closeAllDesktopDropdowns();
      }
    });

    // 手機底部抽屜選擇器事件
    els.closePickerSheetBtn.addEventListener('click', closePickerSheet);
    els.pickerSheetModal.addEventListener('click', (e) => {
      if (e.target === els.pickerSheetModal) closePickerSheet();
    });
    els.pickerSheetSearch.addEventListener('input', () => {
      renderPickerSheetList(els.pickerSheetSearch.value);
    });
    els.pickerSheetSearch.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && activeSheetConfig && els.pickerSheetSearch.value.trim()) {
        e.preventDefault();
        const val = els.pickerSheetSearch.value.trim();
        const cb = activeSheetConfig.onPick;
        closePickerSheet();
        if (cb) cb(val);
      }
    });

    // 頁籤導覽
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    document.querySelectorAll('[data-jump-tab]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.jumpTab));
    });
    els.connStatusBtn.addEventListener('click', handleReconnectAndRefresh);
    els.btnRetryCloud.addEventListener('click', handleReconnectAndRefresh);

    // 返回多日期查詢結果
    els.btnBackToQuery.addEventListener('click', () => {
      const y = state.queryContext.scrollY;
      switchTab('query', { restoreScrollY: y });
    });

    // 監聽中途雲端異常
    api.onCloudFallback((errMsg) => {
      updateConnectionBadges();
      showToast(`Google Sheet 連線異常，已自動切換為本機模式（${errMsg}）`, 'error');
    });

    // 步驟指示器點擊跳轉（支援返回先前步驟，鎖定唯讀模式可任意檢視四步驟）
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
        // 往前跳時逐關驗證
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

    // Combobox 綁定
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
      getOptions: () => getGroupOptionsForCurrentApplicant(),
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

    // 備註欄雙向同步（步驟 2 與步驟 3）
    els.inputNotes.addEventListener('input', () => {
      els.inputNotesStep3.value = els.inputNotes.value;
    });
    els.inputNotesStep3.addEventListener('input', () => {
      els.inputNotes.value = els.inputNotesStep3.value;
    });

    // 其他飲料名稱輸入時同步刷新下方數量列標題
    els.inputDrinkOther.addEventListener('input', renderDrinkQtyList);

    // 清除用餐需求 / 飲料需求
    els.btnClearNeeds.addEventListener('click', () => {
      state.selectedNeeds.clear();
      els.inputNeedsOther.value = '';
      renderAllOptionGroups();
    });

    els.btnClearDrink.addEventListener('click', () => {
      state.selectedDrinks.clear();
      state.drinkQuantities = {};
      els.inputDrinkOther.value = '';
      renderDrinkSection();
    });

    // 重置表單
    els.btnResetForm.addEventListener('click', () => {
      clearDetailFieldsOnly();
      state.forceNewBatch = false;
      showToast('已清除表單內容', 'info');
    });

    // 四步驟前後按鈕
    els.btnStep1Next.addEventListener('click', () => {
      if (state.isLocked) {
        goToStep(state.skipMealStep ? 3 : 2);
        return;
      }
      if (!validateStep1()) return;
      goToStep(state.skipMealStep ? 3 : 2);
    });

    els.btnStep2Back.addEventListener('click', () => goToStep(1));
    els.btnStep2Next.addEventListener('click', () => {
      if (state.isLocked) {
        goToStep(3);
        return;
      }
      if (!validateStep2()) return;
      goToStep(3);
    });

    els.btnStep3Back.addEventListener('click', () => goToStep(state.skipMealStep ? 1 : 2));
    els.btnStep3Next.addEventListener('click', () => {
      if (state.isLocked) {
        goToStep(4);
        return;
      }
      if (!validateStep3()) return;
      goToStep(4);
    });

    els.btnStep4Back.addEventListener('click', () => {
      if (!state.isLocked) syncConfirmNamesBackToStep1();
      goToStep(3);
    });

    els.btnSaveReport.addEventListener('click', handleSaveReport);

    // 步驟 4 新增人員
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
      const mt = els.queryMealType.value === '全部' || els.queryMealType.value === '不用餐' ? '午齋' : els.queryMealType.value;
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
  }

  async function bootstrap() {
    bindEvents();

    els.inputDate.value = cfg.getDefaultEditableDashDate();
    const todayDash = cfg.getTaipeiNowParts().dateDash;
    els.queryDateFrom.value = todayDash;
    els.queryDateTo.value = todayDash;

    const lastApp = localStorage.getItem(cfg.STORAGE_KEYS.LAST_APPLICANT);
    if (lastApp) els.inputApplicant.value = lastApp;

    updateTaipeiClock();
    setInterval(updateTaipeiClock, 1000);
    applyDateLockState();
    updateNamePreviews();

    await initDataFromSource();
    if (els.inputApplicant.value && els.inputGroup.value) {
      await performLookup();
    }
  }

  document.addEventListener('DOMContentLoaded', bootstrap);
})();
