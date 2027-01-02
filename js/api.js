/**
 * Google Sheets API 串接層（支援 Google Apps Script 正式連線 ＋ 本機測試模式）
 */
window.MealAPI = (function () {
  const { APP_VERSION, STORAGE_KEYS, DEFAULT_LISTS, DEFAULT_APPLICANT_GROUPS, toSlashDate, getTaipeiNowParts, checkDateLocked, extractGasId, buildGasUrlFromId, getGasUrl } = window.AppConfig;

  let runtimeLocalFallback = false;
  let lastCloudError = '';
  let fallbackListeners = [];
  let versionMismatchListeners = [];

  function onCloudFallback(fn) {
    if (typeof fn === 'function') fallbackListeners.push(fn);
  }

  function onVersionMismatch(fn) {
    if (typeof fn === 'function') versionMismatchListeners.push(fn);
  }

  function notifyVersionMismatch(info) {
    versionMismatchListeners.forEach((fn) => {
      try { fn(info); } catch (e) { /* ignore */ }
    });
  }

  function triggerCloudFallback(errMsg) {
    runtimeLocalFallback = true;
    lastCloudError = errMsg || '無法連線至後台';
    fallbackListeners.forEach((fn) => {
      try { fn(lastCloudError); } catch (e) { /* ignore */ }
    });
  }

  function resetCloudFallback() {
    runtimeLocalFallback = false;
    lastCloudError = '';
  }

  function getConnectionState() {
    const configured = Boolean(getGasUrl());
    if (!configured) {
      return { mode: 'manual-local', cloudError: '' };
    }
    if (runtimeLocalFallback) {
      return { mode: 'fallback-local', cloudError: lastCloudError };
    }
    return { mode: 'cloud', cloudError: '' };
  }

  /**
   * 建立本機展示範例資料（對應 1219午齋登記及配送明細表_完整版_v15，方便立即體驗與測試匯出）
   */
  function buildInitialDemoRecords() {
    const demoDate = '2026/12/19';
    const ts = '2026/12/18 16:30:00';
    return [
      {
        id: 'DEMO_01',
        applicant: '陳護淨',
        group: '新馬義工',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '王明華、林秀芳、陳志強、黃美玲、張建國',
        mealCount: 5,
        identity: '義工',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '自取',
        drink: '無',
        utensils: '',
        notes: '請放保麗龍保溫',
        updatedAt: ts
      },
      {
        id: 'DEMO_02',
        applicant: '陳護淨',
        group: '法務義工',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '吳家豪、蔡淑芬、許文彬、鄭雅婷',
        mealCount: 4,
        identity: '義工',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '自取',
        drink: '無',
        utensils: '免洗筷×4',
        notes: '',
        updatedAt: ts
      },
      {
        id: 'DEMO_03',
        applicant: '蔡綿花',
        group: '223Tr.蔡綿花',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '蔡綿花、陳碧玉',
        mealCount: 2,
        identity: '貴賓',
        mealType: '午齋',
        portion: '0.7B',
        needs: 'X水果',
        location: '自取',
        drink: '無',
        utensils: '',
        notes: '自備餐盒袋',
        updatedAt: ts
      },
      {
        id: 'DEMO_04',
        applicant: '林護淨',
        group: '種義',
        date: demoDate,
        noMealNames: '周小安、葉明德',
        noMealCount: 2,
        mealNames: Array.from({ length: 39 }, (_, i) => `種義義工${i + 1}`).join('、'),
        mealCount: 39,
        identity: '義工',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '義工教室',
        drink: '壺裝(手調)',
        utensils: '',
        notes: '外帶36人',
        updatedAt: ts
      },
      {
        id: 'DEMO_05',
        applicant: '張監修',
        group: '監修',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '張監修、劉德華、謝文傑、洪嘉玲、徐志明',
        mealCount: 5,
        identity: '義工',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '義工教室',
        drink: '無',
        utensils: '',
        notes: '',
        updatedAt: ts
      },
      {
        id: 'DEMO_06',
        applicant: '張監修',
        group: '監修林宗賢',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '林宗賢',
        mealCount: 1,
        identity: '義工',
        mealType: '午齋',
        portion: '包饅',
        needs: '',
        location: '義工教室',
        drink: '無',
        utensils: '2果2份',
        notes: '',
        updatedAt: ts
      },
      {
        id: 'DEMO_07',
        applicant: '林護淨',
        group: '藏主',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '藏主甲、藏主乙、藏主丙、藏主丁、藏主戊、藏主己、藏主庚、藏主辛',
        mealCount: 8,
        identity: '法師',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '義工教室',
        drink: '熱飲',
        utensils: '',
        notes: '',
        updatedAt: ts
      },
      {
        id: 'DEMO_08',
        applicant: '李柏勳',
        group: '李柏勳',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '李柏勳',
        mealCount: 1,
        identity: '義工',
        mealType: '午齋',
        portion: '2B',
        needs: '',
        location: '巡查亭',
        drink: '冷飲',
        utensils: '',
        notes: '10:50 取餐',
        updatedAt: ts
      },
      {
        id: 'DEMO_09',
        applicant: '王義工',
        group: '守衛',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '王守衛',
        mealCount: 1,
        identity: '義工',
        mealType: '午齋',
        portion: '1.5B',
        needs: '',
        location: '守衛亭',
        drink: '白開水',
        utensils: '',
        notes: '與李秀蘭分開裝',
        updatedAt: ts
      },
      {
        id: 'DEMO_10',
        applicant: '王義工',
        group: '李秀蘭',
        date: demoDate,
        noMealNames: '',
        noMealCount: 0,
        mealNames: '李秀蘭',
        mealCount: 1,
        identity: '義工',
        mealType: '午齋',
        portion: '1B',
        needs: '',
        location: '守衛亭',
        drink: '白開水',
        utensils: '',
        notes: '與守衛分開裝',
        updatedAt: ts
      }
    ];
  }

  function loadDemoRecords() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.DEMO_RECORDS);
      if (raw) return JSON.parse(raw);
    } catch (e) {
      // ignore
    }
    const seed = buildInitialDemoRecords();
    localStorage.setItem(STORAGE_KEYS.DEMO_RECORDS, JSON.stringify(seed));
    return seed;
  }

  function loadDemoTeaRecords() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.DEMO_TEA_RECORDS);
      if (raw) return JSON.parse(raw);
    } catch (e) {
      // ignore
    }
    const seed = [
      {
        id: 'TEA_DEMO_01',
        applicant: '陳護淨',
        group: '新馬義工',
        date: '2026/12/19',
        pickupTime: '早齋後',
        drinkDetails: '特調(冰) 1B',
        temperature: '冰',
        totalB: 1,
        snackCount: 1,
        notes: '',
        updatedAt: '2026/12/18 16:30:00',
        source: '獨立申請'
      },
      {
        id: 'TEA_DEMO_02',
        applicant: '林護淨',
        group: '種義',
        date: '2026/12/19',
        pickupTime: '午齋後',
        drinkDetails: '白開水(常溫) 1B、無糖(常溫) 1B',
        temperature: '常溫',
        totalB: 2,
        snackCount: 0,
        notes: '2B皆常溫',
        updatedAt: '2026/12/18 16:35:00',
        source: '獨立申請'
      }
    ];
    localStorage.setItem(STORAGE_KEYS.DEMO_TEA_RECORDS, JSON.stringify(seed));
    return seed;
  }

  function saveDemoTeaRecords(list) {
    localStorage.setItem(STORAGE_KEYS.DEMO_TEA_RECORDS, JSON.stringify(list));
  }

  function saveDemoRecords(list) {
    localStorage.setItem(STORAGE_KEYS.DEMO_RECORDS, JSON.stringify(list));
  }

  function isCloudMode() {
    return Boolean(getGasUrl()) && !runtimeLocalFallback;
  }

  async function fetchWithTimeout(url, options, timeoutMs = 15000) {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;
    try {
      const res = await fetch(url, controller ? { ...options, signal: controller.signal } : options);
      return res;
    } catch (err) {
      if (err && err.name === 'AbortError') {
        throw new Error('連線逾時（超過 15 秒無回應）');
      }
      throw err;
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  function buildVersionError(data) {
    const err = new Error(data.error || `系統已更新至 ${data.requiredVersion || '最新版'}，請重新載入`);
    err.versionMismatch = true;
    err.requiredVersion = data.requiredVersion || '';
    err.clientVersion = data.clientVersion || APP_VERSION;
    notifyVersionMismatch({
      requiredVersion: err.requiredVersion,
      clientVersion: err.clientVersion,
      message: err.message
    });
    return err;
  }

  async function gasGet(params) {
    const base = getGasUrl();
    const qs = new URLSearchParams({ ...params, clientVersion: APP_VERSION }).toString();
    const url = `${base}${base.includes('?') ? '&' : '?'}${qs}`;
    const res = await fetchWithTimeout(url, { method: 'GET', redirect: 'follow' });
    if (!res.ok) throw new Error(`HTTP 錯誤 (${res.status})`);
    let data;
    try {
      data = await res.json();
    } catch (e) {
      throw new Error('後台回傳格式異常（請確認後台存取權限或稍後重試）');
    }
    if (!data.ok) {
      if (data.versionMismatch) throw buildVersionError(data);
      throw new Error(data.error || '後台 API 回傳錯誤');
    }
    return data;
  }

  async function gasPost(body) {
    const base = getGasUrl();
    // 使用 text/plain 避開 GAS CORS preflight 限制，Code.gs 仍可直接 JSON.parse
    const res = await fetchWithTimeout(base, {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ ...body, clientVersion: APP_VERSION })
    });
    if (!res.ok) throw new Error(`HTTP 錯誤 (${res.status})`);
    let data;
    try {
      data = await res.json();
    } catch (e) {
      throw new Error('後台回傳格式異常（請確認後台存取權限或稍後重試）');
    }
    if (!data.ok) {
      if (data.versionMismatch) throw buildVersionError(data);
      throw new Error(data.error || '寫入後台失敗');
    }
    return data;
  }

  function buildLocalInitResponse(extra) {
    const now = getTaipeiNowParts();
    const allGroups = [];
    Object.values(DEFAULT_APPLICANT_GROUPS).forEach((arr) => {
      arr.forEach((g) => {
        if (!allGroups.includes(g)) allGroups.push(g);
      });
    });
    return {
      ok: true,
      mode: 'demo',
      lists: JSON.parse(JSON.stringify(DEFAULT_LISTS)),
      applicantGroups: JSON.parse(JSON.stringify(DEFAULT_APPLICANT_GROUPS)),
      allGroups,
      server: {
        serverTime: now.dateTimeStr,
        todayTaipei: now.dateSlash,
        taipeiHour: now.hour,
        isTodayLocked: now.hour >= window.AppConfig.LOCK_HOUR
      },
      ...(extra || {})
    };
  }

  /**
   * 首次設定驗證連線代碼（實際試連後台，確認代碼正確後才允許啟用系統）
   */
  async function verifyGasId(rawId) {
    const cleanId = extractGasId(rawId);
    if (!cleanId) {
      throw new Error('代碼格式不正確，請確認是否已完整複製管理者提供的連線代碼。');
    }
    const base = buildGasUrlFromId(cleanId);
    const qs = new URLSearchParams({ action: 'init', clientVersion: APP_VERSION }).toString();
    const url = `${base}?${qs}`;
    const res = await fetchWithTimeout(url, { method: 'GET', redirect: 'follow' });
    if (!res.ok) {
      throw new Error('無法連線至系統，請確認連線代碼是否正確。');
    }
    let data;
    try {
      data = await res.json();
    } catch (e) {
      throw new Error('連線代碼無效，請向管理者確認後再試。');
    }
    if (!data.ok) {
      if (data.versionMismatch) throw buildVersionError(data);
      throw new Error(data.error || '驗證失敗，請確認連線代碼是否正確。');
    }
    resetCloudFallback();
    return { gasId: cleanId, initData: data };
  }

  /**
   * 讀取初始化清單與申請人組別對應（未設定連線代碼時禁止使用；已設定但網路異常才降級提醒）
   */
  async function fetchInit() {
    if (!getGasUrl()) {
      const err = new Error('尚未設定系統連線代碼');
      err.notConfigured = true;
      throw err;
    }
    if (!runtimeLocalFallback) {
      try {
        const res = await gasGet({ action: 'init' });
        resetCloudFallback();
        return res;
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        triggerCloudFallback(err.message);
        return buildLocalInitResponse({
          fallbackFromCloud: true,
          cloudError: err.message
        });
      }
    }
    return buildLocalInitResponse();
  }

  /**
   * 依「申請人 + 組別 + 日期」查詢既有紀錄
   */
  async function lookupRecords(applicant, group, dateStr) {
    const slashDate = toSlashDate(dateStr);
    if (isCloudMode()) {
      try {
        return await gasGet({
          action: 'lookup',
          applicant: applicant.trim(),
          group: group.trim(),
          date: slashDate
        });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        triggerCloudFallback(err.message);
      }
    }
    const all = loadDemoRecords();
    const records = all.filter(
      (r) => r.applicant === applicant.trim() && r.group === group.trim() && toSlashDate(r.date) === slashDate
    );
    return {
      ok: true,
      records,
      lockInfo: checkDateLocked(slashDate),
      fallbackFromCloud: runtimeLocalFallback
    };
  }

  /**
   * 多日期／單日查詢（供統計總覽與 Excel 匯出）
   */
  async function queryRecords(dateFrom, dateTo, mealType) {
    const fromSlash = toSlashDate(dateFrom);
    const toSlash = toSlashDate(dateTo || dateFrom);
    if (isCloudMode()) {
      try {
        return await gasGet({
          action: 'query',
          dateFrom: fromSlash,
          dateTo: toSlash,
          mealType: mealType || ''
        });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        triggerCloudFallback(err.message);
      }
    }
    const all = loadDemoRecords();
    const records = all.filter((r) => {
      const d = toSlashDate(r.date);
      if (fromSlash && d < fromSlash) return false;
      if (toSlash && d > toSlash) return false;
      if (mealType && mealType !== '全部' && r.mealType !== mealType) return false;
      return true;
    });
    return { ok: true, records, fallbackFromCloud: runtimeLocalFallback };
  }

  /**
   * 新增或更新用餐回報（同步處理步驟 3 茶水點心）
   */
  async function saveRecord(record, forceNew, teaSync) {
    const lockInfo = checkDateLocked(record.date);
    if (lockInfo.locked) {
      throw new Error(lockInfo.reason);
    }

    const normalized = {
      ...record,
      date: toSlashDate(record.date)
    };

    if (isCloudMode()) {
      try {
        return await gasPost({ action: 'save', record: normalized, forceNew: Boolean(forceNew), teaSync: teaSync || null });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        if (String(err.message || '').includes('鎖定')) throw err;
        triggerCloudFallback(err.message);
      }
    }

    const all = loadDemoRecords();
    const nowStr = getTaipeiNowParts().dateTimeStr;
    let idx = -1;
    if (normalized.id) {
      idx = all.findIndex((r) => r.id === normalized.id);
    }
    if (idx === -1 && !forceNew) {
      idx = all.findIndex(
        (r) =>
          r.applicant === normalized.applicant &&
          r.group === normalized.group &&
          toSlashDate(r.date) === normalized.date &&
          r.mealType === normalized.mealType
      );
    }

    let finalId;
    if (idx !== -1) {
      finalId = all[idx].id;
      all[idx] = { ...normalized, id: finalId, updatedAt: nowStr };
    } else {
      finalId = `LOCAL_${Date.now()}`;
      all.push({ ...normalized, id: finalId, updatedAt: nowStr });
    }
    saveDemoRecords(all);

    // 本機模式亦同步至茶水清單
    const syncTeaId = `SYNC_${finalId}`;
    let teaList = loadDemoTeaRecords();
    if (teaSync && teaSync.hasData) {
      const tIdx = teaList.findIndex((t) => t.id === syncTeaId);
      const tObj = {
        id: syncTeaId,
        applicant: normalized.applicant,
        group: normalized.group,
        date: normalized.date,
        pickupTime: teaSync.pickupTime || '',
        drinkDetails: teaSync.drinkDetails || '',
        temperature: teaSync.temperature || '',
        totalB: Number(teaSync.totalB || 0),
        totalBucket: Number(teaSync.totalBucket || 0),
        totalBottle: Number(teaSync.totalBottle || 0),
        snackCount: Number(teaSync.snackCount || 0),
        notes: teaSync.notes || '',
        updatedAt: nowStr,
        source: '用餐回報同步'
      };
      if (tIdx !== -1) teaList[tIdx] = tObj;
      else teaList.push(tObj);
    } else {
      teaList = teaList.filter((t) => t.id !== syncTeaId);
    }
    saveDemoTeaRecords(teaList);

    return { ok: true, id: finalId, updatedAt: nowStr, savedLocally: true };
  }

  /**
   * 刪除用餐回報
   */
  async function deleteRecord(id, dateStr) {
    const lockInfo = checkDateLocked(dateStr);
    if (lockInfo.locked) {
      throw new Error(lockInfo.reason);
    }
    if (isCloudMode()) {
      try {
        return await gasPost({ action: 'delete', id });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        if (String(err.message || '').includes('鎖定')) throw err;
        triggerCloudFallback(err.message);
      }
    }
    const all = loadDemoRecords().filter((r) => r.id !== id);
    saveDemoRecords(all);
    saveDemoTeaRecords(loadDemoTeaRecords().filter((t) => t.id !== `SYNC_${id}`));
    return { ok: true, deletedId: id, savedLocally: true };
  }

  /**
   * 茶水點心：依申請人 + 單位 + 日期查詢既有紀錄
   */
  async function lookupTeaRecords(applicant, group, dateStr) {
    const slashDate = toSlashDate(dateStr);
    if (isCloudMode()) {
      try {
        return await gasGet({
          action: 'lookupTea',
          applicant: applicant.trim(),
          group: group.trim(),
          date: slashDate
        });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        triggerCloudFallback(err.message);
      }
    }
    const records = loadDemoTeaRecords().filter(
      (r) => r.applicant === applicant.trim() && r.group === group.trim() && toSlashDate(r.date) === slashDate
    );
    return { ok: true, records, lockInfo: checkDateLocked(slashDate), fallbackFromCloud: runtimeLocalFallback };
  }

  /**
   * 茶水點心：多日期／單日查詢
   */
  async function queryTeaRecords(dateFrom, dateTo) {
    const fromSlash = toSlashDate(dateFrom);
    const toSlash = toSlashDate(dateTo || dateFrom);
    if (isCloudMode()) {
      try {
        return await gasGet({
          action: 'queryTea',
          dateFrom: fromSlash,
          dateTo: toSlash
        });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        triggerCloudFallback(err.message);
      }
    }
    const records = loadDemoTeaRecords().filter((r) => {
      const d = toSlashDate(r.date);
      if (fromSlash && d < fromSlash) return false;
      if (toSlash && d > toSlash) return false;
      return true;
    });
    return { ok: true, records, fallbackFromCloud: runtimeLocalFallback };
  }

  /**
   * 茶水點心：新增或更新獨立茶水申請
   */
  async function saveTeaRecord(record, forceNew) {
    const lockInfo = checkDateLocked(record.date);
    if (lockInfo.locked) {
      throw new Error(lockInfo.reason);
    }
    const normalized = { ...record, date: toSlashDate(record.date) };

    if (isCloudMode()) {
      try {
        return await gasPost({ action: 'saveTea', record: normalized, forceNew: Boolean(forceNew) });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        if (String(err.message || '').includes('鎖定')) throw err;
        triggerCloudFallback(err.message);
      }
    }

    const list = loadDemoTeaRecords();
    const nowStr = getTaipeiNowParts().dateTimeStr;
    let idx = normalized.id ? list.findIndex((r) => r.id === normalized.id) : -1;
    if (idx === -1 && !forceNew) {
      idx = list.findIndex(
        (r) =>
          r.applicant === normalized.applicant &&
          r.group === normalized.group &&
          toSlashDate(r.date) === normalized.date &&
          r.pickupTime === normalized.pickupTime
      );
    }
    if (idx !== -1) {
      const updated = { ...normalized, id: list[idx].id, updatedAt: nowStr, source: normalized.source || '獨立申請' };
      list[idx] = updated;
      saveDemoTeaRecords(list);
      return { ok: true, id: updated.id, updatedAt: nowStr, savedLocally: true };
    }
    const newId = `TEA_LOCAL_${Date.now()}`;
    list.push({ ...normalized, id: newId, updatedAt: nowStr, source: '獨立申請' });
    saveDemoTeaRecords(list);
    return { ok: true, id: newId, updatedAt: nowStr, savedLocally: true };
  }

  /**
   * 茶水點心：刪除
   */
  async function deleteTeaRecord(id, dateStr) {
    const lockInfo = checkDateLocked(dateStr);
    if (lockInfo.locked) {
      throw new Error(lockInfo.reason);
    }
    if (isCloudMode()) {
      try {
        return await gasPost({ action: 'deleteTea', id });
      } catch (err) {
        if (err && err.versionMismatch) throw err;
        if (String(err.message || '').includes('鎖定')) throw err;
        triggerCloudFallback(err.message);
      }
    }
    saveDemoTeaRecords(loadDemoTeaRecords().filter((r) => r.id !== id));
    return { ok: true, deletedId: id, savedLocally: true };
  }

  function resetDemoData() {
    const seed = buildInitialDemoRecords();
    saveDemoRecords(seed);
    return seed;
  }

  return {
    isCloudMode,
    getConnectionState,
    onCloudFallback,
    onVersionMismatch,
    resetCloudFallback,
    verifyGasId,
    fetchInit,
    lookupRecords,
    queryRecords,
    saveRecord,
    deleteRecord,
    lookupTeaRecords,
    queryTeaRecords,
    saveTeaRecord,
    deleteTeaRecord,
    resetDemoData
  };
})();
