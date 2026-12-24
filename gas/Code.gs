/**
 * 南海寺用餐回報及統計系統 — Google Apps Script 後端 API
 * 對應試算表：https://docs.google.com/spreadsheets/d/1SU3TXgrz6v7PkpQqGfqMAe33bkAhjaWOlVyUMbzzoig/edit
 *
 * 【部署步驟】
 * 1. 開啟上述 Google 試算表，點選上方選單「擴充功能」→「Apps Script」。
 * 2. 將本檔案完整內容貼入 Code.gs 並按 Ctrl+S 儲存。
 * 3. 點選右上角「部署」→「新增部署作業」→ 類型選「網路應用程式」：
 *    - 說明：南海寺用餐回報 API
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 授權完成後，複製產出的「網路應用程式網址」（結尾為 /exec），
 *    貼至前端網頁的「⚙️ 連線設定」中儲存即可即時讀寫試算表！
 */

const FALLBACK_SPREADSHEET_ID = '1SU3TXgrz6v7PkpQqGfqMAe33bkAhjaWOlVyUMbzzoig';
const TIMEZONE = 'Asia/Taipei';
const LOCK_HOUR = 7; // 當日早上 07:00 鎖定異動

const SHEET_NAMES = {
  LISTS: '清單',
  APPLICANTS: '申請人清單',
  REPORTS: '用餐回報'
};

// 用餐回報工作表標準欄位（若現有工作表已有自訂欄位順序，系統會自動依標題對應，不會破壞現有欄位）
const REPORT_HEADERS = [
  '申請人',
  '組別',
  '日期',
  '不用餐姓名',
  '用餐姓名',
  '身份',
  '餐別',
  '餐量',
  '用餐需求',
  '送餐地點',
  '飲料需求',
  '餐具需求',
  '備註(包裝與特殊需求)',
  '不用餐人數',
  '用餐人數',
  '最後異動時間',
  '紀錄ID'
];

// 預設選項（當「清單」工作表尚未建置某欄位時之備援）
const DEFAULT_LISTS = {
  申請人: [],
  身份: ['義工', '法師', '貴賓', '常住', '護淨'],
  餐別: ['早齋', '午齋', '藥石'],
  餐量: ['1B', '1.5B', '2B', '0.7B', '包饅'],
  用餐需求: ['X湯', 'X水果', 'X副食', 'X奶製品', '貴賓', '外帶', '自備餐盒'],
  送餐地點: ['自取', '義工教室', '巡查亭', '客1', '客2', '簡報1', '簡報2', '陽光廚房', '行3', '守衛亭'],
  飲料需求: ['當日茶水', '常溫開水', '熱開水', '冰的運動飲料', '壺裝(手調)', '瓶裝', '熱飲', '冷飲', '無咖啡因'],
  餐具需求: ['自備餐具', '免洗筷', '免洗湯匙', '免洗筷＋湯匙']
};

// 清單標題別名對照（相容不同命名習慣）
const LIST_HEADER_ALIASES = {
  申請人: ['申請人', '填報人', '護淨', '聯絡人'],
  身份: ['身份', '身分'],
  餐別: ['餐別', '用餐別', '餐次'],
  餐量: ['餐量', '餐量B', '飯量', '餐盒規格'],
  用餐需求: ['用餐需求', '特殊需求', '特殊餐需求'],
  送餐地點: ['送餐地點', '取餐地點', '配送地點'],
  飲料需求: ['飲料需求', '茶水需求', '飲品需求'],
  餐具需求: ['餐具需求', '餐具']
};

function getSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {
    // 獨立腳本模式改用指定 ID 開啟
  }
  return SpreadsheetApp.openById(FALLBACK_SPREADSHEET_ID);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 格式化日期為 YYYY/MM/DD（支援 Date 物件與多種日期字串）
 */
function normalizeDateStr_(val) {
  if (!val && val !== 0) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy/MM/dd');
  }
  const str = String(val).trim();
  if (!str) return '';
  const m = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    return m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2);
  }
  return str;
}

/**
 * 格式化時間為 YYYY/MM/DD HH:mm:ss（台灣時間）
 */
function formatTaipeiNow_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), TIMEZONE, 'yyyy/MM/dd HH:mm:ss');
}

function getTaipeiToday_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy/MM/dd');
}

function getTaipeiHour_() {
  return Number(Utilities.formatDate(new Date(), TIMEZONE, 'HH'));
}

/**
 * 檢查指定日期是否已鎖定（過去日期，或當日 07:00 以後鎖定）
 */
function checkDateLocked_(dateStr) {
  const target = normalizeDateStr_(dateStr);
  if (!target) {
    return { locked: true, reason: '日期格式無效' };
  }
  const today = getTaipeiToday_();
  const hour = getTaipeiHour_();

  if (target < today) {
    return { locked: true, reason: '過去日期已鎖定，僅供檢視' };
  }
  if (target === today && hour >= LOCK_HOUR) {
    return { locked: true, reason: '當日已逾 07:00 截止時間，系統已鎖定新增、修改與刪除' };
  }
  return { locked: false, reason: '' };
}

/**
 * 依別名找出對應的標準清單欄位鍵值
 */
function matchListKey_(headerText) {
  const clean = String(headerText || '').trim();
  if (!clean) return null;
  for (const key in LIST_HEADER_ALIASES) {
    const aliases = LIST_HEADER_ALIASES[key];
    for (let i = 0; i < aliases.length; i++) {
      if (clean === aliases[i]) return key;
    }
  }
  return null;
}

/**
 * 讀取「清單」工作表（自動相容橫向欄位表頭或直向「類別｜項目」格式）
 */
function readLists_(ss) {
  const result = {};
  for (const k in DEFAULT_LISTS) {
    result[k] = DEFAULT_LISTS[k].slice();
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.LISTS);
  if (!sheet || sheet.getLastRow() <= 1) {
    return { lists: result, exists: Boolean(sheet), mode: 'default' };
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h || '').trim(); });

  // 偵測是否為直向「類別 / 項目」兩欄格式
  const catIdx = headers.findIndex(function (h) { return h === '類別' || h === '類型' || h === '欄位'; });
  const itemIdx = headers.findIndex(function (h) { return h === '項目' || h === '選項' || h === '名稱' || h === '值'; });

  if (catIdx !== -1 && itemIdx !== -1) {
    const collected = {};
    for (let r = 1; r < values.length; r++) {
      const key = matchListKey_(values[r][catIdx]);
      const val = String(values[r][itemIdx] || '').trim();
      if (key && val) {
        if (!collected[key]) collected[key] = [];
        if (collected[key].indexOf(val) === -1) collected[key].push(val);
      }
    }
    for (const k in collected) {
      if (collected[k].length > 0) result[k] = collected[k];
    }
    return { lists: result, exists: true, mode: 'vertical' };
  }

  // 橫向各欄格式（第 1 列為標題，第 2 列起為選項）
  for (let c = 0; c < headers.length; c++) {
    const key = matchListKey_(headers[c]);
    if (!key) continue;
    const items = [];
    for (let r = 1; r < values.length; r++) {
      const val = String(values[r][c] || '').trim();
      if (val && items.indexOf(val) === -1) {
        items.push(val);
      }
    }
    if (items.length > 0) {
      result[key] = items;
    }
  }
  return { lists: result, exists: true, mode: 'horizontal' };
}

/**
 * 讀取「申請人清單」工作表：回傳 { applicantGroups: { 申請人: [組別...] }, allGroups: [...] }
 * 自動相容多列同申請人，或單格以頓號/逗號/分號/斜線/換行分隔多組別
 */
function readApplicantGroups_(ss) {
  const applicantGroups = {};
  const allGroupsSet = {};
  const allGroups = [];

  const sheet = ss.getSheetByName(SHEET_NAMES.APPLICANTS);
  if (!sheet || sheet.getLastRow() <= 1) {
    return { applicantGroups: applicantGroups, allGroups: allGroups, exists: Boolean(sheet) };
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h || '').trim(); });

  let appIdx = headers.findIndex(function (h) { return h.indexOf('申請人') !== -1 || h.indexOf('姓名') !== -1 || h.indexOf('護淨') !== -1; });
  let grpIdx = headers.findIndex(function (h) { return h.indexOf('組別') !== -1 || h.indexOf('單位') !== -1; });
  if (appIdx === -1) appIdx = 0;
  if (grpIdx === -1) grpIdx = 1;

  for (let r = 1; r < values.length; r++) {
    const applicant = String(values[r][appIdx] || '').trim();
    const rawGroup = String(values[r][grpIdx] || '').trim();
    if (!applicant) continue;
    if (!applicantGroups[applicant]) applicantGroups[applicant] = [];

    if (rawGroup) {
      const parts = rawGroup.split(/[、,，;；\/\n\r]+/).map(function (s) { return s.trim(); }).filter(Boolean);
      for (let i = 0; i < parts.length; i++) {
        const g = parts[i];
        if (applicantGroups[applicant].indexOf(g) === -1) {
          applicantGroups[applicant].push(g);
        }
        if (!allGroupsSet[g]) {
          allGroupsSet[g] = true;
          allGroups.push(g);
        }
      }
    }
  }

  return { applicantGroups: applicantGroups, allGroups: allGroups, exists: true };
}

/**
 * 取得或初始化「用餐回報」工作表，並確保必要標題列存在
 */
function ensureReportSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.REPORTS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.REPORTS);
    sheet.appendRow(REPORT_HEADERS);
    sheet.setFrozenRows(1);
    return { sheet: sheet, headers: REPORT_HEADERS.slice() };
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(REPORT_HEADERS);
    sheet.setFrozenRows(1);
    return { sheet: sheet, headers: REPORT_HEADERS.slice() };
  }

  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });

  // 補齊尚未存在於右側的必要欄位（不動既有欄位位置）
  const missing = [];
  for (let i = 0; i < REPORT_HEADERS.length; i++) {
    const h = REPORT_HEADERS[i];
    if (currentHeaders.indexOf(h) === -1) {
      // 備註別名相容
      if (h === '備註(包裝與特殊需求)' && currentHeaders.indexOf('備註') !== -1) continue;
      missing.push(h);
    }
  }
  if (missing.length > 0) {
    sheet.getRange(1, currentHeaders.length + 1, 1, missing.length).setValues([missing]);
    return { sheet: sheet, headers: currentHeaders.concat(missing) };
  }

  return { sheet: sheet, headers: currentHeaders };
}

/**
 * 解析人名數量（僅保留中文字與英文字）
 */
function countNames_(raw) {
  const str = String(raw || '').trim();
  if (!str) return 0;
  const parts = str.split(/[、,，;；\n\r]+/).map(function (s) { return s.trim(); }).filter(Boolean);
  return parts.length;
}

/**
 * 將「用餐回報」列陣列轉成物件清單
 */
function readReports_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.REPORTS);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h || '').trim(); });

  const idxOf = function (names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const col = {
    id: idxOf(['紀錄ID', 'ID', 'id']),
    applicant: idxOf(['申請人']),
    group: idxOf(['組別']),
    date: idxOf(['日期']),
    noMealNames: idxOf(['不用餐姓名']),
    noMealCount: idxOf(['不用餐人數']),
    mealNames: idxOf(['用餐姓名']),
    mealCount: idxOf(['用餐人數']),
    identity: idxOf(['身份', '身分']),
    mealType: idxOf(['餐別', '用餐別']),
    portion: idxOf(['餐量', '餐量B']),
    needs: idxOf(['用餐需求']),
    location: idxOf(['送餐地點']),
    drink: idxOf(['飲料需求', '茶水需求']),
    utensils: idxOf(['餐具需求']),
    notes: idxOf(['備註(包裝與特殊需求)', '備註']),
    updatedAt: idxOf(['最後異動時間', '更新時間'])
  };

  const records = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const getVal = function (i) { return i === -1 ? '' : row[i]; };
    const applicant = String(getVal(col.applicant) || '').trim();
    const group = String(getVal(col.group) || '').trim();
    const date = normalizeDateStr_(getVal(col.date));
    if (!applicant && !group && !date) continue;

    const mealNames = String(getVal(col.mealNames) || '').trim();
    const noMealNames = String(getVal(col.noMealNames) || '').trim();
    const rawMealCount = getVal(col.mealCount);
    const rawNoMealCount = getVal(col.noMealCount);

    const updatedRaw = getVal(col.updatedAt);
    let updatedAt = '';
    if (Object.prototype.toString.call(updatedRaw) === '[object Date]' && !isNaN(updatedRaw.getTime())) {
      updatedAt = formatTaipeiNow_(updatedRaw);
    } else {
      updatedAt = String(updatedRaw || '').trim();
    }

    const parsedMealCount = rawMealCount !== '' && !isNaN(Number(rawMealCount)) ? Number(rawMealCount) : countNames_(mealNames);
    const parsedNoMealCount = rawNoMealCount !== '' && !isNaN(Number(rawNoMealCount)) ? Number(rawNoMealCount) : countNames_(noMealNames);
    const rawMealType = String(getVal(col.mealType) || '').trim();
    const rawPortion = String(getVal(col.portion) || '').trim();

    records.push({
      rowNumber: r + 1,
      id: String(getVal(col.id) || ('ROW_' + (r + 1))).trim(),
      applicant: applicant,
      group: group,
      date: date,
      noMealNames: noMealNames,
      noMealCount: parsedNoMealCount,
      mealNames: mealNames,
      mealCount: parsedMealCount,
      identity: String(getVal(col.identity) || '').trim(),
      mealType: rawMealType || (parsedMealCount > 0 ? '午齋' : '不用餐'),
      portion: rawPortion || (parsedMealCount > 0 ? '1B' : ''),
      needs: String(getVal(col.needs) || '').trim(),
      location: String(getVal(col.location) || '').trim(),
      drink: String(getVal(col.drink) || '').trim(),
      utensils: String(getVal(col.utensils) || '').trim(),
      notes: String(getVal(col.notes) || '').trim(),
      updatedAt: updatedAt
    });
  }

  return records;
}

/**
 * GET API 入口
 * - ?action=init   讀取清單、申請人清單、伺服器時間與工作表狀態
 * - ?action=lookup&applicant=...&group=...&date=YYYY/MM/DD  查詢指定條件既有紀錄
 * - ?action=query&dateFrom=YYYY/MM/DD&dateTo=YYYY/MM/DD&mealType=...  多日期查詢與匯出資料
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'init').trim();
    const ss = getSpreadsheet_();
    const now = new Date();
    const serverMeta = {
      serverTime: formatTaipeiNow_(now),
      todayTaipei: getTaipeiToday_(),
      taipeiHour: getTaipeiHour_(),
      isTodayLocked: getTaipeiHour_() >= LOCK_HOUR
    };

    if (action === 'init') {
      const listData = readLists_(ss);
      const appData = readApplicantGroups_(ss);

      // 將「申請人清單」的申請人合併至清單的申請人選單
      const mergedApplicants = listData.lists['申請人'].slice();
      for (const name in appData.applicantGroups) {
        if (mergedApplicants.indexOf(name) === -1) mergedApplicants.push(name);
      }
      listData.lists['申請人'] = mergedApplicants;

      return jsonResponse_({
        ok: true,
        lists: listData.lists,
        applicantGroups: appData.applicantGroups,
        allGroups: appData.allGroups,
        sheetStatus: {
          spreadsheetName: ss.getName(),
          listsSheet: listData.exists,
          listsMode: listData.mode,
          applicantsSheet: appData.exists,
          reportsSheet: Boolean(ss.getSheetByName(SHEET_NAMES.REPORTS))
        },
        server: serverMeta
      });
    }

    if (action === 'lookup') {
      const applicant = String(params.applicant || '').trim();
      const group = String(params.group || '').trim();
      const date = normalizeDateStr_(params.date);
      const all = readReports_(ss);
      const matches = all.filter(function (rec) {
        return rec.applicant === applicant && rec.group === group && rec.date === date;
      });
      return jsonResponse_({
        ok: true,
        records: matches,
        lockInfo: checkDateLocked_(date),
        server: serverMeta
      });
    }

    if (action === 'query') {
      const dateFrom = normalizeDateStr_(params.dateFrom || params.date);
      const dateTo = normalizeDateStr_(params.dateTo || params.date || params.dateFrom);
      const mealType = String(params.mealType || '').trim();
      const all = readReports_(ss);
      const filtered = all.filter(function (rec) {
        if (dateFrom && rec.date < dateFrom) return false;
        if (dateTo && rec.date > dateTo) return false;
        if (mealType && mealType !== '全部' && rec.mealType !== mealType) return false;
        return true;
      });
      return jsonResponse_({
        ok: true,
        records: filtered,
        server: serverMeta
      });
    }

    return jsonResponse_({ ok: false, error: '未知的 action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * POST API 入口
 * - action: 'save'   新增或更新一筆用餐回報（受 07:00 鎖定規則保護）
 * - action: 'delete' 刪除指定紀錄ID（受 07:00 鎖定規則保護）
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = String(payload.action || 'save').trim();
    const ss = getSpreadsheet_();

    if (action === 'save') {
      const rec = payload.record || {};
      const dateStr = normalizeDateStr_(rec.date);
      const lockCheck = checkDateLocked_(dateStr);
      if (lockCheck.locked) {
        return jsonResponse_({ ok: false, locked: true, error: lockCheck.reason });
      }

      const ensured = ensureReportSheet_(ss);
      const sheet = ensured.sheet;
      const headers = ensured.headers;
      const nowStr = formatTaipeiNow_(new Date());

      const existingRecords = readReports_(ss);
      let targetRow = -1;
      let recordId = String(rec.id || '').trim();

      if (recordId) {
        const byId = existingRecords.find(function (x) { return x.id === recordId; });
        if (byId) targetRow = byId.rowNumber;
      }

      const mealCountNum = Number(rec.mealCount || 0);
      const safeMealType = String(rec.mealType || (mealCountNum === 0 ? '不用餐' : '')).trim();
      const safePortion = mealCountNum === 0 ? '' : String(rec.portion || '1B').trim();

      // 若未帶入 ID 且沒有強制新增，依 申請人+組別+日期+餐別 自動比對是否更新
      if (targetRow === -1 && !payload.forceNew) {
        const byKey = existingRecords.find(function (x) {
          return x.applicant === String(rec.applicant || '').trim()
            && x.group === String(rec.group || '').trim()
            && x.date === dateStr
            && x.mealType === safeMealType;
        });
        if (byKey) {
          targetRow = byKey.rowNumber;
          recordId = byKey.id;
        }
      }

      if (!recordId) {
        recordId = 'MR_' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 900 + 100);
      }

      const fieldMap = {
        '申請人': String(rec.applicant || '').trim(),
        '組別': String(rec.group || '').trim(),
        '日期': dateStr,
        '不用餐姓名': String(rec.noMealNames || '').trim(),
        '用餐姓名': String(rec.mealNames || '').trim(),
        '身份': String(rec.identity || '').trim(),
        '身分': String(rec.identity || '').trim(),
        '餐別': safeMealType,
        '用餐別': safeMealType,
        '餐量': safePortion,
        '餐量B': safePortion,
        '用餐需求': String(rec.needs || '').trim(),
        '送餐地點': mealCountNum === 0 ? '' : String(rec.location || '').trim(),
        '飲料需求': String(rec.drink || '').trim(),
        '茶水需求': String(rec.drink || '').trim(),
        '餐具需求': mealCountNum === 0 ? '' : String(rec.utensils || '').trim(),
        '備註(包裝與特殊需求)': String(rec.notes || '').trim(),
        '備註': String(rec.notes || '').trim(),
        '不用餐人數': Number(rec.noMealCount || 0),
        '用餐人數': mealCountNum,
        '最後異動時間': nowStr,
        '更新時間': nowStr,
        '紀錄ID': recordId,
        'ID': recordId
      };

      const rowValues = headers.map(function (h) {
        return fieldMap.hasOwnProperty(h) ? fieldMap[h] : '';
      });

      if (targetRow !== -1) {
        sheet.getRange(targetRow, 1, 1, headers.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
        targetRow = sheet.getLastRow();
      }

      // 確保日期與最後異動時間以純文字格式儲存避免試算表時區錯位
      const dateCol = headers.indexOf('日期') + 1;
      if (dateCol > 0) sheet.getRange(targetRow, dateCol).setNumberFormat('@');
      const timeCol = headers.indexOf('最後異動時間') + 1;
      if (timeCol > 0) sheet.getRange(targetRow, timeCol).setNumberFormat('@');

      return jsonResponse_({
        ok: true,
        id: recordId,
        updatedAt: nowStr,
        rowNumber: targetRow
      });
    }

    if (action === 'delete') {
      const recordId = String(payload.id || '').trim();
      if (!recordId) return jsonResponse_({ ok: false, error: '缺少紀錄ID' });

      const existingRecords = readReports_(ss);
      const found = existingRecords.find(function (x) { return x.id === recordId; });
      if (!found) return jsonResponse_({ ok: false, error: '找不到欲刪除的紀錄' });

      const lockCheck = checkDateLocked_(found.date);
      if (lockCheck.locked) {
        return jsonResponse_({ ok: false, locked: true, error: lockCheck.reason });
      }

      const sheet = ss.getSheetByName(SHEET_NAMES.REPORTS);
      sheet.deleteRow(found.rowNumber);
      return jsonResponse_({ ok: true, deletedId: recordId });
    }

    return jsonResponse_({ ok: false, error: '不支援的 POST action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/**
 * （選用）於 Apps Script 編輯器手動執行：自動補齊缺少的工作表與預設欄位標題（不覆蓋既有資料）
 */
function setupTemplateSheets() {
  const ss = getSpreadsheet_();

  if (!ss.getSheetByName(SHEET_NAMES.LISTS)) {
    const s = ss.insertSheet(SHEET_NAMES.LISTS);
    const cols = ['申請人', '身份', '餐別', '餐量', '用餐需求', '送餐地點', '飲料需求', '餐具需求'];
    s.appendRow(cols);
    const maxLen = Math.max.apply(null, cols.map(function (c) { return DEFAULT_LISTS[c].length; }));
    for (let r = 0; r < maxLen; r++) {
      s.appendRow(cols.map(function (c) { return DEFAULT_LISTS[c][r] || ''; }));
    }
    s.setFrozenRows(1);
  }

  if (!ss.getSheetByName(SHEET_NAMES.APPLICANTS)) {
    const s = ss.insertSheet(SHEET_NAMES.APPLICANTS);
    s.appendRow(['申請人', '組別']);
    s.setFrozenRows(1);
  }

  ensureReportSheet_(ss);
}
