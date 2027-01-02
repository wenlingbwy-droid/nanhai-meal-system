/**
 * 南海寺用餐回報及統計系統 — Google Apps Script 後端 API
 * 請貼入對應試算表的「擴充功能 → Apps Script」並部署為網路應用程式。
 *
 * 工作表：
 * - 「清單」：各欄位下拉與按鈕選項
 * - 「申請人清單」：申請人與負責組別對應
 * - 「用餐回報」：入寺與用餐回報紀錄
 * - 「茶水申請」：茶水飲料與點心申請紀錄（支援獨立申請與用餐回報步驟3自動同步）
 *
 * 【更新部署不換網址步驟】
 * 1. 貼入最新 Code.gs 並儲存。
 * 2. 點「部署 → 管理部署作業 → 編輯（鉛筆）→ 版本選『建立新版本』→ 部署」。
 */

const FALLBACK_SPREADSHEET_ID = '';
const TIMEZONE = 'Asia/Taipei';
const LOCK_HOUR = 9; // 當日早上 09:00 鎖定異動

const SHEET_NAMES = {
  LISTS: '清單',
  APPLICANTS: '申請人清單',
  REPORTS: '用餐回報',
  TEA: '茶水申請'
};

const REPORT_HEADERS = [
  '申請人',
  '組別',
  '日期',
  '不用餐姓名',
  '用餐姓名',
  '身份',
  '餐別',
  '特殊餐',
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

const TEA_HEADERS = [
  '申請人',
  '單位',
  '日期',
  '領取時間',
  '飲料項目明細',
  '溫度',
  '飲料總量(B)',
  '飲料總量(桶)',
  '飲料總量(瓶)',
  '點心(份)',
  '備註',
  '最後異動時間',
  '紀錄ID',
  '來源'
];

const DEFAULT_LISTS = {
  申請人: [],
  身份: ['義工', '法師', '貴賓', '常住', '護淨'],
  餐別: ['早齋', '午齋', '藥石'],
  特殊餐: ['一般', '貴賓', '麵食', '包饅+水果'],
  餐量: ['0.5', '0.7', '1', '1.5', '2'],
  用餐需求: ['X湯', 'X水果', 'X副食', 'X奶製品', '貴賓', '外帶', '自備餐盒'],
  送餐地點: ['自取', '義工教室', '巡查亭', '客1', '客2', '簡報1', '簡報2', '陽光廚房', '行3', '守衛亭'],
  飲料需求: ['當日茶水', '特調', '白開水', '無糖', '無咖啡因', '運動飲料', '冰飲'],
  餐具需求: ['自備餐具', '免洗筷', '免洗湯匙', '免洗筷＋湯匙'],
  系統版本: []
};

const LIST_HEADER_ALIASES = {
  申請人: ['申請人', '填報人', '護淨', '聯絡人'],
  身份: ['身份', '身分'],
  餐別: ['餐別', '用餐別', '餐次'],
  特殊餐: ['特殊餐', '特殊餐點', '特餐'],
  餐量: ['餐量', '餐量B', '飯量', '餐盒規格'],
  用餐需求: ['用餐需求', '特殊需求', '特殊餐需求'],
  送餐地點: ['送餐地點', '取餐地點', '配送地點'],
  飲料需求: ['飲料需求', '茶水需求', '飲品需求'],
  餐具需求: ['餐具需求', '餐具'],
  系統版本: ['系統版本', '最低系統版本', '版本', 'version', 'Version']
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

function formatTaipeiNow_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), TIMEZONE, 'yyyy/MM/dd HH:mm:ss');
}

function getTaipeiToday_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy/MM/dd');
}

function getTaipeiHour_() {
  return Number(Utilities.formatDate(new Date(), TIMEZONE, 'HH'));
}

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
    return { locked: true, reason: '當日已逾 09:00 截止時間，系統已鎖定新增、修改與刪除' };
  }
  return { locked: false, reason: '' };
}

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

function ensureSheetHeaders_(ss, sheetName, requiredHeaders) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(requiredHeaders);
    sheet.setFrozenRows(1);
    return { sheet: sheet, headers: requiredHeaders.slice() };
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(requiredHeaders);
    sheet.setFrozenRows(1);
    return { sheet: sheet, headers: requiredHeaders.slice() };
  }

  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });

  const missing = [];
  for (let i = 0; i < requiredHeaders.length; i++) {
    const h = requiredHeaders[i];
    if (currentHeaders.indexOf(h) === -1) {
      if (h === '備註(包裝與特殊需求)' && currentHeaders.indexOf('備註') !== -1) continue;
      if (h === '單位' && currentHeaders.indexOf('組別') !== -1) continue;
      missing.push(h);
    }
  }
  if (missing.length > 0) {
    sheet.getRange(1, currentHeaders.length + 1, 1, missing.length).setValues([missing]);
    return { sheet: sheet, headers: currentHeaders.concat(missing) };
  }

  return { sheet: sheet, headers: currentHeaders };
}

function countNames_(raw) {
  const str = String(raw || '').trim().replace(/[０-９]/g, function (ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xfee0);
  });
  if (!str) return 0;
  const parts = str.split(/[、,，;；\n\r]+/).map(function (s) { return s.trim(); }).filter(Boolean);
  let total = 0;
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i];
    const m = p.match(/(?:[（(]?\s*(\d{1,3})\s*(?:人|位|名|份|個)\s*[)）]?|[×xX*]\s*(\d{1,3}))$/);
    if (m) {
      const n = Number(m[1] || m[2] || 1);
      total += n > 0 ? Math.min(n, 200) : 1;
    } else {
      total += 1;
    }
  }
  return total;
}

function sumDrinkUnitFromDetails_(rawDetails, targetUnit) {
  const str = String(rawDetails || '').trim();
  if (!str) return 0;
  const parts = str.split(/[、,，;；]+/).map(function (s) { return s.trim(); }).filter(Boolean);
  let sum = 0;
  for (let i = 0; i < parts.length; i++) {
    const m = parts[i].match(/(\d+(?:\.\d+)?)\s*([Bb]|桶|瓶)$/);
    if (!m) continue;
    const u = m[2] === '桶' ? '桶' : m[2] === '瓶' ? '瓶' : 'B';
    if (u === targetUnit) {
      sum = Math.round((sum + Number(m[1] || 0)) * 100) / 100;
    }
  }
  return sum;
}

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
    group: idxOf(['組別', '單位']),
    date: idxOf(['日期']),
    noMealNames: idxOf(['不用餐姓名']),
    noMealCount: idxOf(['不用餐人數']),
    mealNames: idxOf(['用餐姓名']),
    mealCount: idxOf(['用餐人數']),
    identity: idxOf(['身份', '身分']),
    mealType: idxOf(['餐別', '用餐別']),
    specialMeal: idxOf(['特殊餐', '特殊餐點', '特餐']),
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

    const countedMeal = countNames_(mealNames);
    const countedNoMeal = countNames_(noMealNames);
    const rawMealNum = rawMealCount !== '' && !isNaN(Number(rawMealCount)) ? Number(rawMealCount) : 0;
    const rawNoMealNum = rawNoMealCount !== '' && !isNaN(Number(rawNoMealCount)) ? Number(rawNoMealCount) : 0;
    const parsedMealCount = rawMealNum > 0 ? Math.max(rawMealNum, countedMeal) : countedMeal;
    const parsedNoMealCount = rawNoMealNum > 0 ? Math.max(rawNoMealNum, countedNoMeal) : countedNoMeal;
    const rawMealType = String(getVal(col.mealType) || '').trim();
    const rawSpecialMeal = String(getVal(col.specialMeal) || '').trim();
    const resolvedSpecialMeal = parsedMealCount > 0 ? (rawSpecialMeal || '一般') : '';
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
      specialMeal: resolvedSpecialMeal,
      portion: parsedMealCount > 0 && resolvedSpecialMeal === '一般' ? (rawPortion || '1') : rawPortion,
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

function readTeaRecords_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.TEA);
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
    applicant: idxOf(['申請人', '姓名']),
    group: idxOf(['單位', '組別']),
    date: idxOf(['日期']),
    pickupTime: idxOf(['領取時間']),
    drinkDetails: idxOf(['飲料項目明細', '飲料需求', '茶水需求']),
    temperature: idxOf(['溫度']),
    totalB: idxOf(['飲料總量(B)', '飲料數量(B)']),
    totalBucket: idxOf(['飲料總量(桶)', '桶數(桶)']),
    totalBottle: idxOf(['飲料總量(瓶)', '瓶裝(瓶)']),
    snackCount: idxOf(['點心(份)', '點心']),
    notes: idxOf(['備註']),
    updatedAt: idxOf(['最後異動時間', '更新時間']),
    source: idxOf(['來源'])
  };

  const records = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const getVal = function (i) { return i === -1 ? '' : row[i]; };
    const applicant = String(getVal(col.applicant) || '').trim();
    const group = String(getVal(col.group) || '').trim();
    const date = normalizeDateStr_(getVal(col.date));
    if (!applicant && !group && !date) continue;

    const updatedRaw = getVal(col.updatedAt);
    let updatedAt = '';
    if (Object.prototype.toString.call(updatedRaw) === '[object Date]' && !isNaN(updatedRaw.getTime())) {
      updatedAt = formatTaipeiNow_(updatedRaw);
    } else {
      updatedAt = String(updatedRaw || '').trim();
    }

    const drinkDetailsStr = String(getVal(col.drinkDetails) || '').trim();
    const rawTotalBucket = col.totalBucket !== -1 ? Number(getVal(col.totalBucket) || 0) : sumDrinkUnitFromDetails_(drinkDetailsStr, '桶');
    const rawTotalBottle = col.totalBottle !== -1 ? Number(getVal(col.totalBottle) || 0) : sumDrinkUnitFromDetails_(drinkDetailsStr, '瓶');

    records.push({
      rowNumber: r + 1,
      id: String(getVal(col.id) || ('TEA_ROW_' + (r + 1))).trim(),
      applicant: applicant,
      group: group,
      date: date,
      pickupTime: String(getVal(col.pickupTime) || '').trim(),
      drinkDetails: drinkDetailsStr,
      temperature: String(getVal(col.temperature) || '').trim(),
      totalB: Number(getVal(col.totalB) || 0),
      totalBucket: rawTotalBucket,
      totalBottle: rawTotalBottle,
      snackCount: Number(getVal(col.snackCount) || 0),
      notes: String(getVal(col.notes) || '').trim(),
      updatedAt: updatedAt,
      source: String(getVal(col.source) || '獨立申請').trim()
    });
  }

  return records;
}

function upsertTeaRecord_(ss, teaRec, nowStr, forceNew) {
  const ensured = ensureSheetHeaders_(ss, SHEET_NAMES.TEA, TEA_HEADERS);
  const sheet = ensured.sheet;
  const headers = ensured.headers;
  const dateStr = normalizeDateStr_(teaRec.date);
  const existing = readTeaRecords_(ss);

  let targetRow = -1;
  let recordId = String(teaRec.id || '').trim();

  if (recordId) {
    const byId = existing.find(function (x) { return x.id === recordId; });
    if (byId) targetRow = byId.rowNumber;
  }

  if (targetRow === -1 && !forceNew) {
    const pickup = String(teaRec.pickupTime || '').trim();
    const byKey = existing.find(function (x) {
      return x.applicant === String(teaRec.applicant || '').trim()
        && x.group === String(teaRec.group || '').trim()
        && x.date === dateStr
        && x.pickupTime === pickup;
    });
    if (byKey) {
      targetRow = byKey.rowNumber;
      recordId = byKey.id;
    }
  }

  if (!recordId) {
    recordId = 'TEA_' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 900 + 100);
  }

  const fieldMap = {
    '申請人': String(teaRec.applicant || '').trim(),
    '姓名': String(teaRec.applicant || '').trim(),
    '單位': String(teaRec.group || '').trim(),
    '組別': String(teaRec.group || '').trim(),
    '日期': dateStr,
    '領取時間': String(teaRec.pickupTime || '').trim(),
    '飲料項目明細': String(teaRec.drinkDetails || '').trim(),
    '飲料需求': String(teaRec.drinkDetails || '').trim(),
    '溫度': String(teaRec.temperature || '').trim(),
    '飲料總量(B)': Number(teaRec.totalB || 0),
    '飲料總量(桶)': Number(teaRec.totalBucket || 0),
    '飲料總量(瓶)': Number(teaRec.totalBottle || 0),
    '點心(份)': Number(teaRec.snackCount || 0),
    '備註': String(teaRec.notes || '').trim(),
    '最後異動時間': nowStr,
    '更新時間': nowStr,
    '紀錄ID': recordId,
    'ID': recordId,
    '來源': String(teaRec.source || '獨立申請').trim()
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

  const dateCol = headers.indexOf('日期') + 1;
  if (dateCol > 0) sheet.getRange(targetRow, dateCol).setNumberFormat('@');
  const timeCol = headers.indexOf('最後異動時間') + 1;
  if (timeCol > 0) sheet.getRange(targetRow, timeCol).setNumberFormat('@');

  return { id: recordId, updatedAt: nowStr, rowNumber: targetRow };
}

function deleteTeaById_(ss, recordId) {
  const sheet = ss.getSheetByName(SHEET_NAMES.TEA);
  if (!sheet || sheet.getLastRow() <= 1) return false;
  const existing = readTeaRecords_(ss);
  const found = existing.find(function (x) { return x.id === recordId; });
  if (!found) return false;
  sheet.deleteRow(found.rowNumber);
  return true;
}

/**
 * 語意化數字版本比對（如 v2026.12.25.3 vs v2026.12.25.2）
 * 回傳 -1 表示 a < b，0 表示相等，1 表示 a > b
 */
function compareVersions_(a, b) {
  const parse = function (str) {
    const clean = String(str || '').trim().replace(/^[vV]/, '');
    if (!clean) return [];
    return clean.split('.').map(function (p) {
      const n = parseInt(p, 10);
      return isNaN(n) ? 0 : n;
    });
  };
  const pa = parse(a);
  const pb = parse(b);
  if (pb.length === 0) return 0;
  if (pa.length === 0) return -1;
  const len = Math.max(pa.length, pb.length);
  for (let i = 0; i < len; i++) {
    const va = i < pa.length ? pa[i] : 0;
    const vb = i < pb.length ? pb[i] : 0;
    if (va < vb) return -1;
    if (va > vb) return 1;
  }
  return 0;
}

/**
 * 讀取「清單」工作表中的「系統版本」並驗證前端版本是否相容
 * 若「清單」未填寫系統版本，則不阻擋；若前端版本小於清單設定版本（或未帶版本）則阻擋並要求重整
 */
function checkClientVersion_(ss, clientVersion, preloadedLists) {
  const listObj = preloadedLists || readLists_(ss).lists;
  const verArr = listObj && listObj['系統版本'] ? listObj['系統版本'] : [];
  const requiredVersion = verArr.length > 0 ? String(verArr[0] || '').trim() : '';
  if (!requiredVersion) {
    return { ok: true, requiredVersion: '' };
  }
  const clientVer = String(clientVersion || '').trim();
  if (compareVersions_(clientVer, requiredVersion) < 0) {
    return {
      ok: false,
      versionMismatch: true,
      requiredVersion: requiredVersion,
      clientVersion: clientVer || '舊版',
      error: '系統已更新至 ' + requiredVersion + '，您目前使用的版本（' + (clientVer || '舊版') + '）已過舊，請點選更新按鈕載入最新版。'
    };
  }
  return { ok: true, requiredVersion: requiredVersion };
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'init').trim();
    const clientVersion = String(params.clientVersion || '').trim();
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
      const verCheck = checkClientVersion_(ss, clientVersion, listData.lists);
      if (!verCheck.ok) {
        return jsonResponse_(verCheck);
      }
      serverMeta.requiredVersion = verCheck.requiredVersion;

      const appData = readApplicantGroups_(ss);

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
          reportsSheet: Boolean(ss.getSheetByName(SHEET_NAMES.REPORTS)),
          teaSheet: Boolean(ss.getSheetByName(SHEET_NAMES.TEA))
        },
        server: serverMeta
      });
    }

    // 查詢類 API（lookup / query / lookupTea / queryTea）執行前先驗證系統版本
    const verCheck = checkClientVersion_(ss, clientVersion);
    if (!verCheck.ok) {
      return jsonResponse_(verCheck);
    }
    serverMeta.requiredVersion = verCheck.requiredVersion;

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

    if (action === 'lookupTea') {
      const applicant = String(params.applicant || '').trim();
      const group = String(params.group || '').trim();
      const date = normalizeDateStr_(params.date);
      const all = readTeaRecords_(ss);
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

    if (action === 'queryTea') {
      const dateFrom = normalizeDateStr_(params.dateFrom || params.date);
      const dateTo = normalizeDateStr_(params.dateTo || params.date || params.dateFrom);
      const all = readTeaRecords_(ss);
      const filtered = all.filter(function (rec) {
        if (dateFrom && rec.date < dateFrom) return false;
        if (dateTo && rec.date > dateTo) return false;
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

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = String(payload.action || 'save').trim();
    const ss = getSpreadsheet_();

    // 存檔／刪除前先檢查「清單」工作表中的系統版本
    const verCheck = checkClientVersion_(ss, payload.clientVersion);
    if (!verCheck.ok) {
      return jsonResponse_(verCheck);
    }

    if (action === 'save') {
      const rec = payload.record || {};
      const dateStr = normalizeDateStr_(rec.date);
      const lockCheck = checkDateLocked_(dateStr);
      if (lockCheck.locked) {
        return jsonResponse_({ ok: false, locked: true, error: lockCheck.reason });
      }

      const ensured = ensureSheetHeaders_(ss, SHEET_NAMES.REPORTS, REPORT_HEADERS);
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
      const safeSpecialMeal = mealCountNum === 0 ? '' : (String(rec.specialMeal || '一般').trim() || '一般');
      const safePortion = mealCountNum === 0 || safeSpecialMeal !== '一般'
        ? ''
        : String(rec.portion || '1').trim().replace(/[Bb]$/, '');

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
        '單位': String(rec.group || '').trim(),
        '日期': dateStr,
        '不用餐姓名': String(rec.noMealNames || '').trim(),
        '用餐姓名': String(rec.mealNames || '').trim(),
        '身份': String(rec.identity || '').trim(),
        '身分': String(rec.identity || '').trim(),
        '餐別': safeMealType,
        '用餐別': safeMealType,
        '特殊餐': safeSpecialMeal,
        '特殊餐點': safeSpecialMeal,
        '特餐': safeSpecialMeal,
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

      const dateCol = headers.indexOf('日期') + 1;
      if (dateCol > 0) sheet.getRange(targetRow, dateCol).setNumberFormat('@');
      const timeCol = headers.indexOf('最後異動時間') + 1;
      if (timeCol > 0) sheet.getRange(targetRow, timeCol).setNumberFormat('@');

      // 同步步驟 3 茶水點心至「茶水申請」工作表
      const teaSync = payload.teaSync;
      const syncTeaId = 'SYNC_' + recordId;
      if (teaSync && teaSync.hasData) {
        upsertTeaRecord_(
          ss,
          {
            id: syncTeaId,
            applicant: rec.applicant,
            group: rec.group,
            date: dateStr,
            pickupTime: teaSync.pickupTime || '',
            drinkDetails: teaSync.drinkDetails || '',
            temperature: teaSync.temperature || '',
            totalB: Number(teaSync.totalB || 0),
            totalBucket: Number(teaSync.totalBucket || 0),
            totalBottle: Number(teaSync.totalBottle || 0),
            snackCount: Number(teaSync.snackCount || 0),
            notes: teaSync.notes || '',
            source: '用餐回報同步'
          },
          nowStr,
          false
        );
      } else {
        deleteTeaById_(ss, syncTeaId);
      }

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
      deleteTeaById_(ss, 'SYNC_' + recordId);
      return jsonResponse_({ ok: true, deletedId: recordId });
    }

    if (action === 'saveTea') {
      const rec = payload.record || {};
      const dateStr = normalizeDateStr_(rec.date);
      const lockCheck = checkDateLocked_(dateStr);
      if (lockCheck.locked) {
        return jsonResponse_({ ok: false, locked: true, error: lockCheck.reason });
      }

      const nowStr = formatTaipeiNow_(new Date());
      const saved = upsertTeaRecord_(ss, { ...rec, date: dateStr, source: rec.source || '獨立申請' }, nowStr, Boolean(payload.forceNew));
      return jsonResponse_({
        ok: true,
        id: saved.id,
        updatedAt: saved.updatedAt,
        rowNumber: saved.rowNumber
      });
    }

    if (action === 'deleteTea') {
      const recordId = String(payload.id || '').trim();
      if (!recordId) return jsonResponse_({ ok: false, error: '缺少茶水紀錄ID' });

      const existing = readTeaRecords_(ss);
      const found = existing.find(function (x) { return x.id === recordId; });
      if (!found) return jsonResponse_({ ok: false, error: '找不到欲刪除的茶水紀錄' });

      const lockCheck = checkDateLocked_(found.date);
      if (lockCheck.locked) {
        return jsonResponse_({ ok: false, locked: true, error: lockCheck.reason });
      }

      const sheet = ss.getSheetByName(SHEET_NAMES.TEA);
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

function setupTemplateSheets() {
  const ss = getSpreadsheet_();

  if (!ss.getSheetByName(SHEET_NAMES.LISTS)) {
    const s = ss.insertSheet(SHEET_NAMES.LISTS);
    const cols = ['申請人', '身份', '餐別', '特殊餐', '餐量', '用餐需求', '送餐地點', '飲料需求', '餐具需求'];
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

  ensureSheetHeaders_(ss, SHEET_NAMES.REPORTS, REPORT_HEADERS);
  ensureSheetHeaders_(ss, SHEET_NAMES.TEA, TEA_HEADERS);
}
