/**
 * 南海寺用餐回報及統計系統 — Excel 報表匯出器（三合一大全套）
 * 1. 餐點登記及配送明細表（雙工作表，純數字餐量 0.5 / 0.7 / 1 / 1.5 / 2 ＋ 動態特殊餐欄位、$G$4 動態標題公式、空白列隱藏、0 顯示 -）
 * 2. 茶水點心登記表（動態帶入後台清單飲料欄、含早齋後/午齋後/全天總計公式、空白列隱藏、無尾端小數點、0 顯示 -）
 * 3. 取餐登記表（實名制簽到表，完全比照 取餐登記表.pdf，依送餐地點分頁、一排最多14組10列、自動縮字）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('exceljs'));
  } else {
    root.MealExcelExporter = factory(root.ExcelJS);
  }
})(typeof self !== 'undefined' ? self : this, function (ExcelJSRef) {
  const STANDARD_PORTIONS = ['0.5', '0.7', '1', '1.5', '2'];
  // 統計數值格式：不產生尾端小數點（如 2.），且數值為 0 時統一顯示 "-"
  const INT_DASH_FMT = '#,##0;-#,##0;"-"';
  const DEC_DASH_FMT = 'General;-General;"-"';
  const GROUP_DASH_FMT = '#,##0" 組";-#,##0" 組";"-"';
  const DEFAULT_ROUTE_STATIONS = [
    '巡查亭',
    '客1',
    '客2',
    '簡報1',
    '簡報2',
    '陽光廚房',
    '行3',
    '守衛亭'
  ];

  const FONT_NAME = 'Microsoft JhengHei';

  const THIN_BORDER = {
    top: { style: 'thin', color: { argb: 'FFD0D7DE' } },
    left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
    bottom: { style: 'thin', color: { argb: 'FFD0D7DE' } },
    right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
  };

  const DARK_BORDER = {
    top: { style: 'thin', color: { argb: 'FF595959' } },
    left: { style: 'thin', color: { argb: 'FF595959' } },
    bottom: { style: 'thin', color: { argb: 'FF595959' } },
    right: { style: 'thin', color: { argb: 'FF595959' } }
  };

  const SUBTOTAL_BORDER = {
    top: { style: 'thin', color: { argb: 'FF8EA9DB' } },
    left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
    bottom: { style: 'medium', color: { argb: 'FF4472C4' } },
    right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
  };

  const TOTAL_BORDER = {
    top: { style: 'double', color: { argb: 'FF800000' } },
    left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
    bottom: { style: 'medium', color: { argb: 'FF800000' } },
    right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
  };

  function getExcelJS() {
    if (ExcelJSRef) return ExcelJSRef;
    if (typeof window !== 'undefined' && window.ExcelJS) return window.ExcelJS;
    throw new Error('ExcelJS 函式庫尚未載入，請確認網路連線或重新整理頁面。');
  }

  function colNumToLetter(num) {
    let n = num;
    let str = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      str = String.fromCharCode(65 + rem) + str;
      n = Math.floor((n - 1) / 26);
    }
    return str;
  }

  function parseDateParts(dateStr) {
    const m = String(dateStr || '').trim().match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (!m) {
      const now = new Date();
      return { y: now.getFullYear(), m: now.getMonth() + 1, d: now.getDate() };
    }
    return { y: Number(m[1]), m: Number(m[2]), d: Number(m[3]) };
  }

  function weekdayZh(y, m, d) {
    const names = ['日', '一', '二', '三', '四', '五', '六'];
    return names[new Date(y, m - 1, d).getDay()];
  }

  function normalizePortionKey(raw) {
    const s = String(raw || '1').trim().replace(/[Bb]$/i, '');
    if (!s) return '1';
    const num = Number(s);
    if (!isNaN(num) && num > 0) {
      return Number.isInteger(num) ? String(num) : String(Math.round(num * 100) / 100);
    }
    return s;
  }

  function styleCell(cell, opts) {
    if (opts.font) cell.font = { name: FONT_NAME, ...opts.font };
    if (opts.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.fill } };
    if (opts.alignment) cell.alignment = opts.alignment;
    if (opts.border) cell.border = opts.border;
    if (opts.numFmt) cell.numFmt = opts.numFmt;
  }

  function triggerDownload(buffer, filename) {
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  // ============================================================================
  // 報表 1：餐點登記及配送明細表（0.5 / 0.7 / 1 / 1.5 / 2 ＋ 動態特殊餐欄位）
  // ============================================================================
  function getSpecialMealName(rec) {
    const sm = String((rec && rec.specialMeal) || '').trim();
    if (!sm || sm === '一般') return '';
    return sm;
  }

  function getRecordQtyKey(rec) {
    const sm = getSpecialMealName(rec);
    if (sm) return `S:${sm}`;
    return `P:${normalizePortionKey(rec && rec.portion)}`;
  }

  function formatSpecialCol(rec) {
    const items = [];
    const pushTokens = (raw) => {
      if (!raw) return;
      String(raw)
        .split(/[、,，;；]+/)
        .map((s) => s.trim())
        .filter((s) => s && s !== '無')
        .forEach((t) => {
          if (!items.includes(t)) items.push(t);
        });
    };
    pushTokens(rec.utensils);
    pushTokens(rec.needs);
    return items.join('、');
  }

  /**
   * 彙整數量欄定義（固定 G~K 為 0.5B~2B；如有自訂數字餐量排在其後；如有特殊餐則接續於 K 欄之後）
   */
  function collectQtyColumns(records) {
    const cols = STANDARD_PORTIONS.map((p) => ({
      key: `P:${p}`,
      label: `${p}B`,
      isSpecialMeal: false
    }));
    const seen = new Set(cols.map((c) => c.key));
    const customPortions = [];
    const specialMeals = [];

    (records || []).forEach((rec) => {
      if (Number(rec.mealCount || 0) <= 0) return;
      const sm = getSpecialMealName(rec);
      if (sm) {
        const key = `S:${sm}`;
        if (!seen.has(key)) {
          seen.add(key);
          specialMeals.push({ key, label: sm, isSpecialMeal: true });
        }
      } else {
        const p = normalizePortionKey(rec.portion);
        const key = `P:${p}`;
        if (p && !seen.has(key)) {
          seen.add(key);
          customPortions.push({ key, label: `${p}B`, isSpecialMeal: false });
        }
      }
    });

    return [...cols, ...customPortions, ...specialMeals];
  }

  function makeEmptyCounts(qtyColumns) {
    const obj = {};
    qtyColumns.forEach((c) => { obj[c.key] = 0; });
    return obj;
  }

  function formatQtySummary(counts, qtyColumns) {
    const parts = [];
    (qtyColumns || []).forEach((c) => {
      if ((counts[c.key] || 0) > 0) parts.push(`${c.label}×${counts[c.key]}`);
    });
    return parts.join('、');
  }

  function aggregateRecords(records, qtyColumns) {
    const cols = qtyColumns || collectQtyColumns(records);
    const active = (records || []).filter((r) => Number(r.mealCount || 0) > 0);
    const map = new Map();

    active.forEach((rec) => {
      const location = String(rec.location || '義工教室').trim() || '義工教室';
      const group = String(rec.group || rec.applicant || '未填組別').trim();
      const special = formatSpecialCol(rec);
      const notes = String(rec.notes || '').trim();
      const qKey = getRecordQtyKey(rec);
      const qty = Number(rec.mealCount || 0);

      const key = `${location}||${group}||${special}||${notes}`;
      if (!map.has(key)) {
        map.set(key, {
          location,
          group,
          special,
          notes,
          names: [],
          counts: makeEmptyCounts(cols)
        });
      }
      const entry = map.get(key);
      entry.counts[qKey] = (entry.counts[qKey] || 0) + qty;
      const recNames = splitRosterNames(rec.mealNames);
      if (recNames.length > 0) {
        entry.names.push(...recNames);
      }
    });

    return Array.from(map.values());
  }

  function buildMidFormulaDynamic(rowNum, qtyColumns) {
    const terms = qtyColumns.map((colDef, idx) => {
      const colL = colNumToLetter(7 + idx);
      return `IF(${colL}${rowNum}>0,"、"&$${colL}$4&"×"&${colL}${rowNum},"")`;
    });
    return `IFERROR(MID(${terms.join('&')},2,200),"")`;
  }

  function buildConcatFormula(colLetter, rowNumbers) {
    const terms = rowNumbers.map((r) => `IF($${colLetter}$${r}<>"","、"&$${colLetter}$${r},"")`);
    return `IFERROR(MID(${terms.join('&')},2,1000),"")`;
  }

  function computeRowDetailText(item, qtyColumns) {
    const summary = formatQtySummary(item.counts, qtyColumns);
    if (!summary) return '';
    const label = item.group || '未填組別';
    const extra = [summary, item.special, item.notes].filter(Boolean).join('，');
    return `${label}(${extra})`;
  }

  function buildWorkbook({ dateStr, mealType = '午齋', records = [] }) {
    const ExcelJS = getExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = '南海寺用餐回報及統計系統';
    wb.created = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const { y, m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}/${String(d).padStart(2, '0')}`;
    const wk = weekdayZh(y, m, d);

    const qtyColumns = collectQtyColumns(records);
    const pCount = qtyColumns.length; // 預設 5 (G~K)，有特殊餐或自訂餐量自動往 K 欄右側加欄
    const lastQtyColIdx = 6 + pCount;
    const lastQtyColL = colNumToLetter(lastQtyColIdx);
    const detailColIdx = lastQtyColIdx + 1;
    const detailColL = colNumToLetter(detailColIdx);

    const aggregated = aggregateRecords(records, qtyColumns);
    const selfPickupRows = aggregated.filter((x) => x.location === '自取');
    const classroomRows = aggregated.filter((x) => x.location === '義工教室');
    const otherRows = aggregated.filter((x) => x.location !== '自取' && x.location !== '義工教室');

    const routeStations = DEFAULT_ROUTE_STATIONS.slice();
    otherRows.forEach((x) => {
      if (!routeStations.includes(x.location)) routeStations.push(x.location);
    });

    const makeBlankRow = (loc) => ({
      location: loc,
      group: '',
      special: '',
      notes: '',
      counts: makeEmptyCounts(qtyColumns),
      isBlank: true
    });

    const deliveryRows = [];
    routeStations.forEach((station) => {
      const stationItems = otherRows.filter((x) => x.location === station);
      if (stationItems.length > 0) {
        stationItems.forEach((item) => deliveryRows.push(item));
      } else {
        deliveryRows.push(makeBlankRow(station));
      }
    });

    const zone1Rows = selfPickupRows.length > 0 ? [...selfPickupRows, makeBlankRow('自取')] : [makeBlankRow('自取'), makeBlankRow('自取')];
    const zone2Rows = classroomRows.length > 0 ? [...classroomRows, makeBlankRow('義工教室')] : [makeBlankRow('義工教室'), makeBlankRow('義工教室')];
    const zone3Rows = deliveryRows;

    // ==================== Sheet 1: 1_依送餐地點分類 ====================
    const ws1 = wb.addWorksheet('1_依送餐地點分類', { views: [{ showGridLines: true }] });
    ws1.columns = [
      { width: 12 },
      { width: 17.25 },
      { width: 32 },
      { width: 9 },
      { width: 22 },
      { width: 30 },
      ...qtyColumns.map((colDef) => ({
        width: colDef.isSpecialMeal ? Math.max(8.5, colDef.label.length * 2 + 2) : 7
      })),
      { width: 38 }
    ];

    ws1.getRow(1).height = 27.6;
    ws1.getRow(2).height = 7.8;
    ws1.mergeCells('A1:F1');
    ws1.mergeCells(`G1:${detailColL}2`);

    ws1.getCell('A1').value = `${mmdd}(${wk}) ${mealType}登記及配送明細表`;
    styleCell(ws1.getCell('A1'), {
      font: { bold: true, size: 14, color: { argb: 'FF1F4E78' } },
      alignment: { vertical: 'middle', horizontal: 'left' }
    });

    ws1.getCell('G1').value =
      '※ 說明：左側 A~F 欄為各組窗口核對與供餐配送檢視區（列印範圍）；右側為餐量與特殊餐數量登記輸入區（不列印）。';
    styleCell(ws1.getCell('G1'), {
      font: { size: 10, color: { argb: 'FF595959' } },
      alignment: { vertical: 'middle', horizontal: 'left', wrapText: true }
    });

    ws1.getRow(3).height = 24;
    ws1.mergeCells('A3:F3');
    ws1.mergeCells(`G3:${lastQtyColL}3`);
    ws1.getCell('A3').value = '【窗口核對 ＆ 配送明細】';
    ws1.getCell('G3').value = '【數量登記輸入區（不列印）】';
    ws1.getCell(`${detailColL}3`).value = '【系統自動串接】';

    for (let c = 1; c <= 6; c++) {
      styleCell(ws1.getRow(3).getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } },
        fill: 'FF2F5597',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }
    for (let c = 7; c <= lastQtyColIdx; c++) {
      styleCell(ws1.getRow(3).getCell(c), {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill: 'FF548235',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }
    styleCell(ws1.getRow(3).getCell(detailColIdx), {
      font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
      fill: 'FF7F7F7F',
      alignment: { vertical: 'middle', horizontal: 'center' },
      border: THIN_BORDER
    });

    ws1.getRow(4).height = 24.6;
    const headers1 = [
      '送餐地點',
      '登記組別 / 人員',
      '餐點明細與數量',
      '總份數',
      '特殊餐 / 餐具需求',
      '包裝與特殊需求備註',
      ...qtyColumns.map((c) => c.label),
      '系統組裝明細'
    ];
    headers1.forEach((h, i) => {
      const colIdx = i + 1;
      const cell = ws1.getRow(4).getCell(colIdx);
      cell.value = h;
      const fill = colIdx <= 6 ? 'FF4472C4' : colIdx <= lastQtyColIdx ? 'FF548235' : 'FF7F7F7F';
      styleCell(cell, {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill,
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
        border: THIN_BORDER
      });
    });

    let cursor = 5;
    const stationRowMap = new Map();

    function writeZone(rows, subtotalLabel) {
      const startRow = cursor;
      const zoneCounts = makeEmptyCounts(qtyColumns);
      let zoneGroupCount = 0;
      const zoneSpecials = [];
      const zoneDetails = [];
      const rowNums = [];

      rows.forEach((item, idx) => {
        const r = cursor++;
        rowNums.push(r);
        if (!stationRowMap.has(item.location)) stationRowMap.set(item.location, []);
        stationRowMap.get(item.location).push(r);

        const row = ws1.getRow(r);
        row.height = 24.6;
        const fillColor = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF9FAFC';

        const rowSum = qtyColumns.reduce((acc, c) => acc + (item.counts[c.key] || 0), 0);
        const summaryStr = formatQtySummary(item.counts, qtyColumns);
        const detailStr = computeRowDetailText(item, qtyColumns);

        if (rowSum > 0) {
          zoneGroupCount += 1;
          qtyColumns.forEach((c) => { zoneCounts[c.key] += item.counts[c.key] || 0; });
        } else {
          // 無資料的送餐地點分類列自動隱藏（保留列以維持工作表 2 公式連動）
          row.hidden = true;
        }
        if (item.special) zoneSpecials.push(item.special);
        if (detailStr) zoneDetails.push(detailStr);

        row.getCell(1).value = item.location;
        row.getCell(2).value = item.group || '';
        row.getCell(3).value = { formula: buildMidFormulaDynamic(r, qtyColumns), result: summaryStr };
        row.getCell(4).value = { formula: `IF(SUM(G${r}:${lastQtyColL}${r})>0,SUM(G${r}:${lastQtyColL}${r}),"")`, result: rowSum > 0 ? rowSum : '' };
        row.getCell(5).value = item.special || '';
        row.getCell(6).value = item.notes || '';

        qtyColumns.forEach((cDef, kIdx) => {
          const v = item.counts[cDef.key] || 0;
          row.getCell(7 + kIdx).value = v > 0 ? v : null;
        });

        row.getCell(detailColIdx).value = {
          formula: `IF(SUM(G${r}:${lastQtyColL}${r})=0,"",IF(B${r}="","未填組別",B${r})&"("&C${r}&IF(E${r}<>"","，"&E${r},"")&IF(F${r}<>"","，"&F${r},"")&")")`,
          result: detailStr
        };

        for (let c = 1; c <= detailColIdx; c++) {
          const isNum = c === 4 || (c >= 7 && c <= lastQtyColIdx);
          const isInputCol = c >= 7 && c <= lastQtyColIdx;
          const isAutoCol = c === detailColIdx;
          styleCell(row.getCell(c), {
            font: {
              size: isAutoCol ? 9 : 10,
              bold: c === 4,
              color: { argb: isInputCol ? 'FF0000FF' : isAutoCol ? 'FF808080' : 'FF000000' }
            },
            fill: fillColor,
            alignment: {
              vertical: 'middle',
              horizontal: c === 1 || isNum ? 'center' : 'left',
              wrapText: c === 3 || c === 5 || c === 6 || isAutoCol
            },
            border: THIN_BORDER,
            numFmt: isNum ? INT_DASH_FMT : undefined
          });
        }
      });

      const endRow = cursor - 1;
      const subRow = cursor++;
      const sRow = ws1.getRow(subRow);
      sRow.height = 24.6;
      ws1.mergeCells(`A${subRow}:B${subRow}`);

      const subTotalMeals = qtyColumns.reduce((acc, c) => acc + zoneCounts[c.key], 0);
      const subSummary = formatQtySummary(zoneCounts, qtyColumns);
      const subSpecialsStr = zoneSpecials.join('、');
      const subDetailsStr = zoneDetails.join('、');
      const subGroupsStr = zoneGroupCount > 0 ? `共 ${zoneGroupCount} 組` : '';

      sRow.getCell(1).value = subtotalLabel;
      sRow.getCell(3).value = { formula: buildMidFormulaDynamic(subRow, qtyColumns), result: subSummary };
      sRow.getCell(4).value = { formula: `SUM(D${startRow}:D${endRow})`, result: subTotalMeals };
      sRow.getCell(5).value = { formula: buildConcatFormula('E', rowNums), result: subSpecialsStr };
      sRow.getCell(6).value = {
        formula: `IF(COUNTIF(D${startRow}:D${endRow},">0")>0,"共 "&COUNTIF(D${startRow}:D${endRow},">0")&" 組","")`,
        result: subGroupsStr
      };

      qtyColumns.forEach((cDef, idx) => {
        const colL = colNumToLetter(7 + idx);
        sRow.getCell(7 + idx).value = {
          formula: `SUM(${colL}${startRow}:${colL}${endRow})`,
          result: zoneCounts[cDef.key]
        };
      });

      sRow.getCell(detailColIdx).value = { formula: buildConcatFormula(detailColL, rowNums), result: subDetailsStr };

      for (let c = 1; c <= detailColIdx; c++) {
        const isNum = c === 4 || (c >= 7 && c <= lastQtyColIdx);
        styleCell(sRow.getCell(c), {
          font: { bold: c !== detailColIdx, size: c === detailColIdx ? 9 : 10, color: { argb: c === detailColIdx ? 'FF595959' : 'FF1F4E78' } },
          fill: 'FFD9E1F2',
          alignment: {
            vertical: 'middle',
            horizontal: c === 1 || isNum ? 'center' : 'left',
            wrapText: c === 3 || c === 5 || c === 6 || c === detailColIdx
          },
          border: SUBTOTAL_BORDER,
          numFmt: isNum ? INT_DASH_FMT : undefined
        });
      }

      return { startRow, endRow, subRow, counts: zoneCounts, totalMeals: subTotalMeals, groupCount: zoneGroupCount, specialsStr: subSpecialsStr };
    }

    const z1 = writeZone(zone1Rows, '【自取】小計');
    const z2 = writeZone(zone2Rows, '【義工教室】小計');
    const z3 = writeZone(zone3Rows, '【外送地點】小計');

    const totRow = cursor;
    const gRow = ws1.getRow(totRow);
    gRow.height = 28.8;
    ws1.mergeCells(`A${totRow}:B${totRow}`);

    const grandCounts = {};
    qtyColumns.forEach((c) => { grandCounts[c.key] = z1.counts[c.key] + z2.counts[c.key] + z3.counts[c.key]; });
    const grandTotalMeals = z1.totalMeals + z2.totalMeals + z3.totalMeals;
    const grandGroups = z1.groupCount + z2.groupCount + z3.groupCount;
    const grandSpecials = [z1.specialsStr, z2.specialsStr, z3.specialsStr].filter(Boolean).join('、');

    gRow.getCell(1).value = `全場${mealType}總計`;
    gRow.getCell(3).value = { formula: buildMidFormulaDynamic(totRow, qtyColumns), result: formatQtySummary(grandCounts, qtyColumns) };
    gRow.getCell(4).value = { formula: `D${z1.subRow}+D${z2.subRow}+D${z3.subRow}`, result: grandTotalMeals };
    gRow.getCell(5).value = {
      formula: `IFERROR(MID(IF(E${z1.subRow}<>"","、"&E${z1.subRow},"")&IF(E${z2.subRow}<>"","、"&E${z2.subRow},"")&IF(E${z3.subRow}<>"","、"&E${z3.subRow},""),2,1000),"")`,
      result: grandSpecials
    };
    gRow.getCell(6).value = {
      formula: `"全場共 "&(COUNTIF(D${z1.startRow}:D${z1.endRow},">0")+COUNTIF(D${z2.startRow}:D${z2.endRow},">0")+COUNTIF(D${z3.startRow}:D${z3.endRow},">0"))&" 組"`,
      result: `全場共 ${grandGroups} 組`
    };

    qtyColumns.forEach((cDef, idx) => {
      const colL = colNumToLetter(7 + idx);
      gRow.getCell(7 + idx).value = {
        formula: `${colL}${z1.subRow}+${colL}${z2.subRow}+${colL}${z3.subRow}`,
        result: grandCounts[cDef.key]
      };
    });
    gRow.getCell(detailColIdx).value = '';

    for (let c = 1; c <= detailColIdx; c++) {
      const isNum = c === 4 || (c >= 7 && c <= lastQtyColIdx);
      styleCell(gRow.getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FF800000' } },
        fill: c <= lastQtyColIdx ? 'FFFCE4D6' : 'FFFFFFFF',
        alignment: { vertical: 'middle', horizontal: c === 1 || isNum ? 'center' : 'left', wrapText: c === 3 || c === 5 || c === 6 },
        border: c <= lastQtyColIdx ? TOTAL_BORDER : undefined,
        numFmt: isNum ? INT_DASH_FMT : undefined
      });
    }

    ws1.pageSetup = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      printArea: `A1:F${totRow}`,
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    };

    // ==================== Sheet 2: 2_依送餐地點分配明細 ====================
    const ws2 = wb.addWorksheet('2_依送餐地點分配明細', { views: [{ showGridLines: true }] });
    const s2LastQtyColIdx = 2 + pCount;
    const s2LastQtyColL = colNumToLetter(s2LastQtyColIdx);
    const s2TotalColIdx = s2LastQtyColIdx + 1;
    const s2TotalColL = colNumToLetter(s2TotalColIdx);
    const s2DetailColIdx = s2TotalColIdx + 1;
    const s2DetailColL = colNumToLetter(s2DetailColIdx);

    ws2.columns = [
      { width: 13 },
      { width: 8 },
      ...qtyColumns.map((colDef) => ({
        width: colDef.isSpecialMeal ? Math.max(8.5, colDef.label.length * 2 + 2) : 7
      })),
      { width: 10 },
      { width: 68 }
    ];

    ws2.getRow(1).height = 27.6;
    ws2.getRow(2).height = 18;
    ws2.getRow(3).height = 24;
    ws2.getRow(4).height = 24;

    ws2.mergeCells(`A1:${s2DetailColL}1`);
    ws2.mergeCells(`A2:${s2DetailColL}2`);
    ws2.mergeCells(`A3:${s2DetailColL}3`);

    ws2.getCell('A1').value = `${mmdd}(${wk}) 大寮各送餐地點餐量分配與分裝明細表`;
    styleCell(ws2.getCell('A1'), {
      font: { bold: true, size: 14, color: { argb: 'FF1F4E78' } },
      alignment: { vertical: 'middle', horizontal: 'left' }
    });

    ws2.getCell('A2').value =
      '※ 說明：本表所有數量、組數與各組分裝明細皆全自動抓取第一張表資料（免手動修改，可直接列印供大寮配餐打包）。';
    styleCell(ws2.getCell('A2'), {
      font: { size: 10, color: { argb: 'FF595959' } },
      alignment: { vertical: 'middle', horizontal: 'left' }
    });

    ws2.getCell('A3').value = '【各送餐地點餐量分配與各組分裝明細（依送餐動線排列）】';
    for (let c = 1; c <= s2DetailColIdx; c++) {
      styleCell(ws2.getRow(3).getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } },
        fill: 'FF2F5597',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }

    const headers2 = ['送餐地點', '組數', ...qtyColumns.map((c) => c.label), '總份數', '各組份數與打包明細（自動串接）'];
    headers2.forEach((h, idx) => {
      styleCell(ws2.getRow(4).getCell(idx + 1), {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill: 'FF4472C4',
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
        border: THIN_BORDER
      });
      ws2.getRow(4).getCell(idx + 1).value = h;
    });

    const sheet2Stations = [
      { name: '自取', rangeStart: z1.startRow, rangeEnd: z1.endRow, rows: zone1Rows },
      { name: '義工教室', rangeStart: z2.startRow, rangeEnd: z2.endRow, rows: zone2Rows },
      ...routeStations.map((st) => ({
        name: st,
        rangeStart: z3.startRow,
        rangeEnd: z3.endRow,
        rows: zone3Rows.filter((x) => x.location === st)
      }))
    ];

    const s1Name = '1_依送餐地點分類';
    let r2 = 5;
    sheet2Stations.forEach((st, idx) => {
      const rowNum = r2++;
      const row = ws2.getRow(rowNum);
      row.height = 27.6;
      const fillColor = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF9FAFC';

      const stCounts = makeEmptyCounts(qtyColumns);
      let stGroups = 0;
      const stDetails = [];
      st.rows.forEach((item) => {
        const s = qtyColumns.reduce((a, c) => a + (item.counts[c.key] || 0), 0);
        if (s > 0) {
          stGroups += 1;
          qtyColumns.forEach((c) => { stCounts[c.key] += item.counts[c.key] || 0; });
          const dStr = computeRowDetailText(item, qtyColumns);
          if (dStr) stDetails.push(dStr);
        }
      });
      const stTotal = qtyColumns.reduce((a, c) => a + stCounts[c.key], 0);
      const stDetailResult = stGroups > 0 ? `共 ${stGroups} 組：${stDetails.join('、')}` : '';

      const s1RowList = stationRowMap.get(st.name) || [];
      let detailFormula = '""';
      if (s1RowList.length === 1) {
        detailFormula = `IF(B${rowNum}=0,"","共 "&B${rowNum}&" 組："&'${s1Name}'!$${detailColL}$${s1RowList[0]})`;
      } else if (s1RowList.length > 1) {
        const concatInner = s1RowList
          .map((rn) => `IF('${s1Name}'!$${detailColL}$${rn}<>"","、"&'${s1Name}'!$${detailColL}$${rn},"")`)
          .join('&');
        detailFormula = `IF(B${rowNum}=0,"","共 "&B${rowNum}&" 組："&MID(${concatInner},2,1000))`;
      }

      row.getCell(1).value = st.name;
      row.getCell(2).value = {
        formula: `COUNTIFS('${s1Name}'!$A$${st.rangeStart}:$A$${st.rangeEnd},A${rowNum},'${s1Name}'!$D$${st.rangeStart}:$D$${st.rangeEnd},">0")`,
        result: stGroups
      };

      qtyColumns.forEach((cDef, kIdx) => {
        const qCol = colNumToLetter(7 + kIdx);
        row.getCell(3 + kIdx).value = {
          formula: `SUMIFS('${s1Name}'!$${qCol}$${st.rangeStart}:$${qCol}$${st.rangeEnd},'${s1Name}'!$A$${st.rangeStart}:$A$${st.rangeEnd},A${rowNum})`,
          result: stCounts[cDef.key]
        };
      });

      row.getCell(s2TotalColIdx).value = { formula: `SUM(C${rowNum}:${s2LastQtyColL}${rowNum})`, result: stTotal };
      row.getCell(s2DetailColIdx).value = { formula: detailFormula, result: stDetailResult };

      for (let c = 1; c <= s2DetailColIdx; c++) {
        const isNum = c >= 2 && c <= s2TotalColIdx;
        styleCell(row.getCell(c), {
          font: { size: 10, bold: c === 1 || c === s2TotalColIdx, color: { argb: 'FF000000' } },
          fill: fillColor,
          alignment: { vertical: 'middle', horizontal: c === s2DetailColIdx ? 'left' : 'center', wrapText: c === s2DetailColIdx },
          border: THIN_BORDER,
          numFmt: isNum ? INT_DASH_FMT : undefined
        });
      }
    });

    const lastStationRow = r2 - 1;
    const tot2Row = r2;
    const t2 = ws2.getRow(tot2Row);
    t2.height = 31.8;

    t2.getCell(1).value = '全場總計';
    t2.getCell(2).value = { formula: `SUM(B5:B${lastStationRow})`, result: grandGroups };

    qtyColumns.forEach((cDef, idx) => {
      const colL = colNumToLetter(3 + idx);
      t2.getCell(3 + idx).value = { formula: `SUM(${colL}5:${colL}${lastStationRow})`, result: grandCounts[cDef.key] };
    });

    t2.getCell(s2TotalColIdx).value = { formula: `SUM(${s2TotalColL}5:${s2TotalColL}${lastStationRow})`, result: grandTotalMeals };
    t2.getCell(s2DetailColIdx).value = {
      formula: `"自取 "&${s2TotalColL}5&" 份 ＋ 義工教室 "&${s2TotalColL}6&" 份 ＋ 外送地點 "&SUM(${s2TotalColL}7:${s2TotalColL}${lastStationRow})&" 份"`,
      result: `自取 ${z1.totalMeals} 份 ＋ 義工教室 ${z2.totalMeals} 份 ＋ 外送地點 ${z3.totalMeals} 份`
    };

    for (let c = 1; c <= s2DetailColIdx; c++) {
      styleCell(t2.getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FF800000' } },
        fill: 'FFFCE4D6',
        alignment: { vertical: 'middle', horizontal: c === s2DetailColIdx ? 'left' : 'center', wrapText: c === s2DetailColIdx },
        border: TOTAL_BORDER,
        numFmt: c === 2 ? GROUP_DASH_FMT : c >= 3 && c <= s2TotalColIdx ? INT_DASH_FMT : undefined
      });
    }

    ws2.pageSetup = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      printArea: `A1:${s2DetailColL}${tot2Row}`,
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    };

    return wb;
  }

  // ============================================================================
  // 報表 2：飲料與點心訂購登記表（飲料欄位動態帶入後台「清單」飲料需求，保留 v7 公式與統計結構）
  // ============================================================================
  const FALLBACK_TEA_DRINK_COLS = ['當日茶水', '開水', '無糖', '無咖啡因', '瓶裝飲料', '運動飲料', '冰飲'];

  function normalizeTempLabel(raw) {
    const s = String(raw || '').trim();
    if (s.includes('冰') || s.includes('冷')) return '冰';
    if (s.includes('熱')) return '熱';
    if (s.includes('常溫')) return '常溫';
    return '常溫';
  }

  function resolveTeaDrinkColumns(drinkColumns) {
    const cleaned = [];
    (drinkColumns || []).forEach((item) => {
      const s = String(item || '').trim();
      if (!s || s === '無' || s === '其他') return;
      if (!cleaned.includes(s)) cleaned.push(s);
    });
    return cleaned.length > 0 ? cleaned : FALLBACK_TEA_DRINK_COLS.slice();
  }

  function findDrinkColIndex(drinkName, colsList) {
    const n = String(drinkName || '').trim();
    // 1. 精準比對
    let idx = colsList.indexOf(n);
    if (idx !== -1) return idx;
    // 2. 常見同義別名相容（例如 白開水 <-> 開水）
    if (n === '白開水') {
      idx = colsList.indexOf('開水');
      if (idx !== -1) return idx;
    }
    if (n === '開水') {
      idx = colsList.indexOf('白開水');
      if (idx !== -1) return idx;
    }
    return -1;
  }

  /**
   * 將茶水申請紀錄拆分為符合 Excel 表格的列（動態對應清單飲料欄；同筆不同溫度或單位自動分列，確保 B / 桶 / 瓶統計互不混加，點心不重複計）
   */
  function expandTeaRowsForExcel(teaRecords, baseDrinkCols) {
    const colsList = resolveTeaDrinkColumns(baseDrinkCols);
    let hasOtherDrink = false;

    const parsedRecords = (teaRecords || []).map((rec) => {
      const applicant = String(rec.applicant || '').trim();
      const unit = String(rec.group || rec.unit || '').trim();
      const pickupTime = String(rec.pickupTime || '').trim() || '午齋後';
      const snack = Number(rec.snackCount || 0);
      const baseNote = String(rec.notes || '').trim();
      const rawDetails = String(rec.drinkDetails || '').trim();
      const defaultTemp = normalizeTempLabel(rec.temperature);

      const tokens = rawDetails
        ? rawDetails.split(/[、,，;；]+/).map((s) => s.trim()).filter((s) => s && s !== '無')
        : [];

      const items = tokens.map((tok) => {
        let name = tok;
        let temp = defaultTemp;
        let qty = 1;
        let qtyUnit = '';

        const mQty = name.match(/^(.+?)\s*(\d+(?:\.\d+)?)\s*([Bb]|桶|瓶)?$/);
        if (mQty) {
          name = mQty[1].trim();
          qty = Number(mQty[2]) || 1;
          if (mQty[3] === '桶') qtyUnit = '桶';
          else if (mQty[3] === '瓶') qtyUnit = '瓶';
          else if (mQty[3]) qtyUnit = 'B';
        }
        const mTemp = name.match(/^(.+?)\s*[（(]([^)）]+)[)）]$/);
        if (mTemp) {
          name = mTemp[1].trim();
          temp = normalizeTempLabel(mTemp[2]);
        } else if (name.includes('冰') || name.includes('冷')) {
          temp = '冰';
        } else if (name.includes('熱')) {
          temp = '熱';
        }
        if (!qtyUnit) {
          qtyUnit = name.includes('瓶') ? '瓶' : 'B';
        }

        const idx = findDrinkColIndex(name, colsList);
        if (idx === -1) hasOtherDrink = true;
        return { name, temp, qty, qtyUnit, idx };
      });

      return { applicant, unit, pickupTime, snack, baseNote, items };
    });

    if (hasOtherDrink && !colsList.includes('其他')) {
      colsList.push('其他');
    }
    const otherColIdx = colsList.indexOf('其他');
    const colCount = colsList.length;

    const out = [];
    parsedRecords.forEach((rec) => {
      const byTempUnit = new Map();
      rec.items.forEach((it) => {
        const gKey = `${it.temp}||${it.qtyUnit}`;
        if (!byTempUnit.has(gKey)) {
          byTempUnit.set(gKey, { temp: it.temp, qtyUnit: it.qtyUnit, cols: Array(colCount).fill(0), extraNotes: [] });
        }
        const bucket = byTempUnit.get(gKey);
        const targetIdx = it.idx !== -1 ? it.idx : otherColIdx;
        if (targetIdx !== -1) {
          bucket.cols[targetIdx] = Math.round((bucket.cols[targetIdx] + it.qty) * 100) / 100;
        }
        if (it.idx === -1) {
          bucket.extraNotes.push(`${it.name} ${it.qty}${it.qtyUnit}`);
        }
      });

      if (byTempUnit.size === 0) {
        if (rec.snack > 0 || rec.baseNote) {
          out.push({
            applicant: rec.applicant,
            unit: rec.unit,
            cols: Array(colCount).fill(0),
            temp: '',
            qtyUnit: '',
            snack: rec.snack,
            pickupTime: rec.pickupTime,
            notes: rec.baseNote
          });
        }
        return;
      }

      let isFirst = true;
      byTempUnit.forEach((bucket) => {
        const noteParts = [];
        if (bucket.extraNotes.length) noteParts.push(bucket.extraNotes.join('、'));
        if (isFirst && rec.baseNote) noteParts.push(rec.baseNote);
        out.push({
          applicant: rec.applicant,
          unit: rec.unit,
          cols: bucket.cols,
          temp: bucket.temp,
          qtyUnit: bucket.qtyUnit,
          snack: isFirst ? rec.snack : 0,
          pickupTime: rec.pickupTime,
          notes: noteParts.join('；')
        });
        isFirst = false;
      });
    });

    return { colsList, rows: out };
  }

  function buildTeaWorkbook({ dateStr, teaRecords = [], drinkColumns = [] }) {
    const ExcelJS = getExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = '南海寺用餐回報及統計系統';
    wb.created = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const { y, m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}/${String(d).padStart(2, '0')}`;
    const wk = weekdayZh(y, m, d);

    const { colsList, rows: expanded } = expandTeaRowsForExcel(teaRecords, drinkColumns);
    const drinkCount = colsList.length;
    const firstDrinkColIdx = 4; // D
    const lastDrinkColIdx = firstDrinkColIdx + drinkCount - 1;
    const lastDrinkColL = colNumToLetter(lastDrinkColIdx);
    const tempColIdx = lastDrinkColIdx + 1;
    const tempColL = colNumToLetter(tempColIdx);
    const unitColIdx = lastDrinkColIdx + 2;
    const unitColL = colNumToLetter(unitColIdx);
    const qtyBColIdx = lastDrinkColIdx + 3;
    const qtyBColL = colNumToLetter(qtyBColIdx);
    const qtyBucketColIdx = lastDrinkColIdx + 4;
    const qtyBucketColL = colNumToLetter(qtyBucketColIdx);
    const qtyBottleColIdx = lastDrinkColIdx + 5;
    const qtyBottleColL = colNumToLetter(qtyBottleColIdx);
    const snackColIdx = lastDrinkColIdx + 6;
    const snackColL = colNumToLetter(snackColIdx);
    const pickupColIdx = lastDrinkColIdx + 7;
    const pickupColL = colNumToLetter(pickupColIdx);
    const noteColIdx = lastDrinkColIdx + 8;
    const noteColL = colNumToLetter(noteColIdx);

    const ws = wb.addWorksheet('茶水點心登記表', { views: [{ showGridLines: true }] });
    ws.columns = [
      { width: 7 },    // A 編號
      { width: 11 },   // B 姓名
      { width: 12 },   // C 單位
      ...colsList.map((name) => ({ width: name.length >= 4 ? 10.5 : 9.5 })), // 動態飲料欄
      { width: 12.5 }, // 溫度
      { width: 9.5 },  // 單位(B/桶/瓶)
      { width: 10.5 }, // 飲料數量(B)
      { width: 9.5 },  // 桶數(桶)
      { width: 9.5 },  // 瓶裝(瓶)
      { width: 10 },   // 點心(份)
      { width: 14.5 }, // 領取時間
      { width: 22 }    // 備註
    ];

    ws.getRow(1).height = 30;
    ws.getRow(2).height = 34.05;

    ws.mergeCells(`A1:${noteColL}1`);

    ws.getCell('A1').value = `${mmdd} (${wk}) 茶水點心訂購登記表`;
    styleCell(ws.getCell('A1'), {
      font: { bold: true, size: 15, color: { argb: 'FFFFFFFF' } },
      fill: 'FF2F5597',
      alignment: { vertical: 'middle', horizontal: 'center' }
    });

    const headers = [
      '編號',
      '姓名',
      '單位',
      ...colsList,
      '溫度\n(冰/常溫/熱)',
      '單位\n(B/桶/瓶)',
      '飲料數量\n(B)',
      '桶數\n(桶)',
      '瓶裝\n(瓶)',
      '點心\n(份)',
      '領取時間\n(早齋後/午齋後)',
      '備註'
    ];
    headers.forEach((h, idx) => {
      const colIdx = idx + 1;
      const cell = ws.getRow(2).getCell(colIdx);
      cell.value = h;
      const hdrFill = colIdx === snackColIdx
        ? 'FFC55A11'
        : (colIdx === qtyBucketColIdx || colIdx === qtyBottleColIdx)
          ? 'FF3B6E8C'
          : 'FF2F5597';
      styleCell(cell, {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill: hdrFill,
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
        border: THIN_BORDER
      });
    });

    const minDataRows = Math.max(15, expanded.length);
    const dataStart = 3;
    const dataEnd = dataStart + minDataRows - 1;

    for (let i = 0; i < minDataRows; i++) {
      const r = dataStart + i;
      const row = ws.getRow(r);
      row.height = 22.95;
      const item = expanded[i] || null;
      const fill = i % 2 === 0 ? 'FFFFFFFF' : 'FFF9FBFC';
      if (!item) {
        row.hidden = true;
      }

      row.getCell(1).value = i + 1;
      row.getCell(2).value = item ? item.applicant : '';
      row.getCell(3).value = item ? item.unit : '';

      let rowDrinkSum = 0;
      for (let k = 0; k < drinkCount; k++) {
        const v = item ? item.cols[k] : 0;
        row.getCell(firstDrinkColIdx + k).value = v > 0 ? v : null;
        rowDrinkSum = Math.round((rowDrinkSum + v) * 100) / 100;
      }

      const rowUnit = item ? (item.qtyUnit || '') : '';
      row.getCell(tempColIdx).value = item ? item.temp : '';
      row.getCell(unitColIdx).value = rowUnit;
      row.getCell(qtyBColIdx).value = {
        formula: `IF(AND(${unitColL}${r}="B",SUM(D${r}:${lastDrinkColL}${r})>0),SUM(D${r}:${lastDrinkColL}${r}),"")`,
        result: rowUnit === 'B' && rowDrinkSum > 0 ? rowDrinkSum : ''
      };
      row.getCell(qtyBucketColIdx).value = {
        formula: `IF(AND(${unitColL}${r}="桶",SUM(D${r}:${lastDrinkColL}${r})>0),SUM(D${r}:${lastDrinkColL}${r}),"")`,
        result: rowUnit === '桶' && rowDrinkSum > 0 ? rowDrinkSum : ''
      };
      row.getCell(qtyBottleColIdx).value = {
        formula: `IF(AND(${unitColL}${r}="瓶",SUM(D${r}:${lastDrinkColL}${r})>0),SUM(D${r}:${lastDrinkColL}${r}),"")`,
        result: rowUnit === '瓶' && rowDrinkSum > 0 ? rowDrinkSum : ''
      };
      row.getCell(snackColIdx).value = item && item.snack > 0 ? item.snack : null;
      row.getCell(pickupColIdx).value = item ? item.pickupTime : '';
      row.getCell(noteColIdx).value = item ? item.notes : '';

      for (let c = 1; c <= noteColIdx; c++) {
        const isDrinkDec = (c >= firstDrinkColIdx && c <= lastDrinkColIdx) || c === qtyBColIdx;
        const isIntQty = c === qtyBucketColIdx || c === qtyBottleColIdx || c === snackColIdx;
        const isBoldQty = c === qtyBColIdx || c === qtyBucketColIdx || c === qtyBottleColIdx || c === snackColIdx;
        styleCell(row.getCell(c), {
          font: { size: 10, bold: isBoldQty, color: { argb: c === snackColIdx ? 'FFC55A11' : 'FF000000' } },
          fill: c === snackColIdx ? 'FFFFF8F3' : fill,
          alignment: { vertical: 'middle', horizontal: c === noteColIdx ? 'left' : 'center', wrapText: c === noteColIdx },
          border: THIN_BORDER,
          numFmt: isDrinkDec ? DEC_DASH_FMT : isIntQty ? INT_DASH_FMT : undefined
        });
      }
    }

    function calcBucket(pickup, temp) {
      const cols = Array(drinkCount).fill(0);
      let sumB = 0;
      let sumBucket = 0;
      let sumBottle = 0;
      expanded.forEach((it) => {
        if (it.pickupTime === pickup && it.temp === temp) {
          let rowSum = 0;
          for (let k = 0; k < drinkCount; k++) {
            cols[k] = Math.round((cols[k] + it.cols[k]) * 100) / 100;
            rowSum = Math.round((rowSum + it.cols[k]) * 100) / 100;
          }
          if (it.qtyUnit === '桶') sumBucket = Math.round((sumBucket + rowSum) * 100) / 100;
          else if (it.qtyUnit === '瓶') sumBottle = Math.round((sumBottle + rowSum) * 100) / 100;
          else if (it.qtyUnit === 'B') sumB = Math.round((sumB + rowSum) * 100) / 100;
        }
      });
      return { cols, sumB, sumBucket, sumBottle };
    }

    function calcSnackSum(pickup) {
      return expanded.reduce((acc, it) => acc + (it.pickupTime === pickup ? Number(it.snack || 0) : 0), 0);
    }

    let cur = dataEnd + 1;
    function writeSessionSummary(pickupLabel) {
      const hdrRow = cur++;
      ws.getRow(hdrRow).height = 24;
      ws.mergeCells(`A${hdrRow}:${noteColL}${hdrRow}`);
      ws.getCell(`A${hdrRow}`).value = `⏰ 【${pickupLabel}】餐廳備餐統計表`;
      for (let c = 1; c <= noteColIdx; c++) {
        styleCell(ws.getRow(hdrRow).getCell(c), {
          font: { bold: true, size: 11, color: { argb: 'FF1F4E78' } },
          fill: 'FFD9E1F2',
          alignment: { vertical: 'middle', horizontal: 'left' },
          border: THIN_BORDER
        });
      }

      const tempDefs = [
        { label: `${pickupLabel}｜冰飲`, temp: '冰', fill: 'FFE8F4F8' },
        { label: `${pickupLabel}｜常溫飲`, temp: '常溫', fill: 'FFF2F8E8' },
        { label: `${pickupLabel}｜熱飲`, temp: '熱', fill: 'FFFDF2E9' }
      ];

      const tStart = cur;
      const sessionCols = Array(drinkCount).fill(0);
      let sessionSumB = 0;
      let sessionSumBucket = 0;
      let sessionSumBottle = 0;

      tempDefs.forEach((td) => {
        const r = cur++;
        ws.getRow(r).height = 22.05;
        ws.mergeCells(`A${r}:C${r}`);
        const calc = calcBucket(pickupLabel, td.temp);
        for (let k = 0; k < drinkCount; k++) sessionCols[k] = Math.round((sessionCols[k] + calc.cols[k]) * 100) / 100;
        sessionSumB = Math.round((sessionSumB + calc.sumB) * 100) / 100;
        sessionSumBucket = Math.round((sessionSumBucket + calc.sumBucket) * 100) / 100;
        sessionSumBottle = Math.round((sessionSumBottle + calc.sumBottle) * 100) / 100;

        ws.getRow(r).getCell(1).value = td.label;
        for (let k = 0; k < drinkCount; k++) {
          const colL = colNumToLetter(firstDrinkColIdx + k);
          ws.getRow(r).getCell(firstDrinkColIdx + k).value = {
            formula: `SUMIFS(${colL}$${dataStart}:${colL}$${dataEnd},$${tempColL}$${dataStart}:$${tempColL}$${dataEnd},"${td.temp}",$${pickupColL}$${dataStart}:$${pickupColL}$${dataEnd},"${pickupLabel}")`,
            result: calc.cols[k]
          };
        }
        ws.getRow(r).getCell(tempColIdx).value = td.temp;
        ws.getRow(r).getCell(unitColIdx).value = '-';
        ws.getRow(r).getCell(qtyBColIdx).value = {
          formula: `SUMIFS($${qtyBColL}$${dataStart}:$${qtyBColL}$${dataEnd},$${tempColL}$${dataStart}:$${tempColL}$${dataEnd},"${td.temp}",$${pickupColL}$${dataStart}:$${pickupColL}$${dataEnd},"${pickupLabel}")`,
          result: calc.sumB
        };
        ws.getRow(r).getCell(qtyBucketColIdx).value = {
          formula: `SUMIFS($${qtyBucketColL}$${dataStart}:$${qtyBucketColL}$${dataEnd},$${tempColL}$${dataStart}:$${tempColL}$${dataEnd},"${td.temp}",$${pickupColL}$${dataStart}:$${pickupColL}$${dataEnd},"${pickupLabel}")`,
          result: calc.sumBucket
        };
        ws.getRow(r).getCell(qtyBottleColIdx).value = {
          formula: `SUMIFS($${qtyBottleColL}$${dataStart}:$${qtyBottleColL}$${dataEnd},$${tempColL}$${dataStart}:$${tempColL}$${dataEnd},"${td.temp}",$${pickupColL}$${dataStart}:$${pickupColL}$${dataEnd},"${pickupLabel}")`,
          result: calc.sumBottle
        };
        ws.getRow(r).getCell(snackColIdx).value = '-';
        ws.getRow(r).getCell(pickupColIdx).value = pickupLabel;
        ws.getRow(r).getCell(noteColIdx).value = '';

        for (let c = 1; c <= noteColIdx; c++) {
          const isDec = (c >= firstDrinkColIdx && c <= lastDrinkColIdx) || c === qtyBColIdx;
          const isInt = c === qtyBucketColIdx || c === qtyBottleColIdx;
          const isBold = c === 1 || c === qtyBColIdx || c === qtyBucketColIdx || c === qtyBottleColIdx;
          styleCell(ws.getRow(r).getCell(c), {
            font: { size: 10, bold: isBold, color: { argb: 'FF000000' } },
            fill: td.fill,
            alignment: { vertical: 'middle', horizontal: 'center' },
            border: THIN_BORDER,
            numFmt: isDec ? DEC_DASH_FMT : isInt ? INT_DASH_FMT : undefined
          });
        }
      });

      const tEnd = cur - 1;
      const subRow = cur++;
      ws.getRow(subRow).height = 25.05;
      ws.mergeCells(`A${subRow}:C${subRow}`);
      const snackSum = calcSnackSum(pickupLabel);

      ws.getRow(subRow).getCell(1).value = `【${pickupLabel}】小計`;
      for (let k = 0; k < drinkCount; k++) {
        const colL = colNumToLetter(firstDrinkColIdx + k);
        ws.getRow(subRow).getCell(firstDrinkColIdx + k).value = { formula: `SUM(${colL}${tStart}:${colL}${tEnd})`, result: sessionCols[k] };
      }
      ws.getRow(subRow).getCell(tempColIdx).value = '全部溫度';
      ws.getRow(subRow).getCell(unitColIdx).value = '-';
      ws.getRow(subRow).getCell(qtyBColIdx).value = { formula: `SUM(${qtyBColL}${tStart}:${qtyBColL}${tEnd})`, result: sessionSumB };
      ws.getRow(subRow).getCell(qtyBucketColIdx).value = { formula: `SUM(${qtyBucketColL}${tStart}:${qtyBucketColL}${tEnd})`, result: sessionSumBucket };
      ws.getRow(subRow).getCell(qtyBottleColIdx).value = { formula: `SUM(${qtyBottleColL}${tStart}:${qtyBottleColL}${tEnd})`, result: sessionSumBottle };
      ws.getRow(subRow).getCell(snackColIdx).value = {
        formula: `SUMIFS($${snackColL}$${dataStart}:$${snackColL}$${dataEnd},$${pickupColL}$${dataStart}:$${pickupColL}$${dataEnd},"${pickupLabel}")`,
        result: snackSum
      };
      ws.getRow(subRow).getCell(pickupColIdx).value = pickupLabel;
      ws.getRow(subRow).getCell(noteColIdx).value = '';

      for (let c = 1; c <= noteColIdx; c++) {
        const isDec = (c >= firstDrinkColIdx && c <= lastDrinkColIdx) || c === qtyBColIdx;
        const isInt = c === qtyBucketColIdx || c === qtyBottleColIdx || c === snackColIdx;
        styleCell(ws.getRow(subRow).getCell(c), {
          font: { bold: true, size: 10, color: { argb: c === snackColIdx ? 'FFC55A11' : 'FF1F4E78' } },
          fill: 'FFD9E1F2',
          alignment: { vertical: 'middle', horizontal: 'center' },
          border: SUBTOTAL_BORDER,
          numFmt: isDec ? DEC_DASH_FMT : isInt ? INT_DASH_FMT : undefined
        });
      }

      return { subRow, cols: sessionCols, sumB: sessionSumB, sumBucket: sessionSumBucket, sumBottle: sessionSumBottle, snackSum };
    }

    const sMorning = writeSessionSummary('早齋後');
    const sNoon = writeSessionSummary('午齋後');

    const totalRow = cur;
    ws.getRow(totalRow).height = 28.05;
    ws.mergeCells(`A${totalRow}:C${totalRow}`);
    const grandDrinkCols = sMorning.cols.map((v, i) => Math.round((v + sNoon.cols[i]) * 100) / 100);
    const grandSumB = Math.round((sMorning.sumB + sNoon.sumB) * 100) / 100;
    const grandSumBucket = Math.round((sMorning.sumBucket + sNoon.sumBucket) * 100) / 100;
    const grandSumBottle = Math.round((sMorning.sumBottle + sNoon.sumBottle) * 100) / 100;
    const grandSnackSum = sMorning.snackSum + sNoon.snackSum;

    ws.getRow(totalRow).getCell(1).value = '【全天總計】早齋後 + 午齋後';
    for (let k = 0; k < drinkCount; k++) {
      const colL = colNumToLetter(firstDrinkColIdx + k);
      ws.getRow(totalRow).getCell(firstDrinkColIdx + k).value = { formula: `${colL}${sMorning.subRow}+${colL}${sNoon.subRow}`, result: grandDrinkCols[k] };
    }
    ws.getRow(totalRow).getCell(tempColIdx).value = '全時段';
    ws.getRow(totalRow).getCell(unitColIdx).value = '-';
    ws.getRow(totalRow).getCell(qtyBColIdx).value = { formula: `${qtyBColL}${sMorning.subRow}+${qtyBColL}${sNoon.subRow}`, result: grandSumB };
    ws.getRow(totalRow).getCell(qtyBucketColIdx).value = { formula: `${qtyBucketColL}${sMorning.subRow}+${qtyBucketColL}${sNoon.subRow}`, result: grandSumBucket };
    ws.getRow(totalRow).getCell(qtyBottleColIdx).value = { formula: `${qtyBottleColL}${sMorning.subRow}+${qtyBottleColL}${sNoon.subRow}`, result: grandSumBottle };
    ws.getRow(totalRow).getCell(snackColIdx).value = { formula: `${snackColL}${sMorning.subRow}+${snackColL}${sNoon.subRow}`, result: grandSnackSum };
    ws.getRow(totalRow).getCell(pickupColIdx).value = '全天合計';
    ws.getRow(totalRow).getCell(noteColIdx).value = '';

    for (let c = 1; c <= noteColIdx; c++) {
      const isDec = (c >= firstDrinkColIdx && c <= lastDrinkColIdx) || c === qtyBColIdx;
      const isInt = c === qtyBucketColIdx || c === qtyBottleColIdx || c === snackColIdx;
      styleCell(ws.getRow(totalRow).getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FF800000' } },
        fill: 'FFFCE4D6',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: TOTAL_BORDER,
        numFmt: isDec ? DEC_DASH_FMT : isInt ? INT_DASH_FMT : undefined
      });
    }

    ws.pageSetup = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      printArea: `A1:${noteColL}${totalRow}`,
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 }
    };

    return wb;
  }

  // ============================================================================
  // 報表 3：取餐登記表（實名制簽到表，完全比照 取餐登記表.pdf）
  // 規則：
  // - 依送餐地點分別建立工作表
  // - 每排最多 14 組（B~O）、每組最多 10 列姓名；單組超過 10 人拆為 組名(1)、組名(2)...
  // - 超過 14 組自動往下排成第二排（第三排...）
  // - 欄寬：A、P 欄 51px (width 6.8)；B~O 欄 88px (width 12)
  // - 列高與字體：第 1 列高 40（字 16pt）、第 2 列高 29（字 11pt）、其餘列高 33（字 14pt）
  // - 人名超過 4 個字時，字體自動縮小為 13pt
  // ============================================================================
  function splitRosterNames(raw) {
    if (typeof window !== 'undefined' && window.NameParser && typeof window.NameParser.parseNames === 'function') {
      return window.NameParser.parseNames(String(raw || ''));
    }
    return String(raw || '')
      .split(/[、,，;；\n\r]+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function sanitizeSheetName(name, usedNames) {
    let base = String(name || '未分類').replace(/[\\\/\?\*\[\]:]/g, '').trim() || '未分類';
    if (base.length > 28) base = base.slice(0, 28);
    let candidate = base;
    let i = 2;
    while (usedNames.has(candidate)) {
      candidate = `${base}_${i++}`;
    }
    usedNames.add(candidate);
    return candidate;
  }

  /**
   * 合併取餐登記表中由「名稱N人」展開之連續編號名單（例如 種義1~種義39 → 單格「種義39人」，人數仍為 39）
   */
  function consolidateGroupRosterEntries(entries) {
    const result = [];
    let i = 0;
    while (i < entries.length) {
      const cur = entries[i];
      const mStart = String(cur.rawName || '').match(/^(.+?)(\d+)$/);
      if (mStart && Number(mStart[2]) === 1) {
        const prefix = mStart[1];
        let runLen = 1;
        let anySpecial = Boolean(cur.isSpecial);
        while (i + runLen < entries.length) {
          const nxt = entries[i + runLen];
          const mNext = String(nxt.rawName || '').match(/^(.+?)(\d+)$/);
          if (mNext && mNext[1] === prefix && Number(mNext[2]) === runLen + 1) {
            if (nxt.isSpecial) anySpecial = true;
            runLen += 1;
          } else {
            break;
          }
        }
        if (runLen >= 2) {
          const compactName = `${prefix}${runLen}人`;
          result.push({
            rawName: compactName,
            displayName: anySpecial ? `${compactName} ★` : compactName,
            headcount: runLen,
            isSpecial: anySpecial
          });
          i += runLen;
          continue;
        }
      }
      result.push({
        ...cur,
        headcount: cur.headcount || 1
      });
      i += 1;
    }
    return result;
  }

  function buildPickupRosterWorkbook({ dateStr, mealType = '午齋', records = [] }) {
    const ExcelJS = getExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = '南海寺用餐回報及統計系統';
    wb.created = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const { y, m, d } = parseDateParts(dateStr);
    const wk = weekdayZh(y, m, d);

    const active = (records || []).filter((r) => Number(r.mealCount || 0) > 0);

    // 依送餐地點分群（優先順序：義工教室、自取、外送路線、其他）
    const locMap = new Map();
    active.forEach((rec) => {
      const loc = String(rec.location || '義工教室').trim() || '義工教室';
      if (!locMap.has(loc)) locMap.set(loc, []);
      locMap.get(loc).push(rec);
    });

    if (locMap.size === 0) {
      locMap.set('義工教室', []);
    }

    const orderedLocs = [];
    ['義工教室', '自取', ...DEFAULT_ROUTE_STATIONS].forEach((loc) => {
      if (locMap.has(loc)) orderedLocs.push(loc);
    });
    locMap.forEach((_, loc) => {
      if (!orderedLocs.includes(loc)) orderedLocs.push(loc);
    });

    const usedSheetNames = new Set();
    const MAX_GROUPS_PER_BAND = 14;
    const MAX_NAMES_PER_COL = 10;

    orderedLocs.forEach((location) => {
      const locRecords = locMap.get(location) || [];
      const sheetName = sanitizeSheetName(location, usedSheetNames);
      const ws = wb.addWorksheet(sheetName, { views: [{ showGridLines: true }] });

      // 欄寬：A、P 欄 51px (~6.8 wch)；B~O 欄 88px (~12 wch)
      ws.columns = [
        { width: 6.8 }, // A
        ...Array.from({ length: 14 }, () => ({ width: 12 })), // B~O
        { width: 6.8 }  // P
      ];

      // 第 1 列：標題（高 40，字 16pt）
      ws.getRow(1).height = 40;
      ws.mergeCells('A1:P1');
      ws.getCell('A1').value = `${m}月${d}日 (${wk}) 【${location}】 ${mealType}取餐登記表`;
      for (let c = 1; c <= 16; c++) {
        styleCell(ws.getRow(1).getCell(c), {
          font: { bold: true, size: 16, color: { argb: 'FF1F4E78' } },
          fill: 'FFD9E1F2',
          alignment: { vertical: 'middle', horizontal: 'center' },
          border: DARK_BORDER
        });
      }

      // 第 2 列：溫馨提示（高 29，字 11pt）
      ws.getRow(2).height = 29;
      ws.mergeCells('A2:P2');
      ws.getCell('A2').value =
        '親愛的義工們安好！請大家取餐前，於您的姓名後方「打勾」，再取用餐盒。若沒找到您的名字，請聯絡您所屬組別的護淨協助用餐，感恩！';
      for (let c = 1; c <= 16; c++) {
        styleCell(ws.getRow(2).getCell(c), {
          font: { size: 11, color: { argb: 'FF333333' } },
          fill: 'FFFFFFFF',
          alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
          border: DARK_BORDER
        });
      }

      // 依組別彙整名單並標註特殊需求 ★
      const groupEntriesMap = new Map();
      let specialCount = 0;

      locRecords.forEach((rec) => {
        const gName = String(rec.group || rec.applicant || '未填組別').trim();
        if (!groupEntriesMap.has(gName)) groupEntriesMap.set(gName, []);
        const names = splitRosterNames(rec.mealNames);
        const count = names.length > 0 ? names.length : Number(rec.mealCount || 0);
        const finalNames = names.length > 0 ? names : Array.from({ length: count }, (_, i) => `${gName}${i + 1}`);

        const hasSpecialMeal = Boolean(getSpecialMealName(rec));
        const normPortion = normalizePortionKey(rec.portion);
        const isSpecial =
          hasSpecialMeal ||
          normPortion !== '1' ||
          Boolean(String(rec.needs || '').trim()) ||
          Boolean(String(rec.utensils || '').trim());

        finalNames.forEach((n) => {
          if (isSpecial) specialCount += 1;
          groupEntriesMap.get(gName).push({
            rawName: n,
            displayName: isSpecial ? `${n} ★` : n,
            headcount: 1,
            isSpecial
          });
        });
      });

      const uniqueGroupCount = groupEntriesMap.size;

      // 先將同組內連續編號團體名單合併為 1 格（如 種義1~種義39 → 種義39人），超過 10 格才拆為 組名(1)、組名(2)...
      const columnsData = [];
      groupEntriesMap.forEach((rawEntries, gName) => {
        const entries = consolidateGroupRosterEntries(rawEntries);
        if (entries.length <= MAX_NAMES_PER_COL) {
          columnsData.push({ label: gName, entries });
        } else {
          const totalChunks = Math.ceil(entries.length / MAX_NAMES_PER_COL);
          for (let i = 0; i < totalChunks; i++) {
            columnsData.push({
              label: `${gName}(${i + 1})`,
              entries: entries.slice(i * MAX_NAMES_PER_COL, (i + 1) * MAX_NAMES_PER_COL)
            });
          }
        }
      });

      // 依每排最多 14 組切分成多個 Band（至少 1 排）
      const bands = [];
      if (columnsData.length === 0) {
        bands.push([]);
      } else {
        for (let i = 0; i < columnsData.length; i += MAX_GROUPS_PER_BAND) {
          bands.push(columnsData.slice(i, i + MAX_GROUPS_PER_BAND));
        }
      }

      let curRow = 3;
      const subtotalRefs = [];
      let totalPeople = 0;

      bands.forEach((bandCols, bandIdx) => {
        const groupRowNum = curRow++;
        const countRowNum = curRow++;
        const nameStartRow = curRow;
        const nameEndRow = curRow + MAX_NAMES_PER_COL - 1;
        curRow = nameEndRow + 1;

        const gRow = ws.getRow(groupRowNum);
        const cRow = ws.getRow(countRowNum);
        gRow.height = 33;
        cRow.height = 33;

        gRow.getCell(1).value = '組別';
        cRow.getCell(1).value = '人數';
        gRow.getCell(16).value = '小計';

        let bandSum = 0;
        for (let i = 0; i < MAX_GROUPS_PER_BAND; i++) {
          const colIdx = 2 + i;
          const colObj = bandCols[i];
          if (colObj) {
            const colHeadcount = colObj.entries.reduce((acc, e) => acc + (e.headcount || 1), 0);
            gRow.getCell(colIdx).value = colObj.label;
            cRow.getCell(colIdx).value = colHeadcount;
            bandSum += colHeadcount;
          } else {
            gRow.getCell(colIdx).value = '';
            cRow.getCell(colIdx).value = null;
          }
        }

        totalPeople += bandSum;
        subtotalRefs.push(`P${countRowNum}`);
        cRow.getCell(16).value = {
          formula: `SUM(B${countRowNum}:O${countRowNum})`,
          result: bandSum
        };

        // 組別列依字數分級自動縮字（<=4字 14pt、5~6字 12pt、>=7字 10.5pt），確保長組名不截斷
        for (let c = 1; c <= 16; c++) {
          const gLabel = String(gRow.getCell(c).value || '');
          const gLen = gLabel.replace(/\s+/g, '').length;
          const gFontSize = gLen > 6 ? 10.5 : gLen > 4 ? 12 : 14;
          styleCell(gRow.getCell(c), {
            font: { bold: true, size: gFontSize, color: { argb: 'FF000000' } },
            fill: 'FFEAEEF7',
            alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
            border: DARK_BORDER
          });
          styleCell(cRow.getCell(c), {
            font: { bold: c === 1 || c === 16, size: 14, color: { argb: 'FF000000' } },
            fill: c === 1 || c === 16 ? 'FFF5F7FA' : 'FFFFFFFF',
            alignment: { vertical: 'middle', horizontal: 'center' },
            border: DARK_BORDER,
            numFmt: c >= 2 && c <= 16 ? INT_DASH_FMT : undefined
          });
        }

        // 姓名 10 列（列高 33；以含 ★ 總顯示字數計：<=4字 14pt、5~6字 13pt、>6字 11.5pt）
        ws.mergeCells(`A${nameStartRow}:A${nameEndRow}`);
        ws.mergeCells(`P${nameStartRow}:P${nameEndRow}`);

        for (let offset = 0; offset < MAX_NAMES_PER_COL; offset++) {
          const rNum = nameStartRow + offset;
          const nRow = ws.getRow(rNum);
          nRow.height = 33;

          if (offset === 0) {
            nRow.getCell(1).value = '姓名';
            nRow.getCell(16).value = '';
          }

          for (let i = 0; i < MAX_GROUPS_PER_BAND; i++) {
            const colIdx = 2 + i;
            const colObj = bandCols[i];
            const entry = colObj && colObj.entries[offset] ? colObj.entries[offset] : null;
            const text = entry ? entry.displayName : '';
            const displayLen = text.replace(/\s+/g, '').length;
            const fontSize = displayLen > 6 ? 11.5 : displayLen > 4 ? 13 : 14;

            const cell = nRow.getCell(colIdx);
            cell.value = text;
            styleCell(cell, {
              font: { size: fontSize, color: { argb: 'FF000000' } },
              fill: 'FFFFFFFF',
              alignment: { vertical: 'middle', horizontal: 'left', indent: 1 },
              border: DARK_BORDER
            });
          }

          styleCell(nRow.getCell(1), {
            font: { bold: true, size: 14, color: { argb: 'FF000000' } },
            fill: 'FFF5F7FA',
            alignment: { vertical: 'middle', horizontal: 'center' },
            border: DARK_BORDER
          });
          styleCell(nRow.getCell(16), {
            font: { size: 14, color: { argb: 'FF000000' } },
            fill: 'FFFFFFFF',
            alignment: { vertical: 'middle', horizontal: 'center' },
            border: DARK_BORDER
          });
        }

        // 超過 2 排時，每 2 排自動強制換頁，確保每張 A4 都維持清晰 8.5pt 字體
        if (bands.length > 2 && (bandIdx + 1) % 2 === 0 && bandIdx < bands.length - 1) {
          const breakRow = ws.getRow(nameEndRow);
          if (typeof breakRow.addPageBreak === 'function') {
            breakRow.addPageBreak();
          }
        }
      });

      // 底部總計列（高 33、字 14pt）
      const footerRowNum = curRow;
      const fRow = ws.getRow(footerRowNum);
      fRow.height = 33;
      ws.mergeCells(`A${footerRowNum}:C${footerRowNum}`);
      ws.mergeCells(`D${footerRowNum}:G${footerRowNum}`);
      ws.mergeCells(`H${footerRowNum}:K${footerRowNum}`);
      ws.mergeCells(`L${footerRowNum}:P${footerRowNum}`);

      fRow.getCell(1).value = `【${location}】總計`;
      fRow.getCell(4).value = `單位合計：${uniqueGroupCount} 組`;
      fRow.getCell(8).value = {
        formula: `"人數合計："&(${subtotalRefs.join('+')})&" 人"`,
        result: `人數合計：${totalPeople} 人`
      };
      fRow.getCell(12).value = `※ 姓名後方標註「★」者為特殊需求（共 ${specialCount} 筆）`;

      for (let c = 1; c <= 16; c++) {
        styleCell(fRow.getCell(c), {
          font: { bold: c < 12, size: c >= 12 ? 12 : 14, color: { argb: 'FF1F4E78' } },
          fill: 'FFF2F2F2',
          alignment: { vertical: 'middle', horizontal: c >= 12 ? 'right' : 'center' },
          border: DARK_BORDER
        });
      }

      ws.pageSetup = {
        orientation: 'landscape',
        paperSize: 9,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: bands.length <= 2 ? 1 : 0,
        printArea: `A1:P${footerRowNum}`,
        printTitlesRow: bands.length > 2 ? '1:2' : undefined,
        margins: { left: 0.25, right: 0.25, top: 0.35, bottom: 0.35, header: 0.2, footer: 0.2 }
      };
    });

    return wb;
  }

  // ==================== 瀏覽器下載入口 ====================
  async function downloadDailyMealExcel({ dateStr, mealType = '午齋', records = [] }) {
    const wb = buildWorkbook({ dateStr, mealType, records });
    const { m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
    const filename = `${mmdd}${mealType}登記及配送明細表.xlsx`;
    triggerDownload(await wb.xlsx.writeBuffer(), filename);
    return filename;
  }

  async function downloadTeaSnackExcel({ dateStr, teaRecords = [], drinkColumns = [] }) {
    const wb = buildTeaWorkbook({ dateStr, teaRecords, drinkColumns });
    const { m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
    const filename = `${mmdd}茶水點心登記表.xlsx`;
    triggerDownload(await wb.xlsx.writeBuffer(), filename);
    return filename;
  }

  async function downloadPickupRosterExcel({ dateStr, mealType = '午齋', records = [] }) {
    const wb = buildPickupRosterWorkbook({ dateStr, mealType, records });
    const { m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
    const filename = `${mmdd}${mealType}取餐登記表.xlsx`;
    triggerDownload(await wb.xlsx.writeBuffer(), filename);
    return filename;
  }

  return {
    buildWorkbook,
    buildTeaWorkbook,
    buildPickupRosterWorkbook,
    downloadDailyMealExcel,
    downloadTeaSnackExcel,
    downloadPickupRosterExcel,
    collectQtyColumns,
    formatQtySummary,
    aggregateRecords,
    expandTeaRowsForExcel,
    consolidateGroupRosterEntries
  };
});
