/**
 * 南海寺用餐回報及統計系統 — Excel 報表匯出器
 * 完整比照《1219午齋登記及配送明細表_完整版_v15.xlsx》產出雙工作表（含動態公式、色彩樣式與列印範圍）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('exceljs'));
  } else {
    root.MealExcelExporter = factory(root.ExcelJS);
  }
})(typeof self !== 'undefined' ? self : this, function (ExcelJSRef) {
  const PORTION_KEYS = ['1B', '1.5B', '2B', '0.7B', '包饅'];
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

  function parseDateParts(dateStr) {
    const m = String(dateStr || '').trim().match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (!m) {
      const now = new Date();
      return { y: now.getFullYear(), m: now.getMonth() + 1, d: now.getDate() };
    }
    return { y: Number(m[1]), m: Number(m[2]), d: Number(m[3]) };
  }

  function weekdayZh(y, m, d) {
    const names = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
    return names[new Date(y, m - 1, d).getDay()];
  }

  function normalizePortionKey(raw) {
    const s = String(raw || '1B').trim().toUpperCase();
    if (s === '1.5B' || s === '1.5') return '1.5B';
    if (s === '2B' || s === '2') return '2B';
    if (s === '0.7B' || s === '0.7') return '0.7B';
    if (s.includes('包') || s.includes('饅')) return '包饅';
    return '1B';
  }

  function formatPortionSummary(counts) {
    const parts = [];
    PORTION_KEYS.forEach((k) => {
      if (counts[k] > 0) parts.push(`${k}×${counts[k]}`);
    });
    return parts.join('、');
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
   * 彙整同地點、同組別、同特殊需求與備註之紀錄
   */
  function aggregateRecords(records) {
    const active = (records || []).filter((r) => Number(r.mealCount || 0) > 0);
    const map = new Map();

    active.forEach((rec) => {
      const location = String(rec.location || '自取').trim() || '自取';
      const group = String(rec.group || rec.applicant || '未填組別').trim();
      const special = formatSpecialCol(rec);
      const notes = String(rec.notes || '').trim();
      const portion = normalizePortionKey(rec.portion);
      const qty = Number(rec.mealCount || 0);

      const key = `${location}||${group}||${special}||${notes}`;
      if (!map.has(key)) {
        map.set(key, {
          location,
          group,
          special,
          notes,
          counts: { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 }
        });
      }
      map.get(key).counts[portion] += qty;
    });

    return Array.from(map.values());
  }

  function buildMidFormula(rowNum) {
    return `IFERROR(MID(IF(G${rowNum}>0,"、1B×"&G${rowNum},"")&IF(H${rowNum}>0,"、1.5B×"&H${rowNum},"")&IF(I${rowNum}>0,"、2B×"&I${rowNum},"")&IF(J${rowNum}>0,"、0.7B×"&J${rowNum},"")&IF(K${rowNum}>0,"、包饅×"&K${rowNum},""),2,100),"")`;
  }

  function buildRowDetailFormula(rowNum) {
    return `IF(SUM(G${rowNum}:K${rowNum})=0,"",IF(B${rowNum}="","未填組別",B${rowNum})&"("&C${rowNum}&IF(E${rowNum}<>"","，"&E${rowNum},"")&IF(F${rowNum}<>"","，"&F${rowNum},"")&")")`;
  }

  function buildConcatFormula(colLetter, rowNumbers, sheetPrefix) {
    const prefix = sheetPrefix ? `'${sheetPrefix}'!` : '';
    const terms = rowNumbers.map((r) => `IF(${prefix}$${colLetter}$${r}<>"","、"&${prefix}$${colLetter}$${r},"")`);
    return `IFERROR(MID(${terms.join('&')},2,1000),"")`;
  }

  function computeRowDetailText(item) {
    const summary = formatPortionSummary(item.counts);
    if (!summary) return '';
    const label = item.group || '未填組別';
    const extra = [summary, item.special, item.notes].filter(Boolean).join('，');
    return `${label}(${extra})`;
  }

  function styleCell(cell, opts) {
    if (opts.font) cell.font = { name: FONT_NAME, ...opts.font };
    if (opts.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.fill } };
    if (opts.alignment) cell.alignment = opts.alignment;
    if (opts.border) cell.border = opts.border;
    if (opts.numFmt) cell.numFmt = opts.numFmt;
  }

  /**
   * 建構 ExcelJS Workbook 物件（可在瀏覽器下載或於 Node.js 測試驗證）
   */
  function buildWorkbook({ dateStr, mealType = '午齋', records = [] }) {
    const ExcelJS = getExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = '南海寺用餐回報及統計系統';
    wb.created = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const { y, m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}/${String(d).padStart(2, '0')}`;
    const wk = weekdayZh(y, m, d);
    const excelDate = new Date(Date.UTC(y, m - 1, d));

    const aggregated = aggregateRecords(records);

    // 依三大區域分組：自取、義工教室、外送地點
    const selfPickupRows = aggregated.filter((x) => x.location === '自取');
    const classroomRows = aggregated.filter((x) => x.location === '義工教室');
    const otherRows = aggregated.filter((x) => x.location !== '自取' && x.location !== '義工教室');

    // 建立外送地點站點順序（保留固定動線＋補充新出現地點）
    const routeStations = DEFAULT_ROUTE_STATIONS.slice();
    otherRows.forEach((x) => {
      if (!routeStations.includes(x.location)) routeStations.push(x.location);
    });

    const deliveryRows = [];
    routeStations.forEach((station) => {
      const stationItems = otherRows.filter((x) => x.location === station);
      if (stationItems.length > 0) {
        stationItems.forEach((item) => deliveryRows.push(item));
      } else {
        deliveryRows.push({
          location: station,
          group: '',
          special: '',
          notes: '',
          counts: { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 },
          isBlank: true
        });
      }
    });

    const makeBlankRow = (loc) => ({
      location: loc,
      group: '',
      special: '',
      notes: '',
      counts: { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 },
      isBlank: true
    });

    // 自取與義工教室各保留 1 列空白備用列（比照樣本第 8、14 列）
    const zone1Rows = selfPickupRows.length > 0 ? [...selfPickupRows, makeBlankRow('自取')] : [makeBlankRow('自取'), makeBlankRow('自取')];
    const zone2Rows = classroomRows.length > 0 ? [...classroomRows, makeBlankRow('義工教室')] : [makeBlankRow('義工教室'), makeBlankRow('義工教室')];
    const zone3Rows = deliveryRows;

    // ==================== Sheet 1: 1_依送餐地點分類 ====================
    const ws1 = wb.addWorksheet('1_依送餐地點分類', {
      views: [{ showGridLines: true }]
    });

    ws1.columns = [
      { width: 12 },    // A 送餐地點
      { width: 17.25 }, // B 登記組別 / 人員
      { width: 32 },    // C 餐點明細與數量
      { width: 9 },     // D 總份數
      { width: 22 },    // E 特殊餐 / 餐具需求
      { width: 30 },    // F 包裝與特殊需求備註
      { width: 6.5 },   // G 1B
      { width: 6.5 },   // H 1.5B
      { width: 6.5 },   // I 2B
      { width: 6.5 },   // J 0.7B
      { width: 6.5 },   // K 包饅
      { width: 38 }     // L 系統組裝明細
    ];

    // Row 1 & Row 2: Title, Date, Note
    ws1.getRow(1).height = 27.6;
    ws1.getRow(2).height = 7.8;
    ws1.mergeCells('A1:D1');
    ws1.mergeCells('G1:L2');

    ws1.getCell('A1').value = {
      formula: `TEXT(F1,"mm/dd")&" (週"&MID("日一二三四五六",WEEKDAY(F1,1),1)&") ${mealType}登記及配送明細表"`,
      result: `${mmdd} (${wk}) ${mealType}登記及配送明細表`
    };
    styleCell(ws1.getCell('A1'), {
      font: { bold: true, size: 14, color: { argb: 'FF1F4E78' } },
      alignment: { vertical: 'middle', horizontal: 'left' }
    });

    ws1.getCell('E1').value = '用餐日期：';
    styleCell(ws1.getCell('E1'), {
      font: { bold: true, size: 10, color: { argb: 'FF000000' } },
      alignment: { vertical: 'middle', horizontal: 'right' }
    });

    ws1.getCell('F1').value = excelDate;
    styleCell(ws1.getCell('F1'), {
      font: { bold: true, size: 11, color: { argb: 'FF0000FF' } },
      fill: 'FFFFF2CC',
      alignment: { vertical: 'middle', horizontal: 'center' },
      border: THIN_BORDER,
      numFmt: 'YYYY/MM/DD'
    });

    ws1.getCell('G1').value =
      '※ 說明：左側 A~F 欄為各組窗口核對與供餐配送檢視區（列印範圍）；右側 G~K 欄為數量登記輸入區（修改 F1 日期可自動更新標題）。';
    styleCell(ws1.getCell('G1'), {
      font: { size: 10, color: { argb: 'FF595959' } },
      alignment: { vertical: 'middle', horizontal: 'left', wrapText: true }
    });

    // Row 3: Section Headers
    ws1.getRow(3).height = 24;
    ws1.mergeCells('A3:F3');
    ws1.mergeCells('G3:K3');
    ws1.getCell('A3').value = '【窗口核對 ＆ 配送明細】';
    ws1.getCell('G3').value = '【數量登記輸入區（不列印）】';
    ws1.getCell('L3').value = '【系統自動串接】';

    for (let c = 1; c <= 6; c++) {
      styleCell(ws1.getRow(3).getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } },
        fill: 'FF2F5597',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }
    for (let c = 7; c <= 11; c++) {
      styleCell(ws1.getRow(3).getCell(c), {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill: 'FF548235',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }
    styleCell(ws1.getCell('L3'), {
      font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
      fill: 'FF7F7F7F',
      alignment: { vertical: 'middle', horizontal: 'center' },
      border: THIN_BORDER
    });

    // Row 4: Table Column Headers
    ws1.getRow(4).height = 24.6;
    const headers1 = [
      '送餐地點',
      '登記組別 / 人員',
      '餐點明細與數量',
      '總份數',
      '特殊餐 / 餐具需求',
      '包裝與特殊需求備註',
      '1B',
      '1.5B',
      '2B',
      '0.7B',
      '包饅',
      '系統組裝明細'
    ];
    headers1.forEach((h, i) => {
      const colIdx = i + 1;
      const cell = ws1.getRow(4).getCell(colIdx);
      cell.value = h;
      const fill = colIdx <= 6 ? 'FF4472C4' : colIdx <= 11 ? 'FF548235' : 'FF7F7F7F';
      styleCell(cell, {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill,
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
        border: THIN_BORDER
      });
    });

    // Helper to write a zone and its subtotal row
    let cursor = 5;
    const stationRowMap = new Map(); // station -> [rowNumber, ...]

    function writeZone(rows, subtotalLabel) {
      const startRow = cursor;
      const zoneCounts = { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 };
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

        const rowSum = PORTION_KEYS.reduce((acc, k) => acc + (item.counts[k] || 0), 0);
        const summaryStr = formatPortionSummary(item.counts);
        const detailStr = computeRowDetailText(item);

        if (rowSum > 0) {
          zoneGroupCount += 1;
          PORTION_KEYS.forEach((k) => { zoneCounts[k] += item.counts[k] || 0; });
        }
        if (item.special) zoneSpecials.push(item.special);
        if (detailStr) zoneDetails.push(detailStr);

        row.getCell(1).value = item.location;
        row.getCell(2).value = item.group || '';
        row.getCell(3).value = { formula: buildMidFormula(r), result: summaryStr };
        row.getCell(4).value = { formula: `IF(SUM(G${r}:K${r})>0,SUM(G${r}:K${r}),"")`, result: rowSum > 0 ? rowSum : '' };
        row.getCell(5).value = item.special || '';
        row.getCell(6).value = item.notes || '';

        PORTION_KEYS.forEach((k, kIdx) => {
          const v = item.counts[k] || 0;
          row.getCell(7 + kIdx).value = v > 0 ? v : null;
        });

        row.getCell(12).value = { formula: buildRowDetailFormula(r), result: detailStr };

        // Apply styles
        for (let c = 1; c <= 12; c++) {
          const isNum = c === 4 || (c >= 7 && c <= 11);
          const isInputCol = c >= 7 && c <= 11;
          const isAutoCol = c === 12;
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
              wrapText: c === 3 || c === 5 || c === 6 || c === 12
            },
            border: THIN_BORDER,
            numFmt: isNum ? '#,##0' : undefined
          });
        }
      });

      const endRow = cursor - 1;
      const subRow = cursor++;
      const sRow = ws1.getRow(subRow);
      sRow.height = 24.6;
      ws1.mergeCells(`A${subRow}:B${subRow}`);

      const subTotalMeals = PORTION_KEYS.reduce((acc, k) => acc + zoneCounts[k], 0);
      const subSummary = formatPortionSummary(zoneCounts);
      const subSpecialsStr = zoneSpecials.join('、');
      const subDetailsStr = zoneDetails.join('、');
      const subGroupsStr = zoneGroupCount > 0 ? `共 ${zoneGroupCount} 組` : '';

      sRow.getCell(1).value = subtotalLabel;
      sRow.getCell(3).value = { formula: buildMidFormula(subRow), result: subSummary };
      sRow.getCell(4).value = { formula: `SUM(D${startRow}:D${endRow})`, result: subTotalMeals };
      sRow.getCell(5).value = { formula: buildConcatFormula('E', rowNums), result: subSpecialsStr };
      sRow.getCell(6).value = {
        formula: `IF(COUNTIF(D${startRow}:D${endRow},">0")>0,"共 "&COUNTIF(D${startRow}:D${endRow},">0")&" 組","")`,
        result: subGroupsStr
      };

      const colLetters = ['G', 'H', 'I', 'J', 'K'];
      PORTION_KEYS.forEach((k, idx) => {
        const colL = colLetters[idx];
        sRow.getCell(7 + idx).value = {
          formula: `SUM(${colL}${startRow}:${colL}${endRow})`,
          result: zoneCounts[k]
        };
      });

      sRow.getCell(12).value = { formula: buildConcatFormula('L', rowNums), result: subDetailsStr };

      for (let c = 1; c <= 12; c++) {
        const isNum = c === 4 || (c >= 7 && c <= 11);
        styleCell(sRow.getCell(c), {
          font: { bold: c !== 12, size: c === 12 ? 9 : 10, color: { argb: c === 12 ? 'FF595959' : 'FF1F4E78' } },
          fill: 'FFD9E1F2',
          alignment: {
            vertical: 'middle',
            horizontal: c === 1 || isNum ? 'center' : 'left',
            wrapText: c === 3 || c === 5 || c === 6 || c === 12
          },
          border: SUBTOTAL_BORDER,
          numFmt: isNum ? '#,##0' : undefined
        });
      }

      return {
        startRow,
        endRow,
        subRow,
        counts: zoneCounts,
        totalMeals: subTotalMeals,
        groupCount: zoneGroupCount,
        specialsStr: subSpecialsStr,
        detailsStr: subDetailsStr,
        rowNums
      };
    }

    const z1 = writeZone(zone1Rows, '【自取】小計');
    const z2 = writeZone(zone2Rows, '【義工教室】小計');
    const z3 = writeZone(zone3Rows, '【外送地點】小計');

    // Grand Total Row
    const totRow = cursor;
    const gRow = ws1.getRow(totRow);
    gRow.height = 28.8;
    ws1.mergeCells(`A${totRow}:B${totRow}`);

    const grandCounts = {};
    PORTION_KEYS.forEach((k) => {
      grandCounts[k] = z1.counts[k] + z2.counts[k] + z3.counts[k];
    });
    const grandTotalMeals = z1.totalMeals + z2.totalMeals + z3.totalMeals;
    const grandGroups = z1.groupCount + z2.groupCount + z3.groupCount;
    const grandSpecials = [z1.specialsStr, z2.specialsStr, z3.specialsStr].filter(Boolean).join('、');

    gRow.getCell(1).value = `全場${mealType}總計`;
    gRow.getCell(3).value = { formula: buildMidFormula(totRow), result: formatPortionSummary(grandCounts) };
    gRow.getCell(4).value = { formula: `D${z1.subRow}+D${z2.subRow}+D${z3.subRow}`, result: grandTotalMeals };
    gRow.getCell(5).value = {
      formula: `IFERROR(MID(IF(E${z1.subRow}<>"","、"&E${z1.subRow},"")&IF(E${z2.subRow}<>"","、"&E${z2.subRow},"")&IF(E${z3.subRow}<>"","、"&E${z3.subRow},""),2,1000),"")`,
      result: grandSpecials
    };
    gRow.getCell(6).value = {
      formula: `"全場共 "&(COUNTIF(D${z1.startRow}:D${z1.endRow},">0")+COUNTIF(D${z2.startRow}:D${z2.endRow},">0")+COUNTIF(D${z3.startRow}:D${z3.endRow},">0"))&" 組"`,
      result: `全場共 ${grandGroups} 組`
    };

    const colLetters = ['G', 'H', 'I', 'J', 'K'];
    PORTION_KEYS.forEach((k, idx) => {
      const colL = colLetters[idx];
      gRow.getCell(7 + idx).value = {
        formula: `${colL}${z1.subRow}+${colL}${z2.subRow}+${colL}${z3.subRow}`,
        result: grandCounts[k]
      };
    });
    gRow.getCell(12).value = '';

    for (let c = 1; c <= 12; c++) {
      const isNum = c === 4 || (c >= 7 && c <= 11);
      styleCell(gRow.getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FF800000' } },
        fill: c <= 11 ? 'FFFCE4D6' : 'FFFFFFFF',
        alignment: {
          vertical: 'middle',
          horizontal: c === 1 || isNum ? 'center' : 'left',
          wrapText: c === 3 || c === 5 || c === 6
        },
        border: c <= 11 ? TOTAL_BORDER : undefined,
        numFmt: isNum ? '#,##0' : undefined
      });
    }

    ws1.pageSetup = {
      orientation: 'landscape',
      paperSize: 9, // A4
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      printArea: `A1:F${totRow}`,
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    };

    // ==================== Sheet 2: 2_依送餐地點分配明細 ====================
    const ws2 = wb.addWorksheet('2_依送餐地點分配明細', {
      views: [{ showGridLines: true }]
    });

    ws2.columns = [
      { width: 13 }, // A 送餐地點
      { width: 8 },  // B 組數
      { width: 7 },  // C 1B
      { width: 7 },  // D 1.5B
      { width: 7 },  // E 2B
      { width: 7 },  // F 0.7B
      { width: 7 },  // G 包饅
      { width: 10 }, // H 總份數
      { width: 68 }  // I 各組份數與打包明細
    ];

    ws2.getRow(1).height = 27.6;
    ws2.getRow(2).height = 18;
    ws2.getRow(3).height = 24;
    ws2.getRow(4).height = 24;

    ws2.mergeCells('A1:I1');
    ws2.mergeCells('A2:I2');
    ws2.mergeCells('A3:I3');

    ws2.getCell('A1').value = {
      formula: `TEXT('1_依送餐地點分類'!F1,"mm/dd")&" (週"&MID("日一二三四五六",WEEKDAY('1_依送餐地點分類'!F1,1),1)&") 大寮各送餐地點餐量分配與分裝明細表"`,
      result: `${mmdd} (${wk}) 大寮各送餐地點餐量分配與分裝明細表`
    };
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
    for (let c = 1; c <= 9; c++) {
      styleCell(ws2.getRow(3).getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } },
        fill: 'FF2F5597',
        alignment: { vertical: 'middle', horizontal: 'center' },
        border: THIN_BORDER
      });
    }

    const headers2 = ['送餐地點', '組數', '1B', '1.5B', '2B', '0.7B', '包饅', '總份數', '各組份數與打包明細（自動串接）'];
    headers2.forEach((h, idx) => {
      const cell = ws2.getRow(4).getCell(idx + 1);
      cell.value = h;
      styleCell(cell, {
        font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } },
        fill: 'FF4472C4',
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true },
        border: THIN_BORDER
      });
    });

    // Build Sheet 2 station list: 自取, 義工教室, then routeStations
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

      const stCounts = { '1B': 0, '1.5B': 0, '2B': 0, '0.7B': 0, '包饅': 0 };
      let stGroups = 0;
      const stDetails = [];
      st.rows.forEach((item) => {
        const s = PORTION_KEYS.reduce((a, k) => a + (item.counts[k] || 0), 0);
        if (s > 0) {
          stGroups += 1;
          PORTION_KEYS.forEach((k) => { stCounts[k] += item.counts[k] || 0; });
          const dStr = computeRowDetailText(item);
          if (dStr) stDetails.push(dStr);
        }
      });
      const stTotal = PORTION_KEYS.reduce((a, k) => a + stCounts[k], 0);
      const stDetailResult = stGroups > 0 ? `共 ${stGroups} 組：${stDetails.join('、')}` : '';

      const s1RowList = stationRowMap.get(st.name) || [];
      let detailFormula = '""';
      if (s1RowList.length === 1) {
        detailFormula = `IF(B${rowNum}=0,"","共 "&B${rowNum}&" 組："&'${s1Name}'!$L$${s1RowList[0]})`;
      } else if (s1RowList.length > 1) {
        const concatInner = s1RowList
          .map((rn) => `IF('${s1Name}'!$L$${rn}<>"","、"&'${s1Name}'!$L$${rn},"")`)
          .join('&');
        detailFormula = `IF(B${rowNum}=0,"","共 "&B${rowNum}&" 組："&MID(${concatInner},2,1000))`;
      }

      row.getCell(1).value = st.name;
      row.getCell(2).value = {
        formula: `COUNTIFS('${s1Name}'!$A$${st.rangeStart}:$A$${st.rangeEnd},A${rowNum},'${s1Name}'!$D$${st.rangeStart}:$D$${st.rangeEnd},">0")`,
        result: stGroups
      };

      const s1QtyCols = ['G', 'H', 'I', 'J', 'K'];
      PORTION_KEYS.forEach((k, kIdx) => {
        const qCol = s1QtyCols[kIdx];
        row.getCell(3 + kIdx).value = {
          formula: `SUMIFS('${s1Name}'!$${qCol}$${st.rangeStart}:$${qCol}$${st.rangeEnd},'${s1Name}'!$A$${st.rangeStart}:$A$${st.rangeEnd},A${rowNum})`,
          result: stCounts[k]
        };
      });

      row.getCell(8).value = { formula: `SUM(C${rowNum}:G${rowNum})`, result: stTotal };
      row.getCell(9).value = { formula: detailFormula, result: stDetailResult };

      for (let c = 1; c <= 9; c++) {
        const isNum = c >= 2 && c <= 8;
        styleCell(row.getCell(c), {
          font: { size: 10, bold: c === 1 || c === 8, color: { argb: 'FF000000' } },
          fill: fillColor,
          alignment: {
            vertical: 'middle',
            horizontal: c === 9 ? 'left' : 'center',
            wrapText: c === 9
          },
          border: THIN_BORDER,
          numFmt: isNum ? '#,##0' : undefined
        });
      }
    });

    // Sheet 2 Grand Total Row
    const lastStationRow = r2 - 1;
    const tot2Row = r2;
    const t2 = ws2.getRow(tot2Row);
    t2.height = 31.8;

    t2.getCell(1).value = '全場總計';
    t2.getCell(2).value = { formula: `SUM(B5:B${lastStationRow})`, result: grandGroups };

    const s2Cols = ['C', 'D', 'E', 'F', 'G'];
    PORTION_KEYS.forEach((k, idx) => {
      const colL = s2Cols[idx];
      t2.getCell(3 + idx).value = { formula: `SUM(${colL}5:${colL}${lastStationRow})`, result: grandCounts[k] };
    });

    t2.getCell(8).value = { formula: `SUM(H5:H${lastStationRow})`, result: grandTotalMeals };
    t2.getCell(9).value = {
      formula: `"自取 "&H5&" 份 ＋ 義工教室 "&H6&" 份 ＋ 外送地點 "&SUM(H7:H${lastStationRow})&" 份"`,
      result: `自取 ${z1.totalMeals} 份 ＋ 義工教室 ${z2.totalMeals} 份 ＋ 外送地點 ${z3.totalMeals} 份`
    };

    for (let c = 1; c <= 9; c++) {
      styleCell(t2.getCell(c), {
        font: { bold: true, size: 11, color: { argb: 'FF800000' } },
        fill: 'FFFCE4D6',
        alignment: { vertical: 'middle', horizontal: c === 9 ? 'left' : 'center', wrapText: c === 9 },
        border: TOTAL_BORDER,
        numFmt: c === 2 ? '#,##0" 組"' : c >= 3 && c <= 8 ? '#,##0' : undefined
      });
    }

    ws2.pageSetup = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      printArea: `A1:I${tot2Row}`,
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    };

    return wb;
  }

  /**
   * 瀏覽器端下載 .xlsx 檔案
   */
  async function downloadDailyMealExcel({ dateStr, mealType = '午齋', records = [] }) {
    const wb = buildWorkbook({ dateStr, mealType, records });
    const { m, d } = parseDateParts(dateStr);
    const mmdd = `${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
    const filename = `${mmdd}${mealType}登記及配送明細表.xlsx`;

    const buffer = await wb.xlsx.writeBuffer();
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
    return filename;
  }

  return {
    buildWorkbook,
    downloadDailyMealExcel,
    aggregateRecords
  };
});
