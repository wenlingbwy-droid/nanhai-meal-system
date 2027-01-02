/**
 * 姓名智慧解析引擎
 * 規則：
 * 1. 辨識團體人數寫法並自動展開（如「洗切義工25人」、「泥作(2人)」、「水電３位」、「泥作×2」-> 自動展開為對應人數）
 * 2. 支援全形數字（０～９）自動轉半形，並相容括號包覆人數
 * 3. 保留已展開編號姓名（如「泥作1、泥作2」重新載入時不重複拆解）
 * 4. 其餘分割字串僅保留中文字與英文字母（如「1.小明 2. 小福」、「小明；小福」-> ["小明", "小福"]）
 */
window.NameParser = (function () {
  // 依序匹配：(1) 團體人數寫法（含括號、全半形數字） (2) 已編號姓名 (3) 一般中英文姓名
  const COMBINED_TOKEN_REGEX =
    /([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+)\s*(?:[（(]?\s*(\d{1,3})\s*(?:人|位|名|份|個)\s*[)）]?|[×xX*]\s*(\d{1,3}))|([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+\d+)(?=$|[\s、,，;；\/\n\r])|([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+)/g;

  const GROUP_COUNT_DETECT_REGEX =
    /(?:[（(]?\s*\d{1,3}\s*(?:人|位|名|份|個)\s*[)）]?|[×xX*]\s*\d{1,3})/;

  const MAX_EXPAND_PER_GROUP = 200;

  function toHalfWidthDigits(str) {
    return String(str || '').replace(/[０-９]/g, (ch) =>
      String.fromCharCode(ch.charCodeAt(0) - 0xfee0)
    );
  }

  function hasGroupCountPattern(rawText) {
    return GROUP_COUNT_DETECT_REGEX.test(toHalfWidthDigits(rawText));
  }

  /**
   * 將多行或任意格式文字拆解為姓名陣列
   * @param {string} rawText
   * @returns {string[]}
   */
  function parseNames(rawText) {
    if (!rawText || typeof rawText !== 'string') return [];
    const normalized = toHalfWidthDigits(rawText);
    const results = [];
    let match;
    COMBINED_TOKEN_REGEX.lastIndex = 0;

    while ((match = COMBINED_TOKEN_REGEX.exec(normalized)) !== null) {
      if (match[1]) {
        const baseName = match[1].trim();
        const count = Math.min(Number(match[2] || match[3] || 0), MAX_EXPAND_PER_GROUP);
        if (count === 1) {
          results.push(baseName);
        } else if (count > 1) {
          for (let i = 1; i <= count; i++) {
            results.push(`${baseName}${i}`);
          }
        }
      } else if (match[4]) {
        results.push(match[4].trim());
      } else if (match[5]) {
        results.push(match[5].trim());
      }
    }

    return results.filter(Boolean);
  }

  /**
   * 修正／核算既有紀錄人數：若姓名欄含「洗切義工25人」等未展開團體寫法，自動算出正確總人數
   */
  function resolveEffectiveCount(rawNames, storedCount) {
    const numStored = Number(storedCount || 0);
    const str = String(rawNames || '').trim();
    if (!str) return Math.max(0, isNaN(numStored) ? 0 : numStored);
    if (hasGroupCountPattern(str)) {
      const parsedLen = parseNames(str).length;
      if (parsedLen > numStored) return parsedLen;
    }
    if (numStored > 0) return numStored;
    return parseNames(str).length;
  }

  /**
   * 將連續編號之展開姓名壓縮為簡潔顯示（如 ["種義1",...,"種義39"] -> ["種義39人"]）
   */
  function compactDisplayNames(namesOrRaw) {
    const arr = Array.isArray(namesOrRaw)
      ? namesOrRaw.map((s) => String(s || '').trim()).filter(Boolean)
      : parseNames(String(namesOrRaw || ''));
    const out = [];
    let i = 0;
    while (i < arr.length) {
      const mStart = arr[i].match(/^(.+?)(\d+)$/);
      if (mStart && Number(mStart[2]) === 1) {
        const prefix = mStart[1];
        let runLen = 1;
        while (i + runLen < arr.length) {
          const mNext = arr[i + runLen].match(/^(.+?)(\d+)$/);
          if (mNext && mNext[1] === prefix && Number(mNext[2]) === runLen + 1) {
            runLen += 1;
          } else {
            break;
          }
        }
        if (runLen >= 2) {
          out.push(`${prefix}${runLen}人`);
          i += runLen;
          continue;
        }
      }
      out.push(arr[i]);
      i += 1;
    }
    return out;
  }

  /**
   * 將已確認的姓名陣列合併為寫入試算表的字串（以頓號「、」分隔）
   * @param {string[]} names
   * @returns {string}
   */
  function joinNames(names) {
    if (!Array.isArray(names)) return '';
    return names.map((s) => String(s || '').trim()).filter(Boolean).join('、');
  }

  /**
   * 檢查名單中的重複姓名
   * @param {string[]} names
   * @returns {string[]}
   */
  function findDuplicates(names) {
    const seen = new Set();
    const dups = new Set();
    (names || []).forEach((n) => {
      const clean = String(n || '').trim();
      if (!clean) return;
      if (seen.has(clean)) dups.add(clean);
      else seen.add(clean);
    });
    return Array.from(dups);
  }

  return {
    parseNames,
    hasGroupCountPattern,
    resolveEffectiveCount,
    compactDisplayNames,
    joinNames,
    findDuplicates
  };
})();
