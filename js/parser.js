/**
 * 姓名智慧解析引擎
 * 規則：
 * 1. 辨識團體人數寫法並自動展開（如「泥作2人」-> ["泥作1", "泥作2"]、「水電3位」-> ["水電1", "水電2", "水電3"]）
 * 2. 保留已展開編號姓名（如「泥作1、泥作2」重新載入時不重複拆解）
 * 3. 其餘分割字串僅保留中文字與英文字母（如「1.小明 2. 小福」、「小明；小福」-> ["小明", "小福"]）
 */
window.NameParser = (function () {
  // 依序匹配：(1) 團體人數寫法 (2) 已編號姓名 (3) 一般中英文姓名
  const COMBINED_TOKEN_REGEX =
    /([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+)\s*(?:(\d{1,3})\s*(?:人|位|名|份|個)|[×xX*]\s*(\d{1,3}))|([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+\d+)(?=$|[\s、,，;；\/\n\r])|([\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+)/g;

  const MAX_EXPAND_PER_GROUP = 200;

  /**
   * 將多行或任意格式文字拆解為姓名陣列
   * @param {string} rawText
   * @returns {string[]}
   */
  function parseNames(rawText) {
    if (!rawText || typeof rawText !== 'string') return [];
    const results = [];
    let match;
    COMBINED_TOKEN_REGEX.lastIndex = 0;

    while ((match = COMBINED_TOKEN_REGEX.exec(rawText)) !== null) {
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
    joinNames,
    findDuplicates
  };
})();
