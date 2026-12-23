/**
 * 姓名智慧解析引擎
 * 規則：分割字串並僅保留中文字與英文字母，用來精準判斷人數。
 * 範例：
 *   "1.小明 2. 小福" -> ["小明", "小福"] (2人)
 *   "小明；小福"     -> ["小明", "小福"] (2人)
 *   "1、王小明\n2、Amy" -> ["王小明", "Amy"] (2人)
 */
window.NameParser = (function () {
  // 僅匹配連續的中文（含擴展A區）與英文字母，其餘數字、符號、空白、換行皆作為分隔切點
  const NAME_TOKEN_REGEX = /[\u4e00-\u9fff\u3400-\u4dbfA-Za-z]+/g;

  /**
   * 將多行或任意格式文字拆解為姓名陣列
   * @param {string} rawText
   * @returns {string[]}
   */
  function parseNames(rawText) {
    if (!rawText || typeof rawText !== 'string') return [];
    const matches = rawText.match(NAME_TOKEN_REGEX);
    if (!matches) return [];
    return matches.map((s) => s.trim()).filter(Boolean);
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
