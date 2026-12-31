/**
 * 南海寺用餐回報及統計系統 — 系統設定與時間鎖定規則
 */
window.AppConfig = (function () {
  const APP_VERSION = 'v2027.01.01.1';

  // 更新重整前草稿暫存有效時間（2 分鐘，還原後立即清除）
  const DRAFT_TTL_MS = 2 * 60 * 1000;

  const STORAGE_KEYS = {
    GAS_ID: 'nanhai_meal_gas_id_v1',
    DEMO_RECORDS: 'nanhai_meal_demo_records_v1',
    DEMO_TEA_RECORDS: 'nanhai_meal_demo_tea_v1',
    LAST_APPLICANT: 'nanhai_meal_last_applicant_v1',
    UPDATE_DRAFT: 'nanhai_meal_update_draft_v1',
    CUSTOM_SPECIAL_MEALS: 'nanhai_meal_custom_special_meals_v1'
  };

  const LOCK_HOUR = 9; // 當日早上 09:00（台灣時間）鎖定異動

  // 標準餐量規格（純數字，移除包饅，新增 0.5 與 其他）
  const PORTION_COLUMNS = ['0.5', '0.7', '1', '1.5', '2'];

  // 茶水溫度與領取時間選項
  const TEA_TEMPS = ['冰', '常溫', '熱'];
  const TEA_PICKUP_TIMES = ['早齋後', '午齋後'];

  // 預設外送動線地點順序（對應 1219午齋登記及配送明細表_完整版_v15）
  const DELIVERY_ROUTE_ORDER = [
    '巡查亭',
    '客1',
    '客2',
    '簡報1',
    '簡報2',
    '陽光廚房',
    '行3',
    '守衛亭'
  ];

  // 本機測試模式或尚未設定清單時之預設選項
  const DEFAULT_LISTS = {
    申請人: ['陳護淨', '林護淨', '蔡綿花', '李柏勳', '王義工', '張監修'],
    身份: ['義工', '法師', '貴賓', '常住', '護淨'],
    餐別: ['早齋', '午齋', '藥石'],
    特殊餐: ['一般', '貴賓', '麵食', '包饅+水果'],
    餐量: ['0.5', '0.7', '1', '1.5', '2'],
    用餐需求: ['X湯', 'X水果', 'X副食', 'X奶製品', '貴賓', '外帶', '自備餐盒'],
    送餐地點: ['自取', '義工教室', '巡查亭', '客1', '客2', '簡報1', '簡報2', '陽光廚房', '行3', '守衛亭'],
    飲料需求: ['當日茶水', '特調', '白開水', '無糖', '無咖啡因', '運動飲料', '冰飲'],
    餐具需求: ['自備餐具', '免洗筷', '免洗湯匙', '免洗筷＋湯匙']
  };

  const DEFAULT_APPLICANT_GROUPS = {
    陳護淨: ['新馬義工', '法務義工'],
    林護淨: ['種義', '藏主'],
    蔡綿花: ['223Tr.蔡綿花'],
    李柏勳: ['李柏勳'],
    王義工: ['守衛', '李秀蘭'],
    張監修: ['監修', '監修林宗賢']
  };

  /**
   * 取得台灣時間 (UTC+8) 各欄位
   */
  function getTaipeiNowParts(dateObj) {
    const now = dateObj || new Date();
    const parts = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'Asia/Taipei',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    }).formatToParts(now);

    const map = {};
    parts.forEach((p) => {
      if (p.type !== 'literal') map[p.type] = p.value;
    });
    const hour = map.hour === '24' ? '00' : map.hour;
    return {
      year: map.year,
      month: map.month,
      day: map.day,
      hour: Number(hour),
      hourStr: hour,
      minuteStr: map.minute,
      secondStr: map.second,
      dateSlash: `${map.year}/${map.month}/${map.day}`,
      dateDash: `${map.year}-${map.month}-${map.day}`,
      dateTimeStr: `${map.year}/${map.month}/${map.day} ${hour}:${map.minute}:${map.second}`
    };
  }

  /**
   * 日期格式互轉：YYYY-MM-DD <-> YYYY/MM/DD
   */
  function toSlashDate(val) {
    if (!val) return '';
    const m = String(val).trim().match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (!m) return String(val).trim();
    return `${m[1]}/${m[2].padStart(2, '0')}/${m[3].padStart(2, '0')}`;
  }

  function toDashDate(val) {
    return toSlashDate(val).replace(/\//g, '-');
  }

  /**
   * 取得預設填報日期（今日 09:00 前為今日，09:00 後預設為明日方便預填）
   */
  function getDefaultEditableDashDate() {
    const now = getTaipeiNowParts();
    if (now.hour < LOCK_HOUR) return now.dateDash;
    const base = new Date(`${now.dateDash}T12:00:00+08:00`);
    base.setDate(base.getDate() + 1);
    return getTaipeiNowParts(base).dateDash;
  }

  /**
   * 檢查指定日期是否鎖定（過去日期，或當日台灣時間 >= 09:00）
   */
  function checkDateLocked(dateStr) {
    const target = toSlashDate(dateStr);
    if (!target) return { locked: false, reason: '' };
    const now = getTaipeiNowParts();
    if (target < now.dateSlash) {
      return {
        locked: true,
        reason: `日期 ${target} 為過去日期，系統已鎖定新增、修改與刪除（僅供檢視）。`
      };
    }
    if (target === now.dateSlash && now.hour >= LOCK_HOUR) {
      return {
        locked: true,
        reason: `今日（${target}）已超過早上 09:00 截止時間，系統已鎖定當日新增、修改與刪除（僅供檢視）。`
      };
    }
    return { locked: false, reason: '' };
  }

  /**
   * 取得中文星期幾（例如：週六）
   */
  function getChineseWeekday(dateStr) {
    const dash = toDashDate(dateStr);
    if (!dash) return '';
    const d = new Date(`${dash}T12:00:00+08:00`);
    if (isNaN(d.getTime())) return '';
    const names = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
    return names[d.getDay()];
  }

  /**
   * 解析使用者輸入的「系統連線代碼」（支援直接貼代碼或完整連線網址，自動擷取純代碼）
   */
  function extractGasId(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    const mUrl = s.match(/\/macros\/s\/([A-Za-z0-9_-]{20,})/);
    if (mUrl) return mUrl[1];
    if (/^[A-Za-z0-9_-]{20,}$/.test(s)) return s;
    return '';
  }

  function buildGasUrlFromId(rawId) {
    const clean = extractGasId(rawId);
    if (!clean) return '';
    return `https://script.google.com/macros/s/${clean}/exec`;
  }

  function getGasId() {
    try {
      return extractGasId(localStorage.getItem(STORAGE_KEYS.GAS_ID) || '');
    } catch (e) {
      return '';
    }
  }

  function setGasId(raw) {
    const clean = extractGasId(raw);
    if (!clean) return '';
    try {
      localStorage.setItem(STORAGE_KEYS.GAS_ID, clean);
    } catch (e) {
      // ignore
    }
    return clean;
  }

  function clearGasId() {
    try {
      localStorage.removeItem(STORAGE_KEYS.GAS_ID);
    } catch (e) {
      // ignore
    }
  }

  function getGasUrl() {
    return buildGasUrlFromId(getGasId());
  }

  return {
    APP_VERSION,
    DRAFT_TTL_MS,
    STORAGE_KEYS,
    LOCK_HOUR,
    PORTION_COLUMNS,
    TEA_TEMPS,
    TEA_PICKUP_TIMES,
    DELIVERY_ROUTE_ORDER,
    DEFAULT_LISTS,
    DEFAULT_APPLICANT_GROUPS,
    getTaipeiNowParts,
    toSlashDate,
    toDashDate,
    getDefaultEditableDashDate,
    checkDateLocked,
    getChineseWeekday,
    extractGasId,
    buildGasUrlFromId,
    getGasId,
    setGasId,
    clearGasId,
    getGasUrl
  };
})();
