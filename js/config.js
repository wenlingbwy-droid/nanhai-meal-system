/**
 * 南海寺用餐回報及統計系統 — 系統設定與時間鎖定規則
 */
window.AppConfig = (function () {
  const STORAGE_KEYS = {
    GAS_URL: 'nanhai_meal_gas_url_v1',
    DEMO_RECORDS: 'nanhai_meal_demo_records_v1',
    LAST_APPLICANT: 'nanhai_meal_last_applicant_v1'
  };

  const SPREADSHEET_URL =
    'https://docs.google.com/spreadsheets/d/1SU3TXgrz6v7PkpQqGfqMAe33bkAhjaWOlVyUMbzzoig/edit?gid=1585224634#gid=1585224634';

  // 固定內建之 Google Apps Script 連線網址（避免每次重新設定）
  const DEFAULT_GAS_URL =
    'https://script.google.com/macros/s/AKfycbz99jpCz-anV9sBynNuV5gsY1ITkQvgQ2mDpLtAGdODmqeLxXrOaIAC-SzlG5vOAJ1PzQ/exec';

  const LOCAL_MODE_MARKER = '__LOCAL_MODE__';

  const LOCK_HOUR = 7; // 當日早上 07:00（台灣時間）鎖定異動

  // 五大餐量規格（對應 Excel 報表 G~K 欄）
  const PORTION_COLUMNS = ['1B', '1.5B', '2B', '0.7B', '包饅'];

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
    餐量: ['1B', '1.5B', '2B', '0.7B', '包饅'],
    用餐需求: ['X湯', 'X水果', 'X副食', 'X奶製品', '貴賓', '外帶', '自備餐盒'],
    送餐地點: ['自取', '義工教室', '巡查亭', '客1', '客2', '簡報1', '簡報2', '陽光廚房', '行3', '守衛亭'],
    飲料需求: ['無', '壺裝(手調)', '瓶裝', '熱飲', '冷飲', '白開水', '運動飲料', '無咖啡因'],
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
   * 取得預設填報日期（今日 07:00 前為今日，07:00 後預設為明日方便預填）
   */
  function getDefaultEditableDashDate() {
    const now = getTaipeiNowParts();
    if (now.hour < LOCK_HOUR) return now.dateDash;
    const base = new Date(`${now.dateDash}T12:00:00+08:00`);
    base.setDate(base.getDate() + 1);
    return getTaipeiNowParts(base).dateDash;
  }

  /**
   * 檢查指定日期是否鎖定（過去日期，或當日台灣時間 >= 07:00）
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
        reason: `今日（${target}）已超過早上 07:00 截止時間，系統已鎖定當日新增、修改與刪除（僅供檢視）。`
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

  function getGasUrl() {
    const saved = localStorage.getItem(STORAGE_KEYS.GAS_URL);
    if (saved === LOCAL_MODE_MARKER) return '';
    if (saved && saved.trim()) return saved.trim();
    return DEFAULT_GAS_URL;
  }

  function setGasUrl(url) {
    const clean = (url || '').trim();
    if (clean) {
      localStorage.setItem(STORAGE_KEYS.GAS_URL, clean);
    } else {
      localStorage.setItem(STORAGE_KEYS.GAS_URL, LOCAL_MODE_MARKER);
    }
  }

  function resetGasUrlToDefault() {
    localStorage.removeItem(STORAGE_KEYS.GAS_URL);
    return DEFAULT_GAS_URL;
  }

  return {
    STORAGE_KEYS,
    SPREADSHEET_URL,
    DEFAULT_GAS_URL,
    LOCK_HOUR,
    PORTION_COLUMNS,
    DELIVERY_ROUTE_ORDER,
    DEFAULT_LISTS,
    DEFAULT_APPLICANT_GROUPS,
    getTaipeiNowParts,
    toSlashDate,
    toDashDate,
    getDefaultEditableDashDate,
    checkDateLocked,
    getChineseWeekday,
    getGasUrl,
    setGasUrl,
    resetGasUrlToDefault
  };
})();
