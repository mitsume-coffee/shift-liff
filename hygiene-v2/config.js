/**
 * 衛生チェック v2 — ページ側の設定（config.js）
 * 環境で変わる値はここだけ。★ は現行の実物を見て合わせる箇所（未確認の前提で置いている）。
 */
window.HYG_CONFIG = {
  MENU_NAME: '衛生チェック',             // 画面タイトル＝メニュー名のみ
  LIFF_ID: '2012734423-2qTS4e7b',        // 【本番・新メニュー用 2026-12-28】衛生チェック（新）の LIFF ID
  LIFF_SDK: 'https://static.line-scdn.net/liff/edge/2/sdk.js',
  SHOPS_JSON_URL: '/shops.json',         // 中央レジストリ
  API_APP_KEY: 'hygiene',                // shops.json 内で衛生GASのURLを指すキー名
  API_URL_OVERRIDE: 'https://script.google.com/macros/s/AKfycbxnjgfZ_huz3xZw_acKXIZRDZw0Ey8y0ptLLBVuyR7zYlB4ZqV9ROAPsW583FU5oKEZ/exec',                  // 新メニュー用：本番v2 GASのURLを直接指定（shops.json の hygiene は旧GASのまま）
  SHOPS_CACHE_MS: 24 * 3600 * 1000,      // shops.json の解決結果を端末に持つ時間
  BATON_KEY: 'tenchoIdentityV1',         // 【現場合わせ 2026-12-28】本人情報バトンの sessionStorage キー（実物）
  BATON_SHOP_FIELD: 'storeId',           // 【現場合わせ 2026-12-28】バトン内の店舗IDの項目名（S001形式）
  PORTAL_URL: '/portal/',
  PRINT_PAGE: '/hygiene-v2/print.html',
  TZ_OFFSET_MIN: 540,                    // 日本時間
  TIMEOUT_MS: 10000,                     // 1回の通信の待ち上限（現行の20秒待ちを短縮）
  READ_RETRY: 1,                         // 読み取りの自動再試行回数（保存は二重にならないので再送キューで扱う）
  SESSION_MARGIN_SEC: 120,               // セッション期限のこの秒数前からは取り直す
  MONTH_FRESH_MS: 30000,                 // 月データを再取得しない間隔
  DEFAULT_MODE: 'list',                  // 'wizard'（対話）| 'list'（リスト）
  TARGET_TYPES: ['冷蔵庫', '冷凍庫', 'ショーケース', 'その他']
};

/**
 * shops.json から衛生GASのURLを取り出す。
 * 【現場合わせ 2026-12-28】実物の形は { shops: { M10001: { api: { hygiene: URL }, stores: {...} } } }。
 * shopKey は M10001-S001 形式で来るので、事業者キー（M10001）で引く。
 */
window.HYG_CONFIG.resolveApiUrl = function (shops, shopKey, appKey) {
  var op = String(shopKey || '').split('-')[0];
  var root = (shops && shops.shops) ? shops.shops : shops;
  if (!root) return null;
  var e = root[op] || root[shopKey] || null;
  if (!e) return null;
  var g = e.api || e.gas || e.gasUrls || e.urls || e.apps || e;
  return (g && g[appKey]) || null;
};
