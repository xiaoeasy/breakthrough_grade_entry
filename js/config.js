/**
 * 學生成績登記系統 — 系統設定
 *
 * 預設為「本機模式」（apiUrl 留空），所有資料儲存在瀏覽器 localStorage，可完全離線使用。
 * 若要啟用 Google 試算表多人即時雲端同步，請依「雲端同步部署說明.md」部署 Apps Script 後，
 * 將產生的網頁應用程式網址（以 /exec 結尾）貼入下方 apiUrl。
 */
window.GRADE_CONFIG = {
  apiUrl: 'https://script.google.com/macros/s/AKfycbw_5cIYoRN1M47IFARgEWTSB7Qs-wSrvTlMQHFc8KzVBNSh-F9_EUtF5ZL-dmLx3KMbug/exec',
  pollIntervalMs: 8000,
  clearAllPassword: '0910182016'
};
