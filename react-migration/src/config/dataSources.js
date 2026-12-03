// ── Google Sheet 資料來源 ───────────────────────────────────
// 在這裡登記的試算表，所有人開啟系統時都會自動載入（與 GAS 雲端資料合併）。
// 同一期別若同時存在於 GAS 與 Google Sheet，以 Google Sheet 為準。
//
// 試算表共用設定需為「知道連結的任何人 → 檢視者」。
//
// 欄位說明：
//   year      年度（民國），例如 '115'
//   semester  '上半年' 或 '下半年'；若試算表有「期別」或「上下半年」欄位，以欄位為準
//   url       試算表網址（可直接貼瀏覽器網址列，含 #gid=… 會讀取該分頁）
//   sheet     （選填）分頁名稱，填了會優先於網址中的 gid
//
// 範例：
//   { year: '115', semester: '上半年', url: 'https://docs.google.com/spreadsheets/d/XXXX/edit#gid=0' },
export const SHEET_SOURCES = [
  // 114年：114年上半年常訓-新式體能測驗成績表（training8200 帳號；由舊後端完整轉出，2,820 筆逐筆核對無誤）
  { year: '114', semester: '上半年', url: 'https://docs.google.com/spreadsheets/d/1ucakvTbpyRp0Ve8CwN6bVwm_UaDpCBVs/edit#gid=107418610', sheet: '114上半年' },
  { year: '114', semester: '下半年', url: 'https://docs.google.com/spreadsheets/d/1ucakvTbpyRp0Ve8CwN6bVwm_UaDpCBVs/edit#gid=107418610', sheet: '114下半年' },
  // 115年上半年：全部-新式體能測驗成績表清稿（分頁「成績輸入」）
  { year: '115', semester: '上半年', url: 'https://docs.google.com/spreadsheets/d/1RotBgFjVbuofJxGGOUTmAynNJOU6cix7/edit#gid=266574049' },
];

// ── 資料閘道（通關密碼保護）────────────────────────────────
// 部署 Google Apps Script 資料閘道後，把網頁應用程式網址（…/exec）貼在下面。
// 填入後：開啟系統須先輸入通關密碼，成績改由閘道讀取，試算表即可改為「限制」不公開。
// 留空則維持舊方式（直接讀取公開試算表、不需登入）。
// 通關密碼存放在私人試算表「通關設定」分頁 B1，不寫在程式碼裡。
export const DATA_API = import.meta.env.VITE_DATA_API || 'https://script.google.com/macros/s/AKfycbycsXBrzji1Ejf166QzEz3DcO8OPGn88JPW8KbGCUC_Tp6Gow2q6MJwYYDgxQViZn4CXw/exec';
