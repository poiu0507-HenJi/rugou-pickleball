// =============================================
// Google Apps Script — 匹克球報名表後端
// =============================================
// 使用方式：
// 1. 開一個新的 Google Sheet，第一列打上欄位名：
//    時間戳記 | 姓名 | 電話 | Email | LINE ID | 經驗 | 備註
//
// 2. 點選「擴充功能 → Apps Script」
//
// 3. 把這整段程式碼貼進去，取代預設的 myFunction
//
// 4. 點「部署 → 新增部署作業」
//    - 類型：網頁應用程式
//    - 執行身分：我自己
//    - 誰可以存取：所有人
//    - 點「部署」，複製產生的網址
//
// 5. 把網址貼回 index.html 的 SCRIPT_URL
// =============================================

const SHEET_NAME = '報名資料';  // 你的工作表名稱（預設第一張叫「報名資料」）
const MAX_SPOTS = 30;

// GET：查詢目前報名人數
function doGet(e) {
  const action = e.parameter.action;

  if (action === 'count') {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const count = Math.max(0, sheet.getLastRow() - 1); // 扣掉標題列
    return ContentService
      .createTextOutput(JSON.stringify({ count: count, max: MAX_SPOTS }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ error: 'unknown action' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// POST：新增一筆報名
function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const currentCount = Math.max(0, sheet.getLastRow() - 1);

  // 額滿檢查
  if (currentCount >= MAX_SPOTS) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, reason: 'full' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 寫入資料
  const params = e.parameter;
  sheet.appendRow([
    new Date(),           // 時間戳記
    params.name || '',    // 姓名
    params.phone || '',   // 電話
    params.email || '',   // Email
    params.line_id || '', // LINE ID
    params.experience || '', // 經驗
    params.note || ''     // 備註
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ success: true, count: currentCount + 1 }))
    .setMimeType(ContentService.MimeType.JSON);
}
