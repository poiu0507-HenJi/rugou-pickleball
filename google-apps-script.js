// =============================================
// Google Apps Script — 匹克球報名表後端（防呆版）
// =============================================
// 自動建立分頁、自動補標題列，誤操作也不會壞
// =============================================

const SHEET_NAME = '報名資料';
const MAX_SPOTS = 30;
const HEADERS = ['時間戳記', '姓名', '電話', 'Email', 'LINE ID', '經驗', '備註'];

// 取得或建立工作表，順便補上標題列
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  // 沒有這個分頁就自動建一個
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // 第一列是空的就自動補標題
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

// GET：查詢目前報名人數
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';

  if (action === 'count') {
    const sheet = getSheet();
    const count = Math.max(0, sheet.getLastRow() - 1);
    return ContentService
      .createTextOutput(JSON.stringify({ count: count, max: MAX_SPOTS }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, msg: '匹克球報名 API 運作中' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// POST：新增一筆報名
function doPost(e) {
  const sheet = getSheet();
  const currentCount = Math.max(0, sheet.getLastRow() - 1);

  if (currentCount >= MAX_SPOTS) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, reason: 'full' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const params = (e && e.parameter) || {};
  sheet.appendRow([
    new Date(),
    params.name || '',
    params.phone || '',
    params.email || '',
    params.line_id || '',
    params.experience || '',
    params.note || ''
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ success: true, count: currentCount + 1 }))
    .setMimeType(ContentService.MimeType.JSON);
}
