// Google Apps Script Web App dùng chung cho nhiều đề Mini Test (nhiều tab trên cùng 1 Google Sheet)
// Hướng dẫn cập nhật trên Google Sheet hiện có:
// 1. Mở Google Sheet -> Tiện ích mở rộng (Extensions) -> Apps Script
// 2. Dán đè toàn bộ nội dung file này vào Code.gs và bấm Lưu (Ctrl+S)
// 3. Chọn Triển khai (Deploy) -> Quản lý tệp triển khai (Manage deployments)
// 4. Bấm biểu tượng cây bút (Chỉnh sửa / Edit) -> Phiên bản (Version): chọn "Phiên bản mới" (New version) -> bấm Triển khai (Deploy)
// (Cách này giữ nguyên URL Web App cũ nên cả web Part 7 cũ lẫn web Part 5 mới đều hoạt động ngay lập tức!)

const DEFAULT_SHEET_NAME = "650_Mini test Part 7 Đơn_ 29Qs";

function getOrCreateSheet(sheetName) {
  const targetName = String(sheetName || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetName);
  if (!sheet) {
    sheet = ss.insertSheet(targetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["ID", "Timestamp", "Name", "Score", "Total", "Percentage"]);
  }
  return sheet;
}

function doGet(e) {
  const requestedSheet = (e && e.parameter && e.parameter.sheet) ? e.parameter.sheet : DEFAULT_SHEET_NAME;
  const sheet = getOrCreateSheet(requestedSheet);
  const rows = sheet.getDataRange().getValues();
  const results = [];

  for (let i = 1; i < rows.length; i++) {
    const [id, timestamp, name, score, total, percentage] = rows[i];
    if (!name) continue;
    results.push({
      id: String(id),
      timestamp: String(timestamp),
      name: String(name),
      score: Number(score),
      total: Number(total),
      percentage: Number(percentage),
      sheet: sheet.getName(),
      source: "Cloud"
    });
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      status: "ok",
      multiTab: true,
      sheet: sheet.getName(),
      results: results.reverse()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const targetSheet = data.sheet || (e && e.parameter && e.parameter.sheet) || DEFAULT_SHEET_NAME;
    const sheet = getOrCreateSheet(targetSheet);
    sheet.appendRow([
      data.id || Utilities.getUuid(),
      data.timestamp || new Date().toISOString(),
      data.name || "Unknown",
      Number(data.score || 0),
      Number(data.total || 30),
      Number(data.percentage || 0)
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", multiTab: true, sheet: sheet.getName() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
