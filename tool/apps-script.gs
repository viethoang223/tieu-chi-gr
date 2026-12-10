// Dán file này vào Tiện ích mở rộng → Apps Script của Google Sheet muốn nhận kết quả.
// Đổi KEY thành một chuỗi bí mật, rồi nhập đúng chuỗi đó trong tool (nút "Nối Sheet").
const KEY = 'doi-chuoi-nay';
const TAB = 'Kết quả chấm';
const HEAD = ['Thời gian', 'Người chấm', 'Tab', 'Bản', 'Tên (group / khách / bài)', 'Kết quả', 'Điểm', 'Tiêu chí đã tích'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.appendRow(HEAD);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Tool gửi một kết quả
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.key !== KEY) return out_({ ok: false, error: 'Sai key' });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow([new Date(), d.who || '', d.tab || '', d.mode || '', d.name || '', d.result || '', d.score || '', d.ticked || '']);
    } finally { lock.releaseLock(); }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

// Tool đọc 200 kết quả gần nhất để cả team cùng xem
function doGet(e) {
  if ((e.parameter.key || '') !== KEY) return out_({ ok: false, error: 'Sai key' });
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return out_({ ok: true, rows: [] });
  const start = Math.max(2, n - 199);
  const rows = sh.getRange(start, 1, n - start + 1, HEAD.length).getValues()
    .map(r => [Utilities.formatDate(new Date(r[0]), 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm')].concat(r.slice(1)));
  return out_({ ok: true, rows: rows.reverse() });
}
