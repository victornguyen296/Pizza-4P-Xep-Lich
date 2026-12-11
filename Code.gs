/**
 * Đồng bộ dữ liệu cho trang "Xếp lịch làm việc – Tiệm Pizza"
 * Dán toàn bộ file này vào: Google Sheet dùng chung → Tiện ích mở rộng → Apps Script
 * Sau đó: Triển khai → Tùy chọn triển khai mới → Ứng dụng web
 *   - Thực thi với tư cách: Tôi
 *   - Người có quyền truy cập: Bất kỳ ai
 */
const SECRET = 'DOI-MA-BI-MAT-NAY';   // ← đổi thành mã riêng, nhập giống hệt vào trang xếp lịch
const DATA_SHEET = '_lich_data';      // tab ẩn chứa dữ liệu của trang (đừng sửa tay)

function doGet() {
  return out_({ ok: true, msg: 'Pizza schedule sync is running' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return out_({ ok: false, error: 'Dữ liệu gửi lên không hợp lệ' }); }
  if (SECRET && req.key !== SECRET) return out_({ ok: false, error: 'Sai mã bí mật' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ ok: false, error: 'Google Sheet đang bận, thử lại sau ít giây' });
  try {
    switch (req.action) {
      case 'ping':        return out_({ ok: true });
      case 'load':        return out_(load_());
      case 'save':        return out_(save_(req));
      case 'publishWeek': return out_(publish_(req));
      default:            return out_({ ok: false, error: 'Lệnh không hợp lệ' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function dataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange('A1:C1').setValues([[0, '', '']]);
    sh.getRange('A2:A').setNumberFormat('@');
    sh.hideSheet();
  }
  return sh;
}

function meta_(sh) {
  const v = sh.getRange('A1:C1').getValues()[0];
  return { version: Number(v[0]) || 0, updatedAt: String(v[1] || ''), updatedBy: String(v[2] || '') };
}

function load_() {
  const sh = dataSheet_(), m = meta_(sh), n = sh.getLastRow();
  let json = '';
  if (n >= 2) json = sh.getRange(2, 1, n - 1, 1).getValues().map(r => r[0]).join('');
  return Object.assign({ ok: true, data: json ? JSON.parse(json) : null }, m);
}

function save_(req) {
  const sh = dataSheet_(), m = meta_(sh);
  if (!req.force && Number(req.baseVersion) !== m.version) {
    return Object.assign({ ok: false, conflict: true }, m);   // người khác vừa lưu trước
  }
  const json = JSON.stringify(req.data), size = 40000, rows = [];
  for (let i = 0; i < json.length; i += size) rows.push([json.slice(i, i + size)]);
  const n = sh.getLastRow();
  if (n >= 2) sh.getRange(2, 1, n - 1, 1).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  const v = m.version + 1, at = new Date().toISOString();
  sh.getRange('A1:C1').setValues([[v, at, req.by || '']]);
  return { ok: true, version: v, updatedAt: at, updatedBy: req.by || '' };
}

function publish_(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(req.sheetName);
  if (sh) sh.clear(); else sh = ss.insertSheet(req.sheetName, 0);
  const vals = req.values;
  const cols = Math.max.apply(null, vals.map(r => r.length));
  const v = vals.map(r => { const a = r.slice(); while (a.length < cols) a.push(''); return a; });
  const b = req.backgrounds.map(r => { const a = r.map(x => x || null); while (a.length < cols) a.push(null); return a; });
  const rg = sh.getRange(2, 1, v.length, cols);
  rg.setNumberFormat('@').setValues(v).setBackgrounds(b)
    .setFontFamily('Times New Roman').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(4, 2, Math.max(1, v.length - 2), 1).setHorizontalAlignment('left');
  (req.borderBlocks || []).forEach(x => sh.getRange(2 + x[0], 1, x[1], cols).setBorder(true, true, true, true, true, true));
  sh.getRange(2, 1, 2, 1).merge();
  sh.getRange(2, 2, 2, 1).merge();
  sh.setColumnWidth(1, 90);
  sh.setColumnWidth(2, 210);
  for (let c = 3; c <= cols; c++) sh.setColumnWidth(c, 70);
  sh.setFrozenRows(3);
  return { ok: true, url: ss.getUrl() + '#gid=' + sh.getSheetId() };
}
