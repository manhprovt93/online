/** Ghi vé đã bán sang bảng tính Ecode. */
const ECODE = Object.freeze({
  SPREADSHEET_ID: '13QduGV2YSAkHSHe-DZJaRScndvNIwKX5_oCA0d2lz9c',
  SHEET: 'Ecode',            // Ecode | Tên vé | HSD | Trung tâm | Đã dùng
  MAP_SHEET: 'Mã trung tâm', // Tên Trung tâm | Trung tâm
  PREFIX: 'ECODE_'
});

// Đánh dấu đơn cần ghi. Đơn chỉ được xóa khỏi hàng đợi khi đã ghi xong.
function queueEcode_(orderId) {
  PropertiesService.getScriptProperties().setProperty(ECODE.PREFIX + orderId, '1');
}

function queuedEcode_() {
  return Object.keys(PropertiesService.getScriptProperties().getProperties())
    .filter(k => k.indexOf(ECODE.PREFIX) === 0).map(k => k.slice(ECODE.PREFIX.length));
}

function syncEcode_() {
  if (!queuedEcode_().length) return 0;
  return locked_(function () {
    const queued = queuedEcode_();
    const ss = SpreadsheetApp.openById(ECODE.SPREADSHEET_ID);
    const target = ecodeTable_(ss, ECODE.SHEET, ['Ecode', 'Tên vé', 'HSD', 'Trung tâm', 'Đã dùng']);
    const map = ecodeTable_(ss, ECODE.MAP_SHEET, ['Tên Trung tâm', 'Trung tâm']);
    const centers = new Map(map.rows.map(r => [ecodeKey_(r[map.col['Tên Trung tâm']]), text_(r[map.col['Trung tâm']])]));
    const written = new Set(target.rows.map(r => text_(r[target.col['Ecode']])));
    const orders = new Map(readOrders_().map(x => [x.v[O.id], x.v]));
    const rows = [], done = [];
    queued.forEach(id => {
      const v = orders.get(id);
      if (!v || v[O.status] !== 'PAID') return;
      const center = centers.get(ecodeKey_(v[O.center]));
      if (!center) { console.error('Sheet "' + ECODE.MAP_SHEET + '" chưa có trung tâm: ' + v[O.center] + ' (đơn ' + id + ')'); return; }
      let tickets = json_(v[O.tickets]);
      if (!tickets.length) tickets = historyTicketsForOrder_(id, v[O.ref]);
      if (!tickets.length) return;
      tickets.forEach(t => {
        if (written.has(text_(t.code))) return; // Không ghi trùng.
        written.add(text_(t.code));
        const row = new Array(target.width).fill('');
        row[target.col['Ecode']] = text_(t.code);
        row[target.col['Tên vé']] = v[O.type];
        row[target.col['HSD']] = new Date(t.expiresAt);
        row[target.col['Trung tâm']] = center;
        rows.push(row);
      });
      done.push(id);
    });
    if (rows.length) {
      const sh = target.sheet, start = sh.getLastRow() + 1, end = start + rows.length - 1;
      if (end > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), end - sh.getMaxRows());
      sh.getRange(start, target.col['Ecode'] + 1, rows.length, 1).setNumberFormat('@'); // Giữ số 0 đầu mã.
      sh.getRange(start, target.col['HSD'] + 1, rows.length, 1).setNumberFormat('dd/MM/yyyy');
      sh.getRange(start, 1, rows.length, target.width).setValues(rows);
      SpreadsheetApp.flush();
    }
    const props = PropertiesService.getScriptProperties();
    done.forEach(id => props.deleteProperty(ECODE.PREFIX + id));
    return rows.length;
  });
}

// Tìm cột theo tên tiêu đề ở dòng 1, không phụ thuộc thứ tự cột.
function ecodeTable_(ss, name, headers) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Bảng tính Ecode thiếu sheet "' + name + '".');
  const width = sheet.getLastColumn();
  const values = width ? sheet.getRange(1, 1, sheet.getLastRow(), width).getDisplayValues() : [[]];
  const found = values[0].map(ecodeKey_), col = {};
  headers.forEach(h => {
    col[h] = found.indexOf(ecodeKey_(h));
    if (col[h] < 0) throw new Error('Sheet "' + name + '" thiếu cột "' + h + '".');
  });
  return {sheet: sheet, width: width, col: col, rows: values.slice(1)};
}
function ecodeKey_(v) { return text_(v).replace(/\s+/g, ' ').toLowerCase(); }

/** Chạy tay một lần trong trình soạn Apps Script: cấp quyền và ghi bù các đơn đã thanh toán trước đây. */
function DongBoEcodeCu() {
  locked_(function () {
    readOrders_().filter(x => x.v[O.status] === 'PAID').forEach(x => queueEcode_(x.v[O.id]));
  });
  const count = syncEcode_();
  console.log('Đã ghi thêm ' + count + ' mã. Đơn còn chờ: ' + queuedEcode_().length);
}
