/**
 * ĐỒNG BỘ CRM -> HỌC BỔNG TIỂU HỌC (CHẾ ĐỘ GHI NỐI TIẾP)
 * Nguồn : Sheet1 (CRM)  | Đích: tab "Học bổng"
 * Lọc   : account_type thuộc 2 nhóm học bổng
 * Cách  : chỉ thêm account_code CHƯA có ở đích vào cuối bảng.
 *         Không xoá, không ghi đè dòng cũ => giữ nguyên ghi chú của sales.
 */
const CONFIG = {
  SRC_ID: '1Knz4c9t16yMw9LzxWcQhhbEBSkfD1pAf-E5OcETcHfY',
  SRC_SHEET: 'Sheet1',
  DST_ID: '12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw',
  DST_SHEET: 'From CRM',
  FILTER_COL: 'account_type',
  FILTER_VALUES: [
    'Tiểu học_Thi học bổng khối 1',
    'Tiểu học_Thi học bổng khối 2-5'
  ],
  KEY_COL: 'account_code', // khoá để nhận biết dòng đã có
  COLUMNS: [
    'account_code', 'account_name', 'email', 'phone_office', 'created_at',
    'ten_con', 'nam_sinh_hs', 'gioi_tinh_hs', 'cac_con_dang_hoc_o',
    'lop_hien_tai_auto', 'nguon_chuan_hoa_auto', 'Mối quan hệ'
  ],
  TEXT_COLUMNS: ['phone_office', 'account_code'],
  INTERVAL_MINUTES: 5
};

function syncHocBong() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;

  try {
    // 1. Đọc nguồn
    const src = SpreadsheetApp.openById(CONFIG.SRC_ID).getSheetByName(CONFIG.SRC_SHEET);
    if (!src) throw new Error('Không thấy sheet nguồn: ' + CONFIG.SRC_SHEET);
    const data = src.getDataRange().getValues();
    if (data.length < 2) return;

    const header = data[0].map(h => String(h).trim());
    const idx = {};
    const missing = [];
    CONFIG.COLUMNS.concat(CONFIG.FILTER_COL).forEach(name => {
      const i = header.indexOf(name);
      if (i === -1) missing.push(name); else idx[name] = i;
    });
    if (missing.length) throw new Error('Thiếu cột ở nguồn: ' + missing.join(', '));

    // 2. Mở đích, đảm bảo header
    const ss = SpreadsheetApp.openById(CONFIG.DST_ID);
    const dst = ss.getSheetByName(CONFIG.DST_SHEET) || ss.insertSheet(CONFIG.DST_SHEET);
    const nCols = CONFIG.COLUMNS.length;
    const keyColDst = CONFIG.COLUMNS.indexOf(CONFIG.KEY_COL) + 1;

    const curHeader = dst.getRange(1, 1, 1, nCols).getValues()[0];
    if (curHeader.join('|') !== CONFIG.COLUMNS.join('|')) {
      dst.getRange(1, 1, 1, nCols).setValues([CONFIG.COLUMNS]).setFontWeight('bold');
      dst.setFrozenRows(1);
    }

    // 3. Lấy danh sách account_code đã có ở đích
    const lastRow = dst.getLastRow();
    const existing = new Set();
    if (lastRow > 1) {
      dst.getRange(2, keyColDst, lastRow - 1, 1).getValues()
        .forEach(r => { const k = String(r[0]).trim(); if (k) existing.add(k); });
    }

    // 4. Lọc nguồn: đúng nhóm học bổng + chưa có ở đích
    const allowed = CONFIG.FILTER_VALUES.map(v => v.trim());
    const newRows = [];
    for (let r = 1; r < data.length; r++) {
      const type = String(data[r][idx[CONFIG.FILTER_COL]]).trim();
      if (allowed.indexOf(type) === -1) continue;

      const key = String(data[r][idx[CONFIG.KEY_COL]]).trim();
      if (!key || existing.has(key)) continue;

      existing.add(key); // tránh trùng nếu nguồn có 2 dòng cùng mã
      newRows.push(CONFIG.COLUMNS.map(c => data[r][idx[c]]));
    }

    if (!newRows.length) {
      console.log('Không có dòng mới');
      return;
    }

    // 5. Ghi nối tiếp vào cuối bảng
    const startRow = dst.getLastRow() + 1;
    CONFIG.TEXT_COLUMNS.forEach(c => {
      const col = CONFIG.COLUMNS.indexOf(c) + 1;
      if (col > 0) dst.getRange(startRow, col, newRows.length, 1).setNumberFormat('@');
    });
    dst.getRange(startRow, 1, newRows.length, nCols).setValues(newRows);

    console.log('Đã thêm ' + newRows.length + ' dòng mới');
  } finally {
    lock.releaseLock();
  }
}

/** Chạy 1 lần để tạo trigger 5 phút/lần (tự xoá trigger cũ) */
function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncHocBong') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncHocBong')
    .timeBased()
    .everyMinutes(CONFIG.INTERVAL_MINUTES)
    .create();
}

/** Gỡ trigger khi không cần nữa */
function removeTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncHocBong') ScriptApp.deleteTrigger(t);
  });
}