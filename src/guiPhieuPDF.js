/**
- TỰ ĐỘNG SINH PHIẾU PDF + GỬI EMAIL PHỤ HUYNH
- File master: Thi học bổng Tiểu học Tân Thời Đại 2026
- https://docs.google.com/spreadsheets/d/12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw/
 *
- QUY TẮC BẮT BUỘC: mọi truy cập cột trong sheet đều tra theo TÊN HEADER (không fix cứng
- vị trí cột), vì admin có thể thêm/bớt cột bất cứ lúc nào. Xem pdf_buildHeaderMap_ / pdf_findCol_.
 *
- 2 TRIGGER RIÊNG (tốc độ khác nhau):
-   - scanAndGeneratePdfs()  → sinh phiếu PDF, quét 5 phút/lần.
-   - scanAndSendEmails()    → gửi email kết quả, quét 1 phút/lần. Chỉ gửi khi ĐỦ CẢ 4 điều kiện:
-       1) Link phiếu PDF đã có
-       2) Duyệt phiếu = "Đã duyệt phiếu PDF"
-       3) Trạng thái email = "Chưa gửi" (hoặc trống) HOẶC "Push gửi lại"
-       4) Email phụ huynh tồn tại và đúng định dạng
 *
- TRƯỚC KHI CHẠY:
- 1) Script Properties (Project Settings > Script Properties): thêm key SENDGRID_API_KEY.
- 2) Chạy MỘT LẦN: setupTrigger_generatePdfEvery5Min() và setupTrigger_sendEmailEveryMinute().
- 3) Kiểm tra lại CONFIG2 bên dưới: PDF_FOLDER_ID, BG_IMAGE_FILE_ID, STAMP_FILE_ID.
 *
- PHỤ THUỘC FILE KHÁC TRONG CÙNG PROJECT (file "GuiEmailXacNhan...gs"):
- dùng lại xn_layApiKey_(), xn_esc_() và xn_laEmailHopLe_() đã có sẵn.
 */

var CONFIG2 = {
  SPREADSHEET_ID: '12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw',

  // Link ảnh sự kiện đính kèm trong email (để trống '' nếu muốn ẩn box ảnh)
  EVENT_ALBUM_1_URL: 'https://drive.google.com/drive/folders/1MS7oOZmxC6v4vtSXMhBpjePbdT5ZdyLA?usp=sharing',
  EVENT_ALBUM_2_URL: 'https://fotoshare.co/e/NiBF9McpYrDtNft7o13Pr',

  // Folder Drive chứa PDF phiếu đã sinh
  PDF_FOLDER_ID: '1d8sYCKcmgkV77egsmOux8tFRAxcfyrTX',

  // Ảnh nền cố định A4 (dùng chung cho mọi trang 1, 2, 3...)
  BG_IMAGE_FILE_ID: '1pZztTiYHmKhkv4CfdR5kur0yDw4ViR0B',

  // Cụm con dấu + chữ ký Ban Giám Hiệu (bản mới)
  STAMP_FILE_ID: '1XVr_Yy8lyG1Qz1DjZSCa1AVSTiSefW_T',

  // Chọn engine render PDF: 'GOTENBERG' (khuyên dùng, chạy trên Cloud Run) hoặc 'PDFSHIFT'
  PDF_ENGINE: 'GOTENBERG',
  GOTENBERG_URL: 'https://ttd-pdf-render-900427421573.asia-southeast1.run.app/forms/chromium/convert/html',

  EMAIL_FROM: 'admin@tanthoidai.edu.vn',
  EMAIL_CC: 'chiennv2311@tanthoidai.edu.vn',

  SCHOOL_NAME: 'TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI',
  SCHOOL_ADDRESS: 'Khu B, KĐT Geleximco Lê Trọng Tấn, xã An Khánh, Hà Nội',
  SCHOOL_HOTLINE: '036.467.5599',
  SCHOOL_HOTLINE_TEL: '0364675599',
  SCHOOL_WEBSITE: 'tanthoidai.edu.vn',
  SCHOOL_EMAIL: 'lienhe@tanthoidai.edu.vn',

  // Chỉ dùng khi ô "Ngày thi" của dòng đó đang để trống.
  // "Cơ sở/Trường con đang học" KHÔNG dùng giá trị mặc định — để trống thì ẩn dòng trong email.
  FALLBACK_NGAY_THI: '05/12/2026',

  NOI_KY_DEFAULT: 'Hà Nội',

  // An toàn quota: mỗi lần quét xử lý tối đa bấy nhiêu dòng, phần còn lại để lần quét sau.
  MAX_PDF_PER_RUN: 40,   // scanAndGeneratePdfs() — quét 5 phút/lần
  MAX_EMAIL_PER_RUN: 15, // scanAndSendEmails() — quét 1 phút/lần, để nhỏ cho an toàn quota

  SHEETS: [
    { name: 'HS 2021', doiTuong: 'mau_giao_lon' },
    { name: 'Khối 1', doiTuong: 'lop_1_4' },
    { name: 'Khối 2', doiTuong: 'lop_1_4' },
    { name: 'Khối 3', doiTuong: 'lop_1_4' },
    { name: 'Khối 4', doiTuong: 'lop_1_4' }
  ],

  STATUS: {
    CHUA_DU_DIEU_KIEN: 'Chưa đủ điều kiện',
    DA_DUYET_NOI_DUNG: 'Đã duyệt nội dung đánh giá',
    DA_DUYET_PDF: 'Đã duyệt phiếu PDF'
  },

  // Đúng 4 giá trị trong whitelist data validation đã có sẵn trên cột "Trạng thái email"
  EMAIL_CHUA_GUI: 'Chưa gửi',
  EMAIL_SENT_VALUE: 'Đã gửi',
  EMAIL_ERROR_VALUE: 'Lỗi',
  EMAIL_RESEND_FLAG: 'Push gửi lại'
};

// ============================= ENTRY POINT: SINH PDF (5 phút/lần) =============================

function scanAndGeneratePdfs() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    var ss = SpreadsheetApp.openById(CONFIG2.SPREADSHEET_ID);
    var actionsLeft = { n: CONFIG2.MAX_PDF_PER_RUN };
    CONFIG2.SHEETS.forEach(function (cfg) {
      if (actionsLeft.n <= 0) return;
      try {
        processSheetForPdf_(ss, cfg, actionsLeft);
      } catch (e) {
        Logger.log('Lỗi khi sinh PDF sheet "' + cfg.name + '": ' + e);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function setupTrigger_generatePdfEvery5Min() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'scanAndGeneratePdfs') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('scanAndGeneratePdfs').timeBased().everyMinutes(5).create();
}

// ============================= ENTRY POINT: GỬI EMAIL (1 phút/lần) =============================

function scanAndSendEmails() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    var ss = SpreadsheetApp.openById(CONFIG2.SPREADSHEET_ID);
    var actionsLeft = { n: CONFIG2.MAX_EMAIL_PER_RUN };
    CONFIG2.SHEETS.forEach(function (cfg) {
      if (actionsLeft.n <= 0) return;
      try {
        processSheetForEmail_(ss, cfg, actionsLeft);
      } catch (e) {
        Logger.log('Lỗi khi gửi email sheet "' + cfg.name + '": ' + e);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function setupTrigger_sendEmailEveryMinute() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'scanAndSendEmails') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('scanAndSendEmails').timeBased().everyMinutes(1).create();
}

// ============================= XỬ LÝ 1 SHEET: SINH PDF =============================

function processSheetForPdf_(ss, cfg, actionsLeft) {
  var sheet = ss.getSheetByName(cfg.name);
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return;

  var headerMap = pdf_buildHeaderMap_(sheet);
  var colDuyet = pdf_findCol_(headerMap, ['Duyệt phiếu']);
  var colLinkPdf = pdf_findCol_(headerMap, ['Link phiếu PDF']);
  var colHoTen = pdf_findCol_(headerMap, ['Tên Học Sinh', 'Họ và tên học sinh']);

  if (!colDuyet || !colLinkPdf || !colHoTen) {
    Logger.log('Sheet "' + cfg.name + '" thiếu cột bắt buộc (Duyệt phiếu / Link phiếu PDF / Tên Học Sinh) — bỏ qua.');
    return;
  }

  var numRows = lastRow - 1;
  var values = sheet.getRange(2, 1, numRows, lastCol).getValues();

  for (var i = 0; i < values.length; i++) {
    if (actionsLeft.n <= 0) return;

    var rowNum = i + 2;
    var rowValues = values[i];

    var hoTen = String(rowValues[colHoTen - 1] || '').trim();
    if (!hoTen) continue;

    var duyet = String(rowValues[colDuyet - 1] || '').trim();
    var linkPdf = String(rowValues[colLinkPdf - 1] || '').trim();

    if (linkPdf) continue;
    if (duyet !== CONFIG2.STATUS.DA_DUYET_NOI_DUNG && duyet !== CONFIG2.STATUS.DA_DUYET_PDF) continue;

    try {
      generatePdfForRow_(sheet, headerMap, rowNum, rowValues, cfg, colLinkPdf);
      actionsLeft.n--;
      SpreadsheetApp.flush();
    } catch (e) {
      Logger.log('Lỗi sinh PDF dòng ' + rowNum + ' sheet "' + cfg.name + '": ' + e);
    }
  }
}

// ============================= XỬ LÝ 1 SHEET: GỬI EMAIL =============================

function processSheetForEmail_(ss, cfg, actionsLeft) {
  var sheet = ss.getSheetByName(cfg.name);
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return;

  var headerMap = pdf_buildHeaderMap_(sheet);
  var colDuyet = pdf_findCol_(headerMap, ['Duyệt phiếu']);
  var colLinkPdf = pdf_findCol_(headerMap, ['Link phiếu PDF']);
  var colTrangThaiEmail = pdf_findCol_(headerMap, ['Trạng thái email']);
  var colThoiGianGui = pdf_findCol_(headerMap, ['Thời gian gửi']);
  var colHoTen = pdf_findCol_(headerMap, ['Tên Học Sinh', 'Họ và tên học sinh']);
  var colEmail = pdf_findCol_(headerMap, ['Email']);

  if (!colDuyet || !colLinkPdf || !colTrangThaiEmail || !colHoTen || !colEmail) {
    Logger.log('Sheet "' + cfg.name + '" thiếu cột bắt buộc cho việc gửi email — bỏ qua.');
    return;
  }

  var numRows = lastRow - 1;
  var values = sheet.getRange(2, 1, numRows, lastCol).getValues();

  for (var i = 0; i < values.length; i++) {
    if (actionsLeft.n <= 0) return;

    var rowNum = i + 2;
    var rowValues = values[i];

    var hoTen = String(rowValues[colHoTen - 1] || '').trim();
    if (!hoTen) continue;

    // Điều kiện 1: đã có link phiếu PDF
    var linkPdf = String(rowValues[colLinkPdf - 1] || '').trim();
    if (!linkPdf) continue;

    // Điều kiện 2: Duyệt phiếu = "Đã duyệt phiếu PDF"
    var duyet = String(rowValues[colDuyet - 1] || '').trim();
    if (duyet !== CONFIG2.STATUS.DA_DUYET_PDF) continue;

    // Điều kiện 3: Trạng thái email = "Chưa gửi" (hoặc trống) HOẶC "Push gửi lại"
    var trangThaiEmail = String(rowValues[colTrangThaiEmail - 1] || '').trim();
    var shouldSend = (!trangThaiEmail) ||
      trangThaiEmail === CONFIG2.EMAIL_CHUA_GUI ||
      trangThaiEmail === CONFIG2.EMAIL_RESEND_FLAG;
    if (!shouldSend) continue;

    // Điều kiện 4: email tồn tại và đúng định dạng
    var email = String(rowValues[colEmail - 1] || '').trim();
    if (!email || !xn_laEmailHopLe_(email)) {
      Logger.log('Dòng ' + rowNum + ' sheet "' + cfg.name + '": email trống hoặc không hợp lệ ("' + email + '").');
      try { sheet.getRange(rowNum, colTrangThaiEmail).setValue(CONFIG2.EMAIL_ERROR_VALUE); } catch (e2) { /* bỏ qua */ }
      continue;
    }

    try {
      sendEmailForRow_(sheet, headerMap, rowNum, rowValues, cfg, colTrangThaiEmail, colThoiGianGui, linkPdf);
      actionsLeft.n--;
      SpreadsheetApp.flush();
    } catch (e) {
      Logger.log('Lỗi gửi email dòng ' + rowNum + ' sheet "' + cfg.name + '": ' + e);
      try { sheet.getRange(rowNum, colTrangThaiEmail).setValue(CONFIG2.EMAIL_ERROR_VALUE); } catch (e2) { /* bỏ qua */ }
    }
  }
}

// ============================= TRA CỘT THEO TÊN HEADER =============================

function pdf_buildHeaderMap_(sheet) {
  var lastCol = sheet.getLastColumn();
  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var raw = {};
  headerRow.forEach(function (h, i) {
    var key = String(h || '').trim();
    if (key) raw[key] = i + 1;
  });
  return { raw: raw };
}

function pdf_findCol_(headerMap, candidates) {
  for (var i = 0; i < candidates.length; i++) {
    if (headerMap.raw[candidates[i]] !== undefined) return headerMap.raw[candidates[i]];
  }
  var headers = Object.keys(headerMap.raw);
  for (var j = 0; j < candidates.length; j++) {
    var target = candidates[j].toLowerCase();
    for (var k = 0; k < headers.length; k++) {
      var h = headers[k].toLowerCase();
      if (h.indexOf(target) !== -1 || target.indexOf(h) !== -1) return headerMap.raw[headers[k]];
    }
  }
  return null;
}

function pdf_getField_(rowValues, headerMap, candidates) {
  var col = pdf_findCol_(headerMap, candidates);
  if (!col) return '';
  var v = rowValues[col - 1];
  return (v === null || v === undefined) ? '' : v;
}

// ============================= SINH PDF =============================

function buildFieldDict_(rowValues, headerMap, doiTuong) {
  function get(candidates) { return pdf_getField_(rowValues, headerMap, candidates); }

  var ngayThi = get(['Ngày thi']) || CONFIG2.FALLBACK_NGAY_THI;
  var coSo = get(['Cơ sở/Trường con đang học']);

  var common = {
    HO_TEN: String(get(['Tên Học Sinh', 'Họ và tên học sinh']) || '').trim().toUpperCase(),
    SBD: get(['SBD', 'Số báo danh']),
    NAM_SINH: get(['Năm sinh']),
    NGAY_THI: formatNgay_(ngayThi),
    CO_SO: coSo,
    KET_QUA: get(['Kết quả']),
    MUC_HOC_BONG: get(['Mức học bổng']),
    NOI_KY: CONFIG2.NOI_KY_DEFAULT,
    NGAY_KY: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy')
  };

  if (doiTuong === 'mau_giao_lon') {
    return mergeObj_(common, {
      KHOI_LOP: 'Mẫu giáo lớn',
      TOAN_DIEM: get(['Điểm Toán (/10)']),
      TOAN_NHANXET: get(['NX Toán']),
      TV_DIEM: get(['Điểm Tiếng Việt (/10)']),
      TV_NHANXET: get(['NX Tiếng Việt']),
      TA_DIEM: get(['Điểm Tiếng Anh (/10)']),
      TA_NHANXET: get(['NX Tiếng Anh']),
      NX_GIAOTIEP: get(['NX Giao tiếp']),
      NX_VANDONG: get(['NX Vận động']),
      NX_HOPTAC: get(['NX Kỹ năng hợp tác'])
    });
  }

  return mergeObj_(common, {
    KHOI_LOP: get(['Khối']),
    DIEM_TB: get(['Điểm TB môn (%)']),
    TOAN_TYLE: get(['Toán (%)']),
    TOAN_NHANXET: get(['NX Toán']),
    TV_TYLE: get(['Tiếng Việt (%)']),
    TV_NHANXET: get(['NX Tiếng Việt']),
    TA_TYLE: get(['Tiếng Anh (%)']),
    TA_NHANXET: get(['NX Tiếng Anh']),
    NX_GIAOTIEP: get(['NX Kĩ năng giao tiếp', 'NX Kỹ năng giao tiếp'])
  });
}

function formatNgay_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
  return String(v === null || v === undefined ? '' : v).trim();
}

function mergeObj_(a, b) {
  var out = {};
  Object.keys(a).forEach(function (k) { out[k] = a[k]; });
  Object.keys(b).forEach(function (k) { out[k] = b[k]; });
  return out;
}

function buildPdfFileName_(fields, cfg) {
  function safe(s) { return String(s === null || s === undefined ? '' : s).replace(/[\\\/:*?"<>|]/g, '').trim(); }
  var sbd = safe(fields.SBD) || 'NA';
  var hoTen = safe(fields.HO_TEN) || 'HocSinh';
  var khoi = safe(fields.KHOI_LOP) || safe(cfg.name);
  return sbd + '_' + hoTen + '_' + khoi;
}

var _ASSET_CACHE = { bg: null, stamp: null };

function getImageDataUri_(fileId, cacheKey) {
  if (_ASSET_CACHE[cacheKey]) return _ASSET_CACHE[cacheKey];
  var file = DriveApp.getFileById(fileId);
  var blob = file.getBlob();
  var mime = blob.getContentType() || 'image/png';
  var b64 = Utilities.base64Encode(blob.getBytes());
  var uri = 'data:' + mime + ';base64,' + b64;
  _ASSET_CACHE[cacheKey] = uri;
  return uri;
}

function formatPercent_(v) {
  if (v === null || v === undefined || String(v).trim() === '') return '';
  if (typeof v === 'number') {
    var pct = v <= 1 ? Math.round(v * 100) : Math.round(v);
    return pct + '%';
  }
  var s = String(v).trim();
  return s.indexOf('%') !== -1 ? s : s + '%';
}

// Quy đổi điểm thang 10 sang % (8 -> "80%", 8.5 -> "85%", "8/10" -> "80%", "80%" -> "80%")
function formatScore10ToPercent_(v) {
  if (v === null || v === undefined || String(v).trim() === '') return '';
  var s = String(v).trim();
  if (s.indexOf('%') !== -1) return s;
  s = s.replace(/\/10\s*$/i, '').replace(',', '.').trim();
  var num = parseFloat(s);
  if (isNaN(num)) return String(v).trim();
  var pct = num <= 10 ? Math.round(num * 10) : Math.round(num);
  return pct + '%';
}

function formatNgayKyDai_(dateObj) {
  var d = dateObj || new Date();
  var dd = Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'dd');
  var mm = Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'MM');
  var yyyy = Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'yyyy');
  return CONFIG2.NOI_KY_DEFAULT + ', ngày ' + dd + ' tháng ' + mm + ' năm ' + yyyy;
}

function formatCommentHtml_(text) {
  var s = String(text === null || text === undefined ? '' : text).trim();
  if (!s) return '<p>Đang cập nhật.</p>';
  return s.split(/\r?\n+/).map(function (line) {
    return '<p>' + xn_esc_(line.trim()) + '</p>';
  }).join('');
}

function generatePdfForRow_(sheet, headerMap, rowNum, rowValues, cfg, colLinkPdf) {
  var doiTuong = cfg.doiTuong;
  var fields = buildFieldDict_(rowValues, headerMap, doiTuong);
  var baseName = buildPdfFileName_(fields, cfg);

  var bgUri = getImageDataUri_(CONFIG2.BG_IMAGE_FILE_ID, 'bg');
  var stampUri = getImageDataUri_(CONFIG2.STAMP_FILE_ID, 'stamp');

  var html = buildReportHtml_(fields, doiTuong, bgUri, stampUri);
  var pdfBlob = renderHtmlToPdfBlob_(html, baseName + '.pdf');

  var folder = DriveApp.getFolderById(CONFIG2.PDF_FOLDER_ID);
  var pdfFile = folder.createFile(pdfBlob);
  pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  sheet.getRange(rowNum, colLinkPdf).setValue(pdfFile.getUrl());
}

function buildReportHtml_(fields, doiTuong, bgUri, stampUri) {
  var isMGL = (doiTuong === 'mau_giao_lon');
  var subTitle = isMGL
    ? 'Dành cho học sinh Mẫu giáo lớn (2021) - Thi học bổng / Đánh giá năng lực vào Lớp 1'
    : 'Dành cho học sinh Lớp 1 - Lớp 4 - Thi học bổng / Đánh giá năng lực';

  var sections = [];
  if (isMGL) {
    sections.push({ num: '1', title: 'TƯ DUY TOÁN', score: formatScore10ToPercent_(fields.TOAN_DIEM), body: fields.TOAN_NHANXET });
    sections.push({ num: '2', title: 'MÔN TIẾNG VIỆT', score: formatScore10ToPercent_(fields.TV_DIEM), body: fields.TV_NHANXET });
    sections.push({ num: '3', title: 'MÔN TIẾNG ANH', score: formatScore10ToPercent_(fields.TA_DIEM), body: fields.TA_NHANXET });
    if (String(fields.NX_GIAOTIEP || '').trim()) sections.push({ num: '', title: 'KĨ NĂNG GIAO TIẾP', score: '', body: fields.NX_GIAOTIEP });
    if (String(fields.NX_VANDONG || '').trim())  sections.push({ num: '', title: 'VẬN ĐỘNG', score: '', body: fields.NX_VANDONG });
    if (String(fields.NX_HOPTAC || '').trim())   sections.push({ num: '', title: 'KỸ NĂNG HỢP TÁC', score: '', body: fields.NX_HOPTAC });
  } else {
    sections.push({ num: '1', title: 'MÔN TOÁN', score: formatPercent_(fields.TOAN_TYLE), body: fields.TOAN_NHANXET });
    sections.push({ num: '2', title: 'MÔN TIẾNG VIỆT', score: formatPercent_(fields.TV_TYLE), body: fields.TV_NHANXET });
    sections.push({ num: '3', title: 'MÔN TIẾNG ANH', score: formatPercent_(fields.TA_TYLE), body: fields.TA_NHANXET });
    if (String(fields.NX_GIAOTIEP || '').trim()) sections.push({ num: '', title: 'KĨ NĂNG GIAO TIẾP', score: '', body: fields.NX_GIAOTIEP });
  }

  var sectionsHtml = sections.map(function (sec) {
    var badge = sec.num ? '<span class="sec-num">' + sec.num + '</span>' : '<span class="sec-dot"></span>';
    var scoreHtml = sec.score ? ': <span class="sec-score">' + xn_esc_(sec.score) + '</span>' : '';
    return (
      '<div class="sec-card">' +
        '<div class="sec-header">' + badge + '<span class="sec-title">' + xn_esc_(sec.title) + scoreHtml + '</span></div>' +
        '<div class="sec-body">' + formatCommentHtml_(sec.body) + '</div>' +
      '</div>'
    );
  }).join('');

  var diemTbHtml = (!isMGL && String(fields.DIEM_TB || '').trim() !== '')
    ? '<div class="avg-banner">% ĐIỂM TRUNG BÌNH MÔN: <span>' + xn_esc_(formatPercent_(fields.DIEM_TB)) + '</span></div>'
    : '';

  var ketQua = String(fields.KET_QUA || '').trim();
  var hocBong = formatHocBong_(fields.MUC_HOC_BONG);
  var isDat = ketQua.toUpperCase().indexOf('ĐẠT') === 0 || ketQua.toUpperCase() === 'DAT';
  var congratsText = isDat
    ? 'Chúc mừng con đã hoàn thành bài đánh giá của Trường Tiểu học Tân Thời Đại một cách xuất sắc. Thầy cô và nhà trường mong chờ đón con trở thành thành viên dưới mái trường Tân Thời Đại!'
    : 'Cảm ơn con đã tham gia bài đánh giá của Trường Tiểu học Tân Thời Đại. Nhà trường chúc con luôn chăm ngoan, tự tin và tiến bộ mỗi ngày!';

  var hocBongHtml = hocBong
    ? '<div class="hb-line">MỨC HỌC BỔNG: <strong>' + xn_esc_(hocBong) + '</strong></div>'
    : '';

  return (
    '<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8">' +
    '<link href="https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,600;0,700;0,800;1,400&display=swap" rel="stylesheet">' +
    '<style>' +
      '@page { size: A4 portrait; margin: 0; }' +
      '* { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }' +
      'html, body { margin: 0; padding: 0; width: 210mm; font-family: "Open Sans", Arial, sans-serif; color: #1a202c; font-size: 10pt; line-height: 1.5; }' +

      '.page-bg { position: fixed; top: 0; left: 0; width: 210mm; height: 297mm; z-index: -1; }' +
      '.page-bg img { width: 210mm; height: 297mm; object-fit: cover; display: block; }' +

      '.layout-table { width: 100%; border-collapse: collapse; }' +
      '.header-spacer { height: 38mm; }' +
      '.footer-spacer { height: 28mm; }' +
      '.content-cell { padding: 0 15mm; vertical-align: top; }' +

      '.doc-title { text-align: center; color: #1D2088; font-size: 16pt; font-weight: 800; letter-spacing: 0.3px; margin: 0 0 3px 0; text-transform: uppercase; }' +
      '.doc-subtitle { text-align: center; color: #E60012; font-size: 9.5pt; font-weight: 700; margin: 0 0 10px 0; }' +

      '.info-box { background: rgba(240, 244, 255, 0.85); border: 1.5px solid #1D2088; border-radius: 8px; padding: 8px 12px; margin-bottom: 10px; }' +
      '.info-table { width: 100%; border-collapse: collapse; }' +
      '.info-table td { padding: 3px 6px; font-size: 9.5pt; vertical-align: top; }' +
      '.info-label { color: #1D2088; font-weight: 700; white-space: nowrap; }' +
      '.info-val { color: #111827; font-weight: 600; }' +

      '.avg-banner { background: #1D2088; color: #ffffff; text-align: center; font-weight: 700; font-size: 10.5pt; padding: 6px 12px; border-radius: 6px; margin-bottom: 10px; }' +
      '.avg-banner span { color: #FFD900; font-size: 12pt; font-weight: 800; margin-left: 4px; }' +

      '.sec-card { margin-bottom: 9px; break-inside: avoid; page-break-inside: avoid; }' +
      '.sec-header { display: flex; align-items: center; gap: 7px; margin-bottom: 4px; border-bottom: 1.5px solid #dbe4ff; padding-bottom: 3px; }' +
      '.sec-num { display: inline-flex; align-items: center; justify-content: center; width: 20px; height: 20px; border-radius: 50%; background: #1D2088; color: #ffffff; font-weight: 800; font-size: 9.5pt; flex-shrink: 0; }' +
      '.sec-dot { display: inline-block; width: 10px; height: 10px; border-radius: 50%; background: #E60012; margin: 0 5px; flex-shrink: 0; }' +
      '.sec-title { color: #1D2088; font-weight: 800; font-size: 10.5pt; text-transform: uppercase; }' +
      '.sec-score { color: #E60012; font-weight: 800; }' +
      '.sec-body { text-align: justify; padding-left: 2px; }' +
      '.sec-body p { margin: 0 0 4px 0; }' +

      '.ending-block { margin-top: 12px; break-inside: avoid; page-break-inside: avoid; }' +
      '.result-box { background: rgba(255, 255, 255, 0.92); border: 2px solid #1D2088; border-radius: 10px; padding: 10px 14px; text-align: center; margin-bottom: 10px; }' +
      '.result-label { color: #1D2088; font-size: 10pt; font-weight: 800; letter-spacing: 1px; margin-bottom: 2px; }' +
      '.result-value { color: #E60012; font-size: 16pt; font-weight: 800; text-transform: uppercase; }' +
      '.hb-line { margin-top: 4px; font-size: 10.5pt; color: #1D2088; }' +
      '.congrats { text-align: center; font-style: italic; font-size: 9.5pt; color: #1D2088; margin: 0 0 12px 0; padding: 0 8mm; }' +

      /* Cụm ngày ký + Con dấu chữ ký (kéo sát lên dòng ngày tháng) */
      '.sign-wrap { display: flex; justify-content: flex-end; padding-right: 4mm; }' +
      '.sign-box { text-align: center; width: 68mm; }' +
      '.sign-date { font-style: italic; font-size: 9.5pt; color: #1a202c; margin-bottom: 0; position: relative; z-index: 2; }' +
      '.sign-img { width: 58mm; height: auto; display: block; margin: -12mm auto 0 auto; position: relative; z-index: 1; }' +
    '</style></head><body>' +
      '<div class="page-bg"><img src="' + bgUri + '" alt=""></div>' +
      '<table class="layout-table">' +
        '<thead><tr><td><div class="header-spacer"></div></td></tr></thead>' +
        '<tfoot><tr><td><div class="footer-spacer"></div></td></tr></tfoot>' +
        '<tbody><tr><td class="content-cell">' +
          '<h1 class="doc-title">PHIẾU ĐÁNH GIÁ NĂNG LỰC ĐẦU VÀO</h1>' +
          '<div class="doc-subtitle">' + xn_esc_(subTitle) + '</div>' +

          '<div class="info-box"><table class="info-table">' +
            '<tr>' +
              '<td colspan="2"><span class="info-label">HỌ VÀ TÊN:</span> <span class="info-val">' + xn_esc_(fields.HO_TEN) + '</span></td>' +
            '</tr>' +
            '<tr>' +
              '<td width="55%"><span class="info-label">NĂM SINH:</span> <span class="info-val">' + xn_esc_(fields.NAM_SINH) + '</span></td>' +
              '<td width="45%"><span class="info-label">KHỐI LỚP:</span> <span class="info-val">' + xn_esc_(fields.KHOI_LOP) + '</span></td>' +
            '</tr>' +
            '<tr>' +
              '<td><span class="info-label">CƠ SỞ TRƯỜNG:</span> <span class="info-val">' + xn_esc_(fields.CO_SO || '—') + '</span></td>' +
              '<td><span class="info-label">NGÀY THI:</span> <span class="info-val">' + xn_esc_(fields.NGAY_THI) + '</span></td>' +
            '</tr>' +
          '</table></div>' +

          diemTbHtml +
          sectionsHtml +

          '<div class="ending-block">' +
            '<div class="result-box">' +
              '<div class="result-label">KẾT QUẢ</div>' +
              '<div class="result-value">' + xn_esc_(ketQua || 'ĐANG CẬP NHẬT') + '</div>' +
              hocBongHtml +
            '</div>' +
            '<p class="congrats">' + xn_esc_(congratsText) + '</p>' +
            '<div class="sign-wrap"><div class="sign-box">' +
              '<div class="sign-date">' + xn_esc_(formatNgayKyDai_(new Date())) + '</div>' +
              '<img class="sign-img" src="' + stampUri + '" alt="Ban Giám Hiệu">' +
            '</div></div>' +
          '</div>' +
        '</td></tr></tbody>' +
      '</table>' +
    '</body></html>'
  );
}

// Gọi Chromium Engine (Gotenberg hoặc PDFShift) để xuất PDF Blob
function renderHtmlToPdfBlob_(html, fileName) {
  if (CONFIG2.PDF_ENGINE === 'PDFSHIFT') {
    var apiKey = PropertiesService.getScriptProperties().getProperty('PDFSHIFT_API_KEY');
    if (!apiKey) throw new Error('Thiếu PDFSHIFT_API_KEY trong Script Properties');
    var res = UrlFetchApp.fetch('https://api.pdfshift.io/v3/convert/pdf', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Basic ' + Utilities.base64Encode('api:' + apiKey) },
      payload: JSON.stringify({
        source: html,
        format: 'A4',
        margin: '0',
        use_print: true,
        sandbox: false
      }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) throw new Error('PDFShift lỗi ' + res.getResponseCode() + ': ' + res.getContentText());
    return res.getBlob().setName(fileName);
  }

  var indexBlob = Utilities.newBlob(html, 'text/html', 'index.html');
  var formData = {
    files: indexBlob,
    paperWidth: '8.27',
    paperHeight: '11.69',
    marginTop: '0',
    marginBottom: '0',
    marginLeft: '0',
    marginRight: '0',
    printBackground: 'true',
    preferCssPageSize: 'true'
  };
  var resp = UrlFetchApp.fetch(CONFIG2.GOTENBERG_URL, {
    method: 'post',
    payload: formData,
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() >= 300) {
    throw new Error('Gotenberg lỗi ' + resp.getResponseCode() + ': ' + resp.getContentText());
  }
  return resp.getBlob().setName(fileName);
}

// ============================= GỬI EMAIL =============================

function sendEmailForRow_(sheet, headerMap, rowNum, rowValues, cfg, colTrangThaiEmail, colThoiGianGui, pdfUrl) {
  var colEmail = pdf_findCol_(headerMap, ['Email']);
  var parentEmail = colEmail ? String(rowValues[colEmail - 1] || '').trim() : '';
  if (!parentEmail) {
    Logger.log('Dòng ' + rowNum + ' sheet "' + cfg.name + '": thiếu email phụ huynh.');
    if (colTrangThaiEmail) sheet.getRange(rowNum, colTrangThaiEmail).setValue(CONFIG2.EMAIL_ERROR_VALUE);
    return;
  }

  var fields = buildFieldDict_(rowValues, headerMap, cfg.doiTuong);
  var colParent = pdf_findCol_(headerMap, ['Tên phụ huynh']);
  var parentName = colParent ? String(rowValues[colParent - 1] || '').trim() : '';

  var pdfFileId = extractFileIdFromUrl_(pdfUrl);
  var pdfBlob = null;
  try {
    if (pdfFileId) pdfBlob = DriveApp.getFileById(pdfFileId).getBlob();
  } catch (e) {
    pdfBlob = null;
  }

  var subject = 'Phiếu đánh giá năng lực đầu vào – ' + fields.HO_TEN + ' (SBD ' + fields.SBD + ')';
  var html = pdf_buildEmailHtml_(fields, parentName, pdfUrl);

  var ok = sendEmailViaSendGrid_({
    to: parentEmail,
    cc: CONFIG2.EMAIL_CC,
    from: CONFIG2.EMAIL_FROM,
    fromName: CONFIG2.SCHOOL_NAME,
    subject: subject,
    html: html,
    attachment: pdfBlob,
    attachmentName: (fields.SBD || 'phieu') + '_' + fields.HO_TEN + '.pdf'
  });

  if (ok) {
    if (colTrangThaiEmail) sheet.getRange(rowNum, colTrangThaiEmail).setValue(CONFIG2.EMAIL_SENT_VALUE);
    if (colThoiGianGui) sheet.getRange(rowNum, colThoiGianGui).setValue(new Date());
  } else {
    if (colTrangThaiEmail) sheet.getRange(rowNum, colTrangThaiEmail).setValue(CONFIG2.EMAIL_ERROR_VALUE);
  }
}

function extractFileIdFromUrl_(url) {
  var m = String(url).match(/[-\w]{25,}/);
  return m ? m[0] : null;
}

function pdf_buildEmailHtml_(fields, parentName, pdfUrl) {
  var greet = parentName ? ('Quý phụ huynh ' + parentName) : 'Quý phụ huynh';
  var ketQua = String(fields.KET_QUA || '').trim();
  var ketQuaUpper = ketQua.toUpperCase();
  var isDat = ketQuaUpper.indexOf('ĐẠT') === 0 || ketQuaUpper === 'DAT';

  var congratsBlock = isDat
    ? '<p style="margin:0 0 24px 0;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">' +
      'Chúc mừng con <strong>' + xn_esc_(fields.HO_TEN) + '</strong> đã hoàn thành tốt bài đánh giá! ' +
      'Nhà trường rất mong chờ được chào đón con trở thành học sinh Trường Tiểu học Tân Thời Đại.</span></p>'
    : '';

  // Box cảm ơn & link ảnh sự kiện (tự ẩn nếu cả 2 link trong CONFIG2 đều trống)
  var album1 = String(CONFIG2.EVENT_ALBUM_1_URL || '').trim();
  var album2 = String(CONFIG2.EVENT_ALBUM_2_URL || '').trim();
  var albumItemsHtml = '';
  if (album1) {
    albumItemsHtml +=
      '<p style="margin:0 0 8px 0;"><span style="font-size:13pt;font-family:arial,helvetica,sans-serif;">' +
      '• <strong>Album 1:</strong> <a href="' + xn_esc_(album1) + '" target="_blank" rel="noopener" style="color:#15295A;font-weight:bold;text-decoration:underline;">Xem và tải ảnh tại đây</a>' +
      '</span></p>';
  }
  if (album2) {
    albumItemsHtml +=
      '<p style="margin:0;"><span style="font-size:13pt;font-family:arial,helvetica,sans-serif;">' +
      '• <strong>Album 2 (chụp bởi thiết bị chụp in ảnh lấy ngay):</strong> <a href="' + xn_esc_(album2) + '" target="_blank" rel="noopener" style="color:#15295A;font-weight:bold;text-decoration:underline;">Xem và tải ảnh tại đây</a>' +
      '</span></p>';
  }

  var eventPhotoBox = albumItemsHtml
    ? '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color:#f0f4ff;border:1px solid #c7d6f5;border-left:4px solid #15295A;border-radius:6px;margin:0 0 24px 0;border-collapse:separate;"><tbody><tr><td style="padding:18px 20px;color:#1a202c;line-height:1.6;">' +
      '<p style="margin:0 0 10px 0;"><span style="font-size:13.5pt;font-family:arial,helvetica,sans-serif;font-weight:bold;color:#15295A;">Khoảnh khắc Open Day &amp; Ngày hội thi học bổng</span></p>' +
      '<p style="margin:0 0 12px 0;text-align:justify;"><span style="font-size:13pt;font-family:arial,helvetica,sans-serif;">Trường Tiểu học Tân Thời Đại xin gửi lời cảm ơn Quý phụ huynh và các con đã tới tham dự sự kiện <strong>Open Day và Ngày hội thi học bổng</strong>. Dưới đây là link ảnh chụp sự kiện, Quý phụ huynh có thể mở trên trình duyệt máy tính/điện thoại, chọn ảnh của gia đình mình và tải về:</span></p>' +
      albumItemsHtml +
      '</td></tr></tbody></table>'
    : '';

  var rows = [
    ['Tên học sinh', fields.HO_TEN],
    ['Năm sinh', fields.NAM_SINH],
    ['Khối lớp', fields.KHOI_LOP],
    ['Cơ sở/Trường', fields.CO_SO],
    ['Ngày thi', fields.NGAY_THI],
    ['Kết quả chung cuộc', fields.KET_QUA]
  ].filter(function (r) { return String(r[1] || '').trim() !== ''; });

  var rowsHtml = rows.map(function (r, i) {
    var isLast = i === rows.length - 1;
    var valueColor = isLast ? '#2f855a' : '#1a202c';
    var borderStyle = isLast ? '' : 'border-bottom:1px solid #e2e8f0;';
    return '<tr>' +
      '<td width="35%" style="padding:14px 16px;font-weight:bold;color:#4a5568;' + borderStyle + '">' +
      '<span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">' + xn_esc_(r[0]) + ':</span></td>' +
      '<td width="65%" style="padding:14px 16px;color:' + valueColor + ';font-weight:' + (isLast ? 'bold' : 'normal') + ';' + borderStyle + '">' +
      '<span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">' + xn_esc_(r[1]) + '</span></td>' +
      '</tr>';
  }).join('');

  return (
    '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color:#f4f6f9;padding:40px 0;">' +
    '<tbody><tr><td align="center">' +
    '<table width="600" border="0" cellspacing="0" cellpadding="0" style="background-color:#ffffff;border-collapse:collapse;border-radius:8px;overflow:hidden;box-shadow:0 4px 12px rgba(0,0,0,0.05);border:1px solid #e1e8ed;">' +
    '<tbody>' +
    '<tr><td align="center" style="background-color:#15295A;padding:35px 40px;">' +
    '<span style="font-size:16pt;font-family:arial,helvetica,sans-serif;font-weight:bold;color:#ffffff;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</span></td></tr>' +
    '<tr><td style="padding:40px 40px 20px 40px;font-size:15px;color:#2d3748;line-height:1.6;">' +
    '<p style="margin:0 0 16px 0;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">Kính gửi ' + xn_esc_(greet) + ',</span></p>' +
    '<p style="margin:0 0 24px 0;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">Trường Tiểu học Tân Thời Đại xin gửi phiếu đánh giá năng lực đầu vào của con như sau:</span></p>' +
    '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;margin-bottom:24px;border-collapse:separate;"><tbody>' +
    rowsHtml +
    '</tbody></table>' +
    '<p style="margin:0 0 16px 0;text-align:justify;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">Quý phụ huynh có thể xem chi tiết kết quả đánh giá đầu vào của con tại tờ phiếu đính kèm, hoặc bấm vào nút bên dưới.</span></p>' +
    '<table border="0" cellspacing="0" cellpadding="0" align="center" style="margin:8px auto 24px auto;"><tr>' +
    '<td align="center" style="background-color:#D0102A;border-radius:6px;"><a href="' + xn_esc_(pdfUrl) + '" target="_blank" style="display:inline-block;padding:14px 32px;font-family:arial,helvetica,sans-serif;font-size:14pt;font-weight:bold;color:#ffffff;text-decoration:none;">Xem phiếu đánh giá</a></td>' +
    '</tr></table>' +
    congratsBlock +
    eventPhotoBox +
    '<p style="margin:0 0 24px 0;text-align:justify;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">Trường hợp cần thêm thông tin, Quý phụ huynh vui lòng liên hệ hotline <strong>036.467.5599</strong>.</span></p>' +
    '<p style="margin:0;"><span style="font-size:14pt;font-family:arial,helvetica,sans-serif;">Trân trọng!</span></p>' +
    '</td></tr>' +
    '<tr><td style="background-color:#15295A;padding:35px 40px;color:#ffffff;">' +
    '<table width="100%" border="0" cellspacing="0" cellpadding="0"><tbody>' +
    '<tr><td style="font-weight:bold;padding-bottom:12px;border-bottom:1px solid #27407a;color:#ffffff;text-transform:uppercase;letter-spacing:0.5px;text-align:center;">' +
    '<span style="font-family:arial,helvetica,sans-serif;font-size:12pt;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</span></td></tr>' +
    '<tr><td style="padding-top:12px;color:#cbd5e0;line-height:1.6;text-align:center;"><span style="font-family:arial,helvetica,sans-serif;font-size:12pt;">' +
    '<span style="display:block;margin-bottom:4px;"><strong>Địa chỉ:</strong> Khu B, KĐT Geleximco Lê Trọng Tấn, xã An Khánh, Hà Nội</span>' +
    '<span style="display:block;margin-bottom:4px;"><strong>Hotline:</strong> <a href="tel:0364675599" style="color:#ffffff;text-decoration:none;">036.467.5599</a></span>' +
    '<span style="display:block;margin-bottom:4px;"><strong>Website:</strong> <a href="https://tanthoidai.edu.vn" target="_blank" style="color:#ffffff;text-decoration:none;" rel="noopener">tanthoidai.edu.vn</a></span>' +
    '<span style="display:block;"><strong>Email:</strong> <a href="mailto:lienhe@tanthoidai.edu.vn" style="color:#ffffff;text-decoration:none;">lienhe@tanthoidai.edu.vn</a></span>' +
    '</span></td></tr>' +
    '</tbody></table></td></tr>' +
    '</tbody></table></td></tr></tbody></table>'
  );
}

function sendEmailViaSendGrid_(opts) {
  var apiKey;
  try {
    apiKey = xn_layApiKey_();
  } catch (e) {
    Logger.log('Thiếu SENDGRID_API_KEY trong Script Properties: ' + e);
    return false;
  }

  var personalization = { to: [{ email: opts.to }] };
  if (opts.cc) personalization.cc = [{ email: opts.cc }];

  var payload = {
    personalizations: [personalization],
    from: { email: opts.from, name: opts.fromName || opts.from },
    subject: opts.subject,
    content: [{ type: 'text/html', value: opts.html }]
  };

  if (opts.attachment) {
    payload.attachments = [{
      content: Utilities.base64Encode(opts.attachment.getBytes()),
      filename: opts.attachmentName || 'phieu.pdf',
      type: 'application/pdf',
      disposition: 'attachment'
    }];
  }

  var response = UrlFetchApp.fetch('https://api.sendgrid.com/v3/mail/send', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = response.getResponseCode();
  if (code >= 200 && code < 300) return true;
  Logger.log('SendGrid error ' + code + ': ' + response.getContentText());
  return false;
}

// Chuẩn hoá Mức học bổng (0.4 -> "40%", 40 -> "40%", "40%" -> "40%", text giữ nguyên)
function formatHocBong_(v) {
  if (v === null || v === undefined) return '';
  var s = String(v).trim();
  if (!s) return '';

  var num = (typeof v === 'number') ? v : (/^\d+(\.\d+)?$/.test(s) ? parseFloat(s) : NaN);
  if (!isNaN(num)) {
    if (num <= 0) return '';
    if (num <= 1) return (Math.round(num * 10000) / 100) + '%';
    if (num <= 100) return (Math.round(num * 100) / 100) + '%';
    return s;
  }
  return s;
}

// ============================= HÀM TEST THỦ CÔNG =============================

function TEST_runGeneratePdf() {
  scanAndGeneratePdfs();
}

function TEST_runSendEmail() {
  scanAndSendEmails();
}