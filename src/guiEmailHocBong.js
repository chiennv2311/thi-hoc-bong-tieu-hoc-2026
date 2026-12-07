/**
 * GỬI EMAIL THÔNG BÁO MỨC HỌC BỔNG – TIỂU HỌC TÂN THỜI ĐẠI
 * ---------------------------------------------------------------------------
 * NHIỆM VỤ: thông báo mức học bổng + chúc mừng học sinh đã đạt, sau khi điểm &
 * mức học bổng đã được nhà trường chốt trên các sheet khối.
 *
 * QUY TRÌNH (4 cột trên mỗi sheet khối — cột nào chưa có script tự thêm vào cuối bảng):
 *   0) "Link PDF thông báo học bổng"    → script sinh phiếu PDF (ảnh nền A4 + con dấu & chữ ký
 *                                          BGH dùng chung với phiếu kết quả thi) rồi điền link.
 *   1) "Nội dung email học bổng"        → script sinh sẵn nội dung TEXT THUẦN,
 *                                          người phụ trách đọc/sửa trực tiếp tại ô này.
 *   2) "Gửi email học bổng"             → cổng kiểm duyệt của người (dropdown 3 giá trị
 *                                          có sẵn trên sheet: "Không gửi" / "Cho phép gửi" / "Đã gửi").
 *                                          CHỈ dòng = "Cho phép gửi" mới được gửi.
 *                                          Gửi xong script tự chuyển thành "Đã gửi".
 *   3) "Thời gian gửi email học bổng"   → script ghi mốc thời gian gửi thành công.
 *
 * KHÔNG XUNG ĐỘT VỚI CÁC FILE KHÁC TRONG CÙNG PROJECT:
 *   - Mọi hằng số / hàm trong file này đều mang tiền tố "HB_" / "hb".
 *     (file khác đang dùng: CONFIG + syncHocBong..., XN_CONFIG + xn_...,
 *      TBL_CONFIG + tbl..., CONFIG2 + pdf_... , GRADING_CONFIG + onOpen)
 *   - KHÔNG khai báo onOpen() ở đây (project đã có onOpen trong AutoGrading_TieuHoc.js).
 *     Menu được gắn qua hbThemMenuHocBong_(ui) do onOpen đó gọi.
 *   - Dùng 3 cột trạng thái RIÊNG, không đụng vào "Trạng thái email"/"Thời gian gửi"
 *     (của automation phiếu PDF) hay "Trạng thái nhắc lịch" (của automation nhắc lịch thi).
 *
 * TRƯỚC KHI CHẠY: Script Properties đã có SENDGRID_API_KEY (dùng chung cả project).
 *
 * KỲ THI / NĂM SAU: chỉ sửa khối HB_CONFIG bên dưới, không phải sửa phần code còn lại.
 */

// ====================== HB_CONFIG ======================
const HB_CONFIG = {
  SPREADSHEET_ID: '12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw',
  HEADER_ROW: 1,

  // Danh sách sheet khối + phạm vi áp dụng học bổng của từng nhóm.
  //   apDung = 'nam_dau'      -> chỉ áp dụng học phí NĂM HỌC ĐẦU TIÊN (HS 2021)
  //   apDung = 'ca_qua_trinh' -> áp dụng học phí SUỐT QUÁ TRÌNH học tại trường (Khối 1-4)
  SHEETS: [
    { name: 'HS 2021', namHoc: '2027 – 2028', apDung: 'nam_dau' },      // mẫu giáo lớn, tuyển sinh vào lớp 1
    { name: 'Khối 1', namHoc: '2026 – 2027', apDung: 'ca_qua_trinh' },  // khối 1-4: chuyển ngang
    { name: 'Khối 2', namHoc: '2026 – 2027', apDung: 'ca_qua_trinh' },
    { name: 'Khối 3', namHoc: '2026 – 2027', apDung: 'ca_qua_trinh' },
    { name: 'Khối 4', namHoc: '2026 – 2027', apDung: 'ca_qua_trinh' }
  ],

  // 3 cột mới (tra theo TÊN HEADER, không fix cứng vị trí cột)
  COL_NOI_DUNG: 'Nội dung email học bổng',
  COL_LINK_PDF: 'Link PDF thông báo học bổng',
  COL_TRANG_THAI: 'Gửi email học bổng',
  COL_THOI_GIAN: 'Thời gian gửi email học bổng',

  // Đúng 3 giá trị đã có trong data validation của cột "Gửi email học bổng".
  // KHÔNG ghi giá trị ngoài danh sách này vào cột đó (validation strict sẽ chặn ghi).
  TT_KHONG_GUI: 'Không gửi',
  TT_CHO_PHEP: 'Cho phép gửi',
  TT_DA_GUI: 'Đã gửi',

  // Người gửi – SendGrid (dùng chung API key với các automation khác của project)
  FROM_EMAIL: 'admin@tanthoidai.edu.vn',
  SENDER_NAME: 'Tiểu học Tân Thời Đại',
  REPLY_TO: 'lienhe@tanthoidai.edu.vn',
  CC_EMAIL: 'chiennv2311@tanthoidai.edu.vn', // để '' nếu không muốn CC
  SENDGRID_KEY_PROP: 'SENDGRID_API_KEY',
  SENDGRID_CATEGORY: 'thong-bao-hoc-bong-tieu-hoc',

  // Email nhận bản gửi TEST (đổi 1 dòng này nếu muốn test về hộp thư khác)
  EMAIL_TEST: 'chiennv@tanthoidai.edu.vn',

  // HẠN XÁC NHẬN NHẬP HỌC & ĐÓNG PHÍ GIỮ CHỖ – mốc CỐ ĐỊNH, áp dụng cho mọi học sinh đạt học bổng.
  // Đổi kỳ sau: sửa đúng 1 dòng này (dùng cho cả nội dung email và phiếu PDF).
  HAN_XAC_NHAN: '17h00 ngày 08/12/2026',
  // Token cũ trong các ô đã sinh trước đây; khi gửi vẫn được thay bằng HAN_XAC_NHAN ở trên.
  TOKEN_HAN: '{{HAN_XAC_NHAN}}',

  // Mức phí giữ chỗ nêu trong email. Để '' thì email không nêu số tiền.
  PHI_GIU_CHO: '',

  // ----- PHIẾU PDF THÔNG BÁO HỌC BỔNG -----
  // Dùng chung ảnh nền A4, cụm con dấu + chữ ký BGH và engine render với phiếu kết quả thi
  // (khai báo trong CONFIG2 ở file guiPhieuPDF.js). Các giá trị dưới đây chỉ là PHƯƠNG ÁN DỰ PHÒNG
  // khi không đọc được CONFIG2 — xem hbCauHinhPdf_().
  PDF_FOLDER_ID: '1d8sYCKcmgkV77egsmOux8tFRAxcfyrTX',
  PDF_BG_IMAGE_FILE_ID: '1pZztTiYHmKhkv4CfdR5kur0yDw4ViR0B',
  PDF_STAMP_FILE_ID: '1XVr_Yy8lyG1Qz1DjZSCa1AVSTiSefW_T',
  MAX_PDF_PER_RUN: 30, // an toàn thời gian chạy: số phiếu PDF tối đa mỗi lượt

  HOTLINE: '036.467.5599',
  HOTLINE_TEL: '0364675599',
  WEBSITE: 'tanthoidai.edu.vn',
  DIA_CHI_TRUONG: 'Khu B, KĐT Geleximco Lê Trọng Tấn, xã An Khánh, Hà Nội',

  BLUE: '#15295A',
  RED: '#D0102A',

  MAX_PER_RUN: 50, // an toàn quota mỗi lượt quét

  // Sheet log – mỗi email gửi THÀNH CÔNG (không tính email test) được ghi 1 dòng
  LOG_SHEET_NAME: 'Log gửi mail',
  LOG_HEADERS: ['Timestamp', 'Tên người nhận', 'Email', 'Tên học sinh', 'Số báo danh', 'Nội dung gửi']
};
// ======================================================


// ====================== MENU ======================

/**
 * Gắn menu "Gửi email thông báo học bổng" lên Google Sheet.
 * Được gọi từ onOpen() trong file AutoGrading_TieuHoc.js (project chỉ được có 1 onOpen).
 */
function hbThemMenuHocBong_(ui) {
  const u = ui || SpreadsheetApp.getUi();
  u.createMenu('🎓 Gửi email thông báo học bổng')
    .addItem('1. Sinh nội dung email (chỉ các ô đang trống)', 'hbSinhNoiDungTatCa')
    .addItem('2. Sinh lại nội dung email (ghi đè ô đã có)', 'hbSinhNoiDungGhiDe')
    .addItem('2b. Cập nhật các câu chuẩn (giữ nguyên phần sửa tay khác)', 'hbCapNhatCauChuan')
    .addSeparator()
    .addItem('2c. Sinh phiếu PDF thông báo học bổng (ô chưa có link)', 'hbSinhPdfTatCa')
    .addItem('2d. Sinh THỬ 1 phiếu PDF để kiểm tra (không ghi vào sheet)', 'hbSinhThuPdf1Dong')
    .addSeparator()
    .addItem('3. Gửi TEST về ' + HB_CONFIG.EMAIL_TEST + ' (dòng đủ điều kiện đầu tiên)', 'hbGuiThuEmailHocBong')
    .addItem('4. Gửi TEST theo SBD cụ thể...', 'hbGuiThuEmailHocBongTheoSBD')
    .addSeparator()
    .addItem('5. GỬI THẬT các dòng "Cho phép gửi"', 'hbGuiEmailHocBongHangLoat')
    .addSeparator()
    .addItem('6. Bật tự động gửi (5 phút/lần)', 'hbTaoTriggerGui5Phut')
    .addItem('7. Tắt tự động gửi', 'hbXoaTriggerGui')
    .addToUi();
}


/**
 * ============================================================================
 * CHẨN ĐOÁN & CÀI MENU KHI MENU KHÔNG HIỆN TRÊN GOOGLE SHEET
 * ----------------------------------------------------------------------------
 * Menu chỉ được tạo lúc MỞ file Sheet (hàm onOpen), và hàm onOpen "thường" (simple
 * trigger) CHỈ tự chạy khi project Apps Script được GẮN TRONG chính file Sheet đó
 * (tạo từ Sheet > Tiện ích mở rộng > Apps Script).
 *
 * Nếu project này là script độc lập, hoặc gắn trong một file Sheet KHÁC, thì menu sẽ
 * không bao giờ hiện trên file Master. Khi đó chạy 1 lần hbCaiMenuChoSheet() ở dưới.
 * ============================================================================
 */

/**
 * CÁCH NHANH NHẤT khi menu chưa hiện: chọn hàm này trong trình soạn thảo rồi bấm Chạy.
 * Script gắn trong chính file Sheet nên menu sẽ xuất hiện ngay trên file đang mở
 * (không cần F5). Nếu có lỗi, lỗi được in rõ ra Nhật ký thực thi.
 */
function hbTaoMenuNgay() {
  let ui;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    const loi = 'Không lấy được giao diện Sheet (script có thể KHÔNG gắn trong file Sheet). ' +
      'Chạy hbKiemTraLienKet() để xem chi tiết. Lỗi gốc: ' + e;
    console.error(loi);
    throw new Error(loi);
  }

  // Menu chấm thi AI (khai báo trong AutoGrading_TieuHoc.gs) – nếu lỗi vẫn dựng tiếp menu học bổng
  let loiChamThi = '';
  try {
    if (typeof onOpen === 'function') {
      onOpen();
      console.log('Đã dựng xong toàn bộ menu qua onOpen().');
      hbThongBao_('Đã tạo menu. Nếu chưa thấy, mở lại (F5) file Sheet.');
      return;
    }
    loiChamThi = 'Không tìm thấy hàm onOpen() trong project.';
  } catch (e) {
    loiChamThi = String(e);
    console.error('Lỗi khi chạy onOpen(): ' + e);
  }

  hbThemMenuHocBong_(ui);
  console.log('Đã tạo menu học bổng. ' + (loiChamThi ? 'Lưu ý menu chấm thi AI lỗi: ' + loiChamThi : ''));
  hbThongBao_('Đã tạo menu học bổng. Nếu chưa thấy, mở lại (F5) file Sheet.');
}

/** CHẠY TRƯỚC: xem script có gắn trong file Sheet nào không + đang có trigger gì */
function hbKiemTraLienKet() {
  let ten = '(không có – đây là script ĐỘC LẬP, onOpen thường sẽ KHÔNG tự chạy)';
  let id = '';
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) { ten = ss.getName(); id = ss.getId(); }
  } catch (e) { /* script độc lập */ }

  const dung = (id && id === HB_CONFIG.SPREADSHEET_ID);
  console.log('File Sheet mà script đang GẮN VÀO: ' + ten + (id ? ' (' + id + ')' : ''));
  console.log('File Sheet cần hiện menu (HB_CONFIG.SPREADSHEET_ID): ' + HB_CONFIG.SPREADSHEET_ID);
  console.log(dung
    ? '=> Khớp. Chỉ cần mở lại (F5) file Sheet là menu hiện.'
    : '=> KHÔNG khớp. Hãy chạy 1 lần hàm hbCaiMenuChoSheet() rồi F5 lại file Sheet.');

  const tr = ScriptApp.getProjectTriggers()
    .map(function (t) { return t.getHandlerFunction() + ' / ' + t.getEventType(); });
  console.log('Trigger hiện có: ' + (tr.length ? tr.join(' | ') : '(chưa có)'));
  return dung;
}

/**
 * CHẠY 1 LẦN từ trình soạn thảo Apps Script.
 * Tạo trigger "Khi mở tài liệu" gắn thẳng vào file Sheet theo ID → menu sẽ hiện kể cả
 * khi project này không gắn trong file Sheet đó. Sau khi chạy: mở lại (F5) file Sheet.
 */
function hbCaiMenuChoSheet() {
  const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
  hbXoaMenuTrigger_();
  ScriptApp.newTrigger('hbOnOpenCaiDat').forSpreadsheet(ss).onOpen().create();

  const msg = 'Đã cài trigger mở file cho "' + ss.getName() + '". Mở lại (F5) file Sheet để thấy menu.';
  console.log(msg);
  hbThongBao_(msg);
}

/** Gỡ trigger menu (dùng khi menu bị hiện trùng 2 lần) */
function hbXoaMenuTrigger() {
  hbXoaMenuTrigger_();
  const msg = 'Đã gỡ trigger tạo menu. F5 lại file Sheet để cập nhật.';
  console.log(msg);
  hbThongBao_(msg);
}

function hbXoaMenuTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'hbOnOpenCaiDat') ScriptApp.deleteTrigger(t);
  });
}

/** Handler của trigger "khi mở tài liệu" – KHÔNG gọi trực tiếp */
function hbOnOpenCaiDat(e) {
  let ui = null;
  try {
    ui = (e && e.source && e.source.getUi) ? e.source.getUi() : SpreadsheetApp.getUi();
  } catch (err) {
    ui = null;
  }
  if (!ui) return;

  // Dựng lại đầy đủ các menu của project (chấm thi AI + học bổng)
  try {
    if (typeof onOpen === 'function') { onOpen(); return; }
  } catch (err) {
    console.error('Không chạy được onOpen(): ' + err);
  }
  try { hbThemMenuHocBong_(ui); } catch (err) { console.error('Không gắn được menu học bổng: ' + err); }
}


// ====================== BƯỚC 1: SINH NỘI DUNG EMAIL (TEXT THUẦN) ======================

/** Sinh nội dung cho các dòng đủ điều kiện mà ô "Nội dung email học bổng" đang TRỐNG */
function hbSinhNoiDungTatCa() {
  hbSinhNoiDung_(false);
}

/** Sinh lại & GHI ĐÈ nội dung (bỏ qua các dòng đã "Đã gửi" để giữ nguyên bản đã gửi đi) */
function hbSinhNoiDungGhiDe() {
  hbSinhNoiDung_(true);
}

function hbSinhNoiDung_(ghiDe) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
    let tongSinh = 0;
    let tongBoQua = 0;

    HB_CONFIG.SHEETS.forEach(function (cfg) {
      const sheet = ss.getSheetByName(cfg.name);
      if (!sheet) {
        console.error('Không tìm thấy sheet: ' + cfg.name);
        return;
      }
      const kq = hbSinhNoiDungChoSheet_(sheet, cfg, ghiDe);
      tongSinh += kq.sinh;
      tongBoQua += kq.boQua;
    });

    const msg = 'Đã sinh nội dung cho ' + tongSinh + ' học sinh. Bỏ qua ' + tongBoQua +
      ' dòng (chưa đạt / chưa có mức học bổng / đã gửi).';
    console.log(msg);
    hbThongBao_(msg);
  } finally {
    lock.releaseLock();
  }
}

function hbSinhNoiDungChoSheet_(sheet, cfg, ghiDe) {
  const ctx = hbDocSheet_(sheet, cfg.name);
  if (!ctx) return { sinh: 0, boQua: 0 };

  let sinh = 0;
  let boQua = 0;

  for (let i = 0; i < ctx.data.length; i++) {
    const row = ctx.data[i];
    const rowIndex = HB_CONFIG.HEADER_ROW + 1 + i;
    const info = hbLayThongTinDong_(row, ctx, cfg);
    if (!info.tenHS && !info.email && !info.tenPH) continue; // dòng trống

    // Đã gửi rồi → không sinh lại, giữ nguyên bản đã gửi đi
    if (info.trangThai === HB_CONFIG.TT_DA_GUI) { boQua++; continue; }

    // Chỉ sinh cho học sinh ĐẠT và đã có mức học bổng
    if (!hbLaKetQuaDat_(info.ketQua)) { boQua++; continue; }
    if (!info.mucHocBong) {
      console.log(cfg.name + ' dòng ' + rowIndex + ': đạt nhưng chưa có "Mức học bổng" → bỏ qua.');
      boQua++;
      continue;
    }

    if (!ghiDe && info.noiDung) { boQua++; continue; }

    const noiDung = hbTaoNoiDungText_(info);
    sheet.getRange(rowIndex, ctx.idxNoiDung + 1).setValue(noiDung);
    sinh++;
  }

  if (sinh > 0) SpreadsheetApp.flush();
  return { sinh: sinh, boQua: boQua };
}


// ====================== BƯỚC 1b: SINH PHIẾU PDF THÔNG BÁO HỌC BỔNG ======================

/**
 * Lấy cấu hình phiếu PDF. Ưu tiên dùng CHUNG với phiếu kết quả thi (CONFIG2 trong
 * file guiPhieuPDF.js) để ảnh nền / con dấu / engine render luôn đồng bộ; nếu vì lý do
 * nào đó không đọc được CONFIG2 thì quay về các ID dự phòng trong HB_CONFIG.
 */
function hbCauHinhPdf_() {
  let c2 = null;
  try { c2 = (typeof CONFIG2 !== 'undefined') ? CONFIG2 : null; } catch (e) { c2 = null; }
  return {
    folderId: (c2 && c2.PDF_FOLDER_ID) || HB_CONFIG.PDF_FOLDER_ID,
    bgId: (c2 && c2.BG_IMAGE_FILE_ID) || HB_CONFIG.PDF_BG_IMAGE_FILE_ID,
    stampId: (c2 && c2.STAMP_FILE_ID) || HB_CONFIG.PDF_STAMP_FILE_ID
  };
}

/** Sinh phiếu PDF thông báo học bổng cho mọi dòng đủ điều kiện mà cột link PDF đang trống */
function hbSinhPdfTatCa() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
    let tongSinh = 0;
    let tongLoi = 0;

    for (let i = 0; i < HB_CONFIG.SHEETS.length; i++) {
      if (tongSinh >= HB_CONFIG.MAX_PDF_PER_RUN) break;
      const cfg = HB_CONFIG.SHEETS[i];
      const sheet = ss.getSheetByName(cfg.name);
      if (!sheet) continue;

      const ctx = hbDocSheet_(sheet, cfg.name);
      if (!ctx) continue;

      for (let r = 0; r < ctx.data.length; r++) {
        if (tongSinh >= HB_CONFIG.MAX_PDF_PER_RUN) break;

        const rowIndex = HB_CONFIG.HEADER_ROW + 1 + r;
        const info = hbLayThongTinDong_(ctx.data[r], ctx, cfg);
        if (!info.tenHS) continue;
        if (info.linkPdf) continue;                       // đã có phiếu
        if (!hbLaKetQuaDat_(info.ketQua)) continue;       // chưa đạt
        if (!info.mucHocBong) continue;                   // chưa có mức học bổng

        try {
          hbTaoPdfChoDong_(sheet, ctx, rowIndex, info);
          tongSinh++;
          SpreadsheetApp.flush();
        } catch (e) {
          console.error('Lỗi sinh PDF học bổng dòng ' + rowIndex + ' (' + cfg.name + '): ' + e);
          tongLoi++;
        }
      }
    }

    const msg = 'Đã sinh ' + tongSinh + ' phiếu PDF thông báo học bổng' +
      (tongLoi ? ', ' + tongLoi + ' dòng lỗi (xem Log).' : '.');
    console.log(msg);
    hbThongBao_(msg);
  } finally {
    lock.releaseLock();
  }
}

/**
 * SINH THỬ 1 PHIẾU PDF (chạy từ trình soạn thảo) – lấy dòng ĐỦ ĐIỀU KIỆN ĐẦU TIÊN,
 * kể cả dòng đã có link. KHÔNG ghi gì vào sheet; chỉ in URL file ra Nhật ký thực thi
 * để kiểm tra bố cục, con dấu, chữ ký trước khi sinh hàng loạt.
 */
function hbSinhThuPdf1Dong() {
  const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);

  for (let i = 0; i < HB_CONFIG.SHEETS.length; i++) {
    const cfg = HB_CONFIG.SHEETS[i];
    const sheet = ss.getSheetByName(cfg.name);
    if (!sheet) continue;
    const ctx = hbDocSheet_(sheet, cfg.name);
    if (!ctx) continue;

    for (let r = 0; r < ctx.data.length; r++) {
      const info = hbLayThongTinDong_(ctx.data[r], ctx, cfg);
      if (!info.tenHS) continue;
      if (!hbLaKetQuaDat_(info.ketQua)) continue;
      if (!info.mucHocBong) continue;

      const url = hbTaoFilePdf_(info);
      const msg = 'Đã sinh thử phiếu PDF cho ' + info.tenHS + ' (SBD ' + info.sbd + ', ' +
        cfg.name + ', học bổng ' + info.mucHocBong + '): ' + url;
      console.log(msg);
      hbThongBao_(msg);
      return url;
    }
  }

  const msg = 'Không tìm thấy dòng nào đủ điều kiện (Kết quả "Đạt" + đã có "Mức học bổng").';
  console.log(msg);
  hbThongBao_(msg);
  return '';
}

/** Render + lưu Drive + ghi link vào cột "Link PDF thông báo học bổng". Trả về URL file. */
function hbTaoPdfChoDong_(sheet, ctx, rowIndex, info) {
  const url = hbTaoFilePdf_(info);
  if (ctx.idxLinkPdf > -1) sheet.getRange(rowIndex, ctx.idxLinkPdf + 1).setValue(url);
  return url;
}

/** Render HTML -> PDF -> lưu Drive (chia sẻ ai có link cũng xem được). Trả về URL. */
function hbTaoFilePdf_(info) {
  const cauHinh = hbCauHinhPdf_();

  // Dùng lại đúng helper của phiếu kết quả thi (file guiPhieuPDF.js) để PDF đồng bộ 100%
  const bgUri = getImageDataUri_(cauHinh.bgId, 'bg');
  const stampUri = getImageDataUri_(cauHinh.stampId, 'stamp');

  const html = hbTaoHtmlPhieuHocBong_(info, bgUri, stampUri);
  const tenFile = hbTenFilePdf_(info);
  const blob = renderHtmlToPdfBlob_(html, tenFile);

  const folder = DriveApp.getFolderById(cauHinh.folderId);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function hbTenFilePdf_(info) {
  function safe(x) { return String(x === null || x === undefined ? '' : x).replace(/[\\\/:*?"<>|]/g, '').trim(); }
  const sbd = safe(info.sbd) || 'NA';
  const ten = safe(info.tenHS).toUpperCase() || 'HocSinh';
  return sbd + '_' + ten + '_ThongBaoHocBong.pdf';
}

/**
 * HTML phiếu THÔNG BÁO HỌC BỔNG – dùng CÙNG khung trang với phiếu đánh giá năng lực
 * (ảnh nền A4, vùng chừa header/footer, cụm chữ ký + con dấu BGH), chỉ khác phần ruột.
 */
function hbTaoHtmlPhieuHocBong_(info, bgUri, stampUri) {
  const C = HB_CONFIG;
  const ngayKy = (typeof formatNgayKyDai_ === 'function')
    ? formatNgayKyDai_(new Date())
    : 'Hà Nội, ngày ' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', "dd 'tháng' MM 'năm' yyyy");

  const subTitle = info.apDung === 'ca_qua_trinh'
    ? 'Học bổng TTD Scholarship – Dành cho học sinh Lớp 1 đến Lớp 4'
    : 'Học bổng TTD Scholarship – Dành cho học sinh Mẫu giáo lớn vào Lớp 1';

  const dongTT = function (nhan, giaTri) {
    if (!String(giaTri || '').trim()) return '';
    return '<tr><td width="38%"><span class="info-label">' + hbEsc_(nhan) + ':</span></td>' +
      '<td><span class="info-val">' + hbEsc_(giaTri) + '</span></td></tr>';
  };

  const apDungText = info.apDung === 'ca_qua_trinh'
    ? 'Học bổng được áp dụng trên học phí trong suốt quá trình con theo học tại Trường Tiểu học Tân Thời Đại' +
      (info.namHoc ? ', tính từ năm học ' + info.namHoc + '.' : '.')
    : 'Học bổng được áp dụng trên học phí' + (info.namHoc ? ' năm học ' + info.namHoc : '') +
      ' khi con chính thức nhập học tại Trường Tiểu học Tân Thời Đại.';

  return (
    '<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8">' +
    '<link href="https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,600;0,700;0,800;1,400&display=swap" rel="stylesheet">' +
    '<style>' +
      '@page { size: A4 portrait; margin: 0; }' +
      '* { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }' +
      'html, body { margin: 0; padding: 0; width: 210mm; font-family: "Open Sans", Arial, sans-serif; color: #1a202c; font-size: 11pt; line-height: 1.6; }' +
      '.page-bg { position: fixed; top: 0; left: 0; width: 210mm; height: 297mm; z-index: -1; }' +
      '.page-bg img { width: 210mm; height: 297mm; object-fit: cover; display: block; }' +
      '.layout-table { width: 100%; border-collapse: collapse; }' +
      '.header-spacer { height: 38mm; }' +
      '.footer-spacer { height: 28mm; }' +
      '.content-cell { padding: 0 15mm; vertical-align: top; }' +
      '.doc-title { text-align: center; color: #1D2088; font-size: 17pt; font-weight: 800; letter-spacing: 0.3px; margin: 0 0 3px 0; text-transform: uppercase; }' +
      '.doc-subtitle { text-align: center; color: #E60012; font-size: 10pt; font-weight: 700; margin: 0 0 12px 0; }' +
      '.intro { text-align: justify; margin: 0 0 10px 0; }' +
      '.info-box { background: rgba(240, 244, 255, 0.85); border: 1.5px solid #1D2088; border-radius: 8px; padding: 8px 14px; margin-bottom: 12px; }' +
      '.info-table { width: 100%; border-collapse: collapse; }' +
      '.info-table td { padding: 4px 6px; font-size: 10.5pt; vertical-align: top; }' +
      '.info-label { color: #1D2088; font-weight: 700; white-space: nowrap; }' +
      '.info-val { color: #111827; font-weight: 600; }' +
      '.hb-box { background: rgba(255, 255, 255, 0.92); border: 2px solid #1D2088; border-radius: 10px; padding: 12px 14px; text-align: center; margin-bottom: 12px; }' +
      '.hb-label { color: #1D2088; font-size: 10.5pt; font-weight: 800; letter-spacing: 1px; margin-bottom: 2px; }' +
      '.hb-value { color: #E60012; font-size: 26pt; font-weight: 800; line-height: 1.1; }' +
      '.hb-note { color: #1a202c; font-size: 10pt; margin-top: 6px; text-align: justify; }' +
      '.deadline { background: rgba(255, 244, 229, 0.92); border-left: 4px solid #E60012; border-radius: 6px; padding: 9px 13px; margin-bottom: 12px; text-align: justify; font-size: 10.5pt; }' +
      '.deadline strong { color: #E60012; }' +
      '.congrats { text-align: center; font-style: italic; font-size: 10.5pt; color: #1D2088; margin: 0 0 14px 0; padding: 0 6mm; }' +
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
          '<h1 class="doc-title">THÔNG BÁO HỌC BỔNG</h1>' +
          '<div class="doc-subtitle">' + hbEsc_(subTitle) + '</div>' +

          '<p class="intro">Căn cứ kết quả bài đánh giá năng lực đầu vào, Trường Tiểu học Tân Thời Đại trân trọng thông báo mức học bổng dành cho học sinh:</p>' +

          '<div class="info-box"><table class="info-table">' +
            dongTT('HỌ VÀ TÊN HỌC SINH', String(info.tenHS || '').toUpperCase()) +
            dongTT('NĂM SINH', info.namSinh) +
            dongTT('KHỐI LỚP', info.khoiLabel) +
            dongTT('SỐ BÁO DANH', info.sbd) +
            dongTT('KẾT QUẢ ĐÁNH GIÁ', info.ketQua) +
          '</table></div>' +

          '<div class="hb-box">' +
            '<div class="hb-label">MỨC HỌC BỔNG ĐƯỢC NHẬN</div>' +
            '<div class="hb-value">' + hbEsc_(info.mucHocBong) + '</div>' +
            '<div class="hb-note">' + hbEsc_(apDungText) + '</div>' +
          '</div>' +

          '<div class="deadline">Để giữ suất học bổng, Quý Phụ huynh vui lòng xác nhận nhập học và hoàn thành phí giữ chỗ' +
            (C.PHI_GIU_CHO ? ' (' + hbEsc_(C.PHI_GIU_CHO) + ')' : '') +
            ' trước <strong>' + hbEsc_(C.HAN_XAC_NHAN) + '</strong>. ' + hbEsc_(hbCauQuaHan_()) + '</div>' +

          '<p class="congrats">Chúc mừng con ' + hbEsc_(info.tenHS) + ' và gia đình! Trường Tiểu học Tân Thời Đại rất mong chờ được đồng hành cùng con trên hành trình học tập phía trước.</p>' +

          '<div class="sign-wrap"><div class="sign-box">' +
            '<div class="sign-date">' + hbEsc_(ngayKy) + '</div>' +
            '<img class="sign-img" src="' + stampUri + '" alt="Ban Giám Hiệu">' +
          '</div></div>' +
        '</td></tr></tbody>' +
      '</table>' +
    '</body></html>'
  );
}


// ====================== BƯỚC 2: GỬI THẬT ======================

/**
 * Quét toàn bộ sheet khối, gửi email cho các dòng có:
 *   - "Gửi email học bổng" = "Cho phép gửi"
 *   - "Nội dung email học bổng" không trống
 *   - Email phụ huynh hợp lệ
 * Gửi xong: ghi "Đã gửi" + thời gian + 1 dòng vào sheet "Log gửi mail".
 * Lỗi: KHÔNG đổi trạng thái (lần sau tự thử lại) + ghi chú lỗi vào ô trạng thái.
 */
function hbGuiEmailHocBongHangLoat() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
    const apiKey = hbLayApiKey_();
    const logSheet = hbDamBaoSheetLog_(ss);
    let tongDaGui = 0;

    for (let i = 0; i < HB_CONFIG.SHEETS.length; i++) {
      const cfg = HB_CONFIG.SHEETS[i];
      const conLai = HB_CONFIG.MAX_PER_RUN - tongDaGui;
      if (conLai <= 0) break;

      const sheet = ss.getSheetByName(cfg.name);
      if (!sheet) {
        console.error('Không tìm thấy sheet: ' + cfg.name);
        continue;
      }
      tongDaGui += hbGuiChoMotSheet_(sheet, cfg, apiKey, conLai, null, logSheet);
    }

    const msg = 'Đã gửi ' + tongDaGui + ' email thông báo học bổng.';
    console.log(msg);
    hbThongBao_(msg);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Gửi cho 1 sheet.
 * @param {Sheet} sheet
 * @param {Object} cfg  1 phần tử của HB_CONFIG.SHEETS
 * @param {string} apiKey
 * @param {number} soLuongToiDa
 * @param {Object|null} testOpt  nếu khác null → CHẾ ĐỘ TEST: { sbd: '...' } hoặc {} (dòng đủ điều kiện đầu tiên).
 *        Chế độ test: gửi về HB_CONFIG.EMAIL_TEST, KHÔNG ghi trạng thái, KHÔNG ghi log.
 * @param {Sheet|null} logSheet
 * @return {number} số email đã gửi thành công
 */
function hbGuiChoMotSheet_(sheet, cfg, apiKey, soLuongToiDa, testOpt, logSheet) {
  const laTest = !!testOpt;
  const ctx = hbDocSheet_(sheet, cfg.name);
  if (!ctx) return 0;

  let sent = 0;

  for (let i = 0; i < ctx.data.length; i++) {
    if (sent >= soLuongToiDa) break;

    const row = ctx.data[i];
    const rowIndex = HB_CONFIG.HEADER_ROW + 1 + i;
    const info = hbLayThongTinDong_(row, ctx, cfg);
    if (!info.tenHS && !info.email && !info.tenPH) continue; // dòng trống

    if (laTest) {
      if (testOpt.sbd && String(testOpt.sbd).trim() !== info.sbd) continue;
    } else {
      // CỔNG DUYỆT: chỉ gửi dòng được đánh "Cho phép gửi"
      if (info.trangThai !== HB_CONFIG.TT_CHO_PHEP) continue;
    }

    if (!info.noiDung) {
      console.log(cfg.name + ' dòng ' + rowIndex + ': chưa có nội dung email → bỏ qua (chạy menu "Sinh nội dung email" trước).');
      if (!laTest) hbGhiChuLoi_(sheet, ctx, rowIndex, 'Chưa có nội dung email học bổng.');
      continue;
    }

    // Phiếu PDF thông báo học bổng: gửi thật thì tự sinh nếu còn thiếu; gửi test thì phải có sẵn
    if (!info.linkPdf) {
      if (laTest) {
        console.log(cfg.name + ' dòng ' + rowIndex + ': chưa có phiếu PDF học bổng → chạy menu "2c. Sinh phiếu PDF thông báo học bổng" trước khi gửi test.');
        continue;
      }
      try {
        info.linkPdf = hbTaoPdfChoDong_(sheet, ctx, rowIndex, info);
        SpreadsheetApp.flush();
      } catch (ePdf) {
        console.error('Không sinh được phiếu PDF học bổng dòng ' + rowIndex + ' (' + cfg.name + '): ' + ePdf);
        hbGhiChuLoi_(sheet, ctx, rowIndex, 'Chưa gửi được: lỗi sinh phiếu PDF học bổng — ' + ePdf);
        continue; // không gửi email thiếu phiếu PDF
      }
    }

    if (!laTest && !hbLaEmailHopLe_(info.email)) {
      console.error(cfg.name + ' dòng ' + rowIndex + ': email không hợp lệ ("' + info.email + '").');
      hbGhiChuLoi_(sheet, ctx, rowIndex, 'Email phụ huynh trống hoặc không hợp lệ: "' + info.email + '".');
      continue;
    }

    try {
      const nguoiNhan = laTest ? HB_CONFIG.EMAIL_TEST : info.email;
      const tieuDe = (laTest ? '[TEST] ' : '') + hbTaoTieuDe_(info);

      // Nội dung cũ còn token hạn thì thay bằng mốc cố định ngay lúc gửi
      const infoGui = hbThayHanXacNhan_(info);

      hbGuiQuaSendGrid_(apiKey, {
        to: nguoiNhan,
        toName: info.tenPH,
        cc: laTest ? '' : HB_CONFIG.CC_EMAIL,
        subject: tieuDe,
        text: hbThemLinkPdfVaoText_(infoGui.noiDung, infoGui.linkPdf),
        html: hbTaoNoiDungHtml_(infoGui)
      });

      if (!laTest) {
        hbGhiTrangThaiDaGui_(sheet, ctx, rowIndex);
        SpreadsheetApp.flush(); // ghi ngay để không gửi trùng nếu script bị ngắt
        if (logSheet) {
          try {
            hbGhiLog_(logSheet, info.tenPH, info.email, info.tenHS, info.sbd, tieuDe);
          } catch (eLog) {
            console.error('Gửi OK nhưng không ghi được log dòng ' + rowIndex + ' (' + cfg.name + '): ' + eLog);
          }
        }
      }
      sent++;
      if (laTest) break; // test chỉ gửi 1 email
    } catch (err) {
      console.error('Lỗi gửi dòng ' + rowIndex + ' (' + cfg.name + ', ' + info.email + '): ' + err);
      if (!laTest) hbGhiChuLoi_(sheet, ctx, rowIndex, 'Lỗi gửi: ' + err);
      // Không đổi trạng thái → lần chạy sau tự thử lại
    }
  }

  return sent;
}


// ====================== GỬI TEST ======================

/** TEST: gửi dòng ĐỦ ĐIỀU KIỆN ĐẦU TIÊN (đã có nội dung email) về HB_CONFIG.EMAIL_TEST */
function hbGuiThuEmailHocBong() {
  hbGuiThu_(null);
}

/** TEST: nhập SBD cụ thể rồi gửi đúng dòng đó về HB_CONFIG.EMAIL_TEST */
function hbGuiThuEmailHocBongTheoSBD() {
  let sbd = '';
  try {
    const res = SpreadsheetApp.getUi().prompt(
      'Gửi TEST theo SBD',
      'Nhập Số báo danh (SBD) cần gửi thử. Email sẽ gửi về ' + HB_CONFIG.EMAIL_TEST + ', KHÔNG ghi trạng thái vào sheet.',
      SpreadsheetApp.getUi().ButtonSet.OK_CANCEL
    );
    if (res.getSelectedButton() !== SpreadsheetApp.getUi().Button.OK) return;
    sbd = String(res.getResponseText() || '').trim();
  } catch (e) {
    throw new Error('Hàm này cần chạy từ menu trên Google Sheet (cần hộp thoại nhập SBD).');
  }
  if (!sbd) {
    hbThongBao_('Chưa nhập SBD.');
    return;
  }
  hbGuiThu_(sbd);
}

function hbGuiThu_(sbd) {
  const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
  const apiKey = hbLayApiKey_();
  const testOpt = sbd ? { sbd: sbd } : {};
  let sent = 0;

  for (let i = 0; i < HB_CONFIG.SHEETS.length && sent === 0; i++) {
    const cfg = HB_CONFIG.SHEETS[i];
    const sheet = ss.getSheetByName(cfg.name);
    if (!sheet) continue;
    sent += hbGuiChoMotSheet_(sheet, cfg, apiKey, 1, testOpt, null);
  }

  const msg = sent > 0
    ? 'Đã gửi email TEST tới ' + HB_CONFIG.EMAIL_TEST + (sbd ? ' (SBD ' + sbd + ').' : '.')
    : 'Không gửi được email TEST' + (sbd ? ' cho SBD ' + sbd : '') +
      '. Kiểm tra lại: dòng đó đã có "Nội dung email học bổng" chưa?';
  console.log(msg);
  hbThongBao_(msg);
}


// ====================== ĐỌC SHEET & 1 DÒNG DỮ LIỆU ======================

/**
 * Đọc header + toàn bộ vùng dữ liệu của 1 sheet khối, tra sẵn chỉ số các cột cần dùng.
 * Tự thêm 3 cột trạng thái học bổng vào cuối bảng nếu sheet chưa có.
 * @return {Object|null} { data, idx... } hoặc null nếu sheet thiếu cột bắt buộc / không có dữ liệu
 */
function hbDocSheet_(sheet, tenSheet) {
  const soCot = sheet.getLastColumn();
  const soDong = sheet.getLastRow();
  if (soDong <= HB_CONFIG.HEADER_ROW || soCot < 1) return null;

  const headers = sheet.getRange(HB_CONFIG.HEADER_ROW, 1, 1, soCot).getDisplayValues()[0];

  const idxPH = hbLayChiSoCotTheoTen_(headers, 'Tên phụ huynh');
  const idxEmail = hbLayChiSoCotTheoTen_(headers, 'Email');
  const idxHS = hbLayChiSoCotTheoTen_(headers, 'Tên Học Sinh');
  if (idxPH === -1 || idxEmail === -1 || idxHS === -1) {
    console.error('Sheet "' + tenSheet + '" thiếu cột bắt buộc (Tên phụ huynh / Email / Tên Học Sinh) → bỏ qua.');
    return null;
  }

  const idxNoiDung = hbDamBaoCot_(sheet, headers, HB_CONFIG.COL_NOI_DUNG);
  const idxLinkPdf = hbDamBaoCot_(sheet, headers, HB_CONFIG.COL_LINK_PDF);
  const idxTrangThai = hbDamBaoCot_(sheet, headers, HB_CONFIG.COL_TRANG_THAI);
  const idxThoiGian = hbDamBaoCot_(sheet, headers, HB_CONFIG.COL_THOI_GIAN);

  const soCotDoc = Math.max(soCot, headers.length);
  const data = sheet
    .getRange(HB_CONFIG.HEADER_ROW + 1, 1, soDong - HB_CONFIG.HEADER_ROW, soCotDoc)
    .getDisplayValues();

  return {
    tenSheet: tenSheet,
    data: data,
    idxPH: idxPH,
    idxEmail: idxEmail,
    idxHS: idxHS,
    idxNamSinh: hbLayChiSoCotTheoTen_(headers, 'Năm sinh'),
    idxSBD: hbLayChiSoCotTheoTen_(headers, 'SBD'),
    idxKetQua: hbLayChiSoCotTheoTen_(headers, 'Kết quả'),
    idxMucHocBong: hbLayChiSoCotTheoTen_(headers, 'Mức học bổng'),
    idxKhoi: hbLayChiSoCotKhoi_(headers),
    idxNoiDung: idxNoiDung,
    idxLinkPdf: idxLinkPdf,
    idxTrangThai: idxTrangThai,
    idxThoiGian: idxThoiGian
  };
}

/** Lấy chỉ số cột theo tên; chưa có thì thêm cột mới vào cuối bảng rồi trả về chỉ số đó */
function hbDamBaoCot_(sheet, headers, tenCot) {
  let idx = hbLayChiSoCotTheoTen_(headers, tenCot);
  if (idx !== -1) return idx;
  idx = headers.length;
  sheet.getRange(HB_CONFIG.HEADER_ROW, idx + 1).setValue(tenCot).setFontWeight('bold');
  headers.push(tenCot);
  return idx;
}

/** Gom dữ liệu 1 dòng thành object dùng cho sinh nội dung & gửi mail */
function hbLayThongTinDong_(row, ctx, cfg) {
  function lay(idx) { return idx > -1 ? String(row[idx] || '').trim() : ''; }

  return {
    tenSheet: ctx.tenSheet,
    namHoc: cfg.namHoc || '',
    apDung: cfg.apDung || 'nam_dau',
    tenPH: lay(ctx.idxPH),
    email: lay(ctx.idxEmail),
    tenHS: lay(ctx.idxHS),
    namSinh: lay(ctx.idxNamSinh),
    sbd: lay(ctx.idxSBD),
    ketQua: lay(ctx.idxKetQua),
    mucHocBong: hbChuanHoaMucHocBong_(lay(ctx.idxMucHocBong)),
    khoiLabel: hbNhanKhoiLop_(ctx.tenSheet, lay(ctx.idxKhoi)),
    noiDung: lay(ctx.idxNoiDung),
    linkPdf: lay(ctx.idxLinkPdf),
    trangThai: lay(ctx.idxTrangThai)
  };
}


// ====================== NỘI DUNG EMAIL ======================

/** TIÊU ĐỀ */
function hbTaoTieuDe_(info) {
  const ten = info.tenHS || 'con';
  return 'Chúc mừng con ' + ten + ' đạt học bổng ' + info.mucHocBong + ' – Tiểu học Tân Thời Đại';
}

/**
 * NỘI DUNG TEXT THUẦN – đây chính là nội dung ghi vào cột "Nội dung email học bổng".
 * Người phụ trách có thể sửa trực tiếp trên sheet; khi gửi, script lấy đúng text ở ô đó
 * làm phần thân email (bản text) và dựng bản HTML thương hiệu từ chính text này.
 */
function hbTaoNoiDungText_(info) {
  const C = HB_CONFIG;
  const tenHS = info.tenHS || 'con';
  const dong = [];

  dong.push('Kính gửi Quý Phụ huynh' + (info.tenPH ? ' ' + info.tenPH : '') + ',');
  dong.push('');
  dong.push('Trường Tiểu học Tân Thời Đại xin chúc mừng con ' + tenHS +
    ' đã hoàn thành tốt bài đánh giá năng lực và chính thức đạt học bổng của chương trình TTD Scholarship.');
  dong.push('');
  dong.push('THÔNG TIN KẾT QUẢ');
  dong.push('- Học sinh: ' + tenHS);
  if (info.khoiLabel) dong.push('- Khối lớp: ' + info.khoiLabel);
  if (info.namSinh) dong.push('- Năm sinh: ' + info.namSinh);
  if (info.sbd) dong.push('- Số báo danh: ' + info.sbd);
  if (info.ketQua) dong.push('- Kết quả: ' + info.ketQua);
  dong.push('- Mức học bổng đạt được: ' + info.mucHocBong);
  dong.push('');

  dong.push(hbCauApDungHocBong_(info));
  dong.push('');

  dong.push(hbCauHanGiuCho_());
  dong.push('');

  dong.push(hbCauQuaHan_());
  dong.push('');

  dong.push('Để được hướng dẫn chi tiết về thủ tục ghi danh và hình thức đóng phí giữ chỗ, Quý Phụ huynh vui lòng liên hệ nhà trường qua Hotline/Zalo ' +
    C.HOTLINE + ' hoặc email ' + C.REPLY_TO + '.');
  dong.push('');

  dong.push('Một lần nữa, nhà trường xin chúc mừng con ' + tenHS +
    ' và gia đình. Trường Tiểu học Tân Thời Đại rất mong chờ được đồng hành cùng con trên hành trình học tập phía trước.');
  dong.push('');
  dong.push('Trân trọng,');
  dong.push('Trường Tiểu học Tân Thời Đại');
  dong.push('');
  dong.push('---');
  dong.push('TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI');
  dong.push('Địa chỉ: ' + C.DIA_CHI_TRUONG);
  dong.push('Hotline: ' + C.HOTLINE);
  dong.push('Website: ' + C.WEBSITE);
  dong.push('Email: ' + C.REPLY_TO);

  return dong.join('\n');
}

/**
 * CÂU PHẠM VI ÁP DỤNG HỌC BỔNG – khác nhau giữa 2 nhóm:
 *   - HS 2021 (apDung = 'nam_dau'): áp dụng học phí NĂM HỌC ĐẦU TIÊN.
 *   - Khối 1-4 (apDung = 'ca_qua_trinh'): áp dụng học phí SUỐT QUÁ TRÌNH học tại trường.
 * Luôn bắt đầu bằng "Mức học bổng ..." + chứa "được áp dụng trên học phí" để
 * hbCapNhatCauApDung() nhận diện và thay đúng 1 câu này trong nội dung đã sinh.
 */
function hbCauApDungHocBong_(info) {
  const mo = 'Mức học bổng ' + info.mucHocBong + ' được áp dụng trên học phí';

  if (info.apDung === 'ca_qua_trinh') {
    let cau = mo + ' trong suốt quá trình con theo học tại Trường Tiểu học Tân Thời Đại';
    if (info.namHoc) cau += ', tính từ năm học ' + info.namHoc;
    return cau + '.';
  }

  let cau = mo;
  if (info.namHoc) cau += ' năm học ' + info.namHoc;
  return cau + ' khi con chính thức nhập học tại Trường Tiểu học Tân Thời Đại.';
}

/**
 * CÂU HẠN XÁC NHẬN & ĐÓNG PHÍ GIỮ CHỖ – mốc cố định HB_CONFIG.HAN_XAC_NHAN.
 * Luôn chứa "phí giữ chỗ" + "trước <mốc>" để hbCapNhatCauChuan() nhận diện và thay đúng dòng này.
 */
function hbCauHanGiuCho_() {
  const C = HB_CONFIG;
  let cau = 'Để giữ suất học bổng cho con, Quý Phụ huynh vui lòng xác nhận nhập học và hoàn thành phí giữ chỗ';
  if (C.PHI_GIU_CHO) cau += ' (' + C.PHI_GIU_CHO + ')';
  return cau + ' trước ' + C.HAN_XAC_NHAN + '.';
}

/** CÂU HẬU QUẢ QUÁ HẠN – dùng chung cho cả email và phiếu PDF */
function hbCauQuaHan_() {
  return 'Quá thời hạn trên, nhà trường sẽ xét lại để trao cơ hội nhận học bổng cho học sinh khác.';
}

/** Dòng nội dung có phải là câu hậu quả quá hạn không? */
function hbLaDongQuaHan_(d) {
  return String(d || '').trim().indexOf('Quá thời hạn trên') === 0;
}

/** Dòng nội dung có phải là câu hạn giữ chỗ không? (chấp nhận cả các bản đã sửa tay) */
function hbLaDongHanGiuCho_(d) {
  const t = String(d || '').trim();
  if (t.indexOf('giữ chỗ') === -1) return false;
  return /chậm nhất|trong vòng|trước\s+\d{1,2}\s*h|trước ngày/i.test(t) ||
    t.indexOf(HB_CONFIG.TOKEN_HAN) !== -1;
}

/**
 * CẬP NHẬT TẠI CHỖ 3 câu chuẩn trong nội dung ĐÃ SINH:
 *   - câu phạm vi áp dụng học bổng (theo từng khối)
 *   - câu hạn xác nhận & đóng phí giữ chỗ (mốc cố định)
 *   - câu hậu quả quá hạn
 * GIỮ NGUYÊN mọi chỉnh sửa tay khác trong ô "Nội dung email học bổng".
 * Bỏ qua các dòng đã "Đã gửi".
 */
function hbCapNhatCauChuan() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.openById(HB_CONFIG.SPREADSHEET_ID);
    let suaOk = 0, khongThay = 0, daGui = 0, giuNguyen = 0;

    HB_CONFIG.SHEETS.forEach(function (cfg) {
      const sheet = ss.getSheetByName(cfg.name);
      if (!sheet) return;
      const ctx = hbDocSheet_(sheet, cfg.name);
      if (!ctx) return;

      for (let i = 0; i < ctx.data.length; i++) {
        const row = ctx.data[i];
        const rowIndex = HB_CONFIG.HEADER_ROW + 1 + i;
        const info = hbLayThongTinDong_(row, ctx, cfg);
        if (!info.noiDung) continue;
        if (info.trangThai === HB_CONFIG.TT_DA_GUI) { daGui++; continue; }

        const cauApDung = hbCauApDungHocBong_(info);
        const cauHan = hbCauHanGiuCho_();
        const cauQuaHan = hbCauQuaHan_();
        const dong = info.noiDung.split('\n');
        let doi = false;
        let thayApDung = false;
        let thayHan = false;
        let thayQuaHan = false;

        for (let k = 0; k < dong.length; k++) {
          const d = dong[k].trim();

          if (!thayApDung && d.indexOf('Mức học bổng') === 0 && d.indexOf('được áp dụng trên học phí') !== -1) {
            thayApDung = true;
            if (d !== cauApDung) { dong[k] = cauApDung; doi = true; }
            continue;
          }
          if (!thayQuaHan && hbLaDongQuaHan_(d)) {
            thayQuaHan = true;
            if (d !== cauQuaHan) { dong[k] = cauQuaHan; doi = true; }
            continue;
          }
          if (!thayHan && hbLaDongHanGiuCho_(d)) {
            thayHan = true;
            if (d !== cauHan) { dong[k] = cauHan; doi = true; }
          }
        }

        if (!thayApDung || !thayHan || !thayQuaHan) {
          const thieu = [];
          if (!thayApDung) thieu.push('câu phạm vi áp dụng');
          if (!thayHan) thieu.push('câu hạn giữ chỗ');
          if (!thayQuaHan) thieu.push('câu hậu quả quá hạn');
          console.log(cfg.name + ' dòng ' + rowIndex + ': không tìm thấy ' + thieu.join(', ') + ' → cần kiểm tra tay.');
          khongThay++;
        }
        if (!doi) { if (thayApDung && thayHan && thayQuaHan) giuNguyen++; continue; }

        sheet.getRange(rowIndex, ctx.idxNoiDung + 1).setValue(dong.join('\n'));
        suaOk++;
      }
    });

    if (suaOk > 0) SpreadsheetApp.flush();
    const msg = 'Cập nhật câu chuẩn (phạm vi áp dụng + hạn giữ chỗ + hậu quả quá hạn): đã sửa ' + suaOk + ' dòng, ' +
      giuNguyen + ' dòng vốn đã đúng, bỏ qua ' + daGui + ' dòng đã gửi, ' +
      khongThay + ' dòng thiếu câu cần sửa (xem Log để xử lý tay).';
    console.log(msg);
    hbThongBao_(msg);
  } finally {
    lock.releaseLock();
  }
}

/**
 * BẢN HTML – dựng từ chính text thuần ở cột "Nội dung email học bổng"
 * (sửa text trên sheet là email HTML đổi theo, không cần sửa code).
 * Phần chân trang "---" trong text được thay bằng footer thương hiệu.
 */
function hbTaoNoiDungHtml_(info) {
  const C = HB_CONFIG;
  const font = 'font-family: Arial, Helvetica, sans-serif; font-size: 16px; line-height: 1.6;';

  // Cắt bỏ phần chân trang dạng text (từ dòng "---" trở xuống) vì đã có footer HTML
  const than = String(info.noiDung || '').split(/\n-{3,}\s*\n/)[0];

  // Chèn nút PDF ngay TRƯỚC lời kết ("Trân trọng,") cho đúng mạch thư
  const viTriKy = than.search(/\n\s*Trân trọng/);
  const phanTren = viTriKy > -1 ? than.slice(0, viTriKy) : than;
  const phanDuoi = viTriKy > -1 ? than.slice(viTriKy) : '';

  // Nút xem phiếu PDF thông báo học bổng (ẩn nếu dòng đó chưa có link)
  const nutPdf = info.linkPdf
    ? '<table border="0" cellspacing="0" cellpadding="0" align="center" style="margin: 8px auto 24px auto;"><tr>' +
        '<td align="center" style="background-color: ' + C.RED + '; border-radius: 6px;">' +
        '<a href="' + hbEsc_(info.linkPdf) + '" target="_blank" rel="noopener" style="display: inline-block; padding: 14px 32px; font-family: Arial, Helvetica, sans-serif; font-size: 16px; font-weight: bold; color: #ffffff; text-decoration: none;">Xem thông báo học bổng (PDF)</a>' +
        '</td></tr></table>'
    : '';

  return '' +
  '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f4f6f9; padding: 32px 0;">' +
  '<tr><td align="center">' +
    '<table width="600" border="0" cellspacing="0" cellpadding="0" style="max-width: 600px; width: 100%; background-color: #ffffff; border: 1px solid #e1e8ed; border-collapse: collapse;">' +

      '<tr><td align="center" bgcolor="' + C.BLUE + '" style="background-color: ' + C.BLUE + '; padding: 28px 32px;">' +
        '<span style="font-family: Arial, Helvetica, sans-serif; font-size: 20px; font-weight: bold; color: #ffffff; letter-spacing: 1px;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</span>' +
      '</td></tr>' +

      '<tr><td style="' + font + ' padding: 32px 32px 8px 32px; color: #2d3748;">' +
        '<p style="margin: 0 0 20px 0; text-align: center;"><strong style="font-size: 19px; color: ' + C.BLUE + ';">THÔNG BÁO MỨC HỌC BỔNG TTD SCHOLARSHIP</strong></p>' +
        hbTextSangHtml_(phanTren, font) +
        nutPdf +
        hbTextSangHtml_(phanDuoi, font) +
      '</td></tr>' +

      '<tr><td align="center" style="background-color: ' + C.BLUE + '; padding: 20px 32px; font-family: Arial, Helvetica, sans-serif; font-size: 14px; line-height: 1.8; color: #cbd5e0;">' +
        '<strong style="color: #ffffff;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</strong><br>' +
        'Địa chỉ: ' + hbEsc_(C.DIA_CHI_TRUONG) + '<br>' +
        'Hotline: <a href="tel:' + C.HOTLINE_TEL + '" style="color: #ffffff;">' + hbEsc_(C.HOTLINE) + '</a> &nbsp;|&nbsp; ' +
        'Website: <a href="https://' + C.WEBSITE + '" target="_blank" style="color: #ffffff;">' + hbEsc_(C.WEBSITE) + '</a><br>' +
        'Email: <a href="mailto:' + C.REPLY_TO + '" style="color: #ffffff;">' + hbEsc_(C.REPLY_TO) + '</a>' +
      '</td></tr>' +

    '</table>' +
  '</td></tr>' +
  '</table>';
}

/**
 * Text thuần -> HTML: tách đoạn theo dòng trống; dòng bắt đầu bằng "- " thành danh sách
 * (phần "Nhãn:" được bôi đậm); dòng IN HOA ngắn thành tiêu đề nhỏ.
 */
function hbTextSangHtml_(text, font) {
  const khoi = String(text || '').replace(/\r/g, '').split(/\n\s*\n/);
  const out = [];

  khoi.forEach(function (block) {
    const dong = block.split('\n').filter(function (d) { return d.trim() !== ''; });
    if (!dong.length) return;

    let buffer = [];   // các dòng văn bản thường chờ in ra
    let items = [];    // các dòng "- ..." chờ in ra

    function xaBuffer() {
      if (!buffer.length) return;
      out.push('<p style="' + font + ' margin: 0 0 16px 0;">' + buffer.join('<br>') + '</p>');
      buffer = [];
    }
    function xaItems() {
      if (!items.length) return;
      out.push('<ul style="' + font + ' margin: 0 0 16px 0; padding-left: 22px;">' + items.join('') + '</ul>');
      items = [];
    }

    dong.forEach(function (raw) {
      const d = raw.trim();

      if (/^[-•]\s+/.test(d)) {
        xaBuffer();
        const noi = d.replace(/^[-•]\s+/, '');
        const m = noi.match(/^([^:]{1,40}):\s*([\s\S]*)$/);
        items.push(m
          ? '<li><strong>' + hbEsc_(m[1]) + ':</strong> ' + hbEsc_(m[2]) + '</li>'
          : '<li>' + hbEsc_(noi) + '</li>');
        return;
      }

      xaItems();
      // Dòng tiêu đề nhỏ: ngắn, không dấu câu kết, và không có chữ thường
      if (d.length <= 60 && d === d.toUpperCase() && /[A-ZÀ-Ỹ]/.test(d)) {
        xaBuffer();
        out.push('<p style="' + font + ' margin: 0 0 8px 0;"><strong style="color: ' + HB_CONFIG.BLUE + ';">' + hbEsc_(d) + '</strong></p>');
        return;
      }
      buffer.push(hbNhanManhHan_(hbEsc_(d)));
    });

    xaItems();
    xaBuffer();
  });

  return out.join('');
}


// ====================== GHI TRẠNG THÁI / LOG ======================

/** Ghi "Đã gửi" + thời gian gửi; xoá ghi chú lỗi cũ (nếu có) */
function hbGhiTrangThaiDaGui_(sheet, ctx, rowIndex) {
  if (ctx.idxTrangThai > -1) {
    const cell = sheet.getRange(rowIndex, ctx.idxTrangThai + 1);
    try {
      cell.setValue(HB_CONFIG.TT_DA_GUI);
      cell.clearNote();
    } catch (e) {
      // Trường hợp data validation chặn ghi → chỉ ghi chú lại, không làm vỡ cả lượt gửi
      console.error('Không ghi được trạng thái dòng ' + rowIndex + ' (' + ctx.tenSheet + '): ' + e);
      try { cell.setNote('Đã gửi email học bổng lúc ' + hbGioVN_() + ' nhưng không ghi được trạng thái: ' + e); } catch (e2) {}
    }
  }
  if (ctx.idxThoiGian > -1) {
    try {
      sheet.getRange(rowIndex, ctx.idxThoiGian + 1).setValue(hbGioVN_());
    } catch (e) {
      console.error('Không ghi được thời gian gửi dòng ' + rowIndex + ' (' + ctx.tenSheet + '): ' + e);
    }
  }
}

/**
 * Ghi chú lỗi vào ô trạng thái dưới dạng NOTE (không setValue để không vi phạm
 * data validation strict 3 giá trị của cột "Gửi email học bổng").
 */
function hbGhiChuLoi_(sheet, ctx, rowIndex, thongBao) {
  if (ctx.idxTrangThai === -1) return;
  try {
    sheet.getRange(rowIndex, ctx.idxTrangThai + 1).setNote('[' + hbGioVN_() + '] ' + thongBao);
  } catch (e) {
    console.error('Không ghi được note lỗi dòng ' + rowIndex + ' (' + ctx.tenSheet + '): ' + e);
  }
}

/** Đảm bảo sheet "Log gửi mail" tồn tại & đúng header (dùng chung với automation nhắc lịch) */
function hbDamBaoSheetLog_(ss) {
  let sheet = ss.getSheetByName(HB_CONFIG.LOG_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(HB_CONFIG.LOG_SHEET_NAME);

  const soCotCanCo = HB_CONFIG.LOG_HEADERS.length;
  const headerHienTai = sheet.getLastColumn() > 0
    ? sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn(), soCotCanCo)).getDisplayValues()[0]
    : [];

  const daDung = headerHienTai.length === soCotCanCo &&
    headerHienTai.every(function (h, i) { return String(h).trim() === HB_CONFIG.LOG_HEADERS[i]; });

  if (!daDung) {
    sheet.getRange(1, 1, 1, soCotCanCo).setValues([HB_CONFIG.LOG_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function hbGhiLog_(logSheet, tenPH, email, tenHS, sbd, tieuDe) {
  logSheet.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'),
    tenPH, email, tenHS, sbd, tieuDe
  ]);
}


// ====================== TRIGGER (TỰ ĐỘNG GỬI) ======================

/** Bật tự động gửi 5 phút/lần: dòng nào được đánh "Cho phép gửi" sẽ tự đi trong vòng 5 phút */
function hbTaoTriggerGui5Phut() {
  hbXoaTriggerGui_();
  ScriptApp.newTrigger('hbGuiEmailHocBongHangLoat').timeBased().everyMinutes(5).create();
  const msg = 'Đã bật tự động gửi email học bổng (5 phút/lần).';
  console.log(msg);
  hbThongBao_(msg);
}

function hbXoaTriggerGui() {
  hbXoaTriggerGui_();
  const msg = 'Đã tắt tự động gửi email học bổng.';
  console.log(msg);
  hbThongBao_(msg);
}

function hbXoaTriggerGui_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'hbGuiEmailHocBongHangLoat') ScriptApp.deleteTrigger(t);
  });
}


// ====================== SENDGRID ======================

function hbLayApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty(HB_CONFIG.SENDGRID_KEY_PROP);
  if (!key) throw new Error('Chưa cấu hình "' + HB_CONFIG.SENDGRID_KEY_PROP + '" trong Script Properties.');
  return key.trim();
}

/** Gửi 1 email qua SendGrid v3. Thành công = HTTP 202. Lỗi → throw để dòng đó được gửi lại sau. */
function hbGuiQuaSendGrid_(apiKey, mail) {
  const to = { email: mail.to };
  if (mail.toName) to.name = mail.toName;

  const personalization = { to: [to] };
  if (mail.cc && mail.cc !== mail.to) personalization.cc = [{ email: mail.cc }];

  const payload = {
    personalizations: [personalization],
    from: { email: HB_CONFIG.FROM_EMAIL, name: HB_CONFIG.SENDER_NAME },
    reply_to: { email: HB_CONFIG.REPLY_TO, name: HB_CONFIG.SENDER_NAME },
    subject: mail.subject,
    content: [
      { type: 'text/plain', value: mail.text },
      { type: 'text/html', value: mail.html }
    ],
    categories: [HB_CONFIG.SENDGRID_CATEGORY],
    tracking_settings: {
      click_tracking: { enable: false, enable_text: false },
      open_tracking: { enable: true }
    }
  };

  const res = UrlFetchApp.fetch('https://api.sendgrid.com/v3/mail/send', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code !== 202) throw new Error('SendGrid HTTP ' + code + ': ' + res.getContentText());
}


// ====================== TIỆN ÍCH ======================

/** Kết quả có phải "Đạt"? ("Chưa đạt" / "Không đạt" → false; "Đạt (cần cố gắng...)" → true) */
function hbLaKetQuaDat_(ketQua) {
  const s = hbBoDau_(String(ketQua || '')).toLowerCase().trim();
  if (!s) return false;
  if (s.indexOf('chua dat') !== -1 || s.indexOf('khong dat') !== -1) return false;
  return s.indexOf('dat') === 0;
}

/** Chuẩn hoá mức học bổng: 0.5 -> "50%", 50 -> "50%", "50%" -> "50%", chữ -> giữ nguyên */
function hbChuanHoaMucHocBong_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (!s) return '';
  if (s.indexOf('%') !== -1) return s;

  const num = parseFloat(s.replace(',', '.'));
  if (isNaN(num)) return s;
  if (num <= 0) return '';
  if (num <= 1) return (Math.round(num * 10000) / 100) + '%';
  if (num <= 100) return (Math.round(num * 100) / 100) + '%';
  return s;
}

/** Nhãn hiển thị "Khối lớp" theo từng sheet */
function hbNhanKhoiLop_(tenSheet, giaTriKhoi) {
  if (tenSheet === 'HS 2021') return 'Mẫu giáo lớn (tuyển sinh vào lớp 1)';
  const v = String(giaTriKhoi || '').trim();
  if (!v) return 'Khối ' + tenSheet.replace(/^Khối\s*/i, '');
  return /^khối/i.test(v) ? v : 'Khối ' + v;
}

/** Tìm chỉ số cột (0-based) theo đúng tên header (trim 2 vế). Không thấy → -1 */
function hbLayChiSoCotTheoTen_(headers, tenCot) {
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim() === tenCot) return i;
  }
  return -1;
}

/** Cột "Khối" — riêng tab "Khối 4" đặt tên cột là "Khối 4" thay vì "Khối" */
function hbLayChiSoCotKhoi_(headers) {
  const idx = hbLayChiSoCotTheoTen_(headers, 'Khối');
  if (idx !== -1) return idx;
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().indexOf('Khối') === 0) return i;
  }
  return -1;
}

/** Bôi đậm mốc hạn giữ chỗ trong bản HTML (áp dụng SAU khi đã escape) */
function hbNhanManhHan_(html) {
  return String(html)
    .replace(/(trước\s+\d{1,2}\s*h\s*\d{0,2}\s+ngày\s+\d{1,2}\/\d{1,2}\/\d{4})/gi,
      '<strong style="color: ' + HB_CONFIG.RED + ';">$1</strong>')
    .replace(/(chậm nhất là ngày\s+\d{1,2}\/\d{1,2}\/\d{4})/gi,
      '<strong style="color: ' + HB_CONFIG.RED + ';">$1</strong>')
    .replace(/(trong vòng\s+\d+\s+ngày)/gi, '<strong>$1</strong>');
}

/**
 * Thay token hạn xác nhận (nếu nội dung cũ còn token) bằng mốc cố định HB_CONFIG.HAN_XAC_NHAN.
 * Trả về bản sao của info (không sửa dữ liệu gốc trên sheet).
 */
function hbThayHanXacNhan_(info) {
  const ban = {};
  Object.keys(info).forEach(function (k) { ban[k] = info[k]; });
  ban.noiDung = hbThayTokenHan_(String(info.noiDung || ''));
  return ban;
}

/**
 * Chèn link phiếu PDF vào BẢN TEXT của email (bản HTML đã có nút riêng).
 * Chèn ngay trước dòng phân cách chân trang "---"; nếu không có thì nối vào cuối.
 */
function hbThemLinkPdfVaoText_(text, linkPdf) {
  const url = String(linkPdf || '').trim();
  if (!url) return String(text || '');

  const them = ['Xem thông báo học bổng (bản PDF có chữ ký và dấu của nhà trường):', url, ''];
  const dong = String(text || '').split('\n');

  // Ưu tiên chèn ngay trước lời kết "Trân trọng,", sau đó mới đến dòng phân cách "---"
  for (let i = 0; i < dong.length; i++) {
    if (/^Trân trọng/i.test(dong[i].trim())) {
      return dong.slice(0, i).concat(them, dong.slice(i)).join('\n');
    }
  }
  for (let j = 0; j < dong.length; j++) {
    if (/^-{3,}\s*$/.test(dong[j].trim())) {
      return dong.slice(0, j).concat(them, dong.slice(j)).join('\n');
    }
  }
  return dong.concat([''], them).join('\n');
}

function hbThayTokenHan_(text) {
  const token = HB_CONFIG.TOKEN_HAN;
  if (!token || text.indexOf(token) === -1) return text;
  return text.split(token).join(HB_CONFIG.HAN_XAC_NHAN);
}

function hbGioVN_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
}

function hbLaEmailHopLe_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function hbBoDau_(s) {
  return String(s)
    .replace(/[àáạảãâầấậẩẫăằắặẳẵ]/g, 'a').replace(/[ÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴ]/g, 'A')
    .replace(/[èéẹẻẽêềếệểễ]/g, 'e').replace(/[ÈÉẸẺẼÊỀẾỆỂỄ]/g, 'E')
    .replace(/[ìíịỉĩ]/g, 'i').replace(/[ÌÍỊỈĨ]/g, 'I')
    .replace(/[òóọỏõôồốộổỗơờớợởỡ]/g, 'o').replace(/[ÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠ]/g, 'O')
    .replace(/[ùúụủũưừứựửữ]/g, 'u').replace(/[ÙÚỤỦŨƯỪỨỰỬỮ]/g, 'U')
    .replace(/[ỳýỵỷỹ]/g, 'y').replace(/[ỲÝỴỶỸ]/g, 'Y')
    .replace(/đ/g, 'd').replace(/Đ/g, 'D');
}

function hbEsc_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/** Alert nếu đang chạy từ menu Sheet; chạy từ editor/trigger thì bỏ qua */
function hbThongBao_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}
