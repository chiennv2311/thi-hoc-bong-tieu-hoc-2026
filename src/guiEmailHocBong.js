/**
 * GỬI EMAIL THÔNG BÁO MỨC HỌC BỔNG – TIỂU HỌC TÂN THỜI ĐẠI
 * ---------------------------------------------------------------------------
 * NHIỆM VỤ: thông báo mức học bổng + chúc mừng học sinh đã đạt, sau khi điểm &
 * mức học bổng đã được nhà trường chốt trên các sheet khối.
 *
 * QUY TRÌNH (3 cột mới trên mỗi sheet khối):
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

  // HẠN XÁC NHẬN & ĐÓNG PHÍ GIỮ CHỖ: tính theo số ngày KỂ TỪ NGÀY GỬI EMAIL.
  // Trong ô "Nội dung email học bổng" sẽ là token HB_CONFIG.TOKEN_HAN; token này chỉ
  // được thay bằng ngày thật ĐÚNG LÚC GỬI, nên nội dung sinh trước vài ngày vẫn chuẩn.
  SO_NGAY_XAC_NHAN: 3,
  TOKEN_HAN: '{{HAN_XAC_NHAN}}',

  // Mức phí giữ chỗ nêu trong email. Để '' thì email không nêu số tiền.
  PHI_GIU_CHO: '',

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
    .addItem('2b. Chỉ cập nhật câu phạm vi áp dụng học bổng (giữ nguyên sửa tay)', 'hbCapNhatCauApDung')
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

    if (!laTest && !hbLaEmailHopLe_(info.email)) {
      console.error(cfg.name + ' dòng ' + rowIndex + ': email không hợp lệ ("' + info.email + '").');
      hbGhiChuLoi_(sheet, ctx, rowIndex, 'Email phụ huynh trống hoặc không hợp lệ: "' + info.email + '".');
      continue;
    }

    try {
      const nguoiNhan = laTest ? HB_CONFIG.EMAIL_TEST : info.email;
      const tieuDe = (laTest ? '[TEST] ' : '') + hbTaoTieuDe_(info);

      // Hạn giữ chỗ = NGÀY GỬI + SO_NGAY_XAC_NHAN, thay vào token ngay lúc gửi
      const infoGui = hbThayHanXacNhan_(info);

      hbGuiQuaSendGrid_(apiKey, {
        to: nguoiNhan,
        toName: info.tenPH,
        cc: laTest ? '' : HB_CONFIG.CC_EMAIL,
        subject: tieuDe,
        text: infoGui.noiDung,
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

  const soNgay = ('0' + Number(C.SO_NGAY_XAC_NHAN || 3)).slice(-2);
  let giuCho = 'Để giữ suất học bổng cho con, Quý Phụ huynh vui lòng xác nhận nhập học và hoàn thành phí giữ chỗ';
  if (C.PHI_GIU_CHO) giuCho += ' (' + C.PHI_GIU_CHO + ')';
  giuCho += ' trong vòng ' + soNgay + ' ngày kể từ ngày nhận được email này, chậm nhất là ngày ' +
    C.TOKEN_HAN + '.';
  dong.push(giuCho);
  dong.push('');

  dong.push('Quá thời hạn trên, nhà trường rất tiếc chưa thể tiếp tục bảo lưu suất học bổng của con để dành cơ hội cho các học sinh khác.');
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
 * CẬP NHẬT TẠI CHỖ câu phạm vi áp dụng học bổng cho nội dung ĐÃ SINH,
 * GIỮ NGUYÊN mọi chỉnh sửa tay khác trong ô "Nội dung email học bổng".
 * Chỉ thay đúng dòng bắt đầu bằng "Mức học bổng" và có "được áp dụng trên học phí".
 * Bỏ qua các dòng đã "Đã gửi".
 */
function hbCapNhatCauApDung() {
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

        const cauMoi = hbCauApDungHocBong_(info);
        const dong = info.noiDung.split('\n');
        let viTri = -1;
        for (let k = 0; k < dong.length; k++) {
          const d = dong[k].trim();
          if (d.indexOf('Mức học bổng') === 0 && d.indexOf('được áp dụng trên học phí') !== -1) {
            viTri = k;
            break;
          }
        }

        if (viTri === -1) {
          console.log(cfg.name + ' dòng ' + rowIndex + ': không tìm thấy câu "Mức học bổng ... được áp dụng trên học phí" → cần sửa tay.');
          khongThay++;
          continue;
        }
        if (dong[viTri].trim() === cauMoi) { giuNguyen++; continue; }

        dong[viTri] = cauMoi;
        sheet.getRange(rowIndex, ctx.idxNoiDung + 1).setValue(dong.join('\n'));
        suaOk++;
      }
    });

    if (suaOk > 0) SpreadsheetApp.flush();
    const msg = 'Cập nhật câu phạm vi áp dụng học bổng: đã sửa ' + suaOk + ' dòng, ' +
      giuNguyen + ' dòng vốn đã đúng, bỏ qua ' + daGui + ' dòng đã gửi, ' +
      khongThay + ' dòng không tìm thấy câu cần sửa (xem Log để xử lý tay).';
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
  const thanHtml = hbTextSangHtml_(than, font);

  return '' +
  '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f4f6f9; padding: 32px 0;">' +
  '<tr><td align="center">' +
    '<table width="600" border="0" cellspacing="0" cellpadding="0" style="max-width: 600px; width: 100%; background-color: #ffffff; border: 1px solid #e1e8ed; border-collapse: collapse;">' +

      '<tr><td align="center" bgcolor="' + C.BLUE + '" style="background-color: ' + C.BLUE + '; padding: 28px 32px;">' +
        '<span style="font-family: Arial, Helvetica, sans-serif; font-size: 20px; font-weight: bold; color: #ffffff; letter-spacing: 1px;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</span>' +
      '</td></tr>' +

      '<tr><td style="' + font + ' padding: 32px 32px 8px 32px; color: #2d3748;">' +
        '<p style="margin: 0 0 20px 0; text-align: center;"><strong style="font-size: 19px; color: ' + C.BLUE + ';">THÔNG BÁO MỨC HỌC BỔNG TTD SCHOLARSHIP</strong></p>' +
        thanHtml +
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
    .replace(/(trong vòng\s+\d+\s+ngày)/gi, '<strong>$1</strong>')
    .replace(/(chậm nhất là ngày\s+\d{1,2}\/\d{1,2}\/\d{4})/gi,
      '<strong style="color: ' + HB_CONFIG.RED + ';">$1</strong>');
}

/**
 * Thay token hạn xác nhận trong nội dung email bằng ngày thật = NGÀY GỬI + SO_NGAY_XAC_NHAN.
 * Trả về bản sao của info (không sửa dữ liệu gốc trên sheet).
 */
function hbThayHanXacNhan_(info) {
  const ban = {};
  Object.keys(info).forEach(function (k) { ban[k] = info[k]; });
  ban.noiDung = hbThayTokenHan_(String(info.noiDung || ''));
  return ban;
}

function hbThayTokenHan_(text) {
  const token = HB_CONFIG.TOKEN_HAN;
  if (!token || text.indexOf(token) === -1) return text;
  return text.split(token).join(hbNgayHanXacNhan_());
}

/** Ngày hạn xác nhận & đóng phí giữ chỗ: hôm nay + SO_NGAY_XAC_NHAN (dd/MM/yyyy) */
function hbNgayHanXacNhan_() {
  const soNgay = Number(HB_CONFIG.SO_NGAY_XAC_NHAN || 3);
  const d = new Date();
  d.setDate(d.getDate() + soNgay);
  return Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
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
