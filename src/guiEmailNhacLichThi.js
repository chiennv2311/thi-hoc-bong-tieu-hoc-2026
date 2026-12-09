/**
 * NHẮC LỊCH THI HỌC BỔNG – TIỂU HỌC TÂN THỜI ĐẠI (20/12/2026)
 * ------------------------------------------------------------------
 * - File RIÊNG, nhưng CÙNG 1 project Apps Script với:
 *     + XacNhanDangKy.gs       (khai báo: const XN_CONFIG, các hàm xn_...)
 *     + DongBoCRM.gs           (khai báo: const CONFIG, hàm syncHocBong...)
 *   => Toàn bộ tên hằng số / hàm trong file này đều có tiền tố "TBL_" / "tbl"
 *      để KHÔNG trùng với XN_CONFIG, CONFIG, xn_..., syncHocBong... ở 2 file kia.
 *      Khi sửa file này, không đặt thêm biến top-level nào thiếu tiền tố "tbl".
 *
 * - Mục đích: gửi email NHẮC LỊCH thi học bổng (khác với email XÁC NHẬN ĐĂNG KÝ
 *   ở file XacNhanDangKy.gs) cho toàn bộ phụ huynh đã có mặt ở các sheet khối
 *   đánh giá: "HS 2021", "Khối 1", "Khối 2", "Khối 3", "Khối 4".
 * - Cá nhân hoá theo đúng tên cột đọc được trong từng sheet (không fix cứng vị
 *   trí cột, vì 5 tab có số cột và tên cột khác nhau; riêng "Khối 4" có cột
 *   Khối tên là "Khối 4" chứ không phải "Khối").
 * - Trạng thái gửi được ghi vào 2 cột RIÊNG: "Trạng thái nhắc lịch" và
 *   "Thời gian gửi nhắc lịch" — KHÔNG đụng vào cột "Trạng thái email" /
 *   "Thời gian gửi" vì 2 cột đó thuộc automation sinh phiếu PDF + gửi kết quả
 *   (xem skill/ghi chú "tu-dong-phieu-thi-hoc-bong-tieu-hoc"). Nếu sheet chưa
 *   có 2 cột trạng thái riêng này, script tự thêm cột mới vào cuối bảng.
 * - Chạy thủ công (không gắn trigger 5 phút/lần) vì đây là đợt nhắc lịch 1 lần
 *   cho kỳ thi 20/12/2026. Có thể chạy lại nhiều lần an toàn: dòng nào đã
 *   "Đã gửi nhắc lịch" sẽ tự bỏ qua.
 *
 * Năm sau / kỳ thi khác: chỉ cần sửa khối TBL_CONFIG bên dưới (đổi ngày thi,
 * địa điểm, danh sách sheet…), không phải sửa phần code còn lại.
 */

// ====================== TBL_CONFIG ======================
const TBL_CONFIG = {
  SPREADSHEET_ID: '12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw',
  SHEETS: ['HS 2021', 'Khối 1', 'Khối 2', 'Khối 3', 'Khối 4'],
  HEADER_ROW: 1,

  // Tên cột trạng thái RIÊNG cho email nhắc lịch (không trùng cột của automation phiếu PDF)
  COL_STATUS_NAME: 'Trạng thái nhắc lịch',
  COL_SENT_AT_NAME: 'Thời gian gửi nhắc lịch',
  STATUS_SENT: 'Đã gửi nhắc lịch',
  STATUS_ERROR: 'Lỗi gửi nhắc lịch',

  // Thông tin kỳ thi (đổi ở đây cho kỳ thi khác)
  NGAY_THI_MAC_DINH: '20/12/2026', // dùng khi ô "Ngày thi" của dòng bị trống/không đọc được
  GIO_CO_MAT: '08h00–09h00',
  GIO_THI: '09h00–11h00',
  HOI_THAO_TEN: 'ĐỒNG HÀNH CÙNG CON CHINH PHỤC BẬC TIỂU HỌC', // tên hội thảo dành cho phụ huynh (diễn ra song song giờ con thi)
  DIA_DIEM: 'Trường Tiểu học Tân Thời Đại, Khu B, KĐT Geleximco, đường Lê Trọng Tấn, xã An Khánh, Hà Nội',
  LINK_BAN_DO: 'https://maps.app.goo.gl/TGvw44rveQkfnH268',

  // Người gửi – gửi qua SendGrid (dùng chung API key với automation xác nhận đăng ký)
  FROM_EMAIL: 'admin@tanthoidai.edu.vn',
  SENDER_NAME: 'Tiểu học Tân Thời Đại',
  REPLY_TO: 'lienhe@tanthoidai.edu.vn',
  SENDGRID_KEY_PROP: 'SENDGRID_API_KEY', // cùng tên property đã cấu hình cho XN_CONFIG
  SENDGRID_CATEGORY: 'nhac-lich-thi-hoc-bong-tieu-hoc',

  HOTLINE: '036.467.5599',
  HOTLINE_TEL: '0364675599',
  WEBSITE: 'tanthoidai.edu.vn',
  DIA_CHI_TRUONG: 'Khu B, KĐT Geleximco Lê Trọng Tấn, xã An Khánh, Hà Nội',

  BLUE: '#1a365d',
  RED: '#c8102e',

  MAX_PER_RUN: 200, // an toàn quota mỗi lần chạy thủ công (tổng hiện ~50 dòng)

  EMAIL_TEST_OVERRIDE: 'chiennv@tanthoidai.edu.vn',

  // Sheet log gửi mail — mỗi email gửi THÀNH CÔNG (không tính email test) sẽ được note vào đây
  LOG_SHEET_NAME: 'Log gửi mail',
  LOG_HEADERS: ['Timestamp', 'Tên người nhận', 'Email', 'Tên học sinh', 'Số báo danh', 'Nội dung gửi'],
};
// ======================================================


/** HÀM CHÍNH – chạy thủ công từ trình soạn thảo Apps Script để gửi cho TẤT CẢ các khối */
function tblGuiNhacLichThiHocBong() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return; // đang có lần chạy khác → bỏ qua

  try {
    const ss = SpreadsheetApp.openById(TBL_CONFIG.SPREADSHEET_ID);
    const apiKey = tblLayApiKey_(); // báo lỗi ngay nếu chưa cấu hình key
    const logSheet = tblDamBaoSheetLog_(ss); // tạo sheet "Log gửi mail" + header nếu chưa có
    let tongDaGui = 0;

    for (let i = 0; i < TBL_CONFIG.SHEETS.length; i++) {
      const tenSheet = TBL_CONFIG.SHEETS[i];
      const sheet = ss.getSheetByName(tenSheet);
      if (!sheet) {
        console.error('Không tìm thấy sheet: ' + tenSheet);
        continue;
      }
      const conLai = TBL_CONFIG.MAX_PER_RUN - tongDaGui;
      if (conLai <= 0) break;
      tongDaGui += tblGuiChoMotSheet_(sheet, tenSheet, apiKey, conLai, null, logSheet);
    }

    console.log('Tổng số email nhắc lịch đã gửi: ' + tongDaGui);
  } finally {
    lock.releaseLock();
  }
}


/**
 * Gửi cho 1 sheet.
 * @param {Sheet} sheet
 * @param {string} tenSheet
 * @param {string} apiKey
 * @param {number} soLuongToiDa  giới hạn số email gửi trong lượt gọi này
 * @param {number|null} chiGuiDong  nếu khác null: CHỈ gửi đúng 1 dòng dữ liệu này (dùng cho hàm test),
 *        và KHÔNG ghi trạng thái vào sheet, KHÔNG ghi log. Số 2 = dòng dữ liệu đầu tiên (ngay dưới header).
 * @param {Sheet|null} logSheet  sheet "Log gửi mail" để note lại mỗi email gửi thành công (bỏ qua nếu null/test)
 * @return {number} số email đã gửi thành công
 */
function tblGuiChoMotSheet_(sheet, tenSheet, apiKey, soLuongToiDa, chiGuiDong, logSheet) {
  const laTest = chiGuiDong !== null && chiGuiDong !== undefined;
  const soCot = sheet.getLastColumn();
  const soDong = sheet.getLastRow();
  if (soDong <= TBL_CONFIG.HEADER_ROW) return 0;

  let headers = sheet.getRange(TBL_CONFIG.HEADER_ROW, 1, 1, soCot).getDisplayValues()[0];

  // Chỉ số các cột cần đọc (tra theo TÊN, không fix cứng vị trí)
  const idxPH = tblLayChiSoCotTheoTen_(headers, 'Tên phụ huynh');
  const idxEmail = tblLayChiSoCotTheoTen_(headers, 'Email');
  const idxHS = tblLayChiSoCotTheoTen_(headers, 'Tên Học Sinh');
  const idxNamSinh = tblLayChiSoCotTheoTen_(headers, 'Năm sinh');
  const idxNgaySinhDay = tblLayChiSoCotTheoTen_(headers, 'Ngày sinh (dd/mm/yyyy)'); // chỉ có ở "HS 2021"
  const idxSBD = tblLayChiSoCotTheoTen_(headers, 'SBD');
  const idxPhongThi = tblLayChiSoCotTheoTen_(headers, 'Phòng thi');
  const idxNgayThi = tblLayChiSoCotTheoTen_(headers, 'Ngày thi');
  const idxKhoi = tblLayChiSoCotKhoi_(headers);

  if (idxPH === -1 || idxEmail === -1 || idxHS === -1) {
    console.error('Sheet "' + tenSheet + '" thiếu cột bắt buộc (Tên phụ huynh/Email/Tên Học Sinh), bỏ qua.');
    return 0;
  }

  // Cột trạng thái riêng cho nhắc lịch — tự thêm cột nếu sheet chưa có (chỉ khi KHÔNG phải chạy test)
  let idxStatus = tblLayChiSoCotTheoTen_(headers, TBL_CONFIG.COL_STATUS_NAME);
  let idxSentAt = tblLayChiSoCotTheoTen_(headers, TBL_CONFIG.COL_SENT_AT_NAME);
  if (!laTest) {
    if (idxStatus === -1) {
      idxStatus = headers.length;
      sheet.getRange(TBL_CONFIG.HEADER_ROW, idxStatus + 1).setValue(TBL_CONFIG.COL_STATUS_NAME);
      headers.push(TBL_CONFIG.COL_STATUS_NAME);
    }
    if (idxSentAt === -1) {
      idxSentAt = headers.length;
      sheet.getRange(TBL_CONFIG.HEADER_ROW, idxSentAt + 1).setValue(TBL_CONFIG.COL_SENT_AT_NAME);
      headers.push(TBL_CONFIG.COL_SENT_AT_NAME);
    }
  }

  const soCotDoc = Math.max(soCot, headers.length);
  const data = sheet
    .getRange(TBL_CONFIG.HEADER_ROW + 1, 1, soDong - TBL_CONFIG.HEADER_ROW, soCotDoc)
    .getDisplayValues();

  let sent = 0;

  for (let i = 0; i < data.length; i++) {
    if (sent >= soLuongToiDa) break;

    const rowIndex = TBL_CONFIG.HEADER_ROW + 1 + i; // dòng thực trên sheet
    if (laTest && rowIndex !== chiGuiDong) continue;

    const row = data[i];
    const tenPH = String(row[idxPH] || '').trim();
    const email = String(row[idxEmail] || '').trim();
    const tenHS = String(row[idxHS] || '').trim();

    // Dòng trống hoàn toàn → bỏ qua
    if (!tenPH && !email && !tenHS) continue;

    if (!laTest) {
      const trangThaiHienTai = idxStatus > -1 ? String(row[idxStatus] || '').trim() : '';
      if (trangThaiHienTai === TBL_CONFIG.STATUS_SENT) continue; // đã gửi → bỏ qua
    }

    const namSinh = idxNamSinh > -1 ? String(row[idxNamSinh] || '').trim() : '';
    const ngaySinhDay = idxNgaySinhDay > -1 ? String(row[idxNgaySinhDay] || '').trim() : '';
    const sbd = idxSBD > -1 ? String(row[idxSBD] || '').trim() : '';
    const phongThi = idxPhongThi > -1 ? String(row[idxPhongThi] || '').trim() : '';
    const ngayThiRaw = idxNgayThi > -1 ? String(row[idxNgayThi] || '').trim() : '';
    const giaTriKhoi = idxKhoi > -1 ? String(row[idxKhoi] || '').trim() : '';

    const statusCell = !laTest && idxStatus > -1 ? sheet.getRange(rowIndex, idxStatus + 1) : null;
    const sentAtCell = !laTest && idxSentAt > -1 ? sheet.getRange(rowIndex, idxSentAt + 1) : null;

    if (!tblLaEmailHopLe_(email)) {
      if (statusCell) {
        try { statusCell.setValue(TBL_CONFIG.STATUS_ERROR); } catch (e) { console.error('Không ghi được trạng thái dòng ' + rowIndex + ' (' + tenSheet + '): ' + e); }
      }
      continue;
    }

    try {
      const info = {
        tenPH: tenPH,
        tenHS: tenHS,
        sbd: sbd,
        phongThi: phongThi,
        khoiLabel: tblNhanKhoiLop_(tenSheet, giaTriKhoi),
        sinhNgay: tblNhanSinhNgay_(ngaySinhDay, namSinh),
        ngayThi: tblThongTinNgayThi_(ngayThiRaw),
      };

      const nguoiNhan = laTest ? TBL_CONFIG.EMAIL_TEST_OVERRIDE : email;
      const tieuDe = (laTest ? '[TEST] ' : '') + tblTaoTieuDe_(info);

      tblGuiQuaSendGrid_(apiKey, {
        to: nguoiNhan,
        toName: tenPH,
        subject: tieuDe,
        html: tblTaoNoiDungHtml_(info),
        text: tblTaoNoiDungText_(info),
      });

      if (statusCell) {
        statusCell.setValue(TBL_CONFIG.STATUS_SENT);
        if (sentAtCell) sentAtCell.setValue(Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm'));
        SpreadsheetApp.flush(); // ghi ngay để không gửi trùng nếu script bị ngắt
      }
      if (!laTest && logSheet) {
        try {
          tblGhiLogGuiMail_(logSheet, tenPH, email, tenHS, sbd, tieuDe);
        } catch (eLog) {
          console.error('Gửi mail OK nhưng không ghi được log dòng ' + rowIndex + ' (' + tenSheet + '): ' + eLog);
        }
      }
      sent++;
    } catch (err) {
      console.error('Lỗi gửi dòng ' + rowIndex + ' (' + tenSheet + ', ' + email + '): ' + err);
      // Không ghi STATUS_SENT → lần chạy sau sẽ thử lại
    }
  }

  return sent;
}


/** HÀM TEST – gửi thử với đúng dữ liệu dòng 2 (dòng đầu tiên) của sheet "HS 2021".
 *  Gửi về EMAIL_TEST_OVERRIDE, KHÔNG ghi trạng thái vào sheet. */
function tblGuiThuNhacLichHS2021Hang2() {
  const ss = SpreadsheetApp.openById(TBL_CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName('HS 2021');
  if (!sheet) throw new Error('Không tìm thấy sheet "HS 2021"');

  const apiKey = tblLayApiKey_();
  const sent = tblGuiChoMotSheet_(sheet, 'HS 2021', apiKey, 1, 2, null); // test: không ghi log

  if (sent > 0) {
    console.log('Đã gửi email test (dòng 2, HS 2021) tới ' + TBL_CONFIG.EMAIL_TEST_OVERRIDE);
  } else {
    console.log('Không gửi được — kiểm tra lại dữ liệu dòng 2 của sheet "HS 2021" (tên PH/Email/Tên HS).');
  }
}


// ====================== LOG GỬI MAIL ======================

/**
 * Đảm bảo sheet "Log gửi mail" tồn tại và có đúng header (tạo mới nếu chưa có).
 * Có thể chạy riêng hàm tblTaoHeaderLogGuiMail() để tạo trước khi chạy gửi hàng loạt.
 */
function tblDamBaoSheetLog_(ss) {
  let sheet = ss.getSheetByName(TBL_CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(TBL_CONFIG.LOG_SHEET_NAME);
  }

  const soCotHeaderCanCo = TBL_CONFIG.LOG_HEADERS.length;
  const headerHienTai = sheet.getLastColumn() > 0
    ? sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn(), soCotHeaderCanCo)).getDisplayValues()[0]
    : [];

  const daDung = headerHienTai.length === soCotHeaderCanCo &&
    headerHienTai.every((h, i) => String(h).trim() === TBL_CONFIG.LOG_HEADERS[i]);

  if (!daDung) {
    sheet.getRange(1, 1, 1, soCotHeaderCanCo).setValues([TBL_CONFIG.LOG_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/** Chạy riêng hàm này để tạo sẵn header "Log gửi mail" trước khi chạy gửi hàng loạt */
function tblTaoHeaderLogGuiMail() {
  const ss = SpreadsheetApp.openById(TBL_CONFIG.SPREADSHEET_ID);
  tblDamBaoSheetLog_(ss);
  console.log('Đã tạo/kiểm tra xong header sheet "' + TBL_CONFIG.LOG_SHEET_NAME + '".');
}

/** Ghi 1 dòng vào sheet "Log gửi mail" khi gửi thành công */
function tblGhiLogGuiMail_(logSheet, tenPH, email, tenHS, sbd, tieuDe) {
  logSheet.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'),
    tenPH,
    email,
    tenHS,
    sbd,
    tieuDe,
  ]);
}


// ====================== NỘI DUNG EMAIL ======================

/** TIÊU ĐỀ */
function tblTaoTieuDe_(info) {
  const ten = info.tenHS || 'con';
  return 'Nhắc lịch thi học bổng ' + info.ngayThi.ngan + ' – ' + ten + ' – Tiểu học Tân Thời Đại';
}

/** NỘI DUNG HTML – font Arial 18, bôi đậm các mốc/thông tin quan trọng */
function tblTaoNoiDungHtml_(info) {
  const C = TBL_CONFIG;
  const tenPH = tblEsc_(info.tenPH || '');
  const tenHS = tblEsc_(info.tenHS || 'con');
  const khoiLabel = tblEsc_(info.khoiLabel || '');
  const sinhNgay = tblEsc_(info.sinhNgay || '');
  const sbd = tblEsc_(info.sbd || '(đang cập nhật)');
  const phongThi = tblEsc_(info.phongThi || '(đang cập nhật)');
  const ngayThiDayDu = tblEsc_(info.ngayThi.dayDu);

  const font = 'font-family: Arial, Helvetica, sans-serif; font-size: 18px; line-height: 1.6;';

  const header =
    '<span style="font-family: Arial, Helvetica, sans-serif; font-size: 20px; font-weight: bold; color: #ffffff; letter-spacing: 1px;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</span>';

  const dong = (nhan, giaTri, last) =>
    '<tr>' +
      '<td width="38%" style="' + font + ' padding: 12px 16px; color: #4a5568; font-weight: bold; vertical-align: top;' + (last ? '' : ' border-bottom: 1px solid #e2e8f0;') + '">' + nhan + '</td>' +
      '<td style="' + font + ' padding: 12px 16px; color: #1a202c;' + (last ? '' : ' border-bottom: 1px solid #e2e8f0;') + '">' + giaTri + '</td>' +
    '</tr>';

  const thongTinHS =
    '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-left: 4px solid ' + C.BLUE + '; margin: 0 0 20px 0;">' +
      dong('Học sinh', '<strong>' + tenHS + '</strong>', false) +
      dong('Khối lớp', khoiLabel, false) +
      dong('Sinh ngày', sinhNgay || '(đang cập nhật)', false) +
      dong('Số báo danh', '<strong style="color: ' + C.RED + ';">' + sbd + '</strong>', true) +
    '</table>';

  const lichTrinh =
    '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-left: 4px solid ' + C.RED + '; margin: 0 0 20px 0;">' +
      dong('<strong>' + tblEsc_(C.GIO_CO_MAT) + '</strong>', 'Học sinh và phụ huynh có mặt để check-in, nhận hướng dẫn và chuẩn bị trước khi vào phòng thi.', false) +
      dong('<strong>' + tblEsc_(C.GIO_THI) + '</strong>', 'Học sinh tham gia bài thi xét tuyển học bổng; phụ huynh tham dự hội thảo <strong>' + tblEsc_(C.HOI_THAO_TEN) + '</strong> và thăm quan cơ sở mới.', true) +
    '</table>';

  return '' +
  '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f4f6f9; padding: 32px 0;">' +
  '<tr><td align="center">' +
    '<table width="600" border="0" cellspacing="0" cellpadding="0" style="max-width: 600px; width: 100%; background-color: #ffffff; border: 1px solid #e1e8ed; border-collapse: collapse;">' +

      // Header nền xanh thương hiệu
      '<tr><td align="center" bgcolor="' + C.BLUE + '" style="background-color: ' + C.BLUE + '; padding: 28px 32px;">' + header + '</td></tr>' +

      // Thân email
      '<tr><td style="' + font + ' padding: 32px 32px 8px 32px; color: #2d3748;">' +

        '<p style="margin: 0 0 20px 0; text-align: center;"><strong style="font-size: 20px; color: ' + C.BLUE + ';">THÔNG BÁO NHẮC LỊCH THI HỌC BỔNG TTD SCHOLARSHIP</strong></p>' +

        '<p style="margin: 0 0 16px 0;">Kính gửi Quý Phụ huynh ' + tenPH + ',</p>' +

        thongTinHS +

        '<p style="margin: 0 0 20px 0;">Trường Tiểu học Tân Thời Đại trân trọng thông báo và nhắc lịch tham dự chương trình thi học bổng dành cho học sinh vào lớp 1 năm học 2027–2028 và các bạn khối 2-5 chuyển ngang năm học 2026–2027.</p>' +

        '<p style="margin: 0 0 20px 0;">📅 Thời gian: <strong>' + ngayThiDayDu + '</strong></p>' +

        '<p style="margin: 0 0 8px 0;"><strong>Lịch trình:</strong></p>' +
        lichTrinh +

        '<p style="margin: 0 0 4px 0;">📍 <strong>Địa điểm:</strong></p>' +
        '<p style="margin: 0 0 20px 0;">' + tblEsc_(C.DIA_DIEM) + '. Link Google Map xem tại đây: <a href="' + C.LINK_BAN_DO + '" target="_blank" style="color: ' + C.BLUE + ';">Xem bản đồ</a></p>' +

        '<p style="margin: 0 0 4px 0;">📌 <strong>Số báo danh và phòng thi:</strong></p>' +
        '<p style="margin: 0 0 20px 0;">Số báo danh của con là: <strong style="color: ' + C.RED + ';">' + sbd + '</strong>.<br>Con sẽ thi tại phòng: <strong>' + phongThi + '</strong>.</p>' +

        '<p style="margin: 0 0 4px 0;">🎒 <strong>Đồ dùng học tập cần mang theo:</strong></p>' +
        '<ul style="margin: 0 0 20px 0; padding-left: 22px;">' +
          '<li>Bút bi</li><li>Bút chì</li><li>Tẩy chì</li><li>Thước kẻ</li>' +
        '</ul>' +

        '<p style="margin: 0 0 20px 0;">Nhà trường kính đề nghị Quý Phụ huynh đưa học sinh có mặt <strong>trước giờ thi ít nhất 30 phút</strong> để hoàn tất thủ tục check-in, ổn định tâm lý và chuẩn bị đầy đủ trước khi vào phòng thi.</p>' +

        '<p style="margin: 0 0 4px 0;">Quý Phụ huynh vui lòng lưu ý:</p>' +
        '<ul style="margin: 0 0 20px 0; padding-left: 22px;">' +
          '<li>Học sinh mặc trang phục lịch sự, gọn gàng.</li>' +
          '<li><strong>Kiểm tra kỹ SBD và phòng thi</strong> trước khi đến trường.</li>' +
          '<li>Không để học sinh mang theo các thiết bị điện tử hoặc tài liệu không cần thiết vào phòng thi.</li>' +
        '</ul>' +

        '<p style="margin: 0 0 24px 0;">Trường hợp cần hỗ trợ, Quý Phụ huynh vui lòng liên hệ Ban Tổ chức tại khu vực check-in hoặc Hotline/Zalo: <strong><a href="tel:' + C.HOTLINE_TEL + '" style="color: ' + C.RED + '; text-decoration: none;">' + tblEsc_(C.HOTLINE) + '</a></strong></p>' +

        '<p style="margin: 0 0 4px 0;">Trân trọng,</p>' +
        '<p style="margin: 0 0 24px 0;"><strong>Trường Tiểu học Tân Thời Đại</strong></p>' +
      '</td></tr>' +

      // Footer
      '<tr><td align="center" style="background-color: ' + C.BLUE + '; padding: 20px 32px; font-family: Arial, Helvetica, sans-serif; font-size: 14px; line-height: 1.8; color: #cbd5e0;">' +
        '<strong style="color: #ffffff;">TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI</strong><br>' +
        'Địa chỉ: ' + tblEsc_(C.DIA_CHI_TRUONG) + '<br>' +
        'Hotline: <a href="tel:' + C.HOTLINE_TEL + '" style="color: #ffffff;">' + tblEsc_(C.HOTLINE) + '</a> &nbsp;|&nbsp; ' +
        'Website: <a href="https://' + C.WEBSITE + '" target="_blank" style="color: #ffffff;">' + tblEsc_(C.WEBSITE) + '</a><br>' +
        'Email: <a href="mailto:' + C.REPLY_TO + '" style="color: #ffffff;">' + tblEsc_(C.REPLY_TO) + '</a>' +
      '</td></tr>' +

    '</table>' +
  '</td></tr>' +
  '</table>';
}

/** BẢN TEXT THUẦN – cho ứng dụng mail không hiện HTML */
function tblTaoNoiDungText_(info) {
  const C = TBL_CONFIG;
  return [
    'THÔNG BÁO NHẮC LỊCH THI HỌC BỔNG TTD SCHOLARSHIP',
    '',
    'Kính gửi Quý Phụ huynh ' + (info.tenPH || '') + ',',
    'Học sinh: ' + (info.tenHS || ''),
    'Khối lớp: ' + (info.khoiLabel || ''),
    'Sinh ngày: ' + (info.sinhNgay || ''),
    'Số báo danh: ' + (info.sbd || ''),
    '',
    'Trường Tiểu học Tân Thời Đại trân trọng thông báo và nhắc lịch tham dự chương trình thi học bổng dành cho học sinh vào lớp 1 năm học 2027–2028 và các bạn khối 2-5 chuyển ngang năm học 2026–2027.',
    '',
    'Thời gian: ' + info.ngayThi.dayDu,
    '- ' + C.GIO_CO_MAT + ': có mặt check-in, nhận hướng dẫn và chuẩn bị trước khi vào phòng thi.',
    '- ' + C.GIO_THI + ': học sinh làm bài thi; phụ huynh tham dự hội thảo "' + C.HOI_THAO_TEN + '" và thăm quan cơ sở mới.',
    '',
    'Địa điểm: ' + C.DIA_DIEM,
    'Bản đồ: ' + C.LINK_BAN_DO,
    '',
    'Số báo danh của con là: ' + (info.sbd || '') + '. Con sẽ thi tại phòng: ' + (info.phongThi || '') + '.',
    '',
    'Đồ dùng học tập cần mang theo: Bút bi, Bút chì, Tẩy chì, Thước kẻ.',
    '',
    'Nhà trường kính đề nghị Quý Phụ huynh đưa học sinh có mặt trước giờ thi ít nhất 30 phút để hoàn tất thủ tục check-in, ổn định tâm lý và chuẩn bị đầy đủ trước khi vào phòng thi.',
    '',
    'Lưu ý: học sinh mặc trang phục lịch sự, gọn gàng; kiểm tra kỹ SBD và phòng thi trước khi đến trường; không mang thiết bị điện tử/tài liệu không cần thiết vào phòng thi.',
    '',
    'Cần hỗ trợ, vui lòng liên hệ Ban Tổ chức tại khu vực check-in hoặc Hotline/Zalo: ' + C.HOTLINE,
    '',
    'Trân trọng,',
    'Trường Tiểu học Tân Thời Đại',
    '',
    '---',
    'TRƯỜNG TIỂU HỌC TÂN THỜI ĐẠI',
    'Địa chỉ: ' + C.DIA_CHI_TRUONG,
    'Hotline: ' + C.HOTLINE,
    'Website: ' + C.WEBSITE,
    'Email: ' + C.REPLY_TO,
  ].join('\n');
}


// ====================== SENDGRID ======================

/** Lấy API key từ Script Properties (đọc lười, không đọc ở đầu file để không tốn hạn mức) */
function tblLayApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty(TBL_CONFIG.SENDGRID_KEY_PROP);
  if (!key) {
    throw new Error('Chưa cấu hình "' + TBL_CONFIG.SENDGRID_KEY_PROP + '" trong Script Properties.');
  }
  return key.trim();
}

/**
 * Gửi 1 email qua SendGrid v3 API. Thành công = HTTP 202.
 * Lỗi → throw, để dòng đó KHÔNG bị ghi "Đã gửi nhắc lịch" và được gửi lại ở lần chạy sau.
 */
function tblGuiQuaSendGrid_(apiKey, mail) {
  const to = { email: mail.to };
  if (mail.toName) to.name = mail.toName;

  const payload = {
    personalizations: [{ to: [to] }],
    from: { email: TBL_CONFIG.FROM_EMAIL, name: TBL_CONFIG.SENDER_NAME },
    reply_to: { email: TBL_CONFIG.REPLY_TO, name: TBL_CONFIG.SENDER_NAME },
    subject: mail.subject,
    content: [
      { type: 'text/plain', value: mail.text },
      { type: 'text/html', value: mail.html },
    ],
    categories: [TBL_CONFIG.SENDGRID_CATEGORY],
    tracking_settings: {
      click_tracking: { enable: false, enable_text: false }, // giữ nguyên link, tránh bị lọc spam
      open_tracking: { enable: true },
    },
  };

  const res = UrlFetchApp.fetch('https://api.sendgrid.com/v3/mail/send', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = res.getResponseCode();
  if (code !== 202) {
    throw new Error('SendGrid HTTP ' + code + ': ' + res.getContentText());
  }
}


// ====================== TIỆN ÍCH ======================

/** Tìm chỉ số cột (0-based) theo đúng tên header (trim 2 vế). Không thấy → -1 */
function tblLayChiSoCotTheoTen_(headers, tenCot) {
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim() === tenCot) return i;
  }
  return -1;
}

/** Cột "Khối" — riêng tab "Khối 4" đặt tên cột là "Khối 4" thay vì "Khối" */
function tblLayChiSoCotKhoi_(headers) {
  let idx = tblLayChiSoCotTheoTen_(headers, 'Khối');
  if (idx !== -1) return idx;
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().indexOf('Khối') === 0) return i;
  }
  return -1;
}

/** Nhãn hiển thị "Khối lớp" theo từng sheet */
function tblNhanKhoiLop_(tenSheet, giaTriKhoi) {
  if (tenSheet === 'HS 2021') return 'Mẫu giáo lớn (thi tuyển sinh lớp 1 năm học 2027–2028)';
  const v = String(giaTriKhoi || '').trim();
  if (!v) return 'Khối ' + tenSheet.replace(/^Khối\s*/i, '');
  return /^khối/i.test(v) ? v : 'Khối ' + v;
}

/** Ưu tiên "Ngày sinh (dd/mm/yyyy)" nếu có, không thì hiển thị theo Năm sinh */
function tblNhanSinhNgay_(ngaySinhDay, namSinh) {
  if (ngaySinhDay) return ngaySinhDay;
  if (namSinh) return 'Năm ' + namSinh;
  return '';
}

/** Chuẩn hoá "Ngày thi" của dòng (dd/mm/yyyy) → { ngan: 'dd/mm', dayDu: 'Thứ X, ngày dd/mm/yyyy' } */
function tblThongTinNgayThi_(ngayThiRaw) {
  const macDinh = TBL_CONFIG.NGAY_THI_MAC_DINH;
  const nguon = ngayThiRaw || macDinh;
  const m = String(nguon).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) {
    return { ngan: String(nguon).slice(0, 5), dayDu: String(nguon) };
  }
  const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  if (isNaN(d.getTime())) return { ngan: m[1] + '/' + m[2], dayDu: nguon };

  const thuArr = ['Chủ Nhật', 'Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy'];
  const thu = thuArr[d.getDay()];
  const dd = ('0' + d.getDate()).slice(-2);
  const mm = ('0' + (d.getMonth() + 1)).slice(-2);
  return { ngan: dd + '/' + mm, dayDu: thu + ', ngày ' + dd + '/' + mm + '/' + d.getFullYear() };
}

function tblLaEmailHopLe_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function tblEsc_(s) {
  return String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}