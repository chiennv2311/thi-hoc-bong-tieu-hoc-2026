/**
 * GỬI EMAIL XÁC NHẬN ĐĂNG KÝ THI HỌC BỔNG – TIỂU HỌC TÂN THỜI ĐẠI
 * ------------------------------------------------------------------
 * - Đọc sheet "LadiPage", dòng nào cột S trống thì gửi email xác nhận,
 *   gửi xong ghi "Đã gửi email xác nhận" vào cột S.
 * - Cột S đã có nội dung → bỏ qua.
 * - Chạy bằng trigger theo thời gian (5 phút/lần) → hàm: guiEmailXacNhanThiHocBong
 *
 * Năm sau / kỳ thi khác: chỉ cần sửa khối XN_CONFIG bên dưới, không phải sửa code.
 *
 * [FIX 02/12/2026] Dòng "email trống/không hợp lệ" trước đây bị ghi một chuỗi
 * không nằm trong whitelist data validation của cột S ("Đã gửi email xác nhận" /
 * "Lỗi gửi email"), khiến setValue() báo lỗi và làm sập cả lần chạy, lặp lại
 * mỗi 5 phút vì dòng đó không bao giờ được đánh dấu xong. Đã đổi sang ghi đúng
 * giá trị STATUS_ERROR ('Lỗi gửi email') và bọc try/catch để không bao giờ làm
 * sập cả batch nữa.
 */

// ====================== XN_CONFIG ======================
const XN_CONFIG = {
  SPREADSHEET_ID: '12oGOrU2T-iIE_asW_dfRWctKdhAturic9ffZvfy1CRw',
  SHEET_NAME: 'LadiPage',
  HEADER_ROWS: 1,

  // Vị trí cột (A = 1)
  COL_TEN_PH: 2,     // B – Tên phụ huynh
  COL_EMAIL: 3,      // C – Email
  COL_NAM_SINH: 5,   // E – Năm sinh HS
  COL_TEN_HS: 6,     // F – Tên HS
  COL_LOP: 8,        // H – Con đang học lớp?
  COL_STATUS: 19,    // S – Xác nhận gửi email

  STATUS_SENT: 'Đã gửi email xác nhận',
  STATUS_ERROR: 'Lỗi gửi email', // phải khớp đúng 1 trong 2 giá trị data validation của cột S

  // Thông tin kỳ thi
  NGAY_THI_NGAN: '20/12',
  NGAY_THI_THU: 'Chủ Nhật',
  NGAY_THI_DAY_DU: 'Chủ Nhật, ngày 20/12/2026',
  GIO_CO_MAT: '8h45',
  GIO_THI: '9h00 – 11h00',
  HOI_THAO_TEN: 'ĐỒNG HÀNH CÙNG CON CHINH PHỤC BẬC TIỂU HỌC', // tên hội thảo dành cho phụ huynh
  DIA_DIEM: 'Trường Tiểu học Tân Thời Đại – Khu B, KĐT Geleximco Lê Trọng Tấn, xã An Khánh, Hà Nội',
  LINK_BAN_DO: 'https://maps.app.goo.gl/6a3PdgyAbcjpUe6W6',

  // Người gửi – gửi qua SendGrid
  FROM_EMAIL: 'admin@tanthoidai.edu.vn',
  SENDER_NAME: 'Tiểu học Tân Thời Đại',
  REPLY_TO: 'lienhe@tanthoidai.edu.vn',
  SENDGRID_KEY_PROP: 'SENDGRID_API_KEY', // tên key trong Script Properties
  SENDGRID_CATEGORY: 'xac-nhan-thi-hoc-bong-tieu-hoc',
  HOTLINE: '085.620.5599',
  HOTLINE_TEL: '0856205599',
  WEBSITE: 'tieuhoc.tanthoidai.edu.vn',

  // Logo âm bản (trắng) đặt trên nền xanh. Để trống → hiện chữ trắng thay logo.
  LOGO_URL: '',

  // Màu thương hiệu
  BLUE: '#1a365d',
  RED: '#c8102e',

  MAX_PER_RUN: 50, // giới hạn số email mỗi lần chạy cho an toàn quota
};
// ====================================================


/** HÀM CHÍNH – gắn trigger 5 phút/lần vào hàm này */
function guiEmailXacNhanThiHocBong() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return; // lần chạy trước chưa xong thì bỏ qua

  try {
    const sheet = SpreadsheetApp.openById(XN_CONFIG.SPREADSHEET_ID).getSheetByName(XN_CONFIG.SHEET_NAME);
    if (!sheet) throw new Error('Không tìm thấy sheet: ' + XN_CONFIG.SHEET_NAME);

    const lastRow = sheet.getLastRow();
    if (lastRow <= XN_CONFIG.HEADER_ROWS) return;

    const numRows = lastRow - XN_CONFIG.HEADER_ROWS;
    const data = sheet
      .getRange(XN_CONFIG.HEADER_ROWS + 1, 1, numRows, XN_CONFIG.COL_STATUS)
      .getDisplayValues();

    const apiKey = xn_layApiKey_(); // báo lỗi ngay nếu chưa cấu hình key
    let sent = 0;

    for (let i = 0; i < data.length; i++) {
      if (sent >= XN_CONFIG.MAX_PER_RUN) break;

      const row = data[i];
      const rowIndex = XN_CONFIG.HEADER_ROWS + 1 + i;
      const status = String(row[XN_CONFIG.COL_STATUS - 1] || '').trim();
      if (status) continue; // đã xử lý → bỏ qua

      const email = String(row[XN_CONFIG.COL_EMAIL - 1] || '').trim();
      const tenPH = String(row[XN_CONFIG.COL_TEN_PH - 1] || '').trim();
      const tenHS = String(row[XN_CONFIG.COL_TEN_HS - 1] || '').trim();
      const namSinh = String(row[XN_CONFIG.COL_NAM_SINH - 1] || '').trim();
      const lop = xn_chuanHoaLop_(row[XN_CONFIG.COL_LOP - 1]);

      // Dòng trống hoàn toàn → bỏ qua, không ghi gì
      if (!email && !tenPH && !tenHS) continue;

      const statusCell = sheet.getRange(rowIndex, XN_CONFIG.COL_STATUS);

      if (!xn_laEmailHopLe_(email)) {
        // [FIX] Ghi đúng giá trị nằm trong whitelist data validation của cột S,
        // bọc try/catch để không bao giờ làm sập cả lần chạy vì 1 dòng lỗi.
        try {
          statusCell.setValue(XN_CONFIG.STATUS_ERROR);
        } catch (e) {
          console.error('Không ghi được trạng thái cho dòng ' + rowIndex + ': ' + e);
        }
        continue;
      }

      try {
        const info = { tenPH, tenHS, namSinh, lop };
        xn_guiQuaSendGrid_(apiKey, {
          to: email,
          toName: tenPH,
          subject: xn_taoTieuDe_(info),
          html: xn_taoNoiDungHtml_(info),
          text: xn_taoNoiDungText_(info),
        });
        statusCell.setValue(XN_CONFIG.STATUS_SENT);
        SpreadsheetApp.flush(); // ghi ngay để không gửi trùng nếu script bị ngắt
        sent++;
      } catch (err) {
        // Không ghi cột S → lần chạy sau sẽ thử lại
        console.error('Lỗi gửi dòng ' + rowIndex + ' (' + email + '): ' + err);
      }
    }

    if (sent) console.log('Đã gửi ' + sent + ' email xác nhận.');
  } finally {
    lock.releaseLock();
  }
}


/** TIÊU ĐỀ – khác với email của CRM */
function xn_taoTieuDe_(info) {
  const ten = info.tenHS || 'con';
  return 'Hẹn gặp ' + ten + ' sáng ' + XN_CONFIG.NGAY_THI_THU + ' ' + XN_CONFIG.NGAY_THI_NGAN +
    ' – Lịch thi học bổng Tiểu học Tân Thời Đại';
}


/** NỘI DUNG HTML – rút gọn, cá nhân hóa, không CTA */
function xn_taoNoiDungHtml_(info) {
  const C = XN_CONFIG;
  const tenPH = xn_esc_(info.tenPH || '');
  const tenHS = xn_esc_(info.tenHS || 'con');
  const lop = xn_esc_(info.lop || '');
  const namSinh = xn_esc_(info.namSinh || '');

  // Ghép phần mô tả con: "con Nguyễn Văn A (Mẫu giáo lớn, sinh năm 2021)"
  const chiTiet = [lop, namSinh ? 'sinh năm ' + namSinh : ''].filter(Boolean).join(', ');
  const moTaCon = '<strong>' + tenHS + '</strong>' + (chiTiet ? ' (' + chiTiet + ')' : '');

  const font = 'font-family: Arial, Helvetica, sans-serif; font-size: 18px; line-height: 1.6;';

  const header = C.LOGO_URL
    ? '<img src="' + C.LOGO_URL + '" alt="Tiểu học Tân Thời Đại" width="180" style="display:block; max-width:100%; height:auto; border:0;">'
    : '<span style="font-family: Arial, Helvetica, sans-serif; font-size: 20px; font-weight: bold; color: #ffffff; letter-spacing: 1px;">TIỂU HỌC TÂN THỜI ĐẠI</span>';

  const dong = (nhan, giaTri, last) =>
    '<tr>' +
      '<td width="38%" style="' + font + ' padding: 12px 16px; color: #4a5568; font-weight: bold; vertical-align: top;' + (last ? '' : ' border-bottom: 1px solid #e2e8f0;') + '">' + nhan + '</td>' +
      '<td style="' + font + ' padding: 12px 16px; color: #1a202c;' + (last ? '' : ' border-bottom: 1px solid #e2e8f0;') + '">' + giaTri + '</td>' +
    '</tr>';

  return '' +
  '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f4f6f9; padding: 32px 0;">' +
  '<tr><td align="center">' +
    '<table width="600" border="0" cellspacing="0" cellpadding="0" style="max-width: 600px; width: 100%; background-color: #ffffff; border: 1px solid #e1e8ed; border-collapse: collapse;">' +

      // Header nền xanh thương hiệu
      '<tr><td align="center" bgcolor="' + C.BLUE + '" style="background-color: ' + C.BLUE + '; padding: 28px 32px;">' + header + '</td></tr>' +

      // Thân email
      '<tr><td style="' + font + ' padding: 32px 32px 8px 32px; color: #2d3748;">' +
        '<p style="margin: 0 0 16px 0;">Kính gửi Quý Phụ huynh ' + tenPH + ',</p>' +
        '<p style="margin: 0 0 20px 0;">Nhà trường đã ghi nhận đăng ký thi học bổng của ' + moTaCon +
          '. Hẹn gặp con và gia đình tại trường vào sáng <strong>' + C.NGAY_THI_DAY_DU + '</strong>.</p>' +

        '<table width="100%" border="0" cellspacing="0" cellpadding="0" style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-left: 4px solid ' + C.RED + '; margin: 0 0 20px 0;">' +
          dong('Có mặt', '<strong style="color: ' + C.RED + ';">' + C.GIO_CO_MAT + '</strong> để điểm danh', false) +
          dong('Làm bài', C.GIO_THI, false) +
          dong('Địa điểm', C.DIA_DIEM + '<br><a href="' + C.LINK_BAN_DO + '" target="_blank" style="color: ' + C.BLUE + ';">Xem bản đồ</a>', true) +
        '</table>' +

        '<p style="margin: 0 0 16px 0;">Trong thời gian con làm bài, Quý Phụ huynh có thể tham dự hội thảo <strong>' + C.HOI_THAO_TEN + '</strong> giới thiệu chương trình học và chính sách của Nhà trường.</p>' +
        '<p style="margin: 0 0 24px 0;">Nếu cần hỗ trợ, Quý Phụ huynh vui lòng liên hệ hotline <a href="tel:' + C.HOTLINE_TEL + '" style="color: ' + C.BLUE + '; font-weight: bold; text-decoration: none;">' + C.HOTLINE + '</a>.</p>' +
        '<p style="margin: 0 0 4px 0;">Trân trọng,</p>' +
        '<p style="margin: 0 0 24px 0;"><strong>Ban Tuyển sinh</strong><br>Trường Tiểu học Tân Thời Đại</p>' +
      '</td></tr>' +

      // Footer
      '<tr><td align="center" style="background-color: ' + C.BLUE + '; padding: 20px 32px; font-family: Arial, Helvetica, sans-serif; font-size: 14px; line-height: 1.6; color: #cbd5e0;">' +
        'Hotline: <span style="color: #ffffff;">' + C.HOTLINE + '</span> &nbsp;|&nbsp; ' +
        'Website: <span style="color: #ffffff;">' + C.WEBSITE + '</span><br>' +
        'Email: <span style="color: #ffffff;">' + C.REPLY_TO + '</span>' +
      '</td></tr>' +

    '</table>' +
  '</td></tr>' +
  '</table>';
}


/** BẢN TEXT THUẦN – cho ứng dụng mail không hiện HTML */
function xn_taoNoiDungText_(info) {
  const C = XN_CONFIG;
  const chiTiet = [info.lop, info.namSinh ? 'sinh năm ' + info.namSinh : ''].filter(Boolean).join(', ');
  return [
    'Kính gửi Quý Phụ huynh ' + (info.tenPH || '') + ',',
    '',
    'Nhà trường đã ghi nhận đăng ký thi học bổng của ' + (info.tenHS || 'con') + (chiTiet ? ' (' + chiTiet + ')' : '') +
      '. Hẹn gặp con và gia đình tại trường vào sáng ' + C.NGAY_THI_DAY_DU + '.',
    '',
    '- Có mặt: ' + C.GIO_CO_MAT + ' để điểm danh',
    '- Làm bài: ' + C.GIO_THI,
    '- Địa điểm: ' + C.DIA_DIEM,
    '- Bản đồ: ' + C.LINK_BAN_DO,
    '',
    'Trong thời gian con làm bài, Quý Phụ huynh có thể tham dự hội thảo "' + C.HOI_THAO_TEN + '" giới thiệu chương trình học và chính sách của Nhà trường.',
    'Nếu cần hỗ trợ, vui lòng liên hệ hotline ' + C.HOTLINE + '.',
    '',
    'Trân trọng,',
    'Ban Tuyển sinh – Trường Tiểu học Tân Thời Đại',
  ].join('\n');
}


// ====================== SENDGRID ======================

/** Lấy API key từ Script Properties (Cài đặt dự án → Thuộc tính tập lệnh) */
function xn_layApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty(XN_CONFIG.SENDGRID_KEY_PROP);
  if (!key) {
    throw new Error('Chưa cấu hình "' + XN_CONFIG.SENDGRID_KEY_PROP + '" trong Script Properties.');
  }
  return key.trim();
}

/**
 * Gửi 1 email qua SendGrid v3 API. Thành công = HTTP 202.
 * Lỗi → throw, để dòng đó KHÔNG bị ghi cột S và được gửi lại ở lần chạy sau.
 */
function xn_guiQuaSendGrid_(apiKey, mail) {
  const to = { email: mail.to };
  if (mail.toName) to.name = mail.toName;

  const payload = {
    personalizations: [{ to: [to] }],
    from: { email: XN_CONFIG.FROM_EMAIL, name: XN_CONFIG.SENDER_NAME },
    reply_to: { email: XN_CONFIG.REPLY_TO, name: XN_CONFIG.SENDER_NAME },
    subject: mail.subject,
    content: [
      { type: 'text/plain', value: mail.text },
      { type: 'text/html', value: mail.html },
    ],
    categories: [XN_CONFIG.SENDGRID_CATEGORY],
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

/** "1" → "Lớp 1"; "Mẫu giáo lớn" giữ nguyên; "lớp 2" → "Lớp 2" */
function xn_chuanHoaLop_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  if (/^\d+$/.test(s)) return 'Lớp ' + s;
  if (/^lớp\s*/i.test(s)) return s.replace(/^lớp\s*/i, 'Lớp ');
  return s.charAt(0).toUpperCase() + s.slice(1);
}

function xn_laEmailHopLe_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function xn_esc_(s) {
  return String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}


// ====================== CHẠY THỬ / THIẾT LẬP ======================

/**
 * GỬI THỬ qua SendGrid: lấy dữ liệu dòng 2, gửi email mẫu về XN_EMAIL_TEST.
 * KHÔNG ghi cột S. Dùng để duyệt giao diện + kiểm tra key trước khi bật trigger.
 */
const XN_EMAIL_TEST = 'chiennv@tanthoidai.edu.vn';

function xnGuiThuVeEmailCuaToi() {
  const toi = XN_EMAIL_TEST;
  const sheet = SpreadsheetApp.openById(XN_CONFIG.SPREADSHEET_ID).getSheetByName(XN_CONFIG.SHEET_NAME);
  const row = sheet.getRange(XN_CONFIG.HEADER_ROWS + 1, 1, 1, XN_CONFIG.COL_STATUS).getDisplayValues()[0];
  const info = {
    tenPH: row[XN_CONFIG.COL_TEN_PH - 1],
    tenHS: row[XN_CONFIG.COL_TEN_HS - 1],
    namSinh: row[XN_CONFIG.COL_NAM_SINH - 1],
    lop: xn_chuanHoaLop_(row[XN_CONFIG.COL_LOP - 1]),
  };
  xn_guiQuaSendGrid_(xn_layApiKey_(), {
    to: toi,
    subject: '[TEST] ' + xn_taoTieuDe_(info),
    html: xn_taoNoiDungHtml_(info),
    text: xn_taoNoiDungText_(info),
  });
  console.log('Đã gửi email test tới ' + toi);
}

/**
 * CHẠY 1 LẦN (tùy chọn): đánh dấu các dòng hiện có là "đã xử lý"
 * để KHÔNG gửi email cho những PH đã đăng ký trước khi bật script.
 * Bỏ qua nếu bạn muốn gửi cho cả những PH cũ.
 */
function xnDanhDauDuLieuCu() {
  const sheet = SpreadsheetApp.openById(XN_CONFIG.SPREADSHEET_ID).getSheetByName(XN_CONFIG.SHEET_NAME);
  const lastRow = sheet.getLastRow();
  if (lastRow <= XN_CONFIG.HEADER_ROWS) return;
  const range = sheet.getRange(XN_CONFIG.HEADER_ROWS + 1, XN_CONFIG.COL_STATUS, lastRow - XN_CONFIG.HEADER_ROWS, 1);
  const vals = range.getValues().map(r => [r[0] ? r[0] : 'Bỏ qua – đăng ký trước khi bật script']);
  range.setValues(vals);
}