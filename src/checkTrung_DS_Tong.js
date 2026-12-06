function chuanHoaVaCheckTrungSDT() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DS tổng hợp");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Không tìm thấy sheet có tên "DS tổng hợp"!');
    return;
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return; // Không có dữ liệu ngoài dòng tiêu đề

  // 1. Tìm vị trí cột "Số điện thoại" ở hàng 1
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const phoneColIndex = headers.findIndex(
    h => h.toString().trim().toLowerCase() === "số điện thoại"
  );

  if (phoneColIndex === -1) {
    SpreadsheetApp.getUi().alert('Không tìm thấy cột "Số điện thoại" ở hàng tiêu đề!');
    return;
  }

  const phoneColNum = phoneColIndex + 1; // Chuyển sang chỉ số cột 1-based
  const numRows = lastRow - 1;

  // Lấy toàn bộ dữ liệu cột Số điện thoại (từ hàng 2 đến hết)
  const phoneRange = sheet.getRange(2, phoneColNum, numRows, 1);
  const phoneValues = phoneRange.getDisplayValues(); // Dùng getDisplayValues để giữ nguyên số 0 đầu nếu có

  // 2. Quy chuẩn số điện thoại
  const normalizedPhones = [];
  const phoneMap = {}; // Lưu danh sách các hàng chứa từng SĐT: { "0912345678": [2, 5, 10] }

  for (let i = 0; i < numRows; i++) {
    const rowNumber = i + 2;
    let rawPhone = phoneValues[i][0];
    let cleanPhone = normalizePhoneNumber(rawPhone);

    normalizedPhones.push([cleanPhone]);

    if (cleanPhone !== "") {
      if (!phoneMap[cleanPhone]) {
        phoneMap[cleanPhone] = [];
      }
      phoneMap[cleanPhone].push(rowNumber);
    }
  }

  // Ghi lại SĐT đã quy chuẩn vào cột Số điện thoại (định dạng Text '@' để không mất số 0 đầu)
  phoneRange.setNumberFormat("@");
  phoneRange.setValues(normalizedPhones);

  // 3. Kiểm tra trùng và tạo ghi chú cho cột K (cột thứ 11)
  const notesForColK = [];

  for (let i = 0; i < numRows; i++) {
    const rowNumber = i + 2;
    const currentPhone = normalizedPhones[i][0];

    if (currentPhone !== "" && phoneMap[currentPhone].length > 1) {
      // Lọc ra các hàng khác có cùng SĐT này
      const duplicateRows = phoneMap[currentPhone].filter(r => r !== rowNumber);
      notesForColK.push(["Trùng với hàng " + duplicateRows.join(", ")]);
    } else {
      notesForColK.push([""]); // Xóa ghi chú cũ nếu không còn trùng
    }
  }

  // Ghi kết quả vào cột K (cột 11)
  const colKRange = sheet.getRange(2, 11, numRows, 1);
  colKRange.setValues(notesForColK);

  SpreadsheetApp.flush();
}

/**
 * Hàm phụ trợ quy chuẩn số điện thoại Việt Nam
 */
function normalizePhoneNumber(phone) {
  if (!phone) return "";
  
  // Loại bỏ dấu chấm, dấu cách, gạch ngang, dấu ngoặc... chỉ giữ lại số và dấu +
  let cleaned = phone.toString().replace(/[\s.\-()]/g, "");
  
  // Nếu không chứa số nào thì trả về chuỗi rỗng
  if (!/\d/.test(cleaned)) return "";

  // Quy chuẩn đầu số +84 hoặc 84 về 0 (áp dụng cho SĐT VN 9-10 chữ số sau đầu số)
  if (cleaned.startsWith("+84")) {
    cleaned = "0" + cleaned.slice(3);
  } else if (cleaned.startsWith("84") && cleaned.length >= 11) {
    cleaned = "0" + cleaned.slice(2);
  } else if (/^[35789]\d{8}$/.test(cleaned)) {
    // Trường hợp chuỗi 9 số bị mất số 0 ở đầu (VD: 912345678 -> 0912345678)
    cleaned = "0" + cleaned;
  }

  return cleaned;
}