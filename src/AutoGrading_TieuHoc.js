/**
 * ============================================================================
 * HỆ THỐNG TỰ ĐỘNG CHẤM BÀI & NHẬN XÉT ĐẦU VÀO TIỂU HỌC TÂN THỜI ĐẠI (BẢN V3.5)
 * - [V3.5] Không còn vỡ cả lô chấm khi Google Sheet chặn ghi bởi Data Validation:
 *     + Tự dọn Data Validation kiểu SỐ bị đặt nhầm trên các cột nhận xét (NX ...)
 *     + Ghi lại từng ô & tự gỡ rule sai ở đúng ô bị chặn nếu ghi cả dòng thất bại
 *     + Tự khớp 'Không đạt' với đúng lựa chọn trong dropdown cột 'Kết quả' (Chưa đạt)
 *     + Kẹp điểm về đúng thang (0-10 hoặc 0-100), chấp nhận cả dấu phẩy thập phân
 * - Đã tích hợp GCS Bucket 'ttd-grading-temp-2026' để đọc PDF nặng tới 50MB
 * - Tự động giảm dung lượng ảnh chụp rời (JPG/PNG) qua Drive Thumbnail (sz=w1600)
 * - Chấm song song 3 HỌC SINH CÙNG LÚC qua UrlFetchApp.fetchAll()
 * - Tắt suy luận nội bộ (thinkingBudget = 0) để tối đa tốc độ phản hồi
 * - Tự động quy đổi điểm phân số (VD: 36/40 -> 9đ, 11/40 -> 2.75đ) về đúng thang 10 / %
 * - Diễn giải chuẩn nhận xét Kỹ năng (không chép nguyên văn "Tự thực hiện")
 * - Đọc Barem từ tab "Barem_Text" + Hỗ trợ cả thư mục môn & file PDF gộp
 * - Nhận diện chuẩn ký hiệu chấm viết tay của GV ("OK", "ok", "Đạt", "✓" = tối đa điểm)
 * ============================================================================
 */

const GRADING_CONFIG = {
  // Thư mục tổng chứa bài thi (chia theo Khối -> Học sinh -> ...)
  ROOT_SCAN_FOLDER_ID: '1-QXc66sRcj3XY4J-JBJ-VKdJbRrfG9Td',

  // Thư mục chứa Barem chấm thi PDF (chỉ dùng khi chạy lại nút "1. Nạp Barem PDF")
  RUBRIC_FOLDER_ID: '1cdRjpgqGbd7YHpWj43DNcNSO2tF7DEZR',

  // Tên tab lưu Barem dạng chữ
  RUBRIC_SHEET_NAME: 'Barem_Text',

  // Tên Bucket Google Cloud Storage (cùng project) để xử lý file PDF nặng (> 12MB, tối đa 50MB)
  GCS_BUCKET_NAME: 'ttd-grading-temp-2026',

  // Ngưỡng kích thước file PDF gốc (12MB raw ~ 16MB Base64) -> lớn hơn ngưỡng này sẽ đẩy qua GCS
  PDF_GCS_THRESHOLD_BYTES: 12 * 1024 * 1024,

  // Danh sách các SBD test (bỏ qua kiểm tra lệch SBD viết tay trên phiếu)
  SKIP_SBD_CHECK_LIST: ['333'],

  // Cấu hình Vertex AI
  VERTEX_PROJECT_ID: 'gen-lang-client-0438581918',
  VERTEX_LOCATION: 'us-central1',
  VISION_MODEL: 'gemini-2.5-flash',

  // Tối ưu tốc độ & giới hạn kích thước: 3 HS/lô, tắt suy luận (0 = nhanh nhất)
  BATCH_SIZE: 3,
  THINKING_BUDGET: 0,

  // Danh sách các tab khối trên Google Sheet (khớp tên thư mục khối trên Drive)
  GRADE_SHEETS: ['HS 2021', 'Khối 1', 'Khối 2', 'Khối 3', 'Khối 4'],

  // Ngưỡng điểm Đạt
  PASS_THRESHOLD_HS2021: 4.0, // Điểm TB các môn (thang 10) >= 4.0 là Đạt
  PASS_THRESHOLD_KHOI1_4: 40, // Điểm TB các môn (thang %) >= 40% là Đạt

  // Giới hạn thời gian chạy an toàn mỗi lượt (4.5 phút) tránh Timeout 6 phút của GAS
  MAX_EXECUTION_MS: 270000,

  // Màu tô ô SBD
  COLOR_PASS_BG: '#b7e1cd',   // Nền xanh lá nhạt (Đạt)
  COLOR_PASS_TEXT: '#137333', // Chữ xanh đậm
  COLOR_FAIL_BG: '#f4cccc',   // Nền đỏ nhạt (Không đạt)
  COLOR_FAIL_TEXT: '#a61c00', // Chữ đỏ đậm
};

/**
 * Tạo menu chạy nhanh trên Google Sheet
 * (Nếu project đã có hàm onOpen() khác, hãy gộp các dòng addItem vào đó rồi xóa hàm này)
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu('🤖 Chấm thi AI')
    .addItem('1. Nạp Barem PDF -> tab Barem_Text (Chạy 1 lần)', 'extractAllRubricsToSheet')
    .addSeparator()
    .addItem('2. Chấm toàn bộ HS đã "Done" (Tất cả các khối)', 'runAutoGradingAllGrades')
    .addItem('3. Chấm HS đã "Done" (Chỉ tab đang mở)', 'runAutoGradingActiveSheet')
    .addItem('4. Chấm thử 1 SBD cụ thể trên tab đang mở...', 'promptGradeSingleStudent')
    .addToUi();

  // Menu gửi email thông báo mức học bổng (định nghĩa trong file guiEmailHocBong.js).
  // Bọc try/catch để nếu file đó lỗi thì menu chấm thi ở trên vẫn dùng được bình thường.
  try {
    hbThemMenuHocBong_(ui);
  } catch (e) {
    Logger.log('Không gắn được menu "Gửi email thông báo học bổng": ' + e);
  }
}

/**
 * ============================================================================
 * BƯỚC 1 (CHẠY 1 LẦN): ĐỌC TOÀN BỘ BAREM PDF -> TAB "Barem_Text"
 * ============================================================================
 */
function extractAllRubricsToSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rubricSheet = ss.getSheetByName(GRADING_CONFIG.RUBRIC_SHEET_NAME);
  if (!rubricSheet) {
    rubricSheet = ss.insertSheet(GRADING_CONFIG.RUBRIC_SHEET_NAME);
  } else {
    rubricSheet.clearContents();
  }

  rubricSheet.appendRow(['Khối', 'Mã Môn', 'Tên file gốc', 'Nội dung Barem chuẩn']);
  rubricSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#d9ead3');

  const rubricRoot = DriveApp.getFolderById(GRADING_CONFIG.RUBRIC_FOLDER_ID);
  const supportedMimes = ['application/pdf', 'image/jpeg', 'image/png', 'image/webp'];
  const allFiles = getAllFilesRecursive_(rubricRoot, supportedMimes);
  const rowsToWrite = [];

  for (const file of allFiles) {
    const fileName = file.getName();
    const subjectKey = classifySubjectFolder_(fileName);
    const gradeName = detectGradeFromFileOrParent_(file);

    if (!gradeName || !subjectKey) {
      Logger.log(`⏭️ Bỏ qua file không nhận diện được Khối/Môn: ${fileName}`);
      continue;
    }

    Logger.log(`📖 Đang trích xuất barem: [${gradeName}] [${subjectKey}] ${fileName}...`);
    const prompt = `
Hãy trích xuất TOÀN BỘ ĐÁP ÁN CHUẨN và THANG ĐIỂM TỪNG CÂU từ tài liệu barem đính kèm.
Yêu cầu:
- Trình bày ngắn gọn, rõ ràng theo từng câu (VD: Câu 1 (0,5đ): Đáp án D - 3 quả dâu tây).
- Nếu có câu nhiều ý nhỏ (như Câu 3b, Câu 8a/b/c), ghi rõ đáp án và điểm của từng ý nhỏ.
- Không thêm lời mở đầu hay kết luận, chỉ xuất nội dung barem chuẩn để dùng làm căn cứ chấm thi.
`;
    const parts = [{ text: prompt }, fileToVertexPart_(file)];
    const req = buildVertexRequest_(parts, GRADING_CONFIG.VISION_MODEL, null, 8192, 1024);
    const resText = executeSingleVertexRequest_(req);

    rowsToWrite.push([gradeName, subjectKey, fileName, resText]);
  }

  if (rowsToWrite.length > 0) {
    rubricSheet.getRange(2, 1, rowsToWrite.length, 4).setValues(rowsToWrite);
    rubricSheet.setColumnWidth(4, 700);
    rubricSheet.getRange(2, 4, rowsToWrite.length, 1).setWrap(true);
  }

  Logger.log(`✅ Đã trích xuất xong ${rowsToWrite.length} file Barem vào tab "${GRADING_CONFIG.RUBRIC_SHEET_NAME}".`);
  try {
    SpreadsheetApp.getUi().alert(`✅ Đã nạp xong ${rowsToWrite.length} file Barem vào tab "${GRADING_CONFIG.RUBRIC_SHEET_NAME}".`);
  } catch (e) {}
}

function detectGradeFromFileOrParent_(file) {
  const fnameNorm = normalizeText_(file.getName());
  for (const g of GRADING_CONFIG.GRADE_SHEETS) {
    if (fnameNorm.includes(normalizeText_(g))) return g;
  }
  const parents = file.getParents();
  while (parents.hasNext()) {
    const pNorm = normalizeText_(parents.next().getName());
    for (const g of GRADING_CONFIG.GRADE_SHEETS) {
      if (pNorm.includes(normalizeText_(g))) return g;
    }
  }
  return null;
}

/**
 * ============================================================================
 * BƯỚC 2: CHẠY CHẤM HÀNG LOẠT (AN TOÀN CHO TRIGGER 5 PHÚT)
 * ============================================================================
 */
function runAutoGradingAllGrades() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('🔒 Đang có một lượt chấm khác chạy, bỏ qua lượt này để tránh trùng lặp.');
    return;
  }

  try {
    const startTime = Date.now();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rubricTextMap = loadRubricTextMap_(ss);
    let totalProcessed = 0;

    for (const sheetName of GRADING_CONFIG.GRADE_SHEETS) {
      if (Date.now() - startTime > GRADING_CONFIG.MAX_EXECUTION_MS) {
        Logger.log('⏱️ Chạm ngưỡng thời gian an toàn (4.5 phút), tạm dừng để lượt Trigger sau chạy tiếp.');
        break;
      }
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) continue;
      totalProcessed += processGradeSheet_(sheet, rubricTextMap, startTime);
    }

    Logger.log('🏁 Hoàn tất lượt chạy. Tổng số HS đã xử lý: ' + totalProcessed);
  } finally {
    lock.releaseLock();
  }
}

function runAutoGradingActiveSheet() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getUi().alert('⏳ Đang có một lượt chấm khác đang chạy nền. Vui lòng đợi vài phút rồi thử lại.');
    return;
  }

  try {
    const startTime = Date.now();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getActiveSheet();
    if (!GRADING_CONFIG.GRADE_SHEETS.includes(sheet.getName())) {
      SpreadsheetApp.getUi().alert('Tab đang mở không nằm trong danh sách khối: ' + GRADING_CONFIG.GRADE_SHEETS.join(', '));
      return;
    }
    const rubricTextMap = loadRubricTextMap_(ss);
    const count = processGradeSheet_(sheet, rubricTextMap, startTime);
    SpreadsheetApp.getUi().alert('✅ Đã xử lý xong ' + count + ' học sinh trên tab "' + sheet.getName() + '".');
  } finally {
    lock.releaseLock();
  }
}

function promptGradeSingleStudent() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const res = ui.prompt('Chấm thử 1 học sinh', 'Nhập SBD cần chấm trên tab "' + sheet.getName() + '":', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const targetSbd = res.getResponseText().trim();
  if (!targetSbd) return;

  const rubricTextMap = loadRubricTextMap_(ss);
  const count = processGradeSheet_(sheet, rubricTextMap, Date.now(), targetSbd);
  ui.alert(count > 0 ? '✅ Đã chấm xong SBD ' + targetSbd : '⚠️ Không tìm thấy SBD ' + targetSbd + ' hoặc cột "GV hoàn thành upload bài thi" chưa ghi "Done".');
}

/**
 * ============================================================================
 * XỬ LÝ TỪNG TAB KHỐI THEO LÔ SONG SONG (MẶC ĐỊNH 3 HỌC SINH / LÔ)
 * ============================================================================
 */
function processGradeSheet_(sheet, rubricTextMap, startTime, onlyTargetSbd) {
  const gradeName = sheet.getName();
  const isHS2021 = (gradeName === 'HS 2021');
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;

  const colMap = buildHeaderMap_(data[0]);
  const idxSbd = findColIdx_(colMap, ['sbd']);
  const idxName = findColIdx_(colMap, ['ten hoc sinh']);
  const idxUpload = findColIdx_(colMap, ['gv hoan thanh upload bai thi']);

  if (idxSbd === undefined || idxUpload === undefined) {
    Logger.log('⚠️ Thiếu cột SBD hoặc "GV hoàn thành upload bài thi" ở tab: ' + gradeName);
    return 0;
  }

  const pendingRows = [];
  for (let r = 1; r < data.length; r++) {
    const sbdRaw = String(data[r][idxSbd] || '').trim();
    const uploadStatus = String(data[r][idxUpload] || '').trim();
    if (!sbdRaw) continue;
    if (onlyTargetSbd && normalizeSbd_(sbdRaw) !== normalizeSbd_(onlyTargetSbd)) continue;
    if (uploadStatus.toLowerCase() !== 'done') continue;

    pendingRows.push({
      rowNumber: r + 1,
      sbd: sbdRaw,
      studentName: idxName !== undefined ? String(data[r][idxName] || '').trim() : '',
    });
  }

  if (pendingRows.length === 0) return 0;

  const rootFolder = DriveApp.getFolderById(GRADING_CONFIG.ROOT_SCAN_FOLDER_ID);
  const gradeFolder = findSubfolderByName_(rootFolder, gradeName);
  if (!gradeFolder) {
    Logger.log('⚠️ Không tìm thấy thư mục khối trên Drive: ' + gradeName);
    return 0;
  }

  const studentFolderMap = buildStudentFolderMap_(gradeFolder);

  // Dọn trước các Data Validation đặt nhầm (kiểu số) trên cột nhận xét -> tránh lỗi khi ghi
  prepareSheetForGrading_(sheet, colMap, isHS2021, data.length);

  const batchSize = GRADING_CONFIG.BATCH_SIZE || 3;
  let processedCount = 0;

  for (let i = 0; i < pendingRows.length; i += batchSize) {
    if (Date.now() - startTime > GRADING_CONFIG.MAX_EXECUTION_MS) {
      Logger.log(`⏱️ Tạm dừng trước SBD ${pendingRows[i].sbd} (tab ${gradeName}) do gần hết thời gian.`);
      break;
    }

    const batchItems = pendingRows.slice(i, i + batchSize);
    const sbdListStr = batchItems.map(x => x.sbd).join(', ');
    Logger.log(`🚀 [${gradeName}] Chấm song song lô ${batchItems.length} HS: SBD [${sbdListStr}]...`);

    processedCount += gradeBatchOfStudentsParallel_(
      sheet,
      batchItems,
      colMap,
      studentFolderMap,
      rubricTextMap,
      gradeName,
      isHS2021
    );

    try {
      SpreadsheetApp.flush();
    } catch (e) {
      Logger.log(`⚠️ [${gradeName}] Lỗi khi đẩy dữ liệu xuống Sheet (đã ghi lại từng ô ở bước trước): ${e.message}`);
    }
  }

  return processedCount;
}

/**
 * ============================================================================
 * CHẤM SONG SONG 1 LÔ (TỐI ĐA 3 HỌC SINH) + BẢO VỆ QUÁ TẢI DUNG LƯỢNG PAYLOAD
 * ============================================================================
 */
function gradeBatchOfStudentsParallel_(sheet, batchItems, colMap, studentFolderMap, rubricTextMap, gradeName, isHS2021) {
  const idxUpload = findColIdx_(colMap, ['gv hoan thanh upload bai thi']);
  const idxSbd = findColIdx_(colMap, ['sbd']);
  const MAX_PAYLOAD_BYTES = 18 * 1024 * 1024; // Giới hạn an toàn 18MB cho request gửi inlineData

  const subjectsToProcess = [
    { key: 'TOAN', label: 'Tư duy Toán / Toán' },
    { key: 'TIENG_VIET', label: 'Tiếng Việt' },
    { key: 'TIENG_ANH', label: 'Tiếng Anh' },
    { key: 'KY_NANG', label: 'Kỹ năng' },
  ];

  const allRequests = [];
  const requestMeta = [];
  const studentStates = [];

  for (const item of batchItems) {
    const state = {
      item: item,
      results: {},
      error: null,
      sbdMismatchMsg: null,
      hasRequests: false,
    };
    studentStates.push(state);

    try {
      const studentFolder = studentFolderMap[normalizeSbd_(item.sbd)];
      if (!studentFolder) {
        setCellSafely_(sheet, item.rowNumber, idxUpload, 'Không tìm thấy thư mục HS trên Drive');
        continue;
      }

      const { subjectMap, looseFiles } = collectAllStudentFiles_(studentFolder);
      const studentReqs = [];
      const studentMetas = [];

      for (const subj of subjectsToProcess) {
        const files = subjectMap[subj.key] || [];
        if (files.length === 0) continue;

        const rubricKey = `${normalizeText_(gradeName)}|${subj.key}`;
        const rubricText = rubricTextMap[rubricKey] || '';
        const req = buildSubjectGradingRequest_(
          gradeName, isHS2021, item.sbd, item.studentName, subj.key, subj.label, files, rubricText
        );
        studentReqs.push(req);
        studentMetas.push({ state: state, type: 'SINGLE', key: subj.key, label: subj.label });
      }

      if (looseFiles.length > 0) {
        const req = buildCombinedGradingRequest_(
          gradeName, isHS2021, item.sbd, item.studentName, looseFiles, rubricTextMap
        );
        studentReqs.push(req);
        studentMetas.push({ state: state, type: 'COMBINED', key: 'COMBINED', label: 'File gộp nhiều môn' });
      }

      if (studentReqs.length === 0) {
        setCellSafely_(sheet, item.rowNumber, idxUpload, 'Thư mục HS không có ảnh/PDF bài thi');
        continue;
      }

      // Kiểm tra dung lượng payload của từng request trước khi đưa vào lô
      const oversized = studentReqs.find(r => r.payload.length > MAX_PAYLOAD_BYTES);
      if (oversized) {
        const sizeMB = (oversized.payload.length / (1024 * 1024)).toFixed(1);
        const hint = GRADING_CONFIG.GCS_BUCKET_NAME
          ? 'cần nén nhỏ file'
          : 'hãy điền GCS_BUCKET_NAME để đọc PDF tới 50MB';
        state.error = `File bài thi quá nặng (${sizeMB}MB > 18MB), ${hint}`;
        Logger.log(`⚠️ Bỏ qua SBD ${item.sbd}: ${state.error}`);
        continue;
      }

      for (let k = 0; k < studentReqs.length; k++) {
        allRequests.push(studentReqs[k]);
        requestMeta.push(studentMetas[k]);
      }
      state.hasRequests = true;
    } catch (err) {
      state.error = 'Lỗi đọc Drive: ' + err.message;
      Logger.log(`❌ Lỗi chuẩn bị SBD ${item.sbd}: ${err.message}`);
    }
  }

  let allResponses = [];
  if (allRequests.length > 0) {
    Logger.log(`   ⚡ Đang gửi đồng thời ${allRequests.length} request tới Vertex AI...`);
    try {
      allResponses = UrlFetchApp.fetchAll(allRequests);
    } catch (batchErr) {
      Logger.log(`   ⚠️ fetchAll gặp lỗi (${batchErr.message}), chuyển sang gửi lẻ từng request...`);
      allResponses = allRequests.map((req, idx) => {
        try {
          return UrlFetchApp.fetch(req.url, req);
        } catch (singleErr) {
          requestMeta[idx].state.error = 'Lỗi gửi API: ' + singleErr.message;
          return null;
        }
      });
    }
  }

  for (let i = 0; i < allRequests.length; i++) {
    const meta = requestMeta[i];
    const state = meta.state;
    const resp0 = allResponses[i];
    if (state.error || state.sbdMismatchMsg || !resp0) continue;

    try {
      let resp = resp0;
      let code = resp.getResponseCode();

      if (code === 429 || code >= 500) {
        Utilities.sleep(2000);
        resp = UrlFetchApp.fetch(allRequests[i].url, allRequests[i]);
        code = resp.getResponseCode();
      }

      if (code !== 200) {
        throw new Error(`${meta.label} lỗi HTTP ${code}: ${resp.getContentText().substring(0, 150)}`);
      }

      const rawJson = extractTextFromVertexResponse_(resp.getContentText());
      const aiResult = JSON.parse(rawJson);

      const isSkipSbdCheck = GRADING_CONFIG.SKIP_SBD_CHECK_LIST
        .map(normalizeSbd_)
        .includes(normalizeSbd_(state.item.sbd));
      const paperSbd = String(aiResult.sbd_on_paper || '').trim();

      if (!isSkipSbdCheck && paperSbd !== '' && aiResult.sbd_mismatch === true) {
        Logger.log(`⚠️ Lệch SBD (${meta.label}) của SBD ${state.item.sbd}: Trên phiếu=${paperSbd}`);
        state.sbdMismatchMsg = 'SBD trên bài thi không khớp với thư mục học sinh';
        continue;
      }

      if (meta.type === 'SINGLE') {
        if (meta.key !== 'KY_NANG') {
          aiResult.score = normalizeScoreByScale_(aiResult.score, isHS2021, meta.key);
        }
        state.results[meta.key] = aiResult;
      } else {
        if (!state.results.TOAN && aiResult.has_toan) {
          state.results.TOAN = {
            score: normalizeScoreByScale_(aiResult.toan_score, isHS2021, 'TOAN'),
            comment: aiResult.toan_comment,
          };
        }
        if (!state.results.TIENG_VIET && aiResult.has_tieng_viet) {
          state.results.TIENG_VIET = {
            score: normalizeScoreByScale_(aiResult.tieng_viet_score, isHS2021, 'TIENG_VIET'),
            comment: aiResult.tieng_viet_comment,
          };
        }
        if (!state.results.TIENG_ANH && aiResult.has_tieng_anh) {
          state.results.TIENG_ANH = {
            score: normalizeScoreByScale_(aiResult.tieng_anh_score, isHS2021, 'TIENG_ANH'),
            comment: aiResult.tieng_anh_comment,
          };
        }
        if (!state.results.KY_NANG && aiResult.has_ky_nang) {
          state.results.KY_NANG = isHS2021
            ? {
                nx_giao_tiep: aiResult.nx_giao_tiep,
                nx_van_dong: aiResult.nx_van_dong,
                nx_hop_tac: aiResult.nx_hop_tac,
              }
            : { nx_ky_nang_giao_tiep: aiResult.nx_ky_nang_giao_tiep };
        }
      }
    } catch (err) {
      state.error = err.message;
      Logger.log(`❌ Lỗi khi xử lý kết quả SBD ${state.item.sbd}: ${err.message}`);
    }
  }

  let successCount = 0;
  for (const state of studentStates) {
    if (!state.hasRequests && !state.error) continue;
    const rowNumber = state.item.rowNumber;

    if (state.error) {
      setCellSafely_(sheet, rowNumber, idxUpload, 'Lỗi AI: ' + state.error.substring(0, 120));
      continue;
    }

    if (state.sbdMismatchMsg) {
      setCellSafely_(sheet, rowNumber, idxUpload, state.sbdMismatchMsg);
      continue;
    }

    const overallDecision = decideOverallPassFailJS_(isHS2021, state.results);
    writeStudentResultsToSheet_(sheet, rowNumber, colMap, isHS2021, state.results, overallDecision, 'AI đã chấm');

    const sbdCell = sheet.getRange(rowNumber, idxSbd + 1);
    if (overallDecision === 'Đạt') {
      sbdCell.setBackground(GRADING_CONFIG.COLOR_PASS_BG)
             .setFontColor(GRADING_CONFIG.COLOR_PASS_TEXT)
             .setFontWeight('bold');
    } else {
      sbdCell.setBackground(GRADING_CONFIG.COLOR_FAIL_BG)
             .setFontColor(GRADING_CONFIG.COLOR_FAIL_TEXT)
             .setFontWeight('bold');
    }

    Logger.log(`✅ Hoàn tất SBD ${state.item.sbd} -> Kết quả: ${overallDecision}`);
    successCount++;
  }

  return successCount;
}

/**
 * Chốt chặn chuẩn hóa thang điểm phòng trường hợp AI quên quy đổi từ /40 về /10
 */
function normalizeScoreByScale_(rawScore, isHS2021, subjectKey) {
  if (rawScore === null || rawScore === undefined || rawScore === '') return rawScore;

  // Chấp nhận cả chuỗi dùng dấu phẩy thập phân kiểu VN (vd "8,75")
  const parsed = Number(String(rawScore).trim().replace(',', '.'));
  if (isNaN(parsed)) {
    Logger.log(`   ⚠️ [${subjectKey}] AI trả về điểm không đọc được: "${rawScore}" -> giữ nguyên, sẽ không ghi vào Sheet.`);
    return rawScore;
  }

  let val = parsed;

  if (isHS2021) {
    if (val > 10 && val <= 40) {
      val = Math.round((val / 40) * 10 * 100) / 100;
    } else if (val > 40 && val <= 100) {
      val = Math.round((val / 10) * 100) / 100;
    }
    val = Math.max(0, Math.min(10, val));
    return Math.round(val * 100) / 100;
  }

  val = Math.max(0, Math.min(100, val));
  return Math.round(val);
}

/**
 * ============================================================================
 * REQUEST 1: CHẤM RIÊNG TỪNG MÔN (KHI ĐÃ CHIA THƯ MỤC MÔN)
 * ============================================================================
 */
function buildSubjectGradingRequest_(gradeName, isHS2021, expectedSbd, studentName, subjectKey, subjectLabel, files, rubricText) {
  const scoreScaleText = isHS2021
    ? 'thang điểm 10 (số thực từ 0 đến 10, ví dụ: 6, 7.5 hoặc 2.75)'
    : 'thang phần trăm (số nguyên từ 0 đến 100, ví dụ: 70 cho 70%)';

  let responseSchema;
  if (subjectKey === 'KY_NANG') {
    responseSchema = isHS2021
      ? {
          type: 'OBJECT',
          properties: {
            sbd_on_paper: { type: 'STRING' },
            sbd_mismatch: { type: 'BOOLEAN' },
            nx_giao_tiep: { type: 'STRING' },
            nx_van_dong: { type: 'STRING' },
            nx_hop_tac: { type: 'STRING' },
          },
          required: ['sbd_on_paper', 'sbd_mismatch', 'nx_giao_tiep', 'nx_van_dong', 'nx_hop_tac'],
        }
      : {
          type: 'OBJECT',
          properties: {
            sbd_on_paper: { type: 'STRING' },
            sbd_mismatch: { type: 'BOOLEAN' },
            nx_ky_nang_giao_tiep: { type: 'STRING' },
          },
          required: ['sbd_on_paper', 'sbd_mismatch', 'nx_ky_nang_giao_tiep'],
        };
  } else {
    responseSchema = {
      type: 'OBJECT',
      properties: {
        sbd_on_paper: { type: 'STRING' },
        sbd_mismatch: { type: 'BOOLEAN' },
        teacher_score_found: { type: 'BOOLEAN' },
        score: { type: 'NUMBER' },
        comment: { type: 'STRING' },
      },
      required: ['sbd_on_paper', 'sbd_mismatch', 'teacher_score_found', 'score', 'comment'],
    };
  }

  const fileListText = files.map((f, idx) => `- File ${idx + 1}: ${f.getName()}`).join('\n');
  const rubricSection = rubricText
    ? `\n=== BAREM ĐÁP ÁN CHUẨN (BẮT BUỘC ĐỐI CHIẾU CHÍNH XÁC TỪNG CÂU) ===\n${rubricText}\n===================================================================\n`
    : '';

  const skillCommentRule = subjectKey === 'KY_NANG'
    ? `
  - QUY TẮC BẮT BUỘC CHO NHẬN XÉT KỸ NĂNG (GIAO TIẾP, VẬN ĐỘNG, HỢP TÁC):
    * TUYỆT ĐỐI KHÔNG ĐƯỢC chép nguyên văn chữ "Tự thực hiện" hay liệt kê máy móc dạng "Đi và giữ thăng bằng: Tự thực hiện. Bật bằng hai chân: Tự thực hiện...".
    * Hiểu đúng ý nghĩa: Trên phiếu đánh giá, dấu tick ở cột "Tự thực hiện" có nghĩa là con đã làm rất tốt, chủ động và độc lập hoàn toàn mà không cần cô hỗ trợ.
    * BẮT BUỘC diễn đạt thành 1 đoạn văn nhận xét sư phạm tự nhiên, giàu tính khích lệ cho từng kỹ năng (VD: "Con có khả năng giao tiếp tự tin, biết chủ động bày tỏ nhu cầu, lắng nghe và làm theo hướng dẫn rất tốt..." hoặc "Con có kỹ năng vận động thô và tinh linh hoạt, giữ thăng bằng tốt, bật hai chân vững vàng và phối hợp tay mắt nhịp nhàng..."). Sau đó gợi ý nhẹ 1 hoạt động để ba mẹ đồng hành phát huy thêm tại nhà.`
    : '';

  const prompt = `
Bạn là chuyên gia giáo dục Tiểu học tại Hệ thống Giáo dục Tân Thời Đại, có khả năng đọc ảnh chụp/scan bài thi viết tay cực kỳ chính xác.

THÔNG TIN HỌC SINH:
- Khối/Nhóm: ${gradeName}
- Họ tên: ${studentName}
- Số báo danh (SBD) trên thư mục: ${expectedSbd}
- Môn/Nội dung: ${subjectLabel}
- Danh sách toàn bộ ${files.length} file đính kèm (đọc ĐẦY ĐỦ tất cả các trang, không bỏ sót):
${fileListText}
${rubricSection}
QUY TRÌNH BẮT BUỘC:
1. ĐỐI CHIẾU SBD VIẾT TAY TRÊN TRANG 1:
  - So khớp SBD viết tay ở trang 1 với "${expectedSbd}" (bỏ qua số 0 đứng đầu).
  - CHỈ đặt sbd_mismatch = true nếu trên phiếu CÓ GHI RÕ một số SBD khác hẳn "${expectedSbd}". Nếu ô SBD để trống, đặt sbd_on_paper = "" và sbd_mismatch = false rồi chấm bình thường.
2. ĐỌC KỸ CHỮ VIẾT TAY, NÉT BÚT CHÌ & KÝ HIỆU CHẤM CỦA GIÁO VIÊN:
  - Soi kỹ mọi nét bút chì khoanh tròn, tô màu, dấu X, dấu tick (✓) và ghi chú viết tay của giáo viên.
  - ĐẶC BIỆT LƯU Ý KÝ HIỆU "OK" CỦA GIÁO VIÊN: Khi giáo viên viết tay chữ "OK" / "Ok" / "ok" (chữ O có chữ k viết thảo đứng ngay sau), hoặc viết "Đạt", "Tốt", "Đ", hay đánh dấu tick (✓) ở một câu hỏi/phần thi (nhất là phần thi nói, nhận diện và phát âm, kể chuyện), TUYỆT ĐỐI KHÔNG ĐƯỢC NHẦM "OK" THÀNH SỐ 0. Ký hiệu "OK" nghĩa là học sinh đã làm tốt và ĐẠT TỐI ĐA ĐIỂM của câu/phần đó (ví dụ phần 3 điểm ghi "OK" thì được đủ 3 điểm).
  - Phân biệt kỹ chữ số viết tay của trẻ (số 2 với số 8, số 1 với số 7, số 4 với số 9). Đọc đúng con số thực tế con viết, tuyệt đối không tự sửa theo đáp án đúng.
3. CHẤM ĐIỂM & QUY ĐỔI THANG ĐIỂM (${subjectKey === 'KY_NANG' ? 'Không cần điểm số' : 'BẮT BUỘC trả về đúng ' + scoreScaleText}):
${subjectKey === 'KY_NANG'
    ? '   - Đọc toàn bộ dấu tick (✓) ở các mức (Tự thực hiện / Cần nhắc nhở / Cần hỗ trợ...) và dòng Minh chứng viết tay.'
    : `   - ƯU TIÊN SỐ 1: Nếu trang 1 hoặc góc trên phiếu đã có điểm tổng do giáo viên chấm (teacher_score_found = true), BẮT BUỘC kiểm tra mẫu số để quy đổi về đúng ${scoreScaleText}:
     * Nếu giáo viên ghi dạng phân số A/B (đặc biệt trên phiếu Tiếng Anh ghi kiểu 36/40, 11/40, 28/40...):
       ${isHS2021 ? '- BẮT BUỘC quy đổi về thang điểm 10 bằng công thức (A / B) * 10 (làm tròn tối đa 2 chữ số thập phân). Ví dụ: 36/40 -> 9; 11/40 -> 2.75. TUYỆT ĐỐI KHÔNG ghi 36 hay 11.' : '- BẮT BUỘC quy đổi về thang phần trăm bằng công thức (A / B) * 100. Ví dụ: 36/40 -> 90.'}
     * Nếu giáo viên đã ghi sẵn trên thang 10 (VD: 8.5 hoặc 8.5/10) thì giữ nguyên (hoặc nhân 10 nếu cần thang %).
   - ƯU TIÊN SỐ 2: Nếu ô điểm trang 1 để trống, tự chấm chi tiết từng câu đối chiếu với BAREM ĐÁP ÁN CHUẨN ở trên và cộng tổng chính xác theo ${scoreScaleText} (nhớ cộng đủ điểm tối đa cho các câu/phần giáo viên ghi "OK" / "Đạt" / "✓").`}
4. VIẾT NHẬN XÉT SƯ PHẠM:
  - TUYỆT ĐỐI KHÔNG viết lời chào phụ huynh (không viết "Chào quý phụ huynh", "Kính gửi ba mẹ"...). Đi thẳng vào nhận xét năng lực của học sinh ngay từ câu đầu tiên (VD: "Con thể hiện...", "Con có khả năng...").
  - Giọng văn tích cực, khích lệ; KHÔNG chê bai, phê bình con.
  - Mỗi nhận xét viết thành 1 đoạn văn mạch lạc, DƯỚI 250 TỪ, đủ 3 ý: (1) Khen điểm mạnh cụ thể bám sát bài làm/phiếu đánh giá, (2) Chỉ ra nhẹ nhàng điểm cần rèn thêm (nếu có), (3) Gợi ý 1-2 hoạt động thực tế để ba mẹ tương tác cùng con tại nhà.${skillCommentRule}
`;

  const parts = [{ text: prompt }];
  files.forEach((file, idx) => {
    parts.push({ text: `--- File ${idx + 1} (${file.getName()}) ---` });
    parts.push(fileToVertexPart_(file));
  });

  return buildVertexRequest_(parts, GRADING_CONFIG.VISION_MODEL, responseSchema, 8192, GRADING_CONFIG.THINKING_BUDGET);
}

/**
 * ============================================================================
 * REQUEST 2: CHẤM FILE GỘP NHIỀU MÔN (1 FILE PDF HOẶC ẢNH RỜI TRONG THƯ MỤC HS)
 * ============================================================================
 */
function buildCombinedGradingRequest_(gradeName, isHS2021, expectedSbd, studentName, files, rubricTextMap) {
  const scoreScaleText = isHS2021
    ? 'thang điểm 10 (số thực từ 0 đến 10, ví dụ: 6, 7.5 hoặc 2.75)'
    : 'thang phần trăm (số nguyên từ 0 đến 100, ví dụ: 70 cho 70%)';

  const gNorm = normalizeText_(gradeName);
  const rubricToan = rubricTextMap[`${gNorm}|TOAN`] || '';
  const rubricTV = rubricTextMap[`${gNorm}|TIENG_VIET`] || '';
  const rubricTA = rubricTextMap[`${gNorm}|TIENG_ANH`] || '';
  const rubricKN = rubricTextMap[`${gNorm}|KY_NANG`] || '';

  const baseProps = {
    sbd_on_paper: { type: 'STRING' },
    sbd_mismatch: { type: 'BOOLEAN' },
    has_toan: { type: 'BOOLEAN' },
    toan_score: { type: 'NUMBER' },
    toan_comment: { type: 'STRING' },
    has_tieng_viet: { type: 'BOOLEAN' },
    tieng_viet_score: { type: 'NUMBER' },
    tieng_viet_comment: { type: 'STRING' },
    has_tieng_anh: { type: 'BOOLEAN' },
    tieng_anh_score: { type: 'NUMBER' },
    tieng_anh_comment: { type: 'STRING' },
    has_ky_nang: { type: 'BOOLEAN' },
  };

  let requiredFields = [
    'sbd_on_paper', 'sbd_mismatch',
    'has_toan', 'toan_score', 'toan_comment',
    'has_tieng_viet', 'tieng_viet_score', 'tieng_viet_comment',
    'has_tieng_anh', 'tieng_anh_score', 'tieng_anh_comment',
    'has_ky_nang',
  ];

  if (isHS2021) {
    baseProps.nx_giao_tiep = { type: 'STRING' };
    baseProps.nx_van_dong = { type: 'STRING' };
    baseProps.nx_hop_tac = { type: 'STRING' };
    requiredFields = requiredFields.concat(['nx_giao_tiep', 'nx_van_dong', 'nx_hop_tac']);
  } else {
    baseProps.nx_ky_nang_giao_tiep = { type: 'STRING' };
    requiredFields = requiredFields.concat(['nx_ky_nang_giao_tiep']);
  }

  const responseSchema = {
    type: 'OBJECT',
    properties: baseProps,
    required: requiredFields,
  };

  const fileListText = files.map((f, idx) => `- File ${idx + 1}: ${f.getName()}`).join('\n');

  const prompt = `
Bạn là chuyên gia giáo dục Tiểu học tại Hệ thống Giáo dục Tân Thời Đại, có khả năng đọc file PDF scan gộp nhiều môn thi viết tay cực kỳ chính xác.

THÔNG TIN HỌC SINH:
- Khối/Nhóm: ${gradeName}
- Họ tên: ${studentName}
- Số báo danh (SBD) trên thư mục: ${expectedSbd}
- Giáo viên đã scan gộp các bài thi của học sinh vào ${files.length} file sau (đọc ĐẦY ĐỦ mọi trang, tự phân tách từng môn):
${fileListText}

=== BAREM ĐÁP ÁN CHUẨN CỦA ${gradeName} ===
[MÔN TOÁN]:
${rubricToan || '(Không có barem text, chấm theo thang điểm in trên đề)'}

[MÔN TIẾNG VIỆT]:
${rubricTV || '(Không có barem text, chấm theo thang điểm in trên đề)'}

[MÔN TIẾNG ANH]:
${rubricTA || '(Không có barem text, chấm theo thang điểm in trên đề)'}

[KỸ NĂNG]:
${rubricKN || '(Đọc dấu tick và ghi chú minh chứng của giáo viên)'}
==========================================

QUY TRÌNH BẮT BUỘC:
1. ĐỐI CHIẾU SBD VIẾT TAY:
  - So khớp SBD viết tay trên trang đầu các phiếu với "${expectedSbd}" (bỏ qua số 0 đứng đầu).
  - CHỈ đặt sbd_mismatch = true nếu trên phiếu CÓ GHI RÕ một số SBD khác hẳn "${expectedSbd}". Nếu ô SBD để trống, đặt sbd_on_paper = "" và sbd_mismatch = false rồi chấm bình thường.
2. TỰ PHÂN TÁCH MÔN TRONG FILE GỘP:
  - Môn nào CÓ bài làm trong file thì đặt has_... = true và chấm đầy đủ.
  - Môn nào KHÔNG CÓ trong file thì đặt has_... = false, điểm = 0, nhận xét = "".
3. ĐỌC KỸ CHỮ VIẾT TAY, KÝ HIỆU "OK" & QUY ĐỔI THANG ĐIỂM (${scoreScaleText}):
  - Soi kỹ nét bút chì khoanh tròn, tô màu, dấu X, dấu tick (✓), phân biệt rõ số 2 với số 8, số 1 với số 7, số 4 với số 9.
  - ĐẶC BIỆT LƯU Ý KÝ HIỆU "OK" CỦA GIÁO VIÊN: Khi giáo viên viết tay chữ "OK" / "Ok" / "ok" (chữ O có chữ k viết thảo đứng ngay sau), hoặc viết "Đạt", "Tốt", "Đ", hay đánh dấu tick (✓) ở một câu hỏi/phần thi (nhất là phần thi nói, nhận diện và phát âm, kể chuyện), TUYỆT ĐỐI KHÔNG ĐƯỢC NHẦM "OK" THÀNH SỐ 0. Ký hiệu "OK" nghĩa là học sinh đã làm tốt và ĐẠT TỐI ĐA ĐIỂM của câu/phần đó (ví dụ phần 3 điểm ghi "OK" thì được đủ 3 điểm).
  - ƯU TIÊN SỐ 1 (QUY ĐỔI ĐIỂM PHÂN SỐ): Nếu giáo viên đã ghi điểm tổng ở trang đầu/góc phải của môn nào (đặc biệt trên phiếu Tiếng Anh ghi dạng A/B như 36/40, 11/40, 28/40...):
    ${isHS2021 ? '* BẮT BUỘC quy đổi về thang điểm 10 bằng công thức (A / B) * 10 (làm tròn tối đa 2 chữ số thập phân). Ví dụ: 36/40 -> 9; 11/40 -> 2.75. TUYỆT ĐỐI KHÔNG ghi 36 hay 11.' : '* BẮT BUỘC quy đổi về thang phần trăm bằng công thức (A / B) * 100. Ví dụ: 36/40 -> 90.'}
  - ƯU TIÊN SỐ 2: Nếu ô điểm để trống, tự chấm từng câu theo BAREM ĐÁP ÁN CHUẨN ở trên và cộng tổng chính xác theo ${scoreScaleText}.
4. VIẾT NHẬN XÉT SƯ PHẠM CHO TỪNG MÔN & KỸ NĂNG:
  - TUYỆT ĐỐI KHÔNG viết lời chào phụ huynh (không viết "Chào quý phụ huynh", "Kính gửi ba mẹ"...). Đi thẳng vào nhận xét năng lực của học sinh ngay từ câu đầu tiên.
  - Giọng văn tích cực, khích lệ; KHÔNG chê bai, phê bình con.
  - Mỗi nhận xét viết thành 1 đoạn văn mạch lạc, DƯỚI 250 TỪ, đủ 3 ý: (1) Khen điểm mạnh cụ thể, (2) Chỉ ra nhẹ nhàng điểm cần rèn thêm (nếu có), (3) Gợi ý 1-2 hoạt động thực tế để ba mẹ tương tác cùng con tại nhà.
  - QUY TẮC BẮT BUỘC CHO CÁC CỘT KỸ NĂNG (nx_giao_tiep, nx_van_dong, nx_hop_tac, nx_ky_nang_giao_tiep):
    * TUYỆT ĐỐI KHÔNG ĐƯỢC chép nguyên văn chữ "Tự thực hiện" hay liệt kê máy móc dạng "Đi và giữ thăng bằng: Tự thực hiện. Bật bằng hai chân: Tự thực hiện...".
    * Hiểu đúng ý nghĩa: Dấu tick ở mức "Tự thực hiện" nghĩa là con làm rất tốt, chủ động và độc lập hoàn toàn mà không cần cô hỗ trợ.
    * BẮT BUỘC diễn đạt thành 1 đoạn văn nhận xét sư phạm tự nhiên, giàu tính khích lệ (VD: "Con có khả năng giao tiếp tự tin, biết chủ động bày tỏ nhu cầu, lắng nghe và làm theo hướng dẫn rất tốt..." hoặc "Con có kỹ năng vận động thô và tinh linh hoạt, giữ thăng bằng tốt, bật hai chân vững vàng và phối hợp tay mắt nhịp nhàng..."), kèm gợi ý nhẹ để ba mẹ đồng hành phát huy thêm tại nhà.
`;

  const parts = [{ text: prompt }];
  files.forEach((file, idx) => {
    parts.push({ text: `--- File gộp ${idx + 1} (${file.getName()}) ---` });
    parts.push(fileToVertexPart_(file));
  });

  return buildVertexRequest_(parts, GRADING_CONFIG.VISION_MODEL, responseSchema, 16384, GRADING_CONFIG.THINKING_BUDGET);
}

/**
 * ============================================================================
 * CHỐT ĐẠT / KHÔNG ĐẠT BẰNG LOGIC JS
 * ============================================================================
 */
function decideOverallPassFailJS_(isHS2021, results) {
  const scores = [];
  if (results.TOAN && typeof results.TOAN.score === 'number') scores.push(results.TOAN.score);
  if (results.TIENG_VIET && typeof results.TIENG_VIET.score === 'number') scores.push(results.TIENG_VIET.score);
  if (results.TIENG_ANH && typeof results.TIENG_ANH.score === 'number') scores.push(results.TIENG_ANH.score);

  if (scores.length === 0) return 'Đạt';

  const avg = scores.reduce((a, b) => a + b, 0) / scores.length;
  const threshold = isHS2021 ? GRADING_CONFIG.PASS_THRESHOLD_HS2021 : GRADING_CONFIG.PASS_THRESHOLD_KHOI1_4;
  return avg >= threshold ? 'Đạt' : 'Không đạt';
}

/**
 * ============================================================================
 * GHI KẾT QUẢ VÀO GOOGLE SHEET
 * ============================================================================
 */
function writeStudentResultsToSheet_(sheet, rowNumber, colMap, isHS2021, results, overallDecision, uploadStatusValue) {
  const writes = [];

  const setVal = (candidates, value) => {
    if (value === undefined || value === null || value === '') return;
    const idx = findColIdx_(colMap, candidates);
    if (idx !== undefined) {
      writes.push({ col: idx, value: value, label: candidates[0] });
    } else {
      Logger.log(`   ⚠️ KHÔNG TÌM THẤY CỘT: ${candidates.join(' / ')}`);
    }
  };

  const formatScore = (score) => {
    const val = clampScoreForSheet_(score, isHS2021);
    if (val === null) return '';
    return isHS2021 ? val : (val + '%');
  };

  if (results.TOAN) {
    setVal(isHS2021 ? ['diem toan (/10)', 'diem toan'] : ['toan (%)', 'diem toan'], formatScore(results.TOAN.score));
    setVal(['nx toan', 'nhan xet toan'], results.TOAN.comment);
  }
  if (results.TIENG_VIET) {
    setVal(isHS2021 ? ['diem tieng viet (/10)', 'diem tieng viet'] : ['tieng viet (%)', 'diem tieng viet'], formatScore(results.TIENG_VIET.score));
    setVal(['nx tieng viet', 'nhan xet tieng viet'], results.TIENG_VIET.comment);
  }
  if (results.TIENG_ANH) {
    setVal(isHS2021 ? ['diem tieng anh (/10)', 'diem tieng anh'] : ['tieng anh (%)', 'diem tieng anh'], formatScore(results.TIENG_ANH.score));
    setVal(['nx tieng anh', 'nhan xet tieng anh'], results.TIENG_ANH.comment);
  }
  if (results.KY_NANG) {
    if (isHS2021) {
      setVal(['nx giao tiep'], results.KY_NANG.nx_giao_tiep);
      setVal(['nx van dong'], results.KY_NANG.nx_van_dong);
      setVal(['nx ky nang hop tac', 'nx ki nang hop tac'], results.KY_NANG.nx_hop_tac);
    } else {
      setVal(['nx ki nang giao tiep', 'nx ky nang giao tiep'], results.KY_NANG.nx_ky_nang_giao_tiep);
    }
  }

  // Khớp đúng lựa chọn trong dropdown cột "Kết quả" (vd: 'Không đạt' -> 'Chưa đạt')
  const idxKetQua = findColIdx_(colMap, ['ket qua']);
  setVal(['ket qua'], resolveResultLabel_(sheet, rowNumber, idxKetQua, overallDecision));

  // Ghi trạng thái upload cuối cùng, cùng 1 lô với kết quả
  if (uploadStatusValue) setVal(['gv hoan thanh upload bai thi'], uploadStatusValue);

  writeRowCellsSafely_(sheet, rowNumber, writes);
}

/**
 * ============================================================================
 * LỚP GHI AN TOÀN: KHÔNG ĐỂ MỘT Ô DATA VALIDATION SAI LÀM HỎNG CẢ LÔ CHẤM
 * ============================================================================
 */

/** Kẹp điểm về đúng thang của khối (0-10 cho HS 2021, 0-100 cho Khối 1-4). */
function clampScoreForSheet_(rawScore, isHS2021) {
  if (rawScore === null || rawScore === undefined || rawScore === '') return null;

  let val = Number(String(rawScore).trim().replace(',', '.'));
  if (isNaN(val)) {
    Logger.log(`   ⚠️ Điểm không hợp lệ ("${rawScore}") -> bỏ qua, không ghi vào Sheet.`);
    return null;
  }

  const maxScore = isHS2021 ? 10 : 100;
  if (val < 0) val = 0;
  if (val > maxScore) {
    Logger.log(`   ⚠️ Điểm ${val} vượt thang ${maxScore} -> đã kẹp về ${maxScore}.`);
    val = maxScore;
  }
  return isHS2021 ? Math.round(val * 100) / 100 : Math.round(val);
}

/**
 * Dọn Data Validation kiểu SỐ bị đặt nhầm trên các cột nhận xét.
 * (Nguyên nhân lỗi "Nhập số từ 0 đến 10, cho phép số lẻ" khi ghi đoạn nhận xét dài.)
 */
function prepareSheetForGrading_(sheet, colMap, isHS2021, totalRows) {
  if (!totalRows || totalRows < 2) return;

  const commentColumns = isHS2021
    ? [
        ['nx toan', 'nhan xet toan'],
        ['nx tieng viet', 'nhan xet tieng viet'],
        ['nx tieng anh', 'nhan xet tieng anh'],
        ['nx giao tiep'],
        ['nx van dong'],
        ['nx ky nang hop tac', 'nx ki nang hop tac'],
      ]
    : [
        ['nx toan', 'nhan xet toan'],
        ['nx tieng viet', 'nhan xet tieng viet'],
        ['nx tieng anh', 'nhan xet tieng anh'],
        ['nx ki nang giao tiep', 'nx ky nang giao tiep'],
      ];

  const numericTypes = [
    SpreadsheetApp.DataValidationCriteria.NUMBER_BETWEEN,
    SpreadsheetApp.DataValidationCriteria.NUMBER_NOT_BETWEEN,
    SpreadsheetApp.DataValidationCriteria.NUMBER_EQUAL_TO,
    SpreadsheetApp.DataValidationCriteria.NUMBER_NOT_EQUAL_TO,
    SpreadsheetApp.DataValidationCriteria.NUMBER_GREATER_THAN,
    SpreadsheetApp.DataValidationCriteria.NUMBER_GREATER_THAN_OR_EQUAL_TO,
    SpreadsheetApp.DataValidationCriteria.NUMBER_LESS_THAN,
    SpreadsheetApp.DataValidationCriteria.NUMBER_LESS_THAN_OR_EQUAL_TO,
  ];

  const handled = {};
  for (const candidates of commentColumns) {
    const idx = findColIdx_(colMap, candidates);
    if (idx === undefined || handled[idx]) continue;
    handled[idx] = true;

    try {
      const colRange = sheet.getRange(2, idx + 1, totalRows - 1, 1);
      const rules = colRange.getDataValidations();
      let cleaned = 0;

      for (let r = 0; r < rules.length; r++) {
        const rule = rules[r][0];
        if (!rule) continue;
        if (numericTypes.indexOf(rule.getCriteriaType()) === -1) continue;
        sheet.getRange(r + 2, idx + 1).clearDataValidations();
        cleaned++;
      }

      if (cleaned > 0) {
        Logger.log(`   🧹 [${sheet.getName()}] Đã gỡ ${cleaned} Data Validation kiểu SỐ đặt nhầm trên cột nhận xét "${candidates[0]}".`);
      }
    } catch (e) {
      Logger.log(`   ⚠️ Không kiểm tra được Data Validation cột "${candidates[0]}": ${e.message}`);
    }
  }
}

/** Đổi 'Đạt' / 'Không đạt' sang đúng lựa chọn có trong dropdown của cột "Kết quả". */
function resolveResultLabel_(sheet, rowNumber, colIdx, decision) {
  if (colIdx === undefined || !decision) return decision;

  try {
    const rule = sheet.getRange(rowNumber, colIdx + 1).getDataValidation();
    if (!rule) return decision;
    if (rule.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return decision;

    const options = (rule.getCriteriaValues()[0] || []).map(o => String(o));
    if (options.length === 0) return decision;

    const target = normalizeText_(decision);
    const exact = options.filter(o => normalizeText_(o) === target)[0];
    if (exact) return exact;

    const isFail = target.indexOf('khong dat') !== -1 || target.indexOf('chua dat') !== -1;
    const matched = isFail
      ? options.filter(o => {
          const n = normalizeText_(o);
          return n.indexOf('chua dat') !== -1 || n.indexOf('khong dat') !== -1;
        })[0]
      : options.filter(o => normalizeText_(o) === 'dat')[0];

    if (matched) {
      Logger.log(`   🔁 Dòng ${rowNumber}: đổi kết quả "${decision}" -> "${matched}" cho khớp dropdown cột "Kết quả".`);
      return matched;
    }
  } catch (e) {
    Logger.log(`   ⚠️ Không đọc được dropdown cột "Kết quả": ${e.message}`);
  }

  return decision;
}

/**
 * Ghi 1 lô ô trên cùng 1 dòng. Ghi nhanh trước; nếu Data Validation chặn thì
 * ghi lại từng ô và tự gỡ rule sai ở đúng ô bị chặn (có ghi log rõ ràng).
 */
function writeRowCellsSafely_(sheet, rowNumber, writes) {
  if (!writes || writes.length === 0) return;

  writes.forEach(w => sheet.getRange(rowNumber, w.col + 1).setValue(w.value));
  try {
    SpreadsheetApp.flush();
    return;
  } catch (e) {
    Logger.log(`   ⚠️ Dòng ${rowNumber}: ghi nhanh bị Data Validation chặn (${e.message}). Chuyển sang ghi từng ô.`);
  }

  try { SpreadsheetApp.flush(); } catch (eDrain) {}

  for (const w of writes) {
    const range = sheet.getRange(rowNumber, w.col + 1);
    try {
      range.setValue(w.value);
      SpreadsheetApp.flush();
    } catch (err) {
      try { SpreadsheetApp.flush(); } catch (eDrain2) {}
      try {
        range.clearDataValidations();
        range.setValue(w.value);
        SpreadsheetApp.flush();
        Logger.log(`   🧹 Đã gỡ Data Validation sai ở ô ${range.getA1Notation()} ("${w.label}") để ghi được kết quả.`);
      } catch (err2) {
        try { SpreadsheetApp.flush(); } catch (eDrain3) {}
        Logger.log(`   ❌ Không ghi được ô ${range.getA1Notation()} ("${w.label}"): ${err2.message}`);
      }
    }
  }
}

/** Ghi 1 ô trạng thái, tự gỡ Data Validation sai nếu bị chặn. */
function setCellSafely_(sheet, rowNumber, colIdx, value) {
  if (colIdx === undefined || colIdx === null) return;
  writeRowCellsSafely_(sheet, rowNumber, [{ col: colIdx, value: value, label: 'trạng thái' }]);
}

/**
 * ============================================================================
 * HÀM HỖ TRỢ VERTEX AI & TỰ ĐỘNG NÉN ẢNH / ĐẨY PDF NẶNG QUA GCS
 * ============================================================================
 */
function fileToVertexPart_(driveFile) {
  const mime = driveFile.getMimeType();
  const fileSize = driveFile.getSize();

  // 1. Nếu là ẢNH (JPG/PNG/WEBP) > 1.5MB -> Tự động lấy bản nén sắc nét (w1600) qua Drive Thumbnail
  if (mime.startsWith('image/') && fileSize > 1.5 * 1024 * 1024) {
    try {
      const thumbUrl = `https://drive.google.com/thumbnail?id=${driveFile.getId()}&sz=w1600`;
      const resp = UrlFetchApp.fetch(thumbUrl, {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true,
      });
      if (resp.getResponseCode() === 200) {
        const blob = resp.getBlob();
        Logger.log(`   🗜️ Đã nén ảnh [${driveFile.getName()}]: ${(fileSize / 1048576).toFixed(1)}MB -> ${(blob.getBytes().length / 1024).toFixed(0)}KB`);
        return {
          inlineData: {
            mimeType: blob.getContentType() || 'image/jpeg',
            data: Utilities.base64Encode(blob.getBytes()),
          },
        };
      }
    } catch (e) {
      Logger.log(`   ⚠️ Không nén được ảnh ${driveFile.getName()}, dùng ảnh gốc: ${e.message}`);
    }
  }

  // 2. Nếu là PDF nặng (> 12MB) và đã khai báo GCS_BUCKET_NAME -> Đẩy lên GCS (hỗ trợ tới 50MB)
  if (mime === 'application/pdf' && fileSize > GRADING_CONFIG.PDF_GCS_THRESHOLD_BYTES && GRADING_CONFIG.GCS_BUCKET_NAME) {
    const gsUri = uploadDriveFileToGCS_(driveFile, GRADING_CONFIG.GCS_BUCKET_NAME);
    Logger.log(`   ☁️ Đã đẩy PDF nặng [${driveFile.getName()}] (${(fileSize / 1048576).toFixed(1)}MB) lên ${gsUri}`);
    return {
      fileData: {
        mimeType: 'application/pdf',
        fileUri: gsUri,
      },
    };
  }

  // 3. Mặc định: gửi inlineData Base64 trực tiếp
  const blob = driveFile.getBlob();
  return {
    inlineData: {
      mimeType: blob.getContentType(),
      data: Utilities.base64Encode(blob.getBytes()),
    },
  };
}

function uploadDriveFileToGCS_(driveFile, bucketName) {
  const objectName = `grading_temp/${driveFile.getId()}.pdf`;
  const url = `https://storage.googleapis.com/upload/storage/v1/b/${encodeURIComponent(bucketName)}/o?uploadType=media&name=${encodeURIComponent(objectName)}`;
  const blob = driveFile.getBlob();

  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/pdf',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
    },
    payload: blob.getBytes(),
    muteHttpExceptions: true,
  });

  const code = resp.getResponseCode();
  if (code !== 200 && code !== 201) {
    throw new Error(`Upload GCS lỗi HTTP ${code}: ${resp.getContentText().substring(0, 150)}`);
  }

  return `gs://${bucketName}/${objectName}`;
}

function buildVertexRequest_(parts, model, responseSchema, maxOutputTokens, thinkingBudget) {
  const url = `https://${GRADING_CONFIG.VERTEX_LOCATION}-aiplatform.googleapis.com/v1/projects/${GRADING_CONFIG.VERTEX_PROJECT_ID}/locations/${GRADING_CONFIG.VERTEX_LOCATION}/publishers/google/models/${model}:generateContent`;

  const resolvedThinking = (thinkingBudget !== undefined && thinkingBudget !== null)
    ? thinkingBudget
    : GRADING_CONFIG.THINKING_BUDGET;

  const bodyObj = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: {
      temperature: 0.1,
      maxOutputTokens: maxOutputTokens || 8192,
      thinkingConfig: {
        thinkingBudget: resolvedThinking,
      },
    },
  };

  if (responseSchema) {
    bodyObj.generationConfig.responseMimeType = 'application/json';
    bodyObj.generationConfig.responseSchema = responseSchema;
  }

  return {
    url: url,
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
    },
    payload: JSON.stringify(bodyObj),
    muteHttpExceptions: true,
  };
}

function executeSingleVertexRequest_(req) {
  const response = UrlFetchApp.fetch(req.url, req);
  const code = response.getResponseCode();
  if (code !== 200) {
    throw new Error(`Vertex AI HTTP ${code}: ${response.getContentText().substring(0, 200)}`);
  }
  return extractTextFromVertexResponse_(response.getContentText());
}

function extractTextFromVertexResponse_(responseText) {
  const json = JSON.parse(responseText);
  const candidate = json?.candidates?.[0];
  const textParts = (candidate?.content?.parts || [])
    .filter(p => !p.thought && p.text)
    .map(p => p.text);
  const text = textParts.join('').trim();
  if (!text) throw new Error('Vertex AI trả về rỗng.');
  return text;
}

/**
 * ============================================================================
 * CÁC HÀM TIỆN ÍCH QUÉT DRIVE (HỖ TRỢ CẢ THƯ MỤC MÔN & FILE GỘP)
 * ============================================================================
 */
function collectAllStudentFiles_(studentFolder) {
  const subjectMap = { TOAN: [], TIENG_VIET: [], TIENG_ANH: [], KY_NANG: [] };
  let looseFiles = [];
  const supportedMimes = ['image/jpeg', 'image/png', 'image/webp', 'application/pdf'];

  const directFiles = studentFolder.getFiles();
  while (directFiles.hasNext()) {
    const f = directFiles.next();
    if (!supportedMimes.includes(f.getMimeType())) continue;

    const key = classifySubjectFolder_(f.getName());
    if (key) {
      subjectMap[key].push(f);
    } else {
      looseFiles.push(f);
    }
  }

  const subFolders = studentFolder.getFolders();
  while (subFolders.hasNext()) {
    const sub = subFolders.next();
    const key = classifySubjectFolder_(sub.getName());
    const files = getAllFilesRecursive_(sub, supportedMimes);

    if (key) {
      subjectMap[key] = subjectMap[key].concat(files);
    } else {
      looseFiles = looseFiles.concat(files);
    }
  }

  Object.keys(subjectMap).forEach(k => {
    subjectMap[k].sort((a, b) => a.getName().localeCompare(b.getName(), undefined, { numeric: true }));
  });
  looseFiles.sort((a, b) => a.getName().localeCompare(b.getName(), undefined, { numeric: true }));

  return { subjectMap, looseFiles };
}

function loadRubricTextMap_(ss) {
  const map = {};
  const sheet = ss.getSheetByName(GRADING_CONFIG.RUBRIC_SHEET_NAME);
  if (!sheet) return map;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const grade = normalizeText_(data[i][0]);
    const subj = String(data[i][1] || '').trim().toUpperCase();
    const content = String(data[i][3] || '').trim();
    if (grade && subj && content) {
      map[`${grade}|${subj}`] = content;
    }
  }
  return map;
}

function buildStudentFolderMap_(gradeFolder) {
  const map = {};
  const it = gradeFolder.getFolders();
  while (it.hasNext()) {
    const folder = it.next();
    const match = folder.getName().trim().match(/^(\d+)/);
    if (match) {
      map[normalizeSbd_(match[1])] = folder;
    }
  }
  return map;
}

function buildHeaderMap_(headerRow) {
  const map = {};
  headerRow.forEach((h, i) => {
    const key = normalizeText_(h);
    if (key) map[key] = i;
  });
  return map;
}

function findColIdx_(colMap, candidates) {
  for (const c of candidates) {
    const k = normalizeText_(c);
    if (colMap[k] !== undefined) return colMap[k];
  }
  const keys = Object.keys(colMap);
  for (const c of candidates) {
    const k = normalizeText_(c);
    const found = keys.find(existing => existing.includes(k));
    if (found !== undefined) return colMap[found];
  }
  return undefined;
}

function normalizeText_(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function normalizeSbd_(sbd) {
  const s = String(sbd || '').trim().replace(/^0+/, '');
  return s === '' ? '0' : s;
}

function findSubfolderByName_(parentFolder, targetName) {
  const targetNorm = normalizeText_(targetName);
  const it = parentFolder.getFolders();
  while (it.hasNext()) {
    const f = it.next();
    if (normalizeText_(f.getName()) === targetNorm) return f;
  }
  return null;
}

function classifySubjectFolder_(name) {
  const n = normalizeText_(name);
  if (n.includes('toan') || n.includes('math')) return 'TOAN';
  if (n.includes('viet')) return 'TIENG_VIET';
  if (n.includes('anh') || n.includes('english')) return 'TIENG_ANH';
  if (n.includes('ky nang') || n.includes('ki nang') || n.includes('skill')) return 'KY_NANG';
  return null;
}

function getAllFilesRecursive_(folder, supportedMimes) {
  let result = [];
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    if (supportedMimes.includes(file.getMimeType())) {
      result.push(file);
    }
  }
  const subs = folder.getFolders();
  while (subs.hasNext()) {
    result = result.concat(getAllFilesRecursive_(subs.next(), supportedMimes));
  }
  return result;
}

/**
 * Hàm phụ dùng để chạy test riêng 1 SBD cụ thể ngay trong Apps Script
 */
function testGradeSingleSBD() {
  const targetSheetName = 'HS 2021';
  const targetSbd = '050';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(targetSheetName);
  if (!sheet) {
    Logger.log('❌ Không tìm thấy tab: ' + targetSheetName);
    return;
  }

  const rubricTextMap = loadRubricTextMap_(ss);
  const count = processGradeSheet_(sheet, rubricTextMap, Date.now(), targetSbd);

  if (count > 0) {
    Logger.log(`✅ Đã chấm test xong SBD ${targetSbd} trên tab ${targetSheetName}.`);
  } else {
    Logger.log(`⚠️ Không chấm được SBD ${targetSbd}. Kiểm tra lại xem cột "GV hoàn thành upload bài thi" đã ghi "Done" chưa nhé.`);
  }
}