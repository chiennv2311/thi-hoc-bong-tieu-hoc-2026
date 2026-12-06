/**
 * Gọi API Gemini qua endpoint của Vertex AI một cách an toàn.
 * Đây là hàm dùng chung cho tất cả các yêu cầu tạo văn bản.
 * @param {string} prompt - Nội dung câu lệnh gửi cho Gemini.
 * @param {string} model - Tên model muốn sử dụng (ví dụ: "gemini-2.5-flash-lite").
 * @returns {string} - Văn bản do Gemini tạo ra.
 */
function callVertexAIGemini_(prompt, model) {
  const PROJECT_ID = "gen-lang-client-0438581918";
  const LOCATION = "us-central1";

  const url = `https://${LOCATION}-aiplatform.googleapis.com/v1/projects/${PROJECT_ID}/locations/${LOCATION}/publishers/google/models/${model}:generateContent`;

  const payload = JSON.stringify({
    contents: [{
      "role": "user",
      "parts": [{ "text": prompt }]
    }]
  });

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      "Authorization": "Bearer " + ScriptApp.getOAuthToken()
    },
    payload: payload,
    muteHttpExceptions: true // Bắt lỗi thủ công để có log chi tiết
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode !== 200) {
      Logger.log(`❌ Lỗi Vertex AI API - Model: ${model} - HTTP Status: ${responseCode}. Response: ${responseText}`);
      return `Lỗi từ API với model ${model}, không thể nhận đề xuất.`;
    }

    const json = JSON.parse(responseText);
    if (!json.candidates || json.candidates.length === 0) {
      Logger.log(`❌ Lỗi Vertex AI API - Không có nội dung trả về. Response: ${JSON.stringify(json)}`);
      return "Không có nội dung trả về từ Gemini.";
    }
    return json.candidates[0]?.content?.parts?.[0]?.text?.trim() || "Không có đề xuất.";
  } catch (e) {
    Logger.log("❌ Lỗi nghiêm trọng khi gọi Vertex AI API: " + e.toString());
    return "Lỗi hệ thống khi kết nối tới Gemini.";
  }
}


/**
 * Hàm dùng để test nhanh các model khác nhau thông qua hàm callVertexAIGemini_ sẵn có.
 */
function testMyGeminiModel() {
  const MODEL_TO_TEST = "gemini-2.5-flash"; 
  
  // Prompt test ngắn gọn
  const testPrompt = "Xin chào! Bạn có thể giúp mình dự báo thời tiết Hà Nội tối nay được không?";

  Logger.log(`🚀 [START TEST] Đang gửi yêu cầu tới model: "${MODEL_TO_TEST}"...`);
  Logger.log(`📝 Câu lệnh (Prompt): "${testPrompt}"`);
  Logger.log("--------------------------------------------------");

  // Gọi trực tiếp hàm sẵn có của dự án
  const result = callVertexAIGemini_(testPrompt, MODEL_TO_TEST);

  Logger.log("--------------------------------------------------");
  Logger.log(`📌 KẾT QUẢ TRẢ VỀ:`);
  Logger.log(result);
  Logger.log("🏁 [END TEST]");
}