/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Word */

// ===== API Configuration =====
// Cấu hình endpoint LM Studio API
const API_CONFIG = {
  // Base URL for Ollama local LLM
  baseUrl: 'http://localhost:11434',
  endpoint: '/api/generate',
  maxTokens: 200,
  temperature: 0.7,
  modelName: 'coney_/gpt-oss_claude-sonnet4.6',
};

console.log("📌 taskpane.js loaded");
console.log("🔗 API Endpoint:", `${API_CONFIG.baseUrl}${API_CONFIG.endpoint}`);

// Check if Office object exists
if (typeof Office === "undefined") {
  console.error("❌ Office object not found - Office.js CDN might not have loaded");
  document.body.innerHTML = "❌ Error: Office JavaScript API not loaded";
} else {
  console.log("✓ Office object found");
}

Office.onReady((info) => {
  console.log("✓ Office.onReady called, host:", info.host);

  if (info.host === Office.HostType.Word) {
    console.log("✓ Host is Word");

    try {
      const sideloadMsg = document.getElementById("sideload-msg");
      const appBody = document.getElementById("app-body");
      const generateBtn = document.getElementById("generate-btn");
      const insertApiBtn = document.getElementById("insert-api-btn");

      if (!sideloadMsg || !appBody || !generateBtn || !insertApiBtn) {
        console.error("❌ Missing HTML elements:", {
          sideloadMsg: !!sideloadMsg,
          appBody: !!appBody,
          generateBtn: !!generateBtn,
          insertApiBtn: !!insertApiBtn
        });
        return;
      }

      sideloadMsg.style.display = "none";
      appBody.style.display = "block";

      // Setup event listeners
      generateBtn.addEventListener("click", generateContent);
      insertApiBtn.addEventListener("click", insertWithAPI);

      // Unicode focus stabilization
      setupInputStabilizer(document.getElementById("user-input"));

      // Tự động thử kết nối khi khởi động
      setTimeout(insertWithAPI, 1000);

      console.log("✓ UI initialized successfully");
    } catch (error) {
      console.error("❌ Error in Office.onReady:", error);
    }
  } else {
    console.log("⚠️ Host is not Word:", info.host);
  }
});

/**
 * Ổn định ô nhập liệu cho IE11 Unicode (Gõ tiếng Việt)
 */
function setupInputStabilizer(textarea) {
  if (!textarea) return;

  let isComposing = false;

  textarea.addEventListener("compositionstart", function () {
    isComposing = true;
    console.log("⌨ Composition started (Vietnamese typing)");
  });

  textarea.addEventListener("compositionend", function () {
    isComposing = false;
    console.log("⌨ Composition ended");
  });

  // Ngăn chặn việc mất focus bất ngờ trong IE11 khi đang gõ dấu
  textarea.addEventListener("blur", function (e) {
    if (isComposing) {
      console.warn("⚠️ Focus lost during composition! Re-focusing...");
      setTimeout(function () {
        textarea.focus();
      }, 0);
    }
  });
}


async function generateContent() {
  console.log("🔄 generateContent called");

  const textareaInput = document.getElementById("user-input").value.trim();

  Word.run(async (context) => {
    try {
      console.log("✓ Word.run started");

      // Lấy văn bản đang được bôi đen trong Word
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();

      const selectedText = selection.text.trim();

      // Ưu tiên dùng văn bản bôi đen trong Word, nếu không có thì dùng textarea
      const userInput = selectedText || textareaInput;

      if (!userInput) {
        showStatus("Vui lòng bôi đen văn bản trong Word hoặc dán nội dung vào ô nhập liệu.", "error");
        return;
      }

      // Sử dụng Chat Completions API (khuyên dùng cho LM Studio mới)
      const chatUrl = `${API_CONFIG.baseUrl}/api/generate`;
      console.log("📝 Calling Chat API:", chatUrl);
      console.log(`📝 Prompt (Length: ${userInput.length}):`, userInput.substring(0, 50) + '...');

      showStatus("⏳ Đang gọi AI...", "info");

      const result = await makeRequest('POST', chatUrl, {
        model: API_CONFIG.modelName,
        prompt: userInput,
        max_tokens: API_CONFIG.maxTokens,
        temperature: API_CONFIG.temperature,
        stream: false
      });
      let content;
      if (result.response) {
        content = result.response;
      } else if (result.choices && result.choices.length > 0) {
        content = result.choices[0].message.content || result.choices[0].text;
      } else if (result.raw) {
        content = result.raw;
      } else {
        throw new Error('API returned unexpected format');
      }
      console.log("📄 Content found:", !!content);


      if (!content) {
        console.error("❌ Full response from API:", JSON.stringify(result));
        throw new Error('API không trả về nội dung (Hoặc thời gian tạo văn bản vượt quá quy định)');
      }

      // Chèn text vào document (chỉ chèn nội dung content cuối cùng)
      const body = context.document.body;
      body.insertParagraph("\n--- Kết quả từ AI ---\n" + content, Word.InsertLocation.end);

      await context.sync();
      showStatus("✓ Nội dung đã được chèn thành công!", "success");

    } catch (error) {
      console.error('❌ Lỗi khi gọi API:', error);
      showStatus(`Lỗi: ${error.message}<br/><small>Thử nhấn <b>"Thử kết nối"</b> để cập nhật model mới nhất.</small>`, "error");
    }
  });
}

/**
 * Hiển thị thông báo lên UI thay thế cho alert()
 */
function showStatus(message, type) {
  const statusMsg = document.getElementById("status-msg");
  if (!statusMsg) return;

  if (type === "success") {
    statusMsg.style.color = "green";
    statusMsg.style.backgroundColor = "#dff6dd";
  } else if (type === "error") {
    statusMsg.style.color = "red";
    statusMsg.style.backgroundColor = "#fde7e9";
  } else {
    statusMsg.style.color = "black";
    statusMsg.style.backgroundColor = "#f0f0f0";
  }

  statusMsg.innerHTML = message;
  statusMsg.style.padding = "10px";
  statusMsg.style.border = "1px solid #ccc";
  statusMsg.style.marginTop = "10px";
  statusMsg.style.borderRadius = "4px";
}

/**
 * Lấy dữ liệu từ API và hiển thị
 */
function insertWithAPI() {
  console.log('🔌 Starting Ollama API test...');
  const statusMsg = document.getElementById("status-msg");
  statusMsg.innerHTML = "⏳ Đang kết nối thử...";

  const chatUrl = `${API_CONFIG.baseUrl}/api/generate`;
  makeRequest('POST', chatUrl, {
    model: API_CONFIG.modelName,
    prompt: 'Hello world',
    max_tokens: API_CONFIG.maxTokens,
    temperature: API_CONFIG.temperature
  })
    .then(data => {
      console.log("✅ Ollama connection successful!");
      showStatus(`✅ Kết nối thành công!<br/>Endpoint: ${chatUrl}`, "success");
    })
    .catch(error => {
      console.error('❌ Ollama test failed:', error.message);
      showStatus(`❌ Lỗi kết nối: ${error.message}<br/><small>🔍 Kiểm tra:<br/>
        • Ollama đang chạy trên: ${chatUrl}<br/>
        • Đảm bảo endpoint đúng và đang lắng nghe.</small>`, "error");
    });
}

/**
 * Helper hàm để gửi HTTP request
 */
function makeRequest(method, url, data) {
  return new Promise((resolve, reject) => {
    console.log(`📞 [${method}] Starting request to: ${url}`);

    // Create XMLHttpRequest
    const xhr = new XMLHttpRequest();

    // Simple event handler
    xhr.onload = function () {
      console.log(`📄 Response body:`, xhr.responseText);
      if (xhr.status >= 200 && xhr.status < 300) {
        try {
          const response = xhr.responseText;
          if (response.trim() === '') {
            resolve({ success: true });
          } else {
            try {
              resolve(JSON.parse(response));
            } catch (e) {
              // If response is not valid JSON, return raw text
              resolve({ raw: response });
            }
          }
        } catch (e) {
          reject(new Error(`JSON parse error: ${e.message}`));
        }
      } else {
        // Log chi tiết lỗi 400/500
        console.error(`❌ [${method}] Lỗi HTTP ${xhr.status} tại ${url}:`, xhr.responseText);
        let errorMsg = `HTTP ${xhr.status}: ${xhr.statusText || 'Bad Request'}`;
        try {
          const errorJson = JSON.parse(xhr.responseText);
          if (errorJson.error && errorJson.error.message) {
            errorMsg = errorJson.error.message;
          }
        } catch (e) { }
        reject(new Error(`${errorMsg} (URL: ${url})`));
      }
    };

    xhr.onerror = function () {
      console.error(`❌ [${method}] Network error`);
      reject(new Error('Network error'));
    };

    xhr.ontimeout = function () {
      console.error(`❌ [${method}] Timeout`);
      reject(new Error('Timeout'));
    };

    // Open and send
    try {
      // QUAN TRỌNG CHO IE11/WORD 2019: 
      // Phải gọi .open() TRƯỚC khi gán .timeout và các thuộc tính khác.
      xhr.open(method, url, true);

      xhr.timeout = 600000;

      if (data) {
        xhr.setRequestHeader('Content-Type', 'application/json');
      }
      // Đảm bảo Ollama nhận diện đúng client
      xhr.setRequestHeader('Accept', 'application/json');

      if (method === 'GET') {
        xhr.send();
      } else {
        xhr.send(data ? JSON.stringify(data) : null);
      }
    } catch (e) {
      console.error(`❌ Request setup error: ${e.message}`);
      // Thông báo chi tiết nếu gặp lỗi Mixed Content (HTTPS vs HTTP)
      if (e.name === 'SecurityError' || e.message.indexOf('Access is denied') !== -1) {
        reject(new Error('Lỗi bảo mật (Mixed Content). Word (HTTPS) không cho phép gọi API (HTTP). Bạn hãy chạy Word Online hoặc dùng proxy HTTPS cho Ollama.'));
      } else {
        reject(new Error(`Cấu hình request thất bại: ${e.message}`));
      }
    }
  });
}
