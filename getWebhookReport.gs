function getReportSchool(fileName, contents, sheetId, worksheetId, cellAddress) {
  const today = new Date();
  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, '0');
  const day = String(today.getDate()).padStart(2, '0');
  const hours = String(today.getHours()).padStart(2, '0');
  const minutes = String(today.getMinutes()).padStart(2, '0');
  const seconds = String(today.getSeconds()).padStart(2, '0');

  // Tạo fileName mặc định nếu không được cung cấp hoặc rỗng
  if (!fileName || fileName.trim() === '') {
    fileName = `Report_${year}-${month}-${day}_${hours}-${minutes}-${seconds}.xlsx`;
  } else {
    fileName = `Report_${fileName.trim()}`;
  }

  const payload = {
    "fileName": fileName,
    "contents": contents,
    "sheetId":sheetId,
    "worksheetId":worksheetId,
    "cellAddress": cellAddress
  };

  const options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "headers": {
      "x-api-key": "qJCvcIqpnyR3cjQz89ao18iPfU0k9r2O"
    },
    "muteHttpExceptions": true
  };

  try {
    const response = UrlFetchApp.fetch(WEB_HOOK_URL_SCHOOL, options);
    const statusCode = response.getResponseCode();  // Lấy mã HTTP
    const resultText = response.getContentText();

    // Log đầy đủ để debug
    Logger.log(`HTTP Status: ${statusCode}`);
    Logger.log(`Response body: ${resultText}`);

    // Chỉ parse JSON nếu status là 200 và có vẻ là JSON
    if (statusCode === 200) {
      try {
        const resultJson = JSON.parse(resultText);
        return resultJson;
      } catch (parseError) {
        Logger.log(`Response không phải JSON hợp lệ dù status 200: ${parseError}`);
        return { error: "Invalid JSON response", raw: resultText };
      }
    } else {
      // Lỗi từ server (401, 400, 500, v.v.)
      Logger.log(`Lỗi HTTP ${statusCode}: ${resultText}`);
      return { error: `HTTP ${statusCode}`, message: resultText };
    }

  } catch (e) {
    Logger.log(`Lỗi khi gọi API báo cáo: ${e.toString()}`);
    return { error: "Exception", message: e.toString() };
  }
}

function getReportKhaoThi(examCode, listQuestions) {
  const today = new Date();

  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, '0');
  const day = String(today.getDate()).padStart(2, '0');
  const hours = String(today.getHours()).padStart(2, '0');
  const minutes = String(today.getMinutes()).padStart(2, '0');
  const seconds = String(today.getSeconds()).padStart(2, '0');

  
  const fileName = `Report_${examCode.trim().replace(/\s+/g, "_")}_${year}-${month}-${day}_${hours}-${minutes}-${seconds}.xlsx`;

  const payload = {
    "fileName": fileName,
    "examCode": examCode,
    "listQuestions": listQuestions
  };
  
  const options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "headers": {
      "x-api-key": "qJCvcIqpnyR3cjQz89ao18iPfU0k9r2O"
    },
    "muteHttpExceptions": true
  };

  try {
    const response = UrlFetchApp.fetch(WEB_HOOK_URL_KHAO_THI, options);
    const statusCode = response.getResponseCode();  // Lấy mã HTTP
    const resultText = response.getContentText();

    // Log đầy đủ để debug
    Logger.log(`HTTP Status: ${statusCode}`);
    Logger.log(`Response body: ${resultText}`);

    // Chỉ parse JSON nếu status là 200 và có vẻ là JSON
    if (statusCode === 200) {
      try {
        const resultJson = JSON.parse(resultText);
        return resultJson;
      } catch (parseError) {
        Logger.log(`Response không phải JSON hợp lệ dù status 200: ${parseError}`);
        return { error: "Invalid JSON response", raw: resultText };
      }
    } else {
      // Lỗi từ server (401, 400, 500, v.v.)
      Logger.log(`Lỗi HTTP ${statusCode}: ${resultText}`);
      return { error: `HTTP ${statusCode}`, message: resultText };
    }

  } catch (e) {
    Logger.log(`Lỗi khi gọi API báo cáo: ${e.toString()}`);
    return { error: "Exception", message: e.toString() };
  }
}