// Thêm menu
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Menu')
    .addItem('Upload File TK & SBD - BC Trường', 'showUploadFileForm')
    .addItem('Edit Report', 'showEditReportForm')
    .addItem('Chuyển dữ liệu thi', 'sendInfoTracking')
    .addItem('Update BC theo môn', 'showUpdateReportBySubjectForm')
    .addToUi();
}

// Hàm gửi tin nhắn Teams
function sendTeamMessage(message, email = "", groupName = "", mention = [], maxRetries = 10, retryDelay = 6000) {
  
  let attempt = 0;

  do {
    attempt++;

    try {
      const payload = {
        "text": message,
        "title": "webhook send",
        "type": "mrkdwn",
        // "toEmail": email,
        "toEmail": 'hatv@edmicro.vn',
        // "toGroupChat": groupName,
        "toGroupChat": 'TEST BOT',
        "atMention": mention
      };

      const options = {
        "method": "post",
        "contentType": "application/json",
        "payload": JSON.stringify(payload),
        "headers": {
          "X-Internal-Key": "eH+PTeYExdH8lyccEt4rLRRLDq30y/IubalCgrCZYV8=",
          "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
          "Accept": "application/json",
          "Referer": "https://api-bot.onluyen.work",
          "Origin": "https://api-bot.onluyen.work"
        },
        "muteHttpExceptions": true
      };

      const response = UrlFetchApp.fetch(WEBHOOK_URL, options);
      const code = response.getResponseCode();

      Logger.log(`Response code: ${code} (Lần ${attempt})`);

      // Thành công nếu code 2xx
      if (code >= 200 && code < 300) {
        Logger.log(`✅ Gửi thành công đến ${email ? email : groupName} sau ${attempt} lần thử`);
        return true;   // Thành công
      } else {
        throw new Error(`HTTP Error ${code}: ${response.getContentText()}`);
      }

    } catch (e) {
      Logger.log(`❌ Lần ${attempt}/${maxRetries} thất bại: ${e.message}`);

      if (attempt < maxRetries) {
        Utilities.sleep(retryDelay);
      } else {
        // Hết số lần retry
        Logger.log(`🚨 Đã thử ${maxRetries} lần nhưng vẫn thất bại.`);
        throw new Error(`Không thể gửi thông báo sau ${maxRetries} lần thử: ${e.message}`);
      }
    }
  } while (attempt < maxRetries);

  return false;
}

// Hàm lấy dòng cuối cùng có dữ liệu của sheet
function getLastDataRowInColumn(sheet, col = 2) {
  // Lấy toàn bộ cột B (từ dòng 1 đến hết sheet)
  const colValues = sheet.getRange(1, col, sheet.getMaxRows()).getValues();
  
  for (let i = colValues.length - 1; i >= 0; i--) {
    const value = colValues[i][0];
    if (value !== "" && value !== null) {
      return i + 1;
    }
  }
  return 1;
}

// Hàm định dạng ngày
function formatDate(date, format = 'default') {
  // Chuyển đổi input thành đối tượng Date hợp lệ
  if (!(date instanceof Date)) {
    date = new Date(date);
  }

  // Kiểm tra ngày hợp lệ
  if (isNaN(date.getTime())) {
    return "Dữ liệu ngày tháng không hợp lệ!";
  }

  const daysOfWeek = ["Chủ Nhật", "Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"];
  const dayOfWeek = daysOfWeek[date.getDay()];
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();

  const hours = String(date.getHours()).padStart(2, '0');
  const minutes = String(date.getMinutes()).padStart(2, '0');
  const seconds = String(date.getSeconds()).padStart(2, '0');

  const datePart = `${day}/${month}/${year}`;
  const timePartFull = `${hours}:${minutes}:${seconds}`;
  const timePartShort = `${hours}:${minutes}`;

  switch (format) {
    case 'ddd':
    case 'ddd, dd/mm/yyyy':
      return `${dayOfWeek}, ngày ${datePart}`;

    case 'time':
    case 'Hours':
      return `${datePart} ${timePartFull}`;

    case 'ddd-time':
      return `${dayOfWeek}, ngày ${datePart} ${timePartShort}`;

    case 'default':
    case 'dd/mm/yyyy':
    default:
      return datePart;
  }
}

// Hàm chuyển đổi file từ excel sang google sheet
function convertExcelToGoogleSheets(file, targetFolId, fileName) {
  try {
    const blob = file.getBlob();

    const config = {
      title: "[Google Sheets] " + fileName,
      parents: [{ id: targetFolId }],
      mimeType: MimeType.GOOGLE_SHEETS,
    };

    const spreadsheet = Drive.Files.create(config, blob);
    Logger.log(
      `Đã chuyển đổi file thành Google Sheets với ID: ${spreadsheet.id}`
    );
    return spreadsheet.id;
  } catch (e) {
    Logger.log(`Lỗi khi chuyển đổi file: ${e.message}`);
    return null;
  }
}

/**
 * Mở Spreadsheet an toàn với retry (khắc phục lỗi transient "Service Spreadsheets failed")
 * @param {string} fileId 
 * @param {string} description - mô tả để log
 * @param {number} maxRetries 
 * @returns {Spreadsheet|null}
 */
function safeOpenSpreadsheet(fileId, description = '', maxRetries = 5) {
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      // Kiểm tra xem file có phải Google Sheet không
      const file = DriveApp.getFileById(fileId);
      if (file.getMimeType() !== MimeType.GOOGLE_SHEETS) {
        Logger.log(`${description}: File không phải Google Sheet (là ${file.getMimeType()}). Cần convert sang Google Sheet trước.`);
        return null;
      }

      const ss = SpreadsheetApp.openById(fileId);
      Logger.log(`Mở thành công ${description} (lần ${attempt})`);
      return ss;

    } catch (err) {
      Logger.log(`Lần ${attempt}/${maxRetries} - Không mở được ${description} (ID: ${fileId}): ${err.toString()}`);

      if (attempt === maxRetries) {
        Logger.log(`Đã thử ${maxRetries} lần vẫn thất bại với ${description}`);
        return null;
      }

      // Exponential backoff: chờ 1s, 2s, 4s, 8s...
      const waitTime = Math.pow(2, attempt - 1) * 1000;
      Utilities.sleep(waitTime);
    }
  }
  return null;
}

/**
 * Hàm phụ: Lấy và sắp xếp dữ liệu từ sourceSheet theo đúng cấu trúc yêu cầu
 */
function getSourceDataForCopy(sourceSheet) {
  const lastRowSource = getLastDataRowInColumn(sourceSheet);
  if (lastRowSource < 7) return [];

  const sourceData = sourceSheet.getRange(7, 1, lastRowSource - 6, sourceSheet.getLastColumn()).getValues();

  const processedData = sourceData.map(row => {
    const newRow = new Array(162).fill('');

    // copy cột A-C nguồn → B-D target
    newRow[2] = row[1];
    newRow[3] = row[2];

    // copy cột E nguồn → E target (chỉ lấy phần trước dấu '-')
    newRow[4] = row[4] ? String(row[4]).split('-')[0].trim() : '';

    // Cột F - Môn tự chọn (sẽ được cập nhật sau khi merge)
    newRow[5] = 'Tự chọn 1';

    // copy cột G-L nguồn → G-L target
    for (let i = 6; i <= 11; i++) {
      newRow[i] = row[i] != null ? row[i] : '';
    }

    // Copy từ cột N (index 13) trở đi
    for (let i = 12; i < newRow.length; i++) {
      newRow[i] = (i < row.length && row[i+1] != null) ? row[i+1] : '';
    }

    return newRow;
  });

  return processedData;
}

/**
 * Hàm phụ: Merge dữ liệu khi có môn tự chọn trùng
 * - So sánh theo cột C (index 2)
 * - Nếu trùng tài khoản (cột C) và điểm mới (cột L?) tốt hơn → thay thế + ghi "Tự chọn X"
 * - Nếu chưa có → thêm mới
 */
function mergeDuplicateStudentData(existingData, newData, currentCount) {
  const result = [...existingData]; // copy dữ liệu cũ
  const colCIndex = 2; // cột C (index bắt đầu từ 0)
  const selfSelectCol = 5;

  newData.forEach(newRow => {
    const studentKey = newRow[colCIndex]; // giá trị cột C để nhận diện học sinh
    if (!studentKey) return;

    let found = false;

    for (let i = 0; i < result.length; i++) {
      if (result[i][colCIndex] === studentKey) {
        found = true;
        // So sánh cột L
        const colLIndex = 11; // ví dụ: điều chỉnh theo thực tế của bạn
        const oldScore = parseFloat(result[i][colLIndex]) || 0;
        const newScore = parseFloat(newRow[colLIndex]) || 0;

        if (newScore > oldScore || oldScore === 0) {
          // Thay thế dữ liệu mới
          newRow[selfSelectCol] = `Tự chọn ${currentCount + 1}`; // Ghi nhãn Tự chọn
          result[i] = [...newRow];
        }
        break;
      }
    }

    if (!found) {
      // Thêm học sinh mới vào cuối
      const newRowCopy = [...newRow];
      newRowCopy[selfSelectCol] = `Tự chọn ${currentCount + 1}`;
      result.push(newRowCopy);
    }
  });

  return result;
}

// Hàm lấy dòng cuối cùng có dữ liệu của sheet
function getLastDataRowInColumn(sheet, col = 2) {
  // Lấy toàn bộ cột B (từ dòng 1 đến hết sheet)
  const colValues = sheet.getRange(1, col, sheet.getMaxRows()).getValues();
  
  for (let i = colValues.length - 1; i >= 0; i--) {
    const value = colValues[i][0];
    if (value !== '' && value !== null) {
      return i + 1;
    }
  }
  return 1;
}

/**
 * Tính điểm cho câu Đúng/Sai dựa trên số ý đúng.
 * @param {number} soYDung - Số ý đúng (0-4)
 * @param {number} diem    - Điểm tối đa của câu hỏi
 * @returns {number}
 */
function _tinhDiemDS(soYDung, diem) {
  switch (soYDung) {
    case 1: return 0.1  * diem;
    case 2: return 0.25 * diem;
    case 3: return 0.5  * diem;
    case 4: return diem;
    default: return 0;
  }
}