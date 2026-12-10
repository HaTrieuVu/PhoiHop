/**
- Chuyển thông tin kỳ thi từ sheet nguồn sang sheet theo dõi
- Chỉ chuyển các dòng thỏa mãn: Chuyển Data (W) = "Sẵn sàng chuyển" và Check create (AB) = true
 */
function sendInfoTracking() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sourceSheet = ss.getSheetById(DATA_EXAMS_SHEET_ID);
  const targetSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID);

  if (!sourceSheet || !targetSheet) {
    throw new Error("Không tìm thấy sheet nguồn hoặc sheet đích với ID đã khai báo");
  }

  const targetSheetLastRow = getLastDataRowInColumn(targetSheet);
  const rowNumber = targetSheetLastRow + 1;

  const dataMessage = [];
  let mentionList = [];

  // SpreadsheetApp.flush(); // Đảm bảo công thức QUERY/IMPORTRANGE tính toán xong trước khi đọc
  const data = sourceSheet.getDataRange().getValues();
  const rowsToAppend = [];
  const transferredIds = [];

  // Đọc sẵn dữ liệu sheet đích đến cột AB (index 27: Trạng thái cấu hình chính thức)
  const targetData = targetSheetLastRow > 0
    ? targetSheet.getRange('A1:AB' + targetSheetLastRow).getValues()
    : [];

  // Bắt đầu từ dòng 2 (bỏ header)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    // Dừng nếu cột B (Mã công việc - index 1) trống
    if (!row[1]) break;

    const statusW  = String(row[22] || '').trim(); // Cột W - Chuyển Data
    const statusAB = row[27];                       // Cột AB - Check create

    // Chấp nhận cả boolean true lẫn chuỗi "TRUE" (do QUERY/IMPORTRANGE trả về)
    const isChecked = (statusAB === true || String(statusAB).trim().toUpperCase() === "TRUE");

    // Điều kiện lọc chính
    if (statusW !== "Sẵn sàng chuyển" || !isChecked) {
      continue;
    }

    // Tính dữ liệu mockExamDate (Giờ thi tại cột T [index 19] của dòng Sub có Parent [index 2] === row[1])
    let mockExamDate = '';
    const currentExamId = row[1]; // Cột B - Mã công việc

    for (let j = 1; j < data.length; j++) {
      if (j === i) continue;
      const checkRow = data[j];
      if (checkRow[2] === currentExamId) {
        mockExamDate = checkRow[19]; // Cột T - Giờ thi
        break;
      }
    }

    if (!mockExamDate) {
      Logger.log(`Không tìm thấy mockExamDate cho Exam ID: ${currentExamId}`);
    }

    const processedRow = processExamRow(row, rowNumber + rowsToAppend.length, dataMessage, mentionList, mockExamDate, targetData);
    if (processedRow) {
      rowsToAppend.push(processedRow);
      transferredIds.push(row[1]);
    }
  }

  if (rowsToAppend.length === 0) {
    Logger.log("Không tìm thấy dòng nào thỏa mãn điều kiện chuyển.");
    return;
  }

  if (dataMessage.length) {
    sendTeamsMessageAsignToManager(mentionList, dataMessage);
  }

  appendToTargetSheet(targetSheet, rowsToAppend);
  SpreadsheetApp.flush();
  Logger.log(`Đã chuyển thành công ${rowsToAppend.length} dòng dữ liệu`);

  // Cập nhật trạng thái "Đã chuyển" ở file quản lý
  if (transferredIds.length > 0) {
    updateStatusInManagerFile(transferredIds);
  }
}

/**
- Xử lý một dòng dữ liệu thỏa mãn điều kiện
- @param {Array} row - Dòng dữ liệu từ sheet nguồn
- @param {number} rowNumber - Số thứ tự dòng
- @returns {Array|null} Dòng dữ liệu mới hoặc null nếu lỗi nghiêm trọng
 */
function processExamRow(row, rowNumber, dataMessage, mentionList, mockExamDate, targetData) {
  try {
    const startDate = row[17]; // Cột R (index 17) - Start date
    let deadline = new Date(startDate);
    deadline.setDate(deadline.getDate() - 3);

    const today = new Date();
    today.setHours(0, 0, 0, 0);
    deadline = new Date(Math.max(deadline.getTime(), today.getTime()));

    // Tạo file quản lý ID từ template
    const { fileId, fileUrl } = createIdManagerFile(row);

    // Mở spreadsheet vừa tạo để chỉnh sửa
    const newSS = SpreadsheetApp.openById(fileId);
    const mainSheet = newSS.getSheets()[0];

    // Phân quyền editor: Cột Y (index 24) - Email assigner
    addEditorsToFile(fileId, row[24]);

    // Xử lý danh sách môn học: Cột L (index 11) - Môn thi
    processSubjects(mainSheet, row[11]);

    // Xử lý các khối lớp: Cột K (index 10) - Khối lớp
    processGrades(newSS, mainSheet, row[10]);

    // Xử lý thời gian xuất báo cáo: Cột T (index 19) - Giờ thi
    const rawExamTime = String(row[19] || '');
    const exportReportTimes = formatExportReportTimes(rawExamTime);

    // Cột AA (index 26) - Họ tên trưởng phòng bộ phận phụ trách đề
    const newMentionList = String(row[26] || '')
      .split(',')
      .map(s => s.trim())
      .filter(s => s);

    const uniqueMentions = new Set([...mentionList, ...newMentionList]);
    mentionList.length = 0;
    uniqueMentions.forEach(item => mentionList.push(item));

    const schoolId     = row[28]; // Cột AC (index 28) - ID trường
    const examType     = row[4];  // Cột E (index 4)   - Loại công việc
    const examCategory = row[12]; // Cột M (index 12)  - Đề (Onluyen / Trường)

    const filterOldFileID = targetData.filter(r => {
      if (r[2] !== schoolId) return false;       // Cột C (index 2): ID trường
      if (r[12] !== 'Onluyen') return false;     // Cột M (index 12): Đề
      if (r[27] !== 'Done') return false;        // Cột AB (index 27): Trạng thái cấu hình chính thức

      if (examType === 'Thi đánh giá năng lực') {
        return r[5] === 'Thi đánh giá năng lực'; // Cột F (index 5): Loại kỳ thi
      } else {
        return r[5] !== 'Thi đánh giá năng lực';
      }
    });

    const oldExamFileID = filterOldFileID
      .map(r => {
        const firstExamDate = String(r[9] || '') // Cột J (index 9): Ngày - giờ thi
          .split('\n')
          .flatMap(s => s.split(','))
          .map(s => s.trim())
          .filter(s => s)[0] || '';
        return `<a href='${r[16]}'>Ngày thi: ${firstExamDate}</a>`; // Cột Q (index 16): Link ID
      })
      .join('<br>');

    if (examCategory === 'Onluyen') {
      const rowMessage = {
        schoolName: row[7],      // Cột H (index 7) - Trường
        grade: row[10],          // Cột K (index 10) - Khối lớp
        subject: row[11],        // Cột L (index 11) - Môn thi
        examDateTime: rawExamTime.split('\n').map(s => s.trim()).filter(s => s)[0] || '',
        deadline: deadline,
        fileManagerId: fileUrl,
        examType: examType,
        oldExamFileID: oldExamFileID
      };

      dataMessage.push(rowMessage);
    }

    // Tạo dòng dữ liệu mới cho sheet đích (bắt đầu ghi từ cột B)
    return [
      row[1],               // Cột B (1): ID kỳ thi (Mã công việc)
      schoolId,             // Cột C (2): ID trường
      row[7],               // Cột D (3): Trường
      row[6],               // Cột E (4): Khu vực
      examType,             // Cột F (5): Loại kỳ thi (Loại công việc)
      row[11],              // Cột G (6): Môn thi
      row[10],              // Cột H (7): Khối
      mockExamDate,         // Cột I (8): Ngày - giờ thi thử
      row[19],              // Cột J (9): Ngày - giờ thi
      '',                   // Cột K (10): Thời gian kết thúc bài thi
      row[13],              // Cột L (11): Hình thức thi (cột N ở DATA thi)
      examCategory,         // Cột M (12): Đề (Onluyen / Trường)
      deadline,             // Cột N (13): Deadline
      row[25],              // Cột O (14): Link đề gốc (cột Z ở DATA thi)
      "",                   // Cột P (15): ID kỳ thi cấu hình
      fileUrl,              // Cột Q (16): Link ID (URL file quản lý ID)
      fileId,               // Cột R (17): ID file
      exportReportTimes,    // Cột S (18): Ngày giờ xuất BC
      row[8],               // Cột T (19): Kinh doanh (B2B)
      '',                   // Cột U (20): Tên nhóm kinh doanh
      '',                   // Cột V (21): Tự chọn
      '',                   // Cột W (22): DS Môn đã xuất BC
      '',                   // Cột X (23): TT xuất BC
      'Chưa có',            // Cột Y (24): Trạng thái ID
      'Chờ',                // Cột Z (25): Trạng thái check đề
      'Chờ ID',             // Cột AA (26): Trạng thái cấu hình thi Test
      'Chờ ID',             // Cột AB (27): Trạng thái cấu hình chính thức
      'Chờ',                // Cột AC (28): Báo cáo
      ''                    // Cột AD (29): Gửi thông tin cấu hình
    ];
  } catch (error) {
    Logger.log(`Lỗi xử lý dòng ${rowNumber}: ${error.message}`);
    return null;
  }
}

/**
- Tạo file copy từ template quản lý ID kỳ thi và cấp quyền Editor cho Service Account
- @returns {{fileId: string, fileUrl: string}}
 */
function createIdManagerFile(row) {
  const folder = DriveApp.getFolderById(ID_FOLDER_ID_MANAGER);
  const template = DriveApp.getFileById(ID_FILE_ID_MANAGER_TEMPLATE);

  const examName = row[7] || "Unknown"; // Cột H (index 7) - Tên trường
  const examDate = row[17] ? new Date(row[17]).toLocaleDateString('vi-VN') : "Unknown"; // Cột R (index 17) - Start date
  const newFileName = `File ID _ ${examName} _ ${examDate}`;

  const newFile = template.makeCopy(newFileName, folder);
  newFile.moveTo(folder);

  // Cấp quyền Editor cho Service Account
  const serviceAccountEmail = "zalo-bot@zalo-bot-504707.iam.gserviceaccount.com";
  newFile.addEditor(serviceAccountEmail);

  return {
    fileId: newFile.getId(),
    fileUrl: newFile.getUrl()
  };
}

/**
- Thêm danh sách editor vào file
- @param {string} fileId 
- @param {string} editorsRaw - chuỗi email cách nhau dấu phẩy
 */
function addEditorsToFile(fileId, editorsRaw) {
  if (!editorsRaw) return;

  const file = DriveApp.getFileById(fileId);
  const emails = String(editorsRaw)
    .split(',')
    .map(e => e.trim())
    .filter(e => e && /\S+@\S+\.\S+/.test(e));

  emails.forEach(email => {
    try {
      file.addEditor(email);
    } catch (err) {
      Logger.log(`Không thêm được quyền editor cho ${email}: ${err.message}`);
    }
  });
}

/**
- Xử lý danh sách môn học → ghi vào các cột 1, 5, 9, 13,...
- @param {Sheet} sheet 
- @param {string} subjectsRaw 
 */
function processSubjects(sheet, subjectsRaw) {
  if (!subjectsRaw) return;

  const subjects = String(subjectsRaw)
    .split(',')
    .map(s => s.trim())
    .filter(s => s);

  subjects.forEach((subject, index) => {
    const col = 4 * index + 1;
    sheet.getRange(1, col).setValue(subject);
  });

  if (subjects.length > 0) {
    const lastUsedCol = 4 * subjects.length;
    const maxCols = sheet.getMaxColumns();
    if (lastUsedCol < maxCols) {
      sheet.deleteColumns(lastUsedCol + 1, maxCols - lastUsedCol);
    }
  }
}

/**
- Xử lý khối lớp: đổi tên sheet đầu + copy sheet cho các khối còn lại
- @param {Spreadsheet} ss 
- @param {Sheet} firstSheet 
- @param {string} gradesRaw 
 */
function processGrades(ss, firstSheet, gradesRaw) {
  if (!gradesRaw) return;

  const grades = String(gradesRaw)
    .split(',')
    .map(g => g.trim())
    .filter(g => g);

  if (grades.length === 0) return;

  firstSheet.setName("Khối " + grades[0]);

  for (let i = 1; i < grades.length; i++) {
    const copied = firstSheet.copyTo(ss);
    copied.setName("Khối " + grades[i]);
  }
}

/**
- Format lại chuỗi thời gian xuất báo cáo (cột T)
- Thêm 30 phút vào giờ kết thúc của khung giờ CUỐI CÙNG
 */
function formatExportReportTimes(rawTimes) {
  if (!rawTimes) return "";

  const lines = String(rawTimes).split('\n')
    .map(line => line.trim())
    .filter(line => line);

  if (lines.length === 0) return "";

  const lastLine = lines[lines.length - 1];
  const parts = lastLine.split(',').map(p => p.trim());

  if (parts.length < 2) return "Định dạng không hợp lệ";

  const dateStr = parts[0];
  const timeRange = parts[1];

  const endTimeStr = timeRange.split('-')[1]?.trim().replace('h', ':') || '';
  if (!endTimeStr) return "Không tìm thấy giờ kết thúc";

  const [day, month, year] = dateStr.split('/').map(Number);
  const [hour, minute] = endTimeStr.split(':').map(Number);

  if ([day, month, year, hour, minute].some(isNaN)) {
    return "Lỗi định dạng";
  }

  const dateObj = new Date(year, month - 1, day, hour, minute);
  dateObj.setMinutes(dateObj.getMinutes() + 30);

  const formattedDate = [
    String(dateObj.getDate()).padStart(2, '0'),
    String(dateObj.getMonth() + 1).padStart(2, '0'),
    dateObj.getFullYear()
  ].join('/');

  const formattedTime = [
    String(dateObj.getHours()).padStart(2, '0'),
    String(dateObj.getMinutes()).padStart(2, '0'),
    String(dateObj.getSeconds()).padStart(2, '0')
  ].join(':');

  return `${formattedDate} ${formattedTime}`;
}

/**
- Gửi thông báo Teams cho trưởng phòng / quản lý khi có kỳ thi được chuyển sang theo dõi
 */
function sendTeamsMessageAsignToManager(mentionList, dataMessage) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fileUrl = ss.getUrl();
  const fileName = ss.getName();

  const targetSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID);
  if (!targetSheet) {
    Logger.log("Không tìm thấy sheet theo dõi với ID: " + FOLLOW_EXAMS_SHEET_ID);
    return;
  }

  const sheetName = targetSheet.getName();
  const sheetId = targetSheet.getSheetId();

  let rowTableExam = '';

  dataMessage.forEach((row, i) => {
    const stt = i + 1;
    rowTableExam += `
      <tr>
        <td>${stt}</td>
        <td>${row.schoolName}</td>
        <td>${row.grade}</td>
        <td>${row.subject}</td>
        <td>${row.examDateTime}</td>
        <td>${formatDate(row.deadline)}</td>
        <td><a href='${row.fileManagerId}'>link file</a></td>
        <td>${row.examType}</td>
        <td>${row.oldExamFileID}</td>
      </tr>`;
  });

  const now = new Date();

  const message = `<p><b>[TẠO ĐỀ THI]</b></p>
    <br>
    <p><i>Xin chào Team Nội dung,</i></p>
    <br>
    <p>Có <b>${dataMessage.length}</b> nhiệm vụ tạo đề cho kỳ thi mới vào <b>${formatDate(now, 'ddd-time')}</b>:</p>
    <p></p>
    <table border="1" cellpadding="5" cellspacing="0" style="width:100%; border-collapse: collapse;">
      <tr>
        <th>STT</th>
        <th>Tên trường</th>
        <th>Khối lớp</th>
        <th>Môn thi</th>
        <th>Ngày thi</th>
        <th>Deadline</th>
        <th>Link file ID</th>
        <th>Loại kỳ thi</th>
        <th>File ID cũ</th>
      </tr>
      ${rowTableExam}
    </table>
    <p><br></p>
    <p>Vui lòng mở file "<b>${fileName}</b>" <a href="${fileUrl}#gid=${sheetId}">tại đây</a> để xem và cập nhật chi tiết tại sheet "<b>${sheetName}</b>".</p>
    <br>
    <p><i>Chúc mọi người một ngày làm việc hiệu quả!</i></p>
  `;

  sendTeamMessage(message, '', TEAMS_TARGET_GROUP_NAME, mentionList || []);
}

/**
- Ghi dữ liệu mới vào sheet đích (bắt đầu từ cột B)
 */
function appendToTargetSheet(targetSheet, dataRows) {
  const lastRow = getLastDataRowInColumn(targetSheet);
  const startRow = lastRow + 1;

  targetSheet.getRange(startRow, 2, dataRows.length, dataRows[0].length)
    .setValues(dataRows);
}

/**
- Cập nhật cột W (Chuyển Data) thành "Đã chuyển" cho các ID trong danh sách
 */
function updateStatusInManagerFile(ids) {
  try {
    const managerSS = SpreadsheetApp.openById(EXAM_MANAGER_FILE_ID);
    const managerSheet = managerSS.getSheetById(EXAM_MANAGER_SHEET_ID);

    if (!managerSheet) {
      Logger.log(`Không tìm thấy sheet trong file quản lý với gid: ${EXAM_MANAGER_SHEET_ID}`);
      return;
    }

    const data = managerSheet.getDataRange().getValues();
    const targetIds = [...ids];
    const rangesToUpdate = [];

    for (let i = 1; i < data.length; i++) {
      const id = data[i][1]; // Cột B - index 1
      if (id && targetIds.includes(id)) {
        // Cột W là cột thứ 23 (A=1, B=2, ..., W=23)
        rangesToUpdate.push(`W${i + 1}`);
        const idx = targetIds.indexOf(id);
        if (idx !== -1) targetIds.splice(idx, 1);
        if (targetIds.length === 0) break;
      }
    }

    if (rangesToUpdate.length > 0) {
      managerSheet.getRangeList(rangesToUpdate).setValue("Đã chuyển");
      SpreadsheetApp.flush();
      Logger.log(`Đã cập nhật trạng thái "Đã chuyển" cho ${rangesToUpdate.length} dòng trong file quản lý`);
    } else {
      Logger.log("Không tìm thấy ID nào khớp để cập nhật trạng thái trong file quản lý");
    }
  } catch (error) {
    Logger.log(`Lỗi khi cập nhật trạng thái trong file quản lý: ${error.message}`);
  }
}