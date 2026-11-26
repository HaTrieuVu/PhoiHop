/**
 * Chuyển thông tin kỳ thi từ sheet nguồn sang sheet theo dõi
 * Chỉ chuyển các dòng thỏa mãn: Trạng thái T = "Sẵn sàng chuyển" và AB = true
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

  const data = sourceSheet.getDataRange().getValues();
  const rowsToAppend = [];
  const transferredIds = [];

  // Bắt đầu từ dòng 2 (bỏ header)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    // Dừng nếu cột B (index 1) trống
    if (!row[1]) break;

    const statusT = row[19];   // Cột T
    const statusAB = row[27];  // Cột AB

    // Điều kiện lọc chính
    if (statusT !== "Sẵn sàng chuyển" || statusAB !== true) {
      continue;
    }
    // Tính dữ liệu mockExamDate (ngày thi thử - là dữ liệu tại cột O của dòng có dữ liệu tại cột C === row[1])
    let mockExamDate = '';
    const currentExamId = row[1];        // Giá trị cột B của dòng hiện tại

    // Duyệt lại toàn bộ data
    for (let j = 1; j < data.length; j++) {
      if (j === i) continue;
      
      const checkRow = data[j];
      if (checkRow[2] === currentExamId) {
        mockExamDate = checkRow[14];
        break;
      }
    }

    // Nếu không tìm thấy mockExamDate, có thể để null hoặc gán giá trị mặc định
    if (!mockExamDate) {
      Logger.log(`Không tìm thấy mockExamDate cho Exam ID: ${currentExamId}`);
    }

    const targetData = targetSheet.getRange('A1:Y' + targetSheetLastRow).getValues();

    let processedRow = processExamRow(row, rowNumber, dataMessage, mentionList, mockExamDate, targetData);
    if (processedRow) {
      rowsToAppend.push(processedRow);
      transferredIds.push(row[1]);
    }
  }

  if (rowsToAppend.length === 0) {
    Logger.log("Không tìm thấy dòng nào thỏa mãn điều kiện chuyển.");
    return;
  }

  if (dataMessage.length) sendTeamsMessageAsignToManager(mentionList, dataMessage);

  appendToTargetSheet(targetSheet, rowsToAppend);
  SpreadsheetApp.flush();
  Logger.log(`Đã chuyển thành công ${rowsToAppend.length} dòng dữ liệu`);

  // Cập nhật trạng thái "Đã chuyển" ở file quản lý
  if (transferredIds.length > 0) {
    updateStatusInManagerFile(transferredIds);
  }
}

/**
 * Xử lý một dòng dữ liệu thỏa mãn điều kiện
 * @param {Array} row - Dòng dữ liệu từ sheet nguồn
 * @param {number} rowNumber - Số thứ tự dòng (dùng để log nếu cần)
 * @returns {Array|null} Dòng dữ liệu mới hoặc null nếu lỗi nghiêm trọng
 */
function processExamRow(row, rowNumber, dataMessage, mentionList, mockExamDate, targetData) {
  try {
    const startDate = row[11]; // Cột L - Ngày bắt đầu thi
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

    // Phân quyền editor (cột R)
    addEditorsToFile(fileId, row[17]);

    // Xử lý danh sách môn học (cột P)
    processSubjects(mainSheet, row[15]);

    // Xử lý các khối lớp (cột W) - đổi tên & copy sheet
    processGrades(newSS, mainSheet, row[22]);

    // Xử lý thời gian xuất báo cáo (cột O)
    const exportReportTimes = formatExportReportTimes(row[14]);

    const newMentionList = row[26].split(',').map(s => s.trim()).filter(s => s);
    
    const uniqueMentions = new Set([...mentionList, ...newMentionList]);
    mentionList.length = 0;
    uniqueMentions.forEach(item => mentionList.push(item));

    const schoolId = row[28];
    const examType = row[4];
    const examCategory = row[23];

    const filterOldFileID = targetData.filter(r => {
      if (r[2] !== schoolId) return false;
      if (r[11] !== 'Onluyen') return false;
      if (r[23] !== 'Done') return false;

      if (examType === 'Thi đánh giá năng lực') {
        return r[5] === 'Thi đánh giá năng lực';
      } else {
        return r[5] !== 'Thi đánh giá năng lực';
      }
    });

    const oldExamFileID = filterOldFileID
      .map(r => {
        const firstExamDate = (r[9] || '')
          .split('\n')
          .flatMap(s => s.split(','))
          .map(s => s.trim())
          .filter(s => s)[0] || '';
        return `<a href='${r[15]}'>Ngày thi: ${firstExamDate}</a>`;
      })
      .join('<br>');

    if (row[23] === 'Onluyen') {
      const rowMessage = {
        schoolName: row[6],
        grade: row[22],
        subject: row[15],
        examDateTime: row[14].split('\n').map(s => s.trim()).filter(s => s)[0],
        deadline: deadline,
        fileManagerId: fileUrl,
        examType: row[4],
        oldExamFileID: oldExamFileID
      }

      dataMessage.push(rowMessage);
    }

    // Tạo dòng dữ liệu mới cho sheet đích
    return [
        row[1],               // B
        schoolId,              // AB
        row[6],               // G
        row[7],               // H
        examType,               // E
        row[15],              // P (môn học)
        row[22],              // W (khối lớp)
        mockExamDate,
        row[14],              // O (thời gian xuất BC gốc)
        row[13],              // N
        examCategory,              // X
        deadline,             // Deadline (L - 3 ngày)
        row[24],              // Y
        row[17],              // R (danh sách email)
        fileUrl,              // URL file quản lý ID
        fileId,               // ID file
        exportReportTimes,    // Thời gian xuất báo cáo đã format
        row[20],              // Kinh doanh
        '',                   // Tự chọn
        'Chưa có',            // Trạng thái ID
        'Chờ',                // Trạng thái check đề
        'Chờ ID',             // Trạng thái cấu hình thi Test
        'Chờ ID',             // Trạng thái cấu hình chính thức
        'Chờ',                // Trạng thái xuất Báo cáo
      ];
  } catch (error) {
    Logger.log(`Lỗi xử lý dòng ${rowNumber}: ${error.message}`);
    return null;
  }
}

/**
 * Tạo file copy từ template quản lý ID kỳ thi
 * @returns {{fileId: string, fileUrl: string}}
 */
function createIdManagerFile(row) {
  const folder = DriveApp.getFolderById(ID_FOLDER_ID_MANAGER);
  const template = DriveApp.getFileById(ID_FILE_ID_MANAGER_TEMPLATE);

  const examName = row[6] || "Unknown";
  const examDate = row[11] ? new Date(row[11]).toLocaleDateString() : "Unknown";
  const newFileName = `File ID _ ${examName} _ ${examDate}`;

  const newFile = template.makeCopy(newFileName, folder);
  
  // Đảm bảo file nằm đúng folder (thường không cần nhưng để chắc chắn)
  newFile.moveTo(folder);

  return {
    fileId: newFile.getId(),
    fileUrl: newFile.getUrl()
  };
}

/**
 * Thêm danh sách editor vào file
 * @param {string} fileId 
 * @param {string} editorsRaw - chuỗi email cách nhau dấu phẩy
 */
function addEditorsToFile(fileId, editorsRaw) {
  if (!editorsRaw) return;

  const file = DriveApp.getFileById(fileId);
  const emails = editorsRaw
    .split(',')
    .map(e => e.trim())
    .filter(e => e && /\S+@\S+\.\S+/.test(e)); // lọc email cơ bản

  emails.forEach(email => {
    try {
      file.addEditor(email);
    } catch (err) {
      Logger.log(`Không thêm được quyền editor cho ${email}: ${err.message}`);
    }
  });
}

/**
 * Xử lý danh sách môn học → ghi vào các cột 5,9,13,17,...
 * @param {Sheet} sheet 
 * @param {string} subjectsRaw 
 */
function processSubjects(sheet, subjectsRaw) {
  if (!subjectsRaw) return;

  const subjects = subjectsRaw
    .split(',')
    .map(s => s.trim())
    .filter(s => s);

  subjects.forEach((subject, index) => {
    const col = 4 * index + 1; // 5, 9, 13, 17,...
    sheet.getRange(1, col).setValue(subject);
  });

  // Xóa cột thừa nếu có
  if (subjects.length > 0) {
    const lastUsedCol = 4 * subjects.length; // đến cột cuối của môn cuối
    const maxCols = sheet.getMaxColumns();
    if (lastUsedCol < maxCols) {
      sheet.deleteColumns(lastUsedCol + 1, maxCols - lastUsedCol);
    }
  }
}

/**
 * Xử lý khối lớp: đổi tên sheet đầu + copy sheet cho các khối còn lại
 * @param {Spreadsheet} ss 
 * @param {Sheet} firstSheet 
 * @param {string} gradesRaw 
 */
function processGrades(ss, firstSheet, gradesRaw) {
  if (!gradesRaw) return;

  const grades = gradesRaw
    .split(',')
    .map(g => g.trim())
    .filter(g => g);

  if (grades.length === 0) return;

  // Đổi tên sheet đầu tiên
  firstSheet.setName("Khối " + grades[0]);

  // Copy sheet cho các khối còn lại
  for (let i = 1; i < grades.length; i++) {
    const copied = firstSheet.copyTo(ss);
    copied.setName("Khối " + grades[i]);
  }
}

/**
 * Format lại chuỗi thời gian xuất báo cáo (cột O)
 * Thêm 30 phút vào giờ kết thúc của khung giờ CUỐI CÙNG
 * Chỉ trả về kết quả của dòng cuối cùng
 */
function formatExportReportTimes(rawTimes) {
  if (!rawTimes) return "";

  const lines = rawTimes.split('\n')
    .map(line => line.trim())
    .filter(line => line);

  if (lines.length === 0) return "";

  // Chỉ xử lý dòng cuối cùng
  const lastLine = lines[lines.length - 1];
  const parts = lastLine.split(',').map(p => p.trim());

  if (parts.length < 2) return "Định dạng không hợp lệ";

  const dateStr = parts[0];
  const timeRange = parts[1];

  const endTimeStr = timeRange.split('-')[1]?.trim().replace('h', ':') || '';  // chú ý: lấy giờ kết thúc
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
 * Gửi thông báo Teams cho trưởng phòng / quản lý khi có kỳ thi được chuyển sang theo dõi
 * @param {Array} mentionList - Danh sách email hoặc tên cần mention
 * @param {Array} dataMessage - Danh sách các dòng dữ liệu cần gửi thông báo
 */
function sendTeamsMessageAsignToManager(mentionList, dataMessage) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Lấy thông tin file và sheet đích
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
    const schoolName = row.schoolName;
    const grade = row.grade;
    const subject = row.subject;
    const examDateTime = row.examDateTime;
    const deadline = formatDate(row.deadline);
    const fileManagerId = row.fileManagerId;
    const examType = row.examType;
    const oldExamFileID = row.oldExamFileID;

    rowTableExam += `
      <tr>
        <td>${stt}</td>
        <td>${schoolName}</td>
        <td>${grade}</td>
        <td>${subject}</td>
        <td>${examDateTime}</td>
        <td>${deadline}</td>
        <td><a href='${fileManagerId}'>link file</a></td>
        <td>${examType}</td>
        <td>${oldExamFileID}</td>
      </tr>`;
  })

  const now = new Date();

  // Tạo nội dung HTML cho Teams
  let message = `<p><b>[TẠO ĐỀ THI]</b></p>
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
 * Ghi dữ liệu mới vào sheet đích (bắt đầu từ cột B)
 * @param {Sheet} targetSheet 
 * @param {Array[]} dataRows 
 */
function appendToTargetSheet(targetSheet, dataRows) {
  const lastRow = getLastDataRowInColumn(targetSheet);
  const startRow = lastRow + 1;

  targetSheet.getRange(startRow, 2, dataRows.length, dataRows[0].length)
    .setValues(dataRows);
}

/**
 * Cập nhật cột T thành "Đã chuyển" cho các ID trong danh sách
 * tại file quản lý kỳ thi và sheet đã khai báo
 * @param {string[]} ids - Mảng các ID (giá trị cột B) cần cập nhật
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
    const updates = [];

    // Tìm các dòng có ID khớp và ghi nhận vị trí để update
    for (let i = 1; i < data.length; i++) {  // Bỏ header
      const row = data[i];
      const id = row[1];  // Cột B - index 1

      if (id && ids.includes(id)) {
        // Cột T là cột thứ 20 (A=1, B=2, ..., T=20)
        updates.push({
          row: i + 1,           // Số dòng thực tế trong sheet
          value: "Đã chuyển"
        });

        // Optional: Xóa ID khỏi danh sách để tối ưu nếu danh sách lớn
        const idx = ids.indexOf(id);
        if (idx !== -1) ids.splice(idx, 1);
        if (ids.length === 0) break;
      }
    }

    // Thực hiện ghi hàng loạt (batch update) để nhanh hơn
    if (updates.length > 0) {
      const requests = updates.map(u => ({
        range: managerSheet.getRange(u.row, 20), // cột T = 20
        value: u.value
      }));

      // Ghi nhiều giá trị một lần
      updates.forEach(u => {
        managerSheet.getRange(u.row, 20).setValue(u.value);
      });

      SpreadsheetApp.flush();
      Logger.log(`Đã cập nhật trạng thái "Đã chuyển" cho ${updates.length} dòng trong file quản lý`);
    } else {
      Logger.log("Không tìm thấy ID nào khớp để cập nhật trạng thái trong file quản lý");
    }

  } catch (error) {
    Logger.log(`Lỗi khi cập nhật trạng thái trong file quản lý: ${error.message}`);
  }
}