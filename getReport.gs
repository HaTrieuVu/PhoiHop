function getReport() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = spreadsheet.getSheetById(FOLLOW_EXAMS_SHEET_ID);

  if (!sourceSheet) {
    Logger.log(`Không tìm thấy sheet có id ${FOLLOW_EXAMS_SHEET_ID}`);
  }
  
  // Share cho service account
  spreadsheet.addEditor("support-service@onluyen-419007.iam.gserviceaccount.com");

  const fileUrl = spreadsheet.getUrl();
  const fileId = spreadsheet.getId();
  const fileName = spreadsheet.getName();
  const sheetName = sourceSheet.getName();

  // Lấy dữ liệu từ A2:AN (40 cột, đủ đến cột AN - index 39)
  const lastRow = sourceSheet.getLastRow();
  if (lastRow < 2) return;

  const rawData = sourceSheet.getRange(2, 1, lastRow - 1, 40).getValues();

  const now = new Date();
  const sourceData = rawData.filter(row => 
    row[1] !== '' &&                                  // cột B (1): ID kỳ thi
    row[18] instanceof Date && row[18] <= now &&      // cột S (18): Ngày giờ xuất BC
    String(row[28]).trim().toLowerCase() === 'chờ' && // cột AC (28): Báo cáo
    row[38] === ''                                    // cột AM (38): Url File BC tải về
  );

  if (sourceData.length === 0) {
    Logger.log("Không có dòng nào thỏa mãn điều kiện lọc");
    return;
  }

  const dataMessageError = [];

  for (let i = 0; i < sourceData.length; i++) {
    const row = sourceData[i];
    const idStatus = String(row[24] || '').trim();        // cột Y (24): Trạng thái ID
    const checkDeThi = String(row[25] || '').trim();      // cột Z (25): Trạng thái check đề
    const examTestStatus = String(row[26] || '').trim();  // cột AA (26): Trạng thái cấu hình thi Test
    const examStatus = String(row[27] || '').trim();      // cột AB (27): Trạng thái cấu hình chính thức

    let errorsCheck = false;

    if (idStatus !== 'Done') {
      errorsCheck = true;
    } else if (checkDeThi !== 'Done') {
      errorsCheck = true;
    } else if (examTestStatus !== 'Done' && examTestStatus !== 'Ko xử lý') {
      errorsCheck = true;
    } else if (examStatus !== 'Done') {
      errorsCheck = true;
    }

    const examID = row[1];      // cột B (1): ID kỳ thi
    const schoolName = row[3];  // cột D (3): Trường
    const rowIndexInSheet = rawData.indexOf(row) + 2; // vị trí thật trong sheet (dòng 2 trở đi)
    const cellAddress = `AM${rowIndexInSheet}`;       // cột AM: Url File BC tải về

    if (errorsCheck) {
      const rowMessage = {
        examID: examID,
        schoolName: schoolName,
        errorType: 'Chưa cập nhật trạng thái Done.',
        rowNum: rowIndexInSheet
      }

      dataMessageError.push(rowMessage);
      continue;
    }

    const typeReport = row[30]; // cột AE (30): Loại BC
    const fileID = row[17];     // cột R (17): ID file

    try {
      // Mở file chứa ID và lấy DS các sheet
      const fileIDSS = SpreadsheetApp.openById(fileID);
      const sheets = fileIDSS.getSheets();
      const reportIds = [];
      sheets.forEach(sheet => {
        const sheetIDName = sheet.getName();
        const reportFileName = `${schoolName}_${sheetIDName}`;
        Logger.log(reportFileName);

        if (typeReport === 'BC School') {
          const contents = readTestDataFromSheetSchool(sheet);
          Logger.log(reportFileName);
          getReportSchool(reportFileName, contents, FOLLOW_EXAMS_SHEET_ID, fileId, cellAddress);
          SpreadsheetApp.flush();
          Utilities.sleep(5000);
          
          // Chờ cho đến khi URL báo cáo xuất hiện trong ô (cột AM = cột thứ 39)
          let reportUrl = '';
          do {
            reportUrl = sourceSheet.getRange(rowIndexInSheet, 39).getRichTextValue().getLinkUrl();
            if (!reportUrl) Utilities.sleep(5000);
            SpreadsheetApp.flush();
          } while (!reportUrl);

          // Tải file báo cáo về và lưu vào Drive
          const response = UrlFetchApp.fetch(reportUrl, { method: "get" });
          const blob = response.getBlob().setName(`${reportFileName}`);
          const folder = DriveApp.getFolderById(ID_FOLDER_REPORT_DOWNLOAD_MANAGER);
          const excelFile = folder.createFile(blob);
          
          // Chuyển đổi Excel sang Google Sheets
          const newSheetFileId = convertExcelToGoogleSheets(
            excelFile,
            ID_FOLDER_REPORT_DOWNLOAD_MANAGER,
            `${reportFileName}`
          );

          // Đảm bảo file nằm đúng folder (phòng trường hợp convert tạo file mới ở My Drive)
          const gsReportFile = DriveApp.getFileById(newSheetFileId);
          gsReportFile.moveTo(folder);

          // Đổi tên Google Sheet
          const gsReportFileSS = SpreadsheetApp.openById(newSheetFileId);
          gsReportFileSS.rename(`${reportFileName}`);
          Logger.log(newSheetFileId);
          Logger.log(reportFileName);

          // Xóa file Excel gốc sau khi đã tạo Google Sheet
          excelFile.setTrashed(true);

          sourceSheet.getRange(cellAddress).clearContent();

          SpreadsheetApp.flush();

          reportIds.push(newSheetFileId);
        } else if (typeReport === 'BC Khảo thí') {
          const {examCode, listQuestions} = readTestDataFromSheetKhaoThi(sheet);
          getReportKhaoThi(examCode, listQuestions);
        }
      });

      sourceSheet.getRange(rowIndexInSheet, 40).setValue(reportIds.join(', ')); // cột AN (40): ID file BC tải về
      sourceSheet.getRange(rowIndexInSheet, 29).setValue('Đã tải BC');          // cột AC (29): Báo cáo
      SpreadsheetApp.flush();
    } catch (err) {
      Logger.log(`Lỗi tạo BC tại dòng ${rowIndexInSheet}: ${err}`);
    }
  }

  if (dataMessageError.length > 0) sendTeamMessageErorrCreateReport(fileUrl, fileName, sheetName, FOLLOW_EXAMS_SHEET_ID, dataMessageError);
}

// Hàm đọc fileID với BC trường
function readTestDataFromSheetSchool(sheet) {
  // Lấy toàn bộ dữ liệu từ sheet
  const data = sheet.getDataRange().getValues();

  if (data.length < 6) {
    throw new Error(`Không có data để xuất BC`);
  }

  const numCol = data[0].length;
  const contents = [];

  // Duyệt qua từng cột từ cột 2 trở đi (index 1)
  for (let col = 1; col < numCol; col+=4) {
    const testIdCell = data[1][col];    // Cột 2 và dòng n
    const colIndex = col + 1;
    
    // if (!data[5][colIndex]) {
    //   continue; // Bỏ qua nếu số thứ tự cột không hợp lệ
    // }

    let testIds = [];

    if (testIdCell) {
      testIds = String(testIdCell)
        .trim()
        .split(/[\n,]+/)           // Tách theo dấu phẩy hoặc xuống dòng
        .map(id => String(id).trim())
        .filter(id => id !== '');  // Loại bỏ ID rỗng
    }

    if (testIds.length === 0) {
      continue;
    }
    
    // Thu thập tất cả questionId từ cột tương ứng
    const listQuestions = [];
    let questionNumber = 1;

    for (let questionRow = 5; questionRow < data.length; questionRow++) {
      const questionIdCell = data[questionRow][colIndex];
      if (questionIdCell) {
        listQuestions.push({
          questionNumber,
          questionId: String(questionIdCell).trim()
        });
        questionNumber++;
      } else {
        break;
      }
    }

    if (testIds.length === 1) {
      contents.push({
          testId: testIds[0],
          listQuestions
      });
    } else {
      // Nhiều testId thì đẩy từng cái một, đều dùng chung listQuestions
      testIds.forEach(testId => {
        contents.push({
          testId,
          listQuestions
        });
      });
    }
  }

  return contents;
}

// Hàm đọc file ID với BC khảo thí
function readTestDataFromSheetKhaoThi(sheet) {
  if (!sheet) {
    Logger.log(`Không tìm thấy sheet`);
  }

  // Lấy toàn bộ dữ liệu từ sheet
  const data = sheet.getDataRange().getValues();

  const examCode = sheet.getRange(1, 1).getValue();

  if (!examCode) {
    Logger.log("Chưa nhập examCode!")
    return;
  }
  
  if (data.length < 3) {
    throw new Error(`Không có data để xuất BC`);
  }

  const listQuestions = [];
  let questionNumber = 1;

  // Duyệt qua từng hàng từ hàng 3 trở đi (index 2)
  for (let questionRow = 2; questionRow < data.length; questionRow++) {
    const questionIdCell = data[questionRow][7];
    if (questionIdCell) {
      listQuestions.push({
        questionNumber,
        questionId: String(questionIdCell).trim()
      });
      questionNumber++;
    } else {
      break;
    }
  }
  return {examCode, listQuestions};
}

function sendTeamMessageErorrCreateReport(fileUrl, fileName, sheetName, sheetId, dataMessageError) {
  let rowTableExam = '';

  dataMessageError.forEach((row, i) => {
    const stt = i + 1;
    const examID = row.examID;
    const schoolName = row.schoolName;
    const errorType = row.errorType;
    const rowNum = row.rowNum;

    rowTableExam += `
      <tr>
        <td>${stt}</td>
        <td>${examID}</td>
        <td>${schoolName}</td>
        <td>${errorType}</td>
        <td>${rowNum}</td>
      </tr>`;
  })
  
  const now = new Date();
  
  // Tạo nội dung HTML cho Teams
  let message = `<p><b>[LỖI XUẤT BC THI]</b></p><br>
    <p><i>Xin chào,</i></p><br>
    <p>Có <b>${dataMessageError.length}</b> lỗi xuất báo cáo thi vào <b>${formatDate(now, 'ddd-time')}</b>:</p>
    <p></p>
    <table border="1" cellpadding="5" cellspacing="0" style="width:100%; border-collapse: collapse;">
      <tr>
        <th>STT</th>
        <th>ID kỳ thi</th>
        <th>Tên trường</th>
        <th>Loại lỗi</th>
        <th>Dòng số</th>
      </tr>
      ${rowTableExam}
    </table>
    <p><br></p>
    <p>Vui lòng mở file "<b>${fileName}</b>" <a href="${fileUrl}#gid=${sheetId}">tại đây</a> để xem và cập nhật chi tiết tại sheet "<b>${sheetName}</b>".</p>
    <br>
    <p><i>Chúc bạn một ngày làm việc hiệu quả!</i></p>
  `;

  // Gửi tin nhắn
  sendTeamMessage(message, TEAMS_EMAIL_RECIVER_ERROR_MESSAGE, '', []);
  // sendTeamMessage(message, 'sontv@edmicro.vn', '', []);
}