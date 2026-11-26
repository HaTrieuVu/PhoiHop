function createReport() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = spreadsheet.getSheetById(FOLLOW_EXAMS_SHEET_ID);

  if (!sourceSheet) {
    Logger.log(`Không tìm thấy sheet có id ${FOLLOW_EXAMS_SHEET_ID}`);
    return;
  }

  const lastRow = sourceSheet.getLastRow();
  if (lastRow < 2) return;

  // Lấy dữ liệu
  const data = sourceSheet.getRange(2, 1, lastRow - 1, 37).getValues()
    .map((row, i) => ({
      originalRow: i + 2,
      values: row
    }));

  const queue = data.filter(item => item.values[24] === 'Đã tải BC' || item.values[24] === 'Đang xử lý');

  queue.forEach(item => {
    const row = item.values;
    const rowNum = item.originalRow;

    const examType = row[5];
    const hasOptional = row[19] || '';
    const templateFileId = row[27];
    const accFileId      = row[30];
    const sourceReportIdsStr = row[34];
    const reportCreated = row[35].split(',').map(report => report.trim()).filter(report => report);
    const reportCreatedNum = reportCreated.length;
    const examDate = row[9].split(',')[0].trim();

    const reports = [...reportCreated];

    if (!templateFileId || !sourceReportIdsStr) {
      Logger.log(`Dòng ${rowNum}: Thiếu template hoặc sourceReportIds`);
      return;
    }

    sourceSheet.getRange(rowNum, 25).setValue('Đang xử lý');

    const idsArray = sourceReportIdsStr.split(',').map(id => id.trim()).filter(id => id);

    if (reportCreatedNum > 0) {
        idsArray.splice(0, reportCreatedNum);
    }

    if (idsArray.length === 0) return;


    // Mở các file phụ một lần (nếu có)
    const accFileSS = SpreadsheetApp.openById(accFileId);
    let accSheet = null;

    if (examType === 'Thi Sở') {
      const accSheets = accFileSS.getSheets();
      if (accSheets.length === 0) {
        Logger.log('File tài khoản không có sheet nào!');
        return;
      }
      accSheet = accSheets[0];                    // Sheet đầu tiên
    } else {
      accSheet = accFileSS.getSheetByName(ACC_SHEET_NAME);
      
      if (!accSheet) {
        Logger.log(`Không tìm thấy sheet tên: ${ACC_SHEET_NAME}`);
        return;
      }
    }

    idsArray.forEach((sourceReportId, index) => {
      try {
        const gsReportFileSS = SpreadsheetApp.openById(sourceReportId);

        if (!gsReportFileSS) {
          Logger.log(`Không thể mở Source Report ID: ${sourceReportId}`);
          return;
        }

        const fileName = gsReportFileSS.getName();

        // Lấy template và tạo bản sao
        const templateFile = DriveApp.getFileById(templateFileId);
        const folder = DriveApp.getFolderById(ID_FOLDER_REPORT_DOWNLOAD_MANAGER);

        const newReportFile = templateFile.makeCopy(fileName + ` - ${new Date().toISOString().slice(0,19)}`, folder);
        const newReportId = newReportFile.getId();
        Logger.log(newReportId);

        const newReportSS = SpreadsheetApp.openById(newReportId);

        if (!newReportSS) {
          Logger.log(`Không thể mở New Report vừa tạo: ${newReportId}`);
          return;
        }

        // === Copy dữ liệu vào file BC gsReportFileSS ===
        // if (examType === 'Thi Sở' && hasOptional === 'Tự chọn') {
        //   copyDataReportSOTC(gsReportFileSS, newReportSS, accSheet, examDate);
        // } else 
        
        if (examType === 'Thi Sở') {
          return;
          // copyDataReportSO(gsReportFileSS, newReportSS, accSheet, examDate);
        } else if (examType === 'Thi đánh giá năng lực') {
          copyDataReportDGNL(gsReportFileSS, newReportSS, accSheet, examDate);
        } else if (hasOptional === 'Tự chọn') {
          copyDataReportKSCLTC(gsReportFileSS, newReportSS, accSheet, examDate);
        } else {
          copyDataReportKSCL(gsReportFileSS, newReportSS, accSheet, examDate);
        }

        reports.push(newReportFile.getUrl());

        sourceSheet.getRange(rowNum, 36, 1, 1).setValue(reports.join(','));

        SpreadsheetApp.flush();
      } catch (err) {
        Logger.log(`Lỗi khi xử lý sourceReport ${sourceReportId} - Dòng ${rowNum}: ${err.toString()}`);
      }
    });

    sourceSheet.getRange(rowNum, 36, 1, 1).setValue(reports.join(','));
    sourceSheet.getRange(rowNum, 25, 1, 1).setValue('Done');
    SpreadsheetApp.flush();
    Logger.log(`Đã tạo xong báo cáo thi cho dòng ${rowNum}`);
  });
}

function copyDataReportDGNL(gsReportFileSS, newReportSS, accSheet, examDate) {
  try {
    Logger.log('Bắt đầu copyDataReportDGNL...');

    // === 1. Xử lý Danh sách học sinh ===
    const fileReportDownloadName = gsReportFileSS.getName();

    // Tách tên trường và khối lớp
    const fileReportDownloadParts = fileReportDownloadName.split('_');
    let schoolName = '';
    let classBlock = '';

    if (fileReportDownloadParts.length >= 2) {
      schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
      classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
    } else {
      // Trường hợp không có dấu _
      schoolName = fileName;
      classBlock = '';
    }

    newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

    const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID_DGNL);

    if (newReportStdList) {
      // Clear dữ liệu cũ
      const stdLastRow = newReportStdList.getLastRow();
      if (stdLastRow >= 3) {
        newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
      }

      const accLastRow = accSheet.getLastRow();
      if (accLastRow >= 7) {
        const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

        let filteredAccData = [];

        if (classBlock && classBlock.startsWith('Khối ')) {
  
          let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

          // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
          if (blockNumber.startsWith('0') && blockNumber.length > 1) {
            blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
          }

          const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

          filteredAccData = accData.filter(row => {
            const classValue = String(row[4] || '').trim();   // Cột E (index 4)
            return classValue === targetClassName;
          });

          Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
        } else {
          filteredAccData = accData;
          Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
        }

        newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

        Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
      } else {
        Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
      }
    } else {
      Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);   // Chờ công thức tính toán

    // === 2. Copy dữ liệu theo môn học ===
    const sourceSheets = gsReportFileSS.getSheets();
    
    let khoaHocNextRow = 3;   // theo dõi dòng tiếp theo cho sheet Khoa học

    sourceSheets.forEach(sourceSheet => {
      const sourceSheetName = sourceSheet.getName();
      const subjectName = sourceSheetName.split('-')[0].trim();

      let targetSheetId = '';
      if (subjectName.toLowerCase() === TU_DUY_DINH_LUONG_SHEET_NAME.toLowerCase()) targetSheetId = TU_DUY_DINH_LUONG_GID;
      else if (subjectName.toLowerCase() === TU_DUY_DINH_TINH_SHEET_NAME.toLowerCase()) targetSheetId = TU_DUY_DINH_TINH_GID;
      else if (subjectName.toLowerCase() === TIENG_ANH_SHEET_NAME.toLowerCase()) targetSheetId = TIENG_ANH_GID;
      else targetSheetId = KHOA_HOC_GID;

      const targetSheet = newReportSS.getSheetById(targetSheetId);
      if (!targetSheet) {
        Logger.log(`⚠ Không tìm thấy target sheet với GID: ${targetSheetId} (${subjectName})`);
        return;
      }

      const sourceLastRow = getLastDataRowInColumn(sourceSheet);
      if (sourceLastRow < 7) {
        Logger.log(`Không có dữ liệu ở sheet nguồn: ${sourceSheetName}`);
        return;
      }

      const sourceData = sourceSheet.getRange(7, 1, sourceLastRow - 6, sourceSheet.getLastColumn()).getValues();

      // Xử lý dữ liệu (chỉ trên dữ liệu đã lọc)
      const processedData = sourceData.map(row => {
        const newRow = new Array(162).fill(''); // khởi tạo mảng an toàn

        // copy cột A-C nguồn → B-D target
        newRow[2] = row[1];
        newRow[3] = row[2];

        // copy cột E nguồn → E target
        newRow[4] = row[4].split('-')[0].trim();

        // Cột F = subjectName
        newRow[5] = subjectName;

        if (targetSheetId === KHOA_HOC_GID) {
          // Copy cột G-K nguồn → G-K target
          for (let i = 6; i <= 10; i++) {
            newRow[i] = row[i];
          }
        } else {
          // copy cột G-L nguồn → G-L target
          for (let i = 6; i <= 11; i++) {
            newRow[i] = row[i];
          }
        }

        // Xử lý điểm
        if (targetSheetId === KHOA_HOC_GID) {
          const scorePerQuestion = row[6] ? 10 / Number(row[6]) : 10;
          
          newRow[11] = row[7] ? scorePerQuestion * Number(row[7]) : 0;
          newRow[12] = newRow[11] ? newRow[11] * (Number(row[6] || 10) / 10) : 0;
        } else {
          // Cột M: quy đổi điểm
          newRow[12] = row[11] ? row[11] * (row[6] || 10) / 10 : 0;
        }

        // Copy từ cột N trở đi
        for (let i = 13; i < row.length; i++) {
          newRow[i] = row[i] != null ? row[i] : '';
        }

        for (let i = 0; i < 50; i++) {
          const pos = 3 * i + 13;

          if (pos + 2 >= newRow.length) break;
          
          if (newRow[pos] === '~') {
            newRow.splice(pos, 3);
            i--;
          }
        }

        return newRow;
      });

      // Xác định vị trí dán
      let startRow;
      if (targetSheetId === KHOA_HOC_GID) {
        startRow = khoaHocNextRow;
        khoaHocNextRow += processedData.length;
      } else {
        startRow = 3;
      }

      // Dán dữ liệu
      if (processedData.length > 0) {
        targetSheet.getRange(startRow, 1, processedData.length, processedData[0].length)
                   .setValues(processedData);

        Logger.log(`✓ Đã copy ${processedData.length} dòng từ "${sourceSheetName}" vào sheet GID ${targetSheetId} (từ dòng ${startRow})`);
      }
    });

    SpreadsheetApp.flush();

    // === 3. Xử lý sau khi copy: Xóa cột thừa ===
    const newReportSheets = newReportSS.getSheets();
    
    newReportSheets.forEach(sheet => {
      const sheetId = sheet.getSheetId()?.toString();
      let lastCol = sheet.getLastColumn();
      const lastRow = sheet.getLastRow();

      const sheetData = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      sheet.getRange(1, 1, lastRow, lastCol).setValues(sheetData);
      sheet.getRange(1, 1, lastRow, lastCol).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
      
      SpreadsheetApp.flush();

      if (sheetId === SUMMARY_GID) {
        const newTitle = `TRƯỜNG ${schoolName} - ${classBlock}`;
        const subTitle = `TỔNG HỢP KẾT QUẢ KỲ THI ĐÁNH GIÁ NĂNG LỰC NGÀY ${examDate}`;

        sheet.getRange('B1').setValue(newTitle.toUpperCase());
        sheet.getRange('B2').setValue(subTitle.toUpperCase());
      }

      if (sheetId === STATISTICS_GID) {
        // Tìm cột trống đầu tiên từ cột 3 trở đi (dòng 2)
        let firstEmptyCol = -1;

        for (let col = 3; col < 50; col++) {
          if (!sheet.getRange(2, col).getValue()?.toString().trim()) {
            firstEmptyCol = col;
            break;
          }
        }

        // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
        if (firstEmptyCol !== -1) {
          const numColsToDelete = 50 - firstEmptyCol + 1;
          sheet.deleteColumns(firstEmptyCol, numColsToDelete);
        }
      }

      if (![TU_DUY_DINH_LUONG_GID, TU_DUY_DINH_TINH_GID, TIENG_ANH_GID, KHOA_HOC_GID].includes(sheetId)) {
        return;
      }

      if (lastCol < 14) return;   // không có cột N trở đi

      // Xóa cột từ N (14) đến cột FG (163) hoặc lastCol
      const startDeleteCol = 14;
      const endDeleteCol = Math.min(163, lastCol);
      if (endDeleteCol >= startDeleteCol) {
        const numColsToDelete = endDeleteCol - startDeleteCol + 1;
        sheet.deleteColumns(startDeleteCol, numColsToDelete);
      }

      SpreadsheetApp.flush();

      // Xóa các cột thừa từ cột 14 trở đi nếu dòng 2 trống
      lastCol = sheet.getLastColumn();

      if (lastCol < 14) return; // không có gì để xóa

      // Tìm cột trống đầu tiên từ cột 14 trở đi (dòng 2)
      let firstEmptyCol = -1;

      for (let col = 14; col <= lastCol; col++) {
        if (!sheet.getRange(2, col).getValue()) {
          firstEmptyCol = col;
          break;
        }
      }

      // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
      if (firstEmptyCol !== -1) {
        const numColsToDelete = lastCol - firstEmptyCol + 1;
        sheet.deleteColumns(firstEmptyCol, numColsToDelete);
      }
    });

    SpreadsheetApp.flush();
    Logger.log('Hoàn thành copyDataReportDGNL');

  } catch (e) {
    Logger.log(`❌ Lỗi trong copyDataReportDGNL: ${e.toString()}`);
    console.error(e);   // để dễ debug trong Execution transcript
    throw e;
  }
}

function copyDataReportKSCL(gsReportFileSS, newReportSS, accSheet, examDate) {
  try {
    Logger.log('Bắt đầu copyDataReportKSCL...');
    // === 1. Xử lý Danh sách học sinh ===
    const fileReportDownloadName = gsReportFileSS.getName();

    // Tách tên trường và khối lớp
    const fileReportDownloadParts = fileReportDownloadName.split('_');
    let schoolName = '';
    let classBlock = '';

    if (fileReportDownloadParts.length >= 2) {
      schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
      classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
    } else {
      // Trường hợp không có dấu _
      schoolName = fileName;
      classBlock = '';
    }

    newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

    const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
    const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

    if (newReportStdList) {
      // Clear dữ liệu cũ
      const stdLastRow = newReportStdList.getLastRow();
      if (stdLastRow >= 3) {
        newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
      }

      const accLastRow = accSheet.getLastRow();
      if (accLastRow >= 7) {
        const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

        let filteredAccData = [];

        if (classBlock && classBlock.startsWith('Khối ')) {
  
          let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

          // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
          if (blockNumber.startsWith('0') && blockNumber.length > 1) {
            blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
          }

          const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

          filteredAccData = accData.filter(row => {
            const classValue = String(row[4] || '').trim();   // Cột E (index 4)
            return classValue === targetClassName;
          });

          Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
        } else {
          filteredAccData = accData;
          Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
        }

        newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

        Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
      } else {
        Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
      }
    } else {
      Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);   // Chờ công thức tính toán

    // === 2. Lấy template sheet để nhân bản ===
    const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
    if (!templateSheet) {
      Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
      return;
    }

    // Lấy tất cả các sheet môn học từ file nguồn
    const sourceSheets = gsReportFileSS.getSheets();

    // Xóa bớt biểu đồ không dùng đến trong newReportSS
    const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
    const charts = scoreDistributionSheet.getCharts();

    if (!charts || charts.length === 0) {
      Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
      return;
    }

    if (charts.length > sourceSheets.length) {
      for (let i = sourceSheets.length; i < charts.length; i++) {
        scoreDistributionSheet.removeChart(charts[i]);
      }
    }

    sourceSheets.forEach((sourceSheet, index) => {
      const sourceSheetName = sourceSheet.getName();
      const subjectName = sourceSheetName.split('-')[0].trim();
      const newSheetName = `Bài thi ${subjectName}`;

      try {
        Logger.log(`Đang xử lý môn: ${subjectName}`);
        // 1. Nhân bản sheet từ template
        const newSheet = templateSheet.copyTo(newReportSS);
        newSheet.setName(newSheetName);
        
        // Ghi tiêu đề
        newSheet.getRange('A2').setValue(`Bài thi ${subjectName}`);

        // 2. Copy dữ liệu từ sourceSheet (A:C, E, G:L, N trở đi) bắt đầu từ dòng 7
        const lastRowSource = sourceSheet.getLastRow();
        if (lastRowSource < 7) {
          Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
          return;
        }
        let targetCol = 3

        // B:C (2 cột)
        const rangeAC = sourceSheet.getRange(7, 2, lastRowSource - 6, 2);
        newSheet.getRange(6, targetCol, rangeAC.getNumRows(), 2).setValues(rangeAC.getValues());
        targetCol += 2;

        // === Copy cột E (cột 5) và chỉ lấy phần trước dấu "-" đầu tiên ===
        const rangeE = sourceSheet.getRange(7, 5, lastRowSource - 6, 1);
        let eValues = rangeE.getValues();

        // Xử lý tách chuỗi: chỉ giữ phần trước dấu "-" đầu tiên
        const processedE = eValues.map(row => {
          const cell = String(row[0] || '').trim();   // chuyển về string và loại bỏ khoảng trắng thừa
          if (cell.includes('-')) {
            return [cell.split('-')[0].trim()];       // lấy phần trước dấu -, rồi trim
          } else {
            return [cell];                            // nếu không có dấu -, giữ nguyên
          }
        });

        // Ghi dữ liệu đã tách vào newSheet
        newSheet.getRange(6, targetCol, processedE.length, 1).setValues(processedE);
        targetCol += 1;
        
        // G:L (6 cột)
        const rangeGL = sourceSheet.getRange(7, 7, lastRowSource - 6, 6);
        newSheet.getRange(6, targetCol, rangeGL.getNumRows(), 6).setValues(rangeGL.getValues());
        targetCol += 6;

        // Từ N (cột 14) trở đi (nếu có)
        const lastColSource = sourceSheet.getLastColumn();
        if (lastColSource >= 14) {
          const numColsFromN = lastColSource - 13;
          const rangeN = sourceSheet.getRange(7, 14, lastRowSource - 6, numColsFromN);
          newSheet.getRange(6, targetCol, rangeN.getNumRows(), numColsFromN).setValues(rangeN.getValues());
        }

        Logger.log(`✓ Đã copy dữ liệu từ sheet nguồn ${sourceSheetName}`);

        SpreadsheetApp.flush();
        Utilities.sleep(1500);   // Chờ công thức tính toán

        // 3. Copy dữ liệu từ dòng 5 để loại bỏ công thức
        const newLastRow = newSheet.getLastRow();
        const newLastCol = newSheet.getLastColumn();
        
        if (newLastRow >= 5 && newLastCol >= 1) {
          const dataFromRow5 = newSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
          newSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);

        // Xóa cột L đến FE
        const colL = 12;
        const colFE = 161;
        if (newSheet.getLastColumn() >= colL) {
          const colsToDelete1 = Math.min(colFE, newSheet.getLastColumn()) - colL + 1;
          if (colsToDelete1 > 0) {
            newSheet.deleteColumns(colL, colsToDelete1);
          }
        }

        // Xóa cột mà dòng 5 trống (từ phải sang trái)
        let firstEmptyCol = -1;
        let lastNewShetCol = newSheet.getLastColumn();
        
        for (let col = 13; col < lastNewShetCol; col++) {
          if (!newSheet.getRange(5, col).getValue()?.toString().trim()) {
            firstEmptyCol = col;
            break;
          }
        }

        // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
        if (firstEmptyCol !== -1) {
          const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
          newSheet.deleteColumns(firstEmptyCol, numColsToDelete);
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);
        
        // Tách dữ liệu câu hỏi đúng sai
        const START_COL = 12;
        const START_ROW = 6;

        const lastColNew = newSheet.getLastColumn();
        const lastRow = newSheet.getLastRow();

        if (lastColNew < START_COL || lastRow < START_ROW) return;
        
        const numRows = lastRow - START_ROW + 1;
        const numCols = lastColNew - START_COL + 1;
        let insertCountTotal = 0;

        const data = newSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

        for (let c = 0; c < data[0].length; c++) {
          const row6Value = String(data[0][c] || '').trim();
          if (!row6Value.includes('|')) continue;
          const parts = row6Value.split('|').map(p => p.trim());
          const insertNum = parts.length - 1;
          if (insertNum <= 0) continue;
          const insertPos = START_COL + c + insertCountTotal;
          // Chèn insertNum cột NGAY SAU cột hiện tại
          newSheet.insertColumnsAfter(insertPos, insertNum);
        
          // Chuẩn bị dữ liệu để set cho tất cả các hàng
          const splitData = [];

          for (let r = 0; r < data.length; r++) {
            const cellValue = String(data[r][c] || '').trim();
            const cellParts = cellValue.split('|').map(p => p.trim());
            
            // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
            while (cellParts.length < parts.length) cellParts.push('');
            
            splitData.push(cellParts);
          }

          // Ghi dữ liệu vào vùng vừa chèn + cột gốc
          newSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

          const mergeWidth = insertNum + 1;
          if (mergeWidth >= 2) {
            newSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
          }

          insertCountTotal += insertNum;
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);

        // Paste values toàn bộ để loại bỏ công thức
        const dataRange = newSheet.getDataRange();
        const lastR = dataRange.getLastRow();
        const lastC = dataRange.getLastColumn();

        if (lastR >= 2) {
          const valuesOnly = newSheet.getRange(2, 1, lastR - 1, lastC).getValues();
          newSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
          newSheet.getRange(1, 1, lastR, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
        }

        // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
        if (summarySheet) {
          const gid = newSheet.getSheetId();
          const summary_row = 4 + index;
          const participant_count_col = 9 + index * 3;
          const average_score_col = 11 + index * 3;
          const targetRow = 3 + 33 * index;

          summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
          summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
          summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
          summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
          summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$K:$K);2);"")`);
          
          const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
          const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
          summarySheet.getRange(5, average_score_col).setFormula(newFormula);

          scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

          if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
            // Xóa các cột thừa từ average_score_col + 1 của index cuối cùng đến hết các cột của trang tính
            const lastColSummary = summarySheet.getLastColumn();
            
            if (lastColSummary > average_score_col) {
              const colsToDelete = lastColSummary - average_score_col;
              summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
              
              Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
            }

            // Xóa các dòng thừa từ targetRow + 32 của index cuối cùng đền hết các dòng của trang tính phổ điểm
            const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
            
            if (lastRowScoreDistribution > targetRow) {
              const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
              scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

              Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
            }
          }
        }

        // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
        const examStdListCol = 9 + index;
        newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!K:K;"")) }`);

        // Xóa các cột thừa từ examStdListCol + 1 của index cuối cùng đến hết các cột của trang tính
        if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
          const lastColStdList = newReportStdList.getLastColumn();
          
          if (lastColStdList > examStdListCol) {
            const colsToDelete = lastColStdList - examStdListCol;
            newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
            
            Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
          }
        }
        Logger.log(`✓ Hoàn thành tạo sheet: ${newSheetName}`);
      } catch (err) {
        Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
        return;
      }
    });

    // Xóa templateSheet
    newReportSS.deleteSheet(templateSheet);

    SpreadsheetApp.flush();
    Utilities.sleep(1500);

    const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

    // Ghi tiêu đề vào ô A1 của Summary sheet
    summarySheet.getRange('A1').setValue(newTitle);
    
    const lastColSummary = summarySheet.getLastColumn();
    if (lastColSummary >= 4) {
      const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
      summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
      Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
    }

    const lastRowStd = newReportStdList.getLastRow();
    const lastColStd = newReportStdList.getLastColumn();
    
    if (lastRowStd >= 2 && lastColStd >= 1) {
      const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
      newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
      Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);
    
    Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
  } catch (e) {
    Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
  }
}

function copyDataReportKSCLTC(gsReportFileSS, newReportSS, accSheet, examDate) {
  try {
    Logger.log('Bắt đầu copyDataReportKSCLTC...');
    // === 1. Xử lý Danh sách học sinh ===
    const fileReportDownloadName = gsReportFileSS.getName();

    // Tách tên trường và khối lớp
    const fileReportDownloadParts = fileReportDownloadName.split('_');
    let schoolName = '';
    let classBlock = '';

    if (fileReportDownloadParts.length >= 2) {
      schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
      classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
    } else {
      // Trường hợp không có dấu _
      schoolName = fileName;
      classBlock = '';
    }

    newReportSS.setName(`${schoolName}_${classBlock}_${examDate}`);

    const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
    const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

    if (newReportStdList) {
      // Clear dữ liệu cũ
      const stdLastRow = newReportStdList.getLastRow();
      if (stdLastRow >= 3) {
        newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
      }

      const accLastRow = accSheet.getLastRow();
      if (accLastRow >= 7) {
        const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

        let filteredAccData = [];

        if (classBlock && classBlock.startsWith('Khối ')) {
  
          let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

          // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
          if (blockNumber.startsWith('0') && blockNumber.length > 1) {
            blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
          }

          const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

          filteredAccData = accData.filter(row => {
            const classValue = String(row[4] || '').trim();   // Cột E (index 4)
            return classValue === targetClassName;
          });

          Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
        } else {
          filteredAccData = accData;
          Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
        }

        newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

        Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
      } else {
        Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
      }
    } else {
      Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
    }

    SpreadsheetApp.flush();

    // === 2. Lấy template sheet để nhân bản ===
    const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
    if (!templateSheet) {
      Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
      return;
    }

    // Lấy tất cả các sheet môn học từ file nguồn
    const sourceSheets = gsReportFileSS.getSheets();

    // Mảng theo dõi số lần sử dụng của mỗi tên môn (để xử lý "Tự chọn")
    // Cấu trúc: [{ sheetName: "Bài thi Toán", count: 2, sheetId: '123456789' }, ...]
    const sheetUsageCounts = [];

    sourceSheets.forEach(sourceSheet => {
      const sourceSheetName = sourceSheet.getName();
      const subjectName = sourceSheetName.split('-')[0].trim();
      const baseNewSheetName = `Bài thi ${subjectName}`;

      try {
        Logger.log(`Đang xử lý: ${sourceSheetName}`);

        let isDuplicate = false;
        let usageIndex = -1;

        // Kiểm tra môn này đã tồn tại chưa
        for (let i = 0; i < sheetUsageCounts.length; i++) {
          if (sheetUsageCounts[i].sheetName === baseNewSheetName) {
            usageIndex = i;
            isDuplicate = true;
            break;
          }
        }

        if (isDuplicate) {
          // === XỬ LÝ TRƯỜNG HỢP MÔN TỰ CHỌN (đã có sheet) ===
          const existingInfo = sheetUsageCounts[usageIndex];
          const existingSheet = newReportSS.getSheetById(existingInfo.sheetId);

          if (!existingSheet) {
            Logger.log(`⚠ Không tìm thấy sheet cũ: ${baseNewSheetName}`);
            return;
          }

          // Lấy dữ liệu hiện có trong sheet cũ (từ dòng 6)
          const existingLastRow = existingSheet.getLastRow();
          let existingData = [];
          if (existingLastRow >= 6) {
            existingData = existingSheet.getRange(6, 1, existingLastRow - 5, 162).getValues();
          }

          // Lấy dữ liệu mới từ sourceSheet
          const lastRowSource = sourceSheet.getLastRow();
          if (lastRowSource < 7) {
            Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
            return;
          }

          const newData = getSourceDataForCopy(sourceSheet);

          // So sánh và cập nhật dữ liệu (lọc trùng theo cột C)
          const updatedData = mergeDuplicateStudentData(existingData, newData, existingInfo.count);

          // Xóa dữ liệu cũ và ghi dữ liệu đã merge
          if (updatedData.length > 0) {
            // Loại bỏ 2 cột đầu tiên của updatedData
            const dataToPaste = updatedData.map(row => row.slice(2));

            existingSheet.getRange(6, 3, existingSheet.getLastRow() - 5, 160).clearContent();
            existingSheet.getRange(6, 3, dataToPaste.length, dataToPaste[0].length).setValues(dataToPaste);
          }

          // Tăng count
          existingInfo.count += 1;

          targetSheet = existingSheet;
          Logger.log(`✓ Đã merge dữ liệu tự chọn ${existingInfo.count} vào sheet "${baseNewSheetName}"`);

        } else {
          // === XỬ LÝ MÔN MỚI - Nhân bản từ template ===
          const newSheet = templateSheet.copyTo(newReportSS);
          newSheet.setName(baseNewSheetName);

          // Ghi tiêu đề
          newSheet.getRange('A2').setValue(baseNewSheetName);

          // Copy dữ liệu từ source
          const newData = getSourceDataForCopy(sourceSheet);
          if (newData.length > 0) {
            newSheet.getRange(6, 1, newData.length, newData[0].length).setValues(newData);
          }

          // Thêm vào mảng theo dõi
          sheetUsageCounts.push({
            sheetName: baseNewSheetName,
            count: 1,
            sheetId: newSheet.getSheetId()
          });

          targetSheet = newSheet;
          Logger.log(`✓ Đã tạo sheet mới "${baseNewSheetName}" và copy dữ liệu`);
        }
      } catch (err) {
        Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
        return;
      }
    });
    
    SpreadsheetApp.flush();

    // Xóa bớt biểu đồ không dùng đến trong newReportSS
    const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
    const charts = scoreDistributionSheet.getCharts();

    if (!charts || charts.length === 0) {
      Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
      return;
    }

    if (charts.length > sheetUsageCounts.length) {
      for (let i = sheetUsageCounts.length; i < charts.length; i++) {
        scoreDistributionSheet.removeChart(charts[i]);
      }
    }

    // Lặp qua các sheet để xử lý BC
    for (let i = 0; i < sheetUsageCounts.length; i++) {
      const examSheetInfo = sheetUsageCounts[i];
      const newSheetName = examSheetInfo.sheetName;
      const examSheet = newReportSS.getSheetById(examSheetInfo.sheetId);
      
      if (!examSheet) {
        Logger.log(`⚠ Không tìm thấy sheet : ${examSheetInfo.sheetName}`);
        continue;
      }

      // Copy dữ liệu từ dòng 5 để loại bỏ công thức
      const newLastRow = examSheet.getLastRow();
      const newLastCol = examSheet.getLastColumn();
      
      if (newLastRow >= 5 && newLastCol >= 1) {
        const dataFromRow5 = examSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
        examSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Xóa cột M đến FF
      const START_COL = 13;
      const END_COL = 162;
      if (examSheet.getLastColumn() >= START_COL) {
        const colsToDelete1 = Math.min(END_COL, examSheet.getLastColumn()) - START_COL + 1;
        if (colsToDelete1 > 0) {
          examSheet.deleteColumns(START_COL, colsToDelete1);
        }
      }

      // Xóa cột mà dòng 5 trống (từ phải sang trái)
      let firstEmptyCol = -1;
      let lastNewShetCol = examSheet.getLastColumn();
      
      for (let col = 13; col < lastNewShetCol; col++) {
        if (!examSheet.getRange(5, col).getValue()?.toString().trim()) {
          firstEmptyCol = col;
          break;
        }
      }

      // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
      if (firstEmptyCol !== -1) {
        const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
        examSheet.deleteColumns(firstEmptyCol, numColsToDelete);
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Tách dữ liệu câu hỏi đúng sai
      const START_ROW = 6;

      const lastColNew = examSheet.getLastColumn();
      const lastRow = examSheet.getLastRow();

      if (lastColNew < START_COL || lastRow < START_ROW) return;
      
      const numRows = lastRow - START_ROW + 1;
      const numCols = lastColNew - START_COL + 1;
      let insertCountTotal = 0;

      const data = examSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

      for (let c = 0; c < data[0].length; c++) {
        const row6Value = String(data[0][c] || '').trim();
        if (!row6Value.includes('|')) continue;
        const parts = row6Value.split('|').map(p => p.trim());
        const insertNum = parts.length - 1;
        if (insertNum <= 0) continue;
        const insertPos = START_COL + c + insertCountTotal;
        // Chèn insertNum cột NGAY SAU cột hiện tại
        examSheet.insertColumnsAfter(insertPos, insertNum);
      
        // Chuẩn bị dữ liệu để set cho tất cả các hàng
        const splitData = [];

        for (let r = 0; r < data.length; r++) {
          const cellValue = String(data[r][c] || '').trim();
          const cellParts = cellValue.split('|').map(p => p.trim());
          
          // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
          while (cellParts.length < parts.length) cellParts.push('');
          
          splitData.push(cellParts);
        }

        // Ghi dữ liệu vào vùng vừa chèn + cột gốc
        examSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

        const mergeWidth = insertNum + 1;
        if (mergeWidth >= 2) {
          examSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
        }

        insertCountTotal += insertNum;
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Paste values toàn bộ để loại bỏ công thức
      const dataRange = examSheet.getDataRange();
      const lastR = dataRange.getLastRow();
      const lastC = dataRange.getLastColumn();

      if (lastR >= 2) {
        const valuesOnly = examSheet.getRange(2, 1, lastR - 1, lastC).getValues();
        examSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
        examSheet.getRange(1, 1, lastRow, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
      }

      // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
      if (summarySheet) {
        const gid = examSheet.getSheetId();
        const summary_row = 4 + i;
        const participant_count_col = 9 + i * 3;
        const average_score_col = 11 + i * 3;
        const targetRow = 3 + 33 * i;

        summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
        summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${newSheetName}")`);
        summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
        summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
        summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$L:$L);2);"")`);

        const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
        const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
        summarySheet.getRange(5, average_score_col).setFormula(newFormula);

        scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

        if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
          // Xóa các cột thừa từ average_score_col + 1 của i cuối cùng đến hết các cột của trang tính
          const lastColSummary = summarySheet.getLastColumn();
          
          if (lastColSummary > average_score_col) {
            const colsToDelete = lastColSummary - average_score_col;
            summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
            
            Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
          }

          // Xóa các dòng thừa từ targetRow + 32 của i cuối cùng đền hết các dòng của trang tính phổ điểm
          const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
          
          if (lastRowScoreDistribution > targetRow) {
            const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
            scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

            Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
          }
        }
      }

      // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
      const examStdListCol = 9 + i;
      newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!L:L;"")) }`);

      // Xóa các cột thừa từ examStdListCol + 1 của i cuối cùng đến hết các cột của trang tính
      if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
        const lastColStdList = newReportStdList.getLastColumn();
        
        if (lastColStdList > examStdListCol) {
          const colsToDelete = lastColStdList - examStdListCol;
          newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
          
          Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
        }
      }
    }

    // Xóa templateSheet
    newReportSS.deleteSheet(templateSheet);

    const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

    // Ghi tiêu đề vào ô A1 của Summary sheet
    summarySheet.getRange('A1').setValue(newTitle);
    
    const lastColSummary = summarySheet.getLastColumn();
    if (lastColSummary >= 4) {
      const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
      summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
      Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
    }

    const lastRowStd = newReportStdList.getLastRow();
    const lastColStd = newReportStdList.getLastColumn();
    
    if (lastRowStd >= 2 && lastColStd >= 1) {
      const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
      newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
      Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);
    
    Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
  } catch (e) {
    Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
  }
}

function copyDataReportSO(gsReportFileSS, newReportSS, accSheet, examDate) {
  try {
    Logger.log('Bắt đầu copyDataReportSO...');
    // === 1. Xử lý Danh sách học sinh ===
    const fileReportDownloadName = gsReportFileSS.getName();

    // Tách tên trường và khối lớp
    const fileReportDownloadParts = fileReportDownloadName.split('_');
    let schoolName = '';
    let classBlock = '';

    if (fileReportDownloadParts.length >= 2) {
      schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
      classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
    } else {
      // Trường hợp không có dấu _
      schoolName = fileName;
      classBlock = '';
    }

    newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

    const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
    const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

    if (newReportStdList) {
      // Clear dữ liệu cũ
      const stdLastRow = getLastDataRowInColumn(newReportStdList, 7);
      if (stdLastRow >= 3) {
        newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
      }

      const accLastRow = getLastDataRowInColumn(accSheet, 5);
      if (accLastRow >= 2) {
        const accData = accSheet.getRange('A2:E' + accLastRow).getValues();
        const seenAccounts = new Set();
        const accProcessedData = [];

        accData.map(row => {
          const acc = row[4];

          if (acc && !seenAccounts.has(acc)) {
            seenAccounts.add(acc);

            const newRow = new Array(7).fill(''); // khởi tạo mảng
            // Copy các cột từ nguồn vào newRow tương ứng
            newRow[2] = row[3];     // Họ tên
            newRow[4] = row[2];     // Lớp
            newRow[5] = row[1];     // Trường
            newRow[6] = row[4];     // Tài khoản

            accProcessedData.push(newRow);
          }
        });

        if (accProcessedData.length > 0) {
          newReportStdList.getRange(3, 1, accProcessedData.length, 7)
            .setValues(accProcessedData);
          
          Logger.log(`✓ Đã copy ${accProcessedData.length} học sinh **duy nhất** vào sheet Danh sách (từ dòng 3)`);
        } else {
          Logger.log('Không có dữ liệu học sinh hợp lệ sau khi lọc trùng tài khoản');
        }
      } else {
        Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
      }
    } else {
      Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);   // Chờ công thức tính toán

    // === 2. Lấy template sheet để nhân bản ===
    const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
    if (!templateSheet) {
      Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
      return;
    }

    // Lấy tất cả các sheet môn học từ file nguồn
    const sourceSheets = gsReportFileSS.getSheets();

    // Xóa bớt biểu đồ không dùng đến trong newReportSS
    const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
    const charts = scoreDistributionSheet.getCharts();

    if (!charts || charts.length === 0) {
      Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
      return;
    }

    if (charts.length > sourceSheets.length) {
      for (let i = sourceSheets.length; i < charts.length; i++) {
        scoreDistributionSheet.removeChart(charts[i]);
      }
    }

    sourceSheets.forEach((sourceSheet, index) => {
      const sourceSheetName = sourceSheet.getName();
      const subjectName = sourceSheetName.split('-')[0].trim();
      const newSheetName = `Bài thi ${subjectName}`;

      try {
        Logger.log(`Đang xử lý môn: ${subjectName}`);
        // 1. Nhân bản sheet từ template
        const newSheet = templateSheet.copyTo(newReportSS);
        newSheet.setName(newSheetName);
        
        // Ghi tiêu đề
        newSheet.getRange('A2').setValue(`Bài thi ${subjectName}`);

        // 2. Copy dữ liệu từ sourceSheet bắt đầu từ dòng 7
        const sourceLastRow = getLastDataRowInColumn(sourceSheet);
        if (sourceLastRow < 7) {
          Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
          return;
        }

        const sourceData = sourceSheet.getRange(7, 1, sourceLastRow - 6, sourceSheet.getLastColumn()).getValues();
        
        const processedData = sourceData.map(row => {
          const newRow = new Array(162).fill(''); // khởi tạo mảng an toàn

          // Copy các cột từ nguồn vào newRow tương ứng
          for (let i = 2; i < 162; i++) {
            if (i < 6) {
              newRow[i] = row[i-1] != null ? row[i-1] : '';
            } else if (i > 5 && i < 12) {
              newRow[i] = row[i] != null ? row[i] : '';
            } else {
              newRow[i] = row[i+1] != null ? row[i+1] : '';
            }
          }

          return newRow;
        });

        // Dán dữ liệu
        if (processedData.length > 0) {
          newSheet.getRange(6, 1, processedData.length, processedData[0].length)
                    .setValues(processedData);

          Logger.log(`✓ Đã copy dữ liệu từ sheet nguồn ${sourceSheetName}`);
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);   // Chờ công thức tính toán

        // 3. Copy dữ liệu từ dòng 5 để loại bỏ công thức
        const newLastRow = newSheet.getLastRow();
        const newLastCol = newSheet.getLastColumn();

        if (newLastRow >= 5 && newLastCol >= 1) {
          const dataFromRow5 = newSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
          newSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);

        // Xóa cột M đến FF
        const colM = 13;
        const colFF = 162;
        if (newSheet.getLastColumn() >= colM) {
          const colsToDelete1 = Math.min(colFF, newSheet.getLastColumn()) - colM + 1;
          if (colsToDelete1 > 0) {
            newSheet.deleteColumns(colM, colsToDelete1);
          }
        }

        // Xóa cột mà dòng 5 trống (từ phải sang trái)
        let firstEmptyCol = -1;
        let lastNewShetCol = newSheet.getLastColumn();
        
        for (let col = 13; col < lastNewShetCol; col++) {
          if (!newSheet.getRange(5, col).getValue()?.toString().trim()) {
            firstEmptyCol = col;
            break;
          }
        }

        // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
        if (firstEmptyCol !== -1) {
          const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
          newSheet.deleteColumns(firstEmptyCol, numColsToDelete);
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);
        
        // Tách dữ liệu câu hỏi đúng sai
        const START_COL = 12;
        const START_ROW = 6;

        const lastColNew = newSheet.getLastColumn();
        const lastRow = newSheet.getLastRow();

        if (lastColNew < START_COL || lastRow < START_ROW) return;
        
        const numRows = lastRow - START_ROW + 1;
        const numCols = lastColNew - START_COL + 1;
        let insertCountTotal = 0;

        const data = newSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

        for (let c = 0; c < data[0].length; c++) {
          const row6Value = String(data[0][c] || '').trim();
          if (!row6Value.includes('|')) continue;
          const parts = row6Value.split('|').map(p => p.trim());
          const insertNum = parts.length - 1;
          if (insertNum <= 0) continue;
          const insertPos = START_COL + c + insertCountTotal;
          // Chèn insertNum cột NGAY SAU cột hiện tại
          newSheet.insertColumnsAfter(insertPos, insertNum);
        
          // Chuẩn bị dữ liệu để set cho tất cả các hàng
          const splitData = [];

          for (let r = 0; r < data.length; r++) {
            const cellValue = String(data[r][c] || '').trim();
            const cellParts = cellValue.split('|').map(p => p.trim());
            
            // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
            while (cellParts.length < parts.length) cellParts.push('');
            
            splitData.push(cellParts);
          }

          // Ghi dữ liệu vào vùng vừa chèn + cột gốc
          newSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

          const mergeWidth = insertNum + 1;
          if (mergeWidth >= 2) {
            newSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
          }

          insertCountTotal += insertNum;
        }

        SpreadsheetApp.flush();
        Utilities.sleep(1500);

        // Paste values toàn bộ để loại bỏ công thức
        const dataRange = newSheet.getDataRange();
        const lastR = dataRange.getLastRow();
        const lastC = dataRange.getLastColumn();

        if (lastR >= 2) {
          const valuesOnly = newSheet.getRange(2, 1, lastR - 1, lastC).getValues();
          newSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
          newSheet.getRange(1, 1, lastR, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
        }

        // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
        if (summarySheet) {
          const gid = newSheet.getSheetId();
          const summary_row = 4 + index;
          const participant_count_col = 9 + index * 3;
          const average_score_col = 11 + index * 3;
          const targetRow = 3 + 33 * index;

          summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
          summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
          summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
          summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
          summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$L:$L);2);"")`);
          
          const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
          const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
          summarySheet.getRange(5, average_score_col).setFormula(newFormula);


          scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

          if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
            // Xóa các cột thừa từ average_score_col + 1 của index cuối cùng đến hết các cột của trang tính
            const lastColSummary = summarySheet.getLastColumn();
            
            if (lastColSummary > average_score_col) {
              const colsToDelete = lastColSummary - average_score_col;
              summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
              
              Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
            }

            // Xóa các dòng thừa từ targetRow + 32 của index cuối cùng đền hết các dòng của trang tính phổ điểm
            const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
            
            if (lastRowScoreDistribution > targetRow) {
              const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
              scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

              Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
            }
          }
        }

        // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
        const examStdListCol = 9 + index;
        newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!K:K;"")) }`);

        // Xóa các cột thừa từ examStdListCol + 1 của index cuối cùng đến hết các cột của trang tính
        if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
          const lastColStdList = newReportStdList.getLastColumn();
          
          if (lastColStdList > examStdListCol) {
            const colsToDelete = lastColStdList - examStdListCol;
            newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
            
            Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
          }
        }
        Logger.log(`✓ Hoàn thành tạo sheet: ${newSheetName}`);
      } catch (err) {
        Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
        return;
      }
    });

    // Xóa templateSheet
    newReportSS.deleteSheet(templateSheet);

    SpreadsheetApp.flush();
    Utilities.sleep(1500);

    const newTitle = `THI KHẢO SÁT ${classBlock} - ${schoolName}`;

    // Ghi tiêu đề vào ô A1 của Summary sheet
    summarySheet.getRange('A1').setValue(newTitle);
    
    const lastColSummary = summarySheet.getLastColumn();
    if (lastColSummary >= 4) {
      const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
      summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
      Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
    }

    const lastRowStd = newReportStdList.getLastRow();
    const lastColStd = newReportStdList.getLastColumn();
    
    if (lastRowStd >= 2 && lastColStd >= 1) {
      const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
      newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
      Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
    }

    SpreadsheetApp.flush();
    
    Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
  } catch (e) {
    Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
  }
}

function copyDataReportSOTC(gsReportFileSS, newReportSS, accSheet, examDate) {
  try {
    Logger.log('Bắt đầu copyDataReportSOTC...');
    // === 1. Xử lý Danh sách học sinh ===
    const fileReportDownloadName = gsReportFileSS.getName();

    // Tách tên trường và khối lớp
    const fileReportDownloadParts = fileReportDownloadName.split('_');
    let schoolName = '';
    let classBlock = '';

    if (fileReportDownloadParts.length >= 2) {
      schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
      classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
    } else {
      // Trường hợp không có dấu _
      schoolName = fileName;
      classBlock = '';
    }

    newReportSS.setName(`${schoolName}_${classBlock}_${examDate}`);

    const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
    const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

    if (newReportStdList) {
      // Clear dữ liệu cũ
      const stdLastRow = newReportStdList.getLastRow();
      if (stdLastRow >= 3) {
        newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
      }

      const accLastRow = getLastDataRowInColumn(accSheet, 5);
      if (accLastRow > 1) {
        const accData = accSheet.getRange('A2:E' + accLastRow).getValues();
        const seenAccounts = new Set();
        const accProcessedData = [];

        accData.map(row => {
          const acc = row[4];

          if (acc && !seenAccounts.has(acc)) {
            seenAccounts.add(acc);

            const newRow = new Array(7).fill(''); // khởi tạo mảng
            // Copy các cột từ nguồn vào newRow tương ứng
            newRow[2] = row[3];     // Họ tên
            newRow[4] = row[2];     // Lớp
            newRow[5] = row[1];     // Trường
            newRow[6] = row[4];     // Tài khoản

            accProcessedData.push(newRow);
          }
        });

        if (accProcessedData.length > 0) {
          newReportStdList.getRange(3, 1, accProcessedData.length, 7)
            .setValues(accProcessedData);
          
          Logger.log(`✓ Đã copy ${accProcessedData.length} học sinh **duy nhất** vào sheet Danh sách (từ dòng 3)`);
        } else {
          Logger.log('Không có dữ liệu học sinh hợp lệ sau khi lọc trùng tài khoản');
        }
      } else {
        Logger.log('Không có dữ liệu học sinh trong accSheet.');
      }
    } else {
      Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID');
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1500);   // Chờ công thức tính toán

    // === 2. Lấy template sheet để nhân bản ===
    const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
    if (!templateSheet) {
      Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
      return;
    }

    // Lấy tất cả các sheet môn học từ file nguồn
    const sourceSheets = gsReportFileSS.getSheets();

    // Mảng theo dõi số lần sử dụng của mỗi tên môn (để xử lý "Tự chọn")
    // Cấu trúc: [{ sheetName: "Bài thi Toán", count: 2, sheetId: '123456789' }, ...]
    const sheetUsageCounts = [];

    sourceSheets.forEach(sourceSheet => {
      const sourceSheetName = sourceSheet.getName();
      const subjectName = sourceSheetName.split('-')[0].trim();
      const baseNewSheetName = `Bài thi ${subjectName}`;

      try {
        Logger.log(`Đang xử lý: ${sourceSheetName}`);

        let isDuplicate = false;
        let usageIndex = -1;

        // Kiểm tra môn này đã tồn tại chưa
        for (let i = 0; i < sheetUsageCounts.length; i++) {
          if (sheetUsageCounts[i].sheetName === baseNewSheetName) {
            usageIndex = i;
            isDuplicate = true;
            break;
          }
        }

        if (isDuplicate) {
          // === XỬ LÝ TRƯỜNG HỢP MÔN TỰ CHỌN (đã có sheet) ===
          const existingInfo = sheetUsageCounts[usageIndex];
          const existingSheet = newReportSS.getSheetById(existingInfo.sheetId);

          if (!existingSheet) {
            Logger.log(`⚠ Không tìm thấy sheet cũ: ${baseNewSheetName}`);
            return;
          }

          // Lấy dữ liệu hiện có trong sheet cũ (từ dòng 6)
          const existingLastRow = existingSheet.getLastRow();
          let existingData = [];
          if (existingLastRow > 5) {
            existingData = existingSheet.getRange(6, 1, existingLastRow - 5, 163).getValues();
          }

          // Lấy dữ liệu mới từ sourceSheet
          const lastRowSource = getLastDataRowInColumn(sourceSheet, 3);
          if (lastRowSource < 7) {
            Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
            return;
          }

          const sourceData = sourceSheet.getRange(7, 1, lastRowSource - 6, sourceSheet.getLastColumn()).getValues();
          const newData = sourceData.map(row => {
            const newRow = new Array(163).fill('');

            // Copy các cột từ nguồn vào newRow tương ứng
            for (let i = 2; i < 163; i++) {
              if (i < 6) {
                newRow[i] = row[i-1] != null ? row[i-1] : '';
              } else if (i === 6) {
                newRow[i] = 'Tự chọn 1';
              } else if (i > 6 && i < 13) {
                newRow[i] = row[i+1] != null ? row[i+1] : '';
              } else {
                newRow[i] = row[i+2] != null ? row[i+2] : '';
              }
            }

            return newRow;
          });

          // So sánh và cập nhật dữ liệu (lọc trùng theo cột C)
          const colCIndex = 2; // Cột C
          const selfSelectCol = 6;
          const updatedData = [...existingData];
          
          newData.forEach(newRow => {
            const studentKey = newRow[colCIndex]; // giá trị cột C để nhận diện học sinh
            if (!studentKey) return;

            let found = false;

            for (let i = 0; i < updatedData.length; i++) {
              if (updatedData[i][colCIndex] === studentKey) {
                found = true;
                // So sánh cột M
                const colLIndex = 12;
                const oldScore = parseFloat(updatedData[i][colLIndex]) || 0;
                const newScore = parseFloat(newRow[colLIndex]) || 0;

                if (newScore > oldScore || oldScore === 0) {
                  // Thay thế dữ liệu mới
                  newRow[selfSelectCol] = `Tự chọn ${existingInfo.count + 1}`; // Ghi nhãn Tự chọn
                  updatedData[i] = [...newRow];
                }
                break;
              }
            }

            if (!found) {
              // Thêm học sinh mới vào cuối
              const newRowCopy = [...newRow];
              newRowCopy[selfSelectCol] = `Tự chọn ${existingInfo.count + 1}`;
              updatedData.push(newRowCopy);
            }
          });


          // Xóa dữ liệu cũ và ghi dữ liệu đã merge
          if (updatedData.length > 0) {
            // Loại bỏ 2 cột đầu tiên của updatedData
            const dataToPaste = updatedData.map(row => row.slice(2));

            existingSheet.getRange(6, 3, existingSheet.getLastRow() - 5, 161).clearContent();
            existingSheet.getRange(6, 3, dataToPaste.length, dataToPaste[0].length).setValues(dataToPaste);
          }

          // Tăng count
          existingInfo.count += 1;

          Logger.log(`✓ Đã merge dữ liệu tự chọn ${existingInfo.count} vào sheet "${baseNewSheetName}"`);
        } else {
          // === XỬ LÝ MÔN MỚI - Nhân bản từ template ===
          const newSheet = templateSheet.copyTo(newReportSS);
          newSheet.setName(baseNewSheetName);

          // Ghi tiêu đề
          newSheet.getRange('A2').setValue(baseNewSheetName);

          // Copy dữ liệu từ source
          const lastRowSource = getLastDataRowInColumn(sourceSheet, 3);
          if (lastRowSource < 7) {
            Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
            return;
          }

          const sourceData = sourceSheet.getRange(7, 1, lastRowSource - 6, sourceSheet.getLastColumn()).getValues();
          const newData = sourceData.map(row => {
            const newRow = new Array(163).fill('');

            // Copy các cột từ nguồn vào newRow tương ứng
            for (let i = 2; i < 163; i++) {
              if (i < 6) {
                newRow[i] = row[i-1] != null ? row[i-1] : '';
              } else if (i === 6) {
                newRow[i] = 'Tự chọn 1';
              } else if (i > 6 && i < 13) {
                newRow[i] = row[i+1] != null ? row[i+1] : '';
              } else {
                newRow[i] = row[i+2] != null ? row[i+2] : '';
              }
            }

            return newRow;
          });

          if (newData.length > 0) {
            newSheet.getRange(6, 1, newData.length, newData[0].length).setValues(newData);
          }

          // Thêm vào mảng theo dõi
          sheetUsageCounts.push({
            sheetName: baseNewSheetName,
            count: 1,
            sheetId: newSheet.getSheetId()
          });

          Logger.log(`✓ Đã tạo sheet mới "${baseNewSheetName}" và copy dữ liệu`);
        }
      } catch (err) {
        Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
        return;
      }
    });
    
    SpreadsheetApp.flush();
    Utilities.sleep(1500);   // Chờ công thức tính toán

    // Xóa bớt biểu đồ không dùng đến trong newReportSS
    const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
    const charts = scoreDistributionSheet.getCharts();

    if (!charts || charts.length === 0) {
      Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
      return;
    }

    if (charts.length > sheetUsageCounts.length) {
      for (let i = sheetUsageCounts.length; i < charts.length; i++) {
        scoreDistributionSheet.removeChart(charts[i]);
      }
    }

    // Lặp qua các sheet để xử lý BC
    for (let i = 0; i < sheetUsageCounts.length; i++) {
      const examSheetInfo = sheetUsageCounts[i];
      const newSheetName = examSheetInfo.sheetName;
      const examSheet = newReportSS.getSheetById(examSheetInfo.sheetId);
      
      if (!examSheet) {
        Logger.log(`⚠ Không tìm thấy sheet : ${examSheetInfo.sheetName}`);
        continue;
      }

      // Copy dữ liệu từ dòng 5 để loại bỏ công thức
      const newLastRow = examSheet.getLastRow();
      const newLastCol = examSheet.getLastColumn();
      
      if (newLastRow >= 5 && newLastCol >= 1) {
        const dataFromRow5 = examSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
        examSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Xóa cột N đến FG
      const START_COL = 14;
      const END_COL = 163;
      if (examSheet.getLastColumn() >= START_COL) {
        const colsToDelete1 = Math.min(END_COL, examSheet.getLastColumn()) - START_COL + 1;
        if (colsToDelete1 > 0) {
          examSheet.deleteColumns(START_COL, colsToDelete1);
        }
      }

      // Xóa cột mà dòng 5 trống (từ phải sang trái)
      let firstEmptyCol = -1;
      let lastNewShetCol = examSheet.getLastColumn();
      
      for (let col = 14; col < lastNewShetCol; col++) {
        if (!examSheet.getRange(5, col).getValue()?.toString().trim()) {
          firstEmptyCol = col;
          break;
        }
      }

      // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
      if (firstEmptyCol !== -1) {
        const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
        examSheet.deleteColumns(firstEmptyCol, numColsToDelete);
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Tách dữ liệu câu hỏi đúng sai
      const START_ROW = 6;

      const lastColNew = examSheet.getLastColumn();
      const lastRow = examSheet.getLastRow();

      if (lastColNew < START_COL || lastRow < START_ROW) return;
      
      const numRows = lastRow - START_ROW + 1;
      const numCols = lastColNew - START_COL + 1;
      let insertCountTotal = 0;

      const data = examSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

      for (let c = 0; c < data[0].length; c++) {
        const row6Value = String(data[0][c] || '').trim();
        if (!row6Value.includes('|')) continue;
        const parts = row6Value.split('|').map(p => p.trim());
        const insertNum = parts.length - 1;
        if (insertNum <= 0) continue;
        const insertPos = START_COL + c + insertCountTotal;
        // Chèn insertNum cột NGAY SAU cột hiện tại
        examSheet.insertColumnsAfter(insertPos, insertNum);
      
        // Chuẩn bị dữ liệu để set cho tất cả các hàng
        const splitData = [];

        for (let r = 0; r < data.length; r++) {
          const cellValue = String(data[r][c] || '').trim();
          const cellParts = cellValue.split('|').map(p => p.trim());
          
          // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
          while (cellParts.length < parts.length) cellParts.push('');
          
          splitData.push(cellParts);
        }

        // Ghi dữ liệu vào vùng vừa chèn + cột gốc
        examSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

        const mergeWidth = insertNum + 1;
        if (mergeWidth >= 2) {
          examSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
        }

        insertCountTotal += insertNum;
      }

      SpreadsheetApp.flush();
      Utilities.sleep(1500);

      // Paste values toàn bộ để loại bỏ công thức
      const dataRange = examSheet.getDataRange();
      const lastR = dataRange.getLastRow();
      const lastC = dataRange.getLastColumn();

      if (lastR >= 2) {
        const valuesOnly = examSheet.getRange(2, 1, lastR - 1, lastC).getValues();
        examSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
        examSheet.getRange(1, 1, lastRow, lastCol).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
      }

      // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
      if (summarySheet) {
        const gid = examSheet.getSheetId();
        const summary_row = 4 + i;
        const participant_count_col = 9 + i * 3;
        const average_score_col = 11 + i * 3;
        const targetRow = 3 + 33 * i;

        summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
        summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${newSheetName}")`);
        summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
        summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
        summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$M:$M);2);"")`);
        
        const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
        const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
        summarySheet.getRange(5, average_score_col).setFormula(newFormula);

        scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

        if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
          // Xóa các cột thừa từ average_score_col + 1 của i cuối cùng đến hết các cột của trang tính
          const lastColSummary = summarySheet.getLastColumn();
          
          if (lastColSummary > average_score_col) {
            const colsToDelete = lastColSummary - average_score_col;
            summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
            
            Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
          }

          // Xóa các dòng thừa từ targetRow + 32 của i cuối cùng đền hết các dòng của trang tính phổ điểm
          const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
          
          if (lastRowScoreDistribution > targetRow) {
            const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
            scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

            Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
          }
        }
      }

      // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
      const examStdListCol = 9 + i;
      newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!M:M;"")) }`);

      // Xóa các cột thừa từ examStdListCol + 1 của i cuối cùng đến hết các cột của trang tính
      if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
        const lastColStdList = newReportStdList.getLastColumn();
        
        if (lastColStdList > examStdListCol) {
          const colsToDelete = lastColStdList - examStdListCol;
          newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
          
          Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
        }
      }
    }

    // Xóa templateSheet
    newReportSS.deleteSheet(templateSheet);

    const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

    // Ghi tiêu đề vào ô A1 của Summary sheet
    summarySheet.getRange('A1').setValue(newTitle);
    
    const lastColSummary = summarySheet.getLastColumn();
    if (lastColSummary >= 4) {
      const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
      summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
      Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
    }

    const lastRowStd = newReportStdList.getLastRow();
    const lastColStd = newReportStdList.getLastColumn();
    
    if (lastRowStd >= 2 && lastColStd >= 1) {
      const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
      newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
      Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
    }

    SpreadsheetApp.flush();

    Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
  } catch (e) {
    Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
  }
}

// function createReport() {
//   const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
//   const sourceSheet = spreadsheet.getSheetById(FOLLOW_EXAMS_SHEET_ID);

//   if (!sourceSheet) {
//     Logger.log(`Không tìm thấy sheet có id ${FOLLOW_EXAMS_SHEET_ID}`);
//     return;
//   }

//   const lastRow = sourceSheet.getLastRow();
//   if (lastRow < 2) return;

//   // Lấy dữ liệu
//   const data = sourceSheet.getRange(2, 1, lastRow - 1, 37).getValues()
//     .map((row, i) => ({
//       originalRow: i + 2,
//       values: row
//     }));

//   const queue = data.filter(item => item.values[24] === 'Đã tải BC' || item.values[24] === 'Đang xử lý');

//   queue.forEach(item => {
//     const row = item.values;
//     const rowNum = item.originalRow;

//     const examType = row[5];
//     const hasOptional = row[19] || '';
//     const templateFileId = row[27];
//     const accFileId      = row[30];
//     const sourceReportIdsStr = row[34];
//     const reportCreated = row[35].split(',').map(report => report.trim()).filter(report => report);
//     const reportCreatedNum = reportCreated.length;
//     const examDate = row[9].split(',')[0].trim();

//     const reports = [...reportCreated];

//     if (!templateFileId || !sourceReportIdsStr) {
//       Logger.log(`Dòng ${rowNum}: Thiếu template hoặc sourceReportIds`);
//       return;
//     }

//     sourceSheet.getRange(rowNum, 25).setValue('Đang xử lý');

//     const idsArray = sourceReportIdsStr.split(',').map(id => id.trim()).filter(id => id);

//     if (reportCreatedNum > 0) {
//         idsArray.splice(0, reportCreatedNum);
//     }

//     if (idsArray.length === 0) return;


//     // Mở các file phụ một lần (nếu có)
//     const accFileSS = SpreadsheetApp.openById(accFileId);
//     let accSheet = null;

//     if (examType === 'Thi Sở') {
//       const accSheets = accFileSS.getSheets();
//       if (accSheets.length === 0) {
//         Logger.log('File tài khoản không có sheet nào!');
//         return;
//       }
//       accSheet = accSheets[0];                    // Sheet đầu tiên
//     } else {
//       accSheet = accFileSS.getSheetByName(ACC_SHEET_NAME);
      
//       if (!accSheet) {
//         Logger.log(`Không tìm thấy sheet tên: ${ACC_SHEET_NAME}`);
//         return;
//       }
//     }

//     idsArray.forEach((sourceReportId, index) => {
//       try {
//         const gsReportFileSS = SpreadsheetApp.openById(sourceReportId);

//         if (!gsReportFileSS) {
//           Logger.log(`Không thể mở Source Report ID: ${sourceReportId}`);
//           return;
//         }

//         const fileName = gsReportFileSS.getName();

//         // Lấy template và tạo bản sao
//         const templateFile = DriveApp.getFileById(templateFileId);
//         const folder = DriveApp.getFolderById(ID_FOLDER_REPORT_DOWNLOAD_MANAGER);

//         const newReportFile = templateFile.makeCopy(fileName + ` - ${new Date().toISOString().slice(0,19)}`, folder);
//         const newReportId = newReportFile.getId();
//         Logger.log(newReportId);

//         const newReportSS = SpreadsheetApp.openById(newReportId);

//         if (!newReportSS) {
//           Logger.log(`Không thể mở New Report vừa tạo: ${newReportId}`);
//           return;
//         }

//         // === Copy dữ liệu vào file BC gsReportFileSS ===
//         // if (examType === 'Thi Sở' && hasOptional === 'Tự chọn') {
//         //   copyDataReportSOTC(gsReportFileSS, newReportSS, accSheet, examDate);
//         // } else 
        
//         if (examType === 'Thi Sở') {
//           return;
//           // copyDataReportSO(gsReportFileSS, newReportSS, accSheet, examDate);
//         } else if (examType === 'Thi đánh giá năng lực') {
//           copyDataReportDGNL(gsReportFileSS, newReportSS, accSheet, examDate);
//         } else if (hasOptional === 'Tự chọn') {
//           copyDataReportKSCLTC(gsReportFileSS, newReportSS, accSheet, examDate);
//         } else {
//           copyDataReportKSCL(gsReportFileSS, newReportSS, accSheet, examDate);
//         }

//         reports.push(newReportFile.getUrl());

//         sourceSheet.getRange(rowNum, 36, 1, 1).setValue(reports.join(','));

//         SpreadsheetApp.flush();
//       } catch (err) {
//         Logger.log(`Lỗi khi xử lý sourceReport ${sourceReportId} - Dòng ${rowNum}: ${err.toString()}`);
//       }
//     });

//     sourceSheet.getRange(rowNum, 36, 1, 1).setValue(reports.join(','));
//     sourceSheet.getRange(rowNum, 25, 1, 1).setValue('Done');
//     SpreadsheetApp.flush();
//     Logger.log(`Đã tạo xong báo cáo thi cho dòng ${rowNum}`);
//   });
// }

// function copyDataReportDGNL(gsReportFileSS, newReportSS, accSheet, examDate) {
//   try {
//     Logger.log('Bắt đầu copyDataReportDGNL...');

//     // === 1. Xử lý Danh sách học sinh ===
//     const fileReportDownloadName = gsReportFileSS.getName();

//     // Tách tên trường và khối lớp
//     const fileReportDownloadParts = fileReportDownloadName.split('_');
//     let schoolName = '';
//     let classBlock = '';

//     if (fileReportDownloadParts.length >= 2) {
//       schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
//       classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
//     } else {
//       // Trường hợp không có dấu _
//       schoolName = fileReportDownloadName;
//       classBlock = '';
//     }

//     newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

//     const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID_DGNL);

//     if (newReportStdList) {
//       // Clear dữ liệu cũ
//       const stdLastRow = newReportStdList.getLastRow();
//       if (stdLastRow >= 3) {
//         newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
//       }

//       const accLastRow = accSheet.getLastRow();
//       if (accLastRow >= 7) {
//         const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

//         let filteredAccData = [];

//         if (classBlock && classBlock.startsWith('Khối ')) {
  
//           let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

//           // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
//           if (blockNumber.startsWith('0') && blockNumber.length > 1) {
//             blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
//           }

//           const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

//           filteredAccData = accData.filter(row => {
//             const classValue = String(row[4] || '').trim();   // Cột E (index 4)
//             return classValue === targetClassName;
//           });

//           Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
//         } else {
//           filteredAccData = accData;
//           Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
//         }

//         newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

//         Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
//       } else {
//         Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
//       }
//     } else {
//       Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);   // Chờ công thức tính toán

//     // === 2. Copy dữ liệu theo môn học ===
//     const sourceSheets = gsReportFileSS.getSheets();
    
//     let khoaHocNextRow = 3;   // theo dõi dòng tiếp theo cho sheet Khoa học

//     sourceSheets.forEach(sourceSheet => {
//       const sourceSheetName = sourceSheet.getName();
//       const subjectName = sourceSheetName.split('-')[0].trim();
//       const normSubject = subjectName.toLowerCase().replace(/\s+/g, ' ');

//       let targetSheetId = '';
//       if (normSubject.includes('định lượng') || normSubject === TU_DUY_DINH_LUONG_SHEET_NAME.toLowerCase()) {
//         targetSheetId = TU_DUY_DINH_LUONG_GID;
//       } else if (normSubject.includes('định tính') || normSubject === TU_DUY_DINH_TINH_SHEET_NAME.toLowerCase()) {
//         targetSheetId = TU_DUY_DINH_TINH_GID;
//       } else if (normSubject.includes('tiếng anh') || normSubject.includes('tieng anh') || normSubject === TIENG_ANH_SHEET_NAME.toLowerCase()) {
//         targetSheetId = TIENG_ANH_GID;
//       } else {
//         targetSheetId = KHOA_HOC_GID;
//       }

//       const targetSheet = newReportSS.getSheetById(targetSheetId);
//       if (!targetSheet) {
//         Logger.log(`⚠ Không tìm thấy target sheet với GID: ${targetSheetId} (${subjectName})`);
//         return;
//       }

//       const sourceLastRow = getLastDataRowInColumn(sourceSheet);
//       if (sourceLastRow < 7) {
//         Logger.log(`Không có dữ liệu ở sheet nguồn: ${sourceSheetName}`);
//         return;
//       }

//       const sourceData = sourceSheet.getRange(7, 1, sourceLastRow - 6, sourceSheet.getLastColumn()).getValues();
//       const sourceColCount = sourceSheet.getLastColumn();
//       const numCols = Math.max(163, sourceColCount);

//       // Xử lý dữ liệu (chỉ trên dữ liệu đã lọc)
//       const processedData = sourceData.map(row => {
//         const newRow = new Array(numCols).fill(''); // khởi tạo mảng an toàn với độ dài đồng nhất

//         // copy cột A-C nguồn → B-D target
//         newRow[2] = row[1];
//         newRow[3] = row[2];

//         // copy cột E nguồn → E target
//         newRow[4] = row[4] ? String(row[4]).split('-')[0].trim() : '';

//         // Cột F = subjectName
//         newRow[5] = subjectName;

//         if (targetSheetId === KHOA_HOC_GID) {
//           // Copy cột G-K nguồn → G-K target
//           for (let i = 6; i <= 10; i++) {
//             newRow[i] = row[i] != null ? row[i] : '';
//           }
//         } else {
//           // copy cột G-L nguồn → G-L target
//           for (let i = 6; i <= 11; i++) {
//             newRow[i] = row[i] != null ? row[i] : '';
//           }
//         }

//         // Xử lý điểm
//         if (targetSheetId === KHOA_HOC_GID) {
//           const scorePerQuestion = row[6] ? 10 / Number(row[6]) : 10;
          
//           newRow[11] = row[7] ? scorePerQuestion * Number(row[7]) : 0;
//           newRow[12] = newRow[11] ? newRow[11] * (Number(row[6] || 10) / 10) : 0;
//         } else {
//           // Cột M: quy đổi điểm
//           newRow[12] = row[11] ? row[11] * (row[6] || 10) / 10 : 0;
//         }

//         // Copy từ cột N trở đi
//         for (let i = 13; i < row.length; i++) {
//           newRow[i] = row[i] != null ? row[i] : '';
//         }

//         return newRow;
//       });

//       // Xác định vị trí dán
//       let startRow;
//       if (targetSheetId === KHOA_HOC_GID) {
//         startRow = khoaHocNextRow;
//         khoaHocNextRow += processedData.length;
//       } else {
//         startRow = 3;
//       }

//       // Dán dữ liệu
//       if (processedData.length > 0) {
//         const colWidth = processedData[0].length;
//         if (targetSheet.getMaxColumns() < colWidth) {
//           targetSheet.insertColumnsAfter(targetSheet.getMaxColumns(), colWidth - targetSheet.getMaxColumns());
//         }

//         targetSheet.getRange(startRow, 1, processedData.length, colWidth)
//                    .setValues(processedData);

//         Logger.log(`✓ Đã copy ${processedData.length} dòng từ "${sourceSheetName}" vào sheet GID ${targetSheetId} (từ dòng ${startRow})`);
//       }
//     });

//     SpreadsheetApp.flush();

//     // === 3. Xử lý sau khi copy: Xóa cột thừa ===
//     const newReportSheets = newReportSS.getSheets();
    
//     newReportSheets.forEach(sheet => {
//       const sheetId = sheet.getSheetId()?.toString();
//       let lastCol = sheet.getLastColumn();
//       const lastRow = sheet.getLastRow();

//       if (lastRow < 1 || lastCol < 1) return;

//       const sheetData = sheet.getRange(1, 1, lastRow, lastCol).getValues();
//       sheet.getRange(1, 1, lastRow, lastCol).setValues(sheetData);
//       sheet.getRange(1, 1, lastRow, lastCol).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
      
//       SpreadsheetApp.flush();

//       if (sheetId === SUMMARY_GID) {
//         const newTitle = `TRƯỜNG ${schoolName} - ${classBlock}`;
//         const subTitle = `TỔNG HỢP KẾT QUẢ KỲ THI ĐÁNH GIÁ NĂNG LỰC NGÀY ${examDate}`;

//         sheet.getRange('B1').setValue(newTitle.toUpperCase());
//         sheet.getRange('B2').setValue(subTitle.toUpperCase());
//       }

//       if (sheetId === STATISTICS_GID) {
//         // Tìm cột trống đầu tiên từ cột 3 trở đi (dòng 2)
//         let firstEmptyCol = -1;

//         for (let col = 3; col < 50; col++) {
//           if (!sheet.getRange(2, col).getValue()?.toString().trim()) {
//             firstEmptyCol = col;
//             break;
//           }
//         }

//         // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//         if (firstEmptyCol !== -1) {
//           const numColsToDelete = 50 - firstEmptyCol + 1;
//           sheet.deleteColumns(firstEmptyCol, numColsToDelete);
//         }
//       }

//       if (![TU_DUY_DINH_LUONG_GID, TU_DUY_DINH_TINH_GID, TIENG_ANH_GID, KHOA_HOC_GID].includes(sheetId)) {
//         return;
//       }

//       if (lastCol < 14) return;   // không có cột N trở đi

//       // Xóa cột từ N (14) đến cột FG (163) hoặc lastCol
//       const startDeleteCol = 14;
//       const endDeleteCol = Math.min(163, lastCol);
//       if (endDeleteCol >= startDeleteCol) {
//         const numColsToDelete = endDeleteCol - startDeleteCol + 1;
//         sheet.deleteColumns(startDeleteCol, numColsToDelete);
//       }

//       SpreadsheetApp.flush();

//       // Xóa các cột thừa từ cột 14 trở đi nếu dòng 2 trống
//       lastCol = sheet.getLastColumn();

//       if (lastCol < 14) return; // không có gì để xóa

//       // Tìm cột trống đầu tiên từ cột 14 trở đi (dòng 2)
//       let firstEmptyCol = -1;

//       for (let col = 14; col <= lastCol; col++) {
//         if (!sheet.getRange(2, col).getValue()) {
//           firstEmptyCol = col;
//           break;
//         }
//       }

//       // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//       if (firstEmptyCol !== -1) {
//         const numColsToDelete = lastCol - firstEmptyCol + 1;
//         sheet.deleteColumns(firstEmptyCol, numColsToDelete);
//       }
//     });

//     SpreadsheetApp.flush();
//     Logger.log('Hoàn thành copyDataReportDGNL');

//   } catch (e) {
//     Logger.log(`❌ Lỗi trong copyDataReportDGNL: ${e.toString()}`);
//     console.error(e);   // để dễ debug trong Execution transcript
//     throw e;
//   }
// }

// function copyDataReportKSCL(gsReportFileSS, newReportSS, accSheet, examDate) {
//   try {
//     Logger.log('Bắt đầu copyDataReportKSCL...');
//     // === 1. Xử lý Danh sách học sinh ===
//     const fileReportDownloadName = gsReportFileSS.getName();

//     // Tách tên trường và khối lớp
//     const fileReportDownloadParts = fileReportDownloadName.split('_');
//     let schoolName = '';
//     let classBlock = '';

//     if (fileReportDownloadParts.length >= 2) {
//       schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
//       classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
//     } else {
//       // Trường hợp không có dấu _
//       schoolName = fileReportDownloadName;
//       classBlock = '';
//     }

//     newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

//     const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
//     const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

//     if (newReportStdList) {
//       // Clear dữ liệu cũ
//       const stdLastRow = newReportStdList.getLastRow();
//       if (stdLastRow >= 3) {
//         newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
//       }

//       const accLastRow = accSheet.getLastRow();
//       if (accLastRow >= 7) {
//         const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

//         let filteredAccData = [];

//         if (classBlock && classBlock.startsWith('Khối ')) {
  
//           let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

//           // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
//           if (blockNumber.startsWith('0') && blockNumber.length > 1) {
//             blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
//           }

//           const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

//           filteredAccData = accData.filter(row => {
//             const classValue = String(row[4] || '').trim();   // Cột E (index 4)
//             return classValue === targetClassName;
//           });

//           Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
//         } else {
//           filteredAccData = accData;
//           Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
//         }

//         newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

//         Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
//       } else {
//         Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
//       }
//     } else {
//       Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);   // Chờ công thức tính toán

//     // === 2. Lấy template sheet để nhân bản ===
//     const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
//     if (!templateSheet) {
//       Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
//       return;
//     }

//     // Lấy tất cả các sheet môn học từ file nguồn
//     const sourceSheets = gsReportFileSS.getSheets();

//     // Xóa bớt biểu đồ không dùng đến trong newReportSS
//     const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
//     const charts = scoreDistributionSheet.getCharts();

//     if (!charts || charts.length === 0) {
//       Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
//       return;
//     }

//     if (charts.length > sourceSheets.length) {
//       for (let i = sourceSheets.length; i < charts.length; i++) {
//         scoreDistributionSheet.removeChart(charts[i]);
//       }
//     }

//     sourceSheets.forEach((sourceSheet, index) => {
//       const sourceSheetName = sourceSheet.getName();
//       const subjectName = sourceSheetName.split('-')[0].trim();
//       const newSheetName = `Bài thi ${subjectName}`;

//       try {
//         Logger.log(`Đang xử lý môn: ${subjectName}`);
//         // 1. Nhân bản sheet từ template
//         const newSheet = templateSheet.copyTo(newReportSS);
//         newSheet.setName(newSheetName);
        
//         // Ghi tiêu đề
//         newSheet.getRange('A2').setValue(`Bài thi ${subjectName}`);

//         // 2. Copy dữ liệu từ sourceSheet (A:C, E, G:L, N trở đi) bắt đầu từ dòng 7
//         const lastRowSource = sourceSheet.getLastRow();
//         if (lastRowSource < 7) {
//           Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
//           return;
//         }
//         let targetCol = 3

//         // B:C (2 cột)
//         const rangeAC = sourceSheet.getRange(7, 2, lastRowSource - 6, 2);
//         newSheet.getRange(6, targetCol, rangeAC.getNumRows(), 2).setValues(rangeAC.getValues());
//         targetCol += 2;

//         // === Copy cột E (cột 5) và chỉ lấy phần trước dấu "-" đầu tiên ===
//         const rangeE = sourceSheet.getRange(7, 5, lastRowSource - 6, 1);
//         let eValues = rangeE.getValues();

//         // Xử lý tách chuỗi: chỉ giữ phần trước dấu "-" đầu tiên
//         const processedE = eValues.map(row => {
//           const cell = String(row[0] || '').trim();   // chuyển về string và loại bỏ khoảng trắng thừa
//           if (cell.includes('-')) {
//             return [cell.split('-')[0].trim()];       // lấy phần trước dấu -, rồi trim
//           } else {
//             return [cell];                            // nếu không có dấu -, giữ nguyên
//           }
//         });

//         // Ghi dữ liệu đã tách vào newSheet
//         newSheet.getRange(6, targetCol, processedE.length, 1).setValues(processedE);
//         targetCol += 1;
        
//         // G:L (6 cột)
//         const rangeGL = sourceSheet.getRange(7, 7, lastRowSource - 6, 6);
//         newSheet.getRange(6, targetCol, rangeGL.getNumRows(), 6).setValues(rangeGL.getValues());
//         targetCol += 6;

//         // Từ N (cột 14) trở đi (nếu có)
//         const lastColSource = sourceSheet.getLastColumn();
//         if (lastColSource >= 14) {
//           const numColsFromN = lastColSource - 13;
//           const rangeN = sourceSheet.getRange(7, 14, lastRowSource - 6, numColsFromN);
//           newSheet.getRange(6, targetCol, rangeN.getNumRows(), numColsFromN).setValues(rangeN.getValues());
//         }

//         Logger.log(`✓ Đã copy dữ liệu từ sheet nguồn ${sourceSheetName}`);

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);   // Chờ công thức tính toán

//         // 3. Copy dữ liệu từ dòng 5 để loại bỏ công thức
//         const newLastRow = newSheet.getLastRow();
//         const newLastCol = newSheet.getLastColumn();
        
//         if (newLastRow >= 5 && newLastCol >= 1) {
//           const dataFromRow5 = newSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
//           newSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);

//         // Xóa cột L đến FE
//         const colL = 12;
//         const colFE = 161;
//         if (newSheet.getLastColumn() >= colL) {
//           const colsToDelete1 = Math.min(colFE, newSheet.getLastColumn()) - colL + 1;
//           if (colsToDelete1 > 0) {
//             newSheet.deleteColumns(colL, colsToDelete1);
//           }
//         }

//         // Xóa cột mà dòng 5 trống (từ phải sang trái)
//         let firstEmptyCol = -1;
//         let lastNewShetCol = newSheet.getLastColumn();
        
//         for (let col = 13; col < lastNewShetCol; col++) {
//           if (!newSheet.getRange(5, col).getValue()?.toString().trim()) {
//             firstEmptyCol = col;
//             break;
//           }
//         }

//         // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//         if (firstEmptyCol !== -1) {
//           const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
//           newSheet.deleteColumns(firstEmptyCol, numColsToDelete);
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);
        
//         // Tách dữ liệu câu hỏi đúng sai
//         const START_COL = 12;
//         const START_ROW = 6;

//         const lastColNew = newSheet.getLastColumn();
//         const lastRow = newSheet.getLastRow();

//         if (lastColNew < START_COL || lastRow < START_ROW) return;
        
//         const numRows = lastRow - START_ROW + 1;
//         const numCols = lastColNew - START_COL + 1;
//         let insertCountTotal = 0;

//         const data = newSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

//         for (let c = 0; c < data[0].length; c++) {
//           const row6Value = String(data[0][c] || '').trim();
//           if (!row6Value.includes('|')) continue;
//           const parts = row6Value.split('|').map(p => p.trim());
//           const insertNum = parts.length - 1;
//           if (insertNum <= 0) continue;
//           const insertPos = START_COL + c + insertCountTotal;
//           // Chèn insertNum cột NGAY SAU cột hiện tại
//           newSheet.insertColumnsAfter(insertPos, insertNum);
        
//           // Chuẩn bị dữ liệu để set cho tất cả các hàng
//           const splitData = [];

//           for (let r = 0; r < data.length; r++) {
//             const cellValue = String(data[r][c] || '').trim();
//             const cellParts = cellValue.split('|').map(p => p.trim());
            
//             // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
//             while (cellParts.length < parts.length) cellParts.push('');
            
//             splitData.push(cellParts);
//           }

//           // Ghi dữ liệu vào vùng vừa chèn + cột gốc
//           newSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

//           const mergeWidth = insertNum + 1;
//           if (mergeWidth >= 2) {
//             newSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
//           }

//           insertCountTotal += insertNum;
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);

//         // Paste values toàn bộ để loại bỏ công thức
//         const dataRange = newSheet.getDataRange();
//         const lastR = dataRange.getLastRow();
//         const lastC = dataRange.getLastColumn();

//         if (lastR >= 2) {
//           const valuesOnly = newSheet.getRange(2, 1, lastR - 1, lastC).getValues();
//           newSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
//           newSheet.getRange(1, 1, lastR, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
//         }

//         // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
//         if (summarySheet) {
//           const gid = newSheet.getSheetId();
//           const summary_row = 4 + index;
//           const participant_count_col = 9 + index * 3;
//           const average_score_col = 11 + index * 3;
//           const targetRow = 3 + 33 * index;

//           summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
//           summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
//           summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
//           summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
//           summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$K:$K);2);"")`);
          
//           const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
//           const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
//           summarySheet.getRange(5, average_score_col).setFormula(newFormula);

//           scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

//           if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//             // Xóa các cột thừa từ average_score_col + 1 của index cuối cùng đến hết các cột của trang tính
//             const lastColSummary = summarySheet.getLastColumn();
            
//             if (lastColSummary > average_score_col) {
//               const colsToDelete = lastColSummary - average_score_col;
//               summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
              
//               Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
//             }

//             // Xóa các dòng thừa từ targetRow + 32 của index cuối cùng đền hết các dòng của trang tính phổ điểm
//             const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
            
//             if (lastRowScoreDistribution > targetRow) {
//               const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
//               scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

//               Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
//             }
//           }
//         }

//         // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
//         const examStdListCol = 9 + index;
//         newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!K:K;"")) }`);

//         // Xóa các cột thừa từ examStdListCol + 1 của index cuối cùng đến hết các cột của trang tính
//         if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//           const lastColStdList = newReportStdList.getLastColumn();
          
//           if (lastColStdList > examStdListCol) {
//             const colsToDelete = lastColStdList - examStdListCol;
//             newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
            
//             Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
//           }
//         }
//         Logger.log(`✓ Hoàn thành tạo sheet: ${newSheetName}`);
//       } catch (err) {
//         Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
//         return;
//       }
//     });

//     // Xóa templateSheet
//     newReportSS.deleteSheet(templateSheet);

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);

//     const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

//     // Ghi tiêu đề vào ô A1 của Summary sheet
//     summarySheet.getRange('A1').setValue(newTitle);
    
//     const lastColSummary = summarySheet.getLastColumn();
//     if (lastColSummary >= 4) {
//       const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
//       summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
//       Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
//     }

//     const lastRowStd = newReportStdList.getLastRow();
//     const lastColStd = newReportStdList.getLastColumn();
    
//     if (lastRowStd >= 2 && lastColStd >= 1) {
//       const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
//       newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
//       Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);
    
//     Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
//   } catch (e) {
//     Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
//   }
// }

// function copyDataReportKSCLTC(gsReportFileSS, newReportSS, accSheet, examDate) {
//   try {
//     Logger.log('Bắt đầu copyDataReportKSCLTC...');
//     // === 1. Xử lý Danh sách học sinh ===
//     const fileReportDownloadName = gsReportFileSS.getName();

//     // Tách tên trường và khối lớp
//     const fileReportDownloadParts = fileReportDownloadName.split('_');
//     let schoolName = '';
//     let classBlock = '';

//     if (fileReportDownloadParts.length >= 2) {
//       schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
//       classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
//     } else {
//       // Trường hợp không có dấu _
//       schoolName = fileReportDownloadName;
//       classBlock = '';
//     }

//     newReportSS.setName(`${schoolName}_${classBlock}_${examDate}`);

//     const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
//     const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

//     if (newReportStdList) {
//       // Clear dữ liệu cũ
//       const stdLastRow = newReportStdList.getLastRow();
//       if (stdLastRow >= 3) {
//         newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
//       }

//       const accLastRow = accSheet.getLastRow();
//       if (accLastRow >= 7) {
//         const accData = accSheet.getRange('A7:G' + accLastRow).getValues();

//         let filteredAccData = [];

//         if (classBlock && classBlock.startsWith('Khối ')) {
  
//           let blockNumber = classBlock.replace('Khối ', '').trim();   // ví dụ: "01", "10", "5"

//           // Nếu blockNumber bắt đầu bằng '0' và có nhiều hơn 1 ký tự → bỏ số 0 đầu tiên
//           if (blockNumber.startsWith('0') && blockNumber.length > 1) {
//             blockNumber = blockNumber.replace(/^0+/, '');   // bỏ tất cả số 0 ở đầu
//           }

//           const targetClassName = 'Lớp ' + blockNumber;     // "Lớp 1", "Lớp 10", "Lớp 5"...

//           filteredAccData = accData.filter(row => {
//             const classValue = String(row[4] || '').trim();   // Cột E (index 4)
//             return classValue === targetClassName;
//           });

//           Logger.log(`Đã lọc được ${filteredAccData.length} học sinh thuộc ${targetClassName} (từ tổng ${accData.length} dòng)`);
//         } else {
//           filteredAccData = accData;
//           Logger.log('Không xác định được khối lớp, copy toàn bộ dữ liệu.');
//         }

//         newReportStdList.getRange(3, 1, filteredAccData.length, filteredAccData[0].length).setValues(filteredAccData);

//         Logger.log(`✓ Đã copy ${filteredAccData.length} học sinh vào sheet Danh sách (từ dòng 3)`);
//       } else {
//         Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
//       }
//     } else {
//       Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
//     }

//     SpreadsheetApp.flush();

//     // === 2. Lấy template sheet để nhân bản ===
//     const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
//     if (!templateSheet) {
//       Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
//       return;
//     }

//     // Lấy tất cả các sheet môn học từ file nguồn
//     const sourceSheets = gsReportFileSS.getSheets();

//     // Mảng theo dõi số lần sử dụng của mỗi tên môn (để xử lý "Tự chọn")
//     // Cấu trúc: [{ sheetName: "Bài thi Toán", count: 2, sheetId: '123456789' }, ...]
//     const sheetUsageCounts = [];

//     sourceSheets.forEach(sourceSheet => {
//       const sourceSheetName = sourceSheet.getName();
//       const subjectName = sourceSheetName.split('-')[0].trim();
//       const baseNewSheetName = `Bài thi ${subjectName}`;

//       try {
//         Logger.log(`Đang xử lý: ${sourceSheetName}`);

//         let isDuplicate = false;
//         let usageIndex = -1;

//         // Kiểm tra môn này đã tồn tại chưa
//         for (let i = 0; i < sheetUsageCounts.length; i++) {
//           if (sheetUsageCounts[i].sheetName === baseNewSheetName) {
//             usageIndex = i;
//             isDuplicate = true;
//             break;
//           }
//         }

//         if (isDuplicate) {
//           // === XỬ LÝ TRƯỜNG HỢP MÔN TỰ CHỌN (đã có sheet) ===
//           const existingInfo = sheetUsageCounts[usageIndex];
//           const existingSheet = newReportSS.getSheetById(existingInfo.sheetId);

//           if (!existingSheet) {
//             Logger.log(`⚠ Không tìm thấy sheet cũ: ${baseNewSheetName}`);
//             return;
//           }

//           // Lấy dữ liệu hiện có trong sheet cũ (từ dòng 6)
//           const existingLastRow = existingSheet.getLastRow();
//           let existingData = [];
//           if (existingLastRow >= 6) {
//             existingData = existingSheet.getRange(6, 1, existingLastRow - 5, 162).getValues();
//           }

//           // Lấy dữ liệu mới từ sourceSheet
//           const lastRowSource = sourceSheet.getLastRow();
//           if (lastRowSource < 7) {
//             Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
//             return;
//           }

//           const newData = getSourceDataForCopy(sourceSheet);

//           // So sánh và cập nhật dữ liệu (lọc trùng theo cột C)
//           const updatedData = mergeDuplicateStudentData(existingData, newData, existingInfo.count);

//           // Xóa dữ liệu cũ và ghi dữ liệu đã merge
//           if (updatedData.length > 0) {
//             // Loại bỏ 2 cột đầu tiên của updatedData
//             const dataToPaste = updatedData.map(row => row.slice(2));

//             existingSheet.getRange(6, 3, existingSheet.getLastRow() - 5, 160).clearContent();
//             existingSheet.getRange(6, 3, dataToPaste.length, dataToPaste[0].length).setValues(dataToPaste);
//           }

//           // Tăng count
//           existingInfo.count += 1;

//           targetSheet = existingSheet;
//           Logger.log(`✓ Đã merge dữ liệu tự chọn ${existingInfo.count} vào sheet "${baseNewSheetName}"`);

//         } else {
//           // === XỬ LÝ MÔN MỚI - Nhân bản từ template ===
//           const newSheet = templateSheet.copyTo(newReportSS);
//           newSheet.setName(baseNewSheetName);

//           // Ghi tiêu đề
//           newSheet.getRange('A2').setValue(baseNewSheetName);

//           // Copy dữ liệu từ source
//           const newData = getSourceDataForCopy(sourceSheet);
//           if (newData.length > 0) {
//             newSheet.getRange(6, 1, newData.length, newData[0].length).setValues(newData);
//           }

//           // Thêm vào mảng theo dõi
//           sheetUsageCounts.push({
//             sheetName: baseNewSheetName,
//             count: 1,
//             sheetId: newSheet.getSheetId()
//           });

//           targetSheet = newSheet;
//           Logger.log(`✓ Đã tạo sheet mới "${baseNewSheetName}" và copy dữ liệu`);
//         }
//       } catch (err) {
//         Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
//         return;
//       }
//     });
    
//     SpreadsheetApp.flush();

//     // Xóa bớt biểu đồ không dùng đến trong newReportSS
//     const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
//     const charts = scoreDistributionSheet.getCharts();

//     if (!charts || charts.length === 0) {
//       Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
//       return;
//     }

//     if (charts.length > sheetUsageCounts.length) {
//       for (let i = sheetUsageCounts.length; i < charts.length; i++) {
//         scoreDistributionSheet.removeChart(charts[i]);
//       }
//     }

//     // Lặp qua các sheet để xử lý BC
//     for (let i = 0; i < sheetUsageCounts.length; i++) {
//       const examSheetInfo = sheetUsageCounts[i];
//       const newSheetName = examSheetInfo.sheetName;
//       const examSheet = newReportSS.getSheetById(examSheetInfo.sheetId);
      
//       if (!examSheet) {
//         Logger.log(`⚠ Không tìm thấy sheet : ${examSheetInfo.sheetName}`);
//         continue;
//       }

//       // Copy dữ liệu từ dòng 5 để loại bỏ công thức
//       const newLastRow = examSheet.getLastRow();
//       const newLastCol = examSheet.getLastColumn();
      
//       if (newLastRow >= 5 && newLastCol >= 1) {
//         const dataFromRow5 = examSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
//         examSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Xóa cột M đến FF
//       const START_COL = 13;
//       const END_COL = 162;
//       if (examSheet.getLastColumn() >= START_COL) {
//         const colsToDelete1 = Math.min(END_COL, examSheet.getLastColumn()) - START_COL + 1;
//         if (colsToDelete1 > 0) {
//           examSheet.deleteColumns(START_COL, colsToDelete1);
//         }
//       }

//       // Xóa cột mà dòng 5 trống (từ phải sang trái)
//       let firstEmptyCol = -1;
//       let lastNewShetCol = examSheet.getLastColumn();
      
//       for (let col = 13; col < lastNewShetCol; col++) {
//         if (!examSheet.getRange(5, col).getValue()?.toString().trim()) {
//           firstEmptyCol = col;
//           break;
//         }
//       }

//       // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//       if (firstEmptyCol !== -1) {
//         const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
//         examSheet.deleteColumns(firstEmptyCol, numColsToDelete);
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Tách dữ liệu câu hỏi đúng sai
//       const START_ROW = 6;

//       const lastColNew = examSheet.getLastColumn();
//       const lastRow = examSheet.getLastRow();

//       if (lastColNew < START_COL || lastRow < START_ROW) return;
      
//       const numRows = lastRow - START_ROW + 1;
//       const numCols = lastColNew - START_COL + 1;
//       let insertCountTotal = 0;

//       const data = examSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

//       for (let c = 0; c < data[0].length; c++) {
//         const row6Value = String(data[0][c] || '').trim();
//         if (!row6Value.includes('|')) continue;
//         const parts = row6Value.split('|').map(p => p.trim());
//         const insertNum = parts.length - 1;
//         if (insertNum <= 0) continue;
//         const insertPos = START_COL + c + insertCountTotal;
//         // Chèn insertNum cột NGAY SAU cột hiện tại
//         examSheet.insertColumnsAfter(insertPos, insertNum);
      
//         // Chuẩn bị dữ liệu để set cho tất cả các hàng
//         const splitData = [];

//         for (let r = 0; r < data.length; r++) {
//           const cellValue = String(data[r][c] || '').trim();
//           const cellParts = cellValue.split('|').map(p => p.trim());
          
//           // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
//           while (cellParts.length < parts.length) cellParts.push('');
          
//           splitData.push(cellParts);
//         }

//         // Ghi dữ liệu vào vùng vừa chèn + cột gốc
//         examSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

//         const mergeWidth = insertNum + 1;
//         if (mergeWidth >= 2) {
//           examSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
//         }

//         insertCountTotal += insertNum;
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Paste values toàn bộ để loại bỏ công thức
//       const dataRange = examSheet.getDataRange();
//       const lastR = dataRange.getLastRow();
//       const lastC = dataRange.getLastColumn();

//       if (lastR >= 2) {
//         const valuesOnly = examSheet.getRange(2, 1, lastR - 1, lastC).getValues();
//         examSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
//         examSheet.getRange(1, 1, lastRow, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
//       }

//       // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
//       if (summarySheet) {
//         const gid = examSheet.getSheetId();
//         const summary_row = 4 + i;
//         const participant_count_col = 9 + i * 3;
//         const average_score_col = 11 + i * 3;
//         const targetRow = 3 + 33 * i;

//         summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
//         summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${newSheetName}")`);
//         summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
//         summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
//         summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$L:$L);2);"")`);

//         const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
//         const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
//         summarySheet.getRange(5, average_score_col).setFormula(newFormula);

//         scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

//         if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//           // Xóa các cột thừa từ average_score_col + 1 của i cuối cùng đến hết các cột của trang tính
//           const lastColSummary = summarySheet.getLastColumn();
          
//           if (lastColSummary > average_score_col) {
//             const colsToDelete = lastColSummary - average_score_col;
//             summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
            
//             Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
//           }

//           // Xóa các dòng thừa từ targetRow + 32 của i cuối cùng đền hết các dòng của trang tính phổ điểm
//           const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
          
//           if (lastRowScoreDistribution > targetRow) {
//             const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
//             scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

//             Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
//           }
//         }
//       }

//       // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
//       const examStdListCol = 9 + i;
//       newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!L:L;"")) }`);

//       // Xóa các cột thừa từ examStdListCol + 1 của i cuối cùng đến hết các cột của trang tính
//       if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//         const lastColStdList = newReportStdList.getLastColumn();
        
//         if (lastColStdList > examStdListCol) {
//           const colsToDelete = lastColStdList - examStdListCol;
//           newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
          
//           Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
//         }
//       }
//     }

//     // Xóa templateSheet
//     newReportSS.deleteSheet(templateSheet);

//     const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

//     // Ghi tiêu đề vào ô A1 của Summary sheet
//     summarySheet.getRange('A1').setValue(newTitle);
    
//     const lastColSummary = summarySheet.getLastColumn();
//     if (lastColSummary >= 4) {
//       const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
//       summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
//       Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
//     }

//     const lastRowStd = newReportStdList.getLastRow();
//     const lastColStd = newReportStdList.getLastColumn();
    
//     if (lastRowStd >= 2 && lastColStd >= 1) {
//       const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
//       newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
//       Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);
    
//     Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
//   } catch (e) {
//     Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
//   }
// }

// function copyDataReportSO(gsReportFileSS, newReportSS, accSheet, examDate) {
//   try {
//     Logger.log('Bắt đầu copyDataReportSO...');
//     // === 1. Xử lý Danh sách học sinh ===
//     const fileReportDownloadName = gsReportFileSS.getName();

//     // Tách tên trường và khối lớp
//     const fileReportDownloadParts = fileReportDownloadName.split('_');
//     let schoolName = '';
//     let classBlock = '';

//     if (fileReportDownloadParts.length >= 2) {
//       schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
//       classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
//     } else {
//       // Trường hợp không có dấu _
//       schoolName = fileReportDownloadName;
//       classBlock = '';
//     }

//     newReportSS.setName(`Onluyen-BC Thi_${schoolName}_${classBlock}_${examDate}`);

//     const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
//     const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

//     if (newReportStdList) {
//       // Clear dữ liệu cũ
//       const stdLastRow = getLastDataRowInColumn(newReportStdList, 7);
//       if (stdLastRow >= 3) {
//         newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
//       }

//       const accLastRow = getLastDataRowInColumn(accSheet, 5);
//       if (accLastRow >= 2) {
//         const accData = accSheet.getRange('A2:E' + accLastRow).getValues();
//         const seenAccounts = new Set();
//         const accProcessedData = [];

//         accData.map(row => {
//           const acc = row[4];

//           if (acc && !seenAccounts.has(acc)) {
//             seenAccounts.add(acc);

//             const newRow = new Array(7).fill(''); // khởi tạo mảng
//             // Copy các cột từ nguồn vào newRow tương ứng
//             newRow[2] = row[3];     // Họ tên
//             newRow[4] = row[2];     // Lớp
//             newRow[5] = row[1];     // Trường
//             newRow[6] = row[4];     // Tài khoản

//             accProcessedData.push(newRow);
//           }
//         });

//         if (accProcessedData.length > 0) {
//           newReportStdList.getRange(3, 1, accProcessedData.length, 7)
//             .setValues(accProcessedData);
          
//           Logger.log(`✓ Đã copy ${accProcessedData.length} học sinh **duy nhất** vào sheet Danh sách (từ dòng 3)`);
//         } else {
//           Logger.log('Không có dữ liệu học sinh hợp lệ sau khi lọc trùng tài khoản');
//         }
//       } else {
//         Logger.log('Không có dữ liệu học sinh trong accSheet (dưới dòng 7)');
//       }
//     } else {
//       Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID_DGNL');
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);   // Chờ công thức tính toán

//     // === 2. Lấy template sheet để nhân bản ===
//     const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
//     if (!templateSheet) {
//       Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
//       return;
//     }

//     // Lấy tất cả các sheet môn học từ file nguồn
//     const sourceSheets = gsReportFileSS.getSheets();

//     // Xóa bớt biểu đồ không dùng đến trong newReportSS
//     const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
//     const charts = scoreDistributionSheet.getCharts();

//     if (!charts || charts.length === 0) {
//       Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
//       return;
//     }

//     if (charts.length > sourceSheets.length) {
//       for (let i = sourceSheets.length; i < charts.length; i++) {
//         scoreDistributionSheet.removeChart(charts[i]);
//       }
//     }

//     sourceSheets.forEach((sourceSheet, index) => {
//       const sourceSheetName = sourceSheet.getName();
//       const subjectName = sourceSheetName.split('-')[0].trim();
//       const newSheetName = `Bài thi ${subjectName}`;

//       try {
//         Logger.log(`Đang xử lý môn: ${subjectName}`);
//         // 1. Nhân bản sheet từ template
//         const newSheet = templateSheet.copyTo(newReportSS);
//         newSheet.setName(newSheetName);
        
//         // Ghi tiêu đề
//         newSheet.getRange('A2').setValue(`Bài thi ${subjectName}`);

//         // 2. Copy dữ liệu từ sourceSheet bắt đầu từ dòng 7
//         const sourceLastRow = getLastDataRowInColumn(sourceSheet);
//         if (sourceLastRow < 7) {
//           Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
//           return;
//         }

//         const sourceData = sourceSheet.getRange(7, 1, sourceLastRow - 6, sourceSheet.getLastColumn()).getValues();
        
//         const processedData = sourceData.map(row => {
//           const newRow = new Array(162).fill(''); // khởi tạo mảng an toàn

//           // Copy các cột từ nguồn vào newRow tương ứng
//           for (let i = 2; i < 162; i++) {
//             if (i < 6) {
//               newRow[i] = row[i-1] != null ? row[i-1] : '';
//             } else if (i > 5 && i < 12) {
//               newRow[i] = row[i] != null ? row[i] : '';
//             } else {
//               newRow[i] = row[i+1] != null ? row[i+1] : '';
//             }
//           }

//           return newRow;
//         });

//         // Dán dữ liệu
//         if (processedData.length > 0) {
//           newSheet.getRange(6, 1, processedData.length, processedData[0].length)
//                     .setValues(processedData);

//           Logger.log(`✓ Đã copy dữ liệu từ sheet nguồn ${sourceSheetName}`);
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);   // Chờ công thức tính toán

//         // 3. Copy dữ liệu từ dòng 5 để loại bỏ công thức
//         const newLastRow = newSheet.getLastRow();
//         const newLastCol = newSheet.getLastColumn();

//         if (newLastRow >= 5 && newLastCol >= 1) {
//           const dataFromRow5 = newSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
//           newSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);

//         // Xóa cột M đến FF
//         const colM = 13;
//         const colFF = 162;
//         if (newSheet.getLastColumn() >= colM) {
//           const colsToDelete1 = Math.min(colFF, newSheet.getLastColumn()) - colM + 1;
//           if (colsToDelete1 > 0) {
//             newSheet.deleteColumns(colM, colsToDelete1);
//           }
//         }

//         // Xóa cột mà dòng 5 trống (từ phải sang trái)
//         let firstEmptyCol = -1;
//         let lastNewShetCol = newSheet.getLastColumn();
        
//         for (let col = 13; col < lastNewShetCol; col++) {
//           if (!newSheet.getRange(5, col).getValue()?.toString().trim()) {
//             firstEmptyCol = col;
//             break;
//           }
//         }

//         // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//         if (firstEmptyCol !== -1) {
//           const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
//           newSheet.deleteColumns(firstEmptyCol, numColsToDelete);
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);
        
//         // Tách dữ liệu câu hỏi đúng sai
//         const START_COL = 12;
//         const START_ROW = 6;

//         const lastColNew = newSheet.getLastColumn();
//         const lastRow = newSheet.getLastRow();

//         if (lastColNew < START_COL || lastRow < START_ROW) return;
        
//         const numRows = lastRow - START_ROW + 1;
//         const numCols = lastColNew - START_COL + 1;
//         let insertCountTotal = 0;

//         const data = newSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

//         for (let c = 0; c < data[0].length; c++) {
//           const row6Value = String(data[0][c] || '').trim();
//           if (!row6Value.includes('|')) continue;
//           const parts = row6Value.split('|').map(p => p.trim());
//           const insertNum = parts.length - 1;
//           if (insertNum <= 0) continue;
//           const insertPos = START_COL + c + insertCountTotal;
//           // Chèn insertNum cột NGAY SAU cột hiện tại
//           newSheet.insertColumnsAfter(insertPos, insertNum);
        
//           // Chuẩn bị dữ liệu để set cho tất cả các hàng
//           const splitData = [];

//           for (let r = 0; r < data.length; r++) {
//             const cellValue = String(data[r][c] || '').trim();
//             const cellParts = cellValue.split('|').map(p => p.trim());
            
//             // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
//             while (cellParts.length < parts.length) cellParts.push('');
            
//             splitData.push(cellParts);
//           }

//           // Ghi dữ liệu vào vùng vừa chèn + cột gốc
//           newSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

//           const mergeWidth = insertNum + 1;
//           if (mergeWidth >= 2) {
//             newSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
//           }

//           insertCountTotal += insertNum;
//         }

//         SpreadsheetApp.flush();
//         Utilities.sleep(1500);

//         // Paste values toàn bộ để loại bỏ công thức
//         const dataRange = newSheet.getDataRange();
//         const lastR = dataRange.getLastRow();
//         const lastC = dataRange.getLastColumn();

//         if (lastR >= 2) {
//           const valuesOnly = newSheet.getRange(2, 1, lastR - 1, lastC).getValues();
//           newSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
//           newSheet.getRange(1, 1, lastR, lastC).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
//         }

//         // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
//         if (summarySheet) {
//           const gid = newSheet.getSheetId();
//           const summary_row = 4 + index;
//           const participant_count_col = 9 + index * 3;
//           const average_score_col = 11 + index * 3;
//           const targetRow = 3 + 33 * index;

//           summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
//           summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
//           summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
//           summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
//           summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$L:$L);2);"")`);
          
//           const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
//           const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
//           summarySheet.getRange(5, average_score_col).setFormula(newFormula);


//           scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

//           if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//             // Xóa các cột thừa từ average_score_col + 1 của index cuối cùng đến hết các cột của trang tính
//             const lastColSummary = summarySheet.getLastColumn();
            
//             if (lastColSummary > average_score_col) {
//               const colsToDelete = lastColSummary - average_score_col;
//               summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
              
//               Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
//             }

//             // Xóa các dòng thừa từ targetRow + 32 của index cuối cùng đền hết các dòng của trang tính phổ điểm
//             const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
            
//             if (lastRowScoreDistribution > targetRow) {
//               const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
//               scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

//               Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
//             }
//           }
//         }

//         // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
//         const examStdListCol = 9 + index;
//         newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!K:K;"")) }`);

//         // Xóa các cột thừa từ examStdListCol + 1 của index cuối cùng đến hết các cột của trang tính
//         if (index === sourceSheets.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//           const lastColStdList = newReportStdList.getLastColumn();
          
//           if (lastColStdList > examStdListCol) {
//             const colsToDelete = lastColStdList - examStdListCol;
//             newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
            
//             Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
//           }
//         }
//         Logger.log(`✓ Hoàn thành tạo sheet: ${newSheetName}`);
//       } catch (err) {
//         Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
//         return;
//       }
//     });

//     // Xóa templateSheet
//     newReportSS.deleteSheet(templateSheet);

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);

//     const newTitle = `THI KHẢO SÁT ${classBlock} - ${schoolName}`;

//     // Ghi tiêu đề vào ô A1 của Summary sheet
//     summarySheet.getRange('A1').setValue(newTitle);
    
//     const lastColSummary = summarySheet.getLastColumn();
//     if (lastColSummary >= 4) {
//       const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
//       summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
//       Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
//     }

//     const lastRowStd = newReportStdList.getLastRow();
//     const lastColStd = newReportStdList.getLastColumn();
    
//     if (lastRowStd >= 2 && lastColStd >= 1) {
//       const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
//       newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
//       Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
//     }

//     SpreadsheetApp.flush();
    
//     Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
//   } catch (e) {
//     Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
//   }
// }

// function copyDataReportSOTC(gsReportFileSS, newReportSS, accSheet, examDate) {
//   try {
//     Logger.log('Bắt đầu copyDataReportSOTC...');
//     // === 1. Xử lý Danh sách học sinh ===
//     const fileReportDownloadName = gsReportFileSS.getName();

//     // Tách tên trường và khối lớp
//     const fileReportDownloadParts = fileReportDownloadName.split('_');
//     let schoolName = '';
//     let classBlock = '';

//     if (fileReportDownloadParts.length >= 2) {
//       schoolName = fileReportDownloadParts[0].replace(/\s*\(\d+\)\s*/, '').trim();           // "Tên trường"
//       classBlock = fileReportDownloadParts[1].trim();           // "Khối lớp"
//     } else {
//       // Trường hợp không có dấu _
//       schoolName = fileReportDownloadName;
//       classBlock = '';
//     }

//     newReportSS.setName(`${schoolName}_${classBlock}_${examDate}`);

//     const newReportStdList = newReportSS.getSheetById(REPORT_STD_LIST_SHEET_ID);
//     const summarySheet = newReportSS.getSheetById(REPORT_SUMMARY_SHEET_ID);

//     if (newReportStdList) {
//       // Clear dữ liệu cũ
//       const stdLastRow = newReportStdList.getLastRow();
//       if (stdLastRow >= 3) {
//         newReportStdList.getRange(3, 1, stdLastRow - 2, newReportStdList.getLastColumn()).clearContent();
//       }

//       const accLastRow = getLastDataRowInColumn(accSheet, 5);
//       if (accLastRow > 1) {
//         const accData = accSheet.getRange('A2:E' + accLastRow).getValues();
//         const seenAccounts = new Set();
//         const accProcessedData = [];

//         accData.map(row => {
//           const acc = row[4];

//           if (acc && !seenAccounts.has(acc)) {
//             seenAccounts.add(acc);

//             const newRow = new Array(7).fill(''); // khởi tạo mảng
//             // Copy các cột từ nguồn vào newRow tương ứng
//             newRow[2] = row[3];     // Họ tên
//             newRow[4] = row[2];     // Lớp
//             newRow[5] = row[1];     // Trường
//             newRow[6] = row[4];     // Tài khoản

//             accProcessedData.push(newRow);
//           }
//         });

//         if (accProcessedData.length > 0) {
//           newReportStdList.getRange(3, 1, accProcessedData.length, 7)
//             .setValues(accProcessedData);
          
//           Logger.log(`✓ Đã copy ${accProcessedData.length} học sinh **duy nhất** vào sheet Danh sách (từ dòng 3)`);
//         } else {
//           Logger.log('Không có dữ liệu học sinh hợp lệ sau khi lọc trùng tài khoản');
//         }
//       } else {
//         Logger.log('Không có dữ liệu học sinh trong accSheet.');
//       }
//     } else {
//       Logger.log('⚠ Không tìm thấy sheet REPORT_STD_LIST_SHEET_ID');
//     }

//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);   // Chờ công thức tính toán

//     // === 2. Lấy template sheet để nhân bản ===
//     const templateSheet = newReportSS.getSheetById(REPORT_TEMP_SHEET_ID);
//     if (!templateSheet) {
//       Logger.log('Không tìm thấy template sheet với ID: ' + REPORT_TEMP_SHEET_ID);
//       return;
//     }

//     // Lấy tất cả các sheet môn học từ file nguồn
//     const sourceSheets = gsReportFileSS.getSheets();

//     // Mảng theo dõi số lần sử dụng của mỗi tên môn (để xử lý "Tự chọn")
//     // Cấu trúc: [{ sheetName: "Bài thi Toán", count: 2, sheetId: '123456789' }, ...]
//     const sheetUsageCounts = [];

//     sourceSheets.forEach(sourceSheet => {
//       const sourceSheetName = sourceSheet.getName();
//       const subjectName = sourceSheetName.split('-')[0].trim();
//       const baseNewSheetName = `Bài thi ${subjectName}`;

//       try {
//         Logger.log(`Đang xử lý: ${sourceSheetName}`);

//         let isDuplicate = false;
//         let usageIndex = -1;

//         // Kiểm tra môn này đã tồn tại chưa
//         for (let i = 0; i < sheetUsageCounts.length; i++) {
//           if (sheetUsageCounts[i].sheetName === baseNewSheetName) {
//             usageIndex = i;
//             isDuplicate = true;
//             break;
//           }
//         }

//         if (isDuplicate) {
//           // === XỬ LÝ TRƯỜNG HỢP MÔN TỰ CHỌN (đã có sheet) ===
//           const existingInfo = sheetUsageCounts[usageIndex];
//           const existingSheet = newReportSS.getSheetById(existingInfo.sheetId);

//           if (!existingSheet) {
//             Logger.log(`⚠ Không tìm thấy sheet cũ: ${baseNewSheetName}`);
//             return;
//           }

//           // Lấy dữ liệu hiện có trong sheet cũ (từ dòng 6)
//           const existingLastRow = existingSheet.getLastRow();
//           let existingData = [];
//           if (existingLastRow > 5) {
//             existingData = existingSheet.getRange(6, 1, existingLastRow - 5, 163).getValues();
//           }

//           // Lấy dữ liệu mới từ sourceSheet
//           const lastRowSource = getLastDataRowInColumn(sourceSheet, 3);
//           if (lastRowSource < 7) {
//             Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
//             return;
//           }

//           const sourceData = sourceSheet.getRange(7, 1, lastRowSource - 6, sourceSheet.getLastColumn()).getValues();
//           const newData = sourceData.map(row => {
//             const newRow = new Array(163).fill('');

//             // Copy các cột từ nguồn vào newRow tương ứng
//             for (let i = 2; i < 163; i++) {
//               if (i < 6) {
//                 newRow[i] = row[i-1] != null ? row[i-1] : '';
//               } else if (i === 6) {
//                 newRow[i] = 'Tự chọn 1';
//               } else if (i > 6 && i < 13) {
//                 newRow[i] = row[i+1] != null ? row[i+1] : '';
//               } else {
//                 newRow[i] = row[i+2] != null ? row[i+2] : '';
//               }
//             }

//             return newRow;
//           });

//           // So sánh và cập nhật dữ liệu (lọc trùng theo cột C)
//           const colCIndex = 2; // Cột C
//           const selfSelectCol = 6;
//           const updatedData = [...existingData];
          
//           newData.forEach(newRow => {
//             const studentKey = newRow[colCIndex]; // giá trị cột C để nhận diện học sinh
//             if (!studentKey) return;

//             let found = false;

//             for (let i = 0; i < updatedData.length; i++) {
//               if (updatedData[i][colCIndex] === studentKey) {
//                 found = true;
//                 // So sánh cột M
//                 const colLIndex = 12;
//                 const oldScore = parseFloat(updatedData[i][colLIndex]) || 0;
//                 const newScore = parseFloat(newRow[colLIndex]) || 0;

//                 if (newScore > oldScore || oldScore === 0) {
//                   // Thay thế dữ liệu mới
//                   newRow[selfSelectCol] = `Tự chọn ${existingInfo.count + 1}`; // Ghi nhãn Tự chọn
//                   updatedData[i] = [...newRow];
//                 }
//                 break;
//               }
//             }

//             if (!found) {
//               // Thêm học sinh mới vào cuối
//               const newRowCopy = [...newRow];
//               newRowCopy[selfSelectCol] = `Tự chọn ${existingInfo.count + 1}`;
//               updatedData.push(newRowCopy);
//             }
//           });


//           // Xóa dữ liệu cũ và ghi dữ liệu đã merge
//           if (updatedData.length > 0) {
//             // Loại bỏ 2 cột đầu tiên của updatedData
//             const dataToPaste = updatedData.map(row => row.slice(2));

//             existingSheet.getRange(6, 3, existingSheet.getLastRow() - 5, 161).clearContent();
//             existingSheet.getRange(6, 3, dataToPaste.length, dataToPaste[0].length).setValues(dataToPaste);
//           }

//           // Tăng count
//           existingInfo.count += 1;

//           Logger.log(`✓ Đã merge dữ liệu tự chọn ${existingInfo.count} vào sheet "${baseNewSheetName}"`);
//         } else {
//           // === XỬ LÝ MÔN MỚI - Nhân bản từ template ===
//           const newSheet = templateSheet.copyTo(newReportSS);
//           newSheet.setName(baseNewSheetName);

//           // Ghi tiêu đề
//           newSheet.getRange('A2').setValue(baseNewSheetName);

//           // Copy dữ liệu từ source
//           const lastRowSource = getLastDataRowInColumn(sourceSheet, 3);
//           if (lastRowSource < 7) {
//             Logger.log(`Sheet ${sourceSheetName} không có dữ liệu từ dòng 7`);
//             return;
//           }

//           const sourceData = sourceSheet.getRange(7, 1, lastRowSource - 6, sourceSheet.getLastColumn()).getValues();
//           const newData = sourceData.map(row => {
//             const newRow = new Array(163).fill('');

//             // Copy các cột từ nguồn vào newRow tương ứng
//             for (let i = 2; i < 163; i++) {
//               if (i < 6) {
//                 newRow[i] = row[i-1] != null ? row[i-1] : '';
//               } else if (i === 6) {
//                 newRow[i] = 'Tự chọn 1';
//               } else if (i > 6 && i < 13) {
//                 newRow[i] = row[i+1] != null ? row[i+1] : '';
//               } else {
//                 newRow[i] = row[i+2] != null ? row[i+2] : '';
//               }
//             }

//             return newRow;
//           });

//           if (newData.length > 0) {
//             newSheet.getRange(6, 1, newData.length, newData[0].length).setValues(newData);
//           }

//           // Thêm vào mảng theo dõi
//           sheetUsageCounts.push({
//             sheetName: baseNewSheetName,
//             count: 1,
//             sheetId: newSheet.getSheetId()
//           });

//           Logger.log(`✓ Đã tạo sheet mới "${baseNewSheetName}" và copy dữ liệu`);
//         }
//       } catch (err) {
//         Logger.log(`Lỗi khi xử lý sheet ${sourceSheetName}: ${err.toString()}`);
//         return;
//       }
//     });
    
//     SpreadsheetApp.flush();
//     Utilities.sleep(1500);   // Chờ công thức tính toán

//     // Xóa bớt biểu đồ không dùng đến trong newReportSS
//     const scoreDistributionSheet = newReportSS.getSheetById(PD_GID);
//     const charts = scoreDistributionSheet.getCharts();

//     if (!charts || charts.length === 0) {
//       Logger.log('Không có biểu đồ nào trong sheet "Phổ điểm".');
//       return;
//     }

//     if (charts.length > sheetUsageCounts.length) {
//       for (let i = sheetUsageCounts.length; i < charts.length; i++) {
//         scoreDistributionSheet.removeChart(charts[i]);
//       }
//     }

//     // Lặp qua các sheet để xử lý BC
//     for (let i = 0; i < sheetUsageCounts.length; i++) {
//       const examSheetInfo = sheetUsageCounts[i];
//       const newSheetName = examSheetInfo.sheetName;
//       const examSheet = newReportSS.getSheetById(examSheetInfo.sheetId);
      
//       if (!examSheet) {
//         Logger.log(`⚠ Không tìm thấy sheet : ${examSheetInfo.sheetName}`);
//         continue;
//       }

//       // Copy dữ liệu từ dòng 5 để loại bỏ công thức
//       const newLastRow = examSheet.getLastRow();
//       const newLastCol = examSheet.getLastColumn();
      
//       if (newLastRow >= 5 && newLastCol >= 1) {
//         const dataFromRow5 = examSheet.getRange(5, 1, newLastRow, newLastCol).getValues();
//         examSheet.getRange(5, 1, newLastRow, newLastCol).setValues(dataFromRow5);
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Xóa cột N đến FG
//       const START_COL = 14;
//       const END_COL = 163;
//       if (examSheet.getLastColumn() >= START_COL) {
//         const colsToDelete1 = Math.min(END_COL, examSheet.getLastColumn()) - START_COL + 1;
//         if (colsToDelete1 > 0) {
//           examSheet.deleteColumns(START_COL, colsToDelete1);
//         }
//       }

//       // Xóa cột mà dòng 5 trống (từ phải sang trái)
//       let firstEmptyCol = -1;
//       let lastNewShetCol = examSheet.getLastColumn();
      
//       for (let col = 14; col < lastNewShetCol; col++) {
//         if (!examSheet.getRange(5, col).getValue()?.toString().trim()) {
//           firstEmptyCol = col;
//           break;
//         }
//       }

//       // Nếu tìm thấy cột trống, xóa một lần từ cột đó đến hết
//       if (firstEmptyCol !== -1) {
//         const numColsToDelete = lastNewShetCol - firstEmptyCol + 1;
//         examSheet.deleteColumns(firstEmptyCol, numColsToDelete);
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Tách dữ liệu câu hỏi đúng sai
//       const START_ROW = 6;

//       const lastColNew = examSheet.getLastColumn();
//       const lastRow = examSheet.getLastRow();

//       if (lastColNew < START_COL || lastRow < START_ROW) return;
      
//       const numRows = lastRow - START_ROW + 1;
//       const numCols = lastColNew - START_COL + 1;
//       let insertCountTotal = 0;

//       const data = examSheet.getRange(START_ROW, START_COL, numRows, numCols).getValues();

//       for (let c = 0; c < data[0].length; c++) {
//         const row6Value = String(data[0][c] || '').trim();
//         if (!row6Value.includes('|')) continue;
//         const parts = row6Value.split('|').map(p => p.trim());
//         const insertNum = parts.length - 1;
//         if (insertNum <= 0) continue;
//         const insertPos = START_COL + c + insertCountTotal;
//         // Chèn insertNum cột NGAY SAU cột hiện tại
//         examSheet.insertColumnsAfter(insertPos, insertNum);
      
//         // Chuẩn bị dữ liệu để set cho tất cả các hàng
//         const splitData = [];

//         for (let r = 0; r < data.length; r++) {
//           const cellValue = String(data[r][c] || '').trim();
//           const cellParts = cellValue.split('|').map(p => p.trim());
          
//           // Đảm bảo đủ phần tử (nếu thiếu thì để rỗng)
//           while (cellParts.length < parts.length) cellParts.push('');
          
//           splitData.push(cellParts);
//         }

//         // Ghi dữ liệu vào vùng vừa chèn + cột gốc
//         examSheet.getRange(6, insertPos, splitData.length, splitData[0].length).setValues(splitData);

//         const mergeWidth = insertNum + 1;
//         if (mergeWidth >= 2) {
//           examSheet.getRange(5, insertPos, 1, mergeWidth).mergeAcross();
//         }

//         insertCountTotal += insertNum;
//       }

//       SpreadsheetApp.flush();
//       Utilities.sleep(1500);

//       // Paste values toàn bộ để loại bỏ công thức
//       const dataRange = examSheet.getDataRange();
//       const lastR = dataRange.getLastRow();
//       const lastC = dataRange.getLastColumn();

//       if (lastR >= 2) {
//         const valuesOnly = examSheet.getRange(2, 1, lastR - 1, lastC).getValues();
//         examSheet.getRange(2, 1, lastR - 1, lastC).setValues(valuesOnly);
//         examSheet.getRange(1, 1, lastRow, lastCol).setBorder(true, true, true, true, true, true, '#00B0F0', SpreadsheetApp.BorderStyle.SOLID);
//       }

//       // === Cập nhật sheet "REPORT_SUMMARY_SHEET_ID" ===
//       if (summarySheet) {
//         const gid = examSheet.getSheetId();
//         const summary_row = 4 + i;
//         const participant_count_col = 9 + i * 3;
//         const average_score_col = 11 + i * 3;
//         const targetRow = 3 + 33 * i;

//         summarySheet.getRange(summary_row, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
//         summarySheet.getRange(summary_row, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${newSheetName}")`);
//         summarySheet.getRange(2, participant_count_col).setValue(newSheetName);
//         summarySheet.getRange(5, participant_count_col).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
//         summarySheet.getRange(4, average_score_col).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$M:$M);2);"")`);
        
//         const oldFormula = summarySheet.getRange(5, average_score_col).getFormula();
//         const newFormula = oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`);
//         summarySheet.getRange(5, average_score_col).setFormula(newFormula);

//         scoreDistributionSheet.getRange(targetRow, 2).setValue(newSheetName);

//         if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//           // Xóa các cột thừa từ average_score_col + 1 của i cuối cùng đến hết các cột của trang tính
//           const lastColSummary = summarySheet.getLastColumn();
          
//           if (lastColSummary > average_score_col) {
//             const colsToDelete = lastColSummary - average_score_col;
//             summarySheet.deleteColumns(average_score_col + 1, colsToDelete);
            
//             Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Summary sheet (từ cột ${average_score_col + 1} trở đi)`);
//           }

//           // Xóa các dòng thừa từ targetRow + 32 của i cuối cùng đền hết các dòng của trang tính phổ điểm
//           const lastRowScoreDistribution = scoreDistributionSheet.getLastRow();
          
//           if (lastRowScoreDistribution > targetRow) {
//             const rowToDelete = lastRowScoreDistribution - (targetRow + 32);
//             scoreDistributionSheet.deleteRows(targetRow + 32, rowToDelete)

//             Logger.log(`Đã xóa ${rowToDelete} dòng thừa trong sheet Phổ điểm (từ dòng ${targetRow + 32} trở đi)`);
//           }
//         }
//       }

//       // === Cập nhật sheet "REPORT_STD_LIST_SHEET_ID" ===
//       const examStdListCol = 9 + i;
//       newReportStdList.getRange(2, examStdListCol).setFormula(`={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!M:M;"")) }`);

//       // Xóa các cột thừa từ examStdListCol + 1 của i cuối cùng đến hết các cột của trang tính
//       if (i === sheetUsageCounts.length - 1) {   // chỉ thực hiện khi là môn cuối cùng
//         const lastColStdList = newReportStdList.getLastColumn();
        
//         if (lastColStdList > examStdListCol) {
//           const colsToDelete = lastColStdList - examStdListCol;
//           newReportStdList.deleteColumns(examStdListCol + 1, colsToDelete);
          
//           Logger.log(`Đã xóa ${colsToDelete} cột thừa trong Student List sheet (từ cột ${examStdListCol + 1} trở đi)`);
//         }
//       }
//     }

//     // Xóa templateSheet
//     newReportSS.deleteSheet(templateSheet);

//     const newTitle = `THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`;

//     // Ghi tiêu đề vào ô A1 của Summary sheet
//     summarySheet.getRange('A1').setValue(newTitle);
    
//     const lastColSummary = summarySheet.getLastColumn();
//     if (lastColSummary >= 4) {
//       const dataFromColD = summarySheet.getRange(1, 4, summarySheet.getLastRow(), lastColSummary - 3).getValues();
//       summarySheet.getRange(1, 4, dataFromColD.length, dataFromColD[0].length).setValues(dataFromColD);
      
//       Logger.log(`✓ Đã paste values từ cột D đến hết trong Summary sheet`);
//     }

//     const lastRowStd = newReportStdList.getLastRow();
//     const lastColStd = newReportStdList.getLastColumn();
    
//     if (lastRowStd >= 2 && lastColStd >= 1) {
//       const allData = newReportStdList.getRange(1, 1, lastRowStd, lastColStd).getValues();
//       newReportStdList.getRange(1, 1, lastRowStd, lastColStd).setValues(allData);
      
//       Logger.log(`✓ Đã paste values toàn bộ sheet Danh sách học sinh để loại bỏ công thức`);
//     }

//     SpreadsheetApp.flush();

//     Logger.log('Hoàn tất hàm copyDataReport cho tất cả các môn.');
//   } catch (e) {
//     Logger.log(`Lỗi trong copyDataReport: ${e.toString()}`);
//   }
// }
