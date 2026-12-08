function handleUploadFile(data) {
  let fileAccName = '';
  let fileSbdName = '';
  let uploadedAccFileID = '';
  let uploadedAccFileUrl = '';
  let uploadedSbdFileID = '';
  let uploadedSbdFileUrl = '';

  try {
    const { 
      exam: examCode,
      accFileName,
      accMimeType,
      accBase64,
      sbdFileName,
      sbdMimeType,
      sbdBase64
    } = data;


    if (!examCode || !accBase64) {
      throw new Error("Thiếu thông tin kỳ thi hoặc file Tài khoản");
    }

    const typeReport = examCode.split('-')[0].trim();

    const parentAccFolder = DriveApp.getFolderById(ID_FOLDER_ACC);

    // ====================== XỬ LÝ FILE TÀI KHOẢN (BẮT BUỘC) ======================
    fileAccName = accFileName.split('.').slice(0, -1).join('.');

    const bytesAcc = Utilities.base64Decode(accBase64);
    const blobAcc = Utilities.newBlob(bytesAcc, accMimeType || MimeType.MICROSOFT_EXCEL, accFileName);

    const configAcc = {
      title: "[Google Sheets] " + fileAccName,
      parents: [{ id: parentAccFolder.getId() }],
      mimeType: MimeType.GOOGLE_SHEETS
    };

    const uploadedAccFile = Drive.Files.create(configAcc, blobAcc);
    uploadedAccFileID = uploadedAccFile.id;

    const accFile = DriveApp.getFileById(uploadedAccFileID);
    uploadedAccFileUrl = accFile.getUrl();
    accFile.moveTo(parentAccFolder);
    accFile.setName(fileAccName);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID);
    let targetData = targetSheet.getDataRange().getValues();

    // ====================== TRƯỜNG HỢP KHÔNG CÓ FILE SBD ======================
    if (!sbdBase64) {
      let rowIndex = -1;
      for (let i = 0; i < targetData.length; i++) {
        if (targetData[i][1] == examCode) {
          rowIndex = i + 1;
          break;
        }
      }

      if (rowIndex !== -1) {
        targetSheet.getRange(rowIndex, 35).setValue(uploadedAccFileID);   // AI (35): ID file TK
        targetSheet.getRange(rowIndex, 36).setValue(uploadedAccFileUrl);  // AJ (36): Url file TK
        ss.toast(`Đã cập nhật file Tài khoản cho mã thi ${examCode} (không có SBD)`);
      } else {
        ss.toast(`Không tìm thấy mã kỳ thi ${examCode} trong cột B!`, 'Cảnh báo');
      }
      
      return;
    }

    // ====================== TRƯỜNG HỢP CÓ FILE SBD ======================
    fileSbdName = sbdFileName.split('.').slice(0, -1).join('.');

    const parentSbdFolder = DriveApp.getFolderById(ID_FOLDER_SBD);

    const bytesSbd = Utilities.base64Decode(sbdBase64);
    const blobSbd = Utilities.newBlob(bytesSbd, sbdMimeType || MimeType.MICROSOFT_EXCEL, sbdFileName);

    const configSbd = {
      title: fileSbdName,
      parents: [{ id: parentSbdFolder.getId() }],
      mimeType: MimeType.GOOGLE_SHEETS
    };

    const fileSbdUploaded = Drive.Files.create(configSbd, blobSbd);
    uploadedSbdFileID = fileSbdUploaded.id;

    const sbdFile = DriveApp.getFileById(uploadedSbdFileID);
    uploadedSbdFileUrl = sbdFile.getUrl();
    sbdFile.moveTo(parentSbdFolder);
    sbdFile.setName(fileSbdName);

    // Cập nhật thông tin vào sheet theo dõi
    let rowIndex = -1;
    for (let i = 0; i < targetData.length; i++) {
      if (targetData[i][1] == examCode) {
        rowIndex = i + 1;
        break;
      }
    }

    if (rowIndex !== -1) {
      targetSheet.getRange(rowIndex, 33).setValue(uploadedSbdFileID);   // AG (33): ID file SBD
      targetSheet.getRange(rowIndex, 34).setValue(uploadedSbdFileUrl);  // AH (34): Url file SBD
      targetSheet.getRange(rowIndex, 35).setValue(uploadedAccFileID);   // AI (35): ID file TK
      targetSheet.getRange(rowIndex, 36).setValue(uploadedAccFileUrl);  // AJ (36): Url file TK
      ss.toast(`Đã cập nhật file Tài khoản + SBD cho mã thi ${examCode}`);
    } else {
      ss.toast(`Không tìm thấy mã thi ${examCode} trong cột B!`, 'Cảnh báo');
    }

    // ====================== GHÉP SBD VÀO FILE TÀI KHOẢN ======================
    const accFileSS = SpreadsheetApp.openById(uploadedAccFileID);
    const accSheet = accFileSS.getSheetByName(ACC_SHEET_NAME);

    // Xóa nội dung cột B từ dòng 7 trở xuống
    accSheet.getRange('B7:B').clearContent();

    const accData = accSheet.getDataRange().getDisplayValues();

    const accKeys = new Map(); // accKey → rowNum (1-based)

    for (let i = 6; i < accData.length; i++) {
      const row = accData[i];
      if (!row[6] || row[6].toString().trim() === '') break;

      const hoTen = (row[2] || '').toString().trim();
      const ngaySinh = (row[3] || '').toString().trim();
      const lop = (row[5] || '').toString().trim();

      const accKey = `${hoTen}|${ngaySinh}|${lop}`;
      accKeys.set(accKey, i + 1);
    }

    // Xử lý file SBD
    const sbdFileSS = SpreadsheetApp.openById(uploadedSbdFileID);
    const sbdSheets = sbdFileSS.getSheets();

    const sbdMap = new Map(); // accKey → Set of SBD

    sbdSheets.forEach(sheet => {
      const sbdData = sheet.getDataRange().getDisplayValues();
      if (sbdData.length < 6) return;

      const header = sbdData[4];
      let colHoTen = -1, colNgaySinh = -1, colLop = -1, colSBD = -1;

      for (let c = 0; c < header.length; c++) {
        const h = header[c].toString().trim();
        if (h === "Họ và tên") colHoTen = c;
        else if (h === "Ngày sinh") colNgaySinh = c;
        else if (h === "Lớp") colLop = c;
        else if (h === "SBD" || h.toUpperCase() === "SỐ BÁO DANH") colSBD = c;
      }

      if (colHoTen === -1 || colNgaySinh === -1 || colLop === -1 || colSBD === -1) return;

      for (let r = 5; r < sbdData.length; r++) {
        const row = sbdData[r];
        const hoTen = (row[colHoTen] || '').toString().trim();
        const ngaySinh = (row[colNgaySinh] || '').toString().trim();
        const lop = (row[colLop] || '').toString().trim();
        const sbd = (row[colSBD] || '').toString().trim();

        if (!hoTen && !ngaySinh) continue;

        const sbdKey = `${hoTen}|${ngaySinh}|${lop}`;

        if (!sbdMap.has(sbdKey)) {
          sbdMap.set(sbdKey, new Set());
        }
        if (sbd) {
          sbdMap.get(sbdKey).add(sbd);
        }
      }
    });

    // Ghi SBD vào file Tài khoản
    let updatedCount = 0;
    accKeys.forEach((rowNum, accKey) => {
      if (sbdMap.has(accKey)) {
        const sbdSet = sbdMap.get(accKey);
        if (sbdSet.size > 0) {
          const sbdValue = Array.from(sbdSet).join(", ");
          accSheet.getRange(rowNum, 2).setNumberFormat('@');
          accSheet.getRange(rowNum, 2).setValue(sbdValue);
          updatedCount++;
        }
      }
    });

    // ====================== CONDITIONAL FORMATTING ======================
    const existingRules = accSheet.getConditionalFormatRules();
    const newRules = existingRules.filter(rule => {
      const ranges = rule.getRanges();
      return !ranges.some(range => 
        range.getColumn() <= 26 && range.getLastColumn() >= 1 && range.getRow() >= 7
      );
    });

    const spreadsheetLocale = accFileSS.getSpreadsheetLocale();
    const isEuropeanLocale = spreadsheetLocale.startsWith('vi') || 
                             spreadsheetLocale.startsWith('fr') || 
                             spreadsheetLocale.startsWith('de') || 
                             spreadsheetLocale.startsWith('it') || 
                             spreadsheetLocale.startsWith('es') || 
                             spreadsheetLocale.includes('_') && 
                             ['VN','FR','DE','IT','ES','PT','RU'].some(code => spreadsheetLocale.includes(code));

    const separator = isEuropeanLocale ? ';' : ',';

    const formula = `=AND(OR(ISBLANK($B7)${separator} ISNUMBER(SEARCH(", "${separator} $B7)))${separator} NOT(ISBLANK($G7)))`;

    const highlightRule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula)
      .setBackground("#fff2cc")
      .setRanges([accSheet.getRange("A7:K")])
      .build();

    newRules.push(highlightRule);
    accSheet.setConditionalFormatRules(newRules);

    console.log(`Đã ghép ${updatedCount} SBD (unique) cho mã thi ${examCode}`);

  } catch (error) {
    console.error('Lỗi xử lý file: ', error);
    throw new Error('Không thể xử lý file: ' + error.message);
  }
}