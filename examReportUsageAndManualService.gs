function getExamUsageReportData(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const url = `${baseUrl}/${encodeURIComponent(examId)}/su-dung?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
    const response = UrlFetchApp.fetch(url, {
        method: "get",
        headers: { "Accept": "*/*", "X-Api-Token": apiToken },
        muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    const text = response.getContentText();
    if (code < 200 || code >= 300) throw new Error(`API /su-dung trả lỗi (${code}): ${text}`);

    const json = JSON.parse(text);
    if (json.status !== undefined && Number(json.status) !== 200) {
        throw new Error(`API /su-dung chưa sẵn sàng (status ${json.status}): ${json.message || text}`);
    }
    return json;
}

function getOrCreateUsageReportSpreadsheet(followSheet, rowIndex, rowValues) {
    const colAMIdx = (typeof COL_FOLLOW_EXAMS.URL_FILE_BC_TAI_VE !== 'undefined') ? COL_FOLLOW_EXAMS.URL_FILE_BC_TAI_VE : 38;
    const colANIdx = (typeof COL_FOLLOW_EXAMS.ID_FILE_BC_TAI_VE !== 'undefined') ? COL_FOLLOW_EXAMS.ID_FILE_BC_TAI_VE : 39;

    const existingId = extractSpreadsheetId(rowValues[colANIdx]) || extractSpreadsheetId(rowValues[colAMIdx]);
    if (existingId) return SpreadsheetApp.openById(existingId);

    const templateId = String(TEMPLATE_FILE_DOWNLOAD_REPORT || '').trim();
    const folderId = String(ID_FOLDER_REPORT_DOWNLOAD_MANAGER || '').trim();
    if (!templateId || !folderId) {
        throw new Error("Chưa cấu hình TEMPLATE_FILE_DOWNLOAD_REPORT hoặc ID_FOLDER_REPORT_DOWNLOAD_MANAGER trong env.gs.");
    }

    const rawSchool = String(rowValues[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim() || "Trường";
    const rawKhoi = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').replace(/\D/g, '');
    const fileName = rawKhoi ? `${rawSchool}_Khối ${rawKhoi}` : rawSchool;

    const targetFolder = DriveApp.getFolderById(folderId);
    const copiedFile = DriveApp.getFileById(templateId).makeCopy(fileName, targetFolder);
    copiedFile.moveTo(targetFolder);
    try { copiedFile.addEditor("zalo-bot@zalo-bot-504707.iam.gserviceaccount.com"); } catch (e) {}

    const fileUrl = copiedFile.getUrl();
    const fileId = copiedFile.getId();

    followSheet.getRange(rowIndex, colAMIdx + 1).setValue(fileUrl);
    followSheet.getRange(rowIndex, colANIdx + 1).setValue(fileId);
    SpreadsheetApp.flush();

    return SpreadsheetApp.openById(fileId);
}

/**
 * Tạo hoặc gộp sheet môn học vào file Báo cáo sử dụng (Cột AM/AN):
 * - Nếu isTuChonMode === true: dùng chung tên sheet <subject_name>, gộp TC1 & TC2 lấy điểm cao nhất
 * - Nếu đáp án là "B" (Bỏ qua): để trống cột "HS chọn" và ghi "Bỏ qua" ở cột "Kết quả"
 */
function buildUsageReportSubjectSheet(usageSs, usageData, isTuChonMode = false) {
    const tests = Array.isArray(usageData.tests) ? usageData.tests : [];
    if (tests.length === 0) return;

    const testObj = tests[0];
    const subjectName = String(testObj.subject_name || 'Môn thi').trim();
    const testId = String(testObj.test_id || '').trim();
    const targetSheetName = isTuChonMode
        ? subjectName
        : (testId ? `${subjectName}-${testId}` : subjectName);

    const templateSheet = usageSs.getSheetByName("Template") || usageSs.getSheets()[0];
    if (!templateSheet) throw new Error('Không tìm thấy tab "Template" trong file TEMPLATE_FILE_DOWNLOAD_REPORT.');

    let sheet = usageSs.getSheetByName(targetSheetName);
    const isNewSheet = !sheet;

    if (!isNewSheet && !isTuChonMode) {
        usageSs.deleteSheet(sheet);
        sheet = null;
    }

    if (!sheet) {
        sheet = templateSheet.copyTo(usageSs);
        sheet.setName(targetSheetName);
        sheet.showSheet();
        usageSs.setActiveSheet(sheet);
        usageSs.moveActiveSheet(usageSs.getNumSheets());
    }

    sheet.getRange("A1").setValue(testObj.title || `${subjectName} - ${testObj.grade_id || ''}`);
    sheet.getRange("A2").setValue(`Thời gian: ${testObj.time_range || ''} (${testObj.duration_text || ''})`.trim());
    sheet.getRange("A3").setValue(`${testObj.summary || ''} | Dữ liệu lúc: ${testObj.data_at || ''}`.replace(/^\s*\|\s*/, '').trim());

    const fixedHeaders = ["STT", "Tài khoản", "Họ và tên", "Trường", "Lớp", "Tổng câu hỏi", "Đúng", "Sai", "Bỏ qua", "Thời gian làm bài", "Điểm", "Link bài làm"];
    sheet.getRange(5, 1, 1, 12).setValues([fixedHeaders]);

    const columnsMeta = Array.isArray(testObj.columns) ? testObj.columns : [];
    const incomingStudents = Array.isArray(testObj.students) ? testObj.students : [];
    const numQuestions = columnsMeta.length;
    const startQCol = 13;
    const totalUsedCols = 12 + numQuestions * 2;

    const mergedMap = new Map();
    const orderedKeys = [];
    if (isTuChonMode && !isNewSheet && sheet.getLastRow() >= 7) {
        const oldLastRow = sheet.getLastRow();
        const oldCols = Math.min(sheet.getLastColumn(), totalUsedCols);
        const oldValues = sheet.getRange(7, 1, oldLastRow - 6, oldCols).getValues();
        const oldFormulas = sheet.getRange(7, 12, oldLastRow - 6, 1).getFormulas();

        for (let r = 0; r < oldValues.length; r++) {
            const row = oldValues[r];
            const uName = String(row[1] || '').trim();
            if (!uName) continue;
            const uKey = uName.toLowerCase();
            if (!mergedMap.has(uKey)) orderedKeys.push(uKey);
            const paddedRow = new Array(totalUsedCols).fill("");
            for (let c = 0; c < row.length; c++) paddedRow[c] = row[c];
            mergedMap.set(uKey, {
                score: Number(row[10] || 0),
                rowArr: paddedRow,
                linkFormula: oldFormulas[r][0] || ""
            });
        }
    }

    for (let s = 0; s < incomingStudents.length; s++) {
        const st = incomingStudents[s];
        const uName = String(st.user_name || '').trim();
        if (!uName) continue;
        const uKey = uName.toLowerCase();
        const newScore = Number(st.score !== undefined ? st.score : 0);

        const rowArr = new Array(totalUsedCols).fill("");
        rowArr[0] = 0;
        rowArr[1] = uName;
        rowArr[2] = st.display_name || "";
        rowArr[3] = st.school_name || "";
        rowArr[4] = st.class_name || "";
        rowArr[5] = Number(st.question_count || 0);
        rowArr[6] = Number(st.correct_count || 0);
        rowArr[7] = Number(st.incorrect_count || 0);
        rowArr[8] = Number(st.skip_count || 0);
        rowArr[9] = formatDurationVietnamese(st.duration_seconds);
        rowArr[10] = newScore;
        rowArr[11] = st.review_url ? "Xem tại đây" : "";

        const linkFormula = st.review_url ? `=HYPERLINK("${st.review_url}"; "Xem tại đây")` : "";
        const ansArr = Array.isArray(st.answers) ? st.answers : [];

        for (let q = 0; q < numQuestions; q++) {
            const rawItem = ansArr[q];
            const baseIdx = 12 + q * 2;

            if (typeof rawItem === 'string') {
                const code = rawItem.trim().toUpperCase();
                if (code === 'B') {
                    rowArr[baseIdx] = "";
                    rowArr[baseIdx + 1] = "Bỏ qua";
                } else if (code === 'Đ' || code === 'D') {
                    rowArr[baseIdx] = "";
                    rowArr[baseIdx + 1] = "Đúng";
                } else if (code === 'S') {
                    rowArr[baseIdx] = "";
                    rowArr[baseIdx + 1] = "Sai";
                }
            } else {
                const ansObj = rawItem || {};
                const resText = ansObj.result !== undefined && ansObj.result !== null ? String(ansObj.result).trim() : "";
                const ansText = ansObj.student_answer !== undefined && ansObj.student_answer !== null ? String(ansObj.student_answer).trim() : "";
                const isSkipped = resText.toLowerCase() === 'bỏ qua' || ansText.toUpperCase() === 'B';

                rowArr[baseIdx] = isSkipped ? "" : ansText;
                rowArr[baseIdx + 1] = isSkipped ? "Bỏ qua" : resText;
            }
        }

        if (!mergedMap.has(uKey)) {
            orderedKeys.push(uKey);
            mergedMap.set(uKey, { score: newScore, rowArr, linkFormula });
        } else if (newScore > mergedMap.get(uKey).score) {
            mergedMap.set(uKey, { score: newScore, rowArr, linkFormula });
        }
    }

    if (numQuestions > 0) {
        if (sheet.getMaxColumns() < totalUsedCols) {
            sheet.insertColumnsAfter(sheet.getMaxColumns(), totalUsedCols - sheet.getMaxColumns());
        }

        sheet.getRange(5, startQCol, sheet.getMaxRows() - 4, sheet.getMaxColumns() - startQCol + 1)
            .breakApart()
            .clearContent()
            .clearFormat();

        const row5Vals = new Array(numQuestions * 2).fill("");
        const row6Vals = new Array(numQuestions * 2).fill("");

        for (let q = 0; q < numQuestions; q++) {
            const colMeta = columnsMeta[q];
            const label = String(colMeta.label || `Câu ${q + 1}`).trim();
            const qId = colMeta.question_id ? String(colMeta.question_id).trim() : "";
            const baseOffset = q * 2;
            row5Vals[baseOffset] = qId ? `${label}\n${qId}` : label;
            row6Vals[baseOffset] = "HS chọn";
            row6Vals[baseOffset + 1] = "Kết quả";
        }

        sheet.getRange(5, startQCol, 1, row5Vals.length).setValues([row5Vals]);
        sheet.getRange(6, startQCol, 1, row6Vals.length).setValues([row6Vals]);

        for (let q = 0; q < numQuestions; q++) {
            const colPos = startQCol + q * 2;
            sheet.getRange(5, colPos, 1, 2).merge()
                .setBackground("#D9D9D9")
                .setFontWeight("bold")
                .setHorizontalAlignment("center")
                .setVerticalAlignment("middle")
                .setBorder(true, true, true, true, true, true);

            sheet.getRange(6, colPos, 1, 2)
                .setBackground("#D9D9D9")
                .setFontWeight("bold")
                .setHorizontalAlignment("center")
                .setVerticalAlignment("middle")
                .setBorder(true, true, true, true, true, true);
        }
    }

    const currentMaxCols = sheet.getMaxColumns();
    if (currentMaxCols > totalUsedCols) {
        sheet.deleteColumns(totalUsedCols + 1, currentMaxCols - totalUsedCols);
    }

    if (sheet.getMaxRows() >= 7) {
        sheet.getRange(7, 1, sheet.getMaxRows() - 6, totalUsedCols).clearContent().setBorder(false, false, false, false, false, false);
    }

    const finalEntries = orderedKeys.map(k => mergedMap.get(k));
    const numStudents = finalEntries.length;

    if (numStudents > 0) {
        const rowsData = [];
        const linkFormulas = [];

        finalEntries.forEach((entry, idx) => {
            entry.rowArr[0] = idx + 1;
            rowsData.push(entry.rowArr);
            linkFormulas.push([entry.linkFormula]);
        });

        sheet.getRange(7, 1, numStudents, totalUsedCols).setValues(rowsData).setVerticalAlignment("middle");
        sheet.getRange(7, 12, numStudents, 1).setFormulas(linkFormulas);
        sheet.getRange(7, 1, numStudents, 12).setBorder(true, true, true, true, true, true);
        sheet.getRange(7, 1, numStudents, 1).setHorizontalAlignment("center");
        sheet.getRange(7, 6, numStudents, 4).setHorizontalAlignment("center");
        sheet.getRange(7, 11, numStudents, 1).setNumberFormat("0.##").setHorizontalAlignment("right");

        if (numQuestions > 0) {
            sheet.getRange(7, startQCol, numStudents, numQuestions * 2)
                .setBorder(true, true, true, true, true, true)
                .setHorizontalAlignment("center");
        }
    }

    try { templateSheet.hideSheet(); } catch (e) {}
    SpreadsheetApp.flush();
}

// =========================================================================
// FORM "UPDATE BC THEO MÔN" & HÀM TEST ĐỘC LẬP
// =========================================================================

function showUpdateReportBySubjectForm() {
    const html = HtmlService.createHtmlOutputFromFile('UpdateReportBySubjectForm')
        .setWidth(460)
        .setHeight(330);
    SpreadsheetApp.getUi().showModalDialog(html, 'Update BC theo môn');
}

function getExamListForSubjectReportUpdate() {
    const mainSs = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = typeof FOLLOW_EXAMS_SHEET_NAME !== 'undefined' ? FOLLOW_EXAMS_SHEET_NAME : 'Theo dõi';
    const followSheet = mainSs.getSheetByName(sheetName);
    if (!followSheet) throw new Error(`Không tìm thấy sheet "${sheetName}".`);

    const lastRow = followSheet.getLastRow();
    if (lastRow < 3) return [];

    const colBIdx = (typeof COL_FOLLOW_EXAMS.ID_KY_THI !== 'undefined') ? COL_FOLLOW_EXAMS.ID_KY_THI : 1;
    const colCIdx = (typeof COL_FOLLOW_EXAMS.ID_TRUONG !== 'undefined') ? COL_FOLLOW_EXAMS.ID_TRUONG : 2;
    const colHIdx = (typeof COL_FOLLOW_EXAMS.KHOI !== 'undefined') ? COL_FOLLOW_EXAMS.KHOI : 7;
    const colGIdx = (typeof COL_FOLLOW_EXAMS.MON_THI !== 'undefined') ? COL_FOLLOW_EXAMS.MON_THI : 6;

    const maxCol = Math.max(colBIdx, colCIdx, colHIdx, colGIdx) + 1;
    const data = followSheet.getRange(3, 1, lastRow - 2, maxCol).getValues();

    const result = [];
    for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const examIdColB = String(row[colBIdx] || '').trim();
        if (!examIdColB) continue;

        const rawSubjects = String(row[colGIdx] || '').trim();
        const subjects = rawSubjects
            ? Array.from(new Set(rawSubjects.split(',').map(s => s.trim()).filter(Boolean)))
            : [];

        result.push({
            rowIndex: i + 3,
            examIdColB: examIdColB,
            schoolId: String(row[colCIdx] || '').trim(),
            khoi: String(row[colHIdx] || '').trim(),
            subjects: subjects
        });
    }
    return result.reverse();
}

function resolveSubjectTestEntriesForRow(rowValues, targetSubjectCode, khoiHint) {
    const normTarget = normalizeSubjectCode(targetSubjectCode);
    const defaultExamId = parseExamIdsFromCell(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH])[0]
        || String(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI] || '').trim();
    const colKRaw = String(rowValues[COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI] || '').trim();

    if (colKRaw) {
        const sessions = parseColKSessions(colKRaw, defaultExamId).filter(s => s.subjectCode === normTarget && s.testId);
        if (sessions.length > 0) return sessions;
    }

    const colQLink = String(rowValues[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();
    const fileQId = extractSpreadsheetId(colQLink);
    if (fileQId) {
        const ssQ = SpreadsheetApp.openById(fileQId);
        const sheetsQ = getTargetSheetsByKhoi(ssQ, khoiHint);
        for (const sh of sheetsQ) {
            const lastCol = sh.getLastColumn();
            if (lastCol < 2) continue;
            const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
            for (let c = 0; c < row1.length; c++) {
                if (normalizeSubjectCode(row1[c]) === normTarget) {
                    const testIds = String(sh.getRange(2, c + 2).getValue() || '')
                        .split(',')
                        .map(s => s.trim())
                        .filter(Boolean);
                    if (testIds.length > 0) {
                        return testIds.map(tid => ({
                            subjectCode: normTarget,
                            testId: tid,
                            examId: defaultExamId,
                            sessionTag: ''
                        }));
                    }
                }
            }
        }
    }
    return [];
}

function readQuestionOrderFromColQFile(colQFileLinkOrId, targetSubjectCode, khoiHint) {
    const fileId = extractSpreadsheetId(colQFileLinkOrId);
    if (!fileId) throw new Error("Cột Q (Link file check đề thi) đang trống hoặc không đúng định dạng link Google Sheet.");

    const normTarget = normalizeSubjectCode(targetSubjectCode);
    const ssQ = SpreadsheetApp.openById(fileId);
    const sheetsQ = getTargetSheetsByKhoi(ssQ, khoiHint);

    for (const sh of sheetsQ) {
        const lastCol = sh.getLastColumn();
        const lastRow = sh.getLastRow();
        if (lastCol < 3 || lastRow < 6) continue;

        const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
        for (let colIdx = 0; colIdx < row1.length; colIdx++) {
            const headerSub = normalizeSubjectCode(row1[colIdx]);
            if (headerSub !== normTarget) continue;

            const numRows = lastRow - 5;
            const blockValues = sh.getRange(6, colIdx + 1, numRows, 3).getValues();
            const items = [];

            for (let r = 0; r < blockValues.length; r++) {
                const cau = String(blockValues[r][0] || '').trim();
                const idHocLieu = String(blockValues[r][1] || '').trim();
                const idThuong = String(blockValues[r][2] || '').trim();
                if (!cau && !idHocLieu && !idThuong) continue;

                items.push({
                    cau: cau,
                    question_order: items.length + 1,
                    id_hoc_lieu: idHocLieu,
                    id_thuong: idThuong,
                    question_id: idThuong || idHocLieu
                });
            }

            if (items.length === 0) {
                throw new Error(`Tìm thấy môn "${targetSubjectCode}" trong file cột Q nhưng từ dòng 6 trở đi chưa có dữ liệu câu hỏi.`);
            }
            return items;
        }
    }
    throw new Error(`Không tìm thấy cột môn "${targetSubjectCode}" trong file ở cột Q.`);
}

function getExamDetailedReportDataWithRecheckOrder(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const detailUrl = `${baseUrl}/${encodeURIComponent(examId)}?schoolId=${encodeURIComponent(schoolId)}&kiemLaiThuTu=true&testId=${encodeURIComponent(testId)}`;
    const response = UrlFetchApp.fetch(detailUrl, {
        method: "get",
        headers: { "Accept": "*/*", "X-Api-Token": apiToken },
        muteHttpExceptions: true
    });

    const resCode = response.getResponseCode();
    const resText = response.getContentText();
    if (resCode < 200 || resCode >= 300) {
        throw new Error(`API lấy chi tiết báo cáo (kiemLaiThuTu=true) trả lỗi (${resCode}): ${resText}`);
    }
    return JSON.parse(resText);
}

function processUpdateReportBySubject(params) {
    const rowIndex = Number(params.rowIndex);
    const subjectCode = String(params.subjectCode || '').trim();
    if (!rowIndex || !subjectCode) throw new Error("Thiếu thông tin dòng kỳ thi hoặc mã môn thi.");

    const mainSs = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = typeof FOLLOW_EXAMS_SHEET_NAME !== 'undefined' ? FOLLOW_EXAMS_SHEET_NAME : 'Theo dõi';
    const followSheet = mainSs.getSheetByName(sheetName);
    if (!followSheet) throw new Error(`Không tìm thấy sheet "${sheetName}".`);

    const followLastCol = Math.max(followSheet.getLastColumn(), COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1);
    const rowValues = followSheet.getRange(rowIndex, 1, 1, followLastCol).getValues()[0];

    const colX1Based = (typeof COL_FOLLOW_EXAMS.TT_XUAT_BC !== 'undefined') ? COL_FOLLOW_EXAMS.TT_XUAT_BC + 1 : 24;
    const colAC1Based = (typeof COL_FOLLOW_EXAMS.TRANG_THAI_TONG !== 'undefined') ? COL_FOLLOW_EXAMS.TRANG_THAI_TONG + 1 : 29;
    const colGIndex = (typeof COL_FOLLOW_EXAMS.MON_THI !== 'undefined') ? COL_FOLLOW_EXAMS.MON_THI : 6;
    const colWIndex = (typeof COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO !== 'undefined') ? COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO : 22;

    const isTuChonMode = String(rowValues[COL_FOLLOW_EXAMS.LOAI_DE_TU_CHON] || '').trim().toLowerCase() === 'tự chọn';
    const isTruongSource = String(rowValues[COL_FOLLOW_EXAMS.LOAI] || '').trim().toLowerCase() === 'trường';
    const schoolId = String(rowValues[COL_FOLLOW_EXAMS.ID_TRUONG] || '').trim();
    const khoi = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').trim();
    const colQLink = String(rowValues[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();

    if (!schoolId) throw new Error("Không tìm thấy ID trường (cột C).");

    const sessionEntries = resolveSubjectTestEntriesForRow(rowValues, subjectCode, khoi);
    if (sessionEntries.length === 0) {
        throw new Error(`Không tìm thấy testId của môn "${subjectCode}" ở cột K hoặc file cột Q.`);
    }

    const postOrderUrl = typeof WEBHOOK_POST_THU_TU !== 'undefined' ? String(WEBHOOK_POST_THU_TU).trim() : '';
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    try {
        followSheet.getRange(rowIndex, colX1Based).setValue("Xuất update BC");
        SpreadsheetApp.flush();

        let questionIds = [];
        if (!(isTuChonMode && isTruongSource)) {
            if (!postOrderUrl) throw new Error("Chưa cấu hình WEBHOOK_POST_THU_TU trong file env.gs.");
            const questionList = readQuestionOrderFromColQFile(colQLink, subjectCode, khoi);
            questionIds = questionList.map(q => String(q.id_thuong || q.question_id || '').trim()).filter(Boolean);
            if (questionIds.length === 0) {
                throw new Error(`Môn "${subjectCode}" trong file cột Q không có ID Thường hợp lệ từ dòng 6.`);
            }
        }

        let reportSs = null;

        for (const entry of sessionEntries) {
            const effectiveExamId = entry.examId;
            const testId = entry.testId;
            if (!effectiveExamId) throw new Error("Không tìm thấy ID kỳ thi (cột B / cột P / cột K).");

            if (!(isTuChonMode && isTruongSource)) {
                const postOrderRes = UrlFetchApp.fetch(postOrderUrl, {
                    method: "post",
                    contentType: "application/json",
                    headers: { "Accept": "*/*", "X-Api-Token": apiToken },
                    payload: JSON.stringify({ examId: effectiveExamId, tests: [{ testId, questionIds }] }),
                    muteHttpExceptions: true
                });
                const postCode = postOrderRes.getResponseCode();
                if (postCode < 200 || postCode >= 300) {
                    throw new Error(`API gửi thứ tự (WEBHOOK_POST_THU_TU) trả lỗi (${postCode}): ${postOrderRes.getContentText()}`);
                }
            }

            const statusUrl = `${baseUrl}/${encodeURIComponent(effectiveExamId)}/trang-thai?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
            const statusRes = UrlFetchApp.fetch(statusUrl, {
                method: "get",
                headers: { "Accept": "*/*", "X-Api-Token": apiToken },
                muteHttpExceptions: true
            });
            const statusHttpCode = statusRes.getResponseCode();
            const statusText = statusRes.getContentText();
            let statusJson = {};
            try { statusJson = JSON.parse(statusText); } catch (e) {
                throw new Error(`Phản hồi API trạng thái không hợp lệ (HTTP ${statusHttpCode}): ${statusText}`);
            }

            const apiStatus = Number(statusJson.status !== undefined ? statusJson.status : statusHttpCode);
            if (apiStatus !== 200) {
                throw new Error(`Báo cáo môn ${subjectCode} chưa sẵn sàng hoặc không tồn tại (status: ${apiStatus} - ${statusJson.message || statusText}).`);
            }

            const detailReportData = getExamDetailedReportDataWithRecheckOrder(effectiveExamId, schoolId, testId);
            const latestRowValues = followSheet.getRange(rowIndex, 1, 1, followLastCol).getValues()[0];
            reportSs = getOrCreateExamReportSpreadsheet(followSheet, rowIndex, latestRowValues, detailReportData.exam_date);
            const completedSubjectCode = buildSubjectReportSheet(reportSs, detailReportData, latestRowValues, isTuChonMode) || subjectCode;

            try {
                const usageReportData = getExamUsageReportData(effectiveExamId, schoolId, testId);
                const usageSs = getOrCreateUsageReportSpreadsheet(followSheet, rowIndex, latestRowValues);
                buildUsageReportSubjectSheet(usageSs, usageReportData, isTuChonMode);
            } catch (usageErr) {
                Logger.log(`⚠️ Lỗi cập nhật báo cáo sử dụng (cột AM/AN) cho môn ${subjectCode}: ${usageErr.message}`);
            }

            const doneToken = (isTuChonMode && entry.sessionTag)
                ? `${normalizeSubjectCode(completedSubjectCode)} (${entry.sessionTag})`
                : normalizeSubjectCode(completedSubjectCode);
            appendSubjectCodeToColW(followSheet, rowIndex, doneToken);
            SpreadsheetApp.flush();
        }

        if (reportSs) {
            exportValueOnlyReportToDownloadFolder(followSheet, rowIndex, reportSs);
        }

        followSheet.getRange(rowIndex, colX1Based).setValue("Đã xuất update BC");
        SpreadsheetApp.flush();

        const updatedRowValues = followSheet.getRange(rowIndex, 1, 1, followLastCol).getValues()[0];
        const subjectsInColW = String(updatedRowValues[colWIndex] || '').trim();
        const colKSessions = parseColKSessions(
            String(updatedRowValues[COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI] || '').trim(),
            parseExamIdsFromCell(updatedRowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH])[0] || ''
        );

        let isAllDone = false;
        if (isTuChonMode && colKSessions.length > 0) {
            const doneSet = new Set(subjectsInColW.split(',').map(s => s.trim().toUpperCase()).filter(Boolean));
            isAllDone = colKSessions.every(s => doneSet.has(s.sessionKey.toUpperCase()));
        } else {
            const subjectsInColG = String(updatedRowValues[colGIndex] || '').trim();
            isAllDone = areSubjectListsMatched(subjectsInColG, subjectsInColW);
        }

        if (isAllDone) {
            followSheet.getRange(rowIndex, colAC1Based).setValue("Done");
            SpreadsheetApp.flush();
        }

        return {
            success: true,
            message: `Đã cập nhật xong báo cáo môn ${normalizeSubjectCode(subjectCode)} (Dòng ${rowIndex}).`
        };

    } catch (err) {
        followSheet.getRange(rowIndex, colX1Based).setValue("Lỗi xuất BC");
        SpreadsheetApp.flush();
        throw err;
    }
}

function testReportGenerationOnly() {
    const TEST_ROW_INDEX = 22;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const followSheet = ss.getSheetByName(FOLLOW_EXAMS_SHEET_NAME);

    const defaultExamId = parseExamIdsFromCell(followSheet.getRange(TEST_ROW_INDEX, COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH + 1).getValue())[0] || '';
    const colKVal = String(followSheet.getRange(TEST_ROW_INDEX, COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI + 1).getValue() || '').trim();

    if (!colKVal) {
        Logger.log("⚠️ Cột K đang trống. Hãy chạy Bước 1 trước để lấy dữ liệu cột K.");
        return;
    }

    const sessions = parseColKSessions(colKVal, defaultExamId);
    Logger.log(`📋 Tìm thấy ${sessions.length} ca thi ở cột K dòng ${TEST_ROW_INDEX}. Bắt đầu chạy lần lượt...`);

    const props = PropertiesService.getScriptProperties();

    for (let i = 0; i < sessions.length; i++) {
        const s = sessions[i];
        const fakeTrigId = `TEST_REPORT_${i}_${Date.now()}`;

        props.setProperty(
            EXAM_REPORT_PROP_PREFIX + fakeTrigId,
            JSON.stringify({
                followSheetName: followSheet.getName(),
                followRowIndex: TEST_ROW_INDEX,
                examId: s.examId || defaultExamId,
                subjectCode: s.subjectCode,
                testId: s.testId,
                sessionTag: s.sessionTag || ''
            })
        );

        Logger.log(`🚀 [${i + 1}/${sessions.length}] Đang chạy xuất báo cáo - Môn: ${s.sessionKey} (testId: ${s.testId}, examId: ${s.examId})`);
        try {
            executeScheduledExamReportTrigger({ triggerUid: fakeTrigId });
        } catch (err) {
            Logger.log(`❌ Lỗi khi xử lý môn ${s.sessionKey}: ${err.message}`);
        }
    }

    Logger.log(`🏁 Hoàn tất chạy test cho toàn bộ ${sessions.length} ca thi của dòng ${TEST_ROW_INDEX}.`);
}