function parseColKSessions(endTimesTextColK, defaultExamId = '') {
    if (!endTimesTextColK) return [];
    const lines = String(endTimesTextColK).split('\n').map(l => l.trim()).filter(Boolean);
    const sessions = [];

    for (const line of lines) {
        const parts = line.split(',').map(p => p.trim());
        const subjectCode = normalizeSubjectCode(parts[0]);
        const endTime = parts[1] || '';
        const testId = parts[2] || '';
        const examId = parts[3] || defaultExamId || '';
        const sessionTag = parts[4] || '';

        if (!subjectCode) continue;
        const sessionKey = sessionTag ? `${subjectCode} (${sessionTag})` : subjectCode;

        sessions.push({ subjectCode, endTime, testId, examId, sessionTag, sessionKey });
    }
    return sessions;
}

function clearExistingReportTriggersForRow(followSheetName, followRowIndex) {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const triggers = ScriptApp.getProjectTriggers();
    const activeTriggerIds = new Set(triggers.map(t => t.getUniqueId()));

    for (const key of Object.keys(allProps)) {
        if (key.startsWith(EXAM_REPORT_PROP_PREFIX)) {
            const trigId = key.slice(EXAM_REPORT_PROP_PREFIX.length);
            if (!activeTriggerIds.has(trigId)) props.deleteProperty(key);
        }
    }

    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() !== EXAM_REPORT_TRIGGER_HANDLER) return;
        const propKey = EXAM_REPORT_PROP_PREFIX + trigger.getUniqueId();
        const rawPayload = allProps[propKey];
        if (!rawPayload) return;

        try {
            const payload = JSON.parse(rawPayload);
            if (
                String(payload.followSheetName || '') === String(followSheetName) &&
                Number(payload.followRowIndex) === Number(followRowIndex)
            ) {
                ScriptApp.deleteTrigger(trigger);
                props.deleteProperty(propKey);
            }
        } catch (err) {}
    });
}

function deleteScheduledReportTrigger(triggerUid) {
    if (!triggerUid) return;
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(EXAM_REPORT_PROP_PREFIX + triggerUid);
    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getUniqueId() === triggerUid) ScriptApp.deleteTrigger(t);
    });
}

function scheduleMultiExamReportTriggersFromColK(followSheetName, followRowIndex, defaultExamId, endTimesTextColK) {
    clearExistingReportTriggersForRow(followSheetName, followRowIndex);
    if (!endTimesTextColK) return 0;

    const sessions = parseColKSessions(endTimesTextColK, defaultExamId);
    const props = PropertiesService.getScriptProperties();
    const nowMs = Date.now();
    const tz = "GMT+7";
    let createdCount = 0;

    for (const s of sessions) {
        if (!s.subjectCode || !s.endTime || !s.testId) continue;

        const endDate = parseStartTimeFromCellRange(s.endTime);
        if (!endDate) continue;

        const triggerTime = new Date(endDate.getTime() + 60 * 60 * 1000);
        if (triggerTime.getTime() <= nowMs) continue;

        const trigger = ScriptApp.newTrigger(EXAM_REPORT_TRIGGER_HANDLER)
            .timeBased()
            .at(triggerTime)
            .create();

        const payload = {
            followSheetName: followSheetName,
            followRowIndex: Number(followRowIndex),
            examId: String(s.examId || defaultExamId),
            subjectCode: s.subjectCode,
            testId: s.testId,
            sessionTag: s.sessionTag || '',
            endTime: s.endTime,
            scheduledAt: Utilities.formatDate(triggerTime, tz, "dd/MM/yyyy HH:mm:ss")
        };
        props.setProperty(EXAM_REPORT_PROP_PREFIX + trigger.getUniqueId(), JSON.stringify(payload));
        createdCount++;
    }
    return createdCount;
}

function rescheduleExamReportTriggerAfter15Mins(task) {
    const props = PropertiesService.getScriptProperties();
    const tz = "GMT+7";
    const nextRunTime = new Date(Date.now() + 15 * 60 * 1000);

    const newTrigger = ScriptApp.newTrigger(EXAM_REPORT_TRIGGER_HANDLER)
        .timeBased()
        .at(nextRunTime)
        .create();

    props.setProperty(
        EXAM_REPORT_PROP_PREFIX + newTrigger.getUniqueId(),
        JSON.stringify({
            ...task,
            scheduledAt: Utilities.formatDate(nextRunTime, tz, "dd/MM/yyyy HH:mm:ss")
        })
    );
}

/**
 * Callback Trigger sau giờ kết thúc thi 1 tiếng (+1h)
 */
function executeScheduledExamReportTrigger(e) {
    const triggerUid = e && e.triggerUid ? String(e.triggerUid) : '';
    const props = PropertiesService.getScriptProperties();
    if (!triggerUid) return;

    const rawPayload = props.getProperty(EXAM_REPORT_PROP_PREFIX + triggerUid);
    if (!rawPayload) {
        deleteScheduledReportTrigger(triggerUid);
        return;
    }

    const task = JSON.parse(rawPayload);
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const mainSs = SpreadsheetApp.getActiveSpreadsheet();
    const followSheet = mainSs.getSheetByName(task.followSheetName || FOLLOW_EXAMS_SHEET_NAME);
    if (!followSheet) throw new Error(`Không tìm thấy sheet "${task.followSheetName || FOLLOW_EXAMS_SHEET_NAME}".`);

    const followLastCol = Math.max(followSheet.getLastColumn(), COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1);
    const rowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];

    const examIdsInColP = parseExamIdsFromCell(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH]);
    const schoolId = String(rowValues[COL_FOLLOW_EXAMS.ID_TRUONG] || '').trim();
    const colKRaw = String(rowValues[COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI] || '').trim();
    const isTuChonMode = String(rowValues[COL_FOLLOW_EXAMS.LOAI_DE_TU_CHON] || '').trim().toLowerCase() === 'tự chọn';

    const colX1Based = (typeof COL_FOLLOW_EXAMS.TT_XUAT_BC !== 'undefined') ? COL_FOLLOW_EXAMS.TT_XUAT_BC + 1 : 24;
    const colAC1Based = (typeof COL_FOLLOW_EXAMS.TRANG_THAI_TONG !== 'undefined') ? COL_FOLLOW_EXAMS.TRANG_THAI_TONG + 1 : 29;
    const colGIndex = (typeof COL_FOLLOW_EXAMS.MON_THI !== 'undefined') ? COL_FOLLOW_EXAMS.MON_THI : 6;
    const colWIndex = (typeof COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO !== 'undefined') ? COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO : 22;

    let resolvedTestId = String(task.testId || '').trim();
    let resolvedExamId = String(task.examId || examIdsInColP[0] || '').trim();
    let resolvedSessionTag = String(task.sessionTag || '').trim();

    const colKSessions = parseColKSessions(colKRaw, examIdsInColP[0] || '');
    const matchedSession = colKSessions.find(s =>
        (resolvedTestId && s.testId === resolvedTestId) ||
        (s.subjectCode === normalizeSubjectCode(task.subjectCode) && s.sessionTag === resolvedSessionTag)
    );
    if (matchedSession) {
        if (matchedSession.testId) resolvedTestId = matchedSession.testId;
        if (matchedSession.examId) resolvedExamId = matchedSession.examId;
        resolvedSessionTag = matchedSession.sessionTag;
    }

    const statusUrl = `${baseUrl}/${encodeURIComponent(resolvedExamId)}/trang-thai?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(resolvedTestId)}`;
    const response = UrlFetchApp.fetch(statusUrl, {
        method: "get",
        headers: { "Accept": "*/*", "X-Api-Token": apiToken },
        muteHttpExceptions: true
    });

    const resCode = response.getResponseCode();
    const resText = response.getContentText();
    let statusJson = {};
    try {
        statusJson = JSON.parse(resText);
    } catch (parseErr) {
        throw new Error(`Phản hồi API báo cáo trạng thái không phải JSON hợp lệ (HTTP ${resCode}): ${resText}`);
    }

    const apiStatus = Number(statusJson.status !== undefined ? statusJson.status : resCode);
    deleteScheduledReportTrigger(triggerUid);

    if (apiStatus === 400 || apiStatus === 401 || apiStatus === 404) {
        Logger.log(`🛑 [Status ${apiStatus}] Môn ${task.subjectCode} (testId: ${resolvedTestId}) không tồn tại.`);
        return;
    }
    if (apiStatus === 409) {
        Logger.log(`⏳ [Status 409] Báo cáo môn ${task.subjectCode} (testId: ${resolvedTestId}) chưa sẵn sàng. Hẹn lại sau 15 phút.`);
        rescheduleExamReportTriggerAfter15Mins({
            ...task,
            examId: resolvedExamId,
            testId: resolvedTestId,
            sessionTag: resolvedSessionTag
        });
        return;
    }
    if (apiStatus !== 200) {
        throw new Error(`API báo cáo trạng thái trả về status không mong đợi (${apiStatus}): ${resText}`);
    }

    // --- STATUS === 200: Bắt đầu luồng xuất báo cáo ---
    try {
        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Sẵn sàng xuất BC");
        SpreadsheetApp.flush();

        // 1. Lấy dữ liệu chi tiết báo cáo và tạo/gộp sheet vào file lưu trữ (cột AO)
        const detailReportData = getExamDetailedReportData(resolvedExamId, schoolId, resolvedTestId);
        const latestRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];

        const reportSs = getOrCreateExamReportSpreadsheet(followSheet, task.followRowIndex, latestRowValues, detailReportData.exam_date);
        const completedSubjectCode = buildSubjectReportSheet(reportSs, detailReportData, latestRowValues, isTuChonMode) || task.subjectCode;

        // 2. Call tiếp API /su-dung để tạo/gộp sheet môn vào file cột AM (Url) và AN (ID)
        try {
            const usageReportData = getExamUsageReportData(resolvedExamId, schoolId, resolvedTestId);
            const usageSs = getOrCreateUsageReportSpreadsheet(followSheet, task.followRowIndex, latestRowValues);
            buildUsageReportSubjectSheet(usageSs, usageReportData, isTuChonMode);
        } catch (usageErr) {
            Logger.log(`⚠️ Lỗi tạo báo cáo sử dụng (cột AM/AN) cho môn ${task.subjectCode}: ${usageErr.message}`);
        }

        // 3. Ghi nối tiếp vào cột W
        const doneToken = (isTuChonMode && resolvedSessionTag)
            ? `${normalizeSubjectCode(completedSubjectCode)} (${resolvedSessionTag})`
            : normalizeSubjectCode(completedSubjectCode);
        appendSubjectCodeToColW(followSheet, task.followRowIndex, doneToken);
        SpreadsheetApp.flush();

        // 4. Copy values sang folder ID_FOLDER_REPORT_DOWNLOAD_MANAGER & cập nhật cột AP
        exportValueOnlyReportToDownloadFolder(followSheet, task.followRowIndex, reportSs);

        // 5. Cập nhật trạng thái cột X & kiểm tra hoàn tất để chốt cột AC = "Done"
        const updatedRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];
        const subjectsInColW = String(updatedRowValues[colWIndex] || '').trim();

        let isAllDone = false;
        if (isTuChonMode && colKSessions.length > 0) {
            const doneSet = new Set(subjectsInColW.split(',').map(s => s.trim().toUpperCase()).filter(Boolean));
            isAllDone = colKSessions.every(s => doneSet.has(s.sessionKey.toUpperCase()));
        } else {
            const subjectsInColG = String(updatedRowValues[colGIndex] || '').trim();
            isAllDone = areSubjectListsMatched(subjectsInColG, subjectsInColW);
        }

        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Đã xuất BC");
        if (isAllDone) {
            followSheet.getRange(task.followRowIndex, colAC1Based).setValue("Done");
        }
        SpreadsheetApp.flush();

    } catch (exportErr) {
        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Lỗi xuất BC");
        SpreadsheetApp.flush();
        throw exportErr;
    }
}

function getExamDetailedReportData(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const url = `${baseUrl}/${encodeURIComponent(examId)}?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
    const response = UrlFetchApp.fetch(url, {
        method: "get",
        headers: { "Accept": "*/*", "X-Api-Token": apiToken },
        muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    const text = response.getContentText();
    if (code < 200 || code >= 300) throw new Error(`Không thể lấy chi tiết báo cáo (${code}): ${text}`);
    return JSON.parse(text);
}

function getOrCreateExamReportSpreadsheet(followSheet, rowIndex, rowValues, apiExamDate) {
    const existingLink = String(rowValues[COL_FOLLOW_EXAMS.FILE_BAO_CAO_LUU_TRU] || '').trim();
    const existingId = extractSpreadsheetId(existingLink);
    if (existingId) return SpreadsheetApp.openById(existingId);

    const templateId = extractSpreadsheetId(rowValues[COL_FOLLOW_EXAMS.ID_FILE_TEMPLATE_BC]);
    if (!templateId) throw new Error(`Dòng ${rowIndex}: Cột AG (ID file template BC) đang trống hoặc không hợp lệ.`);

    const rawSchool = String(rowValues[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim();
    const cleanSchool = rawSchool.replace(/\s*\(\d+\)\s*$/, '').trim() || "Trường";
    const rawKhoi = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').replace(/\D/g, '');
    const khoiFormatted = rawKhoi ? rawKhoi.padStart(2, '0') : "00";
    const dateFormatted = resolveReportFileDateStr(rowValues[COL_FOLLOW_EXAMS.NGAY_THI], apiExamDate);
    const newFileName = `Onluyen-BC Thi_${cleanSchool}_Khối ${khoiFormatted}_${dateFormatted} (lưu trữ)`;

    const folderId = typeof ID_FOLDER_BAO_CAO_LUU_TRU !== 'undefined'
        ? ID_FOLDER_BAO_CAO_LUU_TRU
        : '13DIFHPb129X8lvmQXFEo7Ndidx5JfgPM';

    const targetFolder = DriveApp.getFolderById(folderId);
    const copiedFile = DriveApp.getFileById(templateId).makeCopy(newFileName, targetFolder);
    copiedFile.moveTo(targetFolder);
    try { copiedFile.addEditor("zalo-bot@zalo-bot-504707.iam.gserviceaccount.com"); } catch (e) {}

    const fileUrl = copiedFile.getUrl();
    followSheet.getRange(rowIndex, COL_FOLLOW_EXAMS.FILE_BAO_CAO_LUU_TRU + 1).setValue(fileUrl);
    SpreadsheetApp.flush();

    return SpreadsheetApp.openById(copiedFile.getId());
}

/**
 * Tạo hoặc gộp sheet "Bài thi <Tên môn>" trong file cột AO:
 * - Khi isTuChonMode === true:
 *   + Cột F = "Tự chọn" ("Tự chọn 1", "Tự chọn 2", hoặc "Bắt buộc" nếu elective == null)
 *   + Điểm nằm ở cột L (col 12), chi tiết câu hỏi từ cột M (col 13)
 *   + Gộp TC1 & TC2 cùng môn, chỉ giữ bản ghi có Điểm cao hơn nếu trùng user_name
 */
function buildSubjectReportSheet(reportSs, reportData, rowValues, isTuChonMode = false) {
    const tests = Array.isArray(reportData.tests) ? reportData.tests : [];
    if (tests.length === 0) throw new Error("Response chi tiết báo cáo không có dữ liệu mảng tests.");

    const testObj = tests[0];
    const subjectName = String(testObj.subject_name || testObj.subject_code || 'Môn thi').trim();
    const targetSheetName = `Bài thi ${subjectName}`;

    const electiveRaw = reportData.exam_info && reportData.exam_info.elective;
    const electiveLabel = (electiveRaw !== null && electiveRaw !== undefined && String(electiveRaw).trim() !== '')
        ? String(electiveRaw).trim()
        : 'Bắt buộc';

    const tempSheet = reportSs.getSheetById(Number(REPORT_TEMP_SHEET_ID)) || reportSs.getSheetByName("Bài thi Temp");
    if (!tempSheet) throw new Error('Không tìm thấy sheet mẫu "Bài thi Temp" trong file template BC.');

    let sheet = reportSs.getSheetByName(targetSheetName);
    const isNewSheet = !sheet;

    if (!isNewSheet && !isTuChonMode) {
        reportSs.deleteSheet(sheet);
        sheet = null;
    }

    if (!sheet) {
        sheet = tempSheet.copyTo(reportSs);
        sheet.setName(targetSheetName);
        reportSs.setActiveSheet(sheet);
        reportSs.moveActiveSheet(reportSs.getNumSheets());
    }

    const columnsMeta = Array.isArray(testObj.columns) ? testObj.columns : [];
    const incomingStudents = Array.isArray(testObj.students) ? testObj.students : [];
    const numQuestions = columnsMeta.length;

    const fixedColsBeforeQ = isTuChonMode ? 11 : 10; // B..L (11 cột) cho Tự chọn; B..K (10 cột) cho Thường
    const startQCol = isTuChonMode ? 13 : 12;        // M (13) cho Tự chọn; L (12) cho Thường
    const scoreCol1Based = isTuChonMode ? 12 : 11;   // L (12) cho Tự chọn; K (11) cho Thường
    const scoreColLetter = columnIndexToLetter(scoreCol1Based);

    const titleCell = sheet.getRange("B2");
    titleCell.clearContent();
    titleCell.setValue(targetSheetName);

    const mergedStudentsMap = new Map();
    const orderedUserKeys = [];

    if (isTuChonMode && !isNewSheet) {
        const existingLastRow = sheet.getLastRow();
        if (existingLastRow >= 6) {
            const existingVals = sheet.getRange(6, 2, existingLastRow - 5, fixedColsBeforeQ + numQuestions).getValues();
            for (const r of existingVals) {
                const uName = String(r[1] || '').trim();
                if (!uName) continue;
                const uKey = uName.toLowerCase();
                if (!mergedStudentsMap.has(uKey)) orderedUserKeys.push(uKey);
                mergedStudentsMap.set(uKey, {
                    user_name: uName,
                    display_name: r[2] || '',
                    elective_label: r[4] || electiveLabel,
                    question_count: Number(r[5] || 0),
                    correct_count: Number(r[6] || 0),
                    incorrect_count: Number(r[7] || 0),
                    skip_count: Number(r[8] || 0),
                    duration_text: r[9] || '',
                    score: Number(r[10] || 0),
                    answers: r.slice(11, 11 + numQuestions)
                });
            }
        }
    }

    for (const st of incomingStudents) {
        const uName = String(st.user_name || '').trim();
        if (!uName) continue;
        const uKey = uName.toLowerCase();
        const newScore = Number(st.score !== undefined ? st.score : 0);

        const candidate = {
            user_name: uName,
            display_name: st.display_name || st.class_id || "",
            elective_label: electiveLabel,
            question_count: Number(st.question_count || 0),
            correct_count: Number(st.correct_count || 0),
            incorrect_count: Number(st.incorrect_count || 0),
            skip_count: Number(st.skip_count || 0),
            duration_text: formatDurationVietnamese(st.duration_seconds),
            score: newScore,
            answers: Array.isArray(st.answers) ? st.answers : []
        };

        if (!mergedStudentsMap.has(uKey)) {
            orderedUserKeys.push(uKey);
            mergedStudentsMap.set(uKey, candidate);
        } else if (newScore > mergedStudentsMap.get(uKey).score) {
            mergedStudentsMap.set(uKey, candidate);
        }
    }

    const finalStudents = orderedUserKeys.map(k => mergedStudentsMap.get(k));
    const numStudents = finalStudents.length;

    sheet.getRange("I2").setValue(numStudents);
    if (numStudents > 0) {
        sheet.getRange("I3").setFormula(`=AVERAGE(${scoreColLetter}6:${scoreColLetter}${5 + numStudents})`);
    } else {
        sheet.getRange("I3").setValue(0);
    }

    if (numQuestions > 0) {
        const requiredMaxCol = startQCol + numQuestions - 1;
        const currentMaxCol = sheet.getMaxColumns();
        if (currentMaxCol < requiredMaxCol) {
            sheet.insertColumnsAfter(currentMaxCol, requiredMaxCol - currentMaxCol);
        }

        sheet.getRange(5, startQCol, 1, numQuestions).breakApart();
        sheet.getRange(3, startQCol).setValue("Tỉ lệ đúng từng câu")
            .setFontColor("#D9534F")
            .setFontWeight("bold");

        const row5Labels = [];
        const mergeGroups = [];
        let idx = 0;

        while (idx < numQuestions) {
            const colItem = columnsMeta[idx];
            const qId = colItem.question_id;
            let endIdx = idx;

            if (qId && colItem.sub_index !== null && colItem.sub_index !== undefined) {
                while (
                    endIdx + 1 < numQuestions &&
                    columnsMeta[endIdx + 1].question_id === qId &&
                    columnsMeta[endIdx + 1].sub_index !== null &&
                    columnsMeta[endIdx + 1].sub_index !== undefined
                ) {
                    endIdx++;
                }
            }

            if (endIdx > idx) {
                const baseLabel = String(colItem.label || '').replace(/[a-zA-Z]+$/, '').trim();
                row5Labels.push(baseLabel);
                for (let k = idx + 1; k <= endIdx; k++) row5Labels.push("");
                mergeGroups.push({ startCol: startQCol + idx, numCols: endIdx - idx + 1 });
            } else {
                row5Labels.push(String(colItem.label || '').trim());
            }
            idx = endIdx + 1;
        }

        const row5Range = sheet.getRange(5, startQCol, 1, numQuestions);
        row5Range.setValues([row5Labels])
            .setBackground("#9FC5E8")
            .setFontWeight("bold")
            .setHorizontalAlignment("center")
            .setVerticalAlignment("middle")
            .setBorder(true, true, true, true, true, true);

        for (const grp of mergeGroups) {
            sheet.getRange(5, grp.startCol, 1, grp.numCols).merge();
        }

        const row4Formulas = [];
        for (let c = 0; c < numQuestions; c++) {
            const colLetter = columnIndexToLetter(startQCol + c);
            row4Formulas.push(numStudents > 0 ? `=COUNTIF(${colLetter}6:${colLetter}${5 + numStudents};"Đ")/${numStudents}` : "0");
        }

        const row4Range = sheet.getRange(4, startQCol, 1, numQuestions);
        if (numStudents > 0) row4Range.setFormulas([row4Formulas]);
        else row4Range.setValues([row4Formulas]);

        row4Range.setNumberFormat("0%")
            .setFontWeight("bold")
            .setHorizontalAlignment("center")
            .setVerticalAlignment("middle")
            .setBorder(true, true, true, true, true, true);
    }

    const oldLastRow = sheet.getLastRow();
    const totalCols = fixedColsBeforeQ + numQuestions;
    if (oldLastRow >= 6) {
        sheet.getRange(6, 2, oldLastRow - 5, totalCols).clearContent().clearFormat();
    }

    if (numStudents > 0) {
        const tableRows = [];
        const answerBgColors = [];

        for (let sIdx = 0; sIdx < numStudents; sIdx++) {
            const st = finalStudents[sIdx];
            const rowArr = isTuChonMode
                ? [
                    sIdx + 1,
                    st.user_name,
                    st.display_name,
                    "",
                    st.elective_label,
                    st.question_count,
                    st.correct_count,
                    st.incorrect_count,
                    st.skip_count,
                    st.duration_text,
                    st.score
                ]
                : [
                    sIdx + 1,
                    st.user_name,
                    st.display_name,
                    "",
                    st.question_count,
                    st.correct_count,
                    st.incorrect_count,
                    st.skip_count,
                    st.duration_text,
                    st.score
                ];

            const ansArr = Array.isArray(st.answers) ? st.answers : [];
            const rowColors = [];

            for (let qIdx = 0; qIdx < numQuestions; qIdx++) {
                const ansVal = String(ansArr[qIdx] !== undefined && ansArr[qIdx] !== null ? ansArr[qIdx] : '').trim();
                rowArr.push(ansVal);

                if (ansVal === "Đ") rowColors.push("#34A853");
                else if (ansVal === "S") rowColors.push("#EA4335");
                else if (ansVal === "B") rowColors.push("#FBBC04");
                else rowColors.push("#FFFFFF");
            }

            tableRows.push(rowArr);
            answerBgColors.push(rowColors);
        }

        const dataRange = sheet.getRange(6, 2, numStudents, totalCols);
        dataRange.setValues(tableRows)
            .setVerticalAlignment("middle")
            .setBorder(true, true, true, true, true, true);

        sheet.getRange(6, 2, numStudents, 1).setHorizontalAlignment("center");
        if (isTuChonMode) {
            sheet.getRange(6, 6, numStudents, 5).setHorizontalAlignment("center");
            sheet.getRange(6, 11, numStudents, 1).setHorizontalAlignment("right");
            sheet.getRange(6, 12, numStudents, 1).setNumberFormat("0.00").setHorizontalAlignment("right");
        } else {
            sheet.getRange(6, 5, numStudents, 5).setHorizontalAlignment("center");
            sheet.getRange(6, 10, numStudents, 1).setHorizontalAlignment("right");
            sheet.getRange(6, 11, numStudents, 1).setNumberFormat("0.00").setHorizontalAlignment("right");
        }

        if (numQuestions > 0) {
            sheet.getRange(6, startQCol, numStudents, numQuestions)
                .setBackgrounds(answerBgColors)
                .setHorizontalAlignment("center")
                .setFontWeight("bold");
        }
    }

    if (rowValues) {
        syncReportSummarySheetsFromTemplate(reportSs, rowValues, isTuChonMode);
    }

    SpreadsheetApp.flush();
    return testObj.subject_code || "";
}

function populateStudentListFromAccountFile(reportSs, rowValues) {
    const stdSheet = reportSs.getSheetById(Number(REPORT_STD_LIST_SHEET_ID)) || reportSs.getSheetByName("Danh sách HS");
    if (!stdSheet) return;

    const colAKIdx = (typeof COL_FOLLOW_EXAMS.URL_FILE_TK !== 'undefined') ? COL_FOLLOW_EXAMS.URL_FILE_TK : 36;
    const colAJIdx = (typeof COL_FOLLOW_EXAMS.ID_FILE_TK !== 'undefined') ? COL_FOLLOW_EXAMS.ID_FILE_TK : 35;
    const tkRaw = String(rowValues[colAKIdx] || rowValues[colAJIdx] || '').trim();

    const accFileId = extractSpreadsheetId(tkRaw);
    if (!accFileId) return;

    const accSs = SpreadsheetApp.openById(accFileId);
    const accSheet = accSs.getSheetByName(ACC_SHEET_NAME) || accSs.getSheets()[0];
    if (!accSheet) return;

    const accLastRow = accSheet.getLastRow();
    if (accLastRow < 7) return;

    const accData = accSheet.getRange(7, 1, accLastRow - 6, 7).getValues();
    let khoiStr = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').replace(/khối/i, '').trim();
    if (khoiStr.startsWith('0') && khoiStr.length > 1) khoiStr = khoiStr.replace(/^0+/, '');

    let filteredAccData = accData;
    if (khoiStr) {
        const targetClassName = 'Lớp ' + khoiStr;
        const matched = accData.filter(r => String(r[4] || '').trim().toLowerCase() === targetClassName.toLowerCase());
        if (matched.length > 0) filteredAccData = matched;
    }

    const oldLastRow = stdSheet.getLastRow();
    if (oldLastRow >= 3) stdSheet.getRange(3, 1, oldLastRow - 2, 7).clearContent();
    if (filteredAccData.length > 0) stdSheet.getRange(3, 1, filteredAccData.length, 7).setValues(filteredAccData);
}

function syncReportSummarySheetsFromTemplate(reportSs, rowValues, isTuChonMode = false) {
    populateStudentListFromAccountFile(reportSs, rowValues);

    const stdSheet = reportSs.getSheetById(Number(REPORT_STD_LIST_SHEET_ID)) || reportSs.getSheetByName("Danh sách HS");
    const summarySheet = reportSs.getSheetById(Number(REPORT_SUMMARY_SHEET_ID)) || reportSs.getSheetByName("Thống kê");
    const distSheet = reportSs.getSheetById(Number(PD_GID)) || reportSs.getSheetByName("Phổ điểm các môn");

    const excludedNames = new Set(["Thống kê", "Danh sách HS", "Phổ điểm các môn", "Bài thi Temp"]);
    const subjectSheets = reportSs.getSheets().filter(sh => !excludedNames.has(sh.getName()));
    if (subjectSheets.length === 0) return;

    const scoreColLetter = isTuChonMode ? 'L' : 'K';

    if (summarySheet) {
        const schoolName = String(rowValues[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim();
        const khoiRaw = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').trim();
        const classBlock = khoiRaw ? (khoiRaw.toLowerCase().startsWith('khối') ? khoiRaw : `Khối ${khoiRaw}`) : '';
        summarySheet.getRange('A1').setValue(`THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`.replace(/\s+/g, ' ').trim());
        summarySheet.getRange('A4:B20').clearContent();
    }

    if (distSheet && subjectSheets.length > 2) {
        for (let i = 2; i < subjectSheets.length; i++) {
            const targetRow = 3 + 33 * i;
            if (!String(distSheet.getRange(targetRow, 1).getValue() || '').trim()) {
                const needRows = targetRow + 33;
                if (distSheet.getMaxRows() < needRows) {
                    distSheet.insertRowsAfter(distSheet.getMaxRows(), needRows - distSheet.getMaxRows());
                }
                distSheet.getRange(36, 1, 33, 24).copyTo(distSheet.getRange(targetRow, 1));
            }
        }
    }

    if (summarySheet && subjectSheets.length > 2) {
        for (let i = 2; i < subjectSheets.length; i++) {
            const targetCol = 9 + i * 3;
            if (!String(summarySheet.getRange(3, targetCol).getValue() || '').trim()) {
                if (summarySheet.getMaxColumns() < targetCol + 2) {
                    summarySheet.insertColumnsAfter(summarySheet.getMaxColumns(), (targetCol + 2) - summarySheet.getMaxColumns());
                }
                summarySheet.getRange(2, 12, summarySheet.getMaxRows() - 1, 3)
                    .copyTo(summarySheet.getRange(2, targetCol));
            }
        }
    }

    subjectSheets.forEach((sh, index) => {
        const newSheetName = sh.getName();
        const subjectName = newSheetName.replace(/^Bài thi\s+/i, '').trim();
        const gid = sh.getSheetId();
        const targetRow = 3 + 33 * index;

        if (distSheet) {
            distSheet.getRange(targetRow, 2).setValue(newSheetName);
        }

        if (summarySheet) {
            const summaryRow = 4 + index;
            const participantCol = 9 + index * 3;
            const averageScoreCol = 11 + index * 3;

            summarySheet.getRange(summaryRow, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
            summarySheet.getRange(summaryRow, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
            summarySheet.getRange(2, participantCol).setValue(newSheetName);
            summarySheet.getRange(5, participantCol).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
            summarySheet.getRange(4, averageScoreCol).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$${scoreColLetter}:$${scoreColLetter});2);"")`);

            const oldFormula = summarySheet.getRange(5, averageScoreCol).getFormula();
            if (oldFormula) {
                summarySheet.getRange(5, averageScoreCol).setFormula(oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`));
            }
        }

        if (stdSheet) {
            const examStdListCol = 9 + index;
            if (stdSheet.getMaxColumns() < examStdListCol) {
                stdSheet.insertColumnsAfter(stdSheet.getMaxColumns(), examStdListCol - stdSheet.getMaxColumns());
            }
            stdSheet.getRange(2, examStdListCol).setFormula(
                `={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!${scoreColLetter}:${scoreColLetter};"")) }`
            );
        }
    });
}

function appendSubjectCodeToColW(followSheet, rowIndex, subjectCode) {
    const cleanCode = String(subjectCode || '').trim().toUpperCase();
    if (!cleanCode) return;

    const cell = followSheet.getRange(rowIndex, COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO + 1);
    const currentVal = String(cell.getValue() || '').trim();
    if (!currentVal) {
        cell.setValue(cleanCode);
        return;
    }

    const existingList = currentVal.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
    if (!existingList.includes(cleanCode)) {
        existingList.push(cleanCode);
        cell.setValue(existingList.join(', '));
    }
}

function exportValueOnlyReportToDownloadFolder(followSheet, rowIndex, archiveSs) {
    const folderId = String(ID_FOLDER_REPORT_DOWNLOAD_MANAGER || '').trim();
    if (!folderId) throw new Error("Chưa cấu hình ID_FOLDER_REPORT_DOWNLOAD_MANAGER trong env.gs.");

    const colAP1Based = COL_FOLLOW_EXAMS.FILE_BAO_CAO_THI + 1;
    const colAPCell = followSheet.getRange(rowIndex, colAP1Based);
    const oldLinkOrId = String(colAPCell.getValue() || '').trim();

    if (oldLinkOrId) {
        colAPCell.clearContent();
        SpreadsheetApp.flush();
        const oldFileId = extractSpreadsheetId(oldLinkOrId);
        if (oldFileId) {
            try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) {}
        }
    }

    const archiveFile = DriveApp.getFileById(archiveSs.getId());
    const targetFolder = DriveApp.getFolderById(folderId);
    const downloadFileName = archiveSs.getName().replace(/\s*\(lưu trữ\)\s*$/i, '').trim();

    const copiedFile = archiveFile.makeCopy(downloadFileName, targetFolder);
    copiedFile.moveTo(targetFolder);
    try { copiedFile.addEditor("zalo-bot@zalo-bot-504707.iam.gserviceaccount.com"); } catch (e) {}

    const valueOnlySs = SpreadsheetApp.openById(copiedFile.getId());
    const excludedNames = new Set(["Thống kê", "Danh sách HS", "Phổ điểm các môn", "Bài thi Temp"]);
    const subjectCount = valueOnlySs.getSheets().filter(sh => !excludedNames.has(sh.getName())).length;

    if (subjectCount > 0) {
        const stdSheet = valueOnlySs.getSheetById(Number(REPORT_STD_LIST_SHEET_ID)) || valueOnlySs.getSheetByName("Danh sách HS");
        if (stdSheet) {
            const lastUsedStdCol = 8 + subjectCount;
            if (stdSheet.getMaxColumns() > lastUsedStdCol) {
                stdSheet.deleteColumns(lastUsedStdCol + 1, stdSheet.getMaxColumns() - lastUsedStdCol);
            }
        }

        const summarySheet = valueOnlySs.getSheetById(Number(REPORT_SUMMARY_SHEET_ID)) || valueOnlySs.getSheetByName("Thống kê");
        if (summarySheet) {
            const lastUsedSumCol = 11 + (subjectCount - 1) * 3;
            if (summarySheet.getMaxColumns() > lastUsedSumCol) {
                summarySheet.deleteColumns(lastUsedSumCol + 1, summarySheet.getMaxColumns() - lastUsedSumCol);
            }
        }

        const distSheet = valueOnlySs.getSheetById(Number(PD_GID)) || valueOnlySs.getSheetByName("Phổ điểm các môn");
        if (distSheet) {
            const lastUsedDistRow = (3 + 33 * (subjectCount - 1)) + 32;
            if (distSheet.getMaxRows() > lastUsedDistRow) {
                distSheet.deleteRows(lastUsedDistRow + 1, distSheet.getMaxRows() - lastUsedDistRow);
            }
        }
    }

    SpreadsheetApp.flush();

    for (const sh of valueOnlySs.getSheets()) {
        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();
        if (lastRow > 0 && lastCol > 0) {
            const fullRange = sh.getRange(1, 1, lastRow, lastCol);
            fullRange.copyTo(fullRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
        }
    }

    const tempSheet = valueOnlySs.getSheetById(Number(REPORT_TEMP_SHEET_ID)) || valueOnlySs.getSheetByName("Bài thi Temp");
    if (tempSheet && valueOnlySs.getSheets().length > 1) {
        valueOnlySs.deleteSheet(tempSheet);
    }

    SpreadsheetApp.flush();

    const newFileUrl = copiedFile.getUrl();
    colAPCell.setValue(newFileUrl);
    SpreadsheetApp.flush();
    return newFileUrl;
}