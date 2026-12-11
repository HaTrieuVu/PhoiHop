function getExamConfigData(examId) {
    if (!examId) throw new Error("Thiếu ID kỳ thi");
    const baseUrl = typeof WEBHOOK_GET_DATA_CAU_HINH !== 'undefined' ? WEBHOOK_GET_DATA_CAU_HINH : '';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';
    if (!baseUrl || !apiToken) throw new Error("Chưa cấu hình WEBHOOK_GET_DATA_CAU_HINH hoặc API_TOKEN_CAU_HINH trong env.gs");

    const url = `${baseUrl.replace(/\/+$/, '')}/${encodeURIComponent(examId)}`;
    const response = UrlFetchApp.fetch(url, {
        method: "get",
        headers: { "Accept": "*/*", "X-Api-Token": apiToken },
        muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    if (code < 200 || code >= 300) {
        throw new Error(`Không thể lấy dữ liệu cấu hình kỳ thi (${code}): ${response.getContentText()}`);
    }
    return JSON.parse(response.getContentText());
}

/**
 * Hàm điều phối chính khi dòng được chuyển sang trạng thái "Chờ gửi" ở cột AD
 */
function processFollowExamConfigRow(sheet, rowIndex) {
    const ss = sheet.getParent();
    const lastCol = Math.max(sheet.getLastColumn(), COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1);
    const rowData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    const truong = String(rowData[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim();
    const khoi = String(rowData[COL_FOLLOW_EXAMS.KHOI] || '').trim();
    const rawExamIds = String(rowData[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
    const linkFileId = String(rowData[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();
    const nhomBcKd = String(rowData[COL_FOLLOW_EXAMS.NHOM_KD] || '').trim();
    const oldConfigMessage = String(rowData[COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU] || '').trim();

    const nguonDeColM = String(rowData[COL_FOLLOW_EXAMS.LOAI] || '').trim();
    const loaiDeColV = String(rowData[COL_FOLLOW_EXAMS.LOAI_DE_TU_CHON] || '').trim();

    const isTuChonMode = loaiDeColV.toLowerCase() === 'tự chọn';
    const isTruongSource = nguonDeColM.toLowerCase() === 'trường';
    const shouldSkipOrderTrigger = isTuChonMode && isTruongSource;

    try {
        const examIds = parseExamIdsFromCell(rawExamIds);
        if (examIds.length === 0) {
            const msgMissing = `Dòng ${rowIndex}: Cột P (ID kỳ thi cấu hình) đang trống. Vui lòng nhập ID kỳ thi trước khi chọn "Chờ gửi"!`;
            ss.toast(msgMissing, "Thiếu thông tin", 8);
            try { SpreadsheetApp.getUi().alert(msgMissing); } catch (uiErr) {}
            throw new Error(msgMissing);
        }

        ss.toast(`Đang lấy dữ liệu cấu hình cho ${examIds.length} kỳ thi...`, "Đang xử lý", 5);

        const examConfigList = examIds.map(id => {
            const data = getExamConfigData(id);
            const resolvedId = String(data.examId || id).trim();
            const resolvedName = String(data.examName || '').trim() || "Thi";
            const sessionTag = isTuChonMode ? detectExamSessionTag(resolvedName) : '';
            return {
                examId: resolvedId,
                examName: resolvedName,
                sessionTag: sessionTag,
                data: data
            };
        });

        // 1. Cập nhật cột K và tạo trigger báo cáo (+1h)
        const endTimesTextColK = formatMultiExamEndTimesForColK(examConfigList);
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI + 1).setValue(endTimesTextColK);
        SpreadsheetApp.flush();

        const reportTriggerCount = scheduleMultiExamReportTriggersFromColK(
            sheet.getName(),
            rowIndex,
            examIds[0],
            endTimesTextColK
        );

        // 2. Ghi thời gian thi (dòng 1) & ID bài thi (dòng 2) vào file ID ở cột Q
        writeMultiExamConfigToTargetFile(linkFileId, examConfigList, khoi);

        // 3. Xóa trigger thứ tự cũ; chỉ tạo trigger mới (-5 phút) nếu KHÔNG phải (Tự chọn + Trường)
        let orderTriggerCount = 0;
        if (shouldSkipOrderTrigger) {
            clearExistingOrderTriggersForRow(sheet.getName(), rowIndex);
            Logger.log(`ℹ️ Dòng ${rowIndex}: Cột V = "Tự chọn" & Cột M = "Trường" -> Bỏ qua tạo trigger /api/v2/thu-tu.`);
        } else {
            orderTriggerCount = scheduleMultiExamOrderTriggers(
                sheet.getName(),
                rowIndex,
                linkFileId,
                examConfigList,
                khoi
            );
        }

        // 4. Định dạng message Teams, so sánh diff & gửi
        const rawNewMessage = isTuChonMode
            ? formatTuChonExamConfigMessage(examConfigList, truong, khoi)
            : examConfigList
                .map(item => formatExamConfigMessage(item.data, item.examName, truong, khoi))
                .join('\n\n────────────────────\n\n');

        const messageToSend = highlightDiffConfigMessage(oldConfigMessage, rawNewMessage);
        sendTeamMessage(messageToSend, "", nhomBcKd);

        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1).setValue(rawNewMessage);
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1).setValue("Đã gửi");
        SpreadsheetApp.flush();

        const triggerNote = shouldSkipOrderTrigger
            ? `bỏ qua trigger thứ tự (đề Trường), tạo ${reportTriggerCount} trigger báo cáo`
            : `tạo ${orderTriggerCount} trigger thứ tự & ${reportTriggerCount} trigger báo cáo`;
        ss.toast(`Dòng ${rowIndex}: Đã xử lý ${examIds.length} kỳ thi, ${triggerNote}!`, "Hoàn tất", 6);
        return true;

    } catch (e) {
        const errMsg = e.message || String(e);
        Logger.log(`❌ Lỗi xử lý dòng ${rowIndex}: ${errMsg}`);
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1).setValue("Gửi lỗi");
        SpreadsheetApp.flush();
        ss.toast(`Dòng ${rowIndex}: ${errMsg}`, "Gửi lỗi", 8);
        return false;
    }
}

/**
 * Ghi cấu hình từ 1 hoặc nhiều kỳ thi vào file ID ở cột Q:
 * - Dòng 1 (cột thứ 3 của khối: C1, G1...): startTime_1 - endTime_1, startTime_2 - endTime_2
 * - Dòng 2 (ô gộp thứ 2 của khối: B2:C2, F2:G2...): testId_1, testId_2
 */
function writeMultiExamConfigToTargetFile(fileLinkOrId, examConfigList, khoiHint = "") {
    const fileId = extractSpreadsheetId(fileLinkOrId);
    if (!fileId) throw new Error("Cột Q (Link ID) trống hoặc không đúng định dạng link Google Sheet.");

    const subjectEntriesMap = {};
    const tz = "GMT+7";

    for (const cfg of examConfigList) {
        const examDates = Array.isArray(cfg.data.examDates) ? cfg.data.examDates : [];
        for (const dateItem of examDates) {
            const tests = Array.isArray(dateItem.tests) ? dateItem.tests : [];
            for (const test of tests) {
                const targetSubCode = resolveTargetSubjectCode(test);
                if (!targetSubCode) continue;

                let timeRangeStr = "";
                if (test.startTime && test.endTime) {
                    const sStr = Utilities.formatDate(new Date(test.startTime), tz, "dd/MM/yyyy HH:mm:ss");
                    const eStr = Utilities.formatDate(new Date(test.endTime), tz, "dd/MM/yyyy HH:mm:ss");
                    timeRangeStr = `${sStr} - ${eStr}`;
                }

                if (!subjectEntriesMap[targetSubCode]) subjectEntriesMap[targetSubCode] = [];
                subjectEntriesMap[targetSubCode].push({
                    timeRange: timeRangeStr,
                    testId: String(test.testId || '').trim()
                });
            }
        }
    }

    if (Object.keys(subjectEntriesMap).length === 0) {
        throw new Error("Dữ liệu cấu hình từ API không có danh sách môn thi nào.");
    }

    const targetSs = SpreadsheetApp.openById(fileId);
    const targetSheets = getTargetSheetsByKhoi(targetSs, khoiHint);
    let updatedCount = 0;

    for (const sheet of targetSheets) {
        const lastCol = sheet.getLastColumn();
        if (lastCol < 3) continue;

        const row1Values = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

        // Làm sạch khung giờ cũ (dòng 1) & testId cũ (dòng 2)
        for (let colIdx = 0; colIdx < row1Values.length; colIdx++) {
            const cellVal = String(row1Values[colIdx] || '').trim();
            if (!cellVal) continue;
            const idCol = colIdx + 2;
            const timeCol = colIdx + 3;
            if (timeCol <= lastCol) {
                sheet.getRange(1, timeCol).clearContent();
                sheet.getRange(2, idCol).clearContent();
            }
        }

        // Ghi nối giá trị mới
        for (let colIdx = 0; colIdx < row1Values.length; colIdx++) {
            const cellVal = String(row1Values[colIdx] || '').trim();
            if (!cellVal) continue;

            const normCellSub = normalizeSubjectCode(cellVal);
            const entries = subjectEntriesMap[normCellSub];
            if (entries && entries.length > 0) {
                const idCol = colIdx + 2;
                const timeCol = colIdx + 3;
                if (timeCol <= lastCol) {
                    const joinedTimeRanges = entries.map(e => e.timeRange).filter(Boolean).join(', ');
                    const joinedTestIds = entries.map(e => e.testId).filter(Boolean).join(', ');
                    sheet.getRange(1, timeCol).setValue(joinedTimeRanges);
                    sheet.getRange(2, idCol).setValue(joinedTestIds);
                    updatedCount++;
                }
            }
        }
    }

    SpreadsheetApp.flush();
    if (updatedCount === 0) throw new Error("Không tìm thấy mã môn nào khớp trong file ID ở cột Q.");
    return updatedCount;
}

function formatMultiExamEndTimesForColK(examConfigList) {
    const tz = "GMT+7";
    const items = [];

    for (const cfg of examConfigList) {
        const examDates = Array.isArray(cfg.data.examDates) ? cfg.data.examDates : [];
        for (const dateItem of examDates) {
            const tests = Array.isArray(dateItem.tests) ? dateItem.tests : [];
            for (const test of tests) {
                const subjectCode = resolveTargetSubjectCode(test);
                const testId = String(test.testId || '').trim();
                if (!subjectCode || !test.endTime) continue;

                const endDate = new Date(test.endTime);
                if (isNaN(endDate.getTime())) continue;

                items.push({
                    subjectCode: subjectCode,
                    endTimestamp: endDate.getTime(),
                    endTimeStr: Utilities.formatDate(endDate, tz, "dd/MM/yyyy HH:mm:ss"),
                    testId: testId,
                    examId: cfg.examId,
                    sessionTag: cfg.sessionTag || ''
                });
            }
        }
    }

    items.sort((a, b) => a.endTimestamp - b.endTimestamp);
    return items
        .map(item => [item.subjectCode, item.endTimeStr, item.testId, item.examId, item.sessionTag]
            .filter((v, idx) => idx < 4 || v !== '')
            .join(', '))
        .join('\n');
}

function clearExistingOrderTriggersForRow(followSheetName, followRowIndex) {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const triggers = ScriptApp.getProjectTriggers();
    const activeTriggerIds = new Set(triggers.map(t => t.getUniqueId()));

    for (const key of Object.keys(allProps)) {
        if (key.startsWith(EXAM_ORDER_PROP_PREFIX)) {
            const trigId = key.slice(EXAM_ORDER_PROP_PREFIX.length);
            if (!activeTriggerIds.has(trigId)) props.deleteProperty(key);
        }
    }

    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() !== EXAM_ORDER_TRIGGER_HANDLER) return;
        const propKey = EXAM_ORDER_PROP_PREFIX + trigger.getUniqueId();
        const rawPayload = allProps[propKey];
        if (!rawPayload) {
            ScriptApp.deleteTrigger(trigger);
            return;
        }
        try {
            const payload = JSON.parse(rawPayload);
            if (
                String(payload.followSheetName || '') === String(followSheetName) &&
                Number(payload.followRowIndex) === Number(followRowIndex)
            ) {
                ScriptApp.deleteTrigger(trigger);
                props.deleteProperty(propKey);
            }
        } catch (err) {
            ScriptApp.deleteTrigger(trigger);
            props.deleteProperty(propKey);
        }
    });
}

function deleteScheduledOrderTrigger(triggerUid) {
    if (!triggerUid) return;
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(EXAM_ORDER_PROP_PREFIX + triggerUid);
    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getUniqueId() === triggerUid) ScriptApp.deleteTrigger(t);
    });
}

function scheduleMultiExamOrderTriggers(followSheetName, followRowIndex, linkFileId, examConfigList, khoi) {
    const fileId = extractSpreadsheetId(linkFileId);
    if (!fileId) throw new Error("Cột Q (Link ID) trống hoặc không hợp lệ để tạo trigger.");

    clearExistingOrderTriggersForRow(followSheetName, followRowIndex);

    const targetSs = SpreadsheetApp.openById(fileId);
    const targetSheets = getTargetSheetsByKhoi(targetSs, khoi);
    const props = PropertiesService.getScriptProperties();
    const nowMs = Date.now();
    const tz = "GMT+7";
    let count = 0;

    const subjectColMap = {};
    for (const sheet of targetSheets) {
        const lastCol = sheet.getLastColumn();
        if (lastCol < 3) continue;
        const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
        for (let colIdx = 0; colIdx < row1.length; colIdx++) {
            const sub = normalizeSubjectCode(row1[colIdx]);
            if (sub && colIdx + 3 <= lastCol) {
                subjectColMap[sub] = {
                    sheetName: sheet.getName(),
                    mergedCol1Based: colIdx + 2,
                    timeCol1Based: colIdx + 3
                };
            }
        }
    }

    for (const cfg of examConfigList) {
        const examDates = Array.isArray(cfg.data.examDates) ? cfg.data.examDates : [];
        for (const d of examDates) {
            const tests = Array.isArray(d.tests) ? d.tests : [];
            for (const t of tests) {
                const subCode = resolveTargetSubjectCode(t);
                const testId = String(t.testId || '').trim();
                const startTimeStr = String(t.startTime || '').trim();
                const colMeta = subjectColMap[subCode];
                if (!subCode || !testId || !startTimeStr || !colMeta) continue;

                const startMs = new Date(startTimeStr).getTime();
                if (isNaN(startMs)) continue;

                const triggerTime = new Date(startMs - 5 * 60 * 1000);
                if (triggerTime.getTime() <= nowMs) continue;

                const trigger = ScriptApp.newTrigger(EXAM_ORDER_TRIGGER_HANDLER)
                    .timeBased()
                    .at(triggerTime)
                    .create();

                const payload = {
                    followSheetName: followSheetName,
                    followRowIndex: Number(followRowIndex),
                    fileId: fileId,
                    sheetName: colMeta.sheetName,
                    examId: String(cfg.examId),
                    subjectCode: subCode,
                    testId: testId,
                    sessionTag: cfg.sessionTag || '',
                    mergedCol1Based: colMeta.mergedCol1Based,
                    timeCol1Based: colMeta.timeCol1Based,
                    scheduledAt: Utilities.formatDate(triggerTime, tz, "dd/MM/yyyy HH:mm:ss")
                };
                props.setProperty(EXAM_ORDER_PROP_PREFIX + trigger.getUniqueId(), JSON.stringify(payload));
                count++;
            }
        }
    }
    return count;
}

function executeScheduledExamOrderTrigger(e) {
    const triggerUid = e && e.triggerUid ? String(e.triggerUid) : '';
    const props = PropertiesService.getScriptProperties();
    if (!triggerUid) return;

    const propKey = EXAM_ORDER_PROP_PREFIX + triggerUid;
    const rawPayload = props.getProperty(propKey);
    let maKyThiColB = '';
    let nhomBcKd = '';

    try {
        if (!rawPayload) {
            deleteScheduledOrderTrigger(triggerUid);
            return;
        }

        const task = JSON.parse(rawPayload);
        const postUrl = (typeof WEBHOOK_POST_THU_TU !== 'undefined' && WEBHOOK_POST_THU_TU)
            ? WEBHOOK_POST_THU_TU
            : 'http://54.179.87.223/api/v2/thu-tu';
        const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

        const mainSs = SpreadsheetApp.getActiveSpreadsheet();
        const followSheet = mainSs.getSheetByName(task.followSheetName || FOLLOW_EXAMS_SHEET_NAME);
        if (!followSheet) throw new Error(`Không tìm thấy sheet "${task.followSheetName || FOLLOW_EXAMS_SHEET_NAME}".`);

        const followLastCol = Math.max(followSheet.getLastColumn(), COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH + 1);
        const followRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];

        const colBIndex = (typeof COL_FOLLOW_EXAMS.ID_KY_THI !== 'undefined') ? COL_FOLLOW_EXAMS.ID_KY_THI : 1;
        maKyThiColB = String(followRowValues[colBIndex] || '').trim();
        nhomBcKd = String(followRowValues[COL_FOLLOW_EXAMS.NHOM_KD] || '').trim();

        const examIdsInColP = parseExamIdsFromCell(followRowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH]);
        const currentExamId = String(task.examId || examIdsInColP[0] || '').trim();
        if (!currentExamId) throw new Error(`Dòng ${task.followRowIndex}: Cột P (ID kỳ thi cấu hình) đang trống.`);

        const targetSs = SpreadsheetApp.openById(task.fileId);
        const sheet = targetSs.getSheetByName(task.sheetName);
        if (!sheet) throw new Error(`Không tìm thấy sheet "${task.sheetName}" trong file ${task.fileId}`);

        const dateTimeCellVal = String(sheet.getRange(1, task.timeCol1Based).getValue() || '').trim();
        const parsedStartDate = parseStartTimeFromCellRange(dateTimeCellVal);
        if (!dateTimeCellVal || !parsedStartDate) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Ô ngày giờ (dòng 1, cột ${task.timeCol1Based}) trống hoặc sai định dạng.`);
        }

        const rawTestIdsCell = String(sheet.getRange(2, task.mergedCol1Based).getValue() || '').trim();
        const testIdsList = rawTestIdsCell.split(',').map(s => s.trim()).filter(Boolean);
        const currentTestId = (task.testId && testIdsList.includes(task.testId))
            ? task.testId
            : (testIdsList[0] || '');
        if (!currentTestId) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Ô ID bài thi (dòng 2, cột ${task.mergedCol1Based}) đang trống.`);
        }

        const statusVal = String(sheet.getRange(4, task.mergedCol1Based).getValue() || '').trim();
        if (statusVal.toLowerCase() !== 'done') {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Trạng thái hiện là "${statusVal}" (yêu cầu phải là "Done").`);
        }

        const startRow = 6;
        const lastRow = sheet.getLastRow();
        const questionIds = [];
        if (lastRow >= startRow) {
            const colValues = sheet.getRange(startRow, task.timeCol1Based, lastRow - startRow + 1, 1).getValues();
            for (let i = 0; i < colValues.length; i++) {
                const qId = String(colValues[i][0] || '').trim();
                if (qId) questionIds.push(qId);
            }
        }
        if (questionIds.length === 0) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Không có questionIds nào từ dòng 6.`);
        }

        const response = UrlFetchApp.fetch(postUrl, {
            method: "post",
            contentType: "application/json",
            headers: { "Accept": "*/*", "X-Api-Token": apiToken },
            payload: JSON.stringify({
                examId: currentExamId,
                tests: [{ testId: currentTestId, questionIds: questionIds }]
            }),
            muteHttpExceptions: true
        });

        const resCode = response.getResponseCode();
        const resText = response.getContentText();
        let resJson = null;
        try {
            resJson = JSON.parse(resText);
        } catch (parseErr) {
            throw new Error(`Phản hồi API không hợp lệ (HTTP ${resCode}): ${resText}`);
        }

        if (resJson && resJson.success === true) {
            deleteScheduledOrderTrigger(triggerUid);
            return;
        }

        let detailText = '';
        if (resJson && resJson.error) {
            if (Array.isArray(resJson.error.details) && resJson.error.details.length > 0) {
                detailText = resJson.error.details.join('; ');
            } else if (resJson.error.message) {
                detailText = resJson.error.message;
            }
        }
        if (!detailText) detailText = (resJson && resJson.message) ? resJson.message : resText;
        throw new Error(detailText);

    } catch (err) {
        const prefixMaKyThi = maKyThiColB ? `${maKyThiColB} - ` : '';
        const messageToSend = `Dữ liệu không hợp lệ: ${prefixMaKyThi}${err.message || err}`;
        try { sendTeamMessage(messageToSend, "", nhomBcKd); } catch (sendErr) {}
    }
}

function formatTuChonExamConfigMessage(examConfigList, truong, khoi) {
    const tz = "GMT+7";
    const timeColor = "#2E9E66";
    const formatColoredHm = (isoStr) => {
        const hm = Utilities.formatDate(new Date(isoStr), tz, "HH'h'mm");
        return `<span style="color:${timeColor};">${hm}</span>`;
    };
    const formatDmy = (isoStr) => Utilities.formatDate(new Date(isoStr), tz, "dd/MM/yyyy");

    const cleanSubjectDisplayName = (rawName) => {
        return String(rawName || '')
            .replace(/(?:khối|lớp|k)\s*\d{1,2}\b/gi, '')
            .replace(/\b(10|11|12)\b/g, '')
            .replace(/^[\s\-:]+/, '')
            .replace(/^môn\s+/i, '')
            .replace(/^[\s\-:]+/, '')
            .replace(/[\s\-:]+$/, '')
            .trim();
    };

    const mockItems = [];
    const officialItems = [];
    const electiveSubjectsSet = new Set();

    for (const cfg of examConfigList) {
        const isMock = /thi\s*thử/i.test(cfg.examName);
        const targetItems = isMock ? mockItems : officialItems;
        const examDates = Array.isArray(cfg.data.examDates) ? cfg.data.examDates : [];

        if (cfg.sessionTag === 'TC1' || cfg.sessionTag === 'TC2') {
            const allTests = [];
            examDates.forEach(d => {
                (d.tests || []).forEach(t => {
                    allTests.push(t);
                    const subDisplay = cleanSubjectDisplayName(t.testName || t.subject);
                    if (subDisplay) electiveSubjectsSet.add(subDisplay);
                });
            });

            if (allTests.length > 0) {
                const sortedStart = [...allTests].sort((a, b) => new Date(a.startTime) - new Date(b.startTime));
                const sortedEnd = [...allTests].sort((a, b) => new Date(b.endTime) - new Date(a.endTime));
                const firstTest = sortedStart[0];
                const lastTest = sortedEnd[0];
                const duration = firstTest.durationMinutes || 50;
                const label = cfg.sessionTag === 'TC1' ? 'Môn Tự chọn 1' : 'Môn Tự chọn 2';

                targetItems.push({
                    startMs: new Date(firstTest.startTime).getTime(),
                    text: `* ${label} (${duration} phút): từ ${formatColoredHm(firstTest.startTime)} đến ${formatColoredHm(lastTest.endTime)} – ngày ${formatDmy(firstTest.startTime)}`
                });
            }
        } else {
            examDates.forEach(d => {
                (d.tests || []).forEach(t => {
                    const cleanSub = cleanSubjectDisplayName(t.testName || t.subject);
                    const subjectLabel = /^môn\s/i.test(cleanSub) ? cleanSub : `Môn ${cleanSub}`;
                    const duration = t.durationMinutes || '';
                    targetItems.push({
                        startMs: new Date(t.startTime).getTime(),
                        text: `* ${subjectLabel} (${duration} phút): từ ${formatColoredHm(t.startTime)} đến ${formatColoredHm(t.endTime)} – ngày ${formatDmy(t.startTime)}`
                    });
                });
            });
        }
    }

    mockItems.sort((a, b) => a.startMs - b.startMs);
    officialItems.sort((a, b) => a.startMs - b.startMs);

    const mockLines = mockItems.map(item => item.text);
    const officialLines = officialItems.map(item => item.text);

    if (electiveSubjectsSet.size > 0) {
        const targetList = officialLines.length > 0 ? officialLines : mockLines;
        targetList.push(`* Các môn tự chọn 1/2 bao gồm: ${Array.from(electiveSubjectsSet).join(', ')}`);
    }

    const cleanTruong = String(truong || '').replace(/\s*\(\d+\)\s*$/, '').trim();
    const cleanKhoi = String(khoi || '').replace(/^khối\s*:?\s*/i, '').trim();

    const sections = [
        cleanTruong ? `Em gửi anh cấu hình **${cleanTruong}** ạ` : `Em gửi anh cấu hình ạ`
    ];

    if (cleanKhoi) {
        sections.push(`**Khối ${cleanKhoi}**`);
    }

    if (mockLines.length > 0) {
        sections.push(`**Thi thử**\n\n${mockLines.join('\n')}`);
    }
    if (officialLines.length > 0) {
        sections.push(`**Thi chính thức**\n\n${officialLines.join('\n')}`);
    }

    const viewAnsMap = typeof VIEW_ANSWER !== 'undefined' ? VIEW_ANSWER : {};
    const firstData = examConfigList[0] && examConfigList[0].data ? examConfigList[0].data : {};
    const viewAnsText = (firstData.viewAnswer !== undefined && viewAnsMap[firstData.viewAnswer] !== undefined)
        ? viewAnsMap[firstData.viewAnswer]
        : 'Cho phép xem kết quả tổng hợp và chi tiết từng câu khi kết thúc kì thi';

    sections.push(`${viewAnsText}, Bật giám sát thi`);

    return sections.join('\n\n');
}

function formatExamConfigMessage(data, tenKyThi = "", truong = "", khoi = "") {
    const lines = [];
    const timeColor = "#2E9E66";
    const formatColoredTime = (timeStr) => `<span style="color:${timeColor};">${timeStr}</span>`;

    const cleanTruong = String(truong || '').replace(/\s*\(\d+\)\s*$/, '').trim();
    const cleanTenKyThi = String(tenKyThi || 'Thi...').trim();
    const cleanKhoi = String(khoi || '').replace(/^khối\s*:?\s*/i, '').trim();

    lines.push(cleanTruong ? `Em gửi cấu hình thi trường **${cleanTruong}** như sau:` : `Em gửi cấu hình thi trường như sau:`);
    lines.push("");
    lines.push(`**${cleanTenKyThi}**`);
    lines.push("");
    lines.push(cleanKhoi ? `Khối: **${cleanKhoi}**` : `Khối:`);
    lines.push("");

    const tz = "GMT+7";
    if (Array.isArray(data.examDates)) {
        for (const dateItem of data.examDates) {
            const rawDate = dateItem.date;
            const tests = Array.isArray(dateItem.tests) ? dateItem.tests : [];
            let dayHeader = rawDate || "";
            if (rawDate) {
                const parts = rawDate.split('-').map(Number);
                if (parts.length === 3) {
                    dayHeader = `Ngày ${Utilities.formatDate(new Date(parts[0], parts[1] - 1, parts[2]), tz, "dd/MM/yyyy")}`;
                }
            }
            if (dayHeader) lines.push(dayHeader);
            if (tests.length === 0) { lines.push(""); continue; }

            const testsWithMeta = tests.map(t => {
                let grade = t.grade || t.gradeName || t.khoi || null;
                const name = (t.testName || t.subject || '').trim();
                if (!grade) {
                    const match = name.match(/(?:khối|lớp|k)\s*(\d{1,2})/i) || name.match(/\b(10|11|12)\b/);
                    if (match) grade = `Khối ${match[1]}`;
                } else if (!String(grade).toLowerCase().startsWith('khối')) {
                    grade = `Khối ${grade}`;
                }

                let cleanSub = name;
                if (grade) {
                    const gNum = grade.replace(/\D/g, '');
                    if (gNum) cleanSub = cleanSub.replace(new RegExp(`(?:khối|lớp|k)?\\s*${gNum}\\b`, 'gi'), '');
                }
                cleanSub = cleanSub.replace(/^[\s\-:]+/, '').replace(/^môn\s+/i, '').replace(/^[\s\-:]+/, '').replace(/[\s\-:]+$/, '').trim();

                let timeRange = '';
                let sDate = null;
                if (t.startTime) {
                    sDate = new Date(t.startTime);
                    const sStr = Utilities.formatDate(sDate, tz, "HH'h'mm");
                    let eStr = '';
                    if (t.endTime) {
                        const eDate = new Date(t.endTime);
                        const diffMs = eDate.getTime() - sDate.getTime();
                        if (diffMs > 0 && diffMs <= 24 * 3600 * 1000) {
                            eStr = Utilities.formatDate(eDate, tz, "HH'h'mm");
                        }
                    }
                    if (!eStr && t.durationMinutes) {
                        eStr = Utilities.formatDate(new Date(sDate.getTime() + t.durationMinutes * 60000), tz, "HH'h'mm");
                    }
                    timeRange = eStr ? `từ ${formatColoredTime(sStr)} đến ${formatColoredTime(eStr)}` : `từ ${formatColoredTime(sStr)}`;
                }

                return { ...t, detectedGrade: grade, cleanSubject: cleanSub || name, timeRange, timestamp: sDate ? sDate.getTime() : 0 };
            });

            testsWithMeta.sort((a, b) => a.timestamp - b.timestamp);
            const hasAnyGrade = testsWithMeta.some(t => t.detectedGrade !== null);

            if (hasAnyGrade) {
                const gradeGroups = {};
                for (const t of testsWithMeta) {
                    const g = t.detectedGrade || "Chung";
                    if (!gradeGroups[g]) gradeGroups[g] = [];
                    gradeGroups[g].push(t);
                }
                for (const [grade, gTests] of Object.entries(gradeGroups)) {
                    lines.push(`* ${grade}:`);
                    const slotGroups = {};
                    for (const gt of gTests) {
                        const slotKey = `${gt.durationMinutes || 0}_${gt.timeRange}`;
                        if (!slotGroups[slotKey]) slotGroups[slotKey] = [];
                        slotGroups[slotKey].push(gt);
                    }
                    for (const [, sTests] of Object.entries(slotGroups)) {
                        const uniqueSubjects = [];
                        for (const st of sTests) {
                            if (!uniqueSubjects.includes(st.cleanSubject)) uniqueSubjects.push(st.cleanSubject);
                        }
                        lines.push(`    * Môn ${uniqueSubjects.join('/')} (${sTests[0].durationMinutes || 0} phút): ${sTests[0].timeRange}`);
                    }
                }
            } else {
                const slotGroups = {};
                for (const t of testsWithMeta) {
                    const slotKey = `${t.durationMinutes || 0}_${t.timeRange}`;
                    if (!slotGroups[slotKey]) slotGroups[slotKey] = [];
                    slotGroups[slotKey].push(t);
                }
                for (const [, sTests] of Object.entries(slotGroups)) {
                    const uniqueSubjects = [];
                    for (const st of sTests) {
                        if (!uniqueSubjects.includes(st.cleanSubject)) uniqueSubjects.push(st.cleanSubject);
                    }
                    lines.push(`* Môn ${uniqueSubjects.join('/')} (${sTests[0].durationMinutes || 0} phút): ${sTests[0].timeRange}`);
                }
            }
            lines.push("");
        }
    }

    const viewAnsMap = typeof VIEW_ANSWER !== 'undefined' ? VIEW_ANSWER : {};
    const viewAnsText = viewAnsMap[data.viewAnswer] !== undefined ? viewAnsMap[data.viewAnswer] : "Không cho xem kết quả";
    lines.push(`**${viewAnsText}, Bật giám sát thi**`);
    return lines.join('\n');
}