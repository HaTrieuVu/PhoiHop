// file này xử lý các tác vụ:
// 1. Call API lấy thông tin cấu hình kỳ thi (startTime, endTime, testId) và ghi vào file ID ở cột P
// 2. Tạo trigger chạy trước giờ thi 5 phút cho từng môn để gọi API POST /api/v2/thu-tu
// 3. Định dạng, so sánh diff và gửi thông báo cấu hình thi lên nhóm Teams cho KD

const EXAM_ORDER_TRIGGER_HANDLER = 'executeScheduledExamOrderTrigger';
const EXAM_ORDER_PROP_PREFIX = 'EXAM_ORDER_TASK_';

const EXAM_REPORT_TRIGGER_HANDLER = 'executeScheduledExamReportTrigger';
const EXAM_REPORT_PROP_PREFIX = 'EXAM_REPORT_TASK_';

/**
 * Gọi webhook lấy cấu hình kỳ thi theo examId (call api lấy data)
 */
function getExamConfigData(examId) {
    if (!examId) {
        throw new Error("Thiếu ID kỳ thi");
    }
    const baseUrl = typeof WEBHOOK_GET_DATA_CAU_HINH !== 'undefined' ? WEBHOOK_GET_DATA_CAU_HINH : '';
    if (!baseUrl) {
        throw new Error("Chưa cấu hình WEBHOOK_GET_DATA_CAU_HINH trong env.gs");
    }

    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';
    if (!apiToken) {
        throw new Error("Chưa cấu hình API_TOKEN_CAU_HINH trong env.gs");
    }

    const cleanBaseUrl = baseUrl.replace(/\/+$/, '');
    const url = `${cleanBaseUrl}/${encodeURIComponent(examId)}`;
    const options = {
        method: "get",
        headers: {
            "Accept": "*/*",
            "X-Api-Token": apiToken
        },
        muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const code = response.getResponseCode();
    if (code < 200 || code >= 300) {
        throw new Error(`Không thể lấy dữ liệu cấu hình kỳ thi (${code}): ${response.getContentText()}`);
    }

    return JSON.parse(response.getContentText());
}

/**
 * Trích xuất ID file Google Spreadsheet từ URL hoặc chuỗi ID
 */
function extractSpreadsheetId(urlOrId) {
    if (!urlOrId) return "";
    const str = String(urlOrId).trim();
    const match = str.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (match && match[1]) {
        return match[1];
    }
    if (/^[a-zA-Z0-9-_]{20,}$/.test(str)) {
        return str;
    }
    return "";
}

/**
 * Chuẩn hóa chuỗi tiếng Việt không dấu, in hoa (giữ nguyên khoảng trắng để nhận diện từ khóa)
 */
function toPlainUpper(str) {
    if (!str) return "";
    return String(str)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/đ/g, "d")
        .replace(/Đ/g, "D")
        .toUpperCase()
        .trim();
}

/**
 * Chuẩn hóa mã môn để đối chiếu chính xác (VD: "LICH SU" -> "LICHSU", "toán" -> "TOAN")
 */
function normalizeSubjectCode(code) {
    return toPlainUpper(code).replace(/\s+/g, "");
}

/**
 * Xác định mã môn đích trong file Google Sheet từ object test của API.
 * Xử lý riêng trường hợp subject === "CONGNGHE" nhưng phân nhánh theo testName:
 * - "Công nghệ công nghiệp", "CN công nghiệp", "CNCN"... -> "CNCN"
 * - "Công nghệ nông nghiệp", "CN nông nghiệp", "CNNN"... -> "CNNN"
 */
function resolveTargetSubjectCode(test) {
    const rawSub = normalizeSubjectCode(test.subject);
    const plainName = toPlainUpper(test.testName);
    const compactName = plainName.replace(/\s+/g, "");

    if (
        rawSub === "CONGNGHE" ||
        rawSub === "CN" ||
        plainName.includes("CONG NGHE") ||
        /^CN\b/.test(plainName)
    ) {
        if (plainName.includes("NONG NGHIEP") || compactName.includes("CNNN")) {
            return "CNNN";
        }
        if (plainName.includes("CONG NGHIEP") || compactName.includes("CNCN")) {
            return "CNCN";
        }
    }

    return rawSub;
}

/**
 * Tìm danh sách sheet mục tiêu trong file ID dựa theo gợi ý Khối
 */
function getTargetSheetsByKhoi(targetSs, khoiHint = "") {
    const sheets = targetSs.getSheets();
    if (khoiHint) {
        const khoiNum = String(khoiHint).replace(/\D/g, '');
        if (khoiNum) {
            const matchedSheet = sheets.find(
                s => s.getName().toLowerCase().includes(`khối ${khoiNum}`) || s.getName().trim() === khoiNum
            );
            if (matchedSheet) {
                return [matchedSheet];
            }
        }
    }
    return sheets;
}

/**
 * Parse chuỗi thời gian "dd/MM/yyyy HH:mm:ss - dd/MM/yyyy HH:mm:ss" ở dòng 1 thành đối tượng Date bắt đầu (GMT+7)
 */
function parseStartTimeFromCellRange(timeRangeText) {
    const str = String(timeRangeText || '').trim();
    if (!str) return null;

    const startPart = str.split(/\s*-\s*/)[0].trim();
    const match = startPart.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
    if (!match) return null;

    const day = Number(match[1]);
    const month = Number(match[2]) - 1;
    const year = Number(match[3]);
    const hour = Number(match[4]);
    const minute = Number(match[5]);
    const second = Number(match[6] || 0);

    const isoStr = `${year}-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}T${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}:${String(second).padStart(2, '0')}+07:00`;
    const dateObj = new Date(isoStr);
    return isNaN(dateObj.getTime()) ? null : dateObj;
}

/**
 * 1
 * Ghi thời gian thi vào cột thứ 3 của khối (C1, G1, K1, AI1, AM1...) ở dòng 1
 * và ID bài thi vào ô gộp (B2:C2, F2:G2, AH2:AI2, AL2:AM2...) ở dòng 2.
 */
function writeExamConfigToTargetFile(fileLinkOrId, examData, khoiHint = "") {
    const fileId = extractSpreadsheetId(fileLinkOrId);
    if (!fileId) {
        throw new Error("Cột P (Link ID) trống hoặc không đúng định dạng link Google Sheet.");
    }

    const subjectMap = {};
    const tz = "GMT+7";

    if (Array.isArray(examData.examDates)) {
        for (const dateItem of examData.examDates) {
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

                subjectMap[targetSubCode] = {
                    timeRange: timeRangeStr,
                    testId: test.testId || ""
                };
            }
        }
    }

    if (Object.keys(subjectMap).length === 0) {
        throw new Error("Dữ liệu cấu hình từ API không có danh sách môn thi nào.");
    }

    const targetSs = SpreadsheetApp.openById(fileId);
    const targetSheets = getTargetSheetsByKhoi(targetSs, khoiHint);

    let updatedCount = 0;

    for (const sheet of targetSheets) {
        const lastCol = sheet.getLastColumn();
        if (lastCol < 3) continue;

        const row1Values = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

        // Bước làm sạch: Xóa khung giờ cũ (dòng 1) & testId cũ (dòng 2) của các môn trên sheet này
        // để tránh sót trigger của môn đã bị gỡ khỏi kỳ thi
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

        // Ghi lại dữ liệu thời gian & testId mới nhất từ API
        for (let colIdx = 0; colIdx < row1Values.length; colIdx++) {
            const cellVal = String(row1Values[colIdx] || '').trim();
            if (!cellVal) continue;

            const normCellSub = normalizeSubjectCode(cellVal);
            if (subjectMap[normCellSub]) {
                const info = subjectMap[normCellSub];
                const idCol = colIdx + 2;
                const timeCol = colIdx + 3;

                if (timeCol <= lastCol) {
                    sheet.getRange(1, timeCol).setValue(info.timeRange);
                    sheet.getRange(2, idCol).setValue(info.testId);
                    updatedCount++;
                }
            }
        }
    }

    SpreadsheetApp.flush();

    if (updatedCount === 0) {
        throw new Error("Không tìm thấy mã môn nào khớp trong file ID ở cột P.");
    }

    return updatedCount;
}

/**
 * Xóa các trigger cũ của cùng examId (tránh trùng lặp khi người dùng sửa giờ và gửi lại)
 * đồng thời dọn dẹp các property mồ côi.
 */
function cleanupExistingOrderTriggersForExam(examId, followRowIndex = null, fileId = "") {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const triggers = ScriptApp.getProjectTriggers();
    const activeTriggerIds = new Set(triggers.map(t => t.getUniqueId()));

    // 1. Dọn các property mồ côi không còn trigger tương ứng
    for (const key of Object.keys(allProps)) {
        if (key.startsWith(EXAM_ORDER_PROP_PREFIX)) {
            const trigId = key.slice(EXAM_ORDER_PROP_PREFIX.length);
            if (!activeTriggerIds.has(trigId)) {
                props.deleteProperty(key);
            }
        }
    }

    // 2. Xóa toàn bộ trigger cũ của kỳ thi / dòng / file ID này
    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() !== EXAM_ORDER_TRIGGER_HANDLER) continue;

        const trigId = trigger.getUniqueId();
        const propKey = EXAM_ORDER_PROP_PREFIX + trigId;
        const rawData = allProps[propKey];

        if (!rawData) {
            // Trigger mất metadata -> xóa luôn để tránh chạy rác
            ScriptApp.deleteTrigger(trigger);
            continue;
        }

        try {
            const parsed = JSON.parse(rawData);
            const matchExam = examId && String(parsed.examId) === String(examId);
            const matchRow = followRowIndex !== null && Number(parsed.followRowIndex) === Number(followRowIndex);
            const matchFile = fileId && String(parsed.fileId) === String(fileId);

            if (matchExam || matchRow || matchFile) {
                ScriptApp.deleteTrigger(trigger);
                props.deleteProperty(propKey);
                Logger.log(`🗑️ Đã xóa trigger cũ (${trigId}) - môn ${parsed.subjectCode} (lịch cũ: ${parsed.scheduledAt})`);
            }
        } catch (e) {
            ScriptApp.deleteTrigger(trigger);
            props.deleteProperty(propKey);
        }
    }
}

/**
 * Xóa trigger theo triggerUid và dọn dữ liệu cấu hình trong ScriptProperties
 */
function deleteScheduledOrderTrigger(triggerUid) {
    if (!triggerUid) return;

    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(EXAM_ORDER_PROP_PREFIX + triggerUid);

    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getUniqueId() === triggerUid) {
            ScriptApp.deleteTrigger(t);
        }
    });

    Logger.log(`🗑️ Đã xóa trigger ${triggerUid} và dữ liệu cấu hình sau khi API trả về success: true.`);
}

/**
 * 2
 * Đọc ngày giờ thi của từng môn trong file ID (cột P),
 * tạo trigger chạy trước giờ bắt đầu thi 5 phút để gọi API /api/v2/thu-tu.
 */
function scheduleExamOrderTriggers(followSheetName, followRowIndex, fileLinkOrId, examId, khoiHint = "") {
    const fileId = extractSpreadsheetId(fileLinkOrId);
    if (!fileId) {
        throw new Error("Cột P (Link ID) trống hoặc không hợp lệ để tạo trigger.");
    }

    cleanupExistingOrderTriggersForExam(examId);

    const targetSs = SpreadsheetApp.openById(fileId);
    const targetSheets = getTargetSheetsByKhoi(targetSs, khoiHint);
    const props = PropertiesService.getScriptProperties();
    const now = new Date();
    const tz = "GMT+7";
    let scheduledCount = 0;

    for (const sheet of targetSheets) {
        const lastCol = sheet.getLastColumn();
        if (lastCol < 3) continue;

        const sheetName = sheet.getName();
        const top2Rows = sheet.getRange(1, 1, 2, lastCol).getValues();
        const row1 = top2Rows[0]; // Dòng 1: Tên môn (cột 1 của khối) & Thời gian thi (cột 3 của khối: C1, G1...)
        const row2 = top2Rows[1]; // Dòng 2: ID bài thi (cột 2 của khối: B2:C2, F2:G2...)

        for (let colIdx = 0; colIdx < row1.length; colIdx++) {
            const subjectCell = String(row1[colIdx] || '').trim();
            if (!subjectCell) continue;

            const mergedCol1Based = colIdx + 2; // Cột B, F, J, N... (1-based) - chứa B2:C2 (testId) và B4:C4 (Trạng thái)
            const timeCol1Based = colIdx + 3;   // Cột C, G, K, O... (1-based) - chứa C1 (Ngày giờ) và C6:C (ID Thường)
            if (timeCol1Based > lastCol) continue;

            const timeRangeVal = String(row1[timeCol1Based - 1] || '').trim();
            const testIdVal = String(row2[mergedCol1Based - 1] || '').trim();
            if (!timeRangeVal || !testIdVal) continue;

            const startDate = parseStartTimeFromCellRange(timeRangeVal);
            if (!startDate) continue;

            // Lùi 5 phút so với thời gian bắt đầu thi
            const triggerTime = new Date(startDate.getTime() - 5 * 60 * 1000);

            if (triggerTime.getTime() <= now.getTime()) {
                Logger.log(`Bỏ qua tạo trigger môn ${subjectCell} (${sheetName}) vì thời điểm chạy (${Utilities.formatDate(triggerTime, tz, "dd/MM/yyyy HH:mm:ss")}) đã qua.`);
                continue;
            }

            const trigger = ScriptApp.newTrigger(EXAM_ORDER_TRIGGER_HANDLER)
                .timeBased()
                .at(triggerTime)
                .create();

            const taskPayload = {
                followSheetName: followSheetName,
                followRowIndex: Number(followRowIndex),
                examId: String(examId),
                fileId: fileId,
                sheetName: sheetName,
                subjectCode: normalizeSubjectCode(subjectCell),
                mergedCol1Based: mergedCol1Based,
                timeCol1Based: timeCol1Based,
                scheduledAt: Utilities.formatDate(triggerTime, tz, "dd/MM/yyyy HH:mm:ss")
            };

            props.setProperty(
                EXAM_ORDER_PROP_PREFIX + trigger.getUniqueId(),
                JSON.stringify(taskPayload)
            );

            scheduledCount++;
            Logger.log(`✅ Đã tạo trigger môn ${subjectCell} (${sheetName}) chạy lúc ${taskPayload.scheduledAt}`);
        }
    }

    return scheduledCount;
}

/**
 * Hàm callback được Trigger tự động gọi trước giờ thi 5 phút:
 * - Kiểm tra điều kiện: cột O (examId), C1 (ngày giờ), B2:C2 (testId), B4:C4 ("Done"), C6:C (questionIds)
 * - Gọi API POST /api/v2/thu-tu
 * - Nếu response trả về "success": true -> xóa trigger đó đi
 * - Nếu lỗi -> gửi thông báo qua Teams kèm mã kỳ thi ở cột B và details
 */
function executeScheduledExamOrderTrigger(e) {
    const triggerUid = e && e.triggerUid ? String(e.triggerUid) : '';
    const props = PropertiesService.getScriptProperties();

    if (!triggerUid) {
        Logger.log("❌ Không xác định được triggerUid khi thực thi executeScheduledExamOrderTrigger.");
        return;
    }

    const propKey = EXAM_ORDER_PROP_PREFIX + triggerUid;
    const rawPayload = props.getProperty(propKey);

    let maKyThiColB = '';
    let nhomBcKd = '';

    try {
        if (!rawPayload) {
            Logger.log(`⚠️ Không tìm thấy dữ liệu cấu hình cho trigger ${triggerUid}`);
            deleteScheduledOrderTrigger(triggerUid);
            return;
        }

        const task = JSON.parse(rawPayload);
        const postUrl = typeof WEBHOOK_POST_THU_TU !== 'undefined' && WEBHOOK_POST_THU_TU
            ? WEBHOOK_POST_THU_TU
            : 'http://54.179.87.223/api/v2/thu-tu';
        const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

        // Mở sheet "Theo dõi" để lấy thông tin mới nhất tại dòng tương ứng
        const mainSs = SpreadsheetApp.getActiveSpreadsheet();
        const followSheet = mainSs.getSheetByName(task.followSheetName || FOLLOW_EXAMS_SHEET_NAME);
        if (!followSheet) {
            throw new Error(`Không tìm thấy sheet "${task.followSheetName || FOLLOW_EXAMS_SHEET_NAME}".`);
        }

        const followLastCol = Math.max(followSheet.getLastColumn(), COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH + 1);
        const followRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];

        // Lấy mã kỳ thi ở cột B (index 1, VD: "TRUONG - 034") và nhóm KD để gửi Teams nếu lỗi
        const colBIndex = (typeof COL_FOLLOW_EXAMS.ID_KY_THI !== 'undefined') ? COL_FOLLOW_EXAMS.ID_KY_THI : 1;
        maKyThiColB = String(followRowValues[colBIndex] || '').trim();
        nhomBcKd = String(followRowValues[COL_FOLLOW_EXAMS.NHOM_KD] || '').trim();

        // 1. Kiểm tra examId ở cột O (dòng tương ứng) trên sheet "Theo dõi"
        const currentExamId = String(followRowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
        if (!currentExamId) {
            throw new Error(`Dòng ${task.followRowIndex}: Cột O (ID kỳ thi cấu hình) đang trống.`);
        }

        // Mở file ID và sheet môn học tương ứng
        const targetSs = SpreadsheetApp.openById(task.fileId);
        const sheet = targetSs.getSheetByName(task.sheetName);
        if (!sheet) {
            throw new Error(`Không tìm thấy sheet "${task.sheetName}" trong file ${task.fileId}`);
        }

        // 2. Kiểm tra ngày giờ ở ô C1 (G1, K1...)
        const dateTimeCellVal = String(sheet.getRange(1, task.timeCol1Based).getValue() || '').trim();
        const parsedStartDate = parseStartTimeFromCellRange(dateTimeCellVal);
        if (!dateTimeCellVal || !parsedStartDate) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Ô ngày giờ (dòng 1, cột ${task.timeCol1Based}) trống hoặc sai định dạng.`);
        }

        // 3. Kiểm tra testId ở ô gộp B2:C2 (F2:G2, J2:K2...)
        const currentTestId = String(sheet.getRange(2, task.mergedCol1Based).getValue() || '').trim();
        if (!currentTestId) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Ô ID bài thi (dòng 2, cột ${task.mergedCol1Based}) đang trống.`);
        }

        // 4. Kiểm tra trạng thái ở ô gộp B4:C4 (F4:G4, J4:K4...) phải là "Done"
        const statusVal = String(sheet.getRange(4, task.mergedCol1Based).getValue() || '').trim();
        if (statusVal.toLowerCase() !== 'done') {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Trạng thái hiện là "${statusVal}" (yêu cầu phải là "Done").`);
        }

        // 5. Đọc toàn bộ questionIds từ dòng 6 trở đi ở cột "ID Thường" (C6:C, G6:G...)
        const startRow = 6;
        const lastRow = sheet.getLastRow();
        const questionIds = [];

        if (lastRow >= startRow) {
            const colValues = sheet.getRange(startRow, task.timeCol1Based, lastRow - startRow + 1, 1).getValues();
            for (let i = 0; i < colValues.length; i++) {
                const qId = String(colValues[i][0] || '').trim();
                if (qId) {
                    questionIds.push(qId);
                }
            }
        }

        if (questionIds.length === 0) {
            throw new Error(`Môn ${task.subjectCode} (${task.sheetName}): Không có questionIds nào từ dòng 6.`);
        }

        const requestBody = {
            examId: currentExamId,
            tests: [
                {
                    testId: currentTestId,
                    questionIds: questionIds
                }
            ]
        };

        const options = {
            method: "post",
            contentType: "application/json",
            headers: {
                "Accept": "*/*",
                "X-Api-Token": apiToken
            },
            payload: JSON.stringify(requestBody),
            muteHttpExceptions: true
        };

        const response = UrlFetchApp.fetch(postUrl, options);
        const resCode = response.getResponseCode();
        const resText = response.getContentText();

        let resJson = null;
        try {
            resJson = JSON.parse(resText);
        } catch (parseErr) {
            throw new Error(`Phản hồi API không hợp lệ (HTTP ${resCode}): ${resText}`);
        }

        // Kiểm tra "success": true trong JSON trả về từ API
        if (resJson && resJson.success === true) {
            Logger.log(`✅ API /api/v2/thu-tu thành công (success: true) cho ${maKyThiColB} - môn ${task.subjectCode}: ${resJson.message || resText}`);
            deleteScheduledOrderTrigger(triggerUid);
            return;
        }

        // Trường hợp "success": false -> trích xuất error.details (hoặc error.message)
        let detailText = '';
        if (resJson && resJson.error) {
            if (Array.isArray(resJson.error.details) && resJson.error.details.length > 0) {
                detailText = resJson.error.details.join('; ');
            } else if (resJson.error.message) {
                detailText = resJson.error.message;
            }
        }
        if (!detailText) {
            detailText = (resJson && resJson.message) ? resJson.message : resText;
        }

        throw new Error(detailText);

    } catch (err) {
        const detailMsg = err.message || String(err);
        const prefixMaKyThi = maKyThiColB ? `${maKyThiColB} - ` : '';
        const messageToSend = `Dữ liệu không hợp lệ: ${prefixMaKyThi}${detailMsg}`;

        Logger.log(`❌ Lỗi khi chạy trigger ${triggerUid}: ${messageToSend}`);

        try {
            sendTeamMessage(messageToSend, "", nhomBcKd);
        } catch (sendErr) {
            Logger.log(`🚨 Không thể gửi thông báo lỗi lên Teams: ${sendErr.message}`);
        }
    }
}

/**
 * Định dạng nội dung tin nhắn Teams:
 * - Cắt bỏ ID trường trong ngoặc đơn ở cuối (VD: "THPT Thanh Thủy (1202)" -> "THPT Thanh Thủy")
 * - In đậm tên trường, tên kỳ thi, số khối và dòng giám sát thi cuối
 * - Tô xanh lá (#2E9E66) cho mốc giờ bằng thẻ <span style="color:#2E9E66;">
 */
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
                    const dateObj = new Date(parts[0], parts[1] - 1, parts[2]);
                    const formattedDate = Utilities.formatDate(dateObj, tz, "dd/MM/yyyy");
                    dayHeader = `Ngày ${formattedDate}`;
                }
            }

            if (dayHeader) {
                lines.push(dayHeader);
            }
            if (tests.length === 0) {
                lines.push("");
                continue;
            }

            const testsWithMeta = tests.map(t => {
                let grade = t.grade || t.gradeName || t.khoi || null;
                const name = (t.testName || t.subject || '').trim();

                if (!grade) {
                    const match = name.match(/(?:khối|lớp|k)\s*(\d{1,2})/i);
                    if (match) {
                        grade = `Khối ${match[1]}`;
                    } else {
                        const matchNum = name.match(/\b(10|11|12)\b/);
                        if (matchNum) {
                            grade = `Khối ${matchNum[1]}`;
                        }
                    }
                } else if (!String(grade).toLowerCase().startsWith('khối')) {
                    grade = `Khối ${grade}`;
                }

                let cleanSub = name;
                if (grade) {
                    const gNum = grade.replace(/\D/g, '');
                    if (gNum) {
                        cleanSub = cleanSub.replace(new RegExp(`(?:khối|lớp|k)?\\s*${gNum}\\b`, 'gi'), '');
                    }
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
                        const calcEndDate = new Date(sDate.getTime() + t.durationMinutes * 60000);
                        eStr = Utilities.formatDate(calcEndDate, tz, "HH'h'mm");
                    }
                    timeRange = eStr
                        ? `từ ${formatColoredTime(sStr)} đến ${formatColoredTime(eStr)}`
                        : `từ ${formatColoredTime(sStr)}`;
                }

                return {
                    ...t,
                    detectedGrade: grade,
                    cleanSubject: cleanSub || name,
                    timeRange: timeRange,
                    timestamp: sDate ? sDate.getTime() : 0
                };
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
                    for (const [slotKey, sTests] of Object.entries(slotGroups)) {
                        const uniqueSubjects = [];
                        for (const st of sTests) {
                            if (!uniqueSubjects.includes(st.cleanSubject)) {
                                uniqueSubjects.push(st.cleanSubject);
                            }
                        }
                        const subjectNames = uniqueSubjects.join('/');
                        const dur = sTests[0].durationMinutes || 0;
                        const tr = sTests[0].timeRange;
                        lines.push(`    * Môn ${subjectNames} (${dur} phút): ${tr}`);
                    }
                }
            } else {
                const slotGroups = {};
                for (const t of testsWithMeta) {
                    const slotKey = `${t.durationMinutes || 0}_${t.timeRange}`;
                    if (!slotGroups[slotKey]) slotGroups[slotKey] = [];
                    slotGroups[slotKey].push(t);
                }
                for (const [slotKey, sTests] of Object.entries(slotGroups)) {
                    const uniqueSubjects = [];
                    for (const st of sTests) {
                        if (!uniqueSubjects.includes(st.cleanSubject)) {
                            uniqueSubjects.push(st.cleanSubject);
                        }
                    }
                    const subjectNames = uniqueSubjects.join('/');
                    const dur = sTests[0].durationMinutes || 0;
                    const tr = sTests[0].timeRange;
                    lines.push(`* Môn ${subjectNames} (${dur} phút): ${tr}`);
                }
            }

            lines.push("");
        }
    }

    const viewAnsMap = typeof VIEW_ANSWER !== 'undefined' ? VIEW_ANSWER : {};
    const viewAnsText = viewAnsMap[data.viewAnswer] !== undefined
        ? viewAnsMap[data.viewAnswer]
        : "Không cho xem kết quả";

    lines.push(`**${viewAnsText}, Bật giám sát thi**`);

    return lines.join('\n');
}

/**
 * Gỡ bỏ thẻ HTML và ký hiệu in đậm để lấy text thuần phục vụ so sánh từng từ
 */
function stripHtmlTags(str) {
    return String(str || '').replace(/<[^>]+>/g, '').replace(/\*\*/g, '');
}

/**
 * Tạo khóa nhận diện dòng để ghép cặp dòng cũ và dòng mới chính xác
 */
function getLineMatchKey(plainTrimmedLine) {
    const noBullet = plainTrimmedLine.replace(/^\*\s+/, '').trim();
    if (noBullet.startsWith('Môn ')) {
        const subMatch = noBullet.match(/^Môn\s+([^(:\n]+)/i);
        if (subMatch) {
            return 'mon_' + subMatch[1].trim().toLowerCase();
        }
    }
    if (noBullet.startsWith('Ngày ')) {
        return 'ngay_' + noBullet.toLowerCase();
    }
    if (noBullet.startsWith('Khối ')) {
        return 'khoi_' + noBullet.toLowerCase();
    }
    if (noBullet.includes('Bật giám sát thi')) {
        return 'che_do_giam_sat';
    }
    return null;
}

/**
 * So sánh từng từ (Word-level LCS Diff) giữa 2 chuỗi văn bản thuần
 */
function diffWordsInline(oldText, newText, redColor, greenColor) {
    const oldTokens = oldText.trim().split(/\s+/);
    const newTokens = newText.trim().split(/\s+/);

    const m = oldTokens.length;
    const n = newTokens.length;

    const dp = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
    for (let i = m - 1; i >= 0; i--) {
        for (let j = n - 1; j >= 0; j--) {
            if (oldTokens[i] === newTokens[j]) {
                dp[i][j] = 1 + dp[i + 1][j + 1];
            } else {
                dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1]);
            }
        }
    }

    const resultParts = [];
    let i = 0;
    let j = 0;

    while (i < m || j < n) {
        if (i < m && j < n && oldTokens[i] === newTokens[j]) {
            const tok = newTokens[j];
            if (/^\d{1,2}h\d{2}$/.test(tok)) {
                resultParts.push(`<span style="color:${greenColor};">${tok}</span>`);
            } else {
                resultParts.push(tok);
            }
            i++;
            j++;
        } else {
            const removed = [];
            const added = [];

            while (i < m && (j >= n || dp[i + 1][j] >= dp[i][j + 1])) {
                if (j < n && oldTokens[i] === newTokens[j]) break;
                removed.push(oldTokens[i]);
                i++;
            }
            while (j < n && (i >= m || dp[i][j + 1] > dp[i + 1][j])) {
                if (i < m && oldTokens[i] === newTokens[j]) break;
                added.push(newTokens[j]);
                j++;
            }

            if (removed.length > 0) {
                resultParts.push(`<s>${removed.join(' ')}</s>`);
            }
            if (added.length > 0) {
                resultParts.push(`<span style="color:${redColor};">${added.join(' ')}</span>`);
            }
        }
    }

    return resultParts.join(' ');
}

/**
 * Xây dựng dòng đã highlight diff giữa dòng cũ và dòng mới
 */
function buildInlineWordDiff(oldLine, newLine, redColor, greenColor) {
    const leadingSpaces = newLine.match(/^\s*/)[0];
    const oldPlain = stripHtmlTags(oldLine).trim();
    const newPlain = stripHtmlTags(newLine).trim();

    const oldHasBullet = /^\*\s+/.test(oldPlain);
    const newHasBullet = /^\*\s+/.test(newPlain);
    const bulletPrefix = newHasBullet ? '* ' : '';

    const oldBody = oldHasBullet ? oldPlain.replace(/^\*\s+/, '') : oldPlain;
    const newBody = newHasBullet ? newPlain.replace(/^\*\s+/, '') : newPlain;

    const diffBody = diffWordsInline(oldBody, newBody, redColor, greenColor);
    return `${leadingSpaces}${bulletPrefix}${diffBody}`;
}

/**
 * So sánh nội dung cấu hình cũ (cột AU) và nội dung mới
 */
function highlightDiffConfigMessage(oldMessage, newMessage) {
    const cleanOld = String(oldMessage || '').trim();
    const cleanNew = String(newMessage || '').trim();

    if (!cleanOld) {
        return cleanNew;
    }

    const redColor = "#D9534F";
    const greenColor = "#2E9E66";

    const oldLines = cleanOld.split('\n').map(l => l.trim()).filter(l => l.length > 0);
    const newLines = cleanNew.split('\n');
    const newTrimmedSet = new Set(newLines.map(l => l.trim()).filter(l => l.length > 0));

    const oldEntries = oldLines.map((oLine, idx) => {
        const plain = stripHtmlTags(oLine);
        return {
            line: oLine,
            plain: plain,
            key: getLineMatchKey(plain),
            used: false,
            index: idx
        };
    });

    newLines.forEach(nLine => {
        const trimmed = nLine.trim();
        if (!trimmed) return;
        const exactMatch = oldEntries.find(item => !item.used && item.line === trimmed);
        if (exactMatch) {
            exactMatch.used = true;
        }
    });

    const resultLines = newLines.map(nLine => {
        const trimmed = nLine.trim();
        if (!trimmed) return nLine;

        if (oldLines.includes(trimmed)) {
            return nLine;
        }

        const plainNew = stripHtmlTags(trimmed);
        const keyNew = getLineMatchKey(plainNew);

        if (keyNew) {
            const matchedOld = oldEntries.find(
                item => !item.used && item.key === keyNew && !newTrimmedSet.has(item.line)
            );
            if (matchedOld) {
                matchedOld.used = true;
                return buildInlineWordDiff(matchedOld.line, nLine, redColor, greenColor);
            }
        }

        if (plainNew.startsWith('Ngày ')) {
            const matchedOldDay = oldEntries.find(
                item => !item.used && item.plain.startsWith('Ngày ') && !newTrimmedSet.has(item.line)
            );
            if (matchedOldDay) {
                matchedOldDay.used = true;
                return buildInlineWordDiff(matchedOldDay.line, nLine, redColor, greenColor);
            }
        }

        const leadingSpaces = nLine.match(/^\s*/)[0];
        const bulletMatch = plainNew.match(/^(\*\s+)(.+)$/);
        if (bulletMatch) {
            return `${leadingSpaces}${bulletMatch[1]}<span style="color:${redColor};">${bulletMatch[2]}</span>`;
        }
        return `${leadingSpaces}<span style="color:${redColor};">${plainNew}</span>`;
    });

    return resultLines.join('\n');
}

/**
 * Gửi tin nhắn qua Webhook Teams
 */
function sendTeamMessage(message, email = "", groupName = "", mention = [], maxRetries = MAX_RETRIES, retryDelay = RETRY_DELAY) {
    const webhookUrl = (typeof WEB_HOOK_URL_SEND_TEAMS_MESSAGE !== 'undefined' && WEB_HOOK_URL_SEND_TEAMS_MESSAGE)
        ? WEB_HOOK_URL_SEND_TEAMS_MESSAGE
        : (typeof WEBHOOK_URL !== 'undefined' ? WEBHOOK_URL : '');

    if (!webhookUrl) {
        throw new Error("Chưa cấu hình webhook gửi tin nhắn Teams (WEB_HOOK_URL_SEND_TEAMS_MESSAGE)");
    }

    let attempt = 0;
    do {
        attempt++;
        try {
            const payload = {
                "text": message,
                "title": "webhook send",
                "type": "mrkdwn",
                "toEmail": email || "hatv@edmicro.vn",
                "toGroupChat": groupName,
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

            const response = UrlFetchApp.fetch(webhookUrl, options);
            const code = response.getResponseCode();

            Logger.log(`Response code: ${code} (Lần ${attempt})`);

            if (code >= 200 && code < 300) {
                Logger.log(`✅ Gửi thành công đến ${groupName || email} sau ${attempt} lần thử`);
                return true;
            } else {
                throw new Error(`HTTP Error ${code}: ${response.getContentText()}`);
            }

        } catch (e) {
            Logger.log(`❌ Lần ${attempt}/${maxRetries} thất bại: ${e.message}`);

            if (attempt < maxRetries) {
                Utilities.sleep(retryDelay);
            } else {
                Logger.log(`🚨 Đã thử ${maxRetries} lần nhưng vẫn thất bại.`);
                throw new Error(`Không thể gửi thông báo sau ${maxRetries} lần thử: ${e.message}`);
            }
        }
    } while (attempt < maxRetries);

    return false;
}

/**
 * 3. Trích xuất và định dạng danh sách thời gian kết thúc bài thi cho cột K:
 * - Format mỗi dòng: MON, dd/MM/yyyy HH:mm:ss, testId
 * - Sắp xếp tăng dần theo thời gian kết thúc (endTime)
 */
function formatExamEndTimesForColK(examData) {
    if (!examData || !Array.isArray(examData.examDates)) {
        return "";
    }

    const tz = "GMT+7";
    const items = [];

    for (const dateItem of examData.examDates) {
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
                testId: testId
            });
        }
    }

    // Sắp xếp tăng dần theo giờ kết thúc
    items.sort((a, b) => a.endTimestamp - b.endTimestamp);

    return items
        .map(item => `${item.subjectCode}, ${item.endTimeStr}, ${item.testId}`)
        .join('\n');
}

/**
 * Hẹn lịch gọi lại trigger kiểm tra trạng thái báo cáo sau 15 phút (khi status = 409)
 */
function rescheduleExamReportTriggerAfter15Mins(task) {
    const props = PropertiesService.getScriptProperties();
    const tz = "GMT+7";
    const nextRunTime = new Date(Date.now() + 15 * 60 * 1000);

    const newTrigger = ScriptApp.newTrigger(EXAM_REPORT_TRIGGER_HANDLER)
        .timeBased()
        .at(nextRunTime)
        .create();

    const nextPayload = {
        ...task,
        scheduledAt: Utilities.formatDate(nextRunTime, tz, "dd/MM/yyyy HH:mm:ss")
    };

    props.setProperty(
        EXAM_REPORT_PROP_PREFIX + newTrigger.getUniqueId(),
        JSON.stringify(nextPayload)
    );

    Logger.log(`⏳ Môn ${task.subjectCode} chưa sẵn sàng (is_ready: false). Đã hẹn check lại sau 15 phút lúc ${nextPayload.scheduledAt}`);
}

/**
 * Gọi API lấy dữ liệu chi tiết báo cáo của 1 môn:
 * GET http://54.179.87.223/api/v2/bao-cao/<examId>?schoolId=<schoolId>&testId=<testId>
 */
function getExamDetailedReportData(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const url = `${baseUrl}/${encodeURIComponent(examId)}?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
    const options = {
        method: "get",
        headers: {
            "Accept": "*/*",
            "X-Api-Token": apiToken
        },
        muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const code = response.getResponseCode();
    const text = response.getContentText();

    if (code < 200 || code >= 300) {
        throw new Error(`Không thể lấy chi tiết báo cáo (${code}): ${text}`);
    }

    return JSON.parse(text);
}

/**
 * Định dạng thời gian làm bài từ số giây sang "X giờ Y phút Z giây" hoặc "Y phút Z giây"
 */
function formatDurationVietnamese(totalSeconds) {
    const sec = Math.max(0, Math.floor(Number(totalSeconds) || 0));
    const hours = Math.floor(sec / 3600);
    const minutes = Math.floor((sec % 3600) / 60);
    const seconds = sec % 60;

    if (hours > 0) {
        return `${hours} giờ ${minutes} phút ${seconds} giây`;
    }
    return `${minutes} phút ${seconds} giây`;
}

/**
 * Lấy ngày thi định dạng dd/MM/yyyy từ ô ngày thi trên sheet "Theo dõi" hoặc từ exam_date của API
 */
function resolveReportFileDateStr(rawCellDate, apiExamDate) {
    const tz = "GMT+7";
    if (rawCellDate instanceof Date && !isNaN(rawCellDate.getTime())) {
        return Utilities.formatDate(rawCellDate, tz, "dd/MM/yyyy");
    }

    const str = String(rawCellDate || '').trim();
    if (str) {
        const dmyMatch = str.match(/(\d{1,2}\/\d{1,2}\/\d{4})/);
        if (dmyMatch) {
            const parts = dmyMatch[1].split('/');
            return `${parts[0].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[2]}`;
        }
    }

    if (apiExamDate) {
        const ymdMatch = String(apiExamDate).match(/^(\d{4})-(\d{2})-(\d{2})/);
        if (ymdMatch) {
            return `${ymdMatch[3]}/${ymdMatch[2]}/${ymdMatch[1]}`;
        }
    }

    return Utilities.formatDate(new Date(), tz, "dd/MM/yyyy");
}

/**
 * Tạo (nếu chưa có) hoặc mở lại file báo cáo lưu trữ dùng chung cho tất cả các môn của dòng trên sheet "Theo dõi"
 * Tên file: Onluyen-BC Thi_<Tên trường>_Khối <XX>_<dd/MM/yyyy> (lưu trữ)
 */
function getOrCreateExamReportSpreadsheet(followSheet, rowIndex, rowValues, apiExamDate) {
    const existingLink = String(rowValues[COL_FOLLOW_EXAMS.FILE_BAO_CAO_LUU_TRU] || '').trim();
    const existingId = extractSpreadsheetId(existingLink);

    if (existingId) {
        return SpreadsheetApp.openById(existingId);
    }

    const templateId = extractSpreadsheetId(rowValues[COL_FOLLOW_EXAMS.ID_FILE_TEMPLATE_BC]);
    if (!templateId) {
        throw new Error(`Dòng ${rowIndex}: Cột AG (ID file template BC) đang trống hoặc không hợp lệ.`);
    }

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
    const templateFile = DriveApp.getFileById(templateId);

    const copiedFile = templateFile.makeCopy(newFileName, targetFolder);
    copiedFile.moveTo(targetFolder);

    // Cấp quyền Editor cho Service Account nếu cần đồng bộ
    try {
        copiedFile.addEditor("zalo-bot@zalo-bot-504707.iam.gserviceaccount.com");
    } catch (e) {}

    const fileUrl = copiedFile.getUrl();
    followSheet.getRange(rowIndex, COL_FOLLOW_EXAMS.FILE_BAO_CAO_LUU_TRU + 1).setValue(fileUrl);
    SpreadsheetApp.flush();

    return SpreadsheetApp.openById(copiedFile.getId());
}

/**
 * 1. Đổ danh sách học sinh từ File TK (Cột AJ hoặc Cột AK) vào sheet "Danh sách HS" của file báo cáo
 *    - Lọc đúng theo Khối (cột H trên sheet Theo dõi, VD: "12" -> "Lớp 12")
 *    - Giữ nguyên công thức cột H ("Không thi") và các cột điểm từ cột I trở đi trên template
 */
function populateStudentListFromAccountFile(reportSs, rowValues) {
    const stdSheet = reportSs.getSheetById(Number(REPORT_STD_LIST_SHEET_ID)) || reportSs.getSheetByName("Danh sách HS");
    if (!stdSheet) return;

    const colAKIdx = (typeof COL_FOLLOW_EXAMS.URL_FILE_TK !== 'undefined') ? COL_FOLLOW_EXAMS.URL_FILE_TK : 36;
    const colAJIdx = (typeof COL_FOLLOW_EXAMS.ID_FILE_TK !== 'undefined') ? COL_FOLLOW_EXAMS.ID_FILE_TK : 35;
    const tkRaw = String(rowValues[colAKIdx] || rowValues[colAJIdx] || '').trim();

    const accFileId = extractSpreadsheetId(tkRaw);
    if (!accFileId) {
        Logger.log("⚠️ Không tìm thấy ID/URL File TK ở cột AJ hoặc AK.");
        return;
    }

    const accSs = SpreadsheetApp.openById(accFileId);
    const accSheet = accSs.getSheetByName(ACC_SHEET_NAME) || accSs.getSheets()[0];
    if (!accSheet) return;

    const accLastRow = accSheet.getLastRow();
    if (accLastRow < 7) return;

    const accData = accSheet.getRange(7, 1, accLastRow - 6, 7).getValues();
    let khoiStr = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').replace(/khối/i, '').trim();
    if (khoiStr.startsWith('0') && khoiStr.length > 1) {
        khoiStr = khoiStr.replace(/^0+/, '');
    }

    let filteredAccData = accData;
    if (khoiStr) {
        const targetClassName = 'Lớp ' + khoiStr;
        const matched = accData.filter(r => String(r[4] || '').trim().toLowerCase() === targetClassName.toLowerCase());
        if (matched.length > 0) {
            filteredAccData = matched;
        }
    }

    const oldLastRow = stdSheet.getLastRow();
    if (oldLastRow >= 3) {
        stdSheet.getRange(3, 1, oldLastRow - 2, 7).clearContent();
    }

    if (filteredAccData.length > 0) {
        stdSheet.getRange(3, 1, filteredAccData.length, 7).setValues(filteredAccData);
    }
}

/**
 * 2. Đồng bộ 3 sheet tổng hợp ("Danh sách HS", "Phổ điểm các môn", "Thống kê") trên file lưu trữ (cột AO)
 *    Giữ nguyên toàn bộ công thức gốc của template (chỉ thay 'Bài thi Temp' -> tên sheet môn & gắn XLOOKUP/HYPERLINK)
 */
function syncReportSummarySheetsFromTemplate(reportSs, rowValues) {
    // Bước 1: Đảm bảo "Danh sách HS" luôn có đủ danh sách học sinh từ File TK (cột AK / AJ)
    populateStudentListFromAccountFile(reportSs, rowValues);

    const stdSheet = reportSs.getSheetById(Number(REPORT_STD_LIST_SHEET_ID)) || reportSs.getSheetByName("Danh sách HS");
    const summarySheet = reportSs.getSheetById(Number(REPORT_SUMMARY_SHEET_ID)) || reportSs.getSheetByName("Thống kê");
    const distSheet = reportSs.getSheetById(Number(PD_GID)) || reportSs.getSheetByName("Phổ điểm các môn");

    const excludedNames = new Set(["Thống kê", "Danh sách HS", "Phổ điểm các môn", "Bài thi Temp"]);
    const subjectSheets = reportSs.getSheets().filter(sh => !excludedNames.has(sh.getName()));
    if (subjectSheets.length === 0) return;

    // Tiêu đề sheet Thống kê (ô A1)
    if (summarySheet) {
        const schoolName = String(rowValues[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim();
        const khoiRaw = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').trim();
        const classBlock = khoiRaw ? (khoiRaw.toLowerCase().startsWith('khối') ? khoiRaw : `Khối ${khoiRaw}`) : '';
        summarySheet.getRange('A1').setValue(`THI KHẢO SÁT ${classBlock} TRƯỜNG ${schoolName}`.replace(/\s+/g, ' ').trim());
        summarySheet.getRange('A4:B20').clearContent();
    }

    // Nếu số môn > 2, nhân bản khối mẫu 33 dòng trên "Phổ điểm các môn" và cụm 3 cột trên "Thống kê"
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

    // Cập nhật từng môn vào: "Phổ điểm các môn", "Thống kê", và "Danh sách HS"
    subjectSheets.forEach((sh, index) => {
        const newSheetName = sh.getName();
        const subjectName = newSheetName.replace(/^Bài thi\s+/i, '').trim();
        const gid = sh.getSheetId();
        const targetRow = 3 + 33 * index;

        // A. Sheet "Phổ điểm các môn": Chỉ cần gán tên sheet vào B3, B36... (các công thức INDIRECT & Điểm TB tự chạy)
        if (distSheet) {
            distSheet.getRange(targetRow, 2).setValue(newSheetName);
        }

        // B. Sheet "Thống kê": Cập nhật HYPERLINK cột A, B và cụm 3 cột thống kê bên phải (9 + index*3)
        if (summarySheet) {
            const summaryRow = 4 + index;
            const participantCol = 9 + index * 3;
            const averageScoreCol = 11 + index * 3;

            summarySheet.getRange(summaryRow, 1).setFormula(`=HYPERLINK("#gid=${gid}"; "${newSheetName}")`);
            summarySheet.getRange(summaryRow, 2).setFormula(`=HYPERLINK("#gid=${PD_GID}&range=C${targetRow}"; "PĐ ${subjectName}")`);
            summarySheet.getRange(2, participantCol).setValue(newSheetName);
            summarySheet.getRange(5, participantCol).setFormula(`=ARRAYFORMULA(IF(E5:E=""; ""; IFERROR(COUNTIFS('${newSheetName}'!$E:$E; E5:E); 0)))`);
            summarySheet.getRange(4, averageScoreCol).setFormula(`=IFERROR(ROUND(AVERAGE('${newSheetName}'!$K:$K);2);"")`);

            const oldFormula = summarySheet.getRange(5, averageScoreCol).getFormula();
            if (oldFormula) {
                summarySheet.getRange(5, averageScoreCol).setFormula(oldFormula.replace(/'Bài thi Temp'/g, `'${newSheetName}'`));
            }
        }

        // C. Sheet "Danh sách HS": Gắn công thức XLOOKUP theo tài khoản từ cột I (cột 9) trở đi
        if (stdSheet) {
            const examStdListCol = 9 + index;
            if (stdSheet.getMaxColumns() < examStdListCol) {
                stdSheet.insertColumnsAfter(stdSheet.getMaxColumns(), examStdListCol - stdSheet.getMaxColumns());
            }
            stdSheet.getRange(2, examStdListCol).setFormula(
                `={ "${newSheetName}"; ARRAYFORMULA(XLOOKUP($G$3:$G;'${newSheetName}'!$C:$C;'${newSheetName}'!K:K;"")) }`
            );
        }
    });
}

/**
 * Tạo hoặc cập nhật sheet "Bài thi <Tên môn>" trong file báo cáo lưu trữ:
 * - Nhân bản từ sheet "Bài thi Temp"
 * - Gộp các câu con có cùng question_id (VD: Câu 13a, 13b, 13c, 13d -> gộp thành "Câu 13" ở dòng 5)
 * - Tính tỷ lệ % đúng từng câu ở dòng 4 (ô L4 trở đi)
 * - Đổ danh sách học sinh & tô màu đáp án Đ (xanh), S (đỏ), B (vàng) từ dòng 6
 */
function buildSubjectReportSheet(reportSs, reportData, rowValues) {
    const tests = Array.isArray(reportData.tests) ? reportData.tests : [];
    if (tests.length === 0) {
        throw new Error("Response chi tiết báo cáo không có dữ liệu mảng tests.");
    }

    const testObj = tests[0];
    const subjectName = String(testObj.subject_name || testObj.subject_code || 'Môn thi').trim();
    const targetSheetName = `Bài thi ${subjectName}`;

    const tempSheet = reportSs.getSheetById(Number(REPORT_TEMP_SHEET_ID)) || reportSs.getSheetByName("Bài thi Temp");
    if (!tempSheet) {
        throw new Error('Không tìm thấy sheet mẫu "Bài thi Temp" trong file template BC.');
    }

    const existingSubjectSheet = reportSs.getSheetByName(targetSheetName);
    if (existingSubjectSheet) {
        reportSs.deleteSheet(existingSubjectSheet);
    }

    const sheet = tempSheet.copyTo(reportSs);
    sheet.setName(targetSheetName);
    reportSs.setActiveSheet(sheet);
    reportSs.moveActiveSheet(reportSs.getNumSheets());

    const columnsMeta = Array.isArray(testObj.columns) ? testObj.columns : [];
    const students = Array.isArray(testObj.students) ? testObj.students : [];
    const numQuestions = columnsMeta.length;
    const numStudents = students.length;

    sheet.getRange("B2").setValue(targetSheetName);
    sheet.getRange("I2").setValue(numStudents);

    if (numStudents > 0) {
        sheet.getRange("I3").setFormula(`=AVERAGE(K6:K${5 + numStudents})`);
    } else {
        sheet.getRange("I3").setValue(0);
    }

    if (numQuestions > 0) {
        const startCol = 12;
        const requiredMaxCol = startCol + numQuestions - 1;
        const currentMaxCol = sheet.getMaxColumns();
        if (currentMaxCol < requiredMaxCol) {
            sheet.insertColumnsAfter(currentMaxCol, requiredMaxCol - currentMaxCol);
        }

        sheet.getRange(3, startCol).setValue("Tỉ lệ đúng từng câu")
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
                for (let k = idx + 1; k <= endIdx; k++) {
                    row5Labels.push("");
                }
                mergeGroups.push({
                    startCol: startCol + idx,
                    numCols: endIdx - idx + 1
                });
            } else {
                row5Labels.push(String(colItem.label || '').trim());
            }

            idx = endIdx + 1;
        }

        const row5Range = sheet.getRange(5, startCol, 1, numQuestions);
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
            const colLetter = columnIndexToLetter(startCol + c);
            if (numStudents > 0) {
                row4Formulas.push(`=COUNTIF(${colLetter}6:${colLetter}${5 + numStudents};"Đ")/${numStudents}`);
            } else {
                row4Formulas.push("0");
            }
        }

        const row4Range = sheet.getRange(4, startCol, 1, numQuestions);
        if (numStudents > 0) {
            row4Range.setFormulas([row4Formulas]);
        } else {
            row4Range.setValues([row4Formulas]);
        }
        row4Range.setNumberFormat("0%")
            .setFontWeight("bold")
            .setHorizontalAlignment("center")
            .setVerticalAlignment("middle")
            .setBorder(true, true, true, true, true, true);
    }

    if (numStudents > 0) {
        const totalCols = 10 + numQuestions;
        const tableRows = [];
        const answerBgColors = [];

        for (let sIdx = 0; sIdx < numStudents; sIdx++) {
            const st = students[sIdx];
            const rowArr = [
                sIdx + 1,
                st.user_name || "",
                st.display_name || st.class_id || "",
                "", // Cột E (Lớp): sẽ gán công thức XLOOKUP theo tài khoản ở sheet "Danh sách HS"
                Number(st.question_count || 0),
                Number(st.correct_count || 0),
                Number(st.incorrect_count || 0),
                Number(st.skip_count || 0),
                formatDurationVietnamese(st.duration_seconds),
                Number(st.score !== undefined ? st.score : 0)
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

        // Gắn công thức XLOOKUP cột E (Lớp) từ sheet "Danh sách HS" theo Tài khoản ở cột C
        const classFormulas = Array.from({ length: numStudents }, (_, idx) => [
            `=IF(C${6 + idx}="";"";XLOOKUP(C${6 + idx};'Danh sách HS'!$G$3:$G;'Danh sách HS'!$F$3:$F;""))`
        ]);
        sheet.getRange(6, 5, numStudents, 1).setFormulas(classFormulas);

        sheet.getRange(6, 2, numStudents, 1).setHorizontalAlignment("center");
        sheet.getRange(6, 5, numStudents, 5).setHorizontalAlignment("center");
        sheet.getRange(6, 10, numStudents, 1).setHorizontalAlignment("right");
        sheet.getRange(6, 11, numStudents, 1).setNumberFormat("0.00").setHorizontalAlignment("right");

        if (numQuestions > 0) {
            sheet.getRange(6, 12, numStudents, numQuestions)
                .setBackgrounds(answerBgColors)
                .setHorizontalAlignment("center")
                .setFontWeight("bold");
        }
    }

    if (rowValues) {
        syncReportSummarySheetsFromTemplate(reportSs, rowValues);
    }

    SpreadsheetApp.flush();
    return testObj.subject_code || "";
}

/**
 * Chuyển đổi chỉ số cột 1-based sang chữ cái cột (VD: 12 -> L, 27 -> AA)
 */
function columnIndexToLetter(colIndex) {
    let temp = colIndex;
    let letter = "";
    while (temp > 0) {
        let rem = (temp - 1) % 26;
        letter = String.fromCharCode(65 + rem) + letter;
        temp = Math.floor((temp - rem - 1) / 26);
    }
    return letter;
}

/**
 * Ghi nối tiếp subject_code vào cột W trên sheet "Theo dõi" (VD: "TOAN, SINH")
 */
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

/**
 * Xóa các trigger kiểm tra báo cáo cũ của cùng examId và dọn property mồ côi
 */
function cleanupExistingReportTriggersForExam(examId) {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const triggers = ScriptApp.getProjectTriggers();
    const activeTriggerIds = new Set(triggers.map(t => t.getUniqueId()));

    for (const key of Object.keys(allProps)) {
        if (key.startsWith(EXAM_REPORT_PROP_PREFIX)) {
            const trigId = key.slice(EXAM_REPORT_PROP_PREFIX.length);
            if (!activeTriggerIds.has(trigId)) {
                props.deleteProperty(key);
            }
        }
    }

    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() !== EXAM_REPORT_TRIGGER_HANDLER) continue;

        const trigId = trigger.getUniqueId();
        const propKey = EXAM_REPORT_PROP_PREFIX + trigId;
        const rawData = allProps[propKey];

        if (rawData) {
            try {
                const parsed = JSON.parse(rawData);
                if (String(parsed.examId) === String(examId)) {
                    ScriptApp.deleteTrigger(trigger);
                    props.deleteProperty(propKey);
                }
            } catch (e) {}
        }
    }
}

/**
 * Xóa trigger báo cáo theo triggerUid
 */
function deleteScheduledReportTrigger(triggerUid) {
    if (!triggerUid) return;
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(EXAM_REPORT_PROP_PREFIX + triggerUid);
    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getUniqueId() === triggerUid) {
            ScriptApp.deleteTrigger(t);
        }
    });
}

/**
 * Tạo trigger chạy sau thời gian kết thúc bài thi đúng 1 tiếng (+60 phút) đọc từ cột K
 */
function scheduleExamReportTriggersFromColK(followSheetName, followRowIndex, examId, colKContent) {
    cleanupExistingReportTriggersForExam(examId);

    const text = String(colKContent || '').trim();
    if (!text) return 0;

    const props = PropertiesService.getScriptProperties();
    const now = new Date();
    const tz = "GMT+7";
    const lines = text.split('\n').map(l => l.trim()).filter(l => l.length > 0);
    let scheduledCount = 0;

    for (const line of lines) {
        const parts = line.split(',').map(p => p.trim());
        if (parts.length < 3) continue;

        const subjectCode = parts[0];
        const endDate = parseStartTimeFromCellRange(parts[1]);
        const testId = parts[2];
        if (!endDate || !testId) continue;

        const triggerTime = new Date(endDate.getTime() + 60 * 60 * 1000);
        if (triggerTime.getTime() <= now.getTime()) continue;

        const trigger = ScriptApp.newTrigger(EXAM_REPORT_TRIGGER_HANDLER)
            .timeBased()
            .at(triggerTime)
            .create();

        props.setProperty(
            EXAM_REPORT_PROP_PREFIX + trigger.getUniqueId(),
            JSON.stringify({
                followSheetName: followSheetName,
                followRowIndex: Number(followRowIndex),
                examId: String(examId),
                subjectCode: subjectCode,
                testId: testId,
                scheduledAt: Utilities.formatDate(triggerTime, tz, "dd/MM/yyyy HH:mm:ss")
            })
        );
        scheduledCount++;
    }
    return scheduledCount;
}

/**
 * Tạo bản sao chỉ giữ giá trị (Paste Values - Ctrl+Shift+V) từ file lưu trữ (cột AO)
 * vào thư mục ID_FOLDER_REPORT_DOWNLOAD_MANAGER và cập nhật link vào cột AP.
 * Nếu cột AP đã có link/file cũ thì xóa bỏ trước khi tạo bản mới.
 */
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

    // Xóa cột/dòng thừa của các môn chưa thi trên bản tải về (AP) giống luồng cũ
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

    // Paste values toàn bộ các sheet
    for (const sh of valueOnlySs.getSheets()) {
        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();
        if (lastRow > 0 && lastCol > 0) {
            const fullRange = sh.getRange(1, 1, lastRow, lastCol);
            fullRange.copyTo(fullRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
        }
    }

    // Xóa sheet "Bài thi Temp" khỏi bản tải về (cột AP)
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

/**
 * Gọi API lấy dữ liệu báo cáo sử dụng của 1 môn:
 * GET http://54.179.87.223/api/v2/bao-cao/<examId>/su-dung?schoolId=<schoolId>&testId=<testId>
 */
function getExamUsageReportData(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const url = `${baseUrl}/${encodeURIComponent(examId)}/su-dung?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
    const response = UrlFetchApp.fetch(url, {
        method: "get",
        headers: {
            "Accept": "*/*",
            "X-Api-Token": apiToken
        },
        muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    const text = response.getContentText();

    if (code < 200 || code >= 300) {
        throw new Error(`API /su-dung trả lỗi (${code}): ${text}`);
    }

    const json = JSON.parse(text);
    if (json.status !== undefined && Number(json.status) !== 200) {
        throw new Error(`API /su-dung chưa sẵn sàng (status ${json.status}): ${json.message || text}`);
    }

    return json;
}

/**
 * Tạo (nếu chưa có) hoặc mở lại file Báo cáo sử dụng (Cột AM = Url, Cột AN = ID)
 * Copy từ TEMPLATE_FILE_DOWNLOAD_REPORT vào thư mục ID_FOLDER_REPORT_DOWNLOAD_MANAGER
 */
function getOrCreateUsageReportSpreadsheet(followSheet, rowIndex, rowValues) {
    const colAMIdx = (typeof COL_FOLLOW_EXAMS.URL_FILE_BC_TAI_VE !== 'undefined') ? COL_FOLLOW_EXAMS.URL_FILE_BC_TAI_VE : 38;
    const colANIdx = (typeof COL_FOLLOW_EXAMS.ID_FILE_BC_TAI_VE !== 'undefined') ? COL_FOLLOW_EXAMS.ID_FILE_BC_TAI_VE : 39;

    const existingId = extractSpreadsheetId(rowValues[colANIdx]) || extractSpreadsheetId(rowValues[colAMIdx]);
    if (existingId) {
        return SpreadsheetApp.openById(existingId);
    }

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
 * Thêm/cập nhật sheet môn học vào file Báo cáo sử dụng (Cột AM/AN) từ response API /su-dung:
 * - Nhân bản tab "Template", đặt tên "<subject_name>-<test_id>"
 * - Cột A..L (12 cột): STT, Tài khoản, Họ tên, Trường, Lớp, Tổng câu, Đúng, Sai, Bỏ qua, Thời gian, Điểm, Link bài làm
 * - Từ cột M (cột 13): mỗi câu chiếm đúng 2 cột liền nhau (HS chọn | Kết quả), không cách cột nào
 * - Xóa sạch các cột thừa sau câu cuối cùng
 */
function buildUsageReportSubjectSheet(usageSs, usageData) {
    const tests = Array.isArray(usageData.tests) ? usageData.tests : [];
    if (tests.length === 0) return;

    const testObj = tests[0];
    const subjectName = String(testObj.subject_name || 'Môn thi').trim();
    const testId = String(testObj.test_id || '').trim();
    const targetSheetName = testId ? `${subjectName}-${testId}` : subjectName;

    const templateSheet = usageSs.getSheetByName("Template") || usageSs.getSheets()[0];
    if (!templateSheet) {
        throw new Error('Không tìm thấy tab "Template" trong file TEMPLATE_FILE_DOWNLOAD_REPORT.');
    }

    const oldSheet = usageSs.getSheetByName(targetSheetName);
    if (oldSheet) {
        usageSs.deleteSheet(oldSheet);
    }

    const sheet = templateSheet.copyTo(usageSs);
    sheet.setName(targetSheetName);
    sheet.showSheet();
    usageSs.setActiveSheet(sheet);
    usageSs.moveActiveSheet(usageSs.getNumSheets());

    // Điền thông tin đầu trang (A1:D1, A2:D2, A3:D3)
    sheet.getRange("A1").setValue(testObj.title || `${subjectName} - ${testObj.grade_id || ''}`);
    sheet.getRange("A2").setValue(`Thời gian: ${testObj.time_range || ''} (${testObj.duration_text || ''})`.trim());
    sheet.getRange("A3").setValue(`${testObj.summary || ''} | Dữ liệu lúc: ${testObj.data_at || ''}`.replace(/^\s*\|\s*/, '').trim());

    // Ghi tiêu đề 12 cột cố định A5:L5 (không còn cột trống M)
    const fixedHeaders = ["STT", "Tài khoản", "Họ và tên", "Trường", "Lớp", "Tổng câu hỏi", "Đúng", "Sai", "Bỏ qua", "Thời gian làm bài", "Điểm", "Link bài làm"];
    sheet.getRange(5, 1, 1, 12).setValues([fixedHeaders]);

    const columnsMeta = Array.isArray(testObj.columns) ? testObj.columns : [];
    const students = Array.isArray(testObj.students) ? testObj.students : [];
    const numQuestions = columnsMeta.length;
    const numStudents = students.length;

    const startQCol = 13; // Bắt đầu ngay từ cột M (cột 13)
    const totalUsedCols = 12 + numQuestions * 2;

    if (numQuestions > 0) {
        if (sheet.getMaxColumns() < totalUsedCols) {
            sheet.insertColumnsAfter(sheet.getMaxColumns(), totalUsedCols - sheet.getMaxColumns());
        }

        // Gỡ gộp và xóa nội dung vùng câu hỏi cũ từ cột M đến hết bảng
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

    // Xóa toàn bộ các cột thừa ở sau câu cuối cùng
    const currentMaxCols = sheet.getMaxColumns();
    if (currentMaxCols > totalUsedCols) {
        sheet.deleteColumns(totalUsedCols + 1, currentMaxCols - totalUsedCols);
    }

    // Xóa khung viền trống có sẵn từ dòng 7 trở xuống của template trước khi đổ dữ liệu thật
    if (sheet.getMaxRows() >= 7) {
        sheet.getRange(7, 1, sheet.getMaxRows() - 6, totalUsedCols).clearContent().setBorder(false, false, false, false, false, false);
    }

    // Đổ dữ liệu học sinh từ dòng 7
    if (numStudents > 0) {
        const rowsData = [];
        const linkFormulas = [];

        for (let s = 0; s < numStudents; s++) {
            const st = students[s];
            const rowArr = new Array(totalUsedCols).fill("");

            rowArr[0] = s + 1;
            rowArr[1] = st.user_name || "";
            rowArr[2] = st.display_name || "";
            rowArr[3] = st.school_name || "";
            rowArr[4] = st.class_name || "";
            rowArr[5] = Number(st.question_count || 0);
            rowArr[6] = Number(st.correct_count || 0);
            rowArr[7] = Number(st.incorrect_count || 0);
            rowArr[8] = Number(st.skip_count || 0);
            rowArr[9] = formatDurationVietnamese(st.duration_seconds);
            rowArr[10] = Number(st.score !== undefined ? st.score : 0);
            rowArr[11] = st.review_url ? "Xem tại đây" : "";

            linkFormulas.push([st.review_url ? `=HYPERLINK("${st.review_url}"; "Xem tại đây")` : ""]);

            const ansArr = Array.isArray(st.answers) ? st.answers : [];
            for (let q = 0; q < numQuestions; q++) {
                const ansObj = ansArr[q] || {};
                const baseIdx = 12 + q * 2; // Ghi ngay từ index 12 (cột M)
                rowArr[baseIdx] = ansObj.student_answer !== undefined && ansObj.student_answer !== null ? String(ansObj.student_answer) : "";
                rowArr[baseIdx + 1] = ansObj.result !== undefined && ansObj.result !== null ? String(ansObj.result) : "";
            }

            rowsData.push(rowArr);
        }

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

/**
 * 2. Mở modal Form "Update BC theo môn" từ Menu
 */
function showUpdateReportBySubjectForm() {
    const html = HtmlService.createHtmlOutputFromFile('UpdateReportBySubjectForm')
        .setWidth(460)
        .setHeight(330);
    SpreadsheetApp.getUi().showModalDialog(html, 'Update BC theo môn');
}

/**
 * 3. Lấy danh sách kỳ thi (Cột B) và các môn thi đã tách (Cột G) để đổ vào SelectBox trên Form
 */
function getExamListForSubjectReportUpdate() {
    const mainSs = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = typeof FOLLOW_EXAMS_SHEET_NAME !== 'undefined' ? FOLLOW_EXAMS_SHEET_NAME : 'Theo dõi';
    const followSheet = mainSs.getSheetByName(sheetName);
    if (!followSheet) {
        throw new Error(`Không tìm thấy sheet "${sheetName}".`);
    }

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

        const schoolId = String(row[colCIdx] || '').trim();
        const khoi = String(row[colHIdx] || '').trim();
        const rawSubjects = String(row[colGIdx] || '').trim();

        const subjects = rawSubjects
            ? Array.from(new Set(rawSubjects.split(',').map(s => s.trim()).filter(Boolean)))
            : [];

        result.push({
            rowIndex: i + 3,
            examIdColB: examIdColB,
            schoolId: schoolId,
            khoi: khoi,
            subjects: subjects
        });
    }

    return result.reverse();
}

/**
 * 4. Tìm testId của môn thi từ Cột K (hoặc fallback từ file ID ở Cột P)
 */
function resolveSubjectTestIdForRow(rowValues, targetSubjectCode, khoiHint) {
    const normTarget = normalizeSubjectCode(targetSubjectCode);
    const colKRaw = String(rowValues[COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI] || '').trim();

    if (colKRaw) {
        const matchedLine = colKRaw
            .split('\n')
            .map(l => l.trim())
            .find(l => normalizeSubjectCode(l.split(',')[0]) === normTarget);
        if (matchedLine) {
            const parts = matchedLine.split(',').map(p => p.trim());
            if (parts[2]) return parts[2];
        }
    }

    // Fallback: đọc dòng 2 từ file ID ở cột Q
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
                    const testIdVal = String(sh.getRange(2, c + 2).getValue() || '').trim();
                    if (testIdVal) return testIdVal;
                }
            }
        }
    }

    return '';
}

/**
 * 5. Đọc danh sách thứ tự câu hỏi từ dòng 6 trở đi của môn tương ứng trong file ở Cột Q
 *    Cấu trúc mỗi block môn trên file cột Q:
 *    - Dòng 1: Tên môn (VD: TOAN ở cột A, VATLY ở cột E)
 *    - Dòng 5: Câu | ID học liệu | ID Thường
 *    - Dòng 6+: Dữ liệu từng câu
 */
function readQuestionOrderFromColQFile(colQFileLinkOrId, targetSubjectCode, khoiHint) {
    const fileId = extractSpreadsheetId(colQFileLinkOrId);
    if (!fileId) {
        throw new Error("Cột Q (Link file check đề thi) đang trống hoặc không đúng định dạng link Google Sheet.");
    }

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

            // Tìm thấy block của môn học tại colIdx (0-based):
            // colIdx + 1: Cột "Câu"
            // colIdx + 2: Cột "ID học liệu"
            // colIdx + 3: Cột "ID Thường"
            const numRows = lastRow - 5;
            const blockValues = sh.getRange(6, colIdx + 1, numRows, 3).getValues();
            const items = [];

            for (let r = 0; r < blockValues.length; r++) {
                const cau = String(blockValues[r][0] || '').trim();
                const idHocLieu = String(blockValues[r][1] || '').trim();
                const idThuong = String(blockValues[r][2] || '').trim();

                // Dừng hoặc bỏ qua nếu cả 3 ô đều trống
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

/**
 * 6. Hàm lấy báo cáo chi tiết với cờ kiemLaiThuTu=true
 */
function getExamDetailedReportDataWithRecheckOrder(examId, schoolId, testId) {
    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    const detailUrl = `${baseUrl}/${encodeURIComponent(examId)}?schoolId=${encodeURIComponent(schoolId)}&kiemLaiThuTu=true&testId=${encodeURIComponent(testId)}`;
    const response = UrlFetchApp.fetch(detailUrl, {
        method: "get",
        headers: {
            "Accept": "*/*",
            "X-Api-Token": apiToken
        },
        muteHttpExceptions: true
    });

    const resCode = response.getResponseCode();
    const resText = response.getContentText();
    if (resCode < 200 || resCode >= 300) {
        throw new Error(`API lấy chi tiết báo cáo (kiemLaiThuTu=true) trả lỗi (${resCode}): ${resText}`);
    }

    return JSON.parse(resText);
}

/**
 * 7. Hàm xử lý chính khi người dùng submit Form "Update BC theo môn":
 *    - Chuyển cột X -> "Xuất update BC"
 *    - Đọc danh sách câu hỏi từ dòng 6 của file cột Q -> gửi POST lên WEBHOOK_POST_THU_TU
 *    - Gọi API kiểm tra trạng thái -> nếu status === 200:
 *        + Gọi API lấy báo cáo với kiemLaiThuTu=true
 *        + Ghi đè sheet môn học vào file lưu trữ ở cột AO
 *        + Cập nhật lại cột W (nếu chưa có mã môn)
 *        + Xuất lại bản copy values (xóa "Bài thi Temp") sang folder tải về và gắn link cột AP
 *        + Chuyển cột X -> "Đã xuất update BC"
 */
function processUpdateReportBySubject(params) {
    const rowIndex = Number(params.rowIndex);
    const subjectCode = String(params.subjectCode || '').trim();
    if (!rowIndex || !subjectCode) {
        throw new Error("Thiếu thông tin dòng kỳ thi hoặc mã môn thi.");
    }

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

    const examIdColB = String(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI] || '').trim();
    const examIdConfigColP = String(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
    const effectiveExamId = examIdConfigColP || examIdColB;
    const schoolId = String(rowValues[COL_FOLLOW_EXAMS.ID_TRUONG] || '').trim();
    const khoi = String(rowValues[COL_FOLLOW_EXAMS.KHOI] || '').trim();
    const colQLink = String(rowValues[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();

    if (!effectiveExamId) throw new Error("Không tìm thấy ID kỳ thi (cột B / cột P).");
    if (!schoolId) throw new Error("Không tìm thấy ID trường (cột C).");

    const testId = resolveSubjectTestIdForRow(rowValues, subjectCode, khoi);
    if (!testId) {
        throw new Error(`Không tìm thấy testId của môn "${subjectCode}" ở cột K hoặc file cột Q.`);
    }

    const postOrderUrl = typeof WEBHOOK_POST_THU_TU !== 'undefined' ? String(WEBHOOK_POST_THU_TU).trim() : '';
    if (!postOrderUrl) {
        throw new Error("Chưa cấu hình WEBHOOK_POST_THU_TU trong file env.gs.");
    }

    const baseUrl = (typeof WEBHOOK_GET_BAO_CAO_TRANG_THAI !== 'undefined' && WEBHOOK_GET_BAO_CAO_TRANG_THAI)
        ? WEBHOOK_GET_BAO_CAO_TRANG_THAI.replace(/\/+$/, '')
        : 'http://54.179.87.223/api/v2/bao-cao';
    const apiToken = typeof API_TOKEN_CAU_HINH !== 'undefined' ? API_TOKEN_CAU_HINH : '';

    try {
        followSheet.getRange(rowIndex, colX1Based).setValue("Xuất update BC");
        SpreadsheetApp.flush();

        // 2. Đọc danh sách câu hỏi từ dòng 6 của file cột Q
        const questionList = readQuestionOrderFromColQFile(colQLink, subjectCode, khoi);
        const questionIds = questionList
            .map(q => String(q.id_thuong || q.question_id || '').trim())
            .filter(Boolean);

        if (questionIds.length === 0) {
            throw new Error(`Môn "${subjectCode}" trong file cột Q không có ID Thường hợp lệ từ dòng 6.`);
        }

        // 3. Gửi danh sách lên API WEBHOOK_POST_THU_TU
        const orderPayload = {
            examId: effectiveExamId,
            tests: [
                {
                    testId: testId,
                    questionIds: questionIds
                }
            ]
        };

        const postOrderRes = UrlFetchApp.fetch(postOrderUrl, {
            method: "post",
            contentType: "application/json",
            headers: {
                "Accept": "*/*",
                "X-Api-Token": apiToken
            },
            payload: JSON.stringify(orderPayload),
            muteHttpExceptions: true
        });

        const postCode = postOrderRes.getResponseCode();
        const postText = postOrderRes.getContentText();
        if (postCode < 200 || postCode >= 300) {
            throw new Error(`API gửi thứ tự (WEBHOOK_POST_THU_TU) trả lỗi (${postCode}): ${postText}`);
        }

        // 4. Gọi API kiểm tra trạng thái
        const statusUrl = `${baseUrl}/${encodeURIComponent(effectiveExamId)}/trang-thai?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(testId)}`;
        const statusRes = UrlFetchApp.fetch(statusUrl, {
            method: "get",
            headers: {
                "Accept": "*/*",
                "X-Api-Token": apiToken
            },
            muteHttpExceptions: true
        });

        const statusHttpCode = statusRes.getResponseCode();
        const statusText = statusRes.getContentText();
        let statusJson = {};
        try {
            statusJson = JSON.parse(statusText);
        } catch (e) {
            throw new Error(`Phản hồi API trạng thái không hợp lệ (HTTP ${statusHttpCode}): ${statusText}`);
        }

        const apiStatus = Number(statusJson.status !== undefined ? statusJson.status : statusHttpCode);
        if (apiStatus !== 200) {
            throw new Error(`Báo cáo môn ${subjectCode} chưa sẵn sàng hoặc không tồn tại (status: ${apiStatus} - ${statusJson.message || statusText}).`);
        }

        // 5. Status === 200 -> Call API lấy chi tiết báo cáo với kiemLaiThuTu=true
        const detailReportData = getExamDetailedReportDataWithRecheckOrder(effectiveExamId, schoolId, testId);

        // 6. Mở file lưu trữ ở cột AO (hoặc tạo nếu chưa có) và ghi đè sheet của môn vừa cập nhật
        const latestRowValues = followSheet.getRange(rowIndex, 1, 1, followLastCol).getValues()[0];
        const reportSs = getOrCreateExamReportSpreadsheet(followSheet, rowIndex, latestRowValues, detailReportData.exam_date);
        const completedSubjectCode = buildSubjectReportSheet(reportSs, detailReportData, latestRowValues) || subjectCode;

        // 6b. Cập nhật lại sheet môn tương ứng trong file Báo cáo sử dụng (cột AM / AN)
        try {
            const usageReportData = getExamUsageReportData(effectiveExamId, schoolId, testId);
            const usageSs = getOrCreateUsageReportSpreadsheet(followSheet, rowIndex, latestRowValues);
            buildUsageReportSubjectSheet(usageSs, usageReportData);
        } catch (usageErr) {
            Logger.log(`⚠️ Lỗi cập nhật báo cáo sử dụng (cột AM/AN) cho môn ${subjectCode}: ${usageErr.message}`);
        }

        // 7. Đảm bảo mã môn có mặt trong cột W
        appendSubjectCodeToColW(followSheet, rowIndex, completedSubjectCode);
        SpreadsheetApp.flush();

        // 8. Xuất lại bản copy values (xóa sheet "Bài thi Temp") vào folder tải về & cập nhật link cột AP
        exportValueOnlyReportToDownloadFolder(followSheet, rowIndex, reportSs);

        // 9. Cập nhật trạng thái cột X thành "Đã xuất update BC"
        followSheet.getRange(rowIndex, colX1Based).setValue("Đã xuất update BC");
        SpreadsheetApp.flush();

        // 10. Kiểm tra cột G & cột W khớp nhau thì đánh dấu cột AC là "Done"
        const updatedRowValues = followSheet.getRange(rowIndex, 1, 1, followLastCol).getValues()[0];
        const subjectsInColG = String(updatedRowValues[colGIndex] || '').trim();
        const subjectsInColW = String(updatedRowValues[colWIndex] || '').trim();
        if (typeof areSubjectListsMatched === 'function' && areSubjectListsMatched(subjectsInColG, subjectsInColW)) {
            followSheet.getRange(rowIndex, colAC1Based).setValue("Done");
            SpreadsheetApp.flush();
        }

        return {
            success: true,
            message: `Đã gửi ${questionIds.length} câu hỏi từ cột Q và cập nhật xong báo cáo môn ${completedSubjectCode} (Dòng ${rowIndex}).`
        };

    } catch (err) {
        followSheet.getRange(rowIndex, colX1Based).setValue("Lỗi xuất BC");
        SpreadsheetApp.flush();
        throw err;
    }
}

/**
 * Chuẩn hóa danh sách mã môn từ chuỗi phân tách dấu phẩy và kiểm tra 2 cột có chứa cùng tập môn thi không
 */
function areSubjectListsMatched(colGText, colWText) {
    const parseSet = (raw) => {
        const items = String(raw || '')
            .split(',')
            .map(s => normalizeSubjectCode(s))
            .filter(Boolean);
        return Array.from(new Set(items)).sort();
    };

    const listG = parseSet(colGText);
    const listW = parseSet(colWText);

    if (listG.length === 0 || listG.length !== listW.length) {
        return false;
    }

    return listG.every((code, idx) => code === listW[idx]);
}

/**
 * Callback Trigger sau giờ kết thúc thi 1 tiếng: kiểm tra is_ready -> xuất báo cáo & ghi cột W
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

    const currentExamId = String(rowValues[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
    const schoolId = String(rowValues[COL_FOLLOW_EXAMS.ID_TRUONG] || '').trim();
    const colKRaw = String(rowValues[COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI] || '').trim();

    const colX1Based = (typeof COL_FOLLOW_EXAMS.TT_XUAT_BC !== 'undefined') ? COL_FOLLOW_EXAMS.TT_XUAT_BC + 1 : 24;
    const colAC1Based = (typeof COL_FOLLOW_EXAMS.TRANG_THAI_TONG !== 'undefined') ? COL_FOLLOW_EXAMS.TRANG_THAI_TONG + 1 : 29;
    const colGIndex = (typeof COL_FOLLOW_EXAMS.MON_THI !== 'undefined') ? COL_FOLLOW_EXAMS.MON_THI : 6;
    const colWIndex = (typeof COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO !== 'undefined') ? COL_FOLLOW_EXAMS.MON_DA_CO_BAO_CAO : 22;

    let resolvedTestId = task.testId || '';
    if (colKRaw) {
        const matchedLine = colKRaw
            .split('\n')
            .map(l => l.trim())
            .find(l => normalizeSubjectCode(l.split(',')[0]) === normalizeSubjectCode(task.subjectCode));
        if (matchedLine) {
            const lineParts = matchedLine.split(',').map(p => p.trim());
            if (lineParts[2]) resolvedTestId = lineParts[2];
        }
    }

    const statusUrl = `${baseUrl}/${encodeURIComponent(currentExamId)}/trang-thai?schoolId=${encodeURIComponent(schoolId)}&testId=${encodeURIComponent(resolvedTestId)}`;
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
        Logger.log(`🛑 [Status ${apiStatus}] Môn ${task.subjectCode} (testId: ${resolvedTestId}) không tồn tại. Đã xóa trigger và ngừng hỏi tiếp.`);
        return;
    }

    if (apiStatus === 409) {
        Logger.log(`⏳ [Status 409] Báo cáo môn ${task.subjectCode} (testId: ${resolvedTestId}) chưa sẵn sàng. Hẹn gọi lại sau 15 phút.`);
        rescheduleExamReportTriggerAfter15Mins({ ...task, testId: resolvedTestId });
        return;
    }

    if (apiStatus !== 200) {
        throw new Error(`API báo cáo trạng thái trả về status không mong đợi (${apiStatus}): ${resText}`);
    }

    // --- STATUS === 200: Bắt đầu luồng xuất báo cáo ---
    try {
        // 1. Chuyển trạng thái cột X thành "Sẵn sàng xuất BC"
        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Sẵn sàng xuất BC");
        SpreadsheetApp.flush();

        // 2. Lấy dữ liệu chi tiết báo cáo và tạo/cập nhật sheet vào file lưu trữ (cột AO)
        const detailReportData = getExamDetailedReportData(currentExamId, schoolId, resolvedTestId);
        const latestRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];

        const reportSs = getOrCreateExamReportSpreadsheet(followSheet, task.followRowIndex, latestRowValues, detailReportData.exam_date);
        const completedSubjectCode = buildSubjectReportSheet(reportSs, detailReportData, latestRowValues) || task.subjectCode;

        // 3. Sau khi xong cột AO -> Call tiếp API /su-dung để tạo/cộng dồn sheet môn vào file cột AM (Url) và AN (ID)
        try {
            const usageReportData = getExamUsageReportData(currentExamId, schoolId, resolvedTestId);
            const usageSs = getOrCreateUsageReportSpreadsheet(followSheet, task.followRowIndex, latestRowValues);
            buildUsageReportSubjectSheet(usageSs, usageReportData);
        } catch (usageErr) {
            Logger.log(`⚠️ Lỗi tạo báo cáo sử dụng (cột AM/AN) cho môn ${task.subjectCode}: ${usageErr.message}`);
        }

        // 4. Ghi nối tiếp subject_code vào cột W
        appendSubjectCodeToColW(followSheet, task.followRowIndex, completedSubjectCode);
        SpreadsheetApp.flush();

        // 5. Copy values (Ctrl+Shift+V) sang folder ID_FOLDER_REPORT_DOWNLOAD_MANAGER, xóa link cũ và cập nhật cột AP
        exportValueOnlyReportToDownloadFolder(followSheet, task.followRowIndex, reportSs);

        // 6. Cập nhật trạng thái cột X thành "Đã xuất BC"
        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Đã xuất BC");
        SpreadsheetApp.flush();

        // 7. Kiểm tra danh sách môn ở cột G và cột W: nếu đã đủ toàn bộ môn -> chuyển cột AC thành "Done"
        const updatedRowValues = followSheet.getRange(task.followRowIndex, 1, 1, followLastCol).getValues()[0];
        const subjectsInColG = String(updatedRowValues[colGIndex] || '').trim();
        const subjectsInColW = String(updatedRowValues[colWIndex] || '').trim();

        if (areSubjectListsMatched(subjectsInColG, subjectsInColW)) {
            followSheet.getRange(task.followRowIndex, colAC1Based).setValue("Done");
            SpreadsheetApp.flush();
            Logger.log(`🎉 Dòng ${task.followRowIndex}: Cột W (${subjectsInColW}) đã khớp đủ với cột G (${subjectsInColG}) -> Chuyển cột AC thành "Done".`);
        }

    } catch (exportErr) {
        followSheet.getRange(task.followRowIndex, colX1Based).setValue("Lỗi xuất BC");
        SpreadsheetApp.flush();
        throw exportErr;
    }
}

/**
 * Hàm điều phối chính khi dòng được chuyển sang trạng thái "Chờ gửi" ở cột "Gửi thông tin cấu hình":
 * 1. Ghi thời gian thi & ID bài thi vào file ID ở cột P
 * 2. Tạo trigger cho từng môn (chạy trước giờ bắt đầu thi 5 phút) để gọi API /api/v2/thu-tu
 * 3. Định dạng, so sánh diff và gửi cấu hình lên Teams
 */
function processFollowExamConfigRow(sheet, rowIndex) {
    const ss = sheet.getParent();
    const lastCol = Math.max(sheet.getLastColumn(), COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1);
    const rowData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    const truong = String(rowData[COL_FOLLOW_EXAMS.TEN_TRUONG] || '').trim();
    const khoi = String(rowData[COL_FOLLOW_EXAMS.KHOI] || '').trim();
    const examId = String(rowData[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
    const linkFileId = String(rowData[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();
    const nhomBcKd = String(rowData[COL_FOLLOW_EXAMS.NHOM_KD] || '').trim();
    const oldConfigMessage = String(rowData[COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU] || '').trim();

    try {
        if (!examId) {
            const msgMissing = `Dòng ${rowIndex}: Cột O (ID kỳ thi cấu hình) đang trống. Vui lòng nhập ID kỳ thi trước khi chọn "Chờ gửi"!`;
            ss.toast(msgMissing, "Thiếu thông tin", 8);
            try {
                SpreadsheetApp.getUi().alert(msgMissing);
            } catch (uiErr) {}
            throw new Error(msgMissing);
        }

        ss.toast(`Đang lấy dữ liệu cấu hình cho kỳ thi ${examId}...`, "Đang xử lý", 5);

        const examData = getExamConfigData(examId);

        // 1. Cập nhật ngay cột K (MON, endTime, testId sắp xếp theo endTime) và tạo trigger báo cáo (+1h)
        const endTimesTextColK = formatExamEndTimesForColK(examData);
        const colKIndex1Based = (typeof COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI !== 'undefined')
            ? COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI + 1
            : 11; // Cột K
        sheet.getRange(rowIndex, colKIndex1Based).setValue(endTimesTextColK);
        SpreadsheetApp.flush();

        const reportTriggerCount = scheduleExamReportTriggersFromColK(sheet.getName(), rowIndex, examId, endTimesTextColK);

        // 2. Làm sạch dữ liệu cũ và ghi thời gian thi & ID bài thi mới vào file ID (cột P)
        writeExamConfigToTargetFile(linkFileId, examData, khoi);

        // 3. Xóa trigger cũ và tạo lại trigger trước giờ thi 5 phút theo đúng thời gian mới
        const triggerCount = scheduleExamOrderTriggers(sheet.getName(), rowIndex, linkFileId, examId, khoi);

        // 4. Định dạng, so sánh diff và gửi thông báo lên Teams
        const examName = (examData.examName && String(examData.examName).trim()) ? String(examData.examName).trim() : "Thi";
        const rawNewMessage = formatExamConfigMessage(examData, examName, truong, khoi);
        const messageToSend = highlightDiffConfigMessage(oldConfigMessage, rawNewMessage);

        sendTeamMessage(messageToSend, "", nhomBcKd);

        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1).setValue(rawNewMessage);
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1).setValue("Đã gửi");
        SpreadsheetApp.flush();

        ss.toast(`Dòng ${rowIndex}: Đã cập nhật file ID, tạo ${triggerCount} trigger và gửi cấu hình thành công!`, "Hoàn tất", 6);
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
 * Test độc lập Bước 2: Kiểm tra is_ready -> Clone file BC -> Xuất sheet môn -> Ghi cột W
 */
/**
 * Test độc lập Bước 2 cho TẤT CẢ các môn của dòng:
 * Kiểm tra is_ready -> Clone/Mở file BC chung -> Xuất từng sheet môn -> Ghi nối tiếp cột W
 */
function testReportGenerationOnly() {
    const TEST_ROW_INDEX = 20;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const followSheet = ss.getSheetByName(FOLLOW_EXAMS_SHEET_NAME);

    const examId = String(followSheet.getRange(TEST_ROW_INDEX, COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH + 1).getValue()).trim();
    const colKVal = String(followSheet.getRange(TEST_ROW_INDEX, COL_FOLLOW_EXAMS.THOI_GIAN_KET_THUC_BAI_THI + 1).getValue() || '').trim();

    if (!colKVal) {
        Logger.log("⚠️ Cột K đang trống. Hãy chạy Bước 1 trước để lấy dữ liệu cột K.");
        return;
    }

    const lines = colKVal.split('\n').map(l => l.trim()).filter(Boolean);
    Logger.log(`📋 Tìm thấy ${lines.length} môn ở cột K dòng ${TEST_ROW_INDEX}. Bắt đầu chạy lần lượt...`);

    const props = PropertiesService.getScriptProperties();

    for (let i = 0; i < lines.length; i++) {
        const parts = lines[i].split(',').map(s => s.trim());
        if (parts.length < 3) {
            Logger.log(`⚠️ Bỏ qua dòng không hợp lệ ở cột K: "${lines[i]}"`);
            continue;
        }

        const [subjectCode, , testId] = parts;
        const fakeTrigId = `TEST_REPORT_${i}_${Date.now()}`;

        props.setProperty(
            EXAM_REPORT_PROP_PREFIX + fakeTrigId,
            JSON.stringify({
                followSheetName: followSheet.getName(),
                followRowIndex: TEST_ROW_INDEX,
                examId: examId,
                subjectCode: subjectCode,
                testId: testId
            })
        );

        Logger.log(`🚀 [${i + 1}/${lines.length}] Đang chạy xuất báo cáo - Môn: ${subjectCode} (testId: ${testId})`);
        try {
            executeScheduledExamReportTrigger({ triggerUid: fakeTrigId });
        } catch (err) {
            Logger.log(`❌ Lỗi khi xử lý môn ${subjectCode}: ${err.message}`);
        }
    }

    Logger.log(`🏁 Hoàn tất chạy test cho toàn bộ ${lines.length} môn của dòng ${TEST_ROW_INDEX}.`);
}