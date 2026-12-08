// file này xử lý các tác vụ:
// 1. Call API lấy thông tin cấu hình kỳ thi (startTime, endTime, testId) và ghi vào file ID ở cột P
// 2. Tạo trigger chạy trước giờ thi 5 phút cho từng môn để gọi API POST /api/v2/thu-tu
// 3. Định dạng, so sánh diff và gửi thông báo cấu hình thi lên nhóm Teams cho KD

const EXAM_ORDER_TRIGGER_HANDLER = 'executeScheduledExamOrderTrigger';
const EXAM_ORDER_PROP_PREFIX = 'EXAM_ORDER_TASK_';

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

        for (let colIdx = 0; colIdx < row1Values.length; colIdx++) {
            const cellVal = String(row1Values[colIdx] || '').trim();
            if (!cellVal) continue;

            const normCellSub = normalizeSubjectCode(cellVal);
            if (subjectMap[normCellSub]) {
                const info = subjectMap[normCellSub];
                const idCol = colIdx + 2;   // Cột thứ 2 của khối (1-based) - ô đầu vùng gộp ID bài thi ở dòng 2
                const timeCol = colIdx + 3; // Cột thứ 3 của khối (1-based) - ô ngày giờ ở dòng 1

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
function cleanupExistingOrderTriggersForExam(examId) {
    const props = PropertiesService.getScriptProperties();
    const allProps = props.getProperties();
    const triggers = ScriptApp.getProjectTriggers();
    const activeTriggerIds = new Set(triggers.map(t => t.getUniqueId()));

    for (const key of Object.keys(allProps)) {
        if (key.startsWith(EXAM_ORDER_PROP_PREFIX)) {
            const trigId = key.slice(EXAM_ORDER_PROP_PREFIX.length);
            if (!activeTriggerIds.has(trigId)) {
                props.deleteProperty(key);
            }
        }
    }

    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() !== EXAM_ORDER_TRIGGER_HANDLER) continue;

        const trigId = trigger.getUniqueId();
        const propKey = EXAM_ORDER_PROP_PREFIX + trigId;
        const rawData = allProps[propKey];

        if (rawData) {
            try {
                const parsed = JSON.parse(rawData);
                if (String(parsed.examId) === String(examId)) {
                    ScriptApp.deleteTrigger(trigger);
                    props.deleteProperty(propKey);
                    Logger.log(`Đã xóa trigger cũ (${trigId}) của kỳ thi ${examId} - môn ${parsed.subjectCode}`);
                }
            } catch (e) {
                // Bỏ qua nếu lỗi parse JSON
            }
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
                resultParts.push(`<del>${removed.join(' ')}</del>`);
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
                "toGroupChat": groupName || TEAMS_TARGET_GROUP_NAME,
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

        // 1. Ghi thời gian thi & ID bài thi vào file ID
        writeExamConfigToTargetFile(linkFileId, examData, khoi);

        // 2. Tạo trigger trước giờ thi 5 phút cho từng môn để gọi API /api/v2/thu-tu
        const triggerCount = scheduleExamOrderTriggers(sheet.getName(), rowIndex, linkFileId, examId, khoi);

        // 3. Định dạng, so sánh diff và gửi thông báo lên Teams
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