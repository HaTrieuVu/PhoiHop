/**
 * hàm xử lý khi chọn "Chờ gửi" để: Lấy cấu hình, gửi cấu hình
 * Gọi webhook lấy cấu hình kỳ thi theo examId
 */
function getExamConfigData(examId) {
    if (!examId) {
        throw new Error("Thiếu ID kỳ thi");
    }
    const baseUrl = typeof WEBHOOK_GET_DATA_CAU_HINH !== 'undefined' ? WEBHOOK_GET_DATA_CAU_HINH : '';
    if (!baseUrl) {
        throw new Error("Chưa cấu hình WEBHOOK_GET_DATA_CAU_HINH trong env.gs");
    }

    const cleanBaseUrl = baseUrl.replace(/\/+$/, '');
    const url = `${cleanBaseUrl}/${encodeURIComponent(examId)}`;
    const options = {
        method: "get",
        headers: {
            "Accept": "application/json"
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
    // Trường hợp truyền thẳng ID
    if (/^[a-zA-Z0-9-_]{20,}$/.test(str)) {
        return str;
    }
    return "";
}

/**
 * Chuẩn hóa mã môn để đối chiếu chính xác (VD: "LICH SU" -> "LICHSU", "toán" -> "TOAN")
 */
function normalizeSubjectCode(code) {
    if (!code) return "";
    return String(code)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/đ/g, "d")
        .replace(/Đ/g, "D")
        .replace(/\s+/g, "")
        .toUpperCase()
        .trim();
}

/**
 * Ghi thời gian thi (dòng 1) và ID bài thi (dòng 2) vào file ở cột P
 */
function writeExamConfigToTargetFile(fileLinkOrId, examData, khoiHint = "") {
    const fileId = extractSpreadsheetId(fileLinkOrId);
    if (!fileId) {
        throw new Error("Cột P (Link ID) trống hoặc không đúng định dạng link Google Sheet.");
    }

    // Gom danh sách bài thi theo mã môn chuẩn hóa từ dữ liệu API
    const subjectMap = {};
    const tz = "GMT+7";

    if (Array.isArray(examData.examDates)) {
        for (const dateItem of examData.examDates) {
            const tests = Array.isArray(dateItem.tests) ? dateItem.tests : [];
            for (const test of tests) {
                const normSub = normalizeSubjectCode(test.subject);
                if (!normSub) continue;

                let timeRangeStr = "";
                if (test.startTime && test.endTime) {
                    const sStr = Utilities.formatDate(new Date(test.startTime), tz, "dd/MM/yyyy HH:mm:ss");
                    const eStr = Utilities.formatDate(new Date(test.endTime), tz, "dd/MM/yyyy HH:mm:ss");
                    timeRangeStr = `${sStr} - ${eStr}`;
                }

                subjectMap[normSub] = {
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
    const sheets = targetSs.getSheets();

    // Ưu tiên tìm sheet khớp với cột Khối (VD: "Khối 12") nếu có
    let targetSheets = sheets;
    if (khoiHint) {
        const khoiNum = String(khoiHint).replace(/\D/g, '');
        if (khoiNum) {
            const matchedSheet = sheets.find(s => s.getName().toLowerCase().includes(`khối ${khoiNum}`) || s.getName().trim() === khoiNum);
            if (matchedSheet) {
                targetSheets = [matchedSheet];
            }
        }
    }

    let updatedCount = 0;

    for (const sheet of targetSheets) {
        const lastCol = sheet.getLastColumn();
        if (lastCol < 2) continue;

        // Đọc toàn bộ dòng 1 để tìm các ô chứa mã môn
        const row1Values = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

        for (let colIdx = 0; colIdx < row1Values.length; colIdx++) {
            const cellVal = String(row1Values[colIdx] || '').trim();
            if (!cellVal) continue;

            const normCellSub = normalizeSubjectCode(cellVal);
            if (subjectMap[normCellSub]) {
                const info = subjectMap[normCellSub];
                const valueCol = colIdx + 2; // Cột kế bên mã môn (1-based)

                if (valueCol <= lastCol) {
                    // Dòng 1: Thời gian (DD/MM/YYYY HH:mm:ss - DD/MM/YYYY HH:mm:ss)
                    sheet.getRange(1, valueCol).setValue(info.timeRange);
                    // Dòng 2: ID bài thi
                    sheet.getRange(2, valueCol).setValue(info.testId);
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
 * Định dạng nội dung tin nhắn Teams theo mẫu
 */
function formatExamConfigMessage(data, tenKyThi = "") {
    const lines = [];
    lines.push(`Em gửi cấu hình thi chính thức ${tenKyThi || 'Thi'} như sau:`);

    const dayOfWeekNames = ["Chủ nhật", "Thứ hai", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"];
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
                    const dayName = dayOfWeekNames[dateObj.getDay()];
                    const formattedDate = Utilities.formatDate(dateObj, tz, "dd/MM/yyyy");
                    dayHeader = tests.length > 0 ? `* ${dayName}, ngày ${formattedDate}` : `${dayName}, ngày ${formattedDate}`;
                }
            }

            if (tests.length === 0) {
                if (dayHeader) lines.push(dayHeader);
                continue;
            }
            lines.push(dayHeader);

            // Xử lý thông tin từng bài thi
            const testsWithMeta = tests.map(t => {
                let grade = t.grade || t.gradeName || t.khoi || null;
                const name = (t.testName || t.subject || '').trim();

                // Nhận diện khối lớp nếu có trong tên bài thi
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

                // Làm sạch tên môn thi
                let cleanSub = name;
                if (grade) {
                    const gNum = grade.replace(/\D/g, '');
                    if (gNum) {
                        cleanSub = cleanSub.replace(new RegExp(`(?:khối|lớp|k)?\\s*${gNum}\\b`, 'gi'), '');
                    }
                }
                cleanSub = cleanSub.replace(/^[\s\-:]+/, '').replace(/^môn\s+/i, '').replace(/^[\s\-:]+/, '').replace(/[\s\-:]+$/, '').trim();

                // Định dạng khung thời gian từ startTime và endTime / durationMinutes
                let timeRange = '';
                let sDate = null;
                if (t.startTime) {
                    sDate = new Date(t.startTime);
                    const sStr = Utilities.formatDate(sDate, tz, "HH'h'mm");

                    let eStr = '';
                    if (t.endTime) {
                        const eDate = new Date(t.endTime);
                        const diffMs = eDate.getTime() - sDate.getTime();
                        // Nếu endTime trong vòng 24 giờ kể từ lúc bắt đầu
                        if (diffMs > 0 && diffMs <= 24 * 3600 * 1000) {
                            eStr = Utilities.formatDate(eDate, tz, "HH'h'mm");
                        }
                    }
                    if (!eStr && t.durationMinutes) {
                        const calcEndDate = new Date(sDate.getTime() + t.durationMinutes * 60000);
                        eStr = Utilities.formatDate(calcEndDate, tz, "HH'h'mm");
                    }
                    timeRange = eStr ? `từ ${sStr} đến ${eStr}` : `từ ${sStr}`;
                }

                return {
                    ...t,
                    detectedGrade: grade,
                    cleanSubject: cleanSub || name,
                    timeRange: timeRange,
                    timestamp: sDate ? sDate.getTime() : 0
                };
            });

            // Sắp xếp bài thi theo thời gian bắt đầu
            testsWithMeta.sort((a, b) => a.timestamp - b.timestamp);

            const hasAnyGrade = testsWithMeta.some(t => t.detectedGrade !== null);

            if (hasAnyGrade) {
                // Nhóm theo khối
                const gradeGroups = {};
                for (const t of testsWithMeta) {
                    const g = t.detectedGrade || "Chung";
                    if (!gradeGroups[g]) gradeGroups[g] = [];
                    gradeGroups[g].push(t);
                }

                for (const [grade, gTests] of Object.entries(gradeGroups)) {
                    lines.push(`    - ${grade}:`);
                    // Nhóm các bài thi cùng ca / cùng thời gian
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
                        lines.push(`        - Môn ${subjectNames} (${dur} phút): ${tr}`);
                    }
                }
            } else {
                // Không có khối: in trực tiếp môn thi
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
                    lines.push(`    - Môn ${subjectNames} (${dur} phút): ${tr}`);
                }
            }
        }
    }

    // Hiển thị chế độ xem đáp án và thông báo giám sát thi
    const viewAnsMap = typeof VIEW_ANSWER !== 'undefined' ? VIEW_ANSWER : {};
    const viewAnsText = viewAnsMap[data.viewAnswer] !== undefined
        ? viewAnsMap[data.viewAnswer]
        : "Không cho xem kết quả";

    lines.push("");
    lines.push(`${viewAnsText}, Bật giám sát thi`);

    return lines.join('\n');
}

/**
 * So sánh nội dung cấu hình cũ (cột AU) và nội dung mới.
 * Nếu có dòng thông tin khác biệt hoặc mới bổ sung, thực hiện bôi đậm (**...**) theo chuẩn Markdown Teams.
 */
function highlightDiffConfigMessage(oldMessage, newMessage) {
    const cleanOld = String(oldMessage || '').trim();
    const cleanNew = String(newMessage || '').trim();

    // Lần đầu gửi (cột AU chưa có dữ liệu) -> không bôi đậm
    if (!cleanOld) {
        return cleanNew;
    }

    const oldLinesSet = new Set(
        cleanOld.split('\n').map(line => line.trim()).filter(line => line.length > 0)
    );

    const newLines = cleanNew.split('\n');
    const resultLines = newLines.map(line => {
        const trimmed = line.trim();
        if (!trimmed) return line;

        // Nếu dòng này không tồn tại y hệt trong bản cũ -> có sự thay đổi -> bôi đậm nội dung
        if (!oldLinesSet.has(trimmed)) {
            const leadingSpaces = line.match(/^\s*/)[0];
            // Giữ nguyên ký tự đầu dòng danh sách (* hoặc -) nếu có để không phá vỡ format bullet của Teams
            const bulletMatch = trimmed.match(/^([*\-]\s+)(.+)$/);
            if (bulletMatch) {
                return `${leadingSpaces}${bulletMatch[1]}**${bulletMatch[2]}**`;
            }
            return `${leadingSpaces}**${trimmed}**`;
        }

        return line;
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
 * Hàm điều phối chính khi dòng được chuyển sang trạng thái "Chờ gửi" ở cột AA
 */
function processFollowExamConfigRow(sheet, rowIndex) {
    const ss = sheet.getParent();
    const lastCol = Math.max(sheet.getLastColumn(), COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1);
    const rowData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    const examId = String(rowData[COL_FOLLOW_EXAMS.ID_KY_THI_CAU_HINH] || '').trim();
    const linkFileId = String(rowData[COL_FOLLOW_EXAMS.LINK_ID] || '').trim();
    const khoi = String(rowData[COL_FOLLOW_EXAMS.KHOI] || '').trim();
    const nhomBcKd = String(rowData[COL_FOLLOW_EXAMS.NHOM_KD] || '').trim();
    const oldConfigMessage = String(rowData[COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU] || '').trim();

    try {
        // 1. Kiểm tra ID kỳ thi cấu hình (cột O)
        if (!examId) {
            const msgMissing = `Dòng ${rowIndex}: Cột O (ID kỳ thi cấu hình) đang trống. Vui lòng nhập ID kỳ thi trước khi chọn "Chờ gửi"!`;
            ss.toast(msgMissing, "Thiếu thông tin", 8);
            try {
                SpreadsheetApp.getUi().alert(msgMissing);
            } catch (uiErr) {
                // Bỏ qua nếu chạy ở ngữ cảnh không mở UI
            }
            throw new Error(msgMissing);
        }

        ss.toast(`Đang lấy dữ liệu cấu hình cho kỳ thi ${examId}...`, "Đang xử lý", 5);

        // 2. Lấy dữ liệu cấu hình từ API
        const examData = getExamConfigData(examId);

        // 3. Ghi thông tin thời gian & ID bài thi vào file ở cột P (dòng 1 & dòng 2)
        writeExamConfigToTargetFile(linkFileId, examData, khoi);

        // 4. Tạo nội dung tin nhắn cấu hình (examName mặc định là "Thi" nếu API chưa trả về)
        const examName = (examData.examName && String(examData.examName).trim()) ? String(examData.examName).trim() : "Thi";
        const rawNewMessage = formatExamConfigMessage(examData, examName);

        // 5. So sánh với nội dung cũ ở cột AU và bôi đậm phần thay đổi (nếu có)
        const messageToSend = highlightDiffConfigMessage(oldConfigMessage, rawNewMessage);

        // 6. Gửi thông báo đến nhóm Teams ở cột T
        sendTeamMessage(messageToSend, "", nhomBcKd);

        // 7. Lưu nội dung cấu hình gốc mới nhất vào cột AU và cập nhật trạng thái "Đã gửi" ở cột AA
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.NOI_DUNG_CAU_HINH_CU + 1).setValue(rawNewMessage);
        sheet.getRange(rowIndex, COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1).setValue("Đã gửi");
        SpreadsheetApp.flush();

        ss.toast(`Dòng ${rowIndex}: Đã cập nhật file ID và gửi cấu hình thành công!`, "Hoàn tất", 5);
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