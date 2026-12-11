const EXAM_ORDER_TRIGGER_HANDLER = 'executeScheduledExamOrderTrigger';
const EXAM_ORDER_PROP_PREFIX = 'EXAM_ORDER_TASK_';

const EXAM_REPORT_TRIGGER_HANDLER = 'executeScheduledExamReportTrigger';
const EXAM_REPORT_PROP_PREFIX = 'EXAM_REPORT_TASK_';

function extractSpreadsheetId(urlOrId) {
    if (!urlOrId) return "";
    const str = String(urlOrId).trim();
    const match = str.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (match && match[1]) return match[1];
    if (/^[a-zA-Z0-9-_]{20,}$/.test(str)) return str;
    return "";
}

function parseExamIdsFromCell(rawValue) {
    return Array.from(new Set(
        String(rawValue || '')
            .split(/[\s,;|\n\r]+/)
            .map(s => s.trim())
            .filter(Boolean)
    ));
}

function detectExamSessionTag(examName) {
    const norm = String(examName || '').toLowerCase();
    if (/tự\s*chọn\s*1|\btc\s*1\b/.test(norm)) return 'TC1';
    if (/tự\s*chọn\s*2|\btc\s*2\b/.test(norm)) return 'TC2';
    return '';
}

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

function normalizeSubjectCode(code) {
    return toPlainUpper(code).replace(/\s+/g, "");
}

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
        if (plainName.includes("NONG NGHIEP") || compactName.includes("CNNN")) return "CNNN";
        if (plainName.includes("CONG NGHIEP") || compactName.includes("CNCN")) return "CNCN";
    }
    return rawSub;
}

function getTargetSheetsByKhoi(targetSs, khoiHint = "") {
    const sheets = targetSs.getSheets();
    if (khoiHint) {
        const khoiNum = String(khoiHint).replace(/\D/g, '');
        if (khoiNum) {
            const matchedSheet = sheets.find(
                s => s.getName().toLowerCase().includes(`khối ${khoiNum}`) || s.getName().trim() === khoiNum
            );
            if (matchedSheet) return [matchedSheet];
        }
    }
    return sheets;
}

function parseStartTimeFromCellRange(timeRangeText) {
    const str = String(timeRangeText || '').trim();
    if (!str) return null;

    const firstRange = str.split(',')[0].trim();
    const startPart = firstRange.split(/\s+-\s+/)[0].trim();

    const match = startPart.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
    if (match) {
        const isoStr = `${match[3]}-${String(Number(match[2])).padStart(2, '0')}-${String(Number(match[1])).padStart(2, '0')}T${String(Number(match[4])).padStart(2, '0')}:${String(Number(match[5])).padStart(2, '0')}:${String(Number(match[6] || 0)).padStart(2, '0')}+07:00`;
        const dateObj = new Date(isoStr);
        return isNaN(dateObj.getTime()) ? null : dateObj;
    }

    const fallbackDate = new Date(startPart);
    return isNaN(fallbackDate.getTime()) ? null : fallbackDate;
}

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

function formatDurationVietnamese(totalSeconds) {
    const sec = Math.max(0, Math.floor(Number(totalSeconds) || 0));
    const hours = Math.floor(sec / 3600);
    const minutes = Math.floor((sec % 3600) / 60);
    const seconds = sec % 60;
    if (hours > 0) return `${hours} giờ ${minutes} phút ${seconds} giây`;
    return `${minutes} phút ${seconds} giây`;
}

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
        if (ymdMatch) return `${ymdMatch[3]}/${ymdMatch[2]}/${ymdMatch[1]}`;
    }
    return Utilities.formatDate(new Date(), tz, "dd/MM/yyyy");
}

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
    if (listG.length === 0 || listG.length !== listW.length) return false;
    return listG.every((code, idx) => code === listW[idx]);
}

function stripHtmlTags(str) {
    return String(str || '').replace(/<[^>]+>/g, '').replace(/\*\*/g, '');
}

function getLineMatchKey(plainTrimmedLine) {
    const noBullet = plainTrimmedLine.replace(/^[*\-•]\s+/, '').trim();
    if (noBullet.startsWith('Môn ')) {
        const subMatch = noBullet.match(/^Môn\s+([^(:\n]+)/i);
        if (subMatch) return 'mon_' + subMatch[1].trim().toLowerCase();
    }
    if (noBullet.startsWith('Ngày ')) return 'ngay_' + noBullet.toLowerCase();
    if (noBullet.startsWith('Khối ')) return 'khoi_' + noBullet.toLowerCase();
    if (noBullet.includes('Bật giám sát thi')) return 'che_do_giam_sat';
    return null;
}

function diffWordsInline(oldText, newText, redColor, greenColor) {
    const oldTokens = oldText.trim().split(/\s+/);
    const newTokens = newText.trim().split(/\s+/);
    const m = oldTokens.length;
    const n = newTokens.length;
    const dp = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));

    for (let i = m - 1; i >= 0; i--) {
        for (let j = n - 1; j >= 0; j--) {
            dp[i][j] = oldTokens[i] === newTokens[j]
                ? 1 + dp[i + 1][j + 1]
                : Math.max(dp[i + 1][j], dp[i][j + 1]);
        }
    }

    const resultParts = [];
    let i = 0, j = 0;
    while (i < m || j < n) {
        if (i < m && j < n && oldTokens[i] === newTokens[j]) {
            const tok = newTokens[j];
            resultParts.push(/^\d{1,2}h\d{2}$/.test(tok) ? `<span style="color:${greenColor};">${tok}</span>` : tok);
            i++; j++;
        } else {
            const removed = [], added = [];
            while (i < m && (j >= n || dp[i + 1][j] >= dp[i][j + 1])) {
                if (j < n && oldTokens[i] === newTokens[j]) break;
                removed.push(oldTokens[i++]);
            }
            while (j < n && (i >= m || dp[i][j + 1] > dp[i + 1][j])) {
                if (i < m && oldTokens[i] === newTokens[j]) break;
                added.push(newTokens[j++]);
            }
            if (removed.length > 0) resultParts.push(`<s>${removed.join(' ')}</s>`);
            if (added.length > 0) resultParts.push(`<span style="color:${redColor};">${added.join(' ')}</span>`);
        }
    }
    return resultParts.join(' ');
}

function buildInlineWordDiff(oldLine, newLine, redColor, greenColor) {
    const leadingSpaces = newLine.match(/^\s*/)[0];
    const oldPlain = stripHtmlTags(oldLine).trim();
    const newPlain = stripHtmlTags(newLine).trim();
    const bulletMatch = newPlain.match(/^([*\-•]\s+)/);
    const bulletPrefix = bulletMatch ? bulletMatch[1] : '';
    const oldBody = oldPlain.replace(/^[*\-•]\s+/, '');
    const newBody = newPlain.replace(/^[*\-•]\s+/, '');
    return `${leadingSpaces}${bulletPrefix}${diffWordsInline(oldBody, newBody, redColor, greenColor)}`;
}

function highlightDiffConfigMessage(oldMessage, newMessage) {
    const cleanOld = String(oldMessage || '').trim();
    const cleanNew = String(newMessage || '').trim();
    if (!cleanOld) return cleanNew;

    const redColor = "#D9534F";
    const greenColor = "#2E9E66";
    const oldLines = cleanOld.split('\n').map(l => l.trim()).filter(Boolean);
    const newLines = cleanNew.split('\n');
    const newTrimmedSet = new Set(newLines.map(l => l.trim()).filter(Boolean));

    const oldEntries = oldLines.map((oLine, idx) => {
        const plain = stripHtmlTags(oLine);
        return { line: oLine, plain, key: getLineMatchKey(plain), used: false, index: idx };
    });

    newLines.forEach(nLine => {
        const trimmed = nLine.trim();
        if (!trimmed) return;
        const exactMatch = oldEntries.find(item => !item.used && item.line === trimmed);
        if (exactMatch) exactMatch.used = true;
    });

    return newLines.map(nLine => {
        const trimmed = nLine.trim();
        if (!trimmed || oldLines.includes(trimmed)) return nLine;

        const plainNew = stripHtmlTags(trimmed);
        const keyNew = getLineMatchKey(plainNew);

        if (keyNew) {
            const matchedOld = oldEntries.find(item => !item.used && item.key === keyNew && !newTrimmedSet.has(item.line));
            if (matchedOld) {
                matchedOld.used = true;
                return buildInlineWordDiff(matchedOld.line, nLine, redColor, greenColor);
            }
        }
        if (plainNew.startsWith('Ngày ')) {
            const matchedOldDay = oldEntries.find(item => !item.used && item.plain.startsWith('Ngày ') && !newTrimmedSet.has(item.line));
            if (matchedOldDay) {
                matchedOldDay.used = true;
                return buildInlineWordDiff(matchedOldDay.line, nLine, redColor, greenColor);
            }
        }

        const leadingSpaces = nLine.match(/^\s*/)[0];
        const bulletMatch = plainNew.match(/^([*\-•]\s+)(.+)$/);
        if (bulletMatch) return `${leadingSpaces}${bulletMatch[1]}<span style="color:${redColor};">${bulletMatch[2]}</span>`;
        return `${leadingSpaces}<span style="color:${redColor};">${plainNew}</span>`;
    }).join('\n');
}

function sendTeamMessage(message, email = "", groupName = "", mention = [], maxRetries = MAX_RETRIES, retryDelay = RETRY_DELAY) {
    const webhookUrl = (typeof WEB_HOOK_URL_SEND_TEAMS_MESSAGE !== 'undefined' && WEB_HOOK_URL_SEND_TEAMS_MESSAGE)
        ? WEB_HOOK_URL_SEND_TEAMS_MESSAGE
        : (typeof WEBHOOK_URL !== 'undefined' ? WEBHOOK_URL : '');

    if (!webhookUrl) throw new Error("Chưa cấu hình webhook gửi tin nhắn Teams (WEB_HOOK_URL_SEND_TEAMS_MESSAGE)");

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
            const response = UrlFetchApp.fetch(webhookUrl, {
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
            });

            const code = response.getResponseCode();
            if (code >= 200 && code < 300) return true;
            throw new Error(`HTTP Error ${code}: ${response.getContentText()}`);
        } catch (e) {
            if (attempt < maxRetries) Utilities.sleep(retryDelay);
            else throw new Error(`Không thể gửi thông báo sau ${maxRetries} lần thử: ${e.message}`);
        }
    } while (attempt < maxRetries);
    return false;
}