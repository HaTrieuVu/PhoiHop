// ============================================================
// HÀM CHÍNH – chạy theo trigger (mỗi 1 phút hoặc thủ công)
// Cấu trúc: Tên trường -> Ngày -> Khối XX
// Toàn bộ ID, tên sheet, dòng bắt đầu & cột lấy từ file env.gs
// ============================================================
function autoCreateFolders() {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    Logger.log('⚠️ Không lấy được lock, bỏ qua lần này.');
    return;
  }

  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(FOLLOW_EXAMS_SHEET_NAME);
    if (!sheet) { Logger.log('❌ Không tìm thấy sheet: ' + FOLLOW_EXAMS_SHEET_NAME); return; }

    var lastRow = sheet.getLastRow();
    if (lastRow < ROW_FOLLOW_EXAMS_START) return;

    var numRows = lastRow - ROW_FOLLOW_EXAMS_START + 1;
    var numCols = COL_FOLLOW_EXAMS.LINK_FOLDER + 1; // Đọc từ cột A (0) đến cột N (13) → 14 cột
    var data    = sheet.getRange(ROW_FOLLOW_EXAMS_START, 1, numRows, numCols).getValues();

    var parentFolder = DriveApp.getFolderById(ID_FOLDER_EXAM_SCHOOL);
    var tz = ss.getSpreadsheetTimeZone();

    for (var i = 0; i < data.length; i++) {
      var row        = data[i];
      var currentRow = i + ROW_FOLLOW_EXAMS_START;

      // --- Kiểm tra cột L = "Trường" ---
      var loai = row[COL_FOLLOW_EXAMS.LOAI];
      if (!loai || loai.toString().trim() !== 'Trường') continue;

      // --- Bỏ qua nếu cột N đã có link ---
      var existingLink = row[COL_FOLLOW_EXAMS.LINK_FOLDER];
      if (existingLink && existingLink.toString().trim() !== '') continue;

      // --- Lấy tên folder từ cột D ---
      var tenTruong = row[COL_FOLLOW_EXAMS.TEN_TRUONG];
      if (!tenTruong || tenTruong.toString().trim() === '') {
        Logger.log('⏭️ Dòng ' + currentRow + ': Cột D trống, bỏ qua.');
        continue;
      }
      tenTruong = tenTruong.toString().trim();

      // --- Lấy khối từ cột H ---
      var khoiList = parseKhoi(row[COL_FOLLOW_EXAMS.KHOI]);

      // --- Lấy ngày đầu tiên từ cột J ---
      var ngayStr = parseFirstDate(row[COL_FOLLOW_EXAMS.NGAY_THI], tz);

      // --- Ghi placeholder để tránh trigger khác tạo trùng ---
      var linkCol1Based = COL_FOLLOW_EXAMS.LINK_FOLDER + 1;
      sheet.getRange(currentRow, linkCol1Based).setValue('CREATING...');
      SpreadsheetApp.flush();

      try {
        var mainFolderName = cleanName(tenTruong);
        var mainFolder     = getOrCreateFolderCached(parentFolder, mainFolderName);

        // Folder ngày (nếu không có ngày thì khối nằm trực tiếp dưới folder trường)
        var khoiParent = mainFolder;
        if (ngayStr) {
          khoiParent = getOrCreateFolderCached(mainFolder, ngayStr);
          Logger.log('  📅 Folder ngày: ' + ngayStr);
        } else {
          Logger.log('  ⚠️ Dòng ' + currentRow + ': Không đọc được ngày ở cột J.');
        }

        // Tạo subfolder khối bên trong folder ngày
        for (var k = 0; k < khoiList.length; k++) {
          var subName = 'Khối ' + khoiList[k];
          getOrCreateFolderCached(khoiParent, subName);
          Logger.log('  📁 Subfolder: ' + subName);
        }

        // Ghi link folder CHA (mainFolder) vào cột N
        var mainLink = mainFolder.getUrl();
        sheet.getRange(currentRow, linkCol1Based).setValue(mainLink);
        SpreadsheetApp.flush();

        Logger.log('✅ Dòng ' + currentRow + ': "' + mainFolderName + '" → ' + mainLink);

      } catch (rowErr) {
        Logger.log('❌ Dòng ' + currentRow + ': ' + rowErr.message);
        // Xóa placeholder → lần chạy sau thử lại
        sheet.getRange(currentRow, linkCol1Based).setValue('');
        SpreadsheetApp.flush();
      }
    }

  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// PARSE NGÀY ĐẦU TIÊN – cột J
// Ví dụ: "18/03/2026, 14h00-16h50, 20000\n19/03/2026, ..." → "18-03-2026"
// Cũng xử lý trường hợp ô là kiểu Date
// ============================================================
function parseFirstDate(value, tz) {
  if (value === null || value === undefined || value === '') return '';

  // Ô được Sheets nhận là Date
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, tz, 'dd-MM-yyyy');
  }

  // Ô dạng text: tìm ngày dd/MM/yyyy đầu tiên
  var m = value.toString().match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (!m) return '';

  var dd = ('0' + m[1]).slice(-2);
  var mm = ('0' + m[2]).slice(-2);
  return dd + '-' + mm + '-' + m[3];
}

// ============================================================
// PARSE KHỐI – xử lý nhiều dạng nhập liệu
// Ví dụ: "10,11,12" | "10;11" | "10 11 12" | 10 | "Khối 10"
// ============================================================
function parseKhoi(value) {
  if (value === null || value === undefined || value.toString().trim() === '') return [];

  var str = value.toString()
    .replace(/khối/gi, '')     // Bỏ chữ "Khối" nếu đã có
    .replace(/[,;|\s]+/g, ' ') // Chuẩn hóa dấu phân cách
    .trim();

  var parts = str.split(' ');
  var result = [];
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i].trim();
    if (p !== '') result.push(p);
  }
  return result;
}

// ============================================================
// TẠO / LẤY FOLDER – có cache PropertiesService chống tạo trùng
// ============================================================
function getOrCreateFolderCached(parentFolder, folderName) {
  var props    = PropertiesService.getScriptProperties();
  var cacheKey = 'f_' + parentFolder.getId() + '_' + folderName;

  var cachedId = props.getProperty(cacheKey);
  if (cachedId) {
    try {
      return DriveApp.getFolderById(cachedId);
    } catch (e) {
      props.deleteProperty(cacheKey); // Cache lỗi → tạo lại
    }
  }

  var folders = parentFolder.getFoldersByName(folderName);
  var folder  = folders.hasNext() ? folders.next() : parentFolder.createFolder(folderName);

  props.setProperty(cacheKey, folder.getId());
  return folder;
}

// ============================================================
// LÀM SẠCH TÊN FOLDER (bỏ ký tự đặc biệt Drive không chấp nhận)
// ============================================================
function cleanName(name) {
  return name.replace(/[\\/:*?"<>|]/g, '').trim();
}

// ============================================================
// CÀI / GỠ TRIGGER TỰ ĐỘNG (chạy mỗi 1 phút)
// ============================================================
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'autoCreateFolders') ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('autoCreateFolders')
    .timeBased()
    .everyMinutes(1)
    .create();

  Logger.log('✅ Trigger đã cài: chạy mỗi 1 phút.');
}

function removeTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'autoCreateFolders') ScriptApp.deleteTrigger(t);
  });
  Logger.log('🛑 Đã gỡ trigger.');
}

// ============================================================
// CHẠY THỦ CÔNG & XÓA CACHE (dùng khi test hoặc cần reset)
// ============================================================
function runNow() {
  autoCreateFolders();
}

function clearCache() {
  PropertiesService.getScriptProperties().deleteAllProperties();
  Logger.log('🧹 Đã xóa toàn bộ cache folder.');
}