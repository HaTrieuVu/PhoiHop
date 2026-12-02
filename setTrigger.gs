function setTrigger() {
  // Xóa trigger cũ
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'sendTeamsRemind') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  const targetDate = new Date();

  // 0 = Chủ nhật
  if (targetDate.getDay() === 0) {
    Logger.log('Hôm nay là Chủ nhật, không tạo trigger.');
    return;
  }

  targetDate.setHours(9, 0, 0, 0);

  ScriptApp.newTrigger('sendTeamsRemind')
    .timeBased()
    .at(targetDate)
    .inTimezone('Asia/Ho_Chi_Minh')
    .create();
}

/**
 * Chạy hàm này 1 lần duy nhất để đăng ký Installable Trigger "Khi chỉnh sửa" (onEdit)
 * cho chức năng gửi cấu hình kỳ thi ở cột AA trên sheet "Theo dõi".
 */
function setupFollowExamsEditTrigger() {
  const handlerName = 'handleOnEditFollowExams';

  // Xóa trigger cũ nếu đã tồn tại để tránh bị chạy lặp 2 lần
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Tạo mới Installable Trigger lắng nghe sự kiện onEdit của Spreadsheet hiện tại
  ScriptApp.newTrigger(handlerName)
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  Logger.log(`✅ Đã cài đặt thành công trigger cho hàm ${handlerName}`);
}

/**
 * Hàm xử lý sự kiện khi người dùng chọn "Chờ gửi" ở cột AA trên sheet "Theo dõi"
 */
/**
 * Hàm xử lý sự kiện khi người dùng chọn "Chờ gửi" ở cột AA trên sheet "Theo dõi"
 */
function handleOnEditFollowExams(e) {
  if (!e || !e.range) return;

  const range = e.range;
  const sheet = range.getSheet();

  // Chỉ xử lý trên sheet "Theo dõi"
  if (sheet.getName() !== FOLLOW_EXAMS_SHEET_NAME) return;

  const rowIndex = range.getRow();
  const colIndex = range.getColumn(); // 1-based

  // Kiểm tra đúng cột AA (COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1) và từ dòng dữ liệu bắt đầu
  if (rowIndex < ROW_FOLLOW_EXAMS_START) return;
  if (colIndex !== COL_FOLLOW_EXAMS.GUI_THONG_TIN_CAU_HINH + 1) return;

  const oldValue = String(e.oldValue !== undefined ? e.oldValue : '').trim();
  const newValue = String(e.value !== undefined ? e.value : range.getValue()).trim();

  if (newValue === "Chờ gửi") {
    // Cảnh báo xác nhận nếu người dùng chuyển từ "Đã gửi" -> "Chờ gửi"
    if (oldValue === "Đã gửi") {
      try {
        const ui = SpreadsheetApp.getUi();
        const response = ui.alert(
          "Xác nhận gửi lại cấu hình",
          `Bạn có chắc chắn muốn cập nhật lại dữ liệu và gửi lại thông báo cấu hình lên Teams không?`,
          ui.ButtonSet.YES_NO
        );

        // Nếu chọn No hoặc tắt hộp thoại -> hoàn tác về "Đã gửi" và dừng xử lý
        if (response !== ui.Button.YES) {
          range.setValue("Đã gửi");
          sheet.getParent().toast(`Đã hủy thao tác gửi lại ở dòng ${rowIndex}.`, "Đã hủy", 4);
          return;
        }
      } catch (uiErr) {
        Logger.log(`Không thể mở hộp thoại xác nhận UI: ${uiErr.message}`);
      }
    }

    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(30000);
      processFollowExamConfigRow(sheet, rowIndex);
    } finally {
      lock.releaseLock();
    }
  }
}