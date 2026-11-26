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