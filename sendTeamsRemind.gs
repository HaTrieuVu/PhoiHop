function sendTeamsRemind() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fileUrl = ss.getUrl();
  const fileName = ss.getName();
  const sourceSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID);
  const sheetName = sourceSheet.getName();
  const sheetId = sourceSheet.getSheetId();
  const sourceLastRow = getLastDataRowInColumn(sourceSheet);
  const sourceData = sourceSheet.getRange('A1:AB' + sourceLastRow).getDisplayValues();
  const dataToProcess = sourceData.slice(2)
    .map((row, idx) => ({row, rowNum: idx + 3}))
    .filter(({ row }) => {
      const gradeStr = String(row[7] || '');           // cột H (7): Khối
      const grades = gradeStr.split(',').map(g => g.trim());   // Tách và bỏ khoảng trắng
      
      const targetGrades = ['10', '11', '12'];
      const hasTargetGrade = grades.some(g => targetGrades.includes(g));

      return row[12] === 'Onluyen'       // cột M (12): Đề
          && row[24] !== 'Done'          // cột Y (24): Trạng thái ID
          && hasTargetGrade;
    });

  let rowTableExam = '';

  dataToProcess.forEach(({row, rowNum}, idx) => {
    const stt = idx + 1;
    const schoolName = row[3];           // cột D (3): Trường
    const grade = row[7];                // cột H (7): Khối
    const subject = row[6];              // cột G (6): Môn thi
    const examDateTime = row[9] ? row[9]?.split('\n').map(s => s.trim()).filter(s => s)[0] : ''; // cột J (9): Ngày - giờ thi
    const deadline = row[13];            // cột N (13): Deadline
    const fileManagerUrl = row[16];      // cột Q (16): Link ID
    const examType = row[5];             // cột F (5): Loại kỳ thi
    const schoolId = row[2];             // cột C (2): ID trường
    const filterOldFileID = sourceData.filter (r => {
      if (r[2] !== schoolId) return false;        // cột C (2): ID trường
      if (r[12] !== 'Onluyen') return false;      // cột M (12): Đề
      if (r[27] !== 'Done') return false;         // cột AB (27): Trạng thái cấu hình chính thức

      if (examType === 'Thi đánh giá năng lực') {
        return r[5] === 'Thi đánh giá năng lực';  // cột F (5): Loại kỳ thi
      } else {
        return r[5] !== 'Thi đánh giá năng lực';
      }
    });

    const oldExamFileID = filterOldFileID
      .map(r => {
        const firstExamDate = (r[9] || '')
          .split('\n')
          .flatMap(s => s.split(','))
          .map(s => s.trim())
          .filter(s => s)[0] || '';
        return `<a href='${r[16]}'>Ngày thi: ${firstExamDate}</a>`; // cột Q (16): Link ID
      })
      .join('<br>');
    
    rowTableExam += `
      <tr>
        <td>${stt}</td>
        <td>${schoolName}</td>
        <td>${grade}</td>
        <td>${subject}</td>
        <td>${examDateTime}</td>
        <td>${deadline}</td>
        <td><a href='${fileManagerUrl}'>link file</a></td>
        <td>${examType}</td>
        <td>${oldExamFileID}</td>
      </tr>`;
  });

  const now = new Date();

  let message = `<p><b>[REMIND - TẠO ĐỀ THI]</b></p>
    <br>
    <p><i>Xin chào Team Nội dung,</i></p>
    <br>
    <p>Tính đến <b>${formatDate(now, 'ddd-time')}</b>, còn <b>${dataToProcess.length}</b> nhiệm vụ tạo đề cho kỳ thi chưa hoàn thành:</p>
    <p></p>
    <table border="1" cellpadding="5" cellspacing="0" style="width:100%; border-collapse: collapse;">
      <tr>
        <th>STT</th>
        <th>Tên trường</th>
        <th>Khối lớp</th>
        <th>Môn thi</th>
        <th>Ngày thi</th>
        <th>Deadline</th>
        <th>Link file ID</th>
        <th>Loại kỳ thi</th>
        <th>File ID cũ</th>
      </tr>
      ${rowTableExam}
    </table>
    <p><br></p>
    <p>Vui lòng mở file "<b>${fileName}</b>" <a href="${fileUrl}#gid=${sheetId}">tại đây</a> để xem và cập nhật chi tiết tại sheet "<b>${sheetName}</b>".</p>
    <br>
    <p><i>Chúc mọi người một ngày làm việc hiệu quả!</i></p>
  `;

  // Gửi tin nhắn
  sendTeamMessage(message, '', TEAMS_TARGET_GROUP_NAME, []);
}