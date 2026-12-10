function showUploadFileForm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID) || ss.getSheetByName(FOLLOW_EXAMS_SHEET_NAME);
  const sourceLastRow = sourceSheet.getLastRow();

  let exams = [];
  if (sourceLastRow >= 3) {
    const colBIdx = COL_FOLLOW_EXAMS.ID_KY_THI;       // Cột B (1)
    const colACIdx = COL_FOLLOW_EXAMS.TRANG_THAI_TONG; // Cột AC (28)
    const examValues = sourceSheet.getRange(3, 1, sourceLastRow - 2, colACIdx + 1).getValues();

    exams = examValues
      .filter(row => {
        const examCode = String(row[colBIdx] || '').trim();
        const status = String(row[colACIdx] || '').trim();
        return examCode !== '' && status !== 'Done' && status !== 'Ko xử lý';
      })
      .map(row => String(row[colBIdx]).trim());
  }

  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.6.0/css/all.min.css">
        <style>
          *, *:before, *:after { box-sizing: border-box; }
          body { padding: 1em; font-family: "Open Sans", "Helvetica Neue", Helvetica, Arial, sans-serif; font-size: 15px; color: #b9b9b9; }
          .container { max-width: 38em; margin: 0 auto; padding: 2em 2.5em; background-color: #e3e3e3; border-radius: 4px; box-shadow: 0px 3px 10px -2px rgba(0,0,0,0.2); }
          .input-group { margin-bottom: 1em; position: relative; }
          input, select { width: 100%; padding: 1em 1em 1em 9.4em; background: #fff; border: 1px solid #e5e5e5; border-radius: 6px; transition: 0.35s; height: 3.4em; }
          input[type="file"] { padding-top: 0.85em; font-size: 0.9em; cursor: pointer; }
          input:focus, select:focus { outline: none; border-color: #2563eb; }
          .input-icon { position: absolute; top: 0; left: 0; width: 8em; height: 3.4em; line-height: 3.4em; text-align: center; pointer-events: none; font-size: 0.85em; color: #888; }
          .input-icon:after { content: ""; position: absolute; top: 0.6em; bottom: 0.6em; left: 8.2em; border-right: 1px solid #e5e5e5; transition: 0.35s; }
          .input-icon b { transition: 0.35s; }
          input:focus + .input-icon b { color: #1d4ed8; }
          input:focus + .input-icon:after { border-right-color: #1d4ed8; }
          button { width: 100%; padding: 1em; background: #2563eb; color: white; border: none; border-radius: 6px; font-size: 16px; font-weight: 600; cursor: pointer; transition: background 0.2s; margin-top: 0.5em; }
          button:hover:not(:disabled) { background: #1d4ed8; }
          button:disabled { background: #9ca3af; cursor: not-allowed; }
          .error { border-color: #ef4444 !important; }
          .error-message { color: #ef4444; font-size: 0.85em; margin-top: 0.35em; display: none; }
          .status-message { text-align: center; margin: 1em 0; font-weight: 500; display: none; }
          .loading { color: #2563eb; }
          .success { color: #10b981; }
          .optional { font-size: 0.75em; color: #aaa; font-style: italic; }
        </style>
      </head>
      <body>
        <div class="container">
          <form id="uploadForm" onsubmit="handleSubmit(event)">

            <div class="input-group">
              <input type="text" id="examSearch" name="exam"
                list="examList" placeholder="ID kỳ thi (hoặc tìm kiếm)"
                autocomplete="off" required>
              <div class="input-icon"><b>ID kỳ thi <span style="color: red">*</span></b></div>
              <datalist id="examList">
                ${exams.map(s => `<option value="${s.replace(/"/g, '&quot;')}">`).join('')}
              </datalist>
              <div class="error-message" id="exam-error">Vui lòng nhập ID kỳ thi</div>
            </div>

            <div class="input-group">
              <input type="file" id="fileAccUpload" accept=".xlsx,.xls,.csv" required>
              <div class="input-icon"><b>File TK <span style="color: red">*</span></b></div>
              <div class="error-message" id="fileAcc-error">Vui lòng chọn file tài khoản</div>
            </div>

            <div class="input-group">
              <input type="file" id="fileSbdUpload" accept=".xlsx,.xls,.csv">
              <div class="input-icon"><b>File SBD</b></div>
            </div>

            <div class="status-message loading" id="loading">
              <i class="fa-solid fa-spinner fa-spin"></i> Đang xử lý file...
            </div>
            <div class="status-message success" id="success">
              <i class="fa-solid fa-circle-check"></i> Tải lên và xử lý thành công!
            </div>

            <button type="submit" id="submitBtn">Tải lên & Xử lý</button>
          </form>
        </div>

        <script>
          async function handleSubmit(e) {
            e.preventDefault();

            const examInput = document.getElementById('examSearch');
            const fileAccInput = document.getElementById('fileAccUpload');
            const fileSbdInput = document.getElementById('fileSbdUpload');
            const loading = document.getElementById('loading');
            const success = document.getElementById('success');
            const btn = document.getElementById('submitBtn');

            // Reset lỗi
            examInput.classList.remove('error');
            fileAccInput.classList.remove('error');
            document.querySelectorAll('.error-message').forEach(el => el.style.display = 'none');
            loading.style.display = 'none';
            success.style.display = 'none';

            let hasError = false;

            if (!examInput.value.trim()) {
              examInput.classList.add('error');
              document.getElementById('exam-error').style.display = 'block';
              hasError = true;
            }

            if (!fileAccInput.files.length) {
              fileAccInput.classList.add('error');
              document.getElementById('fileAcc-error').style.display = 'block';
              hasError = true;
            }

            if (hasError) return;

            loading.style.display = 'block';
            btn.disabled = true;
            btn.textContent = 'Đang xử lý...';

            const examCode = examInput.value.trim();
            const fileAcc = fileAccInput.files[0];
            const fileSbd = fileSbdInput.files.length ? fileSbdInput.files[0] : null;

            // Đọc file Acc (bắt buộc)
            const readerAcc = new FileReader();
            readerAcc.onload = function(event) {
              const base64Acc = event.target.result.split(',')[1];

              let base64Sbd = null;
              let fileSbdName = null;
              let mimeSbd = null;

              if (fileSbd) {
                const readerSbd = new FileReader();
                readerSbd.onload = function(ev) {
                  base64Sbd = ev.target.result.split(',')[1];
                  sendToServer(examCode, fileAcc, base64Acc, fileSbd, base64Sbd);
                };
                readerSbd.readAsDataURL(fileSbd);
              } else {
                sendToServer(examCode, fileAcc, base64Acc, null, null);
              }
            };
            readerAcc.readAsDataURL(fileAcc);

            function sendToServer(examCode, fileAcc, base64Acc, fileSbd, base64Sbd) {
              google.script.run
                .withSuccessHandler(() => {
                  loading.style.display = 'none';
                  success.style.display = 'block';
                  btn.disabled = false;
                  btn.textContent = 'Tải lên & Xử lý';
                  setTimeout(() => {
                    success.style.display = 'none';
                    document.getElementById('uploadForm').reset();
                  }, 2200);
                })
                .withFailureHandler(err => {
                  loading.style.display = 'none';
                  btn.disabled = false;
                  btn.textContent = 'Tải lên & Xử lý';
                  alert('Lỗi: ' + (err.message || 'Có lỗi xảy ra khi xử lý file'));
                })
                .handleUploadFile({
                  exam: examCode,
                  accFileName: fileAcc.name,
                  accMimeType: fileAcc.type,
                  accBase64: base64Acc,
                  sbdFileName: fileSbd ? fileSbd.name : null,
                  sbdMimeType: fileSbd ? fileSbd.type : null,
                  sbdBase64: base64Sbd
                });
            }
          }
        </script>
      </body>
    </html>
  `)
  .setWidth(600)
  .setHeight(380);

  SpreadsheetApp.getUi().showModalDialog(html, 'Tải lên file tài khoản & SBD');
}