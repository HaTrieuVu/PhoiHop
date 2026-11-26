function showEditReportForm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sourceSheet = ss.getSheetById(FOLLOW_EXAMS_SHEET_ID);
  const sourceLastRow = sourceSheet.getLastRow();
  const examValues = sourceSheet.getRange("B3:Y" + sourceLastRow).getValues();
  const exams = examValues
    .filter(row => row[0] !== "" && typeof row[0] === "string")
    .map(row => row[0].trim());

  const cauSoList = Array.from({length: 200}, (_, i) => String(i + 1).padStart(3, '0'));

  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.6.0/css/all.min.css">
        <style>
          *, *:before, *:after { box-sizing: border-box; }
          body { padding: 1em; font-family: "Open Sans", "Helvetica Neue", Helvetica, Arial, sans-serif; font-size: 15px; color: #b9b9b9; }
          .container { max-width: 42em; margin: 0 auto; padding: 2em 2.5em; background-color: #e3e3e3; border-radius: 4px; box-shadow: 0px 3px 10px -2px rgba(0,0,0,0.2); }
          .input-group { margin-bottom: 1em; position: relative; }

          input[type="text"] { width: 100%; padding: 1em 1em 1em 9.4em; background: #fff; border: 1px solid #e5e5e5; border-radius: 6px; transition: 0.35s; height: 3.4em; }
          input[type="text"]:focus { outline: none; border-color: #2563eb; }
          .input-icon { position: absolute; top: 0; left: 0; width: 8em; height: 3.4em; line-height: 3.4em; text-align: center; pointer-events: none; font-size: 0.85em; color: #888; z-index: 1; }
          .input-icon:after { content: ""; position: absolute; top: 0.6em; bottom: 0.6em; left: 8.2em; border-right: 1px solid #e5e5e5; transition: 0.35s; }

          /* Multi-tag input */
          .tag-input-box {
            width: 100%; background: #fff;
            border: 1px solid #e5e5e5; border-radius: 6px;
            padding: 0.45em 0.7em 0.45em 9.4em;
            display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 0.35em;
            cursor: text; transition: border 0.35s; position: relative; min-height: 3.4em;
          }
          .tag-input-box.focused { border-color: #2563eb; }
          .tag-input-box.error-border { border-color: #ef4444 !important; }
          .tags-wrap { display: flex; flex-wrap: wrap; gap: 0.35em; align-items: center; flex: 1; }
          .tag { display: inline-flex; align-items: center; background: #2563eb; color: #fff; border-radius: 4px; padding: 0.18em 0.55em; font-size: 0.82em; gap: 0.35em; }
          .tag .remove-tag { cursor: pointer; font-size: 0.9em; opacity: 0.8; }
          .tag .remove-tag:hover { opacity: 1; }
          input[type="text"].tag-text-input { outline: none; background: transparent; color: #333; min-width: 8em; width: 8em; padding: 0.2em 0; flex-shrink: 0; height: 2.4em; text-align: center}
          .tag-dropdown {
            position: absolute; top: calc(100% + 4px); left: 0; right: 0;
            background: #fff; border: 1px solid #e5e5e5; border-radius: 6px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.12); z-index: 999;
            max-height: 180px; overflow-y: auto; display: none;
          }
          .tag-dropdown.open { display: block; }
          .dropdown-item {
            padding: 0.55em 1em; cursor: pointer; font-size: 0.9em; color: #333;
            display: flex; align-items: center; gap: 0.5em; transition: background 0.15s;
          }
          .dropdown-item:hover { background: #eff6ff; }
          .dropdown-item.selected { color: #2563eb; font-weight: 600; }
          .dropdown-item .check-icon { width: 1em; text-align: center; font-size: 0.85em; }
          .dropdown-empty { padding: 0.6em 1em; color: #aaa; font-size: 0.88em; }

          /* Bảng đáp án */
          .dapan-section { margin-bottom: 1em; }
          .dapan-label { font-size: 0.88em; color: #666; font-weight: 600; margin-bottom: 0.5em; padding-left: 0.2em; }
          #dapanTable { width: 100%; border-collapse: collapse; background: #fff; border-radius: 6px; overflow: hidden; border: 1px solid #e5e5e5; font-size: 0.88em; }
          #dapanTable th { background: #f3f4f6; color: #555; font-weight: 600; padding: 0.6em 0.5em; text-align: center; border-bottom: 1px solid #e5e5e5; }
          #dapanTable td { padding: 0.5em 0.4em; border-bottom: 1px solid #f0f0f0; text-align: center; color: #333; vertical-align: middle; }
          #dapanTable tr:last-child td { border-bottom: none; }

          .dang-select { font-size: 0.82em; padding: 0.25em 0.3em; border: 1px solid #d1d5db; border-radius: 4px; background: #fff; color: #333; cursor: pointer; width: 100%; }
          .dang-select:focus { outline: none; border-color: #2563eb; }

          .ds-group { display: flex; gap: 0.6em; justify-content: center; flex-wrap: wrap; }
          .ds-item { display: flex; flex-direction: column; align-items: center; gap: 2px; }
          .ds-item span { font-size: 0.72em; color: #888; }
          .ds-btn-pair { display: flex; gap: 3px; }
          .ds-btn { padding: 0.22em 0.48em; border: 1px solid #d1d5db; border-radius: 4px; cursor: pointer; font-size: 0.8em; background: #f9fafb; color: #555; transition: 0.15s; }
          .ds-btn.selected-dung { background: #10b981; color: #fff; border-color: #10b981; }
          .ds-btn.selected-sai { background: #ef4444; color: #fff; border-color: #ef4444; }
          input[type="text"].dien-input { width: 85%; padding: 0.28em 0.45em; border: 1px solid #d1d5db; border-radius: 4px; font-size: 0.88em; text-align: center; }
          input[type="text"].diem-input { width: 70px; padding: 0.28em 0.45em; border: 1px solid #d1d5db; border-radius: 4px; font-size: 0.88em; text-align: center; }

          button[type="submit"] { width: 100%; padding: 1em; background: #2563eb; color: white; border: none; border-radius: 6px; font-size: 16px; font-weight: 600; cursor: pointer; transition: background 0.2s; margin-top: 0.5em; }
          button[type="submit"]:hover:not(:disabled) { background: #1d4ed8; }
          button[type="submit"]:disabled { background: #9ca3af; cursor: not-allowed; }
          .error-border { border-color: #ef4444 !important; }
          .error-message { color: #ef4444; font-size: 0.85em; margin-top: 0.35em; display: none; }
          .status-message { text-align: center; margin: 1em 0; font-weight: 500; display: none; }
          .loading-msg { color: #2563eb; }
          .success-msg { color: #10b981; }
          .empty-note { color: #aaa; font-size: 0.85em; text-align: center; padding: 0.8em; }
        </style>
      </head>
      <body>
        <div class="container">
          <form id="uploadForm" onsubmit="handleSubmit(event)">

            <!-- ID kỳ thi -->
            <div class="input-group">
              <input type="text" id="examSearch" list="examList" placeholder="Nhập hoặc tìm kiếm ID kỳ thi" autocomplete="off" required>
              <div class="input-icon"><b>ID kỳ thi <span style="color:red">*</span></b></div>
              <datalist id="examList">
                ${exams.map(s => `<option value="${s.replace(/"/g, '&quot;')}">`).join('')}
              </datalist>
              <div class="error-message" id="exam-error">Vui lòng nhập ID kỳ thi</div>
            </div>

            <!-- ID file BC -->
            <div class="input-group">
              <input type="text" id="idFileBC" placeholder="Paste Google Sheet ID của file BC" required>
              <div class="input-icon"><b>ID file BC <span style="color:red">*</span></b></div>
              <div class="error-message" id="idBC-error">Vui lòng nhập ID file BC</div>
            </div>

            <!-- Tên sheet -->
            <div class="input-group">
              <input type="text" id="tenSheet" placeholder="Nhập tên sheet cần xử lý" required>
              <div class="input-icon"><b>Tên sheet <span style="color:red">*</span></b></div>
              <div class="error-message" id="tenSheet-error">Vui lòng nhập tên sheet</div>
            </div>

            <!-- Câu số (multi-tag) -->
            <div class="input-group" id="cauSoGroup">
              <div class="tag-input-box" id="cauSoTagBox" onclick="focusTagInput('cauSo')">
                <div id="cauSoBox" class="tags-wrap"></div>
                <input class="tag-text-input" id="cauSoInput" type="text" placeholder="Chọn câu..."
                  autocomplete="off"
                  oninput="filterDropdown('cauSo')"
                  onfocus="openDropdown('cauSo')"
                  onblur="closeDropdown('cauSo')"
                  onkeydown="handleTagKey(event,'cauSo')">
              </div>
              <div class="input-icon" style="height:auto;min-height:3.4em;line-height:3.4em;top:0;">
                <b>Câu số <span style="color:red">*</span></b>
              </div>
              <div class="tag-dropdown" id="cauSoDropdown"></div>
              <div class="error-message" id="cauSo-error">Vui lòng chọn ít nhất 1 câu</div>
            </div>

            <!-- Bảng đáp án -->
            <div class="dapan-section">
              <div class="dapan-label">Đáp án đúng + câu số + dạng câu hỏi <span style="color:red">*</span></div>
              <div id="dapanContainer">
                <div class="empty-note">Vui lòng chọn Câu số để nhập đáp án</div>
              </div>
              <div class="error-message" id="dapan-error">Vui lòng nhập đầy đủ đáp án cho tất cả các câu</div>
            </div>

            <div class="status-message loading-msg" id="loading">
              <i class="fa-solid fa-spinner fa-spin"></i> Đang xử lý...
            </div>
            <div class="status-message success-msg" id="success">
              <i class="fa-solid fa-circle-check"></i> Xử lý thành công!
            </div>

            <button type="submit" id="submitBtn">Xác nhận & Xử lý</button>
          </form>
        </div>

        <script>
          const SOURCES = {
            cauSo: ${JSON.stringify(cauSoList)}
          };

          const state = { cauSo: [] };
          const rowDangCau = {};

          window.onload = function() {
            renderDropdown('cauSo');
          };

          function focusTagInput(field) {
            document.getElementById(field + 'Input').focus();
          }

          function openDropdown(field) {
            document.getElementById(field + 'TagBox').classList.add('focused');
            renderDropdown(field);
            document.getElementById(field + 'Dropdown').classList.add('open');
          }

          function closeDropdown(field) {
            setTimeout(() => {
              document.getElementById(field + 'Dropdown').classList.remove('open');
              document.getElementById(field + 'TagBox').classList.remove('focused');
              document.getElementById(field + 'Input').value = '';
              renderDropdown(field);
            }, 180);
          }

          function filterDropdown(field) {
            renderDropdown(field);
            document.getElementById(field + 'Dropdown').classList.add('open');
          }

          function renderDropdown(field) {
            const query = document.getElementById(field + 'Input').value.trim().toLowerCase();
            const dropdown = document.getElementById(field + 'Dropdown');
            const items = SOURCES[field].filter(v => v.toLowerCase().includes(query));
            if (items.length === 0) {
              dropdown.innerHTML = '<div class="dropdown-empty">Không tìm thấy kết quả</div>';
              return;
            }
            dropdown.innerHTML = items.map(v => {
              const isSel = state[field].includes(v);
              return \`<div class="dropdown-item \${isSel ? 'selected' : ''}" onmousedown="toggleTag('\${field}','\${v}')">
                <span class="check-icon">\${isSel ? '✓' : ''}</span>\${v}
              </div>\`;
            }).join('');
          }

          function toggleTag(field, value) {
            const idx = state[field].indexOf(value);
            if (idx === -1) {
              state[field].push(value);
            } else {
              state[field].splice(idx, 1);
              rebuildRowDangCau();
            }
            renderTags(field);
            renderDropdown(field);
            renderDapanTable();
          }

          function rebuildRowDangCau() {
            const saved = {};
            state.cauSo.forEach((cs, i) => { saved[cs] = rowDangCau[i] || 'CD'; });
            state.cauSo.forEach((cs, i) => { rowDangCau[i] = saved[cs] || 'CD'; });
          }

          function renderTags(field) {
            const box = document.getElementById(field + 'Box');
            box.innerHTML = '';
            state[field].forEach(v => {
              const tag = document.createElement('span');
              tag.className = 'tag';
              tag.innerHTML = \`\${v} <span class="remove-tag" onmousedown="event.stopPropagation();toggleTag('\${field}','\${v}')">×</span>\`;
              box.appendChild(tag);
            });
          }

          function handleTagKey(e, field) {
            if (e.key === 'Enter') {
              e.preventDefault();
              const query = document.getElementById(field + 'Input').value.trim();
              const match = SOURCES[field].find(v => v.toLowerCase() === query.toLowerCase());
              if (match) toggleTag(field, match);
            }
            if (e.key === 'Backspace' && document.getElementById(field + 'Input').value === '' && state[field].length > 0) {
              toggleTag(field, state[field][state[field].length - 1]);
            }
          }

          function onDangCauChange(sel, rowIdx) {
            rowDangCau[rowIdx] = sel.value;
            renderDapanCell(rowIdx, sel.value);
          }

          function renderDapanCell(rowIdx, dangCau) {
            const td = document.getElementById('dapan-cell-' + rowIdx);
            if (!td) return;
            if (dangCau === 'DS') {
              td.innerHTML = '<div class="ds-group">' +
                [1,2,3,4].map(j => \`
                  <div class="ds-item">
                    <span>Ý \${j}</span>
                    <div class="ds-btn-pair">
                      <button type="button" class="ds-btn" data-row="\${rowIdx}" data-y="\${j}" data-val="Đúng" onclick="selectDS(this)">Đ</button>
                      <button type="button" class="ds-btn" data-row="\${rowIdx}" data-y="\${j}" data-val="Sai"  onclick="selectDS(this)">S</button>
                    </div>
                  </div>\`).join('') +
              '</div>';
            } else {
              td.innerHTML = \`<input class="dien-input" type="text" data-row="\${rowIdx}" placeholder="Nhập đáp án">\`;
            }
          }

          function renderDapanTable() {
            const cauSoSel = state.cauSo;
            const container = document.getElementById('dapanContainer');

            if (cauSoSel.length === 0) {
              container.innerHTML = '<div class="empty-note">Vui lòng chọn Câu số để nhập đáp án</div>';
              delete container.dataset.rows;
              return;
            }

            cauSoSel.forEach((_, i) => { if (!rowDangCau[i]) rowDangCau[i] = 'CD'; });

            let tableHtml = \`<table id="dapanTable">
              <thead><tr>
                <th style="width:2.2em">#</th>
                <th style="width:4em">Câu</th>
                <th style="width:8em">Dạng câu</th>
                <th>Đáp án đúng</th>
                <th style="width:5em">Điểm</th>
              </tr></thead><tbody>\`;

            cauSoSel.forEach((cs, i) => {
              const dang = rowDangCau[i] || 'CD';
              const dangSelectHtml = \`
                <select class="dang-select" onchange="onDangCauChange(this, \${i})">
                  <option value="CD" \${dang === 'CD' ? 'selected' : ''}>Chọn/điền</option>
                  <option value="DS" \${dang === 'DS' ? 'selected' : ''}>Đ/S</option>
                </select>\`;

              let dapAnCellContent = '';
              if (dang === 'DS') {
                dapAnCellContent = '<div class="ds-group">' +
                  [1,2,3,4].map(j => \`
                    <div class="ds-item">
                      <span>Ý \${j}</span>
                      <div class="ds-btn-pair">
                        <button type="button" class="ds-btn" data-row="\${i}" data-y="\${j}" data-val="Đúng" onclick="selectDS(this)">Đ</button>
                        <button type="button" class="ds-btn" data-row="\${i}" data-y="\${j}" data-val="Sai"  onclick="selectDS(this)">S</button>
                      </div>
                    </div>\`).join('') +
                '</div>';
              } else {
                dapAnCellContent = \`<input class="dien-input" type="text" data-row="\${i}" placeholder="Nhập đáp án">\`;
              }

              tableHtml += \`<tr>
                <td>\${i+1}</td>
                <td>\${cs}</td>
                <td>\${dangSelectHtml}</td>
                <td id="dapan-cell-\${i}">\${dapAnCellContent}</td>
                <td><input class="diem-input" type="text" data-row="\${i}" placeholder="0"></td>
              </tr>\`;
            });

            tableHtml += '</tbody></table>';
            container.innerHTML = tableHtml;
            container.dataset.rows = JSON.stringify(cauSoSel.map((cs, i) => ({ cauSo: cs, dangCau: rowDangCau[i] || 'CD' })));
          }

          function selectDS(btn) {
            const row = btn.dataset.row;
            const y = btn.dataset.y;
            document.querySelectorAll(\`.ds-btn[data-row="\${row}"][data-y="\${y}"]\`).forEach(b => {
              b.classList.remove('selected-dung', 'selected-sai');
            });
            btn.classList.add(btn.dataset.val === 'Đúng' ? 'selected-dung' : 'selected-sai');
          }

          function collectDapAn() {
            const container = document.getElementById('dapanContainer');
            const rows = JSON.parse(container.dataset.rows || '[]');
            let result = [], valid = true;
            rows.forEach((row, i) => {
              const sel = document.querySelector(\`#dapanTable tbody tr:nth-child(\${i+1}) .dang-select\`);
              const dangCau = sel ? sel.value : row.dangCau;
              const diemInp = document.querySelector(\`.diem-input[data-row="\${i}"]\`);
              const diem = diemInp ? diemInp.value.trim() : '';
              if (dangCau === 'DS') {
                let yArr = [];
                for (let j = 1; j <= 4; j++) {
                  const btn = document.querySelector(\`.ds-btn.selected-dung[data-row="\${i}"][data-y="\${j}"], .ds-btn.selected-sai[data-row="\${i}"][data-y="\${j}"]\`);
                  if (!btn) valid = false;
                  yArr.push(btn ? btn.dataset.val : null);
                }
                result.push({ cauSo: row.cauSo, dangCau: 'DS', dapAn: yArr, diem: diem });
              } else {
                const inp = document.querySelector(\`.dien-input[data-row="\${i}"]\`);
                const val = inp ? inp.value.trim() : '';
                if (!val) valid = false;
                result.push({ cauSo: row.cauSo, dangCau: 'CD', dapAn: val, diem: diem });
              }
            });
            return { valid, result };
          }

          async function handleSubmit(e) {
            e.preventDefault();
            const examInput     = document.getElementById('examSearch');
            const idFileBCInput = document.getElementById('idFileBC');
            const tenSheetInput = document.getElementById('tenSheet');
            const loading = document.getElementById('loading');
            const success = document.getElementById('success');
            const btn     = document.getElementById('submitBtn');

            document.querySelectorAll('.error-message').forEach(el => el.style.display = 'none');
            document.querySelectorAll('.error-border').forEach(el => el.classList.remove('error-border'));
            loading.style.display = 'none';
            success.style.display = 'none';

            let hasError = false;

            if (!examInput.value.trim()) {
              examInput.classList.add('error-border');
              document.getElementById('exam-error').style.display = 'block';
              hasError = true;
            }
            if (!idFileBCInput.value.trim()) {
              idFileBCInput.classList.add('error-border');
              document.getElementById('idBC-error').style.display = 'block';
              hasError = true;
            }
            if (!tenSheetInput.value.trim()) {
              tenSheetInput.classList.add('error-border');
              document.getElementById('tenSheet-error').style.display = 'block';
              hasError = true;
            }
            if (state.cauSo.length === 0) {
              document.getElementById('cauSoTagBox').classList.add('error-border');
              document.getElementById('cauSo-error').style.display = 'block';
              hasError = true;
            }
            if (hasError) return;

            const { valid: dapAnValid, result: dapAnData } = collectDapAn();
            if (!dapAnValid || dapAnData.length === 0) {
              document.getElementById('dapan-error').style.display = 'block';
              return;
            }

            loading.style.display = 'block';
            btn.disabled = true;
            btn.textContent = 'Đang xử lý...';

            google.script.run
              .withSuccessHandler(() => {
                loading.style.display = 'none';
                success.style.display = 'block';
                btn.disabled = false;
                btn.textContent = 'Xác nhận & Xử lý';
                setTimeout(() => {
                  success.style.display = 'none';
                  document.getElementById('uploadForm').reset();
                  state.cauSo = [];
                  Object.keys(rowDangCau).forEach(k => delete rowDangCau[k]);
                  renderTags('cauSo');
                  document.getElementById('dapanContainer').innerHTML = '<div class="empty-note">Vui lòng chọn Câu số để nhập đáp án</div>';
                  delete document.getElementById('dapanContainer').dataset.rows;
                }, 2200);
              })
              .withFailureHandler(err => {
                loading.style.display = 'none';
                btn.disabled = false;
                btn.textContent = 'Xác nhận & Xử lý';
                alert('Lỗi: ' + (err.message || 'Có lỗi xảy ra khi xử lý'));
              })
              .handleEditReport({
                examCode: examInput.value.trim(),
                cauSo:    state.cauSo,
                dapAn:    dapAnData,
                idFileBC: idFileBCInput.value.trim(),
                tenSheet: tenSheetInput.value.trim()
              });
          }
        </script>
      </body>
    </html>
  `)
  .setWidth(640)
  .setHeight(580);

  SpreadsheetApp.getUi().showModalDialog(html, 'Nhập thông tin sửa đáp án');
}