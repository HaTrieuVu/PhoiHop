function handleEditReport(data) {
  try {
    const { examCode, cauSo, dapAn, idFileBC, tenSheet } = data;

    // Mở file BC và lấy sheet cần xử lý
    const bcFile = SpreadsheetApp.openById(idFileBC);
    const bcSheet = bcFile.getSheetByName(tenSheet);
    if (!bcSheet) throw new Error(`Không tìm thấy sheet "${tenSheet}"`);

    const lastRow = bcSheet.getLastRow();
    const lastCol = bcSheet.getLastColumn();
    if (lastRow < 7) return;

    // Lấy toàn bộ dữ liệu từ dòng 7
    const dataRange = bcSheet.getRange(7, 1, lastRow - 6, lastCol);
    const allData = dataRange.getValues();

    // Tạo map cauSo -> dapAn để tra cứu nhanh
    const dapAnMap = {};
    dapAn.forEach(item => {
      dapAnMap[item.cauSo] = item;
    });

    for (let r = 0; r < allData.length; r++) {
      const row = allData[r];

      // Nếu cột L (index 11) rỗng thì dừng
      if (row[11] === '' || row[11] === null || row[11] === undefined) break;

      let diemHienTai = Number(row[11]);
      let soCauDung   = Number(row[7]);
      let soCauSai    = Number(row[8]);

      // Lặp qua từng câu cần sửa
      for (let d = 0; d < dapAn.length; d++) {
        const item     = dapAn[d];
        const cauSoNum = parseInt(item.cauSo, 10);
        const diem     = Number(item.diem) || 0;

        const idxDapAnGoc  = (cauSoNum - 1) * 3 + 13; // cột đáp án gốc
        const idxDapAnHS   = (cauSoNum - 1) * 3 + 14; // cột đáp án học sinh
        const idxTrangThai = (cauSoNum - 1) * 3 + 15; // cột trạng thái

        const trangThaiCu = row[idxTrangThai];

        if (item.dangCau === 'CD') {
          // --- Dạng chọn/điền ---
          const dapAnMoi = String(item.dapAn).replace(/\./g, ',');

          // Ghi đáp án mới vào mảng
          row[idxDapAnGoc] = dapAnMoi;

          if (trangThaiCu === 'Bỏ qua') continue;

          const dapAnHS = String(row[idxDapAnHS]).trim();
          const trangThaiMoi = (dapAnHS === dapAnMoi) ? 'Đúng' : 'Sai';

          // Ghi trạng thái mới
          row[idxTrangThai] = trangThaiMoi;

          if (trangThaiCu === 'Sai' && trangThaiMoi === 'Đúng') {
            soCauDung++;
            soCauSai--;
            diemHienTai += diem;
          } else if (trangThaiCu === 'Đúng' && trangThaiMoi === 'Sai') {
            soCauSai++;
            soCauDung--;
            diemHienTai -= diem;
          }
          // Sai->Sai hoặc Đúng->Đúng: không làm gì

        } else if (item.dangCau === 'DS') {
          // --- Dạng Đúng/Sai ---
          const dapAnGocStr = String(row[idxDapAnGoc]);
          const dapAnHSStr  = String(row[idxDapAnHS]);

          const dapAnGocArr = dapAnGocStr.split('|');
          const dapAnHSArr  = dapAnHSStr.split('|');

          // Tính số ý học sinh làm đúng theo đáp án CŨ
          let soYDungCu = 0;
          for (let y = 0; y < 4; y++) {
            if ((dapAnGocArr[y] || '').trim() === (dapAnHSArr[y] || '').trim()) soYDungCu++;
          }

          // Trừ điểm cũ
          diemHienTai -= _tinhDiemDS(soYDungCu, diem);

          // Quy đổi đáp án mới về dạng "Đúng|Sai|Đúng|Sai"
          // item.dapAn là mảng ["Đúng","Sai","Đúng","Sai"]
          const dapAnMoiArr = item.dapAn; // 4 phần tử
          const dapAnMoiStr = dapAnMoiArr.join('|');

          // Ghi đáp án mới vào mảng
          row[idxDapAnGoc] = dapAnMoiStr;

          if (trangThaiCu === 'Bỏ qua') continue;

          // Tính số ý học sinh làm đúng theo đáp án MỚI
          let soYDungMoi = 0;
          for (let y = 0; y < 4; y++) {
            if ((dapAnMoiArr[y] || '').trim() === (dapAnHSArr[y] || '').trim()) soYDungMoi++;
          }

          // Cộng điểm mới
          diemHienTai += _tinhDiemDS(soYDungMoi, diem);

          // Xác định trạng thái mới
          const trangThaiMoi = soYDungMoi > 0 ? 'Đúng' : 'Sai';
          row[idxTrangThai] = trangThaiMoi;

          if (trangThaiCu === 'Sai' && trangThaiMoi === 'Đúng') {
            soCauDung++;
            soCauSai--;
          } else if (trangThaiCu === 'Đúng' && trangThaiMoi === 'Sai') {
            soCauSai++;
            soCauDung--;
          }
        }
      } // end loop dapAn

      // Cập nhật điểm, số câu đúng, số câu sai vào mảng
      row[11] = Math.round(diemHienTai * 100) / 100;
      row[7]  = soCauDung;
      row[8]  = soCauSai;

      // Ghi lại toàn bộ dòng đó vào sheet
      bcSheet.getRange(r + 7, 1, 1, lastCol).setValues([row]);
    } // end loop rows

    // Cập nhật sheet theo dõi kỳ thi
    const followSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetById(FOLLOW_EXAMS_SHEET_ID);
    const followLastRow = followSheet.getLastRow();
    const colB = followSheet.getRange('B1:B' + followLastRow).getValues();

    for (let i = 0; i < colB.length; i++) {
      if (String(colB[i][0]).trim() === String(examCode).trim()) {
        const targetRow = i + 1;
        followSheet.getRange(targetRow, 28).setValue('Đang xử lý');   // cột AB (index 27 -> cột 28: Báo cáo)
        followSheet.getRange(targetRow, 40).setValue('');             // cột AN (index 39 -> cột 40: File báo cáo thi)
        followSheet.getRange(targetRow, 42).setValue('');             // cột AP (index 41 -> cột 42: Chuyển dữ liệu)
        break;
      }
    }

  } catch (error) {
    console.error('Lỗi xử lý file: ', error);
    throw new Error('Không thể xử lý file: ' + error.message);
  }
}