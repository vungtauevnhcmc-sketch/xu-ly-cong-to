// Mã code Google Apps Script (GAS)
// Vui lòng copy toàn bộ nội dung này và dán vào Google Apps Script của bạn.
// Cách thực hiện:
// 1. Mở file Google Sheet của bạn.
// 2. Chọn Tiện ích mở rộng (Extensions) -> Apps Script.
// 3. Xóa code cũ và dán toàn bộ code dưới đây vào.
// 4. Nhấn Deploy -> New Deployment -> Chọn loại là Web App.
// 5. Execute as: Me. Who has access: Anyone.
// 6. Nhấn Deploy và copy Web App URL dán vào ứng dụng web.

const SHEET_NAME = 'Trang tính 1'; // Đổi tên trang tính nếu cần

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const headers = data[0];
  const rows = data.slice(1);
  const result = rows.map(row => {
    let obj = {};
    headers.forEach((header, index) => {
      obj[header] = row[index];
    });
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: result }))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*");
}

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const params = JSON.parse(e.postData.contents);
    const action = params.action; // 'insert' or 'update'
    const payload = params.payload;

    if (action === 'insert') {
      return handleInsert(sheet, payload);
    } else if (action === 'update') {
      return handleUpdate(sheet, payload);
    } else {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Action not valid' }))
        .setMimeType(ContentService.MimeType.JSON)
        .setHeader("Access-Control-Allow-Origin", "*");
    }
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  }
}

function handleInsert(sheet, payload) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  // Tìm xem có tồn tại Mã công tơ và Mã sổ ghi chỉ số không
  const maCongToColIndex = headers.indexOf('MÃ CÔNG TƠ');
  const maSoColIndex = headers.indexOf('MÃ SỔ GHI CHỈ SỐ');
  const soLanBaoColIndex = headers.indexOf('SỐ LẦN BÁO THÔNG TIN');

  let rowIndexToUpdate = -1;
  let currentSoLanBao = 0;

  for (let i = 1; i < data.length; i++) {
    if (data[i][maCongToColIndex] == payload['MÃ CÔNG TƠ'] && data[i][maSoColIndex] == payload['MÃ SỔ GHI CHỈ SỐ']) {
      rowIndexToUpdate = i + 1; // 1-based index cho sheet
      currentSoLanBao = parseInt(data[i][soLanBaoColIndex]) || 0;
      break;
    }
  }

  if (rowIndexToUpdate !== -1) {
    // Nếu tồn tại thì tăng SỐ LẦN BÁO THÔNG TIN
    sheet.getRange(rowIndexToUpdate, soLanBaoColIndex + 1).setValue(currentSoLanBao + 1);
    
    // Cập nhật thêm các trường khác nếu cần thiết (cột 1 đến 12)
    headers.forEach((header, index) => {
      if (payload[header] !== undefined && header !== 'SỐ LẦN BÁO THÔNG TIN' && header !== 'TRẠNG THÁI' && header !== 'KẾT QUẢ XỬ LÝ' && header !== 'NGƯỜI ĐƯỢC GIAO XỬ LÝ' && header !== 'NGÀY XỬ LÝ') {
        sheet.getRange(rowIndexToUpdate, index + 1).setValue(payload[header] !== null ? payload[header] : "");
      }
    });

    return ContentService.createTextOutput(JSON.stringify({ status: 'success', message: 'Record updated (count incremented)' }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  } else {
    // Nếu không tồn tại thì thêm dòng mới
    let newRow = new Array(headers.length).fill("");
    payload['SỐ LẦN BÁO THÔNG TIN'] = 1;
    payload['TRẠNG THÁI'] = payload['TRẠNG THÁI'] || 'Chưa xử lý';
    
    headers.forEach((header, index) => {
       if (payload[header] !== undefined) {
          newRow[index] = payload[header];
       }
    });
    
    sheet.appendRow(newRow);
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', message: 'New record added' }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  }
}

function handleUpdate(sheet, payload) {
  // payload cần có MÃ SỔ GHI CHỈ SỐ và MÃ CÔNG TƠ để định danh record, cộng với dữ liệu cần update
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  const maCongToColIndex = headers.indexOf('MÃ CÔNG TƠ');
  const maSoColIndex = headers.indexOf('MÃ SỔ GHI CHỈ SỐ');
  
  let rowIndexToUpdate = -1;

  for (let i = 1; i < data.length; i++) {
    if (data[i][maCongToColIndex] == payload['MÃ CÔNG TƠ'] && data[i][maSoColIndex] == payload['MÃ SỔ GHI CHỈ SỐ']) {
      rowIndexToUpdate = i + 1;
      break;
    }
  }

  if (rowIndexToUpdate !== -1) {
    headers.forEach((header, index) => {
      if (payload[header] !== undefined) {
         // Fix format ngày tháng nếu cần
         sheet.getRange(rowIndexToUpdate, index + 1).setValue(payload[header] !== null ? payload[header] : "");
      }
    });
    
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', message: 'Record updated' }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  } else {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Record not found' }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  }
}

function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.TEXT)
    .setHeader("Access-Control-Allow-Origin", "*")
    .setHeader("Access-Control-Allow-Methods", "POST, GET, OPTIONS")
    .setHeader("Access-Control-Allow-Headers", "Content-Type");
}
