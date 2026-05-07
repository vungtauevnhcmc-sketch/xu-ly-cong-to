/**
 * MÃ NGUỒN DÀNH CHO GOOGLE APPS SCRIPT
 * 
 * 1. Mở Google Sheet của bạn.
 * 2. Chọn Tiện ích mở rộng -> Apps Script.
 * 3. Xóa toàn bộ code cũ và dán code bên dưới vào.
 * 4. Nhấn Deploy -> New deployment -> Chọn loại: Web App.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy URL được sinh ra và dán vào phần cấu hình của ứng dụng web.
 */

function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; // Lấy trang tính đầu tiên
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return responseJson({ status: 'success', data: [] });
    }
    
    const headers = data[0];
    const rows = data.slice(1);
    
    const result = rows.map(row => {
      let obj = {};
      headers.forEach((header, index) => {
        obj[header] = row[index] !== undefined ? row[index] : '';
      });
      return obj;
    });
    
    return responseJson({ status: 'success', data: result });
  } catch (error) {
    return responseJson({ status: 'error', message: error.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const data = payload.payload;
    
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; // Lấy trang tính đầu tiên
    const headers = sheet.getDataRange().getValues()[0];
    
    if (action === 'insert') {
      const newRow = headers.map(header => data[header] !== undefined ? data[header] : '');
      sheet.appendRow(newRow);
      return responseJson({ status: 'success', message: 'Thêm mới thành công' });
      
    } else if (action === 'update') {
      const sheetData = sheet.getDataRange().getValues();
      const rows = sheetData.slice(1);
      
      let rowIndexToUpdate = -1;
      
      // Tìm dòng cần cập nhật dựa vào Mã công tơ và Mã sổ
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        let obj = {};
        headers.forEach((header, index) => {
           obj[header] = row[index];
        });
        
        if (obj["MÃ CÔNG TƠ"] == data["MÃ CÔNG TƠ"] && obj["MÃ SỔ GHI CHỈ SỐ"] == data["MÃ SỔ GHI CHỈ SỐ"]) {
          rowIndexToUpdate = i + 2; // +1 cho header, +1 vì chỉ số dòng bắt đầu từ 1
          break;
        }
      }
      
      if (rowIndexToUpdate !== -1) {
        // Chỉ cập nhật các cột có trong payload
        const columnsToUpdate = ["NGƯỜI ĐƯỢC GIAO XỬ LÝ", "NGÀY XỬ LÝ", "KẾT QUẢ XỬ LÝ", "TRẠNG THÁI"];
        columnsToUpdate.forEach(colName => {
          const colIndex = headers.indexOf(colName);
          if (colIndex !== -1 && data.hasOwnProperty(colName)) {
            sheet.getRange(rowIndexToUpdate, colIndex + 1).setValue(data[colName]);
          }
        });
        return responseJson({ status: 'success', message: 'Cập nhật thành công' });
      } else {
        return responseJson({ status: 'error', message: 'Không tìm thấy bản ghi để cập nhật' });
      }
    }
    
    return responseJson({ status: 'error', message: 'Hành động không hợp lệ' });
    
  } catch (error) {
    return responseJson({ status: 'error', message: error.toString() });
  }
}

function responseJson(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// Xử lý CORS cho các OPTIONS request pre-flight
function doOptions(e) {
    return ContentService.createTextOutput("")
      .setMimeType(ContentService.MimeType.TEXT);
}
