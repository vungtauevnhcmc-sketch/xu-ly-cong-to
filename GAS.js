function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; // Lấy sheet đầu tiên
  var data = sheet.getDataRange().getDisplayValues();
  var headers = data[0];
  var rows = data.slice(1);

  // Parse dòng thành objects
  var result = rows.map(function(row) {
    var obj = {};
    headers.forEach(function(header, i) {
      obj[header] = row[i];
    });
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: result }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  // Dùng ScriptLock để tránh vấn đề ghi đè khi gửi nhiều dòng Excel cùng lúc (concurrent requests)
  var lock = LockService.getScriptLock();
  
  // Chờ tối đa 30s để có quyền ghi, chống đụng độ
  if (!lock.tryLock(30000)) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Hệ thống đang bận, vui lòng thử lại sau!' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    var payload = body.payload;

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    var data = sheet.getDataRange().getDisplayValues();
    var headers = data[0];

    // XỬ LÝ: TẢI EXCEL (THÊM HOẶC CẬP NHẬT LẦN BÁO)
    if (action === 'insert') {
      var maCongToIdx = headers.indexOf('MÃ CÔNG TƠ');
      var maSoIdx = headers.indexOf('MÃ SỔ GHI CHỈ SỐ');
      var existsRowIdx = -1;

      // Cố gắng tìm dòng trùng mã công tơ và mã sổ để xem có phải lỗi lặp lại hay không
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][maCongToIdx]).trim() === String(payload['MÃ CÔNG TƠ']).trim() && 
            String(data[i][maSoIdx]).trim() === String(payload['MÃ SỔ GHI CHỈ SỐ']).trim()) {
          existsRowIdx = i + 1; // +1 vì index 0 của data array = row 1 (headers), data index i = row (i+1)
          break;
        }
      }

      if (existsRowIdx > -1) {
        // RECORD CŨ -> Tăng [SỐ LẦN BÁO THÔNG TIN] & Đổi trạng thái -> [Đang xử lý]
        var soLanIdx = headers.indexOf('SỐ LẦN BÁO THÔNG TIN');
        var currentSoLan = sheet.getRange(existsRowIdx, soLanIdx + 1).getValue();
        currentSoLan = (Number(currentSoLan) || 1) + 1;

        headers.forEach(function(header, index) {
          // Chỉ cập nhật các field gửi bằng Excel (báo lỗi mới), không ghi đè mất người đã xử lý hoặc kết quả (trừ khi thiết lập lại tuỳ nhu cầu)
          if (payload[header] !== undefined && payload[header] !== '' && header !== 'SỐ LẦN BÁO THÔNG TIN') {
            sheet.getRange(existsRowIdx, index + 1).setValue(payload[header]);
          }
        });
        
        sheet.getRange(existsRowIdx, soLanIdx + 1).setValue(currentSoLan);
        sheet.getRange(existsRowIdx, headers.indexOf('TRẠNG THÁI') + 1).setValue('Đang xử lý'); // Mở lại trạng thái để đi xử lý
        sheet.getRange(existsRowIdx, headers.indexOf('KẾT QUẢ XỬ LÝ') + 1).setValue(''); // Xoá kết quả xử lý cũ
        
      } else {
        // KHÔNG TỒN TẠI -> Append Record mới
        var newRow = headers.map(function(header) {
          if (header === 'SỐ LẦN BÁO THÔNG TIN') return 1;
          if (header === 'TRẠNG THÁI') return 'Đang xử lý';
          return payload[header] !== undefined ? payload[header] : '';
        });
        sheet.appendRow(newRow);
      }

      return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
        .setMimeType(ContentService.MimeType.JSON);

    // XỬ LÝ: CẬP NHẬT (SAU KHI ĐI XỬ LÝ NGOÀI HIỆN TRƯỜNG VÀ VỀ LƯU KẾT QUẢ)
    } else if (action === 'update') {
      var maCongToIdx = headers.indexOf('MÃ CÔNG TƠ');
      var maSoIdx = headers.indexOf('MÃ SỔ GHI CHỈ SỐ');
      var existsRowIdx = -1;

      for (var j = 1; j < data.length; j++) {
        if (String(data[j][maCongToIdx]).trim() === String(payload['MÃ CÔNG TƠ']).trim() && 
            String(data[j][maSoIdx]).trim() === String(payload['MÃ SỔ GHI CHỈ SỐ']).trim()) {
          existsRowIdx = j + 1;
          break;
        }
      }

      if (existsRowIdx > -1) {
        headers.forEach(function(header, index) {
          if (payload[header] !== undefined) {
             sheet.getRange(existsRowIdx, index + 1).setValue(payload[header]);
          }
        });
        return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
          .setMimeType(ContentService.MimeType.JSON);
      } else {
         return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Không tìm thấy bản ghi để cập nhật' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    // Default error
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Action không hợp lệ!' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    // Luôn nhả khoá (unlock) kết thúc quá trình
    lock.releaseLock();
  }
}
