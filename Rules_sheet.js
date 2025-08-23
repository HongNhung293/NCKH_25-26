//Hàm tạo cột Rules dựa trên số lượng file
function createRulesColumns() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Kiểm tra xem có sheet Rules không
    let rulesSheet = null;
    const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
    
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getName() === 'Rules') {
        rulesSheet = sheets[i];
        break;
      }
    }
    
    // Nếu không có sheet Rules thì tạo mới với 3 cột trống
    if (rulesSheet === null) {
      rulesSheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet('Rules');
      // Tạo header cho sheet Rules
      rulesSheet.getRange(1, 1, 1, 3).setValues([['SUBJECT', 'FOLDER', 'NUMBER OF FILES']]);
      rulesSheet.getRange(1, 1, 1, 3).setFontWeight('bold');
      rulesSheet.getRange(1, 1, 1, 3).setBackground('#d4e6f1');
      rulesSheet.autoResizeColumns(1, 3);
      ui.alert('Đã tạo sheet Rules mới với 3 cột cơ bản. Vui lòng nhập dữ liệu và chạy lại để tạo các cột chi tiết.');
      return;
    }
    
    // Nếu có sheet Rules rồi, kiểm tra dữ liệu
    const lastRow = rulesSheet.getLastRow();
    if (lastRow < 2) {
      ui.alert('Vui lòng nhập dữ liệu vào sheet Rules trước khi tạo cột.');
      return;
    }
    
    // Tìm giá trị lớn nhất trong cột "SỐ LƯỢNG FILE" (cột 3)
    let maxSoLuongFile = 0;
    for (let row = 2; row <= lastRow; row++) {
      const soLuongFile = rulesSheet.getRange(row, 3).getValue();
      if (soLuongFile && soLuongFile > maxSoLuongFile) {
        maxSoLuongFile = soLuongFile;
      }
    }
    
    if (maxSoLuongFile === 0) {
      ui.alert('Không tìm thấy số lượng file hợp lệ trong cột SỐ LƯỢNG FILE.');
      return;
    }
    
    // Xóa các cột cũ nếu có (từ cột D trở đi)
    // const maxCols = rulesSheet.getMaxColumns();
    // if (maxCols > 3) {
    //   rulesSheet.deleteColumns(4, maxCols - 3);
    // }

    var file_extentsion_rules = SpreadsheetApp.newDataValidation()
      .requireValueInList(required_file_extension, true) // true = cho phép nhập khác
      .setAllowInvalid(false) // không cho nhập giá trị khác ngoài list
      .build();

    var date_time_rules = SpreadsheetApp.newDataValidation()
      .requireDate() // tạo lịch chọn ngày
      .setAllowInvalid(false) // không cho nhập sai kiểu
      .build();
      
    // Tạo maxSoLuongFile * 3 cột
    let currentCol = 4; // Bắt đầu từ cột D (sau SỐ LƯỢNG FILE)
    let numberOfRequiredFiles = rulesSheet.getRange (lastRow, 3).getValue ()
    for (let i = 1; i <= numberOfRequiredFiles; i++) {
      // Tạo header cho 3 cột: LOẠI FILE, YÊU CẦU, HẠN NỘP
      rulesSheet.getRange(1, currentCol).setValue(`FILE TYPE ${i}`);
      rulesSheet.getRange(1, currentCol + 1).setValue(`REQUIREMENTS ${i}`);
      rulesSheet.getRange(1, currentCol + 2).setValue(`DUE DAY ${i}`);
      
      // Format header
      rulesSheet.getRange(1, currentCol, 1, 3).setFontWeight('bold');
      rulesSheet.getRange(1, currentCol, 1, 3).setBackground('#e6f3ff');
      
      if (lastRow > 1) {
        const fileRange = rulesSheet.getRange(lastRow, currentCol);
        const dateRange = rulesSheet.getRange(lastRow, currentCol + 2);

        fileRange.setDataValidation(file_extentsion_rules);
        dateRange.setDataValidation(date_time_rules).setNumberFormat("dd/MM/yyyy hh:mm");

        fileRange.setValue("*.pdf"); 
        dateRange.setValue(new Date()); // default = now
      }
      
      currentCol += 3;
    }
    
    // Auto resize columns
    // rulesSheet.autoResizeColumns(1, rulesSheet.getMaxColumns());
    
    // ui.alert(`Đã tạo thành công ${maxSoLuongFile * 3} cột cho sheet Rules (dựa trên giá trị lớn nhất ${maxSoLuongFile} trong cột SỐ LƯỢNG FILE)!`);
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}


