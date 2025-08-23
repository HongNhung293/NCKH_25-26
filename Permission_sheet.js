//===========================================
// PERMISSION SHEET FUNCTIONS
//===========================================

function createPermissionSheet() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // Kiểm tra sheet Create Folder có tồn tại không
    let createFolderSheet = null;
    let classListSheet = null;
    
    try {
      createFolderSheet = spreadsheet.getSheetByName('Create Folder');
      classListSheet = spreadsheet.getSheetByName('Class List');
    } catch (e) {
      ui.alert('Vui lòng tạo sheet "Create Folder" và "Class List" trước!');
      return;
    }
    
    if (!createFolderSheet || !classListSheet) {
      ui.alert('Không tìm thấy sheet "Create Folder" hoặc "Class List"!');
      return;
    }
    
    // Lấy Root Folder ID từ user
    const rootFolderId = ui.prompt('Nhập ID của Root Folder để tạo các folder thực tế:', ui.ButtonSet.OK_CANCEL);
    if (rootFolderId.getSelectedButton() !== ui.Button.OK || !rootFolderId.getResponseText()) {
      ui.alert('Đã hủy hoặc không nhập Root Folder ID!');
      return;
    }
    
    console.log('Starting to create Permission sheet...');
    
    // Tạo hoặc lấy sheet Permission
    let permissionSheet = null;
    try {
      permissionSheet = spreadsheet.getSheetByName('Permission');
      permissionSheet.clear(); // Xóa dữ liệu cũ
    } catch (e) {
      permissionSheet = spreadsheet.insertSheet('Permission');
    }
    
    console.log('Permission sheet created/cleared');
    
    // Tạo header cho Permission sheet (chỉ 3 levels)
    const headers = ['STT', 'Root Folder'];
    const totalLevels = 3;
    
    for (let i = 1; i <= totalLevels; i++) {
      headers.push(`LEVEL ${i}`, `ID thư mục`, `Email`, `Permission`);
    }
    
    permissionSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    permissionSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    permissionSheet.getRange(1, 1, 1, headers.length).setBackground('#ffe6e6');
    
    console.log('Headers created');
    
    // Lấy dữ liệu từ Class List để có email nhóm trưởng
    const classListData = getClassListData(classListSheet);
    console.log('Class list data loaded:', classListData.length, 'rows');
    
    // Tạo dữ liệu permission dựa trên Create Folder sheet
    const permissionData = generatePermissionFromCreateFolder(createFolderSheet, classListData, rootFolderId.getResponseText());
    console.log('Permission data generated:', permissionData.length, 'rows');
    
    // Debug: Log sample data
    if (permissionData.length > 0) {
      console.log('Sample permission data row:', permissionData[0]);
      console.log('Data structure check - columns:', permissionData[0].length);
    } else {
      console.log('WARNING: No permission data generated!');
      ui.alert('Không có dữ liệu Permission được tạo. Kiểm tra Create Folder sheet và Class List sheet!');
      return;
    }
    
    // Ghi dữ liệu vào sheet
    if (permissionData.length > 0) {
      try {
        console.log('Writing', permissionData.length, 'rows to sheet...');
        permissionSheet.getRange(2, 1, permissionData.length, permissionData[0].length).setValues(permissionData);
        console.log('Permission data written to sheet successfully');
        
        // Verify data was written
        const verifyData = permissionSheet.getDataRange().getValues();
        console.log('Verification: Sheet now has', verifyData.length, 'total rows (including header)');
      } catch (writeError) {
        console.log('Error writing data to sheet:', writeError);
        ui.alert('Lỗi khi ghi dữ liệu vào sheet: ' + writeError.toString());
        return;
      }
      
      // Thiết lập dropdown cho các cột Permission và Email với số hàng thực tế
      try {
        setupPermissionDropdowns(permissionSheet, permissionData.length + 1, classListData);
        console.log('Dropdowns setup completed');
      } catch (dropdownError) {
        console.log('Error setting up dropdowns:', dropdownError);
        // Tiếp tục mà không dropdown cũng được
      }
    }
    
    // Auto resize columns
    try {
      permissionSheet.autoResizeColumns(1, headers.length);
      console.log('Columns resized');
    } catch (resizeError) {
      console.log('Error resizing columns:', resizeError);
    }
    
    // Tạo folder thực tế dựa trên Permission data
    try {
      console.log('Starting folder creation...');
      const folderSuccess = createFoldersFromPermissionData(permissionSheet, rootFolderId.getResponseText());
      
      if (folderSuccess) {
        // Gửi email thông báo cấp quyền
        try {
          sendPermissionNotification();
          console.log('Permission notification sent successfully');
        } catch (emailError) {
          console.log('Error sending permission notification:', emailError);
        }
        
        ui.alert(`Đã tạo thành công sheet "Permission" với ${permissionData.length} hàng dữ liệu và các folder thực tế trên Google Drive!`);
      } else {
        ui.alert(`Đã tạo sheet "Permission" nhưng có lỗi khi tạo folder. Vui lòng kiểm tra!`);
      }
    } catch (folderError) {
      console.log('Error creating folders:', folderError);
      ui.alert(`Đã tạo sheet "Permission" thành công, nhưng có lỗi khi tạo folder: ${folderError.toString()}`);
    }
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}

function setupPermissionDropdowns(permissionSheet, totalRows, classListData) {
  const permissionOptions = ['Viewer', 'Editor', 'Commenter', 'Owner'];
  
  // Thiết lập dropdown cho các cột Permission (6, 10, 14) - chỉ 3 levels
  const permissionCols = [6, 10, 14]; // Cột Permission cho Level 1, 2, 3
  
  permissionCols.forEach(col => {
    // Tính số hàng thực tế (trừ header)
    const actualRows = totalRows - 1;
    if (actualRows > 0) {
      const range = permissionSheet.getRange(2, col, actualRows, 1);
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(permissionOptions)
        .setAllowInvalid(false)
        .setHelpText('Chon loai quyen truy cap')
        .build();
      range.setDataValidation(rule);
    }
  });
  
  // THAY DROPDOWN EMAIL THÀNH NHÃN ĐỠN GIẢN
  console.log('Setting up simple email labels...');
  setupSimpleEmailLabels(permissionSheet, totalRows, classListData);
}

/**
 * Thiết lập hệ thống multi-select email thay vì dropdown đơn giản
 */
function setupSimpleEmailLabels(permissionSheet, totalRows, classListData) {
  const emailCols = [5, 9, 13]; // Cột Email cho Level 1, 2, 3
  const actualRows = totalRows - 1;
  
  if (actualRows <= 0) return;
  
  console.log('Setting up multi-select email system for', actualRows, 'rows');
  
  try {
    // Đọc dữ liệu Permission sheet để biết từng hàng thuộc nhóm nào
    const permissionData = permissionSheet.getDataRange().getValues();
    
    emailCols.forEach(emailCol => {
      console.log('Setting up multi-select email for column:', emailCol);
      
      // Thiết lập hệ thống multi-select cho từng cell riêng biệt theo nhóm
      for (let row = 2; row <= totalRows; row++) {
        try {
          // Tìm group name cho hàng này
          const groupName = findGroupNameForPermissionRow(permissionData, row);
          
          if (groupName) {
            console.log('Row', row, 'belongs to group:', groupName);
            
            // Lấy tất cả email cụ thể của nhóm này
            const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
            
            if (groupEmails.length > 0) {
              // Tạo Data Validation với checkbox-style cho multi-select
              setupMultiSelectEmailForCell(permissionSheet, row, emailCol, groupEmails, groupName);
            } else {
              console.log(`No emails found for group ${groupName}`);
              // Để ô trống với note hướng dẫn
              const cell = permissionSheet.getRange(row, emailCol);
              cell.setNote('Nhập email theo format: email1@gmail.com, email2@gmail.com (cách nhau bằng dấu phẩy)');
            }
          } else {
            console.log(`No group found for row ${row}`);
          }
        } catch (error) {
          console.log('Error setting up multi-select for row', row, 'column', emailCol, ':', error);
        }
      }
    });
    
    // Thêm hướng dẫn sử dụng vào header
    addMultiSelectInstructions(permissionSheet);
    
  } catch (error) {
    console.log('Error in setupSimpleEmailLabels:', error);
  }
}

/**
 * Thiết lập multi-select email cho một cell cụ thể
 */
function setupMultiSelectEmailForCell(permissionSheet, row, col, availableEmails, groupName) {
  try {
    const cell = permissionSheet.getRange(row, col);
    
    // Tạo dropdown với tất cả email có sẵn
    const emailOptions = [...availableEmails];
    
    // Thêm option đặc biệt
    emailOptions.unshift('=== CHỌN EMAIL ===');
    emailOptions.push('=== NHẬP KHÁC ===');
    
    // Tạo Data Validation - đơn giản, không có help text dài
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(emailOptions)
      .setAllowInvalid(true) // Cho phép nhập email khác
      .build();
    
    cell.setDataValidation(rule);
    
    // Thêm background color để dễ phân biệt multi-select cells
    cell.setBackground('#f0f8ff'); // Light blue background
    
    // KHÔNG thêm note để tránh tooltip dài
    
    console.log(`✓ Setup multi-select for cell ${row},${col} with ${availableEmails.length} emails`);
    
  } catch (error) {
    console.log(`Error setting up multi-select for cell ${row},${col}:`, error);
  }
}

/**
 * Thêm hướng dẫn sử dụng multi-select vào sheet
 */
function addMultiSelectInstructions(permissionSheet) {
  try {
    // Giữ nguyên tên cột Email, không thêm hướng dẫn
    const emailCols = [5, 9, 13];
    
    emailCols.forEach(col => {
      const headerCell = permissionSheet.getRange(1, col);
      const currentValue = headerCell.getValue();
      
      // Giữ nguyên tên cột Email
      headerCell.setValue('Email');
      headerCell.setBackground('#e8f4fd');
      // Không thêm note hướng dẫn
    });
    
    console.log('✓ Email column headers updated');
    
  } catch (error) {
    console.log('Error updating email headers:', error);
  }
}

/**
 * Tạo function để hiển thị dialog chọn nhiều email
 */
function showEmailSelectionDialog() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Lấy cell hiện tại
    const activeSheet = SpreadsheetApp.getActiveSheet();
    const activeCell = activeSheet.getActiveCell();
    const row = activeCell.getRow();
    const col = activeCell.getColumn();
    
    // Kiểm tra xem có phải Permission sheet không
    if (activeSheet.getName() !== 'Permission') {
      ui.alert('Vui lòng chọn cell trong sheet Permission!');
      return;
    }
    
    // Kiểm tra xem có phải cột email không (5, 9, 13)
    const emailCols = [5, 9, 13];
    if (!emailCols.includes(col)) {
      ui.alert('Vui lòng chọn cell trong cột Email!');
      return;
    }
    
    // Tìm group name cho hàng này
    const permissionData = activeSheet.getDataRange().getValues();
    const groupName = findGroupNameForPermissionRow(permissionData, row);
    
    if (!groupName) {
      ui.alert('Không tìm thấy thông tin nhóm cho hàng này!');
      return;
    }
    
    // Lấy Class List data
    const classListSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Class List');
    if (!classListSheet) {
      ui.alert('Không tìm thấy sheet Class List!');
      return;
    }
    
    const classListData = getClassListData(classListSheet);
    const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
    
    if (groupEmails.length === 0) {
      ui.alert(`Không tìm thấy email nào cho nhóm ${groupName}!`);
      return;
    }
    
    // Tạo HTML content cho dialog
    const htmlContent = createEmailSelectionHTML(groupEmails, groupName, activeCell.getValue());
    
    // Hiển thị HTML dialog
    const htmlOutput = HtmlService.createHtmlOutput(htmlContent)
      .setWidth(600)
      .setHeight(400);
    
    ui.showModalDialog(htmlOutput, `🔹 Multi-Select Email cho ${groupName}`);
    
  } catch (error) {
    console.log('Error in showEmailSelectionDialog:', error);
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}

/**
 * Tạo HTML content cho email selection dialog
 */
function createEmailSelectionHTML(emails, groupName, currentValue) {
  const selectedEmails = currentValue ? currentValue.split(',').map(email => email.trim()) : [];
  
  let html = `
<!DOCTYPE html>
<html>
<head>
    <style>
        body { font-family: Arial, sans-serif; padding: 20px; }
        .email-item { margin: 10px 0; padding: 8px; border: 1px solid #ddd; border-radius: 4px; }
        .email-item:hover { background-color: #f0f8ff; }
        .email-checkbox { margin-right: 10px; }
        .selected { background-color: #e8f4fd; }
        .buttons { margin-top: 20px; text-align: center; }
        .btn { padding: 10px 20px; margin: 0 10px; border: none; border-radius: 4px; cursor: pointer; }
        .btn-primary { background-color: #4285f4; color: white; }
        .btn-secondary { background-color: #f1f3f4; color: #333; }
        .custom-email { margin-top: 15px; }
        .custom-email input { width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px; }
        .instructions { background-color: #f9f9f9; padding: 10px; border-radius: 4px; margin-bottom: 15px; }
    </style>
</head>
<body>
    <div class="instructions">
        <strong>🎯 Chọn email cho nhóm: ${groupName}</strong><br>
        ✅ Có thể chọn nhiều email cùng lúc<br>
        ✅ Có thể thêm email tùy chỉnh
    </div>
    
    <div id="emailList">`;
  
  // Tạo checkbox cho mỗi email
  emails.forEach((email, index) => {
    const isSelected = selectedEmails.includes(email);
    html += `
        <div class="email-item ${isSelected ? 'selected' : ''}" onclick="toggleEmail('${email}', this)">
            <input type="checkbox" class="email-checkbox" id="email_${index}" ${isSelected ? 'checked' : ''}>
            <label for="email_${index}">${email}</label>
        </div>`;
  });
  
  html += `
    </div>
    
    <div class="custom-email">
        <label><strong>📧 Thêm email khác:</strong></label>
        <input type="email" id="customEmail" placeholder="example@gmail.com" multiple>
        <button onclick="addCustomEmail()" style="margin-top: 5px; padding: 5px 10px;">Thêm</button>
    </div>
    
    <div class="buttons">
        <button class="btn btn-primary" onclick="applySelection()">✅ Áp dụng</button>
        <button class="btn btn-secondary" onclick="clearAll()">🗑️ Xóa tất cả</button>
        <button class="btn btn-secondary" onclick="selectAll()">☑️ Chọn tất cả</button>
        <button class="btn btn-secondary" onclick="google.script.host.close()">❌ Hủy</button>
    </div>

    <script>
        let selectedEmails = ${JSON.stringify(selectedEmails)};
        
        function toggleEmail(email, element) {
            const checkbox = element.querySelector('input[type="checkbox"]');
            checkbox.checked = !checkbox.checked;
            
            if (checkbox.checked) {
                if (!selectedEmails.includes(email)) {
                    selectedEmails.push(email);
                }
                element.classList.add('selected');
            } else {
                selectedEmails = selectedEmails.filter(e => e !== email);
                element.classList.remove('selected');
            }
        }
        
        function addCustomEmail() {
            const customEmailInput = document.getElementById('customEmail');
            const email = customEmailInput.value.trim();
            
            if (email && email.includes('@')) {
                if (!selectedEmails.includes(email)) {
                    selectedEmails.push(email);
                    
                    // Tạo element mới
                    const emailList = document.getElementById('emailList');
                    const newItem = document.createElement('div');
                    newItem.className = 'email-item selected';
                    newItem.innerHTML = \`
                        <input type="checkbox" class="email-checkbox" checked>
                        <label>\${email} (Custom)</label>
                    \`;
                    newItem.onclick = () => toggleEmail(email, newItem);
                    emailList.appendChild(newItem);
                    
                    customEmailInput.value = '';
                }
            } else {
                alert('Vui lòng nhập email hợp lệ!');
            }
        }
        
        function selectAll() {
            const checkboxes = document.querySelectorAll('.email-checkbox');
            const items = document.querySelectorAll('.email-item');
            
            checkboxes.forEach((checkbox, index) => {
                checkbox.checked = true;
                items[index].classList.add('selected');
            });
            
            selectedEmails = ${JSON.stringify(emails)};
        }
        
        function clearAll() {
            const checkboxes = document.querySelectorAll('.email-checkbox');
            const items = document.querySelectorAll('.email-item');
            
            checkboxes.forEach((checkbox, index) => {
                checkbox.checked = false;
                items[index].classList.remove('selected');
            });
            
            selectedEmails = [];
        }
        
        function applySelection() {
            const result = selectedEmails.join(', ');
            google.script.run.updateActiveCell(result);
            google.script.host.close();
        }
    </script>
</body>
</html>`;
  
  return html;
}

/**
 * Cập nhật cell hiện tại với kết quả được chọn
 */
function updateActiveCell(emailString) {
  try {
    const activeSheet = SpreadsheetApp.getActiveSheet();
    const activeCell = activeSheet.getActiveCell();
    activeCell.setValue(emailString);
    
    console.log('Updated active cell with emails:', emailString);
  } catch (error) {
    console.log('Error updating active cell:', error);
  }
}

function setupEmailDropdownsPerGroup(permissionSheet, totalRows, classListData) {
  const emailCols = [5, 9, 13]; // Cột Email cho Level 1, 2, 3
  const actualRows = totalRows - 1;
  
  if (actualRows <= 0) return;
  
  try {
    // Đọc dữ liệu Permission sheet để biết từng hàng thuộc nhóm nào
    const permissionData = permissionSheet.getDataRange().getValues();
    
    emailCols.forEach(emailCol => {
      console.log('Setting up email dropdown for column:', emailCol);
      
      // Thiết lập dropdown cho từng cell riêng biệt
      for (let row = 2; row <= totalRows; row++) {
        try {
          // Tìm group name cho hàng này
          const groupName = findGroupNameForPermissionRow(permissionData, row);
          
          if (groupName) {
            console.log('Row', row, 'belongs to group:', groupName);
            
            // Lấy email của nhóm cụ thể này
            const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
            
            // Tạo options cho nhóm này: all + leader_only + members_only + từng email
            const emailOptions = ['all', 'leader_only', 'members_only', ...groupEmails];
            
            // Chỉ tạo dropdown nếu có options
            if (emailOptions.length > 0) {
              const rule = SpreadsheetApp.newDataValidation()
                .requireValueInList(emailOptions)
                .setAllowInvalid(false)
                .build(); // Bỏ setHelpText để tránh lỗi
              
              // Áp dụng rule cho cell cụ thể
              const cellRange = permissionSheet.getRange(row, emailCol);
              cellRange.setDataValidation(rule);
            }
          } else {
            // Nếu không tìm thấy group, tạo dropdown mặc định
            const defaultOptions = ['all', 'leader_only', 'members_only'];
            const rule = SpreadsheetApp.newDataValidation()
              .requireValueInList(defaultOptions)
              .setAllowInvalid(false)
              .build();
            
            const cellRange = permissionSheet.getRange(row, emailCol);
            cellRange.setDataValidation(rule);
          }
        } catch (error) {
          console.log('Error setting dropdown for row', row, 'column', emailCol, ':', error);
          // Tiếp tục với row tiếp theo
        }
      }
    });
  } catch (error) {
    console.log('Error in setupEmailDropdownsPerGroup:', error);
    // Fallback: tạo dropdown đơn giản cho tất cả
    setupSimpleEmailDropdown(permissionSheet, totalRows, classListData);
  }
}

function setupSimpleEmailDropdown(permissionSheet, totalRows, classListData) {
  console.log('Setting up simple email dropdown as fallback...');
  
  const emailCols = [5, 9, 13];
  const actualRows = totalRows - 1;
  
  if (actualRows <= 0) return;
  
  // Lấy tất cả email từ tất cả nhóm
  const allEmails = getAllEmailsFromClassList(classListData);
  const emailOptions = ['all', 'leader_only', 'members_only', ...allEmails];
  
  emailCols.forEach(col => {
    try {
      const range = permissionSheet.getRange(2, col, actualRows, 1);
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(emailOptions)
        .setAllowInvalid(false)
        .build();
      range.setDataValidation(rule);
    } catch (error) {
      console.log('Error setting simple dropdown for column', col, ':', error);
    }
  });
}

function findGroupNameForPermissionRow(permissionData, rowIndex) {
  // rowIndex bắt đầu từ 1 (sheet), permissionData bắt đầu từ 0 (array)
  const dataRowIndex = rowIndex - 1;
  
  if (dataRowIndex < 1 || dataRowIndex >= permissionData.length) {
    return null;
  }
  
  // Tìm ngược lên để tìm group gần nhất
  for (let i = dataRowIndex; i >= 1; i--) {
    const row = permissionData[i];
    const level1 = row[2] || ''; // Cột LEVEL 1 (Group)
    
    if (level1) {
      return level1;
    }
  }
  
  return null;
}

function setupEmailDropdownForLevel(permissionSheet, range, classListData, emailCol) {
  // Thiết lập dropdown cho từng cell riêng biệt theo nhóm
  const numRows = range.getNumRows();
  const startRow = range.getRow();
  
  for (let i = 0; i < numRows; i++) {
    const currentRow = startRow + i;
    
    try {
      // Tìm group name cho hàng hiện tại
      const groupName = findGroupNameForRow(permissionSheet, currentRow);
      
      if (groupName) {
        // Lấy email của nhóm cụ thể
        const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
        
        // Tạo options: all + leader_only + members_only + từng email riêng
        const emailOptions = ['all', 'leader_only', 'members_only', ...groupEmails];
        
        const rule = SpreadsheetApp.newDataValidation()
          .requireValueInList(emailOptions)
          .setAllowInvalid(false)
          .setHelpText('Chon email cho nhom ' + groupName + ': all/leader_only/members_only hoac email cu the')
          .build();
        
        // Áp dụng rule cho cell cụ thể
        const cellRange = permissionSheet.getRange(currentRow, emailCol);
        cellRange.setDataValidation(rule);
      } else {
        // Nếu không tìm thấy group, dùng dropdown mặc định
        const defaultOptions = ['all', 'leader_only', 'members_only'];
        const rule = SpreadsheetApp.newDataValidation()
          .requireValueInList(defaultOptions)
          .setAllowInvalid(false)
          .setHelpText('Chon loai email')
          .build();
        
        const cellRange = permissionSheet.getRange(currentRow, emailCol);
        cellRange.setDataValidation(rule);
      }
    } catch (error) {
      console.log('Error setting up dropdown for row ' + currentRow + ':', error);
    }
  }
}

function generatePermissionFromCreateFolder(createFolderSheet, classListData, rootFolderId) {
  const permissionData = [];
  let rowIndex = 1;
  
  console.log('Starting generatePermissionFromCreateFolder...');
  
  // Lấy dữ liệu từ Create Folder sheet
  const createFolderData = createFolderSheet.getDataRange().getValues();
  if (createFolderData.length < 2) {
    return permissionData; // Không có dữ liệu
  }
  
  console.log('Create Folder data loaded:', createFolderData.length, 'rows');
  
  // Lấy danh sách nhóm duy nhất từ Class List (1 dòng = 1 nhóm)
  const uniqueGroups = getUniqueGroupsWithLeaderEmail(classListData);
  console.log('Unique groups from Class List:', uniqueGroups.length);
  
  // Lấy cấu trúc từ Create Folder sheet (đã có sẵn subjects và assignments)
  // Phân tích Create Folder data để lấy structure
  const folderStructure = analyzeFolderStructure(createFolderData);
  console.log('Folder structure:', folderStructure);
  
  // Tạo Permission data cho từng nhóm dựa trên CẤU TRÚC ĐÃ CÓ trong Create Folder
  const permissionDataForGroups = [];
  
  uniqueGroups.forEach(group => {
    console.log('Processing group:', group.groupName);
    
    // Tìm tất cả các dòng trong Create Folder thuộc về group này
    const groupStructure = extractGroupStructureFromCreateFolder(createFolderData, group.groupName);
    console.log(`Group ${group.groupName} structure:`, groupStructure);
    
    // Lấy tất cả email của nhóm để sử dụng cho Level 3
    const groupEmails = getGroupEmailsFromClassList(classListData, group.groupName);
    const allEmailsText = groupEmails.join(', '); // Tất cả email cách nhau bằng dấu phẩy
    
    // Tạo Permission data dựa trên cấu trúc đã có
    groupStructure.forEach(item => {
      let defaultEmail = '';
      
      if (item.level === 1 || item.level === 2) {
        // Level 1 và 2: Tự động điền email của leader
        defaultEmail = group.leaderEmail || '';
      } else if (item.level === 3) {
        // Level 3: Tự động điền tất cả email của nhóm
        defaultEmail = allEmailsText;
      }
      
      permissionData.push([
        rowIndex++,
        item.level === 1 && rowIndex === 2 ? rootFolderId : '', // Root Folder chỉ hiển thị ở dòng đầu tiên của nhóm đầu tiên
        item.level === 1 ? item.name : '', // Level 1: Group name
        '', // ID thư mục Level 1
        item.level === 1 ? defaultEmail : '', // Email Level 1 - Leader email
        item.level === 1 ? 'Viewer' : '', // Permission Level 1
        item.level === 2 ? item.name : '', // Level 2: Subject  
        '', // ID thư mục Level 2
        item.level === 2 ? defaultEmail : '', // Email Level 2 - Leader email
        item.level === 2 ? 'Viewer' : '', // Permission Level 2
        item.level === 3 ? item.name : '', // Level 3: Assignment
        '', // ID thư mục Level 3
        item.level === 3 ? defaultEmail : '', // Email Level 3 - All emails
        item.level === 3 ? 'Editor' : '' // Permission Level 3
      ]);
    });
  });
  
  console.log('Generated permission data rows:', permissionData.length);
  return permissionData;
}

/**
 * Trích xuất cấu trúc của một nhóm cụ thể từ Create Folder sheet
 */
function extractGroupStructureFromCreateFolder(createFolderData, groupName) {
  const structure = [];
  let currentGroup = null;
  let currentSubject = null;
  
  console.log(`Extracting structure for group: ${groupName}`);
  
  // Duyệt qua tất cả các dòng trong Create Folder data
  for (let i = 1; i < createFolderData.length; i++) {
    const row = createFolderData[i];
    const level1 = row[2] || '';  // Group
    const level2 = row[3] || '';  // Subject  
    const level3 = row[4] || '';  // Assignment
    
    // Nếu gặp Level 1 (Group)
    if (level1) {
      currentGroup = level1;
      if (level1 === groupName) {
        structure.push({
          level: 1,
          name: level1,
          type: 'group'
        });
        console.log(`Added Level 1: ${level1}`);
      }
      currentSubject = null; // Reset subject
    }
    // Nếu gặp Level 2 (Subject) và đang trong group đúng
    else if (level2 && currentGroup === groupName) {
      currentSubject = level2;
      structure.push({
        level: 2,
        name: level2,
        type: 'subject'
      });
      console.log(`Added Level 2: ${level2} for group ${groupName}`);
    }
    // Nếu gặp Level 3 (Assignment) và đang trong group đúng
    else if (level3 && currentGroup === groupName && currentSubject) {
      structure.push({
        level: 3,
        name: level3,
        type: 'assignment',
        subject: currentSubject
      });
      console.log(`Added Level 3: ${level3} for subject ${currentSubject} in group ${groupName}`);
    }
  }
  
  console.log(`Total structure items for group ${groupName}:`, structure.length);
  return structure;
}

function analyzeFolderStructure(createFolderData) {
  const subjects = new Set();
  const assignments = [];
  
  console.log('Analyzing folder structure from Create Folder data...');
  console.log('Create Folder data rows:', createFolderData.length);
  
  if (createFolderData.length < 2) {
    console.log('WARNING: Create Folder data has no content rows');
    return { subjects: [], assignments: [] };
  }
  
  // Debug: Log header and first few rows
  console.log('Create Folder header:', createFolderData[0]);
  if (createFolderData.length > 1) {
    console.log('Create Folder first data row:', createFolderData[1]);
    console.log('Create Folder second data row:', createFolderData[2]);
    console.log('Create Folder third data row:', createFolderData[3]);
  }
  
  let currentSubject = '';
  
  // Phân tích Create Folder data để lấy subjects và assignments
  for (let i = 1; i < createFolderData.length; i++) {
    const row = createFolderData[i];
    const level1 = row[2] || '';  // Group
    const level2 = row[3] || '';  // Subject  
    const level3 = row[4] || '';  // Assignment
    
    console.log(`Row ${i}: Level1='${level1}', Level2='${level2}', Level3='${level3}'`);
    
    // Nếu có Level 2 mà không có Level 3 => đây là Subject row
    if (level2 && !level3) {
      subjects.add(level2);
      currentSubject = level2; // Lưu subject hiện tại
      console.log('Added subject:', level2);
    }
    // Nếu có Level 3 mà không có Level 1,2 => đây là Assignment row thuộc subject trước đó
    else if (level3 && !level1 && !level2) {
      assignments.push({
        subject: currentSubject, // Sử dụng subject đã lưu
        name: level3
      });
      console.log('Added assignment:', level3, 'for subject:', currentSubject);
    }
  }
  
  const result = {
    subjects: Array.from(subjects),
    assignments: assignments
  };
  
  console.log('Final folder structure:', result);
  console.log('Subjects found:', result.subjects);
  console.log('Assignments found:', result.assignments.length);
  return result;
}

function findGroupFoldersFromCreateSheet(createFolderData, groupName) {
  const groupFolders = {};
  let foundGroup = false;
  let allSubjects = new Set();
  let allAssignments = new Set();
  let allStudents = new Set();
  
  // Đầu tiên, tìm tất cả subjects, assignments, students cho nhóm này
  for (let i = 1; i < createFolderData.length; i++) {
    const row = createFolderData[i];
    const level1 = row[2] || ''; // Group name
    const level2 = row[3] || ''; // Subject
    const level3 = row[4] || ''; // Assignment
    const level4 = row[5] || ''; // Student
    
    if (level1 === groupName) {
      foundGroup = true;
      
      // Lưu level 1 (group)
      if (!groupFolders.level1) {
        groupFolders.level1 = {
          name: level1,
          id: extractFolderIdFromCell(row[2])
        };
      }
      
      // Collect tất cả subjects
      if (level2 && !level3 && !level4) {
        allSubjects.add(level2);
      }
      
      // Collect tất cả assignments  
      if (level3 && !level4) {
        allAssignments.add(level3);
      }
      
      // Collect tất cả students
      if (level4) {
        allStudents.add(level4);
      }
    }
  }
  
  // Sau đó, tìm folder IDs cho từng level
  if (foundGroup) {
    // Tìm subject đầu tiên
    if (allSubjects.size > 0) {
      const firstSubject = Array.from(allSubjects)[0];
      for (let i = 1; i < createFolderData.length; i++) {
        const row = createFolderData[i];
        const level1 = row[2] || '';
        const level2 = row[3] || '';
        
        if (level1 === groupName && level2 === firstSubject && !row[4] && !row[5]) {
          groupFolders.level2 = {
            name: level2,
            id: extractFolderIdFromCell(row[3])
          };
          break;
        }
      }
    }
    
    // Tìm assignment đầu tiên
    if (allAssignments.size > 0) {
      const firstAssignment = Array.from(allAssignments)[0];
      for (let i = 1; i < createFolderData.length; i++) {
        const row = createFolderData[i];
        const level3 = row[4] || '';
        
        if (level3 === firstAssignment && !row[5]) {
          groupFolders.level3 = {
            name: level3,
            id: extractFolderIdFromCell(row[4])
          };
          break;
        }
      }
    }
    
    // Tìm student đầu tiên
    if (allStudents.size > 0) {
      const firstStudent = Array.from(allStudents)[0];
      for (let i = 1; i < createFolderData.length; i++) {
        const row = createFolderData[i];
        const level4 = row[5] || '';
        
        if (level4 === firstStudent) {
          groupFolders.level4 = {
            name: level4,
            id: extractFolderIdFromCell(row[5])
          };
          break;
        }
      }
    }
  }
  
  return groupFolders;
}

function extractFolderIdFromCell(cellValue) {
  // Nếu cell chứa hyperlink, extract folder ID từ URL
  if (typeof cellValue === 'string' && cellValue.includes('drive.google.com')) {
    const match = cellValue.match(/\/folders\/([a-zA-Z0-9-_]+)/);
    return match ? match[1] : '';
  }
  return '';
}

function getAllEmailsFromClassList(classListData) {
  const emails = new Set(); // Dùng Set để tránh trùng lặp
  
  classListData.forEach(row => {
    // Tìm tất cả email trong row từ cột E (index 4) trở đi
    for (let i = 4; i < row.length; i++) {
      const cellValue = row[i] || '';
      // Kiểm tra xem có phải email không (có chứa @ và .)
      if (cellValue && typeof cellValue === 'string' && cellValue.includes('@') && cellValue.includes('.')) {
        emails.add(cellValue);
      }
    }
  });
  
  return Array.from(emails).sort(); // Trả về array đã sắp xếp
}

function findGroupNameForRow(permissionSheet, rowIndex) {
  try {
    // Đọc dữ liệu từ sheet để tìm group name
    const data = permissionSheet.getDataRange().getValues();
    
    // Tìm ngược lên từ hàng hiện tại để tìm group gần nhất
    for (let i = rowIndex - 1; i >= 1; i--) { // -1 vì rowIndex bắt đầu từ 1, array từ 0
      if (i - 1 < data.length) {
        const row = data[i - 1]; // -1 vì array bắt đầu từ 0
        const level1 = row[2] || ''; // Cột LEVEL 1 (Group)
        
        if (level1) {
          return level1;
        }
      }
    }
    
    return null;
  } catch (error) {
    console.log('Error in findGroupNameForRow:', error);
    return null;
  }
}

function getGroupEmailsFromClassList(classListData, groupName) {
  const emails = [];
  
  classListData.forEach(row => {
    const rowGroupName = row[1] || ''; // Cột B: Group name
    if (rowGroupName === groupName) {
      // Leader email (cột E: Email address)
      if (row[4]) {
        emails.push(row[4]);
      }
      
      // Member emails - tìm tất cả cột có chữ "Email" trong header hoặc có pattern email
      // Bắt đầu từ cột F (index 5) trở đi
      for (let i = 5; i < row.length; i++) {
        const cellValue = row[i] || '';
        // Kiểm tra xem có phải email không (có chứa @ và .)
        if (cellValue && typeof cellValue === 'string' && cellValue.includes('@') && cellValue.includes('.')) {
          emails.push(cellValue);
        }
      }
    }
  });
  
  return emails;
}

function getLeaderEmailFromClassList(classListData, groupName) {
  for (let row of classListData) {
    const rowGroupName = row[1] || ''; // Cột B: Group name
    if (rowGroupName === groupName) {
      return row[4] || ''; // Cột E: Email address (Leader)
    }
  }
  return '';
}

function getMemberEmailsFromClassList(classListData, groupName) {
  const memberEmails = [];
  
  classListData.forEach(row => {
    const rowGroupName = row[1] || ''; // Cột B: Group name
    if (rowGroupName === groupName) {
      // Member emails - tìm tất cả email từ cột F trở đi (bỏ qua leader email ở cột E)
      for (let i = 5; i < row.length; i++) {
        const cellValue = row[i] || '';
        // Kiểm tra xem có phải email không (có chứa @ và .)
        if (cellValue && typeof cellValue === 'string' && cellValue.includes('@') && cellValue.includes('.')) {
          memberEmails.push(cellValue);
        }
      }
    }
  });
  
  return memberEmails;
}

function createFoldersAndApplyPermissions() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const permissionSheet = spreadsheet.getSheetByName('Permission');
    const classListSheet = spreadsheet.getSheetByName('Class List');
    
    if (!permissionSheet || !classListSheet) {
      ui.alert('Vui lòng tạo sheet "Permission" và "Class List" trước!');
      return;
    }
    
    // Lấy Root Folder ID từ user
    const rootFolderId = ui.prompt('Nhập ID của Root Folder:', ui.ButtonSet.OK_CANCEL);
    if (rootFolderId.getSelectedButton() !== ui.Button.OK || !rootFolderId.getResponseText()) {
      ui.alert('Đã hủy hoặc không nhập Root Folder ID!');
      return;
    }
    
    // Cập nhật Root Folder vào Permission sheet
    permissionSheet.getRange(2, 2).setValue(rootFolderId.getResponseText());
    
    // Tạo folder và áp dụng permissions
    const success = createFoldersFromPermissionSheet(permissionSheet, classListSheet, rootFolderId.getResponseText());
    
    if (success) {
      ui.alert('Đã tạo thành công folder và áp dụng permissions!');
    } else {
      ui.alert('Có lỗi xảy ra trong quá trình tạo folder!');
    }
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}

function updatePermissions() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const permissionSheet = spreadsheet.getSheetByName('Permission');
    const classListSheet = spreadsheet.getSheetByName('Class List');
    
    if (!permissionSheet || !classListSheet) {
      ui.alert('Vui lòng tạo sheet "Permission" và "Class List" trước!');
      return;
    }
    
    console.log('Starting to update permissions...');
    
    // Cập nhật permissions dựa trên data hiện tại trong Permission sheet
    const success = updateFolderPermissions(permissionSheet, classListSheet);
    
    if (success) {
      // Gửi email thông báo sau khi cập nhật
      try {
        sendPermissionNotification();
        console.log('Permission notification sent after update');
      } catch (emailError) {
        console.log('Error sending permission notification after update:', emailError);
      }
      
      ui.alert('Đã cập nhật thành công permissions và gửi thông báo email!');
    } else {
      ui.alert('Có lỗi xảy ra trong quá trình cập nhật permissions!');
    }
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}

function createFoldersFromPermissionData(permissionSheet, rootFolderId) {
  const permissionData = permissionSheet.getDataRange().getValues();
  const folderIds = {}; // Lưu mapping để track folder IDs
  
  try {
    // Kiểm tra quyền truy cập root folder
    const rootFolder = DriveApp.getFolderById(rootFolderId);
    console.log(`Root folder: ${rootFolder.getName()}`);
  } catch (error) {
    throw new Error(`Không thể truy cập Root Folder: ${error.toString()}`);
  }
  
  // Phân loại data theo levels
  const levelGroups = {
    level1: [], // Groups
    level2: [], // Subjects  
    level3: []  // Assignments
  };
  
  for (let i = 1; i < permissionData.length; i++) {
    const row = permissionData[i];
    const level1 = row[2] || '';  // Group
    const level2 = row[6] || '';  // Subject
    const level3 = row[10] || ''; // Assignment
    
    if (level1 && !level2 && !level3) {
      levelGroups.level1.push({rowIndex: i, data: row, name: level1});
    } else if (level2 && !level3) {
      levelGroups.level2.push({rowIndex: i, data: row, name: level2, parent: findParentGroupFromPermission(permissionData, i)});
    } else if (level3) {
      levelGroups.level3.push({rowIndex: i, data: row, name: level3, parent: findParentSubjectFromPermission(permissionData, i)});
    }
  }
  
  // Chỉ tạo folders, không áp dụng permissions
  createLevel1FoldersOnly(levelGroups.level1, rootFolderId, folderIds, permissionSheet);
  createLevel2FoldersOnly(levelGroups.level2, folderIds, permissionSheet);
  createLevel3FoldersOnly(levelGroups.level3, folderIds, permissionSheet);
  
  return true;
}

function createFoldersFromPermissionSheet(permissionSheet, classListSheet, rootFolderId) {
  const permissionData = permissionSheet.getDataRange().getValues();
  const folderIds = {}; // Lưu mapping để track folder IDs
  
  try {
    // Kiểm tra quyền truy cập root folder
    const rootFolder = DriveApp.getFolderById(rootFolderId);
    console.log(`Root folder: ${rootFolder.getName()}`);
  } catch (error) {
    throw new Error(`Không thể truy cập Root Folder: ${error.toString()}`);
  }
  
  // Phân loại data theo levels
  const levelGroups = {
    level1: [], // Groups
    level2: [], // Subjects  
    level3: []  // Assignments
  };
  
  for (let i = 1; i < permissionData.length; i++) {
    const row = permissionData[i];
    const level1 = row[2] || '';  // Group
    const level2 = row[6] || '';  // Subject
    const level3 = row[10] || ''; // Assignment
    
    if (level1 && !level2 && !level3) {
      levelGroups.level1.push({rowIndex: i, data: row, name: level1});
    } else if (level2 && !level3) {
      levelGroups.level2.push({rowIndex: i, data: row, name: level2, parent: findParentGroupFromPermission(permissionData, i)});
    } else if (level3) {
      levelGroups.level3.push({rowIndex: i, data: row, name: level3, parent: findParentSubjectFromPermission(permissionData, i)});
    }
  }
  
  // Tạo folders và áp dụng permissions theo levels
  createLevel1FoldersWithPermissions(levelGroups.level1, rootFolderId, folderIds, permissionSheet, classListSheet);
  createLevel2FoldersWithPermissions(levelGroups.level2, folderIds, permissionSheet, classListSheet);
  createLevel3FoldersWithPermissions(levelGroups.level3, folderIds, permissionSheet, classListSheet);
  
  return true;
}

function createLevel1FoldersOnly(level1Items, rootFolderId, folderIds, permissionSheet) {
  const rootFolder = DriveApp.getFolderById(rootFolderId);
  
  level1Items.forEach(item => {
    try {
      const newFolder = rootFolder.createFolder(item.name);
      folderIds[item.name] = newFolder.getId();
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 4).setValue(newFolder.getId());
      
      console.log(`Created Level 1 folder: ${item.name}`);
      
    } catch (error) {
      console.log(`Error creating Level 1 folder ${item.name}:`, error);
    }
  });
}

function createLevel2FoldersOnly(level2Items, folderIds, permissionSheet) {
  level2Items.forEach(item => {
    try {
      if (!item.parent || !folderIds[item.parent]) {
        console.log(`Cannot find parent folder for Level 2: ${item.name}`);
        return;
      }
      
      const parentFolder = DriveApp.getFolderById(folderIds[item.parent]);
      const newFolder = parentFolder.createFolder(item.name);
      folderIds[`${item.parent}/${item.name}`] = newFolder.getId();
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 8).setValue(newFolder.getId());
      
      console.log(`Created Level 2 folder: ${item.name} under ${item.parent}`);
      
    } catch (error) {
      console.log(`Error creating Level 2 folder ${item.name}:`, error);
    }
  });
}

function createLevel3FoldersOnly(level3Items, folderIds, permissionSheet) {
  level3Items.forEach(item => {
    try {
      if (!item.parent || !folderIds[item.parent]) {
        console.log(`Cannot find parent folder for Level 3: ${item.name}`);
        return;
      }
      
      const parentFolder = DriveApp.getFolderById(folderIds[item.parent]);
      const newFolder = parentFolder.createFolder(item.name);
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 12).setValue(newFolder.getId());
      
      console.log(`Created Level 3 folder: ${item.name} under ${item.parent}`);
      
    } catch (error) {
      console.log(`Error creating Level 3 folder ${item.name}:`, error);
    }
  });
}

function createLevel1FoldersWithPermissions(level1Items, rootFolderId, folderIds, permissionSheet, classListSheet) {
  const rootFolder = DriveApp.getFolderById(rootFolderId);
  
  level1Items.forEach(item => {
    try {
      const newFolder = rootFolder.createFolder(item.name);
      folderIds[item.name] = newFolder.getId();
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 4).setValue(newFolder.getId());
      
      // Áp dụng permissions
      applyPermissionsToFolder(newFolder, item.data, classListSheet, 5, 6); // Email col 5, Permission col 6
      
    } catch (error) {
      console.log(`Error creating Level 1 folder ${item.name}:`, error);
    }
  });
}

function createLevel2FoldersOnly(level2Items, folderIds, permissionSheet) {
  level2Items.forEach(item => {
    try {
      if (!item.parent || !folderIds[item.parent]) {
        console.log(`Cannot find parent folder for Level 2: ${item.name}`);
        return;
      }
      
      const parentFolder = DriveApp.getFolderById(folderIds[item.parent]);
      const newFolder = parentFolder.createFolder(item.name);
      folderIds[`${item.parent}/${item.name}`] = newFolder.getId();
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 8).setValue(newFolder.getId());
      
      console.log(`Created Level 2 folder: ${item.name} under ${item.parent}`);
      
    } catch (error) {
      console.log(`Error creating Level 2 folder ${item.name}:`, error);
    }
  });
}

function createLevel3FoldersOnly(level3Items, folderIds, permissionSheet) {
  level3Items.forEach(item => {
    try {
      if (!item.parent || !folderIds[item.parent]) {
        console.log(`Cannot find parent folder for Level 3: ${item.name}`);
        return;
      }
      
      const parentFolder = DriveApp.getFolderById(folderIds[item.parent]);
      const newFolder = parentFolder.createFolder(item.name);
      
      // Cập nhật folder ID vào Permission sheet
      permissionSheet.getRange(item.rowIndex + 1, 12).setValue(newFolder.getId());
      
      console.log(`Created Level 3 folder: ${item.name} under ${item.parent}`);
      
    } catch (error) {
      console.log(`Error creating Level 3 folder ${item.name}:`, error);
    }
  });
}

function createLevel2FoldersWithPermissions(level2Items, folderIds, permissionSheet, classListSheet) {
  level2Items.forEach(item => {
    try {
      const parentId = folderIds[item.parent];
      if (parentId) {
        const parentFolder = DriveApp.getFolderById(parentId);
        const newFolder = parentFolder.createFolder(item.name);
        const folderKey = `${item.parent}/${item.name}`;
        folderIds[folderKey] = newFolder.getId();
        
        // Cập nhật folder ID vào Permission sheet
        permissionSheet.getRange(item.rowIndex + 1, 8).setValue(newFolder.getId());
        
        // Áp dụng permissions
        applyPermissionsToFolder(newFolder, item.data, classListSheet, 9, 10); // Email col 9, Permission col 10
      }
    } catch (error) {
      console.log(`Error creating Level 2 folder ${item.name}:`, error);
    }
  });
}

function createLevel3FoldersWithPermissions(level3Items, folderIds, permissionSheet, classListSheet) {
  level3Items.forEach(item => {
    try {
      const parentKey = item.parent; // Format "group/subject"
      const parentId = folderIds[parentKey];
      if (parentId) {
        const parentFolder = DriveApp.getFolderById(parentId);
        const newFolder = parentFolder.createFolder(item.name);
        const folderKey = `${parentKey}/${item.name}`;
        folderIds[folderKey] = newFolder.getId();
        
        // Cập nhật folder ID vào Permission sheet
        permissionSheet.getRange(item.rowIndex + 1, 12).setValue(newFolder.getId());
        
        // Áp dụng permissions
        applyPermissionsToFolder(newFolder, item.data, classListSheet, 13, 14); // Email col 13, Permission col 14
      }
    } catch (error) {
      console.log(`Error creating Level 3 folder ${item.name}:`, error);
    }
  });
}

function applyPermissionsToFolder(folder, rowData, classListSheet, emailCol, permissionCol) {
  const emailValue = rowData[emailCol - 1] || ''; // Convert to 0-based index
  const permissionValue = rowData[permissionCol - 1] || 'Viewer';
  
  if (!emailValue) {
    console.log(`No email specified for folder ${folder.getName()}`);
    return;
  }
  
  console.log(`Applying permission: ${emailValue} -> ${permissionValue} for folder ${folder.getName()}`);
  
  try {
    // Xử lý multiple emails (cách nhau bằng dấu phẩy)
    const emails = emailValue.split(',').map(email => email.trim()).filter(email => email);
    
    emails.forEach(email => {
      if (email.includes('@')) {
        // Email cụ thể
        addPermissionToFolder(folder, email, permissionValue);
        console.log(`Applied ${permissionValue} permission for ${email} to folder ${folder.getName()}`);
      } else {
        // Xử lý các trường hợp legacy (nếu vẫn còn keywords cũ)
        const groupName = findGroupForRow(rowData);
        if (!groupName) {
          console.log(`No group found for folder ${folder.getName()}`);
          return;
        }
        
        const classListData = getClassListData(classListSheet);
        
        if (email === 'all') {
          // Áp dụng permission cho tất cả thành viên nhóm
          const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
          groupEmails.forEach(groupEmail => {
            if (groupEmail) {
              addPermissionToFolder(folder, groupEmail, permissionValue);
            }
          });
        } else if (email === 'leader_only') {
          // Chỉ áp dụng cho leader
          const leaderEmail = getLeaderEmailFromClassList(classListData, groupName);
          if (leaderEmail) {
            addPermissionToFolder(folder, leaderEmail, permissionValue);
          }
        } else if (email === 'members_only') {
          // Chỉ áp dụng cho members (không bao gồm leader)
          const memberEmails = getMemberEmailsFromClassList(classListData, groupName);
          memberEmails.forEach(memberEmail => {
            if (memberEmail) {
              addPermissionToFolder(folder, memberEmail, permissionValue);
            }
          });
        } else {
          console.log(`Unknown email value: ${email} for folder ${folder.getName()}`);
        }
      }
    });
  } catch (error) {
    console.log(`Error applying permissions to folder ${folder.getName()}:`, error);
  }
}

function addPermissionToFolder(folder, email, permission) {
  try {
    console.log(`Adding ${permission} permission for ${email} to folder ${folder.getName()}`);
    
    switch (permission.toLowerCase()) {
      case 'owner':
        folder.addOwner(email);
        console.log(`✓ Successfully added OWNER permission for ${email} to folder ${folder.getName()}`);
        break;
      case 'editor':
        folder.addEditor(email);
        console.log(`✓ Successfully added EDITOR permission for ${email} to folder ${folder.getName()}`);
        break;
      case 'commenter':
        if (folder.addCommenter) {
          folder.addCommenter(email);
          console.log(`✓ Successfully added COMMENTER permission for ${email} to folder ${folder.getName()}`);
        } else {
          folder.addViewer(email);
          console.log(`✓ Successfully added VIEWER permission (commenter not available) for ${email} to folder ${folder.getName()}`);
        }
        break;
      case 'viewer':
      default:
        folder.addViewer(email);
        console.log(`✓ Successfully added VIEWER permission for ${email} to folder ${folder.getName()}`);
        break;
    }
  } catch (error) {
    console.log(`✗ Failed to add ${permission} permission for ${email} to folder ${folder.getName()}:`, error);
  }
}

function findGroupForRow(rowData) {
  // Tìm group name từ rowData (Level 1)
  return rowData[2] || ''; // Cột LEVEL 1
}

function updateFolderPermissions(permissionSheet, classListSheet) {
  const permissionData = permissionSheet.getDataRange().getValues();
  let updatedCount = 0;
  
  console.log('Updating permissions for', permissionData.length - 1, 'rows');
  
  for (let i = 1; i < permissionData.length; i++) {
    const row = permissionData[i];
    
    // Debug thông tin row
    console.log(`Processing row ${i + 1}:`, {
      level1: row[2] || '',
      level2: row[6] || '',
      level3: row[10] || '',
      level1_id: row[3] || '',
      level2_id: row[7] || '',
      level3_id: row[11] || ''
    });
    
    // Cập nhật permissions cho Level 1 nếu có folder ID
    if (row[3] && row[4] && row[5]) { // Folder ID, Email, Permission
      console.log(`Updating Level 1 folder: ${row[2]} (${row[3]}) - Email: ${row[4]}, Permission: ${row[5]}`);
      updatePermissionsForFolder(row[3], row, classListSheet, 5, 6);
      updatedCount++;
    }
    
    // Cập nhật permissions cho Level 2 nếu có folder ID
    if (row[7] && row[8] && row[9]) { // Folder ID, Email, Permission
      console.log(`Updating Level 2 folder: ${row[6]} (${row[7]}) - Email: ${row[8]}, Permission: ${row[9]}`);
      updatePermissionsForFolder(row[7], row, classListSheet, 9, 10);
      updatedCount++;
    }
    
    // Cập nhật permissions cho Level 3 nếu có folder ID
    if (row[11] && row[12] && row[13]) { // Folder ID, Email, Permission
      console.log(`Updating Level 3 folder: ${row[10]} (${row[11]}) - Email: ${row[12]}, Permission: ${row[13]}`);
      updatePermissionsForFolder(row[11], row, classListSheet, 13, 14);
      updatedCount++;
    }
  }
  
  console.log(`Total permissions updated: ${updatedCount}`);
  return true;
}

function updatePermissionsForFolder(folderId, rowData, classListSheet, emailCol, permissionCol) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const emailValue = rowData[emailCol - 1] || '';
    const permissionValue = rowData[permissionCol - 1] || '';
    
    console.log(`Updating folder: ${folder.getName()} (${folderId})`);
    console.log(`Email: ${emailValue}, Permission: ${permissionValue}`);
    
    if (!emailValue || !permissionValue) {
      console.log(`Skipping folder ${folder.getName()} - missing email or permission`);
      return;
    }
    
    // Xử lý multiple emails (cách nhau bằng dấu phẩy)
    const emails = emailValue.split(',').map(email => email.trim()).filter(email => email);
    
    emails.forEach(email => {
      if (email.includes('@')) {
        try {
          // Thử xóa permission cũ của email này trước (chỉ xóa permission của email cụ thể này)
          try {
            folder.removeEditor(email);
          } catch (e) {
            // Không có quyền editor để xóa
          }
          try {
            folder.removeViewer(email);
          } catch (e) {
            // Không có quyền viewer để xóa
          }
          try {
            folder.removeCommenter(email);
          } catch (e) {
            // Không có quyền commenter để xóa
          }
          
          // Áp dụng permission mới
          addPermissionToFolder(folder, email, permissionValue);
          console.log(`Successfully updated permission for ${email} on folder ${folder.getName()}`);
          
        } catch (error) {
          console.log(`Error updating specific email ${email} for folder ${folder.getName()}:`, error);
        }
      } else {
        // Xử lý legacy keywords (nếu còn)
        console.log(`Processing legacy keyword: ${email} for folder ${folder.getName()}`);
        applyPermissionsToFolder(folder, rowData, classListSheet, emailCol, permissionCol);
      }
    });
    
  } catch (error) {
    console.log(`Error updating permissions for folder ${folderId}:`, error);
  }
}

// Thêm các helper function từ Create_Folder_sheet.js
function getRulesData(rulesSheet) {
  const lastRow = rulesSheet.getLastRow();
  if (lastRow < 2) return [];
  
  const data = rulesSheet.getRange(2, 1, lastRow - 1, 3).getValues(); // Lấy SUBJECT, FOLDER, NUMBER OF FILES
  return data.filter(row => row[0] && row[1]); // Lọc bỏ hàng trống
}

function getClassListData(classListSheet) {
  const lastRow = classListSheet.getLastRow();
  const lastCol = classListSheet.getLastColumn();
  if (lastRow < 2) return [];
  
  const data = classListSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return data.filter(row => row[0] && row[1]); // Lọc bỏ hàng trống (có Course name và Group name)
}

function getUniqueSubjects(rulesData) {
  const subjects = [];
  const seenSubjects = new Set();
  
  rulesData.forEach(row => {
    const subject = row[0] || '';
    if (subject && !seenSubjects.has(subject)) {
      seenSubjects.add(subject);
      subjects.push(subject);
    }
  });
  
  return subjects;
}

function getAssignments(rulesData) {
  const assignments = [];
  
  rulesData.forEach(row => {
    const subject = row[0] || '';
    const assignmentName = row[1] || '';
    if (subject && assignmentName) {
      assignments.push({
        subject: subject,
        name: assignmentName,
        numberOfFiles: row[2] || 0
      });
    }
  });
  
  return assignments;
}

function getGroupMembers(classListData, targetGroupName) {
  const members = [];
  
  classListData.forEach(row => {
    const groupName = row[1] || ''; // Cột B: Group name
    if (groupName === targetGroupName) {
      // Leader (cột C: Leader full name, cột D: Student ID, cột E: Email address)
      if (row[2] && row[3]) {
        members.push({
          name: row[2],           // Cột C: Leader full name
          studentId: row[3],      // Cột D: Student ID
          email: row[4] || '',    // Cột E: Email address
          role: 'leader'
        });
      }
      
      // Members - tìm dynamic từ cột F trở đi
      // Pattern: Member name, Student ID, Email address (repeat)
      for (let i = 5; i < row.length; i += 3) {
        const memberName = row[i] || '';
        const memberStudentId = row[i + 1] || '';
        const memberEmail = row[i + 2] || '';
        
        if (memberName && memberStudentId) {
          members.push({
            name: memberName,
            studentId: memberStudentId,
            email: memberEmail,
            role: 'member'
          });
        }
      }
    }
  });
  
  return members;
}

function findFolderIdFromCreateSheet(createFolderData, itemName, level) {
  // Tìm folder ID từ Create Folder sheet dựa trên tên và level
  for (let i = 1; i < createFolderData.length; i++) {
    const row = createFolderData[i];
    const levelValue = row[level + 1]; // level + 1 vì cột 0 là ID, cột 1 là Root Folder
    
    if (levelValue === itemName) {
      // Cố gắng extract folder ID từ cell value nếu có hyperlink
      return extractFolderIdFromCell(levelValue) || '';
    }
  }
  return '';
}

function updatePermissionSheetWithFolderIds(spreadsheet, folderIds, classListSheet) {
  try {
    const permissionSheet = spreadsheet.getSheetByName('Permission');
    if (!permissionSheet) return; // Không có Permission sheet thì bỏ qua
    
    const permissionData = permissionSheet.getDataRange().getValues();
    if (permissionData.length < 2) return; // Không có dữ liệu
    
    // Cập nhật folder IDs cho từng hàng
    for (let i = 1; i < permissionData.length; i++) { // Bỏ qua header
      const row = permissionData[i];
      
      // Kiểm tra từng level và cập nhật ID tương ứng
      
      // Level 1: Group
      const level1Name = row[2]; // LEVEL 1 column
      if (level1Name && folderIds[level1Name]) {
        permissionSheet.getRange(i + 1, 4).setValue(folderIds[level1Name]); // ID thư mục Level 1
      }
      
      // Level 2: Subject
      const level2Name = row[6]; // LEVEL 2 column
      if (level2Name) {
        // Tìm group tương ứng cho subject này
        const correspondingGroup = findCorrespondingGroup(permissionData, i);
        if (correspondingGroup) {
          const subjectKey = `${correspondingGroup}/${level2Name}`;
          if (folderIds[subjectKey]) {
            permissionSheet.getRange(i + 1, 8).setValue(folderIds[subjectKey]); // ID thư mục Level 2
          }
        }
      }
      
      // Level 3: Assignment
      const level3Name = row[10]; // LEVEL 3 column
      if (level3Name) {
        // Tìm group và subject tương ứng
        const context = findCorrespondingGroupAndSubject(permissionData, i);
        if (context.group && context.subject) {
          const assignmentKey = `${context.group}/${context.subject}/${level3Name}`;
          if (folderIds[assignmentKey]) {
            permissionSheet.getRange(i + 1, 12).setValue(folderIds[assignmentKey]); // ID thư mục Level 3
          }
        }
      }
      
      // Level 4: Student
      const level4Name = row[14]; // LEVEL 4 column
      if (level4Name) {
        // Tìm group, subject và assignment tương ứng
        const context = findCorrespondingGroupSubjectAssignment(permissionData, i);
        if (context.group && context.subject && context.assignment) {
          const studentKey = `${context.group}/${context.subject}/${context.assignment}/${level4Name}`;
          if (folderIds[studentKey]) {
            permissionSheet.getRange(i + 1, 16).setValue(folderIds[studentKey]); // ID thư mục Level 4
          }
        }
      }
    }
    
  } catch (error) {
    console.log('Error updating Permission sheet:', error);
  }
}

// Helper functions để tìm context tương ứng
function findCorrespondingGroup(permissionData, currentIndex) {
  // Tìm ngược lên để tìm group gần nhất
  for (let i = currentIndex; i >= 1; i--) {
    const row = permissionData[i];
    const level1Name = row[2];
    if (level1Name) {
      return level1Name;
    }
  }
  return null;
}

function findCorrespondingGroupAndSubject(permissionData, currentIndex) {
  let group = null;
  let subject = null;
  
  // Tìm ngược lên để tìm group và subject gần nhất
  for (let i = currentIndex; i >= 1; i--) {
    const row = permissionData[i];
    const level1Name = row[2];
    const level2Name = row[6];
    
    if (level2Name && !subject) {
      subject = level2Name;
    }
    if (level1Name && !group) {
      group = level1Name;
      break;
    }
  }
  
  return { group, subject };
}

function findCorrespondingGroupSubjectAssignment(permissionData, currentIndex) {
  let group = null;
  let subject = null;
  let assignment = null;
  
  // Tìm ngược lên để tìm group, subject và assignment gần nhất
  for (let i = currentIndex; i >= 1; i--) {
    const row = permissionData[i];
    const level1Name = row[2];
    const level2Name = row[6];
    const level3Name = row[10];
    
    if (level3Name && !assignment) {
      assignment = level3Name;
    }
    if (level2Name && !subject) {
      subject = level2Name;
    }
    if (level1Name && !group) {
      group = level1Name;
      break;
    }
  }
  
  return { group, subject, assignment };
}

function findParentGroupFromPermission(permissionData, currentIndex) {
  // Tìm ngược lên để tìm group gần nhất
  for (let i = currentIndex - 1; i >= 1; i--) {
    const row = permissionData[i];
    const level1 = row[2] || '';
    if (level1) {
      return level1;
    }
  }
  return null;
}

function findParentSubjectFromPermission(permissionData, currentIndex) {
  let group = null;
  let subject = null;
  
  // Tìm ngược lên để tìm group và subject gần nhất
  for (let i = currentIndex - 1; i >= 1; i--) {
    const row = permissionData[i];
    const level1 = row[2] || '';
    const level2 = row[6] || '';
    
    if (level2 && !subject) {
      subject = level2;
    }
    if (level1 && !group) {
      group = level1;
      break;
    }
  }
  
  return group && subject ? `${group}/${subject}` : null;
}

// Utility functions không cần thiết nữa do bỏ Level 4
function findFirstSubjectFolderId(folderIds, groupName) {
  for (const key in folderIds) {
    if (key.startsWith(`${groupName}/`) && key.split('/').length === 2) {
      return folderIds[key];
    }
  }
  return '';
}

function findFirstAssignmentFolderId(folderIds, groupName) {
  for (const key in folderIds) {
    if (key.startsWith(`${groupName}/`) && key.split('/').length === 3) {
      return folderIds[key];
    }
  }
  return '';
}

function getUniqueGroupsWithLeaderEmail(classListData) {
  const groups = [];
  const seenGroups = new Set();
  
  classListData.forEach(row => {
    const groupName = row[1] || ''; // Cột B: Group name
    const leaderEmail = row[4] || ''; // Cột E: Email address (Leader)
    
    if (groupName && !seenGroups.has(groupName)) {
      seenGroups.add(groupName);
      groups.push({
        groupName: groupName,
        courseName: row[0] || '', // Cột A: Course name
        leaderEmail: leaderEmail
      });
    }
  });
  
  return groups;
}

/**
 * Gửi email thông báo sau khi cấp quyền folder - CHO TẤT CẢ LEVELS
 */
function sendPermissionNotification() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const classListSheet = spreadsheet.getSheetByName('Class List');
    const permissionSheet = spreadsheet.getSheetByName('Permission');
    
    if (!classListSheet || !permissionSheet) {
      console.log('Không tìm thấy sheet Class List hoặc Permission');
      return;
    }
    
    // Lấy dữ liệu từ Permission sheet để biết ai được cấp quyền gì
    const permissionData = permissionSheet.getDataRange().getValues();
    const classListData = classListSheet.getDataRange().getValues();
    
    // Thu thập tất cả email đã được cấp quyền từ Permission sheet
    const notifiedEmails = new Set();
    
    for (let i = 1; i < permissionData.length; i++) {
      const row = permissionData[i];
      
      // Kiểm tra Level 1 (Group) - cột 5 = Email, cột 6 = Permission
      if (row[2] && row[4] && row[5]) { // Group name, Email, Permission
        const emails = resolveEmailsFromPermissionRow(row, 4, classListData); // Email ở cột 5 (index 4)
        emails.forEach(email => notifiedEmails.add(email));
      }
      
      // Kiểm tra Level 2 (Subject) - cột 9 = Email, cột 10 = Permission  
      if (row[6] && row[8] && row[9]) { // Subject name, Email, Permission
        const emails = resolveEmailsFromPermissionRow(row, 8, classListData); // Email ở cột 9 (index 8)
        emails.forEach(email => notifiedEmails.add(email));
      }
      
      // Kiểm tra Level 3 (Assignment) - cột 13 = Email, cột 14 = Permission
      if (row[10] && row[12] && row[13]) { // Assignment name, Email, Permission
        const emails = resolveEmailsFromPermissionRow(row, 12, classListData); // Email ở cột 13 (index 12)
        emails.forEach(email => notifiedEmails.add(email));
      }
    }
    
    const allNotifiedEmails = Array.from(notifiedEmails);
    
    if (allNotifiedEmails.length === 0) {
      console.log('Không tìm thấy email nào để gửi thông báo');
      return;
    }
    
    // Tạo nội dung email
    const subject = 'Thông báo cấp quyền truy cập folder Google Drive';
    const body = `
Chào bạn,

Bạn đã được cấp quyền truy cập vào các folder Google Drive của dự án.

Vui lòng kiểm tra Google Drive của bạn để xem các folder đã được chia sẻ.

Thông tin chi tiết về quyền truy cập có thể xem trong sheet "Permission" của file Google Sheets này.

Trân trọng,
Hệ thống quản lý folder
    `;
    
    // Gửi email cho tất cả thành viên đã được cấp quyền
    console.log('Sending permission notification to', allNotifiedEmails.length, 'recipients');
    
    allNotifiedEmails.forEach(email => {
      if (email && email.includes('@')) {
        try {
          GmailApp.sendEmail(email, subject, body);
          console.log('Email sent to:', email);
        } catch (emailError) {
          console.log('Error sending email to', email, ':', emailError);
        }
      }
    });
    
    console.log('Permission notification process completed');
    
  } catch (error) {
    console.log('Error in sendPermissionNotification:', error);
  }
}

/**
 * Giải quyết email từ Permission row (email cụ thể hoặc keywords legacy)
 */
function resolveEmailsFromPermissionRow(permissionRow, emailColIndex, classListData) {
  const emailValue = permissionRow[emailColIndex] || '';
  const emails = [];
  
  if (!emailValue) return emails;
  
  // Xử lý multiple emails (cách nhau bằng dấu phẩy)
  const emailList = emailValue.split(',').map(email => email.trim()).filter(email => email);
  
  emailList.forEach(email => {
    // Nếu là email cụ thể (chứa @)
    if (email.includes('@')) {
      emails.push(email);
    } else {
      // Xử lý keywords legacy (nếu còn)
      const groupName = findGroupNameFromPermissionRow(permissionRow);
      if (!groupName) return;
      
      if (email === 'all') {
        // Lấy tất cả email của nhóm
        const groupEmails = getGroupEmailsFromClassList(classListData, groupName);
        emails.push(...groupEmails);
      } else if (email === 'leader_only') {
        // Chỉ lấy email leader
        const leaderEmail = getLeaderEmailFromClassList(classListData, groupName);
        if (leaderEmail) emails.push(leaderEmail);
      } else if (email === 'members_only') {
        // Chỉ lấy email members (không bao gồm leader)
        const memberEmails = getMemberEmailsFromClassList(classListData, groupName);
        emails.push(...memberEmails);
      }
    }
  });
  
  // Loại bỏ email trùng lặp
  return [...new Set(emails)];
}

/**
 * Tìm group name từ Permission row
 */
function findGroupNameFromPermissionRow(permissionRow) {
  // Level 1 - Group name ở cột 3 (index 2)
  if (permissionRow[2]) {
    return permissionRow[2];
  }
  
  // Nếu không có Level 1, cần tìm ngược lên để tìm group context
  // Tạm thời return null - sẽ cần context từ sheet để tìm
  return null;
}
