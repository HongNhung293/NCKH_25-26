//===========================================
// CREATE FOLDER SHEET FUNCTIONS - UPDATED VERSION
//===========================================

function createFolderSheet() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Kiểm tra sheet Class List và Rules có tồn tại không
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let classListSheet = null;
    let rulesSheet = null;
    
    try {
      classListSheet = spreadsheet.getSheetByName('Class List');
      rulesSheet = spreadsheet.getSheetByName('Rules');
    } catch (e) {
      ui.alert('Vui lòng tạo sheet "Class List" và "Rules" trước khi chạy chức năng này!');
      return;
    }
    
    if (!classListSheet || !rulesSheet) {
      ui.alert('Không tìm thấy sheet "Class List" hoặc "Rules". Vui lòng tạo trước!');
      return;
    }
    
    // Tạo hoặc lấy sheet Create Folder
    let createFolderSheet = null;
    try {
      createFolderSheet = spreadsheet.getSheetByName('Create Folder');
      createFolderSheet.clear(); // Xóa dữ liệu cũ
    } catch (e) {
      createFolderSheet = spreadsheet.insertSheet('Create Folder');
    }
    
    // Tính số level cần thiết (chỉ còn 3 levels: Group, Subject, Assignment)
    const rulesData = getRulesData(rulesSheet);
    const classListData = getClassListData(classListSheet);
    
    // Level 1: Group Name, Level 2: Subject, Level 3: Assignment (bỏ Level 4: Students)
    const totalLevels = 3;
    
    // Tạo header cho Create Folder sheet
    const headers = ['ID', 'Root Folder'];
    for (let i = 1; i <= totalLevels; i++) {
      headers.push(`LEVEL ${i}`);
    }
    
    createFolderSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    createFolderSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    createFolderSheet.getRange(1, 1, 1, headers.length).setBackground('#d4e6f1');
    
    // Tạo dữ liệu cho từng level (chỉ tạo cấu trúc, không tạo folder thực tế)
    const folderData = generateFolderStructure(classListData, rulesData);
    
    // Ghi dữ liệu vào sheet
    if (folderData.length > 0) {
      createFolderSheet.getRange(2, 1, folderData.length, folderData[0].length).setValues(folderData);
    }
    
    // Auto resize columns
    createFolderSheet.autoResizeColumns(1, headers.length);
    
    ui.alert(
      'Tạo cấu trúc folder thành công!',
      `Đã tạo thành công sheet "Create Folder" với ${folderData.length} hàng dữ liệu!\n\nBây giờ bạn có thể tạo sheet Permission từ menu Permission.`,
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}

function getRulesData(rulesSheet) {
  const lastRow = rulesSheet.getLastRow();
  if (lastRow < 2) return [];
  
  const data = rulesSheet.getRange(2, 1, lastRow - 1, 3).getValues(); // Lấy SUBJECT, ASSIGNMENTS, NUMBER OF FILES
  return data.filter(row => row[0] && row[1]); // Lọc bỏ hàng trống
}

function getClassListData(classListSheet) {
  const lastRow = classListSheet.getLastRow();
  const lastCol = classListSheet.getLastColumn();
  if (lastRow < 2) return [];
  
  const data = classListSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return data.filter(row => row[0] && row[1]); // Lọc bỏ hàng trống (có Course name và Group name)
}

function generateFolderStructure(classListData, rulesData) {
  const folderData = [];
  let rowIndex = 1;
  
  // Lấy danh sách nhóm duy nhất từ Class List
  const uniqueGroups = getUniqueGroups(classListData);
  
  // Lấy danh sách subjects duy nhất từ Rules
  const uniqueSubjects = getUniqueSubjects(rulesData);
  
  // Lấy danh sách assignments từ Rules
  const assignments = getAssignments(rulesData);
  
  // LEVEL 1: Tạo folder cho từng nhóm duy nhất
  uniqueGroups.forEach(group => {
    folderData.push([
      rowIndex++,
      '', // Root Folder để trống
      group.groupName, // Level 1: Group name
      '', '' // Level 2, 3 để trống
    ]);
    
    // LEVEL 2: Tạo folder cho từng subject duy nhất trong mỗi nhóm
    uniqueSubjects.forEach(subject => {
      folderData.push([
        rowIndex++,
        '', // Root Folder để trống  
        '', // Level 1 để trống (để biết thuộc group nào)
        subject, // Level 2: Subject
        '' // Level 3 để trống
      ]);
      
      // LEVEL 3: Tạo folder cho từng assignment trong subject này
      const subjectAssignments = assignments.filter(a => a.subject === subject);
      subjectAssignments.forEach(assignment => {
        folderData.push([
          rowIndex++,
          '', // Root Folder để trống
          '', '', // Level 1, 2 để trống
          assignment.name // Level 3: Assignment
        ]);
      });
    });
  });
  
  return folderData;
}

function getUniqueGroups(classListData) {
  const groups = [];
  const seenGroups = new Set();
  
  classListData.forEach(row => {
    const groupName = row[1] || '';
    if (groupName && !seenGroups.has(groupName)) {
      seenGroups.add(groupName);
      groups.push({
        groupName: groupName,
        courseName: row[0] || ''
      });
    }
  });
  
  return groups;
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
    const groupName = row[1] || '';
    if (groupName === targetGroupName) {
      // Leader (cột 2: Leader full name, cột 3: StudentID, cột 4: Email address)
      if (row[2] && row[3]) {
        members.push({
          name: row[2],
          studentId: row[3],
          email: row[4] || ''
        });
      }
      
      // Members (bắt đầu từ cột 5: Member 1, cột 6: Student ID Member 1, cột 7: Email address 1, ...)
      for (let i = 5; i < row.length; i += 3) {
        if (row[i] && row[i + 1]) { // Member name và Student ID
          members.push({
            name: row[i],
            studentId: row[i + 1],
            email: row[i + 2] || '' // Email address n
          });
        }
      }
    }
  });
  
  return members;
}

//===========================================
// END OF CREATE FOLDER SHEET FUNCTIONS
//===========================================

// Create Folder sheet chỉ tạo cấu trúc, không tạo folder thực tế
// Việc tạo folder và phân quyền sẽ được thực hiện từ Permission sheet
