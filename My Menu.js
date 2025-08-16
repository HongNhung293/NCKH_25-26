function onOpen() {
  var iname="Hello"
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('💻ToolScript')
  .addItem(' ℹ️ Our team!','OpenInfor')
  .addSeparator()
  .addSubMenu(ui.createMenu('🔒 Without Permisson')
  .addItem('⤵️ Download file','viDu')
  .addItem('🪟View...','viDu'))
  .addSeparator()
  .addSubMenu(ui.createMenu('📁Create Folder')
  .addItem('🆕New folder with structure','crtGdriveFolder')
  .addItem('⚙️Settings permision','runpermission'))
  .addSeparator()
  .addItem('📃Detail Folder','runnerReadFolder')
  .addItem('📑Copy Folder','copyfolder')
  .addSeparator()
  .addSubMenu(ui.createMenu('📱Application')
  .addItem('📩Send Mail Template','OpenSendMail')
  .addItem('📨Send Mail Fast','OpenSendMailFast') 
  .addItem('✅Attendence','viDu'))
  .addSeparator()
  .addSubMenu(ui.createMenu('📏Rules')
  .addItem('🆕Tạo','createRulesColumns'))
  .addToUi();
  
}
//Hàm trước bản sao
function lotayxoafile(){
  const html = HtmlService.createTemplateFromFile('tabsDemo').evaluate();
  html.setTitle('NHÓM Anh Khoa');
  SpreadsheetApp.getUi()
  .showSidebar(html);

}
//Hàm trước bản sao
function viDu(){
  ui = SpreadsheetApp.getUi();
  
  ui.alert("Đây là ví dụ");

}

//Hàm thiết kế mở Sidebar
function OpenInfor(){
  var html = HtmlService.createHtmlOutput(`
  <div style="position: relative;">
        <div class="image" style="width: 100%; border-radius: 15px; overflow: hidden;">
            <img style="width: 100%;" src="https://scontent.fsgn3-1.fna.fbcdn.net/v/t39.30808-6/319066046_849648966075295_8485988048879140298_n.jpg?_nc_cat=104&ccb=1-7&_nc_sid=174925&_nc_ohc=k0DYotM71BAAX8IGnu5&_nc_ht=scontent.fsgn3-1.fna&oh=00_AfBMOe2gGcDAL6uk7KrESWNoQ1oQ6XZtnMWb9dNeG05AGg&oe=644E72E6" alt="Lỗi ảnh">
        </div>
        <div class="InforDetail" style="text-align: center; position: absolute; top: 50%; left: 50%; transform: translate(-50%); color: #fff;">
            <h3>Hello every one</h3>
            <h2>I'm Anh Khoa</h2>
            <h4>And this my app script</h4>
        </div>
    </div>
    <div class="detail" style="width: 100%; background-color: #333333; border-radius: 10px; ">
        <div style="padding: 5px;">
            <h2 style="color: #fff;">Infor Detail</h2>
            <h4 style="color: #bac964;">Name developer:Tran Do Anh Khoa</h4>
            <h4 style="color: #fff;">Email:trankhoa192837@gmail.com</h4>
            <h4 style="color: #fff;">Phone:0966160922</h4>
            <h4 style="color: #fff;">Facebook: <a href="https://www.facebook.com/khoatda">Fb link</a> </h4>
        </div>
        
    </div>`)
      
      .setTitle('Thông tin nhóm');
  SpreadsheetApp.getUi() // Or DocumentApp or SlidesApp or FormApp.
      .showSidebar(html);
}
function OpenSendMail()
{
  const htmlTemplate = HtmlService.createTemplateFromFile('FormMail.html');
  htmlTemplate.url = 'https://script.google.com/macros/s/AKfycbzWc5uPsPzkJPukr7mCMmanpCj6GnudHlEM_3qvS_C08rG2JWQA9nk2G5TNMmpX1xlJEQ/exec';
  const htmlOutput = htmlTemplate.evaluate().setHeight(250).setWidth(400);
  const ui = SpreadsheetApp.getUi();
  ui.showModelessDialog(htmlOutput, 'Mẫu điền Email');
}
function doGet()
{
  return HtmlService.createTemplateFromFile("FormMail").evaluate();
}
function SendMail(form){
     
        var ui = SpreadsheetApp.getUi();
        
        var titlemail = form.title;
       
        var folderIDAttach = form.attach;
        var attachs = [];
        
        var sl = GmailApp.getDrafts().length;
        var draft = null;
        for(var i = 0;i < sl;i++)
        {
          var tmp_draft = GmailApp.getDrafts()[i];
          var tmp_mess = tmp_draft.getMessage();
          //Kiểm tra text box
          if(tmp_mess.getSubject()===titlemail)
          {
            draft = tmp_draft;
          }
        }
        
        var message = draft.getMessage().getBody();
        var tmp_mess= message;

        if(folderIDAttach!=''){
        
          var folder = DriveApp.getFolderById(folderIDAttach);
          var files = folder.getFiles();
        
          
          while (files.hasNext()) {
            var file = files.next();
            attachs.push([file.getName(),file.getUrl()]);
            message += "<br> <a href='" + file.getUrl() + "'>" + file.getName() + "</a>";
            //ui.alert(message);
          }
          tmp_mess=message;
        }
        
       

        //ui.alert(message);


        //Chạy sheet đầu tiên trc
        SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().activate();
        var ss = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
        var lr = ss.getLastRow();
        var lc = ss.getLastColumn();
        var array_alt = new Array();
        for(var i = 1;i <= parseInt(lc);i++)
        {
          var name_tmp = ss.getRange(1,i).getValue();
          var index_name = i;
          array_alt.push([name_tmp,index_name]);
        }
        var countAccount= 0;
        var check_no = false;
        for(var i=2;i<=lr;i++)
        {
          var currentEmail = ss.getRange(i,1).getValue();
          for(var j=0;j<array_alt.length;j++)
          {
            var temp_name = "{"+array_alt[j][0]+"}";
            var temp_indexcol = parseInt(array_alt[j][1]);
            
            var tmp_convert = ss.getRange(i,temp_indexcol).getValue();
            if(tmp_convert==true || tmp_convert==false) {check_no=tmp_convert}
            //Biến kiểm tra đường link
            var tmp_check=tmp_convert.toString();
            var tmp_change = tmp_check;
            // Nếu dữ liệu là ảnh
            if(tmp_check.includes("png")||tmp_check.includes("jpg")||tmp_check.includes("jpeg")||tmp_check.includes("gif"))
            {
              //ui.alert("Ảnh")
               tmp_change = "<img src='" + tmp_check + "'>" ;
              //message = message.replace(temp_name,tmp_link);
            }
            //Nếu dữ liệu là thư mục hoặc tập tin
            if(tmp_check.includes("folders")||tmp_check.includes("files")||tmp_check.includes("document")||tmp_check.includes("spreadsheets"))
            {
              //ui.alert("Thư mục hoặc file")
              var folder = DriveApp.getFolderById(tmp_check.replace(/^.+\//, ''));
               tmp_change = "<a href='" + tmp_check + "'>" + folder.getName() + "</a>";
              //message = message.replace(temp_name,tmp_link);
            }
            //thường
              //ui.alert("Thường");
               message = message.replace(temp_name,tmp_change);
            
          }
          message = "<html><body>" + message + "</body></html>";
          if(check_no==false) 
          {
            GmailApp.sendEmail(currentEmail, titlemail, "", { htmlBody: message});
            countAccount+=1;
          }
          message=tmp_mess;
        }
        ui.alert("Số tài khoản đã gửi thành công là " + countAccount.toString() +" tài khoản");
}

//Tạo folder
function crtGdriveFolder() {

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var levelInput = Browser.inputBox('input Level', Browser.Buttons.OK_CANCEL);
  //Chia ra   
  for(var i=1;i<=levelInput;i++)
  {
    CreateFolderSub(i);
  }
}

function CreateFolderSub(levelInput)
{
   
   
   

  const ui = SpreadsheetApp.getUi();

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var Level =  levelInput * 2 + 1; 
  var numRows = sheet.getLastRow();   // Number of rows to process
  var dataRange = sheet.getRange(3, Number(Level)-1, numRows, Number(Level)); //startRow, startCol, endRow, endCol 
  var data = dataRange.getValues();
  //ui.alert("3"+" "+(Number(Level)-1).toString()+" "+numRows.toString()+" "+(Number(Level)).toString());
  var parentFolderID = new Array();

  for(var i in data)
    {        
      parentFolderID[i] = data [i][0];
      if (data [i][0] == "")
        {
          parentFolderID[i] = parentFolderID[i-1];
        }  
    }
    
   for(var i in data){
      if (data [i][1] !== "")
      {
        var theParentFolder = DriveApp.getFolderById(parentFolderID[i]);
        var folderName = data[i][1]; 
        var theChildFolder = theParentFolder.createFolder(folderName);   
        var newFolderID = sheet.getRange(Number(i)+3,Number(Level)+1);
        var folderIdValue = theChildFolder.getId();
        newFolderID.setValue(folderIdValue);
      
        var addLink = sheet.getRange(Number(i)+3,Number(Level));
        var value = addLink.getDisplayValue();
        addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'";"' + value + '")');
        if(addLink.getValue()=="#ERROR!")
        {
          addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'","' + value + '")');
        }
      }
     
    }
}
function getAndListFilesInFolder() {
  var arr,f,file,folderName,subFolders,id,mainFolder,name,own,sh,thisSubFolder,url;

  sh = SpreadsheetApp.getActive().getSheetByName('LIST');
  sh.getRange(2, 2, 100, 10).clear({contentsOnly: true})

  id = sh.getRange(1,1).getValue(); 
  arr = [["CAPITAL PROJECT", "URLs", "OWNER","FOLDER"]];

  mainFolder = DriveApp.getFolderById(id);
  subFolders = mainFolder.getFolders();
  folderName = mainFolder.getName();

  f = mainFolder.getFiles();

  while (f.hasNext()) {
    file = f.next();
    name = file.getName()
    url = file.getUrl()
    own = file.getOwner().getName()

    arr.push([name, url, own, folderName]);
  };

  while (subFolders.hasNext()) {
    thisSubFolder = subFolders.next();
    f = thisSubFolder.getFiles();
    folderName = thisSubFolder.getName();

    while (f.hasNext()) {
      file = f.next();
      name = file.getName()
      url = file.getUrl()
      own = file.getOwner().getName()

      arr.push([name, url, own,folderName]);  
    };
  };

  sh.getRange(2,1, arr.length, arr[0].length).setValues(arr);
  sh.getRange(2,1, arr.length, arr[0].length).sort(1);

}

function listFolders(folder=null) {
  //Logger.log(folder);
   var sheet = SpreadsheetApp.getActiveSheet();
   sheet.appendRow(["Name", "Folder", "Date", "Size", "URL", "Download", "Description", "Type"]);
   var folder;
   if(folder==null)
   {
     var idfolder = sheet.getRange(1,1).getValue();
     folder= DriveApp.getFolderById(idfolder);
   }
   else
   {
     folder = DriveApp.getFolderById(folder);
   }

  var subfolders = folder.getFolders();
  
  //Logger.log(subfolders.next().getUrl())
  
  while (subfolders.hasNext()) {
       //Logger.log(folder);
    var name = subfolders.next();
    while (subfolders.hasNext()) {
       //Logger.log(folder);
    var name = subfolders.next();

    var files = name.getFiles();

    var cnt = 0;
    var file;
    //if(subfolders.hasNext()) listFolders(subfolders.hasNext());
    while (files.hasNext()) {
        var file = files.next();
        cnt++;

        //Logger.log(file);
       // Logger.log(cnt);

            data = [
                file.getName(),
                name, //folder name
                file.getDateCreated(),
                file.getSize(),
                file.getUrl(),
                "https://docs.google.com/uc?export=download&confirm=no_antivirus&id=" + file.getId(),
                file.getDescription(),
                file.getMimeType(),
            ];

            sheet.appendRow(data);        

    };
  }
  }   
}
function getLinkFolder(idfolder=null)
{
    sheet = SpreadsheetApp.getActiveSheet();
    parentfolder ="1DqnCbHSNXu8fCLbWWErpFhDUEHfxjYSk"
   var folder;
  if(idfolder==null)
  {
    //Lấy dữ liệu từ ô đầu tiên là link parent folder
    
    var tmp = DriveApp.getFolderById(parentfolder)
    folder = tmp.getFolders();
   
  }
  else
  {
    var tmpfolder =DriveApp.getFolderById(idfolder);
    folder = tmpfolder.getFolders();
    
  }
  
  while(folder.hasNext())
  {
    
    var tmp = folder.next().getUrl();
    var xl = tmp.split("/")
    
    
    listFolders(xl[5]);
    getLinkFolder(xl[5]);
    
  }
}
function copyfolder() {
  var app = SpreadsheetApp;
  var spreadsheet = app.getActiveSpreadsheet();
  var sheet = spreadsheet.getActiveSheet();
  var range = sheet.getRange("B1");
  var range2 = sheet.getRange("B2");
  var sourceFolder = range.getValues();
  var targetFolder = range2.getValue();
  var source = DriveApp.getFolderById(sourceFolder);
  var target = DriveApp.createFolder(targetFolder); // copy về driver của mình
  copyFolder(source, target);
}

function copyFolder(source, target) {
  var folders = source.getFolders();
  var files = source.getFiles();
  
  while(files.hasNext()){
  var file = files.next();
  file.makeCopy(file.getName(), target);
  }
  
  while(folders.hasNext()){
    var subFolder = folders.next();
    var folderName = subFolder.getName();
    var targetFolder = target.createFolder(folderName);
    copyFolder(subFolder, targetFolder);
  }
}
// Tạo folder với quyền permision
function permisson()
{
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var levelInput = Browser.inputBox('input Level', Browser.Buttons.OK_CANCEL);
  //Chia ra từng level 
  for(var i=1;i<=levelInput;i++)
  {
    CreaterFolderwithPermission(i,sheet);
  }
}
function CreaterFolderwithPermission(levelInput,ss)
{
   
   const ui = SpreadsheetApp.getUi();
   
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var Level =  levelInput * 2 + 1; 
  var numRows = sheet.getLastRow();   // Number of rows to process
  var dataRange = sheet.getRange(3, Number(Level) - 1, numRows, Number(Level) + 2); //startRow, startCol, endRow, endCol // 2 cột sau là email và quyền
  var data = dataRange.getValues();
  
  
  var parentFolderID = new Array();

  for(var i in data)
    {        
      parentFolderID[i] = data [i][0];
      if (data [i][0] == "")
        {
          parentFolderID[i] = parentFolderID[i-1];
        }  
    }
   for(var i in data){
      if (data [i][1] !== "")
      {
        var theParentFolder = DriveApp.getFolderById(parentFolderID[i]);
        var folderName = data[i][1]; 
        var theChildFolder = theParentFolder.createFolder(folderName);   
        if(data[i][3]!=="" && data[i][4]!=="")
        {
          var mail = data[i][3];
          var role = data[i][4];
          
          if(role==="editer")  {
          
            //ui.alert("editer")
            theChildFolder.addEditor(mail);
          
          }
          else if(role==="view") {
            //ui.alert("view")
            theChildFolder.addViewer(mail);
        }
      }
        var newFolderID = sheet.getRange(Number(i)+3,Number(Level)+1);
        var folderIdValue = theChildFolder.getId();
        newFolderID.setValue(folderIdValue);
      
        var addLink = sheet.getRange(Number(i)+3,Number(Level));
        var value = addLink.getDisplayValue();
        addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'";"' + value + '")');
        if(addLink.getValue()=="#ERROR!")
        {
          addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'","' + value + '")');
        }
      }
     
    }
}

// Test function
function runpermission()
{
  var level = Browser.inputBox("Input Level", Browser.Buttons.OK_CANCEL);
  for(var i=1;i<=level;i++)
  {
    createFolderpermission(i)
  }
}
function createFolderpermission(leveinput)
{
  //const ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var level = leveinput;//Browser.inputBox("Input Level", Browser.Buttons.OK_CANCEL);
  
 
  if(level==1)
  {
    var lastrow = sheet.getLastRow();
    var dataRange = sheet.getRange(3,2,lastrow,5);
    var data= dataRange.getValues();
    var Level =  (level * 2) + 1;
    var parentFolderID = new Array();
    var infor = new Array();
    for(var i in data)
    {
      parentFolderID[i]= data[i][0];
      if(data[i][0]=="")
      {
        parentFolderID[i]= parentFolderID[i-1];
        infor[i] = [data[i][1],data[i][2],data[i][3],data[i][4]];
      }
    }
    //for(var i =0 ;i<infor.length;i++) Logger.log(infor[i])
    for(var i in data)
    {
      //Kiểm tra xem ô đó có tên folder không ?
      if(data[i][1]!=="")
      {
        // Nếu có bắt đầu tạo folder

        //Tạo ô điền link folder  
         var theParentFolder = DriveApp.getFolderById(parentFolderID[i]);
        var folderName = data[i][1]; 
        var theChildFolder = theParentFolder.createFolder(folderName);

         if(data[i][3]!=="" && data[i][4]!=="")
        {
          var mail = data[i][3];
          var role = data[i][4];
          
          if(role==="Editor")  {
          
            //ui.alert("editer")
            theChildFolder.addEditor(mail);
          
          }
          else if(role==="Viewer") {
            //ui.alert("view")
            theChildFolder.addViewer(mail);
          }
          else if(role==="Commenter")
          {
              //theChildFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.COMMENT);
               var resource = {
              role: 'reader',
              type: "user",
              value: mail,
              additionalRoles: ["commenter"]
            }

            // optional arguments to work on Shared drive
            var optionalArgs = {
              sendNotificationEmails: false,
              supportsAllDrives: true
            }

            // set Shared drive permissions
            DriveApp.Permissions.insert(resource, theChildFolder.getId(), optionalArgs);
            
            }
          var newFolderID = sheet.getRange(Number(i)+3,Number(Level)+1);
          var folderIdValue = theChildFolder.getId();
          newFolderID.setValue(folderIdValue);
        
        
          var addLink = sheet.getRange(Number(i)+3,Number(Level));
          var value = addLink.getDisplayValue();
          addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'";"' + value + '")');
          if(addLink.getValue()=="#ERROR!")
          { 
            addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'","' + value + '")');
          }
        }
      }
    }

  }
  else // level != 1
  {
    //Logger.log("hello")
    var lastrow = sheet.getLastRow();
    level = level-1;
    var Levelcol = 4 + (level - 1)*4;
    var dataRange = sheet.getRange(3,Levelcol,lastrow,7);
    var data= dataRange.getValues();
    var infor = new Array();
    var parentFolderID = new Array();
    for(var i in data)
    {
      parentFolderID[i]= data[i][0];
      if(data[i][0]=="")
      {
        parentFolderID[i]= parentFolderID[i-1];
        infor[i] = [data[i][3],data[i][4],data[i][5],data[i][6]];
      }
    }
    //for(var i in data){Logger.log(parentFolderID[i]);}
  
    for(var i in data)
    {
      if(data[i][3]!=="")
      {
        //Logger.log(parentFolderID[i])
        //Logger.log(i.toString()+" "+data[i][3]);
        //ui.alert(data[i][3]);
        //Logger.log(infor[i][0]);
        // Nếu có bắt đầu tạo folder
        //Logger.log(data[i][5]+" "+data[i][6]);
        //Tạo ô điền link folder  
        var theParentFolder = DriveApp.getFolderById(parentFolderID[i]);
        var folderName = data[i][3]; 
        var theChildFolder = theParentFolder.createFolder(folderName);

         if(data[i][5]!=="" && data[i][6]!=="")
        {
          var mail = data[i][5];
          var role = data[i][6];
          
          if(role==="Editor")  {
          
            //ui.alert("editer")
            theChildFolder.addEditor(mail);
          
          }
          else if(role==="Viewer") {
            //ui.alert("view")
            theChildFolder.addViewer(mail);
          }
          else if(role==="Commenter")
          {
            //theChildFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.COMMENT);
          }
          Levelcol =  4 + (level + 1 - 1)*4;
          var newFolderID = sheet.getRange(Number(i)+3,Levelcol);
          var folderIdValue = theChildFolder.getId();
          newFolderID.setValue(folderIdValue);
        
        
          var addLink = sheet.getRange(Number(i)+3,Levelcol-1);
          var value = addLink.getDisplayValue();
          addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'";"' + value + '")');
          if(addLink.getValue()=="#ERROR!")
          { 
            addLink.setValue('=hyperlink("https://drive.google.com/drive/folders/'+ folderIdValue +'","' + value + '")');
          }
        }
      }
    }
  }
}
//Đọc file 
function readFile(folderID,namefolder)
{
  const sheet = SpreadsheetApp.getActiveSheet();
  
  const folder = DriveApp.getFolderById(folderID);
  
  const files =folder.getFiles();
  var file;
  while(files.hasNext())
  {
    
      file=files.next();
      data = [
                file.getName(),
                namefolder, //folder name
                file.getDateCreated(),
                file.getSize(),
                file.getUrl(),
                "https://docs.google.com/uc?export=download&confirm=no_antivirus&id=" + file.getId(),
                file.getDescription(),
                file.getMimeType(),
            ];
      sheet.appendRow(data);
      //Logger.log(data)
  }
}
function readFolderandSubfolder(folderID,parentPath,folderArray)
{
  const sheet = SpreadsheetApp.getActiveSheet();

  const folder = DriveApp.getFolderById(folderID);

  const folderIterator = folder.getFolders();

  while(folderIterator.hasNext())
  {
    const innerFolder=folderIterator.next();
    // Lấy ID folder con
     //Logger.log(innerFolder.getId());
    const innerFolderPath = [parentPath,innerFolder.getName()].join("/");
    const folderPathparent = innerFolderPath.split("/");
    folderArray.push(innerFolderPath)

    datafolder = [
      innerFolder.getName(),
      folderPathparent[folderPathparent.length-2],
      innerFolder.getDateCreated(),
      "0",
      innerFolder.getUrl(),
      "https://docs.google.com/uc?export=download&confirm=no_antivirus&id=" + innerFolder.getId(),
      "",
      "Folder"
    ];
    sheet.appendRow(datafolder);

    readFile(innerFolder.getId(),innerFolder.getName());
    //Logger.log(innerFolder.getName());
    readFolderandSubfolder(innerFolder.getId(),innerFolderPath,folderArray)
    
  }
}
function runnerReadFolder()
{
  const sheet = SpreadsheetApp.getActiveSheet();
  const folderArray= []
  const root = sheet.getRange(1,1).getValue();
  
  //sheet.appendRow(["Name", "Folder", "Date", "Size", "URL", "Download", "Description", "Type"]);
  
  readFolderandSubfolder(root,"Root",folderArray);
  
  //sheet.appendRow(folderArray);
}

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
      rulesSheet.getRange(1, 1, 1, 3).setValues([['TÊN BÀI TẬP', 'TÊN BÀI TẬP CON', 'SỐ LƯỢNG FILE']]);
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
    const maxCols = rulesSheet.getMaxColumns();
    if (maxCols > 3) {
      rulesSheet.deleteColumns(4, maxCols - 3);
    }
    
    // Tạo maxSoLuongFile * 3 cột
    let currentCol = 4; // Bắt đầu từ cột D (sau SỐ LƯỢNG FILE)
    for (let i = 1; i <= maxSoLuongFile; i++) {
      // Tạo header cho 3 cột: LOẠI FILE, YÊU CẦU, HẠN NỘP
      rulesSheet.getRange(1, currentCol).setValue(`LOẠI FILE ${i}`);
      rulesSheet.getRange(1, currentCol + 1).setValue(`YÊU CẦU ${i}`);
      rulesSheet.getRange(1, currentCol + 2).setValue(`HẠN NỘP ${i}`);
      
      // Format header
      rulesSheet.getRange(1, currentCol, 1, 3).setFontWeight('bold');
      rulesSheet.getRange(1, currentCol, 1, 3).setBackground('#e6f3ff');
      
      currentCol += 3;
    }
    
    // Auto resize columns
    rulesSheet.autoResizeColumns(1, rulesSheet.getMaxColumns());
    
    ui.alert(`Đã tạo thành công ${maxSoLuongFile * 3} cột cho sheet Rules (dựa trên giá trị lớn nhất ${maxSoLuongFile} trong cột SỐ LƯỢNG FILE)!`);
    
  } catch (error) {
    ui.alert('Có lỗi xảy ra: ' + error.toString());
  }
}


