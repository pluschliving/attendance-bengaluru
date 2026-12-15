function doGet() {
  var userId = ScriptApp.getScriptId();
  var ls = SpreadsheetApp.openById("1Pv9tmSugGwznA_V6WFUNGkgktGdnp3XDe1cYLSb7OUs").getSheetByName("Lifetime");
  var type = ls.getRange(2,1,ls.getLastRow(),4).getValues();
  var users = type.map(function(item){
    return item[0];
  });
  if(users.indexOf(userId)==-1){
    return Logger.log("User not registered with 4 Byte Solutions\nContact: +9194610096522 for support")
  }
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
  var range = sheet.getRange("A2:A"); // Change "A2:A" to the range that contains your employee names
  var values = range.getValues();
  var names = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) {
      names.push(values[i][0]);
    }
  }
  var template = HtmlService.createTemplateFromFile('Index');
  template.names = names;
  template.date = new Date().toLocaleDateString();
  template.time = new Date().toLocaleTimeString();
  return template.evaluate().setTitle("Attendance Form");
}

function processForm(form) {
  var name = form.name;
  var type = form.type;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
  if (name == "starter" || !type) {
    return "Error: Please select a name and choose Check-In or Check-Out.";
  }

  var lat = form.latitude;
  var lng = form.longitude;

  if (lat == "" || lng == "") {
    return "Error: Please Turn ON your Location";
  }

  var timestamp = new Date();
  var address = Maps.newGeocoder().reverseGeocode(lat, lng).results[0].formatted_address;

  var sheet = ss.getSheetByName('Attendance');
  var values = sheet.getRange(2, 1, sheet.getLastRow(), 12).getValues();
  var names = values.map(function(item) {
    return item[0];
  });
  var ms = ss.getSheetByName("Master");
  var mv = ms.getRange(2,1,ms.getLastRow()-1,ms.getLastColumn()).getValues();
  var masterNames = mv.map(function(x){return x[0]});
  var condition = mv[masterNames.indexOf(name)][5];
  var index = names.lastIndexOf(name);
  var folder = DriveApp.getFolderById(Notifications.getIdFromUrl(template["folder"]));
  if (type == "Check-In") {
    if (index == -1 || values[index][6] != "") {
      var blob = Utilities.newBlob(Utilities.base64Decode(form.imageData.split(",")[1]), "image/jpeg", "image.jpg");
      var file = folder.createFile(blob).setName(name+"_"+formatDate(timestamp)+"_In");
      sheet.appendRow([name, timestamp, lat, lng, address, file.getUrl()]);
      if(template["enable_whatsapp"]==true && condition == "TRUE"){
        Notifications.sendWhatsAppGroup(template["WA_User_Id"],template["WA_Password"],template["wa_to"],Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy hh:mm:ss")+"\n"+"Check-In"+"\n"+name+"\n"+address,file.getUrl())
      }
      return "Check In successful";
    } else {
      return "Error: Please Check-Out First";
    }
  } else if (type == "Check-Out") {
    if (index == -1 || values[index][6] != "") {
      return "Error: Please Check In first";
    } else {
      var blob = Utilities.newBlob(Utilities.base64Decode(form.imageData.split(",")[1]), "image/jpeg", "image.jpg");
      var file = folder.createFile(blob).setName(name+"_"+formatDate(timestamp)+"_Out");
      sheet.getRange(index + 2, 7, 1, 6).setValues([[name, timestamp, lat, lng, address, file.getUrl()]]);
      if(template["enable_whatsapp"]==true && condition == "TRUE"){
        Notifications.sendWhatsAppGroup(template["WA_User_Id"],template["WA_Password"],template["wa_to"],Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy hh:mm:ss")+"\n"+"Check-Out"+"\n"+name+"\n"+address,file.getUrl())
      }
      return "Check Out successful";
    }
  }
}

function formatDate(date){
  return (Utilities.formatDate(date, "GMT+5:30", "yyyy-MM-dd"))
}

function formatDate2(date){
  return (Utilities.formatDate(date, "GMT+5:30", "dd-MM-yyyy"))
}

function sendReminderCheckIn() {
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    if(template["enable_whatsapp"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check in message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==false ){
          Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"");
        }
      }    
    }
  }
}

function sendReminderCheckOut() {
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    if(template["enable_whatsapp"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check out message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==true && data[i][5]==false ){
          Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"");
        }
      }    
    }
  }
}

function sendAttendanceCard(){
  getTimes();
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    var sheet = ss.getSheetByName("Day Wise");
    var gid = sheet.getSheetId().toString();
    var date = formatDate2(new Date());
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/pdf?id=' + ss.getId() + '&esid=579ed6f3665425f9&a=false&pc=%5Bnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C0%2C%5B%5B%22'+gid+'%22%5D%5D%2C10000000%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C45663.43991483796%2Cnull%2Cnull%2C%5B0%2Cnull%2C0%2C0%2C0%2C0%2C0%2C0%2C1%2C1%2C2%2C1%2Cnull%2Cnull%2C2%2C1%5D%2C%5B%22A4%22%2C1%2C1%2C1%2C%5B0.75%2C0.75%2C0.25%2C0.25%5D%5D%2Cnull%2C0%5D&gf=%5B%5D&lds=%5B%5D';
    var response = UrlFetchApp.fetch(url, {
      headers: {
        'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
      }
    });
    Logger.log(response.getResponseCode());
    if (response.getResponseCode() == 200) {
      var pdfblob = response.getBlob().setName("Attendance - "+date+ ".pdf");
      var file = DriveApp.getFolderById(Notifications.getIdFromUrl(template.report_folder)).createFile(pdfblob);
      /*if(template["enable_whatsapp"] == true){
        var resp = Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],"7597497622",template["message"].replace('{Customer Name}',name),file.getUrl());
        Logger.log(resp);
      }*/
      Logger.log(file);
      Logger.log(file.getId())
      Utilities.sleep(2000)
      if(template["enable_whatsapp"] == true){
        var resp = Notifications.sendWhatsAppGroup(template["WA_User_Id"],
        template["WA_Password"],
        template["report_to"],
        template["report_message"],
        anyFileToPng(file.getId(),template.report_folder));
        Logger.log(resp);
      }
    }
    else {
      showAlert("Failed: " + response.getResponseCode())
      sheet.getRange(i+2,6).setValue("Failed").setBackground("red");
      return;
    }
  }
}

function anyFileToPng(fileId,folder) {
  var thumbnailURL = DriveApp.getFileById(fileId).getThumbnail().copyBlob()
  var fileName = DriveApp.getFileById(fileId).getName();
  const pngBlob = thumbnailURL;
  const destinationFolder = DriveApp.getFolderById(Notifications.getIdFromUrl(folder))
  var file = destinationFolder.createFile(pngBlob).setName(fileName+'.png');
  Logger.log(file.getUrl())
  return (file.getUrl())
}