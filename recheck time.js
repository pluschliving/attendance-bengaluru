function getTimes(){
  getCheckInTime();
  getCheckOutTime();
}

function getCheckOutTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet()
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  for(i=1;i<data.length;i++){
    if(data[i][7] == "" && data[i][11]!=""){
      var result = getFileCreationDateFromUrl(data[i][11]);
      sheet.getRange(i+1,8).setValue(result.createdDate);
    }
  }
}

function getCheckInTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet()
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  for(i=1;i<data.length;i++){
    if(data[i][1] == "" && data[i][5]!=""){
      var result = getFileCreationDateFromUrl(data[i][5]);
      sheet.getRange(i+1,2).setValue(result.createdDate);
    }
  }
}


/**
 * Get file creation date and time from Google Drive file URL
 * Works with various Google Drive URL formats
 */

// Method 1: Extract file ID from URL and get creation date
function getFileCreationDateFromUrl(fileUrl) {
  try {
    // Extract file ID from various Google Drive URL formats
    const fileId = Notifications.getIdFromUrl(fileUrl);
    
    if (!fileId) {
      throw new Error('Could not extract file ID from URL');
    }
    
    // Get file information using Drive API
    const file = DriveApp.getFileById(fileId);
    
    const fileInfo = {
      id: fileId,
      name: file.getName(),
      url: fileUrl,
      createdDate: file.getDateCreated(),
      lastModified: file.getLastUpdated(),
      owner: file.getOwner().getEmail(),
      size: file.getSize(),
      mimeType: file.getBlob().getContentType()
    };
    
    console.log(`Name: ${fileInfo.name}`);
    
    return fileInfo;
    
  } catch (error) {
    console.error('Error getting file information:', error.message);
    return null;
  }
}

function archiveOlderData() {
  // Access the spreadsheet and sheets
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendanceSheet = ss.getSheetByName("Attendance");
  var archiveSheet = ss.getSheetByName("Archive");
  
  // Get all data from Attendance sheet
  var attendanceData = attendanceSheet.getDataRange().getValues();
  var headers = attendanceData[0];
  
  // Calculate date cutoff (yesterday's start)
  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0); // Start of yesterday
  
  Logger.log("Archive cutoff date: " + yesterday + " (anything before this date will be archived)");
  
  // Find the last row index that needs to be archived
  var lastArchiveRowIndex = -1;
  
  // Check each row (skip header row) to find last row with old data
  for (var i = 1; i < attendanceData.length; i++) {
    var row = attendanceData[i];
    var dateValue = row[1]; // Column B (index 1)
    
    // Check if it's a valid date and is BEFORE yesterday
    if (dateValue instanceof Date && !isNaN(dateValue) && dateValue < yesterday) {
      lastArchiveRowIndex = i;
    }
  }
  
  // If we found rows to archive
  if (lastArchiveRowIndex >= 1) {
    var numRowsToArchive = lastArchiveRowIndex; // Number of rows from row 2 to lastArchiveRowIndex
    
    // Get the range of data to archive (from row 2 to lastArchiveRowIndex + 1)
    var rangeToArchive = attendanceSheet.getRange(2, 1, numRowsToArchive, headers.length);
    var dataToArchive = rangeToArchive.getValues();
    
    // Append data to Archive sheet
    if (dataToArchive.length > 0) {
      archiveSheet.getRange(archiveSheet.getLastRow() + 1, 1, dataToArchive.length, headers.length)
                 .setValues(dataToArchive);
      
      // Delete the archived rows from Attendance sheet (delete the entire range at once)
      attendanceSheet.deleteRows(2, numRowsToArchive);
      
      Logger.log("Archived " + numRowsToArchive + " rows (from row 2 to row " + (lastArchiveRowIndex + 1) + ") older than yesterday.");
    }
  } else {
    Logger.log("No data older than yesterday found to archive.");
  }
}