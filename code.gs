function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Attendance')
    .addItem('Open Attendance System', 'openSidebar')
    .addToUi();
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("Attendance System");
}

function openSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Attendance System');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getStudents(center) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Students");
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues(); // [Level, Name, Center]

  return data
    .filter(function(row) { return row[2] === center; })
    .map(function(row) {
      return { level: row[0], name: row[1] };
    });
}

function saveAttendance(month, year, date, present, center) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "ATT_" + center + "_" + year + "_" + month; 
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(["Name", "Level"]); // header
  }

  // Date Column Header
  var lastCol = sheet.getLastColumn();
  var dateString = date + "/" + month + "/" + year;

  var dateCol = 0;
  for (var c = 3; c <= lastCol; c++) {
    if (sheet.getRange(1, c).getValue() == dateString) {
      dateCol = c;
      break;
    }
  }
  if (dateCol === 0) {
    dateCol = lastCol + 1;
    sheet.getRange(1, dateCol).setValue(dateString);
  }

  // Students from Students sheet filtered by center
  var studentSheet = ss.getSheetByName("Students");
  var studentsData = studentSheet.getRange(2, 1, studentSheet.getLastRow()-1, 3).getValues();
  var students = studentsData.filter(function(row){ return row[2] === center; });

  for (var i = 0; i < students.length; i++) {
    var level = students[i][0];
    var name = students[i][1];
    var row = i + 2;

    if (sheet.getLastRow() < row) {
      sheet.appendRow([name, level]);
    } else {
      sheet.getRange(row, 1).setValue(name);
      sheet.getRange(row, 2).setValue(level);
    }

    // Attendance Mark
    var status = present.includes(name) ? "Present" : "Absent";
    sheet.getRange(row, dateCol).setValue(status);
  }

  return "Attendance saved successfully for " + dateString + " at " + center;
}
