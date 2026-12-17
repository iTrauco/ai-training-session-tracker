/**
 * TOC.gs
 * Table of Contents sheet setup.
 */
function setupTOC() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let tocSheet = ss.getSheetByName("TOC");
  if (!tocSheet) {
    tocSheet = ss.insertSheet("TOC", 0);
  } else {
    tocSheet.clear();
  }
  
  const headers = [["Title", "URL", "Notes / Comments"]];
  tocSheet.getRange(1, 1, 1, 3).setValues(headers);
  tocSheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0e0e0");
  
  const data = [
    ["Total Calls", "https://example.com/calls", ""],
    ["Team Chat", "https://example.com/chat", ""],
    ["Demo Project", "https://example.com/tasks", ""],
    ["Training Portal", "https://example.com/training", ""],
    ["Report Video Call Form", "https://example.com/report-form", "Report session issues"],
    ["Bad QA Feedback Form", "https://example.com/feedback-form", "Report bad QA feedback"]
  ];
  
  tocSheet.getRange(2, 1, data.length, 3).setValues(data);
  
  for (let i = 0; i < data.length; i++) {
    const url = data[i][1];
    if (url) {
      tocSheet.getRange(i + 2, 2).setFormula('=HYPERLINK("' + url + '", "' + url + '")');
    }
  }
  
  tocSheet.setColumnWidth(1, 180);
  tocSheet.setColumnWidth(2, 500);
  tocSheet.setColumnWidth(3, 200);
  tocSheet.setFrozenRows(1);
  
  SpreadsheetApp.getUi().alert("TOC sheet created!");
}

function addToTOC(title, url, notes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let tocSheet = ss.getSheetByName("TOC");
  
  if (!tocSheet) {
    setupTOC();
    tocSheet = ss.getSheetByName("TOC");
  }
  
  const lastRow = tocSheet.getLastRow() + 1;
  tocSheet.getRange(lastRow, 1).setValue(title);
  tocSheet.getRange(lastRow, 2).setFormula('=HYPERLINK("' + url + '", "' + url + '")');
  tocSheet.getRange(lastRow, 3).setValue(notes || "");
}
