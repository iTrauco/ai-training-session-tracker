/**
 * Cleanup.gs
 * Session cleanup and reset functions.
 */

function cleanDuplicateSessions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sessionsSheet = ss.getSheetByName("Sessions");
  
  if (!sessionsSheet) {
    SpreadsheetApp.getUi().alert("No Sessions sheet found!");
    return;
  }
  
  // Create or get Duplicates sheet
  let duplicatesSheet = ss.getSheetByName("Duplicate Sessions");
  if (!duplicatesSheet) {
    duplicatesSheet = ss.insertSheet("Duplicate Sessions");
    const headers = sessionsSheet.getRange(1, 1, 1, sessionsSheet.getLastColumn()).getValues();
    duplicatesSheet.getRange(1, 1, 1, headers[0].length).setValues(headers);
    duplicatesSheet.setFrozenRows(1);
  }
  
  const data = sessionsSheet.getDataRange().getValues();
  const rows = data.slice(1);
  
  // Group by Session ID (column A / index 0)
  const sessionMap = {};
  
  rows.forEach((row, index) => {
    const sessionId = row[0];
    if (!sessionId) return;
    
    if (!sessionMap[sessionId]) {
      sessionMap[sessionId] = [];
    }
    sessionMap[sessionId].push({ row: row, originalIndex: index + 2 });
  });
  
  const duplicatesToMove = [];
  const rowsToDelete = [];
  
  // Find duplicates (keep last entry, move others)
  for (const sessionId in sessionMap) {
    const entries = sessionMap[sessionId];
    if (entries.length > 1) {
      entries.sort((a, b) => a.originalIndex - b.originalIndex);
      
      for (let i = 0; i < entries.length - 1; i++) {
        duplicatesToMove.push(entries[i].row);
        rowsToDelete.push(entries[i].originalIndex);
      }
    }
  }
  
  if (duplicatesToMove.length === 0) {
    SpreadsheetApp.getUi().alert("No duplicates found!");
    return;
  }
  
  // Move duplicates to Duplicate Sessions sheet
  duplicatesToMove.forEach(row => {
    const lastRow = duplicatesSheet.getLastRow() + 1;
    duplicatesSheet.getRange(lastRow, 1, 1, row.length).setValues([row]);
  });
  
  // Delete from Sessions (reverse order to maintain row numbers)
  rowsToDelete.sort((a, b) => b - a);
  rowsToDelete.forEach(rowNum => {
    sessionsSheet.deleteRow(rowNum);
  });
  
  SpreadsheetApp.getUi().alert("Cleaned up " + duplicatesToMove.length + " duplicate(s). Moved to 'Duplicate Sessions' sheet.");
}

function resetSessionData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Main");
  
  sheet.getRange("G13").setValue("");
  sheet.getRange("H13").setValue("");
  sheet.getRange("I13").setValue("");
  sheet.getRange("L14").setValue("");
  sheet.getRange("M14").setValue("");
  sheet.getRange("L13").setValue(false);
  sheet.getRange("M13").setValue(false);
  sheet.getRange("N13").setValue(false);
  sheet.getRange("K13:K17").uncheck();
  
  return {};
}
function ensureSessionsDateFormat() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sessionsSheet = ss.getSheetByName("Sessions");
  if (!sessionsSheet) return;
  
  sessionsSheet.getRange("H:H").setNumberFormat("yyyy-MM-dd HH:mm:ss");
  sessionsSheet.getRange("I:I").setNumberFormat("yyyy-MM-dd HH:mm:ss");
}


function syncReportUrls() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tocSheet = ss.getSheetByName("TOC");
  const settingsSheet = ss.getSheetByName("Settings");
  
  if (!tocSheet || !settingsSheet) return;
  
  const tocData = tocSheet.getDataRange().getValues();
  const settingsData = settingsSheet.getDataRange().getValues();
  
  let reportFormUrl = "";
  let badQaFormUrl = "";
  
  // Find URLs in TOC
  for (let i = 0; i < tocData.length; i++) {
    const title = tocData[i][0].toString().toLowerCase();
    const url = tocData[i][1];
    
    if (title.includes("report form")) {
      reportFormUrl = url;
    }
    if (title.includes("bad qa")) {
      badQaFormUrl = url;
    }
  }
  
  // Update Settings
  for (let i = 0; i < settingsData.length; i++) {
    const setting = settingsData[i][0];
    
    if (setting === "Report Form URL" && reportFormUrl) {
      settingsSheet.getRange(i + 1, 2).setValue(reportFormUrl);
    }
    if (setting === "Bad QA Form URL" && badQaFormUrl) {
      settingsSheet.getRange(i + 1, 2).setValue(badQaFormUrl);
    }
  }
}

function deleteAllTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  const count = triggers.length;
  triggers.forEach(trigger => {
    ScriptApp.deleteTrigger(trigger);
  });
  SpreadsheetApp.getUi().alert('Deleted ' + count + ' triggers');
}