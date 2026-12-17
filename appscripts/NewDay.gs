/**
 * NewDay.gs
 * Create new daily spreadsheet from MASTER template.
 */

function startNewDay() {
  const ui = SpreadsheetApp.getUi();
  const masterSS = SpreadsheetApp.getActiveSpreadsheet();
  
  const projectName = getProjectName();
  if (!projectName || projectName === "Untitled Project") {
    ui.alert('Please set Project Name in Settings sheet first.');
    return;
  }
  
  const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const newName = projectName + " " + dateStr;
  
  // Archive current sessions to All Sessions before copying
  const archivedCount = archiveSessionsToHistory(masterSS);
  
  // Create copy of MASTER
  const newSS = masterSS.copy(newName);
  const newUrl = newSS.getUrl();
  
  // Clear Sessions in new copy (keep headers)
  const newSessionsSheet = newSS.getSheetByName("Sessions");
  if (newSessionsSheet && newSessionsSheet.getLastRow() > 1) {
    newSessionsSheet.deleteRows(2, newSessionsSheet.getLastRow() - 1);
  }
  
  // Clear Duplicate Sessions in new copy
  const newDupSheet = newSS.getSheetByName("Duplicate Sessions");
  if (newDupSheet && newDupSheet.getLastRow() > 1) {
    newDupSheet.deleteRows(2, newDupSheet.getLastRow() - 1);
  }
  
  // Update Dashboard date in new copy
  const newDashboard = newSS.getSheetByName("Dashboard");
  if (newDashboard) {
    newDashboard.getRange("B3").setValue(dateStr);
  }
  
  // Add to TOC in MASTER
  addToTOC(newName, newUrl, "Daily tracker");
  
  ui.alert(
    'New Day Created',
    'Name: ' + newName + '\nSessions archived to MASTER: ' + archivedCount + '\n\nOpening new spreadsheet...',
    ui.ButtonSet.OK
  );
  
  // Open new spreadsheet
  openUrl(newUrl);
}

function archiveSessionsToHistory(ss) {
  const sessionsSheet = ss.getSheetByName("Sessions");
  if (!sessionsSheet || sessionsSheet.getLastRow() < 2) {
    return 0;
  }
  
  let allSessionsSheet = ss.getSheetByName("All Sessions");
  if (!allSessionsSheet) {
    allSessionsSheet = ss.insertSheet("All Sessions");
    const headers = sessionsSheet.getRange(1, 1, 1, sessionsSheet.getLastColumn()).getValues();
    allSessionsSheet.getRange(1, 1, 1, headers[0].length).setValues(headers);
    allSessionsSheet.setFrozenRows(1);
    allSessionsSheet.getRange(1, 1, 1, headers[0].length).setFontWeight("bold").setBackground("#e0e0e0");
  }
  
  const dataRows = sessionsSheet.getLastRow() - 1;
  if (dataRows < 1) {
    return 0;
  }
  
  const data = sessionsSheet.getRange(2, 1, dataRows, sessionsSheet.getLastColumn()).getValues();
  const destRow = allSessionsSheet.getLastRow() + 1;
  allSessionsSheet.getRange(destRow, 1, data.length, data[0].length).setValues(data);
  
  return data.length;
}

function openUrl(url) {
  const html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(1)
    .setHeight(1);
  SpreadsheetApp.getUi().showModalDialog(html, 'Opening...');
}
