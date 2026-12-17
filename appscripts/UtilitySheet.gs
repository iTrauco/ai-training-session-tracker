/**
 * UtilitySheet.gs
 * Hidden utility sheet for syncing all tracker data.
 */

const UTILITY_SHEET_NAME = "🔒 Utility (Hidden)";

function setupUtilitySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  if (!utilitySheet) {
    utilitySheet = ss.insertSheet(UTILITY_SHEET_NAME);
  } else {
    utilitySheet.clear();
  }
  
  utilitySheet.hideSheet();
  utilitySheet.getRange("A1").setValue("🔒 UTILITY SHEET - SYNC TRACKER");
  utilitySheet.getRange("A2").setValue("Last Updated");
  utilitySheet.getRange("B2").setValue(new Date()).setNumberFormat("yyyy-MM-dd HH:mm:ss");
  
  utilitySheet.getRange("A5").setValue("SESSION SYNC");
  utilitySheet.getRange("A6:D6").setValues([["Session ID", "Status", "Timestamp", "Notes"]]);
  utilitySheet.getRange("A6:D6").setFontWeight("bold").setBackground("#f0f0f0");
  
  utilitySheet.getRange("F5").setValue("SETTINGS SNAPSHOT");
  utilitySheet.getRange("F6:H6").setValues([["Setting", "Value", "Last Updated"]]);
  utilitySheet.getRange("F6:H6").setFontWeight("bold").setBackground("#f0f0f0");
  
  captureSettingsSnapshot(utilitySheet);
  
  utilitySheet.getRange("J5").setValue("FORM URLS");
  utilitySheet.getRange("J6:K6").setValues([["Form Type", "URL"]]);
  utilitySheet.getRange("J6:K6").setFontWeight("bold").setBackground("#f0f0f0");
  syncFormUrls(utilitySheet);
  
  utilitySheet.getRange("A20").setValue("SYNC LOG");
  utilitySheet.getRange("A21:C21").setValues([["Timestamp", "Action", "Details"]]);
  utilitySheet.getRange("A21:C21").setFontWeight("bold").setBackground("#f0f0f0");
  
  logSyncEvent(utilitySheet, "INIT", "Utility sheet created");
  utilitySheet.setColumnWidth(1, 150);
  utilitySheet.setColumnWidth(2, 150);
  utilitySheet.setColumnWidth(3, 180);
  utilitySheet.setColumnWidth(4, 150);
  utilitySheet.setColumnWidth(6, 150);
  utilitySheet.setColumnWidth(7, 250);
  utilitySheet.setColumnWidth(8, 180);
  utilitySheet.setColumnWidth(10, 150);
  utilitySheet.setColumnWidth(11, 400);
  
  SpreadsheetApp.getUi().alert("Utility sheet created and hidden!");
}

function captureSettingsSnapshot(utilitySheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName("Settings");
  if (!settingsSheet) return;
  
  const data = settingsSheet.getDataRange().getValues();
  let row = 7;
  
  for (let i = 1; i < data.length; i++) {
    const setting = data[i][0];
    const value = data[i][1];
    if (setting && !setting.includes("Description")) {
      utilitySheet.getRange(row, 6).setValue(setting);
      utilitySheet.getRange(row, 7).setValue(value);
      utilitySheet.getRange(row, 8).setValue(new Date()).setNumberFormat("yyyy-MM-dd HH:mm:ss");
      row++;
    }
  }
}

function syncFormUrls(utilitySheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tocSheet = ss.getSheetByName("TOC");
  if (!tocSheet) return;
  
  const data = tocSheet.getDataRange().getValues();
  let row = 7;
  
  for (let i = 1; i < data.length; i++) {
    const title = data[i][0];
    const url = data[i][1];
    if (title && url && (title.toString().toLowerCase().includes("report") || title.toString().toLowerCase().includes("bad qa"))) {
      utilitySheet.getRange(row, 10).setValue(title);
      const cell = tocSheet.getRange(i + 1, 2);
      const formula = cell.getFormula();
      let extractedUrl = url;
      if (formula && formula.includes("HYPERLINK")) {
        const match = formula.match(/HYPERLINK\("([^"]+)"/);
        if (match) extractedUrl = match[1];
      }
      utilitySheet.getRange(row, 11).setValue(extractedUrl);
      row++;
    }
  }
}

function logSyncEvent(utilitySheet, action, details) {
  const lastRow = utilitySheet.getLastRow() + 1;
  utilitySheet.getRange(lastRow, 1).setValue(new Date()).setNumberFormat("yyyy-MM-dd HH:mm:ss");
  utilitySheet.getRange(lastRow, 2).setValue(action);
  utilitySheet.getRange(lastRow, 3).setValue(details);
}

function updateLastSyncTime() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  if (utilitySheet) {
    utilitySheet.getRange("B2").setValue(new Date()).setNumberFormat("yyyy-MM-dd HH:mm:ss");
  }
}

function logSessionToUtility(sessionId, status, notes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  if (!utilitySheet) return;
  
  const lastRow = utilitySheet.getRange("A:A").getValues().length;
  const dataRow = Math.max(7, lastRow + 1);
  utilitySheet.getRange(dataRow, 1).setValue(sessionId);
  utilitySheet.getRange(dataRow, 2).setValue(status);
  utilitySheet.getRange(dataRow, 3).setValue(new Date()).setNumberFormat("yyyy-MM-dd HH:mm:ss");
  utilitySheet.getRange(dataRow, 4).setValue(notes);
  
  logSyncEvent(utilitySheet, "SESSION_LOGGED", sessionId + " - " + status);
  updateLastSyncTime();
}

function syncSettingsFromUtility() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  const settingsSheet = ss.getSheetByName("Settings");
  if (!utilitySheet || !settingsSheet) return;
  
  const utilityData = utilitySheet.getRange("F7:H50").getValues();
  const settingsData = settingsSheet.getDataRange().getValues();
  
  for (let i = 0; i < utilityData.length; i++) {
    const setting = utilityData[i][0];
    const value = utilityData[i][1];
    if (!setting) break;
    for (let j = 1; j < settingsData.length; j++) {
      if (settingsData[j][0] === setting) {
        settingsSheet.getRange(j + 1, 2).setValue(value);
        break;
      }
    }
  }
  
  logSyncEvent(utilitySheet, "SETTINGS_SYNCED", "Settings updated from utility sheet");
  updateLastSyncTime();
}

function viewUtilitySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  if (!utilitySheet) {
    SpreadsheetApp.getUi().alert("Utility sheet not found!");
    return;
  }
  utilitySheet.showSheet();
  ss.setActiveSheet(utilitySheet);
  SpreadsheetApp.getUi().alert("Utility sheet unhidden. Hide it manually when done.");
}

function hideUtilitySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const utilitySheet = ss.getSheetByName(UTILITY_SHEET_NAME);
  if (utilitySheet) {
    utilitySheet.hideSheet();
    SpreadsheetApp.getUi().alert("Utility sheet hidden.");
  }
}
