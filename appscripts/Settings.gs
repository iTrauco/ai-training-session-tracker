/**
 * Settings.gs
 * Project settings management.
 */

function setupSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let settingsSheet = ss.getSheetByName("Settings");
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet("Settings");
  } else {
    settingsSheet.clear();
  }
  
  const settings = [
    ["Setting", "Value", "Description"],
    ["Project Name", "", "Prefix for daily spreadsheet name"],
    ["Master Name", "MASTER", "Name suffix for this template spreadsheet"],
    ["Rate Per Session", "", "Dollar amount per session"],
    ["Ramble Limit", "25", "Seconds before ramble warning"],
    ["Target Duration", "240", "Target session duration in seconds"],
    ["Report Form URL", "", "Issue report form URL"],
    ["Bad QA Form URL", "", "Bad QA feedback form URL"],
    ["Timezone", Session.getScriptTimeZone(), "Timezone for timestamps"]
  ];
  
  settingsSheet.getRange(1, 1, settings.length, 3).setValues(settings);
  settingsSheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0e0e0");
  settingsSheet.setFrozenRows(1);
  settingsSheet.setColumnWidth(1, 150);
  settingsSheet.setColumnWidth(2, 350);
  settingsSheet.setColumnWidth(3, 250);
  
  // Rename spreadsheet to MASTER
  const projectName = ss.getRange("B2").getValue() || "Project";
  ss.rename(projectName + " MASTER");
  
  SpreadsheetApp.getUi().alert("Settings sheet created! Please fill in your values.\n\nSpreadsheet renamed to MASTER.");
}

function getSetting(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName("Settings");
  
  if (!settingsSheet) {
    return null;
  }
  
  const data = settingsSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === name) {
      return data[i][1];
    }
  }
  return null;
}

function getProjectName() {
  return getSetting("Project Name") || "Untitled Project";
}

function getReportFormUrl() {
  return getSetting("Report Form URL") || "";
}

function getRatePerSession() {
  const rate = getSetting("Rate Per Session");
  return rate ? parseFloat(rate) : 0;
}

function renameMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const projectName = getProjectName();
  if (projectName && projectName !== "Untitled Project") {
    ss.rename(projectName + " MASTER");
    SpreadsheetApp.getUi().alert("Renamed to: " + projectName + " MASTER");
  } else {
    SpreadsheetApp.getUi().alert("Set Project Name in Settings first.");
  }
}
