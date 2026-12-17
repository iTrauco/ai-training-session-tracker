/**
 * ProjectSetup.gs
 * Creates a new project tracker workbook from Config settings.
 * Registers new workbook to master Registry.
 */

var MASTER_SHEET_ID = "11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM";

function setupProjectTracker() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName("Config");
  
  if (!configSheet) {
    ui.alert("Config sheet not found!");
    return;
  }
  
  const config = getConfigValues(configSheet);
  
  if (!config["Project Name"]) {
    ui.alert("Project Name is required!");
    return;
  }
  
  const projectName = config["Project Name"];
  const now = new Date();
  const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd_HH-mm-ss");
  let workbookName = projectName + " " + timestamp;
  
  const folder = getOrCreateProjectFolder(projectName);
  
  // Archive existing trackers and update their status
  archiveExistingTrackers(folder, projectName, ss);
  
  const newSS = ss.copy(workbookName);
  const newFile = DriveApp.getFileById(newSS.getId());
  newFile.moveTo(folder);
  
  const newUrl = newSS.getUrl();
  const newSheetId = newSS.getId();
  
  // Setup sheets
  let sessSheet = newSS.getSheetByName("Sessions");
  if (!sessSheet) {
    sessSheet = newSS.insertSheet("Sessions");
    sessSheet.getRange(1, 1, 1, 24).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments", "AV Processed", "AV Output Path"
    ]]);
    sessSheet.setFrozenRows(1);
  }
  sessSheet.getRange("H:H").setNumberFormat("yyyy-MM-dd HH:mm:ss");
  sessSheet.getRange("I:I").setNumberFormat("yyyy-MM-dd HH:mm:ss");
  
  let archSheet = newSS.getSheetByName("Archive");
  if (!archSheet) {
    archSheet = newSS.insertSheet("Archive");
    archSheet.getRange(1, 1, 1, 3).setValues([["Category", "Topic", "Question"]]);
    archSheet.setFrozenRows(1);
  }
  
  let dupSheet = newSS.getSheetByName("Duplicate Sessions");
  if (!dupSheet) {
    dupSheet = newSS.insertSheet("Duplicate Sessions");
    dupSheet.getRange(1, 1, 1, 22).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments"
    ]]);
    dupSheet.setFrozenRows(1);
  }
  
  setupSettingsSheet(newSS, config);
  setupDashboardSheet(newSS, config);
  setupTOCFromConfig(newSS);
  
  // DELETE Registry from child
  const newRegistry = newSS.getSheetByName("Registry");
  if (newRegistry) {
    newSS.deleteSheet(newRegistry);
  }
  
  // DELETE Deleted sheet from child
  const newDeleted = newSS.getSheetByName("Deleted");
  if (newDeleted) {
    newSS.deleteSheet(newDeleted);
  }
  
  // Hide utility sheets
  const aboutSheet = newSS.getSheetByName("About");
  const configSheetCopy = newSS.getSheetByName("Config");
  if (aboutSheet) aboutSheet.hideSheet();
  if (configSheetCopy) configSheetCopy.hideSheet();
  if (archSheet) archSheet.hideSheet();
  if (dupSheet) dupSheet.hideSheet();
  
  // Reorder sheets
  const tocSheet = newSS.getSheetByName("TOC");
  const dashSheet = newSS.getSheetByName("Dashboard");
  const dataSheet = newSS.getSheetByName("Data");
  
  if (tocSheet) { newSS.setActiveSheet(tocSheet); newSS.moveActiveSheet(1); }
  if (dashSheet) { newSS.setActiveSheet(dashSheet); newSS.moveActiveSheet(2); }
  if (sessSheet) { newSS.setActiveSheet(sessSheet); newSS.moveActiveSheet(3); }
  if (dataSheet) dataSheet.hideSheet();
  
  // Create installable triggers
  ScriptApp.newTrigger('registerWorkbook')
    .forSpreadsheet(newSS)
    .onOpen()
    .create();
  
  ScriptApp.newTrigger('openTimer')
    .forSpreadsheet(newSS)
    .onOpen()
    .create();
  
  // Register to master with status "Active"
  registerNewWorkbook(newSS, config["Project Name"]);
  
  ui.alert(
    "Project Tracker Created",
    "Name: " + workbookName + "\nSheet ID: " + newSheetId + "\nStatus: Active\n\nOpening new workbook...",
    ui.ButtonSet.OK
  );
  
  openUrl(newUrl);
}

function registerNewWorkbook(newSS, projectName) {
  const masterSS = SpreadsheetApp.getActiveSpreadsheet();
  const registry = masterSS.getSheetByName("Registry");
  
  if (!registry) return;
  
  const newSheetId = newSS.getId();
  const newSheetName = newSS.getName();
  const newSheetUrl = newSS.getUrl();
  const createdAt = new Date().toISOString();
  const owner = Session.getActiveUser().getEmail();
  
  if (registry.getLastRow() === 0) {
    registry.appendRow(["Sheet ID", "Sheet Name", "Sheet URL", "Script ID", "Script URL", "Last Opened", "Owner", "Project Name", "Status"]);
    registry.setFrozenRows(1);
  }
  
  registry.appendRow([newSheetId, newSheetName, newSheetUrl, "PENDING", "PENDING", createdAt, owner, projectName || "", "Active", "Child"]);
}

function getOrCreateProjectFolder(projectName) {
  const folders = DriveApp.getFoldersByName(projectName);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(projectName);
}

function archiveExistingTrackers(folder, projectName, masterSS) {
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  if (!files.hasNext()) return;
  
  let archiveFolder;
  const subfolders = folder.getFoldersByName("Archives");
  if (subfolders.hasNext()) {
    archiveFolder = subfolders.next();
  } else {
    archiveFolder = folder.createFolder("Archives");
  }
  
  const registry = masterSS.getSheetByName("Registry");
  
  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    
    if (fileName.startsWith(projectName) && !fileName.includes("[Archived]")) {
      // Rename with [Archived] suffix
      const newName = fileName + " [Archived]";
      file.setName(newName);
      
      // Move to Archives folder
      file.moveTo(archiveFolder);
      
      // Update status in Registry
      if (registry) {
        const fileId = file.getId();
        const data = registry.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (data[i][0] === fileId) {
            registry.getRange(i + 1, 2).setValue(newName); // Update name
            registry.getRange(i + 1, 9).setValue("Archived"); // Update status
            break;
          }
        }
      }
    }
  }
}

function getConfigValues(sheet) {
  const data = sheet.getDataRange().getValues();
  const config = {};
  for (let i = 0; i < data.length; i++) {
    const key = data[i][0];
    const value = data[i][2];
    if (key && !key.includes("SETTINGS") && !key.includes("GOALS") && !key.includes("LINKS")) {
      config[key] = value;
    }
  }
  return config;
}

function setupSettingsSheet(ss, config) {
  let sheet = ss.getSheetByName("Settings");
  if (!sheet) { sheet = ss.insertSheet("Settings"); } else { sheet.clear(); }
  
  const settings = [
    ["Setting", "Value", "Description"],
    ["Project Name", config["Project Name"] || "", "Project name"],
    ["Rate Per Session", config["Rate Per Session"] || "", "Dollar amount per session"],
    ["Ramble Limit", config["Ramble Limit (sec)"] || "25", "Seconds before ramble warning"],
    ["Target Duration", config["Target Duration (sec)"] || "240", "Target session duration in seconds"],
    ["Min Duration", config["Min Duration (sec)"] || "120", "Minimum duration to qualify for payout"],
    ["Report Form URL", config["Report Form URL"] || "", "Issue report form URL"],
    ["Bad QA Form URL", config["Bad QA Form URL"] || "", "Bad QA feedback form URL"],
    ["Timezone", Session.getScriptTimeZone(), "Timezone for timestamps"]
  ];
  
  sheet.getRange(1, 1, settings.length, 3).setValues(settings);
  sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0e0e0");
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 350);
  sheet.setColumnWidth(3, 250);
}

function setupDashboardSheet(ss, config) {
  let sheet = ss.getSheetByName("Dashboard");
  if (!sheet) { sheet = ss.insertSheet("Dashboard"); } else { sheet.clear(); }
  
  const today = new Date();
  const rate = config["Rate Per Session"] || 3.67;
  
  sheet.getRange("A1").setValue("DAILY DASHBOARD").setFontSize(16).setFontWeight("bold");
  sheet.getRange("A3").setValue("Date:");
  sheet.getRange("B3").setValue(today).setNumberFormat("yyyy-MM-dd");
  sheet.getRange("D3").setValue("Rate per Session:");
  sheet.getRange("E3").setValue(rate).setNumberFormat("$#,##0.00");
  sheet.getRange("G3").setValue("Min Duration (sec):");
  sheet.getRange("H3").setValue(config["Min Duration (sec)"] || 120);
  
  sheet.getRange("A5").setValue("DAILY SUMMARY").setFontWeight("bold");
  sheet.getRange("A6").setValue("Total Sessions");
  sheet.getRange("A7").setValue("Client Sessions");
  sheet.getRange("A8").setValue("Expert Sessions");
  sheet.getRange("D6").setValue("Qualifying Sessions");
  sheet.getRange("D7").setValue("Est. Payout");
  
  sheet.getRange("B6").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*1)');
  sheet.getRange("B7").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*(Sessions!B2:B1000="Client")*1)');
  sheet.getRange("B8").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*(Sessions!B2:B1000="Expert")*1)');
  sheet.getRange("E6").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*((Sessions!I2:I1000-Sessions!H2:H1000)*86400>=H3)*1)');
  sheet.getRange("E7").setFormula('=E6*E3');
  sheet.getRange("E7").setNumberFormat("$#,##0.00");
  
  sheet.getRange("A10").setValue("HOURLY BREAKDOWN").setFontWeight("bold");
  sheet.getRange("A11:F11").setValues([["Hour", "Total", "Client", "Expert", "Qualifying", "Est. Payout"]]);
  sheet.getRange("A11:F11").setFontWeight("bold").setBackground("#e0e0e0");
  
  for (let row = 12; row <= 35; row++) {
    const hour = row - 12;
    sheet.getRange("A" + row).setValue(hour + ":00");
    sheet.getRange("B" + row).setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*1)');
    sheet.getRange("C" + row).setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*(Sessions!B2:B1000="Client")*1)');
    sheet.getRange("D" + row).setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*(Sessions!B2:B1000="Expert")*1)');
    sheet.getRange("E" + row).setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*((Sessions!I2:I1000-Sessions!H2:H1000)*86400>=$H$3)*1)');
    sheet.getRange("F" + row).setFormula('=E' + row + '*$E$3');
    sheet.getRange("F" + row).setNumberFormat("$#,##0.00");
  }
  
  sheet.getRange("A37").setValue("TOTALS").setFontWeight("bold");
  sheet.getRange("B37").setFormula('=SUM(B12:B35)');
  sheet.getRange("C37").setFormula('=SUM(C12:C35)');
  sheet.getRange("D37").setFormula('=SUM(D12:D35)');
  sheet.getRange("E37").setFormula('=SUM(E12:E35)');
  sheet.getRange("F37").setFormula('=SUM(F12:F35)').setNumberFormat("$#,##0.00");
  sheet.getRange("A37:F37").setBackground("#e0e0e0");
  
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidths(2, 5, 100);
}

function openUrl(url) {
  const html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(1).setHeight(1);
  SpreadsheetApp.getUi().showModalDialog(html, 'Opening...');
}
