/**
 * RegistrySetup.gs
 * One-time setup for Registry and Deleted sheets
 */

function setupRegistrySheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Setup Registry sheet
  let registry = ss.getSheetByName("Registry");
  if (!registry) {
    registry = ss.insertSheet("Registry");
  }
  registry.clear();
  registry.getRange(1, 1, 1, 10).setValues([[
    "Sheet ID", "Sheet Name", "Sheet URL", "Script ID", "Script URL", "Last Opened", "Owner", "Project Name", "Status", "Type"
  ]]);
  registry.setFrozenRows(1);
  registry.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#e0e0e0");
  
  // Register master itself
  const masterId = ss.getId();
  const masterName = ss.getName();
  const masterUrl = ss.getUrl();
  const scriptId = ScriptApp.getScriptId();
  const scriptUrl = "https://script.google.com/home/projects/" + scriptId + "/edit";
  
  registry.appendRow([
    masterId, masterName, masterUrl, scriptId, scriptUrl, 
    new Date().toISOString(), Session.getActiveUser().getEmail(), 
    "DEV MASTER", "Active", "Master"
  ]);
  
  // Setup Deleted sheet
  let deleted = ss.getSheetByName("Deleted");
  if (!deleted) {
    deleted = ss.insertSheet("Deleted");
  }
  deleted.clear();
  deleted.getRange(1, 1, 1, 9).setValues([[
    "Sheet ID", "Sheet Name", "Sheet URL", "Script ID", "Script URL", "Deleted At", "Deleted By", "Project Name", "Type"
  ]]);
  deleted.setFrozenRows(1);
  deleted.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#e0e0e0");
  deleted.hideSheet();
  
  SpreadsheetApp.getUi().alert("Registry and Deleted sheets setup complete!\n\nMaster workbook registered.");
}
