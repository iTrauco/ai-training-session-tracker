/**
 * Tracker.gs
 * Child workbooks register back to master on first open
 */

var MASTER_SHEET_ID = "11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM";

function registerWorkbook() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const thisSheetId = ss.getId();
  
  // If this IS the master, do nothing
  if (thisSheetId === MASTER_SHEET_ID) {
    return;
  }
  
  // This is a child - register back to master
  try {
    const masterSS = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const registry = masterSS.getSheetByName("Registry");
    
    if (!registry) return;
    
    const scriptId = ScriptApp.getScriptId();
    const scriptUrl = "https://script.google.com/home/projects/" + scriptId + "/edit";
    const lastOpened = new Date().toISOString();
    
    // Find row with this sheet ID and update script ID
    const data = registry.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === thisSheetId) {
        // Update Script ID (col 4), Script URL (col 5), Last Opened (col 6)
        registry.getRange(i + 1, 4).setValue(scriptId);
        registry.getRange(i + 1, 5).setValue(scriptUrl);
        registry.getRange(i + 1, 6).setValue(lastOpened);
        return;
      }
    }
    
    // Not found - add new row
    registry.appendRow([
      thisSheetId,
      ss.getName(),
      ss.getUrl(),
      scriptId,
      scriptUrl,
      lastOpened,
      Session.getActiveUser().getEmail()
    ]);
    
  } catch(e) {
    console.log("Register error: " + e.message);
  }
}
