/**
 * ArchiveManager.gs
 * Manage archived workbooks - check status, delete, cleanup
 */

var MASTER_SHEET_ID = "11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM";

/**
 * Check all registry entries and mark if archived in Drive
 */
function checkArchivedStatus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  if (!registry) return;
  
  const data = registry.getDataRange().getValues();
  let updated = 0;
  
  for (let i = 1; i < data.length; i++) {
    const sheetId = data[i][0];
    if (!sheetId) continue;
    
    try {
      const file = DriveApp.getFileById(sheetId);
      const parents = file.getParents();
      let isArchived = false;
      
      while (parents.hasNext()) {
        const folder = parents.next();
        if (folder.getName() === "Archives") {
          isArchived = true;
          break;
        }
      }
      
      registry.getRange(i + 1, 9).setValue(isArchived);
      if (isArchived) updated++;
    } catch(e) {
      // File not found or no access - mark as archived
      registry.getRange(i + 1, 9).setValue(true);
      updated++;
    }
  }
  
  SpreadsheetApp.getUi().alert("Checked " + (data.length - 1) + " entries. " + updated + " marked as archived.");
}

/**
 * Show archived workbooks and prompt for deletion
 */
function showArchivedWorkbooks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  if (!registry) return;
  
  const data = registry.getDataRange().getValues();
  const archived = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][8] === true) {
      archived.push({
        row: i + 1,
        sheetId: data[i][0],
        sheetName: data[i][1],
        projectName: data[i][7]
      });
    }
  }
  
  if (archived.length === 0) {
    SpreadsheetApp.getUi().alert("No archived workbooks found.");
    return;
  }
  
  let msg = "Archived workbooks (" + archived.length + "):\n\n";
  archived.forEach((a, i) => {
    msg += (i + 1) + ". " + a.sheetName + " [" + a.projectName + "]\n";
  });
  msg += "\nDelete ALL archived workbooks?";
  
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert("Archived Workbooks", msg, ui.ButtonSet.YES_NO);
  
  if (response === ui.Button.YES) {
    deleteArchivedWorkbooks();
  }
}

/**
 * Delete all archived workbooks from Drive and move to Deleted sheet
 */
function deleteArchivedWorkbooks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  const deleted = ss.getSheetByName("Deleted");
  
  if (!registry || !deleted) {
    SpreadsheetApp.getUi().alert("Registry or Deleted sheet not found!");
    return;
  }
  
  const data = registry.getDataRange().getValues();
  const rowsToDelete = [];
  let deletedCount = 0;
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][8] === true) {
      const sheetId = data[i][0];
      const sheetName = data[i][1];
      const sheetUrl = data[i][2];
      const scriptId = data[i][3];
      const scriptUrl = data[i][4];
      const projectName = data[i][7];
      
      try {
        // Delete from Drive
        const file = DriveApp.getFileById(sheetId);
        file.setTrashed(true);
        deletedCount++;
      } catch(e) {
        // Already deleted or no access
      }
      
      // Add to Deleted sheet
      deleted.appendRow([
        sheetId,
        sheetName,
        sheetUrl,
        scriptId,
        scriptUrl,
        new Date().toISOString(),
        Session.getActiveUser().getEmail(),
        projectName
      ]);
      
      rowsToDelete.push(i + 1);
    }
  }
  
  // Delete rows from Registry (reverse order)
  rowsToDelete.sort((a, b) => b - a);
  rowsToDelete.forEach(row => {
    registry.deleteRow(row);
  });
  
  SpreadsheetApp.getUi().alert("Deleted " + deletedCount + " workbook(s). Moved to Deleted sheet.");
}

/**
 * Delete archived workbooks by project name
 */
function deleteArchivedByProject() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  if (!registry) return;
  
  const data = registry.getDataRange().getValues();
  const projects = {};
  
  // Group by project name
  for (let i = 1; i < data.length; i++) {
    if (data[i][8] === true) {
      const proj = data[i][7] || "Unknown";
      if (!projects[proj]) projects[proj] = [];
      projects[proj].push({
        row: i + 1,
        sheetId: data[i][0],
        sheetName: data[i][1]
      });
    }
  }
  
  const projectNames = Object.keys(projects);
  if (projectNames.length === 0) {
    ui.alert("No archived workbooks found.");
    return;
  }
  
  let msg = "Select project to delete archived workbooks:\n\n";
  projectNames.forEach((p, i) => {
    msg += (i + 1) + ". " + p + " (" + projects[p].length + " archived)\n";
  });
  
  const response = ui.prompt("Delete by Project", msg + "\nEnter project number:", ui.ButtonSet.OK_CANCEL);
  
  if (response.getSelectedButton() !== ui.Button.OK) return;
  
  const idx = parseInt(response.getResponseText()) - 1;
  if (isNaN(idx) || idx < 0 || idx >= projectNames.length) {
    ui.alert("Invalid selection.");
    return;
  }
  
  const selectedProject = projectNames[idx];
  const toDelete = projects[selectedProject];
  
  const confirm = ui.alert(
    "Confirm Delete",
    "Delete " + toDelete.length + " archived workbook(s) from project '" + selectedProject + "'?",
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) return;
  
  const deleted = ss.getSheetByName("Deleted");
  const registryData = registry.getDataRange().getValues();
  const rowsToDelete = [];
  let deletedCount = 0;
  
  toDelete.forEach(item => {
    try {
      DriveApp.getFileById(item.sheetId).setTrashed(true);
      deletedCount++;
    } catch(e) {}
    
    // Find full row data
    for (let i = 1; i < registryData.length; i++) {
      if (registryData[i][0] === item.sheetId) {
        deleted.appendRow([
          registryData[i][0],
          registryData[i][1],
          registryData[i][2],
          registryData[i][3],
          registryData[i][4],
          new Date().toISOString(),
          Session.getActiveUser().getEmail(),
          registryData[i][7]
        ]);
        rowsToDelete.push(i + 1);
        break;
      }
    }
  });
  
  rowsToDelete.sort((a, b) => b - a);
  rowsToDelete.forEach(row => registry.deleteRow(row));
  
  ui.alert("Deleted " + deletedCount + " workbook(s) from '" + selectedProject + "'.");
}

/**
 * DANGER: Delete ALL child workbooks (active and archived)
 * For development cleanup only
 */
function deleteAllChildWorkbooks() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  const deleted = ss.getSheetByName("Deleted");
  
  if (!registry) {
    ui.alert("Registry sheet not found!");
    return;
  }
  
  const data = registry.getDataRange().getValues();
  const childCount = data.length - 1;
  
  if (childCount === 0) {
    ui.alert("No child workbooks in Registry.");
    return;
  }
  
  // Triple confirm - this is destructive
  const confirm1 = ui.alert(
    "⚠️ DANGER ZONE",
    "This will DELETE " + childCount + " child workbook(s) from Drive.\n\nThis cannot be undone!\n\nContinue?",
    ui.ButtonSet.YES_NO
  );
  if (confirm1 !== ui.Button.YES) return;
  
  const confirm2 = ui.prompt(
    "🚨 FINAL WARNING",
    "Type 'DELETE ALL' to confirm deletion of " + childCount + " workbook(s):",
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm2.getSelectedButton() !== ui.Button.OK) return;
  if (confirm2.getResponseText() !== "DELETE ALL") {
    ui.alert("Cancelled. Text did not match.");
    return;
  }
  
  let deletedCount = 0;
  let errorCount = 0;
  
  for (let i = 1; i < data.length; i++) {
    const sheetId = data[i][0];
    const sheetName = data[i][1];
    const sheetUrl = data[i][2];
    const scriptId = data[i][3];
    const scriptUrl = data[i][4];
    const projectName = data[i][7];
    
    try {
      const file = DriveApp.getFileById(sheetId);
      file.setTrashed(true);
      deletedCount++;
    } catch(e) {
      errorCount++;
    }
    
    // Move to Deleted sheet
    if (deleted) {
      deleted.appendRow([
        sheetId,
        sheetName,
        sheetUrl,
        scriptId,
        scriptUrl,
        new Date().toISOString(),
        Session.getActiveUser().getEmail(),
        projectName
      ]);
    }
  }
  
  // Clear Registry except header
  if (registry.getLastRow() > 1) {
    registry.deleteRows(2, registry.getLastRow() - 1);
  }
  
  ui.alert(
    "Deletion Complete",
    "Deleted: " + deletedCount + "\nErrors: " + errorCount + "\n\nAll entries moved to Deleted sheet.",
    ui.ButtonSet.OK
  );
}
