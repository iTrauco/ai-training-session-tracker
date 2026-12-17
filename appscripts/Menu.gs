/**
 * Menu.gs
 */

var MASTER_SHEET_ID = "11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM";

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const isMaster = (ss.getId() === MASTER_SHEET_ID);
  
  ui.createMenu('📋 Project Tracker')
    .addItem('🚀 Setup Project Tracker', 'setupProjectTracker')
    .addItem('⏱️ Open Timer', 'openTimer')
    .addSeparator()
    .addSubMenu(ui.createMenu('📊 Sheets')
      .addItem('Setup All Sheets', 'setupAllSheets')
      .addItem('Setup Dashboard', 'setupDashboard')
      .addItem('Setup TOC from Config', 'setupTOC')
      .addItem('Setup Settings', 'setupSettings'))
    .addSubMenu(ui.createMenu('🔧 Tools')
      .addItem('Clean Duplicate Sessions', 'cleanDuplicateSessions')
      .addItem('Test Dashboard Formulas', 'testDashboardFormulas')
      .addItem('Clear All Triggers', 'deleteAllTriggers')
      .addItem('Setup Auto-Open Timer', 'createAutoOpenTrigger'))
    .addSubMenu(ui.createMenu('🎨 Formatting')
      .addItem('Apply Professional Formatting', 'applyProfessionalFormatting')
      .addItem('Apply Session Color Coding', 'applySessionColorCoding')
      .addItem('Add Sparklines', 'setupSimpleVisualizations'))
    .addToUi();
  
  ui.createMenu('🚨 Low Quality Report Form 🚨')
    .addItem('📝 Open Report Form', 'openLowQualityReportForm')
    .addToUi();
  
  if (isMaster) {
    ui.createMenu('📡 Registry')
      .addItem('Register This Workbook', 'registerWorkbook')
      .addItem('View Registry Sheet', 'openRegistrySheet')
      .addSeparator()
      .addItem('🔄 Check Archived Status', 'checkArchivedStatus')
      .addItem('📋 Show Archived Workbooks', 'showArchivedWorkbooks')
      .addItem('🗑️ Delete All Archived', 'deleteArchivedWorkbooks')
      .addItem('🗂️ Delete Archived by Project', 'deleteArchivedByProject')
      .addSeparator()
      .addItem('⚙️ Setup Registry Sheets', 'setupRegistrySheets')
      .addSeparator()
      .addItem('☢️ DELETE ALL CHILD WORKBOOKS', 'deleteAllChildWorkbooks')
      .addToUi();
  } else {
    try { registerWorkbook(); } catch(e) {}
  }
  
  try { ensureSessionsDateFormat(); } catch(e) {}
  try { buildQuickLinksMenuFromTOC(ui); } catch(e) {}
}

function openLowQualityReportForm() {
  const url = 'https://example.com/report-form';
  const html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(1)
    .setHeight(1);
  SpreadsheetApp.getUi().showModalDialog(html, 'Opening...');
}

function openRegistrySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const registry = ss.getSheetByName("Registry");
  if (registry) {
    registry.showSheet();
    ss.setActiveSheet(registry);
  } else {
    SpreadsheetApp.getUi().alert("Registry sheet not found");
  }
}

function onEdit(e) {
  if (!e) return;
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== "Main") return;
}

function autoOpenTimer() {
  openTimer();
}

function createAutoOpenTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoOpenTimer') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  ScriptApp.newTrigger('autoOpenTimer')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onOpen()
    .create();
  
  SpreadsheetApp.getUi().alert('Auto-open Timer enabled!');
}
