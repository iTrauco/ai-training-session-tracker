/**
 * Formatting.gs
 * Professional formatting and branding.
 */

const BRAND = {
  primary: "#1a73e8",
  secondary: "#34a853",
  accent: "#ea4335",
  dark: "#202124",
  light: "#f8f9fa",
  border: "#dadce0",
  headerBg: "#1a73e8",
  headerText: "#ffffff",
  altRow: "#f8f9fa"
};

function applyProfessionalFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  formatSettingsSheet(ss);
  formatSessionsSheet(ss);
  formatDashboardSheet(ss);
  formatTOCSheet(ss);
  formatDataSheet(ss);
  formatAllSessionsSheet(ss);
  
  SpreadsheetApp.getUi().alert("Professional formatting applied!");
}

function formatSettingsSheet(ss) {
  const sheet = ss.getSheetByName("Settings");
  if (!sheet) return;
  
  // Header
  sheet.getRange("A1:C1").setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setFontSize(11);
  
  // Borders
  sheet.getRange("A1:C" + sheet.getLastRow()).setBorder(true, true, true, true, true, true, 
    BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  
  // Alt rows
  for (let i = 2; i <= sheet.getLastRow(); i += 2) {
    sheet.getRange("A" + i + ":C" + i).setBackground(BRAND.altRow);
  }
  
  // Branding footer
  addBrandingFooter(sheet, sheet.getLastRow() + 2);
}

function formatSessionsSheet(ss) {
  const sheet = ss.getSheetByName("Sessions");
  if (!sheet) return;
  
  const lastCol = sheet.getLastColumn();
  
  // Header
  sheet.getRange(1, 1, 1, lastCol).setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setFontSize(10).setHorizontalAlignment("center");
  
  // Freeze header
  sheet.setFrozenRows(1);
  
  // Borders on data
  if (sheet.getLastRow() > 1) {
    sheet.getRange(1, 1, sheet.getLastRow(), lastCol).setBorder(true, true, true, true, true, true,
      BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  }
  
  // Column widths
  sheet.setColumnWidth(1, 140); // Session ID
  sheet.setColumnWidth(4, 150); // Topic
}

function formatDashboardSheet(ss) {
  const sheet = ss.getSheetByName("Dashboard");
  if (!sheet) return;
  
  // Title
  sheet.getRange("A1").setFontSize(20).setFontWeight("bold").setFontColor(BRAND.primary);
  
  // Section headers
  sheet.getRange("A5").setFontSize(14).setFontWeight("bold").setFontColor(BRAND.dark);
  sheet.getRange("A10").setFontSize(14).setFontWeight("bold").setFontColor(BRAND.dark);
  sheet.getRange("A48").setFontSize(14).setFontWeight("bold").setFontColor(BRAND.dark);
  sheet.getRange("A58").setFontSize(14).setFontWeight("bold").setFontColor(BRAND.dark);
  
  // Table headers
  sheet.getRange("A11:G11").setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("A37:G37").setBackground(BRAND.primary).setFontColor(BRAND.headerText).setFontWeight("bold");
  sheet.getRange("A50:E50").setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("A59:B59").setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setHorizontalAlignment("center");
  
  // Borders
  sheet.getRange("A11:G37").setBorder(true, true, true, true, true, true, BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange("A50:E56").setBorder(true, true, true, true, true, true, BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange("A59:B64").setBorder(true, true, true, true, true, true, BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  
  // Alt rows for hourly
  for (let i = 12; i <= 35; i += 2) {
    sheet.getRange("A" + i + ":G" + i).setBackground(BRAND.altRow);
  }
  
  // Branding
  addBrandingFooter(sheet, 67);
}

function formatTOCSheet(ss) {
  const sheet = ss.getSheetByName("TOC");
  if (!sheet) return;
  
  // Header
  sheet.getRange("A1:C1").setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setFontSize(11);
  
  // Borders
  sheet.getRange("A1:C" + sheet.getLastRow()).setBorder(true, true, true, true, true, true,
    BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  
  // Alt rows
  for (let i = 2; i <= sheet.getLastRow(); i += 2) {
    sheet.getRange("A" + i + ":C" + i).setBackground(BRAND.altRow);
  }
  
  // Link styling
  sheet.getRange("B2:B" + sheet.getLastRow()).setFontColor(BRAND.primary);
  
  addBrandingFooter(sheet, sheet.getLastRow() + 2);
}

function formatDataSheet(ss) {
  const sheet = ss.getSheetByName("Data");
  if (!sheet) return;
  
  const lastCol = sheet.getLastColumn() || 7;
  
  // Header
  sheet.getRange(1, 1, 1, lastCol).setBackground(BRAND.headerBg).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setFontSize(10);
  
  sheet.setFrozenRows(1);
  
  if (sheet.getLastRow() > 1) {
    sheet.getRange(1, 1, sheet.getLastRow(), lastCol).setBorder(true, true, true, true, true, true,
      BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  }
}

function formatAllSessionsSheet(ss) {
  const sheet = ss.getSheetByName("All Sessions");
  if (!sheet) return;
  
  const lastCol = sheet.getLastColumn();
  
  sheet.getRange(1, 1, 1, lastCol).setBackground(BRAND.secondary).setFontColor(BRAND.headerText)
    .setFontWeight("bold").setFontSize(10).setHorizontalAlignment("center");
  
  sheet.setFrozenRows(1);
  
  if (sheet.getLastRow() > 1) {
    sheet.getRange(1, 1, sheet.getLastRow(), lastCol).setBorder(true, true, true, true, true, true,
      BRAND.border, SpreadsheetApp.BorderStyle.SOLID);
  }
}

function addBrandingFooter(sheet, row) {
  sheet.getRange("A" + row).setValue("Demo Project QA Tracker")
    .setFontSize(9).setFontColor(BRAND.dark).setFontWeight("bold");
  sheet.getRange("A" + (row + 1)).setValue("Created by [Your Name] • github.com/yourrepo")
    .setFontSize(8).setFontColor("#5f6368").setFontStyle("italic");
}

function applySessionColorCoding() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Sessions");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Sessions sheet not found!");
    return;
  }
  
  sheet.clearConditionalFormatRules();
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("No data to format!");
    return;
  }
  
  const range = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  
  const clientRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$B2="Client"')
    .setBackground("#e8f0fe")
    .setRanges([range])
    .build();
  
  const expertRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$B2="Expert"')
    .setBackground("#e6f4ea")
    .setRanges([range])
    .build();
  
  const issueRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$T2=TRUE')
    .setBackground("#fce8e6")
    .setRanges([range])
    .build();
  
  sheet.setConditionalFormatRules([clientRule, expertRule, issueRule]);
  
  SpreadsheetApp.getUi().alert("Color coding applied!");
}
