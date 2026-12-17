/**
 * Visualization.gs
 * Sparkline visualizations for session data.
 */

/**
 * Add visualization columns to Sessions sheet.
 * - Column W: Talk Balance Sparkline (ME blue, OTHER orange)
 * - Column X: Visual summary
 */
function setupSessionVisualizations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Sessions");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Sessions sheet not found!");
    return;
  }
  
  // Add headers if not present
  const headers = sheet.getRange(1, 1, 1, 26).getValues()[0];
  
  if (headers[22] !== "Talk Balance Visual") {
    sheet.getRange(1, 23).setValue("Talk Balance Visual");
    sheet.getRange(1, 24).setValue("Switch Pattern");
  }
  
  // Apply formulas to all data rows
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("No data rows to visualize!");
    return;
  }
  
  for (let row = 2; row <= lastRow; row++) {
    // Talk Balance Sparkline (stacked bar: blue for ME, orange for OTHER)
    // J = My Talk Time, K = Other Talk Time (as M:SS strings)
    const balanceFormula = `=SPARKLINE({timevalue(J${row})*1440, timevalue(K${row})*1440}, {"charttype","bar";"color1","#2196F3";"color2","#FF9800";"max",timevalue(I${row})*1440})`;
    
    // Switch count as simple bar
    const switchFormula = `=SPARKLINE(M${row}, {"charttype","bar";"color1","#9C27B0";"max",20})`;
    
    sheet.getRange(row, 23).setFormula(balanceFormula);
    sheet.getRange(row, 24).setFormula(switchFormula);
  }
  
  // Set column widths
  sheet.setColumnWidth(23, 150);
  sheet.setColumnWidth(24, 80);
  
  SpreadsheetApp.getUi().alert("Visualizations added!");
}

/**
 * Simpler version - uses raw seconds if time parsing fails.
 */
function setupSimpleVisualizations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Sessions");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Sessions sheet not found!");
    return;
  }
  
  // Add headers
  sheet.getRange(1, 23).setValue("Balance");
  sheet.getRange(1, 24).setValue("Switches");
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  
  for (let row = 2; row <= lastRow; row++) {
    // Parse L column "XX% Me / XX% Other" to get percentage
    // Sparkline showing ME% as blue bar
    const balanceFormula = `=SPARKLINE(VALUE(LEFT(L${row},FIND("%",L${row})-1))/100,{"charttype","bar";"color1","#2196F3";"color2","#FF9800";"max",1})`;
    
    // Switches as bar (M column is integer)
    const switchFormula = `=SPARKLINE(M${row},{"charttype","bar";"color1","#9C27B0";"max",20})`;
    
    sheet.getRange(row, 23).setFormula(balanceFormula);
    sheet.getRange(row, 24).setFormula(switchFormula);
  }
  
  sheet.setColumnWidth(23, 120);
  sheet.setColumnWidth(24, 60);
  
  SpreadsheetApp.getUi().alert("Sparklines added!");
}
