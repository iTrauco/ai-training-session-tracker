/**
 * Dashboard.gs
 * Daily dashboard with date-based filtering using proper Date comparisons
 */

function setupDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dashboard = ss.getSheetByName("Dashboard");
  
  if (!dashboard) {
    dashboard = ss.insertSheet("Dashboard");
  } else {
    dashboard.clear();
  }
  
  const today = new Date();
  const rate = getRatePerSession() || 3.67;
  
  // Header
  dashboard.getRange("A1").setValue("DAILY DASHBOARD").setFontSize(16).setFontWeight("bold");
  
  // Date picker and rate
  dashboard.getRange("A3").setValue("Date:");
  dashboard.getRange("B3").setValue(today).setNumberFormat("yyyy-MM-dd");
  dashboard.getRange("D3").setValue("Rate per Session:");
  dashboard.getRange("E3").setValue(rate).setNumberFormat("$#,##0.00");
  dashboard.getRange("G3").setValue("Min Duration (sec):");
  dashboard.getRange("H3").setValue(120);
  
  // Daily Summary
  dashboard.getRange("A5").setValue("DAILY SUMMARY").setFontWeight("bold");
  dashboard.getRange("A6").setValue("Total Sessions");
  dashboard.getRange("A7").setValue("Client Sessions");
  dashboard.getRange("A8").setValue("Expert Sessions");
  dashboard.getRange("D6").setValue("Qualifying Sessions");
  dashboard.getRange("D7").setValue("Est. Payout");
  
  // Daily formulas using date comparison
  dashboard.getRange("B6").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*1)');
  dashboard.getRange("B7").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*(Sessions!B2:B1000="Client")*1)');
  dashboard.getRange("B8").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*(Sessions!B2:B1000="Expert")*1)');
  dashboard.getRange("E6").setFormula('=SUMPRODUCT((INT(Sessions!H2:H1000)=INT(B3))*((Sessions!I2:I1000-Sessions!H2:H1000)*86400>=H3)*1)');
  dashboard.getRange("E7").setFormula('=E6*E3');
  dashboard.getRange("E7").setNumberFormat("$#,##0.00");
  
  // Hourly Breakdown
  dashboard.getRange("A10").setValue("HOURLY BREAKDOWN").setFontWeight("bold");
  dashboard.getRange("A11:F11").setValues([["Hour", "Total", "Client", "Expert", "Qualifying", "Est. Payout"]]);
  dashboard.getRange("A11:F11").setFontWeight("bold").setBackground("#e0e0e0");
  
  // Hourly rows (0-23)
  for (let row = 12; row <= 35; row++) {
    const hour = row - 12;
    
    dashboard.getRange("A" + row).setValue(hour + ":00");
    
    dashboard.getRange("B" + row).setFormula(
      '=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*1)'
    );
    dashboard.getRange("C" + row).setFormula(
      '=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*(Sessions!B2:B1000="Client")*1)'
    );
    dashboard.getRange("D" + row).setFormula(
      '=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*(Sessions!B2:B1000="Expert")*1)'
    );
    dashboard.getRange("E" + row).setFormula(
      '=SUMPRODUCT((INT(Sessions!H2:H1000)=INT($B$3))*(HOUR(Sessions!H2:H1000)=' + hour + ')*((Sessions!I2:I1000-Sessions!H2:H1000)*86400>=$H$3)*1)'
    );
    dashboard.getRange("F" + row).setFormula('=E' + row + '*$E$3');
    dashboard.getRange("F" + row).setNumberFormat("$#,##0.00");
  }
  
  // Totals row
  dashboard.getRange("A37").setValue("TOTALS").setFontWeight("bold");
  dashboard.getRange("B37").setFormula('=SUM(B12:B35)');
  dashboard.getRange("C37").setFormula('=SUM(C12:C35)');
  dashboard.getRange("D37").setFormula('=SUM(D12:D35)');
  dashboard.getRange("E37").setFormula('=SUM(E12:E35)');
  dashboard.getRange("F37").setFormula('=SUM(F12:F35)').setNumberFormat("$#,##0.00");
  dashboard.getRange("A37:F37").setBackground("#e0e0e0");
  
  // All Time Totals
  dashboard.getRange("A40").setValue("ALL TIME TOTALS").setFontWeight("bold");
  dashboard.getRange("A41").setValue("All Sessions Ever");
  dashboard.getRange("B41").setFormula('=COUNTA(Sessions!A2:A1000)');
  dashboard.getRange("A42").setValue("Client Sessions");
  dashboard.getRange("B42").setFormula('=COUNTIF(Sessions!B2:B1000,"Client")');
  dashboard.getRange("A43").setValue("Expert Sessions");
  dashboard.getRange("B43").setFormula('=COUNTIF(Sessions!B2:B1000,"Expert")');
  dashboard.getRange("D41").setValue("Over 2 min");
  dashboard.getRange("E41").setFormula('=COUNTIF(Sessions!J2:J1000,"*within*")+SUMPRODUCT((ISNUMBER(Sessions!J2:J1000))*(Sessions!J2:J1000>=TIMEVALUE("0:02:00"))*1)').setNumberFormat("0");
  dashboard.getRange("D42").setValue("Under 2 min");
  dashboard.getRange("E42").setFormula('=B41-E41').setNumberFormat("0");
  dashboard.getRange("D43").setValue("Total Est. Payout");
  dashboard.getRange("E43").setFormula('=E41*E3').setNumberFormat("$#,##0.00");

  // Legacy Data Section
  dashboard.getRange("A46").setValue("LEGACY DATA").setFontWeight("bold");
  dashboard.getRange("A47:E47").setValues([["Description", "Count", "", "Notes", ""]]);
  dashboard.getRange("A47:E47").setFontWeight("bold").setBackground("#e0e0e0");
  dashboard.getRange("A48").setValue("Missing End Time");
  dashboard.getRange("B48").setFormula('=COUNTBLANK(Sessions!I2:I1000)-COUNTBLANK(Sessions!A2:A1000)');
  dashboard.getRange("D48").setValue("Sessions without end timestamp");
  dashboard.getRange("A49").setValue("Missing Duration");
  dashboard.getRange("B49").setFormula('=COUNTBLANK(Sessions!J2:J1000)-COUNTBLANK(Sessions!A2:A1000)');
  dashboard.getRange("D49").setValue("Sessions without duration");
  
  // Column widths
  dashboard.setColumnWidth(1, 120);
  dashboard.setColumnWidths(2, 5, 100);
  
  SpreadsheetApp.getUi().alert("Dashboard setup complete!");
}