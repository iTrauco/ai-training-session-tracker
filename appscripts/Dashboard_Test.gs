/**
 * Dashboard_Test.gs
 * Test 5 different formula approaches to find what works
 */

function testDashboardFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let testSheet = ss.getSheetByName("Dashboard_Test");
  
  if (!testSheet) {
    testSheet = ss.insertSheet("Dashboard_Test");
  } else {
    testSheet.clear();
  }
  
  const today = "2025-12-29";
  
  testSheet.getRange("A1").setValue("DASHBOARD FORMULA TESTS").setFontWeight("bold").setFontSize(14);
  testSheet.getRange("A2").setValue("Testing different approaches to count sessions");
  
  testSheet.getRange("A4").setValue("Date to match:");
  testSheet.getRange("B4").setValue(today);
  testSheet.getRange("A5").setValue("Hour to match:");
  testSheet.getRange("B5").setValue("12");
  
  testSheet.getRange("A7").setValue("=== RAW DATA CHECK ===").setFontWeight("bold");
  testSheet.getRange("A8").setValue("Sessions!H2 value:");
  testSheet.getRange("B8").setFormula('=Sessions!H2');
  testSheet.getRange("A9").setValue("Sessions!H3 value:");
  testSheet.getRange("B9").setFormula('=Sessions!H3');
  testSheet.getRange("A10").setValue("Sessions!H4 value:");
  testSheet.getRange("B10").setFormula('=Sessions!H4');
  testSheet.getRange("A11").setValue("Total rows with data:");
  testSheet.getRange("B11").setFormula('=COUNTA(Sessions!H2:H100)');
  
  testSheet.getRange("A13").setValue("=== APPROACH 1: COUNTIF WILDCARD ===").setFontWeight("bold");
  testSheet.getRange("A14").setValue("Daily total (hardcoded):");
  testSheet.getRange("B14").setFormula('=COUNTIF(Sessions!H2:H100,"2025-12-29*")');
  testSheet.getRange("A15").setValue("Daily total (cell ref):");
  testSheet.getRange("B15").setFormula('=COUNTIF(Sessions!H2:H100,B4&"*")');
  testSheet.getRange("A16").setValue("Hour 12 (hardcoded):");
  testSheet.getRange("B16").setFormula('=COUNTIF(Sessions!H2:H100,"2025-12-29 12:*")');
  testSheet.getRange("A17").setValue("Hour 12 (cell ref):");
  testSheet.getRange("B17").setFormula('=COUNTIF(Sessions!H2:H100,B4&" "&B5&":*")');
  
  testSheet.getRange("A19").setValue("=== APPROACH 2: SUMPRODUCT LEFT/MID ===").setFontWeight("bold");
  testSheet.getRange("A20").setValue("Daily total:");
  testSheet.getRange("B20").setFormula('=SUMPRODUCT((LEFT(Sessions!H2:H100,10)="2025-12-29")*1)');
  testSheet.getRange("A21").setValue("Hour 12:");
  testSheet.getRange("B21").setFormula('=SUMPRODUCT((LEFT(Sessions!H2:H100,10)="2025-12-29")*(MID(Sessions!H2:H100,12,2)="12")*1)');
  testSheet.getRange("A22").setValue("LEFT check H2:");
  testSheet.getRange("B22").setFormula('=LEFT(Sessions!H2,10)');
  testSheet.getRange("A23").setValue("MID check H2:");
  testSheet.getRange("B23").setFormula('=MID(Sessions!H2,12,2)');
  
  testSheet.getRange("A25").setValue("=== APPROACH 3: FILTER + COUNTA ===").setFontWeight("bold");
  testSheet.getRange("A26").setValue("Daily total:");
  testSheet.getRange("B26").setFormula('=IFERROR(COUNTA(FILTER(Sessions!A2:A100,LEFT(Sessions!H2:H100,10)="2025-12-29")),0)');
  testSheet.getRange("A27").setValue("Hour 12:");
  testSheet.getRange("B27").setFormula('=IFERROR(COUNTA(FILTER(Sessions!A2:A100,LEFT(Sessions!H2:H100,10)="2025-12-29",MID(Sessions!H2:H100,12,2)="12")),0)');
  
  testSheet.getRange("A29").setValue("=== APPROACH 4: QUERY ===").setFontWeight("bold");
  testSheet.getRange("A30").setValue("Daily total:");
  testSheet.getRange("B30").setFormula("=IFERROR(QUERY(Sessions!A2:H100,\"SELECT COUNT(A) WHERE H LIKE '2025-12-29%' LABEL COUNT(A) ''\"),0)");
  testSheet.getRange("A31").setValue("Hour 12:");
  testSheet.getRange("B31").setFormula("=IFERROR(QUERY(Sessions!A2:H100,\"SELECT COUNT(A) WHERE H LIKE '2025-12-29 12:%' LABEL COUNT(A) ''\"),0)");
  
  testSheet.getRange("A33").setValue("=== APPROACH 5: REGEXMATCH ===").setFontWeight("bold");
  testSheet.getRange("A34").setValue("Daily total:");
  testSheet.getRange("B34").setFormula('=IFERROR(COUNTA(FILTER(Sessions!A2:A100,REGEXMATCH(Sessions!H2:H100,"^2025-12-29"))),0)');
  testSheet.getRange("A35").setValue("Hour 12:");
  testSheet.getRange("B35").setFormula('=IFERROR(COUNTA(FILTER(Sessions!A2:A100,REGEXMATCH(Sessions!H2:H100,"^2025-12-29 12:"))),0)');
  
  testSheet.getRange("A37").setValue("=== EXPECTED ===").setFontWeight("bold");
  testSheet.getRange("A38").setValue("Daily should be: 3");
  testSheet.getRange("A39").setValue("Hour 12 should be: 3 (all your sessions are at 12:xx)");
  
  testSheet.setColumnWidth(1, 250);
  testSheet.setColumnWidth(2, 300);
  
  SpreadsheetApp.getUi().alert("Test sheet created! Check 'Dashboard_Test' tab to see which approach works.");
}
