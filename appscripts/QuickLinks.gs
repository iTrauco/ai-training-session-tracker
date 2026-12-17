/**
 * QuickLinks.gs
 * Menu reads from TOC, initial setup reads from Config
 */

function getLinksFromTOC() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tocSheet = ss.getSheetByName("TOC");
  if (!tocSheet) return [];
  const lastRow = tocSheet.getLastRow();
  if (lastRow < 2) return [];
  const data = tocSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const formulas = tocSheet.getRange(2, 2, lastRow - 1, 1).getFormulas();
  const links = [];
  for (let i = 0; i < data.length; i++) {
    const name = String(data[i][0] || "").trim();
    let url = "";
    const formula = formulas[i] ? formulas[i][0] : "";
    if (formula && formula.includes("HYPERLINK")) {
      const match = formula.match(/HYPERLINK\("([^"]+)"/);
      if (match) url = match[1];
    } else {
      url = String(data[i][1] || "").trim();
    }
    if (name && url && url.startsWith("http")) {
      links.push({ name: name, url: url });
    }
  }
  return links;
}

function buildQuickLinksMenuFromTOC(ui) {
  if (!ui) ui = SpreadsheetApp.getUi();
  const links = getLinksFromTOC();
  if (links.length === 0) return;
  const menu = ui.createMenu('🔗 Quick Links');
  links.forEach((link, i) => menu.addItem(link.name, 'openQuickLink' + i));
  menu.addSeparator();
  menu.addItem('🔄 Refresh Menu', 'refreshQuickLinksMenu');
  menu.addToUi();
}

function refreshQuickLinksMenu() {
  SpreadsheetApp.getUi().alert('Close and reopen spreadsheet to refresh menu.');
}

function openQuickLinkByIndex(index) {
  const links = getLinksFromTOC();
  if (index >= 0 && index < links.length) {
    const html = HtmlService.createHtmlOutput(
      '<script>window.open("' + links[index].url + '", "_blank");google.script.host.close();</script>'
    ).setWidth(1).setHeight(1);
    SpreadsheetApp.getUi().showModalDialog(html, 'Opening...');
  }
}

function openQuickLink0() { openQuickLinkByIndex(0); }
function openQuickLink1() { openQuickLinkByIndex(1); }
function openQuickLink2() { openQuickLinkByIndex(2); }
function openQuickLink3() { openQuickLinkByIndex(3); }
function openQuickLink4() { openQuickLinkByIndex(4); }
function openQuickLink5() { openQuickLinkByIndex(5); }
function openQuickLink6() { openQuickLinkByIndex(6); }
function openQuickLink7() { openQuickLinkByIndex(7); }
function openQuickLink8() { openQuickLinkByIndex(8); }
function openQuickLink9() { openQuickLinkByIndex(9); }
function openQuickLink10() { openQuickLinkByIndex(10); }
function openQuickLink11() { openQuickLinkByIndex(11); }
function openQuickLink12() { openQuickLinkByIndex(12); }
function openQuickLink13() { openQuickLinkByIndex(13); }
function openQuickLink14() { openQuickLinkByIndex(14); }
function openQuickLink15() { openQuickLinkByIndex(15); }
function openQuickLink16() { openQuickLinkByIndex(16); }
function openQuickLink17() { openQuickLinkByIndex(17); }
function openQuickLink18() { openQuickLinkByIndex(18); }
function openQuickLink19() { openQuickLinkByIndex(19); }

function getProjectLinksFromConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName("Config");
  if (!configSheet) return [];
  const data = configSheet.getDataRange().getValues();
  const links = [];
  let inLinksSection = false;
  for (let i = 0; i < data.length; i++) {
    const colA = String(data[i][0] || "").trim();
    const colB = String(data[i][1] || "").trim();
    const colC = String(data[i][2] || "").trim();
    const colD = String(data[i][3] || "").trim();
    if (colA.includes("PROJECT LINKS")) { inLinksSection = true; continue; }
    if (inLinksSection && colA.includes("===")) break;
    if (inLinksSection && colC && colC.startsWith("http")) {
      links.push({ name: colD || colA, description: colB, url: colC });
    }
  }
  return links;
}

function setupTOCFromConfig(ss) {
  let sheet = ss.getSheetByName("TOC");
  if (!sheet) { sheet = ss.insertSheet("TOC"); } else { sheet.clear(); }
  sheet.getRange(1, 1, 1, 3).setValues([["Title", "URL", "Notes"]]);
  sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0e0e0");
  const links = getProjectLinksFromConfig();
  for (let i = 0; i < links.length; i++) {
    sheet.getRange(i + 2, 1).setValue(links[i].name);
    sheet.getRange(i + 2, 2).setFormula('=HYPERLINK("' + links[i].url + '", "' + links[i].url + '")');
    sheet.getRange(i + 2, 3).setValue(links[i].description);
  }
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 500);
  sheet.setColumnWidth(3, 200);
  sheet.setFrozenRows(1);
}

function setupTOC() {
  setupTOCFromConfig(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getUi().alert("TOC created from Config.");
}