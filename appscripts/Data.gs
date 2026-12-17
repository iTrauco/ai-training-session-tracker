/**
 * Data.gs
 * Data retrieval functions for topics and session info.
 */

function getTopicsList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName("Data");
  if (!dataSheet) return [];
  
  const data = dataSheet.getDataRange().getValues();
  const topics = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1] !== "") {
      topics.push({
        category: data[i][0],
        topic: data[i][1]
      });
    }
  }
  
  return topics;
}

function getSessionInfo() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Main");
  return {
    sessionId: sheet.getRange("G13").getValue(),
    topic: sheet.getRange("H13").getValue(),
    category: sheet.getRange("I13").getValue(),
    startTimestamp: sheet.getRange("L14").getValue()
  };
}
