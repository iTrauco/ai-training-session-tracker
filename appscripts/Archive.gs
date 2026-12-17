/**
 * Archive.gs
 * Manual question archival functions.
 * 
 * ⚠️ TODO: Requires Main sheet with specific layout
 * ⚠️ TODO: Disabled until Main sheet setup is standardized
 */

function archiveSelectedQuestions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mainSheet = ss.getSheetByName("Main");
  const dataSheet = ss.getSheetByName("Data");
  
  // ⚠️ Early exit if sheets don't exist
  if (!mainSheet) {
    SpreadsheetApp.getUi().alert("Main sheet not found. Run Setup All Sheets first.");
    return;
  }
  if (!dataSheet) {
    SpreadsheetApp.getUi().alert("Data sheet not found. Run Setup All Sheets first.");
    return;
  }
  
  let archiveSheet = ss.getSheetByName("Archive");
  if (!archiveSheet) {
    archiveSheet = ss.insertSheet("Archive");
    archiveSheet.getRange(1, 1, 1, 3).setValues([["Category", "Topic", "Question"]]);
  }
  
  const questions = mainSheet.getRange("J13:J17").getValues();
  const used = mainSheet.getRange("K13:K17").getValues();
  const topic = mainSheet.getRange("H13").getValue();
  const category = mainSheet.getRange("I13").getValue();
  
  if (topic === "") {
    SpreadsheetApp.getUi().alert("No topic selected");
    return;
  }
  
  const questionsToArchive = [];
  for (let i = 0; i < used.length; i++) {
    if (used[i][0] === true && questions[i][0] !== "") {
      questionsToArchive.push(questions[i][0]);
    }
  }
  
  if (questionsToArchive.length === 0) {
    SpreadsheetApp.getUi().alert("No questions marked as used");
    return;
  }
  
  const dataRange = dataSheet.getDataRange();
  const dataValues = dataRange.getValues();
  
  let archivedCount = 0;
  
  for (let i = 1; i < dataValues.length; i++) {
    const row = dataValues[i];
    const rowTopic = row[1];
    
    if (rowTopic === topic) {
      for (let j = 2; j < row.length; j++) {
        if (questionsToArchive.includes(row[j])) {
          const archiveLastRow = archiveSheet.getLastRow() + 1;
          archiveSheet.getRange(archiveLastRow, 1, 1, 3).setValues([[category, topic, row[j]]]);
          dataSheet.getRange(i + 1, j + 1).setValue("");
          archivedCount++;
        }
      }
    }
  }
  
  mainSheet.getRange("K13:K17").uncheck();
  SpreadsheetApp.getUi().alert(archivedCount + " question(s) archived");
}