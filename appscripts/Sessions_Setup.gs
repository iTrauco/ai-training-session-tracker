function setupAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Sessions
  let sessions = ss.getSheetByName("Sessions");
  if (!sessions) {
    sessions = ss.insertSheet("Sessions");
    sessions.getRange(1, 1, 1, 24).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments", "AV Processed", "AV Output Path"
    ]]);
    sessions.setFrozenRows(1);
  }
  
  // Data
  let data = ss.getSheetByName("Data");
  if (!data) {
    data = ss.insertSheet("Data");
    data.getRange(1, 1, 1, 7).setValues([["Category", "Topic", "Question 1", "Question 2", "Question 3", "Question 4", "Question 5"]]);
    data.setFrozenRows(1);
  }
  
  // Archive
  let archive = ss.getSheetByName("Archive");
  if (!archive) {
    archive = ss.insertSheet("Archive");
    archive.getRange(1, 1, 1, 3).setValues([["Category", "Topic", "Question"]]);
    archive.setFrozenRows(1);
  }
  
  // Duplicate Sessions
  let dups = ss.getSheetByName("Duplicate Sessions");
  if (!dups) {
    dups = ss.insertSheet("Duplicate Sessions");
    dups.getRange(1, 1, 1, 22).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments"
    ]]);
    dups.setFrozenRows(1);
  }
  
  // All Sessions
  let allSessions = ss.getSheetByName("All Sessions");
  if (!allSessions) {
    allSessions = ss.insertSheet("All Sessions");
    allSessions.getRange(1, 1, 1, 24).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments", "AV Processed", "AV Output Path"
    ]]);
    allSessions.setFrozenRows(1);
  }
  
  // Main
  let main = ss.getSheetByName("Main");
  if (!main) {
    main = ss.insertSheet("Main");
    main.getRange("A12:N12").setValues([[
      "", "", "", "", "", "", "Session ID", "Topic", "Category", "Questions", "Used", "Start Session", "End Session", "Report"
    ]]);
  }
  
  SpreadsheetApp.getUi().alert("All sheets created!");
}
