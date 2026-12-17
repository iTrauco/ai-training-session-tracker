/**
 * Sessions.gs
 * Session logging and archival functions.
 */

function formatTimestamp(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
}

function getReportFormUrlFromTOC() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tocSheet = ss.getSheetByName("TOC");
  if (!tocSheet) return "";
  
  const data = tocSheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase().includes("report form") && !data[i][0].toString().toLowerCase().includes("bad")) {
      const cell = tocSheet.getRange(i + 1, 2);
      const formula = cell.getFormula();
      
      if (formula && formula.includes("HYPERLINK")) {
        const match = formula.match(/HYPERLINK\("([^"]+)"/);
        if (match) return match[1];
      }
      
      return data[i][1] || "";
    }
  }
  return "";
}

function logAndArchiveSessionV2(sessionId, taskType, category, topic, manualQuestion, topicDescription, notes, hasIssues, issueReports, withinLimits, meTime, otherTime, talkBalance, switchCount, avgSwitchTime, longestMe, longestOther, rambleWarnings, speakerLog, startTimestamp, endTimestamp) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let sessionsSheet = ss.getSheetByName("Sessions");
  if (!sessionsSheet) {
    sessionsSheet = ss.insertSheet("Sessions");
    sessionsSheet.getRange(1, 1, 1, 24).setValues([[
      "Session ID", "Task Type", "Category", "Topic", "Manual Question", "Topic Description", "Questions Used",
      "Start Time", "End Time", "Duration", "My Talk Time", "Other Talk Time", "Talk Balance",
      "Switches", "Avg Switch Time", "Longest Me", "Longest Other", "Ramble Warnings",
      "Speaker Log", "Has Issues", "Issue Reports", "Notes/Comments", "AV Processed", "AV Output Path"
    ]]);
    sessionsSheet.setFrozenRows(1);
    sessionsSheet.getRange("H:H").setNumberFormat("yyyy-MM-dd HH:mm:ss");
    sessionsSheet.getRange("I:I").setNumberFormat("yyyy-MM-dd HH:mm:ss");
  }
  
  const existingData = sessionsSheet.getDataRange().getValues();
  for (let i = existingData.length - 1; i >= 1; i--) {
    if (existingData[i][0] === sessionId) {
      sessionsSheet.deleteRow(i + 1);
    }
  }
  
  let duration = "";
  if (withinLimits) {
    duration = "~4:00 (within limits)";
  } else if (startTimestamp && endTimestamp) {
    const start = new Date(startTimestamp);
    const end = new Date(endTimestamp);
    const diff = (end - start) / 1000;
    const mins = Math.floor(diff / 60);
    const secs = Math.floor(diff % 60);
    duration = mins + ":" + (secs < 10 ? "0" : "") + secs;
  }
  
  const formatTime = (s) => Math.floor(s/60) + ":" + (Math.floor(s%60) < 10 ? "0" : "") + Math.floor(s%60);
  const myTalkTime = formatTime(meTime);
  const otherTalkTime = formatTime(otherTime);
  const avgSwitchFormatted = avgSwitchTime + "s";
  const longestMeFormatted = formatTime(longestMe);
  const longestOtherFormatted = formatTime(longestOther);
  
  const sessionsLastRow = sessionsSheet.getLastRow() + 1;
  
  sessionsSheet.getRange(sessionsLastRow, 1, 1, 22).setValues([[
    sessionId,
    taskType,
    category,
    topic,
    manualQuestion,
    topicDescription,
    "",
    new Date(startTimestamp),
    new Date(endTimestamp),
    duration,
    myTalkTime,
    otherTalkTime,
    talkBalance,
    switchCount,
    avgSwitchFormatted,
    longestMeFormatted,
    longestOtherFormatted,
    rambleWarnings,
    speakerLog,
    hasIssues,
    issueReports,
    notes
  ]]);
  
  if (manualQuestion && manualQuestion.trim() !== "") {
    archiveQuestion(category, topic, manualQuestion);
  }
  
  logSessionToUtility(sessionId, "LOGGED", category + " - " + topic);
  
  const reportFormUrl = getReportFormUrl() || getReportFormUrlFromTOC();
  return { msg: "Session logged!", reportFormUrl: reportFormUrl };
}

function archiveQuestion(category, topic, question) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let archiveSheet = ss.getSheetByName("Archive");
  if (!archiveSheet) {
    archiveSheet = ss.insertSheet("Archive");
    archiveSheet.getRange(1, 1, 1, 3).setValues([["Category", "Topic", "Question"]]);
    archiveSheet.setFrozenRows(1);
  }
  const archiveLastRow = archiveSheet.getLastRow() + 1;
  archiveSheet.getRange(archiveLastRow, 1, 1, 3).setValues([[category, topic, question]]);
}
