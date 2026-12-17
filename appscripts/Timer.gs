/**
 * Timer.gs
 * Session timer sidebar - main entry point.
 */

function openTimer() {
  const template = HtmlService.createTemplateFromFile('Timer_UI');
  template.topicsJson = JSON.stringify(getTopicsList());
  
  const html = template.evaluate()
    .setWidth(320)
    .setHeight(900);
  
  SpreadsheetApp.getUi().showSidebar(html);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function showReportIssueDialog(timestamp) {
  const template = HtmlService.createTemplateFromFile('ReportIssue_Dialog');
  template.timestamp = timestamp;
  
  const html = template.evaluate()
    .setWidth(400)
    .setHeight(520);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Report Violation');
}

function receiveIssueReport(issuesJson) {
  const cache = CacheService.getUserCache();
  cache.put('pendingIssues', issuesJson, 300);
  return issuesJson;
}

function getPendingIssues() {
  const cache = CacheService.getUserCache();
  const issues = cache.get('pendingIssues');
  if (issues) {
    cache.remove('pendingIssues');
  }
  return issues;
}
