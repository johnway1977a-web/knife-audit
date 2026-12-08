// The bound editor sets this private pointer before a restricted test deployment.
function configurePilotReviewDatabase() {
  testDatabase();
  PropertiesService.getScriptProperties().setProperty(
    'PILOT_REVIEW_DATABASE_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Review').setTitle('YYC Knife Audit Review');
}

function getPilotReviewAudit(id) {
  const unavailable = () => new Error('Audit unavailable.');
  if (id !== 'TEST-KA-0001' || !Session.getActiveUser().getEmail()) throw unavailable();
  const database = PropertiesService.getScriptProperties().getProperty('PILOT_REVIEW_DATABASE_ID');
  if (!database) throw unavailable();
  const ss = SpreadsheetApp.openById(database);
  const settings = ss.getSheetByName('Settings').getDataRange().getDisplayValues();
  if (!settings.some(([key, value]) => key === 'PILOT_ONLY' && value.trim().toUpperCase() === 'TRUE')) {
    throw unavailable();
  }
  const sheet = ss.getSheetByName('Audits');
  const matches = sheet.getRange('A:A').createTextFinder(id).matchEntireCell(true).findAll();
  if (matches.length !== 1) throw unavailable();
  const row = sheet.getRange(matches[0].getRow(), 1, 1, 9).getDisplayValues()[0];
  try {
    requireAuditVerifier_(ss, {auditorId: row[3], status: row[6]});
  } catch (error) {
    throw unavailable();
  }
  return {
    id,
    submitted: Utilities.formatDate(new Date(row[1]), 'America/Edmonton', 'yyyy-MM-dd HH:mm z'),
    auditor: row[4],
    status: row[6],
    comments: row[7],
    boxes: JSON.parse(row[8])
  };
}
