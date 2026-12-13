// The bound editor sets this private pointer before a restricted test deployment.
function configurePilotReviewDatabase() {
  testDatabase();
  PropertiesService.getScriptProperties().setProperty(
    'PILOT_REVIEW_DATABASE_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  const settings = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings').getDataRange().getDisplayValues();
  const recipient = settings.filter(row => row[0] === 'PILOT_EMAIL_TO');
  if (recipient.length !== 1 || !/^[^\s,;@]+@[^\s,;@]+\.[^\s,;@]+$/.test(recipient[0][1].trim())) {
    throw new Error('Configure a single private pilot recipient first.');
  }
  PropertiesService.getScriptProperties().setProperty('PILOT_REVIEW_EMAIL_TO', recipient[0][1].trim());
}

function doGet(event) {
  const form = event && event.parameter.page === 'audit';
  return HtmlService.createHtmlOutputFromFile(form ? 'PilotForm' : 'Review')
    .setTitle(form ? 'YYC Knife Audit Pilot' : 'YYC Knife Audit Review');
}

function getPilotReviewAudit(id) {
  const unavailable = () => new Error('Audit unavailable.');
  if (!isPilotAuditId_(id) || !Session.getActiveUser().getEmail()) throw unavailable();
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
    submitted: auditTimestampLabel_(new Date(row[1])),
    auditor: row[4],
    status: row[6],
    comments: row[7],
    boxes: JSON.parse(row[8])
  };
}

function completePilotAudit(id, signature) {
  if (!isPilotAuditId_(id) || typeof signature !== 'string' ||
      signature.length > 150000 || !/^data:image\/png;base64,iVBORw0KGgo[A-Za-z0-9+/]*={0,2}$/.test(signature)) {
    throw new Error('Draw a signature for the pilot audit first.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const ss = SpreadsheetApp.openById(properties.getProperty('PILOT_REVIEW_DATABASE_ID'));
    const sheet = ss.getSheetByName('Audits');
    const matches = sheet.getRange('A:A').createTextFinder(id).matchEntireCell(true).findAll();
    if (matches.length !== 1) throw new Error('Audit unavailable.');
    const range = sheet.getRange(matches[0].getRow(), 1, 1, 17);
    const row = range.getDisplayValues()[0];
    if (row[6] === 'Verified') {
      const verifier = requireAuditVerifier_(ss, {auditorId: row[3], status: 'Pending verification'});
      if (verifier.employeeId !== row[9] || !row[14] || !row[15]) throw new Error('Audit already verified.');
      return {pdfUrl: 'https://drive.google.com/open?id=' + encodeURIComponent(row[15])};
    }
    const audit = getPilotReviewAudit(id);
    const verifier = requireAuditVerifier_(ss, {auditorId: row[3], status: row[6]});
    const signedAt = new Date();
    const png = Utilities.newBlob(Utilities.base64Decode(signature.split(',')[1]), 'image/png', id + '-signature.png');
    const pdf = buildPilotPdf_(audit, verifier, signedAt, signature);
    const folderId = properties.getProperty('PILOT_REVIEW_FOLDER_ID');
    const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.createFolder('YYC Knife Audit Pilot Records');
    if (!folderId) properties.setProperty('PILOT_REVIEW_FOLDER_ID', folder.getId());
    if (folder.getSharingAccess() !== DriveApp.Access.PRIVATE ||
        folder.getEditors().length || folder.getViewers().length) {
      throw new Error('Pilot records folder must be private to the owner.');
    }
    const signatureFile = folder.createFile(png);
    let pdfFile;
    try {
      pdfFile = folder.createFile(pdf);
      const literal = value => value ? "'" + value : '';
      sheet.getRange(matches[0].getRow(), 7, 1, 10).setValues([[
        'Verified', literal(row[7]), row[8], literal(verifier.employeeId), literal(verifier.name),
        signedAt.toISOString(), '', 'Approved', signatureFile.getId(), pdfFile.getId()
      ]]);
      SpreadsheetApp.flush();
    } catch (error) {
      // The audit row is authoritative if the write succeeded but the response was interrupted.
      const recorded = range.getDisplayValues()[0];
      if (recorded[14] !== signatureFile.getId()) signatureFile.setTrashed(true);
      if (pdfFile && recorded[15] !== pdfFile.getId()) pdfFile.setTrashed(true);
      throw error;
    }
    return {pdfUrl: pdfFile.getUrl()};
  } finally {
    lock.releaseLock();
  }
}

function buildPilotPdf_(audit, verifier, signedAt, signature) {
  const escape = value => String(value ?? '—').replace(/[&<>"']/g,
    char => ({'&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'})[char]);
  const rows = audit.boxes.map(box => '<tr>' +
    [box.box, box.status, ...box.qty, ...box.checks, box.atp ?? '—', box.note].map(value =>
      '<td>' + escape(value) + '</td>').join('') + '</tr>').join('');
  const date = auditTimestampLabel_(signedAt);
  const markup = '<html><head><meta charset="utf-8"><style>@page{size:letter;margin:36pt}' +
    'body{font:10pt Arial;color:#172539}h1{font-size:19pt}table{border-collapse:collapse;width:100%}' +
    'td,th{border:1px solid #b8c4d1;padding:4px;text-align:left}img{width:240px;height:auto}</style></head>' +
    '<body><h1>YYC Knife Audit — Pilot</h1><p>Audit ' + escape(audit.id) + '</p><p>Auditor: ' +
    escape(audit.auditor) + ' · Submitted: ' + escape(audit.submitted) +
    '</p><table><thead><tr><th>Box</th><th>Status</th><th>C</th><th>B</th><th>P</th>' +
    '<th>Knife condition</th><th>Knives clean</th><th>Box clean</th><th>Monthly ATP</th><th>Notes</th></tr></thead><tbody>' +
    rows + '</tbody></table><p>Auditor comments: ' + escape(audit.comments || 'None') + '</p>' +
    '<p>Approved by ' + escape(verifier.name) + ' · ' + escape(date) + '</p>' +
    '<img alt="Verifier signature" src="' + signature + '"></body></html>';
  return Utilities.newBlob(markup, 'text/html', audit.id + '.html')
    .getAs(MimeType.PDF).setName(audit.id + '.pdf');
}


function isPilotAuditId_(id) {
  return typeof id === 'string' && /^(?:TEST-KA-0001|TEST-KA-[0-9A-F]{32})$/.test(id);
}

function submitPilotAudit(id, payload) {
  const identity = Session.getActiveUser().getEmail();
  if (!identity || identity !== Session.getEffectiveUser().getEmail()) throw new Error('Pilot owner sign-in required.');
  if (typeof id !== 'string' || !/^TEST-KA-[0-9A-F]{32}$/.test(id) ||
      !payload || payload.badge !== '000999001,JANE,NA.,SAMPLE,') {
    throw new Error('Use the designated fictional pilot badge.');
  }
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('PILOT_REVIEW_DATABASE_ID'));
  saveAudit_(id, payload, ss);
  const url = ScriptApp.getService().getUrl() + '?audit=' + encodeURIComponent(id);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = ss.getSheetByName('Audits');
    const cell = sheet.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
    const status = sheet.getRange(cell.getRow(), 17);
    if (status.getValue()) return {id, url, emailed: status.getValue() === 'Pilot review email sent'};
    const recipients = ss.getSheetByName('Settings').getDataRange().getDisplayValues()
      .filter(row => row[0] === 'PILOT_EMAIL_TO');
    const recipient = recipients.length === 1 ? recipients[0][1].trim().toLowerCase() : '';
    const requiredRecipient = PropertiesService.getScriptProperties().getProperty('PILOT_REVIEW_EMAIL_TO');
    if (!requiredRecipient || recipient !== requiredRecipient.toLowerCase()) return {id, url, emailed: false};
    status.setValue('Pilot review email sending');
    SpreadsheetApp.flush();
    try {
      MailApp.sendEmail(recipient, '[TEST] YYC Knife Audit ready for review',
        'Fictional audit ' + id + ' is pending verification.\n\nReview and sign:\n' + url);
      status.setValue('Pilot review email sent');
      SpreadsheetApp.flush();
      return {id, url, emailed: true};
    } catch (error) {
      console.error('Pilot review email could not be confirmed for ' + id);
      return {id, url, emailed: false};
    }
  } finally {
    lock.releaseLock();
  }
}
