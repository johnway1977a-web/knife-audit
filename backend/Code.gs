// Knife Audit Part C - bound Google Apps Script. Pilot only.
// Install in the private database via Extensions > Apps Script.
// Do not expose employee data through a public web app.
function testDatabase() {
  return checkPilotDatabase_(SpreadsheetApp.getActiveSpreadsheet());
}
function checkPilotDatabase_(ss) {
  if (!ss) throw new Error('Run from the script bound to the audit spreadsheet.');
  const required = {Audits:17, Verifiers:4, Settings:3};
  Object.keys(required).forEach(function(name) {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastColumn() !== required[name]) throw new Error('Invalid sheet: '+name);
  });
  const audit = ss.getSheetByName('Audits');
  const settings = ss.getSheetByName('Settings').getDataRange().getDisplayValues();
  if (!settings.some(r=>r[0]==='PILOT_ONLY'&&r[1].toUpperCase()==='TRUE')) throw new Error('Pilot mode required');
  if (ss.getSpreadsheetTimeZone()!=='America/Edmonton') throw new Error('Incorrect time zone');
  return 'Database checks passed; '+(audit.getLastRow()-1)+' records. No changes made.';
}
function validateAudit_(p) {
  if (!p || !Array.isArray(p.rows) || p.rows.length!==10) throw new Error('Exactly 10 boxes required');
  const badge=String(p.badge||'').split(',').map(s=>s.trim());
  if(badge.length===5&&badge[4]==='')badge.pop();
  if(badge.length!==4||!/^\d{1,20}$/.test(badge[0])||badge.slice(1).some(s=>!s||s.length>100))throw new Error('Invalid badge format');
  const seen=new Set(); let issue=false;
  const rows=p.rows.map(r=>{
    if(!r||!Number.isInteger(r.box)||r.box<1||r.box>10||seen.has(r.box))throw new Error('Invalid or repeated box');
    seen.add(r.box);
    if(!['In service','Stored','Missing'].includes(r.status))throw new Error('Invalid box status');
    const note=String(r.note||'').trim();
    if(note.length>300)throw new Error('Box note too long');
    if(r.status!=='In service'){issue=true;if(!note)throw new Error('Box '+r.box+' requires a note');}
    if(r.status==='Missing')return {box:r.box,status:r.status,qty:[null,null,null],checks:[null,null,null],note:note};
    if(!Array.isArray(r.qty)||r.qty.length!==3||!Array.isArray(r.checks)||r.checks.length!==3)throw new Error('Incomplete box '+r.box);
    const qty=r.qty.map(v=>{if((typeof v!=='string'&&typeof v!=='number')||String(v).trim()===''||!/^\d+$/.test(String(v))||!Number.isInteger(Number(v))||Number(v)<0||Number(v)>999)throw new Error('Invalid quantity in box '+r.box);return Number(v)});
    if(qty.some(v=>v!==1))issue=true;
    if(r.checks.some(v=>!['Pass','Fail','Not inspected'].includes(v)))throw new Error('Incomplete inspection for box '+r.box);
    if(r.checks.some(v=>v!=='Pass'))issue=true;
    return {box:r.box,status:r.status,qty:qty,checks:r.checks.slice(),note:note};
  }).sort((a,b)=>a.box-b.box);
  const comments=String(p.comments||'').trim();
  if(comments.length>2000||(issue&&!comments))throw new Error('Discrepancies require comments (max 2000 characters)');
  return {badge:badge,rows:rows,comments:comments,issue:issue};
}
// Private editor-only test; no web endpoint and no emails.
function testValidation() {
  const p={badge:'000999001,JANE,NA.,SAMPLE,',rows:Array.from({length:10},(_,i)=>({box:i+1,status:'In service',qty:[1,1,1],checks:['Pass','Pass','Pass'],note:''})),comments:''};
  if(validateAudit_(p).issue)throw new Error('Normal audit flagged');
  p.rows[2].qty[1]=0;
  let rejected=false;try{validateAudit_(p)}catch(e){rejected=true}
  if(!rejected)throw new Error('Missing comment accepted');
  p.comments='Fictional test: Box 3 bread knife missing';
  if(!validateAudit_(p).issue)throw new Error('Missing knife not flagged');
  Logger.log('Validation tests passed. No data saved.');
}


function testSaveAudit() {
  const payload = {
    badge: '000999001,JANE,NA.,SAMPLE,',
    rows: Array.from({length: 10}, (_, i) => ({
      box: i + 1, status: 'In service', qty: [1, 1, 1],
      checks: ['Pass', 'Pass', 'Pass'], note: ''
    })),
    comments: ''
  };
  const result = saveAudit_('TEST-KA-0001', payload);
  Logger.log(result + ': TEST-KA-0001. Verified one pending row, original timestamp, and all 30 knives.');
}

function saveAudit_(auditId, payload, ss = SpreadsheetApp.getActiveSpreadsheet()) {
  checkPilotDatabase_(ss);
  if (!/^[A-Z0-9-]{1,64}$/.test(auditId)) throw new Error('Invalid audit ID');
  const audit = validateAudit_(payload);
  const [employeeId, firstName, region, lastName] = audit.badge;
  const details = JSON.stringify(audit.rows);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = ss.getSheetByName('Audits');
    const records = sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 1) : null;
    const find = () => records && records.createTextFinder(auditId).matchEntireCell(true).findAll();
    const matches = find() || [];
    if (matches.length > 1) throw new Error('Duplicate audit IDs already exist');
    const row = matches.length ? matches[0].getRow() : sheet.getLastRow() + 1;
    const data = sheet.getRange(row, 1, 1, 9);
    const submitted = new Date().toISOString();
    const month = formatAlbertaAuditTime_(new Date(submitted), 'yyyy-MM');
    const fields = [employeeId, firstName + ' ' + lastName, region];
    if (!matches.length) {
      sheet.getRange(row, 1, 1, 9).setNumberFormat('@');
      const literal = value => value ? "'" + value : '';
      data.setValues([[auditId, submitted, month, ...fields.map(literal),
        'Pending verification', literal(audit.comments), details]]);
      SpreadsheetApp.flush();
    }
    const saved = data.getDisplayValues()[0];
    if (saved[0] !== auditId || !Number.isFinite(Date.parse(saved[1])) ||
        saved[2] !== formatAlbertaAuditTime_(new Date(saved[1]), 'yyyy-MM') ||
        saved[3] !== fields[0] || saved[4] !== fields[1] || saved[5] !== fields[2] ||
        saved[6] !== 'Pending verification' || saved[7] !== audit.comments || saved[8] !== details) {
      throw new Error('Saved audit differs from the expected pending record');
    }
    return matches.length ? 'Duplicate prevented' : 'Saved';
  } finally {
    lock.releaseLock();
  }
}

function testAuditEmail() {
  testDatabase();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = ss.getSheetByName('Settings').getDataRange().getDisplayValues();
    const recipients = settings.filter(row => row[0] === 'PILOT_EMAIL_TO');
    const recipient = recipients.length === 1 ? recipients[0][1].trim() : '';
    if (!/^[^\s,;@]+@[^\s,;@]+\.[^\s,;@]+$/.test(recipient)) {
      throw new Error('Configure a single pilot email recipient in Settings');
    }
    const sheet = ss.getSheetByName('Audits');
    const id = 'TEST-KA-0001';
    const matches = sheet.getRange('A:A').createTextFinder(id).matchEntireCell(true).findAll();
    if (matches.length !== 1 || sheet.getRange(matches[0].getRow(), 7).getValue() !== 'Pending verification') {
      throw new Error('One pending fictional audit is required');
    }
    const status = sheet.getRange(matches[0].getRow(), 17);
    if (status.getValue() === 'Pilot email sent') {
      Logger.log('Pilot email already sent for ' + id);
      return;
    }
    if (status.getValue()) throw new Error('Review the existing email status before retrying');
    if (MailApp.getRemainingDailyQuota() < 1) throw new Error('Mail quota unavailable');
    status.setValue('Pilot email sending');
    SpreadsheetApp.flush();
    MailApp.sendEmail(recipient, '[TEST] YYC Knife Audit ' + id,
      'This is a delivery test for fictional audit ' + id + '. The audit is pending verification. No action is required.');
    status.setValue('Pilot email sent');
    SpreadsheetApp.flush();
    Logger.log('Pilot email sent for ' + id);
  } finally {
    lock.releaseLock();
  }
}

function formatAlbertaAuditTime_(instant, pattern) {
  // Alberta Time is UTC-06:00 year-round from November 1, 2026.
  const transition = Date.UTC(2026, 10, 1, 8);
  if (instant.getTime() < transition) {
    return Utilities.formatDate(instant, 'America/Edmonton', pattern);
  }
  const localClock = new Date(instant.getTime() - 6 * 60 * 60 * 1000);
  return Utilities.formatDate(localClock, 'GMT', pattern);
}

function auditTimestampLabel_(instant) {
  if (instant.getTime() < Date.UTC(2026, 10, 1, 8)) {
    return Utilities.formatDate(instant, 'America/Edmonton', 'yyyy-MM-dd HH:mm z');
  }
  return formatAlbertaAuditTime_(instant, 'yyyy-MM-dd HH:mm') + ' ABT';
}
