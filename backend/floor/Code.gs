// Standalone floor intake. Deploy separately from the private review app.
function doPost(event) {
  try {
    const body = event && event.postData && event.postData.contents;
    if (!body || body.length > 20000) return reply_({ok: false, code: 'invalid'});
    const request = JSON.parse(body);
    const properties = PropertiesService.getScriptProperties();
    if (!enrolled_(request.tabletKey, properties)) return reply_({ok: false, code: 'enrolment'});
    if (typeof request.id !== 'string' || !/^TEST-KA-[0-9A-F]{32}$/.test(request.id) ||
        !request.audit || typeof request.audit.badge !== 'string') {
      return reply_({ok: false, code: 'invalid'});
    }
    const database = properties.getProperty('FLOOR_DATABASE_ID');
    const reviewUrl = properties.getProperty('FLOOR_PRIVATE_REVIEW_URL');
    const recipient = properties.getProperty('FLOOR_PILOT_RECIPIENT');
    if (!database || !/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(reviewUrl || '') ||
        !/^[^\s,;@]+@[^\s,;@]+\.[^\s,;@]+$/.test(recipient || '')) {
      return reply_({ok: false, code: 'configuration'});
    }
    const ss = SpreadsheetApp.openById(database);
    const settings = ss.getSheetByName('Settings').getDataRange().getDisplayValues();
    const expected = settings.filter(row => row[0] === 'PILOT_EMAIL_TO');
    if (expected.length !== 1 || expected[0][1].trim().toLowerCase() !== recipient.toLowerCase()) {
      return reply_({ok: false, code: 'configuration'});
    }
    try {
      saveAudit_(request.id, request.audit, ss);
    } catch (error) {
      return reply_({ok: false, code: 'save'});
    }
    const notified = notifyFloorReview_(ss, request.id, recipient, reviewUrl);
    return reply_({ok: true, id: request.id, notified});
  } catch (error) {
    return reply_({ok: false, code: 'unavailable'});
  }
}

function enrolled_(key, properties) {
  if (typeof key !== 'string' || !/^[a-f0-9]{64}$/.test(key)) return false;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, key)
    .map(byte => ((byte + 256) % 256).toString(16).padStart(2, '0')).join('');
  return properties.getProperty('FLOOR_TABLET_' + digest) === 'ACTIVE';
}

function notifyFloorReview_(ss, id, recipient, url) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = ss.getSheetByName('Audits');
    const row = sheet.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
    const status = sheet.getRange(row.getRow(), 17);
    const current = status.getValue();
    if (current) return current === 'Pilot review email sent';
    status.setValue('Pilot review email sending');
    SpreadsheetApp.flush();
    try {
      MailApp.sendEmail(recipient, '[TEST] YYC floor audit ready for review',
        'Floor audit ' + id + ' is pending verification.\n\nReview and sign:\n' + url + '?audit=' + encodeURIComponent(id));
      status.setValue('Pilot review email sent');
      SpreadsheetApp.flush();
      return true;
    } catch (error) {
      console.error('Floor audit notification unconfirmed: ' + id);
      return false;
    }
  } finally {
    lock.releaseLock();
  }
}

function reply_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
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
    if(r.status==='Missing')return {box:r.box,status:r.status,qty:[null,null,null],checks:[null,null,null],atp:'Not inspected',note:note};
    if(!Array.isArray(r.qty)||r.qty.length!==3||!Array.isArray(r.checks)||r.checks.length!==3)throw new Error('Incomplete box '+r.box);
    const qty=r.qty.map(v=>{if((typeof v!=='string'&&typeof v!=='number')||String(v).trim()===''||!/^\d+$/.test(String(v))||!Number.isInteger(Number(v))||Number(v)<0||Number(v)>999)throw new Error('Invalid quantity in box '+r.box);return Number(v)});
    if(qty.some(v=>v!==1))issue=true;
    if(r.checks.some(v=>!['Pass','Fail','Not inspected'].includes(v)))throw new Error('Incomplete inspection for box '+r.box);
    if(r.checks.some(v=>v!=='Pass'))issue=true;
    if(!['Pass','Fail','Not inspected'].includes(r.atp))throw new Error('Box '+r.box+' requires an ATP result');
    if(r.atp==='Fail'){
      issue=true;
      if(!note)throw new Error('Box '+r.box+' requires an ATP exception note');
    }
    return {box:r.box,status:r.status,qty:qty,checks:r.checks.slice(),atp:r.atp,note:note};
  }).sort((a,b)=>a.box-b.box);
  const comments=String(p.comments||'').trim();
  if(comments.length>2000||(issue&&!comments))throw new Error('Discrepancies require comments (max 2000 characters)');
  return {badge:badge,rows:rows,comments:comments,issue:issue};
}
function saveAudit_(auditId, payload, ss) {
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

function formatAlbertaAuditTime_(instant, pattern) {
  // Alberta Time is UTC-06:00 year-round from November 1, 2026.
  const transition = Date.UTC(2026, 10, 1, 8);
  if (instant.getTime() < transition) {
    return Utilities.formatDate(instant, 'America/Edmonton', pattern);
  }
  const localClock = new Date(instant.getTime() - 6 * 60 * 60 * 1000);
  return Utilities.formatDate(localClock, 'GMT', pattern);
}

