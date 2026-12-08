// Knife Audit Part C - bound Google Apps Script. Pilot only.
// Install in the private database via Extensions > Apps Script.
// Do not expose employee data through a public web app.
function testDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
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
