// Private authorization checks for the verifier pilot.
function requireAuditVerifier_(spreadsheet, audit) {
  const email = Session.getActiveUser().getEmail();
  const roster = spreadsheet.getSheetByName('Verifiers').getDataRange().getDisplayValues();
  return authorizeAuditVerifier_(email, roster.slice(1), audit);
}

function authorizeAuditVerifier_(email, roster, audit) {
  const normalizeEmail = value => String(value).trim().toLowerCase();
  const signedInEmail = normalizeEmail(email || '');
  if (!signedInEmail) throw new Error('SIGN_IN_REQUIRED');
  const matches = roster.filter(row => normalizeEmail(row[2]) === signedInEmail);
  if (matches.length !== 1 || String(matches[0][3]).trim().toUpperCase() !== 'TRUE') {
    throw new Error('VERIFIER_NOT_AUTHORIZED');
  }
  const [employeeId, name] = matches[0].map(value => String(value).trim());
  const auditorId = String(audit.auditorId || '').trim();
  if (!/^\d{1,20}$/.test(employeeId) || !name || !/^\d{1,20}$/.test(auditorId)) {
    throw new Error('INVALID_EMPLOYEE_RECORD');
  }
  if (roster.filter(row => String(row[0]).trim() === employeeId).length !== 1) {
    throw new Error('VERIFIER_NOT_AUTHORIZED');
  }
  if (employeeId.replace(/^0+(?=\d)/, '') === auditorId.replace(/^0+(?=\d)/, '')) {
    throw new Error('SELF_VERIFICATION');
  }
  if (audit.status !== 'Pending verification') throw new Error('AUDIT_NOT_PENDING');
  return {employeeId, name};
}

function testVerifierAuthorization() {
  testDatabase();
  const roster = [['000999002', 'Pilot Verifier', 'verifier@example.invalid', 'TRUE']];
  const email = roster[0][2];
  const audit = {auditorId: '000999001', status: 'Pending verification'};
  const verifier = authorizeAuditVerifier_(email.toUpperCase(), roster, audit);
  if (verifier.employeeId !== '000999002') throw new Error('Verifier ID changed');
  const cases = [
    ['', roster, audit, 'SIGN_IN_REQUIRED'],
    ['unknown@example.invalid', roster, audit, 'VERIFIER_NOT_AUTHORIZED'],
    [email, [[...roster[0].slice(0, 3), 'FALSE']], audit, 'VERIFIER_NOT_AUTHORIZED'],
    [email, [...roster, ...roster], audit, 'VERIFIER_NOT_AUTHORIZED'],
    [email, roster, {...audit, auditorId: '999002'}, 'SELF_VERIFICATION'],
    [email, roster, {...audit, status: 'Verified'}, 'AUDIT_NOT_PENDING']
  ];
  cases.forEach(([identity, entries, record, expected]) => {
    try {
      authorizeAuditVerifier_(identity, entries, record);
    } catch (error) {
      if (error.message === expected) return;
      throw error;
    }
    throw new Error('Expected ' + expected);
  });
  Logger.log('Seven verifier authorization checks passed using fictional data.');
}
