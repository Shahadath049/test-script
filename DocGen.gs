// ================================================================
// VECTOR CLASSES — DocGen.gs  v1.0
// Document generation: batch assignments + printable sheets
// NEW FILE — does not modify any existing functions
// ================================================================

// ── Get all students with batch assignments from column C ─────────
function getBatchAssignments(token, sheetName) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: "'+sheetName+'"'};
    var data = ws.getDataRange().getDisplayValues();
    var students = [];
    var batchSet = {};
    for (var i = DATA_START_ROW - 1; i < data.length; i++) {
      var row = data[i];
      if (!row[MC.STUDENT_ID] || !row[MC.FULL_NAME]) continue;
      var enrolled = {};
      Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
        enrolled[s] = String(row[SUBJ_ENROLL_COL[s]]).toUpperCase() === 'TRUE';
      });
      var batchName = (row[MC.REFERRED_BY] || '').trim();
      if (batchName) batchSet[batchName] = true;
      students.push({
        id:       row[MC.STUDENT_ID].trim(),
        name:     row[MC.FULL_NAME].trim(),
        batch:    batchName,
        enrolled: enrolled,
        sheetRow: i + 1
      });
    }
    return {
      students:   students,
      batchNames: Object.keys(batchSet).sort()
    };
  } catch(e) {
    Logger.log('getBatchAssignments: ' + e.message);
    return {error: e.message};
  }
}

// ── Bulk-save batch assignments (writes column C) ─────────────────
function saveBatchAssignments(token, sheetName, updates) {
  // updates = [{sheetRow:3, batch:'Cipher'}, ...]
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role === 'teacher') return {error:'Admin/management only.'};
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found.'};
    updates.forEach(function(u){
      ws.getRange(parseInt(u.sheetRow), MC.REFERRED_BY + 1).setValue(u.batch || '');
    });
    SpreadsheetApp.flush();
    return {success: true, message: 'Batch assignments saved for ' + updates.length + ' students.'};
  } catch(e) {
    Logger.log('saveBatchAssignments: ' + e.message);
    return {error: e.message};
  }
}

// ── Get document data for printing ───────────────────────────────
// Returns structured data for attendance/exam/topic sheets
// ── Validate a print token (different from session token) ────────
// Print tokens are stored in ScriptProperties with a timestamp.
// They are valid for 30 minutes and single-use is not required
// (same sheet can be printed multiple times in one session).
function validatePrintToken(ptoken) {
  if (!ptoken) return false;
  var raw = PropertiesService.getScriptProperties().getProperty('VC_PRINT_' + ptoken);
  if (!raw) return false;
  var rec = JSON.parse(raw);
  // 30-minute expiry
  if (Date.now() - rec.ts > 30 * 60 * 1000) {
    PropertiesService.getScriptProperties().deleteProperty('VC_PRINT_' + ptoken);
    return false;
  }
  return true;
}

// Called by portal BEFORE opening print window — returns a short-lived print token
function createPrintToken(sessionToken) {
  var user = validateSession(sessionToken);
  if (!user) return {error:'Session expired.'};
  var ptoken = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty(
    'VC_PRINT_' + ptoken,
    JSON.stringify({ts: Date.now(), user: user.username})
  );
  return {printToken: ptoken};
}

// ── Pure data fetch (no auth — called server-side from doGet) ────
function fetchDocumentData(sheetName, batchName, subject) {
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: "'+sheetName+'"'};
    var data = ws.getDataRange().getDisplayValues();
    var students = [];
    for (var i = DATA_START_ROW - 1; i < data.length; i++) {
      var row = data[i];
      if (!row[MC.STUDENT_ID] || !row[MC.FULL_NAME]) continue;
      var studentBatch = (row[MC.REFERRED_BY] || '').trim();
      if (batchName && batchName !== '__ALL__' && studentBatch !== batchName) continue;
      if (subject && subject !== '__ALL__') {
        var enrollCol = SUBJ_ENROLL_COL[subject];
        if (enrollCol === undefined) continue;
        if (String(row[enrollCol]).toUpperCase() !== 'TRUE') continue;
      }
      students.push({ id: row[MC.STUDENT_ID].trim(), name: row[MC.FULL_NAME].trim() });
    }
    var month = '';
    MONTHS.forEach(function(m){ if (sheetName.indexOf(m) !== -1) month = m; });
    var yearMatch = sheetName.match(/\d{4}/);
    var year = yearMatch ? yearMatch[0] : '';
    return {
      students:  students,
      batchName: batchName === '__ALL__' ? 'All Students' : (batchName || 'All Students'),
      subject:   subject   === '__ALL__' ? '' : (subject || ''),
      month:     month + (year ? ' ' + year : ''),
      sheetName: sheetName
    };
  } catch(e) {
    Logger.log('fetchDocumentData: ' + e.message);
    return {error: e.message};
  }
}

// ── Auth-protected version (still used by portal for batch assignments etc) ──
function getDocumentData(token, sheetName, batchName, subject) {
  var ok = validateSession(token) || validatePrintToken(token);
  if (!ok) return {error:'Session expired.'};
  return fetchDocumentData(sheetName, batchName, subject);
}

// ── Serve the printable document page ────────────────────────────
function serveDocPage(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var data = getDocumentData(token, payload.sheetName, payload.batchName, payload.subject);
    if (data.error) return {error: data.error};
    data.docType = payload.docType; // 'attendance' | 'exam' | 'topic'
    return {success: true, data: data};
  } catch(e) {
    return {error: e.message};
  }
}
