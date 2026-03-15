// ================================================================
// VECTOR CLASSES — Attendance.gs  v2.0
// Saves ONE student's attendance at a time (no bulk load required)
// ================================================================

/**
 * Save attendance for one student.
 * payload = { sheetName, sheetRow, subject, totalClasses, attended }
 * attended can be 0 (= present 0 times / marked absent all month)
 */
function saveOneAttendance(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher' && user.subject!==payload.subject)
    return {error:'Access denied: own subject only.'};
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(payload.sheetName);
    if (!ws) return {error:'Sheet not found: '+payload.sheetName};
    var cols = SUBJ_ATT_COLS[payload.subject];
    if (!cols) return {error:'Unknown subject: '+payload.subject};
    var r = parseInt(payload.sheetRow);
    ws.getRange(r, cols.total+1).setValue(parseInt(payload.totalClasses)||0);
    ws.getRange(r, cols.attended+1).setValue(
      payload.attended===0||payload.attended==='0' ? 0 : (parseInt(payload.attended)||0)
    );
    SpreadsheetApp.flush();
    return {success:true};
  } catch(e) {
    Logger.log('saveOneAttendance: '+e.message);
    return {error:e.message};
  }
}

/**
 * Get current attendance for one student (for pre-filling picker)
 */
function getOneAttendance(token, sheetName, sheetRow, subject) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws   = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found.'};
    var cols = SUBJ_ATT_COLS[subject];
    if (!cols) return {error:'Unknown subject.'};
    var row = ws.getRange(parseInt(sheetRow), 1, 1, 42).getDisplayValues()[0];
    return {
      totalClasses: row[cols.total]  || '0',
      attended:     row[cols.attended] || '0'
    };
  } catch(e) {return {error:e.message};}
}
