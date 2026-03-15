// ================================================================
// VECTOR CLASSES — Exams.gs  v2.1
// Supports plain obtained OR "CQ+MCQ=Total" format
// ================================================================

function saveOneExam(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  var slotSubjectMap = ['Physics','Chemistry','Biology','English','Math',''];
  if (user.role==='teacher') {
    var ss2 = slotSubjectMap[payload.slotIndex];
    if (ss2 && user.subject !== ss2) return {error:'Access denied: own subject only.'};
  }
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(payload.sheetName);
    if (!ws) return {error:'Sheet not found: '+payload.sheetName};
    var slot = EXAM_SLOT_COLS[parseInt(payload.slotIndex)];
    if (!slot) return {error:'Invalid slot.'};
    var r = parseInt(payload.sheetRow);
    ws.getRange(r, slot.total+1).setValue(parseInt(payload.totalMarks)||0);

    // Determine obtained value to save
    var obtainedVal;
    var cq  = payload.cq  !== undefined && payload.cq  !== '' ? parseInt(payload.cq)  : null;
    var mcq = payload.mcq !== undefined && payload.mcq !== '' ? parseInt(payload.mcq) : null;

    if (payload.obtained === 'Absent' || payload.obtained === '') {
      obtainedVal = payload.obtained;
    } else if (cq !== null && mcq !== null) {
      // Save as "CQ+MCQ=Total" format
      var total = cq + mcq;
      obtainedVal = cq + '+' + mcq + '=' + total;
    } else {
      obtainedVal = payload.obtained;
    }

    ws.getRange(r, slot.obtained+1).setValue(obtainedVal);
    SpreadsheetApp.flush();
    return {success:true};
  } catch(e) {
    Logger.log('saveOneExam: '+e.message);
    return {error:e.message};
  }
}

function getOneExam(token, sheetName, sheetRow, slotIndex) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws   = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found.'};
    var slot = EXAM_SLOT_COLS[parseInt(slotIndex)];
    if (!slot) return {error:'Invalid slot.'};
    var row  = ws.getRange(parseInt(sheetRow), 1, 1, 30).getDisplayValues()[0];
    return {total: row[slot.total]||'', obtained: row[slot.obtained]||''};
  } catch(e) { return {error:e.message}; }
}
