// ================================================================
// VECTOR CLASSES — Students.gs  v2.1
// ================================================================

function getNextStudentId(token, prefix) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Admin/management only.'};
  try {
    var maxN = 0;

    // ── Search student info sheet ─────────────────────────────────
    var sss    = SpreadsheetApp.openById(STUDENT_SS_ID);
    var sheets = sss.getSheets();
    sheets.forEach(function(ws) {
      var data = ws.getDataRange().getDisplayValues();
      data.forEach(function(row) {
        var id = String(row[0]).trim();
        if (id.startsWith(prefix)) {
          var n = parseInt(id.replace(prefix,'')) || 0;
          if (n > maxN) maxN = n;
        }
      });
    });

    // ── Search LATEST monthly sheet only (not all — too slow) ────
    var mss      = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var SKIP     = ['student','data','cost','form responses','sheet5'];
    var mSheets  = mss.getSheets();
    // Find latest monthly sheet
    var latestWs = null;
    for (var i = mSheets.length-1; i >= 0; i--) {
      var nl = mSheets[i].getName().toLowerCase();
      var skip = false;
      for (var w=0; w<SKIP.length; w++) { if (nl.indexOf(SKIP[w])!==-1){skip=true;break;} }
      if (!skip && nl.indexOf('batch') !== -1) { latestWs = mSheets[i]; break; }
    }
    if (latestWs) {
      var lastRow = latestWs.getLastRow();
      if (lastRow >= 3) {
        var idColData = latestWs.getRange(3, 1, lastRow-2, 1).getValues();
        idColData.forEach(function(row) {
          var id = String(row[0]).trim();
          if (id.startsWith(prefix)) {
            var n = parseInt(id.replace(prefix,'')) || 0;
            if (n > maxN) maxN = n;
          }
        });
      }
    }

    return {nextId: prefix + (maxN + 1).toString().padStart(2,'0')};
  } catch(e) { return {error:e.message}; }
}

function admitNewStudent(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Admin/management only.'};
  try {
    var today   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
    var enrolled = payload.enrolled || [];

    // ── 1. Write to Student Info Sheet ───────────────────────────
    var sss = SpreadsheetApp.openById(STUDENT_SS_ID);
    var sws = sss.getSheetByName(payload.studentSheetName);
    if (!sws) return {error:'Student sheet not found: "'+payload.studentSheetName+'".\nAvailable sheets: '+sss.getSheets().map(function(s){return s.getName();}).join(', ')};

    var existCheck = sws.getDataRange().getDisplayValues();
    for (var i=0; i<existCheck.length; i++) {
      if (String(existCheck[i][0]).trim() === payload.studentId.trim())
        return {error:'Student ID '+payload.studentId+' already exists.'};
    }

    var studentRowData = [
      payload.studentId, '', payload.name, payload.institution||'',
      payload.guardianName||'', payload.dob||'', '', '',
      payload.address||'', payload.contact||'', payload.guardianContact||'', payload.reference||'',
      '',
      enrolled.includes('Physics')    ? 'Yes':'',
      enrolled.includes('Chemistry')  ? 'Yes':'',
      enrolled.includes('Math')       ? 'Yes':'',
      enrolled.includes('Biology')    ? 'Yes':'',
      enrolled.includes('Bangla & ICT')? 'Yes':'',
      enrolled.includes('Bangla & ICT')? 'Yes':'',
      enrolled.includes('English')    ? 'Yes':'',
      today
    ];
    sws.getRange(sws.getLastRow()+1, 1, 1, studentRowData.length).setValues([studentRowData]);

    // ── 2. Write to Monthly Sheet ─────────────────────────────────
    var mss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var mws = mss.getSheetByName(payload.monthlySheetName);
    if (!mws) return {error:'Monthly sheet not found: "'+payload.monthlySheetName+'". Student info was saved to student sheet.'};

    var mData = mws.getDataRange().getDisplayValues();
    for (var i=2; i<mData.length; i++) {
      if (String(mData[i][MC.STUDENT_ID]).trim() === payload.studentId.trim())
        return {error:'Student ID already exists in monthly sheet. Info was already saved.'};
    }

    var mRow    = mws.getLastRow() + 1;
    var mRowData = new Array(42).fill('');
    mRowData[MC.STUDENT_ID]   = payload.studentId;
    mRowData[MC.FULL_NAME]    = payload.name;
    mRowData[MC.PHYSICS]      = enrolled.includes('Physics');
    mRowData[MC.CHEMISTRY]    = enrolled.includes('Chemistry');
    mRowData[MC.MATH]         = enrolled.includes('Math');
    mRowData[MC.BIOLOGY]      = enrolled.includes('Biology');
    mRowData[MC.BANGLA_ICT]   = enrolled.includes('Bangla & ICT');
    mRowData[MC.ENGLISH]      = enrolled.includes('English');
    mRowData[MC.ADD_DISCOUNT] = 0;
    mRowData[MC.PREV_DUE]     = 0;
    mws.getRange(mRow, 1, 1, mRowData.length).setValues([mRowData]);
    mws.getRange(mRow, MC.TOTAL_AMOUNT+1).setFormula('=(D'+mRow+'*800)+(E'+mRow+'*800)+(F'+mRow+'*800)+(G'+mRow+'*800)+(H'+mRow+'*600)+(I'+mRow+'*600)');
    mws.getRange(mRow, MC.PAYABLE+1).setFormula('=J'+mRow+'-IF(OR(K'+mRow+'=0,K'+mRow+'=""),L'+mRow+',J'+mRow+'*(K'+mRow+'/100))');
    mws.getRange(mRow, MC.TOTAL_PAYABLE+1).setFormula('=N'+mRow+'+M'+mRow);
    mws.getRange(mRow, MC.TOTAL_DUE+1).setFormula('=O'+mRow+'-P'+mRow);
    SpreadsheetApp.flush();
    return {success:true, message:'✅ '+payload.studentId+' ('+payload.name+') admitted to both sheets.'};
  } catch(e) {
    Logger.log('admitNewStudent: '+e.message);
    return {error:e.message};
  }
}

function getStudentSheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  var ss = SpreadsheetApp.openById(STUDENT_SS_ID);
  // Return ALL sheets (not just ones with "student" in the name)
  return {sheets: ss.getSheets().map(function(s){return s.getName();})};
}
