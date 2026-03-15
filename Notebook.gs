// ================================================================
// VECTOR CLASSES — Notebook.gs  v2.0
// ================================================================

// Get student list for notebook sheet (with chapter count)
function getNotebookStudents(token, batchNum, subject) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') {
    var myS = user.subject==='Math'?'Higher Math':user.subject;
    if (myS!==subject) return {error:'Access denied.'};
  }
  try {
    var ssId = NOTEBOOK_IDS[batchNum];
    if (!ssId) return {error:'No notebook for batch '+batchNum};
    var ss   = SpreadsheetApp.openById(ssId);
    var ws   = ss.getSheetByName(subject);
    if (!ws) return {error:'Sheet not found: '+subject};
    var data    = ws.getDataRange().getValues();
    var headers = data[0];
    // Count chapters (every 3 cols from col D = index 3)
    var chapters = [];
    for (var c=3; c<headers.length; c+=3) {
      if (headers[c]||data[1][c]) chapters.push({index:chapters.length, name:String(headers[c]||'Chapter '+(chapters.length+1))});
    }
    var students = [];
    for (var i=2; i<data.length; i++) {
      var sid = String(data[i][0]).trim();
      if (!sid) continue;
      students.push({id:sid, name:String(data[i][1]).trim(), sheetRow:i+1});
    }
    return {chapters:chapters, students:students};
  } catch(e) {return {error:e.message};}
}

// Get current notebook status for one student on one chapter
function getOneNotebook(token, batchNum, subject, sheetRow, chapterIndex) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss = SpreadsheetApp.openById(NOTEBOOK_IDS[batchNum]);
    var ws = ss.getSheetByName(subject);
    if (!ws) return {error:'Sheet not found.'};
    var startCol = 3 + (chapterIndex*3);
    var row = ws.getRange(parseInt(sheetRow), startCol+1, 1, 3).getValues()[0];
    var statusVal = row[0];
    var dateVal   = row[1];
    var fbRaw     = String(row[2]||'');
    var status = 'not_submitted';
    if (statusVal===true||String(statusVal).toUpperCase()==='TRUE') status='submitted';
    else if (String(statusVal).trim()==='🕒') status='pending';
    var dateStr = '';
    if (dateVal) {
      try {dateStr=Utilities.formatDate(new Date(dateVal),Session.getScriptTimeZone(),'dd/MM/yyyy');}
      catch(e){dateStr=String(dateVal);}
    }
    // Find matching preset index
    var presetIdx = -1;
    var prefix = fbRaw.startsWith('(G)')?'(G)':fbRaw.startsWith('(O)')?'(O)':fbRaw.startsWith('(R)')?'(R)':'';
    var fbText = prefix ? fbRaw.substring(3).trim() : fbRaw;
    for (var i=0; i<NOTEBOOK_REVIEWS.length; i++) {
      if (NOTEBOOK_REVIEWS[i].text===fbText) {presetIdx=i; break;}
    }
    return {status:status, date:dateStr, presetIdx:presetIdx, feedback:fbText};
  } catch(e) {return {error:e.message};}
}

// Save notebook review for one student on one chapter
function saveOneNotebook(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') {
    var myS = user.subject==='Math'?'Higher Math':user.subject;
    if (myS!==payload.subject) return {error:'Access denied.'};
  }
  try {
    var ssId = NOTEBOOK_IDS[payload.batchNum];
    if (!ssId) return {error:'No notebook for batch '+payload.batchNum};
    var ss = SpreadsheetApp.openById(ssId);
    var ws = ss.getSheetByName(payload.subject);
    if (!ws) return {error:'Sheet not found.'};
    var startCol = 3 + (parseInt(payload.chapterIndex)*3) + 1; // 1-indexed
    var r = parseInt(payload.sheetRow);
    // Status
    var sv = payload.status==='submitted'?true:(payload.status==='pending'?'🕒':false);
    ws.getRange(r, startCol).setValue(sv);
    // Date
    var dc = ws.getRange(r, startCol+1);
    if (payload.date) {
      try {
        var pts = payload.date.split('/');
        dc.setValue(new Date(parseInt(pts[2]),parseInt(pts[1])-1,parseInt(pts[0])));
      } catch(e) {dc.setValue(payload.date);}
    } else {dc.setValue(new Date());}
    // Feedback from preset index
    // Clear any data validation first to avoid "rejects input" errors
    var fc = ws.getRange(r, startCol+2);
    try { fc.clearDataValidations(); } catch(ev) {}
    var presetIdx = parseInt(payload.presetIdx);
    if (!isNaN(presetIdx) && presetIdx>=0 && presetIdx<NOTEBOOK_REVIEWS.length) {
      var rev = NOTEBOOK_REVIEWS[presetIdx];
      var colorPrefix = {green:'(G)',orange:'(O)',red:'(R)'}[rev.color]||'';
      fc.setValue(colorPrefix+rev.text);
    } else {
      fc.setValue('N/A');
    }
    SpreadsheetApp.flush();
    return {success:true};
  } catch(e) {Logger.log('saveOneNotebook: '+e.message); return {error:e.message};}
}
