// ================================================================
// VECTOR CLASSES — SheetManager.gs  v2.2
// CRITICAL FIX: Uses clearContent() instead of setValues() so
// formulas (fee calc, totals) are preserved in the new sheet.
// ================================================================

function createNewMonthSheet(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Admin/management only.'};
  try {
    var ss       = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var batch    = payload.batchPrefix;   // e.g. "Batch '27"
    var newMonth = payload.month;
    var newYear  = parseInt(payload.year);
    var newName  = batch + ' ' + newMonth + ' ' + newYear;

    if (ss.getSheetByName(newName))
      return {error:'Sheet "'+newName+'" already exists.'};

    var mIdx         = MONTHS.indexOf(newMonth);
    var prevMonthIdx = mIdx - 1 < 0 ? 11 : mIdx - 1;
    var prevYear     = mIdx === 0 ? newYear - 1 : newYear;
    var prevName     = batch + ' ' + MONTHS[prevMonthIdx] + ' ' + prevYear;
    var prevSheet    = ss.getSheetByName(prevName);

    if (!prevSheet) {
      // try without apostrophe
      prevSheet = ss.getSheetByName(prevName.replace("'",""));
    }
    if (!prevSheet)
      return {error:'Previous sheet not found: "'+prevName+'".\nCheck your sheet tab names match this format exactly.'};

    // ── Copy sheet — this preserves ALL formulas and formatting ──
    var newSheet = prevSheet.copyTo(ss);
    newSheet.setName(newName);
    ss.moveActiveSheet(ss.getSheets().length);

    var lastRow  = newSheet.getLastRow();
    if (lastRow < DATA_START_ROW)
      return {success:true, message:'Sheet created (empty): ' + newName};

    var numRows = lastRow - DATA_START_ROW + 1;

    // ── Read PREV_DUE values from PREVIOUS sheet BEFORE clearing ──
    // We need col Q (Total Due, index 16) from prevSheet per row
    var prevDueArr = prevSheet.getRange(DATA_START_ROW, MC.TOTAL_DUE+1, numRows, 1).getDisplayValues();

    // ── Clear only the columns that must reset ────────────────────
    // Receipt No: K = column 11
    newSheet.getRange(DATA_START_ROW, 11, numRows, 1).clearContent();
    // Exam cols:       S–AD = columns 19–30 (1-indexed)
    newSheet.getRange(DATA_START_ROW, 19, numRows, 12).clearContent();
    // Attendance cols: AE–AP = columns 31–42
    newSheet.getRange(DATA_START_ROW, 31, numRows, 12).clearContent();
    // Paid Amount:     P = column 16
    newSheet.getRange(DATA_START_ROW, 16, numRows, 1).clearContent();
    // Payment Date:    R = column 18
    newSheet.getRange(DATA_START_ROW, 18, numRows, 1).clearContent();

    // ── Set Previous Due (M = col 13) from previous month's Q ────
    var prevDueWrite = [];
    var idCol = newSheet.getRange(DATA_START_ROW, MC.STUDENT_ID+1, numRows, 1).getValues();
    for (var i = 0; i < numRows; i++) {
      if (!idCol[i][0]) {
        prevDueWrite.push(['']);
        continue;
      }
      var d = parseFloat(prevDueArr[i][0]) || 0;
      prevDueWrite.push([d > 0 ? d : 0]);
    }
    newSheet.getRange(DATA_START_ROW, MC.PREV_DUE+1, numRows, 1).setValues(prevDueWrite);

    SpreadsheetApp.flush();
    return {success:true, message:'✅ Sheet "'+newName+'" created. Dues carried forward from "'+prevName+'". All formulas preserved.'};
  } catch(e) {
    Logger.log('createNewMonthSheet: '+e.message);
    return {error:e.message};
  }
}

function autoCreateMonthlySheets() {
  var today = new Date();
  if (today.getDate() !== 1) return;
  var month = MONTHS[today.getMonth()];
  var year  = today.getFullYear();
  ["Batch '27", "Batch '26"].forEach(function(batch) {
    try { createNewMonthSheet(null, {batchPrefix:batch, month:month, year:year}); }
    catch(e) { Logger.log('autoCreate failed for '+batch+': '+e.message); }
  });
}

function createNewCostSheet(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Admin/management only.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var name = 'Cost Sheet '+payload.month+' '+String(payload.year).slice(2);
    if (ss.getSheetByName(name)) return {error:'Cost sheet "'+name+'" already exists.'};

    // Try to find a previous cost sheet to copy format from
    var prevCost = null;
    ss.getSheets().forEach(function(s){
      if (s.getName().toLowerCase().indexOf('cost sheet') !== -1) prevCost = s;
    });

    var ws;
    if (prevCost) {
      ws = prevCost.copyTo(ss);
      ws.setName(name);
      // Clear data rows (keep header rows 1-2)
      var lr = ws.getLastRow();
      if (lr > 2) ws.getRange(3, 1, lr-2, 13).clearContent();
    } else {
      ws = ss.insertSheet(name);
      ws.getRange(1,1,1,10).setValues([['Date','Category','Description','Amount','','Date','Teacher/Staff','Batch','Amount','Due/Advance']])
        .setFontWeight('bold').setBackground('#1a3a6b').setFontColor('#ffffff');
      ws.getRange(2,1,1,10).setValues([['খরচের বিবরণী','','','','','শিক্ষক পেমেন্ট','','','','']])
        .setFontWeight('bold').setBackground('#2d5a9e').setFontColor('#ffffff');
      ws.setFrozenRows(2);
      ws.getRange(1,12).setValue('মাসিক সারসংক্ষেপ').setFontWeight('bold');
      ws.getRange(2,12).setValue('মোট খরচ:');
      ws.getRange(2,13).setFormula('=SUM(D3:D200)');
      ws.getRange(3,12).setValue('শিক্ষক পেমেন্ট:');
      ws.getRange(3,13).setFormula('=SUM(I3:I200)');
      ws.getRange(4,12).setValue('মোট ব্যয়:');
      ws.getRange(4,13).setFormula('=M2+M3');
      ws.setColumnWidth(3,200);
    }
    ss.moveActiveSheet(ss.getSheets().length);
    SpreadsheetApp.flush();
    return {success:true, message:'Cost sheet created: '+name};
  } catch(e) { return {error:e.message}; }
}

function setupMonthlyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t){
    if (t.getHandlerFunction()==='autoCreateMonthlySheets') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoCreateMonthlySheets').timeBased().onMonthDay(1).atHour(0).create();
  Logger.log('Monthly trigger set.');
}
