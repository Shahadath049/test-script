// ================================================================
// VECTOR CLASSES — Payments.gs  v3.0
// Receipt system + receiver list management
// ================================================================

function getPaymentData(token, sheetName) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws   = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: '+sheetName};
    var data = ws.getDataRange().getDisplayValues();
    var students = [];
    for (var i=2; i<data.length; i++) {
      var row = data[i];
      if (!row[MC.STUDENT_ID]||!row[MC.FULL_NAME]) continue;
      var enrolled = [];
      Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
        if (String(row[SUBJ_ENROLL_COL[s]]).toUpperCase()==='TRUE') enrolled.push(s);
      });
      var calcTotal = enrolled.reduce(function(sum,s){return sum+(FEE_RATES[s]||0);},0);
      students.push({
        id:row[MC.STUDENT_ID].trim(), name:row[MC.FULL_NAME].trim(), sheetRow:i+1,
        enrolled:enrolled, calcTotal:calcTotal,
        addDiscount:parseFloat(row[MC.ADD_DISCOUNT])||0,
        prevDue:parseFloat(row[MC.PREV_DUE])||0,
        payable:parseFloat(row[MC.PAYABLE])||calcTotal,
        totalPayable:parseFloat(row[MC.TOTAL_PAYABLE])||calcTotal,
        paid:parseFloat(row[MC.PAID_AMOUNT])||0,
        totalDue:parseFloat(row[MC.TOTAL_DUE])||(calcTotal-(parseFloat(row[MC.PAID_AMOUNT])||0)),
        payDate:row[MC.PAY_DATE]||'', receiptNo:row[MC.RECEIPT_NO]||''
      });
    }
    var fullyPaid=students.filter(function(s){return s.totalDue<=0&&s.paid>0;}).length;
    var unpaid=students.filter(function(s){return s.paid===0;}).length;
    return {sheetName:sheetName, students:students,
      summary:{total:students.length,fullyPaid:fullyPaid,
        partial:students.length-fullyPaid-unpaid,unpaid:unpaid,
        totalCollected:students.reduce(function(s,r){return s+r.paid;},0),
        totalDueAll:students.reduce(function(s,r){return s+(r.totalDue>0?r.totalDue:0);},0)}};
  } catch(e) {return {error:e.message};}
}

function getStudentForPayment(token, sheetName, studentId) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws   = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: '+sheetName};
    var data = ws.getDataRange().getDisplayValues();
    for (var i=2; i<data.length; i++) {
      var row = data[i];
      if (!row[MC.STUDENT_ID]||row[MC.STUDENT_ID].trim()!==studentId.trim()) continue;
      var enrolled=[];
      Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
        if (String(row[SUBJ_ENROLL_COL[s]]).toUpperCase()==='TRUE') enrolled.push(s);
      });
      var batchType='HSC ACADEMIC';
      var sn=sheetName.toLowerCase();
      if(sn.indexOf('test')!==-1) batchType='TEST BATCH';
      else if(sn.indexOf('ssc')!==-1) batchType='SSC ACADEMIC';
      else if(sn.indexOf('adm')!==-1) batchType='ADMISSION';
      var monthName=''; MONTHS.forEach(function(m){if(sheetName.indexOf(m)!==-1)monthName=m;});
      var ym=sheetName.match(/\d{4}/); var yearStr=ym?ym[0]:'';
      return {student:{
        id:row[MC.STUDENT_ID].trim(), name:row[MC.FULL_NAME].trim(),
        sheetRow:i+1, enrolled:enrolled, batchType:batchType,
        monthName:monthName, yearStr:yearStr, sheetName:sheetName,
        addDiscount:parseFloat(row[MC.ADD_DISCOUNT])||0,
        prevDue:parseFloat(row[MC.PREV_DUE])||0,
        payable:parseFloat(row[MC.PAYABLE])||0,
        totalPayable:parseFloat(row[MC.TOTAL_DUE])||0,
        paid:parseFloat(row[MC.PAID_AMOUNT])||0,
        totalDue:parseFloat(row[MC.TOTAL_DUE])||0,
        payDate:row[MC.PAY_DATE]||'', receiptNo:row[MC.RECEIPT_NO]||''
      }};
    }
    return {error:'Student not found: '+studentId};
  } catch(e){return {error:e.message};}
}

function savePaymentWithReceipt(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss=SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws=ss.getSheetByName(payload.sheetName);
    if(!ws) return {error:'Sheet not found.'};
    var r=parseInt(payload.sheetRow);
    // Add new payment to existing paid amount
    var existingPaid = parseFloat(ws.getRange(r,MC.PAID_AMOUNT+1).getValue())||0;
    var newTotal = existingPaid + (parseFloat(payload.paidAmount)||0);
    ws.getRange(r,MC.PAID_AMOUNT+1).setValue(newTotal);
    var dt=payload.payDate||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'M/d/yyyy');
    ws.getRange(r,MC.PAY_DATE+1).setValue(dt);
    if(payload.receiptNo&&payload.receiptNo.trim()!=='')
      ws.getRange(r,MC.RECEIPT_NO+1).setValue(payload.receiptNo.trim());
    if(payload.addDiscount!==undefined&&payload.addDiscount!=='')
      ws.getRange(r,MC.ADD_DISCOUNT+1).setValue(parseFloat(payload.addDiscount)||0);
    SpreadsheetApp.flush();
    var upd=ws.getRange(r,1,1,18).getDisplayValues()[0];
    return {success:true, message:'Payment saved.',
      receiptData:{id:upd[MC.STUDENT_ID],name:upd[MC.FULL_NAME],
        paidAmount:upd[MC.PAID_AMOUNT],payDate:upd[MC.PAY_DATE],
        receiptNo:upd[MC.RECEIPT_NO],prevDue:upd[MC.PREV_DUE],
        totalDue:upd[MC.TOTAL_DUE],totalPayable:upd[MC.TOTAL_PAYABLE]}};
  } catch(e){Logger.log('savePayment: '+e.message);return {error:e.message};}
}

function savePaymentRecord(token, payload){ return savePaymentWithReceipt(token,payload); }

function getReceiverList(token) {
  var user=validateSession(token); if(!user) return {error:'Session expired.'};
  var raw=PropertiesService.getScriptProperties().getProperty('VC_RECEIVERS');
  return {receivers: raw?JSON.parse(raw):['Taaseen','Rubel','Shahadath']};
}

function saveReceiverList(token, names) {
  var user=validateSession(token); if(!user) return {error:'Session expired.'};
  if(user.role!=='admin') return {error:'Admin only.'};
  PropertiesService.getScriptProperties().setProperty('VC_RECEIVERS',JSON.stringify(names));
  return {success:true};
}

function updateStudentMeta(token, payload) {
  var user=validateSession(token); if(!user) return {error:'Session expired.'};
  if(user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss=SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws=ss.getSheetByName(payload.sheetName); if(!ws) return {error:'Sheet not found.'};
    var r=parseInt(payload.sheetRow);
    if(payload.prevDue!==undefined) ws.getRange(r,MC.PREV_DUE+1).setValue(parseFloat(payload.prevDue)||0);
    var subjMap={'Physics':MC.PHYSICS,'Chemistry':MC.CHEMISTRY,'Math':MC.MATH,
      'Biology':MC.BIOLOGY,'Bangla & ICT':MC.BANGLA_ICT,'English':MC.ENGLISH};
    if(payload.enrolled&&Array.isArray(payload.enrolled)){
      Object.keys(subjMap).forEach(function(s){ws.getRange(r,subjMap[s]+1).setValue(payload.enrolled.includes(s));});
    }
    SpreadsheetApp.flush(); return {success:true,message:'Updated.'};
  } catch(e){return {error:e.message};}
}

function clearReceiptColumn(token, sheetName) {
  var user=validateSession(token); if(!user) return {error:'Session expired.'};
  if(user.role!=='admin') return {error:'Admin only.'};
  try {
    var ss=SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws=ss.getSheetByName(sheetName); if(!ws) return {error:'Sheet not found.'};
    var lr=ws.getLastRow();
    if(lr>=DATA_START_ROW) ws.getRange(DATA_START_ROW,MC.RECEIPT_NO+1,lr-DATA_START_ROW+1,1).clearContent();
    SpreadsheetApp.flush(); return {success:true,message:'Column K cleared in '+sheetName};
  } catch(e){return {error:e.message};}
}
