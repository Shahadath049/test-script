// ================================================================
// VECTOR CLASSES — API.gs
// REST API router for Netlify-hosted frontend
// All requests come as POST with JSON body:
// { action: 'functionName', payload: {...}, token: 'xxx' }
// ================================================================

function doPost(e) {
  try {
    var body    = JSON.parse(e.postData.contents);
    var action  = body.action  || '';
    var payload = body.payload || {};
    var token   = body.token   || '';

    var result = routeAction_(action, token, payload);

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    Logger.log('doPost error: ' + err.message);
    return ContentService
      .createTextOutput(JSON.stringify({error: 'Server error: ' + err.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function routeAction_(action, token, payload) {
  switch(action) {

    // ── Auth ──────────────────────────────────────────────────
    case 'login':
      return login(payload.username, payload.password);
    case 'logout':
      return logout(token);
    case 'getWebAppUrl':
      return {url: ScriptApp.getService().getUrl()};
    case 'getClientConfig':
      return getClientConfig(token);

    // ── Dashboard ────────────────────────────────────────────
    case 'getDashboardStats':
      return getDashboardStats(token);
    case 'getDashboardCostSummary':
      return getDashboardCostSummary(token, payload.sheetName);
    case 'getFinancialAudit':
      return getFinancialAudit(token, payload.limit, payload.btn);

    // ── Sheets ───────────────────────────────────────────────
    case 'getMonthlySheetNames':
      return getMonthlySheetNames(token);
    case 'getStudentSheetNames':
      return getStudentSheetNames(token);
    case 'getCostSheetNames':
      return getCostSheetNames(token);
    case 'createNewMonthSheet':
      return createNewMonthSheet(token, payload);
    case 'createNewCostSheet':
      return createNewCostSheet(token, payload);

    // ── Attendance ───────────────────────────────────────────
    case 'getStudentIds':
      return getStudentIds(token, payload.sheetName, payload.subject);
    case 'saveOneAttendance':
      return saveOneAttendance(token, payload);

    // ── Exams ────────────────────────────────────────────────
    case 'saveOneExam':
      return saveOneExam(token, payload);

    // ── Notebook ─────────────────────────────────────────────
    case 'getNotebookStudents':
      return getNotebookStudents(token, payload.batchNum, payload.subject);
    case 'saveOneNotebook':
      return saveOneNotebook(token, payload);

    // ── Payments ─────────────────────────────────────────────
    case 'getPaymentData':
      return getPaymentData(token, payload.sheetName);
    case 'getStudentForPayment':
      return getStudentForPayment(token, payload.sheetName, payload.studentId);
    case 'savePaymentRecord':
      return savePaymentRecord(token, payload);
    case 'savePaymentWithReceipt':
      return savePaymentWithReceipt(token, payload);
    case 'getReceiverList':
      return getReceiverList(token);
    case 'saveReceiverList':
      return saveReceiverList(token, payload.names);

    // ── Students ─────────────────────────────────────────────
    case 'getStudentMonthlyRow':
      return getStudentMonthlyRow(token, payload.sheetName, payload.studentId);
    case 'getNextStudentId':
      return getNextStudentId(token);
    case 'admitNewStudent':
      return admitNewStudent(token, payload);
    case 'updateStudentEnrollment':
      return updateStudentEnrollment(token, payload);
    case 'getBatchAssignments':
      return getBatchAssignments(token, payload.sheetName);
    case 'saveBatchAssignments':
      return saveBatchAssignments(token, payload);

    // ── Analytics ────────────────────────────────────────────
    case 'getStudentAnalytics':
      return getStudentAnalytics(token, payload.studentId);

    // ── Cost Sheet ───────────────────────────────────────────
    case 'getCostData':
      return getCostData(token, payload.sheetName);
    case 'addExpenseRecord':
      return addExpenseRecord(token, payload);
    case 'addTeacherPayment':
      return addTeacherPayment(token, payload);

    // ── Doc Generator ────────────────────────────────────────
    case 'getDocumentData':
      return getDocumentData(token, payload);
    case 'generatePrintHtml':
      return generatePrintHtml(token, payload.sheetName, payload.batchName, payload.subject, payload.docType);

    // ── Chat ─────────────────────────────────────────────────
    case 'getChatMessages':
      return getChatMessages(token);
    case 'sendChatMessage':
      return sendChatMessage(token, payload);
    case 'sendChatFile':
      return sendChatFile(token, payload);
    case 'getContactInfo':
      return getContactInfo(token);
    case 'saveContactInfo':
      return saveContactInfo(token, payload);

    // ── Mentor Comments ──────────────────────────────────────
    case 'getMentorComments':
      return getMentorComments(token, payload.studentId);
    case 'addMentorComment':
      return addMentorComment(token, payload);

    // ── AI ───────────────────────────────────────────────────
    case 'askAI':
      return askAI(token, payload.question, payload.sheetName, payload.conversationHistory);

    // ── Report Card ──────────────────────────────────────────
    case 'getSheetNames':
      return {sheets: getMonthlySheetNames(token).sheets || []};
    case 'generateReportCardHtml':
      return {html: generateReportCardHtml(payload.id, payload.sheetName)};

    // ── Student Portal ───────────────────────────────────────
    case 'getStudentPortalData':
      return getStudentPortalData(payload.token || token);
    case 'getStudentNotebookData':
      return getStudentNotebookData(payload.token || token);
    case 'studentLogin':
      return studentLogin_(payload.studentId, payload.name, payload.password);
    case 'studentSetPassword':
      return studentSetPassword_(payload.token || token, payload.studentId, payload.name, payload.password);

    default:
      return {error: 'Unknown action: ' + action};
  }
}

// ── Wrappers for functions that need minor signature adjustments ──

function getMonthlySheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var SKIP = ['student','data','cost','form responses','sheet5','mentor_comments','chat_log','student auth'];
    var names = ss.getSheets()
      .map(function(s){return s.getName();})
      .filter(function(n){
        var l = n.toLowerCase();
        return l.indexOf('batch') !== -1 && !SKIP.some(function(sk){return l.indexOf(sk)!==-1;});
      });
    return {sheets: names};
  } catch(e) { return {error: e.message}; }
}

function getCostSheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var css = SpreadsheetApp.openById(COST_SS_ID);
    var names = css.getSheets().map(function(s){return s.getName();})
      .filter(function(n){return n.toLowerCase().indexOf('cost sheet')!==-1;});
    return {sheets: names};
  } catch(e) { return {error: e.message}; }
}

function getStudentSheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss = SpreadsheetApp.openById(STUDENT_SS_ID);
    return {sheets: ss.getSheets().map(function(s){return s.getName();})};
  } catch(e) { return {error: e.message}; }
}

function getFinancialAudit(token, limit) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role === 'teacher') return {error:'Access denied.'};
  try {
    var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var lim = parseInt(limit) || 3;
    var SKIP = ['student','data','cost','form responses','sheet5','mentor_comments','chat_log','student auth'];
    var sheets = ss.getSheets().filter(function(s){
      var n = s.getName().toLowerCase();
      return n.indexOf('batch')!==-1 && !SKIP.some(function(sk){return n.indexOf(sk)!==-1;});
    }).slice(-lim);

    var results = [];
    sheets.forEach(function(ws){
      var data = ws.getRange(DATA_START_ROW,1,Math.max(1,ws.getLastRow()-DATA_START_ROW+1),17).getValues();
      var paid=0, due=0, count=0;
      data.forEach(function(row){
        if(!row[0]) return;
        count++;
        paid += parseFloat(row[15])||0;
        due  += parseFloat(row[16])||0;
      });
      results.push({sheetName:ws.getName(), paid:paid, due:due, count:count,
        revenue: paid, month: ws.getName().replace(/Batch '?\d+\s*/i,'')});
    });
    return {results: results};
  } catch(e) { return {error: e.message}; }
}

function getDocumentData(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    return fetchDocumentData(payload.sheetName||'', payload.batch||'__ALL__', payload.subject||'__ALL__');
  } catch(e) { return {error: e.message}; }
}

function generatePrintHtml(token, sheetName, batchName, subject, docType) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var data = fetchDocumentData(sheetName, batchName||'__ALL__', subject||'__ALL__');
    var tmpl = HtmlService.createTemplateFromFile('docgen_print');
    tmpl.SHEET   = sheetName;
    tmpl.BATCH   = batchName||'__ALL__';
    tmpl.SUBJECT = subject||'__ALL__';
    tmpl.DOCTYPE = docType||'attendance';
    tmpl.DOC_DATA = JSON.stringify(data);
    return {html: tmpl.evaluate().getContent()};
  } catch(e) { return {error: e.message}; }
}

function getDashboardCostSummary(token, sheetName) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role === 'teacher') return {error:'Access denied.'};
  try {
    return loadCostSheetData_(sheetName);
  } catch(e) { return {error: e.message}; }
}

// ── Student auth wrappers ─────────────────────────────────────
function studentLogin_(studentId, name, password) {
  // Delegate to existing StudentPortal.gs login
  return studentPortalLogin_(studentId, password);
}

function studentPortalLogin_(studentId, password) {
  try {
    // Check Student Auth sheet first
    var mss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var authWs = mss.getSheetByName('Student Auth');
    
    // Verify student exists in monthly sheets
    var ss2 = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var sheets = ss2.getSheets();
    var studentName = '';
    for (var si=0; si<sheets.length; si++) {
      var sn = sheets[si].getName().toLowerCase();
      if (sn.indexOf('batch') === -1 || sn.indexOf('student') !== -1 || sn.indexOf('auth') !== -1) continue;
      var data2 = sheets[si].getDataRange().getDisplayValues();
      for (var ri=2; ri<data2.length; ri++) {
        if (data2[ri][0] && data2[ri][0].trim() === studentId) {
          studentName = data2[ri][1] || studentId;
          break;
        }
      }
      if (studentName) break;
    }
    if (!studentName) return {success:false, message:'Student ID not found.'};
    
    // Check/set password in Student Auth sheet
    if (!authWs) {
      authWs = mss.insertSheet('Student Auth');
      authWs.getRange(1,1,1,3).setValues([['Student ID','Name','Password']]);
    }
    var authData = authWs.getDataRange().getValues();
    var found = false;
    for (var ai=1; ai<authData.length; ai++) {
      if (String(authData[ai][0]).trim() === studentId) {
        found = true;
        var storedPw = String(authData[ai][2]||'');
        if (storedPw === '' || storedPw === password) {
          // Update name if needed
          authWs.getRange(ai+1,2).setValue(studentName);
          var token = 'ST_'+studentId+'_'+Date.now();
          CacheService.getScriptCache().put('VC_ST_'+token,
            JSON.stringify({studentId:studentId,name:studentName}), 21600);
          return {success:true, token:token, studentId:studentId, name:studentName};
        }
        return {success:false, message:'Incorrect password.'};
      }
    }
    // First login - register automatically
    if (!found) {
      authWs.appendRow([studentId, studentName, password]);
      var token = 'ST_'+studentId+'_'+Date.now();
      CacheService.getScriptCache().put('VC_ST_'+token,
        JSON.stringify({studentId:studentId,name:studentName}), 21600);
      return {success:true, token:token, studentId:studentId, name:studentName};
    }
    return {success:false, message:'Login failed.'};
  } catch(e) { Logger.log('studentPortalLogin_: '+e.message); return {error:e.message}; }
}

function studentSetPassword_(token, studentId, name, password) {
  try {
    var ss = SpreadsheetApp.openById(STUDENT_SS_ID);
    var ws = ss.getSheetByName('Student Auth');
    if (!ws) {
      ws = ss.insertSheet('Student Auth');
      ws.getRange(1,1,1,3).setValues([['Student ID','Name','Password']]);
    }
    var data = ws.getDataRange().getValues();
    for (var i=1; i<data.length; i++) {
      if (String(data[i][0]).trim() === studentId) {
        ws.getRange(i+1,3).setValue(password);
        return {success:true, message:'Password set. Please login.'};
      }
    }
    // New registration
    ws.appendRow([studentId, name, password]);
    return {success:true, message:'Registered! Please login.'};
  } catch(e) { return {error: e.message}; }
}
