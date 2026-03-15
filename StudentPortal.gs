// ================================================================
// VECTOR CLASSES — StudentPortal.gs  v1.0
// Student login, password management, progress data
// ================================================================

var STUDENT_AUTH_SHEET = 'Student Auth';

function getStudentAuthSheet_() {
  var ss = SpreadsheetApp.openById(STUDENT_SS_ID);
  var ws = ss.getSheetByName(STUDENT_AUTH_SHEET);
  if (!ws) {
    ws = ss.insertSheet(STUDENT_AUTH_SHEET);
    ws.getRange(1,1,1,5).setValues([['StudentID','PasswordHash','Name','CreatedDate','LastLogin']]);
    ws.getRange(1,1,1,5).setFontWeight('bold').setBackground('#1a3a6b').setFontColor('#ffffff');
    ws.setFrozenRows(1);
  }
  return ws;
}

function hashPassword_(password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password);
  return bytes.map(function(b){ return (b < 0 ? b + 256 : b).toString(16).padStart(2,'0'); }).join('');
}

// ── Verify student exists in any monthly sheet ──────────────────
function findStudentInfo_(studentId, studentName) {
  var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
  var sheets = ss.getSheets();
  var SKIP = ['student','data','cost','form responses','sheet5','chat','mentor'];
  for (var si = sheets.length-1; si >= 0; si--) {
    var sn = sheets[si].getName().toLowerCase();
    var skip = false;
    for (var w=0; w<SKIP.length; w++) { if(sn.indexOf(SKIP[w])!==-1){skip=true;break;} }
    if (skip || sn.indexOf('batch')===-1) continue;
    var data = sheets[si].getDataRange().getDisplayValues();
    for (var i=2; i<data.length; i++) {
      if (!data[i][MC.STUDENT_ID]) continue;
      if (data[i][MC.STUDENT_ID].trim() === studentId.trim()) {
        // Name check (partial match, case-insensitive)
        var sheetName = data[i][MC.FULL_NAME]||'';
        if (studentName && sheetName.toLowerCase().indexOf(studentName.split(' ')[0].toLowerCase()) === -1)
          continue;
        return {found:true, name:sheetName.trim(), latestSheet:sheets[si].getName()};
      }
    }
  }
  return {found:false};
}

// ── Register student (first time) ───────────────────────────────
function studentRegister(studentId, studentName, password) {
  if (!studentId||!studentName||!password) return {error:'সব তথ্য পূরণ করুন।'};
  if (password.length < 6) return {error:'পাসওয়ার্ড কমপক্ষে ৬ অক্ষর হতে হবে।'};
  try {
    var info = findStudentInfo_(studentId, studentName);
    if (!info.found) return {error:'Student ID বা নাম সঠিক নয়। অনুগ্রহ করে আবার চেক করুন।'};

    var ws   = getStudentAuthSheet_();
    var data = ws.getDataRange().getValues();
    for (var i=1; i<data.length; i++) {
      if (String(data[i][0]).trim()===studentId.trim())
        return {error:'এই ID দিয়ে আগেই নিবন্ধন হয়েছে। লগইন করুন।'};
    }

    var hash = hashPassword_(password);
    var now  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
    ws.appendRow([studentId.trim(), hash, info.name, now, '']);
    return {success:true, message:'নিবন্ধন সফল হয়েছে! এখন লগইন করুন।'};
  } catch(e) { return {error:e.message}; }
}

// ── Student login ───────────────────────────────────────────────
function studentLogin(studentId, password) {
  if (!studentId||!password) return {success:false, message:'ID এবং পাসওয়ার্ড দিন।'};
  try {
    var ws   = getStudentAuthSheet_();
    var data = ws.getDataRange().getValues();
    var hash = hashPassword_(password);
    for (var i=1; i<data.length; i++) {
      if (String(data[i][0]).trim()===studentId.trim()) {
        if (data[i][1] !== hash) return {success:false, message:'পাসওয়ার্ড ভুল।'};
        // Update last login
        ws.getRange(i+1, 5).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'));
        // Issue student session token
        var token = 'STU_'+Utilities.getUuid();
        CacheService.getScriptCache().put('VC_STU_'+token,
          JSON.stringify({studentId:studentId.trim(), name:String(data[i][2])}), 21600);
        return {success:true, token:token, studentId:studentId.trim(), name:String(data[i][2])};
      }
    }
    return {success:false, message:'Student ID পাওয়া যায়নি। প্রথমে নিবন্ধন করুন।'};
  } catch(e) { return {success:false, message:e.message}; }
}

function validateStudentSession_(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  // Try all possible key prefixes (old and new)
  var raw = cache.get('VC_STU_'+token) || 
            cache.get('VC_ST_'+token) ||
            cache.get('VC_SP_'+token);
  return raw ? JSON.parse(raw) : null;
}

// ── Get all student data across all months ───────────────────────
function getStudentPortalData(studentToken) {
  var sess = validateStudentSession_(studentToken);
  if (!sess) return {error:'Session expired. Please login again.'};
  var studentId = sess.studentId;

  try {
    var ss     = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var sheets = ss.getSheets();
    var SKIP   = ['student','data','cost','form responses','sheet5','chat','mentor'];
    var monthlyData = [];

    sheets.forEach(function(sh){
      var sn = sh.getName().toLowerCase();
      for (var w=0; w<SKIP.length; w++) { if(sn.indexOf(SKIP[w])!==-1) return; }
      if (sn.indexOf('batch')===-1) return;
      var data = sh.getDataRange().getDisplayValues();
      for (var i=2; i<data.length; i++) {
        var row = data[i];
        if (!row[MC.STUDENT_ID]||row[MC.STUDENT_ID].trim()!==studentId) continue;
        var enrolled=[];
        Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
          if(String(row[SUBJ_ENROLL_COL[s]]).toUpperCase()==='TRUE') enrolled.push(s);
        });
        var examResults=[];
        EXAM_SLOT_COLS.forEach(function(ec){
          if(row[ec.total]&&row[ec.obtained]&&row[ec.obtained]!=='') {
            examResults.push({subject:ec.label, total:parseFloat(row[ec.total])||0, obtained:parseFloat(row[ec.obtained])||0});
          }
        });
        var attendance={};
        Object.keys(SUBJ_ATT_COLS).forEach(function(s){
          var cols=SUBJ_ATT_COLS[s];
          if(row[cols.total]&&row[cols.total]!=='') {
            attendance[s]={total:parseFloat(row[cols.total])||0, attended:parseFloat(row[cols.attended])||0};
          }
        });
        monthlyData.push({
          sheetName:sh.getName(), enrolled:enrolled, examResults:examResults, attendance:attendance,
          paid:parseFloat(row[MC.PAID_AMOUNT])||0, totalDue:parseFloat(row[MC.TOTAL_DUE])||0,
          prevDue:parseFloat(row[MC.PREV_DUE])||0, payDate:row[MC.PAY_DATE]||'',
          receiptNo:row[MC.RECEIPT_NO]||''
        });
        break;
      }
    });

    // Sort chronologically by year then month
    var MONTHS_ORDER = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    monthlyData.sort(function(a,b){
      var getKey = function(name){
        var yr = (name.match(/\d{4}/)||['0'])[0];
        var mi = 0;
        MONTHS_ORDER.forEach(function(m,i){ if(name.indexOf(m)!==-1) mi=i; });
        return parseInt(yr)*100 + mi;
      };
      return getKey(a.sheetName) - getKey(b.sheetName);
    });

    // Get mentor comments
    var comments=[];
    try {
      var mss=SpreadsheetApp.openById(MONTHLY_SS_ID);
      var mws=mss.getSheetByName('Mentor_Comments');
      if(mws){
        var md=mws.getDataRange().getDisplayValues();
        for(var i=1;i<md.length;i++){
          if(md[i][3]===studentId)
            comments.push({ts:md[i][0],mentor:md[i][1],subject:md[i][2],sheetName:md[i][4],comment:md[i][5]});
        }
      }
    } catch(e2){}

    return {
      success:true, studentId:studentId, name:sess.name,
      monthlyData:monthlyData, mentorComments:comments.reverse()
    };
  } catch(e) { Logger.log('getStudentPortalData: '+e.message); return {error:e.message}; }
}

// ── Notebook data for student ───────────────────────────────────
function getStudentNotebookData(studentToken) {
  var sess = validateStudentSession_(studentToken);
  if (!sess) return {error:'Session expired.'};
  var studentId = sess.studentId;
  try {
    var results = [];
    var batchNums = ['26','27'];
    batchNums.forEach(function(bn){
      var nbId = NOTEBOOK_IDS[bn];
      if (!nbId) return;
      try {
        var nbss = SpreadsheetApp.openById(nbId);
        ['Physics','Chemistry','Biology','Higher Math'].forEach(function(subj){
          var ws = nbss.getSheetByName(subj);
          if (!ws) return;
          var data = ws.getDataRange().getValues();
          var headers = data[0];
          for (var i=2; i<data.length; i++) {
            if (String(data[i][0]).trim()!==studentId) continue;
            var row=data[i];
            for (var col=3; col<row.length; col+=3) {
              if (!row[col+1]) continue;
              var dt = row[col+1];
              if (!dt || dt==='' || dt===0) continue;
              var status = (row[col]===true||String(row[col]).toUpperCase()==='TRUE') ? '✅' : '❌';
              var chapter = headers[col]||('Chapter '+(Math.floor((col-3)/3)+1));
              var fb=String(row[col+2]||'N/A');
              var fbColor='gray';
              if(fb.startsWith('(G)')){fbColor='green';fb=fb.slice(3).trim();}
              else if(fb.startsWith('(O)')){fbColor='orange';fb=fb.slice(3).trim();}
              else if(fb.startsWith('(R)')){fbColor='red';fb=fb.slice(3).trim();}
              // Extract marks from feedback (format: "X/Y | comment" or dedicated col+3)
              var marks = '';
              var marksMatch = fb.match(/^(\d+\.?\d*)\s*\/\s*(\d+\.?\d*)/);
              if (marksMatch) {
                marks = marksMatch[1]+'/'+marksMatch[2];
                fb = fb.replace(/^\d+\.?\d*\s*\/\s*\d+\.?\d*\s*[|,\-]?\s*/, '').trim();
              }
              var marksCol2 = col + 3;
              if (!marks && marksCol2 < row.length && row[marksCol2] && String(row[marksCol2]).trim() !== '') {
                marks = String(row[marksCol2]).trim();
              }
              results.push({subject:subj, chapter:String(chapter), status:status,
                date:Utilities.formatDate(new Date(dt),Session.getScriptTimeZone(),'dd/MM/yyyy'),
                feedback:fb, feedbackColor:fbColor, marks:marks});
            }
            break;
          }
        });
      } catch(e2){}
    });
    return {success:true, notebookData:results};
  } catch(e){return {error:e.message};}
}
