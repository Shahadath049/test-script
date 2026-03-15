// ================================================================
// VECTOR CLASSES — Main.gs  v2.2
// ================================================================

function doGet(e) {
  var page = e && e.parameter && e.parameter.page;
  if (page === 'print') {
    try {
      var p       = (e && e.parameter) ? e.parameter : {};
      var ptoken  = p.token   || '';
      var sheet   = p.sheet   || '';
      var batch   = p.batch   || '__ALL__';
      var subject = p.subject || '__ALL__';
      var docType = p.docType || 'attendance';

      // ── Validate print token server-side in doGet ─────────────
      if (!validatePrintToken(ptoken)) {
        return HtmlService.createHtmlOutput(
          '<body style="font-family:Calibri,Arial,sans-serif;background:#1a1a2e;color:#fff;' +
          'display:flex;align-items:center;justify-content:center;height:100vh;margin:0;">' +
          '<div style="text-align:center;background:#2d2d4e;padding:40px;border-radius:12px;max-width:420px;">' +
          '<div style="font-size:48px;margin-bottom:16px;">⏱️</div>' +
          '<h2 style="margin:0 0 12px;color:#ff6b6b;">Print link expired</h2>' +
          '<p style="color:#aaa;margin-bottom:24px;">Print tokens are valid for 30 minutes.<br>Please close this window and generate again from the portal.</p>' +
          '<button onclick="window.close()" style="background:#1a3a6b;color:#fff;border:none;border-radius:8px;padding:10px 28px;font-size:15px;cursor:pointer;">Close</button>' +
          '</div></body>');
      }

      // ── Fetch all data here in doGet — NO google.script.run needed ──
      var docData = fetchDocumentData(sheet, batch, subject);

      var tmpl = HtmlService.createTemplateFromFile('docgen_print');
      tmpl.SHEET     = sheet;
      tmpl.BATCH     = batch;
      tmpl.SUBJECT   = subject;
      tmpl.DOCTYPE   = docType;
      tmpl.DOC_DATA  = JSON.stringify(docData);  // entire data object baked into HTML
      return tmpl.evaluate()
        .setTitle('Vector Classes — Document')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
    } catch(err) {
      return HtmlService.createHtmlOutput(
        '<body style="font-family:sans-serif;padding:40px;">' +
        '<h2 style="color:red;">⚠️ Error: ' + err.message + '</h2>' +
        '<p>Check Apps Script logs for details.</p>' +
        '<button onclick="window.close()">Close</button></body>');
    }
  }
  if (page === 'reportcard') {
    // Validate token — only logged-in portal users can access
    var rcToken = e && e.parameter && e.parameter.token;
    var rcUser = rcToken ? validateSession(rcToken) : null;
    if (!rcUser) {
      // Not authenticated — redirect to portal login
      return HtmlService.createHtmlOutput(
        '<html><head><script>window.top.location.href="' +
        ScriptApp.getService().getUrl() +
        '";<' + '/script></head><body>' +
        '<p style="font-family:sans-serif;padding:40px;color:#666;">Redirecting to login...</p>' +
        '</body></html>'
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
    }
    try {
      return HtmlService.createTemplateFromFile('report_card_index')
        .evaluate().setTitle('Vector Classes — Report Cards')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
    } catch(err) {
      return HtmlService.createHtmlOutput('<h2>report_card_index.html missing</h2>');
    }
  }

  if (page === 'student') {
    try {
      return HtmlService.createTemplateFromFile('student_portal')
        .evaluate().setTitle('Vector Classes — Student Portal')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
    } catch(err) {
      return HtmlService.createHtmlOutput('<body style="font-family:sans-serif;padding:40px;"><h2>student_portal.html missing</h2></body>');
    }
  }

  try {
    return HtmlService.createTemplateFromFile('portal')
      .evaluate().setTitle('Vector Classes — Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  } catch(err2) {
    return HtmlService.createHtmlOutput('<body>Portal error: ' + err2.message + '</body>');
  }
}



function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ── Returns the deployed web app URL (used for report card link) ──
function getWebAppUrl() {
  try {
    return ScriptApp.getService().getUrl();
  } catch(e) {
    return '';
  }
}

// Returns all monthly sheet names (newest first)
function getMonthlySheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
  var SKIP = ['student','data','cost','form responses','sheet5'];
  return ss.getSheets()
    .map(function(s){ return s.getName(); })
    .filter(function(n){
      var nl = n.toLowerCase();
      for (var i=0; i<SKIP.length; i++) { if (nl.indexOf(SKIP[i]) !== -1) return false; }
      return nl.indexOf('batch') !== -1;
    })
    .reverse();
}

// Returns student IDs + names, optionally filtered by enrolled subject
function getStudentIds(token, sheetName, subject) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss   = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws   = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: "'+sheetName+'"'};
    var data = ws.getDataRange().getDisplayValues();
    var list = [];
    for (var i = 2; i < data.length; i++) {
      var row = data[i];
      if (!row[MC.STUDENT_ID] || !row[MC.FULL_NAME]) continue;
      if (subject) {
        var col = SUBJ_ENROLL_COL[subject];
        if (col === undefined) continue;
        if (String(row[col]).toUpperCase() !== 'TRUE') continue;
      }
      list.push({ id: row[MC.STUDENT_ID].trim(), name: row[MC.FULL_NAME].trim(), sheetRow: i + 1 });
    }
    return {students: list};
  } catch(e) { return {error: e.message}; }
}

// Config data for the client
function getClientConfig(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  return {
    reviews:   NOTEBOOK_REVIEWS,
    categories:COST_CATEGORIES,
    subjects:  Object.keys(SUBJ_ENROLL_COL),
    examSlots: EXAM_SLOT_COLS.map(function(s){ return s.label; })
  };
}

// Get a single student's enrollment + discount for editing
function getStudentMonthlyRow(token, sheetName, sheetRow) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found.'};
    var row = ws.getRange(parseInt(sheetRow), 1, 1, 42).getDisplayValues()[0];
    var enrolled = {};
    Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
      enrolled[s] = String(row[SUBJ_ENROLL_COL[s]]).toUpperCase() === 'TRUE';
    });
    return {
      studentId:      row[MC.STUDENT_ID],
      name:           row[MC.FULL_NAME],
      enrolled:       enrolled,
      addDiscount:    row[MC.ADD_DISCOUNT] || '0',
      prevDue:        row[MC.PREV_DUE]     || '0'
    };
  } catch(e) { return {error: e.message}; }
}

// Update a student's enrollment / discount in a monthly sheet
function updateStudentEnrollment(token, payload) {
  // payload = { sheetName, sheetRow, enrolled:{Physics:true,...}, addDiscount, prevDue }
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role === 'teacher') return {error:'Admin/management only.'};
  try {
    var ss  = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var ws  = ss.getSheetByName(payload.sheetName);
    if (!ws) return {error:'Sheet not found.'};
    var r   = parseInt(payload.sheetRow);
    var enr = payload.enrolled || {};
    ws.getRange(r, MC.PHYSICS+1)    .setValue(!!enr['Physics']);
    ws.getRange(r, MC.CHEMISTRY+1)  .setValue(!!enr['Chemistry']);
    ws.getRange(r, MC.MATH+1)       .setValue(!!enr['Math']);
    ws.getRange(r, MC.BIOLOGY+1)    .setValue(!!enr['Biology']);
    ws.getRange(r, MC.BANGLA_ICT+1) .setValue(!!enr['Bangla & ICT']);
    ws.getRange(r, MC.ENGLISH+1)    .setValue(!!enr['English']);
    ws.getRange(r, MC.ADD_DISCOUNT+1).setValue(parseFloat(payload.addDiscount)||0);
    if (payload.prevDue !== undefined && payload.prevDue !== '')
      ws.getRange(r, MC.PREV_DUE+1).setValue(parseFloat(payload.prevDue)||0);
    SpreadsheetApp.flush();
    return {success:true, message:'Updated successfully.'};
  } catch(e) { return {error: e.message}; }
}

// Debug: log all sheet names
function debugSheetNames() {
  var ss    = SpreadsheetApp.openById(MONTHLY_SS_ID);
  Logger.log('MONTHLY sheets:\n' + ss.getSheets().map(function(s){return '"'+s.getName()+'"';}).join('\n'));
  var ss2   = SpreadsheetApp.openById(STUDENT_SS_ID);
  Logger.log('STUDENT sheets:\n' + ss2.getSheets().map(function(s){return '"'+s.getName()+'"';}).join('\n'));
}

// ── ONE-TIME SETUP: Clear column K formula from ALL batch sheets ──
// Run this ONCE from Apps Script editor: Tools → Run → setupReceiptColumn
function setupReceiptColumn() {
  var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
  var sheets = ss.getSheets();
  var cleared = [];
  sheets.forEach(function(ws) {
    var name = ws.getName();
    if (name.toLowerCase().indexOf('batch') === -1) return;
    var lr = ws.getLastRow();
    if (lr < DATA_START_ROW) return;
    // Clear column K (index 10, 1-based = 11) from DATA_START_ROW to last row
    ws.getRange(DATA_START_ROW, MC.RECEIPT_NO + 1, lr - DATA_START_ROW + 1, 1).clearContent();
    cleared.push(name);
  });
  Logger.log('Cleared column K in: ' + cleared.join(', '));
  SpreadsheetApp.getUi().alert('Done! Column K (Receipt No) cleared in ' + cleared.length + ' sheets:\n' + cleared.join('\n'));
}


// ================================================================
// REPORT CARD GENERATOR FUNCTIONS
// ================================================================

function createHeaderMap(headers) {
  var map = {};
  if (!Array.isArray(headers)) return map;
  headers.forEach(function(header, index) {
    if (header) map[header.trim().toUpperCase()] = index;
  });
  return map;
}
// --- REPORT CARD GENERATOR CODE ---



function getSheetNames() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  const sheetsToExclude = ["Form Responses 1"];
  return sheets
    .map(sheet => sheet.getName())
    .filter(name => !sheetsToExclude.includes(name));
}

function generateReportCardHtml(id, sheetName) {
  try {
    const studentsData = getStudentData(id, sheetName);
    if (!studentsData || studentsData.length === 0) {
      return `<p class='text-center text-red-500 font-semibold'>Student ID not found in sheet '${sheetName}'. Please check the ID and selected sheet.</p>`;
    }
    const reportTemplate = HtmlService.createTemplateFromFile('report_card');
    let finalHtml = "";
    studentsData.forEach(student => {
      reportTemplate.student = student;
      finalHtml += reportTemplate.evaluate().getContent();
    });
    return finalHtml;
  } catch (e) {
    Logger.log("ERROR in generateReportCardHtml: " + e.message + "\n" + e.stack);
    return `<p class='text-center text-red-500 font-semibold'>An error occurred: ${e.message}</p>`;
  }
}

function getStudentData(id, sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);
  const allData = sheet.getDataRange().getDisplayValues();
  const primaryHeaders = allData[0];
  const idColumnIndex = primaryHeaders.findIndex(h => h.trim().toUpperCase() === 'STUDENT ID');
  const studentRows = allData.slice(2);
  const targetId = id.trim();
  
  const studentMarks = studentRows.map(row => {
    const studentId = row[idColumnIndex];
    if (!studentId || studentId.trim() === '') return null;
    const examColumns = [
      { total: 18, obtained: 19 }, { total: 20, obtained: 21 }, { total: 22, obtained: 23 },
      { total: 24, obtained: 25 }, { total: 26, obtained: 27 }, { total: 28, obtained: 29 },
    ];
    let totalObtainedMarks = 0;
    examColumns.forEach(exam => {
      totalObtainedMarks += parseFloat(row[exam.obtained]) || 0;
    });
    return { id: studentId.trim(), totalMarks: totalObtainedMarks };
  }).filter(s => s !== null);

  studentMarks.sort((a, b) => b.totalMarks - a.totalMarks);

  const ranks = {};
  let lastMark = -1, lastRank = 0;
  studentMarks.forEach((student, index) => {
    if (student.totalMarks < lastMark) {
      lastRank = index + 1;
    } else if (lastRank === 0) {
      lastRank = 1;
    }
    ranks[student.id] = getRankString(lastRank);
    lastMark = student.totalMarks;
  });

  let studentsToProcess = [];
  if (targetId === "00") {
    studentsToProcess = studentRows.filter(row => row[idColumnIndex] && String(row[idColumnIndex]).trim() !== '');
  } else {
    const foundRow = studentRows.find(row => row[idColumnIndex] && row[idColumnIndex].trim() === targetId);
    if (foundRow) studentsToProcess.push(foundRow);
  }
  
  if (studentsToProcess.length === 0) return null;

  const monthsOrder = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  
  return studentsToProcess.map(row => {
    const currentStudentId = row[idColumnIndex].trim();
    const rank = ranks[currentStudentId] || 'N/A';
    
    let nextMonthPayable = null, previousDuesFromNextSheet = null, nextMonthName = null;
    const currentMonth = monthsOrder.find(m => sheetName.includes(m));
    if (currentMonth) {
      const currentMonthIndex = monthsOrder.indexOf(currentMonth);
      const yearMatch = sheetName.match(/\d{4}/);
      const currentYear = yearMatch ? parseInt(yearMatch[0]) : new Date().getFullYear();
      
      let nextMonthIndex = currentMonthIndex + 1;
      let nextYear = currentYear;
      if(nextMonthIndex > 11) {
        nextMonthIndex = 0; // January
        nextYear = currentYear + 1;
      }
      nextMonthName = monthsOrder[nextMonthIndex];
      const nextMonthSheetName = sheetName.replace(currentMonth, nextMonthName).replace(String(currentYear), String(nextYear));

      const nextMonthSheet = spreadsheet.getSheetByName(nextMonthSheetName);
      if (nextMonthSheet) {
        const nextMonthSheetData = nextMonthSheet.getDataRange().getDisplayValues();
        if (nextMonthSheetData.length > 1) {
          const nextMonthHeaderMap = createHeaderMap(nextMonthSheetData[0]);
          const nextMonthIdCol = nextMonthHeaderMap['STUDENT ID'];
          if (nextMonthIdCol !== undefined) {
            const nextMonthStudentRow = nextMonthSheetData.find(nextRow => nextRow[nextMonthIdCol] && nextRow[nextMonthIdCol].trim() === currentStudentId);
            if (nextMonthStudentRow) {
              nextMonthPayable = nextMonthStudentRow[13];
              previousDuesFromNextSheet = nextMonthStudentRow[12];
            }
          }
        }
      }
    }
    
    return processStudentReport(row, primaryHeaders, sheetName, rank, nextMonthPayable, nextMonthName, previousDuesFromNextSheet);
  });
}

function processStudentReport(row, primaryHeaders, sheetName, rank, nextMonthPayable, nextMonthName, previousDues) {
  const primaryHeaderMap = createHeaderMap(primaryHeaders);
  const getCellData = (headerName) => {
    const index = primaryHeaderMap[headerName.toUpperCase()];
    return (index !== undefined && index < row.length) ? row[index] : '';
  };

  const subjectsStudied = [];
  const subjectCheckColumnMapping = { 'Physics': 3, 'Chemistry': 4, 'Math': 5, 'Biology': 6, 'English': 7, 'Bangla & ICT': 8 };
  for (const subject in subjectCheckColumnMapping) {
    if (row[subjectCheckColumnMapping[subject]] && String(row[subjectCheckColumnMapping[subject]]).toUpperCase() === 'TRUE') {
      subjectsStudied.push(subject);
    }
  }

  const examResults = [];
  const examColumns = [
    { total: 18, obtained: 19 }, { total: 20, obtained: 21 }, { total: 22, obtained: 23 },
    { total: 24, obtained: 25 }, { total: 26, obtained: 27 }, { total: 28, obtained: 29 },
  ];
  examColumns.forEach(exam => {
    const examName = primaryHeaders[exam.total] ? primaryHeaders[exam.total].trim() : '';
    const obtainedMarks = row[exam.obtained] ? row[exam.obtained].trim() : '';
    if (examName && obtainedMarks !== '') {
      examResults.push({ subject: examName, total: row[exam.total], obtained: row[exam.obtained] });
    }
  });

  const attendanceRecords = [];
  const attendanceMapping = {
    'Physics': { total: 30, attended: 31 }, 'Chemistry': { total: 32, attended: 33 },
    'Math': { total: 34, attended: 35 }, 'Biology': { total: 36, attended: 37 },
    'English': { total: 38, attended: 39 }, 'Bangla & ICT': { total: 40, attended: 41 }
  };
  subjectsStudied.forEach(subject => {
    const mapping = attendanceMapping[subject];
    if (mapping && row[mapping.total] && row[mapping.total].trim() !== '') {
      attendanceRecords.push({ subject: subject, total: row[mapping.total], attended: row[mapping.attended] || '0' });
    }
  });

  const paidAmount = getCellData('Paid Amount');
  let paymentStatus = 'Not Paid';
  if (paidAmount && parseFloat(paidAmount) > 0) {
    paymentStatus = `Paid (${paidAmount}) on ${getCellData('Payment Date') || 'N/A'}`;
  }

  const parsedPreviousDues = parseFloat(previousDues) || 0;
  const parsedNextMonthPayable = parseFloat(nextMonthPayable) || 0;
  const totalDues = parsedPreviousDues + parsedNextMonthPayable;

  // FIXED: Better date extraction and calculation
  const monthsOrder = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  
  // Extract month and year from sheet name (e.g., "Batch '26 September 2025")
  const currentMonth = monthsOrder.find(m => sheetName.includes(m));
  const reportYearMatch = sheetName.match(/\d{4}/);
  const reportYear = reportYearMatch ? parseInt(reportYearMatch[0], 10) : new Date().getFullYear();
  
  let startDate, endDate;
  if (currentMonth) {
    const currentMonthIndex = monthsOrder.indexOf(currentMonth);
    // Create dates for the CURRENT month shown in sheet name
    startDate = new Date(reportYear, currentMonthIndex, 1);
    endDate = new Date(reportYear, currentMonthIndex + 1, 0); // Last day of month
  } else {
    // Fallback: use current date
    const now = new Date();
    startDate = new Date(now.getFullYear(), now.getMonth(), 1);
    endDate = new Date(now.getFullYear(), now.getMonth() + 1, 0);
  }
  
  Logger.log("Processing student: " + getCellData('Student ID'));
  Logger.log("Sheet name: " + sheetName);
  Logger.log("Extracted month: " + currentMonth);
  Logger.log("Date range: " + startDate + " to " + endDate);
  
  const notebookData = getNotebookStatusForDateRange(
    getCellData('Student ID'), 
    startDate, 
    endDate, 
    subjectsStudied, 
    sheetName
  );

  return {
    ID: getCellData('Student ID'), 
    Name: getCellData('Full Name'), 
    monthName: sheetName,
    subjectsStudied: subjectsStudied, 
    examResults: examResults, 
    attendanceRecords: attendanceRecords,
    paymentStatus: paymentStatus,
    paidAmount: getCellData('Paid Amount') || '0',
    paymentDate: getCellData('Payment Date') || '',
    currentDue: getCellData('Total Due') || '0',
    previousDues: parsedPreviousDues, 
    nextMonthDue: parsedNextMonthPayable, 
    nextMonthName: nextMonthName,
    totalDues: totalDues, 
    rank: rank, 
    notebookData: notebookData,
    quote: getRandomBengaliQuote(), 
    generationDate: new Date().toLocaleDateString('en-GB')
  };
}

function getRankString(i) {
  var j = i % 10, k = i % 100;
  if (j == 1 && k != 11) return i + "st";
  if (j == 2 && k != 12) return i + "nd";
  if (j == 3 && k != 13) return i + "rd";
  return i + "th";
}

function getRandomBengaliQuote() {
  const quotes = [
    "ভবিষ্যৎ তাদেরই যারা তাদের স্বপ্নের সৌন্দর্যে বিশ্বাস করে। - এলিয়েনর রুজভেল্ট", 
    "সফলতা শেষ নয়, ব্যর্থতা মারাত্মক নয়: চালিয়ে যাওয়ার সাহসটাই আসল। - উইনস্টন চার্চিল"
  ];
  return quotes[Math.floor(Math.random() * quotes.length)];
}


// --- NOTEBOOK STATUS RETRIEVAL FUNCTION ---
function getNotebookStatusForDateRange(studentIdToFind, startDate, endDate, enrolledSubjects, sheetName) {
  try {
    Logger.log("=== NOTEBOOK CHECK START ===");
    Logger.log("Student ID: " + studentIdToFind);
    Logger.log("Start Date: " + startDate);
    Logger.log("End Date: " + endDate);
    Logger.log("Enrolled Subjects: " + JSON.stringify(enrolledSubjects));
    Logger.log("Sheet Name: " + sheetName);
    
    // Validate inputs
    if (!studentIdToFind || !startDate || !endDate) {
      Logger.log("ERROR: Missing required parameters");
      return [];
    }
    
    const BATCH_NOTEBOOK_IDS = {
      '26': '1m68ICASoKzrgv5KyWlnE6yKIuZ4tNoGx6HAvpBXcbGQ',
      '27': '1vpVHUBtWAlc_CoAjvY0Y8NUHpNN2lz0O9s1mKFk9Q0Q'
    };

    const batchMatch = sheetName.match(/Batch '(\d+)/);
    if (!batchMatch) {
      Logger.log("ERROR: Could not extract batch number from sheet name");
      return [];
    }

    const batchNumber = batchMatch[1];
    Logger.log("Batch Number: " + batchNumber);
    
    const notebookSheetId = BATCH_NOTEBOOK_IDS[batchNumber];
    if (!notebookSheetId) {
      Logger.log("ERROR: No notebook sheet ID found for batch " + batchNumber);
      return [];
    }

    const SUBJECT_SHEETS = ["Physics", "Chemistry", "Biology", "Higher Math"];
    const sheetsToCheck = SUBJECT_SHEETS.filter(s => 
      enrolledSubjects.includes(s) || (s === 'Higher Math' && enrolledSubjects.includes('Math'))
    );
    
    Logger.log("Sheets to check: " + JSON.stringify(sheetsToCheck));
    
    if (sheetsToCheck.length === 0) {
      Logger.log("No sheets to check");
      return [];
    }

    const notebookSpreadsheet = SpreadsheetApp.openById(notebookSheetId);
    let results = [];

    sheetsToCheck.forEach(subjectSheetName => {
      Logger.log("\n--- Processing subject: " + subjectSheetName + " ---");
      
      const sheet = notebookSpreadsheet.getSheetByName(subjectSheetName);
      if (!sheet) {
        Logger.log("ERROR: Sheet not found: " + subjectSheetName);
        return;
      }

      const data = sheet.getDataRange().getValues(); 
      
      if (data.length < 3) {
        Logger.log("ERROR: Not enough rows in sheet");
        return;
      }

      const headerRow = data[0]; // Row 1: Chapter names
      const studentIdCol = 0;
      let studentRow = null;
      
      // Find student in data rows (starting from row 3, index 2)
      for (let i = 2; i < data.length; i++) {
        if (String(data[i][studentIdCol]).trim() === studentIdToFind) {
          studentRow = data[i];
          Logger.log("Found student at row: " + (i + 1));
          break;
        }
      }

      if (!studentRow) {
        Logger.log("Student not found in " + subjectSheetName);
        return;
      }

      let foundSubmission = false;

      // Loop through chapter columns (every 3 columns starting from column D = index 3)
      for (let col = 3; col < studentRow.length; col += 3) {
        const statusCol = col;
        const dateCol = col + 1;
        const feedbackCol = col + 2;
        
        if (dateCol < studentRow.length && studentRow[dateCol]) {
          const submissionDate = new Date(studentRow[dateCol]);
          
          if (!isNaN(submissionDate.getTime()) && submissionDate >= startDate && submissionDate <= endDate) {
            foundSubmission = true;
            
            // Get chapter name from header row
            let chapterName = subjectSheetName;
            if (headerRow[col]) {
              chapterName = subjectSheetName + " (" + headerRow[col] + ")";
            }

            let statusForMonth = '❌';
            let statusValue = studentRow[statusCol];
            if (statusValue === true || String(statusValue).toUpperCase() === 'TRUE') {
              statusForMonth = '✅';
            } else if (String(statusValue).trim() === '🕒') {
              statusForMonth = '🕒';
            }
            
            let feedbackForMonth = "N/A";
            let feedbackColor = "gray";
            
            if (feedbackCol < studentRow.length && studentRow[feedbackCol]) {
              let rawFeedback = String(studentRow[feedbackCol]);
              
              if (rawFeedback.toUpperCase() !== 'N/A') {
                if (rawFeedback.startsWith("(G)")) {
                  feedbackColor = "green";
                  feedbackForMonth = rawFeedback.substring(3).trim();
                } else if (rawFeedback.startsWith("(O)")) {
                  feedbackColor = "orange";
                  feedbackForMonth = rawFeedback.substring(3).trim();
                } else if (rawFeedback.startsWith("(R)")) {
                  feedbackColor = "red";
                  feedbackForMonth = rawFeedback.substring(3).trim();
                } else {
                  feedbackForMonth = rawFeedback;
                }
              }
            }
            
            Logger.log("Found submission for " + chapterName);
            Logger.log("Status: " + statusForMonth + ", Feedback: " + feedbackForMonth);
            
            // Extract marks from feedback if format includes X/Y pattern
            let marksForMonth = '';
            const marksMatch = feedbackForMonth.match(/^(\d+\.?\d*)\s*\/\s*(\d+\.?\d*)/);
            if (marksMatch) {
              marksForMonth = marksMatch[1] + '/' + marksMatch[2];
              // Remove marks from feedback text if it starts with the pattern
              feedbackForMonth = feedbackForMonth.replace(/^\d+\.?\d*\s*\/\s*\d+\.?\d*\s*[|,-]?\s*/, '').trim();
            }
            // Also check col+3 for dedicated marks column (backward compatible)
            const marksCol = col + 3;
            if (!marksForMonth && marksCol < studentRow.length && studentRow[marksCol] && String(studentRow[marksCol]).trim() !== '') {
              marksForMonth = String(studentRow[marksCol]).trim();
            }

            results.push({ 
              subject: chapterName,
              status: statusForMonth,
              feedback: feedbackForMonth,
              feedbackColor: feedbackColor,
              marks: marksForMonth || ''
            });
            break; // Found submission for this month, move to next subject
          }
        }
      }
      
      if (!foundSubmission) {
        Logger.log("No submission found in date range for " + subjectSheetName);
      }
    });

    Logger.log("\n=== FINAL NOTEBOOK RESULTS ===");
    Logger.log(JSON.stringify(results, null, 2));
    
    return results;

  } catch (e) {
    Logger.log("CRITICAL ERROR in getNotebookStatusForDateRange: " + e.message);
    Logger.log("Stack trace: " + e.stack);
    return []; 
  }
}