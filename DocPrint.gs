// ================================================================
// DocPrint.gs — Builds complete print HTML server-side, returns
// as a string. Portal opens it via Blob URL — no iframe issues.
// ================================================================

function generatePrintHtml(token, sheetName, batchName, subject, docType) {
  var ok = validateSession(token) || validatePrintToken(token);
  if (!ok) return {error: 'Session expired.'};

  var data = fetchDocumentData(sheetName, batchName, subject);
  if (data.error) return {error: data.error};

  var html = buildPrintHtml(data, docType);
  return {html: html};
}

function buildPrintHtml(data, docType) {
  var css = [
    '@import url("https://fonts.googleapis.com/css2?family=Lexend:wght@400;600;700;900&display=swap");',
    '* { box-sizing:border-box; margin:0; padding:0; }',
    'body { font-family: Lexend, Calibri, Arial, sans-serif; background:#e8ecf0; }',
    '.toolbar { position:fixed; top:0; left:0; right:0; z-index:100; background:#1a3a6b;',
    '  color:#fff; padding:10px 20px; display:flex; align-items:center; gap:12px;',
    '  box-shadow:0 2px 8px rgba(0,0,0,.3); }',
    '.toolbar h3 { flex:1; font-size:15px; font-weight:700; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }',
    '.toolbar button { background:#fff; color:#1a3a6b; border:none; border-radius:6px;',
    '  padding:7px 18px; font-weight:700; font-size:13px; cursor:pointer; }',
    '.toolbar button:hover { background:#e0eaff; }',
    '.close-btn { background:#e74c3c !important; color:#fff !important; }',
    '.doc-count { font-size:12px; color:#aac4f8; }',
    '.pages-wrap { padding:70px 20px 40px; }',
    '.doc-page { width:210mm; min-height:297mm; margin:0 auto 24px; background:#fff;',
    '  padding:14mm 12mm 10mm; position:relative; overflow:hidden;',
    '  box-shadow:0 4px 18px rgba(0,0,0,.15); page-break-after:always; }',
    '.doc-page:last-child { page-break-after:auto; }',
    '.wm { position:absolute; top:50%; left:50%; transform:translate(-50%,-50%);',
    '  width:160mm; opacity:0.06; pointer-events:none; z-index:0; }',
    '.dc { position:relative; z-index:1; }',
    '.att-hdr { display:flex; justify-content:space-between; margin-bottom:3px; }',
    '.att-hdr span { font-size:11pt; font-weight:700; }',
    '.note { font-size:8.5pt; font-style:italic; color:#333; margin-bottom:8px; }',
    '.exam-title { text-align:center; margin-bottom:6px; }',
    '.exam-title .mt { font-size:13pt; font-weight:700; }',
    '.exam-title .st { font-size:16pt; font-weight:700; text-decoration:underline; }',
    '.exam-meta { display:flex; gap:24px; font-size:10pt; font-weight:700; margin-bottom:3px; }',
    'table { width:100%; border-collapse:collapse; font-size:14px; font-family:Lexend,Calibri,Arial,sans-serif; }',
    'th, td { border:1px solid #333; padding:0; text-align:center; vertical-align:middle; height:14mm; }',
    '.th th { font-size:14px; font-weight:900; padding:12px 4px; background:#fff; height:14mm; }',
    '.th th.n { width:52mm; text-align:left; padding-left:6px; }',
    '.th th.i { width:22mm; }',
    '.th th.a { width:11.5mm; }',
    '.th th.s { width:44mm; }',
    '.th th.m { width:16mm; }',
    '.th th.d { width:36mm; }',
    'td.n { width:52mm; text-align:left; padding-left:6px; font-size:14px; }',
    'td.i { width:22mm; font-size:13px; }',
    'td.a { width:11.5mm; height:14mm; }',
    'td.s { width:44mm; height:14mm; }',
    'td.m { width:16mm; height:14mm; }',
    'td.r { height:14mm; }',
    'td.d { width:36mm; height:14mm; }',
    'td.t { height:14mm; text-align:left; }',
    '@media print {',
    '  @page { size:A4 portrait; margin:0; }',
    '  body { background:#fff; }',
    '  .toolbar { display:none !important; }',
    '  .pages-wrap { padding:0; }',
    '  .doc-page { margin:0; box-shadow:none; width:210mm; min-height:297mm;',
    '    padding:14mm 12mm 10mm; page-break-after:always; }',
    '}'
  ].join('\n');

  var pages = [];
  if      (docType === 'attendance') pages = buildAttPages(data);
  else if (docType === 'exam')       pages = buildExamPages(data);
  else if (docType === 'topic')      pages = buildTopicPages(data);

  var lbl = {attendance:'Attendance', exam:'Exam Signature', topic:'Topic Log'}[docType] || docType;
  var title = 'VC ' + lbl + ': ' + data.batchName + (data.subject ? ' / ' + data.subject : '');

  return '<!DOCTYPE html><html><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>' + esc(title) + '</title>' +
    '<style>' + css + '</style></head><body>' +
    '<div class="toolbar">' +
      '<h3>' + esc(title) + '</h3>' +
      '<span class="doc-count">' + pages.length + ' page(s) &bull; ' + data.students.length + ' students</span>' +
      '<button onclick="window.print()">&#128438; Print</button>' +
      '<button class="close-btn" onclick="window.close()">&#x2715; Close</button>' +
    '</div>' +
    '<div class="pages-wrap">' + pages.join('') + '</div>' +
    '</body></html>';
}

// ── Attendance ────────────────────────────────────────────────────
function buildAttPages(data) {
  var PER = 18, TCOLS = 13, pages = [], students = data.students;
  var np = Math.max(1, Math.ceil(students.length / PER));
  var thCols = '', tdCols = '';
  for (var c = 0; c < TCOLS; c++) { thCols += '<th class="a"></th>'; tdCols += '<td class="a"></td>'; }
  for (var p = 0; p < np; p++) {
    var chunk = students.slice(p * PER, (p + 1) * PER);
    while (chunk.length < PER) chunk.push(null);
    var rows = chunk.map(function(s) {
      return '<tr><td class="i">' + (s ? esc(s.id) : '') + '</td>' +
             '<td class="n">' + (s ? esc(s.name) : '') + '</td>' + tdCols + '</tr>';
    }).join('');
    pages.push(pg(hdr(data) + note() +
      '<table><tr class="th"><th class="i">ID</th><th class="n">NAME</th>' + thCols + '</tr>' + rows + '</table>'
    ));
  }
  return pages;
}

// ── Exam signature ────────────────────────────────────────────────
function buildExamPages(data) {
  var PER = 18, pages = [], students = data.students;
  var np = Math.max(1, Math.ceil(students.length / PER));
  var yr = data.month ? data.month.split(' ').pop() : new Date().getFullYear();
  for (var p = 0; p < np; p++) {
    var chunk = students.slice(p * PER, (p + 1) * PER);
    while (chunk.length < PER) chunk.push(null);
    var rows = chunk.map(function(s) {
      return '<tr><td class="i">' + (s ? esc(s.id) : '') + '</td>' +
             '<td class="n">' + (s ? esc(s.name) : '') + '</td>' +
             '<td class="s"></td><td class="m r"></td><td class="m r"></td><td class="m r"></td></tr>';
    }).join('');
    pages.push(pg(
      '<div class="exam-title"><div class="mt">HSC MODEL TEST - ' + esc(String(yr)) + '</div>' +
      '<div class="st">Signature Sheet</div></div>' +
      '<div class="exam-meta">' +
        '<span>Batch: <b>' + esc(data.batchName) + '</b></span>' +
        '<span>Subject: <b>' + esc(data.subject || '') + '</b></span>' +
        '<span>Date: <span style="border-bottom:1px solid #333;min-width:28mm;display:inline-block;">&nbsp;</span></span>' +
        '<span>TPS: <span style="border-bottom:1px solid #333;min-width:20mm;display:inline-block;">&nbsp;</span></span>' +
      '</div>' + note() +
      '<table><tr class="th"><th class="i">ID</th><th class="n">NAME</th>' +
      '<th class="s">Signature</th><th class="m">MCQ</th><th class="m">CQ</th><th class="m">Total</th></tr>' +
      rows + '</table>'
    ));
  }
  return pages;
}

// ── Topic log ─────────────────────────────────────────────────────
function buildTopicPages(data) {
  var rows = '';
  for (var i = 0; i < 16; i++) rows += '<tr><td class="d"></td><td class="t"></td></tr>';
  return [pg(hdr(data) +
    '<div class="note">[Topic Log &#8212; fill in the date and topic covered each class]</div>' +
    '<table><tr class="th"><th class="d">DATE</th><th>TOPIC / CLASS NOTES</th></tr>' + rows + '</table>'
  )];
}

// ── Helpers ───────────────────────────────────────────────────────
function pg(inner) {
  return '<div class="doc-page">' + wm() + '<div class="dc">' + inner + '</div></div>';
}
function hdr(data) {
  return '<div class="att-hdr">' +
    '<span>' + (data.subject ? 'Subject: <b>' + esc(data.subject) + '</b>' : 'Subject:') + '</span>' +
    '<span>Batch: <b>' + esc(data.batchName) + '</b></span>' +
    '<span>Month: <b>' + esc(data.month) + '</b></span>' +
    '</div>';
}
function note() {
  return '<div class="note">[Note for Mentor: Please count the number of attendance manually and review with the sheet]</div>';
}
function wm() {
  return '<div class="wm"><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 300 200">' +
    '<text x="150" y="120" text-anchor="middle" font-family="Arial Black,sans-serif" ' +
    'font-size="160" font-weight="900" fill="#5b9bd5">VC</text></svg></div>';
}
function esc(s) {
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
