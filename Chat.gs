// ================================================================
// VECTOR CLASSES — Chat.gs  v1.0
// Teacher/staff messaging with file attachments via Google Drive
// Messages stored in Monthly Records SS, sheet "Chat_Log"
// ================================================================

var CHAT_SHEET_NAME = 'Chat_Log';
var CHAT_FOLDER_NAME = 'Vector Classes Chat Files';

function getChatSheet_() {
  var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
  var ws = ss.getSheetByName(CHAT_SHEET_NAME);
  if (!ws) {
    ws = ss.insertSheet(CHAT_SHEET_NAME);
    ws.getRange(1,1,1,8).setValues([['Timestamp','SenderName','Role','Message','FileUrl','FileName','MimeType','MessageId']]);
    ws.getRange(1,1,1,8).setFontWeight('bold').setBackground('#1a3a6b').setFontColor('#ffffff');
    ws.setFrozenRows(1);
    ws.setColumnWidth(4,350);
  }
  return ws;
}

function getChatDriveFolder_() {
  var folders = DriveApp.getFoldersByName(CHAT_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  var folder = DriveApp.createFolder(CHAT_FOLDER_NAME);
  // Make folder accessible to anyone with link
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folder;
}

// ── Get last N messages ──────────────────────────────────────────
function getChatMessages(token, limit) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ws   = getChatSheet_();
    var data = ws.getDataRange().getDisplayValues();
    if (data.length <= 1) return {messages:[]};
    var rows = data.slice(1); // skip header
    // Return last 'limit' rows (default 80)
    var n = limit || 80;
    if (rows.length > n) rows = rows.slice(rows.length - n);
    var messages = rows.map(function(row){
      return {
        ts:        row[0], sender:row[1], role:row[2],
        message:   row[3], fileUrl:row[4], fileName:row[5],
        mimeType:  row[6], id:row[7]
      };
    });
    return {messages: messages};
  } catch(e) { Logger.log('getChatMessages: '+e.message); return {error:e.message}; }
}

// ── Send text message ────────────────────────────────────────────
function sendChatMessage(token, message) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (!message || message.trim()==='') return {error:'Empty message.'};
  try {
    var ws  = getChatSheet_();
    var ts  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    var mid = Utilities.getUuid().substring(0,8);
    ws.appendRow([ts, user.name, user.role, message.trim(), '', '', '', mid]);
    return {success:true, message:{ts:ts, sender:user.name, role:user.role,
      message:message.trim(), fileUrl:'', fileName:'', mimeType:'', id:mid}};
  } catch(e) { return {error:e.message}; }
}

// ── Upload file to Drive and post as chat message ────────────────
function sendChatFile(token, base64Data, fileName, mimeType, caption) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var folder  = getChatDriveFolder_();
    var decoded = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
    var file    = folder.createFile(decoded);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var fileUrl = 'https://drive.google.com/file/d/'+file.getId()+'/view';
    var ws      = getChatSheet_();
    var ts      = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    var mid     = Utilities.getUuid().substring(0,8);
    var msg     = caption || fileName;
    ws.appendRow([ts, user.name, user.role, msg, fileUrl, fileName, mimeType, mid]);
    return {success:true, message:{ts:ts, sender:user.name, role:user.role,
      message:msg, fileUrl:fileUrl, fileName:fileName, mimeType:mimeType, id:mid}};
  } catch(e) { Logger.log('sendChatFile: '+e.message); return {error:e.message}; }
}

// ── Get contact info (for emergency call/mail) ───────────────────
function getContactInfo(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  var raw = PropertiesService.getScriptProperties().getProperty('VC_CONTACTS');
  var contacts = raw ? JSON.parse(raw) : {
    phone: '01855-906475',
    email: 'vectorclasses@gmail.com',
    emergencyName: 'Taaseen (Admin)'
  };
  return {contacts: contacts};
}

function saveContactInfo(token, contacts) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role !== 'admin') return {error:'Admin only.'};
  PropertiesService.getScriptProperties().setProperty('VC_CONTACTS', JSON.stringify(contacts));
  return {success:true};
}

// ── Mentor comments on student reports ──────────────────────────
// Stored in Monthly Records SS, sheet "Mentor_Comments"
function getMentorCommentSheet_() {
  var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
  var ws = ss.getSheetByName('Mentor_Comments');
  if (!ws) {
    ws = ss.insertSheet('Mentor_Comments');
    ws.getRange(1,1,1,7).setValues([['Timestamp','MentorName','MentorSubject','StudentId','SheetName','Comment','CommentId']]);
    ws.getRange(1,1,1,7).setFontWeight('bold').setBackground('#1a3a6b').setFontColor('#ffffff');
    ws.setFrozenRows(1);
    ws.setColumnWidth(6,400);
  }
  return ws;
}

function addMentorComment(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ws  = getMentorCommentSheet_();
    var ts  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    var cid = Utilities.getUuid().substring(0,8);
    ws.appendRow([ts, user.name, user.subject||'General', payload.studentId,
      payload.sheetName, payload.comment, cid]);
    return {success:true};
  } catch(e) { return {error:e.message}; }
}

function getMentorComments(token, studentId) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ws   = getMentorCommentSheet_();
    var data = ws.getDataRange().getDisplayValues();
    var comments = [];
    for (var i=1; i<data.length; i++) {
      if (data[i][3] === studentId) {
        comments.push({ts:data[i][0], mentor:data[i][1], subject:data[i][2],
          sheetName:data[i][4], comment:data[i][5], id:data[i][6]});
      }
    }
    return {comments: comments.reverse()}; // newest first
  } catch(e) { return {error:e.message}; }
}
