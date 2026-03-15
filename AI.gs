// ================================================================
// VECTOR CLASSES — AI.gs  v4.0
// OpenRouter — free tier, no quota issues
// ================================================================

var OPENROUTER_MODEL = 'meta-llama/llama-3.1-8b-instruct:free';
var OPENROUTER_URL   = 'https://openrouter.ai/api/v1/chat/completions';

function getOpenRouterKey_() {
  var key = PropertiesService.getScriptProperties().getProperty('OPENROUTER_API_KEY');
  if (!key) key = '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';
  return key;
}

// ── Run once from editor after pasting your key below ───────────
function authorizeAndSetupAI() {
  try { UrlFetchApp.fetch('https://www.google.com', {muteHttpExceptions:true}); } catch(e) {}
  PropertiesService.getScriptProperties().setProperty('OPENROUTER_API_KEY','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');
  Logger.log('✅ OpenRouter key saved.');
}

// ── Main AI query function ───────────────────────────────────────
function askAI(token, question, sheetName, conversationHistory) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role !== 'admin') return {error:'AI tab is admin only.'};
  if (!question || question.trim()==='') return {error:'Empty question.'};

  try {
    var apiKey  = getOpenRouterKey_();
    var context = buildDataContext_(sheetName||'');

    // Build messages
    var messages = [];
    messages.push({
      role: 'system',
      content: context + '\nAnswer in English or Bangla based on the question language. Be concise. Format numbers nicely.'
    });

    if (conversationHistory && conversationHistory.length > 0) {
      conversationHistory.forEach(function(msg){
        messages.push({role: msg.role === 'user' ? 'user' : 'assistant', content: msg.text});
      });
    }
    messages.push({role: 'user', content: question});

    var payload = JSON.stringify({
      model: OPENROUTER_MODEL,
      messages: messages,
      max_tokens: 1024,
      temperature: 0.7
    });

    var response = UrlFetchApp.fetch(OPENROUTER_URL, {
      method: 'POST',
      headers: {
        'Authorization': 'Bearer ' + apiKey,
        'Content-Type': 'application/json',
        'HTTP-Referer': 'https://vectorclasses.edu.bd',
        'X-Title': 'Vector Classes Portal'
      },
      payload: payload,
      muteHttpExceptions: true
    });

    var result = JSON.parse(response.getContentText());

    if (result.error) {
      Logger.log('OpenRouter error: ' + JSON.stringify(result.error));
      // Fall back to rule-based
      return {success: true, reply: buildRuleBasedResponse_(question, sheetName), fallback: true};
    }

    var reply = result.choices && result.choices[0] && result.choices[0].message ?
                result.choices[0].message.content : null;

    if (!reply) return {success: true, reply: buildRuleBasedResponse_(question, sheetName), fallback: true};

    return {success: true, reply: reply};

  } catch(e) {
    Logger.log('askAI error: ' + e.message);
    return {success: true, reply: buildRuleBasedResponse_(question, sheetName), fallback: true};
  }
}

// ── Rule-based fallback (no API needed) ─────────────────────────
function buildRuleBasedResponse_(question, sheetName) {
  var q = question.toLowerCase();
  var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);

  var sheet = sheetName ? ss.getSheetByName(sheetName) : null;
  if (!sheet) {
    var allSheets = ss.getSheets().filter(function(s){
      return s.getName().toLowerCase().indexOf('batch') !== -1;
    });
    if (allSheets.length > 0) sheet = allSheets[allSheets.length - 1];
  }
  if (!sheet) return 'কোনো sheet পাওয়া যায়নি।';

  var data = sheet.getDataRange().getDisplayValues();
  var students = [], paid = 0, unpaid = 0, totalPaid = 0, totalDue = 0;
  for (var i = 2; i < data.length; i++) {
    var row = data[i];
    if (!row[0] || !row[1]) continue;
    var paidAmt = parseFloat(row[MC.PAID_AMOUNT]) || 0;
    var dueAmt  = parseFloat(row[MC.TOTAL_DUE])   || 0;
    totalPaid += paidAmt; totalDue += dueAmt;
    if (paidAmt > 0) paid++; else unpaid++;
    students.push({name: row[MC.FULL_NAME], id: row[MC.STUDENT_ID], paid: paidAmt, due: dueAmt});
  }
  var label = sheet.getName();

  if (q.indexOf('unpaid') !== -1 || q.indexOf('বাকি') !== -1 || q.indexOf('pay') !== -1) {
    var unpaidList = students.filter(function(s){ return s.paid === 0; });
    var resp = '**' + label + '** — Unpaid: **' + unpaidList.length + '**\n\n';
    unpaidList.slice(0, 20).forEach(function(s, i){ resp += (i+1) + '. ' + s.name + ' (' + s.id + ')\n'; });
    if (unpaidList.length > 20) resp += '...and ' + (unpaidList.length - 20) + ' more.';
    return resp;
  }
  if (q.indexOf('due') !== -1 || q.indexOf('outstanding') !== -1) {
    var dueList = students.filter(function(s){ return s.due > 0; });
    var r = '**' + label + '** — Students with dues: **' + dueList.length + '**\n\n';
    dueList.slice(0,15).forEach(function(s,i){ r += (i+1)+'. '+s.name+' — ৳'+s.due+'\n'; });
    return r;
  }
  if (q.indexOf('total') !== -1 || q.indexOf('summary') !== -1 || q.indexOf('কতজন') !== -1 || q.indexOf('how many') !== -1) {
    return '**' + label + ' — Summary**\n\n' +
      '👥 Total: **' + students.length + '**\n' +
      '✅ Paid: **' + paid + '**\n' +
      '❌ Unpaid: **' + unpaid + '**\n' +
      '💰 Collected: **৳' + totalPaid.toLocaleString() + '**\n' +
      '📋 Outstanding: **৳' + totalDue.toLocaleString() + '**';
  }

  return '**' + label + ' — Quick Summary**\n\n' +
    '👥 Students: **' + students.length + '** | ✅ Paid: **' + paid + '** | ❌ Unpaid: **' + unpaid + '**\n' +
    '💰 Collected: **৳' + totalPaid.toLocaleString() + '** | Outstanding: **৳' + totalDue.toLocaleString() + '**\n\n' +
    '_Try: "কতজন unpaid?", "show summary", "who has dues"_';
}

// ── Build data context ───────────────────────────────────────────
function buildDataContext_(sheetName) {
  var ctx = 'You are an AI assistant for Vector Classes, an HSC coaching centre in Hathazari, Chittagong, Bangladesh.\n';
  ctx += 'You have access to student payment and attendance data.\n\n';
  try {
    var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var sheets = ss.getSheets().map(function(s){return s.getName();})
      .filter(function(n){return n.toLowerCase().indexOf('batch')!==-1;});
    ctx += 'Available sheets: ' + sheets.slice(-6).join(', ') + '\n\n';

    if (sheetName) {
      var ws = ss.getSheetByName(sheetName);
      if (ws) {
        var data = ws.getDataRange().getDisplayValues();
        var students=[], totalPaid=0, totalDue=0, unpaid=0;
        for (var i=2; i<data.length; i++) {
          var row=data[i];
          if (!row[0]||!row[1]) continue;
          var p=parseFloat(row[MC.PAID_AMOUNT])||0;
          var d=parseFloat(row[MC.TOTAL_DUE])||0;
          if(p===0) unpaid++;
          totalPaid+=p; totalDue+=d;
          students.push(row[MC.FULL_NAME]+' ('+row[MC.STUDENT_ID]+') paid:'+p+' due:'+d);
        }
        ctx += 'Sheet: ' + sheetName + '\n';
        ctx += 'Total students: ' + students.length + '\n';
        ctx += 'Total collected: ' + totalPaid + ' BDT\n';
        ctx += 'Outstanding dues: ' + totalDue + ' BDT\n';
        ctx += 'Unpaid count: ' + unpaid + '\n\n';
        ctx += 'Students:\n' + students.slice(0,30).join('\n') + '\n\n';
      }
    }
    try {
      var css = SpreadsheetApp.openById(COST_SS_ID);
      var now = new Date();
      var costWs = css.getSheetByName('Cost Sheet ' + MONTHS[now.getMonth()] + ' ' + String(now.getFullYear()).slice(2));
      if (costWs) {
        var cd = costWs.getDataRange().getDisplayValues();
        var revenue=0, profit=0;
        for(var r=0;r<cd.length;r++){
          var lbl=String(cd[r][11]||'').toLowerCase();
          var val=parseFloat(cd[r][12])||0;
          if(lbl.indexOf('revenue')!==-1&&val>0) revenue=val;
          if(lbl.indexOf('profit')!==-1&&val!==0) profit=val;
        }
        ctx += 'Revenue: ' + revenue + ' BDT, Profit: ' + profit + ' BDT\n\n';
      }
    } catch(e2){}
  } catch(e) { ctx += 'Data unavailable.\n'; }
  return ctx;
}
