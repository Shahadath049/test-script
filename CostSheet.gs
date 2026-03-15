// ================================================================
// VECTOR CLASSES — CostSheet.gs  v2.1
// Uses dedicated cost spreadsheet: COST_SS_ID
// Real structure (verified from spreadsheet):
//   Row 1: Section headers  A="Shahadth-MD"  F="Vector Authority Loan"
//   Row 2: Col headers      A=Date B=Reason C=Amount | E=Date G=Name H=Amount I=Due
//   Row 3+: data
//   Summary: L5=Revenue(IMPORTRANGE), L6=Authority total, L7=MD total, L10=Profit
// ================================================================

function getCostSheetNames(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss = SpreadsheetApp.openById(COST_SS_ID);
    return {sheets: ss.getSheets()
      .map(function(s){return s.getName();})
      .filter(function(n){return n.toLowerCase()!=='sheet5' && n.trim()!=='';})
      .reverse()};
  } catch(e) {return {error:e.message};}
}

function getCostData(token, sheetName) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss = SpreadsheetApp.openById(COST_SS_ID);
    var ws = ss.getSheetByName(sheetName);
    if (!ws) return {error:'Sheet not found: '+sheetName};

    var data = ws.getDataRange().getDisplayValues();
    var expenses=[], payments=[];
    // Section labels from row 1
    var sectionLabel   = data[0] && data[0][0] ? String(data[0][0]).trim() : 'MD Expenses';
    var authorityLabel = data[0] && data[0][5] ? String(data[0][5]).trim() : 'Authority Payments';

    for (var i=2; i<data.length; i++) {
      var row = data[i];
      // A-C: personal/MD expenses
      if (row[0] || row[1]) {
        var a = parseFloat(row[2]);
        if (!isNaN(a) && a > 0)
          expenses.push({date:String(row[0]).trim(), description:String(row[1]).trim(), amount:a});
      }
      // E,G,H,I: authority/teacher payments
      if (row[4] || row[6]) {
        var p = parseFloat(row[7]);
        if (!isNaN(p) && p > 0)
          payments.push({date:String(row[4]).trim(), name:String(row[6]).trim(),
            amount:p, due:parseFloat(row[8])||0});
      }
    }

    // Read summary from L/M columns
    var revenue=0, profit=0;
    for (var i=0; i<data.length; i++) {
      var lbl = String(data[i][11]||'').toLowerCase().trim();
      var val = parseFloat(data[i][12])||0;
      if (lbl.includes('revenue')) revenue = val;
      if (lbl.includes('profit'))  profit  = val;
    }

    var totalExp = expenses.reduce(function(s,r){return s+r.amount;},0);
    var totalPay = payments.reduce(function(s,r){return s+r.amount;},0);
    return {
      sheetName:sectionLabel+' — '+sheetName,
      sectionLabel:sectionLabel, authorityLabel:authorityLabel,
      expenses:expenses, payments:payments,
      summary:{
        totalExpenses:totalExp, totalPayments:totalPay,
        grandTotal:totalExp+totalPay, revenue:revenue,
        profit:profit||(revenue-totalExp-totalPay)
      }
    };
  } catch(e) {Logger.log('getCostData: '+e.message); return {error:e.message};}
}

function addExpenseRecord(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss = SpreadsheetApp.openById(COST_SS_ID);
    var ws = ss.getSheetByName(payload.sheetName);
    if (!ws) return {error:'Sheet not found: '+payload.sheetName};
    var data = ws.getDataRange().getValues();
    var r = data.length + 1;
    for (var i=2; i<data.length; i++) {
      if (!data[i][0] && !data[i][1] && !data[i][2]) {r=i+1; break;}
    }
    ws.getRange(r,1).setValue(payload.date||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd/MM/yyyy'));
    ws.getRange(r,2).setValue(payload.description||'');
    ws.getRange(r,3).setValue(parseFloat(payload.amount)||0);
    SpreadsheetApp.flush();
    return {success:true, message:'Expense added.'};
  } catch(e) {return {error:e.message};}
}

function addTeacherPayment(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss = SpreadsheetApp.openById(COST_SS_ID);
    var ws = ss.getSheetByName(payload.sheetName);
    if (!ws) return {error:'Sheet not found.'};
    var data = ws.getDataRange().getValues();
    var r = data.length + 1;
    for (var i=2; i<data.length; i++) {
      if (!data[i][4] && !data[i][6] && !data[i][7]) {r=i+1; break;}
    }
    ws.getRange(r,5).setValue(payload.date||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd/MM/yyyy'));
    ws.getRange(r,7).setValue(payload.teacherName||'');
    ws.getRange(r,8).setValue(parseFloat(payload.amount)||0);
    ws.getRange(r,9).setValue(parseFloat(payload.due)||0);
    SpreadsheetApp.flush();
    return {success:true, message:'Payment recorded for '+payload.teacherName+'.'};
  } catch(e) {return {error:e.message};}
}

function createNewCostSheet(token, payload) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var ss   = SpreadsheetApp.openById(COST_SS_ID);
    var name = 'Cost Sheet '+payload.month+' '+String(payload.year).slice(2);
    if (ss.getSheetByName(name)) return {error:'Sheet "'+name+'" already exists.'};
    var ws = ss.insertSheet(name);
    // Row 1 — section labels
    ws.getRange(1,1).setValue('MD / Admin').setFontWeight('bold');
    ws.getRange(1,6).setValue('Vector Authority Payments').setFontWeight('bold');
    ws.getRange(1,12).setValue('Summary').setFontWeight('bold');
    // Row 2 — column headers
    ws.getRange(2,1,1,9).setValues([['Date','Reason','Amount','','Date','','Name/Teacher','Amount','Due/Advance']]);
    ws.getRange(2,1,1,9).setFontWeight('bold').setBackground('#1a3a6b').setFontColor('#ffffff');
    ws.setFrozenRows(2);
    // Summary block
    ws.getRange(5,12).setValue('total Revenue');
    ws.getRange(6,12).setValue('Vector Authority Loan');
    ws.getRange(7,12).setValue('MD Expenses');
    ws.getRange(8,12).setValue('Grand Total');
    ws.getRange(10,12).setValue('Profit');
    ws.getRange(7,13).setFormula('=SUM(C3:C200)');
    ws.getRange(6,13).setFormula('=SUM(H3:H200)');
    ws.getRange(8,13).setFormula('=M6+M7');
    ws.getRange(10,13).setFormula('=M5-M8');
    ws.setColumnWidth(2,200); ws.setColumnWidth(7,180);
    SpreadsheetApp.flush();
    return {success:true, message:'Cost sheet created: '+name};
  } catch(e) {return {error:e.message};}
}

function getFinancialAudit(token, months) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var css    = SpreadsheetApp.openById(COST_SS_ID);
    var mss    = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var sheets = css.getSheets()
      .map(function(s){return s.getName();})
      .filter(function(n){return n.toLowerCase()!=='sheet5'&&n.trim()!=='';})
      .slice(0, parseInt(months)||6);
    var results=[];
    sheets.forEach(function(name){
      var ws=css.getSheetByName(name); if(!ws)return;
      var data=ws.getDataRange().getDisplayValues();
      var totalExp=0,totalPay=0,revenue=0,profit=0;
      for(var i=2;i<data.length;i++){
        if(data[i][2]) totalExp+=parseFloat(data[i][2])||0;
        if(data[i][7]) totalPay+=parseFloat(data[i][7])||0;
      }
      for(var i=0;i<data.length;i++){
        var lbl=String(data[i][11]||'').toLowerCase();
        var val=parseFloat(data[i][12])||0;
        if(lbl.includes('revenue'))revenue=val;
        if(lbl.includes('profit'))profit=val;
      }
      if(!revenue){
        var monthMatch=MONTHS.find(function(m){return name.toLowerCase().includes(m.toLowerCase());});
        var yearMatch=name.match(/\d{2}$/);
        if(monthMatch&&yearMatch){
          var yr='20'+yearMatch[0];
          mss.getSheets().forEach(function(s){
            var sn=s.getName();
            if(sn.startsWith('Batch')&&sn.includes(monthMatch)&&sn.includes(yr)){
              var sd=s.getDataRange().getDisplayValues();
              for(var j=2;j<sd.length;j++) revenue+=parseFloat(sd[j][MC.PAID_AMOUNT])||0;
            }
          });
        }
      }
      results.push({month:name.replace(/cost sheet /i,'').trim(),
        expenses:totalExp,teacherPay:totalPay,totalCost:totalExp+totalPay,
        revenue:revenue,profit:profit||(revenue-totalExp-totalPay)});
    });
    return {results:results.reverse()};
  } catch(e){return {error:e.message};}
}

// ── Dashboard summary for current or previous month ─────────────
function getDashboardCostSummary(token, sheetName) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  if (user.role==='teacher') return {error:'Access denied.'};
  try {
    var css = SpreadsheetApp.openById(COST_SS_ID);
    var ws;
    if (sheetName) {
      ws = css.getSheetByName(sheetName);
    } else {
      // Auto-detect current month
      var now=new Date(); var m=MONTHS[now.getMonth()]; var yr=String(now.getFullYear()).slice(2);
      ws=css.getSheetByName('Cost Sheet '+m+' '+yr);
      if(!ws){ // try previous month
        var pm=MONTHS[now.getMonth()-1>=0?now.getMonth()-1:11];
        var py=now.getMonth()===0?String(now.getFullYear()-1).slice(2):yr;
        ws=css.getSheetByName('Cost Sheet '+pm+' '+py);
      }
    }
    if (!ws) return {error:'Cost sheet not found.'};
    var data = ws.getDataRange().getDisplayValues();

    // Read summary block: label in col L (11), value in col M (12)
    var revenue=0, totalCost=0, profit=0, mdCost=0, authCost=0;
    for(var i=0;i<Math.min(data.length,15);i++){
      var lbl=String(data[i][11]||'').toLowerCase().trim();
      var val=parseFloat(data[i][12])||0;
      if(lbl.indexOf('revenue')!==-1&&val>0) revenue=val;
      if(lbl.indexOf('profit')!==-1&&val!==0) profit=val;
      // Also check cols P/Q (15/16) for alternate summary position
      var lbl2=String(data[i][15]||'').toLowerCase().trim();
      var val2=parseFloat(data[i][16])||0;
      if(lbl2.indexOf('revenue')!==-1&&val2>0) revenue=val2;
      if(lbl2.indexOf('total cost')!==-1&&val2>0) totalCost=val2;
      if(lbl2.indexOf('profit')!==-1&&val2!==0) profit=val2;
      if(lbl2.indexOf('running batch cost')!==-1&&val2>0) mdCost=val2;
      if(lbl2.indexOf('authority  cost')!==-1&&val2>0) authCost=val2;
    }
    if(!totalCost) totalCost=mdCost+authCost;
    if(!profit&&revenue) profit=revenue-totalCost;

    // Loans: rows in cols E-H (4-8) where col G has name and col H has amount
    var loans=[];
    for(var i=2;i<data.length;i++){
      var name=String(data[i][6]||'').trim();
      var amt=parseFloat(data[i][7])||0;
      var due=parseFloat(data[i][8])||0;
      if(name&&amt>0&&!name.toLowerCase().startsWith('date')&&!name.toLowerCase().startsWith('reason'))
        loans.push({name:name, amount:amt, due:due});
    }
    var totalLoans=loans.reduce(function(s,l){return s+l.amount;},0);

    return {
      success:true, sheetName:ws.getName(),
      revenue:revenue, totalCost:totalCost, profit:profit,
      mdCost:mdCost, authCost:authCost,
      loans:loans, totalLoans:totalLoans
    };
  } catch(e){Logger.log('getDashboardCostSummary: '+e.message); return {error:e.message};}
}
