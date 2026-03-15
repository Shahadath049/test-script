// ================================================================
// VECTOR CLASSES — Analytics.gs  v3.0 — Deep Student Analysis
// ================================================================

function getStudentAnalytics(token, studentId) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired.'};
  try {
    var ss     = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var sheets = ss.getSheets();
    var SKIP = ['batch 25 student data','batch 26 student data',
                'batch 27 data ','form responses 1','sheet5'];
    var monthlySheets = sheets.filter(function(s){
      var n = s.getName().toLowerCase();
      return n.startsWith('batch') && !n.startsWith('cost') &&
             !n.includes('student') && !n.includes('data') &&
             SKIP.indexOf(n) === -1;
    });
    var history = [];
    var sid = studentId.trim();

    monthlySheets.forEach(function(ws) {
      var data = ws.getDataRange().getDisplayValues();
      for (var i=2; i<data.length; i++) {
        if (!data[i][MC.STUDENT_ID]||data[i][MC.STUDENT_ID].trim()!==sid) continue;
        var row = data[i];
        var enrolled=[];
        Object.keys(SUBJ_ENROLL_COL).forEach(function(s){
          if (String(row[SUBJ_ENROLL_COL[s]]).toUpperCase()==='TRUE') enrolled.push(s);
        });

        // Subject-wise exam scores
        var examBySubject={};
        var examTotal=0, examObt=0;
        EXAM_SLOT_COLS.forEach(function(slot){
          var t=parseFloat(row[slot.total])||0;
          var oRaw=row[slot.obtained];
          var absent = !oRaw || String(oRaw).toUpperCase()==='ABSENT' || String(oRaw).trim()==='';
          if (t>0 && !absent) {
            var o=parseFloat(oRaw)||0;
            examTotal+=t; examObt+=o;
            examBySubject[slot.label]={total:t, obtained:o, pct:Math.round(o/t*100)};
          } else if (t>0 && absent) {
            examBySubject[slot.label]={total:t, obtained:0, pct:0, absent:true};
          }
        });

        // Attendance by subject
        var attData={};
        Object.keys(SUBJ_ATT_COLS).forEach(function(s){
          var cols=SUBJ_ATT_COLS[s];
          var tot=parseFloat(row[cols.total])||0;
          var att=parseFloat(row[cols.attended])||0;
          if (tot>0) attData[s]={total:tot,attended:att,pct:Math.round(att/tot*100)};
        });
        var avgAtt=0, attCount=0;
        Object.values(attData).forEach(function(a){avgAtt+=a.pct;attCount++;});

        // Class rank calculation
        var allMarks=[];
        for (var j=2;j<data.length;j++){
          if (!data[j][MC.STUDENT_ID]) continue;
          var tm=0;
          EXAM_SLOT_COLS.forEach(function(slot){
            var o=data[j][slot.obtained];
            if (o&&String(o).toUpperCase()!=='ABSENT') tm+=parseFloat(o)||0;
          });
          allMarks.push({id:data[j][MC.STUDENT_ID].trim(),marks:tm});
        }
        allMarks.sort(function(a,b){return b.marks-a.marks;});
        var rank=1, totalStudents=allMarks.length;
        for(var k=0;k<allMarks.length;k++){if(allMarks[k].id===sid){rank=k+1;break;}}
        var percentile = totalStudents>1 ? Math.round((1-(rank-1)/(totalStudents-1))*100) : 100;

        history.push({
          sheetName:    ws.getName(),
          enrolled:     enrolled,
          examBySubject:examBySubject,
          examObtained: examObt,
          examTotal:    examTotal,
          examPct:      examTotal>0?Math.round(examObt/examTotal*100):0,
          attendance:   attData,
          avgAttPct:    attCount>0?Math.round(avgAtt/attCount):0,
          paid:         parseFloat(row[MC.PAID_AMOUNT])||0,
          totalDue:     parseFloat(row[MC.TOTAL_DUE])||0,
          rank:         rank,
          totalStudents:totalStudents,
          percentile:   percentile
        });
        break;
      }
    });

    if (history.length===0) return {error:'Student '+sid+' not found in any sheet.'};

    // ── Summary calculations ──────────────────────────────────────
    var avgExamPct = history.reduce(function(s,r){return s+r.examPct;},0)/history.length;
    var avgAtt2    = history.reduce(function(s,r){return s+r.avgAttPct;},0)/history.length;
    var totalPaid  = history.reduce(function(s,r){return s+r.paid;},0);
    var latestDue  = history[history.length-1].totalDue;
    var bestRank   = Math.min.apply(null,history.map(function(r){return r.rank;}));
    var avgPercentile = Math.round(history.reduce(function(s,r){return s+r.percentile;},0)/history.length);

    // ── Trend analysis ────────────────────────────────────────────
    var trend = 'stable';
    var trendDetail = '';
    if (history.length >= 3) {
      var recent = history.slice(-3).map(function(r){return r.examPct;});
      var diff1 = recent[1]-recent[0], diff2 = recent[2]-recent[1];
      if (diff1>5 && diff2>5) { trend='improving'; trendDetail='Consistent upward trend in last 3 months.'; }
      else if (diff1<-5 && diff2<-5) { trend='declining'; trendDetail='Consistent decline in last 3 months. Immediate attention needed.'; }
      else if (diff2>10) { trend='recovering'; trendDetail='Recent strong improvement after a dip.'; }
      else if (diff2<-10) { trend='at-risk'; trendDetail='Sharp recent decline. Intervention recommended.'; }
      else { trend='stable'; trendDetail='Performance relatively consistent.'; }
    } else if (history.length===2) {
      var d = history[1].examPct - history[0].examPct;
      if (d>5) trend='improving';
      else if (d<-5) trend='declining';
    }

    // ── Subject boosters & degraders ─────────────────────────────
    var subjectAvg={};
    history.forEach(function(h){
      Object.keys(h.examBySubject).forEach(function(subj){
        if (!h.examBySubject[subj].absent) {
          if (!subjectAvg[subj]) subjectAvg[subj]={total:0,count:0};
          subjectAvg[subj].total += h.examBySubject[subj].pct;
          subjectAvg[subj].count++;
        }
      });
    });
    var boosters=[], degraders=[], average=[];
    Object.keys(subjectAvg).forEach(function(subj){
      var avg2=Math.round(subjectAvg[subj].total/subjectAvg[subj].count);
      subjectAvg[subj].avg=avg2;
      if (avg2>=75) boosters.push({subj:subj,avg:avg2});
      else if (avg2<50) degraders.push({subj:subj,avg:avg2});
      else average.push({subj:subj,avg:avg2});
    });
    boosters.sort(function(a,b){return b.avg-a.avg;});
    degraders.sort(function(a,b){return a.avg-b.avg;});

    // ── Attendance-performance correlation ────────────────────────
    var attPerfCorr = 'no data';
    if (history.length>=2) {
      var highAtt = history.filter(function(r){return r.avgAttPct>=80;});
      var lowAtt  = history.filter(function(r){return r.avgAttPct<60;});
      var highAttExam = highAtt.length>0 ? highAtt.reduce(function(s,r){return s+r.examPct;},0)/highAtt.length : 0;
      var lowAttExam  = lowAtt.length>0  ? lowAtt.reduce(function(s,r){return s+r.examPct;},0)/lowAtt.length : 0;
      if (highAtt.length>0 && lowAtt.length>0) {
        attPerfCorr = highAttExam>lowAttExam ? 'positive' : 'weak';
      } else if (highAtt.length>0) {
        attPerfCorr = 'high-attendance';
      } else if (lowAtt.length>0) {
        attPerfCorr = 'low-attendance';
      }
    }

    // ── SWOT Analysis ─────────────────────────────────────────────
    var strengths=[], weaknesses=[], opportunities=[], threats=[];
    if (boosters.length>0) strengths.push('Strong in '+boosters.map(function(b){return b.subj+' ('+b.avg+'%)';}).join(', '));
    if (avgAtt2>=85) strengths.push('Excellent attendance ('+Math.round(avgAtt2)+'% average)');
    if (trend==='improving') strengths.push('Consistent upward performance trend');
    if (avgPercentile>=75) strengths.push('Top '+( 100-avgPercentile)+'% of class consistently');

    if (degraders.length>0) weaknesses.push('Struggling in '+degraders.map(function(d){return d.subj+' ('+d.avg+'%)';}).join(', '));
    if (avgAtt2<70) weaknesses.push('Below-average attendance ('+Math.round(avgAtt2)+'%)');
    if (trend==='declining'||trend==='at-risk') weaknesses.push('Declining exam performance');
    if (latestDue>0) weaknesses.push('Outstanding dues of ৳'+Math.round(latestDue));

    if (degraders.length>0) opportunities.push('Targeted tutoring in '+degraders.map(function(d){return d.subj;}).join(', ')+' could significantly boost overall score');
    if (avgAtt2<80) opportunities.push('Improving attendance by 10% could correlate with better exam results');
    if (trend==='recovering') opportunities.push('Recent recovery trend — reinforce with extra support now');
    if (boosters.length>0) opportunities.push('Leverage strength in '+boosters[0].subj+' to build confidence');

    if (trend==='declining'||trend==='at-risk') threats.push('Continued decline may affect HSC preparation significantly');
    if (avgAtt2<60) threats.push('Critical attendance level — risk of missing important content');
    if (degraders.length>=2) threats.push('Multiple weak subjects may overwhelm without structured support');
    if (latestDue>0) threats.push('Financial dues may affect continued enrollment');

    // ── Outlier status (class position) ──────────────────────────
    var outlierStatus = '';
    var latestPercentile = history[history.length-1].percentile;
    if (latestPercentile>=90) outlierStatus = 'top-performer';
    else if (latestPercentile>=70) outlierStatus = 'above-average';
    else if (latestPercentile>=40) outlierStatus = 'average';
    else if (latestPercentile>=20) outlierStatus = 'below-average';
    else outlierStatus = 'needs-support';

    // ── Student name ──────────────────────────────────────────────
    var studentName='';
    var lastSheet=ss.getSheetByName(history[history.length-1].sheetName);
    if (lastSheet) {
      var ld=lastSheet.getDataRange().getDisplayValues();
      for (var i=2;i<ld.length;i++){
        if (ld[i][MC.STUDENT_ID]&&ld[i][MC.STUDENT_ID].trim()===sid){studentName=ld[i][MC.FULL_NAME];break;}
      }
    }

    return {
      studentId:sid, studentName:studentName, history:history,
      subjectAvg: subjectAvg,
      boosters: boosters, degraders: degraders, averageSubjects: average,
      trend: trend, trendDetail: trendDetail,
      attPerfCorr: attPerfCorr,
      swot: {strengths:strengths, weaknesses:weaknesses, opportunities:opportunities, threats:threats},
      outlierStatus: outlierStatus,
      summary:{
        avgExamPct:Math.round(avgExamPct), avgAttPct:Math.round(avgAtt2),
        totalPaid:totalPaid, latestDue:latestDue, bestRank:bestRank,
        months:history.length, avgPercentile:avgPercentile,
        latestRank:history[history.length-1].rank,
        latestTotal:history[history.length-1].totalStudents,
        latestPercentile:latestPercentile
      }
    };
  } catch(e){Logger.log('getStudentAnalytics: '+e.message+'\n'+e.stack);return {error:e.message};}
}

// ── DASHBOARD — ultra-fast: reads only 3 columns ─────────────────
function getDashboardStats(token) {
  var user = validateSession(token);
  if (!user) return {error:'Session expired. Please sign out and sign in again.'};
  try {
    var ss = SpreadsheetApp.openById(MONTHLY_SS_ID);
    var names = ss.getSheets().map(function(s){return s.getName();});
    var SKIP_WORDS = ['student','data','cost','form responses','sheet5'];
    var targetName = '';
    for (var i = names.length-1; i >= 0; i--) {
      var nl = names[i].toLowerCase();
      var skip = false;
      for (var w=0; w<SKIP_WORDS.length; w++) {
        if (nl.indexOf(SKIP_WORDS[w]) !== -1) { skip=true; break; }
      }
      if (!skip && nl.indexOf('batch') !== -1) { targetName = names[i]; break; }
    }
    if (!targetName) return {error:'No monthly sheet found.'};
    var ws = ss.getSheetByName(targetName);
    var lastRow = ws.getLastRow();
    if (lastRow < 3) return {sheetName:targetName, total:0, paid:0, unpaid:0, totalRevenue:0, totalDue:0, totalDiscount:0};
    var numRows = lastRow - 2;
    var block = ws.getRange(3, 1, numRows, 17).getValues();
    var total=0, paid=0, unpaid=0, totalRevenue=0, totalDue=0, totalDiscount=0;
    for (var r=0; r<block.length; r++) {
      if (!block[r][0]) continue;
      total++;
      var p = parseFloat(block[r][15]) || 0;
      var d = parseFloat(block[r][16]) || 0;
      var disc = parseFloat(block[r][MC.ADD_DISCOUNT]) || 0;
      totalRevenue += p; totalDiscount += disc;
      if (p > 0) paid++; else unpaid++;
      if (d > 0) totalDue += d;
    }
    return {sheetName:targetName, total:total, paid:paid, unpaid:unpaid,
            totalRevenue:totalRevenue, totalDue:totalDue, totalDiscount:totalDiscount};
  } catch(e) {
    Logger.log('getDashboardStats ERROR: ' + e.message);
    return {error: 'Error: '+e.message};
  }
}
