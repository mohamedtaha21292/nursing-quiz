/*** كويز التمريض الأسبوعي - الخادم ***/
var ADMIN_TOKEN = 'sb4t8ay6tg6thn3n4mys4ntx';
var WEEK = 1;
var QUESTIONS = [
  {q:'امتى تنظف إيديك؟', o:['لو باين عليها وسخ بس','قبل ما تلمس المريض وبعد ما تخلص منه، وبعد لمس حواليه','أول الشيفت وآخره'], a:1},
  {q:'المنظار بعد ما يطلع من المريض، أول حاجة نعملها إيه؟', o:['يتحط في الخزانة لحد آخر اليوم','تنظيف مبدئي فوراً قبل ما يتحرك من الأوضة','يتغسل بالمياه بس ويتشال'], a:1},
  {q:'القفاز المستعمل بعد الكشف يترمى فين؟', o:['كيس النفايات المعدية (الأحمر)','كيس الزبالة العادي (الأسود)','صندوق الأدوات الحادة'], a:0}
];

function sheet_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('SHEET_ID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('كويز التمريض - النتايج');
    var sh0 = ss.getSheets()[0];
    sh0.setName('results');
    sh0.appendRow(['ts','week','name','answers','score','seconds','entry']);
    p.setProperty('SHEET_ID', ss.getId());
    return sh0;
  }
  var sh = ss.getSheetByName('results');
  if (!sh) { sh = ss.insertSheet('results'); sh.appendRow(['ts','week','name','answers','score','seconds','entry']); }
  return sh;
}

function out_(o, cb) {
  var body = JSON.stringify(o);
  if (cb) return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var p = e.parameter || {};
  var res;
  try {
    if (p.action === 'quiz') res = quiz_(p);
    else if (p.action === 'check') res = check_(p);
    else if (p.action === 'submit') res = submit_(p);
    else if (p.action === 'board') res = board_(p);
    else if (p.action === 'admin') res = admin_(p);
    else if (p.action === 'reset') res = reset_(p);
    else res = { ok:false, error:'unknown_action' };
  } catch (err) { res = { ok:false, error:String(err) }; }
  return out_(res, p.callback);
}

function quiz_(p) {
  var qs = QUESTIONS.map(function (x) { return { q: x.q, o: x.o }; });
  return { ok:true, week:String(p.week || WEEK), questions:qs };
}

function check_(p) {
  var i = Number(p.i), pick = Number(p.pick);
  if (!(i >= 0 && i < QUESTIONS.length) || !(pick >= 0 && pick < QUESTIONS[i].o.length)) {
    return { ok:false, error:'bad_input' };
  }
  return { ok:true, correct: pick === QUESTIONS[i].a };
}

function rank_(sh, week, score, secs) {
  var data = sh.getDataRange().getValues().slice(1);
  var better = 0, count = 0;
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][1]) !== week) continue;
    count++;
    var s = Number(data[i][4]), t = Number(data[i][5]);
    if (s > score || (s === score && t < secs)) better++;
  }
  return { rank: better + 1, count: count };
}

function submit_(p) {
  var name = String(p.name || '').replace(/[<>\n\r]/g, '').slice(0, 60);
  var parts = String(p.answers || '').split(',');
  var entry = String(p.entry || '').slice(0, 40);
  var week = String(p.week || WEEK);
  if (!name || parts.length !== QUESTIONS.length) return { ok:false, error:'bad_input' };
  var sh = sheet_();
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (entry && String(data[i][6]) === entry) {
      var r0 = rank_(sh, week, Number(data[i][4]), Number(data[i][5]));
      return { ok:true, score:Number(data[i][4]), total:QUESTIONS.length, dup:true, rank:r0.rank, count:r0.count };
    }
  }
  var score = 0;
  for (var k = 0; k < QUESTIONS.length; k++) { if (Number(parts[k]) === QUESTIONS[k].a) score++; }
  var secs = Math.max(1, Math.min(900, Number(p.seconds) || 0));
  sh.appendRow([new Date(), week, name, parts.join(','), score, secs, entry]);
  var r = rank_(sh, week, score, secs);
  return { ok:true, score:score, total:QUESTIONS.length, seconds:secs, rank:r.rank, count:r.count };
}

function board_(p) {
  var sh = sheet_();
  var week = String(p.week || WEEK);
  var data = sh.getDataRange().getValues().slice(1);
  var rows = [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][1]) !== week) continue;
    rows.push({ name:String(data[i][2]), score:Number(data[i][4]), seconds:Number(data[i][5]) });
  }
  rows.sort(function (a, b) { return b.score - a.score || a.seconds - b.seconds; });
  return { ok:true, week:week, count:rows.length, rows:rows.slice(0, 60) };
}

function admin_(p) {
  if (String(p.token || '') !== ADMIN_TOKEN) return { ok:false, error:'denied' };
  var sh = sheet_();
  var data = sh.getDataRange().getValues().slice(1);
  var week = String(p.week || WEEK);
  var rows = [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][1]) !== week) continue;
    rows.push({ name:String(data[i][2]), score:Number(data[i][4]), seconds:Number(data[i][5]), ts:String(data[i][0]) });
  }
  rows.sort(function (a, b) { return b.score - a.score || a.seconds - b.seconds; });
  return { ok:true, week:week, questions:QUESTIONS, results:rows };
}

function reset_(p) {
  if (String(p.token || '') !== ADMIN_TOKEN) return { ok:false, error:'denied' };
  var week = String(p.week || WEEK);
  var sh = sheet_();
  var data = sh.getDataRange().getValues();
  var del = 0;
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][1]) === week) { sh.deleteRow(i + 1); del++; }
  }
  return { ok:true, week:week, deleted:del };
}
