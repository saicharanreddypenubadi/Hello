/**
 * Course Feedback Portal - Google Apps Script backend (container-bound to the Google Sheet).
 * Sheets required: Learners, Batches, Batch_Modules, Feedback  (import Course_Feedback_Cleaned.xlsx).
 * Feedback columns: Timestamp, Email, Learner, Batch, Course, Module, Trainer,
 *                   Teaching, Content, Pace, Overall, Liked, Improve
 */
var FEEDBACK_HEADERS = ['Timestamp','Email','Learner','Batch','Course','Module','Trainer',
                        'Teaching','Content','Pace','Overall','Liked','Improve'];

function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) || 'portal';
  if (page === 'dashboard') {
    var t = HtmlService.createTemplateFromFile('Dashboard');
    t.key = (e.parameter.key || '');
    return t.evaluate().setTitle('Feedback Dashboard')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createTemplateFromFile('Portal').evaluate().setTitle('Course Feedback')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- helpers ---------- */
function table_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing sheet: ' + name);
  var v = sh.getDataRange().getValues();
  var h = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o;
  });
}
function normEmail_(s) { return String(s || '').trim().toLowerCase(); }
function fmtTs_(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(v);
}
function feedbackSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Feedback');
  if (!sh) { sh = ss.insertSheet('Feedback'); sh.appendRow(FEEDBACK_HEADERS); }
  return sh;
}

/* ---------- step 1: identify learner by registered email ---------- */
function lookupLearner(emailRaw) {
  var email = normEmail_(emailRaw);
  if (!/^[a-z0-9._+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(email))
    return { ok: false, error: 'Please enter a valid email address.' };
  var L = table_('Learners').filter(function (r) { return normEmail_(r['Email']) === email; })[0];
  if (!L) return { ok: false, error: 'This email is not registered. Use the email you registered with.' };
  var batch = L['Batch Code'];
  var course = (table_('Batches').filter(function (b) { return b['Batch Code'] === batch; })[0] || {})['Course'];
  var done = {};
  table_('Feedback').forEach(function (r) { if (normEmail_(r['Email']) === email) done[r['Module']] = true; });
  var mods = table_('Batch_Modules').filter(function (m) { return m['Batch Code'] === batch; })
    .map(function (m) { return { module: m['Module'], trainer: m['Trainer'], submitted: !!done[m['Module']] }; });
  return { ok: true, name: L['Learner Name'], batch: batch, course: course, modules: mods };
}

/* ---------- step 2: submit (server re-validates everything) ---------- */
function submitFeedback(p) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var info = lookupLearner(p.email);
    if (!info.ok) return info;
    var m = info.modules.filter(function (x) { return x.module === p.module; })[0];
    if (!m) return { ok: false, error: 'That module is not part of your batch.' };
    var ratings = {};
    ['Teaching','Content','Pace','Overall'].forEach(function (k) {
      var n = Number(p[k.toLowerCase()]);
      if (!(n >= 1 && n <= 5 && n % 1 === 0)) throw new Error('Please rate ' + k + ' from 1 to 5.');
      ratings[k] = n;
    });
    var clip = function (s) { return String(s || '').trim().slice(0, 500); };
    var email = normEmail_(p.email);
    var row = [Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
      email, info.name, info.batch, info.course, m.module, m.trainer,
      ratings.Teaching, ratings.Content, ratings.Pace, ratings.Overall, clip(p.liked), clip(p.improve)];
    var sh = feedbackSheet_(), data = sh.getDataRange().getValues(), found = -1;
    for (var i = 1; i < data.length; i++)          // one response per learner per module
      if (normEmail_(data[i][1]) === email && data[i][5] === m.module) { found = i + 1; break; }
    if (found > 0) sh.getRange(found, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    return { ok: true, updated: found > 0 };
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  } finally { lock.releaseLock(); }
}

/* ---------- dashboard data (no emails leave the server) ---------- */
function getDashboardData(key) {
  var need = PropertiesService.getScriptProperties().getProperty('DASHBOARD_KEY');
  if (need && key !== need) return { ok: false, error: 'Access key required: add &key=... to the URL.' };
  var rows = table_('Feedback').map(function (r) {
    return { ts: fmtTs_(r['Timestamp']), batch: r['Batch'], course: r['Course'], module: r['Module'],
      trainer: r['Trainer'], teaching: r['Teaching'] === '' ? null : +r['Teaching'],
      content: r['Content'] === '' ? null : +r['Content'], pace: r['Pace'] === '' ? null : +r['Pace'],
      overall: r['Overall'] === '' ? null : +r['Overall'], liked: r['Liked'], improve: r['Improve'] };
  });
  var learners = {}; table_('Learners').forEach(function (l) { learners[l['Batch Code']] = (learners[l['Batch Code']] || 0) + 1; });
  var mods = {}; table_('Batch_Modules').forEach(function (m) { mods[m['Batch Code']] = (mods[m['Batch Code']] || 0) + 1; });
  var expected = {}; Object.keys(learners).forEach(function (b) { expected[b] = learners[b] * (mods[b] || 0); });
  return { ok: true, rows: rows, expected: expected, updated: new Date().toISOString() };
}
