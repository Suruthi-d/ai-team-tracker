/**
 * AI Assistant Team Tracker: Google Apps Script backend.
 * Data lives in the Google Sheet this script is attached to:
 *   Tracker  - one row per task (same layout as the Excel "Tracker" sheet)
 *   Activity - every update, completion, upload, comment (the shared feed)
 *   Settings - team members, superior name, notification emails, TeamPIN, SuperiorPIN
 * Every request (read, save, upload, new task, comment) is checked on the server:
 * team members use TeamPIN, the superior uses SuperiorPIN. The PINs live only in the Sheet, never in this code.
 */
var TRACKER = 'Tracker', ACTIVITY = 'Activity', SETTINGS = 'Settings';
var TRACKER_HEADERS = ['ID','Phase No','Phase','Task','Assigned To','Start','End','Days','Deliverable',
  'Status','Progress %','Remarks','Proof / Work Link','Last Updated','Updated By'];
var ACTIVITY_HEADERS = ['Timestamp','Who','Task ID','Action','Details','Link'];

/* ---------------- JSON API (called by the GitHub Pages site) ----------------
 * POST body (text/plain): {"fn": "getData", "args": [who, pin, ...]}
 * Reply: {"result": ...} or {"error": "message"}
 */
var API = { checkLogin: checkLogin, getData: getData, updateTask: updateTask, uploadWork: uploadWork,
            addTask: addTask, addComment: addComment };

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (!API.hasOwnProperty(req.fn)) throw new Error('Unknown action');
    out = { result: API[req.fn].apply(null, req.args || []) };
  } catch (err) { out = { error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'AI Assistant Team Tracker API' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor (Run > setup) after attaching the script to the sheet. */
function setup() {
  var ss = SpreadsheetApp.getActive();
  var tr = ss.getSheetByName(TRACKER);
  if (!tr) { tr = ss.insertSheet(TRACKER); tr.appendRow(TRACKER_HEADERS); }
  var ac = ss.getSheetByName(ACTIVITY);
  if (!ac) { ac = ss.insertSheet(ACTIVITY); ac.appendRow(ACTIVITY_HEADERS); ac.setFrozenRows(1); }
  var st = ss.getSheetByName(SETTINGS);
  if (!st) {
    st = ss.insertSheet(SETTINGS);
    st.getRange(1, 1, 7, 2).setValues([
      ['Key', 'Value'],
      ['Members', 'Suruthi,Diwakaran,Aswathy'],
      ['SuperiorName', 'Superior'],
      ['NotifyEmails', ''],          // comma-separated: team + superior emails
      ['NotifyOn', 'Completed'],     // Completed | All
      ['UploadFolderId', ''],
      ['SiteUrl', '']                // your GitHub Pages link, used in emails
    ]);
  }
  // Team PIN (all members) and a separate Superior PIN. Setup fills in random ones only if empty;
  // type your own PINs into these cells in the Settings sheet. Re-running setup keeps existing PINs.
  ['TeamPIN', 'SuperiorPIN'].forEach(function (k) {
    if (!getSetting_(k)) setSetting_(k, String(Math.floor(100000 + Math.random() * 900000)));
  });
  if (!getSetting_('UploadFolderId')) {
    var f = DriveApp.createFolder('AI Assistant - Team Work Uploads');
    setSetting_('UploadFolderId', f.getId());
  }
  log_('System', '', 'Setup', 'Tracker app initialised', '');
}

/* ---------------- read ---------------- */
function getData(who, pin) {
  auth_(who, pin);
  return snapshot_();
}

function snapshot_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  var tr = ss.getSheetByName(TRACKER).getDataRange().getValues();
  var h = tr.shift(), ix = index_(h);
  var tasks = tr.filter(function (r) { return r[ix['ID']]; }).map(function (r) {
    return {
      id: String(r[ix['ID']]), phaseNo: Number(r[ix['Phase No']]) || 0, phase: r[ix['Phase']], task: r[ix['Task']],
      owner: r[ix['Assigned To']], start: fmt_(r[ix['Start']], tz, 'yyyy-MM-dd'), end: fmt_(r[ix['End']], tz, 'yyyy-MM-dd'),
      deliverable: r[ix['Deliverable']], status: r[ix['Status']] || 'Not Started',
      progress: Math.round((Number(r[ix['Progress %']]) || 0) * 100), remarks: r[ix['Remarks']],
      link: r[ix['Proof / Work Link']], updated: fmt_(r[ix['Last Updated']], tz, "yyyy-MM-dd'T'HH:mm:ss"),
      updatedBy: r[ix['Updated By']]
    };
  });
  var acRows = ss.getSheetByName(ACTIVITY).getDataRange().getValues(); acRows.shift();
  var activity = acRows.slice(-300).reverse().map(function (r) {
    return { ts: fmt_(r[0], tz, "yyyy-MM-dd'T'HH:mm:ss"), who: r[1], taskId: r[2], action: r[3], details: r[4], link: r[5] };
  });
  return {
    tasks: tasks, activity: activity,
    settings: {
      members: members_(),
      superior: getSetting_('SuperiorName') || 'Superior'
    },
    serverTime: fmt_(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss")
  };
}

/* ---------------- login ---------------- */
function checkLogin(who, pin) { return getData(who, pin); }

/* ---------------- write ---------------- */
function updateTask(who, pin, id, f) {
  auth_(who, pin);
  if (f.link) f.link = safeLink_(f.link);
  return withLock_(function () {
    var s = data_(), row = findRow_(s, id), ix = s.ix, r = s.rows[row];
    if (!canEdit_(who, r[ix['Assigned To']])) throw new Error('Only the member assigned to this task can update ' + id);
    var before = r[ix['Status']], changes = [];
    if (f.status != null && f.status !== before) { r[ix['Status']] = f.status; changes.push('status: ' + before + ' -> ' + f.status); }
    if (f.progress != null) { var p = Math.max(0, Math.min(100, Number(f.progress))) / 100;
      if (Math.round(p * 100) !== Math.round((Number(r[ix['Progress %']]) || 0) * 100)) changes.push('progress ' + Math.round(p * 100) + '%');
      r[ix['Progress %']] = p; }
    if (f.status === 'Completed') r[ix['Progress %']] = 1;
    if (f.remarks != null && f.remarks !== r[ix['Remarks']]) { r[ix['Remarks']] = f.remarks; if (f.remarks) changes.push('note: ' + f.remarks); }
    if (f.link != null && f.link !== r[ix['Proof / Work Link']]) { r[ix['Proof / Work Link']] = f.link; if (f.link) changes.push('work link added'); }
    var ownerChanged = false;
    ['owner:Assigned To', 'start:Start', 'end:End', 'task:Task'].forEach(function (m) {
      var k = m.split(':')[0], col = m.split(':')[1];
      if (f[k] != null && String(f[k]) !== String(r[ix[col]])) {
        r[ix[col]] = (k === 'start' || k === 'end') ? new Date(f[k] + 'T00:00:00') : f[k];
        if (k === 'owner') ownerChanged = true;
        changes.push(k === 'owner' ? 'assigned to ' + f[k] : k + ' changed');
      }
    });
    if (!changes.length) return snapshot_();
    r[ix['Last Updated']] = new Date(); r[ix['Updated By']] = who;
    s.sheet.getRange(row + 2, 1, 1, r.length).setValues([r]);
    var action = f.status === 'Completed' && before !== 'Completed' ? 'Completed' : (ownerChanged ? 'Assigned' : 'Updated');
    log_(who, id, action, r[ix['Task']] + ' | ' + changes.join('; '), r[ix['Proof / Work Link']] || '');
    notify_(action, who, id, r[ix['Task']], r[ix['Assigned To']], r[ix['Proof / Work Link']]);
    return snapshot_();
  });
}

function uploadWork(who, pin, id, name, mime, base64) {
  auth_(who, pin);
  var s = data_(), row = findRow_(s, id);
  if (!canEdit_(who, s.rows[row][s.ix['Assigned To']])) throw new Error('Only the assigned member can upload work for ' + id);
  var folder = DriveApp.getFolderById(getSetting_('UploadFolderId'));
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(base64), mime, id + ' - ' + who + ' - ' + name));
  var url = file.getUrl();
  withLock_(function () { s.sheet.getRange(row + 2, s.ix['Proof / Work Link'] + 1).setValue(url); });
  log_(who, id, 'Uploaded', name, url);
  return url;
}

function addTask(who, pin, t) {
  auth_(who, pin);
  if (members_().indexOf(who) < 0) throw new Error('Only team members can add tasks');
  return withLock_(function () {
    var s = data_(), ix = s.ix, n = s.rows.length + 1, id = 'T' + ('0' + n).slice(-2);
    while (s.rows.some(function (r) { return r[ix['ID']] === id; })) id = 'T' + (++n);
    var r = new Array(s.header.length).fill('');
    r[ix['ID']] = id; r[ix['Phase No']] = Number(t.phaseNo) || ''; r[ix['Phase']] = t.phase || ''; r[ix['Task']] = t.task;
    r[ix['Assigned To']] = t.owner; r[ix['Start']] = new Date(t.start + 'T00:00:00'); r[ix['End']] = new Date(t.end + 'T00:00:00');
    r[ix['Deliverable']] = t.deliverable || ''; r[ix['Status']] = 'Not Started'; r[ix['Progress %']] = 0;
    r[ix['Last Updated']] = new Date(); r[ix['Updated By']] = who;
    s.sheet.appendRow(r);
    s.sheet.getRange(s.sheet.getLastRow(), ix['Days'] + 1).setFormula('=G' + s.sheet.getLastRow() + '-F' + s.sheet.getLastRow() + '+1');
    log_(who, id, 'Assigned', 'New task "' + t.task + '" assigned to ' + t.owner, '');
    notify_('Assigned', who, id, t.task, t.owner, '');
    return snapshot_();
  });
}

function addComment(who, pin, id, text) {
  auth_(who, pin);
  if (!text) return snapshot_();
  log_(who, id || '', 'Comment', text, '');
  return snapshot_();
}

/* ---------------- helpers ---------------- */
function data_() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(TRACKER), v = sheet.getDataRange().getValues(), header = v.shift();
  return { sheet: sheet, header: header, rows: v, ix: index_(header) };
}
function index_(h) { var o = {}; h.forEach(function (c, i) { o[String(c).trim()] = i; }); return o; }
function findRow_(s, id) {
  for (var i = 0; i < s.rows.length; i++) if (String(s.rows[i][s.ix['ID']]) === String(id)) return i;
  throw new Error('Task not found: ' + id);
}
/** Members need TeamPIN, the superior needs SuperiorPIN. Locks a name for 10 minutes after 5 wrong PINs. */
function auth_(who, pin) {
  var sup = getSetting_('SuperiorName') || 'Superior';
  if (members_().indexOf(who) < 0 && who !== sup) throw new Error('Unknown user');
  var key = who === sup ? 'SuperiorPIN' : 'TeamPIN', expected = getSetting_(key);
  if (!expected) throw new Error('No ' + key + ' set. Ask the sheet owner to run setup again.');
  var cache = CacheService.getScriptCache(), fk = 'fail_' + who, fails = Number(cache.get(fk) || 0);
  if (fails >= 5) throw new Error('Too many wrong PINs for ' + who + '. Try again in 10 minutes.');
  if (String(pin || '').trim() !== expected) { cache.put(fk, String(fails + 1), 600); throw new Error('Wrong PIN'); }
  if (fails) cache.remove(fk);
}
/** Work links must be plain web links: blocks javascript: and other schemes. */
function safeLink_(u) {
  u = String(u).trim();
  if (!/^https?:\/\//i.test(u)) throw new Error('Work link must start with http:// or https://');
  return u;
}
function members_() { return (getSetting_('Members') || 'Suruthi,Diwakaran,Aswathy').split(',').map(function (s) { return s.trim(); }); }
function canEdit_(who, owner) { return members_().indexOf(who) >= 0 && String(owner).indexOf(who) >= 0; }
function fmt_(v, tz, p) { return v instanceof Date ? Utilities.formatDate(v, tz, p) : (v || ''); }
function withLock_(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function log_(who, id, action, details, link) {
  SpreadsheetApp.getActive().getSheetByName(ACTIVITY).appendRow([new Date(), who, id, action, details, link]);
}
function getSetting_(k) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS); if (!sh) return '';
  var v = sh.getDataRange().getValues(); for (var i = 1; i < v.length; i++) if (v[i][0] === k) return String(v[i][1]).trim();
  return '';
}
function setSetting_(k, val) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === k) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([k, val]);
}
function notify_(action, who, id, task, owner, link) {
  var to = getSetting_('NotifyEmails'); if (!to) return;
  var on = getSetting_('NotifyOn') || 'Completed';
  if (on !== 'All' && action !== 'Completed' && action !== 'Assigned') return;
  var subj = action === 'Completed' ? '[AI Assistant] ' + who + ' completed ' + id + ': ' + task
                                    : '[AI Assistant] ' + id + ' ' + action.toLowerCase() + ': ' + task;
  var body = who + ' ' + action.toLowerCase() + ' task ' + id + '\n\nTask: ' + task + '\nAssigned to: ' + owner +
    (link ? '\nWork: ' + link : '') + (getSetting_('SiteUrl') ? '\n\nOpen the tracker: ' + getSetting_('SiteUrl') : '');
  try { MailApp.sendEmail(to, subj, body); } catch (e) { log_('System', id, 'Email failed', String(e), ''); }
}
