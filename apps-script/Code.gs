/* =====================================================================
   GRAPHIC DESIGN STUDIO HUB · CLASS RECORD SCRIPT · version 2
   Ms. Maria · works the same way as the CNA StudySphere class record

   Paste this whole file into a NEW Google Sheet (not the CNA one):
   Extensions > Apps Script > delete what is there > paste > Save.
   Then follow SETUP-GUIDE.md.

   You never need to change anything in this file. Students, PINs,
   batches, grades and your teacher key all live in the tabs of the Sheet.
   ===================================================================== */

var TABS = {
  students: ['Students', ['Student ID', 'Name', 'PIN', 'Batch', 'Active', 'Email', 'Contact number', 'Registered', 'Last login', 'Last active',
    'Course %', 'Sessions done', 'Assignments submitted', 'Best Quick Check %', 'Best Final %', 'Session', 'Schedule']],
  batches: ['Batches', ['Batch', 'Schedule', 'Notes']],
  work: ['Submissions', ['Submission ID', 'Received', 'Student ID', 'Name', 'Batch', 'Assignment', 'Assignment title', 'Project title', 'Description', 'Link', 'Status', 'Grade', 'Feedback', 'Graded on']],
  quiz: ['Quiz results', ['Received', 'Student ID', 'Name', 'Batch', 'Quiz', 'Score', 'Percentage', 'Time ran out', 'Answers', 'Attempt ID']],
  messages: ['Messages', ['Message ID', 'Date', 'Title', 'Message', 'Show', 'Batch (empty = everyone)']],
  deadlines: ['Deadlines', ['Assignment', 'Deadline (YYYY-MM-DD)']],
  progress: ['Progress', ['Student ID', 'Updated', 'Data']],
  settings: ['Settings', ['Setting', 'Value', 'What it means']]
};
var TOKEN_DAYS = 60, MAX_FAILS = 8;

/* ---------- Menu and first set-up (safe to run again) ---------- */
function onOpen() { SpreadsheetApp.getUi().createMenu('Design Class').addItem('Set up or repair the tabs', 'setup').addToUi(); }
function setup() {
  for (var k in TABS) tab(k);
  upgrade();
  if (tab('batches').getLastRow() < 2) add('batches', ['Batch 1', '', 'Type the class days and time in the Schedule column.']);
  if (tab('settings').getLastRow() < 2) {
    add('settings', ['Teacher key', 'change-me-' + rand4(), 'Type your own secret word here. You use it to open the Teacher Portal.']);
    add('settings', ['Approve automatically', 'No', 'No = you approve each new student. Yes = anyone who registers can open the lessons at once.']);
  }
  return 'ok';
}
function rand4() { return Math.floor(1000 + Math.random() * 9000); }
function book() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab(k) {
  var name = TABS[k][0], head = TABS[k][1], sh = book().getSheetByName(name);
  if (!sh) {
    sh = book().insertSheet(name);
    // Text format keeps PINs such as 0123 and phone numbers exactly as typed
    sh.getRange(1, 1, 2000, head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#17143B').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* Brings a Sheet made with version 1 up to date: class codes are replaced by the batch schedule,
   and the Students tab gets its Session and Schedule columns. Student rows are not changed. */
function upgrade() {
  var b = tab('batches'), s = tab('students'), n = TABS.students[1].length;
  if (/^Class code/.test(String(b.getRange(1, 2, 1, 1).getValues()[0][0]))) {
    var last = b.getLastRow(), blank = [['Schedule']]; for (var i = 2; i <= last; i++) blank.push(['']);
    b.getRange(1, 2, blank.length, 1).setNumberFormat('@').setValues(blank);
  }
  if (!String(s.getRange(1, n, 1, 1).getValues()[0][0])) s.getRange(1, n - 1, 1, 2).setNumberFormat('@').setValues([TABS.students[1].slice(n - 2)]).setFontWeight('bold').setBackground('#17143B').setFontColor('#FFFFFF');
}

/* ---------- Small helpers ---------- */
function norm(s) { return String(s == null ? '' : s).trim().toLowerCase(); }
function safe(v, max) { // cleans text and never lets it run as a spreadsheet formula
  var t = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f]+/g, ' ').trim().slice(0, max || 200);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
function plain(v) { return String(v == null ? '' : v).trim().replace(/^'(?=[=+\-@])/, ''); }
function stamp(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }
function now() { return new Date().toISOString(); }
function rows(k) { // every row as an array, with its row number in .row
  var sh = tab(k), n = sh.getLastRow() - 1; if (n < 1) return [];
  return sh.getRange(2, 1, n, TABS[k][1].length).getValues().map(function (r, i) { r.row = i + 2; return r; }).filter(function (r) { return String(r[0]).trim(); });
}
function add(k, values) { var sh = tab(k); sh.getRange(sh.getLastRow() + 1, 1, 1, values.length).setNumberFormat('@').setValues([values]); }
function set(k, row, col, values) { tab(k).getRange(row, col, 1, values.length).setNumberFormat('@').setValues([values]); }
function locked(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
function setting(name) { var r = rows('settings').filter(function (x) { return norm(x[0]) === norm(name); })[0]; return r ? String(r[1]).trim() : ''; }
function no(error, message) { return { ok: false, error: error, message: message }; }

/* ---------- Web address ---------- */
function doGet() { return ContentService.createTextOutput('The Graphic Design class record is running.'); }
function doPost(e) {
  var res;
  try { res = handle(JSON.parse((e && e.postData && e.postData.contents) || '{}')); }
  catch (err) { res = no('server', 'The class record had a problem. Please try again in a minute.'); }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}
function handle(q) {
  if (q.action === 'ping') return { ok: true };
  if (!book().getSheetByName('Settings') || !book().getSheetByName('Batches')) setup(); else upgrade();
  switch (String(q.action || '')) {
    case 'public': return { ok: true, version: 2 };
    case 'register': return register(q);
    case 'login': return login(q);
    case 'teacher': return teacher(q);
    case 'sync': case 'submit': case 'quiz':
      var s = checkToken(q.token); if (!s) return no('auth', 'Please log in again.');
      return q.action === 'sync' ? sync(s, q) : q.action === 'submit' ? submit(s, q) : saveQuiz(s, q);
  }
  return no('unknown', 'Unknown request.');
}

/* ---------- Students ---------- */
function student(r) {
  var a = norm(r[4]);
  return { row: r.row, id: String(r[0]).trim(), name: plain(r[1]), pin: String(r[2]).trim(), batch: plain(r[3]), pending: a === 'pending', active: a !== 'no' && a !== 'pending', email: plain(r[5]), phone: plain(r[6]), session: plain(r[15]), schedule: plain(r[16]) };
}
function find(id) { var r = rows('students').filter(function (x) { return norm(x[0]) === norm(id) || (norm(id).indexOf('@') > 0 && norm(plain(x[5])) === norm(id)); })[0];   // Student ID or email
  return r ? student(r) : null; }
function goodEmail(v) { return /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]{2,}$/.test(v); }
function nextId() {
  var max = 0; rows('students').forEach(function (r) { var m = String(r[0]).trim().match(/^GD-(\d+)$/i); if (m) max = Math.max(max, +m[1]); });
  return 'GD-' + ('00' + (max + 1)).slice(-Math.max(3, String(max + 1).length));
}
function newPin() { return String(1000 + parseInt(Utilities.getUuid().slice(0, 7), 16) % 9000); }
function cleanPhone(v) { // +974 is added when someone types only an 8-digit Qatar number
  var d = String(v || '').replace(/\D/g, '').replace(/^00/, ''); if (d.length === 8) d = '974' + d;
  return d.length >= 10 && d.length <= 15 ? '+' + d : '';
}
/* Students give their name, WhatsApp number and email. The teacher assigns everything else. */
function register(q) {
  var name = String(q.name || '').replace(/\s+/g, ' ').trim(), email = norm(q.email), phone = cleanPhone(q.phone);
  if (name.length < 3 || name.length > 80 || /[<>{}=@]/.test(name)) return no('name', 'Type your full name.');
  if (!phone) return no('phone', 'Type your WhatsApp number with the country code, for example +974 5555 1234.');
  if (!goodEmail(email) || email.length > 120) return no('email', 'Check your email address.');
  var cache = CacheService.getScriptCache(), many = +(cache.get('regcount') || 0);
  if (many >= 60) return no('locked', 'Many people are registering right now. Please try again in an hour.');
  return locked(function () {
    if (rows('students').some(function (r) { return norm(plain(r[5])) === email; })) return no('exists', 'This email is already registered. Ask Ms. Maria to send your Student ID and PIN.');
    var auto = norm(setting('Approve automatically')) === 'yes', id = nextId(), pin = newPin();
    add('students', [id, safe(name, 80), pin, '', auto ? 'Yes' : 'Pending', safe(email, 120), safe(phone, 24), now()]);
    cache.put('regcount', String(many + 1), 3600);
    return { ok: true, id: id, pin: pin, name: name, pending: !auto };
  });
}
function login(q) {
  var id = String(q.id || '').trim(), cache = CacheService.getScriptCache(), key = 'fail:' + norm(id).slice(0, 60), fails = +(cache.get(key) || 0);
  if (!id || !q.pin) return no('missing', 'Type your Student ID or email, and your PIN.');
  if (fails >= MAX_FAILS) return no('locked', 'Too many wrong tries. Wait 15 minutes, or ask Ms. Maria to check your PIN.');
  var s = find(id);
  if (!s || s.pin !== String(q.pin).trim()) { cache.put(key, String(fails + 1), 900); return no('wrong', 'That Student ID or PIN is not correct.'); }
  if (s.pending) return no('pending', 'Ms. Maria has not approved your registration yet. Please try again later.');
  if (!s.active) return no('inactive', 'Your account is not active. Please speak to Ms. Maria.');
  cache.remove(key); set('students', s.row, 9, [now()]);
  var out = classInfo(s); out.token = makeToken(s.id); out.data = readProgress(s.id); return out;
}

/* ---------- Login tokens (signed, so they cannot be made up) ---------- */
function secret() { var p = PropertiesService.getScriptProperties(), s = p.getProperty('tokenSecret'); if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('tokenSecret', s); } return s; }
function sign(t) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t, secret())).replace(/=+$/, ''); }
function makeToken(id) { var body = encodeURIComponent(id).replace(/\./g, '%2E') + '.' + (Date.now() + TOKEN_DAYS * 86400000); return body + '.' + sign(body); }
function checkToken(t) {
  var p = String(t || '').split('.'); if (p.length !== 3 || +p[1] < Date.now() || sign(p[0] + '.' + p[1]) !== p[2]) return null;
  var s = find(decodeURIComponent(p[0])); return s && s.active ? s : null;
}

/* ---------- What a logged-in student sees ---------- */
function deadlines() { var o = {}; rows('deadlines').forEach(function (r) { if (String(r[1]).trim()) o[String(r[0]).trim()] = r[1] instanceof Date ? Utilities.formatDate(r[1], book().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : plain(r[1]); }); return o; }
function messages(all, batch) {
  return rows('messages').map(function (r) { return { id: String(r[0]), date: stamp(r[1]), title: plain(r[2]), text: plain(r[3]), show: norm(r[4]) !== 'no', batch: plain(r[5]) }; })
    .filter(function (m) { return all || (m.show && (!m.batch || norm(m.batch) === norm(batch))); }).reverse();
}
function scheduleOf(batch) { var b = rows('batches').filter(function (x) { return batch && norm(plain(x[0])) === norm(batch); })[0]; return b ? plain(b[1]) : ''; }
function classInfo(s) {
  var g = {};
  rows('work').forEach(function (r) { if (norm(r[2]) === norm(s.id)) g[String(r[5])] = { status: String(r[10]), grade: String(r[11]), feedback: plain(r[12]), title: plain(r[7]), date: stamp(r[1]) }; });
  return { ok: true, id: s.id, name: s.name, email: s.email, batch: s.batch, session: s.session, schedule: s.schedule || scheduleOf(s.batch), messages: messages(false, s.batch), deadlines: deadlines(), grades: g };
}
function progressRow(id) { return rows('progress').filter(function (r) { return norm(r[0]) === norm(id); })[0]; }
function readProgress(id) { var r = progressRow(id); try { return r ? JSON.parse(r[2]) : null; } catch (e) { return null; } }
function num(v) { v = Math.round(Number(v)); return isFinite(v) ? String(Math.max(0, Math.min(100, v))) : ''; }
function sync(s, q) {
  if (q.data && typeof q.data === 'object') {
    var json = JSON.stringify(q.data), m = q.summary || {}; if (json.length > 45000) return no('big', 'Your saved progress is too large.');
    locked(function () {
      var r = progressRow(s.id);
      if (r) set('progress', r.row, 1, [s.id, now(), json]); else add('progress', [s.id, now(), json]);
      set('students', s.row, 10, [now(), num(m.course), num(m.sessions), num(m.tasks), m.quick == null ? '' : num(m.quick), m.final == null ? '' : num(m.final)]);
    });
  }
  var out = classInfo(s); if (!q.data) out.data = readProgress(s.id); return out;
}
function submit(s, q) {
  var n = parseInt(q.n, 10), link = String(q.link || '').trim();
  if (!(n >= 1 && n <= 40)) return no('task', 'Choose an assignment.');
  if (!/^https?:\/\/\S+$/i.test(link) || link.length > 500) return no('link', 'Paste the full link to your project.');
  if (!String(q.title || '').trim()) return no('title', 'Give your project a title.');
  var wid = /^W\w{6,30}$/.test(q.id) ? q.id : 'W' + Date.now() + rand4();
  locked(function () {
    if (rows('work').some(function (r) { return String(r[0]) === wid; })) return;   // the same submission sent twice
    add('work', [wid, now(), s.id, safe(s.name, 80), safe(s.batch, 60), String(n), safe(q.task, 120), safe(q.title, 120), safe(q.text, 1500), link, 'New', '', '', '']);
  });
  return classInfo(s);
}
function saveQuiz(s, q) {
  var aid = safe(q.attempt, 40);
  locked(function () {
    if (aid && rows('quiz').some(function (r) { return r[9] === aid && norm(r[1]) === norm(s.id); })) return; // the same attempt sent twice
    add('quiz', [now(), s.id, safe(s.name, 80), safe(s.batch, 60), safe(q.quiz, 80), safe(q.score, 20), num(q.pct), q.timeUp ? 'Yes' : 'No', safe(q.answers, 6000), aid]);
  });
  return { ok: true };
}

/* ---------- Teacher portal (every request needs the teacher key) ---------- */
function teacher(q) {
  var key = setting('Teacher key'), cache = CacheService.getScriptCache(), fails = +(cache.get('fail:teacher') || 0);
  if (key.length < 6 || /^change-me-/.test(key)) return no('nokey', 'First type your own teacher key (6 letters or more) in the Settings tab of your Google Sheet.');
  if (fails >= MAX_FAILS) return no('locked', 'Too many wrong tries. Wait 15 minutes.');
  if (String(q.key || '').trim() !== key) { cache.put('fail:teacher', String(fails + 1), 900); return no('auth', 'That teacher key does not match the one in your Google Sheet.'); }
  if (fails) cache.remove('fail:teacher');
  if (q.what) { var err = locked(function () { return change(q); }); if (err) return no('invalid', err); }
  return {
    ok: true, version: 2, messages: messages(true), deadlines: deadlines(),
    batches: rows('batches').map(function (r) { return { name: plain(r[0]), schedule: plain(r[1]) }; }),
    students: rows('students').map(function (r) { var s = student(r); return { id: s.id, name: s.name, batch: s.batch, status: s.pending ? 'Pending' : s.active ? 'Active' : 'Off', email: s.email, phone: s.phone, pin: s.pin, session: s.session, schedule: s.schedule, joined: stamp(r[7]), last: stamp(r[9] || r[8]), course: +r[10] || 0, sessions: +r[11] || 0 }; }),   // PINs reach only the teacher, for the WhatsApp message
    work: rows('work').map(function (r) { return { id: String(r[0]), date: stamp(r[1]), sid: String(r[2]), name: plain(r[3]), batch: plain(r[4]), n: +r[5], title: plain(r[7]), text: plain(r[8]), link: String(r[9]), status: String(r[10]), grade: String(r[11]), feedback: plain(r[12]) }; }).reverse(),
    quiz: rows('quiz').map(function (r) { return { date: stamp(r[0]), sid: String(r[1]), name: plain(r[2]), batch: plain(r[3]), quiz: plain(r[4]), score: plain(r[5]), pct: +r[6] || 0, timeUp: r[7] === 'Yes', answers: plain(r[8]) }; }).reverse()
  };
}
function change(q) {
  var s, r;
  switch (q.what) {
    case 'approve':
      s = find(q.id); if (!s || !s.pending) return 'That student is not waiting for approval. Press Refresh.';
      if (!String(q.batch || '').trim()) return 'Choose a batch first.';
      set('students', s.row, 4, [safe(q.batch, 60), 'Yes']); set('students', s.row, 16, [safe(q.session, 60), safe(q.schedule, 120)]); return '';
    case 'decline': s = find(q.id); if (!s || !s.pending) return 'That student is not waiting for approval.'; tab('students').deleteRow(s.row); return '';
    case 'student':
      s = find(q.id); if (!s) return 'That student was not found. Press Refresh.';
      if (String(q.name || '').trim().length < 3) return 'Type the student\'s name.';
      if (!goodEmail(norm(q.email))) return 'Check the email address.';
      if (q.pin && !/^\d{4}$/.test(q.pin)) return 'A PIN has exactly 4 numbers.';
      set('students', s.row, 2, [safe(q.name, 80)]); if (q.pin) set('students', s.row, 3, [String(q.pin)]);
      set('students', s.row, 4, [safe(q.batch, 60), q.status === 'Off' ? 'No' : q.status === 'Pending' ? 'Pending' : 'Yes', safe(norm(q.email), 120), safe(cleanPhone(q.phone) || q.phone, 24)]);
      set('students', s.row, 16, [safe(q.session, 60), safe(q.schedule, 120)]); return '';
    case 'grade':
      r = rows('work').filter(function (x) { return String(x[0]) === String(q.id); })[0]; if (!r) return 'That submission was not found. Press Refresh.';
      var g = String(q.grade == null ? '' : q.grade).trim(); if (g && !(+g >= 0 && +g <= 100)) return 'A grade is a number from 0 to 100.';
      set('work', r.row, 11, [q.status === 'Revise' ? 'Revise' : 'Graded', g, safe(q.feedback, 1500), now()]); return '';
    case 'post': if (!String(q.title || '').trim() || !String(q.text || '').trim()) return 'Type a title and a message.'; add('messages', ['M' + Date.now(), now(), safe(q.title, 120), safe(q.text, 1500), 'Yes', safe(q.batch, 60)]); return '';
    case 'showMessage': case 'deleteMessage':
      r = rows('messages').filter(function (x) { return String(x[0]) === String(q.id); })[0]; if (!r) return 'That message was not found.';
      if (q.what === 'deleteMessage') tab('messages').deleteRow(r.row); else set('messages', r.row, 5, [q.show ? 'Yes' : 'No']); return '';
    case 'deadlines':
      for (var n in q.dates) {
        var d = String(q.dates[n] || '').trim(); if (!/^\d{1,2}$/.test(n) || (d && !/^\d{4}-\d{2}-\d{2}$/.test(d))) return 'Check the dates.';
        r = rows('deadlines').filter(function (x) { return String(x[0]).trim() === n; })[0]; if (r) set('deadlines', r.row, 2, [d]); else if (d) add('deadlines', [n, d]);
      } return '';
    case 'batch':
      var name = String(q.name || '').trim(); if (!name) return 'Type a batch name.';
      r = rows('batches').filter(function (x) { return norm(plain(x[0])) === norm(name); })[0]; if (r) set('batches', r.row, 2, [safe(q.schedule, 120)]); else add('batches', [safe(name, 60), safe(q.schedule, 120), '']); return '';
  }
  return 'Unknown request.';
}
