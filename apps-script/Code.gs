/**
 * MC Tutoring homework backend (Google Apps Script web app).
 *
 * What it does:
 *   - checks a tutee's username and password (stored only as salted hashes)
 *   - sends the week's questions WITHOUT answers
 *   - marks submitted answers against the answer key, and records every answer
 *
 * Storage:
 *   - The "MC Homework Results" spreadsheet (RESULTS_SHEET_ID):
 *       "Users"   : username | salt | hash | display name
 *       "Results" : one row per answered part
 *   - homework.json in the "MC Tutoring Homework" Drive folder (HOMEWORK_FOLDER_ID): the homework
 *     and answer key. The newest file called homework.json in that folder is used, so a new
 *     homework batch is published by adding a new homework.json there (no redeploy needed).
 *     HOMEWORK_FILE_ID is the fallback if the folder has none.
 *
 * One-off setup: run setup() once. Passwords are set in the Users tab ("set password").
 */

var SESSION_HOURS = 6;
var RESULTS_SHEET_ID = '1PZN4qoGPF43JWPPA4-8Oqk4BuNEEWwLfDlcSu0tADlE';   // "MC Homework Results"
var HOMEWORK_FILE_ID = '1Tfxh7T1Ex_qjkuvqIWlayODLGvPaFU4Z';              // original homework.json (fallback)
var HOMEWORK_FOLDER_ID = '1dq4ilWQkXtAU0bRuQ2GRYp_75T4jFFvX';            // "MC Tutoring Homework" folder

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (req.action === 'login') out = login_(req);
    else if (req.action === 'submit') out = submit_(req);
    else out = { ok: false, error: 'Unknown action' };
  } catch (err) {
    out = { ok: false, error: 'Server error: ' + err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'mc-homework' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- login ---------- */

function login_(req) {
  var username = String(req.username || '').trim().toLowerCase();
  var user = findUser_(username);
  if (!user || hash_(user.salt, String(req.password || '')) !== user.hash) {
    Utilities.sleep(800);
    return { ok: false, error: 'Username or password is wrong.' };
  }
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, username, SESSION_HOURS * 3600);
  var hw = loadHomework_();
  var weeks = (hw.tutees[username] || []).map(function (w) { return stripAnswers_(w); });
  return {
    ok: true,
    token: token,
    name: user.name || username,
    weeks: weeks,
    done: submittedWeeks_(username)
  };
}

/* ---------- submit and mark ---------- */

function submit_(req) {
  var username = CacheService.getScriptCache().get('tok_' + req.token);
  if (!username) return { ok: false, error: 'Your session has expired. Please log in again.' };

  var hw = loadHomework_();
  var week = (hw.tutees[username] || []).filter(function (w) { return w.id === req.weekId; })[0];
  if (!week) return { ok: false, error: 'Homework not found.' };

  var answers = req.answers || {};
  var sheet = sheet_('Results');
  var now = new Date();
  var attempt = submittedWeeks_(username).filter(function (id) { return id === week.id; }).length + 1;
  var rows = [];
  var feedback = [];
  var total = 0, totalMax = 0, pending = 0;

  week.questions.forEach(function (q) {
    var qScore = 0, qAuto = true;
    var parts = q.parts.map(function (p, i) {
      var key = q.n + '.' + i;
      var given = String(answers[key] == null ? '' : answers[key]).slice(0, 2000);
      var mark = markPart_(p, given);
      if (mark === null) qAuto = false; else qScore += mark;
      rows.push([now, username, week.id, attempt, q.n, p.label || '', q.topic || '', q.calc || '',
                 given, mark === null ? '' : mark, p.marks, mark === null ? 'to mark' : 'auto']);
      return { label: p.label || '', given: given, mark: mark, max: p.marks, answer: p.show != null ? p.show : p.answer, scheme: p.scheme || '' };
    });
    total += qScore;
    totalMax += q.marks;
    if (!qAuto) pending++;
    feedback.push({ n: q.n, score: qScore, max: q.marks, auto: qAuto, parts: parts, solution: q.solution || '' });
  });

  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  return { ok: true, total: total, max: totalMax, pendingQuestions: pending, feedback: feedback };
}

/**
 * Part types:
 *   number  : answer is a number; accepts decimals, fractions (3/4), mixed numbers (1 5/6), £, units, commas
 *   numbers : answer is an object like {"x": 2, "y": 3}; tutee types e.g. "x = 2, y = 3"
 *   set     : answer is a list of numbers in any order, e.g. [4, -3]
 *   text    : answer is a list of accepted strings (case, spaces and × vs * ignored)
 *   written : not auto-marked (explain / show that); saved for Med to mark
 * Optional "tol" (absolute tolerance, default 0.005).
 */
function markPart_(p, given) {
  var tol = p.tol == null ? 0.005 : p.tol;
  if (p.type === 'written') return given.trim() ? null : 0;
  if (!given.trim()) return 0;
  if (p.type === 'number') {
    var v = parseNum_(given);
    return v !== null && Math.abs(v - p.answer) <= tol ? p.marks : 0;
  }
  if (p.type === 'set') {
    var got = numbersIn_(given).sort(function (a, b) { return a - b; });
    var want = p.answer.slice().sort(function (a, b) { return a - b; });
    if (got.length !== want.length) return 0;
    for (var i = 0; i < want.length; i++) if (Math.abs(got[i] - want[i]) > tol) return 0;
    return p.marks;
  }
  if (p.type === 'numbers') {
    var vars = Object.keys(p.answer);
    var ok = vars.every(function (name) {
      var m = given.replace(/\s/g, '').match(new RegExp('(?:^|[^a-z])' + name + '=([^,;a-z]+)', 'i'));
      if (!m) return false;
      var val = parseNum_(m[1]);
      return val !== null && Math.abs(val - p.answer[name]) <= tol;
    });
    return ok ? p.marks : 0;
  }
  if (p.type === 'text') {
    var norm = function (s) {
      return String(s).toLowerCase().replace(/\s+/g, '').replace(/[×*]/g, '').replace(/[−–]/g, '-')
        .replace(/²/g, '^2').replace(/³/g, '^3').replace(/≤/g, '<=').replace(/≥/g, '>=');
    };
    return p.answer.some(function (a) { return norm(a) === norm(given); }) ? p.marks : 0;
  }
  return null;
}

function parseNum_(s) {
  s = String(s).replace(/−/g, '-').replace(/[£$€,]/g, '').replace(/[a-z%°²³]+\s*$/i, '').trim();
  var mixed = s.match(/^(-?\d+)\s+(\d+)\s*\/\s*(\d+)$/);
  if (mixed) { var w = +mixed[1]; var f = +mixed[2] / +mixed[3]; return w < 0 ? w - f : w + f; }
  var frac = s.match(/^(-?\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)$/);
  if (frac) return +frac[1] / +frac[2];
  if (/^-?\d*\.?\d+(e-?\d+)?$/i.test(s)) return parseFloat(s);
  return null;
}

function numbersIn_(s) {
  return (String(s).replace(/−/g, '-').match(/-?\d+(?:\.\d+)?(?:\s*\/\s*\d+)?/g) || [])
    .map(parseNum_).filter(function (v) { return v !== null; });
}

/* ---------- helpers ---------- */

function stripAnswers_(w) {
  return {
    id: w.id, title: w.title, due: w.due || '', minutes: w.minutes || 20,
    questions: w.questions.map(function (q) {
      return {
        n: q.n, text: q.text, marks: q.marks, calc: q.calc || '', jotboard: q.jotboard || '',
        image: q.image || '',
        parts: q.parts.map(function (p) { return { label: p.label || '', type: p.type, marks: p.marks, hint: p.hint || '' }; })
      };
    })
  };
}

function loadHomework_() {
  var newest = null;
  var files = DriveApp.getFolderById(HOMEWORK_FOLDER_ID).getFilesByName('homework.json');
  while (files.hasNext()) {
    var f = files.next();
    if (!f.isTrashed() && (!newest || f.getDateCreated() > newest.getDateCreated())) newest = f;
  }
  var file = newest || DriveApp.getFileById(HOMEWORK_FILE_ID);
  return JSON.parse(file.getBlob().getDataAsString());
}

/**
 * Users tab columns: username | salt | hash | display name | set password
 * To add a tutee or change a password, type it in "set password". The next
 * login replaces it with a salted hash and clears the cell.
 */
function findUser_(username) {
  var users = sheet_('Users');
  var data = users.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() !== username) continue;
    var newPw = String(data[i][4] || '');
    if (newPw) {
      var salt = Utilities.getUuid();
      var h = hash_(salt, newPw);
      users.getRange(i + 1, 2, 1, 2).setValues([[salt, h]]);
      users.getRange(i + 1, 5).setValue('');
      return { salt: salt, hash: h, name: data[i][3] };
    }
    return { salt: data[i][1], hash: data[i][2], name: data[i][3] };
  }
  return null;
}

function submittedWeeks_(username) {
  var data = sheet_('Results').getDataRange().getValues();
  var seen = {}, out = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] !== username) continue;
    var k = data[i][2] + '#' + data[i][3];
    if (!seen[k]) { seen[k] = true; out.push(data[i][2]); }
  }
  return out;
}

function hash_(salt, password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function sheet_(name) {
  return SpreadsheetApp.openById(RESULTS_SHEET_ID).getSheetByName(name);
}

/* ---------- run once from the editor ---------- */

/**
 * Creates the Users and Results tabs with headers, and a row per tutee.
 * More tutees: add a row in the Users tab (username, display name, set password)
 * and add their homework under "tutees" in homework.json with the same username.
 */
function setup() {
  var ss = SpreadsheetApp.openById(RESULTS_SHEET_ID);
  if (!ss.getSheetByName('Users')) {
    var u = ss.insertSheet('Users');
    u.appendRow(['username', 'salt', 'hash', 'display name', 'set password']);
    u.appendRow(['lc', '', '', 'L.C.', '']);
    u.appendRow(['fc', '', '', 'F.C.', '']);
  }
  if (!ss.getSheetByName('Results')) ss.insertSheet('Results').appendRow(
    ['submitted', 'username', 'week', 'attempt', 'question', 'part', 'topic', 'calc', 'answer given', 'mark', 'max', 'marked by']);
  loadHomework_();  // checks the homework file can be read
}
