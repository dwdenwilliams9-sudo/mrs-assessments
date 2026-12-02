/**
 * MRS Electronic Assessments – server (Google Apps Script, bound to the Google Sheet)
 * Mines Rescue Services (Pty) Ltd · https://github.com/dwdenwilliams9-sudo/mrs-assessments
 *
 * The app itself is hosted on GitHub Pages and talks to this script through doPost (JSON).
 * Tabs created by setup(): Settings, Courses, Sessions, Delegates.
 * Answer keys live ONLY in the Courses tab of the Google Sheet (loaded from the private course pack).
 * They are never stored in this code or in the GitHub repository, and delegates never receive them.
 */

const APP_TITLE = 'MRS Electronic Assessments';
const SH = { SET: 'Settings', CRS: 'Courses', SES: 'Sessions', DEL: 'Delegates' };
const HEAD = {
  Settings: ['Key', 'Value'],
  Courses: ['Course ID', 'Title', 'Badge', 'Time (min)', 'Pass %', 'Marks', 'Built in', 'Course JSON'],
  Sessions: ['Session ID', 'Course ID', 'Course', 'Session name', 'Date', 'Venue', 'Assessor', 'Created', 'Closed'],
  Delegates: ['Login', 'PIN', 'Session ID', 'Name', 'Surname', 'Mine', 'Team', 'Cellphone', 'Email', 'POPIA consent at',
    'Started at', 'Submitted at', 'Auto submitted', 'Section scores', 'Total', 'Out of', 'Percent', 'Result', 'Marked at',
    'Assessor feedback', 'Candidate comments', 'Answers (JSON)', 'Updated']
};
/** Optional: the Google Sheet's ID (from its URL). Needed only when this script is NOT opened from the Sheet's Extensions menu. */
const SHEET_ID_DEFAULT = '';
const GRACE_MS = 2 * 60 * 1000; // late saves accepted for 2 minutes after time runs out

const EXAMPLE_COURSE = {
  id: 'example-course', title: 'Example Course', assessment: 'Written Assessment', badge: 'MRS', timeMins: 30, passPct: 75, reference: 'Manual',
  sections: [
    { id: 'A', title: 'Section A – Monkey Puzzle', type: 'match', instructions: 'Choose the correct statements from the answer bank.',
      items: [
        { n: '1', q: 'A one-answer question worth 2 marks', slots: 1, marks: 2, key: ['a1'] },
        { n: '2', q: 'Name TWO of the correct items (any two of three)', slots: 2, marks: 2, key: ['a2', 'a3', 'a4'] },
        { n: '3', q: 'A true/false statement may sit inside a puzzle section', marks: 1, key: true }
      ],
      bank: [{ id: 'a1', t: 'Correct answer to question 1' }, { id: 'a2', t: 'Correct item' }, { id: 'a3', t: 'Another correct item' },
        { id: 'a4', t: 'A third correct item' }, { id: 'ax1', t: 'A plausible but wrong statement (distractor)' }] },
    { id: 'B', title: 'Section B – True or False', type: 'tf', instructions: 'Decide whether each statement is TRUE or FALSE.',
      items: [{ n: '4', q: 'A true statement', marks: 1, key: true }, { n: '5', q: 'A false statement', marks: 1, key: false }] }
  ]
};

/* ===================== web app ===================== */
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return json({ ok: true, app: APP_TITLE, ready: !!prop('SHEET_ID') }); }
/** The GitHub-hosted app posts {fn, args} as text/plain JSON (no CORS pre-flight). */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const API = { dLogin, dRegister, dStart, dSave, dSubmit, aStatus, aSetPassword, aLogin, aChangePassword, aInfo, aSessions, aCreateSession, aSession, aMark, aCloseTest, aReset, aAddLogins, aToggleClose, aDeleteSession, aResult, aSaveFeedback, aCourses, aSetPass, aAddCourse, aRemoveCourse, aTemplate };
    const fn = Object.prototype.hasOwnProperty.call(API, req.fn) ? API[req.fn] : null;
    if (!fn) throw new Error('Unknown request.');
    return json({ ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) });
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err).replace(/^(Exception|Error):\s*/, '') });
  }
}

/* ===================== set-up & menu ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('MRS Assessments')
    .addItem('Set up / repair the tabs', 'setup')
    .addItem('Reset the assessor password', 'menuResetPassword')
    .addToUi();
}

/** Run once from the Apps Script editor (Run ▶ setup). Safe to run again. */
function setup() {
  const book = SHEET_ID_DEFAULT ? SpreadsheetApp.openById(SHEET_ID_DEFAULT) : SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', book.getId());
  Object.keys(HEAD).forEach(function (name) {
    let s = book.getSheetByName(name);
    if (!s) s = book.insertSheet(name);
    const h = HEAD[name];
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff');
    s.setFrozenRows(1);
  });
  sh(SH.DEL).getRange('A:B').setNumberFormat('@');
  sh(SH.SES).getRange('A:A').setNumberFormat('@');
  const def = book.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(def);
  if (!PropertiesService.getScriptProperties().getProperty('PW_SALT'))
    PropertiesService.getScriptProperties().setProperty('PW_SALT', Utilities.getUuid());
  return 'Set-up complete';
}

function menuResetPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Reset the assessor password', 'Type the new password (at least 6 characters):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText();
  if (pw.length < 6) { ui.alert('Use at least 6 characters.'); return; }
  setProp('PW_HASH', hashPw(pw));
  ui.alert('The assessor password has been changed.');
}

/* ===================== sheet helpers ===================== */
function book() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return SpreadsheetApp.openById(id || SHEET_ID_DEFAULT);
}
function sh(name) {
  const s = book().getSheetByName(name);
  if (!s) throw new Error('The "' + name + '" tab is missing. Open the Google Sheet and choose MRS Assessments › Set up / repair the tabs.');
  return s;
}
function toObj(name, v, row) { const o = { _row: row }; HEAD[name].forEach(function (k, j) { o[k] = v[j]; }); return o; }
function rows(name) {
  const s = sh(name), n = HEAD[name].length, last = s.getLastRow();
  if (last < 2) return [];
  return s.getRange(2, 1, last - 1, n).getValues().map(function (v, i) { return toObj(name, v, i + 2); });
}
function findRow(name, key) {
  const s = sh(name), last = s.getLastRow();
  if (last < 2) return null;
  const col = s.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) {
    if (String(col[i][0]).trim().toUpperCase() === String(key).trim().toUpperCase()) {
      const r = i + 2;
      return toObj(name, s.getRange(r, 1, 1, HEAD[name].length).getValues()[0], r);
    }
  }
  return null;
}
/** write consecutive fields starting at `first` */
function writeFields(name, row, first, values) {
  sh(name).getRange(row, HEAD[name].indexOf(first) + 1, 1, values.length).setValues([values]);
}
function ms(v) { if (!v) return 0; if (v instanceof Date) return v.getTime(); const n = Number(v); return isNaN(n) ? (Date.parse(v) || 0) : n; }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function clean(s, max) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 120); }

/* ===================== courses ===================== */
function isTf(sec, it) { return sec.type === 'tf' || typeof it.key === 'boolean'; }
function itemMax(sec, it) { return Number(it.marks) || (isTf(sec, it) ? 1 : (it.slots || 1)); }
function round1(x) { return Math.round(x * 10) / 10; }
function secMax(sec) { return sec.items.reduce(function (a, it) { return a + itemMax(sec, it); }, 0); }
function courseMax(c) { return c.sections.reduce(function (a, s) { return a + secMax(s); }, 0); }
function courseLabel(c) { return c.title + (c.assessment ? ' – ' + c.assessment : ''); }
function getCourse(cid) {
  const r = findRow(SH.CRS, cid);
  if (!r) throw new Error('Course "' + cid + '" was not found in the Courses tab.');
  const c = JSON.parse(r['Course JSON']);
  c.passPct = Number(r['Pass %']) || c.passPct || 75;
  c.timeMins = Number(r['Time (min)']) || c.timeMins || 60;
  c.badge = String(r['Badge'] || c.badge || 'MRS').toUpperCase() === 'SFR' ? 'SFR' : 'MRS';
  c.builtIn = r['Built in'] === 'Yes';
  return c;
}
function validCourse(c) {
  if (!c || !c.id || !c.title || !Array.isArray(c.sections) || !c.sections.length) return 'The course needs an id, a title and sections.';
  if (!/^[A-Za-z0-9_-]{3,60}$/.test(c.id)) return 'The course id may only use letters, numbers, - and _.';
  for (let s of c.sections) {
    if (['match', 'tf'].indexOf(s.type) < 0) return 'Section ' + s.id + ': type must be "match" or "tf".';
    if (!/^[A-Z]$/.test(String(s.id))) return 'Section ids must be single capital letters (A, B, C…).';
    if (!Array.isArray(s.items) || !s.items.length) return 'Section ' + s.id + ' has no questions.';
    const ids = (s.bank || []).map(function (b) { return b.id; });
    if (ids.length > 89) return 'Section ' + s.id + ': the answer bank is limited to 89 statements.';
    for (let it of s.items) {
      if (typeof it.key === 'boolean') continue;
      if (s.type === 'tf') return 'Section ' + s.id + ', question ' + it.n + ': key must be true or false.';
      if (!Array.isArray(it.key) || !it.key.length) return 'Section ' + s.id + ', question ' + it.n + ': key is missing.';
      for (let k of it.key) if (ids.indexOf(k) < 0) return 'Section ' + s.id + ', question ' + it.n + ': key "' + k + '" is not in the bank.';
      if (it.key.length < (it.slots || 1)) return 'Section ' + s.id + ', question ' + it.n + ': fewer keys than answer blocks.';
    }
  }
  return '';
}

/* per-delegate answer codes: every delegate sees different codes */
function fnv(s) { let h = 2166136261; s = 'mrs|' + s; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return h >>> 0; }
function rng(seed) {
  let a = fnv(seed) || 1;
  return function () { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; };
}
function shuffle(arr, r) { const a = arr.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(r() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
function codeMap(login, c, sec) {
  const r = rng(login + '#' + c.id + '#' + sec.id);
  const nums = shuffle(Array.from({ length: 90 }, function (_, i) { return i + 10; }), r);
  const byId = {}, byCode = {};
  shuffle(sec.bank, r).forEach(function (b, i) { const code = sec.id + nums[i]; byId[b.id] = code; byCode[code] = b.id; });
  return { byId: byId, byCode: byCode };
}
function publicCourse(c, login) {
  return {
    id: c.id, title: c.title, assessment: c.assessment || 'Written assessment', badge: c.badge, timeMins: c.timeMins,
    reference: c.reference || '', max: courseMax(c),
    sections: c.sections.map(function (s) {
      const o = { id: s.id, title: s.title, type: s.type, instructions: s.instructions || '', max: secMax(s),
        items: s.items.map(function (it) { const tf = isTf(s, it); return { n: String(it.n), q: it.q, tf: tf, slots: tf ? 1 : (it.slots || 1), marks: itemMax(s, it), group: it.group || '' }; }) };
      if (s.bank && s.bank.length) {
        const m = codeMap(login, c, s);
        o.bank = s.bank.map(function (b) { return { c: m.byId[b.id], t: b.t }; })
          .sort(function (a, b) { return Number(a.c.slice(1)) - Number(b.c.slice(1)); });
      }
      return o;
    })
  };
}
function cleanAnswers(c, login, a) {
  const out = {};
  if (!a || typeof a !== 'object') return out;
  c.sections.forEach(function (s) {
    const src = a[s.id]; if (!src || typeof src !== 'object') return;
    const m = s.bank && s.bank.length ? codeMap(login, c, s) : null; const dst = {};
    s.items.forEach(function (it, i) {
      const v = src[i];
      if (isTf(s, it)) { if (v === true || v === false) dst[i] = v; }
      else if (Array.isArray(v)) dst[i] = v.slice(0, it.slots || 1).map(function (x) { return m.byCode[x] ? x : null; });
    });
    out[s.id] = dst;
  });
  return out;
}
function markAnswers(c, login, answers) {
  const res = { secs: [], total: 0, max: 0, items: [] };
  c.sections.forEach(function (s) {
    const A = answers[s.id] || {}, m = s.bank && s.bank.length ? codeMap(login, c, s) : null; let sc = 0; const its = [];
    s.items.forEach(function (it, i) {
      const mx = itemMax(s, it); let got = 0;
      if (isTf(s, it)) got = A[i] === it.key ? mx : 0;
      else {
        const slots = it.slots || 1, ids = [];
        (A[i] || []).forEach(function (code) { const id = code && m.byCode[code]; if (id && ids.indexOf(id) < 0) ids.push(id); });
        got = round1(Math.min(slots, ids.filter(function (id) { return it.key.indexOf(id) >= 0; }).length) * mx / slots);
      }
      sc += got; its.push({ got: got, mx: mx });
    });
    const mxs = secMax(s);
    sc = round1(sc); res.secs.push({ id: s.id, score: sc, max: mxs }); res.items.push(its); res.total = round1(res.total + sc); res.max += mxs;
  });
  res.pct = res.max ? Math.round(res.total / res.max * 1000) / 10 : 0;
  res.pass = c.passPct; res.competent = res.pct >= c.passPct;
  return res;
}

/* ===================== delegate API ===================== */
function dAuth(login, pin) {
  const d = findRow(SH.DEL, clean(login, 20));
  if (!d || String(d['PIN']).trim() !== clean(pin, 10)) throw new Error('The login or PIN is not correct. Check your slip or ask your assessor.');
  const s = findRow(SH.SES, String(d['Session ID']));
  if (!s) throw new Error('This test session no longer exists. Speak to your assessor.');
  return { d: d, s: s, c: getCourse(String(s['Course ID'])), login: String(d['Login']).toUpperCase() };
}
function deadlineOf(x) { const st = ms(x.d['Started at']); return st ? st + x.c.timeMins * 60000 : 0; }
function storedAnswers(d) { try { return JSON.parse(d['Answers (JSON)'] || '{}'); } catch (e) { return {}; } }
function dState(x) {
  const d = x.d;
  return {
    login: x.login, now: Date.now(),
    session: { name: String(x.s['Session name']), date: dateText(x.s['Date']) },
    profile: d['Name'] ? { name: d['Name'], surname: d['Surname'], mine: d['Mine'], team: d['Team'], cell: String(d['Cellphone']), email: d['Email'] } : null,
    consentAt: ms(d['POPIA consent at']), startedAt: ms(d['Started at']), deadline: deadlineOf(x), submittedAt: ms(d['Submitted at']),
    auto: d['Auto submitted'] === 'Yes',
    course: publicCourse(x.c, x.login), answers: storedAnswers(d)
  };
}
function autoCloseIfExpired(x) {
  if (ms(x.d['Submitted at']) || !ms(x.d['Started at'])) return false;
  if (Date.now() > deadlineOf(x) + GRACE_MS) {
    writeFields(SH.DEL, x.d._row, 'Submitted at', [new Date(), 'Yes']);
    x.d['Submitted at'] = new Date(); x.d['Auto submitted'] = 'Yes';
    return true;
  }
  return false;
}
function dLogin(login, pin) {
  const x = dAuth(login, pin);
  if (isClosed(x.s) && !ms(x.d['Submitted at'])) throw new Error('This test session is closed. Speak to your assessor.');
  autoCloseIfExpired(x);
  return dState(x);
}
function dRegister(login, pin, p) {
  const x = dAuth(login, pin);
  if (ms(x.d['Submitted at'])) throw new Error('This test has already been submitted.');
  p = p || {};
  const v = { name: clean(p.name, 60), surname: clean(p.surname, 60), mine: clean(p.mine, 80), team: clean(p.team, 80), cell: clean(p.cell, 20), email: clean(p.email, 120) };
  const cell = v.cell.replace(/[\s()-]/g, '');
  if (!v.name || !v.surname) throw new Error('Enter your name and surname.');
  if (!v.mine) throw new Error('Enter your mine.');
  if (!v.team) throw new Error('Enter your team name.');
  if (!/^(\+27|0)[6-8]\d{8}$/.test(cell)) throw new Error('Enter a valid South African cellphone number, e.g. 082 123 4567.');
  if (v.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v.email)) throw new Error('The email address does not look right. Correct it or leave it blank.');
  if (p.consent !== true) throw new Error('You must tick the declaration to continue.');
  writeFields(SH.DEL, x.d._row, 'Name', [v.name, v.surname, v.mine, v.team, "'" + v.cell, v.email, new Date()]);
  return dLogin(login, pin);
}
function dStart(login, pin) {
  return withLock(function () {
    const x = dAuth(login, pin);
    if (!x.d['Name']) throw new Error('Complete your registration first.');
    if (isClosed(x.s)) throw new Error('This test session is closed. Speak to your assessor.');
    if (!ms(x.d['Started at'])) { writeFields(SH.DEL, x.d._row, 'Started at', [new Date()]); x.d['Started at'] = new Date(); }
    return dState(x);
  });
}
function dSave(login, pin, answers) {
  const x = dAuth(login, pin);
  if (ms(x.d['Submitted at'])) return { submitted: true, now: Date.now() };
  if (!ms(x.d['Started at'])) throw new Error('The test has not been started.');
  const a = cleanAnswers(x.c, x.login, answers);
  writeFields(SH.DEL, x.d._row, 'Answers (JSON)', [JSON.stringify(a), new Date()]);
  if (autoCloseIfExpired(x)) return { submitted: true, now: Date.now() };
  return { ok: true, now: Date.now() };
}
function dSubmit(login, pin, answers, auto) {
  return withLock(function () {
    const x = dAuth(login, pin);
    if (ms(x.d['Submitted at'])) return dState(x);
    if (!ms(x.d['Started at'])) throw new Error('The test has not been started.');
    if (Date.now() <= deadlineOf(x) + GRACE_MS) {
      const a = cleanAnswers(x.c, x.login, answers);
      writeFields(SH.DEL, x.d._row, 'Answers (JSON)', [JSON.stringify(a), new Date()]);
      x.d['Answers (JSON)'] = JSON.stringify(a);
    }
    const isAuto = auto === true || Date.now() > deadlineOf(x);
    writeFields(SH.DEL, x.d._row, 'Submitted at', [new Date(), isAuto ? 'Yes' : '']);
    x.d['Submitted at'] = new Date(); x.d['Auto submitted'] = isAuto ? 'Yes' : '';
    return dState(x);
  });
}

/* ===================== assessor API ===================== */
function hashPw(pw) {
  let salt = prop('PW_SALT'); if (!salt) { salt = Utilities.getUuid(); setProp('PW_SALT', salt); }
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
function auth(token) {
  if (!token || !CacheService.getScriptCache().get('tok_' + token)) throw new Error('AUTH');
  CacheService.getScriptCache().put('tok_' + token, '1', 21600);
}
function newToken() { const t = Utilities.getUuid(); CacheService.getScriptCache().put('tok_' + t, '1', 21600); return t; }
function aStatus() { return { needPassword: !prop('PW_HASH') }; }
function aSetPassword(pw) {
  return withLock(function () {
    if (prop('PW_HASH')) throw new Error('A password has already been set. Log in instead.');
    if (String(pw || '').length < 6) throw new Error('Use at least 6 characters.');
    setProp('PW_HASH', hashPw(pw)); return newToken();
  });
}
function aLogin(pw) {
  if (!prop('PW_HASH')) throw new Error('No assessor password has been set yet.');
  if (hashPw(String(pw || '')) !== prop('PW_HASH')) { Utilities.sleep(800); throw new Error('Incorrect password.'); }
  return newToken();
}
function aChangePassword(token, pw) { auth(token); if (String(pw || '').length < 6) throw new Error('Use at least 6 characters.'); setProp('PW_HASH', hashPw(pw)); return true; }

function isClosed(s) { return s['Closed'] === 'Yes' || s['Closed'] === true; }
function dateText(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v || ''); }
function statusOf(d) {
  if (d['Result']) return d['Result'] === 'Competent' ? 'competent' : 'nyc';
  if (ms(d['Submitted at'])) return 'submitted';
  if (ms(d['Started at'])) return 'writing';
  if (d['Name']) return 'registered';
  return 'new';
}
function aInfo(token) { auth(token); return { url: book().getUrl() }; }
function aSessions(token) {
  auth(token);
  const dels = rows(SH.DEL), badge = {};
  rows(SH.CRS).forEach(function (r) { badge[String(r['Course ID'])] = String(r['Badge']).toUpperCase() === 'SFR' ? 'SFR' : 'MRS'; });
  return rows(SH.SES).map(function (s) {
    const id = String(s['Session ID']), ds = dels.filter(function (d) { return String(d['Session ID']) === id; });
    return { id: id, cid: String(s['Course ID']), badge: badge[String(s['Course ID'])] || 'MRS', course: String(s['Course']), name: String(s['Session name']), date: dateText(s['Date']),
      venue: String(s['Venue']), assessor: String(s['Assessor']), created: ms(s['Created']), closed: isClosed(s),
      logins: ds.length, submitted: ds.filter(function (d) { return ms(d['Submitted at']); }).length,
      marked: ds.filter(function (d) { return d['Result']; }).length, competent: ds.filter(function (d) { return d['Result'] === 'Competent'; }).length };
  }).sort(function (a, b) { return b.created - a.created; });
}
function newLogins(sid, c, n) {
  const have = {}; rows(SH.DEL).forEach(function (d) { have[String(d['Login']).toUpperCase()] = 1; });
  const pre = (c.id.split(/[-_\s]+/).map(function (w) { return w[0]; }).join('').toUpperCase() + 'XX').slice(0, 3);
  const out = [];
  let guard = 0;
  while (out.length < n && guard++ < 100000) {
    const l = pre + '-' + (1000 + Math.floor(Math.random() * 9000));
    if (have[l]) continue; have[l] = 1;
    out.push([l, String(1000 + Math.floor(Math.random() * 9000)), sid]);
  }
  if (out.length) {
    const s = sh(SH.DEL), start = s.getLastRow() + 1, w = HEAD.Delegates.length;
    s.getRange(start, 1, out.length, w).setValues(out.map(function (r) { const a = new Array(w).fill(''); a[0] = r[0]; a[1] = r[1]; a[2] = r[2]; return a; }));
  }
  return out.map(function (r) { return { login: r[0], pin: r[1] }; });
}
function aCreateSession(token, p) {
  auth(token);
  return withLock(function () {
    const c = getCourse(clean(p.cid, 60)), n = Math.floor(Number(p.n));
    if (!clean(p.name)) throw new Error('Give the session a name.');
    if (!(n >= 1 && n <= 200)) throw new Error('Issue between 1 and 200 logins.');
    const id = 'S' + Date.now().toString(36).toUpperCase();
    sh(SH.SES).appendRow([id, c.id, courseLabel(c), clean(p.name), clean(p.date, 10), clean(p.venue), clean(p.assessor), new Date(), '']);
    newLogins(id, c, n);
    return id;
  });
}
function aSession(token, sid) {
  auth(token);
  const s = findRow(SH.SES, sid); if (!s) throw new Error('This session no longer exists.');
  const c = getCourse(String(s['Course ID']));
  const ds = rows(SH.DEL).filter(function (d) { return String(d['Session ID']) === String(sid); }).map(function (d) {
    return { login: String(d['Login']), pin: String(d['PIN']), name: String(d['Name']), surname: String(d['Surname']), mine: String(d['Mine']), team: String(d['Team']),
      cell: String(d['Cellphone']), email: String(d['Email']), status: statusOf(d), startedAt: ms(d['Started at']), submittedAt: ms(d['Submitted at']),
      total: d['Total'] === '' ? null : Number(d['Total']), max: Number(d['Out of']) || null, pct: d['Percent'] === '' ? null : Number(d['Percent']) };
  });
  return { id: String(sid), name: String(s['Session name']), date: dateText(s['Date']), venue: String(s['Venue']), assessor: String(s['Assessor']), closed: isClosed(s),
    course: { id: c.id, title: courseLabel(c), badge: c.badge, max: courseMax(c), pass: c.passPct, timeMins: c.timeMins }, delegates: ds, now: Date.now() };
}
function aMark(token, sid) {
  auth(token);
  return withLock(function () {
    const s = findRow(SH.SES, sid); if (!s) throw new Error('This session no longer exists.');
    const c = getCourse(String(s['Course ID'])); let n = 0, ok = 0;
    rows(SH.DEL).forEach(function (d) {
      if (String(d['Session ID']) !== String(sid) || !ms(d['Submitted at']) || d['Result']) return;
      const login = String(d['Login']).toUpperCase();
      const r = markAnswers(c, login, cleanAnswers(c, login, storedAnswers(d)));
      writeFields(SH.DEL, d._row, 'Section scores', [r.secs.map(function (x) { return x.id + ' ' + x.score + '/' + x.max; }).join(' · '),
        r.total, r.max, r.pct, r.competent ? 'Competent' : 'Not yet competent', new Date()]);
      n++; if (r.competent) ok++;
    });
    return { marked: n, competent: ok };
  });
}
function aCloseTest(token, login) {
  auth(token);
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    if (ms(d['Started at']) && !ms(d['Submitted at'])) writeFields(SH.DEL, d._row, 'Submitted at', [new Date(), 'Yes']);
    return true;
  });
}
function aReset(token, login) {
  auth(token);
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    const from = HEAD.Delegates.indexOf('Name'); writeFields(SH.DEL, d._row, 'Name', new Array(HEAD.Delegates.length - from).fill(''));
    return true;
  });
}
function aAddLogins(token, sid, n) {
  auth(token);
  return withLock(function () { const s = findRow(SH.SES, sid); if (!s) throw new Error('This session no longer exists.'); return newLogins(String(sid), getCourse(String(s['Course ID'])), Math.min(50, Math.max(1, Number(n) || 1))); });
}
function aToggleClose(token, sid) {
  auth(token);
  const s = findRow(SH.SES, sid); if (!s) throw new Error('This session no longer exists.');
  writeFields(SH.SES, s._row, 'Closed', [isClosed(s) ? '' : 'Yes']); return !isClosed(s);
}
function aDeleteSession(token, sid) {
  auth(token);
  return withLock(function () {
    const del = sh(SH.DEL);
    rows(SH.DEL).filter(function (d) { return String(d['Session ID']) === String(sid); }).map(function (d) { return d._row; })
      .sort(function (a, b) { return b - a; }).forEach(function (r) { del.deleteRow(r); });
    const s = findRow(SH.SES, sid); if (s) sh(SH.SES).deleteRow(s._row);
    return true;
  });
}
function aResult(token, login) {
  auth(token);
  const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
  const s = findRow(SH.SES, String(d['Session ID'])); const c = getCourse(String(s['Course ID']));
  const L = String(d['Login']).toUpperCase(), ans = cleanAnswers(c, L, storedAnswers(d)), r = markAnswers(c, L, ans);
  const secs = c.sections.map(function (sec, si) {
    const m = sec.bank && sec.bank.length ? codeMap(L, c, sec) : null, txt = {};
    (sec.bank || []).forEach(function (b) { txt[b.id] = b.t; });
    return { id: sec.id, title: sec.title, score: r.secs[si].score, max: r.secs[si].max, items: sec.items.map(function (it, i) {
      const a = (ans[sec.id] || {})[i]; let given, memo;
      if (isTf(sec, it)) { given = a === true || a === false ? [{ t: a ? 'True' : 'False', ok: a === it.key }] : []; memo = it.key ? 'True' : 'False'; }
      else {
        given = (a || []).filter(Boolean).map(function (code) { const id = m.byCode[code]; return { c: code, t: txt[id], ok: it.key.indexOf(id) >= 0 }; });
        memo = (it.key.length > (it.slots || 1) ? 'Any ' + it.slots + ' of: ' : '') + it.key.map(function (k) { return txt[k]; }).join('; ');
      }
      return { n: String(it.n), q: it.q, given: given, memo: memo, got: r.items[si][i].got, mx: r.items[si][i].mx };
    }) };
  });
  return {
    login: L, profile: { name: String(d['Name']), surname: String(d['Surname']), mine: String(d['Mine']), team: String(d['Team']), cell: String(d['Cellphone']), email: String(d['Email']) },
    consentAt: ms(d['POPIA consent at']), startedAt: ms(d['Started at']), submittedAt: ms(d['Submitted at']), auto: d['Auto submitted'] === 'Yes', markedAt: ms(d['Marked at']),
    feedback: String(d['Assessor feedback']), comments: String(d['Candidate comments']),
    session: { id: String(s['Session ID']), name: String(s['Session name']), date: dateText(s['Date']), venue: String(s['Venue']), assessor: String(s['Assessor']) },
    course: { title: c.title, assessment: c.assessment || 'Written assessment', badge: c.badge },
    total: r.total, max: r.max, pct: r.pct, pass: r.pass, competent: r.competent, marked: !!d['Result'], sections: secs
  };
}
function aSaveFeedback(token, login, fb, cm) {
  auth(token);
  const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
  writeFields(SH.DEL, d._row, 'Assessor feedback', [clean(fb, 4000), clean(cm, 4000)]); return true;
}
function aCourses(token) {
  auth(token);
  return rows(SH.CRS).map(function (r) {
    let c = null; try { c = JSON.parse(r['Course JSON']); } catch (e) {}
    return { id: String(r['Course ID']), title: String(r['Title']), assessment: c ? (c.assessment || '') : '', badge: String(r['Badge']).toUpperCase() === 'SFR' ? 'SFR' : 'MRS', timeMins: Number(r['Time (min)']),
      pass: Number(r['Pass %']), max: c ? courseMax(c) : 0, sections: c ? c.sections.length : 0, builtIn: r['Built in'] === 'Yes', ok: !!c };
  });
}
function aSetPass(token, cid, pct) {
  auth(token); pct = Number(pct); if (!(pct >= 1 && pct <= 100)) throw new Error('Enter a pass mark from 1 to 100.');
  const r = findRow(SH.CRS, cid); if (!r) throw new Error('Course not found.'); writeFields(SH.CRS, r._row, 'Pass %', [pct]); return true;
}
/** Load one course or a course pack (array). Existing courses are only replaced when replace === true (pass mark and time are kept). */
function aAddCourse(token, text, replace) {
  auth(token);
  let list; try { list = JSON.parse(text); } catch (e) { throw new Error('The file is not valid course JSON.'); }
  if (!Array.isArray(list)) list = [list];
  list.forEach(function (c) { const m = validCourse(c); if (m) throw new Error((c && c.title ? c.title + ': ' : '') + m); });
  return withLock(function () {
    const out = { added: [], replaced: [], skipped: [] };
    list.forEach(function (c) {
      c.badge = String(c.badge || 'MRS').toUpperCase() === 'SFR' ? 'SFR' : 'MRS';
      const label = c.title + (c.assessment ? ' – ' + c.assessment : '');
      const r = findRow(SH.CRS, c.id);
      if (r && replace !== true) { out.skipped.push(label); return; }
      const json = JSON.stringify(c);
      if (json.length > 49000) throw new Error(label + ' is too large for one cell – split it into two courses.');
      if (r) { writeFields(SH.CRS, r._row, 'Title', [c.title + (c.assessment ? ' – ' + c.assessment : ''), c.badge]); writeFields(SH.CRS, r._row, 'Marks', [courseMax(c), '', json]); out.replaced.push(label); }
      else { sh(SH.CRS).appendRow([c.id, c.title + (c.assessment ? ' – ' + c.assessment : ''), c.badge, Number(c.timeMins) || 60, Number(c.passPct) || 75, courseMax(c), '', json]); out.added.push(label); }
    });
    return out;
  });
}
function aRemoveCourse(token, cid) {
  auth(token);
  const r = findRow(SH.CRS, cid); if (!r) return true;
  if (rows(SH.SES).some(function (s) { return String(s['Course ID']) === String(cid); })) throw new Error('Sessions still use this course. Delete those sessions first.');
  sh(SH.CRS).deleteRow(r._row); return true;
}
function aTemplate(token) { auth(token); return JSON.stringify(EXAMPLE_COURSE, null, 2); }
