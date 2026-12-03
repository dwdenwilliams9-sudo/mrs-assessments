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
    'Assessor feedback', 'Candidate comments', 'Answers (JSON)', 'Updated', 'Assigned name', 'Assigned surname', 'Mine group', 'Assigned cell', 'Device', 'Device set at',
    'Assessor result', 'Moderated marks (JSON)', 'Moderated decision', 'Moderated by', 'Moderated at', 'Moderation note']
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
let DEV = '';   // random ID the app keeps on each phone / browser (sent with every request)
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    DEV = clean(req.dev, 64);
    const API = { dLogin, dRegister, dStart, dSave, dSubmit, aStatus, aSetup, aLogin, aChangePassword, aRequestReset, aResetPassword, aMe, aUpdateProfile, aAssessors, aAddAssessor, aRemoveAssessor, aInfo, aSessions, aCreateSession, aSession, aAssignNames, aMark, aCloseTest, aReset, aReleaseDevice, aAddLogins, aToggleClose, aDeleteSession, aResult, aModerate, aUndoModeration, aSetRole, aSaveFeedback, aCourses, aGetCourse, aSaveCourse, aSetPass, aAddCourse, aRemoveCourse, aTemplate };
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
  const nk = name === SH.DEL ? normLogin : function (x) { return String(x).trim().toUpperCase(); }, want = nk(key);
  for (let i = 0; i < col.length; i++) {
    if (nk(col[i][0]) === want) {
      const r = i + 2;
      return toObj(name, s.getRange(r, 1, 1, HEAD[name].length).getValues()[0], r);
    }
  }
  return null;
}
/** write consecutive fields starting at `first` */
/** Adds any header cells that a newer version of the app introduced (no need to rerun setup). */
function ensureHeaders(name) {
  const s = sh(name), h = HEAD[name], cur = s.getRange(1, 1, 1, h.length).getValues()[0];
  h.forEach(function (k, j) { if (cur[j] !== k) s.getRange(1, j + 1).setValue(k).setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff'); });
}
/** Logins are matched without dashes, spaces or case: "HAR-4821", "har 4821" and "HAR4821" are the same login. */
function normLogin(x) { return String(x == null ? '' : x).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
/** South African cellphone number -> 0XXXXXXXXX, or '' if it is not one. */
function normCell(x) {
  const c = String(x == null ? '' : x).replace(/[\s()\-.]/g, '');
  const m = c.match(/^(?:\+?27|0)([6-8]\d{8})$/); return m ? '0' + m[1] : '';
}
/** "Name Surname 082 123 4567" -> [name, surname, cell] (the cellphone number is optional). */
function splitName(t) {
  t = String(t || '').trim(); if (!t) return ['', '', ''];
  let cell = '';
  const m = t.match(/(?:\+?27|\b0)[\s-]?[6-8]\d(?:[\s-]?\d){7}\b/);
  if (m) { cell = normCell(m[0]); if (cell) t = (t.slice(0, m.index) + ' ' + t.slice(m.index + m[0].length)).replace(/[\t,;]+\s*$/, '').trim(); }
  const n = splitName2(t); n.push(cell); return n;
}
function splitName2(t) {
  t = String(t || '').trim(); if (!t) return ['', ''];
  if (t.indexOf('\t') >= 0) { const p = t.split('\t'); return [clean(p[0], 60), clean(p.slice(1).join(' '), 60)]; }
  if (t.indexOf(',') >= 0) { const p = t.split(','); return [clean(p.slice(1).join(' '), 60), clean(p[0], 60)]; }   // "Surname, Name"
  const w = t.split(/\s+/); return w.length === 1 ? [clean(w[0], 60), ''] : [clean(w.slice(0, -1).join(' '), 60), clean(w[w.length - 1], 60)];
}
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
  lockToDevice(d);
  return { d: d, s: s, c: getCourse(String(s['Course ID'])), login: String(d['Login']).toUpperCase() };
}
/** The first phone / browser that logs in with a login owns it; any other device is refused until the assessor releases it. */
function lockToDevice(d) {
  if (!DEV) throw new Error('Please refresh the app (pull down or press F5) and log in again.');
  const have = String(d['Device'] || '');
  if (have === DEV) return;
  if (have) throw new Error('This login is already in use on another phone or computer. If this is your own login, ask your assessor to release it.');
  ensureHeaders(SH.DEL); writeFields(SH.DEL, d._row, 'Device', [DEV, new Date()]); d['Device'] = DEV;
}
function deadlineOf(x) { const st = ms(x.d['Started at']); return st ? st + x.c.timeMins * 60000 : 0; }
function storedAnswers(d) { try { return JSON.parse(d['Answers (JSON)'] || '{}'); } catch (e) { return {}; } }
function dState(x) {
  const d = x.d;
  return {
    login: x.login, now: Date.now(),
    session: { name: String(x.s['Session name']), date: dateText(x.s['Date']) },
    assigned: { name: String(d['Assigned name'] || ''), surname: String(d['Assigned surname'] || '') },
    profile: d['Name'] ? { name: d['Name'], surname: d['Surname'], mine: d['Mine'], group: String(d['Mine group'] || ''), team: d['Team'], cell: String(d['Cellphone']), email: d['Email'] } : null,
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
  const v = { name: clean(p.name, 60), surname: clean(p.surname, 60), mine: clean(p.mine, 80), group: clean(p.group, 80), team: clean(p.team, 80), cell: clean(p.cell, 20), email: clean(p.email, 120) };
  const cell = v.cell.replace(/[\s()-]/g, '');
  if (!v.name || !v.surname) throw new Error('Enter your name and surname.');
  if (!v.mine) throw new Error('Enter your mine.');
  if (!v.group) throw new Error('Enter your mine / entity group name (e.g. Harmony).');
  if (!v.team) throw new Error('Enter your team name.');
  if (!/^(\+27|0)[6-8]\d{8}$/.test(cell)) throw new Error('Enter a valid South African cellphone number, e.g. 082 123 4567.');
  const want = normCell(x.d['Assigned cell']);
  if (want && normCell(cell) !== want) throw new Error('This cellphone number does not match the number your assessor recorded for this login. Enter your own number, or speak to your assessor.');
  if (v.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v.email)) throw new Error('The email address does not look right. Correct it or leave it blank.');
  if (p.consent !== true) throw new Error('You must tick the declaration to continue.');
  writeFields(SH.DEL, x.d._row, 'Name', [v.name, v.surname, v.mine, v.team, "'" + v.cell, v.email, new Date()]);
  ensureHeaders(SH.DEL); writeFields(SH.DEL, x.d._row, 'Mine group', [v.group]);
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
/* ===================== assessor accounts ===================== */
const APP_URL = 'https://dwdenwilliams9-sudo.github.io/mrs-assessments/';
function hashPw(pw, email) {
  let salt = prop('PW_SALT'); if (!salt) { salt = Utilities.getUuid(); setProp('PW_SALT', salt); }
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + (email ? email + '|' : '') + pw, Utilities.Charset.UTF_8));
}
function normEmail(e) { return String(e || '').trim().toLowerCase(); }
function validEmail(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); }
function accounts() { try { return JSON.parse(prop('ASSESSORS') || '{}'); } catch (e) { return {}; } }
function saveAccounts(a) { setProp('ASSESSORS', JSON.stringify(a)); }
function maskEmail(e) { const p = e.split('@'); return p[0].slice(0, 2) + '•••@' + p[1]; }
function auth(token) {
  const email = token && CacheService.getScriptCache().get('tok_' + token);
  if (!email) throw new Error('AUTH');
  const acc = accounts()[email];
  if (!acc) throw new Error('AUTH');
  CacheService.getScriptCache().put('tok_' + token, email, 21600);
  return { email: email, name: acc.name, admin: !!acc.admin, moderator: acc.role === 'moderator' };
}
function moderatorOnly(token) { const u = auth(token); if (!u.moderator) throw new Error('Only a moderator can do this.'); return u; }
function adminOnly(token) { const u = auth(token); if (!u.admin) throw new Error('Only an administrator assessor can do this.'); return u; }
function newToken(email) { const t = Utilities.getUuid(); CacheService.getScriptCache().put('tok_' + t, email, 21600); return t; }
function session(email) { const a = accounts()[email]; return { token: newToken(email), name: a.name, email: email, admin: !!a.admin, moderator: a.role === 'moderator' }; }
/** needSetup: no assessor yet; legacy: a single password from the first version exists and must be linked to an email */
function aStatus() { const n = Object.keys(accounts()).length; return { needSetup: n === 0 && !prop('PW_HASH'), legacy: n === 0 && !!prop('PW_HASH') }; }
function aSetup(name, email, pw) {
  return withLock(function () {
    const a = accounts(); email = normEmail(email); name = clean(name, 80);
    if (Object.keys(a).length) throw new Error('An assessor account already exists. Log in instead.');
    if (prop('PW_HASH')) {   // first version: confirm with the existing password
      if (hashPw(String(pw || '')) !== prop('PW_HASH')) { Utilities.sleep(800); throw new Error('Incorrect password.'); }
    } else if (String(pw || '').length < 6) throw new Error('Use at least 6 characters.');
    if (!name) throw new Error('Enter your name.');
    if (!validEmail(email)) throw new Error('Enter a valid email address.');
    a[email] = { name: name, hash: hashPw(pw, email), admin: true, created: Date.now() };
    saveAccounts(a); PropertiesService.getScriptProperties().deleteProperty('PW_HASH');
    return session(email);
  });
}
function aLogin(email, pw) {
  email = normEmail(email); const a = accounts()[email];
  if (!a || !a.hash || a.hash !== hashPw(String(pw || ''), email)) { Utilities.sleep(800); throw new Error('Incorrect email address or password.'); }
  return session(email);
}
function checkPw(email, pw) { const a = accounts()[email]; if (!a || !a.hash || a.hash !== hashPw(String(pw || ''), email)) { Utilities.sleep(800); throw new Error('Your current password is incorrect.'); } }
/** Assessors change their own password: the current password is required. */
function aChangePassword(token, currentPw, newPw) {
  const u = auth(token);
  if (String(newPw || '').length < 6) throw new Error('Use at least 6 characters for the new password.');
  checkPw(u.email, currentPw);
  return withLock(function () { const a = accounts(); a[u.email].hash = hashPw(newPw, u.email); saveAccounts(a); return true; });
}
/** Assessors update their own name and email address. Changing the email needs the current password. */
function aUpdateProfile(token, name, email, currentPw) {
  const u = auth(token); name = clean(name, 80); email = normEmail(email);
  if (!name) throw new Error('Enter your name.');
  if (!validEmail(email)) throw new Error('Enter a valid email address.');
  return withLock(function () {
    const a = accounts();
    if (email !== u.email) {
      checkPw(u.email, currentPw);
      if (a[email]) throw new Error('Another assessor already uses this email address.');
      a[email] = a[u.email]; delete a[u.email];
      a[email].hash = hashPw(String(currentPw), email);           // password stays the same
      CacheService.getScriptCache().put('tok_' + token, email, 21600);
    }
    a[email].name = name; saveAccounts(a);
    return { name: name, email: email, admin: !!a[email].admin, moderator: a[email].role === 'moderator' };
  });
}
function sendCode(email, name, code, invite) {
  const subject = invite ? 'MRS Assessments – set your assessor password' : 'MRS Assessments – password reset code';
  const lead = invite ? 'You have been added as an assessor / moderator on the MRS electronic assessments app.' : 'A password reset was requested for your MRS Assessments assessor account.';
  const plain = 'Dear ' + name + ',\n\n' + lead + '\n\nYour code is: ' + code + '\n\nOpen ' + APP_URL + ', choose "I am an assessor / moderator", then "Forgot password?" and enter this code with a new password. ' +
    'The code expires in ' + (invite ? '7 days' : '30 minutes') + '.\n\nIf you did not expect this email, you can ignore it.\n\nMines Rescue Services South Africa';
  const html = '<div style="font-family:Arial,sans-serif;font-size:15px;color:#16181b;max-width:560px">' +
    '<div style="border-bottom:4px solid #c8102e;padding-bottom:8px;margin-bottom:16px"><span style="font-family:\'Arial Black\',Arial,sans-serif;font-weight:900;font-size:20px">Mines Rescue Services</span> ' +
    '<span style="font-family:\'Great Vibes\',cursive;font-size:24px">South Africa</span></div>' +
    '<p>Dear ' + name.replace(/[<>&]/g, '') + ',</p><p>' + lead + '</p><p>Your code is:</p>' +
    '<p style="font-size:30px;font-weight:700;letter-spacing:6px;background:#fff4c2;border:2px solid #ffcd00;display:inline-block;padding:8px 18px;border-radius:8px">' + code + '</p>' +
    '<p>Open <a href="' + APP_URL + '">' + APP_URL + '</a>, choose <b>I am an assessor / moderator</b>, then <b>Forgot password?</b>, and enter this code with a new password. The code expires in ' + (invite ? '7 days' : '30 minutes') + '.</p>' +
    '<p style="color:#5b626b;font-size:13px">If you did not expect this email, you can ignore it.</p></div>';
  MailApp.sendEmail({ to: email, subject: subject, body: plain, htmlBody: html, name: 'MRS Assessments' });
}
function issueCode(email, invite) {
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('rst_' + email, JSON.stringify({ h: hashPw(code, 'reset:' + email), n: 0 }), invite ? 21600 : 1800);
  if (invite) setProp('INV_' + email, JSON.stringify({ h: hashPw(code, 'reset:' + email), until: Date.now() + 7 * 86400000 }));
  sendCode(email, accounts()[email].name, code, invite);
}
/** Always answers the same way, so the screen never reveals whether an email address belongs to an assessor. */
function aRequestReset(email) {
  email = normEmail(email);
  const a = accounts()[email], c = CacheService.getScriptCache();
  if (a && !c.get('rstlim_' + email)) { c.put('rstlim_' + email, '1', 60); issueCode(email, false); }
  return { sentTo: validEmail(email) ? maskEmail(email) : '' };
}
function aResetPassword(email, code, pw) {
  email = normEmail(email); code = String(code || '').trim();
  if (String(pw || '').length < 6) throw new Error('Use at least 6 characters for the new password.');
  return withLock(function () {
    const a = accounts(); const c = CacheService.getScriptCache();
    let rec = null; try { rec = JSON.parse(c.get('rst_' + email) || 'null'); } catch (e) {}
    let ok = !!(a[email] && rec && rec.n < 5 && rec.h === hashPw(code, 'reset:' + email));
    if (!ok && a[email]) { try { const inv = JSON.parse(prop('INV_' + email) || 'null'); ok = !!(inv && inv.until > Date.now() && inv.h === hashPw(code, 'reset:' + email)); } catch (e) {} }
    if (!ok) { if (rec) { rec.n++; c.put('rst_' + email, JSON.stringify(rec), 1800); } Utilities.sleep(800); throw new Error('The code is incorrect or has expired. Request a new code.'); }
    a[email].hash = hashPw(pw, email); saveAccounts(a);
    c.remove('rst_' + email); PropertiesService.getScriptProperties().deleteProperty('INV_' + email);
    return session(email);
  });
}
function aMe(token) { return auth(token); }
function aAssessors(token) {
  const u = auth(token), a = accounts();
  return Object.keys(a).sort().map(function (e) { return { email: e, name: a[e].name, admin: !!a[e].admin, moderator: a[e].role === 'moderator', active: !!a[e].hash, me: e === u.email }; });
}
function aAddAssessor(token, name, email, admin, role) {
  adminOnly(token); email = normEmail(email); name = clean(name, 80);
  if (!name) throw new Error('Enter the assessor\'s name.');
  if (!validEmail(email)) throw new Error('Enter a valid email address.');
  withLock(function () { const a = accounts(); if (a[email]) throw new Error('This email address already has an assessor account.'); a[email] = { name: name, hash: '', admin: admin === true, role: role === 'moderator' ? 'moderator' : 'assessor', created: Date.now() }; saveAccounts(a); });
  issueCode(email, true);
  return true;
}
/** Administrators switch an account between assessor and moderator (their own included). */
function aSetRole(token, email, role) {
  adminOnly(token); email = normEmail(email);
  return withLock(function () { const a = accounts(); if (!a[email]) throw new Error('Account not found.'); a[email].role = role === 'moderator' ? 'moderator' : 'assessor'; saveAccounts(a); return true; });
}
function aRemoveAssessor(token, email) {
  const u = adminOnly(token); email = normEmail(email);
  if (email === u.email) throw new Error('You cannot remove your own account.');
  return withLock(function () { const a = accounts(); delete a[email]; saveAccounts(a); PropertiesService.getScriptProperties().deleteProperty('INV_' + email); return true; });
}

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
  const have = {}; rows(SH.DEL).forEach(function (d) { have[normLogin(d['Login'])] = 1; });
  const pre = (c.id.split(/[-_\s]+/).map(function (w) { return w[0]; }).join('').toUpperCase() + 'XX').slice(0, 3);
  const out = [];
  let guard = 0;
  while (out.length < n && guard++ < 100000) {
    const l = pre + (1000 + Math.floor(Math.random() * 9000));   // e.g. HAR4821 – no dash to type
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
    const names = (Array.isArray(p.names) ? p.names : []).map(splitName).filter(function (x) { return x[0] || x[1]; });
    const c = getCourse(clean(p.cid, 60)), n = Math.max(Math.floor(Number(p.n)) || 0, names.length);
    if (!clean(p.name)) throw new Error('Give the session a name.');
    if (!(n >= 1 && n <= 200)) throw new Error('Issue between 1 and 200 logins.');
    const id = 'S' + Date.now().toString(36).toUpperCase();
    sh(SH.SES).appendRow([id, c.id, courseLabel(c), clean(p.name), clean(p.date, 10), clean(p.venue), clean(p.assessor), new Date(), '']);
    const made = newLogins(id, c, n);
    if (names.length) {
      ensureHeaders(SH.DEL);
      const all = rows(SH.DEL), byLogin = {}; all.forEach(function (d) { byLogin[String(d['Login'])] = d._row; });
      made.forEach(function (m, i) {
        if (!names[i]) return;
        writeFields(SH.DEL, byLogin[m.login], 'Assigned name', [names[i][0], names[i][1]]);
        if (names[i][2]) writeFields(SH.DEL, byLogin[m.login], 'Assigned cell', ["'" + names[i][2]]);
      });
    }
    return id;
  });
}
function aSession(token, sid) {
  auth(token);
  const s = findRow(SH.SES, sid); if (!s) throw new Error('This session no longer exists.');
  const c = getCourse(String(s['Course ID']));
  const ds = rows(SH.DEL).filter(function (d) { return String(d['Session ID']) === String(sid); }).map(function (d) {
    return { login: String(d['Login']), pin: String(d['PIN']), aname: String(d['Assigned name'] || ''), asurname: String(d['Assigned surname'] || ''), acell: String(d['Assigned cell'] || ''), device: !!String(d['Device'] || ''), moderated: !!ms(d['Moderated at']), name: String(d['Name']), surname: String(d['Surname']), mine: String(d['Mine']), group: String(d['Mine group'] || ''), team: String(d['Team']),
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
/** list: [{login, name, surname, cell}] for logins in this session */
function aAssignNames(token, sid, list) {
  auth(token);
  return withLock(function () {
    ensureHeaders(SH.DEL);
    const rowsBy = {}; rows(SH.DEL).forEach(function (d) { if (String(d['Session ID']) === String(sid)) rowsBy[String(d['Login'])] = d._row; });
    let n = 0;
    const bad = (list || []).filter(function (x) { return clean(x.cell, 30) && !normCell(x.cell); });
    if (bad.length) throw new Error('Check the cellphone number for ' + bad.map(function (x) { return x.login; }).join(', ') + ' (e.g. 082 123 4567).');
    (list || []).forEach(function (x) {
      const r = rowsBy[String(x.login)]; if (!r) return;
      writeFields(SH.DEL, r, 'Assigned name', [clean(x.name, 60), clean(x.surname, 60)]);
      if (x.cell !== undefined) { const c = normCell(x.cell); writeFields(SH.DEL, r, 'Assigned cell', [c ? "'" + c : '']); }
      n++;
    });
    return n;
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
  const u = auth(token);
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    if (ms(d['Moderated at']) && !u.moderator) throw new Error('This result has been moderated. Only a moderator can reset it.');
    const from = HEAD.Delegates.indexOf('Name'), to = HEAD.Delegates.indexOf('Updated');
    writeFields(SH.DEL, d._row, 'Name', new Array(to - from + 1).fill(''));
    writeFields(SH.DEL, d._row, 'Mine group', ['']);
    ensureHeaders(SH.DEL); writeFields(SH.DEL, d._row, 'Device', ['', '']);
    writeFields(SH.DEL, d._row, 'Assessor result', ['', '', '', '', '', '']);
    return true;
  });
}
/** Lets the login be used on a different phone (e.g. the delegate's battery died). Answers saved so far are kept. */
function aReleaseDevice(token, login) {
  auth(token);
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    ensureHeaders(SH.DEL); writeFields(SH.DEL, d._row, 'Device', ['', '']);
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
function modMarks(d) { try { return JSON.parse(d['Moderated marks (JSON)'] || '{}') || {}; } catch (e) { return {}; } }
/** Marks with a moderator's changed question marks applied. decision: '' = follow the marks, 'C' = competent, 'NYC' = not yet competent. */
function applyModeration(c, r, mm, decision) {
  const out = { secs: [], items: [], total: 0, max: r.max, pass: r.pass };
  c.sections.forEach(function (sec, si) {
    let sc = 0; const its = r.items[si].map(function (x, i) {
      const o = (mm[sec.id] || {})[i];
      const got = o === undefined || o === null || o === '' ? x.got : Math.max(0, Math.min(x.mx, round1(Number(o))));
      sc += got; return { got: got, mx: x.mx, auto: x.got, changed: got !== x.got };
    });
    sc = round1(sc); out.secs.push({ id: sec.id, score: sc, max: r.secs[si].max }); out.items.push(its); out.total = round1(out.total + sc);
  });
  out.pct = out.max ? Math.round(out.total / out.max * 1000) / 10 : 0;
  out.competent = decision === 'C' ? true : decision === 'NYC' ? false : out.pct >= c.passPct;
  return out;
}
function aResult(token, login) {
  const u = auth(token);
  const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
  const s = findRow(SH.SES, String(d['Session ID'])); const c = getCourse(String(s['Course ID']));
  const L = String(d['Login']).toUpperCase(), ans = cleanAnswers(c, L, storedAnswers(d)), r0 = markAnswers(c, L, ans);
  const moderated = !!ms(d['Moderated at']), decision = String(d['Moderated decision'] || '');
  const r = moderated ? applyModeration(c, r0, modMarks(d), decision) : r0;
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
      return { n: String(it.n), q: it.q, given: given, memo: memo, got: r.items[si][i].got, mx: r.items[si][i].mx, auto: r0.items[si][i].got };
    }) };
  });
  return {
    login: L, profile: { name: String(d['Name']), surname: String(d['Surname']), mine: String(d['Mine']), group: String(d['Mine group'] || ''), team: String(d['Team']), cell: String(d['Cellphone']), email: String(d['Email']) },
    consentAt: ms(d['POPIA consent at']), startedAt: ms(d['Started at']), submittedAt: ms(d['Submitted at']), auto: d['Auto submitted'] === 'Yes', markedAt: ms(d['Marked at']),
    feedback: String(d['Assessor feedback']), comments: String(d['Candidate comments']),
    session: { id: String(s['Session ID']), name: String(s['Session name']), date: dateText(s['Date']), venue: String(s['Venue']), assessor: String(s['Assessor']) },
    course: { title: c.title, assessment: c.assessment || 'Written assessment', badge: c.badge },
    total: r.total, max: r.max, pct: r.pct, pass: r.pass, competent: r.competent, marked: !!d['Result'], sections: secs,
    canModerate: u.moderator,
    moderation: moderated ? { by: String(d['Moderated by']), at: ms(d['Moderated at']), note: String(d['Moderation note']), decision: decision, assessorResult: String(d['Assessor result']),
      auto: { total: r0.total, pct: r0.pct, competent: r0.competent } } : null
  };
}
/**
 * Moderator overrides the assessor's result. marks: { sectionId: { questionIndex: mark } } (only changed questions),
 * decision: '' (follow the marks) | 'C' | 'NYC'. The assessor's original result is kept in 'Assessor result'.
 */
function aModerate(token, login, marks, decision, note) {
  const u = moderatorOnly(token);
  note = clean(note, 2000); decision = decision === 'C' || decision === 'NYC' ? decision : '';
  if (!note) throw new Error('Give a reason for the moderation (it prints on the result sheet).');
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    if (!d['Result']) throw new Error('Mark this test first, then moderate it.');
    const s = findRow(SH.SES, String(d['Session ID'])); const c = getCourse(String(s['Course ID']));
    const L = String(d['Login']).toUpperCase(), r0 = markAnswers(c, L, cleanAnswers(c, L, storedAnswers(d)));
    const mm = {};
    c.sections.forEach(function (sec, si) {
      const m = (marks || {})[sec.id] || {};
      Object.keys(m).forEach(function (k) {
        const i = Number(k), x = r0.items[si][i]; if (!x) return;
        const v = Number(m[k]); if (m[k] === '' || m[k] === null || isNaN(v)) return;
        if (v < 0 || v > x.mx) throw new Error('Question ' + sec.items[i].n + ' (' + sec.title + '): the mark must be between 0 and ' + x.mx + '.');
        if (round1(v) !== x.got) { mm[sec.id] = mm[sec.id] || {}; mm[sec.id][i] = round1(v); }
      });
    });
    const r = applyModeration(c, r0, mm, decision);
    ensureHeaders(SH.DEL);
    const orig = ms(d['Moderated at']) ? String(d['Assessor result']) : d['Total'] + '/' + d['Out of'] + ' (' + d['Percent'] + '%) ' + d['Result'];
    writeFields(SH.DEL, d._row, 'Section scores', [r.secs.map(function (x) { return x.id + ' ' + x.score + '/' + x.max; }).join(' · '),
      r.total, r.max, r.pct, r.competent ? 'Competent' : 'Not yet competent', d['Marked at'] || new Date()]);
    writeFields(SH.DEL, d._row, 'Assessor result', [orig, JSON.stringify(mm), decision, u.name, new Date(), note]);
    return { total: r.total, max: r.max, pct: r.pct, competent: r.competent };
  });
}
/** Moderator removes the moderation: the assessor's original marks and result are restored. */
function aUndoModeration(token, login) {
  moderatorOnly(token);
  return withLock(function () {
    const d = findRow(SH.DEL, login); if (!d) throw new Error('Login not found.');
    if (!ms(d['Moderated at'])) return true;
    const s = findRow(SH.SES, String(d['Session ID'])); const c = getCourse(String(s['Course ID']));
    const L = String(d['Login']).toUpperCase(), r = markAnswers(c, L, cleanAnswers(c, L, storedAnswers(d)));
    writeFields(SH.DEL, d._row, 'Section scores', [r.secs.map(function (x) { return x.id + ' ' + x.score + '/' + x.max; }).join(' · '),
      r.total, r.max, r.pct, r.competent ? 'Competent' : 'Not yet competent', d['Marked at'] || new Date()]);
    writeFields(SH.DEL, d._row, 'Assessor result', ['', '', '', '', '', '']);
    return true;
  });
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
  return addCourses(text, replace);
}
function addCourses(text, replace) {
  let list; try { list = typeof text === 'string' ? JSON.parse(text) : text; } catch (e) { throw new Error('The file is not valid course JSON.'); }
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
/* ===================== course editor ===================== */
function courseBusy(cid) {
  const sids = rows(SH.SES).filter(function (x) { return String(x['Course ID']) === String(cid); }).map(function (x) { return String(x['Session ID']); });
  let writing = 0, unmarked = 0;
  if (sids.length) rows(SH.DEL).forEach(function (d) {
    if (sids.indexOf(String(d['Session ID'])) < 0) return;
    if (ms(d['Started at']) && !ms(d['Submitted at'])) writing++;
    else if (ms(d['Submitted at']) && !d['Result']) unmarked++;
  });
  return { writing: writing, unmarked: unmarked, sessions: sids.length };
}
/** Full course including the memo (answer keys) – assessors only. */
function aGetCourse(token, cid) {
  auth(token);
  const c = getCourse(cid); delete c.builtIn;
  return { course: c, busy: courseBusy(cid) };
}
function slugId(t) { return String(t || 'course').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'course'; }
/** Save an edited course (isNew = false) or create a new one (isNew = true). */
function aSaveCourse(token, text, isNew) {
  const u = auth(token);
  let c; try { c = JSON.parse(text); } catch (e) { throw new Error('The course could not be read.'); }
  c.title = clean(c.title, 120); c.assessment = clean(c.assessment, 120); c.reference = clean(c.reference, 120);
  c.badge = String(c.badge || 'MRS').toUpperCase() === 'SFR' ? 'SFR' : 'MRS';
  c.timeMins = Math.round(Number(c.timeMins)); c.passPct = Number(c.passPct);
  if (!c.title) throw new Error('Enter the course title.');
  if (!(c.timeMins >= 5 && c.timeMins <= 600)) throw new Error('Time allowed must be between 5 and 600 minutes.');
  if (!(c.passPct >= 1 && c.passPct <= 100)) throw new Error('The pass mark must be between 1 and 100 %.');
  if (isNew === true) {
    const base = slugId(c.title + ' ' + (c.assessment || '')); let id = base, n = 2;
    while (findRow(SH.CRS, id)) id = base + '-' + (n++);
    c.id = id;
  }
  (c.sections || []).forEach(function (sec) {
    const seen = {};
    (sec.bank || []).forEach(function (b) { if (!b.id || seen[b.id]) throw new Error('Section ' + sec.id + ': answer bank statements need unique ids.'); seen[b.id] = 1; b.t = clean(b.t, 600); if (!b.t) throw new Error('Section ' + sec.id + ': an answer bank statement is empty.'); });
    (sec.items || []).forEach(function (it) {
      it.n = clean(it.n, 12); it.q = clean(it.q, 1000);
      if (!it.q) throw new Error('Section ' + sec.id + ': question ' + (it.n || '?') + ' has no question text.');
      it.marks = Number(it.marks); if (!(it.marks > 0 && it.marks <= 100)) throw new Error('Section ' + sec.id + ', question ' + it.n + ': marks must be more than 0.');
      if (typeof it.key !== 'boolean') { it.slots = Math.round(Number(it.slots)); if (!(it.slots >= 1 && it.slots <= 20)) throw new Error('Section ' + sec.id + ', question ' + it.n + ': choose 1 to 20 answer blocks.'); }
      else delete it.slots;
    });
  });
  const m = validCourse(c); if (m) throw new Error(m);
  c.updatedBy = u.name; c.updatedAt = Date.now();
  const json = JSON.stringify(c), label = courseLabel(c);
  if (json.length > 49000) throw new Error('This course is too large for one cell – split it into two courses.');
  return withLock(function () {
    const r = findRow(SH.CRS, c.id);
    if (isNew === true) { sh(SH.CRS).appendRow([c.id, label, c.badge, c.timeMins, c.passPct, courseMax(c), '', json]); }
    else {
      if (!r) throw new Error('This course no longer exists.');
      const b = courseBusy(c.id);
      if (b.writing) throw new Error(b.writing + ' delegate(s) are writing this test right now. Save your changes after they have submitted.');
      if (b.unmarked) throw new Error(b.unmarked + ' submitted test(s) for this course have not been marked yet. Mark them first, then save your changes.');
      writeFields(SH.CRS, r._row, 'Title', [label, c.badge, c.timeMins, c.passPct, courseMax(c), '', json]);
    }
    return { id: c.id, label: label };
  });
}
function aTemplate(token) { auth(token); return JSON.stringify(EXAMPLE_COURSE, null, 2); }
