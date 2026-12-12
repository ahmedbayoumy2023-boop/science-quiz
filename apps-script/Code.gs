/**
 * Dr. Amna quiz app - Google Apps Script (bound to the Google Sheet).
 * Tabs:
 *   Settings  : Quiz | Title | Seconds | Open (YES/NO)       + doctor WhatsApp number in cell H2
 *   Questions : Quiz | Question | Correct answer | Wrong 1 | Wrong 2 | Wrong 3
 *   Results   : Time | Quiz | Name | Class | Score | Total | Percent | Details
 * Student link: <web app url>?quiz=1
 */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** API for the fast quiz site: POST body = result JSON */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'results') return json_(getResults(body.pin));
    if (body.action === 'pay' || body.action === 'session' || body.action === 'student' || body.action === 'delstudent' || body.action === 'attend' || body.action === 'group' || body.action === 'delgroup' || body.action === 'renamegroup' || body.action === 'editgroup') return json_(teacherAction_(body));
    if (body.action === 'newpass') return json_(teacherAction_(body));
    if (body.action === 'login') return json_(login_(body));
    if (body.quiz === undefined || body.score === undefined) return json_({ok: false, error: 'unknown'});
    /* free trial (no link): saved in the Guests tab, so Dr. Amna sees who tried the app */
    if (body.guest) {
      tab_('Guests', ['Time', 'Name', 'Class', 'Quiz', 'Score', 'Total', 'Phone ID']).appendRow([new Date(), String(body.name || '').slice(0, 80), String(body.cls || '').slice(0, 40), String(body.quiz).slice(0, 10), Number(body.score) || 0, Number(body.total) || 0, String(body.dev || '').slice(0, 40)]);
      return json_({ok: true});
    }
    /* a score is saved only from the phone that opened the student's own link */
    const me = byCode_(body.k);
    if (!me || !body.dev || me.dev.split(',').indexOf(String(body.dev)) < 0) return json_({ok: false, error: 'auth'});
    body.name = me.name; body.cls = me.cls;
    saveResult(body);
    return json_({ok: true});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  }
}

function doGet(e) {
  const quiz = String((e && e.parameter && e.parameter.quiz) || '1').trim();
  if (e && e.parameter && e.parameter.api === 'quiz') return json_(getQuiz(quiz));
  if (e && e.parameter && e.parameter.api === 'list') return json_(listQuizzes());
  if (e && e.parameter && e.parameter.api === 'who') { const w = byCode_(e.parameter.k); return json_(w ? {ok: true, name: w.name, cls: w.cls} : {ok: false}); }
  const t = HtmlService.createTemplateFromFile('Index');
  t.quizId = quiz;
  return t.evaluate()
    .setTitle('Science Quiz')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sheet_(name) {
  return SpreadsheetApp.getActive().getSheetByName(name);
}

/** Called by the page: returns quiz settings + questions. */
function getQuiz(quizId) {
  quizId = String(quizId).trim();
  const settings = sheet_('Settings').getDataRange().getValues();
  let title = 'Science Quiz ' + quizId, seconds = 20, open = true;
  for (let i = 1; i < settings.length; i++) {
    if (String(settings[i][0]).trim() === quizId) {
      title = settings[i][1] || title;
      seconds = Number(settings[i][2]) || 20;
      open = String(settings[i][3]).trim().toUpperCase() !== 'NO';
    }
  }
  const phone = String(sheet_('Settings').getRange('H2').getValue() || '').replace(/\D/g, '');
  if (!open) return {closed: true, title: title};
  const rows = sheet_('Questions').getDataRange().getValues();
  const qs = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]).trim() !== quizId || !String(r[1]).trim()) continue;
    const choices = [r[2], r[3], r[4], r[5]].map(String).filter(function (c) { return c.trim() !== ''; });
    qs.push({q: String(r[1]), c: choices, a: String(r[2])});
  }
  return {title: title, seconds: seconds, phone: phone, questions: qs};
}

/** Called by the page at the end: saves the result. */
function saveResult(res) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const details = (res.log || []).map(function (l, i) {
      return (i + 1) + ') ' + (l.ok ? 'OK' : 'X') + ' ' + l.q + ' -> ' + (l.chosen || 'no answer');
    }).join('\n');
    sheet_('Results').appendRow([
      new Date(), String(res.quiz), String(res.name).slice(0, 80), String(res.cls || '').slice(0, 40),
      Number(res.score), Number(res.total), Math.round(res.score / res.total * 100) + '%', details
    ]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** Run once from the editor: creates the three tabs and fills Quiz 1 (Primary 4). */
function setup() {
  const ss = SpreadsheetApp.getActive();
  function tab(name, header) {
    let s = ss.getSheetByName(name) || ss.insertSheet(name);
    if (s.getLastRow() === 0) {
      s.appendRow(header);
      s.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#2350e6').setFontColor('#ffffff');
      s.setFrozenRows(1);
    }
    return s;
  }
  const st = tab('Settings', ['Quiz', 'Title', 'Seconds', 'Open (YES/NO)', '', '', '', 'Doctor WhatsApp (e.g. 2010xxxxxxxx)']);
  const qs = tab('Questions', ['Quiz', 'Question', 'Correct answer', 'Wrong 1', 'Wrong 2', 'Wrong 3']);
  tab('Results', ['Time', 'Quiz', 'Name', 'Class', 'Score', 'Total', 'Percent', 'Details']);
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);

  if (st.getLastRow() < 2) st.appendRow([1, 'Science Quiz 1 - Primary 4', 20, 'YES']);
  if (qs.getLastRow() < 2) {
    const Q = [
      ['A characteristic that helps an organism survive and reproduce in its ecosystem is called:', 'an adaptation', 'a habitat', 'a predator', 'an echo'],
      ["When an animal's color hides it from predators or prey, this is called:", 'camouflage', 'echolocation', 'reflection', 'friction'],
      ['How do acacia trees protect themselves from animals that eat them?', 'Spines and a bad-tasting poison', 'Bright flowers', 'Making sounds', 'Moving to another place'],
      ['Where does digestion start?', 'In the mouth', 'In the small intestine', 'In the large intestine', 'In the lungs'],
      ['Nutrients from food are absorbed in the:', 'small intestine', 'large intestine', 'mouth', 'heart'],
      ['When you inhale, the diaphragm:', 'contracts and moves down', 'relaxes and moves up', 'does not move', 'moves to the side'],
      ['Fish take in oxygen dissolved in water using their:', 'gills', 'lungs', 'fins', 'scales'],
      ['Bats and dolphins find objects and prey by listening to the echoes of their own sounds. This is called:', 'echolocation', 'camouflage', 'reaction time', 'digestion'],
      ['The nervous system is made of the brain, the nerves and the:', 'spinal cord', 'stomach', 'heart', 'lungs'],
      ['Which of these is a light source?', 'The Sun', 'The Moon', 'A mirror', 'A book'],
      ['For us to see an object, light must fall on it and then:', 'reflect into our eyes', 'stay inside the object', 'go back to the Sun', 'turn into sound'],
      ['Which material is transparent?', 'Glass', 'Wood', 'Metal', 'Stone'],
      ['Any change in position compared to a fixed starting point is called:', 'motion', 'force', 'energy', 'light'],
      ['A push or a pull is called a:', 'force', 'motion', 'friction', 'sense'],
      ['The force that opposes motion when two objects rub against each other is:', 'friction', 'gravity', 'magnetism', 'light']
    ];
    qs.getRange(2, 1, Q.length, 6).setValues(Q.map(function (r) { return [1].concat(r); }));
  }
  qs.setColumnWidth(2, 420);
  [3, 4, 5, 6].forEach(function (c) { qs.setColumnWidth(c, 180); });
}

/** Open quizzes that have questions, newest (highest number) first. */
function listQuizzes() {
  const settings = sheet_('Settings').getDataRange().getValues();
  const rows = sheet_('Questions').getDataRange().getValues();
  const count = {};
  for (let i = 1; i < rows.length; i++) { const id = String(rows[i][0]).trim(); if (id && String(rows[i][1]).trim()) count[id] = (count[id] || 0) + 1; }
  const out = [];
  for (let i = 1; i < settings.length; i++) {
    const id = String(settings[i][0]).trim();
    if (!id || !count[id]) continue;
    if (String(settings[i][3]).trim().toUpperCase() === 'NO') continue;
    out.push({id: id, title: String(settings[i][1] || ('Science Quiz ' + id)), count: count[id], seconds: Number(settings[i][2]) || 20});
  }
  out.sort(function (x, y) { return (Number(y.id) || 0) - (Number(x.id) || 0); });
  const phone = String(sheet_('Settings').getRange('H2').getValue() || '').replace(/\D/g, '');
  return {quizzes: out, phone: phone};
}

/* ---------- Teacher page: all results, protected by the PIN in Settings!H8 ---------- */
function getResults(pin) {
  const st = sheet_('Settings');
  if (!st.getRange('H7').getValue()) st.getRange('H7').setValue('Teacher PIN (type it in H8)').setFontWeight('bold');
  const real = String(st.getRange('H8').getDisplayValue() || '').trim();
  if (!real) return {ok: false, error: 'nopin'};
  if (String(pin || '').trim() !== real) return {ok: false, error: 'wrong'};
  const titles = {};
  const s = st.getDataRange().getValues();
  for (let i = 1; i < s.length; i++) if (String(s[i][0]).trim()) titles[String(s[i][0]).trim()] = String(s[i][1] || ('Quiz ' + s[i][0]));
  const rows = sheet_('Results').getDataRange().getValues().slice(1).slice(-3000);
  return {ok: true, titles: titles, students: getStudents_(),
    payments: readTab_('Payments', ['Time', 'Name', 'Class', 'Amount', 'Note']).map(function (r) { return {t: r[0] instanceof Date ? r[0].getTime() : 0, name: String(r[1]), cls: String(r[2]), amount: String(r[3]), note: String(r[4])}; }),
    sessions: readTab_('Sessions', ['Time', 'Class', 'Group', 'Count', 'Student']).map(function (r) { return {t: r[0] instanceof Date ? r[0].getTime() : 0, cls: String(r[1]), group: String(r[2] || ''), n: Number(r[3]) || 1, name: String(r[4] || '')}; }),
    groups: tab_('Groups', ['Class', 'Day 1', 'Day 2', 'Day 3', 'Name']).getDataRange().getDisplayValues().map(function (r, i) { return {row: i + 1, cls: String(r[0]).trim(), grp: grpName_(r), name: String(r[4] || '').trim()}; }).slice(1).filter(function (g) { return g.cls; }),
    attendance: readTab_('Attendance', ['Time', 'Class', 'Group', 'Name', 'Status', 'Note']).slice(-3000).map(function (r) { return {t: r[0] instanceof Date ? r[0].getTime() : 0, name: String(r[3]), present: String(r[4]) === 'Present', note: String(r[5] || '')}; }),
    rows: rows.filter(function (r) { return r[2]; }).map(function (r) {
      return {t: r[0] instanceof Date ? r[0].getTime() : String(r[0]), quiz: String(r[1]), name: String(r[2]), cls: String(r[3]), score: Number(r[4]), total: Number(r[5])};
    })};
}

/** Students tab: Name | Class | Group | Student phone | Parent phone. Created empty the first time. */
const STU_HEAD = ['Name', 'Class', 'Group (time)', 'Student phone', 'Parent phone', 'Fee per month', 'Link code', 'Password', 'Phone ID'];
function stuSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Students');
  if (!s) { s = ss.insertSheet('Students'); s.appendRow(STU_HEAD); }
  if (String(s.getRange(1, 9).getValue()) !== STU_HEAD[8]) {
    s.getRange(1, 1, 1, 9).setValues([STU_HEAD]);
    s.getRange('G:I').setNumberFormat('@');
    s.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#2350e6').setFontColor('#ffffff');
    s.setFrozenRows(1); s.setColumnWidth(1, 240); s.setColumnWidth(2, 120); s.setColumnWidth(3, 140); s.setColumnWidth(4, 150); s.setColumnWidth(5, 150);
    s.getRange('D:E').setNumberFormat('@');
  }
  return s;
}
function getStudents_() {
  const v = stuSheet_().getDataRange().getDisplayValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (String(r[0]).trim()) out.push({row: i + 1, name: String(r[0]).trim(), cls: String(r[1] || '').trim(), group: String(r[2] || '').trim(), phone: String(r[3] || '').trim(), parent: String(r[4] || '').trim(), fee: String(r[5] || '').trim(), code: String(r[6] || '').trim(), pass: String(r[7] || '').trim(), dev: String(r[8] || '').trim()});
  }
  return out;
}
/** Teacher adds or edits a student (row given = edit that row). */
function saveStudent_(b) {
  const vals = [String(b.name || '').replace(/\s+/g, ' ').trim().slice(0, 80), String(b.cls || '').trim().slice(0, 40), String(b.group || '').trim().slice(0, 200), String(b.phone || '').replace(/[^\d+]/g, '').slice(0, 20), String(b.parent || '').replace(/[^\d+]/g, '').slice(0, 20), String(b.fee || '').replace(/[^\d.]/g, '').slice(0, 10)];
  if (vals[0].length < 3) throw new Error('name');
  const s = stuSheet_();
  let row = Number(b.row) || 0;
  if (row && String(s.getRange(row, 1).getValue()).trim().toLowerCase() !== String(b.oldName || '').trim().toLowerCase()) row = 0;
  if (!row) {
    const k = (vals[0] + '|' + vals[1]).toLowerCase();
    const hit = getStudents_().filter(function (x) { return (x.name + '|' + x.cls).toLowerCase() === k; })[0];
    if (hit) row = hit.row;
  }
  if (row) s.getRange(row, 1, 1, 6).setValues([vals]); else { s.appendRow(vals); row = s.getLastRow(); }
  if (!String(s.getRange(row, 7).getValue()).trim()) newPass_(s, row);
}
/* every student gets a private link code + an easy 4-digit password; a new one cuts off the old phone */
function newPass_(s, row) {
  const A = 'abcdefghjkmnpqrstuvwxyz23456789';
  let code = '';
  for (let i = 0; i < 8; i++) code += A.charAt(Math.floor(Math.random() * A.length));
  const pass = String(1000 + Math.floor(Math.random() * 9000));
  s.getRange(row, 7, 1, 3).setNumberFormat('@').setValues([[code, pass, '']]);
}
function byCode_(k) {
  k = String(k || '').trim();
  if (k.length < 6) return null;
  return getStudents_().filter(function (x) { return x.code === k; })[0] || null;
}
/* student opens their link + types the password: the first phone that does it owns the link */
function login_(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const me = byCode_(b.k), dev = String(b.dev || '').slice(0, 40);
    if (!me) return {ok: false, error: 'link'};
    if (String(b.pw || '').trim() !== me.pass) return {ok: false, error: 'pw'};
    if (dev.length < 8) return {ok: false, error: 'dev'};
    /* up to 2 phones per link (the student's own + a parent's) */
    const devs = me.dev ? me.dev.split(',') : [];
    if (devs.indexOf(dev) < 0) {
      if (devs.length >= 2) return {ok: false, error: 'other'};
      stuSheet_().getRange(me.row, 9).setValue(devs.concat([dev]).join(','));
    }
    return {ok: true, name: me.name, cls: me.cls};
  } finally {
    lock.releaseLock();
  }
}
function delStudent_(b) {
  const s = stuSheet_(), row = Number(b.row) || 0;
  if (row > 1 && String(s.getRange(row, 1).getValue()).trim().toLowerCase() === String(b.oldName || '').trim().toLowerCase()) s.deleteRow(row);
}

/** Adds a student to the Students tab the first time they use the app (same name + class is not added twice). */
function addStudent_(name, cls) {
  name = String(name || '').replace(/\s+/g, ' ').trim().slice(0, 80);
  cls = String(cls || '').trim().slice(0, 40);
  if (name.length < 3) return {ok: false, error: 'name'};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const key = (name + '|' + cls).toLowerCase();
    const have = getStudents_().some(function (x) { return (x.name + '|' + x.cls).toLowerCase() === key; });
    if (!have) stuSheet_().appendRow([name, cls]);
    return {ok: true, added: !have};
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Payments (every 8 sessions) and class sessions ---------- */
function tab_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(header);
    s.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#2350e6').setFontColor('#ffffff');
    s.setFrozenRows(1);
  }
  return s;
}
function readTab_(name, header) {
  return tab_(name, header).getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== ''; });
}
/** "Sat 4:00 pm - 6:00 pm & Tue 5:00 pm - 6:00 pm" (1 to 3 days a week) */
function grpName_(r) {
  return [r[1], r[2], r[3]].map(function (x) { return String(x || '').trim(); }).filter(String).join(' & ');
}
function teacherAction_(b) {
  const real = String(sheet_('Settings').getRange('H8').getDisplayValue() || '').trim();
  if (!real || String(b.pin || '').trim() !== real) return {ok: false, error: 'wrong'};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'pay') tab_('Payments', ['Time', 'Name', 'Class', 'Amount', 'Note']).appendRow([new Date(), String(b.name).slice(0, 80), String(b.cls || '').slice(0, 40), String(b.amount || '').slice(0, 20), String(b.note || '').slice(0, 100)]);
    if (b.action === 'session') {
      const ss_ = tab_('Sessions', ['Time', 'Class', 'Group', 'Count', 'Student']);
      if (!ss_.getRange(1, 5).getValue()) ss_.getRange(1, 1, 1, 5).setValues([['Time', 'Class', 'Group', 'Count', 'Student']]).setFontWeight('bold').setBackground('#2350e6').setFontColor('#ffffff');
      ss_.appendRow([new Date(), String(b.cls || '').slice(0, 40), String(b.group || '').slice(0, 200), Math.min(4, Math.max(1, Number(b.n) || 1)), String(b.name || '').slice(0, 80)]);
    }
    if (b.action === 'student') saveStudent_(b);
    if (b.action === 'newpass') {
      const s = stuSheet_(), row = Number(b.row) || 0;
      if (row > 1 && String(s.getRange(row, 1).getValue()).trim().toLowerCase() === String(b.oldName || '').trim().toLowerCase()) newPass_(s, row);
    }
    if (b.action === 'delstudent') delStudent_(b);
    if (b.action === 'group') {
      const g = tab_('Groups', ['Class', 'Day 1', 'Day 2', 'Day 3', 'Name']);
      const sl = (b.slots || []).slice(0, 3).map(function (x) { return String(x || '').slice(0, 40); });
      while (sl.length < 3) sl.push('');
      if (!g.getRange(1, 5).getValue()) g.getRange(1, 5).setValue('Name').setFontWeight('bold').setBackground('#2350e6').setFontColor('#ffffff');
      g.appendRow([String(b.cls || '').slice(0, 40)].concat(sl, [String(b.name || '').slice(0, 40)]));
    }
    if (b.action === 'renamegroup') {
      const g = tab_('Groups', ['Class', 'Day 1', 'Day 2', 'Day 3', 'Name']), row = Number(b.row) || 0;
      if (row > 1 && String(g.getRange(row, 1).getDisplayValue()) === String(b.cls) && grpName_(g.getRange(row, 1, 1, 4).getDisplayValues()[0]) === String(b.grp)) g.getRange(row, 5).setValue(String(b.name || '').slice(0, 40));
    }
    if (b.action === 'editgroup') {
      /* change a group's name, grade or days; students and past classes follow the new days */
      const g = tab_('Groups', ['Class', 'Day 1', 'Day 2', 'Day 3', 'Name']), row = Number(b.row) || 0;
      if (row > 1 && String(g.getRange(row, 1).getDisplayValue()) === String(b.cls) && grpName_(g.getRange(row, 1, 1, 4).getDisplayValues()[0]) === String(b.grp)) {
        const sl = (b.slots || []).slice(0, 3).map(function (x) { return String(x || '').slice(0, 40); });
        while (sl.length < 3) sl.push('');
        const ncls = String(b.ncls || b.cls).slice(0, 40);
        g.getRange(row, 1, 1, 5).setValues([[ncls].concat(sl, [String(b.name || '').slice(0, 40)])]);
        const ngrp = grpName_([ncls].concat(sl));
        if (ngrp !== String(b.grp) || ncls !== String(b.cls)) {
          const st = stuSheet_(), v = st.getDataRange().getValues();
          for (let i = 1; i < v.length; i++) {
            if (String(v[i][1]).trim() !== String(b.cls)) continue;
            const parts = String(v[i][2] || '').split(/\s*\+\s*/);
            if (parts.indexOf(String(b.grp)) < 0) continue;
            st.getRange(i + 1, 2, 1, 2).setValues([[ncls, parts.map(function (p) { return p === String(b.grp) ? ngrp : p; }).join(' + ')]]);
          }
          const se = tab_('Sessions', ['Time', 'Class', 'Group', 'Count', 'Student']), sv = se.getDataRange().getValues();
          for (let i = 1; i < sv.length; i++) if (String(sv[i][1]) === String(b.cls) && String(sv[i][2]) === String(b.grp)) se.getRange(i + 1, 2, 1, 2).setValues([[ncls, ngrp]]);
        }
      }
    }
    if (b.action === 'delgroup') {
      const g = tab_('Groups', ['Class', 'Day 1', 'Day 2', 'Day 3', 'Name']), row = Number(b.row) || 0;
      if (row > 1 && String(g.getRange(row, 1).getDisplayValue()) === String(b.cls) && grpName_(g.getRange(row, 1, 1, 4).getDisplayValues()[0]) === String(b.grp)) g.deleteRow(row);
    }
    if (b.action === 'attend') {
      /* one session for the group + one attendance row per student */
      const now = new Date(), cls = String(b.cls || '').slice(0, 40), grp = String(b.group || '').slice(0, 200);
      tab_('Sessions', ['Time', 'Class', 'Group', 'Count', 'Student']).appendRow([now, cls, grp, Math.min(4, Math.max(1, Number(b.n) || 1)), '']);
      const rows = (b.list || []).slice(0, 300).map(function (x) { return [now, cls, grp, String(x.name || '').slice(0, 80), x.present ? 'Present' : 'Absent', String(x.note || '').slice(0, 300)]; });
      const at = tab_('Attendance', ['Time', 'Class', 'Group', 'Name', 'Status', 'Note']);
      if (rows.length) at.getRange(at.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
    }
  } finally {
    lock.releaseLock();
  }
  return {ok: true};
}
