/**
 * SSM Polytechnic College, Tirur – Mechanical Engineering
 * Subject-wise attendance app for staff (Google Apps Script web app).
 * Data lives in the Google Sheet "Mechanical Attendance – Data" (hodmechanical Drive).
 */
const SHEET_ID = '1f1nObxecQ8llKxa9MhbOpiv2Uyaj5klRVwGgLEKJ6dw';
const TZ = 'Asia/Kolkata';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SSM Mech Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function rows_(name) {
  const sh = ss_().getSheetByName(name);
  const v = sh.getDataRange().getDisplayValues();
  const head = v.shift();
  return v.filter(r => r.join('').trim() !== '').map(r => {
    const o = {}; head.forEach((h, i) => o[h] = (r[i] || '').toString().trim()); return o;
  });
}

function settings_() {
  const s = {};
  rows_('Settings').forEach(r => s[r['Setting']] = r['Value']);
  return {
    min: Number(s['Minimum attendance %']) || 75,
    classes: (s['Classes'] || 'MS2,MS4,MS6').split(',').map(x => x.trim()).filter(String),
    message: s['WhatsApp message'] || 'Dear Parent, your ward {name} was absent for {subject} on {date}.'
  };
}

function teacherName_(email) {
  if (!email) return '';
  return email.split('@')[0].replace(/[._]/g, ' ').replace(/\b\w/g, c => c.toUpperCase());
}

/** Everything the app needs when it opens. */
function getInit() {
  const email = Session.getActiveUser().getEmail();
  const st = settings_();
  const students = rows_('Students').map(r => ({
    cls: r['Class'], roll: r['Roll No'], reg: r['Register No'], name: r['Name'],
    parent: r['Parent Name'], phone: r['Parent WhatsApp'], mobile: r['Student Mobile']
  }));
  const subjects = rows_('Subjects').map(r => ({ cls: r['Class'], subject: r['Subject'], teacher: r['Teacher'] }));
  return {
    email: email, teacher: teacherName_(email), today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    classes: st.classes, min: st.min, message: st.message, students: students, subjects: subjects
  };
}

/** Attendance already saved for one class period, so a teacher can correct it. */
function getSession(date, cls, subject, period) {
  const id = [date, cls, subject, period].join('|');
  const absent = rows_('Attendance').filter(r => r['Session ID'] === id && r['Status'] === 'A').map(r => r['Register No'] || r['Name']);
  const saved = rows_('Attendance').some(r => r['Session ID'] === id);
  return { saved: saved, absent: absent };
}

/** Save one class period. p = {date, cls, subject, period, absent:[key...]} */
function saveAttendance(p) {
  if (!p || !p.date || !p.cls || !p.subject || !p.period) throw new Error('Choose date, class, subject and period.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const email = Session.getActiveUser().getEmail();
    const teacher = teacherName_(email) || 'Staff';
    const sh = ss_().getSheetByName('Attendance');
    const id = [p.date, p.cls, p.subject, p.period].join('|');
    // Remove an earlier save of the same period (re-saving corrects it).
    const found = sh.createTextFinder(id).matchEntireCell(true).findAll().map(r => r.getRow()).sort((a, b) => b - a);
    found.forEach(r => sh.deleteRow(r));
    const absent = new Set(p.absent || []);
    const list = rows_('Students').filter(r => r['Class'] === p.cls);
    const now = new Date();
    const out = list.map(r => {
      const key = r['Register No'] || r['Name'];
      return [now, p.date, p.cls, p.subject, String(p.period), teacher + (email ? ' <' + email + '>' : ''), r['Register No'], r['Name'], absent.has(key) ? 'A' : 'P', id];
    });
    if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, out[0].length).setValues(out);
    return { saved: out.length, absentCount: absent.size, teacher: teacher };
  } finally { lock.releaseLock(); }
}

/** Attendance report for a class: per student, overall and per subject. */
function getReport(cls) {
  const st = settings_();
  const att = rows_('Attendance').filter(r => r['Class'] === cls);
  const studs = rows_('Students').filter(r => r['Class'] === cls);
  const subjects = [...new Set(att.map(r => r['Subject']))].sort();
  const sessions = {};
  att.forEach(r => { sessions[r['Subject']] = sessions[r['Subject']] || new Set(); sessions[r['Subject']].add(r['Session ID']); });
  const by = {};
  att.forEach(r => {
    const k = r['Register No'] || r['Name'];
    by[k] = by[k] || { total: 0, present: 0, sub: {} };
    const s = by[k].sub[r['Subject']] = by[k].sub[r['Subject']] || { total: 0, present: 0 };
    by[k].total++; s.total++;
    if (r['Status'] === 'P') { by[k].present++; s.present++; }
  });
  const pct = (a, b) => b ? Math.round(a * 1000 / b) / 10 : null;
  const students = studs.map(r => {
    const k = r['Register No'] || r['Name'], d = by[k] || { total: 0, present: 0, sub: {} };
    const sub = {}; subjects.forEach(s => { const x = d.sub[s]; sub[s] = x ? pct(x.present, x.total) : null; });
    return { roll: r['Roll No'], reg: r['Register No'], name: r['Name'], phone: r['Parent WhatsApp'], total: d.total, present: d.present, pct: pct(d.present, d.total), sub: sub };
  });
  const classes = {}; subjects.forEach(s => classes[s] = sessions[s].size);
  return { cls: cls, min: st.min, subjects: subjects, classesHeld: classes, students: students };
}
