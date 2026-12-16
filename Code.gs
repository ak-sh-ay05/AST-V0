/**
 * Student Attendance & Training Session Management System
 * Google Apps Script backend (v3.1 - attendance-first workflow).
 *
 * Deploy settings that this code assumes (see README.md):
 *   Execute as:      Me (the deploying owner)
 *   Who has access:  Anyone within your Google Workspace domain
 * Users are then identified with Session.getActiveUser().getEmail() and
 * authorised against the "Users" sheet on every server call.
 *
 * Data model
 *   Nine core tabs: Centres, Programs, Trainers, Batches, Students,
 *   SyllabusMaster, AttendanceRecords, LectureSessions, LectureTopics.
 *   Two system tabs added for security: Users (roles) and AuditLog.
 *
 * Business rules
 *   - Attendance is Present or Absent. The day's attendance is entered once per
 *     date + batch + student with no time slot. Each lecture (time slot) then keeps
 *     its own copy, which starts from the day's attendance and can be corrected,
 *     so date + batch + time slot + student is unique.
 *   - Lecture / syllabus data is stored once per batch per time slot:
 *     date + batch + time slot is unique, with many topics attached.
 *   - With APP.LOCK_SAVED_LECTURES, a saved lecture is locked: it cannot be saved again
 *     and its attendance cannot be changed. Correcting the day's attendance later only
 *     changes lectures that are not saved yet.
 *   - The Dashboard counts only the attendance of lectures whose topics are saved, and
 *     its syllabus figures cover only the subjects in APP.SYLLABUS_DASHBOARD_SUBJECTS.
 *   - v3 workflow: attendance is entered first. When the lecture is recorded,
 *     the saved attendance for that batch/date is shown automatically and
 *     checked for problems. Corrections made on the lecture page are saved
 *     together with the lecture in one locked operation (all or nothing).
 *
 * v3.1 changes
 *   - Day's attendance corrections flow through to that day's lecture copies.
 *   - Viewer with a blank CentreIDs cell now sees nothing (fail closed). Use * for all centres.
 *   - Users with a blank ActiveStatus are treated as Active (same as every other tab).
 *   - clearMasterCache() can only be run by the owner from the editor.
 *   - Students tab has a Gender column (M / F).
 *
 * v3.2 changes
 *   - Custom lecture times, Holidays tab, Anomalies tab, Quick view data (getTodayStatus, weekly trend).
 *   - Saved lectures are locked; Dashboard counts only lectures with topics saved.
 *
 * v3.3 changes
 *   - Analysis Dashboard (Quick view): getDashboardExtras() gives attendance per time slot and
 *     students absent APP.ABSENCE_STREAK_DAYS+ lecture days in a row.
 *   - Syllabus pace uses APP.SYLLABUS_TERM (and SYLLABUS_TERM_BY_PROGRAM), sent to the page in config.
 *   - Sign-in is limited to APP.ALLOWED_EMAIL_DOMAINS (@teachedu.in), checked on every server call;
 *     runDataCheck() lists Users / Trainers e-mails outside the domain.
 */

const APP = {
  TIMEZONE: 'Asia/Kolkata',
  TITLE: 'Student Attendance & Training Sessions',

  // Branding shown in the app header. ORG_NAME appears next to the TEACH logo.
  // The TEACH logo is built into Index.html. LOGO_URL (a public https image link) replaces it if set.
  ORG_NAME: 'Training and Educational Centre for Hearing Impaired',
  LOGO_URL: '',

  // Only Google accounts ending with one of these domains can sign in, even if listed in the Users tab.
  // Leave the list empty ([]) to allow any account that is in the Users tab.
  ALLOWED_EMAIL_DOMAINS: ['teachedu.in'],

  // Trainers may only create/edit records up to this many days in the past.
  // Admins are not limited. Set to 0 to remove the limit for everyone.
  TRAINER_EDIT_WINDOW_DAYS: 7,

  // true = saveLecture() is refused until EVERY active student in the batch has
  // an attendance status for that date (either already saved, or marked on the
  // lecture page in the same save). Set to false to allow lectures without attendance.
  REQUIRE_ATTENDANCE_BEFORE_LECTURE: true,

  // Lecture time slots shown in the app. Each slot is a separate lecture with its own
  // attendance. Edit this list to change the slots.
  TIME_SLOTS: ['1:00 PM - 2:30 PM', '3:00 PM - 4:30 PM', '4:30 PM - 5:30 PM'],

  // true = trainers can also pick "Custom time..." and enter any From and To time
  // (saved as e.g. "10:15 AM - 11:00 AM"). false = only the TIME_SLOTS above.
  ALLOW_CUSTOM_TIME_SLOTS: true,

  // Anomalies tab: days that are expected to have attendance (0 = Sunday ... 6 = Saturday).
  // Dates listed in the Holidays tab are never flagged.
  WORKING_WEEKDAYS: [1, 2, 3, 4, 5, 6],
  // Days before this date are never flagged (set it to the day you started using the app).
  ANOMALY_START_DATE: '2026-12-01',
  MAX_ANOMALY_DAYS: 92,
  // true = the Anomalies tab lists only missed lecture entries (no lecture recorded for a batch,
  // attendance with no lecture, or a lecture saved without topics). Attendance-only problems are not listed.
  ANOMALY_LECTURE_ONLY: true,

  // true = once a lecture is saved for a date + batch + time slot, that lecture is locked:
  // no second entry, and its attendance cannot be changed (not even by the day's attendance).
  // To unlock one, an admin deletes its row in the LectureSessions tab.
  LOCK_SAVED_LECTURES: true,

  // Dashboard > Syllabus: the subjects whose completion is shown, per program (by ProgramName),
  // in this order. Subjects not listed (PTM, Guest lecture, ...) are left out of the syllabus figures.
  // A program that is not listed here shows all of its subjects.
  SYLLABUS_DASHBOARD_SUBJECTS: {
    'PY':   ['Basic Computer', 'Basic Math', 'Book Reading', 'EDP', 'General Knowledge', 'SSC English'],
    'FYJC': ['Accounts', 'Basic Computer', 'Book Reading', 'EDP', 'Economics', 'IT', 'OCM', 'SP'],
    'SYJC': ['Accounts', 'Basic Computer', 'Book Reading', 'EDP', 'Economics', 'IT', 'OCM', 'SP', 'English']
  },

  // Dashboard > Syllabus pace: the term in which each subject's topics should be finished (YYYY-MM-DD).
  // The Dashboard compares the topics completed with how far through the term we are.
  // SYLLABUS_TERM_BY_PROGRAM can give a program (by ProgramName) its own dates, e.g. 'SYJC': { start: '2026-06-15', end: '2027-01-31' }.
  SYLLABUS_TERM: { start: '2026-06-15', end: '2027-02-28' },
  SYLLABUS_TERM_BY_PROGRAM: {},

  // Dashboard: students absent on this many lecture days in a row (or more) are listed.
  ABSENCE_STREAK_DAYS: 3,

  // The monthly dashboard flags classes and subjects below this attendance %.
  LOW_ATTENDANCE_PERCENT: 75,

  // Master tabs (Users, Centres, Programs, Trainers, Batches, Students, SyllabusMaster) are
  // cached for this many seconds to make sign-in fast. Edits to them show within this time.
  MASTER_CACHE_SECONDS: 60,

  LOCK_WAIT_MS: 20000,
  MAX_REPORT_ROWS: 10000,
  MAX_ATTENDANCE_PER_SUBMIT: 500,
  MAX_TOPICS_PER_SESSION: 100,
  MAX_TEXT_LENGTH: 500,
  MAX_LONG_TEXT_LENGTH: 1000, // subtopics covered, topic remarks and general lecture remarks

  // Academic year runs from this month (6 = June), e.g. 12 Oct 2026 falls in "2026-27".
  ACADEMIC_YEAR_START_MONTH: 6,

  ROLES: ['Admin', 'Trainer', 'Viewer'],
  ATTENDANCE_STATUSES: ['Present', 'Absent'],
  COMPLETION_STATUSES: ['Introduced', 'In Progress', 'Completed'],
  GENDERS: ['M', 'F'],

  SHEETS: {
    Centres: ['CentreID', 'CentreName', 'ActiveStatus'],
    Programs: ['ProgramID', 'ProgramName', 'ActiveStatus'],
    Trainers: ['TrainerID', 'TrainerName', 'Email', 'CentreID', 'ActiveStatus'],
    Batches: ['BatchID', 'BatchName', 'CentreID', 'ProgramID', 'TrainerID', 'ActiveStatus'],
    Students: ['StudentID', 'StudentName', 'CentreID', 'ProgramID', 'BatchID', 'ActiveStatus', 'Gender'],
    SyllabusMaster: ['TopicID', 'ProgramID', 'ModuleName', 'TopicName', 'ActiveStatus'],
    AttendanceRecords: ['AttendanceID', 'SessionDate', 'CentreID', 'ProgramID', 'BatchID', 'StudentID', 'StudentName', 'AttendanceStatus', 'Remarks', 'TrainerID', 'CreatedAt', 'UpdatedAt', 'TimeSlot', 'RecordedBy'],
    LectureSessions: ['SessionID', 'SessionDate', 'CentreID', 'ProgramID', 'BatchID', 'TrainerID', 'GeneralRemarks', 'CreatedAt', 'UpdatedAt', 'TimeSlot', 'AcademicYear', 'RecordedBy'],
    LectureTopics: ['LectureTopicID', 'SessionID', 'TopicID', 'ModuleName', 'TopicName', 'CompletionStatus', 'DurationMinutes', 'TopicRemarks', 'Subtopics'],
    // Holidays: no attendance is expected on these dates. Leave CentreID blank for every centre.
    Holidays: ['Date', 'HolidayName', 'CentreID'],
    // System tabs
    Users: ['Email', 'FullName', 'Role', 'TrainerID', 'CentreIDs', 'ActiveStatus'],
    AuditLog: ['AuditID', 'Timestamp', 'UserEmail', 'UserRole', 'Action', 'EntityType', 'EntityID', 'BatchID', 'SessionDate', 'Summary', 'Details']
  },
  NUMERIC_COLUMNS: { LectureTopics: ['DurationMinutes'] },
  ACTIVE_VALIDATION_SHEETS: ['Centres', 'Programs', 'Trainers', 'Batches', 'Students', 'SyllabusMaster', 'Users']
};

/* ------------------------------------------------------------------ */
/* Web app entry point                                                */
/* ------------------------------------------------------------------ */

function doGet() {
  let user;
  try {
    user = getCurrentUser_();
  } catch (err) {
    return messagePage_('Setup required', String((err && err.message) || err));
  }
  if (!user) {
    const email = String(Session.getActiveUser().getEmail() || '').trim();
    if (email && !isAllowedEmail_(email)) {
      return messagePage_('Use your school account',
        'You are signed in as ' + email + '. Sign in with your ' + allowedDomainsText_() +
        ' Google account to use this application (switch account in the top-right corner of Google).');
    }
    return messagePage_('Access denied',
      'This Google account is not authorised to use this application. ' +
      'Ask an administrator to add your email address to the Users tab.');
  }
  // Send the signed-in user's data inside the page, so the browser does not need a
  // second round trip ("Signing in...") before it can show anything.
  let bootJson = 'null';
  try {
    bootJson = JSON.stringify(buildBootstrap_(user))
      .replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  } catch (err) {
    bootJson = 'null'; // the page falls back to fetching it
  }
  const page = HtmlService.createTemplateFromFile('Index');
  page.bootJson = bootJson;
  return page.evaluate()
    .setTitle(APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function messagePage_(title, message) {
  const html = '<!DOCTYPE html><html><head><base target="_top"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>body{font-family:Arial,sans-serif;background:linear-gradient(160deg,#fff8f3,#fde8db);color:#1f2933;display:flex;min-height:100vh;align-items:center;justify-content:center;margin:0;padding:20px}' +
    '.box{max-width:480px;background:#fff;border-radius:20px;padding:30px;box-shadow:0 6px 26px rgba(201,66,42,.1)}h1{font-size:21px;margin:0 0 10px;color:#ef5b3c}p{line-height:1.5;margin:0;color:#475569}</style></head>' +
    '<body><div class="box"><h1>' + escapeHtml_(title) + '</h1><p>' + escapeHtml_(message) + '</p></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function escapeHtml_(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

/* ------------------------------------------------------------------ */
/* One-time setup (run from the Apps Script editor by the owner)      */
/* ------------------------------------------------------------------ */

function setupDatabase() {
  requireOwnerContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open Apps Script from the Google Spreadsheet you want to use (Extensions > Apps Script).');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(APP.TIMEZONE);

  const report = [];
  Object.keys(APP.SHEETS).forEach(function (name) {
    const headers = APP.SHEETS[name];
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      report.push('Created tab: ' + name);
    }
    if (sh.getMaxColumns() < headers.length) {
      sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
    }
    if (sh.getMaxRows() < 2) sh.insertRowAfter(1);

    const current = sh.getRange(1, 1, 1, headers.length).getValues()[0].map(function (v) { return String(v).trim(); });
    const isBlank = current.every(function (v) { return !v; });
    if (isBlank) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else if (addMissingHeaders_(sh, headers, current)) {
      report.push('Added new column(s) to ' + name + ': ' + headers.filter(function (h, i) { return !current[i]; }).join(', '));
    } else {
      const wrong = headers.filter(function (h, i) { return current[i] !== h; });
      if (wrong.length) {
        report.push('WARNING: ' + name + ' header row differs from the expected headers (' + headers.join(', ') +
          '). Existing data was left untouched; fix the header row manually.');
      }
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e8eef8').setWrap(true);

    // Plain-text format keeps IDs such as "001" and dates such as 2026-10-12 exactly as typed.
    const dataRows = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(2, 1, dataRows, headers.length).setNumberFormat('@');
    (APP.NUMERIC_COLUMNS[name] || []).forEach(function (col) {
      sh.getRange(2, headers.indexOf(col) + 1, dataRows, 1).setNumberFormat('0');
    });

    if (APP.ACTIVE_VALIDATION_SHEETS.indexOf(name) >= 0) {
      addListValidation_(sh, headers.indexOf('ActiveStatus') + 1, dataRows, ['Active', 'Inactive']);
    }
    if (name === 'Users') addListValidation_(sh, headers.indexOf('Role') + 1, dataRows, APP.ROLES);
    if (name === 'Students') addListValidation_(sh, headers.indexOf('Gender') + 1, dataRows, APP.GENDERS);
    if (name === 'Holidays') { // a real date picker in the Date column
      sh.getRange(2, 1, dataRows, 1).setNumberFormat('yyyy-mm-dd')
        .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    }
    sh.autoResizeColumns(1, headers.length);
  });

  report.push(seedFirstAdmin_(ss));
  report.push(protectAuditLog_(ss));
  report.push(clearMasterCache_());
  report.push('Database setup complete (9 core tabs + Holidays + Users + AuditLog). Existing data has not been deleted.');
  return report.join('\n');
}

function addListValidation_(sh, col, rows, values) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
  sh.getRange(2, col, rows, 1).setDataValidation(rule);
}

/**
 * Newer versions add columns at the END of a tab (e.g. TimeSlot on LectureSessions).
 * If the existing headers match and only trailing headers are blank, fill them in.
 * Returns true when headers were added. Existing data is never moved.
 */
function addMissingHeaders_(sh, headers, current) {
  const firstBlank = current.findIndex(function (v) { return !v; });
  if (firstBlank < 0) return false;
  const prefixOk = headers.slice(0, firstBlank).every(function (h, i) { return current[i] === h; });
  const restBlank = current.slice(firstBlank).every(function (v) { return !v; });
  if (!prefixOk || !restBlank) return false;
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  const width = headers.length - firstBlank;
  sh.getRange(1, firstBlank + 1, 1, width).setValues([headers.slice(firstBlank)])
    .setFontWeight('bold').setBackground('#e8eef8').setWrap(true);
  sh.getRange(2, firstBlank + 1, Math.max(sh.getMaxRows() - 1, 1), width).setNumberFormat('@');
  return true;
}

/** Adds any missing trailing columns to a tab at run time, so an upgrade works even before setupDatabase() is re-run. */
function ensureColumns_(sh, name) {
  const headers = APP.SHEETS[name];
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  const current = sh.getRange(1, 1, 1, headers.length).getValues()[0].map(function (v) { return String(v).trim(); });
  addMissingHeaders_(sh, headers, current);
}

function seedFirstAdmin_(ss) {
  const sh = ss.getSheetByName('Users');
  if (sh.getLastRow() >= 2) return 'Users tab already has entries; no admin was added.';
  const email = String(Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) return 'WARNING: could not detect your email. Add yourself manually to the Users tab with Role = Admin.';
  sh.getRange(2, 1, 1, 6).setValues([[email, 'Administrator', 'Admin', '', '', 'Active']]);
  return 'Added ' + email + ' to the Users tab as Admin.';
}

function protectAuditLog_(ss) {
  try {
    const sh = ss.getSheetByName('AuditLog');
    if (sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) return 'AuditLog protection already in place.';
    const p = sh.protect().setDescription('Audit trail - written only by the application');
    const me = Session.getEffectiveUser();
    p.addEditor(me);
    p.getEditors().forEach(function (u) { if (u.getEmail() !== me.getEmail()) p.removeEditor(u); });
    if (p.canDomainEdit()) p.setDomainEdit(false);
    return 'AuditLog tab protected so only you can edit it.';
  } catch (err) {
    return 'NOTE: could not protect the AuditLog tab automatically (' + err.message + '). Protect it manually via Data > Protect sheets and ranges.';
  }
}

/** The setup helpers are public functions, so block them from the browser. */
function requireOwnerContext_() {
  const eff = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const act = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!eff || eff !== act) throw new Error('This function can only be run from the Apps Script editor by the script owner.');
}

/* ------------------------------------------------------------------ */
/* Spreadsheet access helpers                                         */
/* ------------------------------------------------------------------ */

// Opened once per request (opening the spreadsheet is the slowest step).
let SS_MEMO_ = null;
function getSpreadsheet_() {
  if (SS_MEMO_) return SS_MEMO_;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return (SS_MEMO_ = SpreadsheetApp.openById(id));
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error('Spreadsheet not configured. Run setupDatabase() from the bound spreadsheet.');
  return (SS_MEMO_ = active);
}

function getSheet_(name) {
  const sh = getSpreadsheet_().getSheetByName(name);
  if (!sh) throw new Error('Missing sheet: ' + name + '. Run setupDatabase().');
  return sh;
}

function cellValue_(v) {
  if (v instanceof Date) {
    const s = Utilities.formatDate(v, APP.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    return s.slice(-9) === ' 00:00:00' ? s.slice(0, 10) : s;
  }
  return v;
}

/**
 * Master tabs are only changed by hand in the spreadsheet, never by the app, so they are
 * read once per request and kept for APP.MASTER_CACHE_SECONDS between requests.
 */
const MASTER_TABS_ = ['Users', 'Centres', 'Programs', 'Trainers', 'Batches', 'Students', 'SyllabusMaster', 'Holidays'];
const DATA_MEMO_ = {};

/** Returns an array of objects keyed by header. Dates are returned as text. */
function getSheetData_(name) {
  const master = MASTER_TABS_.indexOf(name) >= 0;
  if (master) {
    if (DATA_MEMO_[name]) return DATA_MEMO_[name].slice();
    try {
      const hit = CacheService.getScriptCache().get('tab:' + name);
      if (hit) { DATA_MEMO_[name] = JSON.parse(hit); return DATA_MEMO_[name].slice(); }
    } catch (err) { /* cache unavailable: read the sheet */ }
  }
  const sh = getSheet_(name);
  const values = sh.getDataRange().getValues();
  const rows = values.length < 2 ? [] : (function () {
    const headers = values[0].map(String);
    return values.slice(1)
      .filter(function (row) { return row.some(function (v) { return v !== '' && v !== null; }); })
      .map(function (row) {
        const obj = {};
        headers.forEach(function (h, i) { obj[h] = cellValue_(row[i]); });
        return obj;
      });
  })();
  if (master) {
    DATA_MEMO_[name] = rows;
    try {
      const json = JSON.stringify(rows);
      if (json.length < 95000) CacheService.getScriptCache().put('tab:' + name, json, APP.MASTER_CACHE_SECONDS);
    } catch (err) { /* too large or cache unavailable: fine */ }
    return rows.slice();
  }
  return rows;
}

/**
 * Clears the shared master-tab cache. Run it from the Apps Script editor after editing
 * master tabs if you need the change immediately. Owner only (blocked from the browser).
 */
function clearMasterCache() {
  requireOwnerContext_();
  return clearMasterCache_();
}

function clearMasterCache_() {
  try { CacheService.getScriptCache().removeAll(MASTER_TABS_.map(function (n) { return 'tab:' + n; })); } catch (err) {}
  Object.keys(DATA_MEMO_).forEach(function (k) { delete DATA_MEMO_[k]; });
  return 'Master data cache cleared.';
}

/** Raw 2-D data rows (no header), exactly APP.SHEETS[name].length columns wide. */
function readRows_(sh, width) {
  const last = sh.getLastRow();
  return last >= 2 ? sh.getRange(2, 1, last - 1, width).getValues() : [];
}

function appendRows_(sh, rows) {
  if (!rows.length) return;
  const start = sh.getLastRow() + 1;
  const needed = start + rows.length - 1;
  if (needed > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), needed - sh.getMaxRows() + 200);
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function str_(v) { return v === null || v === undefined ? '' : String(v); }

function active_(rows) {
  return rows.filter(function (r) { return str_(r.ActiveStatus || 'Active').trim().toLowerCase() === 'active'; });
}

function pick_(rows, fields) {
  return rows.map(function (r) {
    const o = {};
    fields.forEach(function (f) { o[f] = str_(r[f]); });
    return o;
  });
}

function stamp_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, APP.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  return str_(v);
}

function nowStamp_() { return Utilities.formatDate(new Date(), APP.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'); }
function todayStr_() { return Utilities.formatDate(new Date(), APP.TIMEZONE, 'yyyy-MM-dd'); }

function isValidDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
}

function daysBetween_(a, b) {
  return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);
}

function normalizeDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, APP.TIMEZONE, 'yyyy-MM-dd');
  const s = str_(v);
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  return isNaN(d.getTime()) ? s : Utilities.formatDate(d, APP.TIMEZONE, 'yyyy-MM-dd');
}

function requireValue_(v, label) {
  if (v === undefined || v === null || String(v).trim() === '') throw new Error(label + ' is required.');
}

function cleanText_(v) {
  return str_(v).trim().slice(0, APP.MAX_TEXT_LENGTH);
}

function cleanLong_(v) {
  return str_(v).trim().slice(0, APP.MAX_LONG_TEXT_LENGTH);
}

/** Academic year for a YYYY-MM-DD date, e.g. "2026-27". */
function academicYearFor_(date) {
  const y = Number(date.slice(0, 4)), m = Number(date.slice(5, 7));
  const start = m >= APP.ACADEMIC_YEAR_START_MONTH ? y : y - 1;
  return start + '-' + ('0' + ((start + 1) % 100)).slice(-2);
}

/** Validates an academic year such as "2026-27"; blank means the year the date falls in. */
function academicYear_(v, date) {
  const s = str_(v).trim();
  if (!s) return academicYearFor_(date);
  const m = /^(\d{4})-(\d{2})$/.exec(s);
  if (!m || (Number(m[1]) + 1) % 100 !== Number(m[2])) throw new Error('Academic year must look like 2026-27.');
  return s;
}

function attendanceKey_(date, batchId, slot, studentId) {
  return [date, str_(batchId), str_(slot).trim(), str_(studentId)].join('|');
}

/** Returns the validated time slot, or '' when it is blank and optional. */
function timeSlot_(v, optional) {
  const s = str_(v).trim().replace(/\s+/g, ' ');
  if (!s && optional) return '';
  if (APP.TIME_SLOTS.indexOf(s) >= 0) return s;
  if (APP.ALLOW_CUSTOM_TIME_SLOTS) {
    const r = slotRange_(s);
    if (r && r[1] > r[0]) return s;
    if (r) throw new Error('The lecture end time must be after the start time.');
  }
  throw new Error('Select a valid lecture time slot (' + APP.TIME_SLOTS.join(', ') +
    (APP.ALLOW_CUSTOM_TIME_SLOTS ? ', or a custom time such as 10:15 AM - 11:00 AM' : '') + ').');
}

/** Minutes after midnight for "h:mm AM", or null. */
function clockMinutes_(t) {
  const m = /^(1[0-2]|[1-9]):([0-5]\d) (AM|PM)$/.exec(str_(t).trim());
  if (!m) return null;
  return (Number(m[1]) % 12 + (m[3] === 'PM' ? 12 : 0)) * 60 + Number(m[2]);
}

/** [start, end] in minutes for a slot like "1:00 PM - 2:30 PM", or null if it is not in that format. */
function slotRange_(s) {
  const parts = str_(s).split(' - ');
  if (parts.length !== 2) return null;
  const a = clockMinutes_(parts[0]), b = clockMinutes_(parts[1]);
  return a === null || b === null ? null : [a, b];
}

/** Sort key: slots appear in order of their start time (blank or unreadable slots last). */
function slotOrder_(s) {
  const r = slotRange_(str_(s).trim());
  return r ? r[0] : 9999;
}

/* ------------------------------------------------------------------ */
/* Authentication, roles and scope                                    */
/* ------------------------------------------------------------------ */

/** True when the e-mail ends with @ + one of APP.ALLOWED_EMAIL_DOMAINS (or the list is empty). */
function isAllowedEmail_(email) {
  const list = (APP.ALLOWED_EMAIL_DOMAINS || []).map(function (d) { return str_(d).trim().toLowerCase().replace(/^@/, ''); }).filter(Boolean);
  if (!list.length) return true;
  const e = str_(email).trim().toLowerCase(), at = e.lastIndexOf('@');
  return at > 0 && list.indexOf(e.slice(at + 1)) >= 0;
}
function allowedDomainsText_() {
  return (APP.ALLOWED_EMAIL_DOMAINS || []).map(function (d) { return '@' + str_(d).trim().replace(/^@/, ''); }).join(' or ');
}

function getCurrentUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) return null; // fail closed: identity unavailable
  if (!isAllowedEmail_(email)) return null; // not a @teachedu.in (APP.ALLOWED_EMAIL_DOMAINS) account
  // A blank ActiveStatus counts as Active, the same as in every other tab.
  const row = active_(getSheetData_('Users')).find(function (u) {
    return str_(u.Email).trim().toLowerCase() === email;
  });
  if (!row) return null;
  const role = str_(row.Role).trim();
  if (APP.ROLES.indexOf(role) < 0) return null;
  let trainerId = str_(row.TrainerID).trim();
  if (role === 'Trainer' && !trainerId) {
    const t = active_(getSheetData_('Trainers')).find(function (x) { return str_(x.Email).trim().toLowerCase() === email; });
    if (t) trainerId = str_(t.TrainerID).trim();
  }
  return {
    email: email,
    name: str_(row.FullName).trim() || email,
    role: role,
    trainerId: trainerId,
    centreIds: str_(row.CentreIDs).split(/[,;\s]+/).map(function (s) { return s.trim(); }).filter(Boolean)
  };
}

/** True for the CentreIDs entries that mean "every centre". */
function isAllCentres_(c) {
  const s = str_(c).trim().toUpperCase();
  return s === '*' || s === 'ALL';
}

/** need: 'any' | 'report' | 'enter' | 'admin' */
function authorize_(need) {
  const user = getCurrentUser_();
  if (!user) throw new Error('Access denied. Your account is not authorised for this application.');
  const allowed = {
    any: APP.ROLES,
    report: ['Admin', 'Trainer', 'Viewer'],
    enter: ['Admin', 'Trainer'],
    admin: ['Admin']
  }[need] || [];
  if (allowed.indexOf(user.role) < 0) throw new Error('Your role (' + user.role + ') does not permit this action.');
  return user;
}

function canAccessBatch_(user, batch) {
  if (user.role === 'Admin') return true;
  if (user.role === 'Trainer') return !!user.trainerId && str_(batch.TrainerID).trim() === user.trainerId;
  if (user.role === 'Viewer') {
    // Fail closed: a Viewer sees only the centres listed in CentreIDs. Use * (or ALL) for every centre.
    if (user.centreIds.some(isAllCentres_)) return true;
    return user.centreIds.indexOf(str_(batch.CentreID).trim()) >= 0;
  }
  return false;
}

/** Returns function(batchId) -> boolean using ALL batches (including inactive) so history stays visible. */
function scopeFilter_(user) {
  if (user.role === 'Admin') return function () { return true; };
  const ids = new Set(getSheetData_('Batches').filter(function (b) { return canAccessBatch_(user, b); })
    .map(function (b) { return str_(b.BatchID); }));
  return function (batchId) { return ids.has(str_(batchId)); };
}

function assertBatchAccess_(user, batchId) {
  const batch = getSheetData_('Batches').find(function (b) { return str_(b.BatchID) === str_(batchId); });
  if (!batch || !canAccessBatch_(user, batch)) throw new Error('You do not have access to this batch.');
  return batch;
}

function validateSession_(p, user) {
  if (!p) throw new Error('Missing submission data.');
  requireValue_(p.date, 'Session date');
  requireValue_(p.centreId, 'Centre');
  requireValue_(p.programId, 'Program');
  requireValue_(p.batchId, 'Batch');
  if (!isValidDate_(p.date)) throw new Error('Date must be a valid date in YYYY-MM-DD format.');
  const diff = daysBetween_(p.date, todayStr_());
  if (diff < 0) throw new Error('Future dates are not allowed.');
  if (user.role !== 'Admin' && APP.TRAINER_EDIT_WINDOW_DAYS > 0 && diff > APP.TRAINER_EDIT_WINDOW_DAYS) {
    throw new Error('You can only record or edit sessions from the last ' + APP.TRAINER_EDIT_WINDOW_DAYS +
      ' days. Ask an administrator to make older changes.');
  }
  const batch = active_(getSheetData_('Batches')).find(function (b) {
    return str_(b.BatchID) === str_(p.batchId) && str_(b.CentreID) === str_(p.centreId) && str_(b.ProgramID) === str_(p.programId);
  });
  if (!batch) throw new Error('Selected batch does not match the selected centre and program.');
  if (!canAccessBatch_(user, batch)) throw new Error('You are not assigned to this batch.');
  return batch;
}

function resolveTrainerId_(user, batch, requested) {
  if (user.role === 'Trainer') return user.trainerId;
  const req = str_(requested).trim();
  if (req) {
    const ok = active_(getSheetData_('Trainers')).some(function (t) { return str_(t.TrainerID) === req; });
    if (!ok) throw new Error('Selected trainer is not an active trainer.');
    return req;
  }
  return str_(batch.TrainerID).trim();
}

/* ------------------------------------------------------------------ */
/* Locking and audit                                                  */
/* ------------------------------------------------------------------ */

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(APP.LOCK_WAIT_MS)) {
    throw new Error('The system is busy saving another submission. Please wait a few seconds and try again.');
  }
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/** entries: [{action, entityType, entityId, batchId, sessionDate, summary, details}] */
function audit_(user, entries) {
  if (!entries.length) return;
  const ts = nowStamp_();
  const rows = entries.map(function (e) {
    let details = e.details ? JSON.stringify(e.details) : '';
    if (details.length > 45000) details = details.slice(0, 45000) + '...(truncated)';
    return [Utilities.getUuid(), ts, user.email, user.role, e.action, e.entityType, e.entityId || '',
      e.batchId || '', e.sessionDate || '', e.summary || '', details];
  });
  appendRows_(getSheet_('AuditLog'), rows);
}

/* ------------------------------------------------------------------ */
/* Data for the web page                                              */
/* ------------------------------------------------------------------ */

function getBootstrapData() {
  return buildBootstrap_(authorize_('any'));
}

function buildBootstrap_(user) {
  const batches = active_(getSheetData_('Batches')).filter(function (b) { return canAccessBatch_(user, b); });
  const batchIds = new Set(batches.map(function (b) { return str_(b.BatchID); }));
  const students = active_(getSheetData_('Students')).filter(function (s) { return batchIds.has(str_(s.BatchID)); });
  let centres = active_(getSheetData_('Centres'));
  let programs = active_(getSheetData_('Programs'));
  let topics = active_(getSheetData_('SyllabusMaster'));
  let trainers = active_(getSheetData_('Trainers'));
  if (user.role !== 'Admin') {
    const cIds = new Set(batches.map(function (b) { return str_(b.CentreID); }));
    const pIds = new Set(batches.map(function (b) { return str_(b.ProgramID); }));
    centres = centres.filter(function (c) { return cIds.has(str_(c.CentreID)); });
    programs = programs.filter(function (p) { return pIds.has(str_(p.ProgramID)); });
    topics = topics.filter(function (t) { return pIds.has(str_(t.ProgramID)); });
    trainers = user.role === 'Trainer'
      ? trainers.filter(function (t) { return str_(t.TrainerID) === user.trainerId; })
      : [];
  }
  return {
    user: { email: user.email, name: user.name, role: user.role, trainerId: user.trainerId },
    config: {
      editWindowDays: user.role === 'Admin' ? 0 : APP.TRAINER_EDIT_WINDOW_DAYS,
      requireAttendanceBeforeLecture: APP.REQUIRE_ATTENDANCE_BEFORE_LECTURE,
      timeSlots: APP.TIME_SLOTS,
      allowCustomTimeSlots: APP.ALLOW_CUSTOM_TIME_SLOTS,
      academicYearStartMonth: APP.ACADEMIC_YEAR_START_MONTH,
      syllabusTerm: APP.SYLLABUS_TERM,
      syllabusTermByProgram: APP.SYLLABUS_TERM_BY_PROGRAM || {},
      lowAttendancePercent: APP.LOW_ATTENDANCE_PERCENT,
      absenceStreakDays: APP.ABSENCE_STREAK_DAYS,
      orgName: APP.ORG_NAME,
      logoUrl: APP.LOGO_URL
    },
    centres: pick_(centres, ['CentreID', 'CentreName']),
    programs: pick_(programs, ['ProgramID', 'ProgramName']),
    trainers: pick_(trainers, ['TrainerID', 'TrainerName', 'CentreID']), // e-mail addresses are never sent
    batches: pick_(batches, ['BatchID', 'BatchName', 'CentreID', 'ProgramID', 'TrainerID']),
    students: pick_(students, ['StudentID', 'StudentName', 'CentreID', 'ProgramID', 'BatchID', 'Gender']),
    topics: pick_(topics, ['TopicID', 'ProgramID', 'ModuleName', 'TopicName']),
    today: todayStr_()
  };
}

function getDashboardStats() {
  const user = authorize_('any');
  const inScope = scopeFilter_(user);
  const today = todayStr_();
  const counts = { Present: 0, Absent: 0, Late: 0, Excused: 0 };
  getSheetData_('AttendanceRecords').forEach(function (r) {
    if (normalizeDate_(r.SessionDate) === today && !str_(r.TimeSlot).trim() && inScope(r.BatchID) && counts[r.AttendanceStatus] !== undefined) counts[r.AttendanceStatus]++;
  });
  const lectures = new Set(getSheetData_('LectureSessions').filter(function (r) {
    return normalizeDate_(r.SessionDate) === today && inScope(r.BatchID);
  }).map(function (r) { return str_(r.BatchID) + '|' + str_(r.TimeSlot).trim(); })).size;
  return { counts: counts, lectures: lectures };
}

/* ------------------------------------------------------------------ */
/* Attendance (individual, one record per student per batch per date) */
/* ------------------------------------------------------------------ */

/** Active students who belong to the batch (and to its centre and program). */
function batchStudents_(batch) {
  return active_(getSheetData_('Students')).filter(function (s) {
    return str_(s.BatchID) === str_(batch.BatchID) &&
      str_(s.CentreID) === str_(batch.CentreID) &&
      str_(s.ProgramID) === str_(batch.ProgramID);
  });
}

function getAttendanceForBatch(date, batchId, timeSlot) {
  const user = authorize_('report');
  const slot = timeSlot_(timeSlot, true); // '' = the day's attendance
  requireValue_(date, 'Session date');
  requireValue_(batchId, 'Batch');
  if (!isValidDate_(date)) throw new Error('Date must be a valid date in YYYY-MM-DD format.');
  assertBatchAccess_(user, batchId);
  return getSheetData_('AttendanceRecords')
    .filter(function (r) { return normalizeDate_(r.SessionDate) === date && str_(r.BatchID) === str_(batchId) && str_(r.TimeSlot).trim() === slot; })
    .map(function (r) {
      return { StudentID: str_(r.StudentID), AttendanceStatus: str_(r.AttendanceStatus), Remarks: str_(r.Remarks),
        UpdatedAt: stamp_(r.UpdatedAt), RecordedBy: str_(r.RecordedBy) };
    });
}

function checkAttendancePayload_(payload) {
  if (!Array.isArray(payload.records) || payload.records.length === 0) {
    throw new Error('No student attendance records were provided.');
  }
  if (payload.records.length > APP.MAX_ATTENDANCE_PER_SUBMIT) {
    throw new Error('Too many records in one submission (limit ' + APP.MAX_ATTENDANCE_PER_SUBMIT + ').');
  }
}

function saveAttendance(payload) {
  const user = authorize_('enter');
  const batch = validateSession_(payload, user);
  checkAttendancePayload_(payload);
  payload.timeSlot = timeSlot_(payload.timeSlot, true); // '' = the day's attendance (Attendance entry page)
  return withLock_(function () {
    const plan = planAttendance_(user, batch, payload, resolveTrainerId_(user, batch, payload.trainerId));
    plan.apply();
    return plan.result;
  });
}

/** Time slots of one date and batch that already have a saved lecture entry. */
function savedLectureSlots_(date, batchId) {
  const set = new Set();
  getSheetData_('LectureSessions').forEach(function (s) {
    if (normalizeDate_(s.SessionDate) === date && str_(s.BatchID) === str_(batchId)) set.add(str_(s.TimeSlot).trim());
  });
  return set;
}

/**
 * Validates attendance records against the sheet and prepares the writes.
 * Returns {result, apply}. Nothing is written until apply() is called, so a
 * caller can validate several things first and then write them together.
 * Must be called inside withLock_.
 *
 * When the day's attendance (no time slot) is corrected, the lecture copies for the
 * same date, batch and student that still have the OLD day status are corrected too,
 * except lectures that are already saved (locked with APP.LOCK_SAVED_LECTURES).
 * Lecture marks that differ from the old day status were changed on purpose and are kept.
 */
function planAttendance_(user, batch, payload, trainerId) {
  const sh = getSheet_('AttendanceRecords');
  const H = APP.SHEETS.AttendanceRecords;
  ensureColumns_(sh, 'AttendanceRecords'); // adds the TimeSlot column if setupDatabase() was not re-run
  const byId = new Map(batchStudents_(batch).map(function (s) { return [str_(s.StudentID), s]; }));
  const isDaily = !payload.timeSlot;
  // time slots of this date and batch whose lecture is already saved (locked)
  const locked = APP.LOCK_SAVED_LECTURES ? savedLectureSlots_(payload.date, payload.batchId) : new Set();
  if (!isDaily && locked.has(payload.timeSlot)) {
    throw new Error('The ' + payload.timeSlot + ' lecture on ' + payload.date + ' is already saved and locked, so its attendance cannot be changed.');
  }

  const values = readRows_(sh, H.length);
  const rowByKey = new Map();
  const lectureRows = new Map(); // studentId -> row indexes of this date and batch's lecture copies (day's save only)
  values.forEach(function (row, i) {
    const d = normalizeDate_(row[1]);
    rowByKey.set(attendanceKey_(d, row[4], row[12], row[5]), i);
    if (isDaily && str_(row[12]).trim() && d === payload.date && str_(row[4]) === str_(payload.batchId)) {
      const sid = str_(row[5]);
      if (!lectureRows.has(sid)) lectureRows.set(sid, []);
      lectureRows.get(sid).push(i);
    }
  });

  const now = nowStamp_();
  const seen = new Set();
  const updates = [], appends = [], auditEntries = [];
  let unchanged = 0, lectureFixed = 0;

  payload.records.forEach(function (rec) {
    const sid = str_(rec.studentId).trim();
    const student = byId.get(sid);
    if (!student) throw new Error('Student is not active in the selected batch: ' + sid);
    if (seen.has(sid)) throw new Error('Duplicate student in submission: ' + sid);
    seen.add(sid);
    const status = str_(rec.status);
    if (APP.ATTENDANCE_STATUSES.indexOf(status) < 0) throw new Error('Invalid attendance status for student ' + sid);
    const remarks = cleanText_(rec.remarks);
    const idx = rowByKey.get(attendanceKey_(payload.date, payload.batchId, payload.timeSlot, sid));

    if (idx !== undefined) {
      const old = values[idx];
      const oldStatus = str_(old[7]);
      if (oldStatus === status && str_(old[8]) === remarks && str_(old[9]) === trainerId) { unchanged++; return; }
      updates.push({
        rowNumber: idx + 2,
        row: [old[0], payload.date, payload.centreId, payload.programId, payload.batchId, sid,
          student.StudentName, status, remarks, trainerId, stamp_(old[10]) || now, now, payload.timeSlot, user.email]
      });
      auditEntries.push({
        action: 'Update', entityType: 'Attendance', entityId: str_(old[0]), batchId: payload.batchId, sessionDate: payload.date,
        summary: str_(student.StudentName) + ': ' + (oldStatus || '(blank)') + ' -> ' + status,
        details: { studentId: sid, timeSlot: payload.timeSlot, from: { status: oldStatus, remarks: str_(old[8]), trainerId: str_(old[9]) }, to: { status: status, remarks: remarks, trainerId: trainerId } }
      });

      // The day's status changed: correct the lecture copies that were taken from it.
      if (isDaily && oldStatus && oldStatus !== status) {
        (lectureRows.get(sid) || []).forEach(function (li) {
          const lr = values[li];
          if (str_(lr[7]) !== oldStatus) return; // changed on purpose for that lecture: keep it
          if (locked.has(str_(lr[12]).trim())) return; // that lecture is saved and locked: never changed
          const slot = str_(lr[12]).trim();
          updates.push({
            rowNumber: li + 2,
            row: [lr[0], payload.date, lr[2], lr[3], lr[4], sid, lr[6], status, lr[8], lr[9],
              stamp_(lr[10]) || now, now, slot, user.email]
          });
          auditEntries.push({
            action: 'Update', entityType: 'Attendance', entityId: str_(lr[0]), batchId: payload.batchId, sessionDate: payload.date,
            summary: str_(student.StudentName) + ' (' + slot + '): ' + oldStatus + ' -> ' + status + ' (follows the day\'s attendance)',
            details: { studentId: sid, timeSlot: slot, from: { status: oldStatus }, to: { status: status }, reason: 'day attendance corrected' }
          });
          lectureFixed++;
        });
      }
    } else {
      const id = Utilities.getUuid();
      appends.push([id, payload.date, payload.centreId, payload.programId, payload.batchId, sid,
        student.StudentName, status, remarks, trainerId, now, now, payload.timeSlot, user.email]);
      auditEntries.push({
        action: 'Create', entityType: 'Attendance', entityId: id, batchId: payload.batchId, sessionDate: payload.date,
        summary: str_(student.StudentName) + ': ' + status,
        details: { studentId: sid, timeSlot: payload.timeSlot, to: { status: status, remarks: remarks, trainerId: trainerId } }
      });
    }
  });

  const dailyRowsChanged = updates.length - lectureFixed;
  return {
    result: {
      success: true,
      saved: dailyRowsChanged + appends.length + unchanged,
      created: appends.length, updated: dailyRowsChanged, unchanged: unchanged,
      lectureUpdated: lectureFixed,
      message: 'Attendance saved successfully.' +
        (lectureFixed ? ' ' + lectureFixed + ' lecture mark(s) for this day were updated to match.' : '')
    },
    apply: function () {
      updates.forEach(function (u) { sh.getRange(u.rowNumber, 1, 1, H.length).setValues([u.row]); });
      appendRows_(sh, appends);
      audit_(user, auditEntries);
    }
  };
}

/* ------------------------------------------------------------------ */
/* Lecture / syllabus (one session per batch per date per time slot) */
/* ------------------------------------------------------------------ */

/**
 * Everything the lecture page needs for one batch and date: the saved lecture,
 * its topics, and the saved attendance laid out against the batch's active
 * students, with a list of problems found in that attendance.
 */
function getLectureForBatch(date, batchId, timeSlot) {
  const user = authorize_('report');
  requireValue_(date, 'Session date');
  requireValue_(batchId, 'Batch');
  if (!isValidDate_(date)) throw new Error('Date must be a valid date in YYYY-MM-DD format.');
  const batch = assertBatchAccess_(user, batchId);
  const slot = timeSlot_(timeSlot, true);

  // Every lecture already recorded for this batch on this date (one per time slot).
  const daySessions = getSheetData_('LectureSessions').filter(function (s) {
    return normalizeDate_(s.SessionDate) === date && str_(s.BatchID) === str_(batchId);
  });
  // Entries already saved for this slot (each save is a separate entry), oldest first.
  const slotSessions = slot ? daySessions.filter(function (s) { return str_(s.TimeSlot).trim() === slot; })
    .sort(function (a, b) { return stamp_(a.CreatedAt).localeCompare(stamp_(b.CreatedAt)); }) : [];
  const slotIds = new Set(slotSessions.map(function (s) { return str_(s.SessionID); }));
  const topicsBySession = new Map();
  if (slotIds.size) getSheetData_('LectureTopics').forEach(function (t) {
    const sid = str_(t.SessionID);
    if (!slotIds.has(sid)) return;
    if (!topicsBySession.has(sid)) topicsBySession.set(sid, []);
    topicsBySession.get(sid).push({ ModuleName: str_(t.ModuleName), TopicName: str_(t.TopicName),
      CompletionStatus: str_(t.CompletionStatus), Subtopics: str_(t.Subtopics) });
  });

  // Attendance check
  const roster = batchStudents_(batch);
  const rosterIds = new Set(roster.map(function (s) { return str_(s.StudentID); }));
  const summary = { total: 0, Present: 0, Absent: 0, Late: 0, Excused: 0 };
  const byStudent = new Map();
  const issues = [];
  const dayRecords = getSheetData_('AttendanceRecords').filter(function (r) {
    return normalizeDate_(r.SessionDate) === date && str_(r.BatchID) === str_(batchId);
  });
  const daily = new Map(); // the day's attendance (entered without a time slot)
  dayRecords.forEach(function (r) {
    const sid = str_(r.StudentID);
    if (!str_(r.TimeSlot).trim() && !daily.has(sid)) daily.set(sid, r);
  });
  dayRecords.forEach(function (r) {
    if (str_(r.TimeSlot).trim() !== slot) return;
    const sid = str_(r.StudentID), name = str_(r.StudentName) || sid, status = str_(r.AttendanceStatus);
    summary.total++;
    if (summary[status] !== undefined) summary[status]++;
    if (byStudent.has(sid)) {
      issues.push('Duplicate attendance rows for ' + name + ' (' + sid + '). Delete the extra row in the AttendanceRecords tab.');
      return;
    }
    byStudent.set(sid, r);
    if (APP.ATTENDANCE_STATUSES.indexOf(status) < 0) {
      issues.push(name + ' (' + sid + ') has an invalid status "' + status + '". Choose the correct status below.');
    }
    if (!rosterIds.has(sid)) {
      issues.push(name + ' (' + sid + ') has attendance for this date but is no longer an active student of this batch.');
    }
  });

  const valid = function (st) { return APP.ATTENDANCE_STATUSES.indexOf(st) >= 0 ? st : ''; };
  const students = roster.map(function (s) {
    const r = byStudent.get(str_(s.StudentID));
    const d = slot ? daily.get(str_(s.StudentID)) : null;
    return {
      StudentID: str_(s.StudentID), StudentName: str_(s.StudentName),
      AttendanceStatus: r ? valid(str_(r.AttendanceStatus)) : '',
      Remarks: r ? str_(r.Remarks) : '',
      DailyStatus: d ? valid(str_(d.AttendanceStatus)) : '',
      DailyRemarks: d ? str_(d.Remarks) : ''
    };
  });
  const unmarked = students.filter(function (s) { return !s.AttendanceStatus; }).length;
  if (summary.total && unmarked) {
    issues.push(unmarked + ' student(s) in this batch have no attendance status for this lecture.');
  }
  // Lecture attendance that differs from the day's attendance (e.g. left early) - worth a second look.
  students.forEach(function (s) {
    if (s.AttendanceStatus && s.DailyStatus && s.AttendanceStatus !== s.DailyStatus) {
      issues.push(s.StudentName + ' (' + s.StudentID + '): ' + s.DailyStatus + ' in the day\'s attendance, ' + s.AttendanceStatus + ' in this lecture.');
    }
  });

  return {
    session: null, // the form always starts a new entry
    // the lecture for this time slot is saved: show it read-only
    locked: !!(APP.LOCK_SAVED_LECTURES && slot && slotSessions.length),
    progress: syllabusProgress_(batch),
    entries: slotSessions.map(function (s, i) {
      return { Number: i + 1, SessionID: str_(s.SessionID), CreatedAt: stamp_(s.CreatedAt), RecordedBy: str_(s.RecordedBy),
        topics: topicsBySession.get(str_(s.SessionID)) || [] };
    }),
    recordedSlots: Array.from(new Set(daySessions.map(function (s) { return str_(s.TimeSlot).trim(); })))
      .sort(function (a, b) { return slotOrder_(a) - slotOrder_(b); }),
    topics: [],
    attendance: {
      total: summary.total, Present: summary.Present, Absent: summary.Absent, Late: summary.Late, Excused: summary.Excused,
      roster: students,
      dailyTotal: daily.size,
      unmarked: unmarked,
      issues: issues,
      requireComplete: APP.REQUIRE_ATTENDANCE_BEFORE_LECTURE
    }
  };
}

/**
 * Syllabus progress for one batch: for each subject (module) of its program, how many
 * active topics exist and how many the batch has completed (marked "Topic is completed"
 * in any lecture entry).
 */
function syllabusProgress_(batch) {
  const topics = active_(getSheetData_('SyllabusMaster')).filter(function (t) { return str_(t.ProgramID) === str_(batch.ProgramID); });
  const sessionIds = new Set(getSheetData_('LectureSessions').filter(function (s) { return str_(s.BatchID) === str_(batch.BatchID); })
    .map(function (s) { return str_(s.SessionID); }));
  const completed = new Set();
  if (sessionIds.size) getSheetData_('LectureTopics').forEach(function (t) {
    if (sessionIds.has(str_(t.SessionID)) && str_(t.CompletionStatus) === 'Completed') completed.add(str_(t.TopicID));
  });
  const byModule = new Map();
  topics.forEach(function (t) {
    const m = str_(t.ModuleName);
    if (!byModule.has(m)) byModule.set(m, { ModuleName: m, total: 0, completed: 0 });
    const row = byModule.get(m);
    row.total++;
    if (completed.has(str_(t.TopicID))) row.completed++;
  });
  return {
    modules: Array.from(byModule.values()),
    completedTopicIds: Array.from(completed)
  };
}

function checkLecturePayload_(payload) {
  if (!Array.isArray(payload.topics) || payload.topics.length === 0) {
    throw new Error('Add at least one syllabus topic before saving.');
  }
  if (payload.topics.length > APP.MAX_TOPICS_PER_SESSION) {
    throw new Error('Too many topics in one session (limit ' + APP.MAX_TOPICS_PER_SESSION + ').');
  }
}

/**
 * Saves the lecture for a batch and date. payload.records is optional: when the
 * trainer corrects attendance on the lecture page, those corrections arrive here
 * and are saved in the same locked operation. Everything is validated first, so
 * either both the attendance corrections and the lecture are saved, or neither is.
 */
function saveLecture(payload) {
  const user = authorize_('enter');
  const batch = validateSession_(payload, user);
  checkLecturePayload_(payload);
  payload.timeSlot = timeSlot_(payload.timeSlot, false);
  const withAttendance = Array.isArray(payload.records) && payload.records.length > 0;
  if (withAttendance) checkAttendancePayload_(payload);

  return withLock_(function () {
    const trainerId = resolveTrainerId_(user, batch, payload.trainerId);
    const att = withAttendance ? planAttendance_(user, batch, payload, trainerId) : null;
    const lec = planLecture_(user, batch, payload, trainerId);
    if (att) att.apply();
    lec.apply();

    const result = lec.result;
    result.attendance = att ? att.result : null;
    if (att && (att.result.created || att.result.updated)) {
      result.message += ' Attendance: ' + att.result.created + ' new, ' + att.result.updated + ' corrected.';
    }
    return result;
  });
}

/** Validates the lecture and prepares the writes. Returns {result, apply}. Must be called inside withLock_. */
function planLecture_(user, batch, payload, trainerId) {
  const SH = APP.SHEETS.LectureSessions, TH = APP.SHEETS.LectureTopics;
  const sessionSheet = getSheet_('LectureSessions');
  const topicSheet = getSheet_('LectureTopics');
  ensureColumns_(sessionSheet, 'LectureSessions'); // adds new columns if setupDatabase() was not re-run
  ensureColumns_(topicSheet, 'LectureTopics');
  const academicYear = academicYear_(payload.academicYear, payload.date);

  if (APP.REQUIRE_ATTENDANCE_BEFORE_LECTURE) {
    const marked = new Set();
    getSheetData_('AttendanceRecords').forEach(function (r) {
      if (normalizeDate_(r.SessionDate) === payload.date && str_(r.BatchID) === str_(payload.batchId) &&
          str_(r.TimeSlot).trim() === payload.timeSlot &&
          APP.ATTENDANCE_STATUSES.indexOf(str_(r.AttendanceStatus)) >= 0) {
        marked.add(str_(r.StudentID));
      }
    });
    if (Array.isArray(payload.records)) {
      payload.records.forEach(function (rec) { marked.add(str_(rec.studentId).trim()); });
    }
    const missing = batchStudents_(batch).filter(function (s) { return !marked.has(str_(s.StudentID)); });
    if (missing.length) {
      const names = missing.slice(0, 5).map(function (s) { return str_(s.StudentName) || str_(s.StudentID); }).join(', ');
      throw new Error('Attendance is incomplete for this lecture (' + payload.timeSlot + '): ' + missing.length + ' student(s) not marked (' +
        names + (missing.length > 5 ? ', ...' : '') + '). Mark their attendance before saving the lecture.');
    }
  }

  // Earlier entries for the same date, batch and time slot are never replaced or changed.
  // With APP.LOCK_SAVED_LECTURES the first saved entry locks the time slot.
  const sessionId = Utilities.getUuid();
  const earlierEntries = readRows_(sessionSheet, SH.length).filter(function (r) {
    return normalizeDate_(r[1]) === payload.date && str_(r[4]) === str_(payload.batchId) && str_(r[9]).trim() === payload.timeSlot;
  }).length;
  if (APP.LOCK_SAVED_LECTURES && earlierEntries) {
    throw new Error('The ' + payload.timeSlot + ' lecture on ' + payload.date + ' is already saved and locked. It cannot be changed or saved again.');
  }

  // Validate all topics BEFORE touching the sheet.
  const activeTopics = active_(getSheetData_('SyllabusMaster'));
  const seen = new Set();
  const newTopicRows = payload.topics.map(function (t) {
    const topicId = str_(t.topicId).trim();
    if (!topicId) throw new Error('Select a syllabus topic in every row.');
    if (seen.has(topicId)) throw new Error('The same syllabus topic was selected more than once.');
    seen.add(topicId);
    const master = activeTopics.find(function (x) {
      return str_(x.TopicID) === topicId && str_(x.ProgramID) === str_(payload.programId);
    });
    if (!master) throw new Error('Invalid syllabus topic for this program: ' + topicId);
    const moduleName = master.ModuleName, topicName = master.TopicName;
    const subject = str_(t.subject).trim();
    if (subject && subject !== str_(moduleName).trim()) throw new Error('"' + topicName + '" is not a topic of the subject "' + subject + '".');
    const completion = str_(t.completionStatus);
    if (APP.COMPLETION_STATUSES.indexOf(completion) < 0) throw new Error('Invalid completion status for ' + topicName);
    const raw = t.durationMinutes;
    const duration = raw === '' || raw === null || raw === undefined ? '' : Number(raw);
    if (duration !== '' && (!Number.isFinite(duration) || duration < 0 || duration > 1440)) {
      throw new Error('Duration for ' + topicName + ' must be between 0 and 1440 minutes.');
    }
    return [Utilities.getUuid(), sessionId, topicId, moduleName, topicName, completion, duration, cleanLong_(t.remarks), cleanLong_(t.subtopics)];
  });

  const now = nowStamp_();
  const sessionRow = [sessionId, payload.date, payload.centreId, payload.programId, payload.batchId,
    trainerId, cleanLong_(payload.generalRemarks), now, now, payload.timeSlot, academicYear, user.email];
  const entryNumber = earlierEntries + 1;

  return {
    result: {
      success: true, sessionId: sessionId, timeSlot: payload.timeSlot, topicCount: newTopicRows.length, created: true,
      entryNumber: entryNumber,
      message: 'Lecture entry ' + entryNumber + ' saved.' + (earlierEntries ? ' Earlier entries for this time slot were kept.' : '')
    },
    apply: function () {
      appendRows_(sessionSheet, [sessionRow]);
      appendRows_(topicSheet, newTopicRows);
      audit_(user, [{
        action: 'Create', entityType: 'LectureSession', entityId: sessionId,
        batchId: payload.batchId, sessionDate: payload.date,
        summary: 'Added lecture entry ' + entryNumber + ' (' + payload.timeSlot + ') with ' + newTopicRows.length + ' topic(s)',
        details: {
          timeSlot: payload.timeSlot, entryNumber: entryNumber, trainerId: trainerId, academicYear: academicYear,
          topics: newTopicRows.map(function (r) { return { topicId: r[2], subject: r[3], status: r[5], subtopics: r[8] }; })
        }
      }]);
    }
  };
}

/* ------------------------------------------------------------------ */
/* Reports                                                            */
/* ------------------------------------------------------------------ */

/**
 * Attendance % = Present / (Present + Absent) x 100. (Older records marked Late
 * still count as attended; Excused ones are left out.) Returns null when
 * there is nothing to measure (never a misleading 0%).
 */
function percent_(present, late, absent) {
  const denominator = present + late + absent;
  return denominator ? Math.round(((present + late) / denominator) * 1000) / 10 : null;
}

function optionalDate_(v, label) {
  const s = str_(v).trim();
  if (!s) return '';
  if (!isValidDate_(s)) throw new Error(label + ' is not a valid date.');
  return s;
}

function getReports(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const from = optionalDate_(filters.fromDate, 'From date');
  const to = optionalDate_(filters.toDate, 'To date');
  if (from && to && from > to) throw new Error('"From date" must not be after "To date".');
  const inScope = scopeFilter_(user);

  const nameMap = function (sheet, idKey, nameKey) {
    const m = new Map();
    getSheetData_(sheet).forEach(function (r) { m.set(str_(r[idKey]), str_(r[nameKey])); });
    return m;
  };
  const centreName = nameMap('Centres', 'CentreID', 'CentreName');
  const programName = nameMap('Programs', 'ProgramID', 'ProgramName');
  const trainerName = nameMap('Trainers', 'TrainerID', 'TrainerName');
  const batchName = nameMap('Batches', 'BatchID', 'BatchName');

  const inRange = function (d) { return (!from || d >= from) && (!to || d <= to); };
  const matches = function (r) {
    return (!filters.centreId || str_(r.CentreID) === str_(filters.centreId)) &&
      (!filters.batchId || str_(r.BatchID) === str_(filters.batchId));
  };

  const dailySource = filters.source === 'daily'; // default: each lecture's (time slot's) attendance
  const attendanceRaw = getSheetData_('AttendanceRecords').filter(function (r) {
    return inRange(normalizeDate_(r.SessionDate)) && inScope(r.BatchID) && matches(r) &&
      (dailySource ? !str_(r.TimeSlot).trim() : !!str_(r.TimeSlot).trim()) &&
      (!filters.studentId || str_(r.StudentID) === str_(filters.studentId));
  });
  if (attendanceRaw.length > APP.MAX_REPORT_ROWS) {
    throw new Error('This report has ' + attendanceRaw.length + ' attendance records. Narrow the date range or filters (limit ' + APP.MAX_REPORT_ROWS + ').');
  }

  const counts = { Present: 0, Absent: 0, Late: 0, Excused: 0 };
  const perStudent = new Map();
  const attendance = attendanceRaw.map(function (r) {
    const status = str_(r.AttendanceStatus);
    if (counts[status] !== undefined) counts[status]++;
    const sid = str_(r.StudentID);
    if (!perStudent.has(sid)) {
      perStudent.set(sid, { StudentID: sid, StudentName: str_(r.StudentName), BatchName: batchName.get(str_(r.BatchID)) || str_(r.BatchID), Present: 0, Late: 0, Absent: 0, Excused: 0 });
    }
    if (perStudent.get(sid)[status] !== undefined) perStudent.get(sid)[status]++;
    return {
      SessionDate: normalizeDate_(r.SessionDate), TimeSlot: str_(r.TimeSlot).trim(),
      CentreID: str_(r.CentreID), CentreName: centreName.get(str_(r.CentreID)) || '',
      ProgramID: str_(r.ProgramID), ProgramName: programName.get(str_(r.ProgramID)) || '',
      BatchID: str_(r.BatchID), BatchName: batchName.get(str_(r.BatchID)) || '',
      StudentID: sid, StudentName: str_(r.StudentName),
      AttendanceStatus: status, Remarks: str_(r.Remarks),
      TrainerID: str_(r.TrainerID), TrainerName: trainerName.get(str_(r.TrainerID)) || '', RecordedBy: str_(r.RecordedBy)
    };
  }).sort(function (a, b) {
    return a.SessionDate.localeCompare(b.SessionDate) || slotOrder_(a.TimeSlot) - slotOrder_(b.TimeSlot) || a.BatchName.localeCompare(b.BatchName) || a.StudentName.localeCompare(b.StudentName);
  });

  const students = Array.from(perStudent.values()).map(function (s) {
    s.Percentage = percent_(s.Present, s.Late, s.Absent);
    return s;
  }).sort(function (a, b) { return a.BatchName.localeCompare(b.BatchName) || a.StudentName.localeCompare(b.StudentName); });

  const sessionsRaw = getSheetData_('LectureSessions').filter(function (r) {
    return inRange(normalizeDate_(r.SessionDate)) && inScope(r.BatchID) && matches(r);
  });
  const sessionIds = new Set(sessionsRaw.map(function (s) { return str_(s.SessionID); }));
  const topicsBySession = new Map();
  getSheetData_('LectureTopics').forEach(function (t) {
    const sid = str_(t.SessionID);
    if (!sessionIds.has(sid)) return;
    if (!topicsBySession.has(sid)) topicsBySession.set(sid, []);
    topicsBySession.get(sid).push({
      ModuleName: str_(t.ModuleName), TopicName: str_(t.TopicName), CompletionStatus: str_(t.CompletionStatus),
      DurationMinutes: t.DurationMinutes === '' ? '' : str_(t.DurationMinutes), TopicRemarks: str_(t.TopicRemarks),
      Subtopics: str_(t.Subtopics)
    });
  });
  const lectures = sessionsRaw.map(function (s) {
    return {
      SessionID: str_(s.SessionID), SessionDate: normalizeDate_(s.SessionDate), TimeSlot: str_(s.TimeSlot).trim(),
      CentreName: centreName.get(str_(s.CentreID)) || '', ProgramName: programName.get(str_(s.ProgramID)) || '',
      BatchID: str_(s.BatchID), BatchName: batchName.get(str_(s.BatchID)) || '',
      TrainerName: trainerName.get(str_(s.TrainerID)) || '', GeneralRemarks: str_(s.GeneralRemarks),
      AcademicYear: str_(s.AcademicYear).trim(), RecordedBy: str_(s.RecordedBy),
      topics: topicsBySession.get(str_(s.SessionID)) || []
    };
  }).sort(function (a, b) { return b.SessionDate.localeCompare(a.SessionDate) || slotOrder_(a.TimeSlot) - slotOrder_(b.TimeSlot) || a.BatchName.localeCompare(b.BatchName); });

  return {
    attendance: attendance,
    lectures: lectures,
    students: students,
    counts: counts,
    attendedCount: counts.Present + counts.Late,
    denominator: counts.Present + counts.Late + counts.Absent,
    attendancePercentage: percent_(counts.Present, counts.Late, counts.Absent)
  };
}

/* ------------------------------------------------------------------ */
/* Monthly dashboard                                                  */
/* ------------------------------------------------------------------ */

/**
 * Attendance % for one month, class-wise (batch) and subject-wise (syllabus module).
 * Each time slot is a separate lecture. A lecture's attendance counts towards every
 * module covered in that lecture (matched on date + batch + time slot).
 * Also lists data problems for the month, e.g. attendance with no lecture recorded.
 */
function getMonthlyDashboard(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const month = str_(filters.month).trim();
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Choose a valid month.');
  const centreId = str_(filters.centreId).trim() === '*' ? '' : str_(filters.centreId).trim();
  const batchFilter = str_(filters.batchId).trim() === '*' ? '' : str_(filters.batchId).trim();
  const inScope = scopeFilter_(user);
  const keep = function (r) {
    return normalizeDate_(r.SessionDate).slice(0, 7) === month && inScope(r.BatchID) &&
      (!centreId || str_(r.CentreID) === centreId) && (!batchFilter || str_(r.BatchID) === batchFilter);
  };
  const nameMap = function (sheet, idKey, nameKey) {
    const m = new Map();
    getSheetData_(sheet).forEach(function (r) { m.set(str_(r[idKey]), str_(r[nameKey])); });
    return m;
  };
  const centreName = nameMap('Centres', 'CentreID', 'CentreName');
  const programName = nameMap('Programs', 'ProgramID', 'ProgramName');
  const batchById = new Map(getSheetData_('Batches').map(function (b) { return [str_(b.BatchID), b]; }));
  const sessionKey = function (date, batchId, slot) { return [date, str_(batchId), str_(slot).trim()].join('|'); };

  // Lectures in the month and the subjects (modules) each one covered
  const lectureByKey = new Map(), lectureById = new Map();
  getSheetData_('LectureSessions').filter(keep).forEach(function (s) {
    const date = normalizeDate_(s.SessionDate), bid = str_(s.BatchID), slot = str_(s.TimeSlot).trim();
    const key = sessionKey(date, bid, slot);
    // several entries for the same date, batch and slot are one lecture: merge their subjects
    if (!lectureByKey.has(key)) lectureByKey.set(key, { date: date, batchId: bid, slot: slot, modules: new Set() });
    lectureById.set(str_(s.SessionID), lectureByKey.get(key));
  });
  getSheetData_('LectureTopics').forEach(function (t) {
    const l = lectureById.get(str_(t.SessionID));
    const m = str_(t.ModuleName).trim();
    if (l && m) l.modules.add(m);
  });

  const bucket = function () { return { Present: 0, Late: 0, Absent: 0, Excused: 0, keys: new Set() }; };
  const count = function (map, k, status, sKey) {
    if (!map.has(k)) map.set(k, bucket());
    const b = map.get(k);
    if (b[status] !== undefined) b[status]++;
    b.keys.add(sKey);
  };
  const overall = new Map(), byClass = new Map(), bySubject = new Map(), byCell = new Map();
  const byStudent = new Map(), studentInfo = new Map(), byWeek = new Map();
  const attendanceKeys = new Map(); // lecture key -> {date, batchId, slot}
  let unlinkedRecords = 0;

  const lectureDays = new Set(), dailyDays = new Map();
  lectureByKey.forEach(function (l) { lectureDays.add(l.date + '|' + l.batchId); });

  getSheetData_('AttendanceRecords').filter(keep).forEach(function (r) {
    const date = normalizeDate_(r.SessionDate), bid = str_(r.BatchID), slot = str_(r.TimeSlot).trim();
    const status = str_(r.AttendanceStatus);
    const key = sessionKey(date, bid, slot);
    // The day's attendance (no slot) is the starting point for lectures, not a lecture itself.
    // (A lecture saved before time slots existed also has no slot; that one still counts.)
    if (!slot && !lectureByKey.has(key)) {
      if (!dailyDays.has(date + '|' + bid)) dailyDays.set(date + '|' + bid, { date: date, batchId: bid, slot: '' });
      return;
    }
    if (!attendanceKeys.has(key)) attendanceKeys.set(key, { date: date, batchId: bid, slot: slot });
    // Only attendance of lectures whose syllabus (topics) is saved is counted on the Dashboard.
    // Anything else is listed under "Items to check" until its lecture is saved.
    const lec = lectureByKey.get(key);
    if (!lec || !lec.modules.size) { unlinkedRecords++; return; }
    count(overall, 'all', status, key);
    count(byClass, bid, status, key);
    // week by week (weeks start on Monday)
    const dow = new Date(date + 'T00:00:00Z').getUTCDay();
    count(byWeek, shiftDays_(date, -((dow + 6) % 7)), status, key);
    const stuId = str_(r.StudentID);
    count(byStudent, stuId, status, key);
    if (!studentInfo.has(stuId)) studentInfo.set(stuId, { name: str_(r.StudentName), batchId: bid });
    const pid = str_((batchById.get(bid) || {}).ProgramID || r.ProgramID);
    lec.modules.forEach(function (m) {
      const sk = pid + '|' + m;
      count(bySubject, sk, status, key);
      count(byCell, bid + '||' + sk, status, key);
    });
  });

  const summary = function (b, extra) {
    b = b || bucket();
    return Object.assign({
      Present: b.Present, Late: b.Late, Absent: b.Absent, Excused: b.Excused,
      Lectures: b.keys.size, Percentage: percent_(b.Present, b.Late, b.Absent)
    }, extra || {});
  };

  const classes = [];
  byClass.forEach(function (b, bid) {
    const bt = batchById.get(bid) || {};
    classes.push(summary(b, {
      BatchID: bid, BatchName: str_(bt.BatchName) || bid,
      ProgramID: str_(bt.ProgramID), ProgramName: programName.get(str_(bt.ProgramID)) || str_(bt.ProgramID),
      CentreName: centreName.get(str_(bt.CentreID)) || ''
    }));
  });
  classes.sort(function (a, b) { return a.ProgramName.localeCompare(b.ProgramName) || a.BatchName.localeCompare(b.BatchName); });

  const subjects = [];
  bySubject.forEach(function (b, sk) {
    const i = sk.indexOf('|'), pid = sk.slice(0, i);
    subjects.push(summary(b, { SubjectKey: sk, ProgramID: pid, ProgramName: programName.get(pid) || pid, ModuleName: sk.slice(i + 1) }));
  });
  subjects.sort(function (a, b) { return a.ProgramName.localeCompare(b.ProgramName) || a.ModuleName.localeCompare(b.ModuleName); });

  const cells = [];
  byCell.forEach(function (b, ck) {
    const i = ck.indexOf('||');
    cells.push(summary(b, { BatchID: ck.slice(0, i), SubjectKey: ck.slice(i + 2) }));
  });

  // Data check for the month
  const label = function (x) {
    return x.date + ', ' + (str_((batchById.get(x.batchId) || {}).BatchName) || x.batchId) + ', ' + (x.slot || 'no time slot');
  };
  const checks = [];
  attendanceKeys.forEach(function (a, key) {
    const lec = lectureByKey.get(key);
    if (!lec) checks.push({ date: a.date, slot: a.slot, text: label(a) + ': attendance taken but no lecture recorded, so it is not counted in any subject.' });
    else if (!lec.modules.size) checks.push({ date: a.date, slot: a.slot, text: label(a) + ': the lecture has no syllabus topics, so it is not counted in any subject.' });
  });
  lectureByKey.forEach(function (l, key) {
    if (!attendanceKeys.has(key)) checks.push({ date: l.date, slot: l.slot, text: label(l) + ': lecture recorded but no attendance taken.' });
  });
  dailyDays.forEach(function (d, dayKey) {
    if (!lectureDays.has(dayKey)) {
      checks.push({ date: d.date, slot: '', text: d.date + ', ' + (str_((batchById.get(d.batchId) || {}).BatchName) || d.batchId) +
        ': the day\'s attendance was taken but no lecture was recorded.' });
    }
  });
  checks.sort(function (a, b) { return a.date.localeCompare(b.date) || slotOrder_(a.slot) - slotOrder_(b.slot) || a.text.localeCompare(b.text); });

  return {
    month: month,
    lowThreshold: APP.LOW_ATTENDANCE_PERCENT,
    overall: summary(overall.get('all')),
    lectureCount: lectureByKey.size,
    attendanceLectureCount: attendanceKeys.size,
    unlinkedRecords: unlinkedRecords,
    classes: classes,
    subjects: subjects,
    cells: cells,
    checkCount: checks.length,
    checks: checks.slice(0, 100).map(function (c) { return c.text; }),
    weeks: Array.from(byWeek.keys()).sort().map(function (start) {
      return summary(byWeek.get(start), { Start: start, End: shiftDays_(start, 6) });
    }),
    studentCount: byStudent.size,
    lowStudents: (function () {
      const list = [];
      byStudent.forEach(function (b, sid) {
        const s = summary(b);
        if (s.Percentage !== null && s.Percentage < APP.LOW_ATTENDANCE_PERCENT) {
          const info = studentInfo.get(sid) || {}, bt = batchById.get(info.batchId) || {};
          list.push(Object.assign(s, { StudentID: sid, StudentName: info.name || sid, BatchName: str_(bt.BatchName) || info.batchId || '' }));
        }
      });
      return list.sort(function (a, b) { return a.Percentage - b.Percentage || a.StudentName.localeCompare(b.StudentName); }).slice(0, 300);
    })()
  };
}

/* ------------------------------------------------------------------ */
/* Admin tools                                                        */
/* ------------------------------------------------------------------ */

function getAuditLog(filters) {
  authorize_('admin');
  filters = filters || {};
  const from = optionalDate_(filters.fromDate, 'From date');
  const to = optionalDate_(filters.toDate, 'To date');
  const rows = getSheetData_('AuditLog').filter(function (r) {
    const d = str_(r.Timestamp).slice(0, 10);
    return (!from || d >= from) && (!to || d <= to);
  });
  rows.sort(function (a, b) { return str_(b.Timestamp).localeCompare(str_(a.Timestamp)); });
  // one attendance save writes one row per student, so allow enough rows for the grouped (Quick) view
  const limit = 3000;
  const nameOf = new Map(getSheetData_('Users').map(function (u) { return [str_(u.Email).trim().toLowerCase(), str_(u.FullName).trim()]; }));
  return {
    total: rows.length,
    rows: rows.slice(0, limit).map(function (r) {
      return {
        Timestamp: str_(r.Timestamp), UserEmail: str_(r.UserEmail), UserRole: str_(r.UserRole), Action: str_(r.Action),
        EntityType: str_(r.EntityType), SessionDate: str_(r.SessionDate), BatchID: str_(r.BatchID), Summary: str_(r.Summary),
        UserName: nameOf.get(str_(r.UserEmail).trim().toLowerCase()) || '',
        Slot: (function () { try { return str_((JSON.parse(str_(r.Details) || '{}') || {}).timeSlot); } catch (e) { return ''; } })()
      };
    })
  };
}

/** Checks IDs and references in the master tabs. Callable from the page (Admin) or the editor. */
function runDataCheck() {
  authorize_('admin');
  const issues = [];
  const add = function (msg) { if (issues.length < 200) issues.push(msg); };
  const T = function (n) { return getSheetData_(n); };
  const centres = T('Centres'), programs = T('Programs'), trainers = T('Trainers'),
    batches = T('Batches'), students = T('Students'), topics = T('SyllabusMaster'), users = T('Users');

  const checkIds = function (rows, key, label) {
    const seen = new Set();
    rows.forEach(function (r) {
      const k = str_(r[key]).trim();
      if (!k) return add(label + ': a row has a blank ' + key);
      if (seen.has(k)) add(label + ': duplicate ' + key + ' "' + k + '"');
      seen.add(k);
    });
    return seen;
  };
  const centreIds = checkIds(centres, 'CentreID', 'Centres');
  const programIds = checkIds(programs, 'ProgramID', 'Programs');
  const trainerIds = checkIds(trainers, 'TrainerID', 'Trainers');
  checkIds(batches, 'BatchID', 'Batches');
  checkIds(students, 'StudentID', 'Students');
  checkIds(topics, 'TopicID', 'SyllabusMaster');
  checkIds(users, 'Email', 'Users');

  trainers.forEach(function (t) {
    if (str_(t.CentreID).trim() && !centreIds.has(str_(t.CentreID).trim())) add('Trainer ' + t.TrainerID + ': unknown CentreID "' + t.CentreID + '"');
  });
  const batchById = new Map(batches.map(function (b) { return [str_(b.BatchID).trim(), b]; }));
  batches.forEach(function (b) {
    if (!centreIds.has(str_(b.CentreID).trim())) add('Batch ' + b.BatchID + ': unknown CentreID "' + b.CentreID + '"');
    if (!programIds.has(str_(b.ProgramID).trim())) add('Batch ' + b.BatchID + ': unknown ProgramID "' + b.ProgramID + '"');
    if (!str_(b.TrainerID).trim()) add('Batch ' + b.BatchID + ': no TrainerID, so no Trainer-role user can access it');
    else if (!trainerIds.has(str_(b.TrainerID).trim())) add('Batch ' + b.BatchID + ': unknown TrainerID "' + b.TrainerID + '"');
  });
  students.forEach(function (s) {
    const b = batchById.get(str_(s.BatchID).trim());
    if (!b) return add('Student ' + s.StudentID + ': unknown BatchID "' + s.BatchID + '"');
    if (str_(s.CentreID).trim() !== str_(b.CentreID).trim()) add('Student ' + s.StudentID + ': CentreID does not match its batch');
    if (str_(s.ProgramID).trim() !== str_(b.ProgramID).trim()) add('Student ' + s.StudentID + ': ProgramID does not match its batch');
    const g = str_(s.Gender).trim();
    if (g && APP.GENDERS.indexOf(g) < 0) add('Student ' + s.StudentID + ': Gender must be ' + APP.GENDERS.join(' or ') + ' (found "' + g + '")');
  });
  topics.forEach(function (t) {
    if (!programIds.has(str_(t.ProgramID).trim())) add('Topic ' + t.TopicID + ': unknown ProgramID "' + t.ProgramID + '"');
  });
  trainers.forEach(function (t) {
    const e = str_(t.Email).trim();
    if (e && !isAllowedEmail_(e)) add('Trainer ' + t.TrainerID + ': e-mail "' + e + '" must end with ' + allowedDomainsText_());
  });
  users.forEach(function (u) {
    const role = str_(u.Role).trim();
    if (!isAllowedEmail_(u.Email)) add('User ' + u.Email + ': e-mail must end with ' + allowedDomainsText_() + ', so this person cannot sign in');
    if (APP.ROLES.indexOf(role) < 0) add('User ' + u.Email + ': Role must be Admin, Trainer or Viewer');
    if (role === 'Trainer') {
      const byId = str_(u.TrainerID).trim();
      const byEmail = trainers.some(function (t) { return str_(t.Email).trim().toLowerCase() === str_(u.Email).trim().toLowerCase(); });
      if (byId ? !trainerIds.has(byId) : !byEmail) add('User ' + u.Email + ': Trainer role needs a valid TrainerID (or a matching e-mail in Trainers)');
    }
    const cIds = str_(u.CentreIDs).split(/[,;\s]+/).filter(Boolean);
    if (role === 'Viewer' && !cIds.length) add('User ' + u.Email + ': Viewer has no CentreIDs, so they can see nothing. Enter centre IDs, or * for all centres');
    cIds.forEach(function (c) {
      if (!isAllCentres_(c) && !centreIds.has(c)) add('User ' + u.Email + ': unknown CentreID "' + c + '" in CentreIDs');
    });
  });
  return { ok: issues.length === 0, issues: issues };
}

/**
 * Optional helper: inserts a small demo dataset only into empty master sheets.
 * Run from the editor only. Replace or delete demo records before live use.
 */
function addSampleMasterData() {
  requireOwnerContext_();
  const samples = {
    Centres: [['CTR001', 'Sample Centre', 'Active']],
    Programs: [['PRG001', 'Tech Training', 'Active']],
    Trainers: [['TRN001', 'Demo Trainer', '', 'CTR001', 'Active']],
    Batches: [['BAT001', 'Tech Batch A', 'CTR001', 'PRG001', 'TRN001', 'Active']],
    Students: [
      ['STU001', 'Demo Student One', 'CTR001', 'PRG001', 'BAT001', 'Active', ''],
      ['STU002', 'Demo Student Two', 'CTR001', 'PRG001', 'BAT001', 'Active', '']
    ],
    SyllabusMaster: [
      ['TOP001', 'PRG001', 'Excel', 'Data Entry Basics', 'Active'],
      ['TOP002', 'PRG001', 'Excel', 'Sort and Filter', 'Active'],
      ['TOP003', 'PRG001', 'Word', 'Document Formatting', 'Active']
    ]
  };
  Object.keys(samples).forEach(function (name) {
    const sh = getSheet_(name);
    if (sh.getLastRow() <= 1) appendRows_(sh, samples[name]);
  });
  return 'Sample data added to empty master sheets only. Review and replace it before live use.';
}

/**
 * Attendance Report (Reports page): one month, with optional centre, batch, subject and date.
 *  - Register: one mark per student per day from the day's attendance. A day with only
 *    lecture marks counts Present if the student attended any lecture that day.
 *    With a subject chosen, the register uses that subject's lectures instead.
 *  - Subject-wise figures use each lecture's (time slot's) attendance.
 */
function getAttendanceReport(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const month = str_(filters.month).trim();
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Choose a valid month.');
  const day = str_(filters.date).trim();
  if (day && (!isValidDate_(day) || day.slice(0, 7) !== month)) throw new Error('Choose a date in the selected month.');
  const centreId = str_(filters.centreId).trim(), batchFilter = str_(filters.batchId).trim();
  const subjectFilter = str_(filters.subjectKey).trim();
  const inScope = scopeFilter_(user);

  const programName = new Map(getSheetData_('Programs').map(function (p) { return [str_(p.ProgramID), str_(p.ProgramName)]; }));
  const batchById = new Map(getSheetData_('Batches').map(function (b) { return [str_(b.BatchID), b]; }));
  const batchOk = function (bid) {
    const b = batchById.get(str_(bid));
    return inScope(bid) && (!batchFilter || str_(bid) === batchFilter) && (!centreId || (b && str_(b.CentreID) === centreId));
  };
  const keep = function (r) {
    const d = normalizeDate_(r.SessionDate);
    return d.slice(0, 7) === month && (!day || d === day) && batchOk(r.BatchID);
  };
  const markOf = function (status) {
    return status === 'Present' || status === 'Late' ? 'P' : status === 'Absent' ? 'A' : status === 'Excused' ? 'E' : '';
  };
  const better = function (a, b) { return a === 'P' || b === 'P' ? 'P' : a === 'A' || b === 'A' ? 'A' : a || b; };
  const set2 = function (obj, k1, k2, v) { (obj[k1] = obj[k1] || {})[k2] = v; };

  // students of the chosen batches (inactive students are added below if they have marks)
  const students = new Map();
  active_(getSheetData_('Students')).forEach(function (s) {
    if (batchOk(s.BatchID)) students.set(str_(s.StudentID), { StudentID: str_(s.StudentID), StudentName: str_(s.StudentName), BatchID: str_(s.BatchID) });
  });

  // lectures of the month and their subjects (several entries for one date + batch + slot are one lecture)
  const key = function (d, bid, slot) { return [d, str_(bid), str_(slot).trim()].join('|'); };
  const lectureByKey = new Map(), lectureById = new Map();
  getSheetData_('LectureSessions').filter(keep).forEach(function (s) {
    const k = key(normalizeDate_(s.SessionDate), s.BatchID, s.TimeSlot);
    if (!lectureByKey.has(k)) lectureByKey.set(k, new Set());
    lectureById.set(str_(s.SessionID), lectureByKey.get(k));
  });
  getSheetData_('LectureTopics').forEach(function (t) {
    const mods = lectureById.get(str_(t.SessionID)), m = str_(t.ModuleName).trim();
    if (mods && m) mods.add(m);
  });

  const daily = {}, lectureDay = {}, subjectDay = {}, detail = {};
  const bucket = function () { return { Present: 0, Absent: 0 }; };
  const stuSub = {}, batchSub = {}, stuTotal = {}, batchTotal = {}, subjectsSeen = new Map(), slotsSeen = new Set();
  const add = function (obj, k1, k2, m) {
    obj[k1] = obj[k1] || {};
    const b = obj[k1][k2] = obj[k1][k2] || bucket();
    if (m === 'P') b.Present++; else if (m === 'A') b.Absent++;
  };

  getSheetData_('AttendanceRecords').filter(keep).forEach(function (r) {
    const d = normalizeDate_(r.SessionDate), bid = str_(r.BatchID), slot = str_(r.TimeSlot).trim(), sid = str_(r.StudentID);
    const m = markOf(str_(r.AttendanceStatus));
    if (!m) return;
    if (!students.has(sid)) students.set(sid, { StudentID: sid, StudentName: str_(r.StudentName) || sid, BatchID: bid });
    const k = key(d, bid, slot);
    if (!slot && !lectureByKey.has(k)) { set2(daily, sid, d, m); return; } // the day's attendance
    slotsSeen.add(slot);
    (detail[sid] = detail[sid] || {})[d] = detail[sid][d] || {};
    detail[sid][d][slot || '—'] = m;
    set2(lectureDay, sid, d, better((lectureDay[sid] || {})[d], m));
    add(stuTotal, sid, 'all', m); add(batchTotal, bid, 'all', m);
    const mods = lectureByKey.get(k);
    if (!mods) return;
    const pid = str_((batchById.get(bid) || {}).ProgramID || r.ProgramID);
    mods.forEach(function (mod) {
      const sk = pid + '|' + mod;
      if (subjectFilter && sk !== subjectFilter) return;
      subjectsSeen.set(sk, { SubjectKey: sk, ModuleName: mod, ProgramName: programName.get(pid) || pid });
      add(stuSub, sid, sk, m); add(batchSub, bid, sk, m);
      if (subjectFilter) set2(subjectDay, sid, d, better((subjectDay[sid] || {})[d], m));
    });
  });

  // one mark per student per day
  const register = {}, days = new Set();
  students.forEach(function (s, sid) {
    const src = subjectFilter ? (subjectDay[sid] || {}) : Object.assign({}, lectureDay[sid] || {}, daily[sid] || {});
    Object.keys(src).forEach(function (d) { set2(register, sid, d, src[d]); days.add(d); });
  });

  const pct = function (b) { return b ? percent_(b.Present, 0, b.Absent) : null; };
  const withPct = function (obj) {
    Object.keys(obj).forEach(function (a) { Object.keys(obj[a]).forEach(function (b) { obj[a][b].Percentage = pct(obj[a][b]); }); });
    return obj;
  };
  const studentList = Array.from(students.values()).map(function (s) {
    s.BatchName = str_((batchById.get(s.BatchID) || {}).BatchName) || s.BatchID;
    return s;
  }).sort(function (a, b) { return a.BatchName.localeCompare(b.BatchName) || a.StudentName.localeCompare(b.StudentName); });
  const batchIds = new Set(studentList.map(function (s) { return s.BatchID; }));

  return {
    month: month, date: day, subjectKey: subjectFilter, lowThreshold: APP.LOW_ATTENDANCE_PERCENT,
    days: Array.from(days).sort(),
    slots: Array.from(slotsSeen).sort(function (a, b) { return slotOrder_(a) - slotOrder_(b); }).map(function (s) { return s || '—'; }),
    students: studentList,
    batches: Array.from(batchIds).map(function (bid) { return { BatchID: bid, BatchName: str_((batchById.get(bid) || {}).BatchName) || bid }; })
      .sort(function (a, b) { return a.BatchName.localeCompare(b.BatchName); }),
    subjects: Array.from(subjectsSeen.values()).sort(function (a, b) { return a.ProgramName.localeCompare(b.ProgramName) || a.ModuleName.localeCompare(b.ModuleName); }),
    register: register,
    detail: detail,
    studentSubject: withPct(stuSub), batchSubject: withPct(batchSub),
    studentTotal: withPct(stuTotal), batchTotal: withPct(batchTotal)
  };
}

/**
 * Syllabus progress for the dashboard (whole course to date, not just one month).
 * filters.centreId / filters.batchId: '' or '*' = all. Topic lists are included for a single batch.
 */
function getSyllabusDashboard(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const centreId = str_(filters.centreId).trim() === '*' ? '' : str_(filters.centreId).trim();
  const batchFilter = str_(filters.batchId).trim() === '*' ? '' : str_(filters.batchId).trim();
  const inScope = scopeFilter_(user);
  const batches = getSheetData_('Batches').filter(function (b) {
    return inScope(b.BatchID) && (!centreId || str_(b.CentreID) === centreId) && (!batchFilter || str_(b.BatchID) === batchFilter);
  });
  const wanted = new Set(batches.map(function (b) { return str_(b.BatchID); }));
  const withTopics = !!batchFilter;

  // when each topic was first marked completed, per batch
  const sessionInfo = new Map();
  getSheetData_('LectureSessions').forEach(function (s) {
    if (wanted.has(str_(s.BatchID))) sessionInfo.set(str_(s.SessionID), { batchId: str_(s.BatchID), date: normalizeDate_(s.SessionDate) });
  });
  const doneOn = new Map(); // batchId|topicId -> earliest date
  getSheetData_('LectureTopics').forEach(function (t) {
    const s = sessionInfo.get(str_(t.SessionID));
    if (!s || str_(t.CompletionStatus) !== 'Completed') return;
    const k = s.batchId + '|' + str_(t.TopicID), old = doneOn.get(k);
    if (!old || s.date < old) doneOn.set(k, s.date);
  });

  const topicsByProgram = new Map();
  active_(getSheetData_('SyllabusMaster')).forEach(function (t) {
    const p = str_(t.ProgramID);
    if (!topicsByProgram.has(p)) topicsByProgram.set(p, []);
    topicsByProgram.get(p).push(t);
  });
  const pct = function (done, total) { return total ? Math.round(done * 1000 / total) / 10 : null; };
  // the subjects shown for each program (APP.SYLLABUS_DASHBOARD_SUBJECTS), matched by ProgramName, case ignored
  const programName = new Map(getSheetData_('Programs').map(function (p) { return [str_(p.ProgramID), str_(p.ProgramName).trim().toUpperCase()]; }));
  const shownList = function (pid) {
    const cfg = APP.SYLLABUS_DASHBOARD_SUBJECTS || {}, want = programName.get(str_(pid)) || str_(pid).toUpperCase();
    const key = Object.keys(cfg).find(function (k) { return k.trim().toUpperCase() === want; });
    return key ? cfg[key].map(function (s) { return s.trim().toLowerCase(); }) : null;
  };

  let allDone = 0, allTotal = 0;
  const out = batches.map(function (b) {
    const bid = str_(b.BatchID), mods = new Map(), list = shownList(b.ProgramID);
    (topicsByProgram.get(str_(b.ProgramID)) || []).forEach(function (t) {
      const m = str_(t.ModuleName).trim() || '(No subject)';
      if (list && list.indexOf(m.toLowerCase()) < 0) return; // not one of the subjects shown on the Dashboard
      if (!mods.has(m)) mods.set(m, { ModuleName: m, total: 0, completed: 0, topics: [] });
      const row = mods.get(m), on = doneOn.get(bid + '|' + str_(t.TopicID)) || '';
      row.total++; if (on) row.completed++;
      if (withTopics) row.topics.push({ TopicName: str_(t.TopicName), CompletedOn: on });
    });
    const order = function (m) { const i = list ? list.indexOf(m.ModuleName.toLowerCase()) : -1; return i < 0 ? 999 : i; };
    const subjects = Array.from(mods.values()).sort(function (x, y) { return order(x) - order(y); }).map(function (m) {
      m.Percentage = pct(m.completed, m.total);
      if (!withTopics) delete m.topics;
      return m;
    });
    const done = subjects.reduce(function (a, m) { return a + m.completed; }, 0), total = subjects.reduce(function (a, m) { return a + m.total; }, 0);
    allDone += done; allTotal += total;
    return { BatchID: bid, BatchName: str_(b.BatchName) || bid, completed: done, total: total, Percentage: pct(done, total), subjects: subjects };
  }).sort(function (a, b) { return a.BatchName.localeCompare(b.BatchName); });

  return { completed: allDone, total: allTotal, Percentage: pct(allDone, allTotal), batches: out };
}


/* ------------------------------------------------------------------ */
/* Anomalies: missed and incomplete entries                           */
/* ------------------------------------------------------------------ */

/**
 * Lists what still needs to be filled in, per batch per day, for the Anomalies tab.
 * filters: {fromDate, toDate, batchId}. Working days are APP.WORKING_WEEKDAYS minus the Holidays tab.
 * Each item: {date, batchId, batchName, slot, type, fix: 'attendance'|'lecture', text}.
 *   noAttendance        working day with no attendance and no lecture at all
 *   incompleteDay       day's attendance saved but some active students not marked
 *   noLecture           day's attendance taken but no lecture saved that day
 *   lectureAttendance   lecture saved but some students have no mark for that time slot
 *   attendanceNoLecture attendance saved for a time slot but no lecture / topics saved for it
 * With APP.ANOMALY_LECTURE_ONLY only missed lectures are listed: a working day with nothing recorded
 * becomes noLecture, and incompleteDay / lectureAttendance are not listed.
 */
function getAnomalies(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const today = todayStr_();
  let to = optionalDate_(filters.toDate, 'To date') || today;
  if (to > today) to = today;
  let from = optionalDate_(filters.fromDate, 'From date') || shiftDays_(to, -30);
  if (from > to) throw new Error('"From" must not be after "To".');
  if (daysBetween_(from, to) >= APP.MAX_ANOMALY_DAYS) throw new Error('Choose at most ' + APP.MAX_ANOMALY_DAYS + ' days.');
  const start = APP.ANOMALY_START_DATE && from < APP.ANOMALY_START_DATE ? APP.ANOMALY_START_DATE : from;

  const batchFilter = str_(filters.batchId).trim();
  const batches = active_(getSheetData_('Batches')).filter(function (b) {
    return canAccessBatch_(user, b) && (!batchFilter || str_(b.BatchID) === batchFilter);
  });
  const wanted = new Set(batches.map(function (b) { return str_(b.BatchID); }));
  const result = { from: from, to: to, items: [], truncated: false };
  if (!wanted.size || start > to) return result;

  // Holidays: "date" for every centre, "date|centre" for one centre
  const holidays = new Set();
  try {
    getSheetData_('Holidays').forEach(function (h) {
      const d = normalizeDate_(h.Date);
      if (!isValidDate_(d)) return;
      const c = str_(h.CentreID).trim();
      holidays.add(c ? d + '|' + c : d);
    });
  } catch (err) { /* no Holidays tab yet: run setupDatabase() */ }

  const inRange = function (d) { return d >= start && d <= to; };
  const daily = new Map(), slotAtt = new Map(); // date|batch -> Map(student -> status); date|batch|slot -> Map
  getSheetData_('AttendanceRecords').forEach(function (r) {
    const d = normalizeDate_(r.SessionDate), bid = str_(r.BatchID);
    if (!wanted.has(bid) || !inRange(d)) return;
    const st = str_(r.AttendanceStatus), slot = str_(r.TimeSlot).trim();
    if (APP.ATTENDANCE_STATUSES.indexOf(st) < 0) return;
    const k = slot ? d + '|' + bid + '|' + slot : d + '|' + bid, map = slot ? slotAtt : daily;
    if (!map.has(k)) map.set(k, new Map());
    map.get(k).set(str_(r.StudentID), st);
  });

  const lectures = new Map(); // date|batch|slot -> number of topics saved
  const sessionKey = new Map();
  getSheetData_('LectureSessions').forEach(function (s) {
    const d = normalizeDate_(s.SessionDate), bid = str_(s.BatchID);
    if (!wanted.has(bid) || !inRange(d)) return;
    const k = d + '|' + bid + '|' + str_(s.TimeSlot).trim();
    if (!lectures.has(k)) lectures.set(k, 0);
    sessionKey.set(str_(s.SessionID), k);
  });
  if (sessionKey.size) getSheetData_('LectureTopics').forEach(function (t) {
    const k = sessionKey.get(str_(t.SessionID));
    if (k) lectures.set(k, lectures.get(k) + 1);
  });

  const items = result.items;
  const add = function (date, b, slot, type, fix, text) {
    items.push({ date: date, batchId: str_(b.BatchID), batchName: str_(b.BatchName) || str_(b.BatchID), slot: slot, type: type, fix: fix, text: text });
  };
  const names = function (list) {
    return list.slice(0, 5).map(function (s) { return str_(s.StudentName) || str_(s.StudentID); }).join(', ') + (list.length > 5 ? ', ...' : '');
  };

  batches.forEach(function (b) {
    const bid = str_(b.BatchID), centre = str_(b.CentreID).trim();
    const roster = batchStudents_(b);
    if (!roster.length) return; // no students yet: nothing can be taken
    const lectureSlots = [], attSlots = [];
    lectures.forEach(function (n, k) { const p = k.split('|'); if (p[1] === bid) lectureSlots.push(p); });
    slotAtt.forEach(function (m, k) { const p = k.split('|'); if (p[1] === bid) attSlots.push(p); });

    for (let d = start; d <= to; d = shiftDays_(d, 1)) {
      const working = APP.WORKING_WEEKDAYS.indexOf(new Date(d + 'T00:00:00Z').getUTCDay()) >= 0 &&
        !holidays.has(d) && !holidays.has(d + '|' + centre);
      const day = daily.get(d + '|' + bid);
      const dayLectures = lectureSlots.filter(function (p) { return p[0] === d; });
      const dayAtt = attSlots.filter(function (p) { return p[0] === d; });

      if (!day && !dayLectures.length && !dayAtt.length) {
        if (working && APP.ANOMALY_LECTURE_ONLY) add(d, b, '', 'noLecture', 'lecture', d === today
          ? 'No lecture has been recorded for this batch today.'
          : 'No lecture was recorded for this batch. If it was a holiday, add the date to the Holidays tab.');
        else if (working) add(d, b, '', 'noAttendance', 'attendance', d === today
          ? 'No attendance has been taken for this batch today.'
          : 'No attendance was taken for this batch. If it was a holiday, add the date to the Holidays tab.');
        continue;
      }
      if (day) {
        const missing = roster.filter(function (s) { return !day.has(str_(s.StudentID)); });
        if (missing.length && !APP.ANOMALY_LECTURE_ONLY) add(d, b, '', 'incompleteDay', 'attendance',
          missing.length + ' of ' + roster.length + ' students have no attendance status: ' + names(missing) + '.');
        if (!dayLectures.length && !dayAtt.length) {
          let p = 0, a = 0;
          day.forEach(function (st) { if (st === 'Present') p++; else a++; });
          add(d, b, '', 'noLecture', 'lecture', 'The day\'s attendance was taken (' + p + ' present, ' + a + ' absent) but no lecture has been recorded.');
        }
      }
      dayLectures.forEach(function (p) {
        const slot = p[2], marks = slotAtt.get(d + '|' + bid + '|' + slot) || new Map();
        const missing = roster.filter(function (s) { return !marks.has(str_(s.StudentID)); });
        // a saved lecture is locked, so only an admin can fix it (in the sheet)
        if (missing.length && !APP.ANOMALY_LECTURE_ONLY) add(d, b, slot, 'lectureAttendance', APP.LOCK_SAVED_LECTURES ? 'locked' : 'lecture', 'A lecture was saved for this time slot, but ' +
          missing.length + ' student(s) have no attendance for it: ' + names(missing) + '.');
        if (!lectures.get(d + '|' + bid + '|' + slot)) add(d, b, slot, 'attendanceNoLecture', APP.LOCK_SAVED_LECTURES ? 'locked' : 'lecture', 'A lecture entry was saved without any topics.');
      });
      dayAtt.forEach(function (p) {
        if (!lectures.has(d + '|' + bid + '|' + p[2])) add(d, b, p[2], 'attendanceNoLecture', 'lecture',
          'Attendance was taken for this lecture, but the topics covered were not saved.');
      });
    }
  });

  items.sort(function (x, y) {
    return y.date.localeCompare(x.date) || x.batchName.localeCompare(y.batchName) || slotOrder_(x.slot) - slotOrder_(y.slot);
  });
  if (items.length > 500) { result.items = items.slice(0, 500); result.truncated = true; }
  return result;
}

/* ------------------------------------------------------------------ */
/* Dashboard analysis: time slots and absence streaks                 */
/* ------------------------------------------------------------------ */

/**
 * Extra figures for the analysis Dashboard (Quick view), counted the same way as the
 * Dashboard: only the attendance of lectures whose topics are saved.
 *   slots       attendance % per time slot for the month (all chosen batches together)
 *   slotBatches attendance % per batch per time slot
 *   streaks     students absent on APP.ABSENCE_STREAK_DAYS or more lecture days in a row,
 *               where the run ends in the chosen month. A day counts as absent when the
 *               student missed every counted lecture of that day. Days without a counted
 *               lecture for the batch are skipped (they don't break a run).
 */
function getDashboardExtras(filters) {
  const user = authorize_('report');
  filters = filters || {};
  const month = str_(filters.month).trim();
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Choose a valid month.');
  const centreId = str_(filters.centreId).trim() === '*' ? '' : str_(filters.centreId).trim();
  const batchFilter = str_(filters.batchId).trim() === '*' ? '' : str_(filters.batchId).trim();
  const inScope = scopeFilter_(user);
  const batchById = new Map(getSheetData_('Batches').map(function (b) { return [str_(b.BatchID), b]; }));
  const batchOk = function (bid) {
    const b = batchById.get(str_(bid));
    return inScope(bid) && (!batchFilter || str_(bid) === batchFilter) && (!centreId || (b && str_(b.CentreID) === centreId));
  };
  const first = month + '-01';
  const last = shiftDays_(shiftDays_(first, 32).slice(0, 7) + '-01', -1);
  const lookFrom = shiftDays_(first, -31); // a run can start in the previous month
  const inWindow = function (d) { return d >= lookFrom && d <= last; };

  // lectures (date|batch|slot) with topics saved
  const sessionKey = new Map(), counted = new Set();
  getSheetData_('LectureSessions').forEach(function (s) {
    const d = normalizeDate_(s.SessionDate);
    if (inWindow(d) && batchOk(s.BatchID)) sessionKey.set(str_(s.SessionID), d + '|' + str_(s.BatchID) + '|' + str_(s.TimeSlot).trim());
  });
  if (sessionKey.size) getSheetData_('LectureTopics').forEach(function (t) {
    const k = sessionKey.get(str_(t.SessionID));
    if (k) counted.add(k);
  });

  const slotMap = new Map(), slotBatch = new Map();
  const add = function (map, k, m, lec, extra) {
    if (!map.has(k)) map.set(k, Object.assign({ Present: 0, Absent: 0, keys: new Set() }, extra));
    const b = map.get(k);
    if (m === 'P') b.Present++; else b.Absent++;
    b.keys.add(lec);
  };
  const dayMarks = new Map(), batchDays = new Map(), info = new Map();
  getSheetData_('AttendanceRecords').forEach(function (r) {
    const slot = str_(r.TimeSlot).trim();
    if (!slot) return;
    const d = normalizeDate_(r.SessionDate), bid = str_(r.BatchID), k = d + '|' + bid + '|' + slot;
    if (!counted.has(k)) return;
    const st = str_(r.AttendanceStatus);
    const m = st === 'Present' || st === 'Late' ? 'P' : st === 'Absent' ? 'A' : '';
    if (!m) return;
    if (d.slice(0, 7) === month) {
      add(slotMap, slot, m, k, { Slot: slot });
      add(slotBatch, bid + '|' + slot, m, k, { BatchID: bid, Slot: slot });
    }
    const sid = str_(r.StudentID);
    if (!dayMarks.has(sid)) dayMarks.set(sid, new Map());
    const dm = dayMarks.get(sid);
    if (dm.get(d) !== 'P') dm.set(d, m); // present in any lecture = present that day
    if (!info.has(sid)) info.set(sid, { name: str_(r.StudentName) || sid, batchId: bid });
    if (!batchDays.has(bid)) batchDays.set(bid, new Set());
    batchDays.get(bid).add(d);
  });

  const out = function (b) {
    return { Present: b.Present, Absent: b.Absent, Lectures: b.keys.size, Percentage: percent_(b.Present, 0, b.Absent) };
  };
  const activeIds = new Set(active_(getSheetData_('Students')).map(function (s) { return str_(s.StudentID); }));
  const minRun = Math.max(2, Number(APP.ABSENCE_STREAK_DAYS) || 3);
  const streaks = [];
  dayMarks.forEach(function (dm, sid) {
    if (!activeIds.has(sid)) return;
    const inf = info.get(sid), days = Array.from(batchDays.get(inf.batchId) || []).sort();
    let run = [], best = null;
    const close = function () {
      if (run.length >= minRun && run[run.length - 1] >= first && (!best || run.length >= best.length)) best = run.slice();
      run = [];
    };
    days.forEach(function (d) {
      const m = dm.get(d);
      if (m === 'A') run.push(d);
      else if (m === 'P') close(); // no mark that day (e.g. not yet in the batch): skipped
    });
    const lastDay = days[days.length - 1];
    const ongoingRun = run.length >= minRun && run[run.length - 1] === lastDay;
    close();
    if (!best) return;
    const bt = batchById.get(inf.batchId) || {};
    streaks.push({
      StudentID: sid, StudentName: inf.name, BatchID: inf.batchId, BatchName: str_(bt.BatchName) || inf.batchId,
      Days: best.length, From: best[0], To: best[best.length - 1],
      Ongoing: ongoingRun && best[best.length - 1] === lastDay
    });
  });
  streaks.sort(function (a, b) { return (b.Ongoing - a.Ongoing) || b.Days - a.Days || a.StudentName.localeCompare(b.StudentName); });

  return {
    month: month,
    streakDays: minRun,
    slots: Array.from(slotMap.values()).map(function (b) { return Object.assign({ Slot: b.Slot }, out(b)); })
      .sort(function (a, b) { return slotOrder_(a.Slot) - slotOrder_(b.Slot); }),
    slotBatches: Array.from(slotBatch.values()).map(function (b) {
      return Object.assign({ BatchID: b.BatchID, BatchName: str_((batchById.get(b.BatchID) || {}).BatchName) || b.BatchID, Slot: b.Slot }, out(b));
    }),
    streaks: streaks.slice(0, 300)
  };
}

/** YYYY-MM-DD plus n days. */
function shiftDays_(iso, n) {
  const d = new Date(iso + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

/* ------------------------------------------------------------------ */
/* Home (Quick layout): today's status for each of my batches        */
/* ------------------------------------------------------------------ */

/** "date" (every centre) and "date|centre" keys from the Holidays tab. */
function holidaySet_() {
  const set = new Set();
  try {
    getSheetData_('Holidays').forEach(function (h) {
      const d = normalizeDate_(h.Date);
      if (!isValidDate_(d)) return;
      const c = str_(h.CentreID).trim();
      set.add(c ? d + '|' + c : d);
    });
  } catch (err) { /* no Holidays tab yet */ }
  return set;
}

/**
 * For the Quick Home page: for each active batch the user can access, whether today's attendance
 * is saved (present / absent, when) and which lecture time slots are recorded today. Also this
 * month's and last month's lecture attendance %, measured the same way as the Dashboard.
 */
function getTodayStatus() {
  const user = authorize_('report');
  const today = todayStr_(), month = today.slice(0, 7);
  const prevMonth = shiftDays_(month + '-01', -1).slice(0, 7);
  const batches = active_(getSheetData_('Batches')).filter(function (b) { return canAccessBatch_(user, b); });
  const ids = new Set(batches.map(function (b) { return str_(b.BatchID); }));
  const holidays = holidaySet_();
  const weekday = APP.WORKING_WEEKDAYS.indexOf(new Date(today + 'T00:00:00Z').getUTCDay()) >= 0;

  // lectures (date|batch|slot) of this and last month that have topics saved: only their attendance counts
  const withTopics = new Set(), sessionKey = new Map();
  getSheetData_('LectureSessions').forEach(function (s) {
    const bid = str_(s.BatchID), d = normalizeDate_(s.SessionDate);
    if (ids.has(bid) && (d.slice(0, 7) === month || d.slice(0, 7) === prevMonth)) sessionKey.set(str_(s.SessionID), d + '|' + bid + '|' + str_(s.TimeSlot).trim());
  });
  if (sessionKey.size) getSheetData_('LectureTopics').forEach(function (t) {
    const k = sessionKey.get(str_(t.SessionID));
    if (k) withTopics.add(k);
  });

  const daily = new Map(); // batch -> {present, absent, savedAt, by}
  const pct = { cur: { p: 0, a: 0 }, prev: { p: 0, a: 0 } };
  getSheetData_('AttendanceRecords').forEach(function (r) {
    const bid = str_(r.BatchID);
    if (!ids.has(bid)) return;
    const d = normalizeDate_(r.SessionDate), slot = str_(r.TimeSlot).trim(), st = str_(r.AttendanceStatus);
    if (slot) { // lecture attendance -> month % (only lectures with topics saved, like the Dashboard)
      if (!withTopics.has(d + '|' + bid + '|' + slot)) return;
      const m = d.slice(0, 7), bucket = m === month ? pct.cur : m === prevMonth ? pct.prev : null;
      if (bucket) { if (st === 'Present' || st === 'Late') bucket.p++; else if (st === 'Absent') bucket.a++; }
      return;
    }
    if (d !== today) return;
    if (!daily.has(bid)) daily.set(bid, { present: 0, absent: 0, savedAt: '', by: '' });
    const x = daily.get(bid), at = stamp_(r.UpdatedAt);
    if (st === 'Present') x.present++; else if (st === 'Absent') x.absent++;
    if (at > x.savedAt) { x.savedAt = at; x.by = str_(r.RecordedBy); }
  });

  const slotsToday = new Map(); // batch -> Set of slots
  getSheetData_('LectureSessions').forEach(function (s) {
    const bid = str_(s.BatchID);
    if (!ids.has(bid) || normalizeDate_(s.SessionDate) !== today) return;
    if (!slotsToday.has(bid)) slotsToday.set(bid, new Set());
    slotsToday.get(bid).add(str_(s.TimeSlot).trim());
  });

  const percent = function (b) { return b.p + b.a ? Math.round(b.p * 1000 / (b.p + b.a)) / 10 : null; };
  return {
    today: today,
    timeSlots: APP.TIME_SLOTS,
    month: { percent: percent(pct.cur), prevPercent: percent(pct.prev) },
    batches: batches.map(function (b) {
      const bid = str_(b.BatchID), centre = str_(b.CentreID).trim();
      return {
        BatchID: bid, BatchName: str_(b.BatchName) || bid,
        students: batchStudents_(b).length,
        workingDay: weekday && !holidays.has(today) && !holidays.has(today + '|' + centre),
        daily: daily.get(bid) || null,
        slots: Array.from(slotsToday.get(bid) || []).sort(function (x, y) { return slotOrder_(x) - slotOrder_(y); })
      };
    }).sort(function (a, b) { return a.BatchName.localeCompare(b.BatchName); })
  };
}
