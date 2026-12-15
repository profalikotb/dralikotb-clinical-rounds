const TITLE = 'Clinical Examination and Rounds';
const ZONE = 'Africa/Cairo';
const ADMISSION = [
  ['admissionId', 'Admission ID', 'text', true],
  ['patientName', 'Patient name', 'text', true],
  ['age', 'Age', 'text', false, 'e.g. 34 years or 6 months'],
  ['sex', 'Sex', ['Male', 'Female']],
  ['specialty', 'Specialty', 'text'],
  ['ward', 'Ward', 'text'],
  ['room', 'Room', 'text'],
  ['admissionDate', 'Admission date', 'date'],
  ['presentingComplaint', 'Presenting complaint', 'textarea'],
  ['workingDiagnosis', 'Working diagnosis', 'textarea'],
  ['previousAdmissionId', 'Readmission of', 'hidden'],
];
// Operative data: stored once per admission and shown in every follow-up note with the POD.
const OPERATION = [
  ['operationDate', 'Operation date', 'date'],
  ['surgeon', 'Surgeon', 'text'],
  ['procedure', 'Procedure', 'textarea', false, 'e.g. L4-L5 decompression and TLIF, pedicle screws L4-L5'],
  ['operativeFindings', 'Operative findings', 'textarea', false, 'Key intraoperative findings'],
  ['intraopEvents', 'Intraoperative events and complications', 'textarea', false,
    'Blood loss, dural tear, neuromonitoring changes, or none'],
  ['postopInstructions', 'Postoperative instructions', 'textarea', false,
    'Drain, mobilisation, brace, antibiotics, wound care'],
];
const PATIENT = [...ADMISSION, ...OPERATION];
const DEFAULT_SURGEON = 'Prof. Dr. Ali Kotb';
const REVIEW = [
  ['reviewAt', 'Review date and time (Cairo)', 'datetime-local', true],
  ['reviewType', 'Review type', ['Admission assessment', 'Daily round', 'Preoperative review',
    'Postoperative review', 'Discharge assessment', 'Other'], true],
  ['intervalHistory', 'Today: complaints and events', 'textarea', false, 'e.g. pain controlled, no fever'],
  ['generalExam', 'General examination', 'textarea'],
  ['focusedExam', 'Focused examination', 'textarea', false,
    'Findings relevant to the specialty. Record unexamined items explicitly.'],
  ['investigations', 'Investigations', 'textarea'],
  ['assessment', 'Assessment', 'textarea'],
  ['plan', 'Plan and pending actions', 'textarea'],
];
// One-tap phrases under each field. Edit freely; they only insert text.
const QUICK = {
  intraopEvents: ['Uneventful', 'Minimal blood loss', 'No dural tear', 'Dural tear repaired',
    'Stable neuromonitoring', 'Drain inserted'],
  postopInstructions: ['Mobilise POD 1', 'Drain to gravity', 'Brace when upright', 'Antibiotics 24 hours',
    'Log roll', 'Wound check POD 2', 'Stitch removal day 14'],
  intervalHistory: ['No new complaints', 'Pain controlled', 'Afebrile', 'No seizures', 'Headache improving',
    'Tolerating oral diet', 'Mobilising', 'Bowels and bladder normal'],
  generalExam: ['Conscious, oriented', 'GCS 15/15', 'Vitals stable', 'Afebrile', 'No pallor',
    'Chest clear', 'Calves soft, non-tender'],
  focusedExam: ['Pupils equal and reactive', 'No new focal deficit', 'Power 5/5 all limbs', 'Sensation intact',
    'Sphincters intact', 'Wound clean and dry', 'Drain in situ'],
  investigations: ['CBC', 'Electrolytes', 'Coagulation profile', 'CT brain', 'MRI', 'Results pending'],
  assessment: ['Stable', 'Improving', 'Static', 'Deteriorating, senior informed'],
  plan: ['Continue current management', 'Analgesia', 'DVT prophylaxis', 'Mobilise', 'Repeat labs',
    'Remove drain', 'Discuss with consultant', 'Plan discharge'],
};
// Copied by "Carry forward" (Follow-up Data and Assessment are left out so they are written fresh).
const CARRY = ['generalExam', 'focusedExam', 'investigations', 'plan'];

function keys_(fields) {
  return fields.map(field => field[0]);
}

function noteHeaders_() {
  return ['Review ID', 'Saved at (Cairo)', ...keys_(PATIENT), ...keys_(REVIEW), 'Generated note'];
}

function withLock_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = action();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

// Run once from Extensions → Apps Script in the destination spreadsheet (re-run after adding fields).
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('Open Apps Script from the destination spreadsheet.');
  withLock_(() => {
    const admissions = book.getSheetByName('Admissions') || book.insertSheet('Admissions');
    const notes = book.getSheetByName('ProgressNotes') || book.insertSheet('ProgressNotes');
    checkHeaders_(admissions, ['admissionId']);
    checkHeaders_(notes, ['Review ID', 'admissionId']);
    extendHeaders_(admissions, keys_(PATIENT));
    extendHeaders_(notes, noteHeaders_());

    // Keep previous clinical data and remove only the obsolete Admissions column.
    // ProgressNotes retains its historical hospitalNo values.
    const oldHospitalColumn = headers_(admissions).indexOf('hospitalNo');
    if (oldHospitalColumn !== -1) admissions.deleteColumn(oldHospitalColumn + 1);
    PropertiesService.getScriptProperties().setProperty('CLINICAL_ROUNDS_BOOK_ID', book.getId());
  });
}

function headers_(sheet) {
  return sheet.getLastColumn()
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    : [];
}

function checkHeaders_(sheet, required) {
  if (!sheet.getLastRow()) return;
  const names = headers_(sheet);
  if (required.some(key => !names.includes(key)) ||
      names.filter(Boolean).length !== new Set(names.filter(Boolean)).size) {
    throw new Error('Unexpected or duplicate headers in ' + sheet.getName() + '.');
  }
}

function requireHeaders_(sheet, names, required) {
  const missing = required.filter(key => !names.includes(key));
  if (missing.length) {
    throw new Error('Spreadsheet needs updating: run setup once from the Apps Script editor (missing ' +
      missing.join(', ') + ' in ' + sheet.getName() + ').');
  }
}

function extendHeaders_(sheet, required) {
  const names = headers_(sheet);
  const missing = required.filter(key => !names.includes(key));
  const needed = names.length + missing.length - sheet.getMaxColumns();
  if (needed > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), needed);
  if (missing.length) sheet.getRange(1, names.length + 1, 1, missing.length).setValues([missing]);
  sheet.setFrozenRows(1);
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('CLINICAL_ROUNDS_BOOK_ID');
  if (!id) throw new Error('Run setup in the spreadsheet before using this version.');
  return SpreadsheetApp.openById(id);
}

function admissionId_(value) {
  const id = String(value ?? '').trim();
  if (!/^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$/.test(id)) {
    throw new Error('Enter an admission ID using letters, digits, hyphens or underscores, starting with a letter or digit.');
  }
  return id;
}

function find_(sheet, names, key, value) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return 0;
  const col = names.indexOf(key) + 1;
  if (!col) throw new Error('Run setup to update the spreadsheet headers.');
  const match = sheet.getRange(2, col, count, 1).createTextFinder(value)
    .matchCase(true).matchEntireCell(true).findNext();
  return match ? match.getRow() : 0;
}

function record_(sheet, names, row) {
  const values = sheet.getRange(row, 1, 1, names.length).getDisplayValues()[0];
  return Object.fromEntries(names.map((key, index) => [key, values[index]]));
}

function admissionFields_(record) {
  const data = Object.fromEntries(keys_(PATIENT).map(key => [key, record[key] || '']));
  // Map older entries for display without changing their historical notes.
  data.sex = ({Man: 'Male', Woman: 'Female'})[data.sex] || data.sex;
  data.workingDiagnosis = data.workingDiagnosis || record.indication || '';
  return data;
}

// Kept for compatibility with older front ends.
function getAdmission(id) {
  id = admissionId_(id);
  const sheet = book_().getSheetByName('Admissions');
  const names = headers_(sheet);
  const row = find_(sheet, names, 'admissionId', id);
  return row ? admissionFields_(record_(sheet, names, row)) : null;
}

function loadAdmission(id) {
  id = admissionId_(id);
  const book = book_();
  const sheet = book.getSheetByName('Admissions');
  const names = headers_(sheet);
  const row = find_(sheet, names, 'admissionId', id);
  if (!row) return null;
  return {admission: admissionFields_(record_(sheet, names, row)), history: history_(book, id)};
}

// Latest reviews for one admission, newest first.
function history_(book, id, limit = 8) {
  const notes = book.getSheetByName('ProgressNotes');
  const names = headers_(notes);
  const count = notes.getLastRow() - 1;
  const col = names.indexOf('admissionId') + 1;
  if (count < 1 || !col) return [];
  const rows = notes.getRange(2, col, count, 1).createTextFinder(id)
    .matchCase(true).matchEntireCell(true).findAll().map(cell => cell.getRow());
  return rows.slice(-limit).map(row => {
    const rec = record_(notes, names, row);
    const item = {note: rec['Generated note'] || '', savedAt: rec['Saved at (Cairo)'] || ''};
    for (const key of keys_(REVIEW)) item[key] = rec[key] || '';
    return item;
  }).sort((a, b) => (b.reviewAt + b.savedAt).localeCompare(a.reviewAt + a.savedAt));
}

// Ward list: every admission with its latest review, most recently seen first.
function listAdmissions() {
  const book = book_();
  const admissions = book.getSheetByName('Admissions');
  const notes = book.getSheetByName('ProgressNotes');
  const names = headers_(admissions);
  const aCount = admissions.getLastRow() - 1;
  if (aCount < 1) return [];
  const rows = admissions.getRange(2, 1, aCount, names.length).getDisplayValues();

  const latest = {};
  const noteNames = headers_(notes);
  const nCount = notes.getLastRow() - 1;
  const cols = ['admissionId', 'reviewAt', 'reviewType'].map(key => noteNames.indexOf(key));
  if (nCount > 0 && cols.every(index => index >= 0)) {
    const [ids, times, types] = cols.map(index => notes.getRange(2, index + 1, nCount, 1).getDisplayValues());
    // Rows are appended in save order, so the last row per admission is the latest action,
    // even when a review was back-dated (e.g. a discharge entered with an earlier time).
    ids.forEach(([id], i) => {
      if (!id) return;
      const entry = latest[id] || (latest[id] = {at: '', type: '', count: 0});
      entry.count++;
      entry.at = times[i][0];
      entry.type = types[i][0];
    });
  }

  return rows.map(values => {
    const rec = Object.fromEntries(names.map((key, index) => [key, values[index]]));
    const item = admissionFields_(rec);
    const last = latest[item.admissionId] || {at: '', type: '', count: 0};
    return {...item, lastAt: last.at, lastType: last.type, reviews: last.count,
      discharged: last.type === 'Discharge assessment',
      dischargedAt: last.type === 'Discharge assessment' ? last.at : ''};
  }).filter(item => item.admissionId)
    .sort((a, b) => b.lastAt.localeCompare(a.lastAt))
    .slice(0, 300);
}

function validDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const date = new Date(value + 'T00:00:00Z');
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

// Runs on both server and client (injected with toString), so it must stay self-contained.
function makeNote(data) {
  const line = (label, value) => value ? label + ': ' + value : '';
  const dmy = v => /^\d{4}-\d{2}-\d{2}/.test(v || '') ? v.slice(8, 10) + '/' + v.slice(5, 7) + '/' + v.slice(0, 4) : '';
  const t12 = v => {
    const m = /T(\d{2}):(\d{2})/.exec(v || '');
    if (!m) return '';
    const h = Number(m[1]);
    return String(h % 12 || 12).padStart(2, '0') + ':' + m[2] + ' ' + (h < 12 ? 'AM' : 'PM');
  };
  const days = (from, to) => {
    if (!from || !to) return null;
    const d = Math.round((Date.parse(to.slice(0, 10) + 'T00:00:00Z') - Date.parse(from.slice(0, 10) + 'T00:00:00Z')) / 864e5);
    return Number.isFinite(d) && d >= 0 ? d : null;
  };
  const day = days(data.admissionDate, data.reviewAt);
  const pod = days(data.operationDate, data.reviewAt);
  const header = [
    data.reviewType || 'Progress note',
    [dmy(data.reviewAt), t12(data.reviewAt)].filter(Boolean).join(' '),
    day !== null ? 'Hospital day ' + (day + 1) : '',
    pod !== null ? 'POD ' + pod : '',
  ].filter(Boolean).join(' · ');
  const patient = [
    data.patientName, line('Admission ID', data.admissionId),
    line('Age', data.age), data.sex,
  ].filter(Boolean).join(' · ');
  const location = [
    data.specialty, data.ward ? 'Ward ' + data.ward : '',
    data.room ? 'Room ' + data.room : '',
  ].filter(Boolean).join(' · ');
  const dates = [line('Admitted', dmy(data.admissionDate)),
    data.previousAdmissionId ? 'Readmission (previous admission ' + data.previousAdmissionId + ')' : ''].filter(Boolean).join(' · ');
  const hasOp = !!(data.operationDate || data.procedure || data.operativeFindings);
  const operated = hasOp ? [dmy(data.operationDate), data.surgeon ? 'Surgeon: ' + data.surgeon : ''].filter(Boolean).join(' · ') : '';
  const sections = [
    [header, patient, location, dates],
    [line('Presenting complaint', data.presentingComplaint),
     line('Working diagnosis', data.workingDiagnosis)],
    [line('Operation', operated), line('Procedure', data.procedure),
     line('Operative findings', data.operativeFindings),
     line('Intraoperative events', data.intraopEvents),
     line('Postoperative instructions', data.postopInstructions)],
    [line('Interval history', data.intervalHistory),
     line('General examination', data.generalExam),
     line('Focused examination', data.focusedExam),
     line('Investigations', data.investigations)],
    [line('Assessment', data.assessment), line('Plan and pending actions', data.plan)],
  ];
  return sections.map(lines => lines.filter(Boolean).join('\n')).filter(Boolean).join('\n\n');
}

// Stops spreadsheet formula injection from clinical text.
function safe_(value) {
  value = String(value ?? '');
  return /^\s*[=+@-]/.test(value) || value.startsWith("'") ? "'" + value : value;
}

function writeRow_(sheet, names, data) {
  const values = names.map(key => safe_(data[key]));
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, names.length);
  range.setNumberFormat('@');
  range.setValues([values]);
}

function saveReview(payload) {
  const data = {};
  for (const [key, label, type, required] of [...PATIENT, ...REVIEW]) {
    const value = String(payload[key] ?? '').trim();
    if (required && !value) throw new Error(label + ' is required.');
    if (value.length > (type === 'textarea' ? 5000 : 200)) throw new Error(label + ' is too long.');
    if (value && Array.isArray(type) && !type.includes(value)) throw new Error('Select a valid ' + label + '.');
    data[key] = value;
  }
  data.admissionId = admissionId_(data.admissionId);
  if (data.previousAdmissionId) {
    data.previousAdmissionId = admissionId_(data.previousAdmissionId);
    if (data.previousAdmissionId === data.admissionId) throw new Error('A readmission needs a new admission ID.');
  }
  if (data.admissionDate && !validDate(data.admissionDate)) throw new Error('Enter a valid admission date.');
  if (data.operationDate && !validDate(data.operationDate)) throw new Error('Enter a valid operation date.');
  if (!/^\d{4}-\d{2}-\d{2}T(?:[01]\d|2[0-3]):[0-5]\d$/.test(data.reviewAt) ||
      !validDate(data.reviewAt.slice(0, 10))) throw new Error('Enter a valid review date and time.');
  if (data.admissionDate && data.reviewAt.slice(0, 10) < data.admissionDate) {
    throw new Error('Review date must be on or after the admission date.');
  }
  if (data.surgeon === DEFAULT_SURGEON && !data.operationDate && !data.procedure && !data.operativeFindings) {
    data.surgeon = '';
  }
  if (!REVIEW.slice(2).some(([key]) => data[key])) throw new Error('Enter at least one clinical entry.');
  const id = String(payload.reviewId || '');
  if (!/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(id)) throw new Error('Invalid review ID.');

  return withLock_(() => {
    const book = book_();
    const admissions = book.getSheetByName('Admissions');
    const notes = book.getSheetByName('ProgressNotes');
    const admissionHeaders = headers_(admissions);
    const noteHeaders = headers_(notes);
    requireHeaders_(admissions, admissionHeaders, keys_(PATIENT));
    requireHeaders_(notes, noteHeaders, noteHeaders_());
    const savedRow = find_(notes, noteHeaders, 'Review ID', id);
    if (savedRow) return {note: record_(notes, noteHeaders, savedRow)['Generated note'], duplicate: true};

    const row = find_(admissions, admissionHeaders, 'admissionId', data.admissionId);
    if (row) {
      const previous = record_(admissions, admissionHeaders, row);
      const current = admissionFields_(previous);
      if (current.patientName && data.patientName && current.patientName !== data.patientName) {
        throw new Error('Patient name differs for this admission ID. Load the admission or use a different ID.');
      }
      // Preserve omitted details and update only populated admission fields.
      for (const key of keys_(PATIENT)) {
        data[key] = data[key] || current[key];
        if (data[key] !== previous[key]) {
          admissions.getRange(row, admissionHeaders.indexOf(key) + 1).setNumberFormat('@').setValue(safe_(data[key]));
        }
      }
    } else {
      if (data.previousAdmissionId && !find_(admissions, admissionHeaders, 'admissionId', data.previousAdmissionId)) {
        throw new Error('Previous admission ' + data.previousAdmissionId + ' was not found.');
      }
      writeRow_(admissions, admissionHeaders, data);
    }

    const note = makeNote(data);
    writeRow_(notes, noteHeaders, {
      ...data, 'Review ID': id,
      'Saved at (Cairo)': Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd HH:mm:ss'),
      'Generated note': note,
    });
    return {note, admission: admissionFields_(data), history: history_(book, data.admissionId)};
  });
}

function esc_(value) {
  return String(value).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'})[c]);
}

function fields_(fields) {
  return fields.map(([key, label, type, required, help]) => {
    const id = 'f-' + key;
    if (type === 'hidden') return '<input type="hidden" id="' + id + '" name="' + key + '">';
    const req = required ? ' required' : '';
    const star = required ? ' <b class="req">*</b>' : '';
    const hint = ' placeholder="' + (help ? esc_(help) : ' ') + '"';
    const wide = type === 'textarea' || (Array.isArray(type) && type.length > 3);
    let head, input;
    if (Array.isArray(type)) {
      head = '<span class="flabel" id="' + id + '">' + esc_(label) + star + '</span>';
      input = '<div class="pills" role="radiogroup" aria-labelledby="' + id + '">' + type.map(value =>
        '<label class="pill"><input type="radio" name="' + key + '" value="' + esc_(value) + '"' + req + '><span>' +
        esc_(value) + '</span></label>').join('') + '</div>';
    } else {
      head = '<label class="flabel" for="' + id + '">' + esc_(label) + star + '</label>';
      input = type === 'textarea'
        ? '<textarea id="' + id + '" name="' + key + '" rows="2" maxlength="5000"' + req + hint + '></textarea>'
        : '<input id="' + id + '" name="' + key + '" type="' + type + '" maxlength="200"' + req + hint + '>';
    }
    const chips = QUICK[key] ? '<div class="chips">' + QUICK[key].map(text =>
      '<button type="button" class="chip" data-for="' + key + '" data-text="' + esc_(text) + '">+ ' + esc_(text) +
      '</button>').join('') + '</div>' : '';
    return '<div class="field' + (wide ? ' wide' : '') + '">' + head + input + chips + '</div>';
  }).join('');
}

function doGet() {
  const config = {
    zone: ZONE,
    surgeon: DEFAULT_SURGEON,
    review: keys_(REVIEW),
    notes: keys_(REVIEW).slice(2),
    carry: CARRY,
  };
  return HtmlService.createHtmlOutput(`<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<style>
:root{color-scheme:light;--ink:#13263b;--muted:#5a6d84;--line:#dde6f0;--bg:#eef3f8;--blue:#245bd5;--blue-soft:#e9f0ff;
  --teal:#087f77;--teal-soft:#e2f5f1;--purple:#5b3fa6;--purple-soft:#f1ebff;--amber:#9a5800;--amber-soft:#fff4df;
  --green:#11703f;--green-soft:#e3f6ea;--red:#a1262d;--red-soft:#fdecec;--r:14px}
*{box-sizing:border-box}
[hidden]{display:none !important}
body{margin:0;background:radial-gradient(1200px 500px at 85% -10%,#dfe9ff 0%,transparent 60%),var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;
  -webkit-font-smoothing:antialiased}
.top{position:sticky;top:0;z-index:5;display:flex;align-items:center;justify-content:space-between;gap:12px;
  padding:9px clamp(12px,2.5vw,28px);background:linear-gradient(110deg,#132b52,#1f448a 60%,#1d6f80);color:#fff;
  box-shadow:0 4px 18px #13294d33}
.brand{display:flex;align-items:center;gap:11px;min-width:0}
.mark{display:grid;place-items:center;flex:0 0 36px;height:36px;border-radius:11px;background:#ffffff22;
  border:1px solid #ffffff4d;font-size:23px;font-weight:700}
h1{margin:0;font-size:clamp(1rem,2vw,1.25rem);letter-spacing:-.02em;line-height:1.2;white-space:nowrap;overflow:hidden;
  text-overflow:ellipsis}
#clock{display:block;font-size:.76rem;opacity:.8}
.wrap{max-width:1500px;margin:auto;padding:14px clamp(10px,2vw,24px) 96px}
.app{display:grid;grid-template-columns:285px minmax(0,1fr);gap:14px;align-items:start}
.main{display:grid;grid-template-columns:minmax(0,1.45fr) minmax(300px,1fr);gap:14px;align-items:start}
.stack{display:grid;gap:14px;min-width:0}
fieldset{border:0;margin:0;padding:0;min-width:0}
.card{background:#fff;border:1px solid var(--line);border-radius:var(--r);box-shadow:0 3px 14px #142d550a;overflow:hidden;min-width:0}
.card-head{display:flex;align-items:center;gap:10px;padding:10px 16px;background:var(--blue-soft);color:#21459f;
  border-bottom:1px solid #dbe5fb}
.review .card-head{background:var(--teal-soft);color:#076860;border-color:#cdebe5}
.note .card-head{background:var(--purple-soft);color:#4e3391;border-color:#e5dbfa}
.op .card-head{background:#fff1e6;color:#8a3f00;border-color:#f6dcc4}
.main>*,.stack>*,.grid>*,form,details{min-width:0}
.stack{contain:inline-size}
.hist .card-head{background:#f3f5f9;color:#3b4d66;border-color:var(--line)}
h2{margin:0;font-size:1rem;letter-spacing:-.01em;flex:1}
.card-body{padding:14px 16px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px 14px}
.wide{grid-column:1/-1}
.field{display:grid;align-content:start;gap:5px;min-width:0}
.flabel{font-weight:650;font-size:.85rem;color:#2a3e58}
.req{color:var(--red)}
input,textarea,select,button{font:inherit;color:inherit}
input:not([type=radio]):not([type=checkbox]),textarea{width:100%;min-width:0;background:#f8faff;border:1px solid #c8d5e4;
  border-radius:9px;padding:9px 11px;font-size:16px;min-height:42px;transition:border-color .15s,background .15s}
input:not([type=radio]):not([type=checkbox]):focus,textarea:focus{background:#fff;border-color:#7da0ea}
textarea{resize:vertical;line-height:1.45;overflow:hidden}
input[type=text]:not(:placeholder-shown),textarea:not(:placeholder-shown){border-inline-start:4px solid #22b39a}
textarea.carried{background:var(--amber-soft);border-color:#ecbd6f}
::placeholder{color:#97a6b8}
:focus-visible{outline:3px solid #356ce2;outline-offset:2px}
button{cursor:pointer;min-height:40px;padding:7px 13px;font-weight:650;font-size:.88rem;border:1px solid #cbd9eb;
  border-radius:9px;background:#f5f8ff;color:#254681;transition:background .15s}
button:hover:not(:disabled){background:#e6eeff}
button:disabled{cursor:default;opacity:.55}
.primary{background:linear-gradient(135deg,#2563eb,#6d4be0);color:#fff;border-color:transparent;box-shadow:0 4px 14px #3b4fd833}
.primary:hover:not(:disabled){background:linear-gradient(135deg,#1d4fd0,#5a38c9)}
.top .ghost{background:#ffffff1f;color:#fff;border-color:#ffffff55}
.top .ghost:hover{background:#ffffff33}
.icon{min-height:32px;padding:2px 9px;font-size:1rem}
kbd{font:600 .68rem system-ui;padding:1px 5px;border-radius:5px;background:#ffffff2e;margin-inline-start:6px}
.actions{display:flex;flex-wrap:wrap;gap:7px;margin-top:12px}
.actions .primary{flex:1 1 100%}
.pills{display:flex;flex-wrap:wrap;gap:6px}
.pill{position:relative;display:inline-flex}
.pill input{position:absolute;inset:0;width:100%;height:100%;margin:0;opacity:0;cursor:pointer}
.pill span{display:inline-flex;align-items:center;min-height:36px;padding:5px 13px;border:1px solid #c9d6e6;border-radius:99px;
  background:#f8faff;font-size:.84rem;font-weight:600;color:#2c4a75;transition:all .15s}
.pill:hover span{border-color:#8fb0e8}
.pill input:checked+span{background:var(--teal);border-color:var(--teal);color:#fff}
.pill input:focus-visible+span{outline:3px solid #356ce2;outline-offset:2px}
.chips{display:flex;flex-wrap:wrap;gap:5px}
.chip{min-height:28px;padding:2px 10px;border-radius:99px;font-size:.76rem;font-weight:600;background:#f3f6fa;
  border:1px dashed #c3d2e4;color:#3d5a80}
.chip:hover:not(:disabled){background:var(--teal-soft);border:1px solid #9fd8cd;color:var(--teal)}
.banner{display:flex;flex-wrap:wrap;align-items:center;gap:6px 8px;padding:11px 16px;border-radius:var(--r);background:#fff;
  border:1px solid var(--line);border-inline-start:5px solid var(--blue);box-shadow:0 3px 14px #142d550a}
.banner strong{font-size:1.05rem;margin-inline-end:4px}
.tag{font-size:.76rem;padding:2px 9px;border-radius:99px;background:#eef2f8;color:#43566f;font-weight:650}
.tag.day{background:var(--blue-soft);color:var(--blue)}
.tag.pod{background:var(--purple-soft);color:var(--purple)}
.banner .dx{flex-basis:100%;font-size:.84rem;color:var(--muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
details.adm>summary{list-style:none;cursor:pointer}
details.adm>summary::-webkit-details-marker{display:none}
details.adm>summary::after{content:"▾";font-size:1rem;transition:transform .2s}
details.adm:not([open])>summary::after{transform:rotate(-90deg)}
details.adm:not([open])>summary{border-bottom:0}
.hint{font-size:.76rem;font-weight:500;opacity:.75}
.progress{display:flex;align-items:center;gap:8px;font-size:.78rem;font-weight:650}
.bar{width:84px;height:6px;border-radius:9px;background:#c9e7e0;overflow:hidden}
.bar i{display:block;height:100%;width:0;background:var(--teal);transition:width .25s}
.carry{display:flex;flex-wrap:wrap;align-items:center;gap:6px 10px;margin-bottom:12px;padding:9px 11px;border-radius:10px;
  background:var(--amber-soft);border:1px solid #f1d49e}
.carry button{background:#fff;border-color:#ecc57e;color:#7a4700}
.carry small{color:var(--amber);font-size:.78rem}
.roster-card{position:sticky;top:68px;max-height:calc(100vh - 84px);display:flex;flex-direction:column}
.roster-card .card-body{display:flex;flex-direction:column;gap:8px;min-height:0;overflow:hidden}
.roster{flex:1 1 auto}
.count{font-size:.76rem;font-weight:650;opacity:.75}
.toggle{display:flex;align-items:center;gap:7px;font-size:.8rem;color:var(--muted);cursor:pointer}
.roster{display:grid;gap:6px;align-content:start;overflow:auto;padding:2px;min-height:0}
.pt{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:1px 8px;width:100%;text-align:start;padding:8px 10px;
  border:1px solid var(--line);border-radius:11px;background:#fbfcff;font-weight:400;min-height:0}
.pt:hover:not(:disabled){border-color:#b5c9ef;background:var(--blue-soft)}
.pt{border-inline-start:4px solid #cfd9e6}
.pt.st-due{border-inline-start-color:#f59e0b}
.pt.st-postop{border-inline-start-color:#7c3aed;background:#faf7ff}
.pt.st-seen{border-inline-start-color:#16a34a;background:#f6fcf8}
.pt.st-off{opacity:.7}
.badge.postop{background:#efe7ff;color:#6a32d6}
.pt.active{border-color:var(--blue);background:#f2f6ff;box-shadow:0 0 0 2px #245bd51f}
.pt-name{font-weight:700;font-size:.9rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pt-meta,.pt-dx{grid-column:1/-1;font-size:.76rem;color:var(--muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pt-dx{color:#3f5370}
.badge{align-self:center;font-size:.68rem;font-weight:750;padding:1px 8px;border-radius:99px;white-space:nowrap}
.badge.ok{background:var(--green-soft);color:var(--green)}
.badge.due{background:var(--amber-soft);color:var(--amber)}
.badge.off{background:#eef1f5;color:#66768a}
.muted{color:var(--muted);font-size:.84rem;margin:4px 2px}
.note{overflow:visible}
.note .card-head{border-radius:var(--r) var(--r) 0 0}
.note-actions{position:sticky;top:58px;z-index:3;margin:-14px -16px 12px;padding:12px 16px;background:#fff;border-bottom:1px solid var(--line);box-shadow:0 6px 12px -10px #142d5540}
pre{margin:0;padding:13px 14px;border:1px solid #e2dcf1;background:#fbf9ff;border-radius:11px;color:#24334d;font:inherit;
  font-size:.9rem;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.6}
.hist details{border:1px solid var(--line);border-radius:10px;margin-bottom:7px;background:#fbfcfe}
.hist summary{cursor:pointer;padding:8px 11px;font-size:.84rem;font-weight:650;color:#30455f}
.hist pre{border:0;border-top:1px solid var(--line);border-radius:0 0 10px 10px;max-height:340px;font-size:.84rem}
#toast{position:fixed;left:50%;bottom:22px;z-index:9;max-width:min(560px,calc(100vw - 24px));transform:translate(-50%,20px);
  opacity:0;pointer-events:none;padding:10px 16px;border-radius:11px;background:#14253d;color:#fff;font-size:.88rem;
  box-shadow:0 10px 30px #0d1b3040;transition:all .2s}
#toast.show{opacity:1;transform:translate(-50%,0)}
#toast[data-state=success]{background:#0f5f3a}
#toast[data-state=error]{background:#8f1f26}
#toast[data-state=warn]{background:#8a4f00}
body.busy .save-btn .lbl::after{content:"…"}
.mobilebar{display:none;position:fixed;left:0;right:0;bottom:0;z-index:6;gap:10px;align-items:center;
  padding:9px 14px calc(9px + env(safe-area-inset-bottom));background:#fffffff2;backdrop-filter:blur(8px);
  border-top:1px solid var(--line)}
.mobilebar .primary{flex:1}
#mProgress{font-size:.8rem;font-weight:650;color:var(--teal)}
.howto{position:relative;display:block;margin:0 0 12px;padding:9px 12px 9px 32px;border-radius:10px;background:#f2f7fe;
  border:1px solid #d9e6f7;color:#33506f;font-size:.83rem;line-height:1.5}
.howto::before{content:"ⓘ";position:absolute;left:12px;top:9px;font-weight:800;color:var(--blue)}
.roster-card .howto{margin:0}
body.notips .howto{display:none}
body.idle .main,body.idle .mobilebar{display:none !important}
.welcome{display:none}
body.idle .welcome{display:block}
.welcome .card-body{padding:clamp(18px,3vw,30px)}
.welcome h2{font-size:1.35rem;margin-bottom:6px}
.welcome .lead{margin:0 0 16px;color:var(--muted)}
.steps{margin:0 0 18px;padding:0;list-style:none;display:grid;gap:12px;counter-reset:s}
.steps li{counter-increment:s;display:flex;gap:12px;align-items:flex-start}
.steps li::before{content:counter(s);flex:0 0 28px;height:28px;border-radius:50%;display:grid;place-items:center;
  background:var(--blue);color:#fff;font-weight:700;font-size:.9rem}
.welcome .actions .primary{flex:0 1 auto}
.welcome .rule{display:block;margin-top:16px;padding:10px 12px;border-radius:10px;background:var(--amber-soft);color:var(--amber);font-size:.84rem}
.step{display:inline-grid;place-items:center;flex:0 0 24px;height:24px;border-radius:50%;border:1.5px solid currentColor;
  font-size:.78rem;font-weight:800}
.dup{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;margin-bottom:12px;padding:10px 12px;border-radius:10px;
  background:var(--red-soft);color:var(--red);font-weight:650;font-size:.86rem}
.dup button{min-height:34px;background:#fff;border-color:#e7b3b6;color:var(--red)}
.note{scroll-margin-top:70px}
.after{margin:0 0 12px;padding:12px 14px;border-radius:11px;background:var(--green-soft);color:var(--green);font-weight:700}
.after .actions{margin-top:8px}
.after .actions .primary{background:var(--green);border-color:var(--green);flex:1 1 auto}
.banner .close{margin-inline-start:auto;min-height:30px;padding:2px 11px;font-size:.8rem}
.help{position:fixed;inset:0;z-index:20;background:#0d1b3066;display:grid;place-items:center;padding:16px}
.help .card{max-width:540px;width:100%}
.help ol{margin:0;padding-inline-start:20px;display:grid;gap:8px}
.top-actions{display:flex;gap:8px}
.round{padding:11px 12px;border-radius:12px;background:linear-gradient(135deg,#eef4ff,#f4efff);border:1px solid #dfe4fb}
.round.done{background:linear-gradient(135deg,#e5f8ee,#e9fbf5);border-color:#bfe8d1}
.round-top{display:flex;justify-content:space-between;align-items:baseline;gap:8px;font-size:.84rem;color:#2b3f63}
.round-top span{font-weight:800;font-size:1rem;color:#4338ca}
.round.done .round-top span,.round.done .round-top b{color:var(--green)}
.round-bar{height:8px;margin-top:7px;border-radius:9px;background:#dfe5f5;overflow:hidden}
.round-bar i{display:block;height:100%;width:0;border-radius:9px;background:linear-gradient(90deg,#f59e0b,#22c55e);transition:width .4s}
.round small{display:block;margin-top:5px;font-size:.74rem;color:var(--muted)}
.step{transition:all .2s}
.step.part{background:#fff3d6;border-color:#e0a100;color:#9a6700}
.step.done{background:var(--green);border-color:var(--green);color:#fff}
.checks{display:flex;flex-wrap:wrap;align-items:center;gap:6px;margin:0 0 12px}
.checks .qlabel{font-size:.78rem;font-weight:750;color:#3b4d66;margin-inline-end:2px}
.checks button{min-height:28px;padding:2px 10px;border-radius:99px;font-size:.76rem}
.checks .ok{background:var(--green-soft);border-color:#b7e3c8;color:var(--green)}
.checks .miss{background:#fff;border:1px dashed #e0a100;color:#9a6700}
.checks .alert{background:var(--red-soft);border-color:#efb7ba;color:var(--red)}
@media(max-width:1180px){
  .app{grid-template-columns:1fr}
  .roster-card{position:static;max-height:none}
  .roster{grid-auto-flow:column;grid-auto-columns:minmax(220px,250px);overflow-x:auto;scroll-snap-type:x proximity;padding-bottom:6px}
  .pt{scroll-snap-align:start}
}
@media(max-width:860px){
  .main{grid-template-columns:1fr}
  .note{position:static}
  pre{max-height:none}
  .mobilebar{display:flex}
  #toast{bottom:78px}
  kbd{display:none}
}
@media(max-width:520px){
  .grid{grid-template-columns:1fr}
  .card-body,.card-head{padding-inline:12px}
  .wrap{padding-inline:8px}
  #newPt .lbl{display:none}
}
@media print{
  @page{size:A4;margin:14mm}
  body{background:#fff}
  body *{visibility:hidden}
  #preview,#preview *{visibility:visible}
  #preview{position:absolute;left:0;top:0;width:100%;max-height:none;overflow:visible;border:0;background:#fff;
    font-size:11pt;color:#000}
}

/* ===== Ali Kotb 2026 interface refresh: visual-only, retains existing Sheet APIs ===== */
:root{--ink:#10243d;--muted:#5b6b83;--bg:#eef4fc;--blue:#2355df;--teal:#087b76;--r:20px}
body{background:linear-gradient(125deg,#eff6ff 0%,#f7fbff 47%,#f0fdf9 100%);font-size:15px}
.top{padding:15px clamp(14px,3vw,42px);background:linear-gradient(112deg,#102b54 0%,#274f99 54%,#087f88 100%);box-shadow:0 8px 28px #153a7133}
.mark{background:#ffffff25;border-radius:14px;width:45px;height:45px;font-size:28px}
.top h1{font-size:clamp(1.05rem,2.2vw,1.45rem);font-weight:800}
.wrap{max-width:1550px;padding-top:22px}
.app{grid-template-columns:280px minmax(0,1fr);gap:18px}
.main{grid-template-columns:minmax(0,1.25fr) minmax(320px,.8fr);gap:18px}
.stack{gap:16px}.card{border:1px solid #d8e5f5;box-shadow:0 8px 30px #143e7c0d;border-radius:20px}
.card-head{padding:15px 19px;background:linear-gradient(110deg,#eaf0ff,#f5f8ff);color:#1c409a}
.review .card-head{background:linear-gradient(105deg,#d9fbf1,#effdf9);color:#086e62}
.op .card-head{background:linear-gradient(105deg,#fff0dc,#fff9ed);color:#965000}
.note .card-head{background:linear-gradient(105deg,#eee7ff,#f9f6ff);color:#593aa4}
.card-body{padding:17px 19px}
h2{font-size:1.08rem;font-weight:800}.flabel{font-weight:700;color:#253855}
input:not([type=radio]):not([type=checkbox]),textarea{background:#fbfdff;border:1.5px solid #d2dfed;border-radius:12px;padding:11px 13px;box-shadow:inset 0 1px 2px #12345608}
input:not([type=radio]):not([type=checkbox]):focus,textarea:focus{border-color:#4a82ed;box-shadow:0 0 0 4px #245bd516;outline:none}
textarea{min-height:76px} .grid{gap:13px 16px}
button{border-radius:12px;transition:transform .13s ease,background .15s ease,box-shadow .15s ease}
button:hover:not(:disabled){transform:translateY(-1px)}
.primary{background:linear-gradient(110deg,#2459dc,#6549d8);box-shadow:0 5px 14px #3459dd32}
.chip{background:#eff6ff;border:1px solid #d3e4ff;color:#2d5b97}.chip:hover:not(:disabled){background:#dff9f3;color:#0c796e}
.roster-card{top:86px;max-height:calc(100vh - 108px)}.pt{padding:12px;border-radius:13px;background:white;box-shadow:0 2px 7px #102b5408}
.pt.active{background:#edf4ff;border-color:#5680e8}.pt-name{font-size:.96rem}
.banner{background:linear-gradient(95deg,#ffffff,#eef7ff);border-inline-start:6px solid #2459d9;padding:14px 16px}
.note-actions{top:72px}.note pre{background:#fbfaff;line-height:1.75}
/* New one-tap navigation between the three stages of a clinical encounter */
.quicknav{display:flex;align-items:center;gap:9px;flex-wrap:wrap;margin-bottom:15px;padding:11px;background:#ffffffea;border:1px solid #dce8f4;border-radius:18px;box-shadow:0 3px 18px #173b7020}
.quicknav .navlabel{font-size:.76rem;font-weight:800;color:#60738d;margin:0 7px}
.quicknav button{background:#f1f6ff;border:1px solid #d8e4fa;color:#27466f;border-radius:999px;min-height:35px;padding:6px 13px;font-size:.82rem}
.quicknav button[data-target="review-section"]{background:#e0faf1;border-color:#b8ecdb;color:#076a5d}
.quicknav button[data-target="note-section"]{background:#f1ebff;border-color:#dfcffc;color:#5b42a0}
.quicknav button:hover{box-shadow:0 4px 12px #224e981f}
.section-sub{margin:-2px 0 12px;color:#72819a;font-size:.8rem}
body.notips .howto{display:none}
/* Readability and consistently visible clinical guidance */
.workflow-explain{display:flex;flex-wrap:wrap;align-items:center;gap:8px 12px;margin:0 0 12px;padding:13px 15px;background:linear-gradient(110deg,#ecfdf5,#eff6ff);border:1px solid #c5e7e1;border-radius:15px;color:#184e61;font-size:.88rem}
.workflow-explain strong{font-size:.95rem;color:#0e475b;margin-right:6px}
.workflow-explain span{background:#fff;border:1px solid #d4e7ef;border-radius:9px;padding:6px 10px;font-weight:700}
.howto{display:block;font-size:.9rem;line-height:1.65;padding:13px 15px 13px 34px;background:#f0f7ff;color:#264563;border-left:4px solid #4682e3;border-radius:12px}
.howto b{color:#0b3e8a}
.card-head h2{font-size:1.15rem}
.flabel{font-size:.95rem}
.pill span{min-height:42px;font-size:.92rem}
.chip{min-height:34px;font-size:.83rem}
.quicknav button{font-size:.9rem;font-weight:750;min-height:42px}
.review .card-body{background:linear-gradient(#fff,#fcfffe)}
#operationCard:not([open])>.card-head{border-bottom:0}
#operationCard:not([open])>.card-head::after{content:'Click to enter operative details';font-size:.76rem;font-weight:600;color:#8a5000}
@media(max-width:650px){.workflow-explain{gap:6px}.workflow-explain span{flex:1 1 44%;font-size:.78rem}.howto{font-size:.87rem}.card-head h2{font-size:1.04rem}}
body.idle .quicknav{display:none}
@media(max-width:1180px){.app{grid-template-columns:1fr}.roster-card{position:static;max-height:none}.quicknav{position:relative}}
@media(max-width:860px){.main{grid-template-columns:1fr}.note-actions{top:0}}
@media(max-width:520px){.top{padding:10px 12px}.top-actions{gap:5px}.quicknav{gap:5px;padding:9px}.quicknav .navlabel{display:none}.quicknav button{padding:7px 10px;flex:1 1 auto}.card-body{padding:13px}.wrap{padding-top:12px}.grid{grid-template-columns:1fr}}
@media print{.quicknav{display:none}}
/* Simplified layout: one path, fewer competing controls */
.review .progress,#fresh,.note-actions kbd{display:none}
.brand>div{min-width:0}.top-actions{flex:0 0 auto}
@media(max-width:520px){.top h1{font-size:.98rem}.mark{width:34px;height:34px;flex-basis:34px;font-size:22px}}
.workflow-explain,.quicknav{display:none}
.welcome .steps li{font-size:1.02rem}
.howto{padding:9px 12px 9px 32px;font-size:.88rem;line-height:1.5}
.howto::before{top:9px}
.note-actions .save-btn{min-height:50px;font-size:1.02rem}
.tag.off{background:#eef1f5;color:#56657a}.tag.readm{background:#fff0e0;color:#a14d00}
.banner .readmit{background:linear-gradient(110deg,#0f9f7a,#087f88);color:#fff;border-color:transparent}
</style></head><body>
<header class="top">
  <div class="brand"><span class="mark" aria-hidden="true">+</span>
    <div><h1>${TITLE}</h1><span id="clock"></span></div></div>
  <div class="top-actions"><button type="button" id="helpBtn" class="ghost" aria-label="How to use">?</button>
  <button type="button" id="newPt" class="ghost">+ <span class="lbl">New admission</span></button></div>
</header>
<div class="wrap"><div class="app">
<aside class="card roster-card" aria-labelledby="roster-title">
  <div class="card-head"><h2 id="roster-title">Ward list</h2><span id="rosterCount" class="count"></span>
    <button type="button" id="refresh" class="icon" title="Refresh list" aria-label="Refresh list">↻</button></div>
  <div class="card-body">
    <div class="round" id="roundBox"><div class="round-top"><b id="roundText">Today's round</b><span id="roundPct">0%</span></div>
      <div class="round-bar"><i id="roundBar"></i></div><small id="roundSub"></small></div>
    <input id="search" type="search" placeholder="Search name, ID, ward, diagnosis ( / )" aria-label="Search patients">
    <label class="toggle"><input type="checkbox" id="showDischarged"> Show discharged</label>
    <div id="roster" class="roster"><p class="muted">Loading patients…</p></div>
  </div>
</aside>
<form id="form" autocomplete="off" novalidate>
<section class="card welcome" id="welcome" aria-labelledby="welcome-title"><div class="card-body">
  <h2 id="welcome-title">Start your round</h2>
  <p class="lead">Every patient, every day: 3 steps.</p>
  <ol class="steps">
    <li><span><b>Tap the patient</b> in the ward list. <b>Amber</b> = not seen today.</span></li>
    <li><span><b>Write today's findings.</b> Tap the <b>+</b> phrases or type.</span></li>
    <li><span><b>Press Save.</b> Then go to the next patient.</span></li>
  </ol>
  <div class="actions"><button type="button" class="primary" id="startDue">Open next due patient →</button>
    <button type="button" id="startNew">+ New admission</button></div>
  <span class="rule"><b>New admission</b> is only for a patient admitted today. Patient already on the ward? Tap them in the list.</span>
</div></section>
<fieldset id="fields"><div class="main">
  <div class="stack">
    <div id="banner" class="banner" aria-live="polite"></div>
    <details class="card adm" id="admissionCard" open>
      <summary class="card-head"><span class="step" id="step1">1</span><h2>Patient details</h2><span class="hint">tap to edit</span></summary>
      <div class="card-body"><p class="howto">Already filled for existing patients: change only what changed (e.g. room).</p><div class="dup" id="dupWarn" hidden></div><div class="grid">${fields_(ADMISSION)}</div>
        <div class="actions"><button type="button" id="loadId">Find by admission ID</button></div></div>
    </details>
    <details class="card adm op" id="operationCard" open>
      <summary class="card-head"><span class="step" id="step2">2</span><h2>Operation · optional</h2><span class="hint" id="opHint">Optional · open if operated</span></summary>
      <div class="card-body"><p class="howto">Fill <b>once</b> after surgery. Leave empty if not operated.</p><div class="grid">${fields_(OPERATION)}</div></div>
    </details>
    <section class="card review" id="review-section" aria-labelledby="review-title">
      <div class="card-head"><span class="step" id="step3">3</span><h2 id="review-title">Today's review</h2>
        <span class="progress"><span id="progressText"></span><span class="bar"><i id="progressBar"></i></span></span></div>
      <div class="card-body">
        <p class="howto">Tap <b>+</b> phrases or type. On the day the patient leaves, choose <b>Discharge assessment</b>.</p>
        <div class="carry" id="carryBox" hidden><button type="button" id="carry">↺ Carry forward last exam and plan</button>
          <small>Fills empty fields only. Amber fields must be checked before saving.</small></div>
        <div class="grid">${fields_(REVIEW)}</div>
      </div>
    </section>
    <section class="card hist" id="historyCard" hidden aria-labelledby="hist-title">
      <div class="card-head"><h2 id="hist-title">Previous reviews</h2></div>
      <div class="card-body"><div id="history"></div></div>
    </section>
  </div>
  <section class="card note" id="note-section" aria-labelledby="note-title">
    <div class="card-head"><span class="step" id="step4">4</span><h2 id="note-title">Note and save</h2></div>
    <div class="card-body">
      <p class="howto">Read the note, then press <b>Save review</b>.</p>
      <div class="after" id="afterSave" hidden>✓ Review saved
        <div class="actions"><button type="button" class="primary" id="nextDue">Next due patient →</button>
          <button type="button" id="againSame">Another review, same patient</button></div></div>
      <div class="actions note-actions">
        <button class="primary save-btn" type="submit"><span class="lbl">Save review</span><kbd>Ctrl S</kbd></button>
        <button type="button" id="copy">Copy</button>
        <button type="button" id="share">Share</button>
        <button type="button" id="print">Print</button>
        <button type="button" id="fresh">Another review</button>
      </div>
      <div class="checks" id="checks" aria-label="Note completeness"></div>
      <pre id="preview" tabindex="0" aria-label="Generated note"></pre></div>
  </section>
</div></fieldset>
<div class="mobilebar"><span id="mProgress"></span>
  <button type="submit" class="primary save-btn"><span class="lbl">Save review</span></button></div>
</form>
</div></div>
<div id="toast" role="status" aria-live="polite"></div>
<div class="help" id="helpBox" hidden><section class="card" role="dialog" aria-labelledby="help-title">
  <div class="card-head"><h2 id="help-title">How to use</h2><button type="button" class="icon" id="helpClose" aria-label="Close">✕</button></div>
  <div class="card-body"><ol>
    <li><b>Ward list:</b> tap a patient. Amber <b>Due</b> = not seen today, green = seen today.</li>
    <li><b>New admission</b> only for a patient admitted today. Typing a name that is already on the ward shows a red warning; open the existing record instead.</li>
    <li><b>Operation:</b> fill once after surgery. It appears in every later note with the POD.</li>
    <li><b>Today's review:</b> tap + phrases to insert text. <b>Carry forward</b> copies the last exam in amber; edit it after re-examining.</li>
    <li><b>Save</b> (Ctrl S), then <b>Next due patient</b>. Choose <b>Discharge assessment</b> to remove the patient from the list.</li>
  </ol></div></section></div>
<script>
${makeNote.toString()}
(${client_.toString()})(${JSON.stringify(config).replace(/</g, '\\u003c')});
</script></body></html>`).setTitle(TITLE).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Browser-side app. Never called on the server; injected into the page with toString().
function client_(C) {
  const $ = id => document.getElementById(id);
  const form = $('form');
  // Quick-stage navigation; open collapsed cards before scrolling.
  document.querySelectorAll('.quicknav [data-target]').forEach(button => {
    button.addEventListener('click', () => {
      const target = $(button.dataset.target);
      if (!target) return;
      if (target.tagName === 'DETAILS') target.open = true;
      target.scrollIntoView({block: 'start', behavior: 'smooth'});
    });
  });
  const fields = $('fields');
  const preview = $('preview');
  const saveButtons = [...document.querySelectorAll('.save-btn')];
  const DRAFT = 'clinical-rounds-draft';
  let requestId = '';
  let pendingPayload = null;
  let saved = false;
  let warnedSaved = false;
  let current = null;
  let roster = [];
  let history = [];
  let draftTimer = 0;
  let toastTimer = 0;

  const read = () => {
    const data = {};
    for (const [key, value] of new FormData(form)) data[key] = String(value).trim();
    return data;
  };
  const filled = key => {
    const el = form.elements[key];
    return !!(el && String(el.value || '').trim());
  };
  const dmy = v => /^\d{4}-\d{2}-\d{2}/.test(v || '') ? v.slice(8, 10) + '/' + v.slice(5, 7) + '/' + v.slice(0, 4) : '';
  const t12 = v => {
    const m = /T(\d{2}):(\d{2})/.exec(v || '');
    if (!m) return '';
    const h = Number(m[1]);
    return String(h % 12 || 12).padStart(2, '0') + ':' + m[2] + ' ' + (h < 12 ? 'AM' : 'PM');
  };
  const when = v => [dmy(v), t12(v)].filter(Boolean).join(' ');
  const dayDiff = (from, to) => {
    if (!from || !to) return null;
    const d = Math.round((Date.parse(to.slice(0, 10) + 'T00:00:00Z') - Date.parse(from.slice(0, 10) + 'T00:00:00Z')) / 864e5);
    return Number.isFinite(d) && d >= 0 ? d : null;
  };

  function cairoNow() {
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: C.zone, year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
    }).formatToParts(new Date());
    const p = Object.fromEntries(parts.map(part => [part.type, part.value]));
    return p.year + '-' + p.month + '-' + p.day + 'T' + p.hour + ':' + p.minute;
  }

  function el(parent, tag, cls, text) {
    const node = document.createElement(tag);
    if (cls) node.className = cls;
    if (text != null) node.textContent = text;
    parent.append(node);
    return node;
  }

  function grow(area) {
    if (!area.offsetParent) return;
    area.style.height = 'auto';
    area.style.height = Math.min(area.scrollHeight + 2, 520) + 'px';
  }

  function setVal(key, value) {
    const field = form.elements[key];
    if (!field) return;
    if (typeof RadioNodeList !== 'undefined' && field instanceof RadioNodeList) {
      for (const radio of field) radio.checked = radio.value === value;
    } else {
      field.value = value == null ? '' : value;
      if (field.tagName === 'TEXTAREA') grow(field);
    }
  }

  function toast(message, state) {
    const box = $('toast');
    box.textContent = message;
    box.dataset.state = state || '';
    box.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => box.classList.remove('show'), state === 'error' ? 9000 : 3800);
  }

  function setSaved(on) {
    saved = on;
    saveButtons.forEach(button => {
      button.disabled = on;
      button.querySelector('.lbl').textContent = on ? 'Saved ✓' : 'Save review';
    });
  }

  function busy(on) {
    fields.disabled = on;
    document.body.classList.toggle('busy', on);
    saveButtons.forEach(button => { button.disabled = on || saved; });
    if (!on) renderBanner(read());
  }

  function fail(error) {
    busy(false);
    toast((error && error.message) || 'Request failed. Try again.', 'error');
  }

  function renderBanner(d) {
    const box = $('banner');
    box.replaceChildren();
    el(box, 'strong', '', d.patientName || (current ? d.admissionId : 'New admission'));
    [d.age, d.sex, d.ward && 'Ward ' + d.ward, d.room && 'Room ' + d.room].filter(Boolean)
      .forEach(text => el(box, 'span', 'tag', text));
    const day = dayDiff(d.admissionDate, d.reviewAt);
    const pod = dayDiff(d.operationDate, d.reviewAt);
    if (day !== null) el(box, 'span', 'tag day', 'Day ' + (day + 1));
    if (pod !== null) el(box, 'span', 'tag pod', 'POD ' + pod);
    const close = el(box, 'button', 'close', '✕ Close patient');
    close.type = 'button';
    close.onclick = closePatient;
    const entry = current && roster.find(p => p.admissionId === current);
    if (entry && entry.discharged && !saved) {
      el(box, 'span', 'tag off', 'Discharged ' + dmy(entry.dischargedAt));
      const re = el(box, 'button', 'close readmit', '↻ Readmit this patient');
      re.type = 'button';
      re.onclick = () => startReadmission(entry);
    }
    if (d.previousAdmissionId) el(box, 'span', 'tag readm', 'Readmission');
    if (d.procedure) el(box, 'span', 'dx', 'Procedure: ' + d.procedure);
    el(box, 'span', 'dx', d.workingDiagnosis || (current ? '' : 'Step 1: enter the new patient’s details below.'));
  }

  function update() {
    if (fields.disabled) return; // disabled controls are excluded from FormData
    const d = read();
    preview.textContent = makeNote(d);
    const n = C.notes.filter(filled).length;
    $('progressText').textContent = n + '/' + C.notes.length;
    $('progressBar').style.width = (n / C.notes.length * 100) + '%';
    $('mProgress').textContent = n + '/' + C.notes.length + ' sections';
    renderBanner(d);
    renderChecks(d);
    renderSteps(d, n);
    $('opHint').textContent = d.operationDate || d.procedure
      ? [dmy(d.operationDate), d.procedure].filter(Boolean).join(' · ').slice(0, 70) : 'skip if not operated';
    clearTimeout(draftTimer);
    draftTimer = setTimeout(saveDraft, 500);
  }

  function renderRoster() {
    const list = $('roster');
    const query = $('search').value.trim().toLowerCase();
    const showAll = $('showDischarged').checked;
    const today = cairoNow().slice(0, 10);
    const items = prioritized().filter(p => (showAll || !p.discharged) && (!query ||
      [p.patientName, p.admissionId, p.ward, p.room, p.workingDiagnosis, p.specialty].join(' ').toLowerCase().includes(query)));
    const active = roster.filter(p => !p.discharged);
    const due = active.filter(p => (p.lastAt || '').slice(0, 10) !== today).length;
    $('rosterCount').textContent = active.length + ' active · ' + due + ' due';
    renderRound(active.length, active.length - due);
    list.replaceChildren();
    if (!items.length) {
      el(list, 'p', 'muted', roster.length ? 'No matching patients.' : 'No admissions yet. Use New admission.');
      return;
    }
    for (const p of items.slice(0, 80)) {
      const seen = (p.lastAt || '').slice(0, 10) === today;
      const day = dayDiff(p.admissionDate, today);
      const pod = dayDiff(p.operationDate, today);
      const postop = !p.discharged && !seen && pod !== null && pod <= 2;
      const status = p.discharged ? 'off' : seen ? 'seen' : postop ? 'postop' : 'due';
      const item = el(list, 'button', 'pt st-' + status + (p.admissionId === current ? ' active' : ''));
      item.type = 'button';
      el(item, 'span', 'pt-name', p.patientName || p.admissionId);
      el(item, 'span', 'badge ' + ({off: 'off', seen: 'ok', postop: 'postop', due: 'due'})[status],
        ({off: 'Discharged ' + dmy(p.dischargedAt).slice(0, 5), seen: 'Seen today ✓', postop: 'POD ' + pod + ' · first', due: 'Due'})[status]);
      el(item, 'span', 'pt-meta', [p.ward && 'Ward ' + p.ward, p.room && 'Room ' + p.room,
        p.previousAdmissionId && 'Readmission', day !== null && 'Day ' + (day + 1), pod !== null && 'POD ' + pod].filter(Boolean).join(' · ') || p.admissionId);
      if (p.workingDiagnosis) el(item, 'span', 'pt-dx', p.workingDiagnosis);
      if (p.lastAt) el(item, 'span', 'pt-meta', 'Last: ' + (p.lastType || 'Review') + ' · ' + when(p.lastAt));
      item.onclick = () => load(p.admissionId);
    }
  }

  function loadRoster() {
    google.script.run
      .withFailureHandler(error => { $('roster').replaceChildren(); el($('roster'), 'p', 'muted', 'Could not load the list: ' + error.message); })
      .withSuccessHandler(list => { roster = list || []; renderRoster(); checkDuplicate(); })
      .listAdmissions();
  }

  function renderHistory() {
    $('historyCard').hidden = !history.length;
    $('carryBox').hidden = !history.length;
    const box = $('history');
    box.replaceChildren();
    for (const item of history) {
      const block = el(box, 'details');
      el(block, 'summary', '', when(item.reviewAt) + ' · ' + (item.reviewType || 'Review'));
      el(block, 'pre', '', item.note);
    }
  }

  function makeId() {
    const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    const bytes = crypto.getRandomValues(new Uint8Array(5));
    return 'ADM-' + cairoNow().slice(0, 10).replace(/-/g, '') + '-' + [...bytes].map(b => alphabet[b % 32]).join('');
  }

  function canClear() {
    return saved || !C.notes.some(filled) || confirm('Discard the current unsaved review?');
  }

  const norm = value => String(value || '').toLowerCase().replace(/\s+/g, ' ').trim();
  const showForm = on => document.body.classList.toggle('idle', !on);
  const isSeenToday = p => (p.lastAt || '').slice(0, 10) === cairoNow().slice(0, 10);

  // Order: early post-op (POD 0-2) due, other due, seen today, discharged.
  function rank(p) {
    if (p.discharged) return 3;
    if (isSeenToday(p)) return 2;
    const pod = dayDiff(p.operationDate, cairoNow());
    return pod !== null && pod <= 2 ? 0 : 1;
  }
  function prioritized() {
    return roster.map((p, i) => [rank(p), i, p]).sort((a, b) => a[0] - b[0] || a[1] - b[1]).map(x => x[2]);
  }
  function nextDuePatient() {
    return prioritized().find(p => !p.discharged && p.admissionId !== current && !isSeenToday(p));
  }

  let lastDue = null;
  function renderRound(total, seen) {
    const pct = total ? Math.round(seen / total * 100) : 0;
    const done = total > 0 && seen === total;
    $('roundBox').classList.toggle('done', done);
    $('roundText').textContent = done ? 'Round complete ✓' : "Today's round: " + seen + ' of ' + total + ' seen';
    $('roundPct').textContent = pct + '%';
    $('roundBar').style.width = pct + '%';
    $('roundSub').textContent = done ? 'Every patient on the ward has today’s review. Well done.'
      : (total - seen) + ' patient' + (total - seen === 1 ? '' : 's') + ' still due. Post-op patients are listed first.';
    if (lastDue !== null && lastDue > 0 && done) toast('🎉 Round complete: all ' + total + ' patients seen today', 'success');
    lastDue = total - seen;
  }

  const CHECKS = [['intervalHistory', 'Follow-up'], ['generalExam', 'General exam'], ['focusedExam', 'Focused exam'],
    ['investigations', 'Investigations'], ['assessment', 'Assessment'], ['plan', 'Plan']];
  function renderChecks(d) {
    const box = $('checks');
    box.replaceChildren();
    const items = CHECKS.map(([key, label]) => [key, label, !!d[key], false]);
    if (/Postoperative/.test(d.reviewType || '') && !d.procedure) items.unshift(['procedure', 'Operation details', false, true]);
    const ok = items.filter(x => x[2]).length;
    el(box, 'span', 'qlabel', 'Note check ' + ok + '/' + items.length + ':');
    for (const [key, label, done, alert] of items) {
      const chip = el(box, 'button', done ? 'ok' : alert ? 'alert' : 'miss', (done ? '✓ ' : '○ ') + label);
      chip.type = 'button';
      chip.title = done ? 'Completed' : 'Tap to fill ' + label.toLowerCase();
      chip.onclick = () => {
        const field = form.elements[key];
        const section = field.closest('details');
        if (section) section.open = true;
        field.scrollIntoView({block: 'center', behavior: 'smooth'});
        field.focus({preventScroll: true});
      };
    }
  }

  function renderSteps(d, n) {
    const set = (id, state, label) => {
      const node = $(id);
      node.className = 'step' + (state ? ' ' + state : '');
      node.textContent = state === 'done' ? '✓' : label;
    };
    set('step1', d.patientName && d.admissionId ? 'done' : '', '1');
    set('step2', d.operationDate || d.procedure ? 'done' : '', '2');
    set('step3', n >= 4 ? 'done' : n ? 'part' : '', '3');
    set('step4', saved ? 'done' : '', '4');
  }

  function openNextDue() {
    const next = nextDuePatient();
    if (next) load(next.admissionId);
    else toast('All patients on the ward list have been seen today ✓', 'success');
  }

  function closePatient() {
    if (!canClear()) return;
    clearDraft();
    newAdmission(false);
  }

  // Warn before a second record is created for a patient already on the ward.
  function checkDuplicate() {
    const box = $('dupWarn');
    const name = norm(form.elements.patientName.value);
    const match = !current && name.length >= 4 ? roster.find(p => {
      const other = norm(p.patientName);
      return !p.discharged && other && (other.includes(name) || name.includes(other));
    }) : null;
    box.replaceChildren();
    const gone = !match && !current && name.length >= 4 && !form.elements.previousAdmissionId.value ? roster.find(p => {
      const other = norm(p.patientName);
      return p.discharged && other && (other.includes(name) || name.includes(other));
    }) : null;
    box.hidden = !match && !gone;
    if (gone) {
      el(box, 'span', '', '↻ ' + gone.patientName + ' was discharged' + (gone.dischargedAt ? ' on ' + dmy(gone.dischargedAt) : '') +
        '. If this is the same patient coming back, use Readmit to link both stays.');
      const re = el(box, 'button', '', 'Readmit ' + gone.patientName.split(' ')[0]);
      re.type = 'button';
      re.onclick = () => startReadmission(gone);
      return;
    }
    if (!match) return;
    el(box, 'span', '', '⚠ ' + match.patientName + ' is already admitted' +
      (match.ward ? ' (Ward ' + match.ward + (match.room ? ', Room ' + match.room : '') + ')' : '') +
      '. Do not create a second record.');
    const open = el(box, 'button', '', 'Open existing record');
    open.type = 'button';
    open.onclick = () => load(match.admissionId);
  }

  // Readmission: a new admission record for a discharged patient, linked to the previous stay.
  function startReadmission(p) {
    if (!canClear()) return;
    busy(true);
    toast('Opening previous admission…');
    google.script.run.withFailureHandler(fail).withSuccessHandler(result => {
      busy(false);
      if (!result) {
        toast('Previous admission not found.', 'error');
        return;
      }
      const old = result.admission;
      newAdmission(true);
      for (const key of ['patientName', 'age', 'sex', 'specialty']) setVal(key, old[key] || '');
      setVal('previousAdmissionId', old.admissionId);
      setVal('admissionDate', cairoNow().slice(0, 10));
      history = result.history || [];
      renderHistory();
      $('carryBox').hidden = true;
      setVal('reviewType', 'Admission assessment');
      checkDuplicate();
      update();
      form.elements.ward.focus();
      toast('Readmission of ' + (old.patientName || old.admissionId) +
        ' started. Previous stay linked; enter ward, room, complaint and diagnosis.', 'success');
    }).loadAdmission(p.admissionId);
  }

  function newReview() {
    for (const key of C.review) setVal(key, '');
    setVal('reviewAt', cairoNow());
    setVal('reviewType', history.length ? 'Daily round' : 'Admission assessment');
    form.querySelectorAll('.carried').forEach(node => node.classList.remove('carried'));
    requestId = crypto.randomUUID();
    pendingPayload = null;
    warnedSaved = false;
    setSaved(false);
    $('afterSave').hidden = true;
    update();
  }

  function newAdmission(show = true) {
    form.reset();
    current = null;
    history = [];
    setVal('admissionId', makeId());
    setVal('previousAdmissionId', '');
    setVal('surgeon', C.surgeon);
    $('admissionCard').open = true;
    // Show operation details only when there is recorded operative information.
    $('operationCard').open = false;
    renderHistory();
    renderRoster();
    newReview();
    checkDuplicate();
    showForm(show);
    if (show) {
      window.scrollTo({top: 0, behavior: 'smooth'});
      form.elements.patientName.focus();
    }
  }

  function applyAdmission(admission) {
    for (const [key, value] of Object.entries(admission)) setVal(key, value);
  }

  function load(id) {
    if (!id || !canClear()) return;
    busy(true);
    toast('Loading admission…');
    google.script.run.withFailureHandler(fail).withSuccessHandler(result => {
      busy(false);
      if (!result) {
        toast('Admission ID not found. Use New admission to start a record.', 'error');
        return;
      }
      form.reset();
      applyAdmission(result.admission);
      if (!filled('surgeon')) setVal('surgeon', C.surgeon);
      current = result.admission.admissionId;
      history = result.history || [];
      $('admissionCard').open = false;
      $('operationCard').open = !!(result.admission.procedure || result.admission.operationDate);
      showForm(true);
      checkDuplicate();
      renderHistory();
      renderRoster();
      newReview();
      toast('Loaded ' + (result.admission.patientName || current) + (history.length ? ' · ' + history.length + ' previous review(s)' : '') + '.', 'success');
      $('review-section').scrollIntoView({block: 'start', behavior: 'smooth'});
    }).loadAdmission(id);
  }

  function carryForward() {
    const last = history[0];
    if (!last) return;
    let count = 0;
    for (const key of C.carry) {
      const area = form.elements[key];
      if (last[key] && !area.value.trim()) {
        area.value = last[key];
        area.classList.add('carried');
        grow(area);
        count++;
      }
    }
    update();
    toast(count
      ? 'Carried forward ' + count + ' field(s) from ' + when(last.reviewAt) + '. Re-examine and edit the amber fields.'
      : 'Nothing carried forward: those fields already have entries.', count ? 'warn' : '');
  }

  function submit() {
    if (saved) {
      toast('This review is already saved. Use Another review, or Next due patient.', 'warn');
      return;
    }
    const invalid = form.querySelector('input:invalid, textarea:invalid, select:invalid');
    if (invalid) {
      const section = invalid.closest('details');
      if (section) section.open = true;
      invalid.reportValidity();
      return;
    }
    if (!C.notes.some(filled)) {
      toast('Enter at least one clinical entry.', 'error');
      form.elements[C.notes[0]].focus();
      return;
    }
    const stale = [...form.querySelectorAll('.carried')].filter(node => node.value.trim());
    if (stale.length && !confirm(stale.length + ' carried-forward field(s) were not edited. Are they accurate for today?')) {
      stale[0].focus();
      return;
    }
    const values = read();
    if (pendingPayload && JSON.stringify(values) !== JSON.stringify(pendingPayload)) {
      if (!confirm('The previous save could not be confirmed. Submit the edited entries as a new review?')) return;
      requestId = crypto.randomUUID();
    }
    pendingPayload = values;
    saveDraft();
    busy(true);
    toast('Saving review…');
    google.script.run.withFailureHandler(fail).withSuccessHandler(result => {
      busy(false);
      pendingPayload = null;
      setSaved(true);
      if (result.admission) applyAdmission(result.admission);
      if (result.history) history = result.history;
      current = values.admissionId;
      form.querySelectorAll('.carried').forEach(node => node.classList.remove('carried'));
      preview.textContent = result.note;
      $('afterSave').hidden = false;
      renderSteps(read(), C.notes.filter(filled).length);
      $('note-section').scrollIntoView({block: 'start', behavior: 'smooth'});
      renderHistory();
      clearDraft();
      loadRoster();
      toast((result.duplicate ? 'Already saved earlier for ' : 'Saved to ProgressNotes · ') +
        (values.patientName || values.admissionId) +
        (values.reviewType === 'Discharge assessment' ? ' · discharged and removed from the ward list' : ''), 'success');
    }).saveReview({...values, reviewId: requestId});
  }

  function saveDraft() {
    if (fields.disabled) return;
    try {
      if (saved || !C.notes.some(filled)) {
        sessionStorage.removeItem(DRAFT);
        return;
      }
      sessionStorage.setItem(DRAFT, JSON.stringify({values: read(), requestId, current, pending: !!pendingPayload}));
    } catch (error) { /* storage unavailable */ }
  }

  function clearDraft() {
    try { sessionStorage.removeItem(DRAFT); } catch (error) { /* storage unavailable */ }
  }

  function restoreDraft() {
    let draft;
    try { draft = JSON.parse(sessionStorage.getItem(DRAFT) || 'null'); } catch (error) { return; }
    if (!draft || !draft.values) return;
    for (const [key, value] of Object.entries(draft.values)) setVal(key, value);
    requestId = draft.requestId || requestId;
    current = draft.current || null;
    if (draft.pending) pendingPayload = draft.values;
    $('admissionCard').open = !current;
    showForm(true);
    update();
    toast('Unsaved draft restored.', 'warn');
    if (current) {
      google.script.run.withSuccessHandler(result => {
        if (!result) return;
        history = result.history || [];
        renderHistory();
        renderRoster();
      }).loadAdmission(current);
    }
  }

  async function copyNote() {
    try {
      await navigator.clipboard.writeText(preview.textContent);
      toast('Note copied.', 'success');
    } catch (error) {
      const range = document.createRange();
      range.selectNodeContents(preview);
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
      toast('Note selected. Use your device’s Copy command.');
    }
  }

  async function shareNote() {
    const text = preview.textContent;
    if (navigator.share) {
      try {
        await navigator.share({text});
        return;
      } catch (error) {
        if (error.name === 'AbortError') return;
      }
    }
    window.open('https://wa.me/?text=' + encodeURIComponent(text), '_blank', 'noopener');
  }

  form.addEventListener('input', event => {
    const target = event.target;
    target.classList.remove('carried');
    if (target.tagName === 'TEXTAREA') grow(target);
    if (target.name === 'patientName') checkDuplicate();
    if (saved && !warnedSaved && C.review.includes(target.name)) {
      warnedSaved = true;
      toast('This review is already saved. Use Another review to record changes.', 'warn');
    }
    update();
  });
  form.addEventListener('change', event => {
    // Open Operation when a peri-operative review is chosen and nothing is recorded yet.
    if (event.target.name === 'reviewType' && /operative/.test(event.target.value) && !filled('procedure')) {
      $('operationCard').open = true;
      $('operationCard').scrollIntoView({block: 'start', behavior: 'smooth'});
    }
    update();
  });
  form.addEventListener('submit', event => { event.preventDefault(); submit(); });
  form.addEventListener('click', event => {
    const chip = event.target.closest('.chip');
    if (!chip) return;
    const area = form.elements[chip.dataset.for];
    const text = chip.dataset.text;
    const value = area.value.replace(/\s+$/, '');
    if (value.toLowerCase().includes(text.toLowerCase())) {
      toast('“' + text + '” is already in ' + chip.dataset.for.replace(/([A-Z])/g, ' $1').toLowerCase() + '.');
      return;
    }
    area.value = value ? value + (/[.;:]$/.test(value) ? ' ' : '; ') + text : text;
    area.dispatchEvent(new Event('input', {bubbles: true}));
    area.focus();
  });
  for (const card of [$('admissionCard'), $('operationCard')]) {
    card.addEventListener('toggle', () => card.querySelectorAll('textarea').forEach(grow));
  }
  $('fresh').onclick = () => { if (canClear()) newReview(); };
  $('newPt').onclick = () => { if (!fields.disabled && canClear()) newAdmission(true); };
  $('startDue').onclick = openNextDue;
  $('nextDue').onclick = openNextDue;
  $('startNew').onclick = () => newAdmission(true);
  $('againSame').onclick = () => { newReview(); $('review-section').scrollIntoView({block: 'start', behavior: 'smooth'}); };
  $('helpBtn').onclick = () => { $('helpBox').hidden = false; };
  $('helpClose').onclick = () => { $('helpBox').hidden = true; };
  $('helpBox').addEventListener('click', event => { if (event.target === $('helpBox')) $('helpBox').hidden = true; });
  $('loadId').onclick = () => load(form.elements.admissionId.value.trim());
  $('carry').onclick = carryForward;
  $('copy').onclick = copyNote;
  $('share').onclick = shareNote;
  $('print').onclick = () => window.print();
  $('refresh').onclick = loadRoster;
  $('search').addEventListener('input', renderRoster);
  $('search').addEventListener('keydown', event => {
    if (event.key !== 'Enter') return;
    const first = $('roster').querySelector('.pt');
    if (first) first.click();
  });
  $('showDischarged').addEventListener('change', renderRoster);
  document.addEventListener('keydown', event => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
      event.preventDefault();
      submit();
    } else if (event.key === '/' && !/^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName)) {
      event.preventDefault();
      $('search').focus();
    }
  });
  window.addEventListener('beforeunload', event => {
    if (!saved && C.notes.some(filled)) {
      event.preventDefault();
      event.returnValue = '';
    }
  });

  const tick = () => { $('clock').textContent = when(cairoNow()) + ' · Cairo'; };
  tick();
  setInterval(() => { tick(); renderRoster(); }, 60000);
  newAdmission(false);
  restoreDraft();
  loadRoster();
}
