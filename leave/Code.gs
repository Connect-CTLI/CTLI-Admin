/**
 * CTLI Leave: links the online Z1(a) leave form to this leave tracker.
 *
 * Set up once:
 *   1. In the tracker: Extensions > Apps Script. Paste this file over the default code and save.
 *   2. Reload the tracker. Use the new menu: CTLI Leave > Set up form connection.
 *   3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy and copy the URL.
 *   4. Paste the URL into TRACKER_URL near the top of leave/index.html on GitHub.
 *
 * Adding a unit:
 *   - Same tracker: add the unit to Settings (Unit list) and set each person's Unit on the Staff tab.
 *   - Its own tracker: copy this tracker for the unit, then add the unit and that tracker's ID to UNIT_TRACKERS below.
 */

// Units that keep their own tracker: 'UNIT': 'spreadsheet ID'. Units not listed here use this tracker.
const UNIT_TRACKERS = {
  // 'LA': '1AbC...xyz',
};

const DEFAULT_UNIT = 'PDD';
const FIRST_ROW = 5;          // first data row on the leave tabs (row 4 holds the headers)
const HEADER_ROW = 4;
const STAFF_SHEET = 'Staff';
const LOG_SHEET = 'Form Log';
const OTHER_SHEET = 'Other Leave';

// Which tab each leave type on the Z1(a) goes to, and what goes in the tab's own detail column.
const ROUTES = {
  annual:   { tab: 'Annual Leave' },
  sick:     { tab: 'Sick Leave', detailCol: 'Reason (optional)', flagCol: 'Medical cert.' },
  family:   { tab: 'Family Responsibility', detailCol: 'Reason', flagCol: 'Proof received' },
  special:  { tab: 'Special Leave', detailCol: 'Type of special leave', flagCol: 'Proof received' },
  adoption: { tab: 'Special Leave', detailCol: 'Type of special leave', fixed: 'Adoption', flagCol: 'Proof received' },
  prenatal: { tab: 'Special Leave', detailCol: 'Type of special leave', fixed: 'Pre-natal', flagCol: 'Proof received' },
  maternity:{ tab: 'Special Leave', detailCol: 'Type of special leave', fixed: 'Maternity', flagCol: 'Proof received' },
  union:    { tab: 'Special Leave', detailCol: 'Type of special leave', fixed: 'Union activities', flagCol: 'Proof received' },
  til:      { tab: OTHER_SHEET, detailCol: 'Leave type', fixed: 'Temporary incapacity leave' },
  iod:      { tab: OTHER_SHEET, detailCol: 'Leave type', fixed: 'Occupational injury or disease' },
  unpaid:   { tab: OTHER_SHEET, detailCol: 'Leave type', fixed: 'Unpaid leave' },
};
const LEAVE_TABS = ['Annual Leave', 'Sick Leave', 'Family Responsibility', 'Special Leave', 'In-Lieu Leave', OTHER_SHEET];

/* ------------------------------------------------------------------ menu */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CTLI Leave')
    .addItem('Set up form connection', 'setupTracker')
    .addItem('Check set-up', 'checkSetup')
    .addToUi();
}

/* ------------------------------------------------------------------ web app */
// Every call comes in as a GET with a callback (JSONP), so it works from any web page without cross-site problems.
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'submit') out = submit_(JSON.parse(fromB64_(p.d || '')));
    else if (p.action === 'status') out = status_(p.id || '', p.unit || '');
    else out = config_();
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  const json = JSON.stringify(out);
  if (p.callback && /^[A-Za-z_$][\w$]*$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let out;
  try { out = submit_(JSON.parse(e.postData.contents)); }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ what the form needs: units, names, holidays, lists */
function config_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const staff = [];
  const units = new Set();
  const trackers = [ss].concat(Object.keys(UNIT_TRACKERS).map(u => openTracker_(u)));
  const seen = new Set();
  trackers.forEach(t => {
    if (!t || seen.has(t.getId())) return; seen.add(t.getId());
    readStaff_(t).forEach(s => { if (s.active) { staff.push({ name: s.name, unit: s.unit, designation: s.designation }); units.add(s.unit); } });
  });
  Object.keys(UNIT_TRACKERS).forEach(u => units.add(u));
  const settings = ss.getSheetByName('Settings');
  const holidays = [];
  const special = [], family = [];
  if (settings) {
    const last = Math.max(settings.getLastRow(), 5);
    const vals = settings.getRange(1, 1, last, 18).getValues();
    const head = vals[HEADER_ROW - 1].map(String);
    const colOf = h => head.indexOf(h);
    const gDate = colOf('Date'), cSpec = colOf('Special leave type'), cFam = colOf('Family responsibility reason'), cUnit = colOf('Unit');
    for (let r = HEADER_ROW; r < vals.length; r++) {
      if (gDate >= 0 && vals[r][gDate] instanceof Date) holidays.push(iso_(vals[r][gDate]));
      if (cSpec >= 0 && vals[r][cSpec]) special.push(String(vals[r][cSpec]));
      if (cFam >= 0 && vals[r][cFam]) family.push(String(vals[r][cFam]));
      if (cUnit >= 0 && vals[r][cUnit]) units.add(String(vals[r][cUnit]));
    }
  }
  let year = '';
  try { year = ss.getRangeByName('YearNum').getValue(); } catch (e) {}
  return { ok: true, tracker: ss.getName(), year: year, units: Array.from(units).sort(), staff: staff, holidays: holidays, specialTypes: special, familyReasons: family };
}

function status_(id, unit) {
  const ss = openTracker_(unit) || SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getSheetByName(LOG_SHEET);
  if (!log || log.getLastRow() < 2) return { ok: true, found: false };
  const vals = log.getRange(2, 1, log.getLastRow() - 1, 14).getValues();
  const hit = vals.filter(r => String(r[1]) === id);
  return hit.length ? { ok: true, found: true, ref: hit[0][12] } : { ok: true, found: false };
}

/* ------------------------------------------------------------------ write a submission into the tracker */
function submit_(d) {
  if (!d || !d.id) throw new Error('The form did not send a submission ID.');
  const unit = String(d.unit || DEFAULT_UNIT).trim();
  const ss = openTracker_(unit) || SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    ensureLog_(ss);
    const already = status_(d.id, unit);
    if (already.found) return { ok: true, duplicate: true, ref: already.ref, message: 'This application was already in the tracker.' };

    // who is applying: must be on the Staff tab, and the Persal number must match when one is recorded
    const person = readStaff_(ss).find(s => norm_(s.name) === norm_(d.name));
    if (!person) throw new Error(d.name + ' is not on the Staff tab of the ' + unit + ' tracker. Ask the leave administrator to add you.');
    const persal = String(d.persal || '').replace(/\D/g, '');
    if (person.persal && persal !== person.persal) throw new Error('The Persal number does not match the one on the Staff tab for ' + person.name + '.');
    const warnings = [];
    if (!person.persal) warnings.push('No Persal number on the Staff tab for ' + person.name + ' yet.');

    const entries = (d.entries || []).filter(x => x && x.type && ROUTES[x.type]);
    if (!entries.length) throw new Error('No leave entries were sent.');

    const ref = nextRef_(ss, person.name);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const now = new Date();
    const results = [];
    entries.forEach(x => {
      const route = ROUTES[x.type];
      const sh = ss.getSheetByName(route.tab);
      if (!sh) throw new Error('The tracker has no "' + route.tab + '" tab. Run CTLI Leave > Set up form connection.');
      const head = sh.getRange(HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
      const col = h => head.indexOf(h) + 1;
      const row = firstFreeRow_(sh);
      const start = toDate_(x.start || x.date), end = toDate_(x.end || x.date || x.start);
      const hours = x.part ? round3_((Number(x.hours) || 0) + (Number(x.minutes) || 0) / 60) : '';
      const notes = ['From online form ' + Utilities.formatDate(now, tz, 'd MMM yyyy HH:mm')];
      if (x.part && x.startTime) notes.push(x.startTime + ' to ' + (x.endTime || ''));
      if (x.months) notes.push(x.months + ' calendar month(s)');
      if (x.type === 'sick' && x.detail) notes.push('Illness: ' + x.detail);
      if (x.note) notes.push(x.note);
      if (col('Leave form ref') < 1) notes.push('Form ref ' + ref);
      const set = (h, v) => { const c = col(h); if (c > 0 && v !== undefined && v !== null) sh.getRange(row, c).setValue(v); };
      set('Name', person.name);
      set('Start date', start);
      set('End date', end);
      if (hours !== '') set('Part-day hours', hours);
      set('Status', 'Pending');
      if (route.detailCol) set(route.detailCol, route.fixed || x.detail || '');
      if (route.flagCol) set(route.flagCol, 'No');
      set('Leave form ref', ref);
      set('Leave form received', 'No');
      if (route.tab === OTHER_SHEET && x.months) set('Calendar months', Number(x.months));
      set('Notes', notes.join('; '));
      results.push({ tab: route.tab, row: row });
      ss.getSheetByName(LOG_SHEET).appendRow([now, d.id, unit, person.name, persal, x.label || x.type, start || '', end || '',
        x.days || '', hours, route.tab, row, ref, warnings.join(' ') || 'Added']);
    });
    return { ok: true, ref: ref, rows: results, warnings: warnings };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ helpers */
function openTracker_(unit) {
  const id = UNIT_TRACKERS[String(unit || '').trim()];
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

function readStaff_(ss) {
  const sh = ss.getSheetByName(STAFF_SHEET);
  if (!sh || sh.getLastRow() <= HEADER_ROW) return [];
  const width = sh.getLastColumn();
  const head = sh.getRange(HEADER_ROW, 1, 1, width).getValues()[0].map(h => String(h).trim());
  const vals = sh.getRange(HEADER_ROW + 1, 1, sh.getLastRow() - HEADER_ROW, width).getValues();
  const c = h => head.indexOf(h);
  const cn = c('Full name'), cd = c('Designation'), cu = c('Unit'), cp = c('Persal number'), ca = c('Active');
  return vals.filter(r => cn >= 0 && String(r[cn]).trim()).map(r => ({
    name: String(r[cn]).trim(),
    designation: cd >= 0 ? String(r[cd]) : '',
    unit: (cu >= 0 && String(r[cu]).trim()) || DEFAULT_UNIT,
    persal: cp >= 0 ? String(r[cp]).replace(/\D/g, '') : '',
    active: ca < 0 || String(r[ca]).trim().toLowerCase() !== 'no',
  }));
}

// first row on a leave tab whose Name cell is empty (the formulas further right are already filled down)
function firstFreeRow_(sh) {
  const last = Math.max(sh.getLastRow(), FIRST_ROW);
  const names = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 1).getValues();
  for (let i = 0; i < names.length; i++) if (String(names[i][0]).trim() === '') return FIRST_ROW + i;
  return last + 1;
}

// Leave form ref like MF_3_27: initials, the person's next number this year, two-digit year
function nextRef_(ss, name) {
  const words = name.trim().split(/\s+/);
  const ini = (words[0][0] + (words.length > 1 ? words[words.length - 1][0] : '')).toUpperCase();
  let yy = '';
  try { yy = String(ss.getRangeByName('YearNum').getValue()).slice(-2); } catch (e) {}
  if (!yy) yy = String(new Date().getFullYear()).slice(-2);
  const re = new RegExp('^' + ini + '_(\\d+)_' + yy + '$');
  let max = 0;
  LEAVE_TABS.concat([LOG_SHEET]).forEach(t => {
    const sh = ss.getSheetByName(t);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    vals.forEach(r => r.forEach(v => { const m = String(v).match(re); if (m) max = Math.max(max, Number(m[1])); }));
  });
  return ini + '_' + (max + 1) + '_' + yy;
}

function ensureLog_(ss) {
  let log = ss.getSheetByName(LOG_SHEET);
  if (!log) {
    log = ss.insertSheet(LOG_SHEET);
    log.getRange(1, 1, 1, 14).setValues([['Received', 'Submission ID', 'Unit', 'Name', 'Persal', 'Leave type', 'Start date', 'End date',
      'Working days (form)', 'Part-day hours', 'Tracker tab', 'Tracker row', 'Leave form ref', 'Result']]);
    log.setFrozenRows(1);
    log.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#1F2D86').setFontColor('#FFFFFF');
    log.getRange('A:A').setNumberFormat('d mmm yyyy hh:mm');
    log.getRange('G:H').setNumberFormat('dd mmm yyyy');
  }
  return log;
}

function toDate_(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
}
function iso_(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function round3_(x) { return Math.round(x * 1000) / 1000; }
function fromB64_(s) {
  s = String(s).replace(/-/g, '+').replace(/_/g, '/');
  while (s.length % 4) s += '=';
  return Utilities.newBlob(Utilities.base64Decode(s)).getDataAsString('UTF-8');
}

/* ------------------------------------------------------------------ one-off set-up of the tracker */
function setupTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const done = [];

  // Staff: Unit and Persal number columns
  const staff = ss.getSheetByName(STAFF_SHEET);
  if (staff) {
    const width = Math.max(staff.getLastColumn(), 19);
    const head = staff.getRange(HEADER_ROW, 1, 1, width).getValues()[0].map(h => String(h).trim());
    let nextCol = head.reduce((m, h, i) => h ? i + 2 : m, 1);
    const addCol = (title) => {
      let c = head.indexOf(title) + 1;
      if (c > 0) return c;
      c = nextCol++;
      staff.getRange(HEADER_ROW, c).setValue(title);
      staff.getRange(HEADER_ROW, 2).copyFormatToRange(staff, c, c, HEADER_ROW, HEADER_ROW);
      staff.setColumnWidth(c, title === 'Unit' ? 90 : 120);
      done.push('Added "' + title + '" to the Staff tab');
      return c;
    };
    const cu = addCol('Unit'), cp = addCol('Persal number');
    const last = staff.getLastRow();
    if (last > HEADER_ROW) {
      const names = staff.getRange(HEADER_ROW + 1, 2, last - HEADER_ROW, 1).getValues();
      const units = staff.getRange(HEADER_ROW + 1, cu, last - HEADER_ROW, 1).getValues();
      let filled = 0;
      names.forEach((n, i) => { if (String(n[0]).trim() && !String(units[i][0]).trim()) { units[i][0] = DEFAULT_UNIT; filled++; } });
      staff.getRange(HEADER_ROW + 1, cu, last - HEADER_ROW, 1).setValues(units);
      if (filled) done.push('Set Unit to ' + DEFAULT_UNIT + ' for ' + filled + ' people');
    }
    staff.getRange(HEADER_ROW + 1, cp, 200, 1).setNumberFormat('@');
    staff.getRange(HEADER_ROW + 1, cu, 200, 1).setBackground('#FFF2CC');
    staff.getRange(HEADER_ROW + 1, cp, 200, 1).setBackground('#FFF2CC');
  }

  // Settings: list of units
  const settings = ss.getSheetByName('Settings');
  if (settings) {
    const head = settings.getRange(HEADER_ROW, 1, 1, Math.max(settings.getLastColumn(), 18)).getValues()[0].map(h => String(h).trim());
    if (head.indexOf('Unit') < 0) {
      const c = head.reduce((m, h, i) => h ? i + 3 : m, 1);
      settings.getRange(HEADER_ROW, c, 2, 2).setValues([['Unit', 'Unit name'], [DEFAULT_UNIT, 'Programme Design and Development']]);
      settings.getRange(HEADER_ROW, 2).copyFormatToRange(settings, c, c + 1, HEADER_ROW, HEADER_ROW);
      settings.getRange(HEADER_ROW + 1, c, 30, 2).setBackground('#FFF2CC');
      done.push('Added a Unit list to Settings');
      if (staff) {
        const sh = ss.getSheetByName(STAFF_SHEET);
        const sHead = sh.getRange(HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
        const cu = sHead.indexOf('Unit') + 1;
        const rule = SpreadsheetApp.newDataValidation().requireValueInRange(settings.getRange(HEADER_ROW + 1, c, 30, 1), true).setAllowInvalid(false).build();
        sh.getRange(HEADER_ROW + 1, cu, 200, 1).setDataValidation(rule);
      }
    }
  }

  // Other Leave: leave types without their own tab
  if (!ss.getSheetByName(OTHER_SHEET)) {
    const sh = ss.insertSheet(OTHER_SHEET, ss.getSheetByName('In-Lieu Leave') ? ss.getSheetByName('In-Lieu Leave').getIndex() : ss.getNumSheets());
    sh.getRange(1, 1).setValue('Other Leave').setFontSize(16).setFontWeight('bold');
    sh.getRange(2, 1).setValue('Temporary incapacity, occupational injury or disease, and unpaid leave from the online form. Recorded here; no balances are worked out.');
    const headers = ['Name', 'Designation', 'Leave type', 'Start date', 'End date', 'Working days', 'Calendar months', 'Part-day hours', 'Status',
      'Leave form ref', 'Leave form received', 'Approved by', 'Notes'];
    sh.getRange(HEADER_ROW, 1, 1, headers.length).setValues([headers]);
    const src = ss.getSheetByName('Annual Leave');
    if (src) src.getRange(HEADER_ROW, 1, 1, 1).copyFormatToRange(sh, 1, headers.length, HEADER_ROW, HEADER_ROW);
    const rows = 500, f = [];
    for (let r = FIRST_ROW; r < FIRST_ROW + rows; r++) {
      f.push(['=IF(A' + r + '="","",IFERROR(INDEX(Staff!$C$5:$C$200,MATCH(A' + r + ',Staff!$B$5:$B$200,0)),"Not on staff list"))',
              null, null, null,
              '=IF(OR(D' + r + '="",E' + r + '=""),"",NETWORKDAYS(D' + r + ',E' + r + ',Holidays))']);
    }
    sh.getRange(FIRST_ROW, 2, rows, 5).setFormulas(f.map(x => [x[0], '', '', '', x[4]]));
    sh.getRange(FIRST_ROW, 4, rows, 2).setNumberFormat('dd mmm yyyy');
    sh.setFrozenRows(HEADER_ROW);
    sh.setFrozenColumns(1);
    done.push('Created the Other Leave tab');
  }

  ensureLog_(ss);
  done.push('Form Log tab is ready');
  SpreadsheetApp.getUi().alert('Form connection set up', done.join('\n') + '\n\nNext: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone), then paste the web app URL into the leave form.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function checkSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const c = config_();
  const missing = Object.values(ROUTES).map(r => r.tab).filter((t, i, a) => a.indexOf(t) === i && !ss.getSheetByName(t));
  const msg = ['Units: ' + c.units.join(', '), 'Active staff: ' + c.staff.length, 'Public holidays listed: ' + c.holidays.length,
    missing.length ? 'Missing tabs: ' + missing.join(', ') + '. Run Set up form connection.' : 'All leave tabs found.'];
  SpreadsheetApp.getUi().alert('CTLI Leave set-up', msg.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}
