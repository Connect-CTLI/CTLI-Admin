/**
 * CTLI Travel Claims: links the online S&T claim form to this tracker.
 *
 * Set up once:
 *   1. In this Google Sheet: Extensions > Apps Script. Paste this file over the sample code and save.
 *   2. Reload the sheet. Use the new menu: CTLI Travel > Set up tracker. Allow access when Google asks.
 *   3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy and copy the URL.
 *   4. Paste the URL into TRACKER_URL near the bottom of travel-claim/index.html on GitHub.
 *
 * Adding a unit:
 *   - Same tracker: add the unit on Settings (Unit list). Staff choose it on the form.
 *   - Its own tracker: make a copy of this sheet for the unit, then add the unit and that sheet's ID to UNIT_TRACKERS.
 */

// Units that keep their own tracker: 'UNIT': 'spreadsheet ID'. Units not listed here use this tracker.
const UNIT_TRACKERS = {
  // 'LA': '1AbC...xyz',
};

const DEFAULT_UNIT = 'PDD';
const HEADER_ROW = 4, FIRST_ROW = 5;
const NAVY = '#001489', SHADE = '#C6D9F1', INPUT = '#FFF2CC';
const FONT = 'Century Gothic';

const CLAIMS = 'Claims', JOURNEYS = 'Journeys', STAFF = 'Staff', SETTINGS = 'Settings', LOG = 'Form Log';
const SUM_R = 'Amounts by Month', SUM_KM = 'Km by Month', START = 'Start Here';

const CLAIM_HEAD = ['Claim ref', 'Received', 'Claim month', 'Name', 'Persal', 'Unit', 'Rank', 'Office', 'Vehicle reg', 'Engine',
  'Journeys', 'Total km', 'Passenger km', 'Tariff per km', 'Km allowance', 'Passenger allowance', 'Parking', 'Other S&T',
  'Total claimed', 'Advance', 'Nett payable', 'Status', 'Sent to finance', 'Paid on', 'Checked by', 'Notes', 'Submission ID'];
const JOURNEY_HEAD = ['Claim ref', 'Name', 'Unit', 'Claim month', 'Date', 'Reason', 'From', 'Departed', 'To', 'Arrived',
  'Km', 'Passenger km', 'Odometer start', 'Odometer end'];
const STAFF_HEAD = ['Full name', 'Unit', 'Persal number', 'Rank', 'Vehicle reg', 'Active', 'Notes'];
const LOG_HEAD = ['Received', 'Submission ID', 'Unit', 'Name', 'Persal', 'Claim month', 'Claim ref', 'Journeys', 'Total km', 'Total claimed', 'Result'];
const STATUSES = ['Submitted', 'Checked', 'Sent to finance', 'Paid', 'Returned'];
const EDITABLE = ['', 'Submitted', 'Returned'];   // a claim with one of these statuses can be replaced by a new submission

/* ------------------------------------------------------------------ menu */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CTLI Travel')
    .addItem('Set up tracker', 'setupTracker')
    .addItem('Check set-up', 'checkSetup')
    .addToUi();
}

/* ------------------------------------------------------------------ web app (JSONP) */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'submit') out = submit_(JSON.parse(fromB64_(p.d || '')));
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

function config_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const units = new Set(readUnits_(ss));
  Object.keys(UNIT_TRACKERS).forEach(u => units.add(u));
  if (!units.size) units.add(DEFAULT_UNIT);
  return { ok: true, tracker: ss.getName(), units: Array.from(units).sort() };
}

/* ------------------------------------------------------------------ a claim from the form */
function submit_(d) {
  if (!d || !d.id) throw new Error('The form did not send a submission ID.');
  const unit = String(d.unit || DEFAULT_UNIT).trim();
  const ss = openTracker_(unit) || SpreadsheetApp.getActiveSpreadsheet();
  const need = [CLAIMS, JOURNEYS, STAFF, LOG].filter(n => !ss.getSheetByName(n));
  if (need.length) throw new Error('The tracker is not set up yet (missing ' + need.join(', ') + '). Run CTLI Travel > Set up tracker.');
  const persal = String(d.persal || '').replace(/\D/g, '');
  if (persal.length !== 8) throw new Error('An 8-digit Persal number is needed.');
  const m = String(d.month || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) throw new Error('The claim month could not be worked out. Check the journey dates.');
  const trips = (d.trips || []).filter(t => t && t.date);
  if (!trips.length) throw new Error('No journeys were sent.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const warnings = [];
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const now = new Date();
    const month = new Date(Number(m[1]), Number(m[2]) - 1, 1);

    // who: find on Staff by Persal number, then by name; add them if new
    const person = findOrAddStaff_(ss, d, persal, unit, warnings, tz);

    // one claim per person per month: replace it while it is still Submitted or Returned
    const cs = ss.getSheetByName(CLAIMS);
    const ch = headers_(cs), cc = h => ch.indexOf(h) + 1;
    const ref = 'TC_' + initials_(person.name) + '_' + persal.slice(-4) + '_' + m[1].slice(-2) + m[2];
    let row = 0, status = '';
    if (cs.getLastRow() >= FIRST_ROW) {
      const refs = cs.getRange(FIRST_ROW, cc('Claim ref'), cs.getLastRow() - FIRST_ROW + 1, 1).getValues();
      for (let i = 0; i < refs.length; i++) if (String(refs[i][0]) === ref) { row = FIRST_ROW + i; break; }
    }
    if (row) {
      status = String(cs.getRange(row, cc('Status')).getValue()).trim();
      if (EDITABLE.indexOf(status) < 0) {
        throw new Error('Your ' + Utilities.formatDate(month, tz, 'MMMM yyyy') + ' claim is already marked "' + status +
          '" in the tracker, so it cannot be replaced from the form. Ask the claims administrator to change it.');
      }
      deleteJourneys_(ss, ref);
      warnings.push('This replaces the ' + Utilities.formatDate(month, tz, 'MMMM yyyy') + ' claim you submitted before.');
    } else {
      row = Math.max(cs.getLastRow(), HEADER_ROW) + 1;
    }

    const T = d.totals || {};
    const n = v => (v === '' || v == null || isNaN(Number(v))) ? '' : Number(v);
    const values = {
      'Claim ref': ref, 'Received': now, 'Claim month': month, 'Name': person.name, 'Persal': persal, 'Unit': unit,
      'Rank': d.rank || person.rank || '', 'Office': d.office || '', 'Vehicle reg': (d.vehicle && d.vehicle.reg) || '',
      'Engine': (d.vehicle && d.vehicle.engine) || '', 'Journeys': trips.length, 'Total km': n(T.km), 'Passenger km': n(T.pkm),
      'Tariff per km': n(d.tariff), 'Km allowance': n(T.kmAmt), 'Passenger allowance': n(T.pAmt), 'Parking': n(T.park),
      'Other S&T': n(T.other), 'Total claimed': n(T.total), 'Advance': n(T.adv), 'Nett payable': n(T.nett),
      'Status': 'Submitted', 'Submission ID': d.id,
    };
    const line = cs.getRange(row, 1, 1, ch.length).getValues()[0];
    ch.forEach((h, i) => { if (h in values) line[i] = values[h]; });
    if (status === 'Returned') line[cc('Notes') - 1] = [line[cc('Notes') - 1], 'Resubmitted ' + Utilities.formatDate(now, tz, 'd MMM yyyy')].filter(String).join('; ');
    cs.getRange(row, 1, 1, ch.length).setValues([line]);

    // journeys
    const js = ss.getSheetByName(JOURNEYS);
    const jh = headers_(js);
    const jrows = trips.map(t => {
      const v = { 'Claim ref': ref, 'Name': person.name, 'Unit': unit, 'Claim month': month, 'Date': toDate_(t.date), 'Reason': t.reason || '',
        'From': t.from || '', 'Departed': t.dep || '', 'To': t.to || '', 'Arrived': t.arr || '', 'Km': n(t.km), 'Passenger km': n(t.pkm),
        'Odometer start': n(t.odoStart), 'Odometer end': n(t.odoEnd) };
      return jh.map(h => (h in v) ? v[h] : '');
    });
    const jStart = Math.max(js.getLastRow(), HEADER_ROW) + 1;
    js.getRange(jStart, 1, jrows.length, jh.length).setValues(jrows);

    ss.getSheetByName(LOG).appendRow([now, d.id, unit, person.name, persal, month, ref, trips.length, n(T.km), n(T.total), warnings.join(' ') || 'Added']);
    return { ok: true, ref: ref, replaced: !!status || warnings.some(w => /replaces/.test(w)), warnings: warnings };
  } finally {
    lock.releaseLock();
  }
}

function findOrAddStaff_(ss, d, persal, unit, warnings, tz) {
  const sh = ss.getSheetByName(STAFF);
  const h = headers_(sh), c = x => h.indexOf(x);
  const last = sh.getLastRow();
  const rows = last >= FIRST_ROW ? sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, h.length).getValues() : [];
  const formName = titleCase_(d.name || '');
  let hit = rows.find(r => String(r[c('Persal number')]).replace(/\D/g, '') === persal);
  if (!hit) {
    hit = rows.find(r => norm_(r[c('Full name')]) === norm_(formName));
    if (hit && String(hit[c('Persal number')]).replace(/\D/g, '')) {
      throw new Error('The Persal number does not match the one on the Staff tab for ' + hit[c('Full name')] + '.');
    }
  }
  if (hit) {
    if (String(hit[c('Active')]).trim().toLowerCase() === 'no') warnings.push('You are marked as not active on the Staff tab.');
    return { name: String(hit[c('Full name')]).trim(), rank: String(hit[c('Rank')] || '') };
  }
  if (!formName) throw new Error('Your full name is missing on the form.');
  const line = h.map(x => ({ 'Full name': formName, 'Unit': unit, 'Persal number': persal, 'Rank': d.rank || '',
    'Vehicle reg': (d.vehicle && d.vehicle.reg) || '', 'Active': 'Yes',
    'Notes': 'Added by the online form ' + Utilities.formatDate(new Date(), tz, 'd MMM yyyy') })[x] || '');
  sh.getRange(Math.max(last, HEADER_ROW) + 1, 1, 1, h.length).setValues([line]);
  sh.getRange(Math.max(last, HEADER_ROW) + 1, c('Persal number') + 1).setNumberFormat('@').setValue(persal);
  warnings.push('You were added to the Staff tab as ' + formName + '.');
  return { name: formName, rank: d.rank || '' };
}

function deleteJourneys_(ss, ref) {
  const js = ss.getSheetByName(JOURNEYS);
  const last = js.getLastRow();
  if (last < FIRST_ROW) return;
  const refs = js.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 1).getValues();
  for (let i = refs.length - 1; i >= 0; i--) if (String(refs[i][0]) === ref) js.deleteRow(FIRST_ROW + i);
}

/* ------------------------------------------------------------------ helpers */
function openTracker_(unit) {
  const id = UNIT_TRACKERS[String(unit || '').trim()];
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}
function headers_(sh) { return sh.getRange(HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim()); }
function readUnits_(ss) {
  const sh = ss.getSheetByName(SETTINGS);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return [];
  return sh.getRange(FIRST_ROW, 4, last - FIRST_ROW + 1, 1).getValues().map(r => String(r[0]).trim()).filter(String);
}
function initials_(name) {
  const w = String(name).trim().split(/\s+/);
  return ((w[0] || 'X')[0] + (w.length > 1 ? w[w.length - 1][0] : '')).toUpperCase();
}
function titleCase_(s) { return String(s).trim().toLowerCase().replace(/(^|[\s'-])([a-z])/g, (a, b, c) => b + c.toUpperCase()).replace(/\s+/g, ' '); }
function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z]+/g, ' ').trim(); }
function toDate_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : ''; }
function fromB64_(s) {
  s = String(s).replace(/-/g, '+').replace(/_/g, '/');
  while (s.length % 4) s += '=';
  return Utilities.newBlob(Utilities.base64Decode(s)).getDataAsString('UTF-8');
}
function colL_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

/* ------------------------------------------------------------------ set-up: builds every tab */
function setupTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const done = [];
  ss.setSpreadsheetTimeZone('Africa/Johannesburg');

  // Settings
  let st = ss.getSheetByName(SETTINGS);
  if (!st) {
    st = ss.insertSheet(SETTINGS);
    title_(st, 'Settings', 'Change the year to see another year on the summary tabs. Add units in the Unit list.');
    st.getRange(HEADER_ROW, 1, 1, 2).setValues([['Setting', 'Value']]);
    st.getRange(FIRST_ROW, 1, 1, 2).setValues([['Year', new Date().getFullYear() + (new Date().getMonth() >= 10 ? 1 : 0)]]);
    st.getRange(HEADER_ROW, 4, 1, 2).setValues([['Unit', 'Unit name']]);
    st.getRange(FIRST_ROW, 4, 1, 2).setValues([[DEFAULT_UNIT, 'Programme Design and Development']]);
    st.getRange(HEADER_ROW, 7).setValue('Status');
    st.getRange(FIRST_ROW, 7, STATUSES.length, 1).setValues(STATUSES.map(s => [s]));
    [[1, 2], [4, 5], [7, 7]].forEach(([a, b]) => head_(st.getRange(HEADER_ROW, a, 1, b - a + 1)));
    st.getRange(FIRST_ROW, 2).setBackground(INPUT);
    st.getRange(FIRST_ROW, 4, 30, 2).setBackground(INPUT);
    st.setColumnWidth(1, 120); st.setColumnWidth(2, 90); st.setColumnWidth(3, 30); st.setColumnWidth(4, 90); st.setColumnWidth(5, 260); st.setColumnWidth(6, 30); st.setColumnWidth(7, 140);
    ss.setNamedRange('TravelYear', st.getRange(FIRST_ROW, 2));
    done.push('Created Settings (year, units, statuses)');
  }

  // Staff
  if (!ss.getSheetByName(STAFF)) {
    const sh = ss.insertSheet(STAFF);
    title_(sh, 'Staff', 'People are added here automatically the first time they submit a claim. Check new names and set Active to No for people who have left.');
    sh.getRange(HEADER_ROW, 1, 1, STAFF_HEAD.length).setValues([STAFF_HEAD]); head_(sh.getRange(HEADER_ROW, 1, 1, STAFF_HEAD.length));
    sh.getRange(FIRST_ROW, 3, 500, 1).setNumberFormat('@');
    sh.getRange(FIRST_ROW, 2, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(st.getRange(FIRST_ROW, 4, 30, 1), true).build());
    sh.getRange(FIRST_ROW, 6, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).build());
    [200, 70, 100, 200, 100, 60, 280].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW);
    done.push('Created Staff');
  }

  // Claims
  if (!ss.getSheetByName(CLAIMS)) {
    const sh = ss.insertSheet(CLAIMS);
    title_(sh, 'Claims', 'One row per person per month. The online form fills the white columns. Update Status, Sent to finance, Paid on and Checked by as the claim moves on.');
    sh.getRange(HEADER_ROW, 1, 1, CLAIM_HEAD.length).setValues([CLAIM_HEAD]); head_(sh.getRange(HEADER_ROW, 1, 1, CLAIM_HEAD.length));
    const c = h => CLAIM_HEAD.indexOf(h) + 1, R = 2000;
    sh.getRange(FIRST_ROW, c('Received'), R, 1).setNumberFormat('d mmm yyyy hh:mm');
    sh.getRange(FIRST_ROW, c('Claim month'), R, 1).setNumberFormat('mmm yyyy');
    sh.getRange(FIRST_ROW, c('Persal'), R, 1).setNumberFormat('@');
    sh.getRange(FIRST_ROW, c('Total km'), R, 2).setNumberFormat('#,##0.0');
    sh.getRange(FIRST_ROW, c('Tariff per km'), R, 1).setNumberFormat('R 0.000');
    sh.getRange(FIRST_ROW, c('Km allowance'), R, c('Nett payable') - c('Km allowance') + 1).setNumberFormat('R #,##0.00');
    sh.getRange(FIRST_ROW, c('Sent to finance'), R, 2).setNumberFormat('d mmm yyyy');
    sh.getRange(FIRST_ROW, c('Status'), R, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(st.getRange(FIRST_ROW, 7, STATUSES.length, 1), true).build());
    sh.getRange(FIRST_ROW, c('Sent to finance'), R, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    sh.getRange(FIRST_ROW, c('Status'), R, 4).setBackground(INPUT);
    // status colours
    const rng = sh.getRange(FIRST_ROW, c('Status'), R, 1);
    const rules = [['Submitted', '#FFF2CC'], ['Checked', '#DDEBF7'], ['Sent to finance', '#E2D9F3'], ['Paid', '#E2EFDA'], ['Returned', '#FCE4E4']]
      .map(([t, col]) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(t).setBackground(col).setRanges([rng]).build());
    sh.setConditionalFormatRules(rules);
    const widths = { 'Claim ref': 150, 'Received': 125, 'Claim month': 80, 'Name': 170, 'Persal': 80, 'Unit': 55, 'Rank': 150, 'Office': 90,
      'Vehicle reg': 90, 'Engine': 55, 'Journeys': 65, 'Notes': 260, 'Submission ID': 120, 'Status': 115, 'Checked by': 110 };
    CLAIM_HEAD.forEach((h, i) => sh.setColumnWidth(i + 1, widths[h] || 95));
    sh.setFrozenRows(HEADER_ROW); sh.setFrozenColumns(c('Name'));
    sh.hideColumns(c('Submission ID'));
    done.push('Created Claims');
  }

  // Journeys
  if (!ss.getSheetByName(JOURNEYS)) {
    const sh = ss.insertSheet(JOURNEYS);
    title_(sh, 'Journeys', 'Every journey from the online form, linked to its claim by the claim ref. Use the filter to look up a person, place or month.');
    sh.getRange(HEADER_ROW, 1, 1, JOURNEY_HEAD.length).setValues([JOURNEY_HEAD]); head_(sh.getRange(HEADER_ROW, 1, 1, JOURNEY_HEAD.length));
    const c = h => JOURNEY_HEAD.indexOf(h) + 1, R = 10000;
    sh.getRange(FIRST_ROW, c('Claim month'), R, 1).setNumberFormat('mmm yyyy');
    sh.getRange(FIRST_ROW, c('Date'), R, 1).setNumberFormat('ddd d mmm yyyy');
    sh.getRange(FIRST_ROW, c('Departed'), R, 1).setNumberFormat('@'); sh.getRange(FIRST_ROW, c('Arrived'), R, 1).setNumberFormat('@');
    sh.getRange(FIRST_ROW, c('Km'), R, 2).setNumberFormat('#,##0.0');
    sh.getRange(FIRST_ROW, c('Odometer start'), R, 2).setNumberFormat('#,##0');
    [150, 170, 55, 80, 120, 230, 170, 70, 170, 70, 60, 85, 95, 95].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW);
    sh.getRange(HEADER_ROW, 1, 1, JOURNEY_HEAD.length).createFilter();
    done.push('Created Journeys');
  }

  // Form Log
  if (!ss.getSheetByName(LOG)) {
    const sh = ss.insertSheet(LOG);
    title_(sh, 'Form Log', 'Every submission from the online form, including replacements. For checking only.');
    sh.getRange(HEADER_ROW, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]); head_(sh.getRange(HEADER_ROW, 1, 1, LOG_HEAD.length));
    sh.getRange(FIRST_ROW, 1, 5000, 1).setNumberFormat('d mmm yyyy hh:mm');
    sh.getRange(FIRST_ROW, 6, 5000, 1).setNumberFormat('mmm yyyy');
    sh.getRange(FIRST_ROW, 10, 5000, 1).setNumberFormat('R #,##0.00');
    [125, 120, 55, 170, 80, 80, 150, 65, 70, 100, 320].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW);
    done.push('Created Form Log');
  }

  // Summaries
  if (!ss.getSheetByName(SUM_R)) { buildSummary_(ss, SUM_R, 'Total claimed', 'R #,##0.00', 'Amount claimed per person per month (returned claims left out).'); done.push('Created ' + SUM_R); }
  if (!ss.getSheetByName(SUM_KM)) { buildSummary_(ss, SUM_KM, 'Total km', '#,##0', 'Kilometres claimed per person per month (returned claims left out).'); done.push('Created ' + SUM_KM); }

  // Start Here
  if (!ss.getSheetByName(START)) {
    const sh = ss.insertSheet(START, 0);
    title_(sh, 'Travel Claim Tracker', 'How this tracker works');
    const lines = [
      ['1.', 'Staff complete their S&T claim on the CTLI Admin site and click Submit to tracker. The claim lands on Claims as Submitted, and each journey on Journeys.'],
      ['2.', 'Each person has one claim per month. If they submit the same month again while it is Submitted or Returned, the new version replaces the old one.'],
      ['3.', 'Once the status moves to Checked, Sent to finance or Paid, the form cannot change that claim. Set it to Returned if the person must resubmit.'],
      ['4.', 'Update the yellow columns on Claims as the claim moves on: Status, Sent to finance, Paid on and Checked by.'],
      ['5.', 'Amounts by Month and Km by Month total each person per month. Change the year on Settings, and filter by unit at the top of each summary tab.'],
      ['6.', 'New people are added to Staff automatically. Check their details and set Active to No for people who leave.'],
      ['7.', 'To add a unit, add it to the Unit list on Settings. Staff then choose it on the form.'],
    ];
    sh.getRange(HEADER_ROW, 1, lines.length, 2).setValues(lines).setVerticalAlignment('top').setWrap(true).setFontFamily(FONT);
    sh.setColumnWidth(1, 40); sh.setColumnWidth(2, 720);
    done.push('Created Start Here');
  }

  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) { ss.deleteSheet(blank); done.push('Removed the empty Sheet1'); }
  [START, CLAIMS, JOURNEYS, SUM_R, SUM_KM, STAFF, SETTINGS, LOG].forEach((n, i) => { const s = ss.getSheetByName(n); if (s) { ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); } });
  ss.setActiveSheet(ss.getSheetByName(START));
  SpreadsheetApp.getUi().alert('Travel claim tracker',
    (done.length ? done.join('\n') : 'Everything was already set up.') +
    '\n\nNext: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone), then paste the web app URL into the travel claim form.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function buildSummary_(ss, name, valueHead, fmt, note) {
  const sh = ss.insertSheet(name);
  title_(sh, name, note);
  const c = h => CLAIM_HEAD.indexOf(h) + 1;
  const col = h => "Claims!$" + colL_(c(h)) + "$" + FIRST_ROW + ":$" + colL_(c(h));
  sh.getRange('A3').setValue('Unit').setFontWeight('bold').setFontFamily(FONT);
  sh.getRange('B3').setValue('All').setBackground(INPUT).setFontFamily(FONT)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['All'].concat(readUnits_(ss).length ? readUnits_(ss) : [DEFAULT_UNIT]), true).setAllowInvalid(true).build());
  sh.getRange('C3').setValue('Type a unit or choose All. Year comes from Settings.').setFontColor('#666666').setFontFamily(FONT);
  // header row 5: names column then 12 months then total
  sh.getRange(5, 1).setValue('Name');
  for (let mth = 1; mth <= 12; mth++) sh.getRange(5, mth + 1).setFormula('=DATE(TravelYear,' + mth + ',1)');
  sh.getRange(5, 14).setValue('Total');
  sh.getRange(5, 2, 1, 12).setNumberFormat('mmm yyyy');
  head_(sh.getRange(5, 1, 1, 14));
  // totals row 6
  sh.getRange(6, 1).setValue('All staff shown');
  sh.getRange(6, 2, 1, 13).setFormulaR1C1('=SUM(R8C:R507C)');
  sh.getRange(6, 1, 1, 14).setFontWeight('bold').setBackground(SHADE);
  // names from row 8: everyone with a claim in the year, filtered by unit
  sh.getRange(8, 1).setFormula('=IFERROR(SORT(UNIQUE(FILTER(' + col('Name') + ',' + col('Name') + '<>"",YEAR(' + col('Claim month') + ')=TravelYear,' +
    '(($B$3="All")+(' + col('Unit') + '=$B$3))>0))),"")');
  const cName = col('Name'), mo = col('Claim month'), val = col(valueHead), stat = col('Status'), unit = col('Unit');
  sh.getRange(8, 2, 500, 12).setFormulaR1C1('=IF(RC1="","",SUMIFS(' + val + ',' + cName + ',RC1,' + mo + ',">="&R5C,' + mo + ',"<"&EDATE(R5C,1),' + stat + ',"<>Returned",' + unit + ',IF(R3C2="All","*",R3C2)))');
  sh.getRange(8, 14, 500, 1).setFormulaR1C1('=IF(RC1="","",SUM(RC2:RC13))');
  sh.getRange(6, 2, 503, 13).setNumberFormat(fmt);
  sh.getRange(8, 14, 500, 1).setFontWeight('bold');
  sh.setColumnWidth(1, 200);
  for (let i = 2; i <= 14; i++) sh.setColumnWidth(i, 95);
  sh.setFrozenRows(6); sh.setFrozenColumns(1);
}

function title_(sh, t, sub) {
  sh.getRange(1, 1).setValue(t).setFontFamily(FONT).setFontSize(16).setFontWeight('bold').setFontColor(NAVY);
  sh.getRange(2, 1).setValue(sub).setFontFamily(FONT).setFontColor('#444444');
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(FONT);
}
function head_(rng) { rng.setFontWeight('bold').setBackground(NAVY).setFontColor('#FFFFFF').setWrap(true).setVerticalAlignment('middle').setFontFamily(FONT); }

function checkSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const missing = [START, CLAIMS, JOURNEYS, SUM_R, SUM_KM, STAFF, SETTINGS, LOG].filter(n => !ss.getSheetByName(n));
  const claims = ss.getSheetByName(CLAIMS);
  SpreadsheetApp.getUi().alert('Check set-up',
    'Units: ' + (readUnits_(ss).join(', ') || 'none') + '\n' +
    'Claims recorded: ' + (claims ? Math.max(0, claims.getLastRow() - HEADER_ROW) : 0) + '\n' +
    (missing.length ? 'Missing tabs: ' + missing.join(', ') + '. Run Set up tracker.' : 'All tabs are in place.'),
    SpreadsheetApp.getUi().ButtonSet.OK);
}
