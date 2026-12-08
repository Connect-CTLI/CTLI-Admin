/**
 * CTLI Catering and Venue Bookings: links the online booking form and the weekly catering schedule to this sheet.
 *
 * Set up once:
 *   1. Create a Google Sheet (for example "CTLI Catering and Venue Bookings"). Extensions > Apps Script.
 *      Paste this file over the sample code and save.
 *   2. Reload the sheet. Use the new menu: CTLI Bookings > Set up tracker. Allow access when Google asks
 *      (it needs the sheet, and Drive to save the booking PDFs).
 *   3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy and copy the URL.
 *   4. Paste the URL into TRACKER_URL in catering-booking/index.html AND catering-schedule/index.html on GitHub.
 *
 * Every booking submitted from the form lands on the Bookings tab as "Submitted", with a PDF of the
 * confirmation saved in the Drive folder "CTLI Booking Confirmations" and linked on its row.
 * A booking that needs hostel accommodation gets a second row directly below it (Type: Accommodation, ref ending -H),
 * with the hostel dates and numbers and the same PDF, so accommodation can be confirmed separately.
 * The logistics manager opens the weekly catering schedule and clicks "Load bookings from the tracker".
 */

const HEADER_ROW = 4, FIRST_ROW = 5;
const NAVY = '#001489', HEAD = '#B4C6E7', INPUT = '#FFF2CC', FONT = 'Century Gothic';
const BOOKINGS = 'Bookings', LOG = 'Form Log', START = 'Start Here', SETTINGS = 'Settings';
const FOLDER_NAME = 'CTLI Booking Confirmations';
const STATUSES = ['Submitted', 'Confirmed', 'Cancelled'];
const HEAD_COLS = ['Ref', 'Type', 'Received', 'Responsible official', 'Intervention', 'First day', 'Last day', 'Participants', 'No dietary requirements',
  'Vegetarian', 'Hostel', 'Hostel period', 'Females', 'Males', 'Catering times', 'Preferred venue', 'Notes',
  'Status', 'Venue allocated', 'Logistics notes', 'PDF', 'Submission ID', 'Data'];

/* ------------------------------------------------------------------ menu */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CTLI Bookings')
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
    else if (p.action === 'week') out = week_(p.from, p.to);
    else out = { ok: true, tracker: SpreadsheetApp.getActiveSpreadsheet().getName() };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  const json = JSON.stringify(out);
  if (p.callback && /^[A-Za-z_$][\w$]*$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ a booking from the form */
function submit_(d) {
  if (!d || !d.id) throw new Error('The form did not send a booking ID.');
  if (!d.intervention || !d.official) throw new Error('The responsible official and the name of the intervention are needed.');
  const start = toDate_(d.start), end = toDate_(d.end || d.start);
  if (!start) throw new Error('The booking dates are missing.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(BOOKINGS);
  if (!sh) throw new Error('The tracker is not set up yet. Run CTLI Bookings > Set up tracker.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = headers_(sh), c = x => h.indexOf(x) + 1;
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const now = new Date();
    let row = 0, ref = '', status = '', oldPdf = '';
    const last = sh.getLastRow();
    row = findRow_(sh, c('Submission ID'), d.id);
    if (row) {
      ref = String(sh.getRange(row, c('Ref')).getValue());
      status = String(sh.getRange(row, c('Status')).getValue()).trim();
      if (status === 'Confirmed' || status === 'Cancelled') {
        throw new Error('This booking (' + ref + ') is already marked "' + status + '" by logistics, so it cannot be changed from the form. Contact the logistics manager.');
      }
      oldPdf = String(sh.getRange(row, c('PDF')).getValue());
    } else {
      row = Math.max(last, HEADER_ROW) + 1;
      ref = 'BK-' + Utilities.formatDate(start, tz, 'yyMMdd') + '-' + nextNo_(sh, c('Ref'), Utilities.formatDate(start, tz, 'yyMMdd'));
    }

    const T = d.times || {}, cat = d.cat || {}, ho = d.hostel || {};
    const timesTxt = d.noCatering ? 'No catering' : [['arrival', 'On arrival'], ['mid', 'Mid-morning'], ['lunch', 'Lunch'], ['afternoon', 'Mid-afternoon'], ['supper', 'Supper']]
      .filter(([k]) => T[k]).map(([k, l]) => l + ' ' + T[k]).join('; ');
    const hostelPeriod = ho.need ? rangeTxt_(toDate_(ho.start || d.start), toDate_(ho.end || d.end || d.start), tz) : 'N/A';

    let pdfUrl = '';
    try { pdfUrl = makePdf_(d, ref, tz, hostelPeriod); } catch (e) { pdfUrl = ''; }
    if (oldPdf && pdfUrl) { try { DriveApp.getFileById(idFromUrl_(oldPdf)).setTrashed(true); } catch (e) {} }

    const v = {
      'Ref': ref, 'Type': 'Catering and venue', 'Received': now, 'Responsible official': d.official, 'Intervention': d.intervention, 'First day': start, 'Last day': end || start,
      'Participants': d.noCatering ? '' : num_(cat.total), 'No dietary requirements': d.noCatering ? '' : num_(cat.normal), 'Vegetarian': d.noCatering ? '' : num_(cat.veg),
      'Hostel': ho.need ? 'Yes' : 'No', 'Hostel period': hostelPeriod, 'Females': ho.need ? num_(ho.f) : '', 'Males': ho.need ? num_(ho.m) : '',
      'Catering times': timesTxt, 'Preferred venue': d.venue || '', 'Notes': d.notes || '', 'Status': 'Submitted',
      'PDF': pdfUrl, 'Submission ID': d.id, 'Data': JSON.stringify(d),
    };
    writeRow_(sh, h, row, v);

    // hostel accommodation: its own row directly below the booking
    const hid = d.id + '#H';
    let hrow = findRow_(sh, c('Submission ID'), hid);
    let hostelNote = '';
    if (ho.need) {
      const hs = toDate_(ho.start || d.start), he = toDate_(ho.end || d.end || d.start) || hs;
      const hv = {
        'Ref': ref + '-H', 'Type': 'Accommodation', 'Received': now, 'Responsible official': d.official, 'Intervention': d.intervention,
        'First day': hs, 'Last day': he, 'Participants': (num_(ho.f) || 0) + (num_(ho.m) || 0) || '', 'No dietary requirements': num_(ho.normal), 'Vegetarian': num_(ho.veg),
        'Hostel': 'Yes', 'Hostel period': hostelPeriod, 'Females': num_(ho.f), 'Males': num_(ho.m), 'Catering times': '', 'Preferred venue': 'Hostel',
        'Notes': d.notes || '', 'Status': 'Submitted', 'PDF': pdfUrl, 'Submission ID': hid, 'Data': '',
      };
      if (hrow) {
        const hst = String(sh.getRange(hrow, c('Status')).getValue()).trim();
        if (hst === 'Confirmed' || hst === 'Cancelled') hostelNote = 'The hostel accommodation (' + ref + '-H) is already ' + hst.toLowerCase() + ', so it was not changed.';
        else writeRow_(sh, h, hrow, hv);
      } else {
        hrow = row + 1;
        if (sh.getLastRow() >= hrow) sh.insertRowAfter(row);
        writeRow_(sh, h, hrow, hv);
      }
    } else if (hrow) {
      const hst = String(sh.getRange(hrow, c('Status')).getValue()).trim();
      if (hst === 'Confirmed') hostelNote = 'The hostel accommodation was already confirmed, so its row was kept. Ask logistics to cancel it.';
      else sh.deleteRow(hrow);
    }
    ss.getSheetByName(LOG).appendRow([now, d.id, ref, d.official, d.intervention, start, (status ? 'Updated' : 'Added') + (ho.need ? ' with hostel' : ''), pdfUrl ? 'PDF saved' : 'No PDF']);
    return { ok: true, ref: ref, updated: !!status, pdf: pdfUrl, hostel: !!ho.need, note: hostelNote };

  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ bookings for a week (for the catering schedule) */
function week_(from, to) {
  const a = toDate_(from), b = toDate_(to || from);
  if (!a) throw new Error('No week was given.');
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BOOKINGS);
  if (!sh) throw new Error('The tracker is not set up yet.');
  const h = headers_(sh), last = sh.getLastRow();
  if (last < FIRST_ROW) return { ok: true, bookings: [] };
  const rows = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, h.length).getValues();
  const c = x => h.indexOf(x);
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const out = [], acc = [];
  rows.forEach(r => {
    if (!r[c('Ref')]) return;
    const status = String(r[c('Status')]).trim();
    if (status === 'Cancelled') return;
    const s = r[c('First day')] instanceof Date ? r[c('First day')] : toDate_(r[c('First day')]);
    const e = r[c('Last day')] instanceof Date ? r[c('Last day')] : (toDate_(r[c('Last day')]) || s);
    if (!s || e < a || s > b) return;
    const ymd = x => Utilities.formatDate(x, tz, 'yyyy-MM-dd');
    if (c('Type') >= 0 && String(r[c('Type')]) === 'Accommodation') {
      acc.push({ ref: r[c('Ref')], status: status, official: r[c('Responsible official')], intervention: r[c('Intervention')], start: ymd(s), end: ymd(e),
        females: r[c('Females')], males: r[c('Males')], normal: r[c('No dietary requirements')], veg: r[c('Vegetarian')], notes: r[c('Logistics notes')] || '', pdf: r[c('PDF')] || '' });
      return;
    }
    let d = {};
    try { d = JSON.parse(r[c('Data')] || '{}'); } catch (x) {}
    d.start = ymd(s); d.end = ymd(e);
    d.official = r[c('Responsible official')] || d.official;
    d.intervention = r[c('Intervention')] || d.intervention;
    out.push({ ref: r[c('Ref')], status: status, venueAllocated: r[c('Venue allocated')] || '', logisticsNotes: r[c('Logistics notes')] || '', pdf: r[c('PDF')] || '', booking: d });
  });
  return { ok: true, bookings: out, accommodation: acc };

}

/* ------------------------------------------------------------------ PDF of the confirmation, saved in Drive */
function makePdf_(d, ref, tz, hostelPeriod) {
  const e = s => String(s == null ? '' : s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
  const T = d.times || {}, cat = d.cat || {}, ho = d.hostel || {}, ct = d.contact || {};
  const row = (l, v) => '<tr><td class="l">' + e(l) + '</td><td class="v">' + e(v) + '</td></tr>';
  const head = t => '<tr><td colspan="2" class="h">' + e(t) + '</td></tr>';
  const na = v => ho.need ? v : 'N/A';
  const html = '<html><head><style>body{font-family:"Century Gothic",Arial,sans-serif;font-size:10pt;margin:24px 36px}' +
    '.who{text-align:right;color:' + NAVY + ';font-size:9pt;line-height:1.35}.stripe{border-bottom:6px solid #8089C4;margin:8px 0 14px}' +
    '.t1{text-align:center;margin:6px 0}.t2{text-align:center;font-weight:bold;margin:0 0 4px}.ref{text-align:center;font-size:8.5pt;color:#444;margin:0 0 10px}' +
    'table{width:100%;border-collapse:collapse}td{border:1px solid #000;padding:4px 6px;width:50%}td.l{text-align:right}td.v{text-align:center}td.h{background:' + HEAD + ';text-align:center;font-weight:bold}</style></head><body>' +
    '<div class="who">Western Cape Education Department<br>' + e(ct.name) + '<br><b>Directorate: Cape Teaching and Leadership Institute</b><br><b>(including EDULIS)</b><br>' + e(ct.email) + (ct.email && ct.phone ? ' I ' : '') + e(ct.phone) + '</div><div class="stripe"></div>' +
    '<div class="t1">Cape Teaching &amp; Leadership Institute: Confirmation of booking logistics</div><div class="t2">Internal confirmation of booking logistics</div><div class="ref">Booking ref: ' + e(ref) + '</div><table>' +
    head('Official Details') + row('Responsible Official: (D: CTLI)', d.official) + row('Name of Intervention:', d.intervention) + row('Period/Date:', rangeTxt_(toDate_(d.start), toDate_(d.end || d.start), tz)) +
    head('Daily Catering Requirements') + row('Total Participants for catering:', d.noCatering ? 'No catering' : cat.total) + row('Total Meals with no Dietary Requirements:', d.noCatering ? '' : cat.normal) + row('Total Vegetarian Meals:', d.noCatering ? '' : cat.veg) +
    head('Hostel Accommodation Requirements') + row('Period:', hostelPeriod) + row('Total Number of Females:', na(ho.f)) + row('Total Number of Males:', na(ho.m)) + row('Total Meals with no Dietary Requirements:', na(ho.normal)) + row('Total Vegetarian Meals:', na(ho.veg)) +
    head('Catering Times') + row('On Arrival:', T.arrival) + row('Mid-Morning', T.mid) + row('Lunch:', T.lunch) + row('Mid-Afternoon', T.afternoon) + row('Supper:', T.supper) +
    head('Preferred Catering Venue') + '<tr><td colspan="2" class="v" style="font-size:8.5pt;font-weight:bold;background:' + HEAD + '">(Venues will be allocated based on availability and group size)</td></tr>' +
    '<tr><td colspan="2" class="v">' + e(d.venue) + '</td></tr>' + (d.notes ? '<tr><td colspan="2" class="v">' + e(d.notes) + '</td></tr>' : '') + '</table></body></html>';
  const blob = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf');
  const name = ('Booking_Logistics_' + String(d.intervention || 'booking').replace(/[^A-Za-z0-9 ]+/g, ' ').trim().split(/\s+/).slice(0, 7).join('_') + '_' + (d.start || '') + '_' + ref).replace(/_+/g, '_');
  blob.setName(name + '.pdf');
  return folder_().createFile(blob).getUrl();
}
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

/* ------------------------------------------------------------------ helpers */
function findRow_(sh, col, id) {
  const last = sh.getLastRow();
  if (last < FIRST_ROW || col < 1) return 0;
  const ids = sh.getRange(FIRST_ROW, col, last - FIRST_ROW + 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return FIRST_ROW + i;
  return 0;
}
function writeRow_(sh, h, row, v) {
  const line = sh.getRange(row, 1, 1, h.length).getValues()[0];
  h.forEach((k, i) => { if (k in v) line[i] = v[k]; });
  sh.getRange(row, 1, 1, h.length).setValues([line]);
}
function headers_(sh) { return sh.getRange(HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim()); }
function nextNo_(sh, col, stem) {
  const last = sh.getLastRow(); let n = 0;
  if (last >= FIRST_ROW) sh.getRange(FIRST_ROW, col, last - FIRST_ROW + 1, 1).getValues().forEach(r => {
    const m = String(r[0]).match(new RegExp('^BK-' + stem + '-(\\d+)$')); if (m) n = Math.max(n, Number(m[1]));
  });
  return ('00' + (n + 1)).slice(-3);
}
function toDate_(s) {
  if (s instanceof Date) return s;
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
function rangeTxt_(a, b, tz) {
  if (!a) return '';
  const f = (d, p) => Utilities.formatDate(d, tz, p);
  if (!b || f(a, 'yyyyMMdd') === f(b, 'yyyyMMdd')) return f(a, 'd MMMM yyyy');
  if (f(a, 'yyyyMM') === f(b, 'yyyyMM')) return f(a, 'd') + ' to ' + f(b, 'd MMMM yyyy');
  if (f(a, 'yyyy') === f(b, 'yyyy')) return f(a, 'd MMMM') + ' to ' + f(b, 'd MMMM yyyy');
  return f(a, 'd MMMM yyyy') + ' to ' + f(b, 'd MMMM yyyy');
}
function num_(v) { const n = parseInt(String(v == null ? '' : v).replace(/\D/g, ''), 10); return isNaN(n) ? '' : n; }
function idFromUrl_(u) { const m = String(u).match(/[-\w]{25,}/); return m ? m[0] : ''; }
function fromB64_(s) {
  s = String(s).replace(/-/g, '+').replace(/_/g, '/');
  while (s.length % 4) s += '=';
  return Utilities.newBlob(Utilities.base64Decode(s)).getDataAsString('UTF-8');
}

/* ------------------------------------------------------------------ set-up: builds every tab */
function setupTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Africa/Johannesburg');
  const done = [];
  const ex = ss.getSheetByName(BOOKINGS);
  if (ex && headers_(ex).indexOf('Type') < 0) {
    ex.insertColumnAfter(1);
    ex.getRange(HEADER_ROW, 2).setValue('Type'); head_(ex.getRange(HEADER_ROW, 2));
    if (ex.getLastRow() >= FIRST_ROW) ex.getRange(FIRST_ROW, 2, ex.getLastRow() - FIRST_ROW + 1, 1).setValue('Catering and venue');
    ex.setColumnWidth(2, 130);
    shadeAccommodation_(ex);
    done.push('Added the Type column to Bookings (hostel accommodation now gets its own row)');
  }
  if (!ss.getSheetByName(BOOKINGS)) {
    const sh = ss.insertSheet(BOOKINGS);
    title_(sh, 'Catering and Venue Bookings', 'Bookings from the online form land here as Submitted. Hostel accommodation gets its own shaded row directly below (Type: Accommodation). Support Services: set Status, Venue allocated and Logistics notes (yellow columns). Confirmed and Cancelled rows cannot be changed from the form.');
    sh.getRange(HEADER_ROW, 1, 1, HEAD_COLS.length).setValues([HEAD_COLS]); head_(sh.getRange(HEADER_ROW, 1, 1, HEAD_COLS.length));
    const c = x => HEAD_COLS.indexOf(x) + 1, R = 3000;
    sh.getRange(FIRST_ROW, c('Received'), R, 1).setNumberFormat('d mmm yyyy hh:mm');
    sh.getRange(FIRST_ROW, c('First day'), R, 2).setNumberFormat('ddd d mmm yyyy');
    sh.getRange(FIRST_ROW, c('Status'), R, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
    sh.getRange(FIRST_ROW, c('Status'), R, 3).setBackground(INPUT);
    const rng = sh.getRange(FIRST_ROW, c('Status'), R, 1);
    sh.setConditionalFormatRules([['Submitted', '#FFF2CC'], ['Confirmed', '#E2EFDA'], ['Cancelled', '#FCE4E4']]
      .map(([t, col]) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(t).setBackground(col).setRanges([rng]).build()));
    const w = { 'Ref': 110, 'Received': 125, 'Responsible official': 160, 'Intervention': 230, 'First day': 110, 'Last day': 110, 'Catering times': 260,
      'Preferred venue': 150, 'Notes': 200, 'Status': 100, 'Venue allocated': 150, 'Logistics notes': 220, 'PDF': 140, 'Hostel period': 150 };
    HEAD_COLS.forEach((x, i) => sh.setColumnWidth(i + 1, w[x] || 85));
    sh.setFrozenRows(HEADER_ROW); sh.setFrozenColumns(c('Intervention'));
    sh.hideColumns(c('Submission ID'), 2);
    sh.getRange(HEADER_ROW, 1, 1, HEAD_COLS.length).createFilter();
    shadeAccommodation_(sh);
    done.push('Created Bookings');
  }
  if (!ss.getSheetByName(LOG)) {
    const sh = ss.insertSheet(LOG);
    title_(sh, 'Form Log', 'Every submission from the online booking form, including updates. For checking only.');
    const hd = ['Received', 'Submission ID', 'Ref', 'Responsible official', 'Intervention', 'First day', 'Result', 'PDF'];
    sh.getRange(HEADER_ROW, 1, 1, hd.length).setValues([hd]); head_(sh.getRange(HEADER_ROW, 1, 1, hd.length));
    sh.getRange(FIRST_ROW, 1, 5000, 1).setNumberFormat('d mmm yyyy hh:mm'); sh.getRange(FIRST_ROW, 6, 5000, 1).setNumberFormat('d mmm yyyy');
    [125, 120, 110, 160, 230, 100, 90, 90].forEach((x, i) => sh.setColumnWidth(i + 1, x));
    sh.setFrozenRows(HEADER_ROW);
    done.push('Created Form Log');
  }
  if (!ss.getSheetByName(START)) {
    const sh = ss.insertSheet(START, 0);
    title_(sh, 'CTLI Catering and Venue Bookings', 'How this tracker works');
    const lines = [
      ['1.', 'Staff complete the booking on the CTLI Admin site (Confirmation of Booking Logistics) and click Submit booking. It lands on Bookings as Submitted, with a reference such as BK-270218-001.'],
      ['2.', 'A PDF of each confirmation is saved in the Drive folder "' + FOLDER_NAME + '" and linked in the PDF column. Share that folder with anyone who needs to open the PDFs.'],
      ['3.', 'Every Friday, open the Weekly Catering Schedule on the CTLI Admin site, choose next week and click Load bookings from the tracker. All bookings for that week come in at once.'],
      ['4.', 'Set Status to Confirmed once logistics are arranged, or Cancelled. Venue allocated replaces the preferred venue on the schedule. Confirmed and Cancelled bookings cannot be changed from the form.'],
      ['5.', 'If a booking is changed and submitted again while it is still Submitted, its row and PDF are updated.'],
      ['6.', 'A booking that needs hostel accommodation gets a second, shaded row directly below it (Type: Accommodation, ref ending -H) with the hostel dates, females, males and meals, and the same PDF. Confirm or cancel it on its own row. The weekly catering schedule lists the week\'s hostel accommodation at the end.'],
    ];
    sh.getRange(HEADER_ROW, 1, lines.length, 2).setValues(lines).setWrap(true).setVerticalAlignment('top').setFontFamily(FONT);
    sh.setColumnWidth(1, 40); sh.setColumnWidth(2, 760);
    done.push('Created Start Here');
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) { ss.deleteSheet(blank); done.push('Removed the empty Sheet1'); }
  const f = folder_(); done.push('Booking PDFs will be saved in the Drive folder "' + f.getName() + '"');
  SpreadsheetApp.getUi().alert('Booking tracker', done.join('\n') + '\n\nNext: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone), then paste the web app URL into the booking form and the weekly catering schedule.', SpreadsheetApp.getUi().ButtonSet.OK);
}
function shadeAccommodation_(sh) {
  const rng = sh.getRange(FIRST_ROW, 1, 3000, sh.getLastColumn());
  const rules = sh.getConditionalFormatRules().filter(r => !(r.getBooleanCondition() && String(r.getBooleanCondition().getCriteriaValues()[0]).indexOf('Accommodation') >= 0));
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B' + FIRST_ROW + '="Accommodation"').setBackground('#EEF1FA').setItalic(true).setRanges([rng]).build());
  sh.setConditionalFormatRules(rules);
}
function title_(sh, t, sub) {
  sh.getRange(1, 1).setValue(t).setFontFamily(FONT).setFontSize(16).setFontWeight('bold').setFontColor(NAVY);
  sh.getRange(2, 1).setValue(sub).setFontFamily(FONT).setFontColor('#444444');
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(FONT);
}
function head_(rng) { rng.setFontWeight('bold').setBackground(NAVY).setFontColor('#FFFFFF').setWrap(true).setVerticalAlignment('middle').setFontFamily(FONT); }
function checkSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(BOOKINGS);
  SpreadsheetApp.getUi().alert('Check set-up', (sh ? 'Bookings recorded: ' + Math.max(0, sh.getLastRow() - HEADER_ROW) : 'The Bookings tab is missing. Run Set up tracker.') +
    '\nPDF folder: ' + folder_().getName(), SpreadsheetApp.getUi().ButtonSet.OK);
}
