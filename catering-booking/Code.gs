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
 *
 * Hostel accommodation register: the programme coordinator lists the guests for that -H booking on the online
 * Hostel Accommodation Register form. Guests land on the Guests tab, rooms are allocated from the Rooms tab
 * (by gender and free beds for those nights; Support Services can change any room), and a PDF of the register
 * is saved in the same Drive folder and linked on the booking's Accommodation row. Occupancy shows any night.
 * The logistics manager opens the weekly catering schedule and clicks "Load bookings from the tracker".
 */

const HEADER_ROW = 4, FIRST_ROW = 5;
const NAVY = '#001489', HEAD = '#B4C6E7', INPUT = '#FFF2CC', FONT = 'Century Gothic';
const BOOKINGS = 'Bookings', LOG = 'Form Log', START = 'Start Here', SETTINGS = 'Settings';
const ROOMS = 'Rooms', GUESTS = 'Guests', OCC = 'Occupancy';
const FOLDER_NAME = 'CTLI Booking Confirmations';
const STATUSES = ['Submitted', 'Confirmed', 'Cancelled'];
const HEAD_COLS = ['Ref', 'Type', 'Received', 'Responsible official', 'Intervention', 'First day', 'Last day', 'Participants', 'No dietary requirements',
  'Vegetarian', 'Hostel', 'Hostel period', 'Females', 'Males', 'Catering times', 'Preferred venue', 'Notes',
  'Status', 'Venue allocated', 'Logistics notes', 'PDF', 'Guests', 'Register PDF', 'Submission ID', 'Data'];
const GUEST_COLS = ['Booking ref', 'Guest', 'Surname', 'Name', 'Gender', 'Persal number', 'Cellphone', 'School/Office', 'District', 'Arrival', 'Departure', 'Room', 'Key out', 'Key returned', 'Notes', 'Submission ID'];
const ROOM_COLS = ['Room', 'Block', 'Gender', 'Beds', 'Status', 'Notes'];

/* ------------------------------------------------------------------ menu */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CTLI Bookings')
    .addItem('Set up tracker', 'setupTracker')
    .addItem('Allocate rooms for a booking', 'allocateFromMenu')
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
    else if (p.action === 'lookup') out = lookup_(p.ref);
    else if (p.action === 'hostel') out = hostel_(JSON.parse(fromB64_(p.d || '')));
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


/* ------------------------------------------------------------------ hostel accommodation register */
function findHostelRow_(sh, h, ref) {
  const r = String(ref || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!r) return 0;
  const want = /-H$/.test(r) ? r : r + '-H';
  return findRow_(sh, h.indexOf('Ref') + 1, want);
}
function lookup_(ref) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(BOOKINGS);
  if (!sh) throw new Error('The tracker is not set up yet.');
  const h = headers_(sh), row = findHostelRow_(sh, h, ref);
  if (!row) {
    const base = findRow_(sh, h.indexOf('Ref') + 1, String(ref || '').trim().toUpperCase().replace(/-H$/, ''));
    throw new Error(base ? 'Booking ' + String(ref).toUpperCase() + ' has no hostel accommodation on the tracker. Ask the person who made the booking to tick hostel accommodation and submit it again.'
      : 'No booking with the reference ' + String(ref).toUpperCase() + ' was found on the tracker.');
  }
  const v = sh.getRange(row, 1, 1, h.length).getValues()[0], c = x => h.indexOf(x);
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone(), ymd = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  return { ok: true, ref: v[c('Ref')], status: v[c('Status')], official: v[c('Responsible official')], intervention: v[c('Intervention')],
    start: ymd(v[c('First day')]), end: ymd(v[c('Last day')]), females: v[c('Females')], males: v[c('Males')], guests: guestsFor_(ss, v[c('Ref')]) };
}
function guestsFor_(ss, ref) {
  const g = ss.getSheetByName(GUESTS); if (!g) return [];
  const h = headers_(g), last = g.getLastRow(); if (last < FIRST_ROW) return [];
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone(), ymd = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || '');
  return g.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, h.length).getValues().filter(r => String(r[0]) === String(ref)).map(r => ({
    surname: r[h.indexOf('Surname')], name: r[h.indexOf('Name')], gender: r[h.indexOf('Gender')], persal: String(r[h.indexOf('Persal number')] || ''),
    cell: String(r[h.indexOf('Cellphone')] || ''), school: r[h.indexOf('School/Office')], district: r[h.indexOf('District')],
    arrival: ymd(r[h.indexOf('Arrival')]), departure: ymd(r[h.indexOf('Departure')]), room: r[h.indexOf('Room')], keyOut: !!r[h.indexOf('Key out')] }));
}
function hostel_(d) {
  if (!d || !d.ref) throw new Error('The booking reference is missing.');
  const list = (d.guests || []).filter(x => x && (String(x.surname || '').trim() || String(x.name || '').trim()));
  if (!list.length) throw new Error('No guests were sent.');
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(BOOKINGS), gs = ss.getSheetByName(GUESTS);
  if (!sh || !gs || !ss.getSheetByName(ROOMS)) throw new Error('The hostel tabs are not set up yet. Run CTLI Bookings > Set up tracker.');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const h = headers_(sh), row = findHostelRow_(sh, h, d.ref);
    if (!row) throw new Error('No hostel accommodation booking ' + String(d.ref).toUpperCase() + ' was found on the tracker.');
    const bv = sh.getRange(row, 1, 1, h.length).getValues()[0], bc = x => h.indexOf(x);
    if (String(bv[bc('Status')]).trim() === 'Cancelled') throw new Error('This hostel booking is cancelled on the tracker.');
    const ref = bv[bc('Ref')], hs = bv[bc('First day')], he = bv[bc('Last day')];
    const gh = headers_(gs), gc = x => gh.indexOf(x) + 1;
    // earlier guests for this booking: keep their rooms, refuse if keys are already out
    const last = gs.getLastRow(), prev = {};
    if (last >= FIRST_ROW) {
      const rows = gs.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, gh.length).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][0]) !== String(ref)) continue;
        if (rows[i][gc('Key out') - 1]) throw new Error('Keys have already been handed out for ' + ref + ', so the register can no longer be changed from the form. Ask Support Services to update the Guests tab.');
        prev[guestKey_(rows[i][gc('Persal number') - 1], rows[i][gc('Surname') - 1], rows[i][gc('Name') - 1])] = rows[i][gc('Room') - 1];
        gs.deleteRow(FIRST_ROW + i);
      }
    }
    const start = Math.max(gs.getLastRow(), HEADER_ROW) + 1;
    const out = list.map((x, i) => {
      const a = toDate_(x.arrival) || hs, b = toDate_(x.departure) || he;
      const v = { 'Booking ref': ref, 'Guest': i + 1, 'Surname': clean_(x.surname), 'Name': clean_(x.name), 'Gender': gender_(x.gender), 'Persal number': String(x.persal || '').replace(/\D/g, ''),
        'Cellphone': clean_(x.cell), 'School/Office': clean_(x.school), 'District': clean_(x.district), 'Arrival': a, 'Departure': b,
        'Room': prev[guestKey_(x.persal, x.surname, x.name)] || '', 'Key out': '', 'Key returned': '', 'Notes': clean_(x.notes), 'Submission ID': d.id || '' };
      return gh.map(k => (k in v) ? v[k] : '');
    });
    gs.getRange(start, 1, out.length, gh.length).setValues(out);
    gs.getRange(start, gc('Persal number'), out.length, 2).setNumberFormat('@');
    const notAllocated = allocate_(ss, ref);
    const guests = guestsFor_(ss, ref);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    let pdf = '';
    try { pdf = makeRegisterPdf_(d, bv, h, guests, tz); } catch (e) { pdf = ''; }
    const oldPdf = bc('Register PDF') >= 0 ? String(bv[bc('Register PDF')]) : '';
    if (oldPdf && pdf) { try { DriveApp.getFileById(idFromUrl_(oldPdf)).setTrashed(true); } catch (e) {} }
    writeRow_(sh, h, row, { 'Guests': guests.length, 'Register PDF': pdf });
    ss.getSheetByName(LOG).appendRow([new Date(), d.id || '', ref, d.contact && d.contact.name || '', bv[bc('Intervention')], hs, 'Hostel register: ' + guests.length + ' guests' + (notAllocated ? ', ' + notAllocated + ' without a room' : ''), pdf ? 'PDF saved' : 'No PDF']);
    const f = num_(bv[bc('Females')]) || 0, m = num_(bv[bc('Males')]) || 0, gf = guests.filter(x => x.gender === 'F').length, gm = guests.filter(x => x.gender === 'M').length;
    const warnings = [];
    if ((f || m) && (gf !== f || gm !== m)) warnings.push('The booking was for ' + f + ' females and ' + m + ' males; the register has ' + gf + ' and ' + gm + '. Update the booking if the numbers have changed.');
    if (notAllocated) warnings.push(notAllocated + ' guest' + (notAllocated === 1 ? '' : 's') + ' could not be given a room: no free bed for those nights. Support Services will allocate one.');
    return { ok: true, ref: ref, guests: guests, pdf: pdf, warnings: warnings };
  } finally {
    lock.releaseLock();
  }
}
function guestKey_(persal, surname, name) {
  const p = String(persal || '').replace(/\D/g, '');
  return p ? 'P' + p : 'N' + String(surname || '').trim().toLowerCase() + '|' + String(name || '').trim().toLowerCase();
}
function clean_(s) { return String(s == null ? '' : s).trim().replace(/^[=+@-]+/, ''); }
function gender_(g) { const s = String(g || '').trim().toUpperCase(); return s.charAt(0) === 'F' ? 'F' : s.charAt(0) === 'M' ? 'M' : ''; }

/* rooms: by gender (or Any), with a free bed on every night of the stay; fills rooms of the same booking first */
function allocate_(ss, ref) {
  const rs = ss.getSheetByName(ROOMS), gs = ss.getSheetByName(GUESTS);
  const rh = headers_(rs), gh = headers_(gs);
  const rl = rs.getLastRow(), gl = gs.getLastRow();
  if (rl < FIRST_ROW || gl < FIRST_ROW) return 0;
  const rooms = rs.getRange(FIRST_ROW, 1, rl - FIRST_ROW + 1, rh.length).getValues()
    .filter(r => r[rh.indexOf('Room')] !== '' && String(r[rh.indexOf('Status')] || 'Available').trim() !== 'Out of service')
    .map(r => ({ id: String(r[rh.indexOf('Room')]), gender: gender_(r[rh.indexOf('Gender')]), beds: Number(r[rh.indexOf('Beds')]) || 1 }));
  const rows = gs.getRange(FIRST_ROW, 1, gl - FIRST_ROW + 1, gh.length).getValues();
  const gi = x => gh.indexOf(x);
  const day = d => Math.floor((d instanceof Date ? d : toDate_(d) || new Date(0)).getTime() / 86400000 + 0.5);
  const nights = (a, b) => { const s = day(a), e = Math.max(day(b), s + 1); const out = []; for (let n = s; n < e; n++) out.push(n); return out; };
  const used = {};   // room|night -> beds taken
  rows.forEach(r => { const room = String(r[gi('Room')] || ''); if (!room) return; nights(r[gi('Arrival')], r[gi('Departure')]).forEach(n => { const k = room + '|' + n; used[k] = (used[k] || 0) + 1; }); });
  let missing = 0;
  const mine = rows.map((r, i) => ({ r, i })).filter(x => String(x.r[gi('Booking ref')]) === String(ref) && !x.r[gi('Room')]);
  mine.sort((a, b) => String(a.r[gi('Gender')]).localeCompare(String(b.r[gi('Gender')])));
  const groupRooms = rows.filter(r => String(r[gi('Booking ref')]) === String(ref) && r[gi('Room')]).map(r => String(r[gi('Room')]));
  mine.forEach(x => {
    const g = gender_(x.r[gi('Gender')]), ns = nights(x.r[gi('Arrival')], x.r[gi('Departure')]);
    const ok = rm => (!rm.gender || !g || rm.gender === g) && ns.every(n => (used[rm.id + '|' + n] || 0) < rm.beds);
    const pick = rooms.find(rm => groupRooms.indexOf(rm.id) >= 0 && ok(rm)) || rooms.find(rm => rm.gender === g && ok(rm)) || rooms.find(ok);
    if (!pick) { missing++; return; }
    ns.forEach(n => { const k = pick.id + '|' + n; used[k] = (used[k] || 0) + 1; });
    groupRooms.push(pick.id);
    gs.getRange(FIRST_ROW + x.i, gi('Room') + 1).setValue(pick.id);
  });
  return missing;
}
function allocateFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Allocate rooms', 'Booking reference (for example BK-270104-001-H). Guests on the Guests tab without a room get one.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const ref = String(r.getResponseText()).trim().toUpperCase();
  const missing = allocate_(SpreadsheetApp.getActiveSpreadsheet(), /-H$/.test(ref) ? ref : ref + '-H');
  ui.alert('Allocate rooms', missing ? missing + ' guest(s) still have no room: no free bed for those nights.' : 'Done. Every guest for ' + ref + ' has a room.', ui.ButtonSet.OK);
}

/* PDF of the accommodation register, in the format of the CTLI accommodation register, with rooms filled in */
function makeRegisterPdf_(d, bv, h, guests, tz) {
  const e = s => String(s == null ? '' : s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
  const c = x => h.indexOf(x), ct = d.contact || {};
  const period = rangeTxt_(bv[c('First day')], bv[c('Last day')], tz).toUpperCase();
  const head = '<div class="who">Western Cape Education Department<br>' + e(ct.name) + '<br><b>Directorate: Cape Teaching and Leadership Institute</b><br><b>(including EDULIS)</b><br>' + e(ct.email) + (ct.email && ct.phone ? ' I ' : '') + e(ct.phone) + '</div><div class="stripe"></div>';
  const th = '<tr><th>Surname</th><th>Name</th><th>Gender</th><th>Persal Number</th><th>Cellphone Number</th><th>School/Office/District</th><th>District</th><th>Room</th><th>Signature: Receipt of Key</th><th>Signature: Return of Key</th></tr>';
  const part = (who, list) => head +
    '<div class="t">Name of Intervention/Meeting: ' + e(bv[c('Intervention')]) + '<br>ACCOMMODATION REGISTER, ' + who + ': ' + e(period) + '<br><span style="font-weight:normal;font-size:8.5pt">Booking ref: ' + e(bv[c('Ref')]) + ' &middot; Responsible official: ' + e(bv[c('Responsible official')]) + ' &middot; ' + list.length + ' guest' + (list.length === 1 ? '' : 's') + '</span></div>' +
    '<table>' + th + list.map(g => '<tr><td>' + e(g.surname) + '</td><td>' + e(g.name) + '</td><td class="c">' + e(g.gender) + '</td><td>' + e(g.persal) + '</td><td>' + e(g.cell) + '</td><td>' + e(g.school) + '</td><td>' + e(g.district) + '</td><td class="c"><b>' + e(g.room) + '</b></td><td></td><td></td></tr>').join('') +
    Array(3).fill('<tr>' + '<td>&nbsp;</td>'.repeat(10) + '</tr>').join('') + '</table>';
  const fem = guests.filter(g => g.gender === 'F'), mal = guests.filter(g => g.gender === 'M');
  const parts = [];
  if (fem.length) parts.push(part('FEMALES (BLOCK C)', fem));
  if (mal.length) parts.push(part('MALES (BLOCK B)', mal));
  const html = '<html><head><style>@page{size:A4 landscape;margin:12mm}body{font-family:"Century Gothic",Arial,sans-serif;font-size:9pt}' +
    '.who{text-align:right;color:' + NAVY + ';font-size:8.5pt;line-height:1.3}.stripe{border-bottom:6px solid #8089C4;margin:6px 0 10px}' +
    '.t{font-weight:bold;font-size:10.5pt;line-height:1.5;margin:0 0 8px}table{width:100%;border-collapse:collapse}th,td{border:1px solid #000;padding:5px 4px;font-size:8.5pt;text-align:left}' +
    'th{background:' + HEAD + '}td.c{text-align:center}.pb{page-break-before:always}</style></head><body>' +
    parts.map((x, i) => i ? '<div class="pb">' + x + '</div>' : x).join('') + '</body></html>';
  const blob = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf');
  blob.setName(('Accommodation_Register_' + String(bv[c('Intervention')] || '').replace(/[^A-Za-z0-9 ]+/g, ' ').trim().split(/\s+/).slice(0, 6).join('_') + '_' + bv[c('Ref')]).replace(/_+/g, '_') + '.pdf');
  return folder_().createFile(blob).getUrl();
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
function colL_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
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
  const ex2 = ss.getSheetByName(BOOKINGS);
  if (ex2) {
    ['Guests', 'Register PDF'].forEach(k => { const hh = headers_(ex2); if (hh.indexOf(k) < 0) { const col = ex2.getLastColumn() + 1; ex2.getRange(HEADER_ROW, col).setValue(k); head_(ex2.getRange(HEADER_ROW, col)); ex2.setColumnWidth(col, k === 'Guests' ? 70 : 140); done.push('Added the ' + k + ' column to Bookings'); } });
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
  if (!ss.getSheetByName(ROOMS)) {
    const sh = ss.insertSheet(ROOMS);
    title_(sh, 'Rooms', 'Dummy rooms for now: replace them with the real hostel rooms. Block B is for men (Gender M) and Block C for women (Gender F). Set Status to Out of service to stop a room being allocated.');
    sh.getRange(HEADER_ROW, 1, 1, ROOM_COLS.length).setValues([ROOM_COLS]); head_(sh.getRange(HEADER_ROW, 1, 1, ROOM_COLS.length));
    const rooms = [];
    for (let i = 1; i <= 15; i++) rooms.push(['B' + ('0' + i).slice(-2), 'Block B', 'M', 2, 'Available', 'Dummy room']);
    for (let i = 1; i <= 15; i++) rooms.push(['C' + ('0' + i).slice(-2), 'Block C', 'F', 2, 'Available', 'Dummy room']);
    sh.getRange(FIRST_ROW, 1, rooms.length, ROOM_COLS.length).setValues(rooms);
    sh.getRange(FIRST_ROW, 3, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['F', 'M'], true).setAllowInvalid(true).build());
    sh.getRange(FIRST_ROW, 5, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Available', 'Out of service'], true).build());
    sh.getRange(FIRST_ROW, 1, 300, ROOM_COLS.length).setBackground(INPUT);
    [80, 100, 70, 60, 120, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW);
    done.push('Created Rooms with 30 dummy rooms (60 beds): Block B for men, Block C for women');
  }
  if (!ss.getSheetByName(GUESTS)) {
    const sh = ss.insertSheet(GUESTS);
    title_(sh, 'Guests', 'Hostel guests from the Hostel Accommodation Register form, with the room allocated. Support Services: change Room if needed, and fill Key out and Key returned (yellow columns).');
    sh.getRange(HEADER_ROW, 1, 1, GUEST_COLS.length).setValues([GUEST_COLS]); head_(sh.getRange(HEADER_ROW, 1, 1, GUEST_COLS.length));
    const c = x => GUEST_COLS.indexOf(x) + 1, R = 5000;
    sh.getRange(FIRST_ROW, c('Arrival'), R, 2).setNumberFormat('ddd d mmm yyyy');
    sh.getRange(FIRST_ROW, c('Persal number'), R, 2).setNumberFormat('@');
    sh.getRange(FIRST_ROW, c('Room'), R, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(ss.getSheetByName(ROOMS).getRange('A' + FIRST_ROW + ':A300'), true).setAllowInvalid(true).build());
    sh.getRange(FIRST_ROW, c('Key out'), R, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build()).setNumberFormat('d mmm yyyy');
    sh.getRange(FIRST_ROW, c('Room'), R, 3).setBackground(INPUT);
    [130, 50, 130, 120, 60, 100, 110, 180, 110, 110, 110, 70, 100, 100, 200, 110].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW); sh.setFrozenColumns(c('Name'));
    sh.hideColumns(c('Submission ID'));
    sh.getRange(HEADER_ROW, 1, 1, GUEST_COLS.length).createFilter();
    done.push('Created Guests');
  }
  if (!ss.getSheetByName(OCC)) {
    const sh = ss.insertSheet(OCC);
    title_(sh, 'Occupancy', 'Who is in each room on the night in B3. Change the date to see another night (a guest counts from arrival up to the night before departure).');
    sh.getRange('A3').setValue('Night of').setFontWeight('bold');
    sh.getRange('B3').setFormula('=TODAY()').setNumberFormat('ddd d mmm yyyy').setBackground(INPUT);
    const hd = ['Room', 'Block', 'Gender', 'Beds', 'Guests that night', 'Booking refs', 'Free beds'];
    sh.getRange(HEADER_ROW + 1, 1, 1, hd.length).setValues([hd]); head_(sh.getRange(HEADER_ROW + 1, 1, 1, hd.length));
    const g = x => "Guests!$" + colL_(GUEST_COLS.indexOf(x) + 1) + "$" + FIRST_ROW + ":$" + colL_(GUEST_COLS.indexOf(x) + 1);
    const f0 = HEADER_ROW + 2, n = 296;
    sh.getRange(f0, 1, n, 1).setFormulaR1C1('=IF(Rooms!R[-1]C1="","",Rooms!R[-1]C1)');
    sh.getRange(f0, 2, n, 1).setFormulaR1C1('=IF(RC1="","",Rooms!R[-1]C2)');
    sh.getRange(f0, 3, n, 1).setFormulaR1C1('=IF(RC1="","",Rooms!R[-1]C3)');
    sh.getRange(f0, 4, n, 1).setFormulaR1C1('=IF(RC1="","",Rooms!R[-1]C4)');
    sh.getRange(f0, 5, n, 1).setFormula('=IF(A' + f0 + '="","",IFERROR(TEXTJOIN(", ",TRUE,FILTER(' + g('Name') + '&" "&' + g('Surname') + ',' + g('Room') + '=A' + f0 + ',' + g('Arrival') + '<=$B$3,' + g('Departure') + '>$B$3)),""))');
    sh.getRange(f0, 6, n, 1).setFormula('=IF(A' + f0 + '="","",IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER(' + g('Booking ref') + ',' + g('Room') + '=A' + f0 + ',' + g('Arrival') + '<=$B$3,' + g('Departure') + '>$B$3))),""))');
    sh.getRange(f0, 7, n, 1).setFormula('=IF(A' + f0 + '="","",D' + f0 + '-COUNTIFS(' + g('Room') + ',A' + f0 + ',' + g('Arrival') + ',"<="&$B$3,' + g('Departure') + ',">"&$B$3))');
    sh.getRange('D3').setValue('Free beds that night').setFontWeight('bold');
    sh.getRange('F3').setFormula('=SUM(G' + f0 + ':G' + (f0 + n - 1) + ')').setFontWeight('bold');
    [80, 100, 70, 60, 320, 200, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(HEADER_ROW + 1);
    done.push('Created Occupancy');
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
      ['7.', 'Hostel accommodation register: the programme coordinator lists the guests on the Hostel Accommodation Register form using the -H reference. Guests land on Guests with a room allocated from Rooms: Block B for men, Block C for women (replace the dummy rooms with the real ones). Change any room on Guests, fill Key out and Key returned, and use Occupancy to see who is in each room on a night. A PDF of each register is linked on the booking\'s Accommodation row (Register PDF). CTLI Bookings > Allocate rooms for a booking fills rooms for guests added by hand.'],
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
