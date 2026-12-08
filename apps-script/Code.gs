/**
 * Exit ticket backend: receives the form, writes one row per ticket.
 * Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * Run setup() once, then Deploy > New deployment > Web app.
 */

const RESPONSES = 'Responses';
const HEADERS = ['Timestamp', 'Ticket', 'Day', 'Name / Roll', 'Rating (1-5)', 'Understanding',
                 'Pace', 'What clicked', 'Still fuzzy', 'For tomorrow', 'Device', 'Ticket ID'];
const ALLOWED = {
  grasp: ['Crystal clear', 'Mostly', 'Partly', 'Lost'],
  pace: ['Too slow', 'Just right', 'Too fast']
};

/** The form sends its answers here. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);                       // two students at the same second still get different numbers
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (d.website) return reply({ ok: true, ticket: 0 });        // hidden field filled = a bot

    // the same ticket sent twice (slow network retry) is saved only once
    const cache = CacheService.getScriptCache();
    const id = clean(d.id, 64);
    if (id && cache.get(id)) return reply({ ok: true, ticket: Number(cache.get(id)) });

    const day = Number(d.day), rating = Number(d.rating);
    if (!(day >= 1 && day <= 31) || !(rating >= 1 && rating <= 5)) throw new Error('day or rating missing');
    if (ALLOWED.grasp.indexOf(d.grasp) < 0 || ALLOWED.pace.indexOf(d.pace) < 0) throw new Error('bad choice');

    const sheet = sheetFor(RESPONSES);
    const ticket = Math.max(sheet.getLastRow(), 1);              // row 2 = ticket 1
    sheet.appendRow([
      new Date(), ticket, day, clean(d.who, 60) || 'anonymous', rating, d.grasp, d.pace,
      clean(d.best, 400), clean(d.unclear, 400), clean(d.tomorrow, 400),
      d.device === 'phone' ? 'phone' : 'computer', id
    ]);
    if (id) cache.put(id, String(ticket), 21600);
    return reply({ ok: true, ticket: ticket });
  } catch (err) {
    return reply({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** Opening the URL in a browser just says it's alive. */
function doGet() {
  return ContentService.createTextOutput('Exit ticket backend is running.');
}

/** Run once from the editor: creates the Responses and Summary tabs. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const r = sheetFor(RESPONSES);
  r.setFrozenRows(1);
  r.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#1d1b18').setFontColor('#f2ede3');
  r.setColumnWidths(8, 3, 280);
  r.getRange('H:J').setWrap(true);
  r.getRange('A:A').setNumberFormat('dd-mmm-yyyy hh:mm');

  let s = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  s.clear();
  s.getRange('A1').setValue('Per day').setFontWeight('bold');
  s.getRange('A2').setFormula(
    '=IFERROR(QUERY(Responses!A:L,"select C, count(C), avg(E) where C is not null group by C order by C ' +
    'label C \'Day\', count(C) \'Tickets\', avg(E) \'Avg rating\'",1),"No tickets yet")');
  s.getRange('E1').setValue('Understanding').setFontWeight('bold');
  s.getRange('E2').setFormula('=IFERROR(QUERY(Responses!A:L,"select C, count(C) where C is not null group by C pivot F label C \'Day\'",1),"")');
  s.getRange('E14').setValue('Pace').setFontWeight('bold');
  s.getRange('E15').setFormula('=IFERROR(QUERY(Responses!A:L,"select C, count(C) where C is not null group by C pivot G label C \'Day\'",1),"")');
  s.getRange('A14').setValue('Still fuzzy (newest first)').setFontWeight('bold');
  s.getRange('A15').setFormula('=IFERROR(QUERY(Responses!A:L,"select C, I where I <> \'\' order by A desc label C \'Day\', I \'Topic\'",1),"")');
  s.setColumnWidth(2, 320);
  s.getRange('C:C').setNumberFormat('0.0');
  ss.setActiveSheet(r);
}

/* ---------- helpers ---------- */
function sheetFor(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

/** Trim, cut to length, and stop text like "=HYPERLINK(...)" from running as a formula. */
function clean(v, max) {
  let t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
