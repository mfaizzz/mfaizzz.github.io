/**
 * RSVP receiver for https://mfaizzz.github.io/doa-selamat/
 * Paste into the Google Sheet: Extensions > Apps Script, replacing everything in Code.gs.
 * Run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 */
const SHEET_NAME = 'RSVP';
const HEADERS = ['Masa', 'Nama', 'No. Telefon', 'Kehadiran', 'Bilangan', 'Ucapan'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f3ead3');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange('C:C').setNumberFormat('@');
  }
  const sum = ss.getSheetByName('Ringkasan') || ss.insertSheet('Ringkasan');
  sum.getRange('A1:B4').setValues([
    ['Jumlah respons', `=COUNTA(${SHEET_NAME}!B2:B)`],
    ['Hadir (respons)', `=COUNTIF(${SHEET_NAME}!D2:D,"Hadir")`],
    ['Tidak hadir (respons)', `=COUNTIF(${SHEET_NAME}!D2:D,"Tidak Hadir")`],
    ['JUMLAH TETAMU (orang)', `=SUMIF(${SHEET_NAME}!D2:D,"Hadir",${SHEET_NAME}!E2:E)`]
  ]);
  sum.getRange('A1:A4').setFontWeight('bold');
  sum.getRange('A4:B4').setBackground('#e9d29a');
  sum.autoResizeColumn(1);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const kehadiran = d.kehadiran === 'Tidak Hadir' ? 'Tidak Hadir' : 'Hadir';
    const pax = kehadiran === 'Hadir' ? Math.min(Math.max(parseInt(d.pax, 10) || 1, 1), 10) : 0;
    const nama = clean(d.nama, 80);
    const tel = clean(d.telefon, 20);
    if (!nama || !tel) return json({ ok: false, error: 'missing fields' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || (setup(), ss.getSheetByName(SHEET_NAME));
    sh.appendRow([new Date(), nama, tel, kehadiran, pax, clean(d.ucapan, 500)]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, service: 'rsvp' });
}

// Trim, cap length, and stop text being read as a formula.
function clean(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
