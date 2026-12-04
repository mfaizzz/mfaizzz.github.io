/**
 * RSVP receiver for https://mfaizzz.github.io/doa-selamat/
 * 1. Open https://script.new and replace everything in Code.gs with this file.
 * 2. Choose "setup" in the toolbar and press Run (allow access). It creates the
 *    Google Sheet "RSVP Majlis Doa Selamat" in your Drive and logs its link.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *    Copy the Web app URL (ends with /exec).
 */
const SHEET_TITLE = 'RSVP Majlis Doa Selamat';
const SHEET_NAME = 'RSVP';
const HEADERS = ['Masa', 'Nama', 'No. Telefon', 'Kehadiran', 'Bilangan', 'Ucapan'];

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet(); // when pasted into a Sheet's own Apps Script
  if (active) { props.setProperty('SHEET_ID', active.getId()); return active; }
  const ss = SpreadsheetApp.create(SHEET_TITLE);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function setup() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    const first = ss.getSheets()[0];
    sh = (first.getLastRow() === 0 && first.getName() !== 'Ringkasan') ? first.setName(SHEET_NAME) : ss.insertSheet(SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#d9f5ee');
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
  sum.getRange('A4:B4').setBackground('#ffd166');
  sum.autoResizeColumn(1);
  Logger.log('Google Sheet sedia: ' + ss.getUrl());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const kehadiran = d.kehadiran === 'Tidak Hadir' ? 'Tidak Hadir' : 'Hadir';
    const pax = kehadiran === 'Hadir' ? Math.min(Math.max(parseInt(d.pax, 10) || 1, 1), 10) : 0;
    const nama = clean_(d.nama, 80);
    const tel = clean_(d.telefon, 20);
    if (!nama || !tel) return json_({ ok: false, error: 'missing fields' });

    const ss = getSpreadsheet_();
    if (!ss.getSheetByName(SHEET_NAME)) setup();
    ss.getSheetByName(SHEET_NAME).appendRow([new Date(), nama, tel, kehadiran, pax, clean_(d.ucapan, 500)]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Health check used by the setup page: does not write anything.
function doGet() {
  return json_({ ok: true, service: 'rsvp' });
}

// Trim, cap length, and stop text being read as a formula.
function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
