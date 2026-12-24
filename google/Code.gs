/**
 * Handover: receives records from the tablets and writes them to this Google Sheet.
 * Setup steps are in the README of the handover repository.
 *
 * It can only add records and update records it is sent. It never returns what is in the sheet.
 *
 * @OnlyCurrentDoc
 */
const SHEET_NAME = 'Handovers';
const HEADERS = ['Completed at', 'Handover no.', 'Parcel', 'Order', 'Given by', 'Received by', 'Status', 'Tablet', 'Last change', 'ID'];
const FORMATS = ['yyyy-mm-dd hh:mm:ss', '@', '@', '@', '@', '@', '@', '@', 'yyyy-mm-dd hh:mm:ss.000', '@'];
const COL_CHANGED = 8; // position of "Last change" in a row, counted from 0
const COL_ID = 9;
const MAX_RECORDS = 100;

// Adds the "Handover" menu to the sheet.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Handover')
    .addItem('Show key for tablets', 'showKey')
    .addItem('Replace key (disconnects all tablets)', 'replaceKey')
    .addToUi();
}

function showKey() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('KEY')) props.setProperty('KEY', newKey_());
  getSheet_();
  const ui = SpreadsheetApp.getUi();
  ui.alert('Key for tablets', props.getProperty('KEY'), ui.ButtonSet.OK);
}

function replaceKey() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert('Replace the key?', 'Every tablet stops sending until you enter the new key on it.', ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('KEY', newKey_());
  showKey();
}

function newKey_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
}

function doGet() {
  return ContentService.createTextOutput('Handover is running.');
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || body.key !== key) return reply_({ ok: false, error: 'key' });
    if (body.action === 'test') return reply_({ ok: true, saved: [] });
    if (!Array.isArray(body.records) || body.records.length > MAX_RECORDS) return reply_({ ok: false, error: 'data' });
    const rows = body.records.map(r => toRow_(r, body.tablet));

    // One tablet at a time, so two never write to the same row.
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return reply_({ ok: false, error: 'busy' });
    try {
      save_(rows);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return reply_({ ok: true, saved: rows.map(row => row[COL_ID]) });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: 'data' });
  }
}

function toRow_(r, tablet) {
  const completed = new Date(r.completedAt), changed = new Date(r.changedAt);
  if (!/^[\w-]{8,64}$/.test(r.uid) || isNaN(completed) || isNaN(changed)) throw new Error('Bad record');
  return [completed, text_(r.batchId), text_(r.waybill), text_(r.order), text_(r.giver), text_(r.receiver),
    r.voided ? 'Voided' : 'Handed over', text_(tablet), changed, r.uid];
}

// Plain text only: a leading ' stops the sheet from running scanned text as a formula.
function text_(value) {
  const text = String(value === undefined || value === null ? '' : value).slice(0, 100);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function save_(rows) {
  const sheet = getSheet_();
  const count = sheet.getLastRow() - 1;
  const known = new Map();
  if (count > 0) {
    sheet.getRange(2, COL_CHANGED + 1, count, 2).getValues().forEach((v, i) => known.set(String(v[1]), { row: i + 2, changed: new Date(v[0]).getTime() }));
  }
  const added = new Map();
  rows.forEach(row => {
    const old = known.get(row[COL_ID]);
    if (!old) added.set(row[COL_ID], row);
    // A record sent twice changes nothing; a newer change, such as a void, updates its row.
    else if (!(old.changed >= row[COL_CHANGED].getTime())) write_(sheet, old.row, [row]);
  });
  if (added.size) {
    const start = sheet.getLastRow() + 1;
    const missing = start + added.size - 1 - sheet.getMaxRows();
    if (missing > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missing + 200);
    write_(sheet, start, [...added.values()]);
  }
}

function write_(sheet, start, rows) {
  const range = sheet.getRange(start, 1, rows.length, HEADERS.length);
  range.setNumberFormats(rows.map(() => FORMATS));
  range.setValues(rows);
}

function getSheet_() {
  const file = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = file.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = file.insertSheet(SHEET_NAME, 0);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
