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
// Where the app runs. Results are only handed to this address.
const APP_URL = 'https://mujovice91.github.io/handover/';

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

function doGet(e) {
  if (!e || !e.parameter || !e.parameter.send) return ContentService.createTextOutput('Handover is running.');
  // Company-only web apps: the app opens this page in a tab, where the tablet is signed in.
  return HtmlService.createHtmlOutput(PAGE_.replace('APP_URL_HERE', JSON.stringify(APP_URL)))
    .setTitle('Handover').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  return ContentService.createTextOutput(JSON.stringify(receive(e.postData.contents))).setMimeType(ContentService.MimeType.JSON);
}

// Takes the records as JSON text. Called by doPost and by the page below.
function receive(json) {
  try {
    const body = JSON.parse(json);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || body.key !== key) return { ok: false, error: 'key' };
    if (body.action === 'test') return { ok: true, saved: [], versions: [] };
    if (!Array.isArray(body.records) || body.records.length > MAX_RECORDS) return { ok: false, error: 'data' };
    const rows = body.records.map(r => toRow_(r, body.tablet));

    // One tablet at a time, so two never write to the same row.
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return { ok: false, error: 'busy' };
    try {
      if (rows.length) save_(rows);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return { ok: true, saved: rows.map(row => row[COL_ID]), versions: rows.map(row => row[COL_CHANGED].getTime()) };
  } catch (err) {
    console.error(err);
    return { ok: false, error: 'data' };
  }
}

// The records arrive after the # in the address, which browsers do not send to any server.
const PAGE_ = `<!DOCTYPE html><html><head><base target="_top"><style>
body { font: 600 20px/1.45 system-ui, sans-serif; margin: 0; padding: 12vh 24px; text-align: center; color: #14161c; background: #dfe3e8; }
h1 { font-size: 34px; margin: 0 0 10px; }
a { display: inline-block; margin-top: 26px; padding: 18px 30px; border-radius: 12px; background: #14161c; color: #fff; text-decoration: none; }
</style></head><body><h1 id="t">Saving…</h1><p id="p">Please wait. Do not scan yet.</p><a id="a" hidden>Back to Handover</a>
<script>
const APP = APP_URL_HERE;
const show = (title, text) => { t.textContent = title; p.textContent = text; a.hidden = false; };
const t = document.getElementById('t'), p = document.getElementById('p'), a = document.getElementById('a');
a.href = APP;
google.script.url.getLocation(place => {
  let sent;
  try {
    const bytes = Uint8Array.from(atob(place.hash.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));
    sent = JSON.parse(new TextDecoder().decode(bytes));
  } catch (err) {
    return show('You are signed in', 'Go back to Handover and tap Send again.');
  }
  const done = answer => {
    const result = { handover: sent.nonce, ok: answer.ok, error: answer.error || '', saved: (answer.saved || []).map((id, i) => [id, answer.versions[i]]) };
    a.href = APP + '#google=' + encodeURIComponent(JSON.stringify(result));
    if (answer.ok) show('Saved', 'If this tab stays open, tap the button.');
    else show('Not saved', 'Nothing is lost. Go back to Handover to see why.');
    try { window.top.opener.postMessage(result, new URL(APP).origin); } catch (err) {}
  };
  google.script.run.withSuccessHandler(done).withFailureHandler(() => done({ ok: false, error: 'data' })).receive(JSON.stringify(sent.body));
});
</script></body></html>`;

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
