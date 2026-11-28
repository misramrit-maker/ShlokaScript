// ShlokaScript sync: keeps the "Shlokas" tab of this Google Sheet up to date.
const SHEET_NAME = 'Shlokas';
const HEADERS = ['Name of shloka', 'Dedicated god', 'Time of chant', 'Level learned in', 'Shloka', 'Meaning', 'ID'];
const KEYS = ['title', 'deity', 'when', 'level', 'text', 'meaning', 'id'];

// The app connects here, then sends every added, edited or removed shloka.
function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const change = JSON.parse(e.postData.contents);
    if (!change.id) throw new Error('The shloka ID is missing.');
    if (['setup', 'save', 'remove'].indexOf(change.type) < 0) throw new Error('Unknown change.');
    if (change.type === 'save' && !change.shloka) throw new Error('The shloka details are missing.');

    // One change at a time, so two saves never write over each other.
    lock.waitLock(20000);
    locked = true;
    const sheet = getSheet_();
    if (change.type === 'save') save_(sheet, change.id, change.shloka);
    else if (change.type === 'remove') remove_(sheet, change.id);
    SpreadsheetApp.flush();
    return reply_({ ok: true, id: change.id });
  } catch (error) {
    return reply_({ ok: false, error: String(error.message || error) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

// Open the web app URL in a browser to add the headings and check that the script is running.
function doGet() {
  setupSheet();
  return reply_({ ok: true, message: 'ShlokaScript sync is running.' });
}

// Creates the "Shlokas" tab and its headings. You can also run this from the script editor.
function setupSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    getSheet_();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function reply_(result) {
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName(SHEET_NAME) || book.insertSheet(SHEET_NAME);
  ensureHeadings_(sheet);
  return sheet;
}

// Adds the headings if they are missing, and repairs them if one has been changed.
function ensureHeadings_(sheet) {
  const range = sheet.getRange(1, 1, 1, HEADERS.length);
  const current = range.getValues()[0].map(String);
  if (current.join('|') === HEADERS.join('|')) return;

  const blank = current.join('') === '';
  const oldHeadings = current[0] === HEADERS[0] || current[HEADERS.length - 1] === 'ID';
  // If the first row holds something else, move it down so nothing is overwritten.
  if (!blank && !oldHeadings) sheet.insertRowBefore(1);

  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#cfe6ff');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, HEADERS.length, 180);
}

function findRow_(sheet, id) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return 0;
  const ids = sheet.getRange(2, KEYS.indexOf('id') + 1, count, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

// Updates the row with this ID, or adds a new row. Sending the same change twice is harmless.
function save_(sheet, id, shloka) {
  // The leading apostrophe stores each value as plain text, never as a formula, number or date.
  const values = KEYS.map(function (key) {
    const value = key === 'id' ? id : shloka[key];
    return value ? "'" + value : '';
  });
  const row = findRow_(sheet, id);
  if (row) sheet.getRange(row, 1, 1, KEYS.length).setValues([values]);
  else sheet.appendRow(values);
}

function remove_(sheet, id) {
  const row = findRow_(sheet, id);
  if (!row) return;
  // Google Sheets won't delete the only row below a frozen heading, so add a spare first.
  if (sheet.getMaxRows() === 2) sheet.insertRowAfter(2);
  sheet.deleteRow(row);
}
