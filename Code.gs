// ShlokaScript sync. Paste into Extensions > Apps Script of your Google Sheet.
const SHEETS = {
  shlokas: { name: "Shlokas", cols: ["id", "title", "deity", "category", "text", "meaning"] },
  words:   { name: "Words",   cols: ["id", "word", "meaning"] }
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ops = JSON.parse(e.postData.contents).ops || [];
    ops.forEach(applyOp);
    return reply({ ok: true, shlokas: readAll("shlokas"), words: readAll("words") });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Returns the tab, creating it and any missing headings
function getSheet(kind) {
  const conf = SHEETS[kind];
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(conf.name);
  if (!sheet) sheet = book.insertSheet(conf.name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(conf.cols);
    return sheet;
  }
  const first = sheet.getDataRange().getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const known = conf.cols.some(function (c) { return first.indexOf(c) >= 0; });
  let next = first.length;
  if (!known) {               // no heading row yet: make one above your rows
    sheet.insertRowBefore(1);
    next = 0;
  }
  conf.cols.forEach(function (c) {
    if (!known || first.indexOf(c) < 0) sheet.getRange(1, ++next).setValue(c);
  });
  return sheet;
}

function headings(values) {
  return values[0].map(function (h) { return String(h).trim().toLowerCase(); });
}

// Stops text such as "=..." being run as a formula
function safe(v) {
  const s = String(v === undefined || v === null ? "" : v);
  return /^[=+\-@']/.test(s) ? "'" + s : s;
}

function applyOp(op) {
  const sheet = getSheet(op.kind);
  const values = sheet.getDataRange().getValues();
  const head = headings(values);
  const idCol = head.indexOf("id");
  let row = -1;
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idCol]) === op.item.id) { row = r; break; }
  }
  if (op.action === "delete") {
    if (row > 0) sheet.deleteRow(row + 1);
    return;
  }
  const line = head.map(function (h, c) {
    if (SHEETS[op.kind].cols.indexOf(h) >= 0) return safe(op.item[h]);
    return row > 0 ? values[row][c] : "";   // keep your own extra columns
  });
  const target = row > 0 ? row + 1 : sheet.getLastRow() + 1;
  // plain text, so that entries such as "1-2" are not turned into dates
  sheet.getRange(target, 1, 1, line.length).setNumberFormat("@").setValues([line]);
}

// Reads every row. Rows you type by hand get an id automatically.
function readAll(kind) {
  const sheet = getSheet(kind);
  const values = sheet.getDataRange().getValues();
  const head = headings(values);
  const seen = {};
  const cols = SHEETS[kind].cols;
  const nameKey = cols[1];
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const item = {};
    cols.forEach(function (k) {
      const c = head.indexOf(k);
      item[k] = c >= 0 ? String(values[r][c]) : "";
    });
    if (!item[nameKey].trim()) continue;
    if (!item.id || seen[item.id]) {   // new row, or a copied one
      item.id = Utilities.getUuid();
      sheet.getRange(r + 1, head.indexOf("id") + 1).setValue(item.id);
    }
    seen[item.id] = true;
    out.push(item);
  }
  return out;
}
