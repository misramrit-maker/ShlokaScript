// ShlokaScript sync. Paste into Extensions > Apps Script of your Google Sheet.
const SHEETS = {
  shlokas: { name: "Shlokas", cols: ["id", "title", "deity", "category", "text", "meaning", "when to chant"] },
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

// The app's short name for a heading
function key(h) {
  return h === "when to chant" ? "when" : h;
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
  const target = row > 0 ? row + 1 : sheet.getLastRow() + 1;
  // Only the app's columns are written, so your own columns and formulas stay as they are.
  // Plain text, so that entries such as "1-2" are not turned into dates.
  head.forEach(function (h, c) {
    if (SHEETS[op.kind].cols.indexOf(h) >= 0) {
      sheet.getRange(target, c + 1).setNumberFormat("@").setValue(safe(op.item[key(h)]));
    }
  });
}

// Reads every row. Rows you type by hand get an id automatically.
function readAll(kind) {
  const sheet = getSheet(kind);
  // display values, so dates and numbers look the same as in the sheet
  const values = sheet.getDataRange().getDisplayValues();
  const head = headings(values);
  const seen = {};
  const cols = SHEETS[kind].cols;
  const nameKey = cols[1];
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const item = {};
    cols.forEach(function (k) {
      const c = head.indexOf(k);
      item[key(k)] = c >= 0 ? String(values[r][c] || "") : "";
    });
    item.extra = [];                    // columns you added yourself
    head.forEach(function (h, c) {
      const v = String(values[r][c] || "");
      if (h && cols.indexOf(h) < 0 && v.trim()) item.extra.push([String(values[0][c]), v]);
    });
    const filled = cols.slice(1).map(function (k) { return item[key(k)].trim(); }).filter(String);
    if (!filled.length && !item.extra.length) continue;   // empty row
    if (!item[nameKey].trim()) {        // no name typed: use the first line of what is there
      item[nameKey] = (item.text || item.meaning || filled[0] || item.extra[0][1]).trim().split("\n")[0].slice(0, 80);
    }
    if (!item.id || seen[item.id]) {   // new row, or a copied one
      item.id = Utilities.getUuid();
      sheet.getRange(r + 1, head.indexOf("id") + 1).setValue(item.id);
    }
    seen[item.id] = true;
    out.push(item);
  }
  return out;
}
