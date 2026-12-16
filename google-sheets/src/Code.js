/*
 * Mollusk Geocoder for Google Sheets: the menu, the sidebar and the server
 * side of column geocoding. Functions without a trailing "_" are called by
 * the sidebar through google.script.run.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */

function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Geocode a column', 'showSidebar')
    .addItem('Settings (API key)', 'showSettings')
    .addToUi();
}

function onInstall(e) {
  onOpen(e);
}

function showSidebar() {
  var t = HtmlService.createTemplateFromFile('Sidebar');
  t.view = 'geocode';
  SpreadsheetApp.getUi().showSidebar(t.evaluate().setTitle('Mollusk Geocoder'));
}

function showSettings() {
  var t = HtmlService.createTemplateFromFile('Sidebar');
  t.view = 'settings';
  SpreadsheetApp.getUi().showSidebar(t.evaluate().setTitle('Mollusk Geocoder'));
}

/** What the sidebar shows about the key. Never returns the key itself. */
function getKeyStatus() {
  var key = getApiKey_();
  return { set: !!key, masked: MolluskCore.maskKey(key), problem: key ? MolluskCore.validateKey(key) : null };
}

function saveApiKey(key) {
  var problem = MolluskCore.validateKey(key);
  if (problem) throw new Error(problem);
  setApiKey_(key);
  return getKeyStatus();
}

function clearApiKey() {
  deleteApiKey_();
  return getKeyStatus();
}

/**
 * Reads the selection and describes the job: one column of addresses
 * (geocode) or two columns, latitude then longitude (reverse). Results go in
 * the columns right of the selection. Nothing is written yet.
 */
function prepareJob(options) {
  var opts = options || {};
  var problem = MolluskCore.validateKey(getApiKey_());
  if (problem) throw new Error(problem);
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) throw new Error('Select the column of addresses first.');
  var cols = range.getNumColumns();
  if (cols !== 1 && cols !== 2) {
    throw new Error('Select one column of addresses, or two columns: latitude then longitude.');
  }
  var mode = cols === 1 ? 'geocode' : 'reverse';
  var firstRow = range.getRow();
  var rowCount = range.getNumRows();
  // A whole-column selection runs to the last row with data.
  var lastDataRow = sheet.getLastRow();
  if (firstRow + rowCount - 1 > lastDataRow) rowCount = Math.max(0, lastDataRow - firstRow + 1);
  var headerRow = null;
  if (opts.hasHeader && rowCount > 0) {
    headerRow = firstRow;
    firstRow += 1;
    rowCount -= 1;
  }
  if (rowCount <= 0) throw new Error('The selection has no rows to geocode.');
  var fields = mode === 'geocode' ? MolluskCore.BULK_GEOCODE_FIELDS : MolluskCore.BULK_REVERSE_FIELDS;
  var outCol = range.getColumn() + cols;
  var outTop = headerRow || firstRow;
  var outRows = rowCount + (headerRow ? 1 : 0);
  var existing = sheet.getRange(outTop, outCol, outRows, fields.length).getValues();
  var overwrite = existing.some(function (row) { return row.some(function (v) { return v !== '' && v !== null; }); });
  return {
    sheetId: sheet.getSheetId(),
    sheetName: sheet.getName(),
    mode: mode,
    inputCol: range.getColumn(),
    inputCols: cols,
    firstRow: firstRow,
    rowCount: rowCount,
    headerRow: headerRow,
    outCol: outCol,
    fields: fields,
    labels: fields.map(function (f) { return MolluskCore.FIELD_LABELS[f]; }),
    overwrite: overwrite,
    chunkSize: MolluskCore.chunkSizeForRate(null),
    a1: sheet.getRange(firstRow, range.getColumn(), rowCount, cols).getA1Notation()
  };
}

function sheetOf_(job) {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for (var i = 0; i < sheets.length; i++) if (sheets[i].getSheetId() === job.sheetId) return sheets[i];
  throw new Error('The sheet "' + job.sheetName + '" is gone.');
}

/** Writes the header labels of the output columns, when the selection has a header row. */
function startJob(job) {
  if (job.headerRow) {
    sheetOf_(job).getRange(job.headerRow, job.outCol, 1, job.labels.length).setValues([job.labels]);
  }
  return true;
}

/**
 * Answers rows [offset, offset + size) of the job and writes their results.
 * Returns what the sidebar needs to go on:
 *   status 'ok'    - written; call again at nextOffset after waitSeconds
 *   status 'wait'  - nothing written; call again at the same offset after waitSeconds
 *   status 'error' - stop; message says why
 */
function processChunk(job, offset, size) {
  var key = getApiKey_();
  var problem = MolluskCore.validateKey(key);
  if (problem) return { status: 'error', message: problem };
  var n = Math.max(0, Math.min(size, job.rowCount - offset));
  if (n === 0) return { status: 'ok', nextOffset: offset, done: true, written: 0 };
  var sheet = sheetOf_(job);
  var values = sheet.getRange(job.firstRow + offset, job.inputCol, n, job.inputCols).getValues();
  var inputs = job.mode === 'geocode'
    ? values.map(function (r) { return r[0]; })
    : values.map(function (r) { return [r[0], r[1]]; });
  var res = answerInputs_(job.mode, inputs, key, size);
  if (!res.ok && res.error.action === 'wait') {
    return { status: 'wait', nextOffset: offset, waitSeconds: res.error.retryAfter, message: res.error.message };
  }
  if (!res.ok && res.sentItems === 0) {
    return { status: 'error', message: res.error.message, code: res.error.code };
  }
  // Write what was answered; rows after a failed call stay empty.
  var rows = [];
  var located = 0;
  for (var i = 0; i < res.outcomes.length; i++) {
    var o = res.outcomes[i];
    if (o && o.answer && MolluskCore.isLocated(o.answer)) located++;
    rows.push(o && o.answer ? MolluskCore.answerToRow(o.answer, job.fields) : MolluskCore.errorRow(o ? o.text : '', job.fields));
  }
  sheet.getRange(job.firstRow + offset, job.outCol, n, job.fields.length).setValues(rows);
  SpreadsheetApp.flush();
  var out = {
    status: res.ok ? 'ok' : 'error',
    nextOffset: offset + n,
    done: offset + n >= job.rowCount,
    written: n,
    located: located,
    sent: res.sentItems,
    rate: res.rate,
    quotaRemaining: res.quotaRemaining,
    attribution: res.attribution,
    chunkSize: MolluskCore.chunkSizeForRate(res.rate),
    waitSeconds: res.sentItems ? MolluskCore.paceSeconds(res.sentItems, res.rate) : 0
  };
  if (!res.ok) out.message = res.error.message;
  return out;
}
