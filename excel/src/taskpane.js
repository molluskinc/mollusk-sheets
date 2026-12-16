/*
 * Mollusk Geocoder for Excel: the task pane (key settings and column geocoding).
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */
/* global Office, Excel, MolluskCore, MolluskClient, MolluskExcel */
(function () {
  'use strict';
  var job = null;
  var running = false;
  var stopRequested = false;
  var totals = { written: 0, located: 0, sent: 0 };

  function $(id) { return document.getElementById(id); }
  function show(id, on) { $(id).classList.toggle('hidden', !on); }
  function setStatus(text, isError) {
    $('status').textContent = text;
    $('status').className = isError ? 'error' : 'muted';
  }
  function renderKey(key) {
    var problem = key ? MolluskCore.validateKey(key) : null;
    $('keyStatus').textContent = key ? 'Key saved: ' + MolluskCore.maskKey(key) + (problem ? ' ' + problem : '') : 'No key saved yet.';
  }
  function refreshKey() { return MolluskExcel.getKey().then(function (k) { renderKey(k); return k; }); }

  function readSelection(hasHeader) {
    return Excel.run(function (ctx) {
      var sel = ctx.workbook.getSelectedRange();
      sel.load('rowIndex,columnIndex,rowCount,columnCount');
      var ws = sel.worksheet;
      ws.load('id,name');
      var used = ws.getUsedRangeOrNullObject(true);
      used.load('rowIndex,rowCount');
      return ctx.sync().then(function () {
        var plan = MolluskClient.planJob({
          rowIndex: sel.rowIndex, columnIndex: sel.columnIndex, rowCount: sel.rowCount, columnCount: sel.columnCount,
          usedLastRow: used.isNullObject ? -1 : used.rowIndex + used.rowCount - 1
        }, hasHeader);
        plan.sheetId = ws.id;
        plan.sheetName = ws.name;
        var top = plan.headerRow === null ? plan.firstRow : plan.headerRow;
        var out = ws.getRangeByIndexes(top, plan.outCol, plan.rowCount + (plan.headerRow === null ? 0 : 1), plan.fields.length);
        out.load('values');
        var input = ws.getRangeByIndexes(plan.firstRow, plan.inputCol, plan.rowCount, plan.inputCols);
        input.load('address');
        return ctx.sync().then(function () {
          plan.overwrite = out.values.some(function (r) { return r.some(function (v) { return v !== '' && v !== null; }); });
          plan.address = input.address;
          return plan;
        });
      });
    });
  }

  function readRows(first, n) {
    return Excel.run(function (ctx) {
      var r = ctx.workbook.worksheets.getItem(job.sheetId).getRangeByIndexes(first, job.inputCol, n, job.inputCols);
      r.load('values');
      return ctx.sync().then(function () { return r.values; });
    });
  }

  function writeRows(first, rows) {
    return Excel.run(function (ctx) {
      ctx.workbook.worksheets.getItem(job.sheetId).getRangeByIndexes(first, job.outCol, rows.length, job.fields.length).values = rows;
      return ctx.sync();
    });
  }

  function writeHeader() {
    if (job.headerRow === null) return Promise.resolve();
    return Excel.run(function (ctx) {
      ctx.workbook.worksheets.getItem(job.sheetId).getRangeByIndexes(job.headerRow, job.outCol, 1, job.labels.length).values = [job.labels];
      return ctx.sync();
    });
  }

  function later(seconds) { return new Promise(function (r) { setTimeout(r, Math.ceil((seconds || 0) * 1000)); }); }
  function summary() {
    return totals.written.toLocaleString() + ' rows written, ' + totals.located.toLocaleString() + ' with a point; ' +
      totals.sent.toLocaleString() + ' sent to the API.';
  }
  function quota(r) {
    return typeof r.quotaRemaining === 'number' ? ' Records left this month: ' + r.quotaRemaining.toLocaleString() + '.' : '';
  }
  function finish(err, text) {
    running = false;
    $('start').disabled = false; $('prepare').disabled = false; $('stop').disabled = true;
    if (err) setStatus((err.message || String(err)) + ' ' + summary(), true);
    else setStatus(text);
  }

  function run(client, offset, size) {
    if (stopRequested) return finish(null, 'Stopped. ' + summary());
    setStatus('Working on rows ' + (offset + 1).toLocaleString() + '…');
    return MolluskClient.processChunk(client, job, offset, size, readRows, writeRows).then(function (r) {
      if (r.status === 'wait') {
        setStatus(r.message + ' Waiting ' + r.waitSeconds + ' s…');
        return later(r.waitSeconds).then(function () { return run(client, offset, size); });
      }
      totals.written += r.written || 0;
      totals.located += r.located || 0;
      totals.sent += r.sent || 0;
      if (r.attribution && r.attribution.length) $('attributionText').textContent = 'Data: ' + r.attribution.join(' · ');
      $('progress').style.width = Math.round(100 * r.nextOffset / job.rowCount) + '%';
      if (r.status === 'error') return finish(new Error(r.message));
      if (r.done) return finish(null, 'Done. ' + summary() + quota(r));
      setStatus(summary() + quota(r));
      return later(r.waitSeconds).then(function () { return run(client, r.nextOffset, r.chunkSize); });
    });
  }

  Office.onReady(function () {
    refreshKey();

    $('saveKey').onclick = function () {
      $('keyMsg').textContent = '';
      MolluskExcel.setKey($('keyInput').value).then(function () {
        $('keyInput').value = '';
        $('keyMsg').textContent = 'Saved.';
        $('keyMsg').className = 'muted';
        return refreshKey();
      }, function (e) { $('keyMsg').textContent = e.message; $('keyMsg').className = 'error'; });
    };
    $('clearKey').onclick = function () { MolluskExcel.clearKey().then(refreshKey); };

    $('prepare').onclick = function () {
      setStatus('');
      readSelection($('hasHeader').checked).then(function (j) {
        job = j;
        var what = j.mode === 'geocode' ? 'addresses' : 'coordinates';
        $('planText').textContent = j.rowCount.toLocaleString() + ' rows of ' + what + ' in ' + j.address + '. Results: ' + j.labels.join(', ') + '.';
        show('overwriteText', j.overwrite);
        show('plan', true);
        $('progress').style.width = '0';
      }, function (e) { setStatus(e.message, true); show('plan', false); });
    };

    $('stop').onclick = function () { stopRequested = true; $('stop').disabled = true; };

    $('start').onclick = function () {
      if (!job || running) return;
      running = true;
      stopRequested = false;
      totals = { written: 0, located: 0, sent: 0 };
      $('start').disabled = true; $('prepare').disabled = true; $('stop').disabled = false;
      MolluskExcel.newClient()
        .then(function (client) { return writeHeader().then(function () { return run(client, 0, job.chunkSize); }); })
        .catch(finish);
    };
  });
})();
