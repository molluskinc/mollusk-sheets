/*
 * Mollusk Geocoder for Excel: the async API client used by the custom
 * functions and the task pane. Host-free: fetch, the cache and sleep are
 * passed in, so Node tests run it with fakes.
 *
 * The add-in is served from https://geocoder.mollusk.io (the API's own
 * origin): these calls are same-origin and need no CORS.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */
var MolluskClient = (function (Core) {
  'use strict';

  // A wait longer than this is handed back to the caller instead of slept.
  var MAX_INLINE_WAIT_SECONDS = 5;

  /** A small in-memory cache with the same 6-hour life as the Sheets cache. */
  function MemoryCache(ttlSeconds, maxEntries, now) {
    this.ttl = (ttlSeconds || Core.CACHE_TTL_SECONDS) * 1000;
    this.max = maxEntries || 20000;
    this.now = now || function () { return Date.now(); };
    this.map = new Map();
  }
  MemoryCache.prototype.get = function (k) {
    var e = this.map.get(k);
    if (!e) return null;
    if (e.until < this.now()) { this.map.delete(k); return null; }
    return e.value;
  };
  MemoryCache.prototype.set = function (k, v) {
    if (this.map.size >= this.max) this.map.delete(this.map.keys().next().value);
    this.map.set(k, { value: v, until: this.now() + this.ttl });
  };

  function defaultSleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function headersToObject(h) {
    var out = {};
    if (h && typeof h.forEach === 'function') h.forEach(function (v, k) { out[k] = v; });
    else if (h) for (var k in h) if (Object.prototype.hasOwnProperty.call(h, k)) out[k] = h[k];
    return out;
  }

  /**
   * opts: { key, fetch, cache (get/set), sleep, base }
   */
  function Client(opts) {
    this.key = opts.key;
    this.fetch = opts.fetch;
    this.cache = opts.cache || new MemoryCache();
    this.sleep = opts.sleep || defaultSleep;
    this.base = opts.base || Core.API_BASE;
  }

  Client.prototype.post = function (path, body) {
    return this.fetch(this.base + path, {
      method: 'POST',
      headers: Core.requestHeaders(this.key),
      body: JSON.stringify(body),
      credentials: 'omit',
      redirect: 'error'
    }).then(function (resp) {
      return resp.text().then(function (text) {
        return { status: resp.status, text: text, headers: headersToObject(resp.headers) };
      });
    });
  };

  /** One bulk body, retrying once on a 5xx or a short wait. */
  Client.prototype.sendBulk = function (kind, body) {
    var self = this;
    var path = kind === 'reverse' ? '/v1/reverse/bulk' : '/v1/geocode/bulk';
    var sent = kind === 'reverse' ? body.points.length : body.addresses.length;
    var attempt = function (retried) {
      return self.post(path, body).then(function (r) {
        if (r.status === 200) {
          var json = JSON.parse(r.text);
          return {
            ok: true,
            results: Core.readBulkResults(json, sent),
            rate: Core.rateFromHeaders(r.headers),
            quotaRemaining: Core.quotaRemainingFromHeaders(r.headers),
            attribution: json.attribution || []
          };
        }
        var err = Core.classifyError(r.status, r.text, r.headers);
        var mayWait = err.retryAfter !== null && err.retryAfter <= MAX_INLINE_WAIT_SECONDS;
        if ((err.action === 'retry' || err.action === 'wait') && !retried && mayWait) {
          return self.sleep(err.retryAfter * 1000).then(function () { return attempt(true); });
        }
        return { ok: false, error: err };
      });
    };
    return attempt(false);
  };

  /**
   * As answerInputs_ in the Sheets add-on: cache first, bulk calls for the
   * rest, one more try for not_answered/internal items.
   * Resolves { ok, error, outcomes, rate, quotaRemaining, attribution, sentItems }.
   */
  Client.prototype.answerInputs = function (kind, inputs, maxItems) {
    var self = this;
    var plan = kind === 'reverse' ? Core.planReverseRequests(inputs, maxItems) : Core.planGeocodeRequests(inputs, maxItems);
    var outcomes = new Array(inputs.length);
    for (var s in plan.skipped) if (Object.prototype.hasOwnProperty.call(plan.skipped, s)) outcomes[s] = { text: Core.skippedText(plan.skipped[s]) };
    var materialOf = function (u) { return kind === 'reverse' ? u.key : Core.geocodeCacheMaterial(u.address); };
    var answers = {};
    var itemErrors = {};
    var todo = [];
    for (var i = 0; i < plan.unique.length; i++) {
      var hit = self.cache.get(materialOf(plan.unique[i]));
      if (hit) answers[i] = hit; else todo.push(i);
    }
    var state = { rate: null, quotaRemaining: null, attribution: [], sentItems: 0, error: null };
    var cap = Math.min(Core.MAX_BULK_ITEMS, maxItems || Core.MAX_BULK_ITEMS);

    var sendAll = function (indexes) {
      var retry = [];
      var start = 0;
      var next = function () {
        if (start >= indexes.length || state.error) return Promise.resolve(retry);
        var part = indexes.slice(start, start + cap);
        start += cap;
        var body = kind === 'reverse'
          ? { points: part.map(function (u) { return { id: String(u), lat: plan.unique[u].lat, lon: plan.unique[u].lon }; }) }
          : { addresses: part.map(function (u) { return { id: String(u), address: plan.unique[u].address }; }) };
        return self.sendBulk(kind, body).then(function (res) {
          if (!res.ok) { state.error = res.error; return retry; }
          state.sentItems += part.length;
          if (res.rate) state.rate = res.rate;
          if (res.quotaRemaining !== null) state.quotaRemaining = res.quotaRemaining;
          if (res.attribution.length) state.attribution = res.attribution;
          for (var k = 0; k < part.length; k++) {
            var out = res.results[k];
            if (out.answer) {
              var compact = Core.compactAnswer(out.answer);
              answers[part[k]] = compact;
              self.cache.set(materialOf(plan.unique[part[k]]), compact);
              delete itemErrors[part[k]];
            } else {
              itemErrors[part[k]] = out.error.code;
              if (out.retry) retry.push(part[k]);
            }
          }
          return next();
        });
      };
      return next();
    };

    return sendAll(todo).then(function (again) {
      if (!again.length || state.error) return null;
      var pause = Core.paceSeconds(state.sentItems, state.rate);
      var wait = pause <= MAX_INLINE_WAIT_SECONDS ? self.sleep(Math.ceil(pause * 1000)) : Promise.resolve();
      return wait.then(function () { return sendAll(again); });
    }).then(function () {
      for (var u = 0; u < plan.unique.length; u++) {
        var where = plan.positions[plan.unique[u].key];
        for (var p = 0; p < where.length; p++) {
          if (answers[u]) outcomes[where[p]] = { answer: answers[u] };
          else if (itemErrors[u]) outcomes[where[p]] = { text: itemErrors[u] };
          else outcomes[where[p]] = null;
        }
      }
      return {
        ok: !state.error, error: state.error, outcomes: outcomes, rate: state.rate,
        quotaRemaining: state.quotaRemaining, attribution: state.attribution, sentItems: state.sentItems
      };
    });
  };

  /** Rows for outcomes, one per input. */
  function outcomesToRows(outcomes, fields) {
    return outcomes.map(function (o) {
      if (o && o.answer) return Core.answerToRow(o.answer, fields);
      return Core.errorRow(o ? o.text : '', fields);
    });
  }

  /**
   * Gathers the calls of many cells made within a few milliseconds into bulk
   * calls: Excel calls a custom function once per cell. Each call resolves
   * with its own outcome.
   */
  function Batcher(getClient, kind, delayMs, schedule) {
    this.getClient = getClient;
    this.kind = kind;
    this.delay = delayMs === undefined ? 30 : delayMs;
    this.schedule = schedule || function (fn, ms) { setTimeout(fn, ms); };
    this.pending = [];
    this.timer = false;
  }
  Batcher.prototype.add = function (input) {
    var self = this;
    return new Promise(function (resolve, reject) {
      self.pending.push({ input: input, resolve: resolve, reject: reject });
      if (!self.timer) {
        self.timer = true;
        self.schedule(function () { self.flush(); }, self.delay);
      }
    });
  };
  Batcher.prototype.flush = function () {
    var self = this;
    var batch = self.pending.splice(0, Core.MAX_BULK_ITEMS);
    self.timer = false;
    if (self.pending.length) { self.timer = true; self.schedule(function () { self.flush(); }, 0); }
    if (!batch.length) return Promise.resolve();
    return Promise.resolve().then(function () { return self.getClient(); }).then(function (client) {
      return client.answerInputs(self.kind, batch.map(function (b) { return b.input; }), Core.MAX_BULK_ITEMS);
    }).then(function (res) {
      for (var i = 0; i < batch.length; i++) {
        var o = res.outcomes[i];
        if (o) batch[i].resolve(o);
        else batch[i].reject(new Error(res.error ? res.error.message : 'Not answered.'));
      }
    }, function (e) {
      for (var i = 0; i < batch.length; i++) batch[i].reject(e);
    });
  };

  /**
   * Describes a column job from the selection (pure): one column of addresses
   * or two of latitude, longitude. Results go to the right.
   * sel: { rowIndex, columnIndex, rowCount, columnCount, usedLastRow } (0-based)
   */
  function planJob(sel, hasHeader) {
    if (sel.columnCount !== 1 && sel.columnCount !== 2) {
      throw new Error('Select one column of addresses, or two columns: latitude then longitude.');
    }
    var mode = sel.columnCount === 1 ? 'geocode' : 'reverse';
    var first = sel.rowIndex;
    var count = sel.rowCount;
    if (typeof sel.usedLastRow === 'number' && first + count - 1 > sel.usedLastRow) count = Math.max(0, sel.usedLastRow - first + 1);
    var headerRow = null;
    if (hasHeader && count > 0) { headerRow = first; first += 1; count -= 1; }
    if (count <= 0) throw new Error('The selection has no rows to geocode.');
    var fields = mode === 'geocode' ? Core.BULK_GEOCODE_FIELDS : Core.BULK_REVERSE_FIELDS;
    return {
      mode: mode, inputCol: sel.columnIndex, inputCols: sel.columnCount, firstRow: first, rowCount: count,
      headerRow: headerRow, outCol: sel.columnIndex + sel.columnCount, fields: fields,
      labels: fields.map(function (f) { return Core.FIELD_LABELS[f]; }),
      chunkSize: Core.chunkSizeForRate(null)
    };
  }

  /**
   * Answers rows [offset, offset + size) of a job. readRows(first, n) resolves
   * the input values (2-D); writeRows(first, rows) writes the output. Resolves
   * the same shape as the Sheets add-on's processChunk:
   *   status 'ok' (call again at nextOffset after waitSeconds), 'wait' (nothing
   *   written; same offset after waitSeconds) or 'error' (stop).
   */
  function processChunk(client, job, offset, size, readRows, writeRows) {
    var n = Math.max(0, Math.min(size, job.rowCount - offset));
    if (n === 0) return Promise.resolve({ status: 'ok', nextOffset: offset, done: true, written: 0 });
    return readRows(job.firstRow + offset, n).then(function (values) {
      var inputs = job.mode === 'geocode'
        ? values.map(function (r) { return r[0]; })
        : values.map(function (r) { return [r[0], r[1]]; });
      return client.answerInputs(job.mode, inputs, size);
    }).then(function (res) {
      if (!res.ok && res.error.action === 'wait') {
        return { status: 'wait', nextOffset: offset, waitSeconds: res.error.retryAfter, message: res.error.message };
      }
      if (!res.ok && res.sentItems === 0) return { status: 'error', message: res.error.message, code: res.error.code };
      var located = 0;
      var rows = res.outcomes.map(function (o) {
        if (o && o.answer && Core.isLocated(o.answer)) located++;
        return o && o.answer ? Core.answerToRow(o.answer, job.fields) : Core.errorRow(o ? o.text : '', job.fields);
      });
      return writeRows(job.firstRow + offset, rows).then(function () {
        var out = {
          status: res.ok ? 'ok' : 'error', nextOffset: offset + n, done: offset + n >= job.rowCount, written: n,
          located: located, sent: res.sentItems, rate: res.rate, quotaRemaining: res.quotaRemaining,
          attribution: res.attribution, chunkSize: Core.chunkSizeForRate(res.rate),
          waitSeconds: res.sentItems ? Core.paceSeconds(res.sentItems, res.rate) : 0
        };
        if (!res.ok) { out.message = res.error.message; out.code = res.error.code; }
        return out;
      });
    });
  }

  return {
    processChunk: processChunk,
    MemoryCache: MemoryCache,
    Client: Client,
    Batcher: Batcher,
    outcomesToRows: outcomesToRows,
    planJob: planJob,
    MAX_INLINE_WAIT_SECONDS: MAX_INLINE_WAIT_SECONDS
  };
})(typeof MolluskCore !== 'undefined' ? MolluskCore : require('./core.js'));

if (typeof module !== 'undefined' && module.exports) {
  module.exports = MolluskClient;
}
