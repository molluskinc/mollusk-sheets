/*
 * Mollusk Geocoder for Google Sheets: the API key, the cache and the HTTP calls.
 * Names ending in "_" are private to the script: Sheets does not list them as
 * custom functions and google.script.run cannot call them.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */

var KEY_PROPERTY_ = 'MOLLUSK_API_KEY';
// A wait longer than this inside one server call is handed back to the sidebar
// (or, in a custom function, reported) instead of sleeping: custom functions
// have 30 seconds in all.
var MAX_INLINE_WAIT_SECONDS_ = 5;

/** The user's API key from UserProperties (each user of a sheet has their own), or ''. */
function getApiKey_() {
  return PropertiesService.getUserProperties().getProperty(KEY_PROPERTY_) || '';
}

function setApiKey_(key) {
  PropertiesService.getUserProperties().setProperty(KEY_PROPERTY_, key.trim());
}

function deleteApiKey_() {
  PropertiesService.getUserProperties().deleteProperty(KEY_PROPERTY_);
}

/** The per-user cache; the document cache where a user cache is not given. */
function cache_() {
  return CacheService.getUserCache() || CacheService.getDocumentCache();
}

/** CacheService keys are at most 250 characters: hash the material. */
function cacheKey_(material) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, material, Utilities.Charset.UTF_8);
  return 'mg:' + Utilities.base64EncodeWebSafe(digest);
}

function cacheGetAll_(materials) {
  var keys = materials.map(cacheKey_);
  var found = keys.length ? cache_().getAll(keys) : {};
  var out = {};
  for (var i = 0; i < materials.length; i++) {
    var v = found[keys[i]];
    if (v) {
      try { out[materials[i]] = JSON.parse(v); } catch (e) { /* a broken entry is a miss */ }
    }
  }
  return out;
}

function cachePutAll_(entries) {
  var values = {};
  var n = 0;
  for (var m in entries) {
    if (Object.prototype.hasOwnProperty.call(entries, m)) {
      values[cacheKey_(m)] = JSON.stringify(MolluskCore.compactAnswer(entries[m]));
      n++;
    }
  }
  if (n) cache_().putAll(values, MolluskCore.CACHE_TTL_SECONDS);
}

/** One POST to the API. The key goes in the Authorization header. */
function post_(path, body, key) {
  var resp = UrlFetchApp.fetch(MolluskCore.API_BASE + path, {
    method: 'post',
    headers: MolluskCore.requestHeaders(key),
    contentType: 'application/json',
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
    followRedirects: false
  });
  return { status: resp.getResponseCode(), text: resp.getContentText(), headers: resp.getHeaders() };
}

/**
 * Sends one bulk body, retrying once on a 5xx and waiting out a short 429.
 * Returns { ok: true, results, rate, quotaRemaining, attribution } or
 * { ok: false, error } where error is MolluskCore.classifyError's object.
 */
function sendBulk_(kind, body, key) {
  var path = kind === 'reverse' ? '/v1/reverse/bulk' : '/v1/geocode/bulk';
  var sent = kind === 'reverse' ? body.points.length : body.addresses.length;
  var retried = false;
  for (;;) {
    var r = post_(path, body, key);
    if (r.status === 200) {
      var json = JSON.parse(r.text);
      return {
        ok: true,
        results: MolluskCore.readBulkResults(json, sent),
        rate: MolluskCore.rateFromHeaders(r.headers),
        quotaRemaining: MolluskCore.quotaRemainingFromHeaders(r.headers),
        attribution: json.attribution || []
      };
    }
    var err = MolluskCore.classifyError(r.status, r.text, r.headers);
    var mayWait = err.retryAfter !== null && err.retryAfter <= MAX_INLINE_WAIT_SECONDS_;
    if ((err.action === 'retry' || err.action === 'wait') && !retried && mayWait) {
      retried = true;
      Utilities.sleep(err.retryAfter * 1000);
      continue;
    }
    return { ok: false, error: err };
  }
}

/**
 * Answers a list of inputs with the cache first and bulk calls for the rest.
 * kind 'geocode': inputs are address values; kind 'reverse': [lat, lon] pairs.
 * Items that come back not_answered or internal are sent once more.
 *
 * Returns { ok, outcomes, rate, quotaRemaining, attribution, sentItems, error }
 * where outcomes[i] is { answer } or { text } (a skip reason or an item error).
 * When ok is false nothing after the failed call was sent; outcomes holds what
 * was answered before it (others are null).
 */
function answerInputs_(kind, inputs, key, maxItems) {
  var plan = kind === 'reverse'
    ? MolluskCore.planReverseRequests(inputs, maxItems)
    : MolluskCore.planGeocodeRequests(inputs, maxItems);
  var outcomes = new Array(inputs.length);
  var i;
  for (i in plan.skipped) {
    if (Object.prototype.hasOwnProperty.call(plan.skipped, i)) outcomes[i] = { text: MolluskCore.skippedText(plan.skipped[i]) };
  }
  var materialOf = function (u) {
    return kind === 'reverse' ? u.key : MolluskCore.geocodeCacheMaterial(u.address);
  };
  var cached = cacheGetAll_(plan.unique.map(materialOf));
  var answers = {}; // unique index -> answer
  var todo = [];
  for (i = 0; i < plan.unique.length; i++) {
    var hit = cached[materialOf(plan.unique[i])];
    if (hit) answers[i] = hit; else todo.push(i);
  }
  var state = { rate: null, quotaRemaining: null, attribution: [], sentItems: 0, error: null };
  var itemErrors = {};
  var toCache = {};
  var send = function (indexes) {
    // One call answers up to 1,000 items; a call over two seconds of the rate is
    // still answered, and only the next call waits (429), so callers that loop
    // (the sidebar) pass maxItems from MolluskCore.chunkSizeForRate.
    var cap = Math.min(MolluskCore.MAX_BULK_ITEMS, maxItems || MolluskCore.MAX_BULK_ITEMS);
    var retry = [];
    for (var start = 0; start < indexes.length && !state.error; start += cap) {
      var part = indexes.slice(start, start + cap);
      var body = kind === 'reverse'
        ? { points: part.map(function (u) { return { id: String(u), lat: plan.unique[u].lat, lon: plan.unique[u].lon }; }) }
        : { addresses: part.map(function (u) { return { id: String(u), address: plan.unique[u].address }; }) };
      var res = sendBulk_(kind, body, key);
      if (!res.ok) { state.error = res.error; break; }
      state.sentItems += part.length;
      if (res.rate) state.rate = res.rate;
      if (res.quotaRemaining !== null) state.quotaRemaining = res.quotaRemaining;
      if (res.attribution.length) state.attribution = res.attribution;
      for (var k = 0; k < part.length; k++) {
        var out = res.results[k];
        if (out.answer) {
          answers[part[k]] = out.answer;
          toCache[materialOf(plan.unique[part[k]])] = out.answer;
          delete itemErrors[part[k]];
        } else {
          itemErrors[part[k]] = out.error.code;
          if (out.retry) retry.push(part[k]);
        }
      }
    }
    return retry;
  };
  var again = send(todo);
  if (again.length && !state.error) {
    var pause = MolluskCore.paceSeconds(state.sentItems, state.rate);
    if (pause <= MAX_INLINE_WAIT_SECONDS_) Utilities.sleep(Math.ceil(pause * 1000));
    send(again);
  }
  cachePutAll_(toCache);
  for (var u = 0; u < plan.unique.length; u++) {
    var where = plan.positions[plan.unique[u].key];
    for (var p = 0; p < where.length; p++) {
      if (answers[u]) outcomes[where[p]] = { answer: answers[u] };
      else if (itemErrors[u]) outcomes[where[p]] = { text: itemErrors[u] };
      else outcomes[where[p]] = null; // not sent: a call before it failed
    }
  }
  return {
    ok: !state.error,
    error: state.error,
    outcomes: outcomes,
    rate: state.rate,
    quotaRemaining: state.quotaRemaining,
    attribution: state.attribution,
    sentItems: state.sentItems
  };
}

/** Rows for outcomes, one per input. */
function outcomesToRows_(outcomes, fields) {
  return outcomes.map(function (o) {
    if (o && o.answer) return MolluskCore.answerToRow(o.answer, fields);
    return MolluskCore.errorRow(o ? o.text : '', fields);
  });
}
