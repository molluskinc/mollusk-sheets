/*
 * Mollusk Geocoder spreadsheet core: the pure logic shared by the Google Sheets
 * add-on and the Excel add-in. No network, no storage, no host globals: each
 * host does its own I/O and calls these functions to build requests and read
 * answers, so the same code is unit-tested in Node.
 *
 * Canonical copy: shared/mollusk-core.js. scripts/sync-core.mjs copies it to
 * google-sheets/src/Core.js and excel/src/core.js; CI fails if they differ.
 *
 * Written for old runtimes on purpose (Apps Script V8, the Office JS-only
 * custom-functions runtime): no optional chaining, no ?? and no object spread.
 *
 * MIT License. Copyright (c) 2026 Mollusk, Inc.
 */
var MolluskCore = (function () {
  'use strict';

  var API_BASE = 'https://geocoder.mollusk.io';
  var VERSION = '0.1.0';

  // Limits from the API contract (openapi.yaml).
  var MAX_BULK_ITEMS = 1000; // items in one bulk call
  var MAX_BULK_BODY_BYTES = 900 * 1024; // the API takes 1 MB; keep a margin
  var MAX_TEXT_BYTES = 512; // longer text answers BAD_ADDRESS (too_long) and is counted
  var DEFAULT_RATE = 5; // calls a second assumed before the first X-RateLimit-Limit is seen
  var CACHE_TTL_SECONDS = 21600; // 6 hours, the longest CacheService allows

  // Answer codes that carry a point.
  var LOCATED_CODES = { OK: true, APPROXIMATE: true };

  // Fields a user can ask for, and how to read each from an answer.
  var FIELDS = {
    lat: function (a) { return isLocated(a) ? a.lat : ''; },
    lon: function (a) { return isLocated(a) ? a.lon : ''; },
    formatted: function (a) { return isLocated(a) && a.address && a.address.formatted ? a.address.formatted : ''; },
    code: function (a) { return a.code || ''; },
    accuracy: function (a) { return a.accuracy || ''; },
    confidence: function (a) { return typeof a.confidence === 'number' ? a.confidence : ''; },
    county_fips: function (a) { return a.county_fips || ''; },
    parcel_id: function (a) { return a.parcel_id || ''; },
    mollusk_parcel_id: function (a) { return a.mollusk_parcel_id || ''; },
    distance_m: function (a) { return typeof a.distance_m === 'number' ? a.distance_m : ''; },
    notes: function (a) { return a.notes && a.notes.length ? a.notes.join(' ') : ''; },
    // The H3 (v4) cell at resolution 15 of the point, 15 lower-case hex digits; only with a point.
    h3: function (a) { return isLocated(a) && a.h3 ? a.h3 : ''; }
  };
  var FIELD_ALIASES = { lng: 'lon', long: 'lon', longitude: 'lon', latitude: 'lat', address: 'formatted', match: 'code' };

  var DEFAULT_GEOCODE_FIELDS = ['lat', 'lon'];
  var DEFAULT_REVERSE_FIELDS = ['formatted'];

  // Columns the bulk sidebar / task pane writes next to the input. New columns go only at the end:
  // users' sheets read these by position.
  var BULK_GEOCODE_FIELDS = ['lat', 'lon', 'formatted', 'code', 'accuracy', 'confidence', 'h3'];
  var BULK_REVERSE_FIELDS = ['formatted', 'code', 'accuracy', 'distance_m'];
  var FIELD_LABELS = {
    lat: 'Latitude', lon: 'Longitude', formatted: 'Matched address', code: 'Match code',
    accuracy: 'Accuracy', confidence: 'Confidence', county_fips: 'County FIPS', parcel_id: 'Parcel ID',
    mollusk_parcel_id: 'Mollusk parcel ID', distance_m: 'Distance (m)', notes: 'Notes', h3: 'H3 cell'
  };

  function isLocated(answer) {
    return !!(answer && LOCATED_CODES[answer.code] && typeof answer.lat === 'number' && typeof answer.lon === 'number');
  }

  // UTF-8 byte length without TextEncoder (absent in Apps Script).
  function utf8Length(s) {
    var n = 0;
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c < 0x80) n += 1;
      else if (c < 0x800) n += 2;
      else if (c >= 0xd800 && c <= 0xdbff && i + 1 < s.length) { n += 4; i++; }
      else n += 3;
    }
    return n;
  }

  /** Trims and collapses whitespace. Anything that is not text or a number is blank. */
  function normalizeAddress(value) {
    if (value === null || value === undefined) return '';
    if (typeof value !== 'string' && typeof value !== 'number') return '';
    return String(value).replace(/\s+/g, ' ').trim();
  }

  /** A cell value as a coordinate, or NaN. Accepts numbers and numeric text. */
  function parseCoordinate(value) {
    if (typeof value === 'number') return isFinite(value) ? value : NaN;
    if (typeof value !== 'string') return NaN;
    var s = value.trim();
    if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(s)) return NaN;
    return parseFloat(s);
  }

  function validPoint(lat, lon) {
    return !isNaN(lat) && !isNaN(lon) && lat >= -90 && lat <= 90 && lon >= -180 && lon <= 180;
  }

  /** null when the key looks usable, else a message for the user. Never echoes the key. */
  function validateKey(key) {
    if (typeof key !== 'string' || key.trim() === '') return 'No API key is set. Open Extensions > Mollusk Geocoder > Settings and paste your key.';
    if (!/^mgk_(live|test)_[A-Za-z0-9_-]+(\.[A-Za-z0-9_-]+)?$/.test(key.trim())) return 'That does not look like a Mollusk API key (it starts with mgk_live_ or mgk_test_).';
    return null;
  }

  /** Masks a key for display: mgk_live_…abcd. */
  function maskKey(key) {
    if (typeof key !== 'string' || key.length < 12) return '';
    var m = /^(mgk_(?:live|test)_)/.exec(key);
    return (m ? m[1] : '') + '…' + key.slice(-4);
  }

  /** Parses "lat,lon,formatted" (or an array) into known field names. Throws on unknown ones. */
  function parseFields(spec, defaults) {
    if (spec === undefined || spec === null || spec === '') return defaults.slice();
    var parts = Array.isArray(spec) ? spec : String(spec).split(/[\s,;]+/);
    var out = [];
    for (var i = 0; i < parts.length; i++) {
      var p = String(parts[i]).trim().toLowerCase();
      if (!p) continue;
      if (FIELD_ALIASES[p]) p = FIELD_ALIASES[p];
      if (!FIELDS[p]) throw new Error('Unknown field "' + parts[i] + '". Use any of: ' + Object.keys(FIELDS).join(', ') + '.');
      out.push(p);
    }
    return out.length ? out : defaults.slice();
  }

  /**
   * One output row for an answer. When the answer has no point and the code is
   * not among the fields, the code goes in the first cell so the row says why.
   */
  function answerToRow(answer, fields) {
    var row = [];
    for (var i = 0; i < fields.length; i++) row.push(FIELDS[fields[i]](answer || {}));
    if (answer && !isLocated(answer) && fields.indexOf('code') === -1 && row.length) row[0] = answer.code || 'ERROR';
    return row;
  }

  /** A row for an item the API did not answer (error in a bulk result, or blank input). */
  function errorRow(text, fields) {
    var row = [];
    for (var i = 0; i < fields.length; i++) row.push('');
    if (row.length) row[0] = text;
    return row;
  }

  /** The smaller answer kept in caches: only what the fields can show. */
  function compactAnswer(answer) {
    var out = { code: answer.code };
    var keep = ['accuracy', 'lat', 'lon', 'confidence', 'county_fips', 'parcel_id', 'mollusk_parcel_id', 'distance_m', 'notes', 'h3'];
    for (var i = 0; i < keep.length; i++) if (answer[keep[i]] !== undefined) out[keep[i]] = answer[keep[i]];
    if (answer.address && answer.address.formatted) out.address = { formatted: answer.address.formatted };
    return out;
  }

  // The cache-key prefixes carry a version: bump them when compactAnswer keeps a new field, so answers
  // cached without it are not reused (g2/r2: h3, 2026-12-28).
  /** Text to hash for a cache key. Case-folded: the API reads addresses case-insensitively. */
  function geocodeCacheMaterial(address) {
    return 'g2|' + normalizeAddress(address).toLowerCase();
  }
  function reverseCacheMaterial(lat, lon) {
    // 6 decimals is about 0.1 m; finer differences do not change the answer.
    return 'r2|' + Number(lat).toFixed(6) + ',' + Number(lon).toFixed(6);
  }

  /** Items per bulk call: at most two seconds of the key's rate, so the call never waits (429). */
  function chunkSizeForRate(rate) {
    var r = typeof rate === 'number' && rate > 0 ? rate : DEFAULT_RATE;
    return Math.max(1, Math.min(MAX_BULK_ITEMS, Math.floor(r * 2)));
  }

  /** Seconds to wait after a bulk call of n items so the key's budget is paid back. */
  function paceSeconds(itemCount, rate) {
    var r = typeof rate === 'number' && rate > 0 ? rate : DEFAULT_RATE;
    return itemCount / r;
  }

  /**
   * Builds the bulk geocode bodies for a list of addresses. Blank and too-long
   * inputs are not sent (a too-long text is still answered and counted by the
   * API, as BAD_ADDRESS; we skip it to save the record). Duplicates are sent
   * once. Returns { bodies: [{addresses:[{id,address}]}], skipped: {index: reason}, positions: {key: [indexes]} }.
   */
  function planGeocodeRequests(addresses, maxItems) {
    var cap = Math.max(1, Math.min(MAX_BULK_ITEMS, maxItems || MAX_BULK_ITEMS));
    var skipped = {};
    var positions = {};
    var order = [];
    for (var i = 0; i < addresses.length; i++) {
      var a = normalizeAddress(addresses[i]);
      if (!a) { skipped[i] = 'BLANK'; continue; }
      if (utf8Length(a) > MAX_TEXT_BYTES) { skipped[i] = 'TOO_LONG'; continue; }
      var k = a.toLowerCase();
      if (!positions[k]) { positions[k] = []; order.push({ key: k, address: a }); }
      positions[k].push(i);
    }
    var bodies = [];
    var current = [];
    var bytes = 20;
    for (var j = 0; j < order.length; j++) {
      var item = { id: String(j), address: order[j].address };
      var itemBytes = utf8Length(JSON.stringify(item)) + 1;
      if (current.length && (current.length >= cap || bytes + itemBytes > MAX_BULK_BODY_BYTES)) {
        bodies.push({ addresses: current });
        current = [];
        bytes = 20;
      }
      current.push(item);
      bytes += itemBytes;
    }
    if (current.length) bodies.push({ addresses: current });
    return { bodies: bodies, skipped: skipped, positions: positions, unique: order };
  }

  /** As planGeocodeRequests for points. Invalid points are skipped with BAD_COORDINATE. */
  function planReverseRequests(points, maxItems) {
    var cap = Math.max(1, Math.min(MAX_BULK_ITEMS, maxItems || MAX_BULK_ITEMS));
    var skipped = {};
    var positions = {};
    var order = [];
    for (var i = 0; i < points.length; i++) {
      var latRaw = points[i][0];
      var lonRaw = points[i][1];
      if (normalizeAddress(latRaw) === '' && normalizeAddress(lonRaw) === '') { skipped[i] = 'BLANK'; continue; }
      var lat = parseCoordinate(latRaw);
      var lon = parseCoordinate(lonRaw);
      if (!validPoint(lat, lon)) { skipped[i] = 'BAD_COORDINATE'; continue; }
      var k = reverseCacheMaterial(lat, lon);
      if (!positions[k]) { positions[k] = []; order.push({ key: k, lat: lat, lon: lon }); }
      positions[k].push(i);
    }
    var bodies = [];
    for (var j = 0; j < order.length; j += cap) {
      var pts = [];
      for (var m = j; m < Math.min(order.length, j + cap); m++) pts.push({ id: String(m), lat: order[m].lat, lon: order[m].lon });
      bodies.push({ points: pts });
    }
    return { bodies: bodies, skipped: skipped, positions: positions, unique: order };
  }

  /**
   * Reads a bulk response body. Returns an array the length of the request:
   * { answer } for an answered item, { error: {code, message}, retry: bool } otherwise.
   */
  function readBulkResults(json, sentCount) {
    if (!json || !Array.isArray(json.results)) throw new Error('The answer was not a bulk result.');
    var out = new Array(sentCount);
    for (var i = 0; i < json.results.length; i++) {
      var r = json.results[i];
      if (typeof r.index !== 'number' || r.index < 0 || r.index >= sentCount) continue;
      if (r.error) {
        var code = r.error.code;
        out[r.index] = { error: { code: code, message: r.error.message || code }, retry: code === 'not_answered' || code === 'internal' };
      } else {
        out[r.index] = { answer: r };
      }
    }
    for (var j = 0; j < sentCount; j++) {
      if (!out[j]) out[j] = { error: { code: 'not_answered', message: 'No result came back for this item.' }, retry: true };
    }
    return out;
  }

  function headerValue(headers, name) {
    if (!headers) return null;
    var want = name.toLowerCase();
    for (var k in headers) {
      if (Object.prototype.hasOwnProperty.call(headers, k) && k.toLowerCase() === want) {
        var v = headers[k];
        return Array.isArray(v) ? v[0] : v;
      }
    }
    return null;
  }

  /** The key's rate from response headers, or null. */
  function rateFromHeaders(headers) {
    var v = parseInt(headerValue(headers, 'X-RateLimit-Limit'), 10);
    return isNaN(v) || v <= 0 ? null : v;
  }

  /** Records left this month from response headers, or null. */
  function quotaRemainingFromHeaders(headers) {
    var v = parseInt(headerValue(headers, 'X-Quota-Remaining'), 10);
    return isNaN(v) ? null : v;
  }

  var USER_MESSAGES = {
    missing_key: 'No API key was sent. Set your key in Settings.',
    invalid_key: 'The API key was not accepted. Check it in Settings.',
    expired_key: 'The API key has expired. Create a new one in your Mollusk dashboard.',
    key_revoked: 'The API key was revoked. Create a new one in your Mollusk dashboard.',
    quota_exceeded: 'This month\'s records are used up (or this request has more items than are left).',
    free_network_exhausted: 'The free allowance for this network is used up this month.',
    payment_required: 'A payment is needed on your Mollusk account.',
    rate_limited: 'Over the key\'s rate; waiting before the next call.',
    request_too_large: 'The request was too large.',
    bad_request: 'The request was not accepted.',
    internal: 'The service had an error. Nothing was counted.',
    not_ready: 'The service is starting up. Nothing was counted.',
    not_available: 'Test keys cannot be answered just now; use a live key.'
  };

  /**
   * Classifies a non-200 response. action is one of:
   *   'wait'  - wait retryAfter seconds and send the same call again (429, 503 not_ready)
   *   'retry' - send once more after a short wait (500, 502, 504, unknown 5xx)
   *   'stop'  - do not retry; show message (4xx)
   */
  function classifyError(status, bodyText, headers) {
    var code = null;
    var serverMessage = null;
    try {
      var j = JSON.parse(bodyText);
      if (j && j.error && typeof j.error.code === 'string') { code = j.error.code; serverMessage = j.error.message || null; }
    } catch (e) { /* 502/504 from the load balancer may not be JSON */ }
    if (!code) {
      code = status === 401 ? 'invalid_key' : status === 402 ? 'quota_exceeded' : status === 403 ? 'key_revoked'
        : status === 429 ? 'rate_limited' : status >= 500 ? 'internal' : 'bad_request';
    }
    var retryAfter = parseInt(headerValue(headers, 'Retry-After'), 10);
    if (isNaN(retryAfter) || retryAfter < 0) retryAfter = null;
    var action;
    if (status === 429) { action = 'wait'; if (retryAfter === null) retryAfter = 1; }
    else if (status === 503 && code === 'not_ready') { action = 'wait'; if (retryAfter === null) retryAfter = 60; }
    else if (status >= 500 && code !== 'not_available') { action = 'retry'; if (retryAfter === null) retryAfter = 2; }
    else action = 'stop';
    var message = USER_MESSAGES[code] || serverMessage || ('HTTP ' + status);
    return { status: status, code: code, message: message, action: action, retryAfter: retryAfter };
  }

  /**
   * Request headers for every call. The key goes in Authorization, never in the
   * URL. No custom headers: the Excel add-in is served from the API's own origin
   * and must stay a plain same-origin request.
   */
  function requestHeaders(key) {
    return {
      Authorization: 'Bearer ' + key.trim(),
      'Content-Type': 'application/json',
      Accept: 'application/json'
    };
  }

  /**
   * Splits a 2-D cell range (or a single value) into a flat list plus its shape,
   * so a custom function given a range can answer with one row per cell.
   */
  function flattenInput(value) {
    if (!Array.isArray(value)) return { values: [value], rows: 1, cols: 1, isRange: false };
    var flat = [];
    var cols = 0;
    for (var i = 0; i < value.length; i++) {
      var row = Array.isArray(value[i]) ? value[i] : [value[i]];
      cols = Math.max(cols, row.length);
      for (var j = 0; j < row.length; j++) flat.push(row[j]);
    }
    return { values: flat, rows: value.length, cols: cols, isRange: true };
  }

  /** Pairs two equal-size ranges (or values) of latitudes and longitudes. */
  function pairCoordinates(lat, lon) {
    var a = flattenInput(lat);
    var b = flattenInput(lon);
    if (a.values.length !== b.values.length) throw new Error('The latitude and longitude ranges must be the same size.');
    var pts = [];
    for (var i = 0; i < a.values.length; i++) pts.push([a.values[i], b.values[i]]);
    return { points: pts, isRange: a.isRange || b.isRange };
  }

  /**
   * Text for a skipped input in the output row. These never reach the API and
   * are not counted.
   */
  function skippedText(reason) {
    return reason === 'BLANK' ? '' : reason;
  }

  return {
    API_BASE: API_BASE,
    VERSION: VERSION,
    MAX_BULK_ITEMS: MAX_BULK_ITEMS,
    MAX_BULK_BODY_BYTES: MAX_BULK_BODY_BYTES,
    MAX_TEXT_BYTES: MAX_TEXT_BYTES,
    DEFAULT_RATE: DEFAULT_RATE,
    CACHE_TTL_SECONDS: CACHE_TTL_SECONDS,
    FIELDS: Object.keys(FIELDS),
    FIELD_LABELS: FIELD_LABELS,
    DEFAULT_GEOCODE_FIELDS: DEFAULT_GEOCODE_FIELDS,
    DEFAULT_REVERSE_FIELDS: DEFAULT_REVERSE_FIELDS,
    BULK_GEOCODE_FIELDS: BULK_GEOCODE_FIELDS,
    BULK_REVERSE_FIELDS: BULK_REVERSE_FIELDS,
    isLocated: isLocated,
    utf8Length: utf8Length,
    normalizeAddress: normalizeAddress,
    parseCoordinate: parseCoordinate,
    validPoint: validPoint,
    validateKey: validateKey,
    maskKey: maskKey,
    parseFields: parseFields,
    answerToRow: answerToRow,
    errorRow: errorRow,
    compactAnswer: compactAnswer,
    geocodeCacheMaterial: geocodeCacheMaterial,
    reverseCacheMaterial: reverseCacheMaterial,
    chunkSizeForRate: chunkSizeForRate,
    paceSeconds: paceSeconds,
    planGeocodeRequests: planGeocodeRequests,
    planReverseRequests: planReverseRequests,
    readBulkResults: readBulkResults,
    headerValue: headerValue,
    rateFromHeaders: rateFromHeaders,
    quotaRemainingFromHeaders: quotaRemainingFromHeaders,
    classifyError: classifyError,
    requestHeaders: requestHeaders,
    flattenInput: flattenInput,
    pairCoordinates: pairCoordinates,
    skippedText: skippedText
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = MolluskCore;
}
