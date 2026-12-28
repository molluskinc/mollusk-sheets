// Runs the Apps Script files in a Node vm with stand-ins for the Apps Script
// services (UrlFetchApp, PropertiesService, CacheService, Utilities,
// SpreadsheetApp). It checks our logic, not Google's runtime.
import { describe, it, expect, beforeEach } from 'vitest';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import vm from 'node:vm';

const require = createRequire(import.meta.url);
const { createFakeApi } = require('../../test/fake-api.js');
const SRC = new URL('../src/', import.meta.url);
const FILES = ['Core.js', 'Api.js', 'Functions.js', 'Code.js'];

function fakeSheet(values) {
  // values: 2-D array, row 1 = values[0]
  const grid = values.map((r) => r.slice());
  const get = (r, c) => (grid[r - 1] && grid[r - 1][c - 1] !== undefined ? grid[r - 1][c - 1] : '');
  const range = (row, col, nr, nc) => ({
    getRow: () => row, getColumn: () => col, getNumRows: () => nr, getNumColumns: () => nc,
    getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => get(row + i, col + j))),
    setValues: (v) => {
      expect(v.length).toBe(nr);
      v.forEach((r, i) => { expect(r.length).toBe(nc); r.forEach((x, j) => { while (grid.length < row + i) grid.push([]); grid[row + i - 1][col + j - 1] = x; }); });
    },
    getA1Notation: () => `${String.fromCharCode(64 + col)}${row}:${String.fromCharCode(64 + col + nc - 1)}${row + nr - 1}`
  });
  const sheet = {
    grid, active: null,
    getSheetId: () => 7, getName: () => 'Sheet1',
    getLastRow: () => grid.length,
    getRange: range,
    getActiveRange: () => sheet.active,
    select: (row, col, nr, nc) => { sheet.active = range(row, col, nr, nc); }
  };
  return sheet;
}

function sandbox({ key = 'mgk_test_abc123', sheet = fakeSheet([]) } = {}) {
  const api = createFakeApi();
  const props = new Map(key ? [['MOLLUSK_API_KEY', key]] : []);
  const cacheStore = new Map();
  const sleeps = [];
  const ctx = {
    console,
    PropertiesService: { getUserProperties: () => ({
      getProperty: (k) => (props.has(k) ? props.get(k) : null),
      setProperty: (k, v) => props.set(k, v),
      deleteProperty: (k) => props.delete(k)
    }) },
    CacheService: { getUserCache: () => ({
      getAll: (keys) => Object.fromEntries(keys.filter((k) => cacheStore.has(k)).map((k) => [k, cacheStore.get(k)])),
      putAll: (vals, ttl) => { expect(ttl).toBeLessThanOrEqual(21600); for (const [k, v] of Object.entries(vals)) { expect(k.length).toBeLessThanOrEqual(250); cacheStore.set(k, v); } }
    }), getDocumentCache: () => null },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, s) => Array.from(createHash('sha256').update(s, 'utf8').digest()).map((b) => (b > 127 ? b - 256 : b)),
      base64EncodeWebSafe: (bytes) => Buffer.from(bytes.map((b) => (b + 256) % 256)).toString('base64url'),
      sleep: (ms) => sleeps.push(ms)
    },
    UrlFetchApp: { fetch: (url, opts) => {
      expect(opts.muteHttpExceptions).toBe(true);
      expect(url).not.toMatch(/mgk_/); // the key never goes in the URL
      const r = api.handle(url, JSON.parse(opts.payload), opts.headers);
      return { getResponseCode: () => r.status, getContentText: () => r.body, getHeaders: () => r.headers };
    } },
    SpreadsheetApp: { getActiveSheet: () => sheet, getActiveSpreadsheet: () => ({ getSheets: () => [sheet] }), flush: () => {} }
  };
  vm.createContext(ctx);
  for (const f of FILES) vm.runInContext(readFileSync(new URL(f, SRC), 'utf8'), ctx, { filename: f });
  return { ctx, api, props, cacheStore, sleeps, sheet };
}

describe('appsscript.json', () => {
  it('asks for exactly the three minimal scopes and allows only the API host', () => {
    const m = JSON.parse(readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
    expect(m.oauthScopes.sort()).toEqual([
      'https://www.googleapis.com/auth/script.container.ui',
      'https://www.googleapis.com/auth/script.external_request',
      'https://www.googleapis.com/auth/spreadsheets.currentonly'
    ]);
    expect(m.urlFetchWhitelist).toEqual(['https://geocoder.mollusk.io/']);
    expect(m.runtimeVersion).toBe('V8');
  });
});

describe('MOLLUSK_GEOCODE', () => {
  let s;
  beforeEach(() => { s = sandbox(); });

  it('returns [lat, lon] for one address with one bulk call, then answers from the cache', () => {
    const r1 = s.ctx.MOLLUSK_GEOCODE('10 Main St, Springfield, ZZ 00001');
    expect(r1).toHaveLength(1);
    expect(r1[0]).toHaveLength(2);
    expect(typeof r1[0][0]).toBe('number');
    expect(s.api.calls).toHaveLength(1);
    expect(s.api.calls[0].url).toBe('https://geocoder.mollusk.io/v1/geocode/bulk');
    expect(s.api.calls[0].headers.Authorization).toBe('Bearer mgk_test_abc123');
    const r2 = s.ctx.MOLLUSK_GEOCODE('  10 MAIN st, Springfield, ZZ 00001 ');
    expect(r2).toEqual(r1);
    expect(s.api.calls).toHaveLength(1);
  });

  it('answers a range with one row per cell, deduped, blanks blank', () => {
    const r = s.ctx.MOLLUSK_GEOCODE([['1 A St'], [''], ['1 a st'], ['2 nomatch Rd']], 'code,lat');
    expect(r).toEqual([['OK', expect.any(Number)], ['', ''], ['OK', expect.any(Number)], ['NO_MATCH', '']]);
    expect(s.api.calls[0].body.addresses.map((a) => a.address)).toEqual(['1 A St', '2 nomatch Rd']);
  });

  it('returns "" for a blank cell without calling the API', () => {
    expect(s.ctx.MOLLUSK_GEOCODE('')).toBe('');
    expect(s.api.calls).toHaveLength(0);
  });

  it('sends a not_answered item once more', () => {
    const r = s.ctx.MOLLUSK_GEOCODE([['1 slow St'], ['2 B St']], 'code');
    expect(r).toEqual([['OK'], ['OK']]);
    expect(s.api.calls).toHaveLength(2);
    expect(s.api.calls[1].body.addresses).toEqual([{ id: '0', address: '1 slow St' }]);
  });

  it('waits out a short 429 and retries', () => {
    s.api.queue.push({ status: 429, body: JSON.stringify({ error: { code: 'rate_limited', message: 'm', request_id: 'r' } }), headers: { 'Retry-After': '2' } });
    expect(s.ctx.MOLLUSK_GEOCODE('1 A St', 'code')).toEqual([['OK']]);
    expect(s.sleeps).toEqual([2000]);
  });

  it('throws the user message on a key error', () => {
    s.api.queue.push({ status: 401, body: JSON.stringify({ error: { code: 'invalid_key', message: 'm', request_id: 'r' } }), headers: {} });
    expect(() => s.ctx.MOLLUSK_GEOCODE('1 A St')).toThrow(/not accepted/);
  });

  it('throws when no key is saved, without calling the API', () => {
    const t = sandbox({ key: null });
    expect(() => t.ctx.MOLLUSK_GEOCODE('1 A St')).toThrow(/No API key/);
    expect(t.api.calls).toHaveLength(0);
  });

  it('refuses more than 1,000 cells', () => {
    const big = Array.from({ length: 1001 }, (_, i) => [`${i} A St`]);
    expect(() => s.ctx.MOLLUSK_GEOCODE(big)).toThrow(/Geocode a column/);
  });
});

describe('MOLLUSK_REVERSE', () => {
  it('returns the address and pairs ranges', () => {
    const s = sandbox();
    expect(s.ctx.MOLLUSK_REVERSE(30.1, -97.2)).toEqual([['30.100 -97.200 MAIN ST']]);
    const r = s.ctx.MOLLUSK_REVERSE([[30.1], ['x'], [30.3]], [[-97.2], [1], [-97.4]], 'formatted,distance_m');
    expect(r).toEqual([['30.100 -97.200 MAIN ST', 4.2], ['BAD_COORDINATE', ''], ['30.300 -97.400 MAIN ST', 4.2]]);
    expect(s.api.calls.map((c) => c.url)).toEqual(['https://geocoder.mollusk.io/v1/reverse/bulk', 'https://geocoder.mollusk.io/v1/reverse/bulk']);
    expect(s.api.calls[1].body.points).toHaveLength(1); // 30.1,-97.2 came from the cache
  });
});

describe('settings', () => {
  it('saves a valid key, never returns it, and clears it', () => {
    const s = sandbox({ key: null });
    expect(s.ctx.getKeyStatus()).toEqual({ set: false, masked: '', problem: null });
    expect(() => s.ctx.saveApiKey('nope')).toThrow(/does not look like/);
    const st = s.ctx.saveApiKey('mgk_live_0123456789wxyz');
    expect(JSON.stringify(st)).not.toContain('0123456789wxyz');
    expect(st).toMatchObject({ set: true, masked: 'mgk_live_…wxyz' });
    expect(s.props.get('MOLLUSK_API_KEY')).toBe('mgk_live_0123456789wxyz');
    expect(s.ctx.clearApiKey().set).toBe(false);
  });
});

describe('column job', () => {
  function sheetWithAddresses(n, extra = []) {
    const rows = [['Address']];
    for (let i = 0; i < n; i++) rows.push([`${i} Main St`]);
    return fakeSheet(rows.concat(extra));
  }

  it('prepares a job from the selection and detects overwrites', () => {
    const sheet = sheetWithAddresses(3);
    const s = sandbox({ sheet });
    sheet.select(1, 1, 4, 1);
    const job = s.ctx.prepareJob({ hasHeader: true });
    expect(job).toMatchObject({ mode: 'geocode', firstRow: 2, rowCount: 3, headerRow: 1, outCol: 2, overwrite: false, a1: 'A2:A4' });
    sheet.grid[2][3] = 'old';
    expect(s.ctx.prepareJob({ hasHeader: true }).overwrite).toBe(true);
  });

  it('clips a whole-column selection to the data', () => {
    const sheet = sheetWithAddresses(3);
    const s = sandbox({ sheet });
    sheet.select(1, 1, 1000, 1);
    expect(s.ctx.prepareJob({ hasHeader: true }).rowCount).toBe(3);
  });

  it('refuses three columns', () => {
    const sheet = sheetWithAddresses(3);
    const s = sandbox({ sheet });
    sheet.select(1, 1, 4, 3);
    expect(() => s.ctx.prepareJob({})).toThrow(/one column/);
  });

  it('runs chunk by chunk at the key rate and writes every row', () => {
    const sheet = sheetWithAddresses(45, [['1 nomatch Rd'], ['']]);
    const s = sandbox({ sheet });
    sheet.select(1, 1, 48, 1);
    const job = s.ctx.prepareJob({ hasHeader: true });
    expect(job.rowCount).toBe(47);
    s.ctx.startJob(job);
    expect(sheet.grid[0].slice(1, 8)).toEqual(['Latitude', 'Longitude', 'Matched address', 'Match code', 'Accuracy', 'Confidence', 'H3 cell']);
    let offset = 0;
    let size = job.chunkSize;
    const sizes = [];
    for (let guard = 0; guard < 20; guard++) {
      const r = s.ctx.processChunk(job, offset, size);
      expect(r.status).toBe('ok');
      sizes.push(r.written);
      expect(r.waitSeconds).toBeCloseTo(r.sent / 10);
      offset = r.nextOffset;
      size = r.chunkSize;
      if (r.done) break;
    }
    expect(sizes[0]).toBe(10); // default rate 5/s before the first answer
    expect(sizes[1]).toBe(20); // then 2 s of the key's 10/s
    expect(sizes.reduce((a, b) => a + b, 0)).toBe(47);
    expect(sheet.grid[1][4]).toBe('OK');
    expect(sheet.grid[1][7]).toMatch(/^[0-9a-f]{15}$/);
    expect(sheet.grid[46].slice(1, 5)).toEqual(['', '', '', 'NO_MATCH']);
    expect(sheet.grid[46][7]).toBe('');
    expect(sheet.grid[47].slice(1, 8)).toEqual(['', '', '', '', '', '', '']);
    expect(s.api.calls.every((c) => c.body.addresses.length <= 20)).toBe(true);
  });

  it('hands a long wait back to the sidebar without writing', () => {
    const sheet = sheetWithAddresses(3);
    const s = sandbox({ sheet });
    sheet.select(2, 1, 3, 1);
    const job = s.ctx.prepareJob({});
    s.api.queue.push({ status: 429, body: JSON.stringify({ error: { code: 'rate_limited', message: 'm', request_id: 'r' } }), headers: { 'Retry-After': '30' } });
    const r = s.ctx.processChunk(job, 0, 10);
    expect(r).toMatchObject({ status: 'wait', nextOffset: 0, waitSeconds: 30 });
    expect(sheet.grid[1][1]).toBeUndefined();
    expect(s.sleeps).toEqual([]);
  });

  it('stops on quota_exceeded', () => {
    const sheet = sheetWithAddresses(3);
    const s = sandbox({ sheet });
    sheet.select(2, 1, 3, 1);
    const job = s.ctx.prepareJob({});
    s.api.queue.push({ status: 402, body: JSON.stringify({ error: { code: 'quota_exceeded', message: 'm', request_id: 'r' } }), headers: {} });
    expect(s.ctx.processChunk(job, 0, 10)).toMatchObject({ status: 'error', code: 'quota_exceeded' });
  });

  it('reverse-geocodes two columns', () => {
    const sheet = fakeSheet([['lat', 'lon'], [30.1, -97.2], ['31', '-98']]);
    const s = sandbox({ sheet });
    sheet.select(1, 1, 3, 2);
    const job = s.ctx.prepareJob({ hasHeader: true });
    expect(job).toMatchObject({ mode: 'reverse', outCol: 3, rowCount: 2 });
    s.ctx.startJob(job);
    const r = s.ctx.processChunk(job, 0, 10);
    expect(r.done).toBe(true);
    expect(sheet.grid[0].slice(2)).toEqual(['Matched address', 'Match code', 'Accuracy', 'Distance (m)']);
    expect(sheet.grid[2].slice(2)).toEqual(['31.000 -98.000 MAIN ST', 'OK', 'nearest_address', 4.2]);
  });
});
