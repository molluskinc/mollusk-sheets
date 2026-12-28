// Tests of the Excel add-in's logic in Node: the async client with a fake
// fetch, and functions.js in a vm with stand-ins for CustomFunctions and
// OfficeRuntime. Excel itself is not involved.
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import vm from 'node:vm';

const require = createRequire(import.meta.url);
const Core = require('../src/core.js');
const MolluskClient = require('../src/client.js');
const { createFakeApi } = require('../../test/fake-api.js');

function fakeFetch(api) {
  return async (url, init) => {
    expect(init.method).toBe('POST');
    expect(init.credentials).toBe('omit');
    expect(url).not.toMatch(/mgk_/);
    const r = api.handle(url, JSON.parse(init.body), init.headers);
    return { status: r.status, text: async () => r.body, headers: new Headers(r.headers) };
  };
}

function client(api, sleeps = []) {
  return new MolluskClient.Client({ key: 'mgk_test_abc123', fetch: fakeFetch(api), sleep: async (ms) => { sleeps.push(ms); } });
}

describe('Client.answerInputs', () => {
  it('dedupes, caches and maps outcomes back to positions', async () => {
    const api = createFakeApi();
    const c = client(api);
    const r = await c.answerInputs('geocode', ['1 A St', '', '1 a st', 'x nomatch'], 1000);
    expect(r.ok).toBe(true);
    expect(r.outcomes[0].answer.code).toBe('OK');
    expect(r.outcomes[1]).toEqual({ text: '' });
    expect(r.outcomes[2]).toEqual(r.outcomes[0]);
    expect(r.outcomes[3].answer.code).toBe('NO_MATCH');
    expect(api.calls).toHaveLength(1);
    await c.answerInputs('geocode', ['1 A ST'], 1000);
    expect(api.calls).toHaveLength(1);
  });

  it('splits by maxItems and retries not_answered once', async () => {
    const api = createFakeApi();
    const sleeps = [];
    const r = await client(api, sleeps).answerInputs('geocode', ['1 slow', '2 B', '3 C'], 2);
    expect(api.calls.map((c) => c.body.addresses.length)).toEqual([2, 1, 1]);
    expect(r.outcomes.every((o) => o.answer && o.answer.code === 'OK')).toBe(true);
    expect(sleeps).toEqual([300]); // 3 items at 10/s before the retry
  });

  it('reports a stop error and keeps earlier answers', async () => {
    const api = createFakeApi();
    const orig = api.handle;
    let n = 0; // the second call fails with 402
    api.handle = (...a) => (++n === 2 ? { status: 402, body: JSON.stringify({ error: { code: 'quota_exceeded', message: 'm', request_id: 'r' } }), headers: {} } : orig(...a));
    const first = client(api).answerInputs('geocode', ['1 A', '2 B', '3 C'], 2);
    const r = await first;
    expect(r.ok).toBe(false);
    expect(r.error.code).toBe('quota_exceeded');
    expect(r.outcomes[0].answer).toBeTruthy();
    expect(r.outcomes[2]).toBeNull();
  });

  it('hands a 60 s not_ready wait back instead of sleeping', async () => {
    const api = createFakeApi();
    api.queue.push({ status: 503, body: JSON.stringify({ error: { code: 'not_ready', message: 'm', request_id: 'r' } }), headers: { 'Retry-After': '60' } });
    const sleeps = [];
    const r = await client(api, sleeps).answerInputs('geocode', ['1 A'], 10);
    expect(r.ok).toBe(false);
    expect(r.error).toMatchObject({ action: 'wait', retryAfter: 60 });
    expect(sleeps).toEqual([]);
  });

  it('retries a 502 once after 2 s', async () => {
    const api = createFakeApi();
    api.queue.push({ status: 502, body: 'bad gateway', headers: {} });
    const sleeps = [];
    const r = await client(api, sleeps).answerInputs('reverse', [[30, -97]], 10);
    expect(r.ok).toBe(true);
    expect(sleeps).toEqual([2000]);
    expect(api.calls[1].url).toBe('https://geocoder.mollusk.io/v1/reverse/bulk');
  });
});

describe('MemoryCache', () => {
  it('expires and evicts', () => {
    let t = 0;
    const c = new MolluskClient.MemoryCache(10, 2, () => t);
    c.set('a', 1); c.set('b', 2); c.set('c', 3);
    expect(c.get('a')).toBeNull();
    expect(c.get('c')).toBe(3);
    t = 11000;
    expect(c.get('c')).toBeNull();
  });
});

describe('Batcher', () => {
  it('gathers cell calls into one bulk call', async () => {
    const api = createFakeApi();
    const c = client(api);
    const b = new MolluskClient.Batcher(() => c, 'geocode', 5);
    const outs = await Promise.all(['1 A', '2 B', '1 A', 'x nomatch'].map((a) => b.add(a)));
    expect(api.calls).toHaveLength(1);
    expect(outs.map((o) => o.answer.code)).toEqual(['OK', 'OK', 'OK', 'NO_MATCH']);
  });
  it('rejects every call when the key is missing', async () => {
    const b = new MolluskClient.Batcher(() => Promise.reject(new Error('No API key')), 'geocode', 1);
    await expect(Promise.all([b.add('1 A'), b.add('2 B')])).rejects.toThrow(/No API key/);
  });
});

describe('planJob and processChunk', () => {
  it('plans from a selection, clipped to the used range', () => {
    const j = MolluskClient.planJob({ rowIndex: 0, columnIndex: 2, rowCount: 1048576, columnCount: 1, usedLastRow: 10 }, true);
    expect(j).toMatchObject({ mode: 'geocode', firstRow: 1, rowCount: 10, headerRow: 0, outCol: 3 });
    expect(() => MolluskClient.planJob({ rowIndex: 0, columnIndex: 0, rowCount: 5, columnCount: 3 }, false)).toThrow(/one column/);
    expect(() => MolluskClient.planJob({ rowIndex: 4, columnIndex: 0, rowCount: 5, columnCount: 1, usedLastRow: 2 }, false)).toThrow(/no rows/);
  });

  it('runs a job to the end, pacing by the key rate', async () => {
    const api = createFakeApi();
    api.rate = 4;
    const c = client(api);
    const input = Array.from({ length: 25 }, (_, i) => [`${i} Main St`]);
    const written = {};
    const job = MolluskClient.planJob({ rowIndex: 0, columnIndex: 0, rowCount: 25, columnCount: 1 }, false);
    const read = async (first, n) => input.slice(first, first + n);
    const write = async (first, rows) => { rows.forEach((r, i) => { written[first + i] = r; }); };
    let offset = 0;
    let size = job.chunkSize;
    const waits = [];
    for (;;) {
      const r = await MolluskClient.processChunk(c, job, offset, size, read, write);
      expect(r.status).toBe('ok');
      waits.push(r.waitSeconds);
      offset = r.nextOffset;
      size = r.chunkSize;
      if (r.done) break;
    }
    expect(Object.keys(written)).toHaveLength(25);
    expect(written[0]).toHaveLength(7);
    expect(written[0][3]).toBe('OK');
    expect(written[0][6]).toMatch(/^[0-9a-f]{15}$/);
    expect(api.calls.map((x) => x.body.addresses.length)).toEqual([10, 8, 7]);
    expect(waits).toEqual([2.5, 2, 1.75]);
  });

  it('returns wait without writing on a long 429', async () => {
    const api = createFakeApi();
    api.queue.push({ status: 429, body: JSON.stringify({ error: { code: 'rate_limited', message: 'm', request_id: 'r' } }), headers: { 'Retry-After': '9' } });
    const job = MolluskClient.planJob({ rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 1 }, false);
    let wrote = false;
    const r = await MolluskClient.processChunk(client(api), job, 0, 10, async () => [['1 A'], ['2 B']], async () => { wrote = true; });
    expect(r).toMatchObject({ status: 'wait', waitSeconds: 9, nextOffset: 0 });
    expect(wrote).toBe(false);
  });
});

describe('functions.js', () => {
  function load({ key = 'mgk_test_abc123' } = {}) {
    const api = createFakeApi();
    const store = new Map(key ? [['mollusk_api_key', key]] : []);
    const associated = {};
    class CFError extends Error { constructor(code, message) { super(message); this.code = code; } }
    const ctx = {
      console, setTimeout, Promise, Map, Headers,
      fetch: fakeFetch(api),
      MolluskCore: Core,
      MolluskClient,
      OfficeRuntime: { storage: {
        getItem: async (k) => (store.has(k) ? store.get(k) : null),
        setItem: async (k, v) => { store.set(k, v); },
        removeItem: async (k) => { store.delete(k); }
      } },
      CustomFunctions: {
        associate: (id, fn) => { associated[id] = fn; },
        Error: CFError,
        ErrorCode: { notAvailable: '#N/A', invalidValue: '#VALUE!' }
      }
    };
    ctx.window = ctx;
    vm.createContext(ctx);
    vm.runInContext(readFileSync(new URL('../src/functions.js', import.meta.url), 'utf8'), ctx);
    return { api, store, fns: associated, ctx };
  }

  it('registers GEOCODE and REVERSE', () => {
    expect(Object.keys(load().fns).sort()).toEqual(['GEOCODE', 'REVERSE']);
  });

  it('GEOCODE returns a 1-row matrix, cells batched into one call', async () => {
    const { fns, api } = load();
    const [a, b, blank] = await Promise.all([fns.GEOCODE('1 A St', null), fns.GEOCODE('2 nomatch', 'lat,lon'), fns.GEOCODE('', null)]);
    expect(a).toEqual([[expect.any(Number), expect.any(Number)]]);
    expect(b).toEqual([['NO_MATCH', '']]);
    expect(blank).toEqual([['', '']]);
    expect(api.calls).toHaveLength(1);
  });

  it('REVERSE returns the address', async () => {
    const { fns } = load();
    expect(await fns.REVERSE(30.1, -97.2)).toEqual([['30.100 -97.200 MAIN ST']]);
  });

  it('a bad fields value is #VALUE!, a missing key #N/A', async () => {
    const { fns } = load({ key: null });
    expect(() => fns.GEOCODE('1 A', 'height')).toThrow(/Unknown field/);
    await expect(fns.GEOCODE('1 A', null)).rejects.toMatchObject({ code: '#N/A', message: expect.stringMatching(/task pane/) });
  });

  it('keeps the key in OfficeRuntime.storage and validates it', async () => {
    const { ctx, store } = load({ key: null });
    await expect(ctx.MolluskExcel.setKey('bad')).rejects.toThrow(/does not look like/);
    await ctx.MolluskExcel.setKey(' mgk_live_xyz987 ');
    expect(store.get('mollusk_api_key')).toBe('mgk_live_xyz987');
    await ctx.MolluskExcel.clearKey();
    expect(store.size).toBe(0);
  });
});
