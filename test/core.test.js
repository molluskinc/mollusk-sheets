import { describe, it, expect } from 'vitest';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const C = require('../shared/mollusk-core.js');

const ok = { code: 'OK', accuracy: 'rooftop', lat: 30.0002, lon: -139.999, confidence: 0.95, h3: '8f364267116ab00', address: { formatted: '10 Main St, Springfield, ZZ 00001' }, notes: ['zip_corrected'] };
const noMatch = { code: 'NO_MATCH', confidence: 0 };

describe('normalizeAddress', () => {
  it('trims and collapses whitespace', () => {
    expect(C.normalizeAddress('  10  Main\tSt,\n Springfield ')).toBe('10 Main St, Springfield');
  });
  it('treats non-text as blank and keeps numbers (a bare ZIP)', () => {
    expect(C.normalizeAddress(null)).toBe('');
    expect(C.normalizeAddress(undefined)).toBe('');
    expect(C.normalizeAddress(true)).toBe('');
    expect(C.normalizeAddress(78701)).toBe('78701');
  });
});

describe('parseCoordinate / validPoint', () => {
  it('reads numbers and numeric text only', () => {
    expect(C.parseCoordinate(30.5)).toBe(30.5);
    expect(C.parseCoordinate(' -97.25 ')).toBe(-97.25);
    expect(C.parseCoordinate('.5')).toBe(0.5);
    expect(C.parseCoordinate('30,5')).toBeNaN();
    expect(C.parseCoordinate('1e3')).toBeNaN();
    expect(C.parseCoordinate('')).toBeNaN();
    expect(C.parseCoordinate(Infinity)).toBeNaN();
  });
  it('checks ranges', () => {
    expect(C.validPoint(90, 180)).toBe(true);
    expect(C.validPoint(90.1, 0)).toBe(false);
    expect(C.validPoint(0, -180.5)).toBe(false);
  });
});

describe('keys', () => {
  it('accepts live and test keys, rejects others without echoing them', () => {
    expect(C.validateKey('mgk_live_abc123')).toBeNull();
    expect(C.validateKey(' mgk_test_abc123 ')).toBeNull();
    // Real keys are mgk_live_<base64url payload>.<base64url signature> (owner 2026-12-17: a real key was refused).
    expect(C.validateKey('mgk_live_eyJhIjoiYWNjdF8xIn0.Zm9vYmFyLWJhel9xdXg')).toBeNull();
    expect(C.validateKey('mgk_live_abc.def.ghi')).toMatch(/does not look like/);
    expect(C.validateKey('')).toMatch(/No API key/);
    const msg = C.validateKey('sk_secret_value');
    expect(msg).toMatch(/does not look like/);
    expect(msg).not.toContain('sk_secret_value');
  });
  it('masks keys', () => {
    expect(C.maskKey('mgk_live_0123456789abcd')).toBe('mgk_live_…abcd');
    expect(C.maskKey('short')).toBe('');
  });
  it('puts the key in Authorization only', () => {
    const h = C.requestHeaders(' mgk_test_x1 ');
    expect(h.Authorization).toBe('Bearer mgk_test_x1');
    expect(Object.keys(h).sort()).toEqual(['Accept', 'Authorization', 'Content-Type']);
  });
});

describe('fields and rows', () => {
  it('parses field lists with aliases', () => {
    expect(C.parseFields(undefined, C.DEFAULT_GEOCODE_FIELDS)).toEqual(['lat', 'lon']);
    expect(C.parseFields('Latitude, lng ; address', ['lat'])).toEqual(['lat', 'lon', 'formatted']);
    expect(C.parseFields(['code'], ['lat'])).toEqual(['code']);
    expect(() => C.parseFields('lat,elevation', ['lat'])).toThrow(/Unknown field "elevation"/);
    expect(C.parseFields('lat, lon, H3', ['lat'])).toEqual(['lat', 'lon', 'h3']);
  });
  it('maps a located answer', () => {
    expect(C.answerToRow(ok, ['lat', 'lon', 'formatted', 'code', 'accuracy', 'confidence', 'notes']))
      .toEqual([30.0002, -139.999, '10 Main St, Springfield, ZZ 00001', 'OK', 'rooftop', 0.95, 'zip_corrected']);
    expect(C.answerToRow(ok, ['lat', 'lon', 'h3'])).toEqual([30.0002, -139.999, '8f364267116ab00']);
  });
  it('gives h3 only with a point', () => {
    expect(C.answerToRow(noMatch, ['code', 'h3'])).toEqual(['NO_MATCH', '']);
    expect(C.answerToRow({ code: 'APPROXIMATE', confidence: 0.5 }, ['code', 'h3'])).toEqual(['APPROXIMATE', '']);
    expect(C.FIELD_LABELS.h3).toBe('H3 cell');
  });
  it('adds new bulk columns only at the end', () => {
    expect(C.BULK_GEOCODE_FIELDS).toEqual(['lat', 'lon', 'formatted', 'code', 'accuracy', 'confidence', 'h3']);
    expect(C.BULK_REVERSE_FIELDS).toEqual(['formatted', 'code', 'accuracy', 'distance_m']);
  });
  it('puts the code first when there is no point and code is not asked for', () => {
    expect(C.answerToRow(noMatch, ['lat', 'lon'])).toEqual(['NO_MATCH', '']);
    expect(C.answerToRow(noMatch, ['lat', 'code'])).toEqual(['', 'NO_MATCH']);
    expect(C.answerToRow({ code: 'AMBIGUOUS', confidence: 0, address: { formatted: 'x' } }, ['formatted'])).toEqual(['AMBIGUOUS']);
  });
  it('does not treat APPROXIMATE without coordinates as located', () => {
    expect(C.isLocated({ code: 'APPROXIMATE', lat: 1, lon: 2 })).toBe(true);
    expect(C.isLocated({ code: 'APPROXIMATE' })).toBe(false);
  });
  it('compacts answers for the cache', () => {
    const c = C.compactAnswer(Object.assign({ index: 3, id: 'x', corrections: [], candidates: [] }, ok));
    expect(c).toEqual({ code: 'OK', accuracy: 'rooftop', lat: 30.0002, lon: -139.999, confidence: 0.95, h3: '8f364267116ab00', notes: ['zip_corrected'], address: { formatted: ok.address.formatted } });
    expect(C.answerToRow(c, ['lat', 'formatted', 'h3'])).toEqual([30.0002, ok.address.formatted, '8f364267116ab00']);
  });
  it('does not reuse answers cached before h3 (their keys changed)', () => {
    expect(C.geocodeCacheMaterial('10 Main St')).toBe('g2|10 main st');
    expect(C.reverseCacheMaterial(30, -97)).toBe('r2|30.000000,-97.000000');
  });
});

describe('rate pacing', () => {
  it('sizes chunks at two seconds of the rate, within 1..1000', () => {
    expect(C.chunkSizeForRate(20)).toBe(40);
    expect(C.chunkSizeForRate(5000)).toBe(1000);
    expect(C.chunkSizeForRate(0.2)).toBe(1);
    expect(C.chunkSizeForRate(null)).toBe(C.DEFAULT_RATE * 2);
  });
  it('waits items / rate seconds', () => {
    expect(C.paceSeconds(40, 20)).toBe(2);
    expect(C.paceSeconds(10, null)).toBe(10 / C.DEFAULT_RATE);
  });
});

describe('planGeocodeRequests', () => {
  it('skips blanks and too-long text, dedupes case-insensitively, keeps positions', () => {
    const long = 'x'.repeat(513);
    const p = C.planGeocodeRequests(['10 Main St', '', '10  MAIN st', long, '20 Oak Ave']);
    expect(p.skipped).toEqual({ 1: 'BLANK', 3: 'TOO_LONG' });
    expect(p.unique.map((u) => u.address)).toEqual(['10 Main St', '20 Oak Ave']);
    expect(p.positions['10 main st']).toEqual([0, 2]);
    expect(p.bodies).toEqual([{ addresses: [{ id: '0', address: '10 Main St' }, { id: '1', address: '20 Oak Ave' }] }]);
  });
  it('counts multi-byte text by UTF-8 bytes', () => {
    const p = C.planGeocodeRequests(['é'.repeat(257)]); // 514 bytes
    expect(p.skipped[0]).toBe('TOO_LONG');
    expect(C.utf8Length('🏠')).toBe(4);
  });
  it('splits into bodies of at most maxItems and 1,000', () => {
    const many = Array.from({ length: 2500 }, (_, i) => `${i} Main St`);
    expect(C.planGeocodeRequests(many).bodies.map((b) => b.addresses.length)).toEqual([1000, 1000, 500]);
    expect(C.planGeocodeRequests(many.slice(0, 25), 10).bodies.map((b) => b.addresses.length)).toEqual([10, 10, 5]);
  });
});

describe('planReverseRequests', () => {
  it('skips blanks and bad points, dedupes to 6 decimals', () => {
    const p = C.planReverseRequests([[30, -97], ['', ''], ['30.0000001', '-97'], [95, 0], ['abc', 1]]);
    expect(p.skipped).toEqual({ 1: 'BLANK', 3: 'BAD_COORDINATE', 4: 'BAD_COORDINATE' });
    expect(p.unique).toHaveLength(1);
    expect(p.positions[p.unique[0].key]).toEqual([0, 2]);
    expect(p.bodies[0].points[0]).toEqual({ id: '0', lat: 30, lon: -97 });
  });
});

describe('readBulkResults', () => {
  it('orders by index and marks retryable errors', () => {
    const r = C.readBulkResults({ results: [
      { index: 1, id: '1', error: { code: 'not_answered', message: 'again' } },
      Object.assign({ index: 0, id: '0' }, ok),
      { index: 2, id: '2', error: { code: 'bad_request', message: 'no' } }
    ] }, 4);
    expect(r[0].answer.code).toBe('OK');
    expect(r[1]).toEqual({ error: { code: 'not_answered', message: 'again' }, retry: true });
    expect(r[2].retry).toBe(false);
    expect(r[3].error.code).toBe('not_answered'); // missing result
  });
  it('rejects a body that is not a bulk result', () => {
    expect(() => C.readBulkResults({ result: ok }, 1)).toThrow();
  });
});

describe('classifyError', () => {
  const body = (code) => JSON.stringify({ error: { code, message: 'm', request_id: 'r' } });
  it('waits on 429 with Retry-After', () => {
    expect(C.classifyError(429, body('rate_limited'), { 'retry-after': '3' })).toMatchObject({ action: 'wait', retryAfter: 3, code: 'rate_limited' });
  });
  it('waits 60 s on not_ready without a header', () => {
    expect(C.classifyError(503, body('not_ready'), {})).toMatchObject({ action: 'wait', retryAfter: 60 });
  });
  it('stops on not_available, key and quota errors', () => {
    expect(C.classifyError(503, body('not_available'), {}).action).toBe('stop');
    expect(C.classifyError(401, body('invalid_key'), {})).toMatchObject({ action: 'stop', message: expect.stringMatching(/not accepted/) });
    expect(C.classifyError(402, body('quota_exceeded'), {}).action).toBe('stop');
    expect(C.classifyError(403, body('key_revoked'), {}).code).toBe('key_revoked');
  });
  it('retries a load-balancer 502 whose body is not JSON', () => {
    expect(C.classifyError(502, '<html>bad gateway</html>', {})).toMatchObject({ action: 'retry', code: 'internal' });
  });
  it('falls back to the server message for an unknown code', () => {
    expect(C.classifyError(418, JSON.stringify({ error: { code: 'teapot', message: 'short and stout', request_id: 'r' } }), {}).message).toBe('short and stout');
  });
  it('reads headers case-insensitively, arrays too', () => {
    expect(C.rateFromHeaders({ 'x-ratelimit-limit': ['25'] })).toBe(25);
    expect(C.quotaRemainingFromHeaders({ 'X-Quota-Remaining': '0' })).toBe(0);
    expect(C.rateFromHeaders({})).toBeNull();
  });
});

describe('ranges', () => {
  it('flattens a 2-D range row by row', () => {
    expect(C.flattenInput([['a'], ['b']])).toEqual({ values: ['a', 'b'], rows: 2, cols: 1, isRange: true });
    expect(C.flattenInput('a')).toEqual({ values: ['a'], rows: 1, cols: 1, isRange: false });
  });
  it('pairs coordinate ranges and refuses unequal sizes', () => {
    expect(C.pairCoordinates([[1], [2]], [[3], [4]]).points).toEqual([[1, 3], [2, 4]]);
    expect(() => C.pairCoordinates([[1], [2]], [[3]])).toThrow(/same size/);
  });
});
