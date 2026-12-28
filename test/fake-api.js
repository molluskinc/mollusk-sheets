// A stand-in for the Mollusk bulk endpoints, used by the host tests.
// Addresses containing "nomatch" answer NO_MATCH; "slow" answer not_answered once.
'use strict';

// A stand-in H3 cell: 15 lower-case hex digits, as the API gives (not a real cell of the point).
function fakeH3(n) {
  return '8f' + Math.abs(Math.round(n)).toString(16).padStart(13, '0');
}

function answerFor(address) {
  if (/nomatch/i.test(address)) return { code: 'NO_MATCH', confidence: 0, notes: ['unknown_city'] };
  let h = 0;
  for (const c of address.toLowerCase()) h = (h * 31 + c.charCodeAt(0)) % 100000;
  return {
    code: 'OK', accuracy: 'rooftop', lat: 30 + h / 1e6, lon: -140 + h / 1e6, confidence: 0.95, h3: fakeH3(h),
    county_fips: '99001', address: { formatted: address.toUpperCase() }, corrections: []
  };
}

function createFakeApi() {
  const api = {
    calls: [],
    queue: [], // forced responses: {status, body, headers}
    rate: 10,
    quota: 5000,
    slowSeen: new Set(),
    handle(url, body, headers) {
      api.calls.push({ url, body, headers });
      if (api.queue.length) return api.queue.shift();
      const auth = headers.Authorization || headers.authorization || '';
      if (!/^Bearer mgk_(live|test)_/.test(auth)) {
        return { status: 401, body: JSON.stringify({ error: { code: 'invalid_key', message: 'bad key', request_id: 'r' } }), headers: {} };
      }
      const items = url.endsWith('/v1/geocode/bulk') ? body.addresses : body.points;
      const results = items.map((it, index) => {
        if (it.address !== undefined) {
          if (/slow/i.test(it.address) && !api.slowSeen.has(it.address)) {
            api.slowSeen.add(it.address);
            return { index, id: it.id, error: { code: 'not_answered', message: 'send again' } };
          }
          return Object.assign({ index, id: it.id }, answerFor(it.address));
        }
        return {
          index, id: it.id, code: 'OK', accuracy: 'nearest_address', lat: it.lat, lon: it.lon, confidence: 1, h3: fakeH3(it.lat * 1e6),
          distance_m: 4.2, address: { formatted: `${it.lat.toFixed(3)} ${it.lon.toFixed(3)} MAIN ST` }, corrections: []
        };
      });
      api.quota -= results.filter((r) => !r.error).length;
      return {
        status: 200,
        body: JSON.stringify({ request_id: 'r', results, data_version: 'test', code_version: '0', attribution: ['Public parcel, building footprint and address data'] }),
        headers: { 'X-RateLimit-Limit': String(api.rate), 'X-Quota-Remaining': String(api.quota) }
      };
    }
  };
  return api;
}

module.exports = { createFakeApi, answerFor };
