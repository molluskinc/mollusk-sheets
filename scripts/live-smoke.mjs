// Calls the real API through the Excel client (the same logic the Sheets
// add-on uses). Without MOLLUSK_API_KEY it only checks that a bad key is
// refused the documented way. With a TEST key (mgk_test_..., answered from
// sample data in state ZZ and never counted) it geocodes and reverse-geocodes.
//   MOLLUSK_API_KEY=mgk_test_... node scripts/live-smoke.mjs
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const Core = require('../excel/src/core.js');
const { Client } = require('../excel/src/client.js');

const key = process.env.MOLLUSK_API_KEY || '';
if (key && !key.startsWith('mgk_test_')) {
  console.error('Use a test key (mgk_test_...): this script must not spend records.');
  process.exit(2);
}
const bad = new Client({ key: 'mgk_test_not_a_real_key', fetch });
const r0 = await bad.answerInputs('geocode', ['10 Main St, Springfield, ZZ 00001'], 10);
if (r0.ok || r0.error.action !== 'stop' || !['invalid_key', 'missing_key'].includes(r0.error.code)) {
  console.error('unexpected answer to a bad key', r0.error);
  process.exit(1);
}
console.log(`bad key refused: ${r0.error.code}`);
if (!key) { console.log('No MOLLUSK_API_KEY: skipped the answered calls.'); process.exit(0); }

const c = new Client({ key, fetch });
const g = await c.answerInputs('geocode', ['10 Main St, Springfield, ZZ 00001', '', '10 main st, springfield, zz 00001'], 10);
if (!g.ok) { console.error(g.error); process.exit(1); }
console.log('geocode', Core.answerToRow(g.outcomes[0].answer, Core.BULK_GEOCODE_FIELDS), 'rate', g.rate, 'sent', g.sentItems);
const r = await c.answerInputs('reverse', [[30.00018, -139.99896]], 10);
if (!r.ok) { console.error(r.error); process.exit(1); }
console.log('reverse', Core.answerToRow(r.outcomes[0].answer, Core.BULK_REVERSE_FIELDS));
console.log('attribution', g.attribution);
