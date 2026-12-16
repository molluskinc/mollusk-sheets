# Mollusk Geocoder spreadsheet integrations

Private until the owner's review. Nothing here is published to the Google Workspace Marketplace or AppSource.

| Folder | What |
| --- | --- |
| [`google-sheets/`](google-sheets/) | Google Sheets Editor add-on (Apps Script, clasp layout): `=MOLLUSK_GEOCODE`, `=MOLLUSK_REVERSE`, a sidebar to geocode a column through the bulk endpoint, per-user key in UserProperties. |
| [`excel/`](excel/) | Excel add-in (Office.js, shared runtime): `=MOLLUSK.GEOCODE`, `=MOLLUSK.REVERSE`, a task pane for column geocoding, key in OfficeRuntime.storage. |
| [`shared/mollusk-core.js`](shared/mollusk-core.js) | The pure logic both use: input cleaning, dedupe, bulk planning, rate pacing, answer-to-row mapping, error handling. Copied into each host by `npm run sync-core`; CI fails if a copy differs. |

Both talk to `https://geocoder.mollusk.io` (`POST /v1/geocode/bulk`, `POST /v1/reverse/bulk`) with the key in
`Authorization: Bearer ...`, never in a URL. Bulk calls are sized at two seconds of the key's rate
(`X-RateLimit-Limit`) and paced so the key is not made to wait; a 429 or 503 waits `Retry-After`; items the API
did not answer in time are sent once more. Each answered item is one record; blanks are never sent, repeated
inputs are sent once, and answers are cached for 6 hours.

```bash
npm ci
npm run ci          # core copies in sync, offline manifest checks, unit tests
MOLLUSK_API_KEY=mgk_test_... node scripts/live-smoke.mjs   # optional: real API, test key only
```

The tests run the Apps Script files and `functions.js` in Node with stand-ins for Google's and Microsoft's
runtimes. They do not replace a run in real Sheets and Excel (see each folder's README).

MIT License, Copyright (c) 2026 Mollusk, Inc.
