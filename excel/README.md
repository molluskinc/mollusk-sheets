# Mollusk Geocoder for Excel

An Office add-in for Excel (Windows, Mac, Excel on the web):

- `=MOLLUSK.GEOCODE(address, [fields])`: latitude and longitude of a US address, as a one-row array that
  spills to the right. Cells recalculated together are gathered into bulk calls (up to 1,000 a call).
- `=MOLLUSK.REVERSE(lat, lng, [fields])`: the address at a coordinate.
- **Data > Geocoder** opens a task pane: save the API key, and geocode a selected column (or find addresses for
  two columns, latitude then longitude) through the bulk endpoint, paced by the key's rate, with progress.

`fields` works as in the Google Sheets add-on: `lat`, `lon`, `formatted`, `code`, `accuracy`, `confidence`,
`county_fips`, `parcel_id`, `mollusk_parcel_id`, `distance_m`, `notes`, `h3`. The task pane's geocode columns are
Latitude, Longitude, Matched address, Match code, Accuracy, Confidence and, last, H3 cell.

The key is kept with `OfficeRuntime.storage` (per user and device, for this add-in; never in the workbook).
Answers are cached in memory for the session (up to 6 hours).

## How it is built

- **Add-in only manifest** (`manifest.xml`, XML) with a **shared runtime**: the custom functions run in the task
  pane's page, so they share the key and the cache. Requirement set `SharedRuntime 1.1`.
- Plain JavaScript, no bundler: `src/core.js` (copied from `../shared/mollusk-core.js`), `src/client.js`
  (async API client, cell batching, column jobs), `src/functions.js` (+ `functions.json` metadata written by
  hand), `src/taskpane.html|js|css`.
- **Hosting**: every file must be served from `https://geocoder.mollusk.io/addins/excel/`, i.e. the
  API's own origin. The API sends no CORS headers, so the add-in's `fetch` calls work only same-origin. Serving
  it from another host would need CORS on the API first. The site serves a copy of `src/` and `assets/` from
  `web/addins/excel/` in molluskinc/mollusk-geocoder (PR #538), with a content policy that lets only that path
  load Office.js and be framed by Office. After changing files here, copy them there again.

## Develop

```bash
npm ci && npm test       # at the repository root: unit tests of core, client and functions.js in Node
```

To try it in Excel before hosting, serve `excel/src` and `excel/assets` over HTTPS from the API origin (or a
local dev origin with CORS added on a dev copy of the API), point the manifest URLs there, and sideload:

- Excel on the web: **Home > Add-ins > More Add-ins > Upload My Add-in** and choose `manifest.xml`.
- Windows/Mac: `npx office-addin-debugging start manifest.xml desktop` (from `office-addin-debugging`), or a
  shared folder catalog.

Validate the manifest with Microsoft's tool before any submission (`npx office-addin-manifest validate
manifest.xml`); CI runs only offline checks (`npm run check-manifests`).

## AppSource / Partner Center submission checklist (owner)

Nothing has been submitted. All of this is done by the owner.

1. **Host the files** at `https://geocoder.mollusk.io/addins/excel/` (taskpane.html, core.js, client.js,
   functions.js, functions.json, taskpane.js, taskpane.css, assets/*). HTTPS with a valid certificate; no
   redirects on these URLs.
2. **Replace the placeholder icons** in `assets/` (16, 32, 64, 80, 128 px; the 128 px one is the store icon)
   with brand icons; keep the file names or update the manifest.
3. **Validate** the manifest: `npx office-addin-manifest validate manifest.xml` (must pass), and test on Excel
   on the web, Windows and Mac: custom functions, task pane, a column job, a bad key, a NO_MATCH address.
4. **Partner Center account**: enroll the Mollusk, Inc. organization in the Microsoft AI Cloud Partner Program
   (Partner Center), with a verified publisher (company verification; Mollusk, Inc., Ohio).
5. **New offer > Office add-in** in Partner Center (Marketplace offers):
   - Upload `manifest.xml`.
   - Listing: name, short and long description (self-service; no offers of manual work, no data-source names,
     no claims about other providers), at least one screenshot (1366x768), the 128 px icon, a video optional.
   - Links: privacy policy and terms of use from the shared Mollusk legal set (today
     `https://geocoder.mollusk.io/legal/privacy` and `/legal/terms`; confirm the canonical URLs with interface),
     support `https://help.geocoder.mollusk.io`.
   - **Testing notes for the validation team**: the add-in needs an API key. Give them a *test* key
     (`mgk_test_...`, answers from sample data, never counted) and sample inputs such as
     `10 Main St, Springfield, ZZ 00001`. Enter it in the notes field only, never in the repository.
   - Mark that the add-in requires an account with an additional service (Mollusk Geocoder) and where to get one.
   - Availability: all markets where we sell, or US only.
6. **Submit** for certification (Microsoft policy 1120.3 etc.; usual turnaround a few business days). Fix and
   resubmit on any failure report.
7. After it is live: a manifest change (new URL, new permission) needs a new submission; changes to the hosted
   JS/HTML do not, but keep them backward compatible.
