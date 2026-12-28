# Mollusk Geocoder for Google Sheets

An Editor add-on (Apps Script) for Google Sheets:

- `=MOLLUSK_GEOCODE(address, [fields])`: latitude and longitude of a US address (or of each cell of a range).
- `=MOLLUSK_REVERSE(lat, lng, [fields])`: the address at a coordinate (or at each pair of two ranges).
- **Extensions > Mollusk Geocoder > Geocode a column**: a sidebar that geocodes a selected column through the
  bulk endpoint (up to 1,000 rows a call), paced by the key's rate, with a progress bar. Select two columns
  (latitude, longitude) to find addresses instead.
- **Settings (API key)**: each user saves their own key; it is kept in that user's `UserProperties` for the add-on,
  never in the spreadsheet.

`fields` is a comma-separated list of `lat`, `lon`, `formatted`, `code`, `accuracy`, `confidence`,
`county_fips`, `parcel_id`, `mollusk_parcel_id`, `distance_m`, `notes` and `h3` (the H3 cell at resolution 15 of
the point, 15 lower-case hex digits). The sidebar's geocode columns are Latitude, Longitude, Matched address, Match
code, Accuracy, Confidence and, last, H3 cell. A row without a point (NO_MATCH,
AMBIGUOUS, ...) shows its match code in its first cell unless `code` is one of the fields.

Answers are cached for 6 hours per user (`CacheService`), so recalculation and repeated addresses do not spend
records. Each answered address or coordinate is one record of the user's plan; blank cells and text over
512 bytes are not sent.

Show the attribution that the API returns (the sidebar shows it) wherever you show or pass on results.

## Layout

```
google-sheets/
  appsscript.json        manifest: V8, three OAuth scopes, URL allowlist
  .clasp.json.example    copy to .clasp.json with the script ID (not committed)
  src/Core.js            pure logic, copied from ../shared/mollusk-core.js (npm run sync-core)
  src/Api.js             key, cache, UrlFetchApp calls, retries
  src/Functions.js       the custom functions
  src/Code.js            menu, sidebar server functions, column jobs
  src/Sidebar.html       sidebar (settings and column geocoding)
  test/                  Node tests with stand-ins for the Apps Script services
```

## OAuth scopes

Only these three, set explicitly in `appsscript.json`:

| Scope | Why |
| --- | --- |
| `spreadsheets.currentonly` | read the selection and write results in the open spreadsheet only |
| `script.external_request` | call `https://geocoder.mollusk.io` (the only allowlisted URL) |
| `script.container.ui` | show the sidebar and the menu |

All three are *sensitive*, none *restricted*: Google's OAuth verification applies, no security assessment.

## Develop

```bash
npm ci                   # at the repository root
npm test                 # unit tests (Node, no Google services)
# no global install needed: use npx -y @google/clasp ...
npx -y @google/clasp login --no-localhost   # owner's Google account; works on a machine without a browser
cd google-sheets
# once: create the project, then restore our manifest (create overwrites it) and use .clasp.json.example
npx -y @google/clasp create --type sheets --title "Mollusk Geocoder" --rootDir src && git checkout src/appsscript.json
# put the printed script ID into .clasp.json (copy of .clasp.json.example; rootDir "src", so file names in Apps Script are Sidebar, Code, ... without a folder)
npx -y @google/clasp push --force   # uploads src/: appsscript.json, *.js, *.html
```

Then open the bound spreadsheet, reload, and use **Extensions > Mollusk Geocoder**. For a test as an add-on:
Apps Script editor > **Deploy > Test deployments > Editor add-on**.

A test key (`mgk_test_...`) answers from sample data (an invented state ZZ, e.g.
`10 Main St, Springfield, ZZ 00001`) and is never counted.

## Workspace Marketplace submission checklist (owner)

Everything here is done from the owner's Google account; nothing has been submitted.

1. **Google Cloud project**: create a standard GCP project (e.g. `mollusk-sheets-addon`) owned by the Mollusk
   Google Workspace organization. In the Apps Script project, **Project Settings > Google Cloud Platform project**,
   switch to that project's number.
2. **OAuth consent screen** (GCP > APIs & Services > OAuth consent screen):
   - User type **External**; app name "Mollusk Geocoder"; support email; logo (120x120).
   - App domain: home page `https://geocoder.mollusk.io`, privacy policy URL and terms URL from the shared
     Mollusk legal set (today `https://geocoder.mollusk.io/legal/privacy` and `/legal/terms`, which redirect to
     the canonical pages; confirm the final URLs with interface).
   - Authorized domain: `mollusk.io` (verify it in Google Search Console with the owner account).
   - Scopes: exactly the three above.
3. **Privacy policy content**: it must say what the add-on reads (the selected cells and formula inputs), that
   they are sent to the Mollusk API to geocode them, that the API key is stored in the user's Apps Script
   properties, and that nothing else from the user's Google account is read. Confirm the shared policy covers
   this, or add a short add-on section.
4. **OAuth verification**: submit from the consent screen. Google will ask for a YouTube (unlisted) demo video
   showing the consent screen and each scope in use (custom function, sidebar run, settings), and a justification
   per scope (use the table above).
5. **Deployment**: Apps Script editor > **Deploy > New deployment > Add-on**; note the version number.
6. **Enable the Marketplace SDK** in the same GCP project (APIs & Services > Library > "Google Workspace
   Marketplace SDK"), then in **App Configuration**:
   - Visibility **Public** (or **Private** to the Mollusk domain first for a trial).
   - Installation: individual + admin install.
   - App integration: **Sheets add-on**, the Apps Script deployment ID and version.
   - OAuth scopes: the same three (they must match `appsscript.json`).
   - Developer name "Mollusk, Inc.", website, email.
7. **Store listing**: name, short and long description (self-service: no offers of manual work, no data-source
   names, no claims about other providers), category "Productivity" or "Business tools", icons 32x32 and
   128x128, card banner 220x140, at least one 1280x800 screenshot, terms of service URL, privacy policy URL,
   support URL (`https://help.geocoder.mollusk.io`).
8. **Publish** and wait for review (OAuth verification first, then Marketplace review; often several weeks).
9. After approval: keep `appsscript.json` scopes unchanged; a new scope needs a new verification.
