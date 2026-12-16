// Offline checks of the host manifests. It does not replace Microsoft's
// validator (npx office-addin-manifest validate), which needs the network.
import { readFileSync } from 'node:fs';
import { XMLValidator, XMLParser } from 'fast-xml-parser';
import vm from 'node:vm';

const read = (p) => readFileSync(new URL(`../${p}`, import.meta.url), 'utf8');
const fail = (m) => { console.error(`FAIL ${m}`); process.exitCode = 1; };

// Excel manifest: well-formed, https URLs on the API's origin only, files exist.
const xml = read('excel/manifest.xml');
const v = XMLValidator.validate(xml);
if (v !== true) fail(`manifest.xml is not well-formed: ${JSON.stringify(v.err)}`);
const urls = [...xml.matchAll(/DefaultValue="(https?:[^"]+)"/g)].map((m) => m[1]);
for (const u of urls) {
  if (!u.startsWith('https://')) fail(`not https: ${u}`);
  const base = 'https://geocoder.mollusk.io/integrations/excel/';
  if (u.startsWith(base)) {
    const file = u.slice(base.length);
    const local = file.startsWith('assets/') ? `excel/${file}` : `excel/src/${file}`;
    try { readFileSync(new URL(`../${local}`, import.meta.url)); } catch { fail(`${u} has no file ${local}`); }
  } else if (!/^https:\/\/(geocoder|help\.geocoder)\.mollusk\.io\//.test(u + '/')) {
    fail(`URL off the Mollusk hosts: ${u}`);
  }
}
const parsed = new XMLParser({ ignoreAttributes: false }).parse(xml);
const id = parsed.OfficeApp.Id;
if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(id)) fail(`bad Id ${id}`);

// Custom function metadata matches the associate() calls.
const meta = JSON.parse(read('excel/src/functions.json'));
const ids = meta.functions.map((f) => f.id).sort();
const associated = [...read('excel/src/functions.js').matchAll(/CustomFunctions\.associate\('([A-Z_]+)'/g)].map((m) => m[1]).sort();
if (JSON.stringify(ids) !== JSON.stringify(associated)) fail(`functions.json ids ${ids} != associate() ${associated}`);
for (const f of meta.functions) {
  if (!/^[A-Z][A-Z0-9_.]*$/.test(f.name)) fail(`function name ${f.name}`);
  let optionalSeen = false;
  for (const p of f.parameters) {
    if (optionalSeen && !p.optional) fail(`${f.id}: required parameter ${p.name} after an optional one`);
    if (p.optional) optionalSeen = true;
  }
}

// Apps Script: the sidebar's script parses, and custom functions carry @customfunction.
const sidebar = read('google-sheets/src/Sidebar.html');
const script = sidebar.match(/<script>([\s\S]*?)<\/script>/)[1];
try { new vm.Script(script, { filename: 'Sidebar.html' }); } catch (e) { fail(`Sidebar.html script: ${e.message}`); }
const fns = read('google-sheets/src/Functions.js');
for (const name of ['MOLLUSK_GEOCODE', 'MOLLUSK_REVERSE']) {
  const re = new RegExp(`@customfunction\\s*\\*/\\s*function ${name}\\(`);
  if (!re.test(fns)) fail(`${name} lacks @customfunction`);
}
const taskpane = read('excel/src/taskpane.html');
for (const s of ['core.js', 'client.js', 'functions.js', 'taskpane.js']) if (!taskpane.includes(`src="${s}"`)) fail(`taskpane.html does not load ${s}`);
if (!process.exitCode) console.log(`manifests ok (${urls.length} URLs, ${ids.length} Excel functions)`);
