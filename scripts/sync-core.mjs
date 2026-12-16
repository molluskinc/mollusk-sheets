// Copies shared/mollusk-core.js into each host folder. With --check, fails if a copy differs.
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const source = readFileSync(join(root, 'shared/mollusk-core.js'), 'utf8');
const targets = ['google-sheets/src/Core.js', 'excel/src/core.js'];
const check = process.argv.includes('--check');
let stale = 0;
for (const t of targets) {
  const path = join(root, t);
  let current = null;
  try { current = readFileSync(path, 'utf8'); } catch { /* missing */ }
  if (current === source) continue;
  if (check) { console.error(`${t} differs from shared/mollusk-core.js; run npm run sync-core`); stale++; }
  else { writeFileSync(path, source); console.log(`wrote ${t}`); }
}
process.exit(stale ? 1 : 0);
