// Read-only check of the QuickBooks item list against qbo-batch.csv.
//
// Why this exists
// ---------------
// The item build runs in three SI batches (QBO-INV, QBO-NON, QBO-SVC) and each batch is
// a dialog with an Item Type dropdown. QuickBooks item type is ONE WAY: once an item is
// Inventory it can never become Non-inventory, Service or Bundle -- those options grey
// out, even at quantity zero with no transactions. So a batch run with the wrong type
// selected cannot be undone, only abandoned and rebuilt under a different name.
//
// SI also has no duplicate guard we can rely on. The AccountingItemName field it is
// supposed to write back is not a documented API name (see qbolinks.mjs), so the marker
// script cannot tell which products are already linked. Shipping Charges proved that on
// 24 Dec 2026: it existed already and SI built a second one.
//
// This script reads. It never writes to QuickBooks -- there is no POST in it at all. The
// only write anywhere in the run is Intuit's rotating refresh token being saved back to
// the SharePoint SyncConfig list, which qbo.mjs does on every refresh and which has to
// happen or the next run cannot authenticate.
//
// What it reports
//   - the company it is actually connected to, before anything else
//   - every item in QuickBooks, counted by type
//   - duplicates: two items sharing a name, or sharing a SKU
//   - WRONG TYPE: an item whose type does not match its tag in qbo-batch.csv.
//     Inventory-when-it-should-not-be is called out separately, because that one is
//     permanent and the others are not.
//   - still to create: rows on the list with no item in QuickBooks
//   - not on the list: items in QuickBooks that qbo-batch.csv does not mention
//
// Usage
//   node qbocheck.mjs              the report
//   node qbocheck.mjs --csv        also write qbo-check.csv, one row per difference
//
// Matching
//   SI names the QuickBooks item after the D-Tools Model, so Name is the join. SKU is a
//   fallback: SI strips spaces and hyphens out of it but keeps dots and slashes, so it
//   is compared with everything non-alphanumeric removed.

import { readFileSync, writeFileSync } from 'node:fs';
import { Graph } from './graph.mjs';
import { Qbo, sharePointTokenStore, ReauthorizeNeeded } from './qbo.mjs';

const DECISIONS = new URL('./qbo-batch.csv', import.meta.url);
const OUT = new URL('./qbo-check.csv', import.meta.url);

const writeCsv = process.argv.includes('--csv');

// What each tag means in QuickBooks. The API spells the types differently from the UI.
const WANT = {
  'QBO-INV': { type: 'Inventory', ui: 'Inventory' },
  'QBO-NON': { type: 'NonInventory', ui: 'Non-inventory' },
  'QBO-SVC': { type: 'Service', ui: 'Service' },
};

// Name match: whitespace collapsed, case ignored. Seven models carry double spaces in SI
// and a spreadsheet round-trip does not reliably preserve those.
const nameKey = s => String(s ?? '').replace(/\s+/g, ' ').trim().toUpperCase();
// SKU match: SI drops spaces and hyphens when it builds the SKU, so drop everything that
// is not a letter or a digit and compare what is left.
const skuKey = s => String(s ?? '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();

/* A CSV reader that handles quoted fields. The list has models with commas, inches as
   double quotes, and at least one with both -- a split on commas mangles them. */
function parseCsv(text) {
  const rows = [];
  let row = [], field = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else quoted = false; }
      else field += c;
    } else if (c === '"') quoted = true;
    else if (c === ',') { row.push(field); field = ''; }
    else if (c === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (c !== '\r') field += c;
  }
  if (field || row.length) { row.push(field); rows.push(row); }
  return rows.filter(r => r.some(f => f.trim()));
}

function loadDecisions() {
  const rows = parseCsv(readFileSync(DECISIONS, 'utf8'));
  const head = rows.shift().map(h => h.trim().toLowerCase());
  const iModel = head.indexOf('model'), iTag = head.indexOf('tag');
  if (iModel < 0 || iTag < 0) throw new Error('qbo-batch.csv needs Model and Tag columns.');
  const out = [];
  for (const r of rows) {
    const model = (r[iModel] ?? '').trim();
    const tag = (r[iTag] ?? '').trim().toUpperCase();
    if (!model || !WANT[tag]) continue;
    out.push({ model, tag });
  }
  return out;
}

function csvCell(v) {
  const s = String(v ?? '');
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

async function main() {
  const graph = new Graph({
    tenantId: process.env.AZURE_TENANT_ID,
    clientId: process.env.AZURE_CLIENT_ID,
    clientSecret: process.env.AZURE_CLIENT_SECRET,
  });
  const qbo = new Qbo({
    clientId: process.env.QBO_CLIENT_ID,
    clientSecret: process.env.QBO_CLIENT_SECRET,
    environment: process.env.QBO_ENV || 'production',
    store: sharePointTokenStore(graph),
  });

  // Say which books these are before printing a single number about them. A report that
  // looks clean because it was run against the sandbox is worse than no report.
  const who = await qbo.whoami();
  console.log(`Connected to: ${who.name || who.legalName || '(unnamed)'}  [${who.environment}]`);
  if (who.environment !== 'production') {
    console.log('  NOTE: this is not the production company. Set QBO_ENV=production to check the real books.');
  }
  console.log('');

  const items = await qbo.items();
  const live = items.filter(i => i.Active !== false);
  const inactive = items.length - live.length;

  const byType = {};
  for (const i of live) byType[i.Type] = (byType[i.Type] || 0) + 1;
  console.log(`QuickBooks items: ${live.length} active` + (inactive ? `, ${inactive} inactive (ignored below)` : ''));
  for (const [t, n] of Object.entries(byType).sort((a, b) => b[1] - a[1])) console.log(`    ${t}: ${n}`);
  console.log('');

  // ---- duplicates --------------------------------------------------------------------
  // Two passes, because SI can collide on either. A repeated name is the obvious one; a
  // repeated SKU under two different names is the one that gets missed.
  const diffs = [];
  for (const [label, keyOf] of [['name', i => nameKey(i.Name)], ['SKU', i => skuKey(i.Sku)]]) {
    const groups = new Map();
    for (const i of live) {
      const k = keyOf(i);
      if (!k) continue;
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(i);
    }
    const dupes = [...groups.values()].filter(g => g.length > 1);
    if (!dupes.length) { console.log(`No duplicate ${label}s.`); continue; }
    console.log(`DUPLICATE ${label.toUpperCase()}S — ${dupes.length}:`);
    for (const g of dupes) {
      console.log(`  ${g[0].Name}`);
      for (const i of g) {
        // Created time is the thing that settles "which one is mine" -- an item built by a
        // project transfer and one built by the item batch look identical in the list.
        const made = (i.MetaData?.CreateTime || '').slice(0, 16).replace('T', ' ');
        const parent = i.ParentRef?.name ? `  under ${i.ParentRef.name}` : '';
        console.log(`      id ${i.Id}  type ${i.Type}  sku ${i.Sku || '(none)'}  made ${made || '?'}${parent}`);
        diffs.push({ issue: `duplicate ${label}`, model: i.Name, sku: i.Sku || '', qboType: i.Type, wantType: '', id: i.Id });
      }
    }
  }
  console.log('');

  // ---- the list against QuickBooks ----------------------------------------------------
  const byName = new Map(), bySku = new Map();
  for (const i of live) {
    const n = nameKey(i.Name); if (n && !byName.has(n)) byName.set(n, i);
    const s = skuKey(i.Sku);   if (s && !bySku.has(s)) bySku.set(s, i);
  }

  const decisions = loadDecisions();
  const tally = {};
  for (const t of Object.keys(WANT)) tally[t] = { listed: 0, found: 0, missing: 0, wrong: 0 };

  const missing = [], wrongType = [], stuck = [];
  const seen = new Set();

  for (const { model, tag } of decisions) {
    const t = tally[tag];
    t.listed++;
    const item = byName.get(nameKey(model)) || bySku.get(skuKey(model));
    if (!item) { t.missing++; missing.push({ model, tag }); diffs.push({ issue: 'not created', model, sku: '', qboType: '', wantType: WANT[tag].ui, id: '' }); continue; }
    seen.add(item.Id);
    t.found++;
    if (item.Type !== WANT[tag].type) {
      t.wrong++;
      const row = { model, tag, is: item.Type, want: WANT[tag].ui, id: item.Id, sku: item.Sku || '' };
      // Inventory cannot be demoted. Everything else can still be put right in QuickBooks.
      (item.Type === 'Inventory' ? stuck : wrongType).push(row);
      diffs.push({ issue: item.Type === 'Inventory' ? 'WRONG TYPE — permanent' : 'wrong type', model, sku: item.Sku || '', qboType: item.Type, wantType: WANT[tag].ui, id: item.Id });
    }
  }

  console.log('Against qbo-batch.csv:');
  for (const [tag, t] of Object.entries(tally)) {
    console.log(`  ${tag}  listed ${t.listed}  in QuickBooks ${t.found}  still to create ${t.missing}  wrong type ${t.wrong}`);
  }
  console.log('');

  if (stuck.length) {
    console.log(`PERMANENT — ${stuck.length} item(s) are Inventory but the list says otherwise.`);
    console.log('  Inventory can never be changed to Non-inventory, Service or Bundle. The only');
    console.log('  way out is to make the item inactive and build a replacement under a different');
    console.log('  name, which breaks the SI link. Decide one at a time; do not bulk-fix these.');
    for (const r of stuck) console.log(`      ${r.model}  is Inventory, should be ${r.want}  (id ${r.id})`);
    console.log('');
  }

  if (wrongType.length) {
    console.log(`Wrong type, still fixable — ${wrongType.length}:`);
    for (const r of wrongType) console.log(`      ${r.model}  is ${r.is}, should be ${r.want}  (id ${r.id})`);
    console.log('  Non-inventory and Service can still be changed in QuickBooks. Promoting one to');
    console.log('  Inventory is also allowed, and is also one way.');
    console.log('');
  }

  if (missing.length) {
    console.log(`Still to create — ${missing.length}:`);
    const byTag = {};
    for (const m of missing) (byTag[m.tag] ??= []).push(m.model);
    for (const [tag, models] of Object.entries(byTag)) {
      console.log(`  ${tag} (${models.length}): ${models.slice(0, 15).join(', ')}${models.length > 15 ? `, … and ${models.length - 15} more` : ''}`);
    }
    console.log('');
  }

  // ---- the other direction -------------------------------------------------------------
  // Items in QuickBooks that the list never asked for. Some are legitimate -- the labour
  // items, Hours, Services -- but a product-looking one here means something was created
  // outside the plan, which is how a duplicate starts.
  const extra = live.filter(i => !seen.has(i.Id));
  console.log(`In QuickBooks but not on the list — ${extra.length}:`);
  for (const i of extra.slice(0, 40)) console.log(`      ${i.Name}  (${i.Type})`);
  if (extra.length > 40) console.log(`      … and ${extra.length - 40} more`);
  for (const i of extra) diffs.push({ issue: 'not on the list', model: i.Name, sku: i.Sku || '', qboType: i.Type, wantType: '', id: i.Id });

  if (writeCsv) {
    const head = ['Issue', 'Name', 'SKU', 'Type in QuickBooks', 'Type wanted', 'QuickBooks id'];
    const body = diffs.map(d => [d.issue, d.model, d.sku, d.qboType, d.wantType, d.id].map(csvCell).join(','));
    writeFileSync(OUT, head.join(',') + '\n' + body.join('\n') + '\n', 'utf8');
    console.log(`\nqbo-check.csv written — ${diffs.length} row(s).`);
  }

  console.log('\nRead only: nothing in QuickBooks was changed.');
}

main().catch(e => {
  if (e instanceof ReauthorizeNeeded) {
    console.error('\n' + e.message);
    console.error('Nothing was read. Re-authorise QuickBooks and save the new refresh token to SyncConfig.');
    process.exit(2);
  }
  console.error(e.stack || String(e));
  process.exit(1);
});
