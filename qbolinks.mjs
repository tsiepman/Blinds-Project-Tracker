// Clear the QuickBooks item link off D-Tools catalog products.
//
// Why this exists
// ---------------
// When SI creates an item in QuickBooks it writes the QuickBooks item name back onto the
// D-Tools product. That is the link: SI uses it to decide a product is already in
// QuickBooks and must be updated rather than created.
//
// The 463-product item build on 13 Dec 2026 ran against the QuickBooks SANDBOX, plus five
// products linked earlier by single-item tests. Those links point at items in a company
// that is about to be replaced. If SI is pointed at the live company while they are still
// there, it will believe the catalog is already linked and skip or misdirect the build.
//
// So: clear every link BEFORE switching SI to the live company, and never after.
//
// What it does NOT do
// -------------------
// It only ever blanks a value. It never writes one. There is no mode that sets a link.
//
// Finding the field
// -----------------
// SI's product export calls the column "Accounting Item Name". The API field name is not
// documented anywhere we control, and D-Tools answers 200 to a publish whether or not it
// applied the change -- that is what made the CustomField5 work take an afternoon. So this
// script does not guess. It scans the live catalog for every field whose name looks like
// an accounting link, reports how many products carry a value and shows examples, and
// refuses to write unless exactly one candidate is carrying values (or QBO_LINK_FIELD
// names one outright).
//
// Usage
//   node qbolinks.mjs --dry-run      report only: which field, how many products, examples
//   node qbolinks.mjs                clear it
//   QBO_LINK_LIMIT=1 node qbolinks.mjs    clear one, then look at that product in SI
//
// Prove the first one by hand. Open the product in SI and confirm Accounting Item Name is
// empty. Remember the inbound poll: SI consumes catalog messages every 4 hours, so a
// published change is not visible until that runs. Force it from Manage Integrations ->
// Automation (Integration to SI) -> "Run Integration to SI automated messages".

import { DTools, catalogVendors } from './dtools.mjs';

const CHUNK = 250;

const dryRun = process.argv.includes('--dry-run');

// Anything that could plausibly be the QuickBooks link. Deliberately wide -- the point is
// to see what is really there, not to confirm a guess.
const CANDIDATE = /account|quickbook|\bqb\b|qbo/i;

async function main() {
  const si = new DTools(process.env.DTOOLS_API_KEY);

  const catalogs = (await si.listCatalogs()).Catalogs;
  const cat = await catalogVendors(si, catalogs);
  console.log(`Catalog: ${cat.size} products`);

  // ---- discovery -------------------------------------------------------------------
  // Every field name on every product, not a sample. A field that only a handful of
  // products carry is exactly the one we are looking for, so sampling would miss it.
  const fields = new Map();                 // field name -> { set: n, examples: [] }
  for (const v of cat.values()) {
    const p = v.full;
    if (!p) continue;
    for (const [k, raw] of Object.entries(p)) {
      if (!CANDIDATE.test(k)) continue;
      const val = String(raw ?? '').trim();
      if (!fields.has(k)) fields.set(k, { set: 0, examples: [] });
      if (!val) continue;
      const f = fields.get(k);
      f.set++;
      if (f.examples.length < 8) f.examples.push(`${p.Model} = ${val}`);
    }
  }

  if (!fields.size) {
    console.log('\nNo field on a catalog product looks like a QuickBooks link. ' +
      'Nothing to clear, and nothing to report -- check the SI export column name.');
    return;
  }

  console.log('\nfields that could be the QuickBooks link:');
  for (const [name, f] of [...fields].sort((a, b) => b[1].set - a[1].set)) {
    console.log(`  ${name}: ${f.set} product${f.set === 1 ? '' : 's'} carry a value`);
    for (const e of f.examples) console.log(`      ${e}`);
  }

  // ---- pick the field ----------------------------------------------------------------
  const named = String(process.env.QBO_LINK_FIELD || '').trim();
  const carrying = [...fields].filter(([, f]) => f.set > 0).map(([name]) => name);

  let field;
  if (named) {
    if (!fields.has(named)) {
      console.log(`\nQBO_LINK_FIELD is "${named}" but no product has that field. Stopping ` +
        'rather than publishing a field name D-Tools will silently ignore.');
      return;
    }
    field = named;
  } else if (carrying.length === 1) {
    field = carrying[0];
  } else if (carrying.length === 0) {
    console.log('\nNo product carries a value in any of those fields. Nothing to clear.');
    return;
  } else {
    console.log(`\n${carrying.length} fields carry values (${carrying.join(', ')}). ` +
      'Which one is the QuickBooks link is a judgement call, so this script will not ' +
      'choose. Set QBO_LINK_FIELD to the right one and run again.');
    return;
  }
  console.log(`\nclearing: ${field}`);

  // ---- build the batch ---------------------------------------------------------------
  // Discontinued products are included. Product Explorer hides them, but the link is what
  // SI reads when it decides create-or-update, and a hidden product with a stale link is
  // just a stale link nobody can see.
  const send = [];
  for (const v of cat.values()) {
    const p = v.full;
    if (!p) continue;
    if (!String(p[field] ?? '').trim()) continue;
    send.push({ ...p, [field]: '' });
  }

  console.log(`${send.length} product${send.length === 1 ? '' : 's'} to clear`);
  if (!send.length) { console.log('Nothing to send.'); return; }

  const limit = Number(process.env.QBO_LINK_LIMIT) || 0;
  const batch = limit ? send.slice(0, limit) : send;
  if (limit) console.log(`(QBO_LINK_LIMIT=${limit} — only the first ${batch.length} will be sent)`);

  for (const p of batch.slice(0, 5)) console.log(`    ${p.Model}`);
  if (batch.length > 5) console.log(`    … and ${batch.length - 5} more`);

  if (dryRun) { console.log('\n--dry-run: nothing sent to D-Tools.'); return; }

  let sent = 0;
  for (let i = 0; i < batch.length; i += CHUNK) {
    const part = batch.slice(i, i + CHUNK);
    const reply = await si.publishCatalog({
      Name: 'QuickBooks link clear',
      Description: `${field} blanked before the live QuickBooks cutover`,
      IsMetric: false,
      TotalProductsCount: part.length,
      Products: part,
    });
    sent += part.length;
    console.log(`  published ${sent}/${batch.length}  ${JSON.stringify(reply)}`);
  }

  console.log(`\nPublished ${sent}. "Product catalog published successfully" means D-Tools ` +
    'accepted the message, NOT that SI has applied it. SI polls every 4 hours — force it ' +
    'from Manage Integrations → Automation (Integration to SI), then re-export the ' +
    'products and confirm the column is empty.');
}

main().catch(e => { console.error(e); process.exit(1); });
