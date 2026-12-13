// Marks catalog products for the QuickBooks item build, so they can be selected in one
// go in SI rather than picked out of 3,513 by hand.
//
//   node qbomark.mjs --dry-run    report what would change, write nothing
//   node qbomark.mjs              write the marker
//   node qbomark.mjs --clear      blank the marker again
//
// Why this exists: creating the QuickBooks catalog is Product Explorer -> select ->
// QuickBooks -> Create, and Create is a bulk operation that asks for the income, expense
// and asset accounts once for the whole batch. The only hard part is the selecting. No
// existing field isolates the products we want -- 76 manufacturers, 219 categories, and
// 1,442 products carry a RepairQ SKU while only ~519 have an actual stock record behind
// it. So we write our own marker into a spare custom field and filter Product Explorer on
// that: one filter, one Select All, one Create.
//
// The marker field is "QBO Batch" (Custom Field 5, Text) and it holds:
//
//   QBO-INV   stocked -- has a live RepairQ stock record. Create these as Inventory,
//             with the stocked-product accounts.
//   QBO-NON   quoted or pulled but never stocked. Create these as Non-Inventory, with
//             the non-stock accounts and no asset account.
//
// The account names themselves are deliberately not written here: this repository is
// public. They are in the repository variable QBO_ACCOUNTS, the same place catalog.mjs
// reads them from, and the Create dialog in SI asks for them once per batch anyway.
//
// This script writes QBO-INV only. The QBO-NON set comes from the orders archive and is
// not wired up yet; when it is, it goes in here beside the stocked pass.
//
// Three things make this careful rather than simple, all learned the hard way elsewhere
// in this repo:
//
//   1. A catalog publish writes the WHOLE product record. Each product is therefore sent
//      back exactly as SI published it with only the marker changed -- sending a
//      stripped-down record would blank cost, vendor and labour across the catalog.
//   2. SI Control Panel -> Manage Integrations must have catalog updates enabled. With it
//      off, the call is accepted, answers 200, and silently does nothing. That looks
//      exactly like success. Run with QBO_MARK_LIMIT=1 first and look at the product.
//   3. A RepairQ SKU sitting on more than one product identifies neither. catalogVendors
//      already blanks those, so a shared SKU simply does not get marked -- which is the
//      right answer. They are listed at the end so they can be fixed in the catalog.

import { DTools, catalogVendors } from './dtools.mjs';
import { Graph } from './graph.mjs';

const SITE_HOSTNAME = 'advanceelectronics.sharepoint.com';
const SITE_PATH = '/sites/ART43';
// The RepairQ stock report the Orders page publishes. It is the only statement of what is
// actually held, and the same file catalog.mjs and stockpush.mjs read -- so "stocked"
// means the same thing in all three places.
const STOCK_FILE = 'ARTStock/rq-stock.json';

const MARK_STOCKED = 'QBO-INV';

// Which custom field is the marker. SI calls it Custom Field 5 and labels it "QBO Batch";
// the number SI shows beside a label is not always the number the API uses, so this is an
// environment variable rather than a constant. Change QBO_MARK_FIELD, not the code.
const F_MARK = 'CustomField' + (Number(process.env.QBO_MARK_FIELD) || 5);

// A whole catalog in one POST would be megabytes; SI takes them in messages anyway.
const CHUNK = 250;

const dryRun = process.argv.includes('--dry-run');
const clear = process.argv.includes('--clear');

async function main() {
  const si = new DTools(process.env.DTOOLS_API_KEY);
  const graph = new Graph({
    tenantId: process.env.AZURE_TENANT_ID,
    clientId: process.env.AZURE_CLIENT_ID,
    clientSecret: process.env.AZURE_CLIENT_SECRET,
  });
  await graph.siteId(SITE_HOSTNAME, SITE_PATH);

  // What RepairQ actually holds. Without this file there is no "stocked" to speak of, and
  // marking everything would be worse than marking nothing.
  const rqSkus = new Set();
  let rqAsOf = '';
  const raw = await graph.fileText(STOCK_FILE).catch(() => '');
  if (raw) {
    const file = JSON.parse(raw || '{}');
    rqAsOf = String(file.asOf || '').slice(0, 10);
    for (const r of file.rows ?? []) if (r.sku) rqSkus.add(norm(r.sku));
  }
  if (!rqSkus.size) {
    console.log('No RepairQ stock report on SharePoint — nothing to mark. ' +
      'Load the RQ report on the Orders page first.');
    return;
  }
  console.log(`RepairQ report: ${rqSkus.size} SKUs${rqAsOf ? `, as of ${rqAsOf}` : ''}`);

  const catalogs = (await si.listCatalogs()).Catalogs;
  const cat = await catalogVendors(si, catalogs);
  console.log(`Catalog: ${cat.size} products`);

  const want = clear ? '' : MARK_STOCKED;
  const send = [];
  let stocked = 0, already = 0, skippedDiscontinued = 0;

  for (const v of cat.values()) {
    const p = v.full;
    if (!p) continue;
    // Product Explorer hides discontinued products, so marking one would inflate the
    // count against a filter that can never show it.
    if (p.Discontinued) { if (v.rq && rqSkus.has(norm(v.rq))) skippedDiscontinued++; continue; }

    const isStocked = !!(v.rq && rqSkus.has(norm(v.rq)));
    const current = String(p[F_MARK] ?? '').trim();

    if (clear) {
      // --clear only takes back what this script wrote. A value somebody typed by hand
      // stays, because blanking it would be a silent edit nobody asked for.
      if (current !== MARK_STOCKED) continue;
      send.push({ ...p, [F_MARK]: '' });
      continue;
    }

    if (!isStocked) {
      // A product that has left RepairQ since the last run must lose its marker, or the
      // filter keeps returning a set that no longer matches the stock report.
      if (current === MARK_STOCKED) send.push({ ...p, [F_MARK]: '' });
      continue;
    }
    stocked++;
    if (current === want) { already++; continue; }
    send.push({ ...p, [F_MARK]: want });
  }

  if (clear) console.log(`\nclear: ${send.length} products still carry ${MARK_STOCKED}`);
  else console.log(`\nstocked products in the catalog: ${stocked}` +
    `  already marked: ${already}  to write: ${send.length}` +
    (skippedDiscontinued ? `  (${skippedDiscontinued} stocked but discontinued, left alone)` : ''));

  const shared = cat.sharedRq ?? [];
  if (shared.length) {
    console.log(`\n  ${shared.length} RepairQ SKU${shared.length === 1 ? '' : 's'} sit on more than one ` +
      'product, so those products cannot be identified and are NOT marked:');
    for (const s of shared.slice(0, 15)) {
      console.log(`    ${s.sku}  ${s.models.slice(0, 4).join(' · ')}` +
        `${s.models.length > 4 ? ` · +${s.models.length - 4} more` : ''}`);
    }
    console.log('  Each line is one catalog edit — leave the SKU on the product it belongs to.');
  }

  if (!send.length) { console.log('\nNothing to send.'); return; }

  // A limit for the first real run: QBO_MARK_LIMIT=1, look at that product in SI, then
  // take the limit off. This is the only way to tell an applied write from an ignored one,
  // because D-Tools answers 200 either way.
  const limit = Number(process.env.QBO_MARK_LIMIT) || 0;
  const batch = limit ? send.slice(0, limit) : send;
  if (limit) console.log(`\n(QBO_MARK_LIMIT=${limit} — only the first ${batch.length} will be sent)`);

  for (const p of batch.slice(0, 5)) {
    console.log(`    ${p.Model}  ${F_MARK} = ${p[F_MARK] === '' ? '(blank)' : p[F_MARK]}`);
  }
  if (batch.length > 5) console.log(`    … and ${batch.length - 5} more`);

  if (dryRun) { console.log('\n--dry-run: nothing sent to D-Tools.'); return; }

  let sent = 0;
  for (let i = 0; i < batch.length; i += CHUNK) {
    const part = batch.slice(i, i + CHUNK);
    try {
      const reply = await si.publishCatalog({
        Name: 'QuickBooks batch marker',
        Description: `${F_MARK} set for the QuickBooks item build, ${rqAsOf || 'no date'}`,
        IsMetric: false,
        TotalProductsCount: part.length,
        Products: part,
      });
      sent += part.length;
      // Printed because the body is the only clue to whether catalog updates are on.
      if (i === 0) console.log(`\n  D-Tools replied: ${String(reply).slice(0, 200) || '(empty body)'}`);
    } catch (e) {
      console.log(`  ! failed after ${sent}: ${e.message.slice(0, 200)}`);
      process.exit(1);
    }
  }
  console.log(`\n  ${sent} products published to the catalog.`);
  console.log('  Check one in SI before trusting it: a 200 is not proof the write applied.');
  if (!clear) {
    console.log(`\nNext, in SI: Product Explorer → show the "QBO Batch" column → filter it to ` +
      `${MARK_STOCKED} → Select All → QuickBooks → Create, as Inventory. Create asks for ` +
      'the income, expense and asset accounts once for the whole batch — use the stocked ' +
      'set from QBO_ACCOUNTS.');
  }
}

function norm(s) { return String(s ?? '').replace(/[^A-Za-z0-9]/g, '').toUpperCase(); }

main().catch(e => { console.error('\n' + e.message); process.exit(1); });
