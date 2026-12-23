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
// existing field isolates the products we want, so we write our own marker into a spare
// custom field and filter Product Explorer on it: one filter, one Select All, one Create.
//
// CHANGED 23 Dec 2026. This used to work out the stocked set itself, from the RepairQ
// stock report. It no longer does. Trevor reviewed all 904 products in
// ART_QBO_Item_Types_REVIEW.xlsx and his answers are the list -- including 188 products
// that carry no RepairQ stock record but are stock all the same, which the old rule got
// wrong (C4-SW120277-BL was the one that showed it up). The decisions live in
// qbo-batch.csv beside this file: two columns, Model and Tag.
//
// The marker field is "QBO Batch" (Custom Field 5, Text) and it holds:
//
//   QBO-INV   create as Inventory      -- income / COGS / inventory asset
//   QBO-NON   create as Non-Inventory  -- income / non-stock expense, NO asset account
//   QBO-SVC   create as Service        -- income only
//
// The account names are deliberately not written here: this repository is public. They
// are in the repository variable QBO_ACCOUNTS, and the Create dialog asks for them once
// per batch anyway.
//
// Four things make this careful rather than simple:
//
//   1. A catalog publish writes the WHOLE product record. Each product is therefore sent
//      back exactly as SI published it with only the marker changed -- sending a
//      stripped-down record would blank cost, vendor and labour across the catalog.
//   2. SI Control Panel -> Manage Integrations must have catalog updates enabled. With it
//      off, the call is accepted, answers 200, and silently does nothing. That looks
//      exactly like success. Run with QBO_MARK_LIMIT=1 first and look at the product.
//   3. Products already created in QuickBooks carry an Accounting Item Name. Those are
//      skipped -- re-running Create over them risks duplicates, and item type cannot be
//      changed in QuickBooks once set, so a duplicate is not a tidy thing to undo.
//   4. Product Explorer hides discontinued products, so marking one inflates the count
//      against a filter that can never show it.

import { readFileSync } from 'node:fs';
import { DTools, catalogVendors } from './dtools.mjs';

const DECISIONS = new URL('./qbo-batch.csv', import.meta.url);
const TAGS = new Set(['QBO-INV', 'QBO-NON', 'QBO-SVC']);

// Which custom field is the marker. SI calls it Custom Field 5 and labels it "QBO Batch";
// the number SI shows beside a label is not always the number the API uses, so this is an
// environment variable rather than a constant. Change QBO_MARK_FIELD, not the code.
const F_MARK = 'CustomField' + (Number(process.env.QBO_MARK_FIELD) || 5);

// A whole catalog in one POST would be megabytes; SI takes them in messages anyway.
const CHUNK = 250;

const dryRun = process.argv.includes('--dry-run');
const clear = process.argv.includes('--clear');

// Models are matched loosely on purpose: seven of them carry double spaces in SI, and a
// spreadsheet round-trip is not guaranteed to preserve those.
function key(s) { return String(s ?? '').replace(/\s+/g, ' ').trim().toUpperCase(); }

// Minimal CSV reader -- two columns, quoted model, no embedded newlines.
function readDecisions() {
  const text = readFileSync(DECISIONS, 'utf8');
  const want = new Map();
  const bad = [];
  const lines = text.split(/\r?\n/).filter(Boolean).slice(1);
  for (const line of lines) {
    const m = line.match(/^\s*(?:"((?:[^"]|"")*)"|([^,]*))\s*,\s*(\S+)\s*$/);
    if (!m) { bad.push(line); continue; }
    const model = (m[1] !== undefined ? m[1].replace(/""/g, '"') : m[2]);
    const tag = m[3].toUpperCase();
    if (!TAGS.has(tag)) { bad.push(line); continue; }
    want.set(key(model), { model, tag });
  }
  return { want, bad };
}

async function main() {
  const si = new DTools(process.env.DTOOLS_API_KEY);

  const { want, bad } = readDecisions();
  if (bad.length) {
    console.log(`qbo-batch.csv: ${bad.length} line(s) not understood, ignored:`);
    for (const b of bad.slice(0, 5)) console.log(`    ${b.slice(0, 90)}`);
  }
  if (!want.size) { console.log('qbo-batch.csv is empty — nothing to mark.'); return; }
  const byTag = {};
  for (const v of want.values()) byTag[v.tag] = (byTag[v.tag] || 0) + 1;
  console.log(`qbo-batch.csv: ${want.size} products — ` +
    Object.entries(byTag).map(([t, n]) => `${t} ${n}`).join(', '));

  const catalogs = (await si.listCatalogs()).Catalogs;
  const cat = await catalogVendors(si, catalogs);
  console.log(`Catalog: ${cat.size} products`);

  const send = [];
  const seen = new Set();
  let already = 0, skippedDiscontinued = 0, skippedLinked = 0, cleared = 0;

  for (const v of cat.values()) {
    const p = v.full;
    if (!p) continue;
    const k = key(p.Model);
    const decision = want.get(k);
    const current = String(p[F_MARK] ?? '').trim();

    if (clear) {
      // --clear only takes back what this script wrote. A value somebody typed by hand
      // stays, because blanking it would be a silent edit nobody asked for.
      if (!TAGS.has(current)) continue;
      send.push({ ...p, [F_MARK]: '' });
      cleared++;
      continue;
    }

    if (!decision) {
      // Not on the list. If it carries one of our markers from a previous run, take it
      // off, or the filter keeps returning a set that no longer matches the decisions.
      if (TAGS.has(current)) send.push({ ...p, [F_MARK]: '' });
      continue;
    }
    seen.add(k);

    if (p.Discontinued) { skippedDiscontinued++; continue; }

    // Already built in QuickBooks. Creating it again risks a duplicate, and item type is
    // one-way in QuickBooks, so a duplicate of the wrong type cannot simply be fixed.
    if (String(p.AccountingItemName ?? '').trim()) { skippedLinked++; continue; }

    if (current === decision.tag) { already++; continue; }
    send.push({ ...p, [F_MARK]: decision.tag });
  }

  if (clear) {
    console.log(`\nclear: ${cleared} products still carry a marker`);
  } else {
    const missing = [...want.values()].filter(v => !seen.has(key(v.model)));
    console.log(`\nmatched in the catalog: ${seen.size}` +
      `  already marked: ${already}  to write: ${send.length}`);
    if (skippedLinked) console.log(`  ${skippedLinked} skipped — already built in QuickBooks (Accounting Item Name set)`);
    if (skippedDiscontinued) console.log(`  ${skippedDiscontinued} skipped — discontinued, Product Explorer hides them`);
    if (missing.length) {
      console.log(`\n  ${missing.length} model(s) on the list were NOT found in the catalog:`);
      for (const m of missing.slice(0, 20)) console.log(`    ${m.model}`);
      if (missing.length > 20) console.log(`    … and ${missing.length - 20} more`);
      console.log('  Check the spelling against SI — a model that cannot be matched cannot be marked.');
    }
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
        Description: `${F_MARK} set for the QuickBooks item build`,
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
    console.log('\nNext, in SI: Product Explorer → show the "QBO Batch" column → filter it to');
    console.log('one tag at a time → Select All → QuickBooks → Create. Three runs:');
    console.log('    QBO-INV   as Inventory      (income / COGS / inventory asset)');
    console.log('    QBO-NON   as Non-Inventory  (income / non-stock expense, no asset)');
    console.log('    QBO-SVC   as Service        (income only)');
    console.log('Create asks for the accounts once per batch — use QBO_ACCOUNTS.');
  }
}

main().catch(e => { console.error('\n' + e.message); process.exit(1); });
