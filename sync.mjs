// D-Tools → SharePoint sync for the project board.
//
//   node sync.mjs            normal run
//   node sync.mjs --dry-run  report what would change, write nothing
//
// Runs on a schedule in GitHub Actions. The wall board reads the SharePoint list it
// writes; nothing in the browser ever sees the D-Tools key.

import { DTools, phaseEstimate, taskSpans, taskPhase, orderLines, catalogVendors,
         visitFromTask, visitFromServiceOrder, visitInWindow } from './dtools.mjs';
import { Graph } from './graph.mjs';
import { processWriteups } from './writeups.mjs';
import { pushStock } from './stockpush.mjs';
import { catalogReport } from './catalog.mjs';
import { Qbo, sharePointTokenStore, ReauthorizeNeeded } from './qbo.mjs';
import { createHash } from 'node:crypto';

const SITE_HOSTNAME = 'advanceelectronics.sharepoint.com';
const SITE_PATH = '/sites/ART43';
const LIST = 'SchedProjects';
// The Orders page's small shared list. Its "vendors" row holds every supplier name in the
// catalog, for the lead-time picker; the page itself owns the "stock" row.
const STOCK_LIST = 'StockSnapshot';
// Who was scheduled where, written down as it happens -- see "field visits" in dtools.mjs.
// Rows are never deleted here: a visit that disappears from D-Tools is exactly the thing
// worth still having a record of.
const VISIT_LIST = 'FieldVisits';

// Every approved project is synced, whatever its price. The Orders page reads this list and
// needs every job that has product to buy; the wall board applies its own $10k cut when it
// reads (MIN_PRICE in ART_Project_Board.html). Filtering here once hid 46 jobs from ordering.

const dryRun = process.argv.includes('--dry-run');

async function main() {
  const si = new DTools(process.env.DTOOLS_API_KEY);
  const graph = new Graph({
    tenantId: process.env.AZURE_TENANT_ID,
    clientId: process.env.AZURE_CLIENT_ID,
    clientSecret: process.env.AZURE_CLIENT_SECRET,
  });

  // D-Tools first, SharePoint second. The D-Tools half needs nothing but the API key, so
  // a dry run can prove it works -- endpoints, catalog map, parsing -- before the Azure
  // admin consent exists. SharePoint is only touched once there is something to write.
  const projects = await si.projects();
  console.log(`Projects published to the integration: ${projects.length}`);
  try { await showProjectShape(si, projects); } catch (e) { console.log(`  (project shape check failed: ${String(e.message).slice(0, 120)})`); }

  // Vendor is resolved against the catalog rather than the project item, so one catalog
  // fix reaches every job instead of needing an item-by-item edit in each one.
  const catalogs = (await si.listCatalogs()).Catalogs;
  console.log(`Catalog messages in the feed: ${catalogs.length}`);

  // Fingerprint of the catalog feed, stored in CatalogSeen. Every catalog edit arrives as
  // a new message, so the list of message ids moves whenever a vendor fix does -- and
  // reading that list is one small request, where reading the products means fetching
  // every message (the base catalog alone is ~9,000 product rows).
  // LINES_SHAPE goes up when orderLines() starts saving something new, so every job is rebuilt once.
  const LINES_SHAPE = 'lines 3: supplier from the live catalog part';
  const catalogPrint = createHash('sha1')
    .update([LINES_SHAPE, ...catalogs.map(c => c.Id)].join('\n'))
    .digest('hex').slice(0, 16);

  // So products are only read when some project actually needs rebuilding, and at most
  // once per run. On a quiet twenty-minute tick nothing needs it.
  let vendorMap = null;
  const getVendorMap = async () => {
    if (!vendorMap) {
      vendorMap = await catalogVendors(si, catalogs);
      // Named while there were two or three. ghosts.txt made it 195, so the count is the
      // useful figure and the list itself lives in the file.
      const ign = vendorMap.ignored ?? [];
      console.log(`  (catalog read: ${vendorMap.size} products` +
        (ign.length ? `, ignoring ${ign.length} ${ign.length <= 4 ? '(' + ign.join(', ') + ')' : 'deleted products still in the feed — see ghosts.txt'}` : '') + ')');
      // A RepairQ SKU on two products can't identify either, so both lose their stock
      // figure on the Orders page. Each line here is one catalog edit that fixes it.
      const shared = vendorMap.sharedRq ?? [];
      if (shared.length) {
        console.log(`  ${shared.length} RepairQ SKU${shared.length === 1 ? '' : 's'} on more than one product (stock can't be matched for these):`);
        for (const s of shared.slice(0, 15)) console.log(`    ${s.sku}  ${s.models.slice(0, 4).join(' · ')}${s.models.length > 4 ? ` · +${s.models.length - 4} more` : ''}`);
      }
    }
    return vendorMap;
  };

  const existing = new Map();
  let vendorsRow = null, dupesRow = null;
  try {
    await graph.siteId(SITE_HOSTNAME, SITE_PATH);
    for (const it of await graph.items(LIST)) {
      const f = it.fields ?? {};
      if (f.ProjectId) existing.set(f.ProjectId, { itemId: it.id, ...f });
    }
    console.log(`Already in SchedProjects: ${existing.size}`);
    for (const it of await graph.items(STOCK_LIST)) {
      const t = (it.fields ?? {}).Title;
      if (t === 'vendors') vendorsRow = it;
      else if (t === 'dupes') dupesRow = it;
    }
  } catch (e) {
    // A real run must not continue blind -- it would create duplicates of everything.
    if (!dryRun) throw e;
    console.log(`\nSharePoint not reachable (${e.message.slice(0, 120)})`);
    console.log('Dry run continues as if the list were empty. Expected until Azure admin consent is granted.\n');
  }

  let created = 0, updated = 0, unchanged = 0;
  const failed = [];
  const visits = [];
  const stats = { withStart: 0, withTasks: 0, board: 0, active: 0, lines: 0, catalog: 0, project: 0, noVendor: 0 };
  const noVendorModels = new Map();                 // model -> number of jobs it is on
  // Every model anybody has actually quoted, for the catalog report. A catalog product
  // that appears on no job is one nobody needs in QuickBooks.
  const usedModels = new Set();
  /* Both the plain form and the punctuation-stripped one. A project item is a COPY of the
     catalog product, so renaming the catalog entry leaves every existing quote spelling it
     the old way -- which would make a renamed product look as though nobody had ever
     quoted it, and drop it out of the QuickBooks item list. Merging C4-IOXV2 into
     C4-IOX-V2 is exactly that case, and it is about to happen eighteen times.
     Stripping punctuation costs nothing: the worst a false match can do is keep an item
     that nobody needed. */
  /* usedRaw keeps the EXACT spelling and which jobs carry it, which usedModels cannot:
     it deliberately holds both the plain and stripped forms, so C4-IOXV2 and C4-IOX-V2
     are indistinguishable in it. That is right for deciding what to import and useless for
     the question "is this exact model quoted anywhere", which is what you need before
     deleting a catalog product -- or after deleting one without checking. */
  const usedRaw = new Map();                        // exact model -> Set of job numbers
  const addUsed = (m, job) => {
    const s = String(m).trim();
    if (!s) return;
    usedModels.add(s.toLowerCase());
    usedModels.add(s.replace(/[^A-Za-z0-9]/g, '').toUpperCase());
    const k = s.toLowerCase();
    if (!usedRaw.has(k)) usedRaw.set(k, { model: s, jobs: new Set() });
    if (job) usedRaw.get(k).jobs.add(String(job));
  };
  // How many projects were read in full this run. A project that did not need rebuilding
  // contributes only its buyable lines from the cached copy, so the catalog report says
  // how complete the picture is rather than quietly implying it is all of them.
  let detailRead = 0;

  for (const p of projects) {
    const prior = existing.get(p.Id);

    // The full project record runs to well over a megabyte because it carries every
    // line item. Only refetch when SI says the project actually changed -- otherwise a
    // twenty-minute cron would pull tens of megabytes an hour to learn nothing.
    // The project LIST carries no UpdatedOn (only the full record does), so this used to
    // compare '' with '' on every run and never see a change: a job set to Completed in SI
    // kept its old status here until the catalog happened to move and rebuilt everything.
    // PublishedOnUnixTimeMs is what moves each time SI publishes the project -- the same
    // field dtools.mjs already uses to pick the newest message per project.
    const stamp = String(p.UpdatedOn || p.PublishedOnUnixTimeMs || p.PublishedOn || '');
    const changed = !prior || String(prior.SourceUpdatedOn || '') !== stamp;
    // A catalog vendor fix changes no project, so order lines would go stale if we only
    // watched the project. Rebuild them when the catalog feed has moved as well.
    const catalogMoved = !prior || String(prior.CatalogSeen || '') !== catalogPrint;
    const rebuild = changed || catalogMoved;

    let estimate = prior
      ? { hours: { roughIn: num(prior.HoursRoughIn), finish: num(prior.HoursFinish) },
          days:  { roughIn: num(prior.DaysRoughIn),  finish: num(prior.DaysFinish) } }
      : null;
    let builder = prior?.Builder ?? '';
    let startDate = prior?.StartDate ?? '';
    let orders = prior?.OrderLinesJson ?? '[]';

    if (rebuild) {
      const detail = await si.projectDetail(p.Id);
      estimate = phaseEstimate(detail);
      // CustomField1 on the project holds the builder -- "Maric Homes" on the job this
      // was built against. It is what the contact tracker keys on.
      builder = detail.CustomField1 || '';
      startDate = dayOrEmpty(detail.StartDate);
      // Filtered to buyable lines before storing. A job carries ~350 items; forty jobs
      // would be 14,000 rows, past SharePoint's 5,000-item query threshold. Filtering
      // first cuts a job to roughly 70, so this stays one row per project and the
      // Orders page aggregates across them in a single request.
      orders = JSON.stringify(orderLines(detail, await getVendorMap()));
      // Every model on the job, for the catalog report -- not just the buyable ones.
      // orderLines() drops labour, Do Not Order and zero-cost items because none of them
      // are ordered, but all of them get INVOICED, so all of them need an item in
      // QuickBooks. Taken from the raw detail for that reason.
      detailRead++;
      for (const it of detail.Items ?? []) if (it.Model) addUsed(it.Model, p.Number || p.Name);
    }

    // Tasks change independently of the project, so refresh them every run -- but only for
    // jobs still open. A Completed job's schedule is history; it is read once, the first
    // time the job is seen, and kept. Otherwise every finished job costs a request every
    // twenty minutes forever. (Reopening a job in D-Tools changes its Progress, so it
    // starts refreshing again.)
    const active = !String(p.Progress || '').trim().toLowerCase().startsWith('complete');
    let spans;
    if (active || !prior) {
      const tasks = await si.tasks(p.Id);
      showTaskShape(tasks);
      spans = keepPhase(taskSpans(tasks), prior?.TasksJson);
      // The same fetch feeds the field-visit log: who was scheduled where, recorded while
      // the task still exists.
      for (const t of tasks ?? []) {
        const v = visitFromTask(t, p);
        if (v && visitInWindow(v)) visits.push(v);
      }
    }
    else { try { spans = JSON.parse(prior.TasksJson || '[]'); } catch { spans = []; } }

    const fields = {
      Title: p.Number || p.Name || p.Id,
      ProjectId: p.Id,
      ProjectName: p.Name || '',
      ProjectNumber: p.Number || '',
      Client: p.Client || '',
      Builder: builder,
      Progress: p.Progress || '',
      StartDate: startDate,
      Price: String(p.Price ?? ''),
      HoursRoughIn: String(estimate.hours.roughIn),
      HoursFinish: String(estimate.hours.finish),
      DaysRoughIn: String(estimate.days.roughIn),
      DaysFinish: String(estimate.days.finish),
      // Denormalised on purpose. The board wants one request, not a join across two
      // lists, and this is a cache rather than a database.
      TasksJson: JSON.stringify(spans),
      TaskCount: String(spans.length),
      OrderLinesJson: orders,
      SourceUpdatedOn: stamp,
      CatalogSeen: catalogPrint,
      SyncedAt: new Date().toISOString(),
    };

    // Tallies for the end-of-run report.
    const lines = JSON.parse(orders);
    for (const l of lines) if (l.model) addUsed(l.model, p.Number || p.Name);
    stats.withStart += startDate ? 1 : 0;
    stats.withTasks += spans.length ? 1 : 0;
    stats.board += Number(p.Price || 0) >= 10000 ? 1 : 0;   // report only -- matches the board's MIN_PRICE
    // Order-line figures count only jobs the Orders page shows. It hides Completed jobs,
    // and a missing vendor on a finished job is not worth anyone's time to fix.
    stats.active += active ? 1 : 0;
    if (active) stats.lines += lines.length;
    for (const l of active ? lines : []) {
      stats[l.vendorSource || 'noVendor']++;
      if (!l.vendorSource) noVendorModels.set(l.model, (noVendorModels.get(l.model) ?? 0) + 1);
    }

    // One project SharePoint rejects must not stop the rest being written. Log it, carry
    // on, and fail the run at the end so GitHub still flags it. A rerun is safe: rows are
    // matched on ProjectId, so anything already written is updated, not duplicated.
    try {
      if (!prior) {
        if (!dryRun) await graph.create(LIST, fields);
        created++;
        console.log(`  + ${String(fields.Title).padEnd(11)} start ${(startDate || '—').padEnd(10)}  tasks ${String(spans.length).padStart(3)}  lines ${String(lines.length).padStart(3)}  ${fields.ProjectName}`);
      } else if (rebuild || String(prior.TasksJson || '') !== fields.TasksJson || String(prior.Progress || '') !== String(fields.Progress || '')) {
        // Progress is the status the Orders page filters on, so a change to it is always
        // written, even if nothing else about the project moved.
        if (!dryRun) await graph.update(LIST, prior.itemId, fields);
        updated++;
        console.log(`  ~ ${fields.Title} — ${spans.length} task(s)`);
      } else {
        unchanged++;
      }
    } catch (e) {
      failed.push(fields.Title);
      console.log(`  ! ${fields.Title} not saved: ${e.message.slice(0, 200)}`);
    }
  }

  /* ---------- field visits ----------
     Service calls come from their own feed; project work came out of the task fetch above.
     Rows are matched on the D-Tools id, updated while the visit still exists, and left
     alone once it stops appearing -- a deleted or rescheduled visit keeps its record. */
  try {
    for (const s of await si.serviceOrders()) {
      const v = visitFromServiceOrder(await si.getServiceOrder(s.Id));
      if (v && visitInWindow(v)) visits.push(v);
    }
  } catch (e) {
    console.log(`  ! service orders not read: ${e.message.slice(0, 160)}`);
  }

  let visitsNew = 0, visitsChanged = 0;
  if (visits.length) {
    try {
      const have = new Map();
      for (const it of await graph.items(VISIT_LIST)) {
        const f = it.fields ?? {};
        if (f.VisitId) have.set(f.VisitId, { itemId: it.id, ...f });
      }
      for (const v of visits) {
        const prior = have.get(v.visitId);
        const fields = {
          Title: `${v.date} ${v.jobNumber || v.client || v.name}`.slice(0, 250),
          VisitId: v.visitId,
          Kind: v.kind,
          Number: v.number,
          JobNumber: v.jobNumber,
          JobName: String(v.jobName).slice(0, 250),
          Client: String(v.client).slice(0, 250),
          Site: String(v.site).slice(0, 250),
          VisitName: String(v.name).slice(0, 250),
          SchedDate: v.date,
          // The last day of the visit, not just the first. Equals SchedDate on a one-day task.
          SchedEnd: v.endDate || v.date,
          SchedFrom: v.from,
          SchedTo: v.to,
          Crew: v.crew.join(', ').slice(0, 250),
          Progress: v.progress,
          PercentComplete: String(v.pct),
          Instructions: v.instructions,
          SourceUpdatedOn: v.updatedOn,
          SourceUpdatedBy: v.updatedBy,
          SyncedAt: new Date().toISOString(),
        };
        try {
          if (!prior) { if (!dryRun) await graph.create(VISIT_LIST, { ...fields, FirstSeen: new Date().toISOString() }); visitsNew++; }
          else {
            // Only the fields that can move -- so a re-run doesn't rewrite every row, and
            // the write-up columns the field log fills in later are never touched.
            const moved = ['SchedDate', 'SchedEnd', 'SchedFrom', 'SchedTo', 'Crew', 'Progress', 'PercentComplete', 'Instructions', 'SourceUpdatedOn']
              .some(k => String(prior[k] ?? '') !== String(fields[k] ?? ''));
            if (moved) { if (!dryRun) await graph.update(VISIT_LIST, prior.itemId, fields); visitsChanged++; }
          }
        } catch (e) {
          failed.push('visit ' + v.number);
          console.log(`  ! visit ${v.jobNumber} ${v.date} not saved: ${e.message.slice(0, 160)}`);
        }
      }
      console.log(`\nfield visits: ${visits.length} in the window  ${visitsNew} new  ${visitsChanged} changed`);
    } catch (e) {
      // The list may not exist yet. Say so once; everything else still syncs.
      console.log(`\nField visits not saved -- is the ${VISIT_LIST} list created? (${e.message.slice(0, 120)})`);
    }
  }

  /* QuickBooks: prove the connection before anything is built on top of it. Read-only --
     it asks the company its own name and stops. A failure here is the difference between
     "the token needs re-authorising" and "the integration is broken", and those want
     telling apart in the log rather than at eight in the morning on 2 January. */
  if (process.env.QBO_CLIENT_ID && process.env.QBO_CLIENT_SECRET) {
    try {
      const qbo = new Qbo({
        clientId: process.env.QBO_CLIENT_ID,
        clientSecret: process.env.QBO_CLIENT_SECRET,
        environment: process.env.QBO_ENV || 'production',
        store: sharePointTokenStore(graph),
      });
      const who = await qbo.whoami();
      console.log(`\nQuickBooks: connected to "${who.name}" (${who.environment})`);
    } catch (e) {
      failed.push('QuickBooks');
      if (e instanceof ReauthorizeNeeded) {
        console.log(`\n  ! QuickBooks needs re-authorising: ${e.message}`);
        console.log('    Run the OAuth playground again and update the SyncConfig "qbo" row.');
      } else {
        console.log(`\n  ! QuickBooks: ${e.message.slice(0, 200)}`);
      }
    }
  }

  // RepairQ stock back into the catalog's custom fields, so a salesman speccing a job in
  // SI sees what is on the shelf. Only runs when Brian has loaded a newer report.
  try { await pushStock(si, graph, getVendorMap, { dryRun }); }
  catch (e) { failed.push('stock push'); console.log(`  ! stock push: ${e.message.slice(0, 200)}`); }

  // Catalog health and the QuickBooks item list. On request only -- it reads every catalog
  // product, which is not work for a twenty-minute tick. Writes CSVs into catalog-report/
  // that the workflow then uploads as an artifact. See catalog.mjs.
  if (String(process.env.CATALOG_REPORT || '') === 'true') {
    console.log(`\n  (models quoted: ${usedModels.size}, from ${detailRead} of ${projects.length} projects read in full` +
      `${detailRead < projects.length ? ' -- the rest contributed their buyable lines only' : ''})`);
    try { await catalogReport(graph, getVendorMap, usedModels, usedRaw); }
    catch (e) { failed.push('catalog report'); console.log(`  ! catalog report: ${e.message.slice(0, 200)}`); }
  }

  // Installer write-ups: notes the Power Automate flow copied into WorkOrderNotes are
  // summarised once and attached to their field visit. See writeups.mjs.
  try { await processWriteups(graph, { dryRun }); }
  catch (e) { failed.push('write-ups'); console.log(`  ! write-ups: ${e.message.slice(0, 200)}`); }

  // Supplier names for the lead-time picker, refreshed only when the catalog feed has moved.
  // AsOf carries the catalog fingerprint on this row, not a date, so the check is one compare.
  if (!vendorsRow || String(vendorsRow.fields?.AsOf || '') !== catalogPrint) {
    const names = [...new Set([...(await getVendorMap()).values()].map(v => v.vendor).filter(Boolean))]
      .sort((a, b) => a.localeCompare(b));
    const fields = { Title: 'vendors', DataJson: JSON.stringify(names), AsOf: catalogPrint };
    try {
      if (!dryRun) {
        if (vendorsRow) await graph.update(STOCK_LIST, vendorsRow.id, fields);
        else await graph.create(STOCK_LIST, fields);
      }
      console.log(`\nsuppliers in the catalog: ${names.length}${dryRun ? '' : ' (saved for the lead-time picker)'}`);
    } catch (e) {
      failed.push('supplier list');
      console.log(`  ! supplier list not saved: ${e.message.slice(0, 200)}`);
    }

    // The RepairQ SKUs sitting on more than one product, so the Orders page can name the
    // clash on the product it affects instead of leaving it as an unexplained "?".
    const shared = (await getVendorMap()).sharedRq ?? [];
    const dupeFields = { Title: 'dupes', DataJson: JSON.stringify(shared).slice(0, 60000), AsOf: catalogPrint };
    try {
      if (!dryRun) {
        if (dupesRow) await graph.update(STOCK_LIST, dupesRow.id, dupeFields);
        else await graph.create(STOCK_LIST, dupeFields);
      }
    } catch (e) {
      failed.push('duplicate SKU list');
      console.log(`  ! duplicate SKU list not saved: ${e.message.slice(0, 200)}`);
    }
  }

  console.log(`\ncreated ${created}  updated ${updated}  unchanged ${unchanged}`);
  const shown = created + updated + unchanged;
  console.log(
    `\nprojects synced           : ${shown}  (all go to the Orders page)` +
    `\n  $10k and over           : ${stats.board}  (the wall board shows these)` +
    `\nprojects with a StartDate : ${stats.withStart} of ${shown}` +
    `\nprojects with tasks       : ${stats.withTasks} of ${shown}` +
    `\nnot Completed             : ${stats.active}  (what the Orders page shows; figures below are these jobs only)` +
    `\norder lines               : ${stats.lines}` +
    `\n  vendor from catalog     : ${stats.catalog}` +
    `\n  vendor from project copy: ${stats.project}` +
    `\n  no vendor at all        : ${stats.noVendor}`
  );
  // The catalog fixes worth doing first: products with no vendor, by how many jobs they
  // are on. A fix in the catalog reaches every one of those jobs on the next run.
  if (noVendorModels.size) {
    console.log(`\nno vendor on jobs not yet Completed, most jobs first (${noVendorModels.size} products):`);
    [...noVendorModels].sort((a, b) => b[1] - a[1]).slice(0, 25)
      .forEach(([m, n]) => console.log(`  ${String(n).padStart(3)}  ${m}`));
  }
  if (dryRun) console.log('--dry-run: nothing was written.');
  if (failed.length) {
    console.error(`\n${failed.length} project(s) not saved: ${failed.join(', ')}`);
    process.exitCode = 1;
  }
  if (!projects.length) {
    console.log(
      '\nNo projects in the queue. The Subscribe feed is delta-based, so a project\n' +
      'appears only once it has been edited in SI since publishing was enabled.'
    );
  }
}

/* What a task record actually carries, printed once when the repository variable
   TASK_SHAPE is set to true. Set it, let one run go, read the log, then delete it.

   The question it answers: do site notes come down the API at all? Today the write-ups
   reach us only as EMAIL -- Mobile Install notifies, Terry forwards to workorders@, Power
   Automate copies it into a list. If an installer does not tick "send an email" when they
   publish their notes, nothing arrives and the field log records them as having written
   nothing. Adrian is on 19% and Kevin on 14% where everyone else is 52-79%, which is what
   that looks like.

   If the note text is on the task record, the whole email chain can go: no checkbox to
   forget, no forwarding, and notes for the installers who have been marked down for
   months. If it is not there, this is a habit to enforce rather than a thing to build. */
let taskShapeShown = false;
function showTaskShape(tasks) {
  if (taskShapeShown || String(process.env.TASK_SHAPE || '') !== 'true') return;
  const t = (tasks ?? [])[0];
  if (!t) return;
  taskShapeShown = true;
  console.log(`\n  TASK_SHAPE — fields on a task record:\n    ${Object.keys(t).sort().join(', ')}`);
  // Anything that might hold note text, with a sample, so an empty field is not mistaken
  // for a missing one.
  const maybe = Object.keys(t).filter(k => /note|comment|site|remark|log|detail|descr/i.test(k));
  if (maybe.length) {
    console.log('  fields that might hold site notes:');
    for (const k of maybe) {
      const v = t[k];
      const show = v == null ? '(null)'
        : typeof v === 'object' ? JSON.stringify(v).slice(0, 160)
        : String(v).trim() ? JSON.stringify(String(v).slice(0, 160)) : '(empty)';
      console.log(`    ${k.padEnd(22)} ${show}`);
    }
  } else {
    console.log('  nothing on the task looks like a note field.');
  }
}

/* How a CHANGE ORDER looks in the feed, printed when the repository variable PROJECT_SHAPE
   is true. (First use, 2026-11: it showed ADVAN-3705 as ONE record, IsChangeOrder false,
   every CO* field null, so approved change orders are merged into their project rather than
   published separately -- there is nothing to skip. The stale status was the sync's change
   detection, fixed above.) A change order was suspected of staying Approved after the job it belongs
   to is Completed, so the Orders page keeps showing it -- and its products are already in
   the main project, so they are counted twice. To skip change orders the sync needs the
   field that marks one, or that points at its parent. The task and project records are
   not documented, so this prints what they actually carry.

   THIS REPOSITORY IS PUBLIC and so is its log, so nothing here prints a client, address,
   price or any free text. It prints field NAMES, their types, booleans and numbers, and
   the value of enum-like fields (status, type, kind...). An id is reported only as
   "id of ANOTHER project" or not, which is the parent link if there is one.

   PROJECT_SHAPE_NUMBER picks the job to look at (default ADVAN-3705, the first known case).
   Read the log, then delete the variable. */
async function showProjectShape(si, projects) {
  if (String(process.env.PROJECT_SHAPE || '') !== 'true') return;   // off by default: the full records run to hundreds of lines
  const target = process.env.PROJECT_SHAPE_NUMBER || 'ADVAN-3705';
  const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  const ids = new Set(projects.map(p => String(p.Id)));
  const ENUMISH = /type|kind|status|progress|state|phase|stage|class|categ|origin|source|parent|master|version|revision|order/i;
  const describe = (rec) => Object.keys(rec).sort().map(k => {
    const v = rec[k]; let d;
    if (v == null) d = 'null';
    else if (Array.isArray(v)) d = `array of ${v.length}`;
    else if (typeof v === 'object') d = `object {${Object.keys(v).slice(0, 12).join(', ')}}`;
    else if (typeof v === 'boolean') d = String(v);
    else if (typeof v === 'number') d = (Number.isInteger(v) && Math.abs(v) <= 20) ? String(v) : 'a number';   // never a price
    else if (GUID.test(String(v))) d = (ids.has(String(v)) && String(v) !== String(rec.Id)) ? 'id of ANOTHER project  <-- a link' : 'an id';
    else if (/^\d{4}-\d{2}-\d{2}T/.test(String(v))) d = 'a date';
    else if (ENUMISH.test(k) && String(v).length <= 40) d = JSON.stringify(String(v));
    else d = `text (${String(v).length} chars)`;
    return `    ${k.padEnd(30)} ${d}`;
  });

  console.log('\n  PROJECT_SHAPE');
  const dup = new Map();
  for (const p of projects) { const n = String(p.Number ?? ''); if (n) dup.set(n, (dup.get(n) ?? 0) + 1); }
  const repeated = [...dup].filter(([, c]) => c > 1);
  console.log(`  job numbers used by more than one project record: ${repeated.length}` +
    (repeated.length ? `  (e.g. ${repeated.slice(0, 6).map(([n, c]) => `${n} x${c}`).join(', ')})` : ''));

  // Across every project: which fields are booleans that are true for some, and which ids
  // point at another project. A change-order flag or a parent link would show up here.
  const boolStats = new Map(), linkStats = new Map();
  for (const p of projects) for (const [k, v] of Object.entries(p)) {
    if (typeof v === 'boolean') { const s = boolStats.get(k) ?? { t: 0, f: 0 }; v ? s.t++ : s.f++; boolStats.set(k, s); }
    else if (typeof v === 'string' && GUID.test(v) && ids.has(v) && v !== String(p.Id)) linkStats.set(k, (linkStats.get(k) ?? 0) + 1);
  }
  console.log('  yes/no fields on the project list (true / false):');
  for (const [k, s] of [...boolStats].sort()) console.log(`    ${k.padEnd(30)} ${s.t} / ${s.f}`);
  console.log(linkStats.size
    ? '  fields holding the id of ANOTHER project (parent link candidates, records affected):\n' + [...linkStats].map(([k, n]) => `    ${k.padEnd(30)} ${n}`).join('\n')
    : '  no field on the project list holds the id of another project.');

  const mine = projects.filter(p => String(p.Number) === target);
  const other = projects.find(p => String(p.Number) !== target && /^installing$/i.test(String(p.Progress || '').trim()));
  console.log(`\n  records numbered ${target}: ${mine.length}`);
  // Every record under that number (up to three): a change order and its parent can share it.
  const shown = [...mine.slice(0, 3).map((p, i) => [`${target} record ${i + 1} of ${mine.length} (list)`, p]), ['an Installing job, for contrast (list)', other]];
  for (const [label, p] of shown) {
    if (p) console.log(`  ${label}:\n${describe(p).join('\n')}`);
  }
  const full = [...mine.slice(0, 3).map((p, i) => [`${target} record ${i + 1} of ${mine.length} (full)`, p]), ['the Installing job (full)', other]];
  for (const [label, p] of full) {
    if (!p) continue;
    try { console.log(`  ${label}:\n${describe(await si.projectDetail(p.Id)).join('\n')}`); }
    catch (e) { console.log(`  ${label}: could not read (${String(e.message).slice(0, 100)})`); }
  }
}

/* Marking a task Completed in SI replaces its Progress ("Prewire") with "Completed", which
   would turn finished rough-in work into finish work. If the saved copy of a task said it
   was rough-in, keep that Progress; pct (100%) is what says it is done. Only works for a
   task this sync saw before it was completed. */
function keepPhase(spans, priorJson) {
  let saved = [];
  try { saved = JSON.parse(priorJson || '[]'); } catch {}
  const before = new Map(saved.map(t => [t.id, t.progress]));
  return spans.map(t => {
    const was = before.get(t.id);
    if (!/^\s*complete/i.test(t.progress) || !was || taskPhase(was, t.name) !== 'roughIn') return t;
    return /^\s*complete/i.test(was) ? t : { ...t, progress: was, phase: 'roughIn' };
  });
}

function num(v) { return Number(v) || 0; }
// D-Tools returns local wall-clock timestamps with no zone. Slice rather than parse --
// constructing a Date here would shift dates by one across timezones.
// D-Tools also uses 0001-01-01 as an "empty" placeholder (tasks arrive with it), which
// would otherwise be written as a real date two thousand years ago.
function dayOrEmpty(v) {
  const s = v ? String(v).slice(0, 10) : '';
  return s.startsWith('0001-') ? '' : s;
}

main().catch(e => { console.error('\n' + e.message); process.exit(1); });
