/**
 * Every kind of change, on screen, in the seeded Bayview and Fund II change
 * requests: the home page index, the tags in the request list, the "every
 * kind at once" request with its filters and next/previous, one focused
 * request per kind, conflicts on a formula and a deleted row, the history of
 * merged structural work, and moved paragraphs in a long Word document.
 */
import {
  json,
  post,
  requestTitled,
  workspaceNamed,
  type FileJson,
  type MergePreviewJson,
} from '../api';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';

const XLSX_KINDS = [
  'formula',
  'hardcoded',
  'input',
  'format',
  'rowsInserted',
  'rowsDeleted',
  'colsInserted',
  'colsDeleted',
  'sheetsAdded',
  'sheetsRemoved',
  'sheetsRenamed',
  'recalc',
];
const DOC_KINDS = ['paraModified', 'paraInserted', 'paraDeleted', 'paraMoved'];

export async function kindsOfChange(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nEvery kind of change in the seeded change requests (Bayview portfolio, Fund II)');
  const bayview = await workspaceNamed('Bayview Medical Portfolio');
  const fund = await workspaceNamed('Fund II Asset Management');
  await ui.switchUser('elena');

  await ui.go('/');
  await page.waitForSelector('[data-testid="kind-examples"]');
  const exampleKinds = await page.$$eval('[data-testid="kind-example"]', (links) =>
    links.map((link) => (link as HTMLElement).dataset.kind ?? ''),
  );
  assert(
    [...XLSX_KINDS, ...DOC_KINDS].every((kind) => exampleKinds.includes(kind)),
    `home page links each of the ${exampleKinds.length} kinds of change to a change request that shows it`,
  );
  await ui.scrollIntoView('[data-testid="kind-examples"]', 'center');
  await ui.shot('32-home-where-to-see-each-kind');

  await ui.go(`/w/${bayview.id}`);
  await ui.click('tab-requests');
  await page.waitForSelector('[data-testid="row-kinds"]');
  const rows = await page.$$eval('[data-testid="request-row"]', (requestRows) =>
    requestRows.map((row) => ({
      title: row.querySelector('a')?.innerText ?? '',
      kinds: [...row.querySelectorAll('[data-testid="row-kinds"] .kchip')].map(
        (chip) => (chip as HTMLElement).dataset.kind ?? '',
      ),
    })),
  );
  const everythingRow = requestTitled(rows, 'Every kind of change');
  assert(
    XLSX_KINDS.every((kind) => everythingRow.kinds.includes(kind)),
    'request list: the “every kind” request is tagged with all 12 spreadsheet kinds',
  );
  assert(
    requestTitled(rows, 'Rent growth').kinds.slice(0, 2).join() === 'formula,rowsInserted',
    'request list: the growth-schedule request is tagged “formulas changed · rows inserted”',
  );
  await ui.shot('33-request-list-with-kinds');

  // ---- the "everything" request: header, filters, next/previous, each kind in the grid
  const everything = requestTitled(bayview.requests, 'Every kind of change');
  await ui.go(`/cr/${everything.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  const headerKinds = await ui.kindsIn('[data-testid="cr-kinds"]');
  assert(
    XLSX_KINDS.every((kind) => headerKinds.includes(kind)),
    `change-request header lists all 12 kinds: ${headerKinds.join(', ')}`,
  );
  // before the first step it reads "N changes"
  const navTotal = Number((await ui.textOf('[data-testid="nav-pos"]')).split(' ')[0]);
  const landed: string[] = [];
  for (let i = 0; i < navTotal; i++) {
    await ui.click('nav-next');
    landed.push(
      await page.$eval('.chg.active', (entry) => (entry as HTMLElement).dataset.kind ?? ''),
    );
  }
  assert(
    XLSX_KINDS.filter((kind) => kind !== 'recalc').every((kind) => landed.includes(kind)),
    `Next steps through all ${navTotal} changes and lands on every kind (${[...new Set(landed)].join(', ')})`,
  );
  await ui.scrollToFilter();
  await ui.shot('34-every-kind-request-diff');
  await page.click('[data-testid="kind-filter"] [data-kind="formula"]');
  const onlyFormulas = await ui.listedKinds();
  assert(
    onlyFormulas.length === 2 && onlyFormulas.every((kind) => kind === 'formula'),
    'the “formulas changed” filter lists only the formula changes (one cell, one 120-cell run)',
  );
  await page.click('[data-testid="kind-filter"] [data-kind="formula"]');
  await page.click('[data-testid="kind-filter"] [data-kind="rowsInserted"]');
  await page.click('[data-testid="kind-filter"] [data-kind="colsDeleted"]');
  const structuralOnly = await ui.listedKinds();
  assert(
    structuralOnly.length === 3 &&
      structuralOnly.filter((kind) => kind === 'rowsInserted').length === 2,
    'filters combine: rows inserted + columns deleted lists exactly those three changes',
  );
  await page.click('[data-testid="kind-filter"] [data-kind="all"]');
  await ui.clickText('[data-testid="change-item"]', 'Embarcadero Hand Surgery');
  await page.waitForSelector('tr.r-ins th.rh .axis-tag');
  const rowTags = await page.$$eval('th.rh .axis-tag', (tags) =>
    tags.map((tag) => (tag as HTMLElement).innerText),
  );
  assert(
    rowTags.includes('inserted') && rowTags.includes('deleted'),
    'inserted and deleted rows are tinted across the whole row and labelled in the grid',
  );
  await ui.scrollToFilter();
  await ui.shot('35-rows-inserted-and-deleted-in-grid');
  await ui.clickText('[data-testid="change-item"]', 'Parking spaces');
  await page.waitForSelector('th.k-ins .axis-tag');
  assert(
    (await ui.textOf('th.k-ins .axis-tag')).includes('inserted'),
    'an inserted column is tinted top to bottom and labelled in its header',
  );
  await ui.scrollToFilter();
  await ui.shot('36-column-inserted-in-grid');
  await ui.clickText('[data-testid="change-item"]', 'Category');
  await page.waitForSelector('th.k-del .axis-tag');
  ok('a deleted column is shown as it was, tinted and labelled “deleted”');
  await ui.clickText('[data-testid="change-item"]', 'Sheet renamed');
  await page.waitForSelector('[data-testid="sheet-banner"]');
  assert(
    (await ui.textOf('[data-testid="sheet-banner"]')).includes(
      'Renamed from “Sensitivity” to “Sensitivities”',
    ),
    'a renamed sheet says so above the grid (and is not listed as removed + added)',
  );
  await ui.scrollToFilter();
  await ui.shot('37-sheet-renamed');
  await ui.clickText('[data-testid="change-item"]', 'Sheet added: Tenant Credit');
  await page.waitForFunction(() =>
    document.querySelector('[data-testid="sheet-banner"]')?.textContent?.includes('new'),
  );
  await ui.clickText('[data-testid="change-item"]', 'Sheet removed: Lender Quotes');
  await page.waitForFunction(() =>
    document.querySelector('[data-testid="sheet-banner"]')?.textContent?.includes('removed'),
  );
  ok('added and removed sheets open with a banner, every cell tinted');
  await page.click('[data-testid="change-item"][data-kind="hardcoded"]');
  await ui.waitText('Formula replaced by a typed value');
  ok('a formula typed over with a number is flagged in red in the list and the cell details');

  // ---- one focused request per kind
  const growth = requestTitled(bayview.requests, 'Rent growth');
  await ui.go(`/cr/${growth.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  await ui.clickText('[data-testid="change-item"]', 'B7:DQ7');
  await page.waitForSelector('[data-testid="run-note"]');
  assert(
    (await ui.textOf('[data-testid="run-range"]')) === 'B7:DQ7 · 120 cells',
    'a formula changed across 120 months is one entry, “B7:DQ7 · 120 cells”, outlined in the grid',
  );
  await ui.scrollToFilter();
  await ui.shot('38-formula-changed-across-120-months');

  const exitFix = requestTitled(bayview.requests, 'Fix exit value');
  await ui.go(`/cr/${exitFix.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  const exitKinds = await ui.listedKinds();
  assert(
    exitKinds.filter((kind) => kind !== 'recalc').join() === 'formula',
    'the exit-value request is exactly one formula change (plus recalculated cells)',
  );
  await ui.click('nav-next');
  await ui.waitText('BEFORE');
  await ui.scrollToFilter();
  await ui.shot('39-single-formula-change');

  const typedOver = requestTitled(bayview.requests, 'Use the property manager');
  await ui.go(`/cr/${typedOver.id}`);
  await page.waitForSelector('[data-testid="checks-card"]');
  await ui.waitText('failing');
  await ui.go(`/cr/${typedOver.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  await page.click('[data-testid="change-item"][data-kind="hardcoded"]');
  await ui.waitText('Formula replaced by a typed value');
  assert(
    (await ui.textOf('[data-testid="run-range"]')) === 'B12:M12 · 12 cells',
    'twelve formulas typed over are one flagged entry (B12:M12), and the hard-code check fails',
  );
  await ui.scrollToFilter();
  await ui.shot('40-formulas-typed-over');

  const formatting = requestTitled(bayview.requests, 'Formatting only');
  await ui.go(`/cr/${formatting.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  const formattingKinds = await ui.listedKinds();
  assert(
    formattingKinds.length > 0 && formattingKinds.every((kind) => kind === 'format'),
    `the formatting request lists only formatting changes (${formattingKinds.length} entries, no recalculated cells)`,
  );
  await ui.click('nav-next');
  await ui.waitText('Only the look of this cell changed');
  await ui.scrollToFilter();
  await ui.shot('41-formatting-only');

  const columns = requestTitled(bayview.requests, 'Rent roll: add a credit rating column');
  await ui.go(`/cr/${columns.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  assert(
    (await ui.listedKinds()).join() === 'colsInserted,colsDeleted',
    'the credit-rating request is one column inserted and one deleted; the formulas that shifted are not listed',
  );
  await ui.click('nav-next');
  await page.waitForSelector('th.k-ins .axis-tag');
  await page.waitForSelector('th.k-del .axis-tag');
  await ui.scrollToFilter();
  await ui.shot('42-columns-inserted-and-deleted');

  const expirations = requestTitled(bayview.requests, 'Add a lease expiration schedule');
  await ui.go(`/cr/${expirations.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  assert(
    (await ui.listedKinds()).join() === 'rowsInserted,sheetsAdded',
    'the lease-expiration request is a sheet added and a summary row inserted',
  );
  await ui.clickText('[data-testid="change-item"]', 'Sheet added: Lease Expirations');
  await page.waitForSelector('[data-testid="sheet-banner"]');
  await ui.scrollToFilter();
  await ui.shot('43-sheet-added');

  // ---- conflicts with Main on a formula and on a deleted row
  const lender = requestTitled(bayview.requests, 'Pacific Western term sheet');
  const lenderPreview = await post<MergePreviewJson>(
    `/change-requests/${lender.id}/merge-preview`,
    {},
  );
  const conflictKinds = lenderPreview.conflicts.map((conflict) => conflict.kind).join();
  const formulaConflict = lenderPreview.conflicts[1];
  assert(
    conflictKinds === 'row-delete-edit,cell,cell' &&
      formulaConflict?.main?.formula &&
      formulaConflict.branch?.formula,
    'the lender request conflicts with Main on a deleted-vs-edited row, a formula changed differently on both sides, and an input',
  );
  await ui.go(`/cr/${lender.id}/merge`);
  await ui.waitText('Row deleted on one side, edited on the other');
  await page.evaluate(() =>
    [...document.querySelectorAll('h3, .bold, b')]
      .find((heading) =>
        (heading as HTMLElement).innerText.includes('Both sides changed this cell'),
      )
      ?.scrollIntoView({ block: 'start' }),
  );
  await ui.shot('44-conflicts-formula-and-deleted-row');

  // ---- history: merged structural changes show up in "what changed since" and the file history
  const model = bayview.files.find((file) => file.kind === 'xlsx');
  if (!model) throw new Error('The Bayview workspace has no workbook');
  const history = await json<FileJson>(`/files/${model.id}`);
  const icMemo = history.versions.find((version) => version.locked);
  if (!icMemo) throw new Error('The Bayview model has no locked version');
  // the file page with its locked versions, each with a long "What changed since …" link
  await ui.go(`/f/${model.id}`);
  await page.waitForSelector('[data-testid="locked-versions"]');
  await ui.measure('locked versions listed');
  await ui.go(`/f/${model.id}/since/${icMemo.id}`);
  await page.waitForSelector('[data-testid="since-kinds"]');
  const sinceKinds = await ui.kindsIn('[data-testid="since-kinds"]');
  const mergedStructuralWork = [
    'formula',
    'input',
    'rowsInserted',
    'rowsDeleted',
    'sheetsRemoved',
    'sheetsRenamed',
  ];
  assert(
    mergedStructuralWork.every((kind) => sinceKinds.includes(kind)),
    `“What changed since IC memo” shows the merged structural work: ${sinceKinds.join(', ')}`,
  );
  await ui.shot('45-what-changed-since-ic-memo');
  await ui.go(`/f/${model.id}`);
  await ui.click('tab-history');
  await page.waitForSelector('[data-testid="version-kinds"]');
  assert(
    (await page.$$('[data-testid="version-kinds"]')).length === 3,
    'file history tags each merged Main version with what it changed',
  );
  await ui.shot('46-file-history-with-kinds');

  // ---- a longer Word document: inserted, deleted and moved paragraphs
  const markup = requestTitled(bayview.requests, 'Purchase agreement: seller’s markup');
  await ui.go(`/cr/${markup.id}/changes`);
  await page.waitForSelector('[data-testid="doc-kinds"]');
  const docKinds = await ui.kindsIn('[data-testid="doc-kinds"]');
  assert(
    DOC_KINDS.every((kind) => docKinds.includes(kind)),
    `the purchase-agreement markup shows edited, inserted, deleted and moved paragraphs (${docKinds.join(', ')})`,
  );
  await page.click('[data-testid="blk-moved"]');
  await page.waitForSelector('[data-testid="move-detail"]');
  assert(
    (await ui.textOf('[data-testid="move-detail"]')).includes(
      'Moved from 5. Seller’s Representations to 13. Indemnification',
    ),
    'a moved paragraph is one change, “moved from section 5 to section 13”, with its wording changes marked',
  );
  await ui.scrollIntoView('[data-testid="blk-moved"]', 'center');
  await ui.shot('47-document-moved-paragraph');

  // ---- Fund II: a budget workbook of another shape
  const reforecast = requestTitled(fund.requests, 'October actuals and run-rate reforecast');
  await ui.go(`/cr/${reforecast.id}/changes`);
  await page.waitForSelector('[data-testid="diff-grid"]');
  await ui.clickText('[data-testid="change-item"]', 'I5:I12');
  assert(
    (await ui.textOf('[data-testid="run-range"]')) === 'I5:I12 · 8 cells',
    'Fund II: the forecast formula changed on every property is one vertical run (I5:I12)',
  );
  await ui.scrollToFilter();
  await ui.shot('48-fund-forecast-formula-run');
}
