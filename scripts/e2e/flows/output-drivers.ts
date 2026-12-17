/**
 * Where each move of a key output came from: outputs traced to the edits
 * upstream of them, and from a driver to its change and back. Also the
 * approval state a reviewer sees, legible tints on dark cells, a grid that
 * does not jump sideways, and the response times on the large workbook.
 */
import {
  json,
  requestTitled,
  workspaceNamed,
  type ChangeRequestJson,
  api,
  type DiffJson,
  type OutputRow,
  type VersionModelJson,
} from '../api';
import { assert, sleep } from '../harness';
import type { Ui } from '../ui';

// long enough for the grid's smooth scroll to finish, had it started
const SCROLL_SETTLE_MS = 900;
// the change request and its full diff each load within this on the large Bayview workbook
const MAX_RESPONSE_MS = 2000;
/**
 * A workbook's diff carries no whole workbook (its page reads sheet windows). On this request,
 * which changes nearly everything, the diff alone is about 0.9 of the workbook read whole; with
 * both workbooks it was about 2.9. Past this share, a whole workbook is being sent again.
 */
const MAX_DIFF_SHARE = 1.5;
/** The navy and white of the model's header cells, as the browser reports them. */
const NAVY_RGB = 'rgb(31, 42, 68)';
const WHITE_RGB = 'rgb(255, 255, 255)';

function outputRow(rows: OutputRow[] | undefined, label: string): OutputRow {
  const row = rows?.find((candidate) => candidate.label === label);
  if (!row) throw new Error(`No key output ${label}`);
  return row;
}

export async function outputDrivers(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nOutputs traced to their drivers; approvals; legible tints; scrolling');
  const bayview = await workspaceNamed('Bayview Medical Portfolio');
  const exitFix = requestTitled(bayview.requests, 'Fix exit value');
  const everything = requestTitled(bayview.requests, 'Every kind of change');

  await ui.go(`/cr/${exitFix.id}`);
  await page.waitForSelector('[data-testid="output-drivers"]');
  const exitDrivers = await page.$$eval(
    '[data-output="Levered IRR"] [data-testid="output-driver"]',
    (drivers) =>
      drivers.map((driver) => {
        const element = driver as HTMLElement;
        return `${element.dataset.kind}:${element.innerText.replace(/\n/g, ' ')}`;
      }),
  );
  assert(
    exitDrivers.length === 1 && exitDrivers[0].startsWith('formula:Gross sale price'),
    `outputs panel: Levered IRR is driven by exactly one edit, “${exitDrivers[0]}”`,
  );
  assert(
    (await page.$$('[data-output="Year-1 NOI"]')).length === 0,
    'an output that did not move lists no drivers',
  );
  assert(
    !!(await page.$('[data-testid="you-approved"]')) && !(await page.$('[data-testid="approve"]')),
    'a reviewer who approved sees “You approved” instead of the Approve button',
  );
  assert(
    (await ui.textOf('[data-testid="approval-count"]')) === '1 approval, 1 required',
    'approval count reads “1 approval, 1 required”',
  );
  await ui.scrollIntoView('[data-testid="impact-panel"]', 'start');
  await ui.shot('49-outputs-driven-by');

  const everythingJson = await json<ChangeRequestJson>(`/change-requests/${everything.id}`);
  const driverLabels = (label: string): string[] =>
    outputRow(everythingJson.impact?.rows, label).drivers.map((driver) => driver.label);
  assert(
    driverLabels('Levered IRR').includes('Interest · Year 1') &&
      !driverLabels('Unlevered IRR').includes('Interest · Year 1') &&
      !driverLabels('Year-1 NOI').includes('Exit cap rate'),
    'tracing lists only real upstream edits: the typed-over interest drives levered but not unlevered IRR; the exit cap does not drive year-1 NOI',
  );
  const levered = outputRow(everythingJson.impact?.rows, 'Levered IRR');
  const formulaDriver = levered.drivers.find((driver) => driver.kind === 'formula');
  assert(
    levered.drivers.length === 8 && formulaDriver?.count === 120,
    'the 120-month management-fee formula is one driver (8 drivers for levered IRR in all)',
  );

  await ui.go(`/cr/${everything.id}`);
  await page.waitForSelector('[data-output="Year-1 NOI"] [data-testid="output-drivers"]');
  await page.click('[data-output="Year-1 NOI"] [data-testid="output-drivers-more"]');
  await page.click(
    '[data-output="Year-1 NOI"] [data-testid="output-driver"][data-kind="rowsDeleted"]',
  );
  await page.waitForFunction(() => location.search.includes('side=old'));
  await page.waitForSelector('.chg.active[data-kind="rowsDeleted"]');
  await page.waitForSelector('[data-testid="cell-feeds"]');
  assert(
    (await ui.textOf('[data-testid="cell-feeds"]')).includes('Year-1 NOI'),
    'a driver links to its change (the deleted Lombard row), and Cell details names the key outputs it feeds',
  );
  await ui.clickText('.sheet-tab', 'Returns');
  // the levered IRR
  await page.click('td[data-k="new:16:2"]');
  await page.waitForSelector('[data-testid="cell-drivers"]');
  const movedBy = await page.$$eval('[data-testid="cell-driver"]', (drivers) => drivers.length);
  assert(
    movedBy === 8,
    `a recalculated cell (Returns!B16, levered IRR) names the ${movedBy} edits that moved it`,
  );
  await ui.scrollToFilter();
  await ui.shot('50-cell-details-moved-by');
  await ui.clickText('[data-testid="change-item"]', 'Parking spaces');
  await page.waitForSelector('td.own-fill');
  const [ownFillText, ownFillBackground, ownFillColor] = await page.$eval('td.own-fill', (cell) => [
    (cell as HTMLElement).innerText,
    getComputedStyle(cell).backgroundColor,
    getComputedStyle(cell).color,
  ]);
  assert(
    ownFillText === 'Parking spaces' &&
      ownFillBackground === NAVY_RGB &&
      ownFillColor === WHITE_RGB,
    'a dark header inside an inserted column keeps its navy fill and white text (legible), with the tint shown as an edge',
  );
  await ui.clickText('[data-testid="change-item"]', 'Going-in cap rate');
  await sleep(SCROLL_SETTLE_MS);
  assert(
    (await page.$eval('[data-testid="diff-grid"]', (grid) => grid.scrollLeft)) === 0,
    'selecting a change already in view does not scroll the grid sideways (column A stays clear of the row numbers)',
  );

  // ---- size and speed of the big workbook
  const started = Date.now();
  const request = await json<ChangeRequestJson>(`/change-requests/${everything.id}`);
  const loaded = Date.now();
  const diffText = await (await api(`/change-requests/${everything.id}/diff`)).text();
  const diffed = Date.now();
  const diff = JSON.parse(diffText) as DiffJson;
  // the workbook itself, read whole outside the timing, for its size and its formulas
  const wholeText = await (await api(`/versions/${request.head.id}/view`)).text();
  const whole = JSON.parse(wholeText) as VersionModelJson;
  const formulaCells = whole.model.sheets.reduce(
    (count, sheet) => count + Object.values(sheet.cells).filter((cell) => cell.formula).length,
    0,
  );
  const changeRequestMs = loaded - started;
  const diffMs = diffed - loaded;
  assert(
    changeRequestMs < MAX_RESPONSE_MS && diffMs < MAX_RESPONSE_MS,
    `big workbook (${whole.model.sheets.length} sheets, ${formulaCells.toLocaleString('en-US')} formula cells): change request ${changeRequestMs} ms, full diff ${diffMs} ms`,
  );
  const diffBytes = Buffer.byteLength(diffText);
  const wholeBytes = Buffer.byteLength(wholeText);
  assert(
    diff.kind === 'xlsx' &&
      !('before' in diff) &&
      !('after' in diff) &&
      diff.diff.sheets.length > 0 &&
      diffBytes < MAX_DIFF_SHARE * wholeBytes,
    `its diff sends no whole workbook: ${(diffBytes / 1024).toFixed(0)} KB against the workbook's ${(wholeBytes / 1024).toFixed(0)} KB read whole`,
  );
}
