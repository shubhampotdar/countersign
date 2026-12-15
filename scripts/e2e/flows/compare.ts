/** Comparing two files dropped on the home page, with no workspace involved. */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { DATA, DEMO, assert } from '../harness';
import type { Ui } from '../ui';

const AS_SENT = path.join(DEMO, 'Harbor Way Model - as sent.xlsx');
/** the Assumptions sheet's part, and the last row of its data (row 37) */
const ASSUMPTIONS = 'xl/worksheets/sheet1.xml';
const LAST_ROW = 37;

export async function compareTwoFiles(ui: Ui): Promise<void> {
  console.log('\nCompare two files (no workspace)');
  await compare(ui, AS_SENT, path.join(DEMO, 'Harbor Way Model - edited.xlsx'));
  const summary = await ui.textOf('[data-testid="compare-summary"]');
  assert(/1 input, 5 formulas/.test(summary), `compare page: “${summary}”`);
  await ui.shot('29-compare-two-files');
  await rowAddedAtTheEnd(ui);
}

async function compare(ui: Ui, a: string, b: string): Promise<void> {
  await ui.go('/');
  await ui.click('home-compare');
  await ui.upload('compare-a', a);
  await ui.upload('compare-b', b);
  await ui.page.waitForSelector('[data-testid="compare-result"]');
}

/**
 * A row holding something, written past the end of the earlier version's data, was added at the
 * end, not inserted: the summary, the chip, the grid's row header and the change list say so.
 */
async function rowAddedAtTheEnd(ui: Ui): Promise<void> {
  const zip = await JSZip.loadAsync(readFileSync(AS_SENT));
  const sheet = await zip.file(ASSUMPTIONS)?.async('string');
  if (!sheet) throw new Error(`${ASSUMPTIONS} is not in the demo workbook`);
  const row = LAST_ROW + 1;
  const added = `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>Added at the end</t></is></c></row>`;
  zip.file(
    ASSUMPTIONS,
    sheet
      .replace('</sheetData>', `${added}</sheetData>`)
      .replace(`<dimension ref="A1:C${LAST_ROW}"/>`, `<dimension ref="A1:C${row}"/>`),
  );
  const file = path.join(DATA, 'Harbor Way Model - a row at the end.xlsx');
  writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));

  await compare(ui, AS_SENT, file);
  const { page } = ui;
  const summary = await ui.textOf('[data-testid="compare-summary"]');
  assert(/1 row added at the end/.test(summary), `a row past the end reads “${summary}”`);
  const chip = await ui.textOf('[data-testid="kind-filter"] [data-kind="rowsAdded"]');
  assert(
    chip.includes('1 row added at the end') &&
      (await page.$('[data-testid="kind-filter"] [data-kind="rowsInserted"]')) === null,
    `its chip reads “${chip.trim()}”, and none says a row was inserted`,
  );
  const list = await ui.textOf('.chg-group');
  assert(
    list.includes('Row added at the end') && !list.includes('Row inserted'),
    'the change list names it Row added at the end, not Row inserted',
  );
  // the grid draws only the rows in view: going to the change brings its row into view
  for (const item of await page.$$('[data-testid="change-item"]')) {
    if ((await item.evaluate((el) => el.textContent ?? '')).includes('Row added at the end')) {
      await item.click();
      break;
    }
  }
  await page.waitForSelector('tr.r-ins th.rh .axis-tag');
  const tag = await ui.textOf('tr.r-ins th.rh .axis-tag');
  assert(tag === 'added at the end', `the grid's row ${row} is tagged “${tag}”`);
}
