/**
 * "Put my edits on version N" with a row inserted above on version N (round sixteen's finding):
 * the person types into Rent's amount (B2) in the editor while another save on the draft inserts a
 * row above it. Saving is refused for the newer version; putting the edits on it is the server's
 * three-way merge, so the amount lands on Rent's row, now row 3, never on the new empty row 2, and
 * the editor shows the merged version afterwards.
 */
import { copyFile } from 'node:fs/promises';
import path from 'node:path';
import { parseXlsx } from '../../../src/engine';
import { json, rawVersion } from '../api';
import { assert, DATA } from '../harness';
import { cellAt, sheetNamed } from '../models';
import type { Ui } from '../ui';
import { addFile, asPerson, insertRowAbove, startDraft } from '../workflow';

const HARBOR_WAY = 1;
/** One sheet, "S": Item/Amount, then Rent 1000 (row 2) and Service charge 120 (row 3). */
const BASE = path.join(
  process.cwd(),
  'tests',
  'engine',
  'fixtures',
  'row-replace-edit',
  'base.xlsx',
);
const SHEET = 'S';
const TYPED = '1234';
const marcus = asPerson('marcus');

interface DraftJson {
  head: { id: number; number: number };
}

export async function putOnNewer(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nPutting edits on a newer version that inserted a row above them');
  // under a name of its own: the replace-edit flow adds the same fixture to this workspace
  const named = path.join(DATA, 'Rent on a moved row.xlsx');
  await copyFile(BASE, named);
  const book = await addFile(marcus, HARBOR_WAY, named);
  const draftId = await startDraft(marcus, book.id, 'Rent on a moved row');
  await ui.go('/');
  await ui.switchUser('marcus');
  await ui.go(`/d/${draftId}/edit`);
  await page.waitForSelector('[data-testid="editor-grid"]');
  await page.click('td[data-k="new:2:2"]');
  await ui.type('formula-input', TYPED);
  await page.keyboard.press('Enter');
  // meanwhile, another save on the draft: a row inserted above Rent
  await insertRowAbove(marcus, draftId, SHEET, 2);
  const newer = await json<DraftJson>(`/drafts/${draftId}`, 'marcus');

  await ui.click('save-edits');
  await page.waitForSelector('[data-testid="put-on-newer"]');
  await ui.click('put-on-newer');
  await page.waitForSelector('[data-testid="put-on-newer-save"]:not([aria-disabled="true"])');
  await ui.waitText(`version ${newer.head.number}`);
  await ui.shot('put-on-newer-nothing-to-choose', true);
  await ui.click('put-on-newer-save');
  await page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname));

  const saved = await json<DraftJson>(`/drafts/${draftId}`, 'marcus');
  assert(
    saved.head.number === newer.head.number + 1,
    `saved as the draft's next version, on version ${newer.head.number}`,
  );
  const sheet = sheetNamed(await parseXlsx(await rawVersion(saved.head.id)), SHEET);
  assert(
    cellAt(sheet, 3, 1).value === 'Rent' && cellAt(sheet, 3, 2).value === Number(TYPED),
    `the typed amount is on Rent's row, now row 3: ${String(cellAt(sheet, 3, 2).value)}`,
  );
  assert(
    sheet.cells['2:2'] === undefined && cellAt(sheet, 4, 2).value === 120,
    'the inserted row 2 stays empty, and Service charge (row 4) keeps its 120',
  );

  // the editor opens on the merged version: Rent's amount where Rent now is
  await ui.go(`/d/${draftId}/edit`);
  await page.waitForSelector('[data-testid="editor-grid"]');
  const shown = await page.$eval('td[data-k="new:3:2"]', (cell) => cell.textContent ?? '');
  assert(shown.includes(TYPED), `the editor shows ${TYPED} on row 3, Rent's row`);
}
