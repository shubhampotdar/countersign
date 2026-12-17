/**
 * A row replaced on one side and edited on the other, on the engine's own fixture files
 * (tests/engine/fixtures/row-replace-edit): the draft deletes "Rent · 1000" and puts
 * "Rent, indexed · 1030" in its place, while Main types 1100 over the old amount. The merge page
 * shows each choice as the rows it writes; keeping both writes Main's row, then the draft's, and the
 * evidence says so in the option’s words, "Keep both rows".
 */
import path from 'node:path';
import { parseXlsx } from '../../../src/engine';
import { json, post, rawVersion, type EvidenceJson, type FileJson } from '../api';
import { assert, ok } from '../harness';
import { cellAt, sheetNamed } from '../models';
import type { Ui } from '../ui';
import {
  addFile,
  approve,
  asPerson,
  changeMain,
  openRequest,
  startDraft,
  upload,
} from '../workflow';

const HARBOR_WAY = 1;
const FIXTURE = path.join(process.cwd(), 'tests', 'engine', 'fixtures', 'row-replace-edit');
const marcus = asPerson('marcus');
const sarah = asPerson('sarah');

interface PreviewJson {
  conflicts: Array<{ kind: string; options: Array<{ key: string; lines?: string[] }> }>;
}

/** The text of each option button on the merge page, in order, as "label: line | line". */
async function optionsShown(ui: Ui): Promise<string[]> {
  return ui.page.$$eval('.replace-side', (buttons) =>
    buttons.map((button) => {
      const label = button.querySelector('.bold')?.textContent?.trim() ?? '';
      const lines = [...button.querySelectorAll('.row-line')].map((line) => line.textContent ?? '');
      return `${label}: ${lines.join(' | ')}`;
    }),
  );
}

export async function replaceEdit(ui: Ui): Promise<void> {
  console.log('\nA row replaced in the draft while Main edited it');
  const book = await addFile(marcus, HARBOR_WAY, path.join(FIXTURE, 'base.xlsx'));
  const draftId = await startDraft(marcus, book.id, 'Indexed rent');
  await upload(marcus, draftId, path.join(FIXTURE, 'replaced.xlsx'));
  await changeMain(marcus, sarah, book.id, path.join(FIXTURE, 'edited.xlsx'), 'Rent to 1100');
  const crId = await openRequest(marcus, draftId, 'Indexed rent', []);
  await approve(sarah, crId);

  const preview = await post<PreviewJson>(`/change-requests/${crId}/merge-preview`, {}, 'marcus');
  assert(
    preview.conflicts.map((conflict) => conflict.kind).join() === 'row-replace-edit',
    'the draft replaced row 2 while Main edited it: one conflict, “row replaced, edited”',
  );

  await ui.go('/');
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}/merge`);
  await ui.waitText('Row replaced on one side, edited on the other');
  const shown = await optionsShown(ui);
  assert(
    shown.join('\n') ===
      [
        'Use the draft’s row: Row 2: Rent, indexed · 1030',
        'Use Main’s row: Row 2: Rent · 1100',
        'Keep both rows: Row 2: Rent · 1100 | Row 3: Rent, indexed · 1030',
      ].join('\n'),
    `each choice shows the rows it writes (${shown.join('; ')})`,
  );
  await ui.click('option-both');
  await ui.shot('47-row-replace-edit-keep-both');
  await ui.press('complete-merge');
  await ui.waitText('Merged into Main as version');

  const file = await json<FileJson>(`/files/${book.id}`);
  const sheet = sheetNamed(await parseXlsx(await rawVersion(file.main.id)), 'S');
  const rows = [2, 3, 4].map((r) => `${cellAt(sheet, r, 1).value} · ${cellAt(sheet, r, 2).value}`);
  assert(
    rows.join(' | ') === 'Rent · 1100 | Rent, indexed · 1030 | Service charge · 120',
    `Main now holds both rows, Main’s first, then the next row as it was (${rows.join(' | ')})`,
  );
  ok('keeping both rows writes exactly what the choice showed');

  const evidence = await json<EvidenceJson>(`/change-requests/${crId}/evidence`);
  assert(
    evidence.conflicts.some(
      (conflict) => conflict.kind === 'row-replace-edit' && conflict.decision === 'both',
    ),
    'the evidence keeps the conflict by its kind, with the decision taken',
  );
  await ui.go(`/cr/${crId}/evidence`);
  // the decision in the words of the option chosen on the merge card (decisionLabel)
  await ui.waitText('Keep both rows');
  ok('and says it in the chosen option’s own words: “Keep both rows”');
}
