/**
 * Merges where Main shifts many rows of a long sheet (the sixteenth review,
 * must 2). A ledger roll, Main dropping 32 rows at the top and appending 32,
 * took 33.5 s at 30,000 rows and threw "Maximum call stack size exceeded" at
 * 60,000 (a spread over the whole span); scattered deletions and insertions
 * grew with the square of the rows (each dispute rebuilt the pairing), 90,000
 * rows with 1,500 of each running over 7 minutes. Each row is a number and a
 * formula reading it; the draft retypes formulas. The whole merge is
 * measured: merge, patch writer, read back, self-check.
 */
import { workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';
import { loadWorkbooks, type Loaded, type MergeInput, mergeWorkbooks } from './writes';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';

const ROWS = 90_000;

type Row = [value: number, formula: string];

function book(rows: Row[]): Buffer {
  const xml = rows
    .map(
      ([value, formula], i) =>
        `<row r="${i + 1}"><c r="A${i + 1}"><v>${value}</v></c>${formula ? `<c r="B${i + 1}"><f>${formula}</f></c>` : ''}</row>`,
    )
    .join('');
  return zip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

const base = (): Row[] => Array.from({ length: ROWS }, (_, i): Row => [i * 3 + 1, `A${i + 1}*2`]);
/** Each row's formula reading its own row, where the rows now stand. */
const renumbered = (rows: Row[]): Row[] => rows.map(([value], i): Row => [value, `A${i + 1}*2`]);

function ledgerRoll(): MergeInput {
  const start = base();
  const appended = Array.from({ length: 32 }, (_, i): Row => [9e6 + i, '']);
  const main = renumbered([...start.slice(0, 1), ...start.slice(33), ...appended]);
  const middle = Math.floor(ROWS / 2);
  const draft = start.map(([value, formula], i): Row =>
    i === middle ? [value, `A${i + 1}*3`] : [value, formula],
  );
  return { base: book(start), main: book(main), branch: book(draft) };
}

function scattered(): MergeInput {
  const k = 1_500;
  let seed = 7;
  const random = () => (seed = (seed * 1_103_515_245 + 12_345) & 0x7f_ff_ff_ff) / 0x7f_ff_ff_ff;
  const start = base();
  const gone = new Set(Array.from({ length: k }, () => 1 + Math.floor(random() * (ROWS - 2))));
  const rows: Row[] = [];
  start.forEach((row, i) => {
    if (!gone.has(i)) rows.push(row);
    if (random() < k / ROWS) rows.push([8e6 + i, '']);
  });
  const draft = start.map(([value, formula], i): Row =>
    i % 997 === 500 ? [value, `A${i + 1}*3`] : [value, formula],
  );
  return { base: book(start), main: book(renumbered(rows)), branch: book(draft) };
}

const shiftCase = (what: string, files: () => MergeInput) =>
  operationCase({
    operation: 'three-way merge with rows shifted: patch writer, read back, self-check',
    what,
    prepare: async (): Promise<MergeInput> => files(),
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'patch'),
  });

export const CASES: OperationCases = {
  'merge-ledger-roll-90k': shiftCase(
    `one sheet of ${ROWS.toLocaleString('en-US')} rows, a number and a formula each; Main drops 32 rows at the top and appends 32, the draft retypes one formula in the middle`,
    ledgerRoll,
  ),
  'merge-scattered-rows-90k': shiftCase(
    `one sheet of ${ROWS.toLocaleString('en-US')} rows, a number and a formula each; Main deletes about 1,500 rows and inserts about 1,500, scattered, the draft retypes one formula in 997`,
    scattered,
  ),
};
