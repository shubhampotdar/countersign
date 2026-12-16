/**
 * A block with no key: labels repeated down their column (Cash, Revenue down
 * a journal) name no record, so a row holding one is scored like any other
 * (the fourteenth review, should 2, probe k03 X1). Until then a row whose
 * label and amount the draft changed counted as another record, one deleted
 * and one put in its place, and Main's memo on it was a false "replaced row"
 * conflict.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = string | number;
type Row = Value[];
const LETTERS = 'ABCDEFGHIJ';

const cell = (at: string, value: Value): string =>
  typeof value === 'number'
    ? `<c r="${at}"><v>${value}</v></c>`
    : `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

function book(rows: Row[]): Buffer {
  const xml = rows.map(
    (row, r) =>
      `<row r="${r + 1}">${row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('')}</row>`,
  );
  return buildZip(workbookParts([worksheet(`<sheetData>${xml.join('')}</sheetData>`)]));
}

async function merged(base: Row[], main: Row[], draft: Row[]) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  if (result.conflicts.length)
    return { conflicts: result.conflicts.map((c) => c.description), rows: [] as Row[] };
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const model = await xlsxEngine.parse(written.buffer);
  expect(result.selfCheck(model).ok).toBe(true);
  const sheet = model.sheets[0];
  const rows: Row[] = [];
  for (let r = 1; r <= sheet.rowCount; r++) {
    const row: Row = [];
    for (let c = 1; sheet.cells[`${r}:${c}`]; c++)
      row.push(sheet.cells[`${r}:${c}`].value as Value);
    rows.push(row);
  }
  return { conflicts: [] as string[], rows };
}

const HEAD: Row = ['Account', 'Debit', 'Credit', 'Memo'];
const JOURNAL: Row[] = [
  HEAD,
  ['Cash', 100, 0, 'x'],
  ['Revenue', 0, 100, 'x'],
  ['Cash', 200, 0, 'x'],
  ['Revenue', 0, 200, 'x'],
  ['Cash', 100, 0, 'x'],
  ['Revenue', 0, 100, 'x'],
];
const edit = (rows: Row[], r: number, c: number, value: Value): Row[] =>
  rows.map((row, i) => (i === r ? row.map((v, j) => (j === c ? value : v)) : row));

describe('a journal with no key: a label and an amount changed on one side, the memo on the other', () => {
  const relabelled = edit(edit(JOURNAL, 3, 0, 'Bank'), 3, 1, 250);
  const memo = edit(JOURNAL, 3, 3, 'checked');
  const both = edit(relabelled, 3, 3, 'checked');

  it('X1 the draft relabels row 4 and its amount; Main edits its memo: both arrive', async () => {
    const out = await merged(JOURNAL, memo, relabelled);
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(both);
  });

  it('the same, sides swapped: both arrive', async () => {
    const out = await merged(JOURNAL, relabelled, memo);
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(both);
  });

  it('a unique label changed with more besides is still another record (the rule unchanged)', async () => {
    const people: Row[] = [
      ['Name', 'Region', 'Amount', 'Memo'],
      ['Alice', 'North', 100, 'x'],
      ['Bob', 'South', 200, 'x'],
      ['Carol', 'East', 300, 'x'],
    ];
    const out = await merged(
      people,
      edit(people, 2, 3, 'checked'),
      edit(edit(edit(people, 2, 0, 'Zed'), 2, 1, 'West'), 2, 2, 999),
    );
    expect(out.conflicts.join(' ')).toMatch(/replaced/);
  });
});
