/**
 * The self-check compares notes and tables on what they say, not on how a
 * part writes them (the twelfth review, should 7): a note the merge carried
 * is not named as lost because the writer kept its spaces or listed an empty
 * author first, and a table holding both sides' column changes is not
 * "neither side's".
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { itemWorkbook } from './builders/items';
import { tableBook, withColumnInserted } from './builders/table-book';

async function notCarried(base: Buffer, main: Buffer, draft: Buffer): Promise<string[]> {
  const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(models[0], models[1], models[2], {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  expect(written.lost ?? []).toEqual([]);
  return result.selfCheck(await xlsxEngine.parse(written.buffer)).notCarried ?? [];
}

const rows: Array<Array<string | number>> = [
  ['Item', 'Amt'],
  ['a', 1],
  ['b', 2],
  ['c', 3],
];
const book = (
  options: { name?: string; rows?: typeof rows; notes?: Record<string, string> } = {},
) =>
  itemWorkbook({
    sheets: [
      { name: options.name ?? 'S', rows: options.rows ?? rows, notes: options.notes },
      { name: 'Out', rows: [['x']] },
    ],
  });
const edited = [rows[0], ['a', 9], ...rows.slice(2)];

describe('notes the merge carried', () => {
  it.each<[string, Buffer, Buffer, Buffer]>([
    [
      'the draft adds one, Main edits a cell',
      book(),
      book({ rows: edited }),
      book({ notes: { B3: 'check' } }),
    ],
    [
      'the draft rewords one, Main edits a cell',
      book({ notes: { B3: 'x' } }),
      book({ notes: { B3: 'x' }, rows: edited }),
      book({ notes: { B3: 'y' } }),
    ],
    [
      'the draft adds one, Main renames the sheet',
      book(),
      book({ name: 'Sales' }),
      book({ notes: { B3: 'check' } }),
    ],
  ])('%s: nothing named', async (_what, base, main, draft) => {
    expect(await notCarried(base, main, draft)).toEqual([]);
  });
});

describe('a table holding both sides’ column changes', () => {
  const base = tableBook({ note: 'base' });
  it('the draft inserts a column, Main renames another: nothing named', async () => {
    expect(
      await notCarried(
        base,
        tableBook({ note: 'base', amountName: 'Amount' }),
        await withColumnInserted(base, 'B'),
      ),
    ).toEqual([]);
  });

  it('Main inserts a column, the draft renames another: nothing named', async () => {
    expect(
      await notCarried(
        base,
        await withColumnInserted(base, 'B'),
        tableBook({ note: 'base', amountName: 'Amount' }),
      ),
    ).toEqual([]);
  });

  it('both insert a column at one place under different names: nothing named', async () => {
    expect(
      await notCarried(
        base,
        await withColumnInserted(base, 'B', { name: 'M' }),
        await withColumnInserted(base, 'B', { name: 'D' }),
      ),
    ).toEqual([]);
  });
});
