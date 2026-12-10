/**
 * The text in a structured reference's brackets is a column's name, never a
 * cell (review 7, M3). A table with the columns FY24 and FY25: a row inserted
 * above the table shifted Sales[FY24] to Sales[FY25], a real column, so the
 * check passed and the total read the other year.
 */
import { describe, expect, it } from 'vitest';
import { scanRefs } from '../../src/engine/xlsx/formula';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { tableBook } from './builders/table-book';

const refs = (formula: string): string[] =>
  scanRefs(formula).map((ref) => formula.slice(ref.start, ref.end));

describe('what the scan reads as a reference', () => {
  it.each([
    ['SUBTOTAL(109,Table1[FY24])', []],
    ['Table1[[#This Row],[FY24]]+A1', ['A1']],
    ['SUM(Table1[[FY24]:[FY25]])', []],
    ["Table1['[FY24']]*B2", ['B2']],
    ['[@FY24]+C3', ['C3']],
    ['[1]Sheet1!A5+D4', ['D4']],
  ])('%s: %j', (formula, expected) => {
    expect(refs(formula)).toEqual(expected);
  });
});

const book = (): Buffer =>
  tableBook({
    amountName: 'FY24',
    extraColumn: 'FY25',
    rows: [
      ['a', 1],
      ['b', 2],
      ['c', 3],
    ],
  });

describe('a row inserted or deleted in a table whose columns read as cells', () => {
  it.each([
    { kind: 'insertRow' as const, sheet: 'S1', row: 3 },
    { kind: 'deleteRow' as const, sheet: 'S1', row: 3 },
  ])('$kind 3 leaves the column’s name as it is', async (edit) => {
    const out = await applyEditsDetailed(book(), [edit]);
    const formulas = Object.values((await parseXlsx(out.buffer)).sheets[0].cells).flatMap((cell) =>
      cell.formula ? [cell.formula] : [],
    );
    expect(formulas).toContain('SUBTOTAL(109,Table1[FY24])');
  });
});
