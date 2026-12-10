/**
 * A formula the dependency graph does not see through is fed by a change
 * only when the change reaches what it reads (review 7, S4). Before, typing
 * a number or a label in a far empty cell marked every table and XLOOKUP
 * formula of the workbook "not recalculated".
 */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { tableBook } from './builders/table-book';

const real = (name: string): Buffer => readFileSync(`tests/fixtures/real/xlsx/${name}`);

describe('a value typed in a far empty cell marks nothing', () => {
  it.each([
    ['simple-monthly-budget.xlsx', 'Simple Monthly Budget', '5'],
    ['simple-monthly-budget.xlsx', 'Simple Monthly Budget', 'note'],
    ['xlookup.xlsx', 'Sheet3', '5'],
    ['StructuredReferences.xlsx', 'Formulas', '5'],
  ])('%s, %s!Z200 := %s', async (file, sheet, input) => {
    const out = await applyEditsDetailed(real(file), [{ kind: 'set', sheet, addr: 'Z200', input }]);
    expect(out.notRecalculated ?? []).toEqual([]);
  });
});

describe('a value typed in a table still reaches what reads the table', () => {
  it('through a defined name: the budget’s total expenses', async () => {
    const file = real('simple-monthly-budget.xlsx');
    const sheet = 'Simple Monthly Budget';
    const before = (await parseXlsx(file)).sheets.find((s) => s.name === sheet);
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet, addr: 'C11', input: '12345' },
    ]);
    const after = (await parseXlsx(out.buffer)).sheets.find((s) => s.name === sheet);
    const marked = (out.notRecalculated ?? []).some((cell) => cell.endsWith('!E4'));
    expect(marked || after?.cells['4:5']?.value !== before?.cells['4:5']?.value).toBe(true);
  });

  it('the total of the column is recalculated or marked, never left as it was', async () => {
    const out = await applyEditsDetailed(tableBook(), [
      { kind: 'set', sheet: 'S1', addr: 'B3', input: '20' },
    ]);
    const total = (await parseXlsx(out.buffer)).sheets[0].cells['5:2'];
    const marked = (out.notRecalculated ?? []).some((cell) => cell.includes('B5'));
    expect(marked || total?.value === 24).toBe(true);
  });
});
