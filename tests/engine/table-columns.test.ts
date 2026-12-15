/**
 * A column inserted or deleted inside an Excel table, on the patch writer:
 * the table's range and its columns (a new one named and numbered as Excel
 * does), its filter and sort, its totals row and its calculated columns, and
 * the structured references to a deleted column, which break as Excel breaks
 * them, or the merge says why it cannot.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { tableBook, withColumnDeleted, withColumnInserted } from './builders/table-book';

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const result = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const table = (await zip.file('xl/tables/table1.xml')?.async('string')) ?? '';
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
  const check = result.selfCheck(await parseXlsx(written.buffer));
  return { result, written, table, sheet, check };
}

/** The table's columns, as [id, name]. */
const columnsOf = (table: string): Array<[string, string]> =>
  [...table.matchAll(/<tableColumn id="(\d+)" name="([^"]*)"/g)].map((m) => [m[1], m[2]]);

const rows: Array<[string, number]> = [
  ['a', 1],
  ['b', 2],
  ['c', 3],
];
const longer: Array<[string, number]> = [...rows, ['d', 4]];

describe('a column inserted inside an Excel table', () => {
  it('is patched: the table widens with the draft’s column, named and numbered', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'main' });
    const draft = await withColumnInserted(base, 'B');
    const { written, table, sheet, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('ref="A1:C5"');
    expect(table).toContain('<autoFilter ref="A1:C4"');
    expect(table).toContain('<tableColumns count="3">');
    expect(columnsOf(table)).toEqual([
      ['1', 'Name'],
      ['99', 'Note'],
      ['2', 'Amt'],
    ]);
    // the totals row's formula names the column, not its place
    expect(sheet).toMatch(/<c r="C5"[^>]*><f>SUBTOTAL\(109,Table1\[Amt\]\)<\/f>/);
    expect(check.ok).toBe(true);
  });

  it('while Main adds a record to the table: both in it', async () => {
    const base = tableBook({ note: 'base', rows });
    const main = tableBook({ note: 'base', rows: longer });
    const draft = await withColumnInserted(base, 'B');
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    // the draft's change to the table is the column, which Main's table has once moved: nothing lost
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('ref="A1:C6"');
    expect(columnsOf(table).map(([, name]) => name)).toEqual(['Name', 'Note', 'Amt']);
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
  });

  it('by Main, with the draft changing a cell: Main’s table as it is', async () => {
    const base = tableBook({ note: 'base' });
    const main = await withColumnInserted(base, 'B');
    const draft = tableBook({ note: 'draft' });
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(columnsOf(table).map(([, name]) => name)).toEqual(['Name', 'Note', 'Amt']);
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
  });

  it('a calculated column: its formula comes with it', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'main' });
    const draft = await withColumnInserted(base, 'C', {
      name: 'Twice',
      id: 3,
      formula: 'Table1[[#This Row],[Amt]]*2',
    });
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(table).toContain('ref="A1:C5"');
    expect(table).toContain(
      '<tableColumn id="3" name="Twice"><calculatedColumnFormula>Table1[[#This Row],[Amt]]*2</calculatedColumnFormula></tableColumn>',
    );
    expect(check.ok).toBe(true);
  });

  it('Main’s filter keeps to its column, in Main’s restyled table', async () => {
    const base = tableBook({ note: 'base', filtered: true });
    const main = tableBook({ note: 'main', filtered: true, style: 'TableStyleLight9' });
    const draft = await withColumnInserted(base, 'B');
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('TableStyleLight9');
    expect(table).toContain('ref="A1:C5"');
    // the amount was the table's second column (colId 1) and is now its third
    expect(table).toContain('<filterColumn colId="2">');
    expect(check.ok).toBe(true);
  });

  it('a new column whose id Main already gave its own: numbered anew', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'base', extraColumn: 'Tax' });
    const draft = await withColumnInserted(base, 'B', { id: 3 });
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    const columns = columnsOf(table);
    expect(columns.map(([, name]) => name)).toEqual(['Name', 'Note', 'Amt', 'Tax']);
    expect(new Set(columns.map(([id]) => id)).size).toBe(4);
    expect(check.ok).toBe(true);
  });
});

describe('a column deleted inside an Excel table', () => {
  it('is patched: the table narrows, the column’s definition gone', async () => {
    const base = tableBook({ note: 'base', extraColumn: 'Tax' });
    const main = tableBook({ note: 'main', extraColumn: 'Tax', style: 'TableStyleLight9' });
    const draft = await withColumnDeleted(base, 'C');
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('TableStyleLight9');
    expect(table).toContain('ref="A1:B5"');
    expect(table).toContain('<tableColumns count="2">');
    expect(columnsOf(table)).toEqual([
      ['1', 'Name'],
      ['2', 'Amt'],
    ]);
    expect(check.ok).toBe(true);
  });

  it('a calculated column reading it breaks, as Excel breaks it', async () => {
    const base = tableBook({ note: 'base', calculated: 'Twice' });
    const main = tableBook({ note: 'main', calculated: 'Twice', style: 'TableStyleLight9' });
    const draft = await withColumnDeleted(base, 'B');
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('TableStyleLight9');
    expect(columnsOf(table).map(([, name]) => name)).toEqual(['Name', 'Twice']);
    expect(table).toContain('<calculatedColumnFormula>#REF!*2</calculatedColumnFormula>');
    expect(table).not.toContain('[Amt]');
    expect(check.ok).toBe(true);
  });

  it('Main’s filter on the deleted column goes with it', async () => {
    const base = tableBook({ note: 'base', extraColumn: 'Tax', filtered: true });
    const main = tableBook({
      note: 'main',
      extraColumn: 'Tax',
      filtered: true,
      style: 'TableStyleLight9',
    });
    const draft = await withColumnDeleted(base, 'B');
    const { written, table, check } = await merged(base, main, draft);
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(table).toContain('TableStyleLight9');
    expect(table).not.toContain('<filterColumn');
    expect(check.ok).toBe(true);
  });

  it('a formula Main added naming it: broken and named, never a file Excel repairs', async () => {
    const base = tableBook({ note: 'base', extraColumn: 'Tax' });
    const main = tableBook({
      note: 'base',
      extraColumn: 'Tax',
      cells: { G1: 'x' },
    });
    // Main's new formula reads the column the draft deletes
    const mainBook = await JSZip.loadAsync(main);
    const mainSheet = (await mainBook.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    mainBook.file(
      'xl/worksheets/sheet1.xml',
      mainSheet.replace('</row>', '<c r="G1"><f>SUM(Table1[Tax])</f><v>0</v></c></row>'),
    );
    const mainWithFormula = await mainBook.generateAsync({ type: 'nodebuffer' });
    const draft = await withColumnDeleted(base, 'C');
    const { result, written, sheet, check } = await merged(base, mainWithFormula, draft);
    expect(written.writer).toBe('patch');
    // a conflict that says why, and the formula broken as Excel breaks it (the column G moved to F)
    expect(result.unresolved.map((conflict) => conflict.description)).toEqual([
      'Main has a formula here that uses the table column “Table1[Tax]”, which the other side deleted, so it would break (#REF!).',
    ]);
    expect(sheet).toMatch(/<c r="F1"[^>]*><f>SUM\(#REF!\)<\/f>/);
    expect(check.residue.join('\n')).not.toMatch(/names no (table|column)/);
  });
});
