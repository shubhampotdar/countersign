/**
 * A row of formulas all rewritten, in the same columns, where both
 * versions hold as many rows there (eleventh review, should 2): the same
 * row edited, not a row deleted and another inserted. On the last row of a
 * sheet nothing below tells them apart, so it read as a delete and an
 * insert, and a chart anchored below moved up a row in the merge.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { cellKey } from '../../src/engine/xlsx/types';

async function book(last: ExcelJS.CellFormulaValue, below?: number): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Out');
  sheet.getCell('A1').value = 1;
  sheet.getCell('B1').value = { formula: 'A1*10', result: 10 };
  sheet.getCell('B2').value = { formula: 'SUM(A1:A3)', result: 1 };
  sheet.getCell('B3').value = { formula: 'A1*2', result: 2 };
  sheet.getCell('B4').value = last;
  if (below !== undefined) sheet.getCell('C9').value = below;
  return Buffer.from(await wb.xlsx.writeBuffer());
}

const LINK: ExcelJS.CellFormulaValue = { formula: 'HYPERLINK("#Out!A1","go")', result: 'go' };
const TIMES: ExcelJS.CellFormulaValue = { formula: 'A1*3', result: 3 };

describe.each([['the last row', LINK, TIMES]])('%s rewritten', (_, before, after) => {
  it('compares as the cell changed, no row deleted or inserted', async () => {
    const [base, draft] = await Promise.all(
      [book(before), book(after)].map(async (bytes) => xlsxEngine.parse(await bytes)),
    );
    const diff = xlsxEngine.diff(base, draft);
    const sheet = diff.sheets[0];
    expect(sheet.counts.rowsInserted ?? 0).toBe(0);
    expect(sheet.counts.rowsDeleted ?? 0).toBe(0);
  });

  it('merges as the cell changed: Main’s cell below stays where it is', async () => {
    const files = await Promise.all([book(before), book(before, 7), book(after)]);
    const [base, main, draft] = await Promise.all(files.map((bytes) => xlsxEngine.parse(bytes)));
    const merged = xlsxEngine.merge(base, main, draft, {});
    expect(merged.conflicts).toEqual([]);
    const written = await merged.write({ base: files[0], main: files[1], branch: files[2] });
    const again = (await xlsxEngine.parse(written.buffer)).sheets[0].cells;
    expect(again[cellKey(4, 2)]?.formula).toBe(after.formula);
    expect(again[cellKey(9, 3)]?.value).toBe(7);
    expect(again[cellKey(8, 3)]).toBeUndefined();
  });
});
