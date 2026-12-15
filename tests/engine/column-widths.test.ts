/**
 * Column widths as the sheet part writes them (round 11). ExcelJS reads a
 * copy whose column spans are clipped to the last column the cells reach, so
 * a width past the cells was not in the model: a change to it compared as
 * no change, and a sheet whose cells were all deleted had no widths at all.
 */
import { describe, expect, it } from 'vitest';
import { widthRuns } from '../../src/engine/xlsx/column-widths';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const book = (cols: string, data = '<row r="1"><c r="A1"><v>5</v></c></row>'): Buffer =>
  buildZip(workbookParts([worksheet(`<cols>${cols}</cols><sheetData>${data}</sheetData>`)]));

/** One cell in A1; column A 24 wide and column E `w` wide. */
const widthOfE = (w: number): Buffer =>
  book(
    `<col min="1" max="1" width="24" customWidth="1"/><col min="5" max="5" width="${w}" customWidth="1"/>`,
  );

describe('column widths past the cells', () => {
  it('a width changed on a column past the last cell is a change', async () => {
    const diff = xlsxEngine.diff(await parseXlsx(widthOfE(10)), await parseXlsx(widthOfE(40)));
    expect(diff.summary).toContain('column widths on “S1”');
  });

  it('a span to the last column is read as one run', async () => {
    const model = await parseXlsx(book('<col min="1" max="16384" width="9" customWidth="1"/>'));
    expect(widthRuns(model.sheets[0])).toEqual([[1, 16384, 9]]);
  });

  it('a sheet with no cells keeps its widths', async () => {
    const model = await parseXlsx(book('<col min="2" max="3" width="30" customWidth="1"/>', ''));
    expect(widthRuns(model.sheets[0])).toEqual([[2, 3, 30]]);
  });
});
