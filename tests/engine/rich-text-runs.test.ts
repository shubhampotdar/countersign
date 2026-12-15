/**
 * A cell's content is its value and its rich-text runs (eleventh review,
 * must 2). The draft striking a word through is carried whatever Main
 * changed elsewhere, by both writers and through rows Main inserted; Main
 * rewording the cell the draft reformatted is a conflict, never a silent
 * winner; and the comparison lists a reformatting of the runs.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';

const STRUCK = { richText: [{ text: 'Approved', font: { strike: true } }] };

/** Sheet S: A1 “Approved” (struck through when `struck`), A2 a clause, B1 a number. */
async function workbook(
  options: { struck?: boolean; a1?: string; a2?: string; b1?: number; notedSheet?: boolean } = {},
) {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('S');
  sheet.getCell('A1').value = options.struck
    ? (STRUCK as ExcelJS.CellRichTextValue)
    : (options.a1 ?? 'Approved');
  sheet.getCell('A2').value = options.a2 ?? 'Clause 4';
  sheet.getCell('B1').value = options.b1 ?? 5;
  sheet.getCell('C1').value = 'note';
  // a sheet with a note of its own, which the patch writer does not bring in
  if (options.notedSheet) wb.addWorksheet('Notes').getCell('A1').note = 'Added';
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

const struckAt = (model: WorkbookModel, key: string): boolean =>
  !!model.sheets[0].cells[key]?.runs?.some((run) => run.font?.strike);

async function merge(base: Buffer, main: Buffer, branch: Buffer) {
  const files = { base, main, branch };
  const [b, m, d] = await Promise.all([base, main, branch].map((file) => parseXlsx(file)));
  return { merged: xlsxEngine.merge(b, m, d, {}), files };
}

describe('rich text runs', () => {
  it('are read from the file, and a reformatting is a change the comparison lists', async () => {
    const [plain, struck] = await Promise.all([
      parseXlsx(await workbook()),
      parseXlsx(await workbook({ struck: true })),
    ]);
    expect(struckAt(struck, '1:1')).toBe(true);
    expect(plain.sheets[0].cells['1:1']?.runs).toBeUndefined();
    const diff = diffWorkbooks(plain, struck);
    expect(diff.sheets[0].changes.map((change) => change.newAddr)).toEqual(['A1']);
  });

  it.each([
    ['Main changes another cell', { b1: 6 }],
    ['Main rewrites another cell’s text', { a2: 'Clause 4 (amended)' }],
  ])('the draft’s, carried when %s', async (_, mainChange) => {
    const { merged, files } = await merge(
      await workbook(),
      await workbook(mainChange),
      await workbook({ struck: true }),
    );
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    expect(struckAt(read, '1:1')).toBe(true);
    expect(read.sheets[0].cells['1:1']?.value).toBe('Approved');
    expect(merged.selfCheck(read).residue).toEqual([]);
  });

  it('Main’s, kept when the draft changes another cell', async () => {
    const { merged, files } = await merge(
      await workbook(),
      await workbook({ struck: true }),
      await workbook({ b1: 6 }),
    );
    const read = await parseXlsx((await merged.write(files)).buffer);
    expect(struckAt(read, '1:1')).toBe(true);
    expect(read.sheets[0].cells['1:2']?.value).toBe(6);
    expect(merged.selfCheck(read).residue).toEqual([]);
  });

  it('the draft’s, carried through a row Main inserted above', async () => {
    const base = await workbook();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S', row: 1 }]))
      .buffer;
    const { merged, files } = await merge(base, main, await workbook({ struck: true }));
    expect(merged.unresolved).toEqual([]);
    const read = await parseXlsx((await merged.write(files)).buffer);
    expect(struckAt(read, '2:1')).toBe(true);
    expect(merged.selfCheck(read).residue).toEqual([]);
  });

  it('the draft’s, carried by the rebuild writer too', async () => {
    const base = await workbook();
    // the draft also adds a sheet with a note: the merge is rebuilt
    const { merged, files } = await merge(
      base,
      await workbook({ b1: 6 }),
      await workbook({ struck: true, notedSheet: true }),
    );
    const written = await merged.write(files);
    expect(written.writer).toBe('rebuild');
    const read = await parseXlsx(written.buffer);
    expect(struckAt(read, '1:1')).toBe(true);
    expect(merged.selfCheck(read).residue).toEqual([]);
  });

  it('Main rewording the cell the draft reformatted is a conflict', async () => {
    const { merged } = await merge(
      await workbook(),
      await workbook({ a1: 'Approved by the board' }),
      await workbook({ struck: true }),
    );
    expect(merged.unresolved.map((conflict) => conflict.location)).toEqual(['A1']);
  });
});
