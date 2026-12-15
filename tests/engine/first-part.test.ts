/**
 * One side gives a sheet its first part of its own (a link, a note, a table,
 * a picture) where the other side's sheet has no relationships part at all:
 * a missing relationships part is an empty one, so the merge is written, not
 * refused as a damaged file. Each kind, each side, with an edit on the other.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { newProblems } from './builders/valid';

/** A one-pixel PNG. */
const PIXEL = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64',
);

const KINDS = ['link', 'note', 'table', 'picture'] as const;
type Kind = (typeof KINDS)[number];

async function workbook(kind?: Kind): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Rent');
  for (let i = 1; i <= 5; i++) {
    sheet.getCell(`A${i}`).value = `r${i}`;
    sheet.getCell(`B${i}`).value = i * 100;
  }
  if (kind === 'link')
    sheet.getCell('A2').value = { text: 'r2', hyperlink: 'https://example.com/' };
  if (kind === 'note') sheet.getCell('A2').note = 'Paid monthly';
  if (kind === 'table')
    sheet.addTable({
      name: 'Fees',
      ref: 'D1',
      columns: [{ name: 'Item' }, { name: 'Amount' }],
      rows: [['Service', 120]],
    });
  if (kind === 'picture') {
    const image = wb.addImage({ buffer: PIXEL as unknown as ExcelJS.Buffer, extension: 'png' });
    sheet.addImage(image, 'F2:G4');
  }
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

describe.each(KINDS.flatMap((kind) => [[kind, 'branch'] as const, [kind, 'main'] as const]))(
  'the first %s on a sheet, added by %s',
  (kind, adder) => {
    it('is merged and written, not refused as damaged', async () => {
      const base = await workbook();
      const added = await workbook(kind);
      const edited = (
        await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Rent', addr: 'B3', input: '999' }])
      ).buffer;
      const files =
        adder === 'branch'
          ? { base, main: edited, branch: added }
          : { base, main: added, branch: edited };
      const [b, m, d] = await Promise.all(
        [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
      );
      const merged = xlsxEngine.merge(b, m, d, {});
      const written = await merged.write(files);
      const read = await parseXlsx(written.buffer);
      expect(read.sheets[0].cells['3:2']?.value).toBe(999);
      expect(newProblems(written.buffer, [files.main, files.branch], written.notices)).toEqual([]);
    });
  },
);
