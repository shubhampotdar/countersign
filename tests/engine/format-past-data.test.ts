/**
 * Formats past the last value (eleventh review, must 5): an empty cell the
 * draft filled below or right of the data, and a row's or a column's own
 * style there, reach the merged file whichever writer writes it, while Main
 * changed a value of its own, and nothing is named as not carried.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { cellKey } from '../../src/engine/xlsx/types';

const YELLOW: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };

async function book(change: (sheet: ExcelJS.Worksheet, wb: ExcelJS.Workbook) => void) {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('S');
  sheet.getCell('A1').value = 'Item';
  sheet.getCell('B1').value = 'Amt';
  for (let r = 2; r <= 6; r++) {
    sheet.getCell(`A${r}`).value = `i${r}`;
    sheet.getCell(`B${r}`).value = r * 10;
  }
  change(sheet, wb);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/** A solid fill's colour, or null. */
const argb = (fill: ExcelJS.Fill | undefined): string | null =>
  fill?.type === 'pattern' ? (fill.fgColor?.argb ?? null) : null;

/** The fill at a place, a row's or a column's as Excel would show it on an empty cell there. */
async function fills(bytes: Buffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);
  const sheet = wb.getWorksheet('S');
  return {
    C2: argb(sheet?.getCell('C2').fill),
    A12: argb(sheet?.getCell('A12').fill),
    G3: argb(sheet?.getCell('G3').fill),
    row14: argb(sheet?.getRow(14).fill),
    colJ: argb(sheet?.getColumn('J').fill),
    numFmtC3: sheet?.getCell('C3').numFmt ?? null,
  };
}

/**
 * Row 14's own style, as Excel writes a formatted empty row (ExcelJS writes
 * none): the style A12's fill has.
 */
async function withRowStyle(bytes: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(path)?.async('string')) ?? '';
  const style = /<c r="A12" s="(\d+)"/.exec(xml)?.[1];
  expect(style).toBeDefined();
  zip.file(
    path,
    xml.replace('</sheetData>', `<row r="14" s="${style}" customFormat="1"/></sheetData>`),
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const draftChanges = (sheet: ExcelJS.Worksheet) => {
  sheet.getCell('C2').fill = YELLOW;
  sheet.getCell('C3').numFmt = '0.00%';
  sheet.getCell('A12').fill = YELLOW;
  sheet.getCell('G3').fill = YELLOW;
  sheet.getColumn('J').fill = YELLOW;
};

describe.each([
  ['the patch writer', 'patch', false],
  ['the rebuild', 'rebuild', true],
])('formats the draft set past the data, written by %s', (_, writer, addSheet) => {
  it('reach the merged file, and nothing is named as not carried', async () => {
    const base = await book(() => {});
    const main = await book((sheet) => {
      sheet.getCell('B3').value = 99;
    });
    const draft = await withRowStyle(
      await book((sheet, wb) => {
        draftChanges(sheet);
        // a sheet with a note of its own sends the merge to the rebuild
        if (addSheet) {
          const notes = wb.addWorksheet('Notes');
          notes.getCell('A1').value = 'see';
          notes.getCell('A1').note = 'a note';
        }
      }),
    );
    const [b, m, d] = await Promise.all([base, main, draft].map((x) => xlsxEngine.parse(x)));
    const merged = xlsxEngine.merge(b, m, d, {});
    const written = await merged.write({ base, main, branch: draft });
    expect(written.writer).toBe(writer);
    expect(await fills(written.buffer)).toEqual({
      C2: 'FFFFFF00',
      A12: 'FFFFFF00',
      G3: 'FFFFFF00',
      row14: 'FFFFFF00',
      colJ: 'FFFFFF00',
      numFmtC3: '0.00%',
    });
    const check = merged.selfCheck(await xlsxEngine.parse(written.buffer));
    // what is said about this sheet's formats: the added sheet's own notices are must B's
    expect(
      (check.notCarried ?? []).filter(
        (line) => /“S”/.test(line) && /format|style|row|column/.test(line),
      ),
    ).toEqual([]);
    expect((await xlsxEngine.parse(written.buffer)).sheets[0].cells[cellKey(3, 2)]?.value).toBe(99);
  });
});
