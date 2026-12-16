/**
 * The self-check's not-carried list has a size ceiling whatever the file:
 * consecutive columns and rows are given as ranges (A:XFD, 1:1048576), the
 * same sentence on many sheets is said once for them all, and the list stops
 * at a fixed number of sentences with how many more there are.
 *
 * The ninth server look (p9-size): 200 sheets with every column hidden and
 * grouped on Main, then a merge the rebuild writes, gave 32.5 MB of it.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  boundedNotCarried,
  MAX_NOT_CARRIED,
  notCarriedTotal,
} from '../../src/engine/xlsx/selfcheck';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

const SHEETS = 200;

/** `SHEETS` sheets; with `cols`, every column of each hidden and grouped; with `note`, a sheet T with a note. */
async function book(options: { note?: boolean; b2?: number; cols?: boolean }): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.created = new Date(Date.UTC(2026, 11, 16));
  workbook.modified = workbook.created;
  for (let k = 0; k < SHEETS; k++) {
    const sheet = workbook.addWorksheet(`S${k}`);
    sheet.getCell('A1').value = 'a';
    sheet.getCell('B2').value = options.b2 ?? 2;
  }
  if (options.note) {
    const sheet = workbook.addWorksheet('T');
    sheet.getCell('A1').value = 'new';
    sheet.getCell('A1').note = 'a note';
  }
  const bytes = Buffer.from(await workbook.xlsx.writeBuffer());
  if (!options.cols) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files).filter((n) =>
    /^xl\/worksheets\/sheet\d+\.xml$/.test(n),
  )) {
    const xml = (await zip.file(name)?.async('string')) ?? '';
    zip.file(
      name,
      xml
        .replace(/<cols>.*?<\/cols>/, '')
        .replace(
          '<sheetData',
          '<cols><col min="1" max="16384" width="3" hidden="1" outlineLevel="1" customWidth="1"/></cols><sheetData',
        ),
    );
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

describe('the not-carried list of a merge over many sheets', () => {
  it('stays a few KB, however many columns and sheets it is about', async () => {
    const [base, main, draft] = await Promise.all([
      book({}),
      book({ cols: true, b2: 9 }),
      book({ note: true }),
    ]);
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    const notCarried = result.selfCheck(await xlsxEngine.parse(written.buffer)).notCarried ?? [];
    const size = JSON.stringify(notCarried).length;
    expect(size).toBeLessThan(8 * 1024);
    expect(notCarried.length).toBeLessThanOrEqual(MAX_NOT_CARRIED + 1);
    // the columns as a range, the 200 sheets said once
    expect(notCarried).toContain(
      'Main’s change to the hidden columns on “S0”, “S1”, “S2” and 197 more sheets (C:XFD) was not carried: the merged file has the draft’s.',
    );
    expect(notCarried.join('\n')).toContain(
      'the column widths on “S0”, “S1”, “S2” and 197 more sheets',
    );
    expect(notCarried.length).toBeLessThan(10);
  }, 120_000);
});

describe('the not-carried list’s ceiling', () => {
  it('past the most sentences, the first only, every one real; the total beside it counts things', () => {
    const many = Array.from({ length: 100 }, (_, i) => `The thing ${i} was not carried.`);
    const bounded = boundedNotCarried(many, []);
    expect(bounded).toHaveLength(MAX_NOT_CARRIED);
    expect(bounded.every((line) => /^The thing \d+ was not carried\.$/.test(line))).toBe(true);
    expect(notCarriedTotal(many)).toBe(100);
    // one thing on two sheets: one sentence, two things
    const two = [
      'The page setup on “A” was not carried.',
      'The page setup on “B” was not carried.',
    ];
    expect(boundedNotCarried(two, ['A', 'B'])).toHaveLength(1);
    expect(notCarriedTotal(two)).toBe(2);
  });

  it('a sentence longer than the most is cut, the same sentence on two sheets said once', () => {
    const long = `The ${'x'.repeat(5000)} was not carried.`;
    const [cut, both] = boundedNotCarried(
      [long, 'The page setup on “A” was not carried.', 'The page setup on “B” was not carried.'],
      ['A', 'B'],
    );
    expect(cut.length).toBeLessThanOrEqual(1000);
    expect(cut.endsWith('…')).toBe(true);
    expect(both).toBe('The page setup on “A” and “B” was not carried.');
  });
});
