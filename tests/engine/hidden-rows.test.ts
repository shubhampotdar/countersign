/**
 * A row the draft hid changes what SUBTOTAL(109, …) and AGGREGATE count
 * (review 7, S8). The engine does not compute visibility, so a merge that
 * hides or shows a row such a formula covers marks it not recalculated and
 * asks Excel to recalculate on opening. Before, it kept Main's value, marked
 * nothing and the check passed.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { itemWorkbook } from './builders/items';

async function book(a1: string, total: number, hideRow3 = false): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    itemWorkbook({
      sheets: [
        {
          name: 'S',
          rows: [
            [a1, 0],
            ['a', 1],
            ['b', 2],
            ['c', 3],
            ['d', 4],
          ],
        },
      ],
    }),
  );
  const path = 'xl/worksheets/sheet1.xml';
  let xml = await (zip.file(path)?.async('string') ?? '');
  xml = xml.replace(
    /<c r="B1"[^>]*>.*?<\/c>/,
    `<c r="B1"><f>SUBTOTAL(109,B2:B5)</f><v>${total}</v></c>`,
  );
  if (hideRow3) xml = xml.replace('<row r="3"', '<row r="3" hidden="1"');
  zip.file(path, xml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('a row the draft hid', () => {
  it('marks the SUBTOTAL that covers it and asks Excel to recalculate', async () => {
    const [base, main, draft] = await Promise.all([
      book('h', 10),
      book('MAIN', 10),
      book('h', 8, true),
    ]);
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const out = await result.write({ base, main, branch: draft });
    const zip = await JSZip.loadAsync(out.buffer);
    expect(await (zip.file('xl/worksheets/sheet1.xml')?.async('string') ?? '')).toMatch(
      /<row r="3"[^>]*hidden="1"/,
    );
    expect(out.notRecalculated ?? []).toContain('S!B1');
    expect(await (zip.file('xl/workbook.xml')?.async('string') ?? '')).toMatch(
      /fullCalcOnLoad="1"/,
    );
  });
});
