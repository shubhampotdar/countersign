/**
 * The read model says whether a file asks to be recalculated when it is
 * opened (calcPr fullCalcOnLoad): every file the engine writes does, and a
 * file Excel recalculated and saved does not. The platform clears a "not
 * recalculated" mark when a version comes back without the request.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEdits } from '../../src/engine/xlsx/write';
import { itemParts } from './builders/items';
import { buildZip } from './builders/zip';

/** A one-sheet workbook whose calculation settings are `calcPr`. */
function book(calcPr: string): Buffer {
  const parts = itemParts({ sheets: [{ name: 'S', rows: [[1, 2]] }] });
  for (const part of parts)
    if (part.name === 'xl/workbook.xml')
      part.content = String(part.content).replace('<calcPr calcId="191029"/>', calcPr);
  return buildZip(parts);
}

describe('a file that asks to be recalculated on opening', () => {
  it('is marked when its calcPr says fullCalcOnLoad, as 1 or as true', async () => {
    for (const flag of ['1', 'true'])
      expect(
        (await parseXlsx(book(`<calcPr calcId="1" fullCalcOnLoad="${flag}"/>`))).recalcOnOpen,
      ).toBe(true);
  });

  it('is not marked when the request is absent or off', async () => {
    for (const calcPr of ['<calcPr calcId="1"/>', '<calcPr fullCalcOnLoad="0"/>', ''])
      expect((await parseXlsx(book(calcPr))).recalcOnOpen).toBeUndefined();
  });

  it('is marked on every file the engine writes', async () => {
    const written = await applyEdits(book('<calcPr calcId="1"/>'), [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '5' },
    ]);
    expect((await parseXlsx(written)).recalcOnOpen).toBe(true);
  });
});
