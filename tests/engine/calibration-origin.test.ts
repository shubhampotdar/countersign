/**
 * Calibration finds each formula's place in Main's file when the draft
 * renamed the sheet and inserted a row (review 7, guard): the merged
 * formulas Main's change feeds are recalculated, held to the values Excel
 * stored where they were, and none is marked for being looked for in the
 * wrong place.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** A1:A4 inputs, A5 their sum, B1 A1*2, B5 A5+B1: stored as Excel computes them. */
const base = buildZip(
  oneSheet(
    '<sheetData>' +
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>' +
      '<row r="4"><c r="A4"><v>4</v></c></row>' +
      '<row r="5"><c r="A5"><f>SUM(A1:A4)</f><v>10</v></c><c r="B5"><f>A5+B1</f><v>12</v></c></row>' +
      '</sheetData>',
  ),
);

async function renamed(file: Buffer, name: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const xml = await (zip.file('xl/workbook.xml')?.async('string') ?? '');
  zip.file('xl/workbook.xml', xml.replace(/name="S1"/, `name="${name}"`));
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('calibration after the draft renamed the sheet and inserted a row', () => {
  it.each(['Renamed', 'Q1 2024'])(
    'as %s: Main’s typed value feeds the moved formulas, recalculated',
    async (name) => {
      const main = (
        await applyEditsDetailed(base, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '5' }])
      ).buffer;
      const inserted = (
        await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 3 }])
      ).buffer;
      const draft = await renamed(inserted, name);
      const result = xlsxEngine.merge(
        await parseXlsx(base),
        await parseXlsx(main),
        await parseXlsx(draft),
        {},
      );
      expect(result.unresolved).toEqual([]);
      const out = await result.write({ base, main, branch: draft });
      const merged = await parseXlsx(out.buffer);
      expect(merged.sheets[0].name).toBe(name);
      const cells = merged.sheets[0].cells;
      expect(cells['6:1']?.formula).toBe('SUM(A1:A5)');
      expect([cells['1:2']?.value, cells['6:1']?.value, cells['6:2']?.value]).toEqual([10, 14, 24]);
      expect(out.notRecalculated ?? []).toEqual([]);
      expect(result.selfCheck(merged).ok).toBe(true);
    },
  );
});
