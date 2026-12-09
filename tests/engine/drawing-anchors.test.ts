/**
 * Pictures and charts anchored on rows that a merge deletes: their corners
 * must land where Excel puts them, not on whatever row moved into the place.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { addChartToXlsx } from '../../scripts/lib/xlsx-chart';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import type { AxisMap } from '../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { axisMapFromOrigins, type Origin } from '../../src/engine/xlsx/plan';
import { shiftDrawingAnchors } from '../../src/engine/xlsx/shift-refs';
import { applyEdits, writeXlsxTiered } from '../../src/engine/xlsx/write';
import { makeXlsx, must } from '../helpers';

/** A drawing with one picture whose corners are at these 0-based rows and offsets. */
const drawing = (from: [row: number, offset: number], to: [row: number, offset: number]): string =>
  '<xdr:wsDr><xdr:twoCellAnchor>' +
  `<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${from[0]}</xdr:row><xdr:rowOff>${from[1]}</xdr:rowOff></xdr:from>` +
  `<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${to[0]}</xdr:row><xdr:rowOff>${to[1]}</xdr:rowOff></xdr:to>` +
  '</xdr:twoCellAnchor></xdr:wsDr>';

/** Rows 1 to 10 with rows 3 and 4 deleted. */
function rowsWithout3And4(): AxisMap {
  const origins: Origin[] = [1, 2, 5, 6, 7, 8, 9, 10].map((main) => ({ main }));
  return axisMapFromOrigins(origins, 'main', 10);
}

describe('drawing anchors on deleted rows', () => {
  it('moves a corner on a deleted row to the top of the next row that survives', () => {
    // from: row 4 (deleted) 9525 EMU down; to: row 8, which becomes row 6
    const shifted = shiftDrawingAnchors(drawing([3, 9525], [7, 4800]), rowsWithout3And4());
    expect(shifted).toBe(drawing([2, 0], [5, 4800]));
  });

  it('collapses a picture whose rows were all deleted onto the row after them', () => {
    const shifted = shiftDrawingAnchors(drawing([2, 100], [3, 200]), rowsWithout3And4());
    expect(shifted).toBe(drawing([2, 0], [2, 0]));
  });

  it('keeps the chart in place when a merge deletes the rows it starts on', async () => {
    const rentRoll: (string | number)[][] = [['Tenant', 'Rent']];
    for (const [i, name] of ['Acme', 'Globex', 'Initech', 'Hooli', 'Umbrella', 'Wonka'].entries())
      rentRoll.push([name, 1000 * (i + 1)]);
    const base = await addChartToXlsx(
      await makeXlsx({ Inputs: [['Rate', 0.05]], 'Rent Roll': rentRoll }),
      {
        sheet: 'Rent Roll',
        title: 'Rent by tenant',
        categories: "'Rent Roll'!$A$2:$A$7",
        series: [{ name: 'Rent', values: "'Rent Roll'!$B$2:$B$7" }],
        // rows 4 to 13
        from: { col: 3, row: 3 },
        to: { col: 9, row: 12 },
      },
    );
    const main = await applyEdits(base, [
      { kind: 'set', sheet: 'Inputs', addr: 'B1', input: '6%' },
    ]);
    // the draft deletes Globex and Initech, rows 3 and 4: the chart starts on row 4
    const draft = await applyEdits(base, [
      { kind: 'deleteRow', sheet: 'Rent Roll', row: 3 },
      { kind: 'deleteRow', sheet: 'Rent Roll', row: 3 },
    ]);
    const [baseModel, mainModel, draftModel] = await Promise.all(
      [base, main, draft].map((file) => parseXlsx(file)),
    );
    const merge = mergeWorkbooks(baseModel, mainModel, draftModel);
    const written = await writeXlsxTiered(
      merge.model,
      merge.plan,
      { base, main, branch: draft },
      DEFAULT_LIMITS,
      mainModel,
    );
    expect(written.writer).toBe('patch');
    const zip = await JSZip.loadAsync(written.buffer);
    const xml = await must(zip.file('xl/drawings/drawing1.xml'), 'the drawing').async('string');
    // the chart now starts at the top of Hooli's row (row 3) and ends on row 11
    expect(xml).toContain(
      '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>',
    );
    expect(xml).toContain(
      '<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row>',
    );
  });
});
