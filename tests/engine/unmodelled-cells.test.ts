/**
 * What the engine does not model about a cell travels with it through a row
 * edit: an array formula keeps its range and its dynamic-array metadata (cm),
 * a data table keeps its range and input cells, and the data table's cells
 * are read as Excel shows them and named when a change may make them stale.
 * A row edit that cuts an array formula is refused by the patch writer, as
 * Excel refuses it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

async function sheetData(buffer: Buffer): Promise<string> {
  const xml = await must(
    (await JSZip.loadAsync(buffer)).file('xl/worksheets/sheet1.xml'),
    'sheet',
  ).async('string');
  return must(/<sheetData>([\s\S]*)<\/sheetData>/.exec(xml), 'sheetData')[1];
}

const book = (rows: string): Buffer =>
  buildZip(
    workbookParts([`<sheetData>${rows}</sheetData>`]).map((entry) =>
      entry.name === 'xl/worksheets/sheet1.xml'
        ? { ...entry, content: worksheet(`<sheetData>${rows}</sheetData>`) }
        : entry,
    ),
  );

describe('an array formula', () => {
  it('keeps its range and cm through a row insert far below it (xlookup.xlsx)', async () => {
    const buf = readFileSync(join(__dirname, '../fixtures/real/xlsx/xlookup.xlsx'));
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'Sheet1', row: 20 }]);
    expect(out.writer).toBe('patch');
    const data = await sheetData(out.buffer);
    expect(data).toContain(
      '<c r="C2" t="str" cm="1"><f t="array" ref="C2:D2">_xlfn.XLOOKUP(B2,B5:B14,C5:D14)</f><v>Dianne Pugh</v></c>',
    );
    expect(data).toContain('<c r="D2" t="str"><v>Finance</v></c>');
  });

  const multi = book(
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f><v>2</v></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>4</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>6</v></c></row>',
  );

  it('moves with rows inserted above it, its range with it', async () => {
    const out = await applyEditsDetailed(multi, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]);
    expect(out.writer).toBe('patch');
    expect(await sheetData(out.buffer)).toContain(
      '<c r="B2"><f t="array" ref="B2:B4">A2:A4*2</f><v>2</v></c>',
    );
  });

  it('is never cut: a row inserted inside it is refused, as Excel refuses it (array-cut.test.ts)', async () => {
    await expect(
      applyEditsDetailed(multi, [{ kind: 'insertRow', sheet: 'S1', row: 2 }]),
    ).rejects.toThrow("You can't change part of an array");
  });
});

describe('a what-if data table', () => {
  const file = book(
    '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*10</f><v>20</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>30</v></c></row>' +
      '<row r="4"><c r="A4"><v>4</v></c><c r="B4"><v>40</v></c></row>',
  );

  it('is read as Excel shows it, each cell =TABLE(row input, column input) with its value', async () => {
    const cells = (await parseXlsx(file)).sheets[0].cells;
    expect(cells['3:2']).toMatchObject({ formula: 'TABLE(,A1)', value: 30 });
    expect(cells['4:2']).toMatchObject({ formula: 'TABLE(,A1)', value: 40 });
  });

  it('is named not recalculated when its input changes', async () => {
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '5' },
    ]);
    expect(out.notRecalculated?.toSorted()).toEqual(["'S1'!B3", "'S1'!B4"]);
    expect(await sheetData(out.buffer)).toContain(
      '<f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>30</v>',
    );
  });

  it('moves with a row insert, its range and input cell with it', async () => {
    const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]);
    expect(out.writer).toBe('patch');
    const data = await sheetData(out.buffer);
    expect(data).toContain(
      '<c r="B4"><f t="dataTable" ref="B4:B5" dt2D="0" dtr="0" r1="A2"/><v>30</v></c>',
    );
    expect(data).toContain('<c r="B5"><v>40</v></c>');
  });
});
