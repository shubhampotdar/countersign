/**
 * A cell typed below a sheet's data is not a run of rows appended above what
 * lies beyond (review 7, decided in round five). Before, the side that typed
 * past the end was read as having added rows there, and every position past
 * the old end (a data validation, a conditional format, a merged range, a
 * name) as moved down by as many: a merge with the other side's row change
 * asked about a rule neither side changed, and two of its three choices put
 * the rule on rows that never had it.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { CellEdit } from '../../src/engine/xlsx/edits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** Merge `main` and `draft` edits of `base`: what the merged file holds where. */
async function merged(base: Buffer, mainEdits: CellEdit[], draftEdits: CellEdit[]) {
  const main = (await applyEditsDetailed(base, mainEdits)).buffer;
  const draft = (await applyEditsDetailed(base, draftEdits)).buffer;
  const result = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  expect(result.unresolved.map((conflict) => conflict.description)).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  const model = await parseXlsx(out.buffer);
  expect(result.selfCheck(model).ok).toBe(true);
  const zip = await JSZip.loadAsync(out.buffer);
  return {
    sheet: (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '',
    workbook: (await zip.file('xl/workbook.xml')?.async('string')) ?? '',
    model,
  };
}

const sqrefs = (xml: string): string[] =>
  [...xml.matchAll(/sqref="([^"]*)"/g)].map((match) => match[1]).toSorted();

/** Where a typed number is in the merged sheet, as row:column. */
const at = (model: Awaited<ReturnType<typeof parseXlsx>>, value: number): string[] =>
  Object.values(model.sheets[0].cells)
    .filter((cell) => cell.value === value)
    .map((cell) => `${cell.r}:${cell.c}`);

/** A1:A5 data; past it a validation on B9, a conditional format on C10, a merged range D9:E9, a name on $B$9. */
const built = buildZip(
  oneSheet(
    '<sheetData>' +
      [1, 2, 3, 4, 5].map((r) => `<row r="${r}"><c r="A${r}"><v>${r * 10}</v></c></row>`).join('') +
      '</sheetData><mergeCells count="1"><mergeCell ref="D9:E9"/></mergeCells>' +
      '<conditionalFormatting sqref="C10"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="B9"><formula1>0</formula1></dataValidation></dataValidations>',
    '<definedNames><definedName name="Rate">S1!$B$9</definedName></definedNames>',
  ),
);

const type = (addr: string, input: string): CellEdit => ({ kind: 'set', sheet: 'S1', addr, input });

describe('a cell typed below the data, against a row change on the other side', () => {
  it('DataValidations-49244: Main types H41, the draft inserts row 37: the rule moves with the draft only', async () => {
    const base = readFileSync('tests/fixtures/real/xlsx/DataValidations-49244.xlsx');
    const out = await merged(
      base,
      [{ kind: 'set', sheet: 'Sheet1', addr: 'H41', input: '42' }],
      [{ kind: 'insertRow', sheet: 'Sheet1', row: 37 }],
    );
    expect(sqrefs(out.sheet)).toContain('B41');
    expect(sqrefs(out.sheet)).not.toContain('B45');
    expect(sqrefs(out.sheet)).not.toContain('B46');
  });

  it.each([
    ['Main types far below, the draft inserts row 2', 'main', 'insertRow', 2, 1, 1],
    ['the draft types far below, Main inserts row 2', 'draft', 'insertRow', 2, 1, 1],
    ['Main types far below, the draft deletes row 2', 'main', 'deleteRow', 2, -1, -1],
    ['the draft types far below, Main deletes row 2', 'draft', 'deleteRow', 2, -1, -1],
    // a row inserted or deleted below every cell moves no cell, so a typed cell keeps its row
    ['Main types far below, the draft inserts row 7', 'main', 'insertRow', 7, 1, 0],
    ['the draft types far below, Main inserts row 7', 'draft', 'insertRow', 7, 1, 0],
    ['Main types far below, the draft deletes row 7', 'main', 'deleteRow', 7, -1, 0],
    ['the draft types far below, Main deletes row 7', 'draft', 'deleteRow', 7, -1, 0],
  ] as const)(
    '%s: everything past the data moves with the row change alone',
    async (_name, typer, kind, row, shift, typedShift) => {
      const typed = [type('Z20', '777'), type('B30', '888')];
      const moved: CellEdit[] = [{ kind, sheet: 'S1', row }];
      const out = await merged(
        built,
        typer === 'main' ? typed : moved,
        typer === 'main' ? moved : typed,
      );
      expect(sqrefs(out.sheet)).toEqual([`B${9 + shift}`, `C${10 + shift}`]);
      expect(out.sheet).toContain(`<mergeCell ref="D${9 + shift}:E${9 + shift}"/>`);
      // the sheet's name may be written quoted
      expect(
        out.workbook.match(/<definedName [^>]*>[^<]*/g)?.map((name) => name.replaceAll("'", '')),
      ).toEqual([`<definedName name="Rate">S1!$B$${9 + shift}`]);
      // a typed cell moves with its row when the row change moved cells, and keeps it otherwise
      expect(at(out.model, 777)).toEqual([`${20 + typedShift}:26`]);
      expect(at(out.model, 888)).toEqual([`${30 + typedShift}:2`]);
    },
  );
});

describe('a row deleted below the data, as an edit', () => {
  it('moves what lies past it up, as inserting one there moves it down', async () => {
    // before, a deleted row past the last cell moved nothing: the rows had no kept row after it
    const out = await applyEditsDetailed(built, [{ kind: 'deleteRow', sheet: 'S1', row: 7 }]);
    const zip = await JSZip.loadAsync(out.buffer);
    const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    expect(sqrefs(sheet)).toEqual(['B8', 'C9']);
    expect(sheet).toContain('<mergeCell ref="D8:E8"/>');
  });
});
