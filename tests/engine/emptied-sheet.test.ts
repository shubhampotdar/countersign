/**
 * A row deleted that held every cell a sheet has (round 11, 58325_db.xlsx's
 * one-cell sheet): the sheet's size is counted from its cells, so the new
 * version has none, and the alignment read every line of the old one as
 * deleted. Its empty first row was taken as deleted with the row below it,
 * which moved the rules below up by two, and its columns as deleted with
 * the cell, though their widths stay. One answer for the end of the data
 * (pastTheEnd, in the alignment itself) and a column's width as the sign
 * it stayed: the other side's typing below merges cleanly, and the rules
 * move up by the one row deleted.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** One cell, B2, under an empty first row; two columns with widths; a rule on A4 and a name on A8. */
const base = (): Buffer =>
  buildZip(
    workbookParts(
      [
        worksheet(
          '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="79" customWidth="1"/></cols>' +
            '<sheetData><row r="2"><c r="B2"><v>5</v></c></row></sheetData>' +
            '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="A4"><formula1>0</formula1></dataValidation></dataValidations>',
        ),
      ],
      '<definedNames><definedName name="BelowTheData">S1!$A$8</definedName></definedNames>',
    ),
  );

describe('a row deleted that held every cell of its sheet', () => {
  it.each(['main', 'draft'] as const)(
    'merges with typing below it on the other side (typed on %s)',
    async (typer) => {
      const file = base();
      const deleted = (await applyEditsDetailed(file, [{ kind: 'deleteRow', sheet: 'S1', row: 2 }]))
        .buffer;
      const typed = (
        await applyEditsDetailed(file, [{ kind: 'set', sheet: 'S1', addr: 'C9', input: '7' }])
      ).buffer;
      const [main, draft] = typer === 'main' ? [typed, deleted] : [deleted, typed];
      const result = xlsxEngine.merge(
        await parseXlsx(file),
        await parseXlsx(main),
        await parseXlsx(draft),
        {},
      );
      expect(result.unresolved.map((conflict) => conflict.description)).toEqual([]);
      const merged = await parseXlsx(
        (await result.write({ base: file, main, branch: draft })).buffer,
      );
      const sheet = merged.sheets[0];
      // the deleted row's cell is gone, the typed one moved up with the rows below
      expect(Object.values(sheet.cells).map((cell) => [cell.r, cell.c, cell.value])).toEqual([
        [8, 3, 7],
      ]);
      expect(sheet.validations?.map((rule) => rule.ref)).toEqual(['A3']);
      expect(merged.names?.find((name) => name.name === 'BelowTheData')?.formula).toMatch(
        /\$A\$7$/,
      );
    },
  );
});
