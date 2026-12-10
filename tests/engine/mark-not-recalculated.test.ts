/**
 * A stored version read again holds no marks of what its write could not
 * recalculate: the bytes cannot say. `markNotRecalculated` puts back the
 * marks the write reported (WriteOutcome.notRecalculated), so the diff and the
 * checks treat the version as they treat it straight from the write.
 */
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { markNotRecalculated, staleCells } from '../../src/engine/xlsx/recalc';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const formulaErrors = must(
  xlsxChecks.find((check) => check.key === 'xlsx.formula-errors'),
  'the check',
);

// a sheet whose name needs quoting, and a formula the engine cannot compute
const file = buildZip(
  workbookParts(['']).map((entry) => {
    if (entry.name === 'xl/workbook.xml')
      return { ...entry, content: String(entry.content).replace(/name="S1"/, 'name="Rent Roll"') };
    if (entry.name === 'xl/worksheets/sheet1.xml')
      return {
        ...entry,
        content: worksheet(
          '<sheetData><row r="2"><c r="A2"><v>100</v></c><c r="B2"><f>INDIRECT("A2")*2</f><v>200</v></c></row></sheetData>',
        ),
      };
    return entry;
  }),
);

describe('a stored version marked with what its write could not recalculate', () => {
  it('is treated as the write left it: the diff lists the cell, and the value checks do not run', async () => {
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'Rent Roll', addr: 'A2', input: '150' },
    ]);
    expect(out.notRecalculated).toEqual(["'Rent Roll'!B2"]);
    const base = await parseXlsx(file);
    const stored = await parseXlsx(out.buffer);
    expect(staleCells(stored)).toEqual([]);

    const marked = markNotRecalculated(stored, [
      ...(out.notRecalculated ?? []),
      "'Rent Roll'!A2", // holds no formula: passed over
      'Gone!B2', // a sheet the version lacks: passed over
    ]);
    expect(staleCells(marked)).toEqual([{ sheet: 'Rent Roll', r: 2, c: 2 }]);
    expect(staleCells(stored)).toEqual([]);

    const diff = diffWorkbooks(base, marked);
    expect(diff.notRecalculated).toEqual(["'Rent Roll'!B2"]);
    const outcome = formulaErrors.run({ kind: 'xlsx', base, head: marked, diff });
    expect(outcome.status).toBe('not-run');
  });
});
