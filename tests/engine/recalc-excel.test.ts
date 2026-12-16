/**
 * The calculator against Excel itself (guard C of the fifth review): every
 * real workbook recalculated in full, each formula's value compared with the
 * one Excel stored. Each mismatch is fixed, or the engine marks the formula
 * "not recalculated" (it keeps Excel's value), or it is in one of the classes
 * named below, each cell listed. A new mismatch fails the test, and so does a
 * listed one that has gone, so the list stays true.
 *
 * What this found and fixed: TEXT with any format code (HyperFormula read
 * only a few; now SSF, with the workbook's date system), error constants read
 * as blanks, "" read as 0 in arithmetic, two numbers equal to 13 digits taken
 * as equal (Excel compares 15), the days before 1 March 1900 one off, a
 * formula referring to an empty cell left empty instead of 0, CEILING(x,0).
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { excelDigits } from '../../src/engine/xlsx/excel-rounding';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { recalcModel } from '../../src/engine/xlsx/recalc';
import type { CellValue } from '../../src/engine/xlsx/types';
import { isKind } from '../../src/engine/common/file-kinds';

const DIR = join(__dirname, '../fixtures/real/xlsx');
const FILES = readdirSync(DIR).filter((name) => isKind(name, 'xlsx'));

/**
 * Inputs on which the engine still computes otherwise than Excel, and does
 * not know it. None is left: the ones POI's formula test workbook collects on
 * purpose (AND and OR of no logical value, PRODUCT of no number, REPLACE and
 * SUBSTITUTE given fractions or an empty text, SUMPRODUCT of text, an error
 * as COUNTIF's criterion, an approximate HLOOKUP over a row not in order, and
 * DAY, MONTH and YEAR of day 0) are marked now (unsure-inputs.ts), and are
 * held there by name below.
 */
const EDGE_INPUTS: Record<string, string> = {};

/** The cells of those inputs, each now marked not recalculated: never Excel's value missed unmarked. */
const MARKED_EDGES: Record<string, string> = {
  'FormulaEvalTestData_Copy.xlsx EverythingTests!F136': 'AND of empty text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!P136': 'AND of a range of text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!I1020': 'OR of a range of text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!K1084': 'PRODUCT of text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!L1084': 'PRODUCT of empty cells',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!D1136': 'REPLACE at 2.3 for 3.9',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!F1312': 'SUBSTITUTE instance 1.9',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!P1312': 'SUBSTITUTE of empty text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!J1328': 'SUMPRODUCT of text',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!E296': 'COUNTIF(range, 1/0)',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!G716': 'HLOOKUP(…, TRUE) over unsorted data',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!F340': 'DAY(0)',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!F940': 'MONTH(0)',
  'FormulaEvalTestData_Copy.xlsx EverythingTests!F1496': 'YEAR(0)',
};

const column = (c: number): string =>
  c <= 26
    ? String.fromCharCode(64 + c)
    : column(Math.floor((c - 1) / 26)) + column(((c - 1) % 26) + 1);

/** Equal as Excel shows it: to 15 significant digits, an empty result and an empty text alike. */
function same(a: CellValue, b: CellValue): boolean {
  if (typeof a === 'number' && typeof b === 'number') return excelDigits(a) === excelDigits(b);
  return JSON.stringify(a ?? '') === JSON.stringify(b ?? '');
}

/** The last of Excel's 15 digits one off, or noise around zero from a sum that cancels. */
function lastDigit(a: CellValue, b: CellValue): boolean {
  if (typeof a !== 'number' || typeof b !== 'number') return false;
  if (Math.abs(a) < 1e-6 && Math.abs(b) < 1e-6) return Math.abs(a - b) < 1e-15;
  const unit = 10 ** (Math.floor(Math.log10(Math.abs(a))) - 14);
  return Math.abs(a - b) <= unit * 1.5;
}

describe('the calculator against the values Excel stored', () => {
  const found = new Set<string>();
  const marked = new Set<string>();

  it.each(FILES)('%s: every formula is Excel’s value, marked, or a named class', async (name) => {
    const model = await parseXlsx(readFileSync(join(DIR, name)));
    const result = recalcModel(model);
    expect(result.notice, 'recalculated at all').toBeUndefined();
    const wrong: string[] = [];
    for (const [i, sheet] of result.model.sheets.entries())
      for (const [key, cell] of Object.entries(sheet.cells)) {
        if (!cell.formula) continue;
        if (cell.stale) {
          marked.add(`${name} ${sheet.name}!${column(cell.c)}${cell.r}`);
          continue;
        }
        const stored = model.sheets[i].cells[key].value;
        if (same(cell.value, stored) || lastDigit(cell.value, stored)) continue;
        const at = `${name} ${sheet.name}!${column(cell.c)}${cell.r}`;
        if (at in EDGE_INPUTS) found.add(at);
        else
          wrong.push(
            `${at} =${cell.formula}: Excel ${JSON.stringify(stored)}, engine ${JSON.stringify(cell.value)}`,
          );
      }
    expect(wrong).toEqual([]);
  });

  it('meets every listed edge input, so the list holds no fixed one', () => {
    expect([...found].toSorted()).toEqual(Object.keys(EDGE_INPUTS).toSorted());
  });

  it('marks each edge input once listed as unseen (diff plan E4)', () => {
    expect(Object.keys(MARKED_EDGES).filter((at) => !marked.has(at))).toEqual([]);
  });
});
