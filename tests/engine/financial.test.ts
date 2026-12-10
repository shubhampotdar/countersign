/**
 * The financial functions are computed, and as Excel computes them. FV was on
 * the list of functions whose values the engine keeps rather than computes,
 * which sent every loan model a change fed to "not recalculated" (the Harbor
 * Way sample's Returns!G8). Its difference from Excel was the order of
 * evaluation and Math.pow's last digit: with Excel's order and a whole power
 * by squaring (excel-rounding.ts), every FV Excel stored in the real files is
 * reproduced to the last bit. The rest of the family is held to Excel's 15
 * digits on every formula of the real files that uses one.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { excelDigits } from '../../src/engine/xlsx/excel-rounding';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { recalcModel as recalcWorkbook } from '../../src/engine/xlsx/recalc';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { complete } from '../../src/engine/xlsx/types';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

const POI = join(__dirname, '../fixtures/real/xlsx/FormulaEvalTestData_Copy.xlsx');

/** Each formula using `fn`, with Excel's stored value and the engine's, recalculated in full. */
function uses(model: WorkbookModel, full: WorkbookModel, fn: string) {
  const pattern = new RegExp(`(?<![\\w.])${fn}\\(`, 'i');
  return model.sheets.flatMap((sheet, i) =>
    Object.entries(sheet.cells)
      .filter(([, cell]) => cell.formula && pattern.test(cell.formula))
      .map(([key, cell]) => ({
        at: `${sheet.name}!${key} =${cell.formula}`,
        excel: cell.value,
        engine: full.sheets[i].cells[key]?.value,
        marked: full.sheets[i].cells[key]?.stale === true,
      })),
  );
}

describe('the financial functions against the values Excel stored', async () => {
  const model = await parseXlsx(readFileSync(POI));
  const full = recalcModel(model).model;

  it('FV: every one computed, to the last bit', () => {
    const all = uses(model, full, 'FV');
    expect(all).toHaveLength(17);
    for (const one of all) {
      expect(one.marked, one.at).toBe(false);
      expect(one.engine, one.at).toBe(one.excel);
    }
  });

  // numbers given as text, which Excel reads and the engine refuses (#VALUE!): those keep
  // Excel's value, marked, by the error rule; TRUE given for a number is computed as Excel does
  // since TRUE is read as the logical value (it was #NAME?, so marked)
  it.each([
    ['PV', 0, 5],
    ['PMT', 0, 5],
    ['NPER', 0, 7],
    ['NPV', 0, 6],
    ['IRR', 0, 3],
  ])(
    '%s: Excel’s value to 15 digits, all computed but the %i given text for numbers',
    (fn, marked, count) => {
      const all = uses(model, full, fn);
      expect(all).toHaveLength(count);
      expect(all.filter((one) => one.marked)).toHaveLength(marked);
      for (const one of all)
        expect(excelDigits(one.engine as number), one.at).toBe(excelDigits(one.excel as number));
    },
  );

  it('RATE, found by iteration: computed, its last digit one off', () => {
    const [one] = uses(model, full, 'RATE');
    expect(one.marked).toBe(false);
    const unit = 10 ** (Math.floor(Math.log10(Math.abs(one.excel as number))) - 14);
    expect(Math.abs((one.engine as number) - (one.excel as number))).toBeLessThanOrEqual(
      unit * 1.5,
    );
  });
});

describe('a loan model a change feeds', () => {
  it('recalculates FV, not marked', () => {
    const model: WorkbookModel = {
      sheets: [
        {
          name: 'S',
          rowCount: 1,
          colCount: 4,
          cells: {
            '1:1': { r: 1, c: 1, value: 0.06 },
            '1:2': { r: 1, c: 2, value: 10 },
            '1:3': { r: 1, c: 3, value: -1000 },
            '1:4': { r: 1, c: 4, formula: 'FV(A1/12,B1*12,C1/12,-50000)', value: 0 },
          },
        },
      ],
    };
    const out = recalcModel(model, { changed: [{ sheet: 'S', r: 1, c: 1 }] });
    const cell = out.model.sheets[0].cells['1:4'];
    expect(cell.stale).toBeUndefined();
    expect(cell.value).toBeCloseTo(
      -(-50000 * 1.005 ** 120 + (-1000 / 12 / 0.005) * (1.005 ** 120 - 1)),
      6,
    );
  });
});
