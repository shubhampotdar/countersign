/**
 * Names in any script are computed (the ninth review, item 11). Excel allows
 * a defined name, and a sheet's name, in any script: Ставка, 売上, Lager\1.
 * The calculation engine reads Latin letters only, so a formula using such a
 * name kept Excel's old value, marked; one naming such a sheet without quotes
 * (Лист1!A1, as Excel writes it) too. Each such name is given to the engine
 * by an alias, and each such sheet's name in quotes (recalc.ts
 * `withReadableNames`).
 *
 * Generated: a workbook whose defined names and sheet names come from many
 * scripts, and its twin with Latin names in their places. After the same
 * edit, every formula has the twin's value, and nothing is marked that the
 * twin does not mark.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { recalcModel, withReadableNames } from '../../src/engine/xlsx/recalc';
import { cellKey, type CellModel, type Workbook } from '../../src/engine/xlsx/types';

/** Names from scripts the engine does not read, and Excel's own characters it does not either. */
const FOREIGN = [
  'Ставка',
  '売上',
  'Φόρος',
  'نسبة',
  'שיעור',
  'Lager\\1',
  'Rate?',
  '税率_2',
  'Курс.USD',
];
/** Sheet names likewise, as Excel writes them without quotes. */
const FOREIGN_SHEETS = ['Лист1', '売上表', 'Δεδομένα', 'Übersicht'];

interface Book {
  sheet: string;
  names: [string, string];
}

function cell(r: number, c: number, value: CellModel['value'], formula?: string): CellModel {
  return formula ? { r, c, value, formula } : { r, c, value };
}

/**
 * Two sheets: data (A1 the rate, A2 a base) and S, whose formulas use both
 * names and the data sheet, its name written bare as Excel writes a name of
 * letters and digits.
 */
function workbook({ sheet, names: [rate, base] }: Book, a1: number): Workbook {
  const quoted = sheet;
  const s: Record<string, CellModel> = {};
  [
    `${rate}*10`,
    `${base}+${rate}`,
    `SUM(${quoted}!A1:A2)*2`,
    `IF(${rate}>2,"high","low")`,
    `"${rate}"&${rate}`,
  ].forEach((formula, i) => {
    s[cellKey(1, i + 1)] = cell(1, i + 1, 0, formula);
  });
  return {
    sheets: [
      {
        name: sheet,
        rowCount: 2,
        colCount: 1,
        cells: { [cellKey(1, 1)]: cell(1, 1, a1), [cellKey(2, 1)]: cell(2, 1, 100) },
      },
      { name: 'S', rowCount: 1, colCount: 5, cells: s },
    ],
    names: [
      { name: rate, formula: `${quoted}!$A$1` },
      { name: base, formula: `${quoted}!$A$2` },
    ],
    tables: [],
    date1904: false,
    precisionAsDisplayed: false,
  };
}

/** The values of S's formulas after A1 of the data sheet became `to`, and what is marked. */
function after(book: Book, to: number) {
  const result = recalcModel(workbook(book, to), { changed: [{ sheet: book.sheet, r: 1, c: 1 }] });
  const sheet = result.model.sheets[1];
  return {
    values: [1, 2, 3, 4, 5].map((c) => sheet.cells[cellKey(1, c)]?.value),
    stale: (result.stale ?? []).map((pos) => `${pos.r}:${pos.c}`),
    notice: result.notice,
  };
}

describe('names in any script are computed', () => {
  it('generated: every script, as a name and as a sheet’s name, against a Latin twin', () => {
    fc.assert(
      fc.property(
        fc.constantFrom(...FOREIGN_SHEETS, 'Data'),
        fc.constantFrom(...FOREIGN),
        fc.constantFrom(...FOREIGN, 'Base'),
        fc.integer({ min: 2, max: 9 }),
        (sheet, rate, base, to) => {
          fc.pre(rate !== base);
          const foreign = after({ sheet, names: [rate, base] }, to);
          const latin = after({ sheet: 'Data', names: ['Rate', 'BaseValue'] }, to);
          const said = JSON.stringify({ sheet, rate, base, to });
          expect(foreign.stale, said).toEqual(latin.stale);
          // the text formula holds the name itself
          expect(foreign.values.slice(0, 4), said).toEqual(latin.values.slice(0, 4));
          expect(foreign.values[4], said).toBe(`${rate}${to}`);
          expect(foreign.notice, said).toBeUndefined();
        },
      ),
      { numRuns: 200 },
    );
  });

  it('the review’s case: a Cyrillic name and a Chinese one, recalculated and not marked', () => {
    const result = after({ sheet: 'Лист1', names: ['Ставка', '売上'] }, 3);
    expect(result.values.slice(0, 4)).toEqual([30, 103, 206, 'high']);
    expect(result.stale).toEqual([]);
  });

  it('only what the engine cannot read is changed: text, functions, tables and Latin names stay', () => {
    const aliases = new Map([
      ['ставка', '_xcs_1'],
      ['rate?', '_xcs_2'],
    ]);
    expect(withReadableNames('Ставка*2+ставка', aliases)).toBe('_xcs_1*2+_xcs_1');
    expect(withReadableNames('"Ставка"&Ставка', aliases)).toBe('"Ставка"&_xcs_1');
    expect(withReadableNames("'Лист 1'!A1+Лист1!B2", aliases)).toBe("'Лист 1'!A1+'Лист1'!B2");
    expect(withReadableNames('Лист1!Ставка', aliases)).toBe("'Лист1'!_xcs_1");
    expect(withReadableNames('Rate?+Rate+Übersicht!A1', aliases)).toBe('_xcs_2+Rate+Übersicht!A1');
    expect(withReadableNames('SUM(Продажи[Сумма])+_xlfn.XLOOKUP(1,A:A,B:B)', aliases)).toBe(
      'SUM(Продажи[Сумма])+_xlfn.XLOOKUP(1,A:A,B:B)',
    );
    expect(withReadableNames('1E5+$A$1', aliases)).toBe('1E5+$A$1');
  });
});
