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
 * twin does not mark. Every rate with every base, every sheet with each.
 */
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

const SHEETS = [...FOREIGN_SHEETS, 'Data'];
const BASES = [...FOREIGN, 'Base'];

/**
 * Every rate with every other base, each on the sheet that meets a rate or a
 * base that sheet has not met yet; `covered` holds the sheet pairs met.
 */
function pairwise() {
  const covered = new Set<string>();
  const cases: Array<{ sheet: string; rate: string; base: string }> = [];
  for (const rate of FOREIGN)
    for (const base of BASES) {
      if (rate === base) continue;
      const pairs = (sheet: string) => [`${sheet}|rate ${rate}`, `${sheet}|base ${base}`];
      const fresh = (sheet: string) => pairs(sheet).filter((pair) => !covered.has(pair)).length;
      const sheet = SHEETS.reduce((best, one) => (fresh(one) > fresh(best) ? one : best));
      for (const pair of pairs(sheet)) covered.add(pair);
      cases.push({ sheet, rate, base });
    }
  return { cases, covered };
}

describe('names in any script are computed', () => {
  // every rate with every base, and every sheet with every rate and every base: 90 workbooks, the
  // new value running over 2..9 across them (it drew 200 of the 3,240 at random, no pair sure to
  // come, and recalculated the Latin twin each time, though the twin depends on the value alone)
  it('generated: every script, as a name and as a sheet’s name, against a Latin twin', () => {
    const latin = new Map<number, ReturnType<typeof after>>();
    const twin = (to: number) => {
      const known = latin.get(to) ?? after({ sheet: 'Data', names: ['Rate', 'BaseValue'] }, to);
      latin.set(to, known);
      return known;
    };
    const { cases, covered } = pairwise();
    expect(cases).toHaveLength(FOREIGN.length * (BASES.length - 1));
    expect(covered.size).toBe(SHEETS.length * (FOREIGN.length + BASES.length));
    for (const [i, { sheet, rate, base }] of cases.entries()) {
      const to = 2 + (i % 8);
      const foreign = after({ sheet, names: [rate, base] }, to);
      const said = JSON.stringify({ sheet, rate, base, to });
      expect(foreign.stale, said).toEqual(twin(to).stale);
      // the text formula holds the name itself
      expect(foreign.values.slice(0, 4), said).toEqual(twin(to).values.slice(0, 4));
      expect(foreign.values[4], said).toBe(`${rate}${to}`);
      expect(foreign.notice, said).toBeUndefined();
    }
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
