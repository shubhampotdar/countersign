/**
 * How the engine reads an argument of the kind Excel converts: a fraction
 * where a whole number (an index, a count, a position) is taken, an empty
 * cell (0, or empty text), a logical value as a number, and text that reads
 * as a number. One row per function and kind of argument, with Excel's value
 * and where it is written down (realcheck r17, F10 and F11):
 *
 * - `documented`: Microsoft's page for the function says it (REPT, CHOOSE,
 *   EDATE, EOMONTH, WORKDAY, FACT, COMBIN, PERMUT, ISEVEN, ISODD, and the
 *   engineering conversions' number and places (DEC2BIN to HEX2OCT, BASE):
 *   "truncated";
 *   SUM, COUNT, AVERAGE, MAX, MIN: logical values and text numbers typed as
 *   arguments are counted, in a reference they are not; N; INDEX: one row or
 *   column needs one index, outside the array is #REF!);
 * - `known`: what Excel gives and LibreOffice gives alike, not written on
 *   the function's page (a fraction is truncated wherever a whole number is
 *   taken; a name is the reference it names, so ISBLANK of a name of an
 *   empty cell is TRUE).
 *
 * What is not known here is left out of the table rather than guessed, and
 * listed in `UNKNOWN` with what the engine does with it.
 */
import { describe, expect, it } from 'vitest';
import { recalcModel } from '../../src/engine/xlsx/recalc';
import {
  cellKey,
  type CellModel,
  type CellValue,
  type Workbook,
} from '../../src/engine/xlsx/types';

type Kind = 'fraction' | 'blank' | 'logical' | 'text number' | 'text';

interface Row {
  formula: string;
  kind: Kind;
  excel: CellValue;
  source: 'documented' | 'known';
  /** why the engine keeps Excel's value, marked not recalculated, rather than compute it */
  marked?: string;
}

const err = (error: string): CellValue => ({ error });

/**
 * The cells read: A1:A3 text, A4 1; B1 empty, B2 TRUE, B3 the text "3", B4
 * a formula giving "", B5 text; D1:D5 10 to 50; E1:I1 one row of text;
 * G1:H3 a lookup table, I3 empty. NB names B1 (empty), NT names A1, ND D1:D5.
 */
const DATA: Record<string, CellValue | { formula: string; value: CellValue }> = {
  A1: 'a',
  A2: 'b',
  A3: 'c',
  A4: 1,
  B2: true,
  B3: '3',
  B4: { formula: '""', value: '' },
  B5: 'abc',
  D1: 10,
  D2: 20,
  D3: 30,
  D4: 40,
  D5: 50,
  E1: 'p',
  F1: 'q',
  G1: 1,
  H1: 'one',
  G2: 2,
  H2: 'two',
  G3: 3,
  H3: 'three',
  // E1:I1 goes on past F1
  E2: 'x',
  I1: 't',
};

const ROWS: Row[] = [
  // a fraction where a whole number is taken: truncated
  { formula: 'INDEX(A1:A3,2.7)', kind: 'fraction', excel: 'b', source: 'known' },
  { formula: 'INDEX(A:A,2.7)', kind: 'fraction', excel: 'b', source: 'known' },
  { formula: 'INDEX(A1:D3,2.9,1.9)', kind: 'fraction', excel: 'b', source: 'known' },
  { formula: 'INDEX(E1:I1,2.5)', kind: 'fraction', excel: 'q', source: 'known' },
  { formula: 'CHOOSE(2.7,"x","y","z")', kind: 'fraction', excel: 'y', source: 'documented' },
  { formula: 'LEFT("abcdef",2.9)', kind: 'fraction', excel: 'ab', source: 'known' },
  { formula: 'RIGHT("abcdef",2.9)', kind: 'fraction', excel: 'ef', source: 'known' },
  { formula: 'MID("abcdef",2.9,2.9)', kind: 'fraction', excel: 'bc', source: 'known' },
  { formula: 'REPT("ab",2.9)', kind: 'fraction', excel: 'abab', source: 'documented' },
  { formula: 'CHAR(65.9)', kind: 'fraction', excel: 'A', source: 'known' },
  { formula: 'FIND("c","abcabc",3.9)', kind: 'fraction', excel: 3, source: 'known' },
  { formula: 'SEARCH("c","abcabc",3.9)', kind: 'fraction', excel: 3, source: 'known' },
  { formula: 'DATE(2024.9,1.9,1.9)', kind: 'fraction', excel: 45292, source: 'known' },
  { formula: 'ROUND(1.2345,2.9)', kind: 'fraction', excel: 1.23, source: 'known' },
  { formula: 'VLOOKUP(2,G1:H3,2.9,FALSE)', kind: 'fraction', excel: 'two', source: 'known' },
  { formula: 'HLOOKUP("p",E1:F2,2.9,FALSE)', kind: 'fraction', excel: 'x', source: 'known' },
  { formula: 'ADDRESS(1.9,2.9)', kind: 'fraction', excel: '$B$1', source: 'known' },
  { formula: 'EDATE(45292,1.9)', kind: 'fraction', excel: 45323, source: 'documented' },
  { formula: 'EOMONTH(45292,1.9)', kind: 'fraction', excel: 45351, source: 'documented' },
  { formula: 'WORKDAY(45292,1.9)', kind: 'fraction', excel: 45293, source: 'documented' },
  { formula: 'FACT(5.9)', kind: 'fraction', excel: 120, source: 'documented' },
  { formula: 'COMBIN(5.9,2.9)', kind: 'fraction', excel: 10, source: 'documented' },
  {
    formula: 'PERMUT(5.9,2.9)',
    kind: 'fraction',
    excel: 20,
    source: 'documented',
    marked: 'HyperFormula has no PERMUT (#NAME?)',
  },
  { formula: 'ISEVEN(2.9)', kind: 'fraction', excel: true, source: 'documented' },
  { formula: 'ISODD(3.9)', kind: 'fraction', excel: true, source: 'documented' },
  // the engineering conversions (the nineteenth review, minor 2): HyperFormula wrote the fraction
  // in the base ("101.111…") and padded to the places rounded up
  { formula: 'DEC2BIN(5.9)', kind: 'fraction', excel: '101', source: 'documented' },
  { formula: 'DEC2BIN(5,4.7)', kind: 'fraction', excel: '0101', source: 'documented' },
  { formula: 'DEC2BIN(-1.5)', kind: 'fraction', excel: '1111111111', source: 'documented' },
  { formula: 'DEC2OCT(9.9)', kind: 'fraction', excel: '11', source: 'documented' },
  { formula: 'DEC2OCT(9,3.5)', kind: 'fraction', excel: '011', source: 'documented' },
  { formula: 'DEC2HEX(255.9)', kind: 'fraction', excel: 'FF', source: 'documented' },
  { formula: 'DEC2HEX(255,4.2)', kind: 'fraction', excel: '00FF', source: 'documented' },
  { formula: 'BIN2OCT("101",3.9)', kind: 'fraction', excel: '005', source: 'documented' },
  { formula: 'BIN2HEX("101",3.9)', kind: 'fraction', excel: '005', source: 'documented' },
  { formula: 'OCT2BIN("7",4.9)', kind: 'fraction', excel: '0111', source: 'documented' },
  { formula: 'OCT2HEX("17",3.9)', kind: 'fraction', excel: '00F', source: 'documented' },
  { formula: 'HEX2BIN("F",5.9)', kind: 'fraction', excel: '01111', source: 'documented' },
  { formula: 'HEX2OCT("F",3.9)', kind: 'fraction', excel: '017', source: 'documented' },
  { formula: 'BASE(10.9,2)', kind: 'fraction', excel: '1010', source: 'documented' },
  { formula: 'BASE(10,2,5.9)', kind: 'fraction', excel: '01010', source: 'documented' },
  // the Bessel functions' order: HyperFormula truncates it already
  { formula: 'BESSELJ(1,1.9)', kind: 'fraction', excel: 0.44005058567713, source: 'documented' },
  // outside the array, and one row given one index
  { formula: 'INDEX(A1:A3,4)', kind: 'fraction', excel: err('#REF!'), source: 'documented' },
  { formula: 'INDEX(E1:I1,5)', kind: 'fraction', excel: 't', source: 'documented' },

  // an empty cell: 0 to arithmetic, empty text to text, and a reference to the IS functions
  { formula: 'B1', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'B1+1', kind: 'blank', excel: 1, source: 'known' },
  { formula: 'LEN(B1)', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'B1=""', kind: 'blank', excel: true, source: 'known' },
  { formula: 'B1=0', kind: 'blank', excel: true, source: 'known' },
  { formula: 'B1&"x"', kind: 'blank', excel: 'x', source: 'known' },
  { formula: 'ISBLANK(B1)', kind: 'blank', excel: true, source: 'documented' },
  { formula: 'ISNUMBER(B1)', kind: 'blank', excel: false, source: 'documented' },
  { formula: 'ISBLANK(B4)', kind: 'blank', excel: false, source: 'documented' },
  { formula: 'B4=0', kind: 'blank', excel: false, source: 'known' },
  { formula: 'ISBLANK(INDEX(B1:B2,1))', kind: 'blank', excel: true, source: 'known' },
  { formula: 'INDEX(B1:B2,1)=""', kind: 'blank', excel: true, source: 'known' },
  { formula: 'SUM(B1)', kind: 'blank', excel: 0, source: 'documented' },
  { formula: 'COUNT(B1)', kind: 'blank', excel: 0, source: 'documented' },
  { formula: 'COUNTA(B1)', kind: 'blank', excel: 0, source: 'documented' },
  { formula: 'AVERAGE(B1,D1)', kind: 'blank', excel: 10, source: 'documented' },
  { formula: 'MIN(B1,D2)', kind: 'blank', excel: 20, source: 'documented' },
  { formula: 'N(B1)', kind: 'blank', excel: 0, source: 'documented' },
  { formula: 'T(B1)', kind: 'blank', excel: '', source: 'documented' },
  { formula: 'ABS(B1)', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'LEFT(B1,1)', kind: 'blank', excel: '', source: 'known' },
  // the same through a name (F10): a name is the reference it names
  { formula: 'NB', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'ISBLANK(NB)', kind: 'blank', excel: true, source: 'known' },
  { formula: 'IF(OR(ISBLANK(NB),ISERROR(NB)),"",NB)', kind: 'blank', excel: '', source: 'known' },
  { formula: 'ISNUMBER(NB)', kind: 'blank', excel: false, source: 'known' },
  { formula: 'NB=""', kind: 'blank', excel: true, source: 'known' },
  { formula: 'NB&"x"', kind: 'blank', excel: 'x', source: 'known' },
  { formula: 'NB+1', kind: 'blank', excel: 1, source: 'known' },
  { formula: 'COUNT(NB)', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'COUNTA(NB)', kind: 'blank', excel: 0, source: 'known' },
  { formula: 'ISTEXT(NT)', kind: 'text', excel: true, source: 'known' },

  // a logical value: a number when typed as an argument or in arithmetic, skipped in a reference
  { formula: 'TRUE+1', kind: 'logical', excel: 2, source: 'documented' },
  { formula: 'B2+1', kind: 'logical', excel: 2, source: 'known' },
  { formula: 'B2*2', kind: 'logical', excel: 2, source: 'known' },
  { formula: 'SUM(TRUE,1)', kind: 'logical', excel: 2, source: 'documented' },
  { formula: 'SUM(B2,1)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'SUM(B2:B3)', kind: 'logical', excel: 0, source: 'documented' },
  { formula: 'COUNT(TRUE)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'COUNT(B2)', kind: 'logical', excel: 0, source: 'documented' },
  { formula: 'COUNTA(B2)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'AVERAGE(TRUE,3)', kind: 'logical', excel: 2, source: 'documented' },
  { formula: 'AVERAGE(B2,3)', kind: 'logical', excel: 3, source: 'documented' },
  { formula: 'MAX(TRUE,0)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'MAX(B2,0)', kind: 'logical', excel: 0, source: 'documented' },
  { formula: 'MIN(TRUE,5)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'N(TRUE)', kind: 'logical', excel: 1, source: 'documented' },
  { formula: 'ABS(TRUE)', kind: 'logical', excel: 1, source: 'known' },
  { formula: 'ROUND(TRUE,0)', kind: 'logical', excel: 1, source: 'known' },
  { formula: 'LEFT("abc",TRUE)', kind: 'logical', excel: 'a', source: 'known' },
  { formula: 'CHOOSE(TRUE,"x","y")', kind: 'logical', excel: 'x', source: 'known' },
  { formula: 'OR(B2)', kind: 'logical', excel: true, source: 'documented' },
  { formula: 'NOT(0)', kind: 'logical', excel: true, source: 'documented' },
  { formula: 'TRUE=1', kind: 'logical', excel: false, source: 'known' },
  { formula: 'ISNUMBER(TRUE)', kind: 'logical', excel: false, source: 'documented' },
  { formula: 'B2&""', kind: 'logical', excel: 'TRUE', source: 'known' },
  { formula: 'LEN(TRUE)', kind: 'logical', excel: 4, source: 'known' },

  // text that reads as a number: a number when typed as an argument or in arithmetic, skipped in a reference
  { formula: '"3"+1', kind: 'text number', excel: 4, source: 'documented' },
  { formula: 'B3+1', kind: 'text number', excel: 4, source: 'known' },
  { formula: 'B3*1', kind: 'text number', excel: 3, source: 'known' },
  { formula: 'SUM("3",1)', kind: 'text number', excel: 4, source: 'documented' },
  { formula: 'SUM(B3,1)', kind: 'text number', excel: 1, source: 'documented' },
  { formula: 'COUNT("3")', kind: 'text number', excel: 1, source: 'documented' },
  { formula: 'COUNT(B3)', kind: 'text number', excel: 0, source: 'documented' },
  { formula: 'AVERAGE("3",1)', kind: 'text number', excel: 2, source: 'documented' },
  { formula: 'AVERAGE(B3,1)', kind: 'text number', excel: 1, source: 'documented' },
  { formula: 'MAX("3",1)', kind: 'text number', excel: 3, source: 'documented' },
  { formula: 'MAX(B3,1)', kind: 'text number', excel: 1, source: 'documented' },
  { formula: 'ABS("-3")', kind: 'text number', excel: 3, source: 'known' },
  { formula: 'ABS(B3)', kind: 'text number', excel: 3, source: 'known' },
  { formula: 'LEFT("abc","2")', kind: 'text number', excel: 'ab', source: 'known' },
  { formula: 'MID("abcdef","2","3")', kind: 'text number', excel: 'bcd', source: 'known' },
  { formula: 'INDEX(A1:A3,"2")', kind: 'text number', excel: 'b', source: 'known' },
  { formula: 'CHOOSE("2","x","y")', kind: 'text number', excel: 'y', source: 'known' },
  { formula: 'REPT("a","3")', kind: 'text number', excel: 'aaa', source: 'known' },
  { formula: 'DATE("2024","1","1")', kind: 'text number', excel: 45292, source: 'known' },
  { formula: '"3"=3', kind: 'text number', excel: false, source: 'known' },
  { formula: 'ISNUMBER(B3)', kind: 'text number', excel: false, source: 'documented' },
  { formula: 'N("3")', kind: 'text number', excel: 0, source: 'documented' },
  { formula: 'VALUE("3")', kind: 'text number', excel: 3, source: 'documented' },
  { formula: '"1e2"+0', kind: 'text number', excel: 100, source: 'known' },

  // text that does not read as a number
  { formula: '"a"+1', kind: 'text', excel: err('#VALUE!'), source: 'documented' },
  { formula: 'SUM("a",1)', kind: 'text', excel: err('#VALUE!'), source: 'documented' },
  { formula: 'SUM(B5,1)', kind: 'text', excel: 1, source: 'documented' },
  { formula: '""+1', kind: 'text', excel: err('#VALUE!'), source: 'known' },
];

/**
 * Inputs whose Excel value is not established here (no page says it, and it
 * was not seen in a file Excel saved): what the engine gives is reported by
 * the test, and a formula reading one through a written range is marked
 * when a change feeds it (unsure-inputs.ts), where that is said below.
 */
const UNKNOWN: Array<{ formula: string; marked: boolean }> = [
  // a whole row of a range of several rows and columns: an array, or one cell of it
  { formula: 'INDEX(A1:D3,2)', marked: true },
  // a row of 0 from an empty cell: the whole column
  { formula: 'INDEX(A1:A3,B1)', marked: true },
  { formula: 'IFERROR(INDEX(A1:A3,B1,1),"none")', marked: true },
  // k rounded up or truncated
  { formula: 'LARGE(D1:D5,1.5)', marked: false },
  { formula: 'SMALL(D1:D5,1.5)', marked: false },
  // a lookup finding an empty cell, compared with ""
  { formula: 'VLOOKUP(3,G1:I3,3,FALSE)=""', marked: false },
  // the text "TRUE" as a logical value
  { formula: 'IF("TRUE","x","y")', marked: false },
  { formula: 'AND("TRUE")', marked: false },
];

const A1 = /^([A-Z]+)(\d+)$/;
const col = (letters: string) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

/** A workbook of DATA on sheet S, each formula of `rows` in column Z, and the names. */
function workbook(rows: Array<{ formula: string; excel?: CellValue }>): Workbook {
  const cells: Record<string, CellModel> = {};
  for (const [addr, data] of Object.entries(DATA)) {
    const [, letters, digits] = A1.exec(addr) ?? [];
    const [r, c] = [Number(digits), col(letters)];
    cells[cellKey(r, c)] =
      data !== null && typeof data === 'object' && 'formula' in data
        ? { r, c, formula: data.formula, value: data.value }
        : { r, c, value: data };
  }
  rows.forEach((row, i) => {
    // stored as Excel's value where it is known: an error Excel gives too is then computed
    const value = 'excel' in row ? (row.excel as CellValue) : 'stored';
    cells[cellKey(i + 1, 26)] = { r: i + 1, c: 26, formula: row.formula, value };
  });
  return {
    sheets: [{ name: 'S', rowCount: Math.max(rows.length, 5), colCount: 26, cells }],
    names: [
      { name: 'NB', formula: 'S!$B$1' },
      { name: 'NT', formula: 'S!$A$1' },
      { name: 'ND', formula: 'S!$D$1:$D$5' },
    ],
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

/**
 * Each row's formula, recalculated in full: the engine's value, or "marked"
 * where it keeps Excel's value, marked not recalculated.
 */
function computed<R extends { formula: string }>(
  rows: R[],
): Array<R & { engine: CellValue | 'marked' }> {
  const out = recalcModel(workbook(rows)).model;
  return rows.map((row, i) => {
    const cell = out.sheets[0].cells[cellKey(i + 1, 26)];
    return { ...row, engine: cell?.stale ? 'marked' : (cell?.value ?? null) };
  });
}

const same = (a: unknown, b: unknown): boolean =>
  JSON.stringify(a) === JSON.stringify(b) ||
  (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-12);

describe('argument coercion, against Excel', () => {
  const rows = computed(ROWS);
  if (process.env.COERCION_TABLE)
    console.log(
      rows
        .map(
          (row) =>
            `| ${[row.formula, row.kind, JSON.stringify(row.excel), row.source, JSON.stringify(row.engine)].join(' | ')} |`,
        )
        .join('\n'),
    );

  it('every row of the table gives Excel’s value, or keeps it marked where it says why', () => {
    expect(
      rows.filter((row) => (row.marked ? row.engine !== 'marked' : !same(row.engine, row.excel))),
    ).toEqual([]);
  });

  it('an input whose Excel value is not known here is marked where the engine may differ', () => {
    const unknown = computed(UNKNOWN);
    if (process.env.COERCION_TABLE)
      console.log(
        unknown.map((row) => `| ${row.formula} | ${JSON.stringify(row.engine)} |`).join('\n'),
      );
    expect(unknown.map((row) => [row.formula, row.engine === 'marked'])).toEqual(
      UNKNOWN.map((row) => [row.formula, row.marked]),
    );
  });
});
