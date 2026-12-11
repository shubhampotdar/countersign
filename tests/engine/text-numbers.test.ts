/**
 * Text read as a number (the tenth review, still open from the ninth: p/t02,
 * a number pasted with a no-break space). Excel reads a text as a number by
 * its own rules (in the en-US settings a file is checked in): spaces around
 * it, a thousands comma, a leading dollar, parentheses for a minus, a
 * trailing percent, an exponent, a time; anything else is #VALUE!.
 * HyperFormula reads some texts otherwise (it trims every kind of space, and
 * takes no thousands comma). A formula reading a text the two may read
 * apart keeps Excel's value, marked (recalc.ts `unsureNumberText`).
 *
 * The table: each text, typed into A1 as text, under each way of reading it
 * as a number, with Excel's value. Each written value is Excel's, or marked.
 * Where Excel's value is not known here (`UNKNOWN`), it must be marked.
 */
import { HyperFormula } from 'hyperformula';
import { describe, expect, it } from 'vitest';
import { config } from '../../src/engine/xlsx/recalc';
import { quoteSheetName, toA1 } from '../../src/engine/xlsx/a1';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { excelTextNumber } from '../../src/engine/xlsx/text-numbers';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const UNKNOWN = Symbol('unknown');
const VALUE = '#VALUE!';
type Excel = number | string | typeof UNKNOWN;

const READINGS = ['A1*1', 'VALUE(A1)', 'SUM(A1)', 'A1+0', '--A1'] as const;

/** Each text, and Excel's value under each reading (A1*1, VALUE(A1), SUM(A1), A1+0, --A1). */
const TABLE: Array<[string, string, Excel[]]> = [
  ['a no-break space after it', '5 ', [VALUE, VALUE, 0, VALUE, VALUE]],
  ['a thin space after it', '5 ', [VALUE, VALUE, 0, VALUE, VALUE]],
  ['a tab after it', '5\t', [UNKNOWN, UNKNOWN, 0, UNKNOWN, UNKNOWN]],
  ['a thousands comma', '1,000', [1000, 1000, 0, 1000, 1000]],
  ['a percent', '5%', [0.05, 0.05, 0, 0.05, 0.05]],
  ['a leading dollar', '$5', [5, 5, 0, 5, 5]],
  ['a dollar after it', '5$', [UNKNOWN, UNKNOWN, 0, UNKNOWN, UNKNOWN]],
  ['parentheses for a minus', '(5)', [-5, -5, 0, -5, -5]],
  ['an exponent', '1e3', [1000, 1000, 0, 1000, 1000]],
  ['a hexadecimal', '0x1F', [VALUE, VALUE, 0, VALUE, VALUE]],
  ['spaces around it', ' 5 ', [5, 5, 0, 5, 5]],
  ['a full-width digit', '５', [UNKNOWN, UNKNOWN, 0, UNKNOWN, UNKNOWN]],
  ['a date by the computer’s settings', '3/4/2024', [UNKNOWN, UNKNOWN, 0, UNKNOWN, UNKNOWN]],
  [
    'a time',
    '12:30',
    [0.520833333333333, 0.520833333333333, 0, 0.520833333333333, 0.520833333333333],
  ],
  ['TRUE as text', 'TRUE', [VALUE, VALUE, 0, VALUE, VALUE]],
  ['a word', 'five', [VALUE, VALUE, 0, VALUE, VALUE]],
  ['nothing but spaces', '   ', [VALUE, VALUE, 0, VALUE, VALUE]],
];

const escape = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** A1 a word, B1:F1 reading it each way (their cached values Excel's for the word). */
function book(): Buffer {
  const readers = READINGS.map(
    (formula, i) =>
      `<c r="${toA1(1, i + 2)}"${formula === 'SUM(A1)' ? '' : ' t="e"'}><f>${escape(formula)}</f><v>${formula === 'SUM(A1)' ? 0 : VALUE}</v></c>`,
  ).join('');
  return buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>word</t></is></c>${readers}</row></sheetData>`,
    ),
  );
}

/** What the engine wrote in each reader once A1 holds `text`: a number, an error, or "marked". */
async function readings(text: string): Promise<unknown[]> {
  const out = await applyEditsDetailed(book(), [
    { kind: 'set', sheet: 'S1', addr: 'A1', input: `'${text}` },
  ]);
  const model = await parseXlsx(out.buffer);
  const a1 = model.sheets[0].cells['1:1'];
  expect(a1?.value).toBe(text);
  return READINGS.map((_, i) => {
    const addr = toA1(1, i + 2);
    if (out.notRecalculated?.includes(`${quoteSheetName('S1')}!${addr}`)) return 'marked';
    const value = model.sheets[0].cells[`1:${i + 2}`]?.value;
    return value && typeof value === 'object' && 'error' in value ? value.error : value;
  });
}

describe('a text read as a number is read as Excel reads it, or marked', () => {
  it.each(TABLE)('%s (%j)', async (_what, text, excel) => {
    const got = await readings(text);
    for (const [i, value] of got.entries()) {
      const expected = excel[i];
      const label = `${READINGS[i]} of ${JSON.stringify(text)}`;
      if (expected === UNKNOWN) expect(value, label).toBe('marked');
      else if (value === 'marked') continue;
      else if (typeof expected === 'number') expect(value, label).toBeCloseTo(expected, 12);
      else expect(value, label).toBe(expected);
    }
  });

  it('computes what both read alike: a plain number, a word, an exponent', async () => {
    expect(await readings('42')).toEqual([42, 42, 0, 42, 42]);
    expect(await readings('five')).toEqual([VALUE, VALUE, 0, VALUE, VALUE]);
    expect(await readings('1e3')).toEqual([1000, 1000, 0, 1000, 1000]);
  });
});

describe('Excel’s reading of a text as a number, where it is known', () => {
  it.each([
    ['42', 42],
    [' 42 ', 42],
    ['-4.5', -4.5],
    ['+.5', 0.5],
    ['1,234,567.5', 1_234_567.5],
    ['$1,000', 1000],
    ['-$5', -5],
    ['(1,000)', -1000],
    ['12.5%', 0.125],
    ['1e3', 1000],
    ['2.5E-2', 0.025],
    ['12:30', 0.520_833_333_333_333_3],
    ['1:02:03', (3600 + 120 + 3) / 86_400],
    ['TRUE', null],
    ['false', null],
    ['five', null],
    ['INV-001x', null],
    ['', null],
    ['0x1F', null],
    ['5 ', null],
    ['5 ', null],
    ['5\t', undefined],
    ['５', undefined],
    ['5$', undefined],
    ['1,00', undefined],
    ['1 1/2', undefined],
    ['3/4/2024', undefined],
    ['25:00', undefined],
    ['5 PM', undefined],
    ['8:4a', undefined],
    [':4a', undefined],
    ['4ab', null],
    ['a20', null],
    ['k12', null],
    ['M1', null],
    ['8 p', undefined],
    // an exponent with no digit before it is a word (a cell address in a fixture: FormulaEvalTestData G716)
    ['E8', null],
    ['e-5', null],
    ['.E5', null],
    // one with a digit before it may be a number, unknown here: marked
    ['1 e5', undefined],
  ])('%j', (text, expected) => {
    const got = excelTextNumber(text);
    if (typeof expected === 'number') expect(got).toBeCloseTo(expected, 12);
    else expect(got).toBe(expected);
  });
});

describe('HyperFormula reads no plain text as a number that Excel reads as #VALUE!', () => {
  // generated: texts of the characters numbers, dates and times are written with, and some
  // letters; those Excel's rules call #VALUE! are not given to HyperFormula (recalc.ts
  // unsureNumberText), so HyperFormula must read each as no number either
  const ALPHABET = '0123456789,.$%()+-eE :/xabTRUEpm';
  let seed = 1010;
  const random = (n: number) => {
    // xorshift, in 32-bit integers
    seed ^= seed << 13;
    seed ^= seed >>> 17;
    seed ^= seed << 5;
    return (seed >>> 0) % n;
  };
  const texts = new Set<string>();
  for (let tries = 0; tries < 50_000 && texts.size < 3000; tries++) {
    const length = 1 + random(7);
    let text = '';
    for (let i = 0; i < length; i++) text += ALPHABET[random(ALPHABET.length)];
    if (/\d/.test(text) && excelTextNumber(text) === null) texts.add(text);
  }

  it.each([false, true])('in the 1904 date system: %s', (date1904) => {
    const list = [...texts];
    const probe = HyperFormula.buildFromArray(
      list.map((text, i) => ["'" + text, `=A${i + 1}*1`]),
      config(date1904),
    );
    try {
      const read = list.filter(
        (_, i) => typeof probe.getCellValue({ sheet: 0, row: i, col: 1 }) === 'number',
      );
      expect(read).toEqual([]);
    } finally {
      probe.destroy();
    }
  });
});
