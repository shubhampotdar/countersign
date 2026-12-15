/**
 * What is typed into a cell (the ninth review, items 6 to 8):
 * 6. a typed formula must be whole (=SUM(, =+ and ==1 were written as
 *    formulas), judged without knowing functions, or it is refused saying
 *    what is wrong; the validator holds every written formula to the same;
 * 7. a whole number, a space and a fraction (1 1/2, 0 1/2) is the number, as
 *    Excel stores it, with a fraction format when the cell has none;
 * 8. 2024/03/04 and $-5 read one way each, so they are values; a no-break
 *    space keeps what it holds as text (only ordinary spaces are trimmed);
 *    every refusal offers the apostrophe.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { formulaProblem } from '../../src/engine/common/formula-shape';
import { validatePackage } from '../../src/engine/common/validate';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { storedFormula } from '../../src/engine/xlsx/stored-form';
import { KEEP_AS_TEXT, parseUserInput } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

const book = (a1: unknown = 1): Buffer =>
  itemWorkbook({ sheets: [{ name: 'S', rows: [[a1 as number]] }] });

const set = (input: string) => [{ kind: 'set' as const, sheet: 'S', addr: 'A1', input }];

/** Formulas that are whole, of every shape the checker reads. */
const WHOLE = [
  'SUM(A1:A3)',
  'IF(A1,,1)',
  'NOW()',
  '-A1',
  '+-A1',
  '50%',
  'A1%*2',
  '{1,2;3,4}',
  'Table1[[#This Row],[Amt]]',
  "'My S'!A1+1",
  "'It''s'!A1",
  '"a""b"&"c"',
  'A1:B2 B1:C3',
  '[1]Sheet1!A1',
  '#N/A',
  'IFERROR(1/0,#DIV/0!)',
  'A1#',
  '@A1:A3',
  '1E+3',
  '_xlfn.XLOOKUP(1,A:A,B:B)',
  'Sheet1:Sheet3!A1',
  'SUM((A1:A3,B1:B3))',
  'A1<>B1',
  "T['#Col]",
  'LET(x,1,x+1)',
  'NOSUCHFUNCTION(1)',
];

/** Formulas that are not, and what the refusal names. */
const BROKEN: Array<[formula: string, says: string]> = [
  ['SUM(', 'a bracket ( is opened and not closed'],
  ['+', 'the operator + has nothing after it'],
  ['=1', 'the operator = has nothing before it'],
  ['SUM(1+)', 'the operator + has nothing after it'],
  ['1+*2', 'the operator * has nothing before it'],
  ['()', 'the brackets () hold nothing'],
  ['SUM(1))', 'a bracket ) closes none opened'],
  ['"abc', 'a string’s quote " is opened and not closed'],
  ["'Sheet!A1", "a sheet name’s quote ' is opened and not closed"],
  ['{1,}', 'the comma has nothing after it'],
  ['SUM(1;2)', 'a semicolon is only between an array’s rows'],
  ['%', 'the percent sign % has nothing before it'],
  ['[Amt', 'a bracket [ is opened and not closed'],
  [' ', 'it holds nothing after the ='],
  ['(1}', 'a bracket } closes a ( instead of an array’s {'],
];

/** What the validator says of a package whose A1 holds the formula. */
function problems(formula: string): string[] {
  return validatePackage(oneFormulaFile(formula), { cells: true }).map(
    (problem) => problem.message,
  );
}

/** A one-sheet package whose A1 holds the formula as written. */
function oneFormulaFile(formula: string) {
  return buildZip(
    oneSheet(`<sheetData><row r="1"><c r="A1"><f>${formula}</f><v>0</v></c></row></sheetData>`),
  );
}

describe('6. a typed formula is whole, or refused saying what is wrong', () => {
  it.each(WHOLE)('=%s is whole', (formula) => {
    expect(formulaProblem(formula)).toBeNull();
    // whole: then stored as Excel stores it, or refused as not storable (stored-form.test.ts)
    const parsed = parseUserInput(`=${formula}`);
    if (parsed.refused) expect(parsed.refused).not.toContain('is not a whole formula');
    else expect(parsed).toEqual({ formula: storedFormula(formula), value: null });
  });

  it.each(BROKEN)('=%s is refused: %s', (formula, says) => {
    const parsed = parseUserInput(`=${formula}`);
    expect(parsed.value).toBeNull();
    expect(parsed.formula).toBeUndefined();
    expect(parsed.refused).toContain('is not a whole formula');
    expect(parsed.refused).toContain(says);
    expect(parsed.refused).toContain(KEEP_AS_TEXT);
  });

  it('an edit and a typed resolution of a conflict refuse it, and the apostrophe keeps it', async () => {
    for (const typed of ['=SUM(', '=+', '==1'])
      await expect(applyEditsDetailed(book(), set(typed))).rejects.toThrow(InvalidEditError);
    const kept = await applyEditsDetailed(book(), set("'=SUM("));
    expect((await parseXlsx(kept.buffer)).sheets[0].cells['1:1']?.value).toBe('=SUM(');
    const [base, main, draft] = await Promise.all([1, 2, 3].map((n) => parseXlsx(book(n))));
    const id = mergeWorkbooks(base, main, draft, {}).conflicts[0].id;
    expect(() => mergeWorkbooks(base, main, draft, { [id]: 'custom:=SUM(' })).toThrow(
      /not a whole formula/,
    );
  });

  // generated: formulas made by a grammar of every shape are whole; broken at an end, they are not
  const leaf = fc.oneof(
    fc.constantFrom('1', '2.5', 'A1', '$B$2', 'Sheet1!C3', "'My S'!D4", 'A1:B9', 'Name', '#N/A'),
    fc.constantFrom('"x"', '"a""b"', '""', 'Table1[Amt]', 'TRUE'),
  );
  const { expr } = fc.letrec<{ expr: string }>((tie) => ({
    expr: fc.oneof(
      { depthSize: 'small', withCrossShrink: true },
      leaf,
      fc
        .tuple(
          tie('expr'),
          fc.constantFrom('+', '-', '*', '/', '^', '&', '=', '<>', '<=', ':'),
          tie('expr'),
        )
        .map(([a, op, b]) => `${a}${op}${b}`),
      fc.tuple(fc.constantFrom('-', '+', '@'), tie('expr')).map(([op, a]) => `${op}${a}`),
      tie('expr').map((a) => `(${a})`),
      tie('expr').map((a) => `${a}%`),
      fc
        .tuple(
          fc.constantFrom('SUM', 'IF', 'F.X', '_xlfn.LET'),
          fc.array(fc.option(tie('expr'), { nil: '' }), { maxLength: 3 }),
        )
        .map(([name, args]) => `${name}(${args.join(',')})`),
      fc
        .array(
          fc.array(fc.constantFrom('1', '"t"', 'TRUE', '-2'), { minLength: 1, maxLength: 3 }),
          {
            minLength: 1,
            maxLength: 3,
          },
        )
        .map((rows) => {
          const width = rows[0].length;
          return `{${rows.map((row) => [...row, ...rows[0]].slice(0, width).join(',')).join(';')}}`;
        }),
    ),
  }));

  it('generated: whole formulas pass; cut short or with an operator left over, they are refused', () => {
    fc.assert(
      fc.property(expr, fc.constantFrom('*', '/', '^', '&', '=', '<', ':'), (formula, op) => {
        expect(formulaProblem(formula), formula).toBeNull();
        expect(formulaProblem(`${formula}${op}`), `${formula}${op}`).not.toBeNull();
        expect(formulaProblem(`${op}${formula}`), `${op}${formula}`).not.toBeNull();
        expect(formulaProblem(`SUM(${formula}`), `SUM(${formula}`).not.toBeNull();
        expect(formulaProblem(`(${formula}`), `(${formula}`).not.toBeNull();
        expect(formulaProblem(`${formula})`), `${formula})`).not.toBeNull();
        expect(formulaProblem(`${formula}&"x`), `${formula}&"x`).not.toBeNull();
      }),
      { numRuns: 500 },
    );
  });

  it('every formula of every workbook in the tests is whole', () => {
    const dir = join(__dirname, '../fixtures/real/xlsx');
    return Promise.all(
      readdirSync(dir)
        .filter((name) => isKind(name, 'xlsx'))
        .map(async (name) => {
          const model = await parseXlsx(readFileSync(join(dir, name)));
          for (const sheet of model.sheets)
            for (const cell of Object.values(sheet.cells))
              if (cell.formula)
                expect(formulaProblem(cell.formula), `${name}: ${cell.formula}`).toBeNull();
        }),
    );
  });

  it('the validator finds a written formula that is not whole', () => {
    expect(problems('SUM(1,2)')).toEqual([]);
    expect(problems('SUM(1,2').join(' ')).toContain('is not whole: a bracket ( is opened');
    expect(problems('1+').join(' ')).toContain('the operator + has nothing after it');
  });
});

describe('7. a whole number and a fraction', () => {
  it.each([
    ['1 1/2', 1.5, '# ?/?'],
    ['0 1/2', 0.5, '# ?/?'],
    ['-2 3/4', -2.75, '# ?/?'],
    ['3 5/16', 3.3125, '# ??/??'],
    ['0 1/8', 0.125, '# ?/?'],
  ] as const)('%s is %d, formatted %s', (typed, value, format) => {
    expect(parseUserInput(typed)).toEqual({ value, format });
  });

  it('a denominator of 0 stays text, as in Excel', () => {
    expect(parseUserInput('1 1/0')).toEqual({ value: '1 1/0' });
  });

  it('is written as the number, with the fraction format where the cell had none', async () => {
    const out = await applyEditsDetailed(book(), set('1 1/2'));
    const cell = (await parseXlsx(out.buffer)).sheets[0].cells['1:1'];
    expect(cell?.value).toBe(1.5);
    expect(cell?.numFmt).toBe('# ?/?');
    expect(validatePackage(out.buffer, { cells: true })).toEqual([]);
  });
});

describe('8. values read one way, spaces, and every refusal offering the apostrophe', () => {
  it('2024/03/04 is that day, and $-5 is -5', () => {
    expect(parseUserInput('2024/03/04')).toEqual({ value: { date: '2024-03-04T00:00:00.000Z' } });
    expect(parseUserInput('2024/02/30')).toEqual({ value: '2024/02/30' });
    expect(parseUserInput('$-5')).toEqual({ value: -5 });
    expect(parseUserInput('$+5')).toEqual({ value: 5 });
  });

  it('a no-break space keeps a number as text; ordinary spaces are trimmed', () => {
    expect(parseUserInput(' 5')).toEqual({ value: ' 5' });
    expect(parseUserInput('5 ')).toEqual({ value: '5 ' });
    expect(parseUserInput(' 5 ')).toEqual({ value: 5 });
    expect(parseUserInput('\t5\n')).toEqual({ value: 5 });
  });

  it('every refusal says how to keep what was typed: an apostrophe first', () => {
    const refused = [
      '1e309',
      '-1e309',
      '3/4/2024',
      '1,50',
      '--1',
      '5 Jan',
      '3/4/24',
      '25:61',
      '9:30Z',
      '9:30:15.2500',
      '3/4/2024 9:30',
      '=SUM(',
      '==1',
    ];
    for (const typed of refused) {
      const parsed = parseUserInput(typed);
      expect(parsed.refused, typed).toBeDefined();
      expect(parsed.refused?.endsWith(KEEP_AS_TEXT), `${typed}: ${parsed.refused}`).toBe(true);
    }
    // and anything typed: refused only with the apostrophe offered
    fc.assert(
      fc.property(fc.string({ maxLength: 12 }), (typed) => {
        const parsed = parseUserInput(typed);
        if (parsed.refused) expect(parsed.refused.endsWith(KEEP_AS_TEXT)).toBe(true);
      }),
      { numRuns: 2000 },
    );
  });
});
