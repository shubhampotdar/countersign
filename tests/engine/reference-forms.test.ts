/**
 * Every form of formula and reference Excel has, each with the value Excel
 * gives, worked by hand (the tenth review, must 3): typed into a cell,
 * already in the file with something beside it edited, and through a merge,
 * the result is Excel's value or a mark. Never another value, and never an
 * error Excel would not show: an error from the engine not reading the
 * syntax is not Excel's. A form Excel stores otherwise than as a plain
 * formula (it spills, LET, @, #) may be refused when typed (stored-form.ts).
 *
 * The book: S1 holds A1 = 1, A2 = 2, B1 = 3, B2 = 4; O'Brien holds A1 = 7;
 * My Sheet holds A1 = 8, in that order. The formula is in S1!D1.
 */
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { storedFormula } from '../../src/engine/xlsx/stored-form';
import { cellKey, type CellValue } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { tableBook } from './builders/table-book';
import { buildZip } from './builders/zip';

const REFUSED = 'refused';
type Want = CellValue | typeof REFUSED;
const err = (error: string): CellValue => ({ error });

/** The reviewer's 59 forms (p/t10), their sheet names made this book's, then the other reference forms. */
const FORMS: Array<[string, Want]> = [
  ['=SUM({1,2;3,4})', 10],
  ['={1,2;3,4}', REFUSED],
  ["='O''Brien'!A1*2", 14],
  ["='My Sheet'!A1", 8],
  ['=SUM(A1:B2 A2:B2)', 6],
  ['=SUM((A1,B2))', 5],
  ['=A1%', 0.01],
  ['=-A1', -1],
  ['=+A1', 1],
  ['=--A1', 1],
  ['=1.5E+3*A1', 1500],
  ['=1e3', 1000],
  ['="say ""hi"""', 'say "hi"'],
  ['=LET(x,A1,x*2)', REFUSED],
  ['=LAMBDA(x,x*2)(A1)', REFUSED],
  ['=SUM(A1:A2,\nB1)', 6],
  ['= A1 + B1', 4],
  ['=A1:A2', REFUSED],
  ['=@A1:A2', REFUSED],
  ['=A1#', REFUSED],
  ['=[1]Sheet1!A1', REFUSED],
  ['=#REF!', err('#REF!')],
  ['=IF(A1>0,"y","n")', 'y'],
  ['=A1^-1', 1],
  ['=-A1^2', 1],
  ['=A1&"x"', '1x'],
  ['=TRUE', true],
  ['=SUM(A:A)', 3],
  // row 1 holds D1 itself: a circular reference, which Excel shows as 0
  ['=SUM(1:1)', 0],
  ['=S1!A1', 1],
  ['=A1<>B1', true],
  ['=A1>=B1', false],
  ['=ROUND(A1,)', 1],
  ['=IF(A1,,)', 0],
  ['=SUM(A1,,B1)', 4],
  ['=_xlfn.XLOOKUP(A1,A1:A2,B1:B2)', 3],
  ['=XLOOKUP(A1,A1:A2,B1:B2)', 3],
  ['=SUM(S1:S1!A1)', 1],
  ["=SUM('O''Brien:My Sheet'!A1)", 15],
  ['=A1 B1', err('#NULL!')],
  ['=(A1)', 1],
  ['=((A1+B1))*2', 8],
  ['=SUM(A1:A2)/COUNT(A1:A2)', 1.5],
  ['=" "', ' '],
  ['=N("x")', 0],
  ['=ISBLANK()', REFUSED],
  ['={"a";"b"}', REFUSED],
  ['={TRUE,FALSE}', REFUSED],
  ['={-1,2.5E-3}', REFUSED],
  ['=$A$1+A$1+$A1', 3],
  ['=a1+b1', 4],
  ['=sum(a1:a2)', 3],
  ['=SUM(A1:A2)\r\n', 3],
  ['=IFERROR(1/0,"—")', '—'],
  ['=CHAR(10)', '\n'],
  ['=1/0', err('#DIV/0!')],
  ['=#N/A', err('#N/A')],
  ['=SUM(A1.:.A2)', REFUSED],
  ['=TRIMRANGE(A1:A2)', REFUSED],
  // 3-D, quoted or not, in every function that takes one, and where it is not a whole argument
  ['=SUM(S1:My Sheet!A1)', REFUSED],
  ["=SUM(S1:'My Sheet'!A1)", REFUSED],
  ["=SUM('S1:My Sheet'!A1)", 16],
  ["=COUNT('S1:My Sheet'!A1)", 3],
  ["=AVERAGE('O''Brien:My Sheet'!A1)", 7.5],
  ["=MAX('S1:O''Brien'!A1,2)", 7],
  ["=PRODUCT('O''Brien:My Sheet'!A1)", 56],
  ["=SUM('S1:My Sheet'!A1:A2)", 18],
  ["=SUM('My Sheet:S1'!A1)", 16],
  ["=IFERROR(SUM('S1:My Sheet'!A1),0)", 16],
  ["=SUM('S1:My Sheet'!A1)+1", 17],
  ["=SUM('S1:My Sheet'!A1)*SUM(S1:S1!B1)", 48],
  ["=COUNTA('S1:My Sheet'!A1)", 3],
  ["=MIN('S1:My Sheet'!A1)", 1],
  ["=SUM('S1:Nowhere'!A1)", REFUSED],
  // external workbooks
  ["='[Book2.xlsx]Sheet1'!A1", REFUSED],
  ["='C:\\data\\[Book2.xlsx]Sheet1'!A1", REFUSED],
  // intersection and union
  ['=A1:B2 B1:B2', REFUSED],
  ['=SUM(A1:B2 B1:B2)', 7],
  ['=SUM((A1:A2,B1:B2))', 10],
  ['=COUNT((A1:A2,B1:B2))', 4],
  ['=SUM(A1:A2 B1:B2)', err('#NULL!')],
  // whole rows and columns, on another sheet too
  ['=SUM(B:B)', 7],
  ['=SUM(A:B)', 10],
  ['=SUM(2:2)', 6],
  ["=SUM('O''Brien'!A:A)", 7],
  ["=COUNT('My Sheet'!1:1)", 1],
  ['=SUM($A:$A)', 3],
  // spill references and implicit intersection
  ['=SUM(A1#)', REFUSED],
  ['=A1:A2*1', REFUSED],
  // Excel works on each value (3) and stores it with dynamic-array data; a plain formula takes
  // row 1's (1): refused when typed. SUMPRODUCT works on each in either
  ['=SUM(A1:A2*1)', REFUSED],
  ['=SUM(S1!A1:A2*1)', REFUSED],
  ["=SUM(1*'My Sheet'!A1:A2)", REFUSED],
  ['=SUM(IF(A1:A2>1,1,0))', REFUSED],
  ['=SUMPRODUCT(A1:A2*1)', 3],
  ['=SUMPRODUCT((A1:A2>1)*B1:B2)', 4],
  // Excel stores it as A1; typed, any @ is refused (stored-form.ts)
  ['=@A1', REFUSED],
  ['=INDEX(A1:A2,2)', 2],
  ['=INDEX(A1:A2,5)', err('#REF!')],
  ['=OFFSET(A1,1,1)', 4],
  ['=INDIRECT("B2")', 4],
  ['=INDIRECT("\'My Sheet\'!A1")', 8],
];

/** The book with each sheet's name, and `extra` cells on S1 (address to raw cell XML). */
function book(extra: Record<string, string> = {}): Buffer {
  const own: Record<string, string> = {
    A1: '<c r="A1"><v>1</v></c>',
    A2: '<c r="A2"><v>2</v></c>',
    B1: '<c r="B1"><v>3</v></c>',
    B2: '<c r="B2"><v>4</v></c>',
    ...extra,
  };
  const rows = new Map<number, string[]>();
  for (const [addr, xml] of Object.entries(own)) {
    const r = Number(/\d+/.exec(addr)?.[0]);
    rows.set(r, [...(rows.get(r) ?? []), xml]);
  }
  const s1 = [...rows.entries()]
    .toSorted((a, b) => a[0] - b[0])
    .map(([r, cells]) => `<row r="${r}">${cells.toSorted().join('')}</row>`)
    .join('');
  const parts = workbookParts([
    worksheet(`<sheetData>${s1}</sheetData>`),
    worksheet('<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>'),
    worksheet('<sheetData><row r="1"><c r="A1"><v>8</v></c></row></sheetData>'),
  ]).map((entry) =>
    entry.name === 'xl/workbook.xml'
      ? {
          ...entry,
          content: String(entry.content)
            .replace('name="S2"', 'name="O&apos;Brien"')
            .replace('name="S3"', 'name="My Sheet"'),
        }
      : entry,
  );
  return Buffer.from(buildZip(parts));
}

const xml = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** D1 holding the formula and the value Excel stored for it. */
function storedCell(input: string, want: CellValue): string {
  const formula = `<f>${xml(storedFormula(input.slice(1).trim()))}</f>`;
  if (typeof want === 'number') return `<c r="D1">${formula}<v>${want}</v></c>`;
  if (typeof want === 'boolean') return `<c r="D1" t="b">${formula}<v>${want ? 1 : 0}</v></c>`;
  if (typeof want === 'string') return `<c r="D1" t="str">${formula}<v>${xml(want)}</v></c>`;
  const error = want !== null && typeof want === 'object' && 'error' in want ? want.error : '';
  return `<c r="D1" t="e">${formula}<v>${error}</v></c>`;
}

const D1 = cellKey(1, 4);

/** Whether what was written is Excel's value or a mark. */
function rightOrMarked(got: { value?: CellValue; marked: boolean }, want: CellValue): boolean {
  if (got.marked) return true;
  // an empty text and 0 read alike where Excel shows nothing
  return JSON.stringify(got.value) === JSON.stringify(want);
}

async function typedInto(
  input: string,
): Promise<{ value?: CellValue; marked: boolean } | 'refused'> {
  try {
    const out = await applyEditsDetailed(book(), [{ kind: 'set', sheet: 'S1', addr: 'D1', input }]);
    const value = (await parseXlsx(out.buffer)).sheets[0].cells[D1]?.value;
    return { value, marked: (out.notRecalculated ?? []).includes("'S1'!D1") };
  } catch (error) {
    if (error instanceof InvalidEditError) return REFUSED;
    throw error;
  }
}

const PLAIN = FORMS.filter((form): form is [string, CellValue] => form[1] !== REFUSED);

describe('every form of formula and reference', () => {
  it.each(FORMS)(
    'typed: %j is Excel’s value, a mark, or refused as Excel stores it otherwise',
    async (input, want) => {
      const got = await typedInto(input);
      if (want === REFUSED) {
        // refused, or kept as Excel's value with a mark: never a value of the engine's
        if (got !== REFUSED) expect(got.marked).toBe(true);
        return;
      }
      expect(got).not.toBe(REFUSED);
      if (got === REFUSED) return;
      expect(rightOrMarked(got, want), JSON.stringify(got)).toBe(true);
    },
  );

  it.each(PLAIN)(
    'in the file, a cell it reads made a formula of the same value: %j',
    async (input, want) => {
      const out = await applyEditsDetailed(book({ D1: storedCell(input, want) }), [
        { kind: 'set', sheet: 'S1', addr: 'A1', input: '=1' },
        { kind: 'set', sheet: 'S1', addr: 'E9', input: '5' },
      ]);
      const value = (await parseXlsx(out.buffer)).sheets[0].cells[D1]?.value;
      const marked = (out.notRecalculated ?? []).includes("'S1'!D1");
      expect(rightOrMarked({ value, marked }, want), JSON.stringify({ value, marked })).toBe(true);
    },
  );

  it.each(PLAIN)(
    'merged: Main types beside it, the draft makes A1 a formula: %j',
    async (input, want) => {
      const base = await parseXlsx(book({ D1: storedCell(input, want) }));
      const main = await parseXlsx(
        book({ D1: storedCell(input, want), F9: '<c r="F9"><v>1</v></c>' }),
      );
      const draft = await parseXlsx(
        book({ D1: storedCell(input, want), A1: '<c r="A1"><f>1</f><v>1</v></c>' }),
      );
      const cell = mergeWorkbooks(base, main, draft).model.sheets[0].cells[D1];
      expect(
        rightOrMarked({ value: cell?.value, marked: !!cell?.stale }, want),
        JSON.stringify(cell),
      ).toBe(true);
    },
  );
});

describe('structured references with special characters', () => {
  // Table1 over A1:B5: Name and “Amt #1”, rows a 1, b 2, c 3, a totals row
  const TABLE: Array<[string, CellValue]> = [
    ["=SUM(Table1[Amt '#1])", 6],
    ["=SUM(Table1[[#Data],[Amt '#1]])", 6],
    ["=Table1[[#Totals],[Amt '#1]]", 6],
    ['=COUNTA(Table1[#Headers])', 2],
    ["=SUM(Table1[[Name]:[Amt '#1]])", 6],
    ['=ROWS(Table1)', 3],
    ['=COUNTA(Table1[[#All],[Name]])', 5],
  ];
  it.each(TABLE)('typed beside the table: %j', async (input, want) => {
    let got: { value?: CellValue; marked: boolean } | 'refused';
    try {
      const out = await applyEditsDetailed(tableBook({ amountName: 'Amt #1' }), [
        { kind: 'set', sheet: 'S1', addr: 'E3', input },
      ]);
      got = {
        value: (await parseXlsx(out.buffer)).sheets[0].cells[cellKey(3, 5)]?.value,
        marked: (out.notRecalculated ?? []).includes("'S1'!E3"),
      };
    } catch (error) {
      if (!(error instanceof InvalidEditError)) throw error;
      got = REFUSED;
    }
    expect(got).not.toBe(REFUSED);
    if (got !== REFUSED) expect(rightOrMarked(got, want), JSON.stringify(got)).toBe(true);
  });
});
