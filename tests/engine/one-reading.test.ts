/**
 * Review 8, the rule behind items 1, 2, 4 and 5: one function answers "what
 * does this formula read" (reads.ts), and it is total: the cells, or unknown.
 * Unknown (a parse failure, a function it does not know, INDIRECT of a
 * computed address) is fed by any change. Every consumer uses it, marks
 * spread through it to a fixed point, and a model is complete (its date
 * system, precision and tables) wherever it is built.
 *
 * Before: a range built at run time, an intersection or a union was read as
 * plain references the engine's own graph never saw, so a change fed it and
 * it kept Excel's old value unmarked (p04); a name in Cyrillic or Chinese was
 * not a name (p02 D); a row edit in a 1904 workbook recalculated in the 1900
 * system (p01); a formula reading a hidden row's SUBTOTAL was not marked (p08).
 */
import { describe, expect, it } from 'vitest';
import { quoteSheetName, toA1 } from '../../src/engine/xlsx/a1';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { recalcModel } from '../../src/engine/xlsx/recalc';
import { FormulaReader, reach } from '../../src/engine/xlsx/reads';
import {
  complete,
  positionKey,
  type CellModel,
  type Workbook,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { applyEdit } from './builders/edits';
import { oneSheet } from './builders/packages';
import { tableBook } from './builders/table-book';
import { buildZip } from './builders/zip';
import JSZip from 'jszip';

type Cell = [addr: string, value: number | string, formula?: string];

const escape = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** The sheet XML of `cells`, each with Excel's cached value; rows hidden as `hidden` says. */
function sheetXml(cells: Cell[], hidden: number[] = []): string {
  const rows = new Map<number, string[]>();
  for (const [addr, value, formula] of cells) {
    const r = Number(/\d+/.exec(addr)?.[0]);
    // a formula's text value is written as Excel writes it (t="str"), an error as an error (t="e")
    const kind = typeof value === 'number' ? '' : value.startsWith('#') ? ' t="e"' : ' t="str"';
    const xml =
      typeof value === 'number' || formula
        ? `<c r="${addr}"${kind}>${formula ? `<f>${escape(formula)}</f>` : ''}<v>${escape(String(value))}</v></c>`
        : `<c r="${addr}" t="inlineStr"><is><t>${escape(value)}</t></is></c>`;
    rows.set(r, [...(rows.get(r) ?? []), xml]);
  }
  for (const r of hidden) if (!rows.has(r)) rows.set(r, []);
  const body = [...rows]
    .toSorted(([a], [b]) => a - b)
    .map(
      ([r, xml]) => `<row r="${r}"${hidden.includes(r) ? ' hidden="1"' : ''}>${xml.join('')}</row>`,
    )
    .join('');
  return `<sheetData>${body}</sheetData>`;
}

/** A one-sheet workbook (the sheet is S1); `workbook` changes its workbook part. */
function book(
  cells: Cell[],
  options: {
    names?: Record<string, string>;
    workbook?: (xml: string) => string;
    hidden?: number[];
  } = {},
): Buffer {
  const names = options.names
    ? `<definedNames>${Object.entries(options.names)
        .map(([name, formula]) => `<definedName name="${name}">${escape(formula)}</definedName>`)
        .join('')}</definedNames>`
    : '';
  const parts = oneSheet(sheetXml(cells, options.hidden), names);
  if (options.workbook)
    for (const part of parts)
      if (part.name === 'xl/workbook.xml') part.content = options.workbook(String(part.content));
  return buildZip(parts);
}

const S1 = quoteSheetName('S1');

const cell = (r: number, c: number, formula?: string): CellModel => ({
  r,
  c,
  value: 1,
  ...(formula ? { formula } : {}),
});
const key = (r: number, c: number) => positionKey('S', r, c);

const date1904 = (xml: string) => xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>');

/** The cells of item 5: a SUBTOTAL over B2:B4, a chain reading it, and a formula that does not. */
const visibilityCells = (a2: string): Cell[] => [
  ['A2', a2],
  ['B2', 1],
  ['B3', 2],
  ['B4', 3],
  ['F1', 6, 'SUBTOTAL(109,B2:B4)'],
  ['F2', 12, 'F1*2'],
  ['G1', 24, 'F2*2'],
  ['H1', 1, 'B2*1'],
];

/** Table1 (tableBook) with E1 outside it reading its column, Excel's value cached. */
async function withReader(table: Buffer, cached: number): Promise<Buffer> {
  const zip = await JSZip.loadAsync(table);
  const xml = await (zip.file('xl/worksheets/sheet1.xml')?.async('string') ?? '');
  zip.file(
    'xl/worksheets/sheet1.xml',
    xml.replace('</row>', `<c r="E1"><f>SUM(Table1[Amt])</f><v>${cached}</v></c></row>`),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** A cell of the written file: its value, or "marked" when it keeps Excel's value and is named. */
async function written(
  out: { buffer: Buffer; notRecalculated?: string[] },
  addr: string,
): Promise<unknown> {
  if (out.notRecalculated?.includes(`${S1}!${addr}`)) return 'marked';
  const model = await parseXlsx(out.buffer);
  const found = Object.values(model.sheets[0].cells).find((one) => toA1(one.r, one.c) === addr);
  return found?.value;
}

const set = (buffer: Buffer, addr: string, input: string) =>
  applyEditsDetailed(buffer, [{ kind: 'set', sheet: 'S1', addr, input }]);

describe('item 1: a formula whose reads the engine cannot compute is fed and marked', () => {
  it.each([
    ['a range ending at run time', 'SUM(B1:INDEX(B:B,COUNTA(A:A)))', 60],
    ['a range built of two INDEXes', 'SUM(INDEX(B1:B3,1):INDEX(B1:B3,3))', 60],
    ['an intersection', 'SUM(B1:B3 B2:B3)', 50],
    ['a union', 'SUM((B1,B2))', 30],
  ])('%s, and what reads it', async (_what, formula, cached) => {
    const buffer = book([
      ['A1', 'a'],
      ['A2', 'b'],
      ['A3', 'c'],
      ['B1', 10],
      ['B2', 20],
      ['B3', 30],
      ['D1', cached, formula],
      ['E1', cached * 2, 'D1*2'],
    ]);
    const out = await set(buffer, 'B2', '25');
    expect(await written(out, 'D1')).toBe('marked');
    expect(await written(out, 'E1')).toBe('marked');
  });

  it('an edit that feeds none of it leaves it alone', async () => {
    const buffer = book([
      ['B1', 10],
      ['B2', 20],
      ['C9', 1],
      ['D1', 30, 'SUM((B1,B2))'],
    ]);
    const out = await set(buffer, 'C9', '2');
    expect(out.notRecalculated ?? []).toEqual([]);
  });
});

describe('item 2: a name in any script is a name', () => {
  // the engine's calculator takes names in Latin letters only; one in another script is
  // given to it by an alias (the ninth review, item 11: names-any-script.test.ts), so
  // what reads it is computed too
  it.each([
    ['Größe', 10],
    ['Umsätze', 10],
    ['Taux_TVA_é', 10],
    ['Rate', 10],
    ['Ставка', 10],
    ['税率', 10],
  ])('%s = S1!$A$1: what reads it is computed', async (name, expected) => {
    const buffer = book(
      [
        ['A1', 4],
        ['B1', 8, `${name}*2`],
        ['C1', 16, 'B1*2'],
      ],
      { names: { [name]: 'S1!$A$1' } },
    );
    const out = await set(buffer, 'A1', '5');
    expect(await written(out, 'B1')).toBe(expected);
    expect(await written(out, 'C1')).toBe(20);
  });
});

describe('item 4: a row edit computes in the workbook’s own date system and precision', () => {
  // the 1904 serial of 1 January 2024
  const d = 43830;
  const dated = book(
    [
      ['B1', d + 5, 'MAX(A2:A4)+ROWS(A2:A4)'],
      ['C1', d + 3, 'DATE(2024,1,1)+ROWS(A2:A4)'],
      ['A2', d],
      ['A3', d + 1],
      ['A4', d + 2],
    ],
    { workbook: date1904 },
  );

  it.each([
    ['inserting', 'insertRow' as const, 4],
    ['deleting', 'deleteRow' as const, 2],
  ])('%s a row in a 1904 workbook', async (_what, kind, rows) => {
    const out = await applyEditsDetailed(dated, [{ kind, sheet: 'S1', row: 3 }]);
    expect(await written(out, 'B1')).toBe(d + 2 + rows);
    expect(await written(out, 'C1')).toBe(d + rows);
  });

  it('inserting a row in a precision-as-displayed workbook marks what it reaches', async () => {
    const buffer = book(
      [
        ['B1', 9.6, 'SUM(A2:A4)+ROWS(A2:A4)'],
        ['A2', 1.2],
        ['A3', 2.2],
        ['A4', 3.2],
      ],
      { workbook: (xml) => xml.replace('</workbook>', '<calcPr fullPrecision="0"/></workbook>') },
    );
    const out = await applyEditsDetailed(buffer, [{ kind: 'insertRow', sheet: 'S1', row: 3 }]);
    expect(await written(out, 'B1')).toBe('marked');
  });

  it('a model built by hand is completed before the engine computes with it', () => {
    expect(complete({ sheets: [] })).toEqual({
      sheets: [],
      date1904: false,
      precisionAsDisplayed: false,
      tables: [],
    });
  });
});

// The coordinator's leftover (d): no entry point drops a workbook setting. One workbook holds all
// three (1904 dates, precision as displayed, a table); every way the engine writes or computes one
// keeps them, in the model and in the file.
const settings = (xml: string) =>
  date1904(xml).replace('</workbook>', '<calcPr fullPrecision="0"/></workbook>');
const withSettings = async (): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(tableBook());
  zip.file('xl/workbook.xml', settings((await zip.file('xl/workbook.xml')?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer' });
};
// the rebuild writer cannot keep a table on a sheet whose columns moved: it names it lost, and
// the merge is not written (limitations.md, section 5); the other two settings it keeps
const holds = async (buffer: Buffer, lost: string[] = []): Promise<void> => {
  const model = await parseXlsx(buffer);
  expect(model.date1904).toBe(true);
  expect(model.precisionAsDisplayed).toBe(true);
  if (lost.includes('1 Excel table')) expect(model.tables).toEqual([]);
  else expect(model.tables).toEqual([expect.objectContaining({ name: 'Table1' })]);
  const workbook =
    (await (await JSZip.loadAsync(buffer)).file('xl/workbook.xml')?.async('string')) ?? '';
  expect(workbook).toMatch(/date1904="(1|true)"/);
  expect(workbook).toMatch(/fullPrecision="(0|false)"/);
};
const merged = async (branchOf: (model: Workbook) => WorkbookModel, writer: string) => {
  const buffer = await withSettings();
  const model = await parseXlsx(buffer);
  const result = xlsxEngine.merge(model, model, branchOf(model), {});
  expect(result.conflicts).toEqual([]);
  const out = await result.write({ base: buffer, main: buffer, branch: buffer });
  expect(out.writer).toBe(writer);
  return [out.buffer, out.lost ?? []] as const;
};

describe('no entry point drops a workbook setting', () => {
  it('the starting workbook holds all three', async () => {
    await holds(await withSettings());
  });

  it.each([
    ['an edit', { kind: 'set', sheet: 'S1', addr: 'E1', input: '2024-03-04 09:30' }],
    ['a row edit', { kind: 'insertRow', sheet: 'S1', row: 3 }],
    ['a row deleted', { kind: 'deleteRow', sheet: 'S1', row: 3 }],
  ] as const)('%s', async (_what, edit) => {
    const out = await applyEditsDetailed(await withSettings(), [edit]);
    await holds(out.buffer);
  });

  it('a merge the patch writer writes', async () => {
    const [buffer, lost] = await merged(
      (model) => applyEdit(model, { kind: 'value', sheet: 0, r: 2, c: 2, value: 7 }),
      'patch',
    );
    expect(lost).toEqual([]);
    await holds(buffer);
  });

  it('a merge the rebuild writer writes, for a column inserted', async () => {
    const [buffer, lost] = await merged(
      (model) => applyEdit(model, { kind: 'insert', axis: 'col', sheet: 0, at: 2 }),
      'rebuild',
    );
    expect(lost).toEqual(['1 Excel table']);
    await holds(buffer, lost);
  });

  it('a recalculation', async () => {
    const model = complete(await parseXlsx(await withSettings()));
    const { model: after } = recalcModel(model);
    expect(after.date1904).toBe(true);
    expect(after.precisionAsDisplayed).toBe(true);
    expect(after.tables).toEqual(model.tables);
  });
});

describe('item 5: a row the merge hid marks every formula reading what counts only shown rows', () => {
  it('the SUBTOTAL over it, and the chain reading that', async () => {
    const base = book(visibilityCells('x'));
    const main = book(visibilityCells('renamed'));
    const draft = book(visibilityCells('x'), { hidden: [3] });
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    expect(result.unresolved).toEqual([]);
    const out = await result.write({ base, main, branch: draft });
    expect([...(out.notRecalculated ?? [])].toSorted()).toEqual(
      [`${S1}!F1`, `${S1}!F2`, `${S1}!G1`].toSorted(),
    );
  });
});

describe('item 3: a table the draft grew is merged three ways, and what reads it fed', () => {
  const rows: Array<[string, number]> = [
    ['a', 1],
    ['b', 2],
    ['c', 3],
  ];

  it('Main changes a value in the table, the draft adds a row to it', async () => {
    const base = await withReader(tableBook({ rows }), 6);
    const main = await withReader(tableBook({ rows, cells: { B2: 5 } }), 10);
    const draft = await withReader(tableBook({ rows: [...rows, ['d', 10]] }), 16);
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    expect(result.unresolved).toEqual([]);
    expect(result.model.tables).toEqual([
      expect.objectContaining({ name: 'Table1', r1: 1, c1: 1, r2: 6, c2: 2 }),
    ]);
    const out = await result.write({ base, main, branch: draft });
    const back = await parseXlsx(out.buffer);
    expect(back.tables).toEqual([expect.objectContaining({ r1: 1, r2: 6 })]);
    // the column is 5, 2, 3 and 10: whatever reads it is 20, or keeps Excel's value marked
    for (const addr of ['E1', 'B6']) expect([20, 'marked']).toContain(await written(out, addr));
  });
});

describe('the one reading of a formula', () => {
  const model = complete({
    sheets: [
      { name: 'S', rowCount: 9, colCount: 9, cells: { '1:1': cell(1, 1) } },
      { name: "Bob's", rowCount: 9, colCount: 9, cells: {} },
      { name: 'Übersicht', rowCount: 9, colCount: 9, cells: {} },
      { name: 'T', rowCount: 9, colCount: 9, cells: {} },
    ],
    names: [
      { name: 'Rate', formula: 'S!$A$1' },
      { name: 'Ставка', formula: 'Rate*2' },
      { name: 'Local', formula: "'Bob''s'!$B$2", scope: 'T' },
      { name: 'Moving', formula: 'OFFSET(S!$A$1,1,0)' },
    ],
    tables: [
      {
        name: 'Sales',
        sheet: 'T',
        r1: 1,
        c1: 1,
        r2: 5,
        c2: 2,
        columns: ['Name', 'Amt'],
        headerRows: 1,
        totalsRows: 1,
      },
    ],
  });
  const reader = new FormulaReader(model);
  const areas = (sheet: string, formula: string) =>
    reader
      .read(sheet, formula)
      ?.areas.map((a) => `${a.sheet}!${toA1(a.r1, a.c1)}:${toA1(a.r2, a.c2)}`);

  it.each([
    ['a cell', 'A1+1', ['s!A1:A1']],
    ['an absolute range', 'SUM($B$2:$C$3)', ['s!B2:C3']],
    ['a quoted sheet with an apostrophe', "'Bob''s'!C3*2", ["bob's!C3:C3"]],
    ['a sheet in another script', 'Übersicht!A1', ['übersicht!A1:A1']],
    ['a 3-D reference', 'SUM(S:Übersicht!B2)', ['s!B2:B2', "bob's!B2:B2", 'übersicht!B2:B2']],
    ['a name of a name, in Cyrillic', 'Ставка+1', ['s!A1:A1']],
    ['a table column', 'SUM(Sales[Amt])', ['t!B2:B4']],
    ['a table with its totals', 'SUM(Sales[#All])', ['t!A1:B5']],
    ['INDIRECT of a constant', 'INDIRECT("S!B9")', ['s!B9:B9']],
    ['a range built at run time: its bounding range', 'SUM(A1:INDEX(B1:B5,2))', ['s!A1:B5']],
    ['an intersection: all its operands', 'SUM(A1:A3 A2:B2)', ['s!A1:A3', 's!A2:B2']],
  ])('%s', (_what, formula, expected) => {
    expect(areas('S', formula)).toEqual(expect.arrayContaining(expected));
  });

  // another workbook's cells change with no edit here: read as nothing, as a constant is (the
  // nineteenth review, should 4); before, any one counted as reached by every edit
  it.each([
    ['a link to another file', '[1]Sheet1!A1', []],
    ['a link beside a cell', '[1]Sheet1!A1+B2', ['s!B2:B2']],
    ['a quoted sheet in another file', "SUM('[2]My data'!A1:B3)*A1", ['s!A1:A1']],
    ['a name in another file', '[1]!Rate*C3', ['s!C3:C3']],
  ])('%s: read as nothing', (_what, formula, expected) => {
    expect(areas('S', formula)).toEqual(expected);
  });

  it('a link to another file is reached by no edit', () => {
    const linked = complete({
      sheets: [
        {
          name: 'S',
          rowCount: 2,
          colCount: 2,
          cells: {
            '1:1': cell(1, 1),
            '1:2': cell(1, 2, '[1]Sheet1!A1*2'),
            '2:2': cell(2, 2, 'A1+[1]Sheet1!A1'),
          },
        },
      ],
    });
    expect([...reach(linked, [{ sheet: 'S', r: 1, c: 1 }])].toSorted()).toEqual(
      [key(1, 1), key(2, 2)].toSorted(),
    );
  });

  it('a sheet’s own name first', () => {
    expect(areas('T', 'Local+1')).toEqual(["bob's!B2:B2"]);
    expect(areas('S', 'Local+1')).toBeUndefined();
  });

  it.each([
    ['INDIRECT of a computed address', 'INDIRECT("S!B"&A1)'],
    ['OFFSET', 'OFFSET(A1,1,0)'],
    ['a name holding OFFSET', 'Moving*2'],
    ['a function it does not know', 'MYADDIN(A1)'],
    ['a user function', '_xludf.MINE(A1)'],
    ['an unknown name', 'Nowhere*2'],
    ['text that does not parse', 'SUM((A1'],
  ])('%s: unknown', (_what, formula) => {
    expect(reader.read('S', formula)).toBeNull();
  });

  it('marks spread to a fixed point, an unknown formula reached by anything', () => {
    const chain = complete({
      sheets: [
        {
          name: 'S',
          rowCount: 5,
          colCount: 5,
          cells: {
            '1:1': cell(1, 1),
            '1:2': cell(1, 2, 'A1*2'),
            '1:3': cell(1, 3, 'SUM(B1:B1)'),
            '1:4': cell(1, 4, 'C1+1'),
            '2:1': cell(2, 1, 'INDIRECT("Z"&9)'),
            '2:2': cell(2, 2, 'A2+1'),
            '3:1': cell(3, 1, 'E5+1'),
          },
        },
      ],
    });
    const reached = reach(chain, [{ sheet: 'S', r: 1, c: 1 }]);
    expect([...reached].toSorted()).toEqual(
      [key(1, 1), key(1, 2), key(1, 3), key(1, 4), key(2, 1), key(2, 2)].toSorted(),
    );
  });
});

// E3: only a formula that makes a number of the text is marked, with what it feeds; a lookup
// over a table holding the text reads it as text in Excel and the engine alike
const lookupBook = () =>
  book([
    ['D1', '3/4/2024'],
    ['D2', 2],
    ['E1', 10],
    ['E2', 20],
    ['F1', 1],
    ['C1', 0, 'IFERROR(VLOOKUP(F1,D1:E2,2,0),0)'],
    ['G1', 0, 'IF(F1=2,D1,0)'],
    ['H1', 1, 'G1+1'],
    ['I1', 0, 'IF(F1=2,LEN(D1),0)'],
    ['J1', 1, 'I1+1'],
  ]);

// the twentieth review, must 1: Excel converts a text given to these as a value, not through a reference
describe('a text given as a value where a number goes is marked', () => {
  // A1 holds "pending", each formula Excel's value for it; the edit makes A1 a date's text
  it.each([
    ['SUM(TRIM(A1),B1)', '#VALUE!'],
    ['COUNT(TRIM(A1),B1)', 1],
    ['MAX(TRIM(A1),B1)', '#VALUE!'],
    ['AVERAGE(LEFT(A1,10),B1)', '#VALUE!'],
    ['SUM(IF(B1>0,TRIM(A1),0))', '#VALUE!'],
    ['IF(B1>0,INDEX(E1:F1,1,LEFT(A1,1)),0)', '#VALUE!'],
    ['IF(NOT(TRIM(A1)),B1,0)', '#VALUE!'],
  ])('%s', async (formula, cached) => {
    const buffer = book([
      ['A1', 'pending'],
      ['B1', 1],
      ['E1', 5],
      ['F1', 6],
      ['C1', cached, formula],
    ]);
    expect(await written(await set(buffer, 'A1', "'1/03/2024"), 'C1')).toBe('marked');
  });

  it.each([
    ['a lookup of the text', 'IF(B1>0,MATCH(A1,A1:A2,0),0)', 1, 1],
    ['the text passed on', 'IF(B1>0,TRIM(A1),"")', 'pending', '1/03/2024'],
    ['a range holding it', 'SUM(A1:B1)', 1, 1],
  ])('computes %s', async (_what, formula, cached, expected) => {
    const buffer = book([
      ['A1', 'pending'],
      ['B1', 1],
      ['C1', cached, formula],
    ]);
    expect(await written(await set(buffer, 'A1', "'1/03/2024"), 'C1')).toBe(expected);
  });
});

describe('item 8: text a locale reads as a date is not guessed', () => {
  // 2024-03-04 is day 45,355 of the 1900 system
  it.each([
    ['day and month in numbers', [['A1', '3/4/2024']] as Cell[], 'A1+B1', 'marked'],
    ['a month’s name', [['A1', '4 Mar 2024']] as Cell[], 'A1+B1', 'marked'],
    ['a literal in the formula', [] as Cell[], 'DATEVALUE("10/03/2024")+B1', 'marked'],
    ['ISO, which every locale reads alike', [['A1', '2024-03-04']] as Cell[], 'A1+B1', 45_357],
  ])('%s', async (_what, cells, formula, expected) => {
    const buffer = book([...cells, ['B1', 1], ['C1', 45_356, formula]]);
    expect(await written(await set(buffer, 'B1', '2'), 'C1')).toBe(expected);
  });

  it('marks only what a change feeds', async () => {
    const buffer = book([
      ['A1', '3/4/2024'],
      ['B1', 1],
      ['C1', 45_356, 'A1+1'],
      ['D1', 2, 'B1+1'],
    ]);
    const out = await set(buffer, 'B1', '5');
    expect(await written(out, 'D1')).toBe(6);
    expect(out.notRecalculated ?? []).not.toContain(`${S1}!C1`);
  });
  it('a lookup over a table holding the text is computed', async () => {
    expect(await written(await set(lookupBook(), 'F1', '2'), 'C1')).toBe(20);
  });

  it('a formula passing the text on is followed: what makes a number of it is marked', async () => {
    const out = await set(lookupBook(), 'F1', '2');
    expect(await written(out, 'H1')).toBe('marked');
  });

  it('a formula whose value is a number passes no text on', async () => {
    const out = await set(lookupBook(), 'F1', '2');
    expect(await written(out, 'I1')).toBe(8);
    expect(await written(out, 'J1')).toBe(9);
  });
});

describe('item 11: what Excel takes as arrays is computed as arrays, or marked', () => {
  // A1:A3 = 1, 2, 3 and B1:B3 = 10, 20, 30; A2 becomes 5
  it.each([
    ['SUMPRODUCT((A1:A3>1)*B1:B3)', 50, 50],
    ['SUMPRODUCT(A1:A3*B1:B3)', 140, 200],
    ['SUMPRODUCT(--(A1:A3>1),B1:B3)', 50, 50],
    ['A1+SUMPRODUCT(A1:A3,B1:B3)', 141, 201],
    ['SUM(CHOOSE(2,A1:A3,B1:B3))', 60, 60],
    ['SUM(CHOOSE(1,A1:A3,B1:B3))', 6, 9],
    ['SUM(INDEX(A1:B3,0,1))', 6, 9],
    ['SUM(INDEX(A1:B3,2,0))', 22, 25],
    ['IFERROR(SUM(INDEX(A1:B3,0,3)),-1)', -1, -1],
    // an older Excel takes one cell of each range here: marked, not guessed
    ['SUM(IF(A1:A3>1,B1:B3))', 50, 'marked'],
    ['SUM(A1:A3*B1:B3)', 140, 'marked'],
    // a computed column: HyperFormula refuses INDEX(…,0,n)
    ['SUM(INDEX(A1:B3,0,MATCH(10,B1:B1,0)))', 6, 'marked'],
  ])('%s', async (formula, cached, expected) => {
    const buffer = book([
      ['A1', 1],
      ['A2', 2],
      ['A3', 3],
      ['B1', 10],
      ['B2', 20],
      ['B3', 30],
      ['C1', cached, formula],
    ]);
    expect(await written(await set(buffer, 'A2', '5'), 'C1')).toBe(expected);
  });
});

describe('item 13: a table column is read at the grain of its column', () => {
  // Table1 on A1:B5: Name and Amt, rows a 1, b 2, c 3, and B5 = SUBTOTAL(109,Table1[Amt])
  it('an edit to the Name column feeds nothing that reads only Amt', async () => {
    const model = complete(await parseXlsx(tableBook()));
    const total = positionKey('S1', 5, 2);
    expect(reach(model, [{ sheet: 'S1', r: 3, c: 1 }]).has(total)).toBe(false);
    expect(reach(model, [{ sheet: 'S1', r: 3, c: 2 }]).has(total)).toBe(true);
  });

  it('so typing a name leaves the total as it was, unmarked; typing an amount recomputes it', async () => {
    const renamed = await set(tableBook(), 'A3', 'renamed');
    expect(renamed.notRecalculated ?? []).toEqual([]);
    expect(await written(renamed, 'B5')).toBe(6);
    // Table1[Amt] is handed to HyperFormula as the range it names (withTablesWritten): 1 + 10 + 3
    const amount = await set(tableBook(), 'B3', '10');
    expect(await written(amount, 'B5')).toBe(14);
  });

  // the edited workbook's tables move with its rows: a formula reading a column after a row is
  // inserted or deleted reads where the column now is, not where it was
  it.each([
    ['inserted above the table', { kind: 'insertRow', row: 1 }, 'E2', 6],
    ['inserted inside its data (empty)', { kind: 'insertRow', row: 3 }, 'E1', 6],
    ['deleted inside its data', { kind: 'deleteRow', row: 3 }, 'E1', 4],
  ] as const)('a row %s: the column is read where it is', async (_, edit, at, expected) => {
    const out = await applyEditsDetailed(await withReader(tableBook(), 6), [
      { ...edit, sheet: 'S1' },
    ]);
    expect(await written(out, at)).toBe(expected);
  });
});

describe('E3: calibration holds a formula to what it reads, not to what Excel cannot be asked', () => {
  // F1 is the input typed; C1 reads what calibration judges, and F1, with Excel's value cached
  it.each([
    // a row or column left out of INDEX is 0 to Excel: all of a line, the one there is here
    [
      'INDEX with its row left out',
      [
        ['A1', 10],
        ['B1', 20],
        ['D1', 20, 'INDEX(A1:B1,,2)'],
      ] as Cell[],
      'D1+F1',
      21,
      25,
    ],
    [
      'INDEX with its column left out',
      [
        ['A1', 10],
        ['A2', 20],
        ['D1', 20, 'INDEX(A1:A2,2,)'],
      ] as Cell[],
      'D1+F1',
      21,
      25,
    ],
    [
      'INDEX with 0 for a row, its column read from a cell',
      [
        ['A1', 10],
        ['B1', 20],
        ['E1', 2],
        ['D1', 20, 'INDEX(A1:B1,0,E1)'],
      ] as Cell[],
      'D1+F1',
      21,
      25,
    ],
    // Excel stored a value just under half way between two 15-digit numbers, and the engine
    // computes the next number up, just over: one rounds down, the other up
    [
      'a value stored half way at the 16th digit',
      [
        ['A1', 0.485_610_210_285_321_53],
        ['D1', 0.485_610_210_285_321_5, 'A1*1'],
      ] as Cell[],
      'D1*F1',
      0.485_610_210_285_321_5,
      2.428_051_051_426_61,
    ],
    // the engine has not the other workbook (#REF!), and keeps no value for a cell reading itself (#CYCLE!)
    [
      'a link to another workbook’s cell',
      [['D1', 20, "'[2]Budget'!N43"]] as Cell[],
      'D1+F1',
      21,
      25,
    ],
    ['a cell reading itself', [['D1', 20, 'S1!D1']] as Cell[], 'D1+F1', 21, 25],
  ])('%s', async (_what, cells, formula, cached, expected) => {
    const buffer = book([...cells, ['F1', 1], ['C1', cached, formula]]);
    const value = await written(await set(buffer, 'F1', '5'), 'C1');
    expect(typeof value === 'number' ? Number(value.toPrecision(15)) : value).toBe(expected);
  });

  it.each(["='[2]Budget'!N43", '=S1!D1'])(
    'marks %s typed in, and does not give it the value the cell held',
    async (input) => {
      const buffer = book([
        ['D1', 7],
        ['F1', 1],
        ['C1', 8, 'D1+F1'],
      ]);
      const out = await applyEditsDetailed(buffer, [
        { kind: 'set', sheet: 'S1', addr: 'D1', input },
      ]);
      expect(await written(out, 'D1')).toBe('marked');
      expect(await written(out, 'C1')).toBe('marked');
    },
  );

  it('computes a cell reading itself once it is typed anew', async () => {
    const buffer = book([
      ['D1', 20, 'S1!D1'],
      ['F1', 1],
      ['C1', 21, 'D1+F1'],
    ]);
    const out = await applyEditsDetailed(buffer, [
      { kind: 'set', sheet: 'S1', addr: 'D1', input: '=F1*3' },
    ]);
    expect(await written(out, 'D1')).toBe(3);
    expect(await written(out, 'C1')).toBe(4);
  });
});
