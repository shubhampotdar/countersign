/**
 * Totals over appended records (the tenth review, should 3). The lines both
 * sides add past the end of the data, which the merge keeps, form one run. A
 * range a side stretched over its own added line means "through the last
 * record": it reaches the run's last line, so two sides extending the same
 * total agree (no conflict), and one side's extension takes in the other's
 * records. Each formula carried so is named in a notice; a range ending just
 * before the run, covering none of it, is left as written and named too. The
 * same for a defined name and a table. The self-check knows the rule.
 *
 * Generated: base records, each side appending some records and extending the
 * total or not; the merged total reads through the last record when either
 * side extended it, as written otherwise, with Excel's value, no conflict, a
 * notice naming it, and a clean self-check.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { selfCheckXlsx } from '../../src/engine/xlsx/selfcheck';
import {
  cellKey,
  type CellModel,
  type TableRange,
  type Workbook,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Entry = [name: string, amount: number];

const BASE: Entry[] = [
  ['a', 1],
  ['b', 2],
  ['c', 3],
];

/** Sheet S: a header, the records in A and B from row 2, and E1 = SUM(B2:B`end`) with Excel's value. */
function book(records: Entry[], end: number, extra: Partial<Workbook> = {}): Workbook {
  const cells: Record<string, CellModel> = {};
  const put = (r: number, c: number, value: CellModel['value'], formula?: string) => {
    cells[cellKey(r, c)] = formula ? { r, c, value, formula } : { r, c, value };
  };
  put(1, 1, 'Name');
  put(1, 2, 'Amt');
  records.forEach(([name, amount], i) => {
    put(i + 2, 1, name);
    put(i + 2, 2, amount);
  });
  const total = records.slice(0, end - 1).reduce((sum, [, amount]) => sum + amount, 0);
  put(1, 5, total, `SUM(B2:B${end})`);
  return {
    sheets: [{ name: 'S', rowCount: records.length + 1, colCount: 5, cells }],
    names: [],
    tables: [],
    date1904: false,
    precisionAsDisplayed: false,
    ...extra,
  };
}

const total = (workbook: WorkbookModel): CellModel | undefined => workbook.sheets[0].cells['1:5'];

/** Base, and Main and the draft each appending `mine` and `theirs`, extending the total or not. */
function sides(mine: Entry[], mainExtends: boolean, theirs: Entry[], draftExtends: boolean) {
  const end = BASE.length + 1;
  return {
    base: book(BASE, end),
    main: book([...BASE, ...mine], mainExtends ? end + mine.length : end),
    draft: book([...BASE, ...theirs], draftExtends ? end + theirs.length : end),
  };
}

function merged(mine: Entry[], mainExtends: boolean, theirs: Entry[], draftExtends: boolean) {
  const { base, main, draft } = sides(mine, mainExtends, theirs, draftExtends);
  const result = mergeWorkbooks(base, main, draft);
  const check = selfCheckXlsx(base, main, draft, result.model, result.conflicts);
  return { result, residue: check.residue, notices: result.notices ?? [] };
}

/** The workbook as a file: the same sheet (named S1), the total with its cached value. */
const file = (rows: Entry[], end: number): Buffer => {
  const body = rows
    .map(
      ([name, amount], i) =>
        `<row r="${i + 2}"><c r="A${i + 2}" t="inlineStr"><is><t>${name}</t></is></c><c r="B${i + 2}"><v>${amount}</v></c></row>`,
    )
    .join('');
  const sum = rows.slice(0, end - 1).reduce((s, [, amount]) => s + amount, 0);
  return buildZip(
    workbookParts([
      worksheet(
        `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Amt</t></is></c><c r="E1"><f>SUM(B2:B${end})</f><v>${sum}</v></c></row>${body}</sheetData>`,
      ),
    ]),
  );
};

/** A side’s `count` added records, named from `prefix`, their amounts (1..99) from `seed`. */
const records = (prefix: string, count: number, seed: number): Entry[] =>
  Array.from({ length: count }, (_, i): Entry => [
    `${prefix}${i + 1}`,
    1 + ((seed * 37 + i * 23) % 99),
  ]);

const sum = (list: Entry[]) => list.reduce((s, [, amount]) => s + amount, 0);

/** A defined name and a table over the records through row `end`. */
const named = (workbook: Workbook, end: number): Workbook => ({
  ...workbook,
  names: [{ name: 'Amounts', formula: `S!$B$2:$B$${end}` }],
  tables: [
    {
      name: 'Records',
      sheet: 'S',
      r1: 1,
      c1: 1,
      r2: end,
      c2: 2,
      columns: ['Name', 'Amt'],
      headerRows: 1,
    } satisfies TableRange,
  ],
});

/** A print area, a validation and a conditional format over the records through row `end`. */
const items = (workbook: Workbook, end: number): Workbook => ({
  ...workbook,
  names: [{ name: '_xlnm.Print_Area', scope: 'S', formula: `S!$A$1:$B$${end}` }],
  sheets: workbook.sheets.map((sheet) => ({
    ...sheet,
    validations: [
      {
        ref: `B2:B${end}`,
        text: 'Whole number',
        sig: 'whole',
        xml: '<dataValidation type="whole"/>',
      },
    ],
    conditionalFormats: [
      { ref: `B2:B${end}`, text: 'Cell value > 5', sig: 'gt5', xml: '<cfRule type="cellIs"/>' },
    ],
  })),
});

describe('the review’s cases (p/t14, p/t15)', () => {
  it('Main adds d, the draft e, both extend the total: one total over both, no conflict, named', () => {
    const { result, residue, notices } = merged([['d', 10]], true, [['e', 20]], true);
    expect(result.conflicts).toEqual([]);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B6)', value: 36 });
    expect(residue).toEqual([]);
    expect(notices.join(' ')).toMatch(
      /through the last record both sides added: S!E1 \(=SUM\(B2:B6\)\)/,
    );
  });

  it('only Main extends the total: it takes in the draft’s record too', () => {
    const { result, residue } = merged([['d', 10]], true, [['e', 20]], false);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B6)', value: 36 });
    expect(residue).toEqual([]);
  });

  it('only the draft extends the total: the same', () => {
    const { result, residue } = merged([['d', 10]], false, [['e', 20]], true);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B6)', value: 36 });
    expect(residue).toEqual([]);
  });

  it('neither extends it: left as written, and named', () => {
    const { result, residue, notices } = merged([['d', 10]], false, [['e', 20]], false);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B4)', value: 6 });
    expect(residue).toEqual([]);
    expect(notices.join(' ')).toMatch(/left as written: S!E1 \(=SUM\(B2:B4\)\)/);
  });

  it('a defined name and a table a side stretched over its record reach the last record', () => {
    const { base, main, draft } = sides([['d', 10]], true, [['e', 20]], false);
    const result = mergeWorkbooks(named(base, 4), named(main, 5), named(draft, 4));
    expect(result.conflicts).toEqual([]);
    expect(result.model.names?.[0].formula).toBe('S!$B$2:$B$6');
    expect(result.model.tables?.[0]).toMatchObject({ r1: 1, r2: 6 });
    expect((result.notices ?? []).join(' ')).toMatch(/A defined name, a table/);
  });

  it('validation, conditional-format and print-area ranges reach the last record too', () => {
    const { base, main, draft } = sides([['d', 10]], false, [['e', 20]], true);
    const result = mergeWorkbooks(items(base, 4), items(main, 4), items(draft, 5));
    expect(result.conflicts).toEqual([]);
    const sheet = result.model.sheets[0];
    expect(sheet.validations?.[0].ref).toBe('B2:B6');
    expect(sheet.conditionalFormats?.[0].ref).toBe('B2:B6');
    expect(result.model.names?.[0].formula).toBe('S!$A$1:$B$6');
  });

  it('a range ending on one of a side’s added records, not its last, is left where it ends', () => {
    // Main adds d and f and totals through d only; the draft adds e
    const { base, draft } = sides([], false, [['e', 20]], false);
    const main = book([...BASE, ['d', 10], ['f', 30]], 5);
    const result = mergeWorkbooks(base, main, draft);
    expect(result.conflicts).toEqual([]);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B5)', value: 16 });
    const check = selfCheckXlsx(base, main, draft, result.model, result.conflicts);
    expect(check.residue).toEqual([]);
  });

  it('a note a side typed beside its records does not stop the total, nor join it', () => {
    // Main adds d in row 5 and a note in G6, and totals through d; the draft adds e
    const { base, draft } = sides([], false, [['e', 20]], false);
    const main = book([...BASE, ['d', 10]], 5);
    main.sheets[0].cells[cellKey(6, 7)] = { r: 6, c: 7, value: 'checked' };
    main.sheets[0].rowCount = 6;
    main.sheets[0].colCount = 7;
    const result = mergeWorkbooks(base, main, draft);
    expect(result.conflicts).toEqual([]);
    expect(total(result.model)).toMatchObject({ formula: 'SUM(B2:B7)', value: 36 });
    expect(selfCheckXlsx(base, main, draft, result.model, result.conflicts).residue).toEqual([]);
  });

  it('written: the merged file holds the total over both records, and checks clean', async () => {
    const files = [file(BASE, 4), file([...BASE, ['d', 10]], 5), file([...BASE, ['e', 20]], 5)];
    const [base, main, draft] = await Promise.all(files.map((one) => xlsxEngine.parse(one)));
    const result = xlsxEngine.merge(base, main, draft, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
    const again = await xlsxEngine.parse(written.buffer);
    expect(again.sheets[0].cells['1:5']).toMatchObject({ formula: 'SUM(B2:B6)', value: 36 });
    expect(result.selfCheck(again).ok).toBe(true);
  });
});

/** `main` with D5 = `formula` in a row Main added; the draft as given. */
const withRow5 = (workbook: Workbook, formula: string): Workbook => ({
  ...workbook,
  sheets: workbook.sheets.map((sheet) => ({
    ...sheet,
    rowCount: 5,
    cells: { ...sheet.cells, [cellKey(5, 4)]: { r: 5, c: 4, value: 0, formula } },
  })),
});

describe('a formula a side wrote in its own added line (the twelfth review, minor 10)', () => {
  it('reading the records above it is not "ending before" any: not named', () => {
    const { base, draft, main } = sides([], false, [], false);
    const result = mergeWorkbooks(base, withRow5(main, 'INDEX(B2:E4,1,3)'), draft);
    expect(result.conflicts).toEqual([]);
    expect((result.notices ?? []).join(' ')).not.toMatch(/just before the records/);
  });

  it('with a record the draft added beside it, still named', () => {
    const { base, draft, main } = sides([], false, [['e', 20]], false);
    const result = mergeWorkbooks(base, withRow5(main, 'SUM(B2:E4)'), draft);
    expect(result.conflicts).toEqual([]);
    expect((result.notices ?? []).join(' ')).toMatch(/just before the records/);
  });
});

describe('generated: any appends, either side extending the total or not', () => {
  // every count of records each side adds (none to three), each side extending the total or not: 64
  // cases, each once (it drew 120 at random from these, repeating many and missing some)
  it('reads through the last record when a side extended it, as written otherwise', () => {
    let seed = 0;
    for (const mainExtends of [false, true])
      for (const draftExtends of [false, true])
        for (let m = 0; m <= 3; m++)
          for (let d = 0; d <= 3; d++) {
            const mine = records('m', m, seed++);
            const theirs = records('d', d, seed++);
            const what = JSON.stringify({ mine, mainExtends, theirs, draftExtends });
            const { result, residue, notices } = merged(mine, mainExtends, theirs, draftExtends);
            expect(result.conflicts, what).toEqual([]);
            expect(residue, what).toEqual([]);
            const extended =
              (mainExtends && mine.length > 0) || (draftExtends && theirs.length > 0);
            const all = [...BASE, ...mine, ...theirs];
            const cell = total(result.model);
            if (extended) {
              expect(cell, what).toMatchObject({
                formula: `SUM(B2:B${all.length + 1})`,
                value: sum(all),
              });
              // named when it now reads a record the other side added
              if (mine.length && theirs.length)
                expect(notices.join(' '), what).toContain(`S!E1 (=SUM(B2:B${all.length + 1}))`);
            } else {
              expect(cell, what).toMatchObject({ formula: 'SUM(B2:B4)', value: sum(BASE) });
              if (mine.length || theirs.length)
                expect(notices.join(' '), what).toContain('left as written: S!E1 (=SUM(B2:B4))');
            }
          }
  });
});
