/**
 * What a formula names is carried through a rename by the other side (the
 * ninth review, item 9: Main renamed Table1 to Sales while the draft added
 * F1 = Table1[[#Totals],[Amt]]*2, and the merge was not written). Excel
 * renames every reference in its workbook when a sheet, a table or a table's
 * column is renamed; the merge does the same for the other side's formulas.
 * A defined name one side deleted, used by a formula the other side added or
 * edited, is a conflict naming the formula and the name.
 *
 * Generated: one side renames any of the sheet, the table and its column
 * (and may add a column to the table);
 * the other side adds a formula, or edits one, using the old names; in both
 * directions. The merged formula names what the merged workbook has, there is
 * no conflict, and the self-check finds the merge right.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { sameFormula } from '../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { selfCheckXlsx } from '../../src/engine/xlsx/selfcheck';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { renameStructured } from '../../src/engine/xlsx/renames';
import { cellKey, type CellModel, type Workbook } from '../../src/engine/xlsx/types';
import { tableBook } from './builders/table-book';

type Kind = 'sheet' | 'table' | 'column';
type Side = 'main' | 'branch';

interface Names {
  sheet: string;
  table: string;
  column: string;
}

const OLD: Names = { sheet: 'Data', table: 'Sales', column: 'Amt' };
const NEW: Names = { sheet: 'Facts', table: 'Revenue', column: 'Amount' };

/** The formulas of the summary sheet, written with a side's names. */
const summary = (n: Names): Record<string, string> => ({
  B1: `SUM(${n.table}[${n.column}])`,
  B2: `${n.sheet}!B2*2`,
  B3: `Rate*3`,
});

/** What the other side writes, with the starting point's names: one formula using each kind. */
const USES: Record<Kind, string> = {
  sheet: 'Data!B3+1',
  table: 'COUNT(Sales[Name])*2',
  column: 'MAX(Sales[Amt])',
};

const at = (a1: string) => {
  const match = /^([A-Z])(\d+)$/.exec(a1);
  if (!match) throw new Error(a1);
  return { r: Number(match[2]), c: match[1].charCodeAt(0) - 64 };
};

/**
 * The value Excel stores for one of these formulas (the data: Amt 1, 2, 3,
 * Rate = B2 = 1): each term of the sum, by its shape, whatever the names.
 */
function excelValue(formula: string): number {
  const TERMS: Array<[RegExp, number]> = [
    [/^SUM\(\w+\[\w+\]\)$/, 6],
    [/^MAX\(\w+\[\w+\]\)$/, 3],
    [/^COUNT\(\w+\[Name\]\)\*2$/, 0],
    [/^\w+!B2\*2$/, 2],
    [/^\w+!B3$/, 2],
    [/^Rate\*3$/, 3],
    [/^Rate\*2$/, 2],
    [/^\d+$/, Number.NaN],
  ];
  return formula.split('+').reduce((sum, term) => {
    const known = TERMS.find(([shape]) => shape.test(term));
    if (!known) throw new Error(`no value for ${term}`);
    return sum + (Number.isNaN(known[1]) ? Number(term) : known[1]);
  }, 0);
}

/** Puts a value, or a formula with its value, at an A1 address. */
function put(
  cells: Record<string, CellModel>,
  a1: string,
  value: CellModel['value'],
  formula?: string,
): void {
  const { r, c } = at(a1);
  cells[cellKey(r, c)] = formula ? { r, c, value, formula } : { r, c, value };
}

/**
 * The workbook with a side's names; `extra` formulas on the summary sheet;
 * `names` the defined names kept; `widened`: a column Tax added to the
 * table. The table and its columns have ids, as Excel writes them.
 */
function book(
  n: Names,
  extra: Record<string, string> = {},
  names = ['Rate'],
  widened = false,
): Workbook {
  const data: Record<string, CellModel> = {};
  put(data, 'A1', 'Name');
  put(data, 'B1', n.column);
  if (widened) put(data, 'C1', 'Tax');
  ['a', 'b', 'c'].forEach((name, i) => {
    put(data, `A${i + 2}`, name);
    put(data, `B${i + 2}`, i + 1);
    if (widened) put(data, `C${i + 2}`, 0);
  });
  const sum: Record<string, CellModel> = {};
  // each row labelled in A, its formula in B, as a summary sheet is laid out
  for (const [a1, formula] of Object.entries({ ...summary(n), ...extra })) {
    put(sum, `A${a1.slice(1)}`, `line ${a1.slice(1)}`);
    put(sum, a1, excelValue(formula), formula);
  }
  return {
    sheets: [
      { name: n.sheet, rowCount: 4, colCount: widened ? 3 : 2, cells: data },
      { name: 'Sum', rowCount: 9, colCount: 3, cells: sum },
    ],
    names: names.map((name) => ({ name, formula: `${n.sheet}!$B$2` })),
    tables: [
      {
        name: n.table,
        sheet: n.sheet,
        r1: 1,
        c1: 1,
        r2: 4,
        c2: widened ? 3 : 2,
        id: '1',
        columns: widened ? ['Name', n.column, 'Tax'] : ['Name', n.column],
        columnIds: widened ? ['1', '2', '3'] : ['1', '2'],
        headerRows: 1,
      },
    ],
    date1904: false,
    precisionAsDisplayed: false,
  };
}

/** A formula as Excel rewrites it in the workbook where these kinds were renamed. */
function renamed(formula: string, kinds: Kind[]): string {
  let out = formula;
  if (kinds.includes('sheet')) out = out.replaceAll(`${OLD.sheet}!`, `${NEW.sheet}!`);
  if (kinds.includes('table') || kinds.includes('column'))
    out = renameStructured(
      out,
      new Map([
        [
          OLD.table.toLowerCase(),
          {
            name: kinds.includes('table') ? NEW.table : OLD.table,
            columns: new Map(
              kinds.includes('column') ? [[OLD.column.toLowerCase(), NEW.column]] : [],
            ),
          },
        ],
      ]),
    );
  return out;
}

/** Every non-empty set of the kinds, in order. */
const SUBSETS: Kind[][] = [1, 2, 3, 4, 5, 6, 7].map((bits) =>
  (['sheet', 'table', 'column'] as const).filter((_, i) => bits & (1 << i)),
);

const namesAfter = (kinds: Kind[]): Names => ({
  sheet: kinds.includes('sheet') ? NEW.sheet : OLD.sheet,
  table: kinds.includes('table') ? NEW.table : OLD.table,
  column: kinds.includes('column') ? NEW.column : OLD.column,
});

/** The table book with its table named `name`, E1 = SUM over its Amt, and `extra` cells in row 1. */
async function withCells(name: string, extra = ''): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    tableBook({
      rows: [
        ['a', 1],
        ['b', 2],
        ['c', 3],
      ],
    }),
  );
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
  const table = (await zip.file('xl/tables/table1.xml')?.async('string')) ?? '';
  zip.file(
    'xl/worksheets/sheet1.xml',
    sheet
      .replace('</row>', `<c r="E1"><f>SUM(Table1[Amt])</f><v>6</v></c>${extra}</row>`)
      .replace(/Table1\[/g, `${name}[`),
  );
  zip.file('xl/tables/table1.xml', table.replace(/Table1/g, name));
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('renames carried through the other side’s formulas', () => {
  // all 392 cases, each once (it drew 150 at random, repeating some and missing others, and each
  // merge recalculated the workbook, though only formulas, conflicts and the self-check's residue,
  // which compares formulas as written, are looked at)
  it('generated: every kind, both directions, a formula added or edited', () => {
    let checked = 0;
    for (const kinds of SUBSETS)
      for (const renamer of ['main', 'branch'] as Side[])
        for (const used of SUBSETS)
          for (const how of ['add', 'edit'] as const)
            for (const widened of [false, true]) {
              const what = JSON.stringify({ kinds, renamer, used, how, widened });
              const base = book(OLD);
              // the renaming side may add a column to the table too: its columns then pair by id
              const renaming = book(namesAfter(kinds), {}, ['Rate'], widened);
              // the other side's formula, with the starting point's names: a new row, or B1 edited
              const formula = used.map((kind) => USES[kind]).join('+');
              const target = how === 'add' ? 'B5' : 'B1';
              const writing = book(OLD, { [target]: formula });
              const [main, branch] = renamer === 'main' ? [renaming, writing] : [writing, renaming];
              // what recalculation gives is not looked at, so it is not run
              const result = mergeWorkbooks(base, main, branch, {}, { recalc: false });
              expect(result.conflicts, what).toEqual([]);
              const sum = result.model.sheets.find((sheet) => sheet.name === 'Sum');
              const { r, c } = at(target);
              const merged = sum?.cells[cellKey(r, c)]?.formula ?? '';
              const want = renamed(formula, kinds);
              expect(sameFormula(merged, want), `${merged} is not ${want}`).toBe(true);
              // the renaming side's own formulas stay as it wrote them
              const others = Object.entries(summary(namesAfter(kinds))).filter(
                ([a1]) => a1 !== target,
              );
              for (const [a1, own] of others) {
                const cell = sum?.cells[cellKey(at(a1).r, at(a1).c)];
                expect(sameFormula(cell?.formula ?? '', own), `${a1}: ${cell?.formula}`).toBe(true);
              }
              const check = selfCheckXlsx(base, main, branch, result.model, result.conflicts);
              expect(check.residue, what).toEqual([]);
              checked++;
            }
    expect(checked).toBe(7 * 2 * 7 * 2 * 2);
  });

  it('a defined name one side deleted, used by a formula the other added or edited: a conflict naming both', () => {
    for (const deleter of ['main', 'branch'] as const)
      for (const target of ['B6', 'B2']) {
        const base = book(OLD);
        const deleting = book(OLD, {}, []);
        const using = book(OLD, { [target]: 'Rate*2+1' });
        const [main, branch] = deleter === 'main' ? [deleting, using] : [using, deleting];
        const result = mergeWorkbooks(base, main, branch);
        const user = deleter === 'main' ? 'branch' : 'main';
        const conflict = result.conflicts.find((one) => one.id.startsWith(`name|${user}|`));
        expect(conflict, `${deleter} deleted, ${target}`).toBeDefined();
        expect(conflict?.description).toContain('“Rate”');
        expect(conflict?.location).toBe(target);
        expect(conflict?.[user]?.formula).toContain('Rate*2+1');
        // decided: cleared, or kept as merged
        const id = conflict?.id ?? '';
        const cleared = mergeWorkbooks(base, main, branch, { [id]: 'clear' });
        const { r, c } = at(target);
        expect(cleared.model.sheets[1].cells[cellKey(r, c)]).toBeUndefined();
        const kept = mergeWorkbooks(base, main, branch, { [id]: 'accept' });
        expect(kept.model.sheets[1].cells[cellKey(r, c)]?.formula).toBe('Rate*2+1');
      }
    // a formula the starting point had there, using the name already, is no new use: no conflict
    const base = book(OLD);
    const result = mergeWorkbooks(base, book(OLD, {}, []), book(OLD, { B3: 'Rate*3+1' }));
    expect(result.conflicts.filter((one) => one.id.startsWith('name|'))).toEqual([]);
  });

  it('the review’s case: Main renames the table, the draft adds a formula naming it; written', async () => {
    const base = await withCells('Table1');
    const main = await withCells('Sales');
    const draft = await withCells(
      'Table1',
      '<c r="F1"><f>Table1[[#Totals],[Amt]]*2</f><v>12</v></c>',
    );
    const [b, m, d] = await Promise.all([base, main, draft].map((buffer) => parseXlsx(buffer)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.unresolved).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    const merged = await parseXlsx(written.buffer);
    expect(merged.sheets[0].cells[cellKey(1, 6)]?.formula).toBe('Sales[[#Totals],[Amt]]*2');
    expect(written.notices?.join(' ') ?? '').not.toContain('names no table');
    expect(result.selfCheck(merged).ok).toBe(true);
  });
});
