/**
 * The rule recalculating only what a change feeds must keep (changed.ts):
 * after any edit or merge, every formula the engine can compute has the value
 * a full recalculation gives it, and one it cannot compute keeps Excel's value
 * marked as not recalculated. Held here as an oracle: the narrowed
 * recalculation against a full one, over generated edits (a value typed, a
 * row or column inserted or deleted, a sheet added or deleted, a defined name
 * pointed elsewhere) on built workbooks and on every real one (third review,
 * items 3 to 5 and 9).
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { changedFromMain } from '../../src/engine/xlsx/changed';
import { applyEdit, type Edit } from './builders/edits';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { recalcModel as recalcWorkbook } from '../../src/engine/xlsx/recalc';
import { cellKey, type SheetModel, type WorkbookModel } from '../../src/engine/xlsx/types';
import { complete } from '../../src/engine/xlsx/types';
import { isKind } from '../../src/engine/common/file-kinds';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

/** Excel's values as the engine computes them, with no cell marked: a version as Excel would have saved it. */
function settled(model: WorkbookModel): WorkbookModel | undefined {
  const full = recalcModel(model);
  if (full.notice) return undefined;
  for (const sheet of full.model.sheets)
    for (const cell of Object.values(sheet.cells)) delete cell.stale;
  return full.model;
}

/**
 * Where the narrowed recalculation of \`branch\` merged into an unchanged Main
 * disagrees with a full one: cells the engine can compute whose values differ.
 */
export function disagreements(main: WorkbookModel, branch: WorkbookModel): string[] {
  const merged = mergeWorkbooks(main, main, branch, {}, { recalc: false });
  const changed = changedFromMain(merged.model, merged.plan, main);
  const narrowed = recalcModel(merged.model, { changed }).model;
  const full = recalcModel(merged.model).model;
  const out: string[] = [];
  full.sheets.forEach((sheet, i) => {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      // one the engine cannot compute: Excel's value, marked when a change may feed it
      if (!cell.formula || cell.stale) continue;
      const got = narrowed.sheets[i].cells[key];
      if (JSON.stringify(got?.value) !== JSON.stringify(cell.value))
        out.push(
          `${sheet.name}!${key} =${cell.formula}: narrowed ${JSON.stringify(got?.value)}, full ${JSON.stringify(cell.value)}`,
        );
    }
  });
  return out;
}

/** Formulas a built sheet S may hold in column B, row \`r\`: what a row, column or sheet change moves without changing text. */
const TEMPLATES = [
  (r: number) => `A${r}*2`,
  () => 'SUM(A:A)',
  () => 'ROW()',
  () => 'ROWS(A1:A6)',
  () => 'INDEX(A1:A6,3)',
  () => 'COUNTBLANK(A1:A8)',
  () => 'AVERAGE(A1:A6)',
  () => 'COLUMN()',
  () => 'COLUMNS(A1:C1)',
  () => 'T!A1+1',
  () => 'SUM(T!A:A)',
  () => 'Rate*10',
  () => 'SUM(Data)',
  () => 'MATCH(3,A1:A6,0)',
  (r: number) => (r > 1 ? `B${r - 1}+1` : 'A1'),
  () => 'OFFSET(A1,1,0)',
  () => 'INDIRECT("A2")*2',
  () => 'SUM(S:T!A1)',
  () => 'IFERROR(Rate*2,0)',
];

/**
 * A row for every template, so each built workbook holds all of them, in an
 * order drawn per case: a recalculation costs about the same for 19 rows as
 * for 6 (building the engine is most of it, 15 to 30 ms), so each case checks
 * every template against its edits where it checked six drawn at random
 * (round 18: 150 cases of six took 18 s alone and failed the 30 s timeout under load).
 */
const ROWS = TEMPLATES.length;

const builtWorkbook = fc
  .record({
    numbers: fc.array(fc.integer({ min: -5, max: 9 }), { minLength: ROWS, maxLength: ROWS }),
    formulas: fc.shuffledSubarray(
      TEMPLATES.map((_, i) => i),
      { minLength: ROWS, maxLength: ROWS },
    ),
    blanks: fc.array(fc.boolean(), { minLength: ROWS, maxLength: ROWS }),
  })
  .map(({ numbers, formulas, blanks }) => {
    const s: SheetModel = { name: 'S', rowCount: ROWS, colCount: 3, cells: {} };
    for (let r = 1; r <= ROWS; r++) {
      if (!blanks[r - 1]) s.cells[cellKey(r, 1)] = { r, c: 1, value: numbers[r - 1] };
      s.cells[cellKey(r, 2)] = { r, c: 2, formula: TEMPLATES[formulas[r - 1]](r), value: 0 };
      s.cells[cellKey(r, 3)] = { r, c: 3, formula: `B${r}*3`, value: 0 };
    }
    const t: SheetModel = {
      name: 'T',
      rowCount: 3,
      colCount: 2,
      cells: {
        '1:1': { r: 1, c: 1, value: 4 },
        '2:1': { r: 2, c: 1, value: 5 },
        '1:2': { r: 1, c: 2, formula: 'SUM(S!A:A)', value: 0 },
        '2:2': { r: 2, c: 2, formula: 'S!B1+1', value: 0 },
        '3:2': { r: 3, c: 2, formula: 'ROW()*COUNT(S!B:B)', value: 0 },
      },
    };
    const model: WorkbookModel = {
      sheets: [s, t],
      names: [
        { name: 'Rate', formula: 'S!$A$1' },
        { name: 'Data', formula: 'S!$A$1:$A$3' },
      ],
    };
    return settled(model) as WorkbookModel;
  });

const edit = (sheets: number, rows: number, cols: number): fc.Arbitrary<Edit> =>
  fc.oneof(
    fc.record({
      kind: fc.constant('value' as const),
      sheet: fc.nat(sheets - 1),
      r: fc.integer({ min: 1, max: rows + 1 }),
      c: fc.integer({ min: 1, max: cols + 1 }),
      value: fc.integer({ min: -9, max: 9 }),
    }),
    fc.record({
      kind: fc.constantFrom('insert' as const, 'delete' as const),
      axis: fc.constantFrom('row' as const, 'col' as const),
      sheet: fc.nat(sheets - 1),
      at: fc.integer({ min: 1, max: Math.max(1, Math.min(rows, cols)) }),
    }),
    fc.constant({ kind: 'addSheet' as const }),
    fc.record({ kind: fc.constant('deleteSheet' as const), sheet: fc.nat(sheets - 1) }),
    fc.record({ kind: fc.constant('name' as const), row: fc.integer({ min: 1, max: rows }) }),
  );

describe('narrowed recalculation against a full one', () => {
  it('on built workbooks, over one or two generated edits', () => {
    fc.assert(
      fc.property(
        builtWorkbook,
        fc.array(edit(2, ROWS, 3), { minLength: 1, maxLength: 2 }),
        (main, edits) => {
          const branch = edits.reduce(applyEdit, main);
          expect(disagreements(main, branch)).toEqual([]);
        },
      ),
      // every template in every case: 50 cases check each against more edits than 150 cases of six did
      { numRuns: 50 },
    );
  });

  const dir = join(__dirname, '../fixtures/real/xlsx');
  it.each(readdirSync(dir).filter((name) => isKind(name, 'xlsx')))(
    'on the real workbook %s, over generated edits',
    async (name) => {
      const read = await parseXlsx(readFileSync(join(dir, name)));
      const main = settled(read);
      if (!main) return; // beyond the formula budget: nothing is recalculated either way
      const sheets = main.sheets.length;
      const rows = Math.max(...main.sheets.map((sheet) => sheet.rowCount), 1);
      const cols = Math.max(...main.sheets.map((sheet) => sheet.colCount), 1);
      fc.assert(
        fc.property(edit(sheets, Math.min(rows, 60), Math.min(cols, 12)), (one) => {
          expect(disagreements(main, applyEdit(main, one))).toEqual([]);
        }),
        { numRuns: 6 },
      );
    },
    120_000,
  );
});
