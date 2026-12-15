/**
 * Guard I of the sixth review: the values a written file holds. Generated
 * workbooks (two sheets referring to each other, defined names, a 3-D
 * reference, INDIRECT, OFFSET and volatile functions), stored with the values Excel would have
 * saved, have a row or a column inserted or deleted, as a row edit or as a
 * merged draft. The file written is read back, and each formula in it holds
 * what a full recalculation of that file gives it, or is marked as not
 * recalculated (WriteOutcome.notRecalculated, or a formula the engine cannot
 * compute). No cell of any written file holds an error Excel does not have,
 * the real workbooks' writes included.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { EXCEL_ERRORS } from '../../src/engine/common/excel-errors';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { markNotRecalculated, recalcModel as recalcWorkbook } from '../../src/engine/xlsx/recalc';
import { cellKey, type CellValue, type WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { applyEdit } from './builders/edits';
import { workbookParts, worksheet } from './builders/packages';
import { writtenOrRefused } from './builders/valid';
import { buildZip } from './builders/zip';
import { complete } from '../../src/engine/xlsx/types';
import { isKind } from '../../src/engine/common/file-kinds';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

const ROWS = 6;

/** Formulas S1's column B may hold at row `r`. */
const TEMPLATES = [
  (r: number) => `A${r}*2`,
  () => 'SUM(A:A)',
  () => 'ROW()',
  () => 'INDEX(A1:A6,3)',
  () => 'COLUMN()',
  () => 'S2!A1+1',
  () => 'SUM(S2!A:A)',
  () => 'Rate*10',
  () => 'SUM(Data)',
  () => 'MATCH(3,A1:A6,0)',
  (r: number) => (r > 1 ? `B${r - 1}+1` : 'A1'),
  () => 'OFFSET(A1,1,0)',
  () => 'INDIRECT("A2")*2',
  () => 'SUM(S1:S2!A1)',
  () => 'IFERROR(1/A1,"none")',
  // volatile functions, under the rule that a moved formula keeps its value and under calibration:
  // each gives a value of its moment, these one that does not change
  (r: number) => `RAND()*0+A${r}`,
  (r: number) => `IF(NOW()>0,A${r},0)`,
  (r: number) => `TODAY()-TODAY()+S2!A1+A${r}`,
];

const escapeXml = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** A cell as Excel stores it: its formula, and its value typed. */
function cellXml(at: string, formula: string | undefined, value: CellValue | undefined): string {
  const f = formula === undefined ? '' : `<f>${escapeXml(formula)}</f>`;
  if (value === undefined || value === null) return `<c r="${at}">${f}</c>`;
  if (typeof value === 'number') return `<c r="${at}">${f}<v>${value}</v></c>`;
  if (typeof value === 'boolean') return `<c r="${at}" t="b">${f}<v>${value ? 1 : 0}</v></c>`;
  if (typeof value === 'object' && 'error' in value)
    return `<c r="${at}" t="e">${f}<v>${value.error}</v></c>`;
  const text = escapeXml(String(value));
  return formula === undefined
    ? `<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`
    : `<c r="${at}" t="str">${f}<v>${text}</v></c>`;
}

const column = (c: number): string => String.fromCodePoint(64 + c);

/** The model's sheets as worksheet parts. */
function sheetXml(model: WorkbookModel, index: number): string {
  const sheet = model.sheets[index];
  const rows = new Map<number, string[]>();
  for (const cell of Object.values(sheet.cells).toSorted((a, b) => a.r - b.r || a.c - b.c))
    rows.set(cell.r, [
      ...(rows.get(cell.r) ?? []),
      cellXml(`${column(cell.c)}${cell.r}`, cell.formula, cell.value),
    ]);
  return worksheet(
    `<sheetData>${[...rows].map(([r, cells]) => `<row r="${r}">${cells.join('')}</row>`).join('')}</sheetData>`,
  );
}

const NAMES =
  '<definedNames><definedName name="Data">S1!$A$1:$A$3</definedName><definedName name="Rate">S1!$A$1</definedName></definedNames>';

/** The generated book's model, with the values a full recalculation gives: as Excel saves it. */
function bookModel(numbers: number[], formulas: number[]): WorkbookModel {
  const s1: WorkbookModel['sheets'][number] = {
    name: 'S1',
    rowCount: ROWS,
    colCount: 3,
    cells: {},
  };
  for (let r = 1; r <= ROWS; r++) {
    s1.cells[cellKey(r, 1)] = { r, c: 1, value: numbers[r - 1] };
    s1.cells[cellKey(r, 2)] = { r, c: 2, formula: TEMPLATES[formulas[r - 1]](r), value: 0 };
    s1.cells[cellKey(r, 3)] = { r, c: 3, formula: `B${r}*3`, value: 0 };
  }
  const s2: WorkbookModel['sheets'][number] = {
    name: 'S2',
    rowCount: 3,
    colCount: 2,
    cells: {
      '1:1': { r: 1, c: 1, value: 4 },
      '2:1': { r: 2, c: 1, value: 5 },
      '1:2': { r: 1, c: 2, formula: 'SUM(S1!A:A)', value: 0 },
      '2:2': { r: 2, c: 2, formula: 'S1!B1+1', value: 0 },
      '3:2': { r: 3, c: 2, formula: 'Rate+COUNT(S1!B:B)', value: 0 },
    },
  };
  const model: WorkbookModel = {
    sheets: [s1, s2],
    names: [
      { name: 'Data', formula: 'S1!$A$1:$A$3' },
      { name: 'Rate', formula: 'S1!$A$1' },
    ],
  };
  return recalcModel(model).model;
}

const bookFile = (model: WorkbookModel): Buffer =>
  buildZip(workbookParts([sheetXml(model, 0), sheetXml(model, 1)], NAMES));

const book = fc
  .record({
    numbers: fc.array(fc.integer({ min: -5, max: 9 }), { minLength: ROWS, maxLength: ROWS }),
    formulas: fc.array(fc.nat(TEMPLATES.length - 1), { minLength: ROWS, maxLength: ROWS }),
  })
  .map(({ numbers, formulas }) => bookModel(numbers, formulas));

const same = (a: CellValue | undefined, b: CellValue | undefined): boolean =>
  JSON.stringify(a ?? null) === JSON.stringify(b ?? null) ||
  (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-9);

/** Errors no Excel has, in any cell of a written file. */
function foreignErrors(model: WorkbookModel): string[] {
  const out: string[] = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells)) {
      const value = cell.value;
      if (value && typeof value === 'object' && 'error' in value && !EXCEL_ERRORS.has(value.error))
        out.push(`${sheet.name}!${column(cell.c)}${cell.r}: ${value.error}`);
    }
  return out;
}

/** Formulas of the written file that hold neither a full recalculation's value nor a mark. */
async function wrongValues(written: Buffer, notRecalculated: string[] = []): Promise<string[]> {
  const read = markNotRecalculated(await parseXlsx(written), notRecalculated);
  const full = recalcModel(structuredClone(read)).model;
  const out = foreignErrors(read);
  full.sheets.forEach((sheet, i) => {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const stored = read.sheets[i].cells[key];
      if (!cell.formula || cell.stale || stored?.stale) continue;
      if (!same(stored?.value, cell.value))
        out.push(
          `${sheet.name}!${column(cell.c)}${cell.r} =${cell.formula}: holds ${JSON.stringify(stored?.value)}, recalculated ${JSON.stringify(cell.value)}`,
        );
    }
  });
  return out;
}

describe('the values of a written file', () => {
  it('sees a formula holding a value no recalculation gives it, unless it is marked', async () => {
    const model = bookModel([1, 2, 3, 4, 5, 6], [0, 5, 7, 12, 13, 11]);
    const wrong = structuredClone(model);
    wrong.sheets[0].cells[cellKey(1, 2)].value = 99;
    expect(await wrongValues(bookFile(model))).toEqual([]);
    expect(await wrongValues(bookFile(wrong))).toEqual(['S1!B1 =A1*2: holds 99, recalculated 2']);
    expect(await wrongValues(bookFile(wrong), ['S1!B1'])).toEqual([]);
  });

  it('after a row inserted or deleted by a row edit', async () => {
    await fc.assert(
      fc.asyncProperty(
        book,
        fc.constantFrom('insertRow' as const, 'deleteRow' as const),
        fc.constantFrom('S1', 'S2'),
        fc.integer({ min: 1, max: ROWS }),
        async (model, kind, sheet, row) => {
          const edit: CellEdit = { kind, sheet, row };
          const out = await applyEditsDetailed(bookFile(model), [edit]);
          expect(await wrongValues(out.buffer, out.notRecalculated)).toEqual([]);
        },
      ),
      { numRuns: 40 },
    );
  }, 120_000);

  it('after a row or column inserted or deleted in a merged draft', async () => {
    await fc.assert(
      fc.asyncProperty(
        book,
        fc.constantFrom('insert' as const, 'delete' as const),
        fc.constantFrom('row' as const, 'col' as const),
        fc.nat(1),
        fc.integer({ min: 1, max: 3 }),
        async (model, kind, axis, sheet, at) => {
          const base = bookFile(model);
          const branch = recalcModel(applyEdit(model, { kind, axis, sheet, at })).model;
          const draft = bookFile(branch);
          const [b, d] = [await parseXlsx(base), await parseXlsx(draft)];
          const merged = xlsxEngine.merge(b, b, d, {});
          const out = await merged.write({ base, main: base, branch: draft });
          expect(await wrongValues(out.buffer, out.notRecalculated)).toEqual([]);
        },
      ),
      { numRuns: 40 },
    );
  }, 120_000);

  const dir = join(__dirname, '../fixtures/real/xlsx');
  it.each(readdirSync(dir).filter((name) => isKind(name, 'xlsx')))(
    'holds only errors Excel has, after a row edit on %s',
    async (name) => {
      const bytes = readFileSync(join(dir, name));
      const model = await parseXlsx(bytes);
      for (const sheet of model.sheets.slice(0, 2)) {
        const row = Math.max(1, Math.ceil(sheet.rowCount / 2));
        for (const kind of ['insertRow', 'deleteRow'] as const) {
          const out = await writtenOrRefused(
            applyEditsDetailed(bytes, [{ kind, sheet: sheet.name, row }]),
          );
          if (out)
            expect(
              foreignErrors(await parseXlsx(out.buffer)),
              `${sheet.name} ${kind} ${row}`,
            ).toEqual([]);
        }
      }
    },
    120_000,
  );
});
