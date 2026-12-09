/**
 * Writing models back to real .xlsx files.
 *
 * The output is always built on top of a real source workbook (Main's file for
 * merges). The patch writer (patch.ts) edits that package in place and keeps
 * everything it does not touch; when it cannot, the ExcelJS rebuild
 * (rebuild.ts) writes the file and the outcome says what may have been lost.
 * Edits made in the browser (typed values, inserted and deleted rows) go
 * through the same writers.
 */
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { must } from '../common/must';
import type { WriteOutcome } from '../types';
import { parseA1 } from './a1';
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import { loadExcel, modelFromWorkbook } from './parse';
import { patchXlsx } from './patch';
import {
  axisMapFromOrigins,
  sequentialOrigins,
  type MergePlan,
  type Origin,
  type PlanSheet,
} from './plan';
import { toExcelCellValue, writeMergedXlsx, type WriteSources } from './rebuild';
import { recalcModel } from './recalc';
import { cellKey, type CellModel, type WorkbookModel } from './types';
import { parseUserInput } from './values';

const REBUILD_WARNING =
  'Charts, pivot tables, images, macros, comments and some formatting in Main’s file may not survive. Check the merged file in Excel.';

/**
 * Tiered writer: patch Main's original package when possible (lossless for
 * everything not edited), otherwise rebuild with ExcelJS and say so.
 */
export async function writeXlsxTiered(
  model: WorkbookModel,
  plan: MergePlan,
  sources: WriteSources,
  limits: Limits,
  mainModel?: WorkbookModel,
): Promise<WriteOutcome> {
  const patched = await patchXlsx({
    main: sources.main,
    branch: sources.branch,
    mainModel: mainModel ?? modelFromWorkbook(await loadExcel(sources.main, limits)),
    model,
    plan,
    limits,
  });
  if (patched.ok) {
    return {
      buffer: patched.buffer,
      writer: 'patch',
      notices: patched.notices,
      restructured: patched.restructured,
      touched: patched.touched,
    };
  }
  const buffer = await writeMergedXlsx(model, plan, sources, limits);
  return {
    buffer,
    writer: 'rebuild',
    reason: patched.reason,
    notices: [`The file was rebuilt because ${patched.reason}. ${REBUILD_WARNING}`],
  };
}

export type CellEdit =
  | { kind: 'set'; sheet: string; addr: string; input: string }
  | { kind: 'insertRow'; sheet: string; row: number }
  | { kind: 'deleteRow'; sheet: string; row: number };

type RowEdit = Extract<CellEdit, { kind: 'insertRow' | 'deleteRow' }>;

/**
 * Apply in-browser edits to a workbook file and recalculate. Cell edits are
 * applied in place; row insertions/deletions rewrite every formula in the
 * workbook the way Excel does and rebuild the affected sheet.
 */
export async function applyEdits(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<Buffer> {
  return (await applyEditsDetailed(buf, edits, options)).buffer;
}

/** `applyEdits`, also saying which writer wrote the file and why. */
export async function applyEditsDetailed(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<WriteOutcome> {
  const limits = limitsOf(options);
  let current = buf;
  const notices: string[] = [];
  let writer: WriteOutcome['writer'] = 'patch';
  // row edits first, one at a time (each rewrites formulas)
  for (const edit of edits) {
    if (edit.kind === 'set') continue;
    const outcome = await applyRowEdit(current, edit, limits);
    current = outcome.buffer;
    if (outcome.writer === 'rebuild') {
      writer = 'rebuild';
      notices.push(...outcome.notices);
    }
  }
  const workbook = await loadExcel(current, limits);
  const before = modelFromWorkbook(workbook);
  let model = modelFromWorkbook(workbook);
  for (const edit of edits) {
    if (edit.kind !== 'set') continue;
    const sheet = model.sheets.find((candidate) => candidate.name === edit.sheet);
    if (!sheet) throw new Error(`No sheet named ${edit.sheet}`);
    const { r, c } = parseA1(edit.addr);
    const parsed = parseUserInput(edit.input);
    const key = cellKey(r, c);
    const previous = sheet.cells[key];
    if (!parsed.formula && (parsed.value === null || parsed.value === '')) {
      delete sheet.cells[key];
      continue;
    }
    sheet.cells[key] = {
      r,
      c,
      formula: parsed.formula,
      value: parsed.value,
      numFmt: previous?.numFmt,
      styleKey: previous?.styleKey,
    };
    sheet.rowCount = Math.max(sheet.rowCount, r);
    sheet.colCount = Math.max(sheet.colCount, c);
  }
  model = recalcModel(model).model;
  if (!edits.some((edit) => edit.kind === 'set')) return { buffer: current, writer, notices };
  const plan: MergePlan = {
    sheets: model.sheets.map((sheet) => {
      const old = before.sheets.find((candidate) => candidate.name === sheet.name);
      return {
        name: sheet.name,
        kind: 'main',
        mainName: sheet.name,
        rows: sequentialOrigins(Math.max(sheet.rowCount, old?.rowCount ?? 0), 'main'),
        cols: sequentialOrigins(Math.max(sheet.colCount, old?.colCount ?? 0), 'main'),
        styleFrom: {},
      };
    }),
  };
  const out = await writeXlsxTiered(model, plan, { main: current }, limits, before);
  return {
    ...out,
    writer: writer === 'rebuild' ? 'rebuild' : out.writer,
    notices: [...notices, ...out.notices],
  };
}

/** Insert or delete one row, rewriting every formula in the workbook the way Excel does. */
async function applyRowEdit(buf: Buffer, edit: RowEdit, limits: Limits): Promise<WriteOutcome> {
  const model = modelFromWorkbook(await loadExcel(buf, limits));
  const target = model.sheets.find((sheet) => sheet.name === edit.sheet);
  if (!target) throw new Error(`No sheet named ${edit.sheet}`);
  const length = Math.max(target.rowCount, edit.row);
  const rows: Origin[] = [];
  for (let r = 1; r <= length; r++) {
    if (edit.kind === 'insertRow' && r === edit.row) rows.push({});
    if (edit.kind === 'deleteRow' && r === edit.row) continue;
    rows.push({ main: r });
  }
  const rowAxis = axisMapFromOrigins(rows, 'main', length);
  const lookup = (name: string): SheetTransform | undefined => {
    const sheet = model.sheets.find(
      (candidate) => candidate.name.toLowerCase() === name.toLowerCase(),
    );
    if (!sheet) return undefined;
    return {
      newName: sheet.name,
      rows: sheet === target ? rowAxis : AxisMap.identity(),
      cols: AxisMap.identity(),
    };
  };
  const plan: MergePlan = { sheets: [] };
  const out: WorkbookModel = { sheets: [] };
  for (const sheet of model.sheets) {
    const cells: Record<string, CellModel> = {};
    for (const cell of Object.values(sheet.cells)) {
      const newRow = sheet === target ? rowAxis.get(cell.r) : cell.r;
      if (!newRow) continue;
      const moved: CellModel = { ...cell, r: newRow };
      if (cell.formula) moved.formula = transformFormula(cell.formula, sheet.name, lookup);
      cells[cellKey(newRow, cell.c)] = moved;
    }
    const sheetRows = sheet === target ? rows : sequentialOrigins(sheet.rowCount, 'main');
    const planSheet: PlanSheet = {
      name: sheet.name,
      kind: 'main',
      mainName: sheet.name,
      rows: sheetRows,
      cols: sequentialOrigins(sheet.colCount, 'main'),
      styleFrom: {},
    };
    if (sheet === target && edit.kind === 'insertRow') {
      // the new row takes the style of the row above it (like Excel)
      const above = edit.row > 1 ? edit.row - 1 : edit.row;
      for (let c = 1; c <= sheet.colCount; c++)
        planSheet.styleFrom[cellKey(edit.row, c)] = { side: 'main', r: above, c };
    }
    plan.sheets.push(planSheet);
    out.sheets.push({ ...sheet, rowCount: sheetRows.length, cells });
  }
  return writeXlsxTiered(recalcModel(out).model, plan, { main: buf }, limits, model);
}

/** Recalculate all formulas in a file and store the cached values (used by the seed script). */
export async function recalcXlsx(buf: Buffer, options?: ReadOptions): Promise<Buffer> {
  const workbook = await loadExcel(buf, limitsOf(options));
  const model = recalcModel(modelFromWorkbook(workbook)).model;
  for (const sheet of model.sheets) {
    const worksheet = must(
      workbook.getWorksheet(sheet.name),
      `the file has the sheet “${sheet.name}”`,
    );
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      worksheet.getCell(cell.r, cell.c).value = toExcelCellValue(cell);
    }
  }
  workbook.calcProperties = { ...workbook.calcProperties, fullCalcOnLoad: true };
  return Buffer.from(await workbook.xlsx.writeBuffer());
}
