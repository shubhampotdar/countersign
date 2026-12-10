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
import { MAX_ROW } from './a1';
import { checkCellEdit, noSuchSheet, sheetFull, type CellEdit } from './edits';
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import { loadExcel, modelFromWorkbook, readWorkbook } from './parse';
import { patchXlsx } from './patch';
import {
  axisMapFromOrigins,
  sequentialOrigins,
  type MergePlan,
  type Origin,
  type PlanSheet,
} from './plan';
import { readSources, writeMergedXlsx, type ReadSources, type WriteSources } from './rebuild';
import { recalcModel } from './recalc';
import { changedFromMain } from './changed';
import { cellKey, type CellModel, type Pos, type WorkbookModel } from './types';
import { parseUserInput } from './values';
import { oneAtATime } from '../common/one-at-a-time';

const REBUILD_WARNING =
  'Charts, pivot tables, images, macros, comments and some formatting in Main’s file may not survive. Check the merged file in Excel.';

/**
 * Tiered writer: patch Main's original package when possible (lossless for
 * everything not edited), otherwise rebuild with ExcelJS and say so.
 */
export async function writeXlsxTiered(
  model: WorkbookModel,
  plan: MergePlan,
  sources: WriteSources | ReadSources,
  limits: Limits,
  mainModel?: WorkbookModel,
): Promise<WriteOutcome> {
  // each file is read and checked once, here, and its package handed to both writers
  const read = readSources(sources, limits);
  const patched = await patchXlsx({
    main: read.main,
    branch: read.branch,
    mainModel: mainModel ?? modelFromWorkbook(await loadExcel(read.main, limits, 'model'), limits),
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
  const buffer = await writeMergedXlsx(model, plan, read, limits);
  return {
    buffer,
    writer: 'rebuild',
    reason: patched.reason,
    notices: [`The file was rebuilt because ${patched.reason}. ${REBUILD_WARNING}`],
  };
}

export type { CellEdit } from './edits';

type RowEdit = Extract<CellEdit, { kind: 'insertRow' | 'deleteRow' }>;

/**
 * Apply in-browser edits to a workbook file and recalculate. Cell edits are
 * applied in place; row insertions/deletions rewrite every formula in the
 * workbook the way Excel does and rebuild the affected sheet. A workbook
 * beyond the formula budget is written without recalculating
 * (`applyEditsDetailed` says so in its notices).
 */
export async function applyEdits(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<Buffer> {
  return oneAtATime(async () => {
    return (await applyEditsDetailed(buf, edits, options)).buffer;
  });
}

/**
 * `applyEdits`, also saying which writer wrote the file and why, and, when
 * formulas were not recalculated, why not (RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or
 * RECALC_FAILED).
 */
export async function applyEditsDetailed(
  buf: Buffer,
  edits: CellEdit[],
  options?: ReadOptions,
): Promise<WriteOutcome> {
  return oneAtATime(async () => {
    const cells = new Map(edits.map((edit) => [edit, checkCellEdit(edit)]));
    const limits = limitsOf(options);
    let current = buf;
    const notices: string[] = [];
    let writer: WriteOutcome['writer'] = 'patch';
    // row edits first, one at a time (each rewrites formulas)
    for (const edit of edits) {
      if (edit.kind === 'set') continue;
      const { outcome, recalcNotice } = await applyRowEdit(current, edit, limits);
      current = outcome.buffer;
      if (outcome.writer === 'rebuild') {
        writer = 'rebuild';
        notices.push(...outcome.notices);
      }
      if (recalcNotice) notices.push(recalcNotice);
    }
    // no cell typed: the row edits wrote and recalculated the file
    if (!edits.some((edit) => edit.kind === 'set'))
      return { buffer: current, writer, notices: unique(notices) };
    const pkg = readWorkbook(current, limits);
    // the reader's workbook is not kept: it is several times the model's size
    const before = modelFromWorkbook(await loadExcel(pkg, limits, 'model'), limits);
    // one model, not two: an edit replaces a cell and never changes one, so only
    // an edited sheet needs its own map of cells, and recalculation copies what it changes
    const editedSheets = new Set(
      edits.flatMap((edit) => (edit.kind === 'set' ? [edit.sheet] : [])),
    );
    let model: WorkbookModel = {
      ...before,
      sheets: before.sheets.map((sheet) =>
        editedSheets.has(sheet.name) ? { ...sheet, cells: { ...sheet.cells } } : sheet,
      ),
    };
    const typed: Pos[] = [];
    for (const edit of edits) {
      if (edit.kind !== 'set') continue;
      const sheet = model.sheets.find((candidate) => candidate.name === edit.sheet);
      if (!sheet) throw noSuchSheet(edit);
      const { r, c } = must(cells.get(edit), 'a checked edit has its cell');
      typed.push({ sheet: sheet.name, r, c });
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
    // only what the typed cells feed is recalculated: Excel's values stand for the rest
    const recalculated = recalcModel(model, { changed: typed });
    model = recalculated.model;
    if (recalculated.notice) notices.push(recalculated.notice);
    const out = await writeXlsxTiered(
      model,
      inPlacePlan(model, before),
      { main: pkg },
      limits,
      before,
    );
    return {
      ...out,
      writer: writer === 'rebuild' ? 'rebuild' : out.writer,
      notices: unique([...notices, ...out.notices]),
    };
  });
}

/** Each notice once, in the order first said. */
const unique = (notices: string[]): string[] => [...new Set(notices)];

/** Insert or delete one row, rewriting every formula in the workbook the way Excel does. */
async function applyRowEdit(
  buf: Buffer,
  edit: RowEdit,
  limits: Limits,
): Promise<{ outcome: WriteOutcome; recalcNotice?: string }> {
  const pkg = readWorkbook(buf, limits);
  const model = modelFromWorkbook(await loadExcel(pkg, limits, 'model'), limits);
  const target = model.sheets.find((sheet) => sheet.name === edit.sheet);
  if (!target) throw noSuchSheet(edit);
  if (edit.kind === 'insertRow' && target.rowCount >= MAX_ROW) throw sheetFull(edit);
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
  const recalculated = recalcModel(out, { changed: changedFromMain(out, plan, model) });
  const outcome = await writeXlsxTiered(recalculated.model, plan, { main: pkg }, limits, model);
  return { outcome, recalcNotice: recalculated.notice };
}

/** A file with its formulas recalculated, or as it was with the reason it was not. */
export interface RecalculatedFile {
  buffer: Buffer;
  /** false when the formulas were not recalculated: `buffer` is then the file given */
  recalculated: boolean;
  /**
   * RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or RECALC_FAILED when not recalculated;
   * else what the writer says, which is nothing unless it had to rebuild the file
   */
  notices: string[];
}

/** A plan that keeps every row and column of `before` where it is: `model` is the same file with cells changed. */
function inPlacePlan(model: WorkbookModel, before: WorkbookModel): MergePlan {
  return {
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
}

/** Recalculate all formulas in a file and store the cached values (used by tests/helpers.ts). */
export async function recalcXlsx(buf: Buffer, options?: ReadOptions): Promise<Buffer> {
  return oneAtATime(async () => {
    return (await recalcXlsxDetailed(buf, options)).buffer;
  });
}

/**
 * `recalcXlsx`, saying whether it recalculated: a workbook beyond the
 * formula budget is returned as it was, with a notice. The values are written
 * as an edit is, by the patch writer: only the cells whose value changed are
 * rewritten, everything else is kept byte for byte, and Excel is asked to
 * recalculate on open when any was.
 */
export async function recalcXlsxDetailed(
  buf: Buffer,
  options?: ReadOptions,
): Promise<RecalculatedFile> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const pkg = readWorkbook(buf, limits);
    const before = modelFromWorkbook(await loadExcel(pkg, limits, 'model'), limits);
    const { model, notice } = recalcModel(before);
    if (notice) return { buffer: buf, recalculated: false, notices: [notice] };
    const out = await writeXlsxTiered(
      model,
      inPlacePlan(model, before),
      { main: pkg },
      limits,
      before,
    );
    return { buffer: out.buffer, recalculated: true, notices: out.notices };
  });
}
