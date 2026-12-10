/**
 * The cells of a workbook about to be written into Main's file that differ
 * from Main: the cells whose values Excel did not compute in that file. A
 * merge or an edit recalculates only what these feed (recalc.ts), and keeps
 * the value Excel stored for every other formula.
 */
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import { axisMapFromOrigins, mergedIndex, type MergePlan, type Origin } from './plan';
import { cellKey, type CellValue, type Pos, type SheetModel, type WorkbookModel } from './types';

function sameValue(a: CellValue, b: CellValue): boolean {
  return a === b || JSON.stringify(a) === JSON.stringify(b);
}

/** How long a sheet of Main is along an axis the plan maps. */
function lengthOn(origins: Origin[], count: number): number {
  return origins.reduce((last, origin) => Math.max(last, origin.main ?? 0), count);
}

/** Where each of Main's sheets went: its new name and where its rows and columns are now. */
function mainTransforms(plan: MergePlan, main: WorkbookModel): Map<string, SheetTransform> {
  const transforms = new Map<string, SheetTransform>();
  for (const sheet of main.sheets)
    transforms.set(sheet.name.toLowerCase(), {
      newName: null,
      rows: AxisMap.identity(),
      cols: AxisMap.identity(),
    });
  for (const planSheet of plan.sheets) {
    const mainSheet = main.sheets.find((sheet) => sheet.name === planSheet.mainName);
    if (!mainSheet) continue;
    transforms.set(mainSheet.name.toLowerCase(), {
      newName: planSheet.name,
      rows: axisMapFromOrigins(
        planSheet.rows,
        'main',
        lengthOn(planSheet.rows, mainSheet.rowCount),
      ),
      cols: axisMapFromOrigins(
        planSheet.cols,
        'main',
        lengthOn(planSheet.cols, mainSheet.colCount),
      ),
    });
  }
  return transforms;
}

/**
 * The cells of `model` that differ from `main`, whose file it is written into,
 * `plan` saying where each of its rows and columns came from: a value or a
 * formula Main does not hold there, a cell Main holds that is now empty, and
 * every cell of a row, column or sheet Main does not have. Main's formulas are
 * compared as moved with their rows and columns, so a formula that only
 * shifted is not a change, unless the result dropped a row, column or sheet
 * of Main's: a range that lost one is shorter by text the same as moved, but
 * its value is not, so then any formula whose text moved counts as changed.
 */
export function changedFromMain(model: WorkbookModel, plan: MergePlan, main: WorkbookModel): Pos[] {
  const transforms = mainTransforms(plan, main);
  const lookup = (name: string): SheetTransform | undefined => transforms.get(name.toLowerCase());
  const dropped = droppedAny(plan, main);
  const changed: Pos[] = [];
  for (const planSheet of plan.sheets) {
    const sheet = model.sheets.find((candidate) => candidate.name === planSheet.name);
    if (!sheet) continue;
    const mainSheet = main.sheets.find((candidate) => candidate.name === planSheet.mainName);
    const at = (r: number, c: number): Pos => ({ sheet: sheet.name, r, c });
    if (!mainSheet) {
      for (const cell of Object.values(sheet.cells)) changed.push(at(cell.r, cell.c));
      continue;
    }
    for (const cell of Object.values(sheet.cells)) {
      const r = planSheet.rows[cell.r - 1]?.main;
      const c = planSheet.cols[cell.c - 1]?.main;
      const was = r === undefined || c === undefined ? undefined : mainSheet.cells[cellKey(r, c)];
      if (
        !was ||
        !sameValue(was.value, cell.value) ||
        !sameFormula(was.formula, cell.formula, mainSheet.name)
      )
        changed.push(at(cell.r, cell.c));
    }
    changed.push(...emptied(sheet, mainSheet, planSheet.rows, planSheet.cols));
  }
  return changed;

  /** Whether Main's formula, its references moved as the plan moves them, is the one written. */
  function sameFormula(was: string | undefined, is: string | undefined, ownSheet: string): boolean {
    if (was === undefined || is === undefined) return was === is;
    return was === is || (!dropped && transformFormula(was, ownSheet, lookup) === is);
  }
}

/** Whether every position 1..count has a place in the result. */
function keptAll(index: Int32Array, count: number): boolean {
  for (let i = 1; i <= count; i++) if (!index[i]) return false;
  return true;
}

/** Whether the result leaves out any of Main's sheets, or any row or column of a sheet it keeps. */
function droppedAny(plan: MergePlan, main: WorkbookModel): boolean {
  return main.sheets.some((mainSheet) => {
    const planSheet = plan.sheets.find((sheet) => sheet.mainName === mainSheet.name);
    if (!planSheet) return true;
    const rows = mergedIndex(planSheet.rows, 'main');
    const cols = mergedIndex(planSheet.cols, 'main');
    return !keptAll(rows, mainSheet.rowCount) || !keptAll(cols, mainSheet.colCount);
  });
}

/** Positions in `sheet` where Main held a cell that the written sheet leaves empty. */
function emptied(sheet: SheetModel, mainSheet: SheetModel, rows: Origin[], cols: Origin[]): Pos[] {
  const rowAt = mergedIndex(rows, 'main');
  const colAt = mergedIndex(cols, 'main');
  const out: Pos[] = [];
  for (const cell of Object.values(mainSheet.cells)) {
    const r = rowAt[cell.r] ?? 0;
    const c = colAt[cell.c] ?? 0;
    if (r && c && !sheet.cells[cellKey(r, c)]) out.push({ sheet: sheet.name, r, c });
  }
  return out;
}
