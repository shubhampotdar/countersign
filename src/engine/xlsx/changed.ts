/**
 * The cells of a workbook about to be written into Main's file that differ
 * from Main: the cells whose values Excel did not compute in that file. A
 * merge or an edit recalculates only what these feed (recalc.ts), and keeps
 * the value Excel stored for every other formula.
 *
 * The rule this narrowing keeps, held by a test that compares it with a full
 * recalculation over generated edits (recalc-oracle.test.ts): after any edit
 * or merge, every formula the engine can compute has the value a full
 * recalculation gives it, and every formula it cannot compute that a change
 * may feed is marked not recalculated (`CellModel.stale`). So a change
 * that inserts or drops a row, column or sheet feeds every formula on that
 * sheet and every formula naming it (ROW(), ROWS, INDEX, whole columns: their
 * text may not change while their value does), and formulas whose inputs the
 * dependency graph cannot see (defined names, INDIRECT, OFFSET, 3D and table
 * references, _xlfn. functions) are fed by any change (recalc.ts).
 */
import { AxisMap, transformFormula, type SheetTransform } from './formula';
import { untraceable } from './recalc';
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
  changed.push(...structurallyFed(model, plan, main));
  changed.push(...namesFed(model, main, lookup));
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

/**
 * Whether a sheet's lines are not Main's lines in Main's order: one of Main's
 * was dropped, or a line was inserted before one of Main's. Lines added after
 * Main's last move nothing.
 */
function moved(origins: Origin[], count: number): boolean {
  let next = 1;
  let inserted = false;
  for (const origin of origins) {
    if (origin.main === undefined) inserted = true;
    else if (inserted || origin.main !== next++) return true;
  }
  return next <= count;
}

/** Whether a formula names one of \`sheets\` (lower-cased) in a reference. */
function namesSheet(formula: string, sheets: string[]): boolean {
  const lower = formula.toLowerCase();
  return sheets.some(
    (name) => lower.includes(`${name}!`) || lower.includes(`'${name.replace(/'/g, "''")}'!`),
  );
}

/**
 * The formulas a row, column or sheet inserted or deleted may feed without
 * their text changing: every formula on a sheet whose rows or columns are not
 * Main's in Main's order, and every formula elsewhere that names such a sheet.
 * Sheets added or removed change the text of what names them (#REF!), and 3D
 * references are fed by any change (recalc.ts).
 */
function structurallyFed(model: WorkbookModel, plan: MergePlan, main: WorkbookModel): Pos[] {
  const shifted = new Set<string>();
  const names: string[] = [];
  for (const planSheet of plan.sheets) {
    const mainSheet = main.sheets.find((sheet) => sheet.name === planSheet.mainName);
    if (!mainSheet) continue;
    if (!moved(planSheet.rows, mainSheet.rowCount) && !moved(planSheet.cols, mainSheet.colCount))
      continue;
    shifted.add(planSheet.name);
    names.push(planSheet.name.toLowerCase(), mainSheet.name.toLowerCase());
  }
  if (!shifted.size) return [];
  const out: Pos[] = [];
  for (const sheet of model.sheets) {
    const own = shifted.has(sheet.name);
    for (const cell of Object.values(sheet.cells))
      if (cell.formula && (own || namesSheet(cell.formula, names)))
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  }
  return out;
}

/** A defined name's key: its name and the sheet it belongs to, both lower-cased. */
const nameKey = (name: string, scope: string | undefined): string =>
  `${(scope ?? '').toLowerCase()}|${name.toLowerCase()}`;

/**
 * The formulas using a defined name the result defines differently from Main
 * (another formula, added or removed): no cell they read changed, yet their
 * value may have.
 */
function namesFed(
  model: WorkbookModel,
  main: WorkbookModel,
  lookup: (name: string) => SheetTransform | undefined,
): Pos[] {
  const first = main.sheets[0]?.name ?? '';
  const before = new Map<string, string>();
  for (const name of main.names ?? []) {
    const scope = name.scope === undefined ? undefined : (lookup(name.scope)?.newName ?? undefined);
    before.set(
      nameKey(name.name, scope),
      transformFormula(name.formula, name.scope ?? first, lookup),
    );
  }
  const after = new Map(
    (model.names ?? []).map((name) => [nameKey(name.name, name.scope), name.formula]),
  );
  const differ = new Set<string>();
  for (const [key, formula] of after)
    if (before.get(key) !== formula) differ.add(key.split('|')[1]);
  for (const key of before.keys()) if (!after.has(key)) differ.add(key.split('|')[1]);
  if (!differ.size) return [];
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells))
      if (cell.formula && untraceable(cell.formula, differ))
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return out;
}
