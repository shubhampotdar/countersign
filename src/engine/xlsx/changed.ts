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
import { MAX_COL, MAX_ROW } from './a1';
import { AxisMap, onlyMoved, transformFormula, type SheetTransform } from './formula';
import { untraceablePositions, type Calibration } from './recalc';
import { FormulaReader, readsAs, type Reading } from './reads';
import { axisMapFromOrigins, mergedIndex, type MergePlan, type Origin } from './plan';
import {
  cellKey,
  type CellValue,
  type Pos,
  type SheetModel,
  type WorkbookModel,
  cellList,
  listingCells,
} from './types';

function sameValue(a: CellValue, b: CellValue): boolean {
  return a === b || JSON.stringify(a) === JSON.stringify(b);
}

/** The input files of a merge, as the plan names where each line came from. */
type InputSide = 'base' | 'main' | 'branch';

const NAME_OF = { base: 'baseName', main: 'mainName', branch: 'branchName' } as const;

/** How long a sheet of one input is along an axis the plan maps. */
function lengthOn(origins: Origin[], count: number, side: InputSide = 'main'): number {
  return origins.reduce((last, origin) => Math.max(last, origin[side] ?? 0), count);
}

/** Where each of Main's sheets went: its new name and where its rows and columns are now. */
function mainTransforms(
  plan: MergePlan,
  main: WorkbookModel,
  side: InputSide = 'main',
): Map<string, SheetTransform> {
  const transforms = new Map<string, SheetTransform>();
  for (const sheet of main.sheets)
    transforms.set(sheet.name.toLowerCase(), {
      newName: null,
      rows: AxisMap.identity(),
      cols: AxisMap.identity(),
    });
  for (const planSheet of plan.sheets) {
    const mainSheet = main.sheets.find((sheet) => sheet.name === planSheet[NAME_OF[side]]);
    if (!mainSheet) continue;
    transforms.set(mainSheet.name.toLowerCase(), {
      newName: planSheet.name,
      rows: axisMapFromOrigins(
        planSheet.rows,
        side,
        lengthOn(planSheet.rows, mainSheet.rowCount, side),
      ),
      cols: axisMapFromOrigins(
        planSheet.cols,
        side,
        lengthOn(planSheet.cols, mainSheet.colCount, side),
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
 * shifted is not a change (unless the result dropped one of Main's sheets).
 * One whose value a move can change without a change of text is
 * `structurallyFed`: a range that lost or gained a line, a whole column or
 * row along the moved lines, a position function, a reference to a deleted
 * line.
 */
export function changedFromMain(model: WorkbookModel, plan: MergePlan, main: WorkbookModel): Pos[] {
  // it reads the merged model and Main's and changes neither: each sheet's cells listed once
  return listingCells(() => changedFromMainOnce(model, plan, main));
}

function changedFromMainOnce(model: WorkbookModel, plan: MergePlan, main: WorkbookModel): Pos[] {
  const transforms = mainTransforms(plan, main);
  const lookup = (name: string): SheetTransform | undefined => transforms.get(name.toLowerCase());
  const dropped = droppedSheet(plan, main);
  const mainReader = new FormulaReader(main);
  const changed: Pos[] = [];
  for (const planSheet of plan.sheets) {
    const sheet = model.sheets.find((candidate) => candidate.name === planSheet.name);
    if (!sheet) continue;
    const mainSheet = main.sheets.find((candidate) => candidate.name === planSheet.mainName);
    const at = (r: number, c: number): Pos => ({ sheet: sheet.name, r, c });
    if (!mainSheet) {
      for (const cell of cellList(sheet)) changed.push(at(cell.r, cell.c));
      continue;
    }
    for (const cell of cellList(sheet)) {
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
    for (const item of emptied(sheet, mainSheet, planSheet.rows, planSheet.cols))
      changed.push(item);
  }
  const moves = movedSheets(plan, main);
  for (const item of structurallyFed(model, plan, main, mainReader, transforms, moves))
    changed.push(item);
  changed.push(
    ...namesFed(model, main, lookup, (name) =>
      readsResized(
        mainReader.read(name.scope ?? main.sheets[0]?.name ?? '', name.formula),
        transforms,
        moves,
      ),
    ),
  );
  // a structure change is a change: what the dependency graph cannot see
  // through (a 3-D reference, INDIRECT, a name) may read a moved line
  if (moves.size || restructured(plan, main))
    for (const item of untraceablePositions(model)) changed.push(item);
  // a sheet added, removed, renamed or moved changes what counts sheets (SHEET, SHEETS)
  if (restructured(plan, main)) for (const item of positionalPositions(model)) changed.push(item);
  return changed;

  /** Whether Main's formula, its references moved as the plan moves them, is the one written. */
  function sameFormula(was: string | undefined, is: string | undefined, ownSheet: string): boolean {
    if (was === undefined || is === undefined) return was === is;
    // with one of Main's sheets dropped, what read it is #REF! moved: only the same text is no change
    return dropped ? was === is : onlyMoved(was, ownSheet, lookup, is);
  }
}

/**
 * An input file as a version to calibrate against (recalc.ts): where each
 * cell of the result was in that file, `plan` saying where its rows and
 * columns came from; with a formula, only where the file holds that formula,
 * its references moved as the plan moves them. Main by default; a merge
 * calibrates against each of its files (`calibrationsFor`).
 */
export function calibrationFor(
  plan: MergePlan,
  main: WorkbookModel,
  side: InputSide = 'main',
): Calibration {
  const transforms = mainTransforms(plan, main, side);
  const lookup = (name: string): SheetTransform | undefined => transforms.get(name.toLowerCase());
  const dropped = droppedSheet(plan, main, side);
  return {
    model: main,
    origin(sheet, r, c, formula) {
      const planSheet = plan.sheets.find((candidate) => candidate.name === sheet);
      const mainSheet =
        planSheet && main.sheets.find((candidate) => candidate.name === planSheet[NAME_OF[side]]);
      const mr = planSheet?.rows[r - 1]?.[side];
      const mc = planSheet?.cols[c - 1]?.[side];
      if (!mainSheet || mr === undefined || mc === undefined) return undefined;
      if (formula !== undefined) {
        const was = mainSheet.cells[cellKey(mr, mc)]?.formula;
        if (was === undefined) return undefined;
        if (dropped ? was !== formula : !onlyMoved(was, mainSheet.name, lookup, formula))
          return undefined;
      }
      return { sheet: mainSheet.name, r: mr, c: mc };
    },
  };
}

/**
 * Every input file of a merge as a version to calibrate against: a value
 * Excel stored in any of them is one the engine must reproduce from that
 * file's own inputs before it replaces it (the tenth review, must 2: Main
 * alone let a draft's stored 6 become 12).
 */
export function calibrationsFor(
  plan: MergePlan,
  files: { base: WorkbookModel; main: WorkbookModel; branch: WorkbookModel },
): Calibration[] {
  return (['main', 'branch', 'base'] as const).map((side) =>
    calibrationFor(plan, files[side], side),
  );
}

/**
 * Whether the result's sheets are not Main's, under Main's names, in Main's
 * order: one added, removed, renamed or moved (a 3-D reference spans the
 * sheets between two names).
 */
function restructured(plan: MergePlan, main: WorkbookModel): boolean {
  if (plan.sheets.length !== main.sheets.length) return true;
  return plan.sheets.some(
    (sheet, i) => sheet.mainName !== main.sheets[i].name || sheet.name !== sheet.mainName,
  );
}

/** Main's sheets (lower-cased) whose rows or columns the plan moves, and which. */
function movedSheets(
  plan: MergePlan,
  main: WorkbookModel,
): Map<string, { rows: boolean; cols: boolean }> {
  const moves = new Map<string, { rows: boolean; cols: boolean }>();
  for (const planSheet of plan.sheets) {
    const mainSheet = main.sheets.find((sheet) => sheet.name === planSheet.mainName);
    if (!mainSheet) continue;
    const rows = moved(planSheet.rows, mainSheet.rowCount);
    const cols = moved(planSheet.cols, mainSheet.colCount);
    if (rows || cols) moves.set(mainSheet.name.toLowerCase(), { rows, cols });
  }
  return moves;
}

/** Whether the result leaves out any of Main's sheets. */
function droppedSheet(plan: MergePlan, main: WorkbookModel, side: InputSide = 'main'): boolean {
  return main.sheets.some(
    (mainSheet) => !plan.sheets.some((sheet) => sheet[NAME_OF[side]] === mainSheet.name),
  );
}

/**
 * Whether a formula reads by position or shape, or a formula's text (which
 * moves with its references), as excel-functions.ts says, or reads what
 * cannot be told: a move may change its value with no cell it reads changed.
 */
const positional = (reading: Reading | null): boolean =>
  readsAs(reading, 'position') || readsAs(reading, 'kind');

/** Lines a..b of a moved axis are no longer as many, or no longer there. */
function resized(map: AxisMap, a: number, b: number): boolean {
  const start = map.rangeStart(a, b);
  const end = map.rangeEnd(a, b);
  return start === null || end === null || end - start !== b - a;
}

/**
 * Whether Main's `formula` reads a range of a moved sheet whose extent the
 * move changed (a line inserted or deleted inside it), or a whole column or
 * row along the moved lines (what is at each position in it moved).
 */
function readsResized(
  reading: Reading | null,
  transforms: Map<string, SheetTransform>,
  moves: Map<string, { rows: boolean; cols: boolean }>,
): boolean {
  if (!reading) return true;
  for (const area of reading.areas) {
    const move = moves.get(area.sheet);
    const transform = transforms.get(area.sheet);
    if (!move || !transform || (area.r1 === area.r2 && area.c1 === area.c2)) continue;
    const wholeColumns = area.r1 === 1 && area.r2 === MAX_ROW;
    const wholeRows = area.c1 === 1 && area.c2 === MAX_COL;
    if (wholeColumns && (move.rows || (move.cols && resized(transform.cols, area.c1, area.c2))))
      return true;
    if (wholeRows && (move.cols || (move.rows && resized(transform.rows, area.r1, area.r2))))
      return true;
    if (
      !wholeColumns &&
      !wholeRows &&
      ((move.rows && resized(transform.rows, area.r1, area.r2)) ||
        (move.cols && resized(transform.cols, area.c1, area.c2)))
    )
      return true;
  }
  return false;
}

/** Positions in `sheet` where Main held a cell that the written sheet leaves empty. */
function emptied(sheet: SheetModel, mainSheet: SheetModel, rows: Origin[], cols: Origin[]): Pos[] {
  const rowAt = mergedIndex(rows, 'main');
  const colAt = mergedIndex(cols, 'main');
  const out: Pos[] = [];
  for (const cell of cellList(mainSheet)) {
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

/** Whether a formula reads one of `sheets` (lower-cased), or what cannot be told. */
function namesSheet(reading: Reading | null, sheets: string[]): boolean {
  return !reading || reading.areas.some((area) => sheets.includes(area.sheet));
}

/**
 * The formulas a row, column or sheet inserted or deleted may feed without
 * their text changing, on a sheet whose rows or columns are not Main's in
 * Main's order or naming one: each that reads a range the move resized, a
 * whole column or row along the moved lines, or a position function (ROW,
 * OFFSET, ...). Any other only moved with its cells, and its value is the one
 * Excel stored (the fifth review's guard E found every formula recomputed
 * after a row edit, and the engine's value written over Excel's where the two
 * calculators differ). Sheets added or removed change the text of what names
 * them (#REF!), and defined names, tables and 3D references are fed by any
 * change (recalc.ts).
 */
function structurallyFed(
  model: WorkbookModel,
  plan: MergePlan,
  main: WorkbookModel,
  mainReader: FormulaReader,
  transforms: Map<string, SheetTransform>,
  moves: Map<string, { rows: boolean; cols: boolean }>,
): Pos[] {
  const reader = new FormulaReader(model);
  const shifted = new Set<string>();
  const names: string[] = [];
  for (const planSheet of plan.sheets) {
    if (!planSheet.mainName || !moves.has(planSheet.mainName.toLowerCase())) continue;
    shifted.add(planSheet.name);
    names.push(planSheet.name.toLowerCase(), planSheet.mainName.toLowerCase());
  }
  if (!shifted.size) return [];
  const out: Pos[] = [];
  for (const planSheet of plan.sheets) {
    const sheet = model.sheets.find((candidate) => candidate.name === planSheet.name);
    const mainSheet = main.sheets.find((candidate) => candidate.name === planSheet.mainName);
    if (!sheet || !mainSheet) continue;
    const own = shifted.has(sheet.name);
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      const r = planSheet.rows[cell.r - 1]?.main;
      const c = planSheet.cols[cell.c - 1]?.main;
      const was =
        r === undefined || c === undefined ? undefined : mainSheet.cells[cellKey(r, c)]?.formula;
      const wasReading =
        was === undefined ? null : mainReader.read(mainSheet.name, was, { r: r ?? 0, c: c ?? 0 });
      // Main's too: a reference to a deleted line no longer names its sheet
      if (!(
        own ||
        namesSheet(reader.read(sheet.name, cell.formula, cell), names) ||
        (was && namesSheet(wasReading, names))
      ))
        continue;
      if (
        was === undefined ||
        // a reference to a deleted line, now #REF!
        (cell.formula.toUpperCase().includes('#REF!') && !was.toUpperCase().includes('#REF!')) ||
        positional(wasReading) ||
        readsResized(wasReading, transforms, moves)
      )
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
  }
  return out;
}

/** Every formula reading by position or shape, or reading what cannot be told. */
function positionalPositions(model: WorkbookModel): Pos[] {
  const reader = new FormulaReader(model);
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet))
      if (cell.formula && positional(reader.read(sheet.name, cell.formula, cell)))
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return out;
}

/** A defined name's key: its name and the sheet it belongs to, both lower-cased. */
const nameKey = (name: string, scope: string | undefined): string =>
  `${(scope ?? '').toLowerCase()}|${name.toLowerCase()}`;

/**
 * The formulas using a defined name the result defines differently from Main
 * (another formula, added or removed), or whose range the move resized
 * (`resizedName`; its text, moved, looks the same): no cell they read
 * changed, yet their value may have.
 */
function namesFed(
  model: WorkbookModel,
  main: WorkbookModel,
  lookup: (name: string) => SheetTransform | undefined,
  resizedName: (name: { formula: string; scope?: string }) => boolean,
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
  for (const name of main.names ?? []) if (resizedName(name)) differ.add(name.name.toLowerCase());
  for (const [key, formula] of after)
    if (before.get(key) !== formula) differ.add(key.split('|')[1]);
  for (const key of before.keys()) if (!after.has(key)) differ.add(key.split('|')[1]);
  if (!differ.size) return [];
  const reader = new FormulaReader(model);
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      // a formula using a name defined otherwise, directly or through another name
      const reading = reader.read(sheet.name, cell.formula, cell);
      if (!reading || [...reading.names].some((name) => differ.has(name)))
        out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
  return out;
}
