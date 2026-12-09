/**
 * Where a move came from: trace key outputs (or any cell) back to the edits
 * that sit upstream of them in the formulas.
 *
 * The "edits" are the direct changes of a diff: inputs, changed formulas,
 * formulas typed over, inserted and deleted rows and columns, added and removed
 * sheets. Recalculated cells are effects, never causes; formatting moves no
 * value. Edits are grouped the way the change list groups them (a formula
 * changed across 120 months is one run, one driver).
 *
 * An edit drives a cell when one of the edit's cells is the cell itself or is
 * reachable from it by following formula references backwards: in the new
 * workbook for most edits, in the old workbook for deletions (a deleted row
 * only exists there). References through INDIRECT/OFFSET and whole-column or
 * whole-row references are not followed.
 *
 * Pure functions with no server dependencies, so the browser can trace a
 * selected cell too.
 */
import { colToLetters } from './a1';
import type { SheetDiff, StructuralChange, WorkbookDiff } from './diff';
import { referencedCells } from './formula';
import type { ChangeRun } from './runs';
import { positionKey, type Pos, type SheetModel, type WorkbookModel } from './types';

export type DriverKind =
  | 'formula'
  | 'hardcoded'
  | 'input'
  | 'rowsInserted'
  | 'rowsDeleted'
  | 'colsInserted'
  | 'colsDeleted'
  | 'sheetsAdded'
  | 'sheetsRemoved';

/** One edit that feeds a cell, as shown to people (no cell lists). */
export interface DriverRef {
  kind: DriverKind;
  /** sheet the edit is on (the old name for a removed sheet) */
  sheet: string;
  /** "B7:DQ7", "Row 14", "Column E" or the sheet name */
  range: string;
  label?: string;
  /** cells in the run (1 for structural edits) */
  count: number;
  /** where the edit is in the diff view: new-sheet coordinates, or old ones for deletions */
  focus?: { sheet: string; r: number; c: number; side: 'new' | 'old' };
}

export interface Driver extends DriverRef {
  after: Pos[];
  before: Pos[];
}

function keyOf(pos: Pos): string {
  return positionKey(pos.sheet, pos.r, pos.c);
}

/** Lookups for following references in one model, built once and kept as long as the model. */
interface ModelIndex {
  sheets: Map<string, SheetModel>;
  /** cell key -> keys of the cells its formula refers to */
  refs: Map<string, string[]>;
  /** cell key -> its upstream set */
  upstream: Map<string, Set<string>>;
}

const indexes = new WeakMap<WorkbookModel, ModelIndex>();

function indexOf(model: WorkbookModel): ModelIndex {
  let index = indexes.get(model);
  if (!index) {
    index = {
      sheets: new Map(model.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet])),
      refs: new Map(),
      upstream: new Map(),
    };
    indexes.set(model, index);
  }
  return index;
}

function refsOf(index: ModelIndex, key: string): string[] {
  const cached = index.refs.get(key);
  if (cached) return cached;
  const out: string[] = [];
  const [sheetName, r, c] = key.split('|');
  const sheet = index.sheets.get(sheetName);
  const cell = sheet?.cells[`${r}:${c}`];
  if (sheet && cell?.formula)
    for (const ref of referencedCells(cell.formula, sheet.name)) out.push(keyOf(ref));
  index.refs.set(key, out);
  return out;
}

/** The cell and every cell it depends on, directly or through other formulas. */
export function upstream(model: WorkbookModel, pos: Pos): Set<string> {
  const index = indexOf(model);
  const start = keyOf(pos);
  const cached = index.upstream.get(start);
  if (cached) return cached;
  const seen = new Set<string>([start]);
  const stack = [start];
  for (let current = stack.pop(); current !== undefined; current = stack.pop()) {
    for (const ref of refsOf(index, current)) {
      if (seen.has(ref)) continue;
      seen.add(ref);
      stack.push(ref);
    }
  }
  index.upstream.set(start, seen);
  return seen;
}

/** The cells of a sheet (by name) for which `where` holds. */
function cellsWhere(
  model: WorkbookModel,
  name: string | undefined,
  where: (r: number, c: number) => boolean,
): Pos[] {
  const sheet = name ? model.sheets.find((candidate) => candidate.name === name) : undefined;
  if (!sheet) return [];
  return Object.values(sheet.cells)
    .filter((cell) => where(cell.r, cell.c))
    .map((cell) => ({ sheet: sheet.name, r: cell.r, c: cell.c }));
}

const everywhere = (): boolean => true;

function runDriver(sheetName: string, run: ChangeRun, kind: DriverKind): Driver {
  const after: Pos[] = [];
  for (let r = run.r1; r <= run.r2; r++)
    for (let c = run.c1; c <= run.c2; c++) after.push({ sheet: sheetName, r, c });
  return {
    kind,
    sheet: sheetName,
    range: run.range,
    label: run.label,
    count: run.count,
    focus: { sheet: sheetName, r: run.r1, c: run.c1, side: 'new' },
    after,
    before: [],
  };
}

function structuralKind(change: StructuralChange): DriverKind {
  switch (change.kind) {
    case 'row-inserted':
      return 'rowsInserted';
    case 'row-deleted':
      return 'rowsDeleted';
    case 'col-inserted':
      return 'colsInserted';
    case 'col-deleted':
      return 'colsDeleted';
  }
}

/** An inserted row or column traced in the new workbook, a deleted one in the old workbook. */
function structuralDriver(
  before: WorkbookModel,
  after: WorkbookModel,
  sheetDiff: SheetDiff,
  change: StructuralChange,
): Driver {
  const isRow = change.kind.startsWith('row');
  const inserted = change.kind.endsWith('inserted');
  const range = isRow ? `Row ${change.index}` : `Column ${colToLetters(change.index)}`;
  const sheet = (inserted ? sheetDiff.newName : sheetDiff.oldName) ?? '';
  const cells = cellsWhere(inserted ? after : before, sheet, (r, c) =>
    isRow ? r === change.index : c === change.index,
  );
  // a column is focused at its first row that exists on that side
  let firstRow = 1;
  if (!isRow) {
    const side = inserted ? 'new' : 'old';
    firstRow = sheetDiff.rows.find((entry) => entry[side] !== null)?.[side] ?? 1;
  }
  return {
    kind: structuralKind(change),
    sheet: sheetDiff.newName ?? sheet,
    range,
    label: change.label,
    count: 1,
    focus: {
      sheet,
      r: isRow ? change.index : firstRow,
      c: isRow ? 1 : change.index,
      side: inserted ? 'new' : 'old',
    },
    after: inserted ? cells : [],
    before: inserted ? [] : cells,
  };
}

/** Direct edits of a diff, in change-list order, each with the cells it consists of. */
export function editsOf(before: WorkbookModel, after: WorkbookModel, diff: WorkbookDiff): Driver[] {
  const out: Driver[] = [];
  for (const sheetDiff of diff.sheets) {
    const { newName, oldName } = sheetDiff;
    if (sheetDiff.status === 'added' && newName !== undefined) {
      out.push({
        kind: 'sheetsAdded',
        sheet: newName,
        range: newName,
        label: `Sheet added: ${newName}`,
        count: 1,
        focus: { sheet: newName, r: 1, c: 1, side: 'new' },
        after: cellsWhere(after, newName, everywhere),
        before: [],
      });
      continue;
    }
    if (sheetDiff.status === 'removed' && oldName !== undefined) {
      out.push({
        kind: 'sheetsRemoved',
        sheet: oldName,
        range: oldName,
        label: `Sheet removed: ${oldName}`,
        count: 1,
        focus: { sheet: oldName, r: 1, c: 1, side: 'old' },
        after: [],
        before: cellsWhere(before, oldName, everywhere),
      });
      continue;
    }
    for (const change of sheetDiff.structural)
      out.push(structuralDriver(before, after, sheetDiff, change));
    for (const run of sheetDiff.runs) {
      if (run.type !== 'input' && run.type !== 'formula') continue;
      const kind = run.hardcoded ? 'hardcoded' : run.type;
      out.push(runDriver(newName ?? '', run, kind));
    }
  }
  return out;
}

function strip(driver: Driver): DriverRef {
  return {
    kind: driver.kind,
    sheet: driver.sheet,
    range: driver.range,
    label: driver.label,
    count: driver.count,
    focus: driver.focus,
  };
}

/** Whether any of `cells` is in the upstream set. */
function feeds(upstreamSet: Set<string> | null, cells: Pos[]): boolean {
  return !!upstreamSet && cells.some((pos) => upstreamSet.has(keyOf(pos)));
}

/**
 * The edits upstream of a cell. `at` is the cell in the new workbook and/or
 * the old one (deletions are traced in the old one).
 */
export function driversOf(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: Driver[],
  at: { after?: Pos | null; before?: Pos | null },
): DriverRef[] {
  const upstreamAfter = at.after ? upstream(after, at.after) : null;
  const upstreamBefore = at.before ? upstream(before, at.before) : null;
  return edits
    .filter((driver) => feeds(upstreamAfter, driver.after) || feeds(upstreamBefore, driver.before))
    .map((driver) => strip(driver));
}

export interface TracedOutput {
  id: number;
  before: Pos | null;
  after: Pos | null;
}

/** For each output: the edits of `diff` upstream of it. */
export function traceOutputs(
  before: WorkbookModel,
  after: WorkbookModel,
  diff: WorkbookDiff,
  outputs: TracedOutput[],
): Map<number, DriverRef[]> {
  const edits = editsOf(before, after, diff);
  return new Map(
    outputs.map((output) => [
      output.id,
      driversOf(before, after, edits, { after: output.after, before: output.before }),
    ]),
  );
}

/** The outputs that a set of edited cells feeds (positions in the new workbook, or the old one for deletions). */
export function outputsFed(
  before: WorkbookModel,
  after: WorkbookModel,
  cells: { after?: Pos[]; before?: Pos[] },
  outputs: Array<TracedOutput & { label: string }>,
): string[] {
  const out: string[] = [];
  for (const output of outputs) {
    const upstreamAfter = output.after ? upstream(after, output.after) : null;
    const upstreamBefore = output.before ? upstream(before, output.before) : null;
    if (feeds(upstreamAfter, cells.after ?? []) || feeds(upstreamBefore, cells.before ?? []))
      out.push(output.label);
  }
  return out;
}
