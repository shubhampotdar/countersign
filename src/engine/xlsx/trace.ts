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
 * An edit drives a cell when one of the edit’s cells is the cell itself or is
 * reachable from it by following formula references backwards: in the new
 * workbook for most edits, in the old workbook for deletions (a deleted row
 * only exists there). Whole-column and whole-row references are followed
 * within the used size of their sheet; references through INDIRECT/OFFSET are
 * not followed.
 *
 * Workbooks whose formulas reference more cells than the formula budget
 * allows (formula.ts) are not traced: `driversOf` and `outputsFed` return
 * nothing and `traceOutputs` leaves every output out of its map, without
 * looking, and `traceNotice(before, after)` says why.
 *
 * Pure functions with no server dependencies, so the browser can trace a
 * selected cell too.
 */
import { colToLetters } from './a1';
import type { SheetDiff, StructuralChange, WorkbookDiff } from './diff';
import { FORMULA_WORK_BUDGET, formulaAtKey, REFERENCES_PER_UNIT, traceNotice } from './formula';
import { referencedKeys } from './deps';
import type { ChangeRun } from './runs';
import {
  linesOf,
  positionKey,
  type Pos,
  type SheetLines,
  type SheetModel,
  type WorkbookModel,
} from './types';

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

/**
 * The most steps one call may take over all the cells it traces. A step is
 * a reference expanded into the cell it names (each formula’s references
 * are expanded once per call), or a cell matched against an edit; following
 * an expanded reference again costs an eighth of a step. Within the formula
 * budget all the expansions take at most FORMULA_WORK_BUDGET ×
 * REFERENCES_PER_UNIT steps, so this leaves room to follow every reference
 * of the workbook again for a couple of dozen cells.
 */
const TRACE_STEPS = 4 * FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT;

/** Following a reference already expanded costs this share of a step. */
const FOLLOW_STEP = 1 / 8;

/** At most this many cells of upstream sets are kept per model for later calls (about 150 MB). */
const CACHED_CELLS = 2_000_000;

/** Said when a call stopped tracing after TRACE_STEPS, leaving some cells untraced. */
export const TRACE_INCOMPLETE =
  'Some cells depend on too many others through formulas to trace them all at once, so the edits feeding those cells were not looked for.';

/** What one call may still spend; `left` below zero means it ran out. */
interface Steps {
  left: number;
}

const newSteps = (): Steps => ({ left: TRACE_STEPS });

/** Lookups for following references in one model, built once and kept as long as the model. */
interface ModelIndex {
  sheets: Map<string, SheetModel>;
  /** cell key -> its upstream set, for `upstream` */
  upstream: Map<string, Set<string>>;
  /** cells held by the sets in `upstream` */
  cached: number;
}

const indexes = new WeakMap<WorkbookModel, ModelIndex>();

function indexOf(model: WorkbookModel): ModelIndex {
  let index = indexes.get(model);
  if (!index) {
    index = {
      sheets: new Map(model.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet])),
      upstream: new Map(),
      cached: 0,
    };
    indexes.set(model, index);
  }
  return index;
}

/**
 * The references of one model’s formulas between numbered cells, each
 * formula expanded the first time a trace reaches it, for the length of one
 * call: tracing many cells through the same formulas expands them once.
 */
class RefGraph {
  private readonly ids = new Map<string, number>();
  readonly keys: string[] = [];
  private readonly refs: Array<number[] | undefined> = [];
  private readonly sheets: Map<string, SheetModel>;
  /** the trace that last reached each cell */
  private marks = new Uint32Array(1024);
  private trace = 0;
  /** a formula's references, through the defined names it uses too */
  private readonly references: ReturnType<typeof referencedKeys>;

  constructor(model: WorkbookModel) {
    this.sheets = indexOf(model).sheets;
    this.references = referencedKeys(model, this.sheets);
  }

  /** The number of a cell, given one if it has none yet. */
  id(key: string): number {
    let id = this.ids.get(key);
    if (id === undefined) {
      id = this.keys.length;
      this.ids.set(key, id);
      this.keys.push(key);
    }
    return id;
  }

  /** The number of a cell a trace has met, if any has. */
  idOf(key: string): number | undefined {
    return this.ids.get(key);
  }

  /** Whether the last trace reached a cell. */
  reached(id: number): boolean {
    return id < this.marks.length && this.marks[id] === this.trace;
  }

  private mark(id: number): boolean {
    if (id >= this.marks.length) {
      const grown = new Uint32Array(Math.max(2 * this.marks.length, id + 1));
      grown.set(this.marks);
      this.marks = grown;
    }
    if (this.marks[id] === this.trace) return false;
    this.marks[id] = this.trace;
    return true;
  }

  /** The cells a cell’s formula references (none for a value), expanded once. */
  private refsOf(node: number, steps: Steps): number[] {
    let list = this.refs[node];
    if (!list) {
      const expanded: number[] = [];
      const at = formulaAtKey(this.sheets, this.keys[node]);
      if (at) this.references(at.formula, at.sheet, (key) => expanded.push(this.id(key)));
      steps.left -= expanded.length;
      this.refs[node] = expanded;
      list = expanded;
    }
    return list;
  }

  /**
   * The cell and every cell upstream of it, or null when `steps` ran out.
   * `reached` answers for these cells until the next trace.
   */
  upstream(key: string, steps: Steps): number[] | null {
    const start = this.id(key);
    this.trace++;
    this.mark(start);
    const out = [start];
    const stack = [start];
    for (let node = stack.pop(); node !== undefined; node = stack.pop()) {
      const list = this.refsOf(node, steps);
      steps.left -= list.length * FOLLOW_STEP;
      if (steps.left < 0) return null;
      for (const ref of list) {
        if (!this.mark(ref)) continue;
        out.push(ref);
        stack.push(ref);
      }
    }
    return out;
  }
}

/**
 * The cell and every cell it depends on, directly or through other formulas.
 * Callers check the formula budget first (`traceNotice`): beyond it this
 * holds the cell alone.
 */
export function upstream(model: WorkbookModel, pos: Pos): Set<string> {
  const start = keyOf(pos);
  if (traceNotice(model)) return new Set([start]);
  const index = indexOf(model);
  const cached = index.upstream.get(start);
  if (cached) return cached;
  const graph = new RefGraph(model);
  const ids = graph.upstream(start, { left: Infinity }) ?? [];
  const seen = new Set(ids.map((id) => graph.keys[id]));
  if (index.cached + seen.size <= CACHED_CELLS) {
    index.upstream.set(start, seen);
    index.cached += seen.size;
  }
  return seen;
}

/** A sheet’s cells by row and column, built once per sheet for every structural edit on it. */
type LineIndex = (sheet: SheetModel) => SheetLines;

function lineIndex(): LineIndex {
  const built = new Map<SheetModel, SheetLines>();
  return (sheet) => {
    let lines = built.get(sheet);
    if (!lines) {
      lines = linesOf(sheet);
      built.set(sheet, lines);
    }
    return lines;
  };
}

function sheetNamed(model: WorkbookModel, name: string | undefined): SheetModel | undefined {
  return name ? model.sheets.find((candidate) => candidate.name === name) : undefined;
}

/** Every cell of a sheet (by name), in the order the sheet holds them. */
function allCells(model: WorkbookModel, name: string | undefined): Pos[] {
  const sheet = sheetNamed(model, name);
  if (!sheet) return [];
  return Object.values(sheet.cells).map((cell) => ({ sheet: sheet.name, r: cell.r, c: cell.c }));
}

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
    default:
      throw new Error(
        `A structural change of kind ${JSON.stringify((change as { kind?: unknown }).kind)} is not one the trace knows.`,
      );
  }
}

/** The first row a sheet’s side holds, where its inserted or deleted columns are focused. */
function firstRow(sheetDiff: SheetDiff, side: 'new' | 'old'): number {
  return sheetDiff.rows.find((entry) => entry[side] !== null)?.[side] ?? 1;
}

/** An inserted row or column traced in the new workbook, a deleted one in the old workbook. */
function structuralDriver(
  before: WorkbookModel,
  after: WorkbookModel,
  sheetDiff: SheetDiff,
  change: StructuralChange,
  lines: LineIndex,
  first: { new?: number; old?: number },
): Driver {
  const isRow = change.kind.startsWith('row');
  const inserted = change.kind.endsWith('inserted');
  const range = isRow ? `Row ${change.index}` : `Column ${colToLetters(change.index)}`;
  const sheetName = (inserted ? sheetDiff.newName : sheetDiff.oldName) ?? '';
  const sheet = sheetNamed(inserted ? after : before, sheetName);
  const line = sheet
    ? (isRow ? lines(sheet).rows : lines(sheet).cols).get(change.index)
    : undefined;
  const cells = (line ?? []).map((cell) => ({ sheet: sheetName, r: cell.r, c: cell.c }));
  // a column is focused at its first row that exists on that side
  const side = inserted ? 'new' : 'old';
  let row = 1;
  if (!isRow) row = first[side] ??= firstRow(sheetDiff, side);
  return {
    kind: structuralKind(change),
    sheet: sheetDiff.newName ?? sheetName,
    range,
    label: change.label,
    count: 1,
    focus: {
      sheet: sheetName,
      r: isRow ? change.index : row,
      c: isRow ? 1 : change.index,
      side,
    },
    after: inserted ? cells : [],
    before: inserted ? [] : cells,
  };
}

/** Direct edits of a diff, in change-list order, each with the cells it consists of. */
export function editsOf(before: WorkbookModel, after: WorkbookModel, diff: WorkbookDiff): Driver[] {
  const out: Driver[] = [];
  const lines = lineIndex();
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
        after: allCells(after, newName),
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
        before: allCells(before, oldName),
      });
      continue;
    }
    const first: { new?: number; old?: number } = {};
    for (const change of sheetDiff.structural)
      out.push(structuralDriver(before, after, sheetDiff, change, lines, first));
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

/** For each cell an edit holds, the edits holding it (indices into the list), on each side. */
interface EditIndex {
  after: Map<string, number[]>;
  before: Map<string, number[]>;
}

const editIndexes = new WeakMap<Driver[], EditIndex>();

function addEdit(map: Map<string, number[]>, cells: Pos[], i: number): void {
  for (const pos of cells) {
    const key = keyOf(pos);
    const list = map.get(key);
    if (!list) map.set(key, [i]);
    else if (list[list.length - 1] !== i) list.push(i);
  }
}

function editIndexOf(edits: Driver[]): EditIndex {
  let index = editIndexes.get(edits);
  if (!index) {
    index = { after: new Map(), before: new Map() };
    for (let i = 0; i < edits.length; i++) {
      addEdit(index.after, edits[i].after, i);
      addEdit(index.before, edits[i].before, i);
    }
    editIndexes.set(edits, index);
  }
  return index;
}

/** One call’s graphs of the two workbooks. */
interface Graphs {
  before: RefGraph;
  after: RefGraph;
}

const graphsOf = (before: WorkbookModel, after: WorkbookModel): Graphs => ({
  before: new RefGraph(before),
  after: new RefGraph(after),
});

/** Adds to `found` the edits holding a cell the last trace of `graph` reached, walking the smaller list. */
function editsReached(
  graph: RefGraph,
  reached: number[],
  cells: Map<string, number[]>,
  found: Set<number>,
  steps: Steps,
): void {
  if (reached.length <= cells.size) {
    steps.left -= reached.length;
    for (const id of reached) for (const i of cells.get(graph.keys[id]) ?? []) found.add(i);
  } else {
    steps.left -= cells.size;
    for (const [key, held] of cells) {
      const id = graph.idOf(key);
      if (id !== undefined && graph.reached(id)) for (const i of held) found.add(i);
    }
  }
}

/** The edits upstream of a cell (in edit order), or null when `steps` ran out first. */
function driversWithin(
  graphs: Graphs,
  edits: Driver[],
  at: { after?: Pos | null; before?: Pos | null },
  steps: Steps,
): DriverRef[] | null {
  const index = editIndexOf(edits);
  const found = new Set<number>();
  for (const side of ['after', 'before'] as const) {
    const pos = at[side];
    if (!pos) continue;
    const reached = graphs[side].upstream(keyOf(pos), steps);
    if (!reached) return null;
    editsReached(graphs[side], reached, index[side], found, steps);
  }
  if (steps.left < 0) return null;
  return [...found].toSorted((x, y) => x - y).map((i) => strip(edits[i]));
}

/** The edits upstream of a cell, and why none were looked for when they were not. */
export interface DriversResult {
  drivers: DriverRef[];
  /** TRACE_SKIPPED or TRACE_INCOMPLETE when the cell was not traced; `drivers` is then empty */
  notice?: string;
}

/**
 * The edits upstream of a cell. `at` is the cell in the new workbook and/or
 * the old one (deletions are traced in the old one). Without looking when
 * the workbooks are beyond the formula budget (TRACE_SKIPPED), and stopping
 * when the cell depends on too much (TRACE_INCOMPLETE).
 */
export function driversOfDetailed(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: Driver[],
  at: { after?: Pos | null; before?: Pos | null },
): DriversResult {
  const skipped = traceNotice(before, after);
  if (skipped) return { drivers: [], notice: skipped };
  const drivers = driversWithin(graphsOf(before, after), edits, at, newSteps());
  return drivers ? { drivers } : { drivers: [], notice: TRACE_INCOMPLETE };
}

/**
 * The edits upstream of a cell. `at` is the cell in the new workbook and/or
 * the old one (deletions are traced in the old one). Empty when the cell was
 * not traced: `driversOfDetailed` says why.
 */
export function driversOf(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: Driver[],
  at: { after?: Pos | null; before?: Pos | null },
): DriverRef[] {
  return driversOfDetailed(before, after, edits, at).drivers;
}

export interface TracedOutput {
  id: number;
  before: Pos | null;
  after: Pos | null;
}

/** The drivers of outputs, and why some were not traced. */
export interface TracedOutputs {
  /** by output id; an output missing from the map was not traced, one mapped to [] has no edit upstream */
  drivers: Map<number, DriverRef[]>;
  /** TRACE_SKIPPED (none traced) or TRACE_INCOMPLETE (some not), when an output is missing */
  notice?: string;
}

/**
 * For each output: the edits of `diff` upstream of it. None are traced when
 * the workbooks are beyond the formula budget; outputs are traced in order
 * until TRACE_STEPS run out, and the rest are left out.
 */
export function traceOutputsDetailed(
  before: WorkbookModel,
  after: WorkbookModel,
  diff: WorkbookDiff,
  outputs: TracedOutput[],
): TracedOutputs {
  const drivers = new Map<number, DriverRef[]>();
  const skipped = traceNotice(before, after);
  if (skipped) return outputs.length ? { drivers, notice: skipped } : { drivers };
  const edits = editsOf(before, after, diff);
  const graphs = graphsOf(before, after);
  const steps = newSteps();
  for (const output of outputs) {
    const found = driversWithin(graphs, edits, output, steps);
    if (!found) return { drivers, notice: TRACE_INCOMPLETE };
    drivers.set(output.id, found);
  }
  return { drivers };
}

/**
 * For each output: the edits of `diff` upstream of it. An output missing
 * from the map was not traced (`traceOutputsDetailed` says why); one mapped
 * to [] has no edit upstream.
 */
export function traceOutputs(
  before: WorkbookModel,
  after: WorkbookModel,
  diff: WorkbookDiff,
  outputs: TracedOutput[],
): Map<number, DriverRef[]> {
  return traceOutputsDetailed(before, after, diff, outputs).drivers;
}

/** The outputs some edited cells feed, and why some were not looked at. */
export interface OutputsFed {
  labels: string[];
  /** TRACE_SKIPPED (no output looked at) or TRACE_INCOMPLETE (only those before `labels` ran out) */
  notice?: string;
}

/** Whether the last trace of `graph` reached one of `cells`. */
function feeds(graph: RefGraph, cells: Pos[], steps: Steps): boolean {
  steps.left -= cells.length;
  return cells.some((pos) => {
    const id = graph.idOf(keyOf(pos));
    return id !== undefined && graph.reached(id);
  });
}

/**
 * The outputs that a set of edited cells feeds (positions in the new
 * workbook, or the old one for deletions). Without looking when the
 * workbooks are beyond the formula budget; outputs are looked at in order
 * until TRACE_STEPS run out.
 */
export function outputsFedDetailed(
  before: WorkbookModel,
  after: WorkbookModel,
  cells: { after?: Pos[]; before?: Pos[] },
  outputs: Array<TracedOutput & { label: string }>,
): OutputsFed {
  const labels: string[] = [];
  const skipped = traceNotice(before, after);
  if (skipped) return outputs.length ? { labels, notice: skipped } : { labels };
  const graphs = graphsOf(before, after);
  const steps = newSteps();
  for (const output of outputs) {
    let fed = false;
    for (const side of ['after', 'before'] as const) {
      const pos = output[side];
      if (fed || !pos) continue;
      if (!graphs[side].upstream(keyOf(pos), steps)) return { labels, notice: TRACE_INCOMPLETE };
      fed = feeds(graphs[side], cells[side] ?? [], steps);
    }
    if (steps.left < 0) return { labels, notice: TRACE_INCOMPLETE };
    if (fed) labels.push(output.label);
  }
  return { labels };
}

/**
 * The outputs that a set of edited cells feeds (positions in the new
 * workbook, or the old one for deletions). Empty when the workbooks are
 * beyond the formula budget, and only the first outputs found when the
 * cells traced ran out of steps: `outputsFedDetailed` says which.
 */
export function outputsFed(
  before: WorkbookModel,
  after: WorkbookModel,
  cells: { after?: Pos[]; before?: Pos[] },
  outputs: Array<TracedOutput & { label: string }>,
): string[] {
  return outputsFedDetailed(before, after, cells, outputs).labels;
}
