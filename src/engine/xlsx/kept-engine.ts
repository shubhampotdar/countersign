/**
 * Calculation engines kept between uses, updated rather than rebuilt (E3).
 *
 * Building a HyperFormula instance costs about 12 ms whatever it holds:
 * Chevrotain analyses the formula grammar and the function registry is filled
 * for each instance. A recalculation built two or three (each version it
 * calibrates against, the model, and an empty one to count the work), so on a
 * small workbook building engines was 80% of the time, and on a large one
 * every edit built its whole dependency graph again, twice.
 *
 * Here one engine is kept for each use (the calculation, the work count, the
 * text probe) and date system. Given a workbook, it is updated to hold it:
 * where it holds the same sheets, only the rows that differ are written
 * (each row known by a hash of what it holds, so no copy of the grid is
 * kept), and HyperFormula recomputes what they feed through its dependency
 * graph. A formula calling a function for which that graph was not shown
 * complete (graph-trust.ts: FORMULATEXT, ISFORMULA, and any not tested) is
 * written again on every update, so it is recomputed as a fresh engine
 * would. Where the sheets differ, or most rows do, a small workbook is
 * reloaded into the same engine and a large one gets a fresh engine, built
 * whole as before (its address mappings chosen for its density).
 *
 * An engine in use is never given out twice: a second use while one is held
 * builds its own and destroys it after. An engine a use did not release
 * healthy (it threw) is destroyed. A large workbook is not kept past its
 * use: its memory is freed as a destroyed engine's was.
 */
import { HyperFormula, type ConfigParams, type RawCellContent } from 'hyperformula';
import { GRAPH_COMPLETE } from './graph-trust';

/** A sheet as the engine is given it: its name and its grid (recalc.ts `sheetGrid`). */
export type EngineSheet = readonly [name: string, grid: RawCellContent[][]];

/** What an engine is given: its sheets in order, and its defined names. */
export interface EngineContent {
  sheets: readonly EngineSheet[];
  /** a text that is the same exactly when the names given are */
  namesKey: string;
  /** gives the engine its names; called after the sheets are in */
  addNames(hf: HyperFormula): void;
}

/** Positions (cells and empty places in rows) past which a workbook is not kept after its use. */
const KEEP_POSITIONS = 200_000;

/** Positions up to which a workbook is reloaded into the kept engine rather than built fresh. */
const RELOAD_POSITIONS = 50_000;

/** The share of rows past which they are not written one by one. */
const MOST_ROWS = 0.5;

/**
 * Range cells read by the formulas of the rows written, past which an update
 * is not made: HyperFormula takes time in proportion to a range to take a
 * formula reading it out of its graph. 194 rows each holding a SUMPRODUCT
 * over two ranges of 20,000 rows took 37 seconds to write, against 1.2 to
 * build the engine afresh.
 */
const MOST_RANGE_CELLS = 400_000;

/** Rows a whole column or row reference is counted as, for MOST_RANGE_CELLS. */
const WHOLE_LINE = 100_000;

/** A sheet's rows: each one's hash and length, whether it holds a formula written on every update, and the range cells its formulas read. */
interface HeldRows {
  hashes: Float64Array;
  lengths: Uint32Array;
  retouch: Uint8Array;
  rangeCells: Float64Array;
}

/** What a kept engine holds, row by row. */
interface Held {
  names: string[];
  namesKey: string;
  rows: Map<string, HeldRows>;
  positions: number;
}

interface Kept {
  hf: HyperFormula;
  /** what it holds, or null when that is unknown (it must be reloaded whole) */
  held: Held | null;
  busy: boolean;
}

const kept = new Map<string, Kept>();

/** The engines given out and not yet released, with the kept one each is (none for one built for a single use). */
const out = new WeakMap<HyperFormula, { key: string; kept: Kept | null }>();

/** Off, every use builds its own engine and destroys it, as before E3: the tests compare the two. */
export const keeping = { on: true };

/** How the engines given out were made: read by tests. */
export const engineUpdates = {
  built: 0,
  reloaded: 0,
  updated: 0,
  rowsWritten: 0,
  fellBack: 0,
  /** updates set aside for a fresh build: they reached a sheet where a formula spills */
  spillRebuilt: 0,
};

/**
 * Whether the engine holds a formula whose results spill (an array: TRANSPOSE,
 * SORT, A1:A3*2) on one of `sheets`. HyperFormula's spills come out short
 * when cells they read or cover are written one by one (the twenty-first
 * review: random updates, g03 and g04), so an update that reaches such a
 * sheet is not relied on: the content goes to an engine built fresh.
 */
function spillsOn(hf: HyperFormula, sheets: ReadonlySet<number>): boolean {
  const graph = (
    hf as unknown as {
      dependencyGraph?: { arrayMapping?: { arrayMapping?: Map<string, unknown> } };
    }
  ).dependencyGraph;
  const arrays = graph?.arrayMapping?.arrayMapping;
  // not knowable: as if it did
  if (!(arrays instanceof Map)) return true;
  for (const vertex of arrays.values()) {
    const start = (vertex as { getRange?: () => { start: { sheet: number } } }).getRange?.().start;
    if (!start || sheets.has(start.sheet)) return true;
  }
  return false;
}

/**
 * An engine holding `content`, made with `config`: the kept one for `key`
 * updated, or a new one. Release it with `releaseEngine`.
 */
export function engineHolding(
  key: string,
  config: Partial<ConfigParams>,
  content: EngineContent,
): HyperFormula {
  const entry = kept.get(key);
  if (entry?.busy || !keeping.on) {
    // held by a use still running (or keeping is off): one of its own, not kept
    const hf = buildWhole(config, content);
    out.set(hf, { key, kept: null });
    return hf;
  }
  const fresh = heldOf(content);
  const held = entry?.held ?? null;
  const delta = entry && held ? rowsToWrite(held, fresh) : null;
  let hf: HyperFormula;
  try {
    if (entry && delta) {
      hf = entry.hf;
      update(hf, content, delta, held as Held);
      const touched = new Set([...delta.keys()].map((name) => sheetIdOf(hf, name)));
      if (delta.size && spillsOn(hf, touched)) {
        kept.delete(key);
        entry.hf.destroy();
        engineUpdates.spillRebuilt++;
        hf = buildWhole(config, content);
      } else engineUpdates.updated++;
    } else if (entry && fresh.positions <= RELOAD_POSITIONS) {
      hf = entry.hf;
      reload(hf, content);
      engineUpdates.reloaded++;
    } else {
      if (entry) {
        kept.delete(key);
        entry.hf.destroy();
      }
      hf = buildWhole(config, content);
    }
  } catch (error) {
    // what it holds is not known: it is not kept, and the content goes to an engine of its own,
    // built as if none were kept (the twentieth review, must 2: never a refusal a fresh engine
    // would not give)
    if (!entry) throw error;
    if (kept.get(key) === entry) kept.delete(key);
    entry.hf.destroy();
    engineUpdates.fellBack++;
    hf = buildWhole(config, content);
  }
  const now: Kept = entry && entry.hf === hf ? entry : { hf, held: null, busy: false };
  now.busy = true;
  now.held = fresh;
  kept.set(key, now);
  out.set(hf, { key, kept: now });
  return hf;
}

/**
 * Gives an engine back. `healthy` false (the use threw): it is destroyed, as
 * its state is not known. A large workbook's engine is destroyed too, so its
 * memory is not held between uses, unless `keepLarge` says another use of
 * the same workbook follows.
 */
export function releaseEngine(
  hf: HyperFormula,
  healthy: boolean,
  /** a use of the same workbook follows at once (calibration, then the model): kept however large */
  keepLarge = false,
): void {
  const given = out.get(hf);
  out.delete(hf);
  if (!given?.kept) {
    hf.destroy();
    return;
  }
  const entry = given.kept;
  entry.busy = false;
  if (!healthy || (!keepLarge && (entry.held?.positions ?? Infinity) > KEEP_POSITIONS)) {
    hf.destroy();
    if (kept.get(given.key) === entry) kept.delete(given.key);
  }
}

/** Destroys every kept engine (tests; and a process freeing memory). */
export function dropKeptEngines(): void {
  for (const entry of kept.values()) if (!entry.busy) entry.hf.destroy();
  kept.clear();
}

function buildWhole(config: Partial<ConfigParams>, content: EngineContent): HyperFormula {
  engineUpdates.built++;
  const sheets: Record<string, RawCellContent[][]> = {};
  for (const [name, grid] of content.sheets) sheets[name] = grid;
  const hf = HyperFormula.buildFromSheets(sheets, { ...config, undoLimit: 0 });
  content.addNames(hf);
  return hf;
}

/** Empties the engine and gives it the content, sheets in order: its configuration and parser kept. */
function reload(hf: HyperFormula, content: EngineContent): void {
  hf.suspendEvaluation();
  try {
    removeNames(hf);
    for (const name of hf.getSheetNames()) hf.removeSheet(sheetIdOf(hf, name));
    for (const [name, grid] of content.sheets) {
      hf.addSheet(name);
      hf.setSheetContent(sheetIdOf(hf, name), grid);
    }
  } finally {
    hf.resumeEvaluation();
  }
  content.addNames(hf);
}

/**
 * Removes every name, each sheet's by the sheet's id. The serialized form's
 * scope is the sheet's place among the sheets, not its id: after a reload
 * the two differ, a name was removed from a sheet the engine did not have,
 * and the call threw (the twentieth review, must 2).
 */
function removeNames(hf: HyperFormula): void {
  for (const name of hf.getSheetNames()) {
    const id = sheetIdOf(hf, name);
    for (const named of hf.listNamedExpressions(id)) hf.removeNamedExpression(named, id);
  }
  for (const named of hf.listNamedExpressions()) hf.removeNamedExpression(named);
}

const sheetIdOf = (hf: HyperFormula, name: string): number => {
  const id = hf.getSheetId(name);
  if (id === undefined) throw new Error(`The calculation engine has no sheet “${name}”`);
  return id;
};

/** The rows to write to go from `held` to `content`, by sheet; null when it is not an update. */
function rowsToWrite(held: Held, now: Held): Map<string, number[]> | null {
  // the same sheets in the same order, and the same names: otherwise reloaded or built
  if (held.namesKey !== now.namesKey) return null;
  if (held.names.length !== now.names.length) return null;
  for (const [i, name] of now.names.entries()) if (held.names[i] !== name) return null;
  const rows = new Map<string, number[]>();
  let written = 0;
  let total = 0;
  let rangeCells = 0;
  for (const name of now.names) {
    const before = held.rows.get(name);
    const after = now.rows.get(name);
    if (!before || !after) return null;
    const changed: number[] = [];
    const height = Math.max(after.hashes.length, before.hashes.length);
    for (let r = 0; r < height; r++) {
      const was = r < before.hashes.length ? before.hashes[r] : EMPTY_ROW;
      const is = r < after.hashes.length ? after.hashes[r] : EMPTY_ROW;
      if (is !== was || (r < after.retouch.length && after.retouch[r])) {
        changed.push(r);
        rangeCells +=
          (r < before.rangeCells.length ? before.rangeCells[r] : 0) +
          (r < after.rangeCells.length ? after.rangeCells[r] : 0);
      }
    }
    total += height;
    written += changed.length;
    if (changed.length) rows.set(name, changed);
  }
  if (total > 0 && written > MOST_ROWS * total && written > 64) return null;
  if (rangeCells > MOST_RANGE_CELLS) return null;
  return rows;
}

/** Writes the rows that changed, each as long as the longer of what it held and holds. */
function update(
  hf: HyperFormula,
  content: EngineContent,
  delta: Map<string, number[]>,
  held: Held,
): void {
  if (!delta.size) return;
  hf.suspendEvaluation();
  try {
    for (const [name, grid] of content.sheets) {
      const rows = delta.get(name);
      if (!rows) continue;
      const id = sheetIdOf(hf, name);
      const before = held.rows.get(name);
      for (const r of rows) {
        const row = grid[r] ?? [];
        const was = before && r < before.lengths.length ? before.lengths[r] : 0;
        const values: RawCellContent[] =
          row.length >= was
            ? row
            : [...row, ...Array.from({ length: was - row.length }, () => null)];
        if (!values.length) continue;
        hf.setCellContents({ sheet: id, row: r, col: 0 }, [values]);
        engineUpdates.rowsWritten++;
      }
    }
  } finally {
    hf.resumeEvaluation();
  }
}

/** What the content is, row by row: each row's hash, length, and whether it is written on every update. */
function heldOf(content: EngineContent): Held {
  const rows = new Map<string, HeldRows>();
  let positions = 0;
  for (const [name, grid] of content.sheets) {
    const hashes = new Float64Array(grid.length);
    const lengths = new Uint32Array(grid.length);
    const retouch = new Uint8Array(grid.length);
    const rangeCells = new Float64Array(grid.length);
    for (const [r, row] of grid.entries()) {
      hashes[r] = rowHash(row);
      lengths[r] = row.length;
      if (retouched(row)) retouch[r] = 1;
      rangeCells[r] = rangeCellsOf(row);
      positions += row.length + 1;
    }
    rows.set(name, { hashes, lengths, retouch, rangeCells });
  }
  return {
    names: content.sheets.map(([name]) => name),
    namesKey: content.namesKey,
    rows,
    positions,
  };
}

const EMPTY_ROW = 0;

/** A range reference A1:B2 (the sheet and $ signs aside), a whole column A:B, or a whole row 1:2. */
const RANGE_REF =
  /\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)|(?<![A-Z0-9_.])\$?([A-Z]{1,3}):\$?([A-Z]{1,3})(?![A-Z0-9_(])|(?<![A-Z0-9_.$])\$?(\d+):\$?(\d+)(?![\d.])/gi;

const columnOf = (letters: string): number => {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
};

/** About how many cells the ranges in a row's formulas cover (MOST_RANGE_CELLS). */
function rangeCellsOf(row: readonly RawCellContent[]): number {
  let cells = 0;
  for (const value of row) {
    if (typeof value !== 'string' || value[0] !== '=' || !value.includes(':')) continue;
    for (const m of value.replace(/"(?:[^"]|"")*"/g, '').matchAll(RANGE_REF)) {
      if (m[1])
        cells +=
          (Math.abs(Number(m[4]) - Number(m[2])) + 1) *
          (Math.abs(columnOf(m[3]) - columnOf(m[1])) + 1);
      else if (m[5]) cells += WHOLE_LINE * (Math.abs(columnOf(m[6]) - columnOf(m[5])) + 1);
      else cells += WHOLE_LINE * (Math.abs(Number(m[8]) - Number(m[7])) + 1);
    }
  }
  return cells;
}

/**
 * A hash of what a row holds, 53 bits from two 32-bit FNV-1a hashes seeded
 * apart; each value tagged with its kind (1 and "1" and TRUE differ). An
 * empty row, or one of empty places only, hashes to EMPTY_ROW.
 */
function rowHash(row: readonly RawCellContent[]): number {
  let a = 0x811c9dc5;
  let b = 0x01000193 ^ 0x5bd1e995;
  let any = false;
  const mix = (code: number): void => {
    a = Math.imul(a ^ code, 0x01000193);
    b = Math.imul(b ^ code, 0x5bd1e995);
    b ^= b >>> 15;
  };
  for (let c = 0; c < row.length; c++) {
    const value = row[c];
    if (value === null || value === undefined) continue;
    any = true;
    // the column, then the kind, then the value
    mix(c & 0xffff);
    mix(c >>> 16);
    const text =
      typeof value === 'number'
        ? (mix(1), String(value))
        : typeof value === 'boolean'
          ? (mix(2), value ? '1' : '0')
          : (mix(3), String(value));
    for (let i = 0; i < text.length; i++) mix(text.charCodeAt(i));
    mix(0xffff);
  }
  if (!any) return EMPTY_ROW;
  // never EMPTY_ROW for a row holding something
  return (a >>> 0) * 0x200000 + (b >>> 11) + 1;
}

/** HyperFormula's functions for which its dependency graph was not shown complete. */
let untrusted: RegExp | null | undefined;

/** Whether a row holds a formula calling one of them: written again on every update. */
function retouched(row: readonly RawCellContent[]): boolean {
  if (untrusted === undefined) {
    const names = HyperFormula.getRegisteredFunctionNames('enGB').filter(
      (name) => !GRAPH_COMPLETE.has(name),
    );
    untrusted = names.length
      ? new RegExp(
          `(?:^|[^A-Za-z0-9_.])(?:${names.map((name) => name.replace(/\./g, '\\.')).join('|')})\\s*\\(`,
          'i',
        )
      : null;
  }
  if (!untrusted) return false;
  for (const value of row)
    if (typeof value === 'string' && value.startsWith('=') && untrusted.test(value)) return true;
  return false;
}
