/**
 * Dependency cones: which cells a change can affect through formulas.
 * Used to warn when two non-overlapping changes still interact: one side's
 * change feeds a cell the other side changed, or both feed the same key
 * output, so the merged numbers are something neither side saw.
 *
 * A workbook whose formulas reference more cells than the formula budget
 * allows (formula.ts) is not traced: `dependents` and `findInteractions`
 * return nothing without looking, and `traceNotice(model)` says why.
 */
import { MAX_COL, MAX_ROW, toA1 } from './a1';
import { sheetsByName, traceNotice, tracesBeyondBudget, usedExtent } from './formula';
import { FedIndex, FormulaReader, reach, type Area } from './reads';
import { rowLabel } from './labels';
import {
  positionKey,
  type CellModel,
  type Pos,
  type SheetModel,
  type WorkbookModel,
} from './types';

/**
 * Follows what a formula reads (reads.ts, the one reading of a formula): its
 * references, what each defined name it uses reads (names within names
 * included), a table's columns, a 3-D reference's sheets; whole columns and
 * rows within the used size of their sheet. A formula whose reads cannot be
 * told (INDIRECT of a computed address, OFFSET) is not followed.
 */
export function referencedKeys(
  model: WorkbookModel,
  sheets: Map<string, SheetModel>,
): (formula: string, ownSheet: string, visit: (key: string) => void) => void {
  const reader = new FormulaReader(model);
  return (formula, ownSheet, visit) => {
    const reading = reader.read(ownSheet, formula);
    if (!reading) return;
    for (const area of reading.areas) {
      const sheet = sheets.get(area.sheet);
      if (!sheet) continue;
      const extent = usedExtent(sheet);
      // past the used size of its sheet a range holds no formula and nothing a side changed:
      // cut there, a whole column or row and a range written out alike
      const r2 = Math.min(area.r2, extent.rowCount, MAX_ROW);
      const c2 = Math.min(area.c2, extent.colCount, MAX_COL);
      const prefix = `${area.sheet}|`;
      for (let r = area.r1; r <= r2; r++) {
        const row = `${prefix}${r}|`;
        for (let c = area.c1; c <= c2; c++) visit(row + c);
      }
    }
  };
}

/** At most this many interactions are reported: a long list would bury the first ones. */
const MAX_INTERACTIONS = 12;

/** The key of a cell in the maps below (`sheet|r|c`, sheet lower-cased). */
export function posKey(pos: Pos): string {
  return positionKey(pos.sheet, pos.r, pos.c);
}

/**
 * For every referenced cell, the formula cells that refer to it directly;
 * with `notice`, the sentence to show, when the workbook is beyond the
 * formula budget and the map is empty without looking.
 */
export function dependentsTraced(model: WorkbookModel): {
  deps: Map<string, string[]>;
  notice?: string;
} {
  const notice = traceNotice(model);
  return notice ? { deps: new Map(), notice } : { deps: dependents(model) };
}

/**
 * For every referenced cell, the formula cells that refer to it directly.
 * Empty, without looking, when the workbook is beyond the formula budget:
 * call `dependentsTraced` to get the notice saying so with the map.
 */
export function dependents(model: WorkbookModel): Map<string, string[]> {
  const out = new Map<string, string[]>();
  if (tracesBeyondBudget(model)) return out;
  const sheets = sheetsByName(model);
  const references = referencedKeys(model, sheets);
  for (const sheet of model.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      const self = positionKey(sheet.name, cell.r, cell.c);
      references(cell.formula, sheet.name, (key) => {
        const list = out.get(key);
        if (list) list.push(self);
        else out.set(key, [self]);
      });
    }
  }
  return out;
}

/** Every cell downstream of the starting cells (not including them). */
export function cone(deps: Map<string, string[]>, starts: Pos[]): Set<string> {
  const seen = new Set<string>();
  const queue = starts.map((start) => posKey(start));
  for (let current = queue.pop(); current !== undefined; current = queue.pop()) {
    for (const dependent of deps.get(current) ?? []) {
      if (seen.has(dependent)) continue;
      seen.add(dependent);
      queue.push(dependent);
    }
  }
  return seen;
}

type Side = 'main' | 'branch';

export interface Interaction {
  /** the cell one side changed */
  from: { side: Side; sheet: string; addr: string; label?: string };
  /** a cell the other side changed that the first one feeds */
  to: { side: Side; sheet: string; addr: string; label?: string };
}

function describe(model: WorkbookModel, side: Side, pos: Pos): Interaction['from'] {
  const sheet = model.sheets.find((candidate) => candidate.name === pos.sheet);
  return {
    side,
    sheet: pos.sheet,
    addr: toA1(pos.r, pos.c),
    label: sheet ? rowLabel(sheet, pos.r, pos.c) : undefined,
  };
}

/** A workbook's formula cells, by `positionKey`, and an index to find those an area holds. */
interface Formulas {
  at: Map<string, { sheet: string; cell: CellModel & { formula: string } }>;
  index: FedIndex;
}

function formulasOf(model: WorkbookModel): Formulas {
  const at: Formulas['at'] = new Map();
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells))
      if (cell.formula)
        at.set(positionKey(sheet.name, cell.r, cell.c), {
          sheet: sheet.name,
          cell: { ...cell, formula: cell.formula },
        });
  return { at, index: new FedIndex(at.keys()) };
}

/**
 * The areas read by the targets' formulas and by every formula in those
 * areas, to a fixed point: a cell in one of them feeds a target through
 * one formula or more. The formulas an area holds are found from an index
 * of the formula cells; no area is expanded into its cells. A formula whose
 * reads cannot be told is not followed.
 */
function upstreamAreas(reader: FormulaReader, formulas: Formulas, targets: Pos[]): Area[] {
  const areas = new Map<string, Area>();
  const seen = new Set(targets.map((target) => posKey(target)));
  const stack = [...seen];
  for (let key = stack.pop(); key !== undefined; key = stack.pop()) {
    const at = formulas.at.get(key);
    const reading = at ? reader.read(at.sheet, at.cell.formula, at.cell) : null;
    for (const area of reading?.areas ?? []) {
      const id = `${area.sheet}|${area.r1}|${area.c1}|${area.r2}|${area.c2}`;
      if (areas.has(id)) continue;
      areas.set(id, area);
      formulas.index.each(area, (inner) => {
        if (seen.has(inner)) return;
        seen.add(inner);
        stack.push(inner);
      });
    }
  }
  return [...areas.values()];
}

/**
 * Pairs (index into `starts`, index into `targets`) where the first feeds
 * the second, at most `limit`, ordered by start and then by target. One
 * pass backwards from all the targets finds the starts that feed any of
 * them, testing the starts against the areas read (no range is expanded
 * into its cells: the ninth review found the cells of whole columns read by
 * a few thousand formulas cost more than the formula budget); only those
 * are followed forwards, each yielding a pair, so at most `limit` are.
 */
function feedingPairs(
  model: WorkbookModel,
  reader: FormulaReader,
  formulas: Formulas,
  starts: Pos[],
  targets: Pos[],
  limit: number,
): Array<[number, number]> {
  const pairs: Array<[number, number]> = [];
  if (limit <= 0 || !starts.length || !targets.length) return pairs;
  const startIndex = new FedIndex(starts.map((start) => posKey(start)));
  const feeding = new Set<string>();
  for (const area of upstreamAreas(reader, formulas, targets))
    startIndex.each(area, (key) => feeding.add(key));
  for (let i = 0; i < starts.length && pairs.length < limit; i++) {
    const from = posKey(starts[i]);
    if (!feeding.has(from)) continue;
    const fed = reach(model, [starts[i]], undefined, reader);
    for (let j = 0; j < targets.length && pairs.length < limit; j++) {
      const to = posKey(targets[j]);
      if (to !== from && fed.has(to)) pairs.push([i, j]);
    }
  }
  return pairs;
}

/**
 * Changes on one side that feed, through formulas, a cell the other side
 * changed. Found from the areas formulas read, without expanding them, so
 * the formula budget does not stop it.
 */
export function findInteractions(
  model: WorkbookModel,
  changed: { main: Pos[]; branch: Pos[] },
  limit = MAX_INTERACTIONS,
): Interaction[] {
  const reader = new FormulaReader(model);
  const formulas = formulasOf(model);
  const out: Interaction[] = [];
  const directions: Array<[Side, Side]> = [
    ['main', 'branch'],
    ['branch', 'main'],
  ];
  for (const [side, other] of directions) {
    const starts = changed[side];
    const targets = changed[other];
    for (const [i, j] of feedingPairs(model, reader, formulas, starts, targets, limit - out.length))
      out.push({ from: describe(model, side, starts[i]), to: describe(model, other, targets[j]) });
    if (out.length >= limit) return out;
  }
  return out;
}
