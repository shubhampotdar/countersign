/**
 * Dependency cones: which cells a change can affect through formulas.
 * Used to warn when two non-overlapping changes still interact: one side's
 * change feeds a cell the other side changed, or both feed the same key
 * output, so the merged numbers are something neither side saw.
 */
import { toA1 } from './a1';
import { referencedCells } from './formula';
import { rowLabel } from './labels';
import { positionKey, type Pos, type WorkbookModel } from './types';

/** At most this many interactions are reported: a long list would bury the first ones. */
const MAX_INTERACTIONS = 12;

/** The key of a cell in the maps below (`sheet|r|c`, sheet lower-cased). */
export function posKey(pos: Pos): string {
  return positionKey(pos.sheet, pos.r, pos.c);
}

/** For every referenced cell, the formula cells that refer to it directly. */
export function dependents(model: WorkbookModel): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const sheet of model.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      const self = positionKey(sheet.name, cell.r, cell.c);
      for (const ref of referencedCells(cell.formula, sheet.name)) {
        const key = posKey(ref);
        const list = out.get(key);
        if (list) list.push(self);
        else out.set(key, [self]);
      }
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

/** Changes on one side that feed, through formulas, a cell the other side changed. */
export function findInteractions(
  model: WorkbookModel,
  changed: { main: Pos[]; branch: Pos[] },
  limit = MAX_INTERACTIONS,
): Interaction[] {
  const deps = dependents(model);
  const out: Interaction[] = [];
  const directions: Array<[Side, Side]> = [
    ['main', 'branch'],
    ['branch', 'main'],
  ];
  for (const [side, other] of directions) {
    const otherChanged = new Map(changed[other].map((pos) => [posKey(pos), pos]));
    for (const pos of changed[side]) {
      for (const key of cone(deps, [pos])) {
        const fed = otherChanged.get(key);
        if (fed) out.push({ from: describe(model, side, pos), to: describe(model, other, fed) });
        if (out.length >= limit) return out;
      }
    }
  }
  return out;
}
