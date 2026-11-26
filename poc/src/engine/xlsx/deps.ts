/**
 * Dependency cones: which cells a change can affect through formulas.
 * Used to warn when two non-overlapping changes still interact (03a W1/W2):
 * one side's change feeds a cell the other side changed, or both feed the
 * same key output, so the merged numbers are something neither side saw.
 */
import { toA1 } from './a1';
import { rowLabel } from './diff';
import { referencedCells } from './formula';
import type { WorkbookModel } from './types';

export interface Pos { sheet: string; r: number; c: number }
const k = (p: Pos) => `${p.sheet.toLowerCase()}|${p.r}|${p.c}`;

export function dependents(model: WorkbookModel): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const s of model.sheets) {
    for (const cell of Object.values(s.cells)) {
      if (!cell.formula) continue;
      const me = k({ sheet: s.name, r: cell.r, c: cell.c });
      for (const ref of referencedCells(cell.formula, s.name, 20000)) {
        const key = k(ref);
        const list = out.get(key);
        if (list) list.push(me); else out.set(key, [me]);
      }
    }
  }
  return out;
}

/** Every cell downstream of the starting cells (not including them). */
export function cone(deps: Map<string, string[]>, starts: Pos[]): Set<string> {
  const seen = new Set<string>();
  const queue = starts.map(k);
  while (queue.length) {
    const x = queue.pop()!;
    for (const d of deps.get(x) ?? []) if (!seen.has(d)) { seen.add(d); queue.push(d); }
  }
  return seen;
}

export interface Interaction {
  /** the cell one side changed */
  from: { side: 'main' | 'branch'; sheet: string; addr: string; label?: string };
  /** a cell the other side changed that the first one feeds */
  to: { side: 'main' | 'branch'; sheet: string; addr: string; label?: string };
}

export function findInteractions(model: WorkbookModel, changed: { main: Pos[]; branch: Pos[] }, limit = 12): Interaction[] {
  const deps = dependents(model);
  const out: Interaction[] = [];
  const describe = (side: 'main' | 'branch', p: Pos) => {
    const s = model.sheets.find((x) => x.name === p.sheet);
    return { side, sheet: p.sheet, addr: toA1(p.r, p.c), label: s ? rowLabel(s, p.r, p.c) : undefined };
  };
  for (const [side, other] of [['main', 'branch'], ['branch', 'main']] as const) {
    const otherSet = new Map(changed[other].map((p) => [k(p), p]));
    for (const p of changed[side]) {
      const downstream = cone(deps, [p]);
      for (const key of downstream) {
        const q = otherSet.get(key);
        if (q) out.push({ from: describe(side, p), to: describe(other, q) });
        if (out.length >= limit) return out;
      }
    }
  }
  return out;
}

export { k as posKey };
