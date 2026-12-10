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
import { toA1 } from './a1';
import {
  forEachReferencedKey,
  formulaAtKey,
  sheetsByName,
  traceNotice,
  tracesBeyondBudget,
} from './formula';
import { rowLabel } from './labels';
import {
  positionKey,
  type DefinedNameModel,
  type Pos,
  type SheetModel,
  type WorkbookModel,
} from './types';

/** Text in double quotes, and a name as a formula writes it, possibly after its sheet. */
const QUOTED = /"(?:[^"]|"")*"/g;
const NAME_USE = /(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?([A-Za-z_\\][\w.\\?]*)(?![\w.(!])/g;

/**
 * Follows a formula's references and, through each defined name it uses (the
 * sheet's own name first, then the workbook's), the references of the name's
 * formula too, names within names included. Without this a change feeding a
 * formula only through a name would not be seen to feed it.
 */
export function referencedKeys(
  model: WorkbookModel,
  sheets: Map<string, SheetModel>,
): (formula: string, ownSheet: string, visit: (key: string) => void) => void {
  const names = new Map<string, DefinedNameModel[]>();
  for (const name of model.names ?? []) {
    if (name.name.startsWith('_xlnm.')) continue;
    const key = name.name.toLowerCase();
    names.set(key, [...(names.get(key) ?? []), name]);
  }
  const follow = (
    formula: string,
    ownSheet: string,
    visit: (key: string) => void,
    seen: Set<DefinedNameModel>,
  ): void => {
    forEachReferencedKey(formula, ownSheet, sheets, visit);
    if (!names.size) return;
    for (const match of formula.replace(QUOTED, '""').matchAll(NAME_USE)) {
      const candidates = names.get(match[3].toLowerCase());
      if (!candidates) continue;
      const scope = (match[1]?.replace(/''/g, "'") ?? match[2] ?? ownSheet).toLowerCase();
      const qualified = match[1] !== undefined || match[2] !== undefined;
      const name =
        candidates.find((one) => one.scope?.toLowerCase() === scope) ??
        (qualified ? undefined : candidates.find((one) => one.scope === undefined));
      if (!name || seen.has(name)) continue;
      seen.add(name);
      follow(name.formula, name.scope ?? ownSheet, visit, seen);
    }
  };
  return (formula, ownSheet, visit) => follow(formula, ownSheet, visit, new Set());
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

/**
 * The keys of every cell from which a formula path of one step or more
 * leads to one of `targets`: the cells upstream of them, the targets
 * themselves only when they feed one another. One pass, following each
 * formula’s references once.
 */
function strictlyUpstream(model: WorkbookModel, targets: Pos[]): Set<string> {
  const sheets = sheetsByName(model);
  const references = referencedKeys(model, sheets);
  const seen = new Set<string>();
  const stack: string[] = [];
  const visit = (key: string): void => {
    if (seen.has(key)) return;
    seen.add(key);
    stack.push(key);
  };
  const expand = (key: string): void => {
    const at = formulaAtKey(sheets, key);
    if (at) references(at.formula, at.sheet, visit);
  };
  for (const target of targets) expand(posKey(target));
  for (let current = stack.pop(); current !== undefined; current = stack.pop()) expand(current);
  return seen;
}

/**
 * Pairs (index into `starts`, index into `targets`) where the first feeds
 * the second, at most `limit`, ordered by start and then by target. One
 * pass backwards from all the targets finds the starts that feed any of
 * them; only those are followed forwards, each yielding a pair, so at most
 * `limit` are. The work is a few passes over the formulas’ references,
 * never one per changed cell.
 */
function feedingPairs(
  model: WorkbookModel,
  deps: Map<string, string[]>,
  starts: Pos[],
  targets: Pos[],
  limit: number,
): Array<[number, number]> {
  const pairs: Array<[number, number]> = [];
  if (limit <= 0 || !starts.length || !targets.length) return pairs;
  const feeding = strictlyUpstream(model, targets);
  for (let i = 0; i < starts.length && pairs.length < limit; i++) {
    if (!feeding.has(posKey(starts[i]))) continue;
    const reach = cone(deps, [starts[i]]);
    for (let j = 0; j < targets.length && pairs.length < limit; j++)
      if (reach.has(posKey(targets[j]))) pairs.push([i, j]);
  }
  return pairs;
}

/**
 * Changes on one side that feed, through formulas, a cell the other side
 * changed. Empty, without looking, when the workbook is beyond the formula
 * budget (`traceNotice(model)` then says so).
 */
export function findInteractions(
  model: WorkbookModel,
  changed: { main: Pos[]; branch: Pos[] },
  limit = MAX_INTERACTIONS,
): Interaction[] {
  if (tracesBeyondBudget(model)) return [];
  const deps = dependents(model);
  const out: Interaction[] = [];
  const directions: Array<[Side, Side]> = [
    ['main', 'branch'],
    ['branch', 'main'],
  ];
  for (const [side, other] of directions) {
    const starts = changed[side];
    const targets = changed[other];
    for (const [i, j] of feedingPairs(model, deps, starts, targets, limit - out.length))
      out.push({ from: describe(model, side, starts[i]), to: describe(model, other, targets[j]) });
    if (out.length >= limit) return out;
  }
  return out;
}
