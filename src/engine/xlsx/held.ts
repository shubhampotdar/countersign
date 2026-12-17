/**
 * Formulas the engine holds at the value Excel stored, as recalc.ts gives
 * them to HyperFormula and as the merge reads them (merge-cells.ts: their
 * stored value is part of what a side changed).
 */
import { toA1 } from './a1';
import type { CellModel } from './types';

/** A link to a cell of another workbook, alone: '[2]1.2 BUDGET'!N43. */
const LINKED_CELL = /^\s*(?:'\[\d+\](?:[^']|'')*'|\[\d+\][^!'"\s()]*)!\$?[A-Z]{1,3}\$?\d+\s*$/i;

/** A reference to one cell, alone, on a sheet named or not: FUEL!A1, 'My sheet'!$B$2, C3. */
const ONE_CELL = /^\s*(?:('(?:[^']|'')+'|[^!'"\s()]+)!)?\$?([A-Z]{1,3})\$?(\d+)\s*$/i;

/**
 * A formula whose value no edit can change, given to the engine as the value
 * Excel stored: a link to another workbook's cell (the engine has not the
 * workbook, and gives #REF!), or a reference to its own cell (Excel keeps the
 * value, the engine gives #CYCLE!). Before, each was computed wrong in
 * calibration, failed, and everything it fed was marked (E3: one real
 * workbook's 259 formulas, another's FUEL!A1 = FUEL!A1).
 */
export function heldAsStored(cell: CellModel, sheet: string): boolean {
  if (!cell.formula || cell.array || cell.value === null || cell.value === undefined) return false;
  if (LINKED_CELL.test(cell.formula)) return true;
  const one = ONE_CELL.exec(cell.formula);
  if (!one) return false;
  const named = one[1] ? one[1].replace(/^'|'$/g, '').replaceAll("''", "'") : sheet;
  return (
    named.toLowerCase() === sheet.toLowerCase() &&
    toA1(cell.r, cell.c) === `${one[2]}${one[3]}`.toUpperCase()
  );
}
