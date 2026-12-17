/**
 * How a sheet's rows were matched between the two versions (R3), as the engine reports it in
 * `SheetDiff.rowMatching`. Read defensively: the diff comes from the server, maybe saved before
 * the field, and one holding something else says nothing rather than something wrong.
 */
import type { SheetDiff } from '../../../engine/browser';

export interface RowMatching {
  /** 'content': rows paired by what they hold; 'position': some paired by place, past the work budget */
  by: 'content' | 'position';
  /** the earlier version's rows (1-based, sorted, once each) another matching reads differently */
  uncertain: number[];
}

function isRowNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value > 0;
}

export function rowMatchingOf(sheet: SheetDiff): RowMatching | null {
  // a sheet only one version has was matched with nothing
  if (sheet.status === 'added' || sheet.status === 'removed') return null;
  const field: unknown = sheet.rowMatching;
  if (typeof field !== 'object' || field === null) return null;
  const { by, uncertain } = field as { by?: unknown; uncertain?: unknown };
  if (by !== 'content' && by !== 'position') return null;
  if (!Array.isArray(uncertain) || !uncertain.every(isRowNumber)) return null;
  return { by, uncertain: [...new Set(uncertain)].toSorted((a, b) => a - b) };
}
