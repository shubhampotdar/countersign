/** How a cell looks in the grid: its own formatting, and the diff's highlight on top of it. */
import type { CSSProperties } from 'react';
import type { CellChange, CellModel } from '../../../engine/browser';
import type { CellRange } from './addresses';

export function inRange(range: CellRange | null | undefined, r: number, c: number): boolean {
  if (!range) return false;
  return r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2;
}

/** Style-key parts: "b" bold, "i" italic, "cAARRGGBB" font colour, "fAARRGGBB" fill. */
const ARGB_PART_LENGTH = 9;
/** Plain black text is the default; writing it out would override the diff's own colours. */
const DEFAULT_FONT_PART = 'FF000000';

function isNumeric(cell: CellModel): boolean {
  const { value } = cell;
  return (
    typeof value === 'number' || (typeof value === 'object' && value !== null && 'date' in value)
  );
}

/** The cell's own formatting from its style key: class names for bold and italic, colours inline. */
export function styleOf(cell: CellModel | undefined): { cls: string; style: CSSProperties } {
  const style: CSSProperties = {};
  let cls = '';
  if (!cell) return { cls, style };
  if (isNumeric(cell)) cls += ' num';
  for (const part of (cell.styleKey ?? '').split('|')) {
    const isArgb = part.length === ARGB_PART_LENGTH;
    if (part === 'b') cls += ' b';
    else if (part === 'i') cls += ' i';
    else if (part.startsWith('c') && isArgb && part.slice(1) !== DEFAULT_FONT_PART) {
      // drop the alpha byte: "cFF1F2A44" → "#1F2A44"
      style.color = `#${part.slice(3)}`;
    } else if (part.startsWith('f') && isArgb) style.background = `#${part.slice(3)}`;
  }
  return { cls, style };
}

/**
 * A cell's own colours under the diff's highlights. A cell with its own fill
 * (a dark header, say) keeps fill and text colour inside a tinted inserted or
 * deleted row or column (the tint shows as an edge instead), and a highlighted
 * changed cell drops a text colour that was chosen for its own fill.
 */
export function cellStyle(
  style: CSSProperties,
  changed: boolean,
  tinted: boolean,
): CSSProperties | undefined {
  if (changed) return style.background ? undefined : { color: style.color };
  if (tinted) return style.background ? style : { color: style.color };
  return style;
}

/** The highlight class of a cell: edited in the editor, changed (by kind), dimmed by a filter, or none. */
export function changeClass(
  edited: string | undefined,
  change: CellChange | undefined,
  highlight: ((change: CellChange) => boolean) | undefined,
): string {
  if (edited !== undefined) return 'c-edited';
  if (!change) return '';
  if (highlight && !highlight(change)) return 'c-dim';
  if (change.hardcoded) return 'c-formula c-hard';
  return `c-${change.type}`;
}

/** Why a cell is marked not recalculated, on hover. */
export const STALE_REASON =
  'Not recalculated: this is the value Excel last stored. The app cannot compute this formula, so a change may have left it out of date.';

export function cellTitle(
  change: CellChange | undefined,
  cell: CellModel | undefined,
): string | undefined {
  if (cell?.stale) return cell.formula ? `${STALE_REASON}\n=${cell.formula}` : STALE_REASON;
  if (change?.before) {
    const formula = change.before.formula ? `  (=${change.before.formula})` : '';
    return `Before: ${change.before.text}${formula}`;
  }
  return cell?.formula ? `=${cell.formula}` : undefined;
}
