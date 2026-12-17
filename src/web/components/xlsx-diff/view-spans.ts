/** The rows or columns of one version that a grid view covers. */
import type { AxisEntry } from '../../../engine/browser';
import type { Span } from './sheet-windows';

/**
 * The first and last numbers, on one side, of the lines from index `first` to `last` of an
 * aligned axis; null when none of them is that side's (all inserted, or all deleted).
 */
export function sideSpan(
  entries: AxisEntry[],
  [first, last]: [number, number],
  side: 'old' | 'new',
): Span | null {
  let from = Infinity;
  let to = -Infinity;
  for (let i = Math.max(0, first); i <= Math.min(last, entries.length - 1); i++) {
    const n = entries[i][side];
    if (n === null) continue;
    from = Math.min(from, n);
    to = Math.max(to, n);
  }
  return from === Infinity ? null : { from, to };
}
