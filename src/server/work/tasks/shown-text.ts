/** What a cell shows, for "Find in this sheet". */
import type { CellModel } from '../../../engine';

/** What a cell shows, as the grid shows it: its formatted text, or its value. */
export function shownText(cell: CellModel): string {
  if (cell.text !== undefined) return cell.text;
  const { value } = cell;
  if (value === null) return '';
  if (typeof value === 'object') return 'error' in value ? value.error : value.date;
  return String(value);
}
