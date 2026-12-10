/**
 * Human labels for cells, rows and columns, read from the sheet itself the
 * way a person would: the row's line item on the left ("Interest rate"), the
 * column's bold header above ("Year 3"). Change lists, conflicts, checks and
 * self-check messages all name cells this way.
 *
 * Labels are found from the sheet's cells, never by walking its positions: a
 * sheet reaching XFD1048576 has 16,384 columns in a row and a million rows in
 * a column, and a diff or a merge asks for a label per change. Each sheet's
 * label cells are indexed once, on the first question about it; like
 * `orderedLinesOf` (types.ts), the sheet must not change after that, as
 * models read from a file never do.
 */
import { getCell, type CellModel, type SheetModel } from './types';

/** A text constant: what labels, titles and notes are made of. */
export function isTextCell(cell: CellModel | undefined): boolean {
  return !!cell && !cell.formula && typeof cell.value === 'string';
}

/** The label a row takes from this cell: its text, when it is a non-blank text constant. */
function rowLabelText(cell: CellModel): string | undefined {
  if (cell.formula || typeof cell.value !== 'string') return undefined;
  const text = cell.value.trim();
  return text || undefined;
}

/** The header a column takes from this cell: a bold constant, as displayed. */
function headerText(cell: CellModel): string | undefined {
  if (cell.formula || cell.value === null || cell.value === '') return undefined;
  if (!(cell.styleKey ?? '').split('|').includes('b')) return undefined;
  if (typeof cell.value === 'string') return cell.value.trim();
  if (typeof cell.value === 'number') return (cell.text ?? String(cell.value)).trim();
  return undefined;
}

/** A sheet's label cells. */
interface LabelIndex {
  /** each row's leftmost non-blank text constant */
  rowLabels: Map<number, { c: number; text: string }>;
  /** each column's header cells, by row */
  headers: Map<number, { rows: number[]; texts: string[] }>;
}

const indexes = new WeakMap<SheetModel, LabelIndex>();

function labelIndex(sheet: SheetModel): LabelIndex {
  let index = indexes.get(sheet);
  if (index) return index;
  index = { rowLabels: new Map(), headers: new Map() };
  const headerCells = new Map<number, Array<{ r: number; text: string }>>();
  for (const cell of Object.values(sheet.cells)) {
    const label = rowLabelText(cell);
    const first = index.rowLabels.get(cell.r);
    if (label !== undefined && (!first || cell.c < first.c))
      index.rowLabels.set(cell.r, { c: cell.c, text: label });
    const header = headerText(cell);
    if (header === undefined) continue;
    const list = headerCells.get(cell.c);
    if (list) list.push({ r: cell.r, text: header });
    else headerCells.set(cell.c, [{ r: cell.r, text: header }]);
  }
  for (const [c, list] of headerCells) {
    list.sort((x, y) => x.r - y.r);
    index.headers.set(c, { rows: list.map((h) => h.r), texts: list.map((h) => h.text) });
  }
  indexes.set(sheet, index);
  return index;
}

/** The first non-blank text constant in the row, left of `beforeCol` when given. */
export function rowLabel(sheet: SheetModel, r: number, beforeCol?: number): string | undefined {
  const lastCol = beforeCol ? beforeCol - 1 : sheet.colCount;
  const first = labelIndex(sheet).rowLabels.get(r);
  // column 1 is looked at even when nothing is left of the cell
  return first && first.c <= Math.max(lastCol, 1) ? first.text : undefined;
}

/** The nearest bold constant above row `beforeRow` (a header row), as displayed ("Year 3"). */
export function colLabel(sheet: SheetModel, c: number, beforeRow: number): string | undefined {
  const headers = labelIndex(sheet).headers.get(c);
  if (!headers) return undefined;
  // the last header row above beforeRow, by binary search
  let lo = 0;
  let hi = headers.rows.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (headers.rows[mid] < beforeRow) lo = mid + 1;
    else hi = mid;
  }
  return lo > 0 && headers.rows[lo - 1] >= 1 ? headers.texts[lo - 1] : undefined;
}

/** "Row label · Column label", or whichever of the two exists. */
export function cellLabel(sheet: SheetModel, r: number, c: number): string | undefined {
  const row = rowLabel(sheet, r, c);
  const own = getCell(sheet, r, c);
  // the cell is the row's label itself (a tenant name, a line item): no column header needed
  if (row && own && isTextCell(own) && String(own.value).trim() === row) return row;
  const col = colLabel(sheet, c, r);
  return joinLabels(row, col);
}

/** Two labels joined with a middle dot, unless one is missing or they say the same thing. */
export function joinLabels(row: string | undefined, col: string | undefined): string | undefined {
  if (row && col && row !== col) return `${row} · ${col}`;
  return row ?? col;
}
