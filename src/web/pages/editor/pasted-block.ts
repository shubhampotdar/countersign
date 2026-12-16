/**
 * A block copied from a spreadsheet arrives as text: cells split by tabs, rows by line ends. Put in
 * the formula bar as it is, it would land in one cell as tab text, so it is spread across the cells
 * from the selected one, as Excel spreads it, or refused, with why, when it would go past the
 * sheet's edge (the editor cannot add rows or columns by pasting).
 */
import { a1, cellKey, colLetters } from '../../components/sheet-grid/addresses';

/** Cell inputs by key ("r:c") for one sheet. */
type SheetTyped = Readonly<Record<string, string>>;

export type PastedBlock =
  { kind: 'spread'; cells: SheetTyped; said: string } | { kind: 'refused'; said: string };

/** The rows and cells of pasted text, or null for text that is a single value. */
export function blockOf(text: string): string[][] | null {
  if (!/[\t\r\n]/.test(text)) return null;
  // a copied block ends with a line end; that is not an empty row
  const rows = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n');
  const block = rows.map((row) => row.split('\t'));
  return block.length === 1 && block[0].length === 1 ? null : block;
}

/** The block put from (r, c) on a sheet of `rowCount` by `colCount`. */
export function spreadBlock(
  block: readonly (readonly string[])[],
  at: { r: number; c: number },
  size: { rowCount: number; colCount: number },
): PastedBlock {
  const width = Math.max(...block.map((row) => row.length));
  const lastRow = at.r + block.length - 1;
  const lastCol = at.c + width - 1;
  const from = a1(at.r, at.c);
  if (lastCol > size.colCount) {
    return {
      kind: 'refused',
      said: `Not pasted: ${width} columns from ${from} go past the sheet’s last column, ${colLetters(size.colCount)}. Pick a cell further left.`,
    };
  }
  if (lastRow > size.rowCount) {
    return {
      kind: 'refused',
      said: `Not pasted: ${block.length} rows from ${from} go past the sheet’s last row, ${size.rowCount}. Pick a cell higher up, or insert rows first.`,
    };
  }
  const cells: Record<string, string> = {};
  block.forEach((row, i) =>
    row.forEach((input, j) => {
      cells[cellKey(at.r + i, at.c + j)] = input;
    }),
  );
  const count = Object.keys(cells).length;
  return {
    kind: 'spread',
    cells,
    said: `Pasted ${count} cells into ${from}:${a1(lastRow, lastCol)}.`,
  };
}
