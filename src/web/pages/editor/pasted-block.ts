/**
 * A block copied from a spreadsheet arrives as text: cells split by tabs, rows by line ends. Put in
 * the formula bar as it is, it would land in one cell as tab text, so it is spread across the cells
 * from the selected one, as Excel spreads it, or refused, with why: when it would go past the last
 * row or column the grid offers (the same bound as typing; pasting adds none), or write into merged
 * cells past their first (where Excel keeps no value, and the save would be refused).
 */
import { a1, cellKey, colLetters, parseA1 } from '../../components/sheet-grid/addresses';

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

interface Corners {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

/** A merged range ("A1:C1") as its corners; null if it does not read as one. */
function cornersOf(range: string): Corners | null {
  const [from, to] = range.split(':').map(parseA1);
  if (!from || !to) return null;
  return { r1: from.r, c1: from.c, r2: to.r, c2: to.c };
}

/** The cells of `block` inside a merged range but not first in it, and those ranges. */
function intoMerges(
  merges: readonly string[],
  block: Corners,
): { cells: string[]; ranges: string[] } {
  const cells: string[] = [];
  const ranges = new Set<string>();
  for (const range of merges) {
    const m = cornersOf(range);
    if (!m) continue;
    for (let r = Math.max(m.r1, block.r1); r <= Math.min(m.r2, block.r2); r++) {
      for (let c = Math.max(m.c1, block.c1); c <= Math.min(m.c2, block.c2); c++) {
        if (r === m.r1 && c === m.c1) continue;
        cells.push(a1(r, c));
        ranges.add(range);
      }
    }
  }
  return { cells, ranges: [...ranges] };
}

/** Names joined as a sentence joins them: "B1", "B1 and C1", "B1, C1 and D1". */
function joined(names: readonly string[]): string {
  return names.length < 2 ? names.join('') : `${names.slice(0, -1).join(', ')} and ${names.at(-1)}`;
}

/**
 * The block put from (r, c), within the grid's `rows` and `cols` (the sheet's used range and the
 * empty rows and columns offered past it), on a sheet with these merged ranges.
 */
export function spreadBlock(
  block: readonly (readonly string[])[],
  at: { r: number; c: number },
  bound: { rows: number; cols: number },
  merges: readonly string[] = [],
): PastedBlock {
  const width = Math.max(...block.map((row) => row.length));
  const lastRow = at.r + block.length - 1;
  const lastCol = at.c + width - 1;
  const from = a1(at.r, at.c);
  if (lastCol > bound.cols) {
    return {
      kind: 'refused',
      said: `Not pasted: ${width} columns from ${from} go past the last column shown, ${colLetters(bound.cols)}. Pick a cell further left.`,
    };
  }
  if (lastRow > bound.rows) {
    return {
      kind: 'refused',
      said: `Not pasted: ${block.length} rows from ${from} go past the last row shown, ${bound.rows}. Pick a cell higher up, or insert rows first.`,
    };
  }
  const merged = intoMerges(merges, { r1: at.r, c1: at.c, r2: lastRow, c2: lastCol });
  if (merged.cells.length > 0) {
    return {
      kind: 'refused',
      said: `Not pasted: ${joined(merged.cells)} ${merged.cells.length === 1 ? 'is' : 'are'} inside merged cells (${merged.ranges.join(', ')}), where only the first cell holds a value. Pick a cell clear of them.`,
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
