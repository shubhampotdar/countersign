/**
 * A range of cells chosen in the grid, from the cell it was widened from (the anchor) to the cell
 * selected now, and that range as text to copy: tab-separated rows, as a spreadsheet pastes them.
 */
import type { AxisEntry, CellModel } from '../../../engine/browser';
import { cellKey, type Selection } from './addresses';
import { cellAt } from './axis';
import type { CellLayers } from './GridCell';
import type { GridPosition } from './keyboard';

/** More than this many cells are not copied at once (a range across a whole wide sheet). */
export const COPY_CELLS_MOST = 20_000;

export interface GridRange {
  /** first and last row and column, by their places in the grid */
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export function rangeOf(anchor: GridPosition, at: GridPosition): GridRange {
  return {
    top: Math.min(anchor.ri, at.ri),
    bottom: Math.max(anchor.ri, at.ri),
    left: Math.min(anchor.ci, at.ci),
    right: Math.max(anchor.ci, at.ci),
  };
}

export function inGridRange(range: GridRange | null, ri: number, ci: number): boolean {
  return (
    range !== null && ri >= range.top && ri <= range.bottom && ci >= range.left && ci <= range.right
  );
}

export function rangeSize(range: GridRange): number {
  return (range.bottom - range.top + 1) * (range.right - range.left + 1);
}

/** The cells of a range, row by row: null where a deleted row meets an inserted column. */
export function rangeCells(
  rows: AxisEntry[],
  cols: AxisEntry[],
  range: GridRange,
): (Selection | null)[][] {
  const out: (Selection | null)[][] = [];
  for (let ri = range.top; ri <= range.bottom; ri += 1) {
    const line: (Selection | null)[] = [];
    for (let ci = range.left; ci <= range.right; ci += 1) line.push(cellAt(rows[ri], cols[ci]));
    out.push(line);
  }
  return out;
}

/** A cell's text as a spreadsheet reads it back: quoted when it holds a tab, a line break or a quote. */
function field(text: string): string {
  return /[\t\n\r"]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

/** What a copy puts on the clipboard: the cells as plain text, and as a table where that is safe. */
export interface Clip {
  /** tab-separated rows */
  text: string;
  /**
   * an HTML table, which a spreadsheet takes in preference to the text; null when a cell holds a
   * tab, which no table keeps: then only the text is put there, each number in it as stored
   */
  html: string | null;
}

/** One cell as copied: its text as the grid shows it, and what a spreadsheet should make of it. */
interface Copied {
  text: string;
  /** a number (a date as Excel's serial number), with its number format if it has one */
  number?: { value: number; format?: string };
  /** a number as stored, for plain text that a spreadsheet reads without the table (not a date) */
  stored?: string;
  /** text, to be kept as text: "00123", "=SUM(A1)" and "-x" paste as typed, not as numbers or formulas */
  asText: boolean;
}

/** Excel counts days from 30 December 1899. */
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const DAY_MS = 86_400_000;
/**
 * A number as someone types one: what an edit not yet saved is taken to be, when it reads so. Not
 * with a leading zero ("007"), which is kept as text.
 */
const TYPED_NUMBER = /^-?(0|[1-9]\d*)(\.\d+)?$/;

function copiedCell(cell: CellModel | undefined, edited: string | undefined): Copied {
  if (edited !== undefined)
    return TYPED_NUMBER.test(edited)
      ? { text: edited, number: { value: Number(edited) }, stored: edited, asText: false }
      : { text: edited, asText: true };
  if (!cell) return { text: '', asText: false };
  const text = cell.text ?? '';
  const { value } = cell;
  if (typeof value === 'number')
    return { text, number: { value, format: cell.numFmt }, stored: String(value), asText: false };
  if (typeof value === 'string') return { text, asText: true };
  if (value !== null && typeof value === 'object' && 'date' in value) {
    const serial = (Date.parse(value.date) - EXCEL_EPOCH_MS) / DAY_MS;
    if (Number.isFinite(serial))
      return { text, number: { value: serial, format: cell.numFmt }, asText: false };
  }
  // true or false, an error such as #REF!, or empty: as shown, which Excel reads back the same
  return { text, asText: false };
}

/** A tab in a cell: no table keeps one, so a copy holding any is plain text only. */
const holdsTab = (text: string): boolean => text.includes('\t');

function escaped(text: string): string {
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

/** A number format inside style="mso-number-format:'…'": a CSS string in an HTML attribute. */
function formatStyle(format: string): string {
  return `mso-number-format:'${escaped(format.replaceAll('\\', '\\\\').replaceAll("'", "\\'"))}'`;
}

/** A line break Excel keeps inside the cell rather than starting a new row at. */
const SAME_CELL_BREAK = '<br style="mso-data-placement:same-cell">';

/**
 * Spaces an HTML reader would fold away: at the start or end of a line, and two or more together.
 * Single spaces between words are kept by any reader as they are.
 */
const FOLDED_SPACES = /^ +| +$| {2,}/g;

/**
 * One line of a cell in the table, with spaces that matter written as Excel's own HTML export
 * writes them: in a span marked mso-spacerun, as non-breaking spaces, which Excel reads back as
 * ordinary spaces.
 */
function tableLine(line: string): string {
  let out = '';
  let from = 0;
  for (const run of line.matchAll(FOLDED_SPACES)) {
    out += escaped(line.slice(from, run.index));
    out += `<span style='mso-spacerun:yes'>${'&nbsp;'.repeat(run[0].length)}</span>`;
    from = run.index + run[0].length;
  }
  return out + escaped(line.slice(from));
}

function tableCell(cell: Copied): string {
  const content = cell.text
    .split(/\r\n|\r|\n/)
    .map(tableLine)
    .join(SAME_CELL_BREAK);
  if (cell.number) {
    const { value, format } = cell.number;
    const style = format && format !== 'General' ? ` style="${formatStyle(format)}"` : '';
    return `<td x:num="${value}"${style}>${content}</td>`;
  }
  return cell.asText
    ? `<td style="mso-number-format:'\\@'">${content}</td>`
    : `<td>${content}</td>`;
}

/** The cells, each as the grid shows it (an edit typed but not saved, too), as text and as a table. */
export function rangeClip(cells: (Selection | null)[][], layers: CellLayers): Clip {
  const copied = cells.map((line) =>
    line.map((at) => {
      if (!at) return copiedCell(undefined, undefined);
      const key = cellKey(at.r, at.c);
      const edited = at.side === 'new' ? layers.edited?.get(key) : undefined;
      const sheet = at.side === 'old' ? layers.before : layers.after;
      return copiedCell(sheet?.cells[key], edited);
    }),
  );
  const textOf = (shown: (cell: Copied) => string): string =>
    copied.map((line) => line.map((cell) => field(shown(cell))).join('\t')).join('\n');
  // with no table, a spreadsheet reads the text: each number as stored, not rounded as shown
  if (copied.some((line) => line.some((cell) => holdsTab(cell.text))))
    return { text: textOf((cell) => cell.stored ?? cell.text), html: null };
  const text = textOf((cell) => cell.text);
  const rows = copied.map((line) => `<tr>${line.map(tableCell).join('')}</tr>`).join('');
  return {
    text,
    html: `<table xmlns:x="urn:schemas-microsoft-com:office:excel">${rows}</table>`,
  };
}
