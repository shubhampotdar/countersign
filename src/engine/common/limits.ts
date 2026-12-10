/**
 * Limits on what a file may contain. Each bounds something a parser
 * allocates or a loop runs over, and is counted by the engine's own reading
 * of the file before any parser sees it (or, for text, while the model is
 * built, as the text is made), so a hostile or oversized file is refused with
 * a message naming the limit instead of exhausting the memory or time of the
 * process reading it. Every function that reads file bytes takes them.
 *
 * The defaults keep any one parse under about 1.5 GB of memory and 30
 * seconds; `benchmarks/engine/RESULTS.md` has the measurement behind each.
 */

export interface Limits {
  /** Entries in the zip archive. */
  zipEntries: number;
  /** Bytes of all entries together, uncompressed. */
  uncompressedBytes: number;
  /** Bytes of any one entry, uncompressed. */
  partBytes: number;
  /** Bytes of a workbook's theme parts together: the reader keeps each as text, after several copies. */
  themeBytes: number;
  /** XML elements in all the XML parts of a file together. */
  elements: number;
  /** XML elements open inside one another. */
  depth: number;
  /** Characters of text the model of a file holds: cell values, displayed text and formulas (each cell counted, even when cells share a string), a document's text. */
  text: number;
  /** Sheets in a workbook. */
  sheets: number;
  /**
   * Cells the workbook reader creates: every cell written in a sheet, and
   * every cell of a merged range, of a data validation range and of a defined
   * name's range, because the reader creates an object for each. Half a
   * million, the size the product is for: a merge of three workbooks of
   * 750,000 cells, written, read back and checked, took up to 30 seconds,
   * most of it aligning rows (five alignments, one per pair of versions).
   */
  cells: number;
  /**
   * The last row of each sheet, added over the sheets. Reaching a row costs
   * the reader no memory, but time when the workbook is written out again
   * (ExcelJS walks every row up to the last, about 50 ms for a sheet that
   * reaches row 1,048,576) and an entry in a merge's plan. It also bounds
   * how many row elements a file can hold, the costliest element for the
   * reader (about 500 bytes each, empty). One and a half sheets, so a sheet
   * reaching the last row may sit beside others: at twice one sheet, the
   * costliest file grew a read by 1,465 MB, too near the 1.5 GB bar.
   */
  rows: number;
  /** Rows given a style of their own (an `s` attribute): the reader copies the whole style into each. */
  styledRows: number;
  /**
   * The last column a cell or merged range of each sheet reaches, added over
   * the sheets: the reader creates a column object for each (about 165
   * bytes). Column formats (`<col>` spans) are clipped to that reach in the
   * copy the reader gets, so they add nothing.
   */
  columns: number;
  /** Merged ranges in a workbook; the reader checks each against all the others in its sheet. */
  mergedRanges: number;
  /** Characters in one shared or inline string (Excel's own maximum is 32,767). */
  stringLength: number;
  /** Characters in one number format (Excel's own maximum is 255). */
  formatLength: number;
  /** XML nodes in a document's main part (elements, attributes and runs of text), which the reader holds as a tree of objects. */
  documentNodes: number;
  /** Paragraphs in a document, those in tables included. */
  paragraphs: number;
}

export type LimitCode = keyof Limits;

/** The options of every engine function that reads the bytes of a file. */
export interface ReadOptions {
  limits?: Limits;
}

const MB = 1024 * 1024;

/** Safe for a small server: see `benchmarks/engine/RESULTS.md`. */
export const DEFAULT_LIMITS: Readonly<Limits> = Object.freeze({
  zipEntries: 10_000,
  uncompressedBytes: 128 * MB,
  partBytes: 64 * MB,
  themeBytes: 1 * MB,
  elements: 2_000_000,
  depth: 256,
  text: 32_000_000,
  sheets: 500,
  cells: 500_000,
  rows: 1_048_576 + 524_288,
  styledRows: 50_000,
  columns: 524_288,
  mergedRanges: 10_000,
  stringLength: 32_767,
  formatLength: 255,
  documentNodes: 600_000,
  paragraphs: 100_000,
});

/** The limits an options object asks for, or the defaults. */
export function limitsOf(options: ReadOptions | undefined): Limits {
  return options?.limits ?? DEFAULT_LIMITS;
}

function count(n: number): string {
  return typeof n === 'number' ? n.toLocaleString('en-US') : String(n);
}

/** Megabytes to one decimal, rounded away from the limit: up for what was found, down for the limit. */
function megabytes(bytes: number, round: (n: number) => number): string {
  return `${count(round((bytes / MB) * 10) / 10)} MB`;
}

const DESCRIBE: Record<LimitCode, (actual: string, limit: string) => string> = {
  zipEntries: (actual, limit) =>
    `The file is made of ${actual} parts, more than the limit of ${limit}.`,
  uncompressedBytes: (actual, limit) =>
    `The file unpacks to ${actual}, more than the limit of ${limit}.`,
  partBytes: (actual, limit) =>
    `One part of the file unpacks to ${actual}, more than the limit of ${limit}.`,
  themeBytes: (actual, limit) =>
    `The workbook's themes unpack to ${actual}, more than the limit of ${limit}.`,
  elements: (actual, limit) =>
    `The file's XML has ${actual} elements, more than the limit of ${limit}.`,
  depth: (actual, limit) =>
    `The file's XML nests elements ${actual} deep, more than the limit of ${limit}.`,
  text: (actual, limit) =>
    `The file holds ${actual} characters of text, more than the limit of ${limit}.`,
  sheets: (actual, limit) => `The workbook has ${actual} sheets, more than the limit of ${limit}.`,
  cells: (actual, limit) =>
    `The workbook has ${actual} cells (counting every cell of merged ranges, data validation ranges and named ranges), more than the limit of ${limit}.`,
  rows: (actual, limit) =>
    `The workbook's sheets reach ${actual} rows together, more than the limit of ${limit}.`,
  styledRows: (actual, limit) =>
    `The workbook has ${actual} rows formatted as whole rows, more than the limit of ${limit}.`,
  columns: (actual, limit) =>
    `The workbook's sheets reach ${actual} columns together, more than the limit of ${limit}.`,
  mergedRanges: (actual, limit) =>
    `The workbook has ${actual} merged ranges, more than the limit of ${limit}.`,
  stringLength: (actual, limit) =>
    `The workbook holds a text of ${actual} characters, more than the limit of ${limit}.`,
  formatLength: (actual, limit) =>
    `The workbook has a number format of ${actual} characters, more than the limit of ${limit}.`,
  documentNodes: (actual, limit) =>
    `The document's text part has ${actual} XML nodes (elements, attributes and runs of text), more than the limit of ${limit}.`,
  paragraphs: (actual, limit) =>
    `The document has ${actual} paragraphs, more than the limit of ${limit}.`,
};

const IN_BYTES: ReadonlySet<LimitCode> = new Set(['uncompressedBytes', 'partBytes', 'themeBytes']);
/** Counts that stop at the first one over the limit, so the file holds at least that many. */
const AT_LEAST: ReadonlySet<LimitCode> = new Set([
  'text',
  'cells',
  'styledRows',
  'paragraphs',
  'documentNodes',
]);

/** A file exceeds one of the limits; `actual` is what was counted when reading stopped. */
export class EngineLimitError extends Error {
  constructor(
    readonly code: LimitCode,
    readonly limit: number,
    readonly actual: number,
  ) {
    const bytes = IN_BYTES.has(code);
    const shownLimit = bytes ? megabytes(limit, Math.floor) : count(limit);
    let shownActual = bytes ? megabytes(actual, Math.ceil) : count(actual);
    if (AT_LEAST.has(code)) shownActual = `at least ${shownActual}`;
    // a count too large to hold exactly is still more than the limit
    if (!Number.isFinite(actual)) shownActual = `more than ${shownLimit}`;
    super(
      typeof limit === 'number' && !Number.isNaN(limit)
        ? DESCRIBE[code](shownActual, shownLimit)
        : `The engine was given no number for its limit "${code}", so it refuses the file rather than read it unchecked.`,
    );
    this.name = 'EngineLimitError';
  }
}

/**
 * Throw unless `actual` is within the limit named by `code`. A count that is
 * not a number, or a limit that is missing, fails: the check never passes by
 * accident.
 */
export function checkLimit(limits: Limits, code: LimitCode, actual: number): void {
  const limit = limits[code];
  // only numbers compare: a limit given as text would otherwise be compared as one
  if (typeof limit !== 'number' || typeof actual !== 'number' || !(actual <= limit))
    throw new EngineLimitError(code, limit, actual);
}
