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
  /**
   * The size of a three-way merge of workbooks, in its largest workbook: its
   * cells, each formula counted twice and every `MERGE_TEXT_PER_CELL`
   * characters of text as one more (`mergeCount`). Checked by the merge
   * before any work (`MergeBudgetError`). The default, `MERGE_CELLS`, was
   * measured for the default worker memory: raised without more memory, a
   * merge runs out of memory instead of being refused.
   */
  mergeCells: number;
}

export type LimitCode = keyof Limits;

/** The options of every engine function that reads the bytes of a file. */
export interface ReadOptions {
  limits?: Limits;
  /**
   * In a merge of documents, two edits to different words of one paragraph
   * are combined, both kept (docx/word-merge.ts); `false` asks about each
   * such paragraph instead, as a workspace may choose. On when not given.
   */
  combineWords?: boolean;
  /**
   * In a comparison or merge of workbooks, the column the person chose to
   * match each sheet's rows by (E5): the sheet as it was named, in any
   * letters, and the column (1-based) in the earlier version (the starting
   * point, in a merge). A column that cannot key the rows is reported, not
   * refused (`SheetDiff.rowMatching.keyNotUsed`).
   */
  rowKeys?: ReadonlyArray<{ sheet: string; column: number }>;
}

const MB = 1024 * 1024;

/** Safe for a small server: see `benchmarks/engine/RESULTS.md`. */
export const DEFAULT_LIMITS: Readonly<Limits> = Object.freeze({
  zipEntries: 10_000,
  uncompressedBytes: 80 * MB,
  partBytes: 64 * MB,
  themeBytes: 1 * MB,
  elements: 2_000_000,
  depth: 256,
  text: 24_000_000,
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
  mergeCells: 300_000,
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
    `The workbook has ${actual} cells (stored cells, or the cells of its merged ranges, which are counted apart), more than the limit of ${limit}.`,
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
  mergeCells: (actual, limit) =>
    `The largest of the three workbooks counts ${actual} cells for a merge (each formula twice, every ${MERGE_TEXT_PER_CELL} characters of text as one more), more than the limit of ${limit}.`,
};

const RAISE = 'whoever runs Countersign can raise the limit in its settings.';
const SMALLER_FILE = `Open it in Excel or Word and save it again, which drops what it does not need, or remove what it does not need (pictures, unused sheets and styles), then try again; ${RAISE}`;
const SMALLER_BOOK = `Split the workbook, or delete the sheets, rows and columns it does not need, then try again; ${RAISE}`;
const SMALLER_DOCUMENT = `Split the document, then try again; ${RAISE}`;
const EXCEL_MAXIMUM =
  'Excel does not allow this itself, so the file was not saved by Excel: open it in Excel, save it, and try again.';

/** What to do about each limit, said after it (review 8, item 14). */
const WHAT_TO_DO: Record<LimitCode, string> = {
  zipEntries: SMALLER_FILE,
  uncompressedBytes: SMALLER_FILE,
  partBytes: SMALLER_FILE,
  themeBytes: SMALLER_FILE,
  elements: SMALLER_FILE,
  depth: SMALLER_FILE,
  text: SMALLER_BOOK,
  sheets: SMALLER_BOOK,
  cells: SMALLER_BOOK,
  rows: SMALLER_BOOK,
  styledRows: `Clear the formatting of whole rows the workbook does not need, then try again; ${RAISE}`,
  columns: SMALLER_BOOK,
  mergedRanges: `Unmerge the cells the workbook does not need merged, then try again; ${RAISE}`,
  stringLength: EXCEL_MAXIMUM,
  formatLength: EXCEL_MAXIMUM,
  documentNodes: SMALLER_DOCUMENT,
  paragraphs: SMALLER_DOCUMENT,
  mergeCells: `Compare and review the three as they are, or make the draft’s changes in Excel on top of Main and propose that file, then try again; ${RAISE}`,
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
        ? `${DESCRIBE[code](shownActual, shownLimit)} ${WHAT_TO_DO[code]}`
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

/**
 * The default of `Limits.mergeCells`: what a merge handles, in the largest
 * of its three workbooks (review 8, item 7): its cells, each formula counted twice and each
 * `MERGE_TEXT_PER_CELL` characters of text as one more. A merge holds the
 * three models, two diffs, the plan, the merged model and its calculation,
 * then writes the file and reads it back, and on the bar's machine a formula
 * costs about what a second cell does, in time and in memory, and text about
 * 12 bytes a character. Measured on the 1,280 MB heap, one sheet (one sheet
 * costs more than the same cells over several), both sides changing rows and
 * inserting and deleting them:
 *  - 299,100 cells, no formulas, short text: 21 s, a peak of 1,054 MB;
 *  - the same with 20 million characters of text: 23 s, 1,287 MB;
 *  - 224,400 cells, a third formulas, every row changed on both sides
 *    (so the rebuild writer): 22 s, 1,151 MB;
 *  - 399,000 cells, no formulas: 28.5 s, 1,334 MB; 498,000: out of memory.
 * A larger merge is refused before any of it is done; the files can still
 * be compared and reviewed. benchmarks/engine/RESULTS.md has the runs.
 */
export const MERGE_CELLS = DEFAULT_LIMITS.mergeCells;
/** Characters of text counted as one cell in `MERGE_CELLS`. */
export const MERGE_TEXT_PER_CELL = 200;

/** What `MERGE_CELLS` counts in one workbook. */
export interface MergeSize {
  /** the cells, empty ones with a format included */
  cells: number;
  formulas: number;
  characters: number;
  /** of `cells`, the empty ones with only a format, when there are any */
  formatted?: number;
}

/** A merge's size as `MERGE_CELLS` counts it. */
export const mergeCount = (size: MergeSize): number =>
  size.cells + size.formulas + Math.ceil(size.characters / MERGE_TEXT_PER_CELL);

/** A merge over `Limits.mergeCells`: refused before any work, with what to do instead. */
export class MergeBudgetError extends EngineLimitError {
  constructor(size: MergeSize, limit: number) {
    super('mergeCells', limit, mergeCount(size));
    this.message = `The largest of the three workbooks is too large to merge: it has ${count(size.cells)} cells${size.formatted ? ` (${count(size.formatted)} of them empty, with only a format)` : ''}, ${count(size.formulas)} of them formulas, and ${count(size.characters)} characters of text, which a merge counts as ${count(mergeCount(size))} cells (each formula twice, every ${MERGE_TEXT_PER_CELL} characters as one more), more than the ${count(limit)} it handles. The three can still be compared and reviewed; to merge them, make the draft’s changes in Excel on top of Main.`;
    this.name = 'MergeBudgetError';
  }
}

/** One workbook's size as `MERGE_CELLS` counts it. */
export function mergeSize(workbook: {
  sheets: Array<{ cells: Record<string, { formula?: string; value: unknown }> }>;
  /** the cells the file writes, empty ones with a format included (WorkbookModel.writtenCells) */
  writtenCells?: number;
}): MergeSize {
  const size: MergeSize = { cells: 0, formulas: 0, characters: 0 };
  for (const sheet of workbook.sheets)
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      size.cells++;
      if (cell.formula) {
        size.formulas++;
        size.characters += cell.formula.length;
      }
      if (typeof cell.value === 'string') size.characters += cell.value.length;
    }
  // empty cells with a format: out of the model, held by the reader, each a cell (review 9, item 10)
  if (workbook.writtenCells !== undefined && workbook.writtenCells > size.cells) {
    size.formatted = workbook.writtenCells - size.cells;
    size.cells = workbook.writtenCells;
  }
  return size;
}

/**
 * Throws `MergeBudgetError` when a merge's largest workbook is over the
 * budget, `limits.mergeCells`. It reads the three models and starts nothing:
 * a caller may ask it before planning a merge. The budget may be given as
 * the number itself, as callers wrote it before it was a limit.
 */
export function checkMergeBudget(
  workbooks: Array<Parameters<typeof mergeSize>[0]>,
  limits: Pick<Limits, 'mergeCells'> | number,
): void {
  const limit = typeof limits === 'number' ? limits : limits.mergeCells;
  const sizes = workbooks.map(mergeSize);
  const largest = sizes.reduce((worst, size) =>
    mergeCount(size) > mergeCount(worst) ? size : worst,
  );
  if (mergeCount(largest) > limit) throw new MergeBudgetError(largest, limit);
}
