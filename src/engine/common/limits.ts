/**
 * Limits on what a file may contain. They are checked before anything is
 * inflated or handed to a parser, so a hostile or oversized file is refused
 * with a message naming the limit instead of exhausting the memory or time of
 * the process reading it. Every function that reads file bytes takes them.
 */

export interface Limits {
  /** Entries in the zip archive. */
  zipEntries: number;
  /** Bytes of all entries together, uncompressed. */
  uncompressedBytes: number;
  /** Bytes of any one entry, uncompressed. */
  partBytes: number;
  /** Uncompressed bytes per byte of the file. */
  compressionRatio: number;
  /** Sheets in a workbook. */
  sheets: number;
  /**
   * Cells in a workbook. Every cell of a merged range, a data validation range
   * and a defined name's range counts, because the reader creates each one.
   */
  cells: number;
  /** Paragraphs in a document, those in tables included. */
  paragraphs: number;
}

export type LimitCode = keyof Limits;

/** The options of every engine function that reads the bytes of a file. */
export interface ReadOptions {
  limits?: Limits;
}

const MB = 1024 * 1024;

/**
 * Safe for a small server. A workbook at the cell limit takes about 1 GB of
 * memory to read (measured in `benchmarks/engine`); Office files compress 3 to
 * 20 times, zip bombs a thousand times and more.
 */
export const DEFAULT_LIMITS: Readonly<Limits> = Object.freeze({
  zipEntries: 10_000,
  uncompressedBytes: 512 * MB,
  partBytes: 128 * MB,
  compressionRatio: 100,
  sheets: 500,
  cells: 1_000_000,
  paragraphs: 100_000,
});

/** The limits an options object asks for, or the defaults. */
export function limitsOf(options: ReadOptions | undefined): Limits {
  return options?.limits ?? DEFAULT_LIMITS;
}

function count(n: number): string {
  return Math.round(n).toLocaleString('en-US');
}

function megabytes(bytes: number): string {
  return `${count(Math.ceil(bytes / MB))} MB`;
}

const DESCRIBE: Record<LimitCode, (actual: string, limit: string) => string> = {
  zipEntries: (actual, limit) =>
    `The file is made of ${actual} parts, more than the limit of ${limit}.`,
  uncompressedBytes: (actual, limit) =>
    `The file unpacks to ${actual}, more than the limit of ${limit}.`,
  partBytes: (actual, limit) =>
    `One part of the file unpacks to ${actual}, more than the limit of ${limit}.`,
  compressionRatio: (actual, limit) =>
    `The file unpacks to ${actual} times its own size, more than the limit of ${limit}. Files that compress this much are usually built to exhaust memory.`,
  sheets: (actual, limit) => `The workbook has ${actual} sheets, more than the limit of ${limit}.`,
  cells: (actual, limit) =>
    `The workbook has at least ${actual} cells (counting every cell of merged ranges, data validation ranges and named ranges), more than the limit of ${limit}.`,
  paragraphs: (actual, limit) =>
    `The document has at least ${actual} paragraphs, more than the limit of ${limit}.`,
};

const IN_BYTES: ReadonlySet<LimitCode> = new Set(['uncompressedBytes', 'partBytes']);

/** A file exceeds one of the limits; `actual` is what was counted when reading stopped. */
export class EngineLimitError extends Error {
  constructor(
    readonly code: LimitCode,
    readonly limit: number,
    readonly actual: number,
  ) {
    const show = IN_BYTES.has(code) ? megabytes : count;
    super(DESCRIBE[code](show(actual), show(limit)));
    this.name = 'EngineLimitError';
  }
}

/** Throw when `actual` is over the limit named by `code`. */
export function checkLimit(limits: Limits, code: LimitCode, actual: number): void {
  if (actual > limits[code]) throw new EngineLimitError(code, limits[code], actual);
}
