/**
 * What the engine produces (parsed models, diffs, conflicts, key-output
 * readings) travels through the API in the engine's own types, from
 * src/engine/browser.ts. The contract checks only that each is an object:
 * the engine's tests own their shape, and walking a model of half a million
 * cells on every response would cost more than the request itself.
 *
 * Small values the API also reads from requests (a file kind, a cell
 * position, a comment's anchor) have full schemas.
 */
import { z } from 'zod';
import type * as engine from '../../engine/browser';

function engineObject<T>(): z.ZodCustom<T, T> {
  return z.custom<T>((value) => typeof value === 'object' && value !== null);
}

export const WorkbookModel = engineObject<engine.WorkbookModel>();
export type WorkbookModel = engine.WorkbookModel;
export const DocModel = engineObject<engine.DocModel>();
export type DocModel = engine.DocModel;
export const WorkbookDiff = engineObject<engine.WorkbookDiff>();
export type WorkbookDiff = engine.WorkbookDiff;
export const DocDiff = engineObject<engine.DocDiff>();
export type DocDiff = engine.DocDiff;
export const MergeConflict = engineObject<engine.MergeConflict>();
export type MergeConflict = engine.MergeConflict;
export const Interaction = engineObject<engine.Interaction>();
export type Interaction = engine.Interaction;
export const OutputImpact = engineObject<engine.OutputImpact>();
export type OutputImpact = engine.OutputImpact;
export const OutputReading = engineObject<engine.OutputReading>();
export type OutputReading = engine.OutputReading;
export const CheckFinding = engineObject<engine.CheckFinding>();
export type CheckFinding = engine.CheckFinding;

/** The verdict of re-reading a merged file; `note` says why no check was needed. */
export const SelfCheck = engineObject<engine.SelfCheckResult & { note?: string }>();
export type SelfCheck = z.infer<typeof SelfCheck>;

/** The counts of a diff by kind of change (cells edited, paragraphs inserted, ...). */
export const DiffCounts = z.record(z.string(), z.number());

export const FileKind = z.enum(['xlsx', 'docx']);
export type FileKind = z.infer<typeof FileKind>;

/** A cell: sheet name, 1-based row and column. */
export const Pos = z.object({ sheet: z.string(), r: z.number().int(), c: z.number().int() });
export type Pos = z.infer<typeof Pos>;

/** The last row and column of a sheet in Excel: 1,048,576 and XFD. */
export const MAX_ROW = 1_048_576;
export const MAX_COLUMN = 16_384;
/** Far more paragraphs than a document may hold (the engine's default limit is 100,000). */
const MAX_PARAGRAPHS = 1_000_000;

export const SheetName = z.string().min(1).max(200);
/** 1-based, as Excel numbers rows */
const NOT_A_ROW = 'must be a row from 1 to 1,048,576';
export const RowNumber = z.number().int().min(1, NOT_A_ROW).max(MAX_ROW, NOT_A_ROW);
/** 1-based: A is 1, XFD is 16,384 */
const NOT_A_COLUMN = 'must be a column from 1 to 16,384 (A to XFD)';
export const ColumnNumber = z.number().int().min(1, NOT_A_COLUMN).max(MAX_COLUMN, NOT_A_COLUMN);
/** A row or column as it arrives in a query string: digits, then checked as a number. */
const digits = (most: number, message: string) =>
  z
    .string()
    .regex(new RegExp(`^\\d{1,${most}}$`), message)
    .transform(Number);
export const RowParam = digits(7, NOT_A_ROW).pipe(RowNumber);
export const ColumnParam = digits(5, NOT_A_COLUMN).pipe(ColumnNumber);

/** 0-based, in the order the paragraphs appear, those in tables included */
const NOT_A_PARAGRAPH = 'must be a paragraph number from 0 to 999,999';
export const ParagraphIndex = z
  .number()
  .int()
  .min(0, NOT_A_PARAGRAPH)
  .max(MAX_PARAGRAPHS - 1, NOT_A_PARAGRAPH);

const A1 = /^([A-Z]{1,3})([1-9]\d{0,6})$/;
const NOT_A_CELL = 'must be a cell from A1 to XFD1048576, such as B4';

/** The row and column of an A1 address, or null when it is not a cell of a sheet. */
export function cellOf(addr: string): { r: number; c: number } | null {
  const match = A1.exec(addr);
  if (!match) return null;
  let c = 0;
  for (const letter of match[1]) c = c * 26 + (letter.charCodeAt(0) - 64);
  const r = Number(match[2]);
  return r <= MAX_ROW && c <= MAX_COLUMN ? { r, c } : null;
}

/** A cell's address, A1 to XFD1048576. */
export const CellAddress = z
  .string()
  // past ten characters it cannot be a cell, and saying so once is enough
  .max(10, { error: NOT_A_CELL, abort: true })
  .refine((addr) => cellOf(addr) !== null, NOT_A_CELL);

const Excerpt = z.string().max(500);

/** A comment on a cell. `addr`, when given, must be the cell at `r` and `c`. */
export const CellAnchor = z
  .strictObject({
    sheet: SheetName,
    r: RowNumber,
    c: ColumnNumber,
    addr: CellAddress.optional(),
    excerpt: Excerpt.optional(),
  })
  .refine(
    (anchor) => {
      const cell = anchor.addr === undefined ? null : cellOf(anchor.addr);
      return !cell || (cell.r === anchor.r && cell.c === anchor.c);
    },
    { path: ['addr'], message: 'must be the cell at r and c' },
  );

/** A comment on a paragraph of a document; `excerpt` is shown if the paragraph later disappears. */
export const ParagraphAnchor = z.strictObject({
  block: ParagraphIndex,
  excerpt: Excerpt.optional(),
});

/** Where a new comment points: a cell of a workbook, or a paragraph of a document. */
export const CommentAnchor = z.union([CellAnchor, ParagraphAnchor]);
export type CommentAnchor = z.infer<typeof CommentAnchor>;

const RowOrColumn = z.number().int().min(0);

/**
 * Where a comment points, as stored and as the engine follows it to a newer
 * version: the fields of a CellAnchor or of a ParagraphAnchor.
 */
export const Anchor = z.object({
  sheet: z.string().max(200).optional(),
  r: RowOrColumn.optional(),
  c: RowOrColumn.optional(),
  addr: z.string().max(20).optional(),
  block: RowOrColumn.optional(),
  /** a few words of what it pointed at, shown when it cannot be followed to a newer version */
  excerpt: z.string().max(500).optional(),
});
export type Anchor = z.infer<typeof Anchor>;
