/**
 * Versions: viewing one, downloading it (stamped with where it came from),
 * comparing two, naming and locking versions of Main, and what changed on
 * Main since a given version.
 */
import { z } from 'zod';
import { Id, IdParam, Ok, QueryFlag, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';
import { ENTRIES_SHOWN, WINDOW_CELLS, WINDOW_COLS, WINDOW_ROWS } from './bounds';
import {
  ColumnParam,
  DocDiff,
  DocModel,
  RowParam,
  SheetName,
  WorkbookDiff,
  WorkbookModel,
} from './engine';
import type { CellModel, DriverRef } from '../../engine/browser';
import { Impact, UsersById, VersionView } from './records';

export const VersionModel = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('xlsx'), version: VersionView, model: WorkbookModel }),
  z.object({ kind: z.literal('docx'), version: VersionView, model: DocModel }),
]);
export type VersionModel = z.infer<typeof VersionModel>;

export const XlsxComparison = z.object({
  kind: z.literal('xlsx'),
  diff: WorkbookDiff,
  before: WorkbookModel,
  after: WorkbookModel,
});
export const DocxComparison = z.object({
  kind: z.literal('docx'),
  diff: DocDiff,
  before: DocModel,
  after: DocModel,
});

/**
 * A workbook's diff alone: its page draws the two versions a window at a time
 * (`/versions/:id/sheet-window`) and traces a cell on `/versions/:a/trace/:b`, so no whole
 * workbook is sent (a change request's diff)
 */
export const XlsxDiffOnly = z.object({ kind: z.literal('xlsx'), diff: WorkbookDiff });

/** A diff together with the two models it compares, told apart by file kind. */
export const Comparison = z.discriminatedUnion('kind', [XlsxComparison, DocxComparison]);
export type Comparison = z.infer<typeof Comparison>;

/** A change request merged into Main after a given version. */
export const MergedSince = z.object({
  id: Id,
  number: z.number().int().positive(),
  title: z.string(),
  authorId: UserId,
  versionNumber: z.number().int().positive(),
  mergedAt: Timestamp,
  mergedBy: UserId,
});
export type MergedSince = z.infer<typeof MergedSince>;

export const SinceData = z.object({
  from: VersionView,
  to: VersionView,
  diff: z.union([WorkbookDiff, DocDiff]),
  /**
   * documents only: both versions whole, which the page draws from. A workbook is drawn a window
   * at a time (`/versions/:id/sheet-window`), so none is sent
   */
  before: DocModel.optional(),
  after: DocModel.optional(),
  crs: z.array(MergedSince),
  impact: Impact.nullable(),
  users: UsersById,
});
export type SinceData = z.infer<typeof SinceData>;

const VersionParams = z.object({ id: IdParam });

/** A version's details alone (its number, tag, author, size…), without its contents. */
export const getVersion = endpoint({
  method: 'GET',
  path: '/versions/:id',
  summary: 'A version’s details, without its contents',
  access: 'user',
  params: VersionParams,
  response: VersionView,
});

export const viewVersion = endpoint({
  method: 'GET',
  path: '/versions/:id/view',
  summary: 'The parsed contents of a version',
  access: 'user',
  params: VersionParams,
  response: VersionModel,
});

/**
 * The file of a version, stamped with the version it came from so that an
 * edited copy can be placed when it comes back. `?raw=1` sends the stored
 * bytes unstamped.
 */
export const downloadVersion = endpoint({
  method: 'GET',
  path: '/versions/:id/download',
  summary: 'Download the file of a version',
  access: 'user',
  params: VersionParams,
  query: z.object({ raw: QueryFlag }),
  response: 'file',
});

/** The diff alone; the models are what viewVersion returns for each. */
export const compareVersions = endpoint({
  method: 'GET',
  path: '/versions/:a/compare/:b',
  summary: 'Compare two versions of a file',
  access: 'user',
  params: z.object({ a: IdParam, b: IdParam }),
  response: z.union([WorkbookDiff, DocDiff]),
});

/** Locking names the version too; a locked version cannot be renamed. */
export const lockVersion = endpoint({
  method: 'POST',
  path: '/versions/:id/lock',
  summary: 'Lock a version of Main under a name',
  access: 'user',
  params: VersionParams,
  body: z.strictObject({ name: z.string().trim().max(100).default('') }),
  response: VersionView,
});

/** An empty tag removes it. */
export const tagVersion = endpoint({
  method: 'POST',
  path: '/versions/:id/tag',
  summary: 'Name a version of Main',
  access: 'user',
  params: VersionParams,
  body: z.strictObject({ tag: z.string().trim().max(100).default('') }),
  response: Ok,
});

/** A whole number from a query, from `min` to `max`, or `fallback` when absent. */
function queryCount(min: number, max: number, fallback: number) {
  return z
    .string()
    .regex(/^\d{1,7}$/, 'must be a whole number')
    .transform(Number)
    .pipe(z.number().int().min(min).max(max))
    .default(fallback);
}

/** A sheet's name and size: what a page needs for its tabs and scroll bars. */
export const SheetSize = z.object({
  name: z.string(),
  /** the last row and column holding anything, counted from 1 */
  rowCount: z.number().int().min(0),
  colCount: z.number().int().min(0),
  hidden: z.boolean().optional(),
  state: z.enum(['hidden', 'veryHidden']).optional(),
});
export type SheetSize = z.infer<typeof SheetSize>;

/**
 * Some rows and columns of one sheet of a version: the cells there, in the engine's own shape
 * (`CellModel`, its texts clipped to `TEXT_SHOWN`), with the sheet's size and every sheet's.
 * Rows and columns count from 1, as Excel's do. A page draws what is in view from these instead
 * of the whole workbook. The window stops at the sheet's end: `window` is what was given.
 */
export const SheetWindow = z.object({
  kind: z.literal('xlsx'),
  version: VersionView,
  sheets: z.array(SheetSize),
  sheet: SheetSize.extend({
    /** widths of the window's columns that have one, by column number */
    colWidths: z.record(z.string(), z.number()),
    /** merged ranges ("A1:C2") that reach into the window */
    merges: z.array(z.string()),
  }),
  window: z.object({
    row: z.number().int().min(1),
    rows: z.number().int().min(0),
    col: z.number().int().min(1),
    cols: z.number().int().min(0),
  }),
  /** the cells of the window holding anything, row by row */
  cells: z.array(z.custom<CellModel>((v) => typeof v === 'object' && v !== null)),
  /** notes on the window's cells, keyed `${r}:${c}`, with who wrote each where the file says */
  notes: z.record(z.string(), z.string()),
  noteAuthors: z.record(z.string(), z.string()),
  /** a text in the window was cut to `TEXT_SHOWN` characters */
  clipped: z.literal(true).optional(),
  /**
   * the cells, keyed `${r}:${c}`, whose value, formula, display text or rich text was cut: a page
   * reads each one's whole text (`getCellText`) before copying it; absent when none was
   */
  clippedCells: z.array(z.string()).optional(),
  /** the cells whose note, or its author, was cut, keyed as above; absent when none was */
  clippedNotes: z.array(z.string()).optional(),
});
export type SheetWindow = z.infer<typeof SheetWindow>;

/**
 * A window of one sheet: `rows` rows from `row` and `cols` columns from `col`, at most
 * `WINDOW_ROWS` by `WINDOW_COLS` and `WINDOW_CELLS` cells. With no `sheet`, the first.
 */
/**
 * Comparisons one person may ask for in a while: two versions compared, a change request's
 * changes, the changes since a version, and a version shown. Each may read two workbooks in a
 * worker; a reviewer opening one after another never comes near it. Past it, 429 with Retry-After.
 */
export const COMPARISONS_PER_PERSON = { max: 120, minutes: 1 };

/**
 * Files the engine may read again for one person in a while, through the reads limited above
 * (windows, traces, searches, comparisons, versions shown): a file no longer kept, or kept by
 * another worker, is read again, which takes from a moment to seconds. Someone clicking through
 * new versions as fast as they can reads two for each; the same reads asked for again read none.
 * Past it, those reads are refused with 429 and Retry-After until the minute ends.
 */
export const PARSES_PER_PERSON = { max: 240, minutes: 1 };

/**
 * Windows of sheets one person may ask for in a while: a grid scrolled quickly asks for a few a
 * second. Each may read a workbook in a worker. Past it, 429 with Retry-After.
 */
export const SHEET_WINDOWS_PER_PERSON = { max: 600, minutes: 1 };

export const getSheetWindow = endpoint({
  method: 'GET',
  path: '/versions/:id/sheet-window',
  summary: 'Some rows and columns of one sheet of a version',
  access: 'user',
  params: VersionParams,
  query: z
    .object({
      sheet: SheetName.optional(),
      /** the first row, 1 by default */
      row: RowParam.optional(),
      rows: queryCount(1, WINDOW_ROWS, 100),
      /** the first column, 1 by default */
      col: ColumnParam.optional(),
      cols: queryCount(1, WINDOW_COLS, 50),
    })
    .refine((q) => q.rows * q.cols <= WINDOW_CELLS, {
      message: `at most ${WINDOW_CELLS} cells: rows times columns`,
      path: ['rows'],
    }),
  response: SheetWindow,
});

/**
 * The most characters one text of a cell may have, Excel's own: a cell's whole text is answered
 * up to it. Only a file another program wrote past Excel's caps holds more.
 */
export const CELL_TEXT_MOST = 32_767;

/**
 * One cell of a sheet with nothing cut, for a window that cut it (`clippedCells`, `clippedNotes`):
 * the cell in the window's own shape (`CellModel`), or null when it holds only a note, and its
 * note and the note's author. Each text is whole up to `CELL_TEXT_MOST` characters; `clipped`
 * says one was longer still.
 */
export const CellText = z.object({
  cell: z.custom<CellModel>((v) => typeof v === 'object' && v !== null).nullable(),
  note: z.string().nullable(),
  noteAuthor: z.string().nullable(),
  /** a text was longer than `CELL_TEXT_MOST` characters, and cut there */
  clipped: z.literal(true).optional(),
});
export type CellText = z.infer<typeof CellText>;

/**
 * One cell's whole text: `row` and `col` count from 1; with no `sheet`, the first. Counted as
 * a window is. 404 for a sheet not there, a cell past its end, or one holding nothing.
 */
export const getCellText = endpoint({
  method: 'GET',
  path: '/versions/:id/cell-text',
  summary: 'One cell of a sheet of a version, with nothing cut',
  access: 'user',
  params: VersionParams,
  query: z.object({
    sheet: SheetName.optional(),
    row: RowParam,
    col: ColumnParam,
  }),
  response: CellText,
});

/**
 * Where formulas lead from one cell of a comparison: for a recalculated cell, the edits that
 * moved it (`movedBy`, in the engine's `DriverRef` shape); for an edited cell, or an inserted
 * or deleted row or column, the labels of the key outputs it feeds (`feeds`). `notice` says,
 * in the engine's words, why a trace stopped short; what it found so far is still listed. A list
 * shows its first `ENTRIES_SHOWN` entries; past that, its count says how many there are.
 */
export const CellTrace = z.object({
  movedBy: z.array(z.custom<DriverRef>((v) => typeof v === 'object' && v !== null)).optional(),
  movedByCount: z.number().int().min(0).optional(),
  feeds: z.array(z.string()).optional(),
  feedsCount: z.number().int().min(0).optional(),
  notice: z.string().optional(),
  /** a text was cut to `TEXT_SHOWN` characters */
  clipped: z.literal(true).optional(),
});
export type CellTrace = z.infer<typeof CellTrace>;

/** At most this many entries of a trace's list, each with its count when cut. */
export const TRACE_ENTRIES_SHOWN = ENTRIES_SHOWN;

/**
 * Following formulas from one cell of the comparison of version `a` with version `b`, both of
 * one workbook: `side` is `new` for a cell of `b`, `old` for one of `a`, and `sheet` its
 * sheet's name on that side. `trace` is null when the cell has nothing to follow.
 */
/** Traces one person may ask for in a while (`traceCell`); each may read two workbooks. Past it, 429. */
export const TRACES_PER_PERSON = { max: 120, minutes: 1 };

export const traceCell = endpoint({
  method: 'GET',
  path: '/versions/:a/trace/:b',
  summary: 'Where formulas lead from one cell of a comparison of two versions',
  access: 'user',
  params: z.object({ a: IdParam, b: IdParam }),
  query: z.object({
    side: z.enum(['new', 'old']),
    sheet: SheetName,
    r: RowParam,
    c: ColumnParam,
    /** a change request on the file these versions are of: compared by its row keys (a merged one's are fixed) */
    cr: IdParam.optional(),
  }),
  response: z.object({ trace: CellTrace.nullable() }),
});

export const changesSince = endpoint({
  method: 'GET',
  path: '/files/:id/since/:vid',
  summary: 'What changed on Main since a version',
  access: 'user',
  params: z.object({ id: IdParam, vid: IdParam }),
  response: SinceData,
});

/**
 * Text as "Find in this sheet" compares it, as a find in the browser does: letters in any case
 * and without their accents. Decomposed (so "İ" is "I" and a dot, "é" is "e" and an accent),
 * the marks dropped, then lower-, upper- and lower-cased, which folds what lower-casing alone does
 * not ("ẞ" and "ß" are "ss", "ﬁ" is "fi"), and a final sigma is a sigma: lower-casing alone
 * makes one by its neighbours, the only letter it does so for, so with it gone each character
 * folds alone and a text folded in pieces is the text folded whole. Folding what it gave changes
 * nothing, so text folded once and folded again is found by either.
 */
export function foldForFind(text: string): string {
  return text
    .normalize('NFKD')
    .replace(/\p{M}/gu, '')
    .toLowerCase()
    .toUpperCase()
    .toLowerCase()
    .replaceAll('ς', 'σ');
}

/** At most this many cells a search names (`findInComparison`). */
export const FIND_SHOWN = 1000;

/** A search counts the cells it finds up to this many; past it, `more`. */
export const FIND_COUNT_MOST = 10_000;

/**
 * Searches one person may make in a while (`findInComparison`). The search box asks once typing
 * pauses for 300 ms, so someone typing slowly asks once a key: this allows one every 250 ms for
 * the whole minute. Reading the workbooks again counts against `PARSES_PER_PERSON`. Past it, 429.
 */
export const FINDS_PER_PERSON = { max: 240, minutes: 1 };

/** One cell found: on the later (`new`) or earlier (`old`) side, by that side's own row and column (1-based). */
export const FoundCell = z.object({
  side: z.enum(['new', 'old']),
  r: z.number().int().min(1),
  c: z.number().int().min(1),
  /** found in what the cell shows (`value`), or, only when not there, in its formula */
  in: z.enum(['value', 'formula']),
});
export type FoundCell = z.infer<typeof FoundCell>;

export const FindInComparison = z.object({
  /**
   * the first FIND_SHOWN, each cell once as the grid draws it: the later side's, then the earlier
   * side's whose cell has no later match (a row or column deleted, or a value the change took
   * away), each row by row. A cell matching on both sides, changed or not, is the later side's
   */
  matches: z.array(FoundCell),
  /** how many cells were found, each once as above, counted up to FIND_COUNT_MOST */
  count: z.number().int().min(0),
  /** there are more than FIND_COUNT_MOST */
  more: z.boolean(),
});
export type FindInComparison = z.infer<typeof FindInComparison>;

/**
 * "Find in this sheet" on a comparison of two versions of one workbook (the grid draws only the
 * part in view, so the browser's find cannot reach the rest): the cells of one compared sheet,
 * on both sides, whose shown text or formula (without its "=") holds `q`, in any case and with
 * or without accents (foldForFind). `sheet` is the sheet's name in `b`, or in `a` for a sheet `b`
 * removed; a renamed sheet is searched under each of its names, as the comparison pairs them. 404
 * when the comparison has no such sheet; 400 for documents and for versions of two files. The
 * same search, folded alike, is answered from what was kept.
 */
export const findInComparison = endpoint({
  method: 'GET',
  path: '/versions/:a/compare/:b/find',
  summary: 'Find text or formulas in one sheet of a comparison of two versions',
  access: 'user',
  params: z.object({ a: IdParam, b: IdParam }),
  query: z.object({
    sheet: SheetName,
    q: z.string().min(1).max(200),
    /** a change request on the file these versions are of: compared by its row keys (a merged one's are fixed) */
    cr: IdParam.optional(),
  }),
  response: FindInComparison,
});
