/**
 * Tasks on whole files: checking an upload can be read, a stored file's model
 * for the browser, stamped downloads and returned copies, comparing two
 * uploads, edits made in the browser, and Word redlines.
 */
import {
  applyEditsDetailed,
  applyParagraphEdits,
  type CellEdit,
  contentSimilarity,
  engineFor,
  type FileKind,
  type ParagraphEdit,
  readStamp,
  recalcNotice,
  redlineDocx,
  type Stamp,
  stampPackage,
  type StampReading,
  RECALC_ON_OPEN_NOTICE,
} from '../../../engine';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { contentTypeOf } from '../../../engine/common/content-types';
import { mainPartOf, ROOT_RELATIONSHIPS } from '../../../engine/common/main-part';
import { notRecalculatedNotice, staleCells } from '../../../engine/xlsx/recalc';
import { asWorkbook, jsonBytes, Refused, refusingWith, type WorkContext } from './context';
import { parseRange } from '../../../engine/xlsx/a1';
import { cellKey, type CellModel, type SheetModel } from '../../../engine/xlsx/types';
import { CELL_TEXT_MOST, type SheetSize } from '../../../shared/api/versions';
import { clipDeep } from '../../bounds';

/** A file the engine failed on without saying why. */
export const UNREADABLE =
  'This file could not be read. It may be damaged: open it in Office, save it again and upload the saved copy.';

/** An upload waiting in the staging folder, named by the hash it will be stored under. */
export interface StagedFile {
  path: string;
  sha256: string;
}

/** Refuse a staged upload the engine cannot read; its model is kept for what comes next. */
export async function validate(
  ctx: WorkContext,
  args: { kind: FileKind } & ({ file: StagedFile } | { blob: string }),
): Promise<void> {
  await refusingWith(UNREADABLE, () =>
    'blob' in args
      ? ctx.models.model(args.kind, args.blob)
      : ctx.models.staged(args.kind, args.file.path, args.file.sha256),
  );
}

/**
 * The content type of a staged upload's main part (the workbook or the
 * document its package names), lower-cased; null when it names none. It says
 * which kind of Office file it is (server/file-kinds.ts MAIN_PART_TYPES).
 * Asked after `validate`, which has held the package to the limits, so only
 * two small parts are read here.
 */
export async function mainPartType(
  _ctx: WorkContext,
  args: { file: StagedFile },
): Promise<string | null> {
  const zip = await JSZip.loadAsync(await readFile(args.file.path));
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  // the part Excel or Word opens, as the engine's readers find it: one function for both
  const main = mainPartOf(await text(ROOT_RELATIONSHIPS));
  if (!main) return null;
  const type = contentTypeOf(await text('[Content_Types].xml'), main.part);
  return type?.toLowerCase() ?? null;
}

/**
 * What reading a stored file could not represent or check, one sentence each:
 * content a document holds that is not compared, formulas a workbook holds
 * that were not recalculated. Every version shows them, so a reviewer knows
 * what the comparison leaves out.
 */
export async function notices(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string },
): Promise<string[]> {
  const model = await ctx.models.model(args.kind, args.blob);
  if ('blocks' in model) return [...(model.notices ?? [])];
  const book = asWorkbook(model);
  const found: string[] = [];
  const recalc = recalcNotice(book);
  if (recalc) found.push(recalc);
  const stale = staleCells(book);
  if (stale.length) found.push(notRecalculatedNotice(stale));
  return found;
}

/**
 * For a stored workbook that asks to be recalculated when it is opened (the
 * engine's writes all do), the notice saying so; null otherwise. Whether to
 * show it is the workflow's to decide (workflow/recalc-on-open.ts).
 */
export async function recalcOnOpen(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string },
): Promise<string | null> {
  if (args.kind !== 'xlsx') return null;
  const book = asWorkbook(await ctx.models.model('xlsx', args.blob));
  return book.recalcOnOpen ? RECALC_ON_OPEN_NOTICE : null;
}

/** A stored file's model, as JSON for the browser. */
export async function modelJson(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string },
): Promise<Uint8Array> {
  return jsonBytes(await ctx.models.model(args.kind, args.blob));
}

/** A stored file's bytes, stamped with the version they came from. */
export async function stamp(
  ctx: WorkContext,
  args: { blob: string; stamp: Stamp; secret: string },
): Promise<Uint8Array> {
  const bytes = await ctx.blobs.get(args.blob);
  return stampPackage(bytes, args.stamp, { secret: args.secret, limits: ctx.limits });
}

/** A returned copy's stamp, after checking the copy can be read. */
export async function readCopy(
  ctx: WorkContext,
  args: { kind: FileKind; file: StagedFile; secret: string },
): Promise<StampReading | null> {
  await validate(ctx, args);
  return readStamp(await readFile(args.file.path), { secret: args.secret, limits: ctx.limits });
}

/** The stamp a stored file carries, and whether this installation's key signed it; null without one. */
export async function stampOf(
  ctx: WorkContext,
  args: { blob: string; secret: string },
): Promise<StampReading | null> {
  return readStamp(await ctx.blobs.get(args.blob), { secret: args.secret, limits: ctx.limits });
}

/** Two versions closer than this in similarity count as a tie; the first wins. */
const SIMILARITY_TIE = 1e-9;

/** Which of `candidates` the stored file `blob` is most like, by content. */
export async function closest(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string; candidates: string[] },
): Promise<{ index: number; similarity: number } | null> {
  const upload = await ctx.models.model(args.kind, args.blob);
  let best: { index: number; similarity: number } | null = null;
  for (const [index, candidate] of args.candidates.entries()) {
    const similarity = contentSimilarity(await ctx.models.model(args.kind, candidate), upload);
    if (!best || similarity > best.similarity + SIMILARITY_TIE) best = { index, similarity };
  }
  return best;
}

/** Two uploads compared without storing them; a refusal names the file. */
export async function compareUploads(
  ctx: WorkContext,
  args: {
    kind: FileKind;
    a: StagedFile & { name: string };
    b: StagedFile & { name: string };
  },
): Promise<{ diff: Uint8Array; before: Uint8Array; after: Uint8Array }> {
  const read = (file: StagedFile & { name: string }) =>
    refusingWith(UNREADABLE, () => ctx.models.staged(args.kind, file.path, file.sha256)).catch(
      (e: unknown) => {
        if (!(e instanceof Refused)) throw e;
        throw new Refused({ ...e.info, message: `“${file.name}”: ${e.info.message}` });
      },
    );
  const before = await read(args.a);
  const after = await read(args.b);
  const diff = engineFor(args.kind).diff(before, after);
  return { diff: jsonBytes(diff), before: jsonBytes(before), after: jsonBytes(after) };
}

/** A file written by a task and stored, ready to become a version. */
export interface WrittenFile {
  blob: string;
  size: number;
  writer: 'patch' | 'rebuild' | 'upload';
  notices: string[];
  /** cells written with their old value: the file read back does not know them */
  notRecalculated: string[];
}

/** Store bytes a writer made, keeping their model, which also checks them. */
async function storeWritten(
  ctx: WorkContext,
  kind: FileKind,
  bytes: Buffer,
): Promise<{ blob: string; size: number }> {
  const blob = await ctx.blobs.put(bytes);
  await ctx.models.model(kind, blob);
  return { blob, size: bytes.length };
}

/** Cell edits made in the browser, written into the workbook as a new file. */
export async function editCells(
  ctx: WorkContext,
  args: { blob: string; edits: CellEdit[] },
): Promise<WrittenFile> {
  const source = await ctx.blobs.get(args.blob);
  const out = await refusingWith('The edits could not be applied to the workbook.', () =>
    applyEditsDetailed(source, args.edits, { limits: ctx.limits }),
  );
  return {
    ...(await storeWritten(ctx, 'xlsx', out.buffer)),
    writer: out.writer,
    notices: out.notices,
    notRecalculated: out.notRecalculated ?? [],
  };
}

/** Paragraph edits made in the browser, written into the document as a new file. */
export async function editParagraphs(
  ctx: WorkContext,
  args: { blob: string; blocks: ParagraphEdit[] },
): Promise<WrittenFile> {
  const source = await ctx.blobs.get(args.blob);
  const out = await refusingWith('The edits could not be applied to the document.', () =>
    applyParagraphEdits(source, args.blocks, { limits: ctx.limits }),
  );
  return {
    ...(await storeWritten(ctx, 'docx', out)),
    writer: 'upload',
    notices: [],
    notRecalculated: [],
  };
}

/** A Word redline (tracked changes) from one stored document to another. */
export async function redline(
  ctx: WorkContext,
  args: { base: string; head: string; author: string; date: string },
): Promise<Uint8Array> {
  const [base, head] = await Promise.all([ctx.blobs.get(args.base), ctx.blobs.get(args.head)]);
  return redlineDocx(base, head, args.author, new Date(args.date), { limits: ctx.limits });
}

/** What a stored file is made of, for checking what a request points at: sheets, or paragraphs. */
export async function outline(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string },
): Promise<{ sheets: string[]; paragraphs: number }> {
  const model = await ctx.models.model(args.kind, args.blob);
  if ('sheets' in model) return { sheets: model.sheets.map((s) => s.name), paragraphs: 0 };
  return { sheets: [], paragraphs: model.blocks.length };
}

/** What `sheetWindow` answers: the window, or why there is none. */
export type SheetWindowPart =
  | { refused: 'not-a-workbook' | 'no-such-sheet' }
  | {
      refused?: undefined;
      sheets: SheetSize[];
      sheet: SheetSize & { colWidths: Record<string, number>; merges: string[] };
      window: { row: number; rows: number; col: number; cols: number };
      cells: CellModel[];
      notes: Record<string, string>;
      noteAuthors: Record<string, string>;
      clipped?: true;
      clippedCells?: string[];
      clippedNotes?: string[];
    };

function sizeOf(sheet: SheetModel): SheetSize {
  return {
    name: sheet.name,
    rowCount: sheet.rowCount,
    colCount: sheet.colCount,
    ...(sheet.hidden ? { hidden: true } : {}),
    ...(sheet.state ? { state: sheet.state } : {}),
  };
}

/**
 * Some rows and columns of one sheet of a stored workbook, cut from the model this worker keeps,
 * so only the window crosses to the request thread. Its cells are looked up one by one, never
 * the sheet's whole, and every text in them is clipped (TEXT_SHOWN).
 */
export async function sheetWindow(
  ctx: WorkContext,
  args: {
    kind: FileKind;
    blob: string;
    sheet?: string;
    row: number;
    rows: number;
    col: number;
    cols: number;
  },
): Promise<SheetWindowPart> {
  if (args.kind !== 'xlsx') return { refused: 'not-a-workbook' };
  const book = asWorkbook(await ctx.models.model('xlsx', args.blob));
  const sheet =
    args.sheet === undefined ? book.sheets[0] : book.sheets.find((x) => x.name === args.sheet);
  if (!sheet) return { refused: 'no-such-sheet' };
  // the window stops at the sheet's end
  const rows = Math.max(0, Math.min(args.rows, sheet.rowCount - args.row + 1));
  const cols = Math.max(0, Math.min(args.cols, sheet.colCount - args.col + 1));
  const lastRow = args.row + rows - 1;
  const lastCol = args.col + cols - 1;
  const clippedCells: string[] = [];
  const clippedNotes: string[] = [];
  const cells: CellModel[] = [];
  const notes: Record<string, string> = {};
  const noteAuthors: Record<string, string> = {};
  for (let r = args.row; r <= lastRow; r++) {
    for (let c = args.col; c <= lastCol; c++) {
      const key = cellKey(r, c);
      const cell = sheet.cells[key];
      const cellCut = () => {
        if (clippedCells.at(-1) !== key) clippedCells.push(key);
      };
      if (cell) cells.push(clipDeep(cell, cellCut));
      const noteCut = () => {
        if (clippedNotes.at(-1) !== key) clippedNotes.push(key);
      };
      const note = sheet.notes?.[key];
      if (note !== undefined) notes[key] = clipDeep(note, noteCut);
      const author = sheet.noteAuthors?.[key];
      if (author !== undefined) noteAuthors[key] = clipDeep(author, noteCut);
    }
  }
  const colWidths: Record<string, number> = {};
  for (let c = args.col; c <= lastCol; c++) {
    const width = sheet.colWidths?.[c];
    if (width !== undefined) colWidths[c] = width;
  }
  const merges = (sheet.merges ?? []).filter((range) => {
    const { r1, c1, r2, c2 } = parseRange(range);
    return (
      rows > 0 && cols > 0 && r1 <= lastRow && r2 >= args.row && c1 <= lastCol && c2 >= args.col
    );
  });
  return {
    sheets: book.sheets.map(sizeOf),
    sheet: { ...sizeOf(sheet), colWidths, merges },
    window: { row: args.row, rows, col: args.col, cols },
    cells,
    notes,
    noteAuthors,
    ...(clippedCells.length > 0 || clippedNotes.length > 0 ? { clipped: true as const } : {}),
    ...(clippedCells.length > 0 ? { clippedCells } : {}),
    ...(clippedNotes.length > 0 ? { clippedNotes } : {}),
  };
}

export type CellTextPart =
  | { refused: 'not-a-workbook' | 'no-such-sheet' | 'no-such-cell' }
  | {
      refused?: undefined;
      cell: CellModel | null;
      note: string | null;
      noteAuthor: string | null;
      clipped?: true;
    };

/**
 * One cell of a sheet of a stored workbook with its texts whole up to Excel's cap
 * (CELL_TEXT_MOST), for a window that cut them, and its note.
 */
export async function cellText(
  ctx: WorkContext,
  args: { kind: FileKind; blob: string; sheet?: string; row: number; col: number },
): Promise<CellTextPart> {
  if (args.kind !== 'xlsx') return { refused: 'not-a-workbook' };
  const book = asWorkbook(await ctx.models.model('xlsx', args.blob));
  const sheet =
    args.sheet === undefined ? book.sheets[0] : book.sheets.find((x) => x.name === args.sheet);
  if (!sheet) return { refused: 'no-such-sheet' };
  const key = cellKey(args.row, args.col);
  const cell = sheet.cells[key];
  const note = sheet.notes?.[key];
  if (!cell && note === undefined) return { refused: 'no-such-cell' };
  let clipped = false;
  const cut = () => {
    clipped = true;
  };
  const author = sheet.noteAuthors?.[key];
  return {
    cell: cell ? clipDeep(cell, cut, CELL_TEXT_MOST) : null,
    note: note === undefined ? null : clipDeep(note, cut, CELL_TEXT_MOST),
    noteAuthor: author === undefined ? null : clipDeep(author, cut, CELL_TEXT_MOST),
    ...(clipped ? { clipped: true as const } : {}),
  };
}
