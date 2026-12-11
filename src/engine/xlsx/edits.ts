/**
 * Edits to a workbook from the browser or the API: a typed value, or a row
 * inserted or deleted. Each is checked against the edges of a sheet before
 * anything is done for it, because the writer works row by row up to the
 * highest row an edit names: an edit at row 50,000,000 would otherwise
 * allocate fifty million rows.
 */
import { InvalidEditError } from '../common/errors';
import { KEEP_AS_TEXT } from './values';
import { colToLetters, lettersToCol, MAX_COL, MAX_ROW, parseRange, toA1 } from './a1';

export type CellEdit =
  | { kind: 'set'; sheet: string; addr: string; input: string }
  | { kind: 'insertRow'; sheet: string; row: number }
  | { kind: 'deleteRow'; sheet: string; row: number };

/** An address such as B7 or $B$7; the row is kept as written, however long. */
const ADDRESS = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;

/** "1,048,576" from "1048576", for numbers too long to hold exactly. */
function groupDigits(digits: string): string {
  return digits.replace(/^0+(?=\d)/, '').replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

/** The kinds of edit, each the one thing its fields mean. */
const EDIT_FIELDS: Record<CellEdit['kind'], Record<string, 'string' | 'number'>> = {
  set: { sheet: 'string', addr: 'string', input: 'string' },
  insertRow: { sheet: 'string', row: 'number' },
  deleteRow: { sheet: 'string', row: 'number' },
};

/**
 * Refuse an edit whose kind the engine does not know, or whose fields are not
 * there: from the browser or the API it is data, and an edit the writer did not
 * recognise would write the sheet without it, or without its rows (the tenth
 * review, minor 2: `insertRows` wrote the sheet empty).
 */
function checkShape(edit: CellEdit): void {
  const raw: unknown = edit;
  if (typeof raw !== 'object' || raw === null)
    throw new InvalidEditError(`An edit must be an object, not ${JSON.stringify(raw)}.`);
  const kind = (raw as { kind?: unknown }).kind;
  const fields =
    typeof kind === 'string' && Object.hasOwn(EDIT_FIELDS, kind)
      ? EDIT_FIELDS[kind as CellEdit['kind']]
      : undefined;
  if (!fields)
    throw new InvalidEditError(
      `An edit of kind ${JSON.stringify(kind)} is not one the engine knows (${Object.keys(EDIT_FIELDS).join(', ')}); nothing was written.`,
    );
  for (const [field, type] of Object.entries(fields)) {
    const value = (raw as Record<string, unknown>)[field];
    if (typeof value !== type)
      throw new InvalidEditError(
        `An edit of kind “${kind}” needs “${field}” as a ${type}, not ${value === undefined ? 'nothing' : JSON.stringify(value)}; nothing was written.`,
      );
  }
}

/** The edit in words, as the start of a message. */
export function describeEdit(edit: CellEdit): string {
  if (edit.kind === 'set') return `Cannot set ${edit.sheet}!${edit.addr}`;
  const verb =
    edit.kind === 'insertRow' ? 'insert' : edit.kind === 'deleteRow' ? 'delete' : unknownKind(edit);
  const row = Number.isInteger(edit.row) ? edit.row.toLocaleString('en-US') : String(edit.row);
  return `Cannot ${verb} row ${row} of ${edit.sheet}`;
}

function refuse(edit: CellEdit, why: string): InvalidEditError {
  return new InvalidEditError(`${describeEdit(edit)}: ${why}.`);
}

const PAST_LAST_ROW = `past the last row of a sheet, ${MAX_ROW.toLocaleString('en-US')}`;

/** Why a row number cannot be edited, or null when it can. */
function rowProblem(row: number | string): string | null {
  const digits = typeof row === 'string' ? row : null;
  if (typeof row === 'number' && !Number.isInteger(row)) return `${row} is not a whole number`;
  const value = Number(row);
  if (value < 1) return 'rows are numbered from 1';
  if (value > MAX_ROW) {
    const shown = digits ? groupDigits(digits) : value.toLocaleString('en-US');
    return `row ${shown} is ${PAST_LAST_ROW}`;
  }
  return null;
}

/** An edit no dispatch knows: refused (checkShape refuses it first, at the entry). */
export function unknownKind(edit: never): never {
  throw new InvalidEditError(
    `An edit of kind ${JSON.stringify((edit as { kind?: unknown }).kind)} is not one the engine knows; nothing was written.`,
  );
}

/**
 * Refuse an edit of a kind the engine does not know, with a field missing, or
 * outside the edges of a sheet; returns the cell a typed value goes into.
 */
export function checkCellEdit(edit: CellEdit): { r: number; c: number } | null {
  checkShape(edit);
  if (edit.kind !== 'set') {
    const problem = rowProblem(edit.row);
    if (problem) throw refuse(edit, problem);
    return null;
  }
  const match = ADDRESS.exec(edit.addr.trim());
  if (!match) throw refuse(edit, `“${edit.addr}” is not a cell address`);
  const problem = rowProblem(match[2]);
  if (problem) throw refuse(edit, problem);
  const c = lettersToCol(match[1]);
  if (c > MAX_COL)
    throw refuse(
      edit,
      `column ${match[1].toUpperCase()} is past the last column of a sheet, ${colToLetters(MAX_COL)}`,
    );
  return { r: Number(match[2]), c };
}

/** The error for an edit naming a sheet the workbook does not have. */
export function noSuchSheet(edit: CellEdit): InvalidEditError {
  return refuse(edit, `there is no sheet named “${edit.sheet}”`);
}

/** The error for inserting a row into a sheet whose last row holds something. */
export function sheetFull(edit: CellEdit): InvalidEditError {
  return refuse(edit, 'the last row of the sheet is not empty, so no row can move down');
}

/**
 * The error for typing into a cell a merged range covers, other than its first:
 * Excel shows only the first cell's value, and no reader sees the others, so
 * the value would be in the file and in no diff. Null when the cell is free.
 */
export function coveredByMerge(
  edit: CellEdit,
  at: { r: number; c: number },
  merges: readonly string[] | undefined,
): InvalidEditError | null {
  for (const range of merges ?? []) {
    const { r1, c1, r2, c2 } = parseRange(range);
    if (at.r < r1 || at.r > r2 || at.c < c1 || at.c > c2 || (at.r === r1 && at.c === c1)) continue;
    return refuse(edit, `it is inside the merged cells ${range}, which show only ${toA1(r1, c1)}`);
  }
  return null;
}

/**
 * A typed value into a cell an array formula, a spilled array or a data table
 * covers (its first cell included, when it covers more than one): Excel
 * refuses part of an array ("You can't change part of an array"), and a value
 * typed into a spill blocks it (#SPILL!), its other cells emptied, which the
 * engine does not write. Before, the value was written inside the range and
 * the array's cells kept their old values unmarked (the tenth review, the
 * not-reached spills).
 */
export function insideSpan(
  edit: CellEdit,
  at: { r: number; c: number },
  spans: ReadonlyArray<{ kind: string; ref: string }>,
): InvalidEditError | null {
  for (const span of spans) {
    const { r1, c1, r2, c2 } = parseRange(span.ref);
    if (r1 === r2 && c1 === c2) continue;
    if (at.r < r1 || at.r > r2 || at.c < c1 || at.c > c2) continue;
    return refuse(
      edit,
      `it is part of the ${span.kind} at ${span.ref}, which Excel does not change in part (“You can't change part of an array”): change or clear the whole ${span.kind} in Excel first`,
    );
  }
  return null;
}

/** The error for a row edit that would change part of an array formula or a data table, as Excel refuses it. */
export function cutsSpan(edit: CellEdit, span: { kind: string; ref: string }): InvalidEditError {
  return refuse(
    edit,
    `it would change part of the ${span.kind} at ${span.ref}, which Excel does not allow (“You can't change part of an array”): delete or move the whole ${span.kind} first`,
  );
}

/**
 * The error for typing over a table's header cell: the cell names the
 * column, and formulas use that name (Table1[Amount]). Excel renames the
 * column and those formulas with it; the engine does not, so it refuses.
 */
/** A typed date that is a day two ways (3/4/2024): `why` gives the ISO form of each. */
export function ambiguousDate(edit: CellEdit, why: string): InvalidEditError {
  return refuse(edit, why);
}

/** A typed formula whose value is several values: Excel stores it with dynamic-array data the engine does not write. */
export function spillsTyped(edit: Extract<CellEdit, { kind: 'set' }>): InvalidEditError {
  return refuse(
    edit,
    `“${edit.input}” returns several values (it spills into the cells beside), which Excel stores with dynamic-array data the engine does not write: wrap it in a function that returns one value (=SUM(…), =INDEX(…,1)), or make this change in Excel; ${KEEP_AS_TEXT}`,
  );
}

export function renamesTableColumn(
  edit: CellEdit,
  header: { table: string; column: string },
): InvalidEditError {
  return refuse(
    edit,
    `it is the header of the column “${header.column}” of the table ${header.table}, and renaming a table's column (or clearing its name) is not supported here: do it in Excel, which renames it in the formulas that use it too`,
  );
}
