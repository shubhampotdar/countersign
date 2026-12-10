/**
 * Edits to a workbook from the browser or the API: a typed value, or a row
 * inserted or deleted. Each is checked against the edges of a sheet before
 * anything is done for it, because the writer works row by row up to the
 * highest row an edit names: an edit at row 50,000,000 would otherwise
 * allocate fifty million rows.
 */
import { InvalidEditError } from '../common/errors';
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

/** The edit in words, as the start of a message. */
export function describeEdit(edit: CellEdit): string {
  if (edit.kind === 'set') return `Cannot set ${edit.sheet}!${edit.addr}`;
  const verb = edit.kind === 'insertRow' ? 'insert' : 'delete';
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

/** Refuse an edit outside the edges of a sheet; returns the cell a typed value goes into. */
export function checkCellEdit(edit: CellEdit): { r: number; c: number } | null {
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

export function renamesTableColumn(
  edit: CellEdit,
  header: { table: string; column: string },
): InvalidEditError {
  return refuse(
    edit,
    `it is the header of the column “${header.column}” of the table ${header.table}, and renaming a table's column (or clearing its name) is not supported here: do it in Excel, which renames it in the formulas that use it too`,
  );
}
