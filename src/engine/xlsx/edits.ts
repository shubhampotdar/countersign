/**
 * Edits to a workbook from the browser or the API: a typed value, or a row
 * inserted or deleted. Each is checked against the edges of a sheet before
 * anything is done for it, because the writer works row by row up to the
 * highest row an edit names: an edit at row 50,000,000 would otherwise
 * allocate fifty million rows.
 */
import { InvalidEditError } from '../common/errors';
import { colToLetters, lettersToCol, MAX_COL, MAX_ROW } from './a1';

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
