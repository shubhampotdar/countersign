/**
 * Typed input the engine will not read (a date that could be two days, a number in no form it
 * reads, one past Excel's largest) is refused as 400 `invalid_request`, in one sentence that
 * names the cell and ends with what to type instead. The sentence carries the cell in a fixed
 * form, so the page can say it beside that cell and keep what was typed there:
 * - an edit: "Cannot set S1!B2: …" (engine/xlsx/edits.ts, describeEdit);
 * - a conflict's own value: "The value typed for Sheet1!B6: …" (engine/xlsx/merge-cells.ts).
 */
import { errorCode, type ApiError } from './api/client';

export interface TypedRefusal {
  sheet: string;
  /** the cell, as A1 */
  addr: string;
  /** the server's sentence, as it is */
  words: string;
}

// a sheet name may hold "!" or ": ", so the cell is the last "!A1" followed by ": "
const EDIT = /^Cannot set (.+)!([A-Z]{1,3}[1-9]\d*): /s;
const CUSTOM = /^The value typed for (.+)!([A-Z]{1,3}[1-9]\d*): /s;

function read(error: ApiError, form: RegExp): TypedRefusal | null {
  if (error.status !== 400 || errorCode(error) !== 'invalid_request') return null;
  const found = form.exec(error.message);
  return found ? { sheet: found[1], addr: found[2], words: error.message } : null;
}

/** An editor's save refused for what was typed into one cell. */
export function typedRefusal(error: ApiError): TypedRefusal | null {
  return read(error, EDIT);
}

/** A merge refused for the value typed to decide one conflict. */
export function customValueRefusal(error: ApiError): TypedRefusal | null {
  return read(error, CUSTOM);
}
