/**
 * Reading requests and writing file responses. Every value a route takes from
 * the URL or the body goes through one of these readers, which either return
 * it in the type the workflow expects or throw a 400 that says what was wrong.
 */
import type { Request, Response } from 'express';
import multer from 'multer';
import type { Anchor, CellEdit, ParagraphEdit, Resolutions } from '../../engine';
import type { Db } from '../db';
import { HttpError } from '../errors';
import type { UserRow } from '../rows';
import { safeFileName } from '../text';
import type { WorkspaceSettings } from '../workflow/files';

/** Largest file accepted in an upload. Real models of a few hundred thousand cells are 20-60 MB. */
export const MAX_UPLOAD_BYTES = 100 * 1024 * 1024;
/** The only multipart fields the API reads besides the files. */
const MAX_UPLOAD_FIELDS = 10;

/**
 * Uploads are kept in memory: the engine needs the whole file to parse it.
 * The type is checked by each route (by name, then by content), so it can
 * say what it expected.
 */
export const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_UPLOAD_BYTES, files: 2, fields: MAX_UPLOAD_FIELDS },
});

type Body = Record<string, unknown>;

function isObject(value: unknown): value is Body {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** The JSON (or multipart) body as an object; anything else counts as empty. */
export function bodyOf(req: Request): Body {
  return isObject(req.body) ? req.body : {};
}

/** A positive integer id from the URL or the body. */
export function id(value: unknown, what = 'id'): number {
  const n = Number(value);
  if (!Number.isInteger(n) || n <= 0) throw new HttpError(400, `Bad ${what}`);
  return n;
}

/** A whole number (row and column numbers, paragraph indexes). */
export function integer(value: unknown, what: string): number {
  const n = Number(value);
  if (!Number.isInteger(n) || n < 0) throw new HttpError(400, `Bad ${what}`);
  return n;
}

/** A text field; missing means `fallback`. */
export function text(body: Body, key: string, fallback = ''): string {
  const value = body[key];
  if (value === undefined || value === null || value === '') return fallback;
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  throw new HttpError(400, `${key} must be text`);
}

/** A list of text values; missing means empty. */
export function textList(body: Body, key: string): string[] {
  const value = body[key];
  if (value === undefined || value === null) return [];
  if (!Array.isArray(value) || !value.every((v) => typeof v === 'string'))
    throw new HttpError(400, `${key} must be a list of text values`);
  return value;
}

/** A true/false field; missing means undefined. */
export function flag(body: Body, key: string): boolean | undefined {
  const value = body[key];
  if (value === undefined) return undefined;
  if (typeof value !== 'boolean') throw new HttpError(400, `${key} must be true or false`);
  return value;
}

/** A number field (a numeric string is accepted from form inputs); missing means undefined, empty means null. */
export function numberOrNull(body: Body, key: string): number | null | undefined {
  const value = body[key];
  if (value === undefined) return undefined;
  if (value === null || value === '') return null;
  const n = Number(value);
  if (!Number.isFinite(n)) throw new HttpError(400, `${key} must be a number`);
  return n;
}

/** Where a comment points: a cell (sheet, r, c) or a paragraph (block). */
export function anchor(body: Body, key: string): Anchor | null {
  const value = body[key];
  if (value === undefined || value === null) return null;
  if (!isObject(value)) throw new HttpError(400, `${key} must be an object`);
  const result: Anchor = {};
  if (value.sheet !== undefined) result.sheet = text(value, 'sheet');
  if (value.r !== undefined) result.r = integer(value.r, 'row');
  if (value.c !== undefined) result.c = integer(value.c, 'column');
  if (value.addr !== undefined) result.addr = text(value, 'addr');
  if (value.block !== undefined) result.block = integer(value.block, 'paragraph');
  if (value.excerpt !== undefined) result.excerpt = text(value, 'excerpt');
  const isCell = result.sheet !== undefined && result.r !== undefined && result.c !== undefined;
  if (!isCell && result.block === undefined)
    throw new HttpError(400, `${key} must name a cell (sheet, r, c) or a paragraph (block)`);
  return result;
}

/** Cell edits from the in-browser workbook editor. */
export function cellEdits(body: Body): CellEdit[] {
  const value = body.edits;
  if (value === undefined || value === null) return [];
  if (!Array.isArray(value)) throw new HttpError(400, 'edits must be a list');
  return value.map((edit: unknown): CellEdit => {
    if (!isObject(edit)) throw new HttpError(400, 'Each edit must be an object');
    const sheet = text(edit, 'sheet');
    if (edit.kind === 'set')
      return { kind: 'set', sheet, addr: text(edit, 'addr'), input: text(edit, 'input') };
    if (edit.kind === 'insertRow' || edit.kind === 'deleteRow')
      return { kind: edit.kind, sheet, row: id(edit.row, 'row') };
    throw new HttpError(400, 'Each edit must set a cell, insert a row or delete a row');
  });
}

/** Paragraph edits from the in-browser document editor. */
export function paragraphEdits(body: Body): ParagraphEdit[] {
  const value = body.blocks;
  if (value === undefined || value === null) return [];
  if (!Array.isArray(value)) throw new HttpError(400, 'blocks must be a list');
  return value.map((edit: unknown): ParagraphEdit => {
    if (!isObject(edit)) throw new HttpError(400, 'Each paragraph edit must be an object');
    const op = edit.op;
    if (op !== undefined && op !== 'replace' && op !== 'insertAfter' && op !== 'delete')
      throw new HttpError(400, 'op must be replace, insertAfter or delete');
    const result: ParagraphEdit = {
      index: integer(edit.index, 'paragraph'),
      text: text(edit, 'text'),
    };
    if (op) result.op = op;
    return result;
  });
}

/** Conflict id -> decision, from the merge screen. */
export function resolutions(body: Body): Resolutions {
  const value = body.resolutions;
  if (value === undefined || value === null) return {};
  if (!isObject(value) || !Object.values(value).every((v) => typeof v === 'string'))
    throw new HttpError(400, 'resolutions must map conflict ids to decisions');
  return value as Resolutions;
}

export function workspaceSettings(body: Body): WorkspaceSettings {
  const approvals = numberOrNull(body, 'requiredApprovals');
  const approver = body.impactApprover;
  if (approver !== undefined && approver !== null && typeof approver !== 'string')
    throw new HttpError(400, 'impactApprover must be a user id');
  return {
    requiredApprovals: approvals ?? undefined,
    requireChecks: flag(body, 'requireChecks'),
    dismissStale: flag(body, 'dismissStale'),
    impactBps: numberOrNull(body, 'impactBps'),
    impactApprover: approver,
  };
}

/**
 * Who is acting. The demo has no sign-in: the web app sends the user picked
 * in its header, and a request without one acts as the first user.
 */
export function actorOf(db: Db, req: Request): string {
  const requested = req.header('x-user-id') ?? '';
  const user =
    db.get<Pick<UserRow, 'id'>>('SELECT id FROM users WHERE id = ?', requested) ??
    db.get<Pick<UserRow, 'id'>>('SELECT id FROM users ORDER BY rowid LIMIT 1');
  if (!user) throw new HttpError(503, 'The database has no users yet. Run `npm run seed`.');
  return user.id;
}

/** A Content-Disposition header that offers a download under `name` (any characters). */
export function attachment(name: string): string {
  return `attachment; filename*=UTF-8''${encodeURIComponent(name)}`;
}

/** Send bytes as a download with a name that is safe on every operating system. */
export function sendDownload(res: Response, buf: Buffer, name: string, mime: string): void {
  res.setHeader('Content-Type', mime);
  res.setHeader('Content-Disposition', attachment(safeFileName(name)));
  res.send(buf);
}

/** A file name without its .xlsx or .docx extension. */
export function stem(name: string): string {
  return name.replace(/\.(xlsx|docx)$/i, '');
}
