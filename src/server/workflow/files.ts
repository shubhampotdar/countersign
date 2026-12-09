/**
 * Workspaces (like repositories: a set of files and the rules for merging
 * into them) and files (each with a line of Main versions), and the checks
 * every uploaded file goes through before it is stored.
 */
import { engineFor, type FileKind, kindFromName } from '../../engine';
import { HttpError, messageOf } from '../errors';
import type { FileRow, WorkspaceRow } from '../rows';
import type { WorkflowCore } from './core';

/** Every .xlsx and .docx file is a zip archive, which starts with these bytes. */
const ZIP_MAGIC = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
/** The range of approvals a workspace can require. */
const MIN_APPROVALS = 1;
const MAX_APPROVALS = 4;

export const UNSUPPORTED_TYPE = 'Only .xlsx workbooks and .docx documents are supported.';

export interface WorkspaceSettings {
  requiredApprovals?: number;
  requireChecks?: boolean;
  dismissStale?: boolean;
  /** null or 0 turns the impact rule off */
  impactBps?: number | null;
  impactApprover?: string | null;
}

/** True when the bytes start like a zip archive (every modern Office file does). */
export function looksLikeOfficeFile(buf: Buffer): boolean {
  return buf.length >= ZIP_MAGIC.length && buf.subarray(0, ZIP_MAGIC.length).equals(ZIP_MAGIC);
}

/**
 * Refuse anything that is not a readable file of `kind`: a different type
 * (judged by the name when there is one), an old binary Office file, a
 * password-protected file, or one the engine cannot parse.
 */
export async function validateUpload(kind: FileKind, buf: Buffer, name?: string): Promise<void> {
  if (name) {
    const uploaded = kindFromName(name);
    if (!uploaded) throw new HttpError(400, UNSUPPORTED_TYPE);
    if (uploaded !== kind) {
      const expected = kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)';
      throw new HttpError(
        400,
        `This file is a ${expected}; you uploaded a .${name.split('.').pop()} file.`,
      );
    }
  }
  if (!looksLikeOfficeFile(buf))
    throw new HttpError(
      400,
      'This file is not a modern Office file (.xlsx/.docx). Password-protected files and old .xls/.doc files are not supported.',
    );
  try {
    await engineFor(kind).parse(buf);
  } catch (e) {
    throw new HttpError(400, `Could not read this file: ${messageOf(e)}`);
  }
}

export function createWorkspace(
  core: WorkflowCore,
  name: string,
  description: string,
  opts: { requiredApprovals?: number; requireChecks?: boolean } = {},
): WorkspaceRow {
  const { db, records } = core;
  const { id } = db.run(
    'INSERT INTO workspaces (name, description, required_approvals, require_checks, created_at) VALUES (?,?,?,?,?)',
    name,
    description,
    opts.requiredApprovals ?? 1,
    opts.requireChecks === false ? 0 : 1,
    db.now(),
  );
  return records.workspace(id);
}

/** A boolean setting as stored (0/1); undefined keeps the stored value. */
function toFlag(value: boolean | undefined, stored: number): number {
  if (value === undefined) return stored;
  return value ? 1 : 0;
}

/** Change the merge rules of a workspace. Fields left undefined keep their value. */
export function updateWorkspaceSettings(
  core: WorkflowCore,
  id: number,
  settings: WorkspaceSettings,
): WorkspaceRow {
  const { db, records } = core;
  const current = records.workspace(id);
  if (settings.impactApprover) records.user(settings.impactApprover);
  let impactBps = current.impact_bps;
  if (settings.impactBps !== undefined) {
    const bps = Number(settings.impactBps);
    impactBps = settings.impactBps !== null && bps > 0 ? Math.round(bps) : null;
  }
  const approvals = settings.requiredApprovals ?? current.required_approvals;
  db.run(
    'UPDATE workspaces SET required_approvals = ?, require_checks = ?, dismiss_stale_approvals = ?, impact_bps = ?, impact_approver = ? WHERE id = ?',
    Math.max(MIN_APPROVALS, Math.min(MAX_APPROVALS, approvals)),
    toFlag(settings.requireChecks, current.require_checks),
    toFlag(settings.dismissStale, current.dismiss_stale_approvals),
    impactBps,
    settings.impactApprover === undefined
      ? current.impact_approver
      : settings.impactApprover || null,
    id,
  );
  return records.workspace(id);
}

/** Add a file to a workspace; its bytes become Main version 1. */
export async function addFile(
  core: WorkflowCore,
  workspaceId: number,
  name: string,
  buf: Buffer,
  actor: string,
  message = 'First version',
): Promise<FileRow> {
  const { db, records, storage } = core;
  records.workspace(workspaceId);
  const kind = kindFromName(name);
  if (!kind) throw new HttpError(400, UNSUPPORTED_TYPE);
  await validateUpload(kind, buf);
  const duplicate = db.get(
    'SELECT id FROM files WHERE workspace_id = ? AND lower(name) = lower(?)',
    workspaceId,
    name,
  );
  if (duplicate) throw new HttpError(409, 'A file with this name already exists in the workspace.');
  const blob = await storage.put(buf);
  return db.tx(() => {
    const file = db.run(
      'INSERT INTO files (workspace_id, name, kind, created_by, created_at) VALUES (?,?,?,?,?)',
      workspaceId,
      name,
      kind,
      actor,
      db.now(),
    );
    const version = db.run(
      `INSERT INTO versions (file_id, draft_id, number, blob, size, message, author_id, created_at, source, original_name)
       VALUES (?, NULL, 1, ?, ?, ?, ?, ?, 'initial', ?)`,
      file.id,
      blob,
      buf.length,
      message,
      actor,
      db.now(),
      name,
    );
    db.run('UPDATE files SET main_version_id = ? WHERE id = ?', version.id, file.id);
    records.event(
      'file.added',
      actor,
      { workspace: workspaceId, file: file.id },
      { name, versionId: version.id },
    );
    return records.file(file.id);
  });
}
