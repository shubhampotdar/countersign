/**
 * Workspaces (like repositories: a set of files and the rules for merging
 * into them) and files (each with a line of Main versions), and the checks
 * every uploaded file goes through before it is stored.
 */
import { engineFor, type FileKind, kindFromName } from '../../engine';
import { HttpError, messageOf } from '../errors';
import type { WorkspaceSettingsBody } from '../../shared/api/workspaces';
import type { FileRow } from '../db/tables/files';
import type { WorkspaceRow } from '../db/tables/workspaces';
import type { WorkflowCore } from './core';

/** Every .xlsx and .docx file is a zip archive, which starts with these bytes. */
const ZIP_MAGIC = Buffer.from([0x50, 0x4b, 0x03, 0x04]);

export const UNSUPPORTED_TYPE = 'Only .xlsx workbooks and .docx documents are supported.';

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
    if (!uploaded) throw new HttpError('invalid_request', UNSUPPORTED_TYPE);
    if (uploaded !== kind) {
      const expected = kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)';
      throw new HttpError(
        'invalid_request',
        `This file is a ${expected}; you uploaded a .${name.split('.').pop()} file.`,
      );
    }
  }
  if (!looksLikeOfficeFile(buf))
    throw new HttpError(
      'invalid_request',
      'This file is not a modern Office file (.xlsx/.docx). Password-protected files and old .xls/.doc files are not supported.',
    );
  try {
    await engineFor(kind).parse(buf);
  } catch (e) {
    throw new HttpError('invalid_request', `Could not read this file: ${messageOf(e)}`);
  }
}

export function createWorkspace(
  core: WorkflowCore,
  name: string,
  description: string,
  opts: { requiredApprovals?: number; requireChecks?: boolean } = {},
): WorkspaceRow {
  const id = core.db.workspaces.insert({
    name,
    description,
    requiredApprovals: opts.requiredApprovals ?? 1,
    requireChecks: opts.requireChecks !== false,
  });
  return core.records.workspace(id);
}

/** A boolean setting as stored (0/1); undefined keeps the stored value. */
function toFlag(value: boolean | undefined, stored: number): number {
  if (value === undefined) return stored;
  return value ? 1 : 0;
}

/**
 * Change the merge rules of a workspace. Fields left undefined keep their
 * value; the contract has already checked the ranges.
 */
export function updateWorkspaceSettings(
  core: WorkflowCore,
  id: number,
  settings: WorkspaceSettingsBody,
): WorkspaceRow {
  const { db, records } = core;
  const current = records.workspace(id);
  if (settings.impactApprover) records.user(settings.impactApprover);
  db.workspaces.setRules(id, {
    required_approvals: settings.requiredApprovals ?? current.required_approvals,
    require_checks: toFlag(settings.requireChecks, current.require_checks),
    dismiss_stale_approvals: toFlag(settings.dismissStale, current.dismiss_stale_approvals),
    // 0 and null both turn the rule off
    impact_bps: settings.impactBps === undefined ? current.impact_bps : settings.impactBps || null,
    impact_approver:
      settings.impactApprover === undefined
        ? current.impact_approver
        : settings.impactApprover || null,
  });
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
  const { db, records, blobs } = core;
  records.workspace(workspaceId);
  const kind = kindFromName(name);
  if (!kind) throw new HttpError('invalid_request', UNSUPPORTED_TYPE);
  await validateUpload(kind, buf);
  if (db.files.nameTaken(workspaceId, name))
    throw new HttpError('conflict', 'A file with this name already exists in the workspace.');
  const blob = await blobs.put(buf);
  return db.tx(() => {
    const fileId = db.files.insert({ workspaceId, name, kind, createdBy: actor });
    const versionId = db.versions.insert({
      file_id: fileId,
      draft_id: null,
      number: 1,
      blob,
      size: buf.length,
      message,
      author_id: actor,
      source: 'initial',
      original_name: name,
    });
    db.files.setMainVersion(fileId, versionId);
    records.event(
      'file.added',
      actor,
      { workspace: workspaceId, file: fileId },
      { name, versionId },
    );
    return records.file(fileId);
  });
}
