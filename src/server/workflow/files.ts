/**
 * Workspaces (like repositories: a set of files and the rules for merging
 * into them) and files (each with a line of Main versions), and the checks
 * every uploaded file goes through before it is stored.
 */
import { engineFor, type FileKind, kindFromName } from '../../engine';
import { HttpError, unreadableFile } from '../errors';
import type { WorkspaceSettingsBody } from '../../shared/api/workspaces';
import type { FileRow } from '../db/tables/files';
import type { WorkspaceRow } from '../db/tables/workspaces';
import type { WorkflowCore } from './core';

export const UNSUPPORTED_TYPE = 'Only .xlsx workbooks and .docx documents are supported.';

/** A file the engine failed on without saying why. */
export const UNREADABLE =
  'This file could not be read. It may be damaged: open it in Office, save it again and upload the saved copy.';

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
  try {
    await engineFor(kind).parse(buf);
  } catch (e) {
    throw unreadableFile(e, UNREADABLE);
  }
}

export function createWorkspace(
  core: WorkflowCore,
  name: string,
  description: string,
  opts: { requiredApprovals?: number; requireChecks?: boolean; owner?: string } = {},
): WorkspaceRow {
  const { db, records } = core;
  const id = db.tx(() => {
    if (opts.owner) records.user(opts.owner);
    const created = db.workspaces.insert({
      name,
      description,
      requiredApprovals: opts.requiredApprovals ?? 1,
      requireChecks: opts.requireChecks !== false,
    });
    // the person who creates a workspace owns it (D8)
    if (opts.owner) db.members.put(created, opts.owner, 'owner');
    return created;
  });
  return records.workspace(id);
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
    requiredApprovals: settings.requiredApprovals ?? current.requiredApprovals,
    requireChecks: settings.requireChecks ?? current.requireChecks,
    dismissStaleApprovals: settings.dismissStaleApprovals ?? current.dismissStaleApprovals,
    // 0 and null both turn the rule off
    impactBps: settings.impactBps === undefined ? current.impactBps : settings.impactBps || null,
    impactApprover:
      settings.impactApprover === undefined
        ? current.impactApprover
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
      fileId,
      draftId: null,
      number: 1,
      blob,
      size: buf.length,
      message,
      authorId: actor,
      source: 'initial',
      originalName: name,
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
